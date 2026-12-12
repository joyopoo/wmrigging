// ============================================================================
// WEST MARINE RIGGING — GITHUB-HOSTED BACKEND (v11.3)
// Upload this file to the root of your GitHub repository as: backend.js
// Your Google Apps Script loader fetches & caches this automatically.
// ============================================================================

(function() {
// ============================================================================
// WEST MARINE RIGGING SERVICE — FULL SHEET-DRIVEN CONFIG, LIVE SYNC, BIDDING, SPLIT ASSIGNMENTS & PDF ARCHIVE (v11.2)
// Connects your Web App bi-directionally with all 8 Google Sheet tabs + Google Drive PDFs:
//   1. "Dashboard"           — Shop-Specific Spotlight + All-Shops Network Overview
//   2. "Current Jobs"        — Interactive Filter & Multi-Sort Active Jobs Board + Bill PDF links
//   3. "Completed Jobs"      — Interactive Filter & Multi-Sort Completed Archive + Bill PDF links
//   4. "Locations"           — All 8 Retail Shops + Rock Hill Production Facility + Per-Shop Staff/Marinas
//   5. "SKU Catalog"         — Shared SKU list & live synced prices
//   6. "Labor & Splice SKUs" — Editable Labor/Splice catalog & allowance rules
//   7. "App Settings"        — Fallback chips, Statuses, Terms & Wait-Time Highlight Colors/Days
//   8. "Master Data"         — 25-column Sync Database (Col V Days Elapsed; Col X RawJSON; Col Y Bill PDF URL)
//   + Google Drive Folder    — "West Marine Rigging — Bill PDFs" (auto-organized by Store #)
// ============================================================================

var SCRIPT_VERSION = "11.3";
// OPTIONAL: Paste a separate private Google Sheet ID (owned/viewable ONLY by you) so Manager PINs are
// completely invisible to anyone with access to the main Rigging Job Tracker sheet.
// Leave blank ("") to use the hidden "Manager PINs" tab inside this spreadsheet.
var PRIVATE_PIN_SHEET_ID = "";

var MASTER_HEADERS = [
  "Job ID", "Intake Date", "Last Updated", "Store", "Type", "Status",
  "Customer Name", "Phone", "Email", "Contact Pref", "Boat Model / Size",
  "Marina / Location", "Receiving Assoc.", "Assigned Rigger",
  "Customer Request / Build Specs", "Sample Left / Shop Notes",
  "Line Items Summary", "Delivery / Shipping", "Job Value ($)",
  "Labor Value ($)", "Completed Date", "Days Elapsed", "Sort Order",
  "RawJSON", "Bill PDF"
];

function onOpen() {
  SpreadsheetApp.getUi()
    .createMenu("⚓ West Marine Rigging")
    .addItem("🎨 Refresh Current Jobs Highlight Colors", "applyAgeConditionalFormattingToCurrentJobs")
    .addToUi();
}

function findSheetByNames(ss, candidates) {
  for (var i = 0; i < candidates.length; i++) {
    var exact = ss.getSheetByName(candidates[i]);
    if (exact) return exact;
  }
  var allSheets = ss.getSheets();
  var lowerTargets = candidates.map(function(n) { return n.toLowerCase().trim(); });
  for (var s = 0; s < allSheets.length; s++) {
    var nm = allSheets[s].getName().toLowerCase().trim();
    if (lowerTargets.indexOf(nm) !== -1) return allSheets[s];
  }
  return null;
}

function formatStoreCodeForSheet(storeNum) {
  var s = String(storeNum || "1299").trim().replace(/^#/, "");
  if (/^\d+$/.test(s)) return "#" + s;
  return s.toUpperCase();
}

function getOrCreateMasterSheet() {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var sheet = findSheetByNames(ss, ["Master Data", "Jobs"]);
  if (!sheet) {
    sheet = ss.insertSheet("Master Data");
    sheet.appendRow(MASTER_HEADERS.concat(["Days Done"]));
    sheet.setFrozenRows(1);
    sheet.getRange("V1").setFormula(
      '={"Days Elapsed"; MAP(A2:A, B2:B, C2:C, F2:F, U2:U, X2:X, LAMBDA(id, intake, upd, st, comp, raw, IF(id="", "", LET(startD, IFERROR(INT(IF(ISNUMBER(intake), intake, DATEVALUE(intake))), TODAY()), stLow, LOWER(TRIM(""&st)), isComp, stLow="completed", isReady, REGEXMATCH(stLow, "ready|pickup"), jsonReadyStr, IFERROR(REGEXEXTRACT(""&raw, """readyForPickupDate"":""([^""]+)"""), ""), readyD, IF(jsonReadyStr<>"", IFERROR(INT(DATEVALUE(jsonReadyStr)), TODAY()), IF(comp<>"", IFERROR(INT(IF(ISNUMBER(comp), comp, DATEVALUE(comp))), TODAY()), IF(upd<>"", IFERROR(INT(IF(ISNUMBER(upd), upd, DATEVALUE(upd))), TODAY()), TODAY()))), compD, IF(comp<>"", IFERROR(INT(IF(ISNUMBER(comp), comp, DATEVALUE(comp))), TODAY()), startD), endD, IF(isComp, compD, IF(isReady, readyD, TODAY())), MAX(0, endD - startD)))))}'
    );
    sheet.getRange("Z1").setFormula(
      '={"Days Done"; MAP(A2:A, C2:C, F2:F, U2:U, X2:X, LAMBDA(id, upd, st, comp, raw, IF(id="", "", LET(stLow, LOWER(TRIM(""&st)), isReady, AND(stLow<>"completed", REGEXMATCH(stLow, "ready|pickup")), IF(NOT(isReady), "", LET(jsonReadyStr, IFERROR(REGEXEXTRACT(""&raw, """readyForPickupDate"":""([^""]+)"""), ""), readyD, IF(jsonReadyStr<>"", IFERROR(INT(DATEVALUE(jsonReadyStr)), TODAY()), IF(comp<>"", IFERROR(INT(IF(ISNUMBER(comp), comp, DATEVALUE(comp))), TODAY()), IF(upd<>"", IFERROR(INT(IF(ISNUMBER(upd), upd, DATEVALUE(upd))), TODAY()), TODAY()))), MAX(0, TODAY() - readyD)))))))}'
    );
    sheet.hideColumns(24);
  }
  return sheet;
}

function getOrCreateSkuSheet() {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var sheet = findSheetByNames(ss, ["SKU Catalog", "SKUs"]);
  if (!sheet) {
    sheet = ss.insertSheet("SKU Catalog");
    sheet.appendRow(["SKU", "Description", "Price ($)", "Category", "Build Type", "Last Updated"]);
    sheet.setFrozenRows(1);
  }
  return sheet;
}

function skuSheetHasBuildTypeCol(rows) {
  if (!rows || rows.length === 0 || rows[0].length < 5) return false;
  var h4 = String(rows[0][4] || "").toLowerCase();
  var h5 = rows[0].length > 5 ? String(rows[0][5] || "").toLowerCase() : "";
  return (h4.indexOf("build") !== -1 || h4.indexOf("type") !== -1 || h5.indexOf("updated") !== -1);
}

function parseMoneyNumber(val) {
  if (typeof val === "number") return isNaN(val) ? 0 : val;
  var n = parseFloat(String(val || "0").replace(/[^0-9.-]/g, ""));
  return isNaN(n) ? 0 : n;
}

function parseSheetDateValue(dateStr) {
  if (!dateStr) return "";
  if (dateStr instanceof Date) return dateStr;
  var s = String(dateStr).trim();
  if (!s) return "";
  var d = new Date(s);
  return isNaN(d.getTime()) ? s : d;
}

// ============================================================================
// GOOGLE DRIVE FINISHED BILL PDF ARCHIVER
// ============================================================================
function getOrCreatePdfArchiveFolder(storeCode) {
  var rootFolderName = "West Marine Rigging — Bill PDFs";
  var parentFolder = null;
  try {
    var ssFile = DriveApp.getFileById(SpreadsheetApp.getActiveSpreadsheet().getId());
    var parents = ssFile.getParents();
    if (parents.hasNext()) parentFolder = parents.next();
  } catch (e) {}

  var archiveFolder = null;
  var searchIt = parentFolder
    ? parentFolder.getFoldersByName(rootFolderName)
    : DriveApp.getFoldersByName(rootFolderName);
  if (searchIt.hasNext()) {
    archiveFolder = searchIt.next();
  } else {
    archiveFolder = parentFolder
      ? parentFolder.createFolder(rootFolderName)
      : DriveApp.createFolder(rootFolderName);
  }

  var shopLabel = storeCode === "PROD" ? "PROD - Rock Hill" : ("Store " + formatStoreCodeForSheet(storeCode));
  var subIt = archiveFolder.getFoldersByName(shopLabel);
  if (subIt.hasNext()) return subIt.next();
  return archiveFolder.createFolder(shopLabel);
}

function saveJobBillPdfToDrive(job, pdfBase64, pdfFileName) {
  if (!pdfBase64) return "";
  var storeCode = String((job && job.storeNum) || "1299").trim().replace(/^#/, "");
  var jobId = String((job && job.id) || "WM-JOB").trim();
  var folder = getOrCreatePdfArchiveFolder(storeCode);

  var cleanBase64 = String(pdfBase64).replace(/^data:application\/pdf;base64,/, "").replace(/\s+/g, "");
  var bytes = Utilities.base64Decode(cleanBase64);
  var safeName = String(pdfFileName || (jobId + "_Bill.pdf")).replace(/[^a-zA-Z0-9._ -]/g, "_");
  if (safeName.toLowerCase().indexOf(".pdf") === -1) safeName += ".pdf";

  // Replace previous archived PDF for this exact Job ID so Drive stays clean
  try {
    var existingFiles = folder.getFiles();
    while (existingFiles.hasNext()) {
      var f = existingFiles.next();
      if (f.getName().indexOf(jobId) === 0 || f.getName() === safeName) {
        f.setTrashed(true);
      }
    }
  } catch (e) {}

  var blob = Utilities.newBlob(bytes, "application/pdf", safeName);
  var createdFile = folder.createFile(blob);

  // Allow anyone with link to view PDF directly from the Google Sheet (gracefully ignored if restricted by domain policy)
  try {
    createdFile.setSharing(DriveApp.Access.ANYONE_WITH_LINK, DriveApp.Permission.VIEW);
  } catch (shareErr) {}

  return createdFile.getUrl();
}

function getLaborSkuMap() {
  var map = {
    "165456":1,"165431":1,"158170":1,"20541082":1,"165415":1,"499673":1,"189466":1,"499665":1,
    "182360":1,"8298655":1,"499657":1,"317703":1,"165423":1,"158164":1,"17657917":1,"158180":1,
    "158149":1,"158156":1,"189599":1,"469577":1,"579649":1,"13170469":1,"158198":1,"145419":1,
    "145427":1,"145435":1,"165250":1,"5305974":1
  };
  try {
    var list = readLaborSkusFromSheet();
    if (list) {
      for (var i = 0; i < list.length; i++) map[String(list[i].sku).trim()] = 1;
    }
  } catch (e) {}
  return map;
}

function computeLaborTotalForJob(job, laborMap) {
  if (job.laborTotal !== undefined && job.laborTotal !== null && !isNaN(parseMoneyNumber(job.laborTotal))) {
    var explicit = parseMoneyNumber(job.laborTotal);
    if (explicit > 0) return explicit;
  }
  var items = job.lineItems || [];
  var sum = 0;
  for (var i = 0; i < items.length; i++) {
    var it = items[i];
    var sku = String(it.sku || "").trim();
    var desc = String(it.desc || "").toUpperCase();
    var isLabor = !!laborMap[sku] ||
      desc.indexOf("SPLICE") !== -1 || desc.indexOf("SWAGE") !== -1 ||
      desc.indexOf("LABOR") !== -1 || desc.indexOf("WHIPPING") !== -1 ||
      desc.indexOf("SEIZING") !== -1 || desc.indexOf("FLEMISH") !== -1 ||
      desc.indexOf("OVAL PRESS") !== -1 || desc.indexOf("STRIPPED COVER") !== -1;
    if (isLabor) {
      var lineExt = parseMoneyNumber(it.ext);
      if (lineExt === 0) lineExt = parseMoneyNumber(it.qty) * parseMoneyNumber(it.cost);
      sum += lineExt;
    }
  }
  return Math.round(sum * 100) / 100;
}

function formatContactPref(job) {
  var prefs = [];
  if (job.prefCall) prefs.push("Call");
  if (job.prefText) prefs.push("Text");
  if (job.prefEmail) prefs.push("Email");
  return prefs.length > 0 ? prefs.join(", ") : "—";
}

function formatLineItemsSummary(job) {
  var items = job.lineItems || [];
  if (items.length === 0) return "— (Initial Intake / No SKUs yet)";
  var lines = [];
  for (var i = 0; i < items.length; i++) {
    var it = items[i];
    var qtyStr = it.qty ? it.qty + "x " : "";
    var skuStr = it.sku ? "[" + it.sku + "] " : "";
    var extStr = it.ext ? " ($" + it.ext + ")" : "";
    lines.push(qtyStr + skuStr + (it.desc || "Item") + extStr);
  }
  return lines.join("\n");
}

function formatDeliverySummary(job) {
  var storeLabel = formatStoreCodeForSheet(job.storeNum);
  if (job.delivShip) {
    var parts = ["SHIP"];
    if (job.shippingAddress) parts.push("To: " + job.shippingAddress);
    if (job.shippedVia) parts.push("Via: " + job.shippedVia);
    if (job.trackingNum) parts.push("Track#: " + job.trackingNum);
    return parts.join(" | ");
  }
  return "Store Pickup (" + storeLabel + ")";
}

function formatSampleAndNotes(job) {
  var parts = [];
  if (job.sampleLeft) {
    parts.push("📦 SAMPLE AT SHOP: " + (job.sampleNotes || "Yes"));
  } else if (job.sampleNotes) {
    parts.push("📦 Sample: " + job.sampleNotes);
  }
  if (job.targetDate) parts.push("⏰ Target Date: " + job.targetDate);
  if (job.assignments && typeof job.assignments === "object") {
    var sKeys = Object.keys(job.assignments);
    if (sKeys.length > 0) {
      var sParts = sKeys.map(function(sc) {
        var a = job.assignments[sc];
        var trk = a.trackingNum ? (" [Track: " + a.trackingNum + "]") : "";
        return formatStoreCodeForSheet(sc) + ": " + (a.status || "Assigned") + trk;
      });
      parts.push("🔀 SPLIT BUILD: " + sParts.join(" | "));
    }
  }
  if (job.statusNotes) parts.push("Ref/Notes: " + job.statusNotes);
  if (job.additionalNotes) {
    var cleanAdd = String(job.additionalNotes).trim();
    if (cleanAdd && cleanAdd.indexOf("Marina/Loc:") !== 0 && cleanAdd.indexOf("Sample Left:") !== 0) {
      parts.push("Add'l: " + cleanAdd);
    }
  }
  return parts.length > 0 ? parts.join("\n") : "—";
}

function formatFriendlyTimestamp(isoStr) {
  if (!isoStr) return "";
  try {
    var d = new Date(isoStr);
    if (isNaN(d.getTime())) return isoStr;
    return Utilities.formatDate(d, Session.getScriptTimeZone() || "America/Los_Angeles", "yyyy-MM-dd hh:mm a");
  } catch (e) {
    return isoStr;
  }
}

function resolveJobModeForStatusGas(currentMode, status, hasLineItems) {
  var baseMode = String(currentMode || "ORDER").trim().toUpperCase();
  if (baseMode === "QUOTE") return "QUOTE";
  var st = String(status || "").trim().toLowerCase();
  if (st === "completed" || st.indexOf("complet") !== -1) return "COMPLETED";
  if (st.indexOf("quote") !== -1) return "QUOTE";
  if (st.indexOf("intake") !== -1) {
    if (baseMode === "INTAKE") return "INTAKE";
    if (baseMode === "COMPLETED" && !hasLineItems) return "INTAKE";
    return "ORDER";
  }
  return "ORDER";
}

function formatJobTypeLabelGas(job) {
  var m = String((job && job.mode) || "ORDER").trim().toUpperCase();
  var label = m === "INTAKE" ? "INTAKE"
    : (m === "QUOTE" ? "QUOTE (30D)"
    : (m === "COMPLETED" ? "COMPLETED" : "ORDER"));
  if (job && (job.isPro || job.proAccountNum)) {
    label += " ★PRO" + (job.proAccountNum ? " #" + String(job.proAccountNum).trim() : "");
  }
  return label;
}

function writeJobRowToMaster(sheet, rowIndex, job, sortOrderFallback, laborMap, existingPdfUrl) {
  var hasItems = !!(job.lineItems && job.lineItems.length > 0);
  job.mode = resolveJobModeForStatusGas(job.mode, job.status, hasItems);
  var typeLabel = formatJobTypeLabelGas(job);
  var jobVal = parseMoneyNumber(job.grandTotal);
  var laborVal = computeLaborTotalForJob(job, laborMap);
  job.laborTotal = laborVal;
  var sortOrd = (job.sortOrder !== undefined && job.sortOrder !== null && !isNaN(Number(job.sortOrder)))
    ? Number(job.sortOrder) : sortOrderFallback;
  job.sortOrder = sortOrd;

  var finalPdfUrl = String(job.pdfUrl || existingPdfUrl || "").trim();
  if (finalPdfUrl) job.pdfUrl = finalPdfUrl;

  // Write Cols A:U (1..21) and W:Y (23..25), leaving Col V (22, ARRAYFORMULA Days Elapsed) untouched!
  var part1 = [[
    job.id || "",
    parseSheetDateValue(job.orderDate),
    formatFriendlyTimestamp(job.updatedAt),
    formatStoreCodeForSheet(job.storeNum),
    typeLabel,
    job.status || "New Intake",
    job.customerName || "Walk-In Customer",
    job.phone || "",
    job.email || "",
    formatContactPref(job),
    job.boat || "",
    job.marina || "",
    job.associate || "",
    job.completedBy || "",
    job.orderDescription || "",
    formatSampleAndNotes(job),
    formatLineItemsSummary(job),
    formatDeliverySummary(job),
    jobVal,
    laborVal,
    parseSheetDateValue(job.completedDate)
  ]];
  sheet.getRange(rowIndex, 1, 1, 21).setValues(part1);
  sheet.getRange(rowIndex, 2).setNumberFormat("yyyy-mm-dd");
  sheet.getRange(rowIndex, 19, 1, 2).setNumberFormat("$#,##0.00");
  sheet.getRange(rowIndex, 21).setNumberFormat("yyyy-mm-dd");
  sheet.getRange(rowIndex, 23, 1, 3).setValues([[sortOrd, JSON.stringify(job), finalPdfUrl]]);
}

// ============================================================================
// READ & WRITE CONFIGURATION TABS (Locations, App Settings, Labor SKUs, SKUs)
// ============================================================================
function readLocationsFromSheet() {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var sheet = findSheetByNames(ss, ["Locations", "Stores", "Shops"]);
  if (!sheet) return null;
  var rows = sheet.getDataRange().getValues();
  var locs = [];
  for (var i = 1; i < rows.length; i++) {
    var code = String(rows[i][0] || "").trim().replace(/^#/, "");
    var name = String(rows[i][1] || "").trim();
    var active = rows[i][6];
    if (!code || !name) continue;
    if (active === false || String(active).toUpperCase() === "FALSE") continue;
    locs.push({
      num: code,
      name: name,
      address: String(rows[i][2] || "").trim(),
      phone: String(rows[i][3] || "").trim(),
      email: String(rows[i][4] || "").trim(),
      facilityType: String(rows[i][5] || "Rigging Shop").trim(),
      staff: String(rows[i][7] || "").trim(),
      marinas: String(rows[i][8] || "").trim()
    });
  }
  return locs.length > 0 ? locs : null;
}

function readAppSettingsFromSheet() {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var sheet = findSheetByNames(ss, ["App Settings", "Settings", "Config"]);
  if (!sheet) return null;
  var rows = sheet.getDataRange().getValues();
  var settings = {};
  for (var i = 1; i < rows.length; i++) {
    var rawKey = rows[i][0];
    if (rawKey === null || rawKey === undefined || String(rawKey).trim() === "") continue;
    var k = String(rawKey).trim().toUpperCase().replace(/\s+/g, "_");
    var rawVal = rows[i][1];
    var v = (rawVal !== null && rawVal !== undefined) ? String(rawVal).trim() : "";
    settings[k] = v;
  }
  return Object.keys(settings).length > 0 ? settings : null;
}

function updateAppSettingsInSheet(updatesObj) {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var sheet = findSheetByNames(ss, ["App Settings", "Settings", "Config"]);
  if (!sheet || !updatesObj) return 0;
  var rows = sheet.getDataRange().getValues();
  var rowMap = {};
  for (var i = 1; i < rows.length; i++) {
    var k = String(rows[i][0] || "").trim().toUpperCase().replace(/\s+/g, "_");
    if (k) rowMap[k] = i + 1;
  }
  var count = 0;
  for (var key in updatesObj) {
    if (!updatesObj.hasOwnProperty(key)) continue;
    var normKey = String(key).trim().toUpperCase().replace(/\s+/g, "_");
    var val = String(updatesObj[key] !== undefined && updatesObj[key] !== null ? updatesObj[key] : "").trim();
    if (rowMap[normKey]) {
      sheet.getRange(rowMap[normKey], 2).setValue(val);
      if (/^#[0-9A-Fa-f]{6}$/.test(val)) {
        sheet.getRange(rowMap[normKey], 2).setBackground(val);
      }
    } else {
      sheet.appendRow([normKey, val, "Synced from Web App"]);
      var lr = sheet.getLastRow();
      if (/^#[0-9A-Fa-f]{6}$/.test(val)) {
        sheet.getRange(lr, 2).setBackground(val);
      }
      rowMap[normKey] = lr;
    }
    count++;
  }
  applyAgeConditionalFormattingToCurrentJobs();
  return count;
}

function applyAgeConditionalFormattingToCurrentJobs() {
  try {
    var ss = SpreadsheetApp.getActiveSpreadsheet();
    var sheet = findSheetByNames(ss, ["Current Jobs"]);
    if (!sheet) return;
    var settings = readAppSettingsFromSheet() || {};
    var cFresh = /^#[0-9A-Fa-f]{6}$/.test(settings.AGE_COLOR_FRESH || "") ? settings.AGE_COLOR_FRESH : "#f0fdf4";
    var cWarn = /^#[0-9A-Fa-f]{6}$/.test(settings.AGE_COLOR_WARN || "") ? settings.AGE_COLOR_WARN : "#fef9c3";
    var cUrgent = /^#[0-9A-Fa-f]{6}$/.test(settings.AGE_COLOR_URGENT || "") ? settings.AGE_COLOR_URGENT : "#fee2e2";
    var range = sheet.getRange("A8:Q200");

    // Reset highlight clock to Column D (Days Done) whenever a job is Ready for Pickup; otherwise use Column C (Days Waiting)
    var effAge = 'IF(ISNUMBER($D8), $D8, $C8)';

    var ruleUrgent = SpreadsheetApp.newConditionalFormatRule()
      .whenFormulaSatisfied('=AND($A8<>"", $A8<>"No active jobs match the selected location filter.", ISNUMBER(' + effAge + '), ' + effAge + '>=VALUE(INDEX(\'App Settings\'!$B$2:$B$50, MATCH("AGE_URGENT_DAYS",\'App Settings\'!$A$2:$A$50,0))))')
      .setBackground(cUrgent)
      .setRanges([range])
      .build();

    var ruleWarn = SpreadsheetApp.newConditionalFormatRule()
      .whenFormulaSatisfied('=AND($A8<>"", $A8<>"No active jobs match the selected location filter.", ISNUMBER(' + effAge + '), ' + effAge + '>=VALUE(INDEX(\'App Settings\'!$B$2:$B$50, MATCH("AGE_WARN_DAYS",\'App Settings\'!$A$2:$A$50,0))))')
      .setBackground(cWarn)
      .setRanges([range])
      .build();

    var ruleFresh = SpreadsheetApp.newConditionalFormatRule()
      .whenFormulaSatisfied('=AND($A8<>"", $A8<>"No active jobs match the selected location filter.", ISNUMBER(' + effAge + '))')
      .setBackground(cFresh)
      .setRanges([range])
      .build();

    sheet.setConditionalFormatRules([ruleUrgent, ruleWarn, ruleFresh]);
  } catch (e) {}
}

function readLaborSkusFromSheet() {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var sheet = findSheetByNames(ss, ["Labor & Splice SKUs", "Labor SKUs", "Labor"]);
  if (!sheet) return null;
  var rows = sheet.getDataRange().getValues();
  var list = [];
  for (var i = 1; i < rows.length; i++) {
    var sku = String(rows[i][0] || "").trim();
    var desc = String(rows[i][1] || "").trim();
    var active = rows[i][7];
    if (!sku || !desc) continue;
    if (active === false || String(active).toUpperCase() === "FALSE") continue;
    var rawPrice = rows[i][3];
    var priceNum = (rawPrice !== "" && rawPrice !== null && !isNaN(Number(String(rawPrice).replace(/[^0-9.-]/g, ""))))
      ? Number(String(rawPrice).replace(/[^0-9.-]/g, "")) : 0;
    var isSpliceVal = rows[i][4] === true || String(rows[i][4]).toUpperCase() === "TRUE";
    list.push({
      sku: sku,
      desc: desc,
      category: String(rows[i][2] || "Rigging Labor").trim(),
      price: priceNum,
      isSplice: isSpliceVal,
      spliceType: isSpliceVal ? String(rows[i][5] || "BRAID_EYE").trim() : String(rows[i][5] || "").trim(),
      ruleNote: String(rows[i][6] || "").trim()
    });
  }
  return list.length > 0 ? list : null;
}

function readSkuCatalogFromSheet(includeUnpriced) {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var sheet = findSheetByNames(ss, ["SKU Catalog", "SKUs"]);
  if (!sheet) return [];
  var rows = sheet.getDataRange().getValues();
  var hasBuildType = skuSheetHasBuildTypeCol(rows);
  var out = [];
  for (var i = 1; i < rows.length; i++) {
    var sku = String(rows[i][0] || "").trim();
    if (!sku) continue;
    var desc = String(rows[i][1] || "").trim();
    var rawP = rows[i][2];
    var pNum = 0;
    if (rawP !== "" && rawP !== null && rawP !== undefined) {
      var parsed = parseFloat(String(rawP).replace(/[^0-9.-]/g, ""));
      if (!isNaN(parsed) && parsed > 0) pNum = parsed;
    }
    var buildType = hasBuildType ? String(rows[i][4] || "").trim() : "";
    var lastUpd = String((hasBuildType ? rows[i][5] : rows[i][4]) || "").trim();
    if (includeUnpriced || pNum > 0 || buildType !== "" || lastUpd !== "") {
      out.push(buildType ? [sku, desc, pNum, buildType] : [sku, desc, pNum]);
    }
  }
  return out;
}

function upsertSkusToSheet(skuItems) {
  var sheet = getOrCreateSkuSheet();
  var rows = sheet.getDataRange().getValues();
  var hasBuildType = skuSheetHasBuildTypeCol(rows);
  var colCount = hasBuildType ? 6 : 5;
  var rowMap = {};
  for (var i = 1; i < rows.length; i++) {
    var k = String(rows[i][0] || "").trim();
    if (k) rowMap[k] = i + 1;
  }
  var todayStr = Utilities.formatDate(new Date(), Session.getScriptTimeZone() || "America/Los_Angeles", "yyyy-MM-dd");
  var toAppend = [];

  for (var j = 0; j < skuItems.length; j++) {
    var it = skuItems[j];
    var sku = String(it.sku || "").trim();
    if (!sku) continue;
    var desc = String(it.desc || "").trim();
    var priceNum = (it.price !== undefined && it.price !== null && !isNaN(Number(it.price)) && Number(it.price) > 0)
      ? Number(it.price) : "";
    var cat = String(it.category || "Rigging Hardware").trim();
    var hasExplicitBt = (it.buildType !== undefined && it.buildType !== null);
    var incomingBt = hasExplicitBt ? String(it.buildType).trim() : "";

    if (rowMap[sku]) {
      var rIdx = rowMap[sku];
      var existingCat = String(rows[rIdx - 1][3] || "").trim();
      var existingBt = hasBuildType ? String(rows[rIdx - 1][4] || "").trim() : "";
      var finalBt = hasExplicitBt ? incomingBt : existingBt;
      var rowVals = hasBuildType
        ? [sku, desc || rows[rIdx - 1][1], priceNum, existingCat || cat, finalBt, todayStr]
        : [sku, desc || rows[rIdx - 1][1], priceNum, existingCat || cat, todayStr];
      sheet.getRange(rIdx, 1, 1, colCount).setValues([rowVals]);
      if (priceNum !== "") sheet.getRange(rIdx, 3).setNumberFormat("$#,##0.00");
    } else {
      var newRow = hasBuildType
        ? [sku, desc, priceNum, cat, incomingBt, todayStr]
        : [sku, desc, priceNum, cat, todayStr];
      toAppend.push(newRow);
      rowMap[sku] = rows.length + toAppend.length;
    }
  }

  if (toAppend.length > 0) {
    var startRow = sheet.getLastRow() + 1;
    var rng = sheet.getRange(startRow, 1, toAppend.length, colCount);
    sheet.getRange(startRow, 1, toAppend.length, 1).setNumberFormat("@");
    rng.setValues(toAppend);
    sheet.getRange(startRow, 3, toAppend.length, 1).setNumberFormat("$#,##0.00");
  }
  return skuItems.length;
}

function outputJsonOrJsonp(e, obj) {
  var jsonStr = JSON.stringify(obj);
  if (e && e.parameter && e.parameter.callback) {
    return ContentService.createTextOutput(e.parameter.callback + "(" + jsonStr + ");")
      .setMimeType(ContentService.MimeType.JAVASCRIPT);
  }
  return ContentService.createTextOutput(jsonStr).setMimeType(ContentService.MimeType.JSON);
}

function getManagerPinSheet() {
  var ss = PRIVATE_PIN_SHEET_ID ? SpreadsheetApp.openById(PRIVATE_PIN_SHEET_ID) : SpreadsheetApp.getActiveSpreadsheet();
  return findSheetByNames(ss, ["Manager PINs", "Manager Pins", "PINs"]);
}

function verifyManagerPin(rawPin) {
  var pin = String(rawPin || "").trim();
  if (!pin) return { ok: true, valid: false, error: "Please enter a Manager PIN." };
  var sheet = getManagerPinSheet();
  if (!sheet) {
    return { ok: true, valid: false, error: "No 'Manager PINs' tab found in spreadsheet." };
  }
  var rows = sheet.getDataRange().getValues();
  for (var i = 1; i < rows.length; i++) {
    var mgrName = String(rows[i][0] || "").trim();
    var storeCode = String(rows[i][1] || "").trim().replace(/^#/, "");
    var rowPin = String(rows[i][2] || "").trim();
    var active = rows[i][3];
    if (!rowPin) continue;
    if (active === false || String(active).toUpperCase() === "FALSE") continue;
    if (rowPin === pin) {
      var canAssignVal = rows[i].length > 5 ? rows[i][5] : false;
      var canDirectAssign = (canAssignVal === true || String(canAssignVal).toUpperCase() === "TRUE");
      return {
        ok: true,
        valid: true,
        managerName: mgrName || "Manager",
        storeNum: storeCode || "1299",
        canDirectAssign: canDirectAssign
      };
    }
  }
  return { ok: true, valid: false, error: "Invalid or inactive Manager PIN." };
}

function doGet(e) {
  var action = (e && e.parameter && e.parameter.action) ? String(e.parameter.action) : "jobs";

  if (action === "verify_pin") {
    return outputJsonOrJsonp(e, verifyManagerPin(e.parameter ? e.parameter.pin : ""));
  }

  if (action === "config") {
    return outputJsonOrJsonp(e, {
      ok: true,
      scriptVersion: SCRIPT_VERSION,
      locations: readLocationsFromSheet(),
      settings: readAppSettingsFromSheet(),
      laborSkus: readLaborSkusFromSheet(),
      skuCatalog: readSkuCatalogFromSheet(false),
      serverTime: new Date().toISOString()
    });
  }

  var sheet = getOrCreateMasterSheet();
  var rows = sheet.getDataRange().getValues();
  var jobs = [];
  for (var i = 1; i < rows.length; i++) {
    var rawJson = rows[i][23] || rows[i][20] || rows[i][8];
    if (rawJson) {
      try {
        var job = JSON.parse(rawJson);
        if (rows[i].length >= 24) {
          var sheetStatus = String(rows[i][5] || "").trim();
          var sheetCust = String(rows[i][6] || "").trim();
          var sheetSort = rows[i][22];
          var sheetPdf = String(rows[i][24] || "").trim();
          var changed = false;
          if (sheetStatus && sheetStatus !== job.status) {
            var lowNew = sheetStatus.toLowerCase();
            var lowOld = String(job.status || "").toLowerCase();
            job.status = sheetStatus;
            if (lowNew.indexOf("ready") !== -1 || lowNew.indexOf("pickup") !== -1) {
              if ((lowOld.indexOf("ready") === -1 && lowOld.indexOf("pickup") === -1) || !job.readyForPickupDate) {
                job.readyForPickupDate = Utilities.formatDate(new Date(), Session.getScriptTimeZone() || "America/Los_Angeles", "M/d/yyyy");
              }
            } else if (lowNew !== "completed") {
              job.readyForPickupDate = "";
            }
            changed = true;
          }
          if (sheetCust && sheetCust !== job.customerName) { job.customerName = sheetCust; changed = true; }
          if (sheetSort !== "" && sheetSort !== null && !isNaN(Number(sheetSort))) {
            job.sortOrder = Number(sheetSort);
          }
          if (sheetPdf && sheetPdf !== (job.pdfUrl || "")) { job.pdfUrl = sheetPdf; changed = true; }
          var hasItems = !!(job.lineItems && job.lineItems.length > 0);
          var resolvedMode = resolveJobModeForStatusGas(job.mode, job.status, hasItems);
          if (resolvedMode !== job.mode) {
            job.mode = resolvedMode;
            changed = true;
          }
          var expectedTypeLabel = formatJobTypeLabelGas(job);
          var sheetType = String(rows[i][4] || "").trim();
          if (sheetType !== expectedTypeLabel) {
            sheet.getRange(i + 1, 5).setValue(expectedTypeLabel);
          }
          if (changed) {
            job.updatedAt = new Date().toISOString();
            sheet.getRange(i + 1, 24).setValue(JSON.stringify(job));
          }
        }
        jobs.push(job);
      } catch (err) {}
    }
  }
  return outputJsonOrJsonp(e, {
    ok: true,
    scriptVersion: SCRIPT_VERSION,
    jobs: jobs,
    locations: readLocationsFromSheet(),
    settings: readAppSettingsFromSheet(),
    laborSkus: readLaborSkusFromSheet()
  });
}

function getDeletedJobIdMap() {
  var map = {};
  try {
    var raw = PropertiesService.getScriptProperties().getProperty("DELETED_JOB_IDS");
    if (raw) {
      var arr = JSON.parse(raw);
      if (Array.isArray(arr)) {
        for (var i = 0; i < arr.length; i++) {
          var k = String(arr[i] || "").trim();
          if (k) map[k] = true;
        }
      }
    }
  } catch (e) {}
  return map;
}

function recordDeletedJobId(jobId) {
  var cleanId = String(jobId || "").trim();
  if (!cleanId) return;
  try {
    var props = PropertiesService.getScriptProperties();
    var raw = props.getProperty("DELETED_JOB_IDS");
    var arr = raw ? JSON.parse(raw) : [];
    if (!Array.isArray(arr)) arr = [];
    if (arr.indexOf(cleanId) === -1) {
      arr.push(cleanId);
      if (arr.length > 400) arr = arr.slice(arr.length - 400);
      props.setProperty("DELETED_JOB_IDS", JSON.stringify(arr));
    }
  } catch (e) {}
}

function findFirstEmptyJobRow(rows) {
  // Scan Column A (Job ID) so formula spills in Col V/Z never push new jobs to row 980+
  for (var i = 1; i < rows.length; i++) {
    if (String(rows[i][0] || "").trim() === "") {
      return i + 1;
    }
  }
  return Math.max(2, rows.length + 1);
}

function doPost(e) {
  var lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try {
    var payload = JSON.parse(e.postData.contents);

    if (payload.action === "assignment_ack" && payload.jobId && payload.storeNum) {
      var ackSheet = getOrCreateMasterSheet();
      var ackRows = ackSheet.getDataRange().getValues();
      var ackIdx = -1;
      for (var ki = 1; ki < ackRows.length; ki++) {
        if (String(ackRows[ki][0] || "").trim() === String(payload.jobId).trim()) { ackIdx = ki + 1; break; }
      }
      if (ackIdx === -1) return ContentService.createTextOutput(JSON.stringify({ ok: false, error: "Job not found." })).setMimeType(ContentService.MimeType.JSON);
      var ackPdf = String(ackRows[ackIdx - 1][24] || "").trim();
      var ackJob = JSON.parse(ackRows[ackIdx - 1][23]);
      var stCode = String(payload.storeNum).trim().replace(/^#/, "");
      var nowStr = new Date().toISOString();
      if (ackJob.assignments && ackJob.assignments[stCode]) {
        ackJob.assignments[stCode].acknowledgedAt = nowStr;
        if (ackJob.assignments[stCode].status === "Assigned") ackJob.assignments[stCode].status = "In Queue";
      } else if (ackJob.assignment) {
        ackJob.assignment.acknowledgedAt = nowStr;
      }
      ackJob.updatedAt = nowStr;
      writeJobRowToMaster(ackSheet, ackIdx, ackJob, ackIdx - 1, getLaborSkuMap(), ackPdf);
      SpreadsheetApp.flush();
      return ContentService.createTextOutput(JSON.stringify({ ok: true, job: ackJob })).setMimeType(ContentService.MimeType.JSON);
    }

    if (payload.action === "split_update" && payload.jobId && payload.storeNum) {
      var spSheet = getOrCreateMasterSheet();
      var spRows = spSheet.getDataRange().getValues();
      var spIdx = -1;
      for (var si = 1; si < spRows.length; si++) {
        if (String(spRows[si][0] || "").trim() === String(payload.jobId).trim()) { spIdx = si + 1; break; }
      }
      if (spIdx === -1) return ContentService.createTextOutput(JSON.stringify({ ok: false, error: "Job not found." })).setMimeType(ContentService.MimeType.JSON);
      var spPdf = String(spRows[spIdx - 1][24] || "").trim();
      var spJob = JSON.parse(spRows[spIdx - 1][23]);
      var sCode = String(payload.storeNum).trim().replace(/^#/, "");
      if (spJob.assignments && spJob.assignments[sCode]) {
        if (payload.status) spJob.assignments[sCode].status = String(payload.status);
        if (payload.trackingNum !== undefined) spJob.assignments[sCode].trackingNum = String(payload.trackingNum).trim();
        if (payload.carrier !== undefined) spJob.assignments[sCode].carrier = String(payload.carrier).trim();
        if (payload.note !== undefined) spJob.assignments[sCode].completionNote = String(payload.note).trim();
        if (payload.status === "Completed") spJob.assignments[sCode].completedAt = new Date().toISOString();
      }
      spJob.updatedAt = new Date().toISOString();
      writeJobRowToMaster(spSheet, spIdx, spJob, spIdx - 1, getLaborSkuMap(), spPdf);
      SpreadsheetApp.flush();
      return ContentService.createTextOutput(JSON.stringify({ ok: true, job: spJob })).setMimeType(ContentService.MimeType.JSON);
    }

    if (payload.action === "verify_pin") {
      return ContentService.createTextOutput(JSON.stringify(verifyManagerPin(payload.pin))).setMimeType(ContentService.MimeType.JSON);
    }

    if (payload.action === "bid_respond" && payload.jobId && payload.storeNum) {
      var bidSheet = getOrCreateMasterSheet();
      var bidRows = bidSheet.getDataRange().getValues();
      var foundIdx = -1;
      for (var bi = 1; bi < bidRows.length; bi++) {
        if (String(bidRows[bi][0] || "").trim() === String(payload.jobId).trim()) {
          foundIdx = bi + 1;
          break;
        }
      }
      if (foundIdx === -1) {
        return ContentService.createTextOutput(JSON.stringify({ ok: false, error: "Job not found in Master Data." })).setMimeType(ContentService.MimeType.JSON);
      }
      var existingPdf = String(bidRows[foundIdx - 1][24] || "").trim();
      var jobObj = JSON.parse(bidRows[foundIdx - 1][23]);
      if (!jobObj.bid || jobObj.bid.status !== "OPEN") {
        return ContentService.createTextOutput(JSON.stringify({
          ok: false,
          alreadyClaimed: true,
          claimedBy: (jobObj.bid && jobObj.bid.awardedStore) ? jobObj.bid.awardedStore : jobObj.storeNum,
          error: "This job is no longer open for bid (already claimed or closed)."
        })).setMimeType(ContentService.MimeType.JSON);
      }
      var respStore = String(payload.storeNum).trim().replace(/^#/, "");
      var decision = String(payload.decision || "").toUpperCase();
      if (!jobObj.bid.responses) jobObj.bid.responses = {};
      jobObj.bid.responses[respStore] = {
        decision: decision,
        note: String(payload.note || "").trim(),
        respondedAt: new Date().toISOString()
      };
      var claimedNow = false;
      if (decision === "ACCEPT" && jobObj.bid.claimMode === "FIRST_COME") {
        jobObj.bid.status = "AWARDED";
        jobObj.bid.awardedStore = respStore;
        jobObj.bid.awardedAt = new Date().toISOString();
        jobObj.storeNum = respStore;
        if (payload.storeName) jobObj.storeName = payload.storeName;
        jobObj.status = "In Queue";
        jobObj.mode = "ORDER";
        if (!jobObj.transferToStore && jobObj.bid.originatingStore) {
          jobObj.transferToStore = jobObj.bid.originatingStore;
        }
        claimedNow = true;
      }
      jobObj.updatedAt = new Date().toISOString();
      writeJobRowToMaster(bidSheet, foundIdx, jobObj, foundIdx - 1, getLaborSkuMap(), existingPdf);
      SpreadsheetApp.flush();
      return ContentService.createTextOutput(JSON.stringify({
        ok: true,
        claimedNow: claimedNow,
        job: jobObj
      })).setMimeType(ContentService.MimeType.JSON);
    }

    if (payload.action === "bid_award" && payload.jobId && payload.awardStoreNum) {
      var pinCheck = verifyManagerPin(payload.pin);
      if (!pinCheck.valid) {
        return ContentService.createTextOutput(JSON.stringify({ ok: false, error: pinCheck.error || "Invalid Manager PIN." })).setMimeType(ContentService.MimeType.JSON);
      }
      var awSheet = getOrCreateMasterSheet();
      var awRows = awSheet.getDataRange().getValues();
      var awIdx = -1;
      for (var ai = 1; ai < awRows.length; ai++) {
        if (String(awRows[ai][0] || "").trim() === String(payload.jobId).trim()) {
          awIdx = ai + 1;
          break;
        }
      }
      if (awIdx === -1) {
        return ContentService.createTextOutput(JSON.stringify({ ok: false, error: "Job not found in Master Data." })).setMimeType(ContentService.MimeType.JSON);
      }
      var awPdf = String(awRows[awIdx - 1][24] || "").trim();
      var awJob = JSON.parse(awRows[awIdx - 1][23]);
      var winStore = String(payload.awardStoreNum).trim().replace(/^#/, "");
      if (!awJob.bid) awJob.bid = {};
      awJob.bid.status = "AWARDED";
      awJob.bid.awardedStore = winStore;
      awJob.bid.awardedBy = pinCheck.managerName;
      awJob.bid.awardedAt = new Date().toISOString();
      awJob.storeNum = winStore;
      if (payload.awardStoreName) awJob.storeName = payload.awardStoreName;
      awJob.status = "In Queue";
      awJob.mode = "ORDER";
      if (!awJob.transferToStore && awJob.bid.originatingStore) {
        awJob.transferToStore = awJob.bid.originatingStore;
      }
      awJob.updatedAt = new Date().toISOString();
      writeJobRowToMaster(awSheet, awIdx, awJob, awIdx - 1, getLaborSkuMap(), awPdf);
      SpreadsheetApp.flush();
      return ContentService.createTextOutput(JSON.stringify({ ok: true, job: awJob })).setMimeType(ContentService.MimeType.JSON);
    }

    if (payload.action === "update_settings" && payload.settings) {
      var updatedCount = updateAppSettingsInSheet(payload.settings);
      SpreadsheetApp.flush();
      return ContentService.createTextOutput(JSON.stringify({ ok: true, updated: updatedCount })).setMimeType(ContentService.MimeType.JSON);
    }
    if (payload.action === "upsert_sku" && payload.sku) {
      upsertSkusToSheet([payload]);
      SpreadsheetApp.flush();
      return ContentService.createTextOutput(JSON.stringify({ ok: true })).setMimeType(ContentService.MimeType.JSON);
    }
    if (payload.action === "bulk_upsert_skus" && payload.items && payload.items.length) {
      var n = upsertSkusToSheet(payload.items);
      SpreadsheetApp.flush();
      return ContentService.createTextOutput(JSON.stringify({ ok: true, count: n })).setMimeType(ContentService.MimeType.JSON);
    }

    var sheet = getOrCreateMasterSheet();
    var rows = sheet.getDataRange().getValues();

    if (payload.action === "reorder_jobs" && payload.order && payload.order.length) {
      var orderMap = {};
      for (var o = 0; o < payload.order.length; o++) {
        orderMap[String(payload.order[o].id)] = Number(payload.order[o].sortOrder);
      }
      for (var r = 1; r < rows.length; r++) {
        var idStr = String(rows[r][0] || "");
        if (orderMap[idStr] !== undefined) {
          sheet.getRange(r + 1, 23).setValue(orderMap[idStr]);
          try {
            var jObj = JSON.parse(rows[r][23]);
            jObj.sortOrder = orderMap[idStr];
            sheet.getRange(r + 1, 24).setValue(JSON.stringify(jObj));
          } catch (err) {}
        }
      }
      SpreadsheetApp.flush();
      return ContentService.createTextOutput(JSON.stringify({ ok: true })).setMimeType(ContentService.MimeType.JSON);
    }

    if (payload.action === "delete" && payload.jobId) {
      var delId = String(payload.jobId).trim();
      recordDeletedJobId(delId);
      for (var d = rows.length - 1; d >= 1; d--) {
        if (String(rows[d][0] || "").trim() === delId) sheet.deleteRow(d + 1);
      }
      SpreadsheetApp.flush();
      return ContentService.createTextOutput(JSON.stringify({ ok: true, deleted: delId })).setMimeType(ContentService.MimeType.JSON);
    }

    var job = payload.job;
    if (!job || !job.id) {
      return ContentService.createTextOutput(JSON.stringify({ ok: false, error: "Missing job or job.id" })).setMimeType(ContentService.MimeType.JSON);
    }

    // Block stale/unrefreshed devices from resurrecting a deleted job
    var cleanJobId = String(job.id).trim();
    if (getDeletedJobIdMap()[cleanJobId]) {
      return ContentService.createTextOutput(JSON.stringify({ ok: true, ignoredDeleted: true, jobId: cleanJobId })).setMimeType(ContentService.MimeType.JSON);
    }

    var laborMap = getLaborSkuMap();
    var targetRowIndex = -1;
    var existingPdfUrl = "";
    for (var i = 1; i < rows.length; i++) {
      if (String(rows[i][0] || "").trim() === String(job.id).trim()) {
        targetRowIndex = i + 1;
        existingPdfUrl = String(rows[i][24] || "").trim();
        break;
      }
    }
    if (targetRowIndex === -1) {
      targetRowIndex = findFirstEmptyJobRow(rows);
    }

    // If the app sent a finished Bill PDF, save it to Google Drive and link it in Column Y!
    var savedPdfUrl = existingPdfUrl;
    if (payload.pdfBase64) {
      try {
        savedPdfUrl = saveJobBillPdfToDrive(job, payload.pdfBase64, payload.pdfFileName);
        if (savedPdfUrl) job.pdfUrl = savedPdfUrl;
      } catch (pdfErr) {
        return ContentService.createTextOutput(JSON.stringify({ ok: false, error: "PDF Drive Save Error: " + pdfErr.message })).setMimeType(ContentService.MimeType.JSON);
      }
    }

    writeJobRowToMaster(sheet, targetRowIndex, job, targetRowIndex - 1, laborMap, savedPdfUrl);
    SpreadsheetApp.flush();

    return ContentService.createTextOutput(JSON.stringify({
      ok: true,
      rowIndex: targetRowIndex,
      pdfUrl: job.pdfUrl || savedPdfUrl || ""
    })).setMimeType(ContentService.MimeType.JSON);
  } finally {
    lock.releaseLock();
  }
}

  return {
    version: SCRIPT_VERSION,
    doGet: doGet,
    doPost: doPost,
    onOpen: onOpen,
    applyAgeConditionalFormattingToCurrentJobs: applyAgeConditionalFormattingToCurrentJobs
  };
})();
