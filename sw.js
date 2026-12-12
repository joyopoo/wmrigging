// West Marine Rigging Service — Lightweight Network-First Service Worker
// Enables full-screen PWA installation while always fetching the latest version from Cloudflare/GitHub.
self.addEventListener("install", (event) => {
  self.skipWaiting();
});

self.addEventListener("activate", (event) => {
  event.waitUntil(self.clients.claim());
});

self.addEventListener("fetch", (event) => {
  event.respondWith(fetch(event.request));
});
