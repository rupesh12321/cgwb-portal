// Service Worker for CGWB Field Data Portal (Online + Offline Page Support)
importScripts('https://storage.googleapis.com/workbox-cdn/releases/5.1.2/workbox-sw.js');

const CACHE = "cgwb-portal-v2";
const offlineFallbackPage = "/offline.html";

const PRECACHE_URLS = [
  "/login.html",
  "/user.html",
  "/admin.html",
  "/offline.html",
  "/manifest.json",
  "/CGWB.logo.jpg",
  "/cgwb-icon-192.png",
  "/cgwb-icon-512.png"
];

self.addEventListener("message", (event) => {
  if (event.data && event.data.type === "SKIP_WAITING") {
    self.skipWaiting();
  }
});

self.addEventListener("install", (event) => {
  event.waitUntil(
    caches.open(CACHE)
      .then((cache) => cache.addAll(PRECACHE_URLS))
      .then(() => self.skipWaiting())
  );
});

self.addEventListener("activate", (event) => {
  event.waitUntil(
    caches.keys().then((keys) =>
      Promise.all(keys.filter((k) => k !== CACHE).map((k) => caches.delete(k)))
    ).then(() => self.clients.claim())
  );
});

if (workbox.navigationPreload.isSupported()) {
  workbox.navigationPreload.enable();
}

self.addEventListener("fetch", (event) => {
  const req = event.request;
  if (req.method !== "GET") return;

  const url = new URL(req.url);
  if (url.origin !== self.location.origin) return;

  if (url.pathname.startsWith("/api/") || url.pathname === "/logout") return;

  if (req.mode === "navigate") {
    event.respondWith((async () => {
      try {
        const preloadResp = await event.preloadResponse;
        if (preloadResp) {
          const cache = await caches.open(CACHE);
          cache.put(req, preloadResp.clone());
          return preloadResp;
        }

        const networkResp = await fetch(req);
        const cache = await caches.open(CACHE);
        cache.put(req, networkResp.clone());
        return networkResp;
      } catch (err) {
        const cache = await caches.open(CACHE);
        const cachedExact = await cache.match(req) || await cache.match(url.pathname);
        if (cachedExact) return cachedExact;

        const fallback = await cache.match(offlineFallbackPage);
        return fallback || Response.error();
      }
    })());
    return;
  }

  event.respondWith((async () => {
    const cache = await caches.open(CACHE);
    const cached = await cache.match(req);
    if (cached) return cached;

    try {
      const resp = await fetch(req);
      if (resp && resp.ok) {
        cache.put(req, resp.clone());
      }
      return resp;
    } catch (err) {
      return Response.error();
    }
  })());
});
