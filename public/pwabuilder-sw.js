// Service Worker for CGWB Field Data Portal (Online + Offline Page Support)
const CACHE = "cgwb-portal-v2026-12-23";
const offlineFallbackPage = "/offline.html";

const PRECACHE_URLS = [
  "/",
  "/login.html",
  "/user",
  "/admin",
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
    caches.keys()
      .then((keys) => Promise.all(keys.filter((k) => k !== CACHE).map((k) => caches.delete(k))))
      .then(() => self.clients.claim())
  );
});

self.addEventListener("fetch", (event) => {
  const req = event.request;
  if (req.method !== "GET") return;

  const url = new URL(req.url);
  if (url.origin !== self.location.origin) return;
  if (url.pathname.startsWith("/api/") || url.pathname === "/logout") return;

  // HTML pages: Network-first so new UI always updates, offline falls back to cache
  if (req.mode === "navigate" || req.headers.get("accept")?.includes("text/html")) {
    event.respondWith((async () => {
      const cache = await caches.open(CACHE);
      try {
        const networkResp = await fetch(req);
        if (networkResp && networkResp.ok) {
          cache.put(req, networkResp.clone());
          cache.put(url.pathname, networkResp.clone());
        }
        return networkResp;
      } catch (err) {
        const cachedExact =
          (await cache.match(req)) ||
          (await cache.match(url.pathname)) ||
          (await cache.match(`${url.pathname}.html`));
        if (cachedExact) return cachedExact;

        const fallback = await cache.match(offlineFallbackPage);
        return fallback || Response.error();
      }
    })());
    return;
  }

  // Static assets: Stale-while-revalidate (fast + auto-updates in background)
  event.respondWith((async () => {
    const cache = await caches.open(CACHE);
    const cached = await cache.match(req);

    const networkFetch = fetch(req)
      .then((resp) => {
        if (resp && resp.ok) {
          cache.put(req, resp.clone());
        }
        return resp;
      })
      .catch(() => cached);

    return cached || networkFetch || Response.error();
  })());
});
