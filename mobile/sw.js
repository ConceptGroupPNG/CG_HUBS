// Concept Time — minimal app-shell service worker.
// Only caches this app's own files (and the shared CG HUBS core it needs) (so it opens instantly and is
// installable). Never touches Microsoft Graph or the Microsoft sign-in
// pages — those always go straight to the network.
// Bump this version string any time index.html (or any other shell file)
// changes — that's what makes the browser notice this file differs, install
// the new service worker, and evict the old cached copy. Without a bump,
// phones that already visited keep serving the stale cached index.html
// indefinitely, even after the repo itself is updated.
const CACHE_NAME = "cg-hubs-mobile-v2";
const SHELL_FILES = [
  "./",
  "./index.html",
  "./manifest.json",
  "./logo.png",
  "./background.png",
  "./icons/icon-192.png",
  "./icons/icon-512.png",
  "./icons/icon-512-maskable.png",
  "./icons/apple-touch-icon.png",
  "../shared/msal-browser-3.28.1.min.js",
  "../shared/cg-config.js",
  "../shared/cg-core.js",
];

self.addEventListener("install", (event) => {
  event.waitUntil(
    caches.open(CACHE_NAME).then((cache) =>
      // Fetch each shell file independently (not cache.addAll, which is
      // all-or-nothing) so one bad/missing file can't silently fail the
      // whole update and strand everyone on the previous cached version.
      Promise.allSettled(
        SHELL_FILES.map((file) =>
          cache.add(file).catch((err) => console.warn("Shell file failed to cache:", file, err))
        )
      )
    ).then(() => self.skipWaiting())
  );
});

self.addEventListener("activate", (event) => {
  event.waitUntil(
    caches.keys().then((names) =>
      Promise.all(names.filter((n) => n !== CACHE_NAME).map((n) => caches.delete(n)))
    ).then(() => self.clients.claim())
  );
});

self.addEventListener("fetch", (event) => {
  const req = event.request;
  if (req.method !== "GET") return; // don't intercept POST/PATCH to Graph
  const url = new URL(req.url);
  if (url.origin !== self.location.origin) return; // never intercept Graph/login/CDN

  event.respondWith(
    caches.match(req).then((cached) => {
      const network = fetch(req)
        .then((res) => {
          if (res && res.ok) caches.open(CACHE_NAME).then((c) => c.put(req, res.clone()));
          return res;
        })
        .catch(() => cached);
      return cached || network;
    })
  );
});
