/* E.C.THOEURN-Q-FORMAT v37 — Offline-First & Auto-Sync Service Worker */
const PWA_VERSION = 37;
const CACHE_NAME = "ecthoeurn-pwa-v37";

const CORE_ASSETS = [
  "./",
  "./index.html",
  "./app.css?v=37",
  "./app.js?v=37",
  "./docx_bridge.js?v=37",
  "./manifest.webmanifest",
  "./icons/apple-touch-icon.png",
  "./icons/icon-192.png",
  "./icons/icon-512.png",
  "./icons/icon-maskable-512.png",
  "../assets/logo-word.svg",
  "../assets/logo-powerpoint.svg",
  "../assets/logo-excel.svg",
  "../assets/logo-apple.svg",
  "../assets/logo-android.svg",
  "../assets/logo-coverbook.svg",
  "../mac/assets/icon-80.png",
  "../mac/assets/wu_logo.png",
  "../mac/math_omml.js?v=37",
  "../mac/ooxml_tools.js?v=37",
  "../mac/chart_editor.js?v=37",
  "../mac/kbach_textures.js?v=37",
  "../mac/ume_logos.js?v=37",
  "../mac/khmer_templates.js?v=37",
  "../mac/auto_slide_mac.js?v=37",
  "../mac/visual_catalog.js?v=37"
];

self.addEventListener("install", (event) => {
  event.waitUntil(
    caches.open(CACHE_NAME).then((cache) =>
      Promise.allSettled(
        CORE_ASSETS.map((url) =>
          cache.add(new Request(url, { cache: "reload" })).catch(() => null)
        )
      )
    ).then(() => self.skipWaiting())
  );
});

self.addEventListener("activate", (event) => {
  event.waitUntil(
    caches.keys().then((keys) =>
      Promise.all(
        keys
          .filter((k) => k.startsWith("ecthoeurn-pwa-") && k !== CACHE_NAME)
          .map((k) => caches.delete(k))
      )
    ).then(() => self.clients.claim())
  );
});

self.addEventListener("message", (event) => {
  if (event.data && event.data.type === "SKIP_WAITING") {
    self.skipWaiting();
  }
});

self.addEventListener("fetch", (event) => {
  const req = event.request;
  if (req.method !== "GET") return;
  const url = new URL(req.url);
  if (url.origin !== self.location.origin) return;

  // Always network-first for version.json so auto-update check is always fresh
  if (url.pathname.endsWith("/version.json")) {
    event.respondWith(
      fetch(req, { cache: "no-store" })
        .then((res) => {
          const clone = res.clone();
          caches.open(CACHE_NAME).then((c) => c.put(req, clone)).catch(() => {});
          return res;
        })
        .catch(() => caches.match(req))
    );
    return;
  }

  // Navigation requests: network-first with instant offline fallback to cached ./index.html
  if (req.mode === "navigate") {
    event.respondWith(
      fetch(req)
        .then((res) => {
          if (res && res.ok) {
            const clone = res.clone();
            caches.open(CACHE_NAME).then((c) => c.put("./index.html", clone)).catch(() => {});
          }
          return res;
        })
        .catch(() => caches.match("./index.html"))
    );
    return;
  }

  // Static app/engine assets: cache-first + background refresh (Stale-While-Revalidate)
  event.respondWith(
    caches.match(req).then((cached) => {
      const netFetch = fetch(req)
        .then((res) => {
          if (res && res.ok) {
            const clone = res.clone();
            caches.open(CACHE_NAME).then((c) => c.put(req, clone)).catch(() => {});
          }
          return res;
        })
        .catch(() => cached);
      return cached || netFetch;
    })
  );
});
