const CACHE_NAME = "bie-v30-icono-bie";
const ASSETS = [
  "./",
  "./index.html",
  "./styles.css",
  "./app.js",
  "./send-online.js",
  "./seed-data.js",
  "./manifest.webmanifest",
  "./icon-bie.svg",
  "./exceljs.min.js",
  "./checklist-bie.xlsx"
];

self.addEventListener("install", (event) => {
  event.waitUntil(caches.open(CACHE_NAME).then((cache) => cache.addAll(ASSETS)));
  self.skipWaiting();
});

self.addEventListener("activate", (event) => {
  event.waitUntil(
    caches.keys().then((keys) =>
      Promise.all(keys.filter((key) => /^bie-v\d+-/.test(key) && key !== CACHE_NAME).map((key) => caches.delete(key)))
    )
  );
  self.clients.claim();
});

self.addEventListener("fetch", (event) => {
  if (event.request.method !== "GET" || !event.request.url.startsWith(self.registration.scope)) return;
  event.respondWith(
    fetch(event.request).catch(() => caches.match(event.request))
  );
});
