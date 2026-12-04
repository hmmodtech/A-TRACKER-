/* A-Tracker Service Worker — Offline Shell & Satellite Tile Caching */
const CACHE_NAME = 'a-tracker-shell-v1.0.0';
const TILE_CACHE = 'a-tracker-tiles-v1';
const CORE_ASSETS = [
  './',
  './index.html',
  './styles.css',
  './config.js',
  './map.js',
  './app.js',
  './manifest.json'
];

self.addEventListener('install', (event) => {
  event.waitUntil(
    caches.open(CACHE_NAME).then((cache) => cache.addAll(CORE_ASSETS)).then(() => self.skipWaiting())
  );
});

self.addEventListener('activate', (event) => {
  event.waitUntil(
    caches.keys().then((keys) =>
      Promise.all(keys.filter((k) => k !== CACHE_NAME && k !== TILE_CACHE).map((k) => caches.delete(k)))
    ).then(() => self.clients.claim())
  );
});

self.addEventListener('fetch', (event) => {
  const req = event.request;
  if (req.method !== 'GET') return;

  const url = req.url;
  // Never cache Google Apps Script API responses
  if (url.includes('script.google.com') || url.includes('script.googleusercontent.com')) return;

  // Cache map tiles (Esri / Carto) with Cache-First strategy for offline field use
  if (url.includes('arcgisonline.com') || url.includes('basemaps.cartocdn.com')) {
    event.respondWith(
      caches.open(TILE_CACHE).then((cache) =>
        cache.match(req).then((cached) => {
          if (cached) return cached;
          return fetch(req).then((resp) => {
            if (resp && resp.ok) cache.put(req, resp.clone());
            return resp;
          }).catch(() => cached);
        })
      )
    );
    return;
  }

  // Network-first with cache fallback for core app files & CDNs
  event.respondWith(
    fetch(req).then((resp) => {
      if (resp && resp.ok && (url.startsWith(self.location.origin) || url.includes('unpkg.com') || url.includes('cdnjs.cloudflare.com') || url.includes('cdn.jsdelivr.net'))) {
        const clone = resp.clone();
        caches.open(CACHE_NAME).then((cache) => cache.put(req, clone));
      }
      return resp;
    }).catch(() => caches.match(req))
  );
});
