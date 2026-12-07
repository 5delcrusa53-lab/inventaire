/* StockScan — service worker facultatif (hors-ligne). Place ce fichier à côté du .html sur le serveur https. */
const CACHE = 'stockscan-v1';
self.addEventListener('install', (e) => self.skipWaiting());
self.addEventListener('activate', (e) => e.waitUntil(self.clients.claim()));
self.addEventListener('fetch', (e) => {
  const req = e.request;
  if (req.method !== 'GET' || new URL(req.url).origin !== location.origin) return;
  // réseau d'abord, copie en cache ; sans réseau : la dernière version en cache
  e.respondWith(fetch(req).then((res) => {
    const copy = res.clone();
    caches.open(CACHE).then((c) => c.put(req, copy)).catch(() => {});
    return res;
  }).catch(() => caches.match(req, { ignoreSearch: true })));
});
