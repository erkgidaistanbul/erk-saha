const CACHE = 'erk-saha-v13';
const FILES = ['./', './index.html', './manifest.json', './xlsx.mini.min.js',
  './icon-192.png', './icon-512.png', './apple-touch-icon.png', './hedef-listesi.xlsx', './fiyat-listesi.xlsx', './veri.json'];

self.addEventListener('install', e => {
  e.waitUntil(caches.open(CACHE).then(c => c.addAll(FILES)).then(() => self.skipWaiting()));
});
self.addEventListener('activate', e => {
  e.waitUntil(caches.keys().then(keys => Promise.all(
    keys.filter(k => k !== CACHE).map(k => caches.delete(k)))).then(() => self.clients.claim()));
});
// Önce ağ, yoksa önbellek: güncellemeler internet varken gelir, sahada çevrimdışı da çalışır.
self.addEventListener('fetch', e => {
  if (e.request.method !== 'GET' || new URL(e.request.url).origin !== self.location.origin) return;
  e.respondWith(
    fetch(e.request).then(r => {
      const copy = r.clone();
      caches.open(CACHE).then(c => c.put(e.request, copy));
      return r;
    }).catch(() => caches.match(e.request, { ignoreSearch: true }))
  );
});
