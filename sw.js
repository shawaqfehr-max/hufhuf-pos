// Keeps the app working with no internet: the app files are cached on first visit.
// Bump VERSION whenever any app file changes so phones pick up the update.
const VERSION = 'hufhuf-v27';
const FILES = ['./', 'index.html', 'styles.css', 'app.js', 'db.js', 'seed.js', 'manifest.webmanifest', 'icon.svg', 'sync.js', 'search.js', 'xlsx.js', 'vendor/zxing.min.js'];

self.addEventListener('install', e => {
  e.waitUntil(caches.open(VERSION).then(c => c.addAll(FILES)).then(() => self.skipWaiting()));
});

self.addEventListener('activate', e => {
  e.waitUntil(caches.keys()
    .then(keys => Promise.all(keys.filter(k => k !== VERSION).map(k => caches.delete(k))))
    .then(() => self.clients.claim()));
});

// Network first so updates arrive when online; cache when offline.
self.addEventListener('fetch', e => {
  if (e.request.method !== 'GET' || new URL(e.request.url).origin !== location.origin) return;
  e.respondWith(
    fetch(e.request)
      .then(res => {
        const copy = res.clone();
        caches.open(VERSION).then(c => c.put(e.request, copy));
        return res;
      })
      .catch(() => caches.match(e.request, { ignoreSearch: true }).then(r => r || caches.match('index.html')))
  );
});
