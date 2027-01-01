// Keeps the app working with no internet: the app files are cached on first visit.
// Bump VERSION whenever any app file changes so phones pick up the update.
const VERSION = 'hufhuf-v46';
const FILES = ['./', 'index.html', 'styles.css', 'app.js', 'db.js', 'seed.js', 'manifest.webmanifest', 'icon.svg', 'icon-180.png', 'icon-512.png', 'sync.js', 'search.js', 'xlsx.js', 'vendor/zxing.min.js'];

self.addEventListener('install', e => {
  e.waitUntil(caches.open(VERSION).then(c => c.addAll(FILES.map(f => new Request(f, { cache: 'reload' })))).then(() => self.skipWaiting()));
});

self.addEventListener('activate', e => {
  e.waitUntil(caches.keys()
    .then(keys => Promise.all(keys.filter(k => k !== VERSION).map(k => caches.delete(k))))
    .then(() => self.clients.claim()));
});

// Network first so updates arrive when online; the saved copy when offline or when the signal is too weak to answer.
self.addEventListener('fetch', e => {
  if (e.request.method !== 'GET' || new URL(e.request.url).origin !== location.origin) return;
  const saved = () => caches.match(e.request, { ignoreSearch: true });
  const net = fetch(e.request, { cache: 'no-cache' }).then(res => {
    if (res.ok) { const copy = res.clone(); caches.open(VERSION).then(c => c.put(e.request, copy)); }
    return res;
  });
  const slow = new Promise(r => setTimeout(r, 5000)).then(saved).then(r => r || net);
  e.respondWith(Promise.race([net, slow]).catch(() => saved().then(r => r || caches.match('index.html'))));
});
