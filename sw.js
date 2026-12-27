// Caches the app so it opens and works with no signal in the pit.
const CACHE = 'shift-report-v11';
const FILES = ['./', 'index.html', 'styles.css', 'app.js', 'export.js', 'setup-io.js', 'vendor/exceljs.min.js', 'manifest.webmanifest', 'icon.svg'];
self.addEventListener('install', e => { e.waitUntil(caches.open(CACHE).then(c => c.addAll(FILES))); self.skipWaiting(); });
self.addEventListener('activate', e => { e.waitUntil(caches.keys().then(keys => Promise.all(keys.filter(k => k !== CACHE).map(k => caches.delete(k))))); self.clients.claim(); });
self.addEventListener('fetch', e => {
  if (e.request.method !== 'GET') return;
  // network first so updates arrive, cache when offline
  const same = new URL(e.request.url).origin === location.origin;
  // same-site files skip the browser's own cache, so an update shows on the next load
  e.respondWith(fetch(same ? new Request(e.request.url, { cache: 'no-cache' }) : e.request).then(r => { if (r.ok && new URL(e.request.url).origin === location.origin) { const copy = r.clone(); caches.open(CACHE).then(c => c.put(e.request, copy)); } return r; }).catch(() => caches.match(e.request, { ignoreSearch: true })));
});
