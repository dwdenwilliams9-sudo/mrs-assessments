/* MRS Assessments – offline shell. Pages and settings are always fetched fresh when online (network first);
   badges and icons are cached. Test answers and results are never cached here – they go to the Google Sheet. */
const CACHE = 'mrs-tests-v5';
const SHELL = ['./', 'index.html', 'config.js', 'manifest.webmanifest', 'assets/mrs-badge.png', 'assets/sfr-badge.png', 'assets/icon-192.png'];
self.addEventListener('install', e => { e.waitUntil(caches.open(CACHE).then(c => c.addAll(SHELL)).then(() => self.skipWaiting())); });
self.addEventListener('activate', e => {
  e.waitUntil(caches.keys().then(ks => Promise.all(ks.filter(k => k !== CACHE).map(k => caches.delete(k)))).then(() => self.clients.claim()));
});
self.addEventListener('fetch', e => {
  const u = new URL(e.request.url);
  if (e.request.method !== 'GET' || u.origin !== location.origin) return;
  if (u.pathname.includes('/assets/')) {
    e.respondWith(caches.match(e.request).then(r => r || fetch(e.request).then(res => { const c = res.clone(); caches.open(CACHE).then(x => x.put(e.request, c)); return res; })));
  } else {
    /* pages and settings: always the latest version from the server (no browser cache), stored copy only when offline */
    e.respondWith(fetch(e.request, { cache: 'no-store' }).then(res => { const c = res.clone(); caches.open(CACHE).then(x => x.put(e.request, c)); return res; }).catch(() => caches.match(e.request).then(r => r || caches.match('index.html'))));
  }
});
