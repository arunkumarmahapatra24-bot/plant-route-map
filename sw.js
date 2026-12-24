/* Plant Route Navigator — offline support.
   Pages and the map open without signal; when online, the newest version is fetched in the background
   and used the next time the app opens. Live service calls (Google Apps Script) are never cached. */
const CACHE = 'prn-v39';
const ASSETS = ['./', './index.html', './manifest.webmanifest', './icon-192.png', './icon-512.png',
  'https://cdnjs.cloudflare.com/ajax/libs/qrcodejs/1.0.0/qrcode.min.js'];
self.addEventListener('install', e => {
  e.waitUntil(caches.open(CACHE).then(c => Promise.all(ASSETS.map(u => c.add(u).catch(() => {})))));
  self.skipWaiting();
});
self.addEventListener('activate', e => {
  e.waitUntil(caches.keys().then(ks => Promise.all(ks.filter(k => k !== CACHE).map(k => caches.delete(k)))).then(() => self.clients.claim()));
});
self.addEventListener('fetch', e => {
  const req = e.request, url = new URL(req.url);
  if (req.method !== 'GET' || /script\.google(usercontent)?\.com$/.test(url.hostname) || url.pathname.endsWith('/live.json')) return;
  const same = url.origin === self.location.origin;
  e.respondWith(caches.open(CACHE).then(async c => {
    const hit = await c.match(req, { ignoreSearch: same }) || (req.mode === 'navigate' ? await c.match('./') : null);
    const net = fetch(req).then(r => { if (r && r.ok && (same || r.type === 'cors')) c.put(same ? new Request(url.origin + url.pathname) : req, r.clone()); return r; }).catch(() => hit);
    return hit || net;
  }));
});
