// Simple offline-first service worker.
const CACHE = 'coaching-v1';
const CORE = ['/static/css/style.css', '/manifest.webmanifest',
              '/static/icons/icon-192.png', '/static/icons/icon-512.png'];

self.addEventListener('install', e => {
  e.waitUntil(caches.open(CACHE).then(c => c.addAll(CORE)).then(() => self.skipWaiting()));
});
self.addEventListener('activate', e => {
  e.waitUntil(caches.keys().then(keys => Promise.all(keys.filter(k => k !== CACHE).map(k => caches.delete(k)))).then(() => self.clients.claim()));
});
self.addEventListener('fetch', e => {
  const req = e.request;
  if (req.method !== 'GET') return;
  // Network-first for HTML/dynamic; cache fallback when offline.
  if (req.headers.get('accept') && req.headers.get('accept').includes('text/html')) {
    e.respondWith(fetch(req).then(r => { const copy = r.clone(); caches.open(CACHE).then(c => c.put(req, copy)); return r; }).catch(() => caches.match(req).then(r => r || caches.match('/'))));
    return;
  }
  // Cache-first for static assets.
  e.respondWith(caches.match(req).then(r => r || fetch(req).then(res => {
    if (res.ok && (req.url.includes('/static/') || req.url.includes('cdn.jsdelivr.net'))) {
      const copy = res.clone(); caches.open(CACHE).then(c => c.put(req, copy));
    }
    return res;
  }).catch(() => caches.match(req))));
});
