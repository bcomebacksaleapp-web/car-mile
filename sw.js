// Car Mile service worker — v123
// App files: network-first (always the newest version when online, cached copy only as an offline fallback).
// CDN libraries / fonts: cache-first. Map library pictures: never intercepted.
const V = 'carmile-v123';
const FILES = ['./', 'index.html', 'classic.css', 'modern.css', 'app.js', 'db.js', 'sync.js', 'xlsx-builder.js', 'xlsx-builder-original.js', 'template.js', 'template-original.js', 'seed-places.js', 'map-library.js', 'firebase-config.js', 'manifest.json', 'icon-192.png'];

self.addEventListener('install', e => {
  // precache straight from the network (cache:'reload'), never from the browser's HTTP cache — that was serving stale copies
  e.waitUntil(caches.open(V).then(c => Promise.all(FILES.map(f => fetch(f, { cache: 'reload' }).then(r => (r.ok ? c.put(f, r) : null)).catch(() => null)))));
  self.skipWaiting();
});
self.addEventListener('activate', e => {
  e.waitUntil(caches.keys().then(k => Promise.all(k.filter(x => x !== V).map(x => caches.delete(x)))));
  self.clients.claim();
});
self.addEventListener('fetch', e => {
  const u = e.request.url;
  if (e.request.method !== 'GET' || u.includes('/map-library/')) return;
  if (u.startsWith(self.location.origin)) {
    e.respondWith(fetch(u, { cache: 'no-cache', credentials: 'same-origin' }).then(res => {
      if (res.ok) { const cp = res.clone(); caches.open(V).then(c => c.put(e.request, cp)); }
      return res;
    }).catch(() => caches.match(e.request, { ignoreSearch: true })));
    return;
  }
  if (u.includes('cdnjs') || u.includes('fonts.g')) {
    e.respondWith(caches.match(e.request).then(r => r || fetch(e.request).then(res => {
      if (res.ok) { const cp = res.clone(); caches.open(V).then(c => c.put(e.request, cp)); }
      return res;
    })));
  }
});
