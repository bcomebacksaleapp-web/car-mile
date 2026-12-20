// Car Mile service worker — v126
// App files: network-first (always the newest version when online, cached copy only as an offline fallback).
// CDN libraries / fonts: cache-first. Map library pictures: cache-first in a persistent cache (carmile-maplib).
const V = 'carmile-v126', LIB = 'carmile-maplib';
const FILES = ['./', 'index.html', 'classic.css', 'modern.css', 'app.js', 'db.js', 'sync.js', 'xlsx-builder.js', 'xlsx-builder-original.js', 'template.js', 'template-original.js', 'seed-places.js', 'map-library.js', 'firebase-config.js', 'manifest.json', 'icon-192.png'];

self.addEventListener('install', e => {
  // precache straight from the network (cache:'reload'), never from the browser's HTTP cache — that was serving stale copies
  e.waitUntil(caches.open(V).then(c => Promise.all(FILES.map(f => fetch(f, { cache: 'reload' }).then(r => (r.ok ? c.put(f, r) : null)).catch(() => null)))));
  self.skipWaiting();
});
self.addEventListener('activate', e => {
  e.waitUntil(caches.keys().then(k => Promise.all(k.filter(x => x !== V && x !== LIB).map(x => caches.delete(x)))));
  self.clients.claim();
});
self.addEventListener('fetch', e => {
  const u = e.request.url;
  if (e.request.method !== 'GET') return;
  if (u.includes('/map-library/')) {                                              // รูปคลังแผนที่: cache-first ในแคชถาวร (ไม่ล้างเมื่ออัปเดตแอป) — เน็ตช้า/ออฟไลน์ก็ขึ้นทันที
    e.respondWith(caches.open(LIB).then(c => c.match(e.request.url).then(r => r || fetch(e.request).then(res => { if (res.ok) c.put(e.request.url, res.clone()); return res; }))));
    return;
  }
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
