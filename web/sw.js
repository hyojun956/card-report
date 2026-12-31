// 인터넷이 되면 늘 새 파일을, 안 되면 마지막에 받은 파일을 쓴다
const FILES = ['./', 'app.js', 'xlsx.core.min.js', 'manifest.webmanifest', 'icon-192.png', 'icon-512.png', '../common.js', '../sync.js', '../분류규칙.csv'];
self.addEventListener('install', (e) => { self.skipWaiting(); e.waitUntil(caches.open('card').then((c) => c.addAll(FILES))); });
self.addEventListener('activate', (e) => e.waitUntil(clients.claim()));
self.addEventListener('fetch', (e) => { if (e.request.method !== 'GET' || new URL(e.request.url).origin !== location.origin) return; e.respondWith(fetch(e.request).then((r) => { if (r.ok) { const copy = r.clone(); e.waitUntil(caches.open('card').then((c) => c.put(e.request, copy))); } return r; }).catch(async () => (await caches.match(e.request, { ignoreSearch: true })) || Response.error())); });
