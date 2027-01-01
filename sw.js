// Keeps a copy of the app's own files on the phone so it opens without internet.
// Entries are never handled here. Raise VERSION whenever any app file changes.
const VERSION = 'seizure-log-files-2';
const FILES = ['./', 'index.html', 'style.css', 'logic.js', 'app.js', 'manifest.webmanifest', 'icon-180.png', 'icon-192.png', 'icon-512.png'];

self.addEventListener('install', (ev) => {
  ev.waitUntil(caches.open(VERSION).then((c) => c.addAll(FILES.map((f) => new Request(f, { cache: 'reload' })))).then(() => self.skipWaiting())); // use the new version from the next time the app opens
});
self.addEventListener('activate', (ev) => {
  ev.waitUntil((async () => {
    for (const k of await caches.keys()) if (k.startsWith('seizure-log-files-') && k !== VERSION) await caches.delete(k);
    await self.clients.claim();
  })());
});
self.addEventListener('fetch', (ev) => {
  if (ev.request.method !== 'GET' || !ev.request.url.startsWith(self.registration.scope)) return;
  ev.respondWith((async () => {
    const cache = await caches.open(VERSION);
    const hit = await cache.match(ev.request.mode === 'navigate' ? 'index.html' : ev.request, { ignoreSearch: true });
    return hit || fetch(ev.request);
  })());
});
