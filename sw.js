/* Always asks for the newest page first. The saved copy is only for when there is no connection. */
const SAVED = 'expenses';
self.addEventListener('install', ev => { self.skipWaiting(); ev.waitUntil(caches.open(SAVED).then(c => c.addAll(['./', 'manifest.webmanifest', 'icon-192.png']))); });
self.addEventListener('activate', ev => ev.waitUntil(self.clients.claim()));
self.addEventListener('fetch', ev => {
  const q = ev.request;
  if (q.method !== 'GET' || new URL(q.url).origin !== location.origin) return;
  ev.respondWith((async () => {
    const box = await caches.open(SAVED);
    try {
      const r = await fetch(q.url, { cache: 'no-cache', signal: AbortSignal.timeout(6000) });
      if (r.ok) await box.put(q.url, r.clone());
      return r;
    } catch (err) {
      const old = await box.match(q.url);
      if (old) return old;
      throw err;
    }
  })());
});
