const VERSION = 'yis-v6';
const LOCAL = ['./', 'index.html', 'manifest.webmanifest', 'icon-192.png', 'icon-512.png'];

self.addEventListener('install', e => {
  e.waitUntil(
    caches.open(VERSION).then(cache => cache.addAll(LOCAL))
    .then(() => self.skipWaiting())
  );
});

self.addEventListener('activate', e => {
  e.waitUntil(
    caches.keys().then(keys => 
      Promise.all(keys.filter(k => k !== VERSION).map(k => caches.delete(k)))
    ).then(() => self.clients.claim())
  );
});

self.addEventListener('fetch', e => {
  const r = e.request;
  const u = new URL(r.url);
  if (r.method !== 'GET') return;

  if (u.origin === location.origin) {
    e.respondWith(
      fetch(r).then(res => {
        const cp = res.clone();
        caches.open(VERSION).then(c => c.put(r, cp));
        return res;
      }).catch(() => caches.match(r).then(m => m || caches.match('index.html')))
    );
  } else if (u.hostname === 'cdnjs.cloudflare.com') {
    e.respondWith(
      caches.match(r).then(m => m || fetch(r).then(res => {
        if (res.ok) {
          const cp = res.clone();
          caches.open(VERSION).then(c => c.put(r, cp));
        }
        return res;
      }))
    );
  }
});
