const VERSION = 'yis-v13';
const LOCAL = ['./', 'index.html', 'manifest.webmanifest', 'icon-192.png', 'icon-512.png'];

self.addEventListener('install', function(e) {
  e.waitUntil(
    caches.open(VERSION).then(function(cache) {
      return cache.addAll(LOCAL);
    }).then(function() {
      return self.skipWaiting();
    })
  );
});

self.addEventListener('activate', function(e) {
  e.waitUntil(
    caches.keys().then(function(keys) {
      return Promise.all(
        keys.filter(function(k) { return k !== VERSION; })
            .map(function(k) { return caches.delete(k); })
      );
    }).then(function() {
      return self.clients.claim();
    })
  );
});

self.addEventListener('fetch', function(e) {
  var r = e.request;
  var u = new URL(r.url);
  if (r.method !== 'GET') return;

  if (u.origin === location.origin) {
    e.respondWith(
      fetch(r).then(function(res) {
        var cp = res.clone();
        caches.open(VERSION).then(function(c) { c.put(r, cp); });
        return res;
      }).catch(function() {
        return caches.match(r).then(function(m) {
          return m || caches.match('index.html');
        });
      })
    );
  } else if (u.hostname === 'cdnjs.cloudflare.com') {
    e.respondWith(
      caches.match(r).then(function(m) {
        return m || fetch(r).then(function(res) {
          if (res.ok) {
            var cp = res.clone();
            caches.open(VERSION).then(function(c) { c.put(r, cp); });
          }
          return res;
        });
      })
    );
  }
});
