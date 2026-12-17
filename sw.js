/* Challenge service worker: network-first for the page, cache-first for static files */
var CACHE = 'challenge-v1';
var ASSETS = ['./Challenge.html','./manifest.webmanifest','./icon-192.png','./icon-512.png','./icon-maskable-512.png','./apple-touch-icon-180.png'];

self.addEventListener('install', function (e) {
  e.waitUntil(
    caches.open(CACHE).then(function (c) {
      return Promise.all(ASSETS.map(function (u) { return c.add(u).catch(function () {}); }));
    }).then(function () { return self.skipWaiting(); })
  );
});

self.addEventListener('activate', function (e) {
  e.waitUntil(
    caches.keys().then(function (keys) {
      return Promise.all(keys.map(function (k) { return k === CACHE ? null : caches.delete(k); }));
    }).then(function () { return self.clients.claim(); })
  );
});

self.addEventListener('fetch', function (e) {
  var r = e.request;
  if (r.method !== 'GET') return;
  var u;
  try { u = new URL(r.url); } catch (err) { return; }
  if (u.origin !== self.location.origin) return;   /* the Apps Script login check goes straight to the network */

  if (r.mode === 'navigate') {
    e.respondWith(
      fetch(r).then(function (res) {
        var cp = res.clone();
        caches.open(CACHE).then(function (c) { c.put(r, cp); });
        return res;
      }).catch(function () {
        return caches.match(r).then(function (m) { return m || caches.match('./Challenge.html'); });
      })
    );
    return;
  }

  e.respondWith(
    caches.match(r).then(function (m) {
      return m || fetch(r).then(function (res) {
        var cp = res.clone();
        caches.open(CACHE).then(function (c) { c.put(r, cp); });
        return res;
      });
    })
  );
});
