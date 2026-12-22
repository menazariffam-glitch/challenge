var CACHE = 'challenge-v17';
var PAGE = './Challenge.html';
var CORE = ['./manifest.webmanifest', './icon-192.png', './icon-512.png', './icon-maskable-512.png', './apple-touch-icon-180.png'];
var OFFLINE = '<!doctype html><html lang="ar" dir="rtl"><meta charset="utf-8"><meta name="viewport" content="width=device-width,initial-scale=1"><title>Challenge</title><body style="margin:0;min-height:100vh;display:flex;align-items:center;justify-content:center;background:#05070A;color:#EEF2F6;font:700 17px system-ui;text-align:center;padding:24px"><div><div style="margin-bottom:16px">مفيش نت دلوقتي</div><button onclick="location.reload()" style="height:46px;padding:0 26px;border:0;border-radius:12px;background:#C9A227;color:#1a1208;font:800 15px system-ui">جرّب تاني</button></div></body></html>';

function putPage(res) {
  if (!res || !res.ok) return;
  var cp = res.clone();
  caches.open(CACHE).then(function (c) { c.put(PAGE, cp); });
}

self.addEventListener('install', function (e) {
  e.waitUntil(
    caches.keys().then(function (keys) {
      return Promise.all(keys.map(function (k) {
        return caches.open(k).then(function (oc) { return oc.match(PAGE, { ignoreSearch: true }); }).catch(function () { return null; });
      }));
    }).then(function (found) {
      var have = found.some(function (x) { return !!x; });
      return caches.open(CACHE).then(function (c) {
        var jobs = CORE.map(function (u) {
          return c.add(new Request(u, { cache: 'no-cache' })).catch(function () {});
        });
        /* always take a fresh copy of the page on a new cache version, so a
           cached old page can never be carried forward */
        jobs.push(c.add(new Request(PAGE, { cache: 'no-cache' })).catch(function () {}));
        return Promise.all(jobs);
      });
    }).then(function () { return self.skipWaiting(); })
  );
});

self.addEventListener('activate', function (e) {
  e.waitUntil(
    caches.keys().then(function (keys) {
      var old = keys.filter(function (k) { return k !== CACHE; });
      return caches.open(CACHE).then(function (nc) {
        return nc.match(PAGE, { ignoreSearch: true }).then(function (have) {
          if (have) return;
          return old.reduce(function (chain, k) {
            return chain.then(function () {
              return caches.open(k).then(function (oc) {
                return oc.keys().then(function (reqs) {
                  for (var i = 0; i < reqs.length; i++) {
                    if (/\/Challenge\.html$/.test(new URL(reqs[i].url).pathname)) {
                      return oc.match(reqs[i]).then(function (res) { if (res) return nc.put(PAGE, res); });
                    }
                  }
                });
              }).catch(function () {});
            });
          }, Promise.resolve());
        });
      }).then(function () {
        return Promise.all(old.map(function (k) { return caches.delete(k); }));
      });
    }).then(function () { return self.clients.claim(); })
  );
});

self.addEventListener('fetch', function (e) {
  var r = e.request;
  if (r.method !== 'GET') return;
  var u;
  try { u = new URL(r.url); } catch (err) { return; }
  if (u.origin !== self.location.origin) return;

  if (r.mode === 'navigate') {
    e.respondWith(
      caches.match(PAGE, { ignoreSearch: true }).then(function (hit) {
        if (hit) {
          fetch(new Request(r, { cache: 'no-cache' })).then(putPage).catch(function () {});
          return hit;
        }
        return fetch(new Request(r, { cache: 'no-cache' })).then(function (res) {
          putPage(res);
          return res;
        }).catch(function () {
          return caches.match(PAGE, { ignoreSearch: true }).then(function (m) {
            return m || new Response(OFFLINE, { status: 200, headers: { 'Content-Type': 'text/html; charset=utf-8' } });
          });
        });
      })
    );
    return;
  }

  if (/manifest\.webmanifest$/.test(u.pathname)) {
    e.respondWith(
      fetch(new Request(r, { cache: 'no-cache' })).then(function (res) {
        if (res && res.ok) {
          var cp = res.clone();
          caches.open(CACHE).then(function (c) { c.put(r, cp); });
        }
        return res;
      }).catch(function () { return caches.match(r, { ignoreSearch: true }); })
    );
    return;
  }

  e.respondWith(
    caches.match(r).then(function (m) {
      var net = fetch(r).then(function (res) {
        if (res && res.ok) {
          var cp = res.clone();
          caches.open(CACHE).then(function (c) { c.put(r, cp); });
        }
        return res;
      }).catch(function () { return m; });
      if (m) { net.catch(function () {}); return m; }
      return net;
    })
  );
});
