// Kleinteile Lager Meffle – Service Worker
// Die App-Seite wird immer zuerst frisch aus dem Netz geholt (so kommen Updates sofort an).
// Nur ohne Netz wird die zuletzt gespeicherte Version gezeigt. Buchungen laufen nie über den Cache.
var CACHE = 'kleinteile-meffle-v1';
var DATEIEN = ['./', 'index.html', 'manifest.webmanifest', 'icon-192.png', 'icon-512.png', 'icon-180.png', 'hintergrund.jpg'];

self.addEventListener('install', function (e) {
  e.waitUntil(caches.open(CACHE).then(function (c) { return c.addAll(DATEIEN); }));
  self.skipWaiting();
});

self.addEventListener('activate', function (e) {
  e.waitUntil(caches.keys().then(function (keys) {
    return Promise.all(keys.filter(function (k) { return k.indexOf('kleinteile-meffle-') === 0 && k !== CACHE; }).map(function (k) { return caches.delete(k); }));
  }).then(function () { return self.clients.claim(); }));
});

self.addEventListener('fetch', function (e) {
  var url = new URL(e.request.url);
  if (e.request.method !== 'GET' || url.origin !== location.origin) return;
  e.respondWith(
    // no-cache: immer beim Server nachfragen, ob es eine neue Version gibt (nicht 10 Minuten alten Browser-Cache nehmen)
    fetch(url.href, { cache: 'no-cache' }).then(function (res) {
      var kopie = res.clone();
      caches.open(CACHE).then(function (c) { c.put(e.request, kopie); });
      return res;
    }).catch(function () {
      return caches.match(e.request).then(function (r) { return r || caches.match('index.html'); });
    })
  );
});
