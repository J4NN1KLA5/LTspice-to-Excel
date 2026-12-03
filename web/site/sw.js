// LTspice to Excel – Service Worker, nur in der installierten App aktiv: macht sie offline nutzbar
// Erst das Netz (immer der neueste Stand), ohne Verbindung die gespeicherte Fassung. Messdaten werden nie gespeichert.
// Copyright (c) 2026 J4NN1KLA5 – Lizenz: AGPL-3.0
var CACHE = 'ltspice-nach-excel';
var FILES = ['./', 'index.html', 'style.css', 'kern.js', 'app.js', 'manifest.json', 'icon.svg', 'icon-192.png', 'icon-512.png',
  'apple-touch-icon.png', 'impressum.html', 'datenschutz.html', 'haftung.html', 'theme.js'];

self.addEventListener('install', function (e) {
  e.waitUntil(caches.open(CACHE).then(function (c) { return c.addAll(FILES); }).then(function () { return self.skipWaiting(); }));
});
self.addEventListener('activate', function (e) { e.waitUntil(self.clients.claim()); });

self.addEventListener('fetch', function (e) {
  var req = e.request;
  if (req.method !== 'GET' || new URL(req.url).origin !== self.location.origin) return;
  e.respondWith(fetch(req).then(function (res) {
    if (res.ok && res.type === 'basic') {
      var copy = res.clone();
      // ältere Fassungen derselben Datei (andere ?v=) ersetzen, damit der Speicher nicht wächst
      caches.open(CACHE).then(function (c) { return c.delete(req, { ignoreSearch: true }).then(function () { return c.put(req, copy); }); });
    }
    return res;
  }).catch(function () {
    return caches.match(req, { ignoreSearch: true }).then(function (r) { return r || caches.match('./'); });
  }));
});
