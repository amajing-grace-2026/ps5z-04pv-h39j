/* Service worker: simpan file aplikasi agar bisa dibuka tanpa internet. */
var CACHE_NAME = 'visit-harian-v8';
var SHELL = ['./', 'index.html', 'style.css', 'app.js', 'stores.js', 'core.js', 'xlsx.js', 'xlsx-read.js', 'manifest.json', 'ikon.svg'];
self.addEventListener('install', function (e) {
  e.waitUntil(caches.open(CACHE_NAME).then(function (c) { return c.addAll(SHELL); }).then(function () { return self.skipWaiting(); }));
});
self.addEventListener('activate', function (e) {
  // Cache Storage dipakai bersama semua aplikasi di origin ini: hapus hanya cache lama milik sendiri
  e.waitUntil(caches.keys().then(function (ks) {
    return Promise.all(ks.filter(function (k) { return /^visit-harian-v\d+$/.test(k) && k !== CACHE_NAME; }).map(function (k) { return caches.delete(k); }));
  }).then(function () { return self.clients.claim(); }));
});
self.addEventListener('fetch', function (e) {
  var req = e.request;
  if (req.method !== 'GET' || new URL(req.url).origin !== location.origin) return;
  e.respondWith(fetch(req).then(function (res) {
    if (res.ok) { var copy = res.clone(); caches.open(CACHE_NAME).then(function (c) { c.put(req, copy); }); }
    return res;
  }).catch(function () { return caches.match(req, { ignoreSearch: true, cacheName: CACHE_NAME }); }));
});
