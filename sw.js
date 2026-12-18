// Service worker Ushuluddin Quiz (GitHub Pages).
// Menyimpan shell aplikasi agar bisa dibuka lagi; data kuis dan progres
// hidup di localStorage, bukan di cache ini. Path relatif supaya aman
// di subpath GitHub Pages (username.github.io/nama-repo/).
var CACHE = 'ushuluddin-quiz-v11';
var SHELL = ['./', 'index.html', 'manifest.webmanifest', 'icon.svg'];

self.addEventListener('install', function (e) {
  e.waitUntil(
    caches.open(CACHE).then(function (c) {
      return Promise.all(SHELL.map(function (u) {
        return fetch(u, { cache: 'reload' }).then(function (r) { return c.put(u, r); });
      }));
    }).then(function () { return self.skipWaiting(); })
  );
});

self.addEventListener('activate', function (e) {
  e.waitUntil(
    caches.keys().then(function (kunci) {
      return Promise.all(kunci.map(function (k) {
        return k === CACHE ? null : caches.delete(k);
      }));
    }).then(function () { return self.clients.claim(); })
  );
});

self.addEventListener('fetch', function (e) {
  var url = new URL(e.request.url);
  if (e.request.method !== 'GET' || url.origin !== self.location.origin) return;
  e.respondWith(
    fetch(e.request).then(function (resp) {
      var salinan = resp.clone();
      caches.open(CACHE).then(function (c) { c.put(e.request, salinan); });
      return resp;
    }).catch(function () {
      return caches.match(e.request).then(function (cocok) {
        return cocok || caches.match('index.html');
      });
    })
  );
});
