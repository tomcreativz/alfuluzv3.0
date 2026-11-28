/* Alfuluz Pro -- service worker.
   Tujuan: aplikasi bisa dipasang (install) dan terbuka cepat.
   - Berkas aplikasi sendiri: ambil dari internet dulu (supaya update selalu terbaru),
     bila lambat/offline pakai salinan tersimpan.
   - Library pihak ketiga (Appwrite SDK, Chart.js, font): salinan tersimpan dulu, diperbarui di latar.
   - Data keuangan (permintaan ke Appwrite) TIDAK PERNAH disimpan di sini. */
var CACHE = 'alfuluz-shell-v1';
var SHELL = ['./', 'index.html', 'config.js', 'assets/js/store.js', 'assets/js/backend.js', 'assets/js/run.js',
  'manifest.webmanifest', 'icons/icon-192.png', 'icons/icon-512.png', 'icons/apple-touch-icon.png'];
var CDN_HOSTS = ['cdn.jsdelivr.net', 'unpkg.com', 'cdnjs.cloudflare.com', 'fonts.googleapis.com', 'fonts.gstatic.com'];
var NETWORK_TIMEOUT = 5000;

self.addEventListener('install', function (e) {
  e.waitUntil(caches.open(CACHE).then(function (c) {
    return Promise.all(SHELL.map(function (u) { return c.add(u).catch(function () {}); }));
  }).then(function () { return self.skipWaiting(); }));
});

self.addEventListener('activate', function (e) {
  e.waitUntil(caches.keys().then(function (keys) {
    return Promise.all(keys.filter(function (k) { return k !== CACHE; }).map(function (k) { return caches.delete(k); }));
  }).then(function () { return self.clients.claim(); }));
});

function save(req, res) {
  if (res && (res.ok || res.type === 'opaque')) { var copy = res.clone(); caches.open(CACHE).then(function (c) { c.put(req, copy); }); }
  return res;
}

function networkFirst(req, fallbackUrl) {
  return new Promise(function (resolve) {
    var done = false;
    function fromCache() {
      caches.match(req).then(function (m) { return m || (fallbackUrl ? caches.match(fallbackUrl) : undefined); })
        .then(function (m) { if (!done) { done = true; resolve(m || Response.error()); } });
    }
    var timer = setTimeout(fromCache, NETWORK_TIMEOUT);
    fetch(req).then(function (res) {
      clearTimeout(timer);
      if (!done) { done = true; resolve(save(req, res)); } else { save(req, res); }
    }).catch(function () { clearTimeout(timer); fromCache(); });
  });
}

function staleWhileRevalidate(req) {
  return caches.match(req).then(function (hit) {
    var net = fetch(req).then(function (res) { return save(req, res); }).catch(function () { return hit; });
    return hit || net;
  });
}

self.addEventListener('fetch', function (e) {
  var req = e.request;
  if (req.method !== 'GET') return;
  var url = new URL(req.url);
  if (url.origin === self.location.origin) {
    e.respondWith(networkFirst(req, req.mode === 'navigate' ? 'index.html' : null));
  } else if (CDN_HOSTS.indexOf(url.hostname) !== -1) {
    e.respondWith(staleWhileRevalidate(req));
  }
  /* selain itu (mis. server Appwrite): biarkan browser menangani, tidak disimpan */
});
