/* Alfuluz Pro -- service worker (v2: buka cepat).
   - Berkas aplikasi (index.html, skrip, ikon): langsung dari simpanan di perangkat, lalu diperiksa versi baru di latar.
     Bila ada versi baru, semua berkas diperbarui sekaligus dan muncul tombol "Versi baru tersedia" (tidak ada campuran versi).
   - config.js: selalu coba internet dulu (berkas kecil; supaya perubahan konfigurasi langsung terpakai).
   - Library pihak ketiga (Appwrite SDK, Chart.js, font): simpanan dulu, diperbarui di latar.
   - Data keuangan (permintaan ke Appwrite dan layanan harga) TIDAK PERNAH disimpan di sini. */
var CACHE = 'alfuluz-shell-v2';
var CORE = ['index.html', 'config.js', 'assets/js/store.js', 'assets/js/backend.js', 'assets/js/run.js'];
var EXTRA = ['./', 'manifest.webmanifest', 'icons/icon-192.png', 'icons/icon-512.png', 'icons/apple-touch-icon.png'];
var CDN_HOSTS = ['cdn.jsdelivr.net', 'unpkg.com', 'cdnjs.cloudflare.com', 'fonts.googleapis.com', 'fonts.gstatic.com'];
var lastCheck = 0;

self.addEventListener('install', function (e) {
  e.waitUntil(caches.open(CACHE).then(function (c) {
    return Promise.all(CORE.concat(EXTRA).map(function (u) {
      return fetch(u, { cache: 'reload' }).then(function (r) { if (r.ok) return c.put(u, r); }).catch(function () {});
    }));
  }).then(function () { return self.skipWaiting(); }));
});

self.addEventListener('activate', function (e) {
  e.waitUntil(caches.keys().then(function (keys) {
    return Promise.all(keys.filter(function (k) { return k !== CACHE; }).map(function (k) { return caches.delete(k); }));
  }).then(function () { return self.clients.claim(); }));
});

function sig(r) { return [r.headers.get('etag') || '', r.headers.get('last-modified') || '', r.headers.get('content-length') || ''].join('|'); }

/* Ambil semua berkas inti sekaligus; simpan hanya bila semuanya berhasil (supaya versi tidak tercampur). */
function revalidateAll() {
  return caches.open(CACHE).then(function (cache) {
    return Promise.all(CORE.map(function (u) {
      return fetch(u, { cache: 'no-cache' }).then(function (r) { return r.ok ? r : null; }).catch(function () { return null; });
    })).then(function (fresh) {
      if (fresh.some(function (r) { return !r; })) return;
      return Promise.all(CORE.map(function (u) { return cache.match(u); })).then(function (olds) {
        var hadOld = olds.every(function (o) { return !!o; });
        var changed = hadOld && fresh.some(function (r, i) { return sig(r) !== sig(olds[i]); });
        var puts = CORE.map(function (u, i) { return cache.put(u, fresh[i].clone()); });
        puts.push(cache.put('./', fresh[0].clone()));
        return Promise.all(puts).then(function () {
          if (!changed) return;
          return self.clients.matchAll({ type: 'window' }).then(function (cl) { cl.forEach(function (c) { c.postMessage({ type: 'alf-update' }); }); });
        });
      });
    });
  }).catch(function () {});
}

function networkFirst(req, ms) {
  return new Promise(function (resolve) {
    var done = false;
    function fromCache() { caches.match(req, { ignoreSearch: true }).then(function (m) { if (!done) { done = true; resolve(m || Response.error()); } }); }
    var timer = setTimeout(fromCache, ms || 3000);
    fetch(req, { cache: 'no-cache' }).then(function (res) {
      clearTimeout(timer);
      if (res && res.ok) { var copy = res.clone(); caches.open(CACHE).then(function (c) { c.put(req, copy); }); }
      if (!done) { done = true; resolve(res); }
    }).catch(function () { clearTimeout(timer); fromCache(); });
  });
}

function staleWhileRevalidate(req) {
  return caches.match(req).then(function (hit) {
    var net = fetch(req).then(function (res) {
      if (res && (res.ok || res.type === 'opaque')) { var copy = res.clone(); caches.open(CACHE).then(function (c) { c.put(req, copy); }); }
      return res;
    }).catch(function () { return hit; });
    return hit || net;
  });
}

self.addEventListener('fetch', function (e) {
  var req = e.request;
  if (req.method !== 'GET') return;
  var url = new URL(req.url);
  if (url.origin === self.location.origin) {
    if (/\/(config|sw)\.js$/.test(url.pathname)) { e.respondWith(networkFirst(req, 3000)); return; }
    e.respondWith(caches.match(req, { ignoreSearch: true }).then(function (hit) {
      if (req.mode === 'navigate' && Date.now() - lastCheck > 60000) { lastCheck = Date.now(); e.waitUntil(revalidateAll()); }
      if (hit) return hit;
      if (req.mode === 'navigate') return caches.match('index.html').then(function (idx) { return idx || fetch(req); });
      return networkFirst(req, 5000);
    }));
  } else if (CDN_HOSTS.indexOf(url.hostname) !== -1) {
    e.respondWith(staleWhileRevalidate(req));
  }
  /* selain itu (mis. server Appwrite, layanan harga): biarkan browser menangani, tidak disimpan */
});
