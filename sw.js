/* Service worker app Inventaris Al-Fatih Poncokusumo.
 * - Menyimpan halaman pembungkus supaya app cepat terbuka.
 * - Menerima notifikasi HP (Web Push). Server mengirim "ketukan" tanpa isi;
 *   isi notifikasinya diambil dari web app: <URL /exec>?push=<alamat HP ini>. */
var VER = 'inv-2026-12-16';
var FILES = ['./', './index.html', './manifest.webmanifest', './icon-192.png', './icon-512.png', './apple-touch-icon.png'];

self.addEventListener('install', function (e) {
  e.waitUntil(caches.open(VER).then(function (c) { return c.addAll(FILES); }).then(function () { return self.skipWaiting(); }));
});
self.addEventListener('activate', function (e) {
  e.waitUntil(caches.keys().then(function (keys) {
    return Promise.all(keys.filter(function (k) { return k !== VER && k !== 'inv-cfg'; }).map(function (k) { return caches.delete(k); }));
  }).then(function () { return self.clients.claim(); }));
});
// halaman pembungkus: ambil dari internet dulu, kalau offline pakai simpanan
self.addEventListener('fetch', function (e) {
  var u = new URL(e.request.url);
  if (e.request.method !== 'GET' || u.origin !== location.origin) return;
  e.respondWith(fetch(e.request).then(function (r) {
    var copy = r.clone(); caches.open(VER).then(function (c) { c.put(e.request, copy); }); return r;
  }).catch(function () { return caches.match(e.request).then(function (r) { return r || caches.match('./index.html'); }); }));
});

function appUrl() {
  return caches.open('inv-cfg').then(function (c) { return c.match('./cfg.json'); }).then(function (r) { return r ? r.json() : {}; }).then(function (j) { return j.app || ''; });
}

self.addEventListener('push', function (e) {
  e.waitUntil(Promise.all([appUrl(), self.registration.pushManager.getSubscription(), self.clients.matchAll({ type: 'window', includeUncontrolled: true })]).then(function (x) {
    var url = x[0], sub = x[1], wins = x[2];
    wins.forEach(function (w) { w.postMessage({ type: 'push' }); });
    if (!url || !sub) return tampil([]);
    return fetch(url + '?push=' + encodeURIComponent(sub.endpoint), { cache: 'no-store' })
      .then(function (r) { return r.json(); })
      .then(function (j) { return tampil((j && j.items) || []); })
      .catch(function () { return tampil([]); });
  }));
});

function tampil(items) {
  // browser mewajibkan ada notifikasi untuk tiap push
  if (!items.length) items = [{ title: 'Inventaris Al-Fatih', body: 'Ada kabar baru. Buka app untuk melihat.', tag: 'inv-umum' }];
  return Promise.all(items.map(function (n) {
    return self.registration.showNotification(n.title || 'Inventaris Al-Fatih', {
      body: n.body || '', tag: n.tag || ('inv-' + (n.id || Date.now())), icon: 'icon-192.png', badge: 'icon-192.png',
      data: { kode: n.kode || '', pj: n.pj || '' }, renotify: false
    });
  }));
}

self.addEventListener('notificationclick', function (e) {
  e.notification.close();
  var kode = (e.notification.data && e.notification.data.kode) || '';
  e.waitUntil(self.clients.matchAll({ type: 'window', includeUncontrolled: true }).then(function (wins) {
    var w = wins.filter(function (c) { return new URL(c.url).origin === location.origin; })[0];
    if (w) { if (kode) w.postMessage({ type: 'open', kode: kode }); return w.focus(); }
    return self.clients.openWindow('./' + (kode ? '?kode=' + encodeURIComponent(kode) : ''));
  }));
});
