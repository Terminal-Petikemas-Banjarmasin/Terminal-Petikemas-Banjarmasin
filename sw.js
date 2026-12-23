// Service worker: data dan halaman diambil dari internet dulu (selalu terbaru),
// salinan terakhir dipakai bila sedang offline.
const CACHE = 'kinerja-tpk-v213-ikon-png-20261223';
const CORE = ['./', 'index.html', 'analisis-manajemen.html', 'perbarui.html', 'data.json', 'kapal.html', 'kapal.json', 'data/kapal-v-1.json', 'data/kapal-v-2.json', 'data/kapal-v-3.json', 'data/kapal-v-4.json', 'data/kapal-v-5.json', 'data/kapal-v-6.json', 'data/kapal-v-7.json', 'data/kapal-v-8.json', 'simulasi.html', 'direksi.html', 'website-direksi/', 'website-direksi/index.html', 'website-direksi/manifest.json', 'website-direksi/icon-20261223.svg', 'website-direksi/apple-touch-icon-20261223.png', 'website-direksi/icon-192-20261223.png', 'website-direksi/icon-512-20261223.png', 'manifest.webmanifest', 'icons/icon.svg', 'data/kpi-tambahan.json', 'js/kpi-audit-enhancer.js'];

self.addEventListener('install', e => {
  e.waitUntil(caches.open(CACHE).then(c => c.addAll(CORE)).then(() => self.skipWaiting()));
});

self.addEventListener('activate', e => {
  e.waitUntil(caches.keys()
    .then(keys => Promise.all(keys.filter(k => k !== CACHE).map(k => caches.delete(k))))
    .then(() => self.clients.claim()));
});

self.addEventListener('fetch', e => {
  const req = e.request;
  if (req.method !== 'GET') return;
  const url = new URL(req.url);
  const key = url.origin === location.origin ? url.pathname : req.url;
  e.respondWith(
    fetch(req).then(res => {
      if (res.ok || res.type === 'opaque') {
        const copy = res.clone();
        caches.open(CACHE).then(c => c.put(key, copy));
      }
      return res;
    }).catch(() => caches.match(key).then(hit => hit || caches.match(req, { ignoreSearch: true })))
  );
});
