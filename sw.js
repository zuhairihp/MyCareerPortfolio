// Menyimpan rangka aplikasi sahaja. Rekod dari Google Drive tidak pernah disimpan di sini.
const PETI = 'portfolio-v1';
const EXCEL = 'https://cdn.jsdelivr.net/npm/exceljs@4.4.0/dist/exceljs.min.js';
self.addEventListener('install', e => {
  e.waitUntil(caches.open(PETI).then(async c => {
    await c.addAll(['./', 'manifest.webmanifest', 'icons/icon-192.png']);
    await c.add(new Request(EXCEL, { mode: 'cors' })).catch(() => {});
  }).then(() => self.skipWaiting()));
});
self.addEventListener('activate', e => {
  e.waitUntil(caches.keys().then(k => Promise.all(k.filter(x => x.startsWith('portfolio-') && x !== PETI).map(x => caches.delete(x)))).then(() => self.clients.claim()));
});
self.addEventListener('fetch', e => {
  const r = e.request;
  if (r.method !== 'GET') return;
  if (r.url === EXCEL) {
    e.respondWith(caches.match(EXCEL).then(h => h || fetch(r).then(x => {
      if (x.ok) { const s = x.clone(); caches.open(PETI).then(c => c.put(EXCEL, s)); }
      return x;
    })));
  } else if (r.url.startsWith(self.registration.scope)) {
    // Rangkaian dahulu supaya versi baharu terus digunakan; salinan hanya apabila tiada internet
    const kunci = r.mode === 'navigate' ? './' : r;
    e.respondWith(fetch(r).then(x => {
      if (x.ok) { const s = x.clone(); caches.open(PETI).then(c => c.put(kunci, s)); }
      return x;
    }).catch(() => caches.match(kunci).then(h => h || Response.error())));
  }
});
