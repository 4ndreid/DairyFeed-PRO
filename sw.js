const CACHE_NAME = 'DairyFeed-AndreW';
const APP_SHELL = [
  './',
  './index.html',
  './manifest.json',
  './icon-192.png',
  './icon-512.png'
];
const NETWORK_TIMEOUT_MS = 4000;   // jaringan lambat > 4 dtk -> langsung tampilkan versi tersimpan (aplikasi tetap cepat dibuka)

self.addEventListener('install', (event) => {
  // add satu per satu: bila ada ikon yang belum diunggah, instalasi service worker tidak ikut gagal
  event.waitUntil(
    caches.open(CACHE_NAME).then((cache) =>
      Promise.all(APP_SHELL.map((u) => cache.add(u).catch(() => {})))
    )
  );
  self.skipWaiting();
});

self.addEventListener('activate', (event) => {
  event.waitUntil(
    caches.keys().then((keys) =>
      Promise.all(keys.filter((k) => k !== CACHE_NAME).map((k) => caches.delete(k)))
    )
  );
  self.clients.claim();
});

function fromNetwork(req) {
  return fetch(req).then((res) => {
    // cache juga respons "opaque" (script CDN: Tailwind, Chart.js, font) agar aplikasi benar-benar bisa dibuka offline
    if (res && (res.ok || res.type === 'opaque')) {
      const copy = res.clone();
      caches.open(CACHE_NAME).then((c) => c.put(req, copy)).catch(() => {});
    }
    return res;
  });
}
const fromCache = (req) => caches.match(req, { ignoreSearch: true });

self.addEventListener('fetch', (event) => {
  const req = event.request;
  if (req.method !== 'GET') return;

  const url = new URL(req.url);

  // API Google Apps Script: jangan dicegat sama sekali -> langsung ditangani browser (data live, tanpa overhead service worker)
  if (url.hostname.includes('script.google.com') || url.hostname.includes('googleusercontent.com')) return;

  // File lokal & CDN: Network-First (+ batas waktu) dengan cadangan Cache
  event.respondWith(new Promise((resolve) => {
    let settled = false;
    const done = (r) => { if (!settled && r) { settled = true; resolve(r); } };
    const timer = setTimeout(() => { fromCache(req).then(done); }, NETWORK_TIMEOUT_MS);
    fromNetwork(req)
      .then((res) => { clearTimeout(timer); done(res); })
      .catch(() => {
        clearTimeout(timer);
        fromCache(req)
          .then((c) => c || (req.mode === 'navigate' ? caches.match('./index.html') : null))
          .then((c) => { done(c); if (!settled) { settled = true; resolve(Response.error()); } });
      });
  }));
});
