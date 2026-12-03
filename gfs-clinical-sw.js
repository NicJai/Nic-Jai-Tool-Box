/* GFS Clinical Record Offline-First Service Worker */
const CACHE_NAME = 'gfs-clinical-record-v20';
const PRECACHE_URLS = [
  './gfs-clinical-record.html',
  './gfs-clinical-manifest.json',
  './gfs-clinical-assets/icon.svg',
  './gfs-clinical-assets/css/main.css',
  './gfs-clinical-assets/css/arrest-mode.css',
  './gfs-clinical-assets/js/app.js',
  './gfs-clinical-assets/js/arrest-mode.js',
  './gfs-clinical-assets/vendor/html2canvas.min.js',
  './gfs-clinical-assets/vendor/jspdf.umd.min.js'
];

self.addEventListener('install', (event) => {
  event.waitUntil(
    caches.open(CACHE_NAME)
      .then((cache) => cache.addAll(PRECACHE_URLS))
      .then(() => self.skipWaiting())
  );
});

self.addEventListener('activate', (event) => {
  event.waitUntil(
    caches.keys()
      .then((keys) => Promise.all(
        keys.filter((k) => k.startsWith('gfs-clinical-record-') && k !== CACHE_NAME)
            .map((k) => caches.delete(k))
      ))
      .then(() => self.clients.claim())
  );
});

self.addEventListener('fetch', (event) => {
  if (event.request.method !== 'GET') return;
  const url = new URL(event.request.url);
  if (url.origin !== self.location.origin) return;

  // Stale-while-revalidate for fast Airplane Mode startup + automatic updates when online
  event.respondWith(
    caches.match(event.request, { ignoreSearch: true }).then((cached) => {
      const networkFetch = fetch(event.request).then((response) => {
        if (response && response.status === 200 && response.type === 'basic') {
          const clone = response.clone();
          caches.open(CACHE_NAME).then((cache) => cache.put(event.request, clone));
        }
        return response;
      }).catch(() => cached);

      return cached || networkFetch;
    })
  );
});
