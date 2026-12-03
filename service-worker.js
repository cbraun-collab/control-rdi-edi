const CACHE_NAME = 'rdi-edi-v2'; // v2 (3-dic-2026): acceso con cuenta @senercom.cl
const CORE_ASSETS = [
  './',
  './index.html',
  './manifest.json',
  './logo-senercom.png',
  './icon-192.png',
  './icon-512.png'
];

self.addEventListener('install', (event) => {
  event.waitUntil(
    caches.open(CACHE_NAME).then((cache) => cache.addAll(CORE_ASSETS))
  );
  self.skipWaiting();
});

self.addEventListener('activate', (event) => {
  event.waitUntil(
    caches.keys().then((names) =>
      Promise.all(names.filter((n) => n !== CACHE_NAME).map((n) => caches.delete(n)))
    )
  );
  self.clients.claim();
});

// Network-first: siempre intenta traer la versión más nueva; si no hay red, usa caché.
self.addEventListener('fetch', (event) => {
  if (event.request.method !== 'GET') return;
  // Solo archivos de la propia app: las llamadas al backend y a Google no se guardan en caché.
  if (new URL(event.request.url).origin !== self.location.origin) return;
  event.respondWith(
    fetch(event.request)
      .then((response) => {
        const copy = response.clone();
        caches.open(CACHE_NAME).then((cache) => cache.put(event.request, copy));
        return response;
      })
      .catch(() => caches.match(event.request))
  );
});
