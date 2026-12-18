// Sube VERSION en cada cambio publicado: así la app avisa de que hay una versión nueva.
const VERSION = '10';
const CACHE = `gastos-v${VERSION}`;
const NETWORK_TIMEOUT_MS = 3000;
const ASSETS = [
  './',
  './index.html',
  './styles.css',
  './app.js',
  './db.js',
  './excel.js',
  './categories.js',
  './charts.js',
  './stats.js',
  './sync.js',
  './manifest.json',
  './icon-180.png',
  './icon-512.png',
  './icon-maskable-512.png',
  './vendor/fflate.js',
];

self.addEventListener('install', (event) => {
  // Descarga todo sin pasar por la caché HTTP para no guardar una mezcla de versiones.
  event.waitUntil((async () => {
    const cache = await caches.open(CACHE);
    await cache.addAll(ASSETS.map((url) => new Request(url, { cache: 'reload' })));
    // La primera versión servía siempre la caché y no sabe mostrar el aviso de actualización:
    // si viene de ella, se toma el control enseguida.
    if (await caches.has('gastos-v1')) await self.skipWaiting();
  })());
});

self.addEventListener('message', (event) => {
  if (event.data && event.data.type === 'SKIP_WAITING') self.skipWaiting();
});

self.addEventListener('activate', (event) => {
  event.waitUntil(
    caches.keys()
      .then((keys) => Promise.all(keys.filter((key) => key.startsWith('gastos-') && key !== CACHE).map((key) => caches.delete(key))))
      .then(() => self.clients.claim()),
  );
});

function fromNetwork(request) {
  return new Promise((resolve, reject) => {
    const timer = setTimeout(() => reject(new Error('timeout')), NETWORK_TIMEOUT_MS);
    fetch(request).then((response) => {
      clearTimeout(timer);
      resolve(response);
    }, (error) => {
      clearTimeout(timer);
      reject(error);
    });
  });
}

// Red primero (con límite de tiempo) y caché si no hay conexión: con red siempre se ve la última versión.
self.addEventListener('fetch', (event) => {
  const { request } = event;
  const url = new URL(request.url);
  if (url.origin !== self.location.origin || request.method !== 'GET') return;
  const navigation = request.mode === 'navigate';
  event.respondWith((async () => {
    try {
      const response = await fromNetwork(request);
      if (response.ok && !url.search) {
        const copy = response.clone();
        event.waitUntil(caches.open(CACHE).then((cache) => cache.put(request, copy)));
      }
      return response;
    } catch (error) {
      const cache = await caches.open(CACHE);
      const hit = await cache.match(request, { ignoreSearch: navigation });
      if (hit) return hit;
      if (navigation) {
        const shell = await cache.match('./index.html');
        if (shell) return shell;
      }
      throw error;
    }
  })());
});
