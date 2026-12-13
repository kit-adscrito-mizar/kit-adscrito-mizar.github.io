// Kit del adscrito: guarda la app en el móvil para que abra sin conexión.
// Los datos del centro (novedades, efemérides) no se guardan aquí: la app guarda su última copia aparte.
const VERSION = 'kit-v19';
const ARCHIVOS = ['./', 'index.html', 'manifest.json', 'manifest-abierto.json', 'icon.svg', 'icon-192.png', 'icon-512.png'];

self.addEventListener('install', e => {
  e.waitUntil(caches.open(VERSION).then(c => c.addAll(ARCHIVOS).then(() => c.add('preces.pdf').catch(() => {}))).then(() => self.skipWaiting()));
});
self.addEventListener('activate', e => {
  e.waitUntil(caches.keys().then(ks => Promise.all(ks.filter(k => k !== VERSION).map(k => caches.delete(k)))).then(() => self.clients.claim()));
});
self.addEventListener('fetch', e => {
  const url = new URL(e.request.url);
  if (e.request.method !== 'GET' || url.origin !== location.origin) return; // el servidor del centro va siempre por red
  // Red primero (para recibir mejoras), y si no hay conexión, la copia guardada
  e.respondWith(
    fetch(e.request, { cache: 'no-cache' }).then(r => { const copia = r.clone(); caches.open(VERSION).then(c => c.put(e.request, copia)); return r; })
      .catch(() => caches.match(e.request).then(r => r || caches.match('index.html')))
  );
});
