/* Service worker mínimo: permite instalar la app y abre la portada aunque la red esté lenta.
   Los datos del sistema siempre vienen en vivo de Apps Script (no se guardan aquí). */
const CACHE = 'asignacionruta-v3';
const BASE = ['./', 'index.html', 'config.js', 'manifest.webmanifest', 'icons/icono.svg', 'icons/icono-64.png', 'icons/icono-192.png', 'icons/icono-512.png'];
self.addEventListener('install', e => { e.waitUntil(caches.open(CACHE).then(c => c.addAll(BASE)).then(() => self.skipWaiting())); });
self.addEventListener('activate', e => {
  e.waitUntil(caches.keys().then(ks => Promise.all(ks.filter(k => k !== CACHE).map(k => caches.delete(k)))).then(() => self.clients.claim()));
});
self.addEventListener('fetch', e => {
  const u = new URL(e.request.url);
  if (e.request.method !== 'GET' || u.origin !== location.origin) return;   // Apps Script va directo a Google
  e.respondWith(fetch(e.request).then(r => { const c = r.clone(); caches.open(CACHE).then(x => x.put(e.request, c)); return r; })
    .catch(() => caches.match(e.request).then(r => r || caches.match('index.html'))));
});
