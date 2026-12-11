// Guarda o app no celular para abrir mesmo sem sinal.
const CACHE = 'natal-v2';
const ARQS = ['./', 'index.html', 'estilo.css', 'app.js', 'config.js', 'icone.svg', 'manifest.webmanifest',
  'https://unpkg.com/leaflet@1.9.4/dist/leaflet.css', 'https://unpkg.com/leaflet@1.9.4/dist/leaflet.js'];
self.addEventListener('install', e => {
  e.waitUntil(caches.open(CACHE).then(c => Promise.all(ARQS.map(a => c.add(a).catch(() => null)))).then(() => self.skipWaiting()));
});
self.addEventListener('activate', e => {
  e.waitUntil(caches.keys().then(ks => Promise.all(ks.filter(k => k !== CACHE).map(k => caches.delete(k)))).then(() => self.clients.claim()));
});
self.addEventListener('fetch', e => {
  const u = new URL(e.request.url);
  if (e.request.method !== 'GET') return;
  if (u.pathname.includes('/rest/v1/')) return;            // banco: sempre pela rede
  if (u.hostname.includes('tile.openstreetmap.org')) return; // mapa: pela rede
  // app: tenta a rede (versão nova) e cai no guardado se estiver sem sinal
  e.respondWith(fetch(e.request).then(r => {
    if (r.ok && (u.origin === location.origin || u.hostname === 'unpkg.com' || u.hostname === 'cdn.sheetjs.com')) {
      const cp = r.clone(); caches.open(CACHE).then(c => c.put(e.request, cp));
    }
    return r;
  }).catch(() => caches.match(e.request, { ignoreSearch: true })));
});
