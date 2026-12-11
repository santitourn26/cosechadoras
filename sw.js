// Service worker: guarda la app en el teléfono para que abra sin señal.
const VERSION = 'cos-v15';
const ARCHIVOS = ['./', 'index.html', 'styles.css', 'config.js', 'excel.js', 'km.js', 'plantillas/km.docx', 'core.js', 'graph.js', 'app.js',
  'manifest.webmanifest', 'icons/icon-192.png', 'icons/icon-512.png', 'icons/apple-touch-icon.png', 'icons/logo-blanco.png', 'icons/ondas.jpg',
  'fonts/lato-latin-400-normal.woff2', 'fonts/lato-latin-700-normal.woff2', 'fonts/lato-latin-900-normal.woff2',
  'vendor/msal-browser.min.js', 'vendor/exceljs.min.js', 'vendor/jszip.min.js'];
self.addEventListener('install', e => {
  e.waitUntil(caches.open(VERSION).then(c => c.addAll(ARCHIVOS.map(u => new Request(u, { cache: 'no-cache' })))).then(() => self.skipWaiting()));
});
self.addEventListener('activate', e => {
  e.waitUntil(caches.keys().then(ks => Promise.all(ks.filter(k => k !== VERSION).map(k => caches.delete(k)))).then(() => self.clients.claim()));
});
self.addEventListener('fetch', e => {
  const u = new URL(e.request.url);
  if (e.request.method !== 'GET' || u.origin !== location.origin) return; // Microsoft/Graph: directo a la red
  // Navegación (incluye la vuelta del login con ?code=...): red primero, si no hay señal la copia guardada
  if (e.request.mode === 'navigate') {
    const red = fetch(e.request, { cache: 'no-cache' }).then(r => { const cp = r.clone(); caches.open(VERSION).then(c => c.put('index.html', cp)); return r; });
    const tarde = new Promise(res => setTimeout(res, 3000)).then(() => caches.match('index.html'));
    e.respondWith(Promise.race([red.catch(() => caches.match('index.html')), tarde.then(h => h || red)]).then(r => r || red));
    return;
  }
  // Resto: primero la red (así los cambios, como config.js, se ven enseguida);
  // si no hay señal o tarda más de 3 s, la copia guardada.
  e.respondWith(redPrimero(e.request));
});
function redPrimero(req) {
  const red = fetch(req, { cache: 'no-cache' }).then(r => { if (r.ok) { const cp = r.clone(); caches.open(VERSION).then(c => c.put(req, cp)); } return r; });
  const tarde = new Promise(res => setTimeout(res, 3000)).then(() => caches.match(req, { ignoreSearch: true }));
  return Promise.race([red.catch(() => caches.match(req, { ignoreSearch: true })), tarde.then(h => h || red)])
    .then(r => r || red);
}
