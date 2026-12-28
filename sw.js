/* Service Worker: hält nur die App-Dateien offline bereit. Kontaktdaten werden nie zwischengespeichert
   (Aufrufe an Microsoft Graph gehen an eine andere Adresse und laufen nicht über diesen Cache). */
const CACHE = 'kontaktbasis-v7';
const FILES = ['./', 'index.html', 'i18n.js', 'i18n-en.js', 'config.js', 'google.js', 'store-google.js', 'store.js', 'vendor/msal-browser.min.js', 'vendor/xlsx.full.min.js', 'vendor/fonts/fonts.css', 'vendor/leaflet/leaflet.js', 'vendor/leaflet/leaflet.css', 'manifest.webmanifest', 'icons/icon-192.png', 'icons/apple-touch-icon.png'];
self.addEventListener('install', e => { e.waitUntil(caches.open(CACHE).then(c => c.addAll(FILES))); self.skipWaiting(); });
self.addEventListener('activate', e => { e.waitUntil(caches.keys().then(ks => Promise.all(ks.filter(k => k !== CACHE).map(k => caches.delete(k))))); self.clients.claim(); });
self.addEventListener('fetch', e => {
  const u = new URL(e.request.url);
  if (e.request.method !== 'GET' || u.origin !== location.origin || u.pathname.endsWith('version.json')) return;
  // erst Netz, bei fehlender Verbindung Cache
  e.respondWith(fetch(e.request).then(r => { const c = r.clone(); caches.open(CACHE).then(cc => cc.put(e.request, c)); return r; }).catch(() => caches.match(e.request, { ignoreSearch: true })));
});
