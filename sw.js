// sw.js : garde l'interface Archeus en cache pour qu'elle s'ouvre vite, même sans réseau.
// Les données (OneDrive, mails) ne sont jamais mises en cache : elles viennent toujours de Microsoft.
const CACHE = 'archeus-v17';
const FICHIERS = ['./', 'index.html', 'mobile.css', 'mobile.js', 'manifest.webmanifest', 'icon-192.png', 'icon-512.png', 'fonts/CormorantGaramond-300-normal.ttf', 'fonts/CormorantGaramond-400-italic.ttf', 'fonts/CormorantGaramond-400-normal.ttf', 'fonts/Montserrat-400-normal.ttf', 'fonts/Montserrat-500-normal.ttf'];
self.addEventListener('install', e => { e.waitUntil(caches.open(CACHE).then(c => c.addAll(FICHIERS)).then(() => self.skipWaiting())); });
self.addEventListener('activate', e => { e.waitUntil(caches.keys().then(ks => Promise.all(ks.filter(k => k !== CACHE).map(k => caches.delete(k)))).then(() => self.clients.claim())); });
self.addEventListener('fetch', e => {
  const u = new URL(e.request.url);
  if (e.request.method !== 'GET' || u.origin !== location.origin) return; // Microsoft, MSAL : toujours en direct
  // Réseau d'abord (pour avoir la dernière version), cache si hors ligne
  e.respondWith(fetch(e.request).then(r => { const c = r.clone(); caches.open(CACHE).then(x => x.put(e.request, c)); return r; }).catch(() => caches.match(e.request).then(r => r || caches.match('index.html'))));
});