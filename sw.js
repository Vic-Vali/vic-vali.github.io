// Service worker : garde une copie du site pour qu'il s'ouvre même avec peu de réseau (jour J au domaine).
const CACHE = 'vv-v1';
const BASE = ['/', '/index.html', '/manifest.webmanifest', '/img/icon-192.png', '/img/icon-512.png', '/img/apple-touch-icon.png'];
self.addEventListener('install', e => { e.waitUntil(caches.open(CACHE).then(c => c.addAll(BASE)).then(() => self.skipWaiting())); });
self.addEventListener('activate', e => { e.waitUntil(caches.keys().then(k => Promise.all(k.filter(x => x !== CACHE).map(x => caches.delete(x)))).then(() => self.clients.claim())); });
self.addEventListener('fetch', e => {
  const r = e.request;
  if (r.method !== 'GET') return;                       // les réponses (POST vers Google) ne passent pas par ici
  const u = new URL(r.url);
  if (r.mode === 'navigate') {                          // pages : réseau d'abord, copie si pas de réseau
    e.respondWith(fetch(r).then(res => { const c = res.clone(); caches.open(CACHE).then(k => k.put(r, c)); return res; })
      .catch(() => caches.match(r).then(m => m || caches.match('/index.html'))));
    return;
  }
  if (u.origin === location.origin || /fonts\.(googleapis|gstatic)\.com$/.test(u.hostname)) {   // polices, icônes : copie d'abord
    e.respondWith(caches.match(r).then(m => m || fetch(r).then(res => { if (res.ok || res.type === 'opaque') { const c = res.clone(); caches.open(CACHE).then(k => k.put(r, c)); } return res; })));
  }
});
