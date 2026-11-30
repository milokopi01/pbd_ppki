// e-PBD service worker v29: halaman diambil dari rangkaian dahulu (data sentiasa terkini),
// salinan simpanan hanya digunakan bila tiada internet.
const CACHE = 'epbd-v29';
const SHELL = ['./', './index.html', './manifest.json', './icon-192.png', './icon-512.png'];
self.addEventListener('install', e => { e.waitUntil(caches.open(CACHE).then(c => c.addAll(SHELL)).catch(()=>{})); self.skipWaiting(); });
self.addEventListener('activate', e => { e.waitUntil(caches.keys().then(k => Promise.all(k.filter(n => n !== CACHE).map(n => caches.delete(n))))); self.clients.claim(); });
self.addEventListener('fetch', e => {
  const u = new URL(e.request.url);
  if (e.request.method !== 'GET' || u.origin !== self.location.origin) return; // hanya fail app sendiri disimpan
  e.respondWith(fetch(e.request).then(r => { if(r.ok){ const c = r.clone(); caches.open(CACHE).then(x => x.put(e.request, c)); } return r; }) // v29: hanya cache respons OK — 404/500 tidak lagi dicache
    .catch(() => caches.match(e.request).then(r => r || caches.match('./index.html'))));
});
