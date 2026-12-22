/* Yankee Office – offline režim */
importScripts('js/files.js');
const CACHE = 'yankee-office-' + APP_VERSION;

self.addEventListener('install', e => {
  e.waitUntil(caches.open(CACHE).then(c => c.addAll(APP_FILES)).then(() => self.skipWaiting()));
});
self.addEventListener('activate', e => {
  e.waitUntil(caches.keys().then(keys => Promise.all(keys.filter(k => k.startsWith('yankee-office-') && k !== CACHE).map(k => caches.delete(k))))
    .then(() => self.clients.claim()));
});
self.addEventListener('fetch', e => {
  const url = new URL(e.request.url);
  if (e.request.method !== 'GET' || url.origin !== location.origin || url.pathname.includes('/__')) return; // Google API ide vždy cez sieť
  if (location.hostname === 'localhost') {
    // Vlastný počítač: súbory sú po ruke, preto vždy aktuálna verzia (po aktualizácii netreba nič obnovovať)
    e.respondWith(fetch(e.request).catch(() => caches.match(e.request, { ignoreSearch: true }).then(hit => hit || Response.error())));
    return;
  }
  e.respondWith(
    caches.match(e.request, { ignoreSearch: true }).then(hit => hit || fetch(e.request).then(res => {
      if (res.ok) { const copy = res.clone(); caches.open(CACHE).then(c => c.put(e.request, copy)); }
      return res;
    }))
  );
});
