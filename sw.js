// 華森行程通報 Service Worker v9
const CACHE = 'huasen-v9';

self.addEventListener('install', e => { self.skipWaiting(); });

self.addEventListener('activate', e => {
  e.waitUntil(
    caches.keys()
      .then(keys => Promise.all(keys.filter(k => k !== CACHE).map(k => caches.delete(k))))
      .then(() => clients.claim())
  );
});

// 網路優先：有網路一律拿最新版，離線才用快取
self.addEventListener('fetch', e => {
  if (e.request.method !== 'GET') return;
  const u = e.request.url;
  if (u.includes('script.google.com') || u.includes('googleusercontent.com') ||
      u.includes('fonts.googleapis.com') || u.includes('fonts.gstatic.com')) return;
  e.respondWith(
    fetch(e.request).then(res => {
      if (res && res.status === 200 && res.type !== 'opaque') {
        const copy = res.clone();
        caches.open(CACHE).then(c => c.put(e.request, copy));
      }
      return res;
    }).catch(() => caches.match(e.request).then(r => r || new Response('Offline', {status:503})))
  );
});
