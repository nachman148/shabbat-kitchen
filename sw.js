const CACHE_NAME = 'shabbat-kitchen-v2.2';
const CORE_ASSETS = ['./', './index.html', './manifest.json?v=2.0.1', './icon-192.png?v=2.0.1', './icon-512.png?v=2.0.1', './recipe-cards/caramel-biscuit-snack.jpg'];

self.addEventListener('install', (event) => {
  self.skipWaiting();
  event.waitUntil(
    caches.open(CACHE_NAME).then((cache) => cache.addAll(CORE_ASSETS)).catch(() => {})
  );
});

self.addEventListener('activate', (event) => {
  event.waitUntil(
    caches.keys().then((keys) =>
      Promise.all(keys.filter((k) => k !== CACHE_NAME).map((k) => caches.delete(k)))
    ).then(() => self.clients.claim())
  );
});

self.addEventListener('fetch', (event) => {
  if (event.request.method !== 'GET') return;
  const req = event.request;
  const isFreshAsset = req.mode === 'navigate' || (req.url && /\/(?:index\.html|manifest\.json|icon-\d+\.png)?(?:\?.*)?$/.test(req.url));
  event.respondWith(
    fetch(req, isFreshAsset ? { cache: 'no-cache' } : undefined)
      .then((res) => {
        if (res && res.status === 200 && res.type === 'basic') {
          const clone = res.clone();
          caches.open(CACHE_NAME).then((cache) => cache.put(req, clone)).catch(() => {});
        }
        return res;
      })
      .catch(() => caches.match(req))
  );
});

self.addEventListener('notificationclick', (event) => {
  const action = event.action || '';
  const data = event.notification.data || {};
  if (event.notification.tag !== 'kitchen-timer-active') {
    event.notification.close();
  }
  event.waitUntil(
    self.clients.matchAll({ type: 'window', includeUncontrolled: true }).then((clients) => {
      if (action === 'stop') {
        clients.forEach((c) => c.postMessage({ type: 'STOP_ALARMS' }));
        if (clients.length > 0) return clients[0].focus();
        return self.clients.openWindow('./');
      }
      if (action === 'snooze2') {
        clients.forEach((c) => c.postMessage({ type: 'SNOOZE_ALARMS', minutes: 2 }));
        if (clients.length > 0) return clients[0].focus();
        return self.clients.openWindow('./');
      }
      if (clients.length > 0) return clients[0].focus();
      if (data.type === 'timer-done' && data.label) {
        return self.clients.openWindow(`./?alarm=${encodeURIComponent(data.label)}`);
      }
      return self.clients.openWindow('./');
    })
  );
});
