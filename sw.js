/* ==========================================================================
   Aulya Pass · Service Worker (Offline App Shell + Notificaciones Android/EducaAndOS)
   - Cachea la app para que la tablet de recepción siga abriendo aunque caiga el Wi-Fi.
   - Mantiene `notificationclick` para Chrome/Chromium Android (paneles y tablets).
   © 2026 Rafael Sánchez Guzmán. Todos los derechos reservados.
   ========================================================================== */

const CACHE_NAME = 'aulya-pass-v10';
const ASSETS = [
  './',
  './index.html',
  './styles.css?v=7',
  './aulya-license.css?v=8',
  './aulya-license-config.js?v=4',
  './aulya-license.js?v=9',
  './classroom-alerts.js?v=2',
  './qr-svg.js?v=1',
  './app.js?v=6',
  './aula.html',
  './aula.js',
  './manifest.json?v=3',
  './icons/aulya-logo.png?v=4',
  './icons/icon-192.png?v=3',
  './icons/icon-512.png?v=3',
  './icons/apple-touch-icon.png?v=3',
  './icons/favicon-32.png?v=3'
];

self.addEventListener('install', (event) => {
  event.waitUntil(
    caches.open(CACHE_NAME)
      .then((cache) => Promise.all(
        ASSETS.map((url) => fetch(new Request(url, { cache: 'reload' }))
          .then((res) => (res && res.ok ? cache.put(url, res) : null))
          .catch(() => null))
      ))
      .then(() => self.skipWaiting())
  );
});

self.addEventListener('activate', (event) => {
  event.waitUntil(
    caches.keys()
      .then((keys) => Promise.all(keys.filter((k) => k !== CACHE_NAME).map((k) => caches.delete(k))))
      .then(() => self.clients.claim())
  );
});

self.addEventListener('fetch', (event) => {
  if (event.request.method !== 'GET') return;
  const reqUrl = new URL(event.request.url);
  if (reqUrl.origin !== self.location.origin) return;

  const isStaticIcon = /\.(png|jpg|jpeg|webp|svg|ico)$/i.test(reqUrl.pathname);

  if (isStaticIcon) {
    event.respondWith(
      caches.match(event.request).then((cached) => cached || fetch(event.request).then((res) => {
        if (res && res.status === 200 && res.type === 'basic') {
          const copy = res.clone();
          caches.open(CACHE_NAME).then((cache) => cache.put(event.request, copy));
        }
        return res;
      }))
    );
    return;
  }

  // Network-First for HTML/JS/CSS/JSON so updates apply immediately while offline tablets still work
  event.respondWith(
    fetch(event.request, { cache: 'no-cache' })
      .then((res) => {
        if (res && res.status === 200 && res.type === 'basic') {
          const copy = res.clone();
          caches.open(CACHE_NAME).then((cache) => cache.put(event.request, copy));
        }
        return res;
      })
      .catch(() => caches.match(event.request))
  );
});

self.addEventListener('notificationclick', (event) => {
  event.notification.close();
  const targetUrl = (event.notification.data && event.notification.data.url) || './aula.html';

  event.waitUntil(
    self.clients.matchAll({ type: 'window', includeUncontrolled: true }).then((clientList) => {
      for (const client of clientList) {
        if (client.url && client.url.includes('aula.html') && 'focus' in client) {
          return client.focus();
        }
      }
      if (self.clients.openWindow) {
        return self.clients.openWindow(targetUrl);
      }
      return undefined;
    })
  );
});
