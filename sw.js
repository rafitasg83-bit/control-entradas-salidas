/* ==========================================================================
   Aulya Pass · Service Worker para notificaciones en Android y EducaAndOS
   Necesario en Chrome/Chromium para Android (paneles interactivos y tablets),
   donde `new Notification()` lanza error y se requiere `showNotification()`.
   © 2026 Rafael Sánchez Guzmán. Todos los derechos reservados.
   ========================================================================== */

self.addEventListener('install', () => {
  self.skipWaiting();
});

self.addEventListener('activate', (event) => {
  event.waitUntil(self.clients.claim());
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
