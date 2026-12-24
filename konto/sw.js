// Zeigt die Erinnerungen an. Speichert nichts zwischen und greift nicht in das Laden der Seite ein.
addEventListener('install', () => skipWaiting());
addEventListener('activate', e => e.waitUntil(clients.claim()));
addEventListener('push', e => {
  const n = e.data?.json() ?? {};
  e.waitUntil(registration.showNotification(n.titel ?? 'FSV Aufgaben', { body: n.text ?? '', tag: n.kennung, icon: 'symbol-192.png?v=3', lang: 'de' }));
});
addEventListener('notificationclick', e => {
  e.notification.close();
  e.waitUntil(clients.matchAll({ type: 'window' }).then(f => f[0] ? f[0].focus() : clients.openWindow('./')));
});
