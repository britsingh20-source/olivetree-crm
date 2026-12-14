// Olivetree Closing Desk — reminders
self.addEventListener('install', () => self.skipWaiting());
self.addEventListener('activate', e => e.waitUntil(self.clients.claim()));
self.addEventListener('push', e => {
  let d = {};
  try { d = e.data ? e.data.json() : {}; } catch (_) { d = { title: 'Olivetree', body: e.data && e.data.text() }; }
  e.waitUntil(self.registration.showNotification(d.title || 'Olivetree Closing Desk', {
    body: d.body || '', tag: d.tag || 'cd', renotify: true, icon: 'icon-192.png', badge: 'icon-192.png', data: { url: d.url || './closing.html' }
  }));
});
self.addEventListener('notificationclick', e => {
  e.notification.close();
  const url = new URL((e.notification.data && e.notification.data.url) || './closing.html', self.registration.scope).href;
  e.waitUntil(clients.matchAll({ type: 'window', includeUncontrolled: true }).then(list => {
    for (const c of list) if (c.url.includes('closing.html')) { c.navigate(url); return c.focus(); }
    return clients.openWindow(url);
  }));
});
