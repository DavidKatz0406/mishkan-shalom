/* משכן שלום – Service Worker להתראות.
   השרת שולח push ריק; כאן מושכים מהשרת את תוכן ההתראה האחרונה ומציגים אותה. */
const API = 'https://script.google.com/macros/s/AKfycbzWfrqZTjPD0yoKtHPXVNeJHwiQFFJcv1saUoKslNdPiH3oeYtKZXsUHywrgacm75YWPA/exec';
const DEVICE = new URL(self.location.href).searchParams.get('d') || '';

self.addEventListener('install', () => self.skipWaiting());
self.addEventListener('activate', e => e.waitUntil(self.clients.claim()));

self.addEventListener('push', e => {
  e.waitUntil((async () => {
    let n = {id: 'mk', t: 'משכן שלום', b: 'יש עדכון חדש באפליקציה'};
    try {
      const r = await fetch(API + '?inbox=' + encodeURIComponent(DEVICE) + '&t=' + Date.now());
      const j = await r.json();
      if (j && j.n) n = j.n;
    } catch (err) { /* מציגים הודעה כללית */ }
    await self.registration.showNotification(n.t, {
      body: n.b, icon: 'icon-192.png', badge: 'icon-192.png', tag: n.id, lang: 'he', dir: 'rtl', data: {url: './'}
    });
  })());
});

self.addEventListener('notificationclick', e => {
  e.notification.close();
  e.waitUntil(self.clients.matchAll({type: 'window', includeUncontrolled: true}).then(ws => {
    for (const w of ws) if ('focus' in w) return w.focus();
    return self.clients.openWindow('./');
  }));
});
