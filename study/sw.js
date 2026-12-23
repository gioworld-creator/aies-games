/* 오늘의 학습 — 알림 클릭 처리용 서비스 워커 (캐시는 하지 않아요) */
self.addEventListener('install', () => self.skipWaiting());
self.addEventListener('activate', e => e.waitUntil(self.clients.claim()));
self.addEventListener('notificationclick', e => {
  e.notification.close();
  const url = (e.notification.data && e.notification.data.url) || self.registration.scope;
  e.waitUntil(self.clients.matchAll({ type: 'window', includeUncontrolled: true }).then(list => {
    const base = url.split('#')[0];
    for (const c of list) if (c.url.split('#')[0] === base && 'focus' in c) { c.navigate && url.includes('#') && c.navigate(url).catch(() => {}); return c.focus(); }
    return self.clients.openWindow(url);
  }));
});
