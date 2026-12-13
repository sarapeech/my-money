// Service worker: ให้แอปเปิดใช้งานได้แม้ไม่มีอินเทอร์เน็ต
const CACHE = 'sw2-v1';
const ASSETS = ['./', './index.html', './manifest.json', './icon-192.png', './icon-512.png'];

self.addEventListener('install', (e) => {
  e.waitUntil(caches.open(CACHE).then((c) => c.addAll(ASSETS)));
  self.skipWaiting();
});

self.addEventListener('activate', (e) => {
  e.waitUntil(
    caches.keys().then((keys) =>
      Promise.all(keys.filter((k) => k !== CACHE).map((k) => caches.delete(k)))
    )
  );
  self.clients.claim();
});

// แตะการแจ้งเตือน → เปิด/โฟกัสแอป
self.addEventListener('notificationclick', (e) => {
  e.notification.close();
  e.waitUntil(
    self.clients.matchAll({ type: 'window', includeUncontrolled: true }).then((list) => {
      for (const c of list) { if ('focus' in c) return c.focus(); }
      return self.clients.openWindow('./');
    })
  );
});

self.addEventListener('fetch', (e) => {
  if (e.request.method !== 'GET') return;

  // สำคัญ: ไม่แตะคำขอไปยัง Google Apps Script / API อื่น ๆ (ต้องได้ข้อมูลสดเสมอ ห้ามเก็บแคช)
  // เก็บแคชเฉพาะไฟล์ของแอปเอง และฟอนต์
  const u = new URL(e.request.url);
  const isFont = u.hostname === 'fonts.googleapis.com' || u.hostname === 'fonts.gstatic.com';
  if (u.origin !== self.location.origin && !isFont) return;

  // หน้าเว็บหลัก: ลองโหลดจากเน็ตก่อน (จะได้เวอร์ชันใหม่เสมอ) ถ้าออฟไลน์ค่อยใช้แคช
  if (e.request.mode === 'navigate') {
    e.respondWith(
      fetch(e.request)
        .then((res) => {
          const copy = res.clone();
          caches.open(CACHE).then((c) => c.put('./index.html', copy));
          return res;
        })
        .catch(() => caches.match('./index.html'))
    );
    return;
  }

  // ไฟล์อื่น ๆ (ไอคอน ฟอนต์): ใช้แคชก่อน ถ้าไม่มีค่อยโหลดจากเน็ตแล้วเก็บแคชไว้
  e.respondWith(
    caches.match(e.request).then(
      (cached) =>
        cached ||
        fetch(e.request).then((res) => {
          if (res && res.status === 200) {
            const copy = res.clone();
            caches.open(CACHE).then((c) => c.put(e.request, copy));
          }
          return res;
        })
    )
  );
});
