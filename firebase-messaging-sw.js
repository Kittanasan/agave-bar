/* Service worker สำหรับ Web Push (Firebase Cloud Messaging)
   ค่า Firebase ส่งมาทาง ?cfg= ตอน register จาก index.html จึงไม่ต้องแก้ไฟล์นี้
   แจ้งเตือนที่ส่งมาแบบ webpush.notification จะถูก Firebase SDK แสดงให้อัตโนมัติ */
importScripts('https://www.gstatic.com/firebasejs/10.12.2/firebase-app-compat.js');
importScripts('https://www.gstatic.com/firebasejs/10.12.2/firebase-messaging-compat.js');

let cfg = null;
try { cfg = JSON.parse(new URL(self.location.href).searchParams.get('cfg')); } catch (e) { cfg = null; }

if (cfg) {
  firebase.initializeApp(cfg);
  firebase.messaging();
}

self.addEventListener('install', () => self.skipWaiting());
self.addEventListener('activate', (e) => e.waitUntil(self.clients.claim()));
/* การแตะแจ้งเตือน: Firebase SDK เปิดลิงก์จาก webpush.fcm_options.link ที่ Apps Script ส่งมาให้เอง */
