/* Service worker สำหรับติดตั้งเป็นแอป (PWA)
 * - เก็บเฉพาะไฟล์ของตัวแอป (HTML/JS/ไอคอน) ในเครื่อง
 * - ไม่เก็บข้อมูลผู้รับบริการ: คำขอไปยัง Supabase และเว็บภายนอกอื่นๆ ผ่านตรงไปยังเครือข่ายเสมอ
 * - ใช้แบบ network-first: มีอินเทอร์เน็ตจะได้เวอร์ชันล่าสุดเสมอ
 */
const CACHE = 'clinic-lis-v1';
const APP_FILES = [
  './', './index.html', './report.html', './config.js',
  './js/server.js', './js/gas-shim.js', './manifest.webmanifest',
  './icons/icon-192.png', './icons/icon-512.png'
];

self.addEventListener('install', event => {
  event.waitUntil(caches.open(CACHE).then(c => c.addAll(APP_FILES)).then(() => self.skipWaiting()));
});

self.addEventListener('activate', event => {
  event.waitUntil(
    caches.keys()
      .then(keys => Promise.all(keys.filter(k => k !== CACHE).map(k => caches.delete(k))))
      .then(() => self.clients.claim())
  );
});

self.addEventListener('fetch', event => {
  const req = event.request;
  const url = new URL(req.url);
  if (req.method !== 'GET' || url.origin !== self.location.origin) return; // Supabase/CDN ไม่ผ่าน cache นี้
  event.respondWith(
    fetch(req)
      .then(res => {
        if (res.ok && !url.search) {
          const copy = res.clone();
          caches.open(CACHE).then(c => c.put(req, copy));
        }
        return res;
      })
      .catch(() => caches.match(req, { ignoreSearch: true }).then(r => r || caches.match('./index.html')))
  );
});
