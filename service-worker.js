// غيّر رقم الإصدار عند أي تعديل في الملفات حتى يُحدَّث الكاش عند المستخدمين
const CACHE = 'qr-checker-v75';

// كل ملفات التطبيق (مسارات نسبية لتعمل على أي استضافة أو مجلد فرعي)
const FILES = [
  './',   // الصفحة الرئيسية (بدون index.html لأن Cloudflare يحوّله إلى / )
  './manifest.json',
  './css/style.css',
  './js/app.js',
  './js/excel.js',
  './js/scanner.js',
  './js/store.js',
  './js/dept.js',
  './js/feedback.js',
  './js/backup.js',
  './js/share.js',
  './vendor/exceljs.min.js',
  './vendor/jsQR.js',
  './vendor/zxing/zxing-reader.js',
  './vendor/zxing/zxing_reader.wasm',
  './vendor/fonts/tajawal-400-arabic.woff2',
  './vendor/fonts/tajawal-400-latin.woff2',
  './vendor/fonts/tajawal-500-arabic.woff2',
  './vendor/fonts/tajawal-500-latin.woff2',
  './vendor/fonts/tajawal-700-arabic.woff2',
  './vendor/fonts/tajawal-700-latin.woff2',
  './vendor/fonts/tajawal-800-arabic.woff2',
  './vendor/fonts/tajawal-800-latin.woff2',
  './icons/icon-192.png',
  './icons/icon-512.png',
];

// التثبيت: تخزين كل الملفات مسبقاً
self.addEventListener('install', (event) => {
  // cache: 'reload' يتجاوز كاش المتصفح حتى نخزّن أحدث نسخة فعلاً
  event.waitUntil(
    caches.open(CACHE).then((cache) =>
      cache.addAll(FILES.map((f) => new Request(f, { cache: 'reload' }))))
  );
  self.skipWaiting();
});

// التفعيل: حذف الكاشات القديمة
self.addEventListener('activate', (event) => {
  event.waitUntil(
    caches.keys().then((keys) =>
      Promise.all(keys.filter((k) => k !== CACHE).map((k) => caches.delete(k)))
    )
  );
  self.clients.claim();
});

// الطلبات: من الكاش أولاً، وإذا لم يوجد فمن الشبكة
self.addEventListener('fetch', (event) => {
  const req = event.request;
  if (req.method !== 'GET' || new URL(req.url).origin !== location.origin) return;

  event.respondWith(
    caches.match(req.mode === 'navigate' ? './' : req, { ignoreSearch: true }).then((cached) => {
      if (cached) return cached;
      return fetch(req).catch(() => {
        // أوفلاين: أي فتح لصفحة يعيد الصفحة الرئيسية
        if (req.mode === 'navigate') return caches.match('./');
        return Response.error();
      });
    })
  );
});
