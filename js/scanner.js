// تشغيل الكاميرا الخلفية وحلقة المسح + قواعد المطابقة
// القارئات (كلها محلية وتعمل بدون إنترنت):
//   1) BarcodeDetector المدمج في المتصفح (أندرويد/كروم) — سريع وقوي
//   2) ZXing-C++ (WebAssembly) عبر window.ZXingWASM — يقرأ الرموز المتسخة والمخدوشة
//      ويجرّب كل الاتجاهات (عمودي/أفقي/مقلوب) والألوان المعكوسة
//   3) jsQR عبر window.jsQR — احتياطي إذا تعذّر تحميل ZXing

import { extractCode } from './excel.js';

/* ===================== الكاميرا ===================== */

const CROP_RATIO = 0.75;     // قصّة الوسط = 75% من البُعد الأصغر (منطقة مربع التوجيه)
// نتناوب بين ثلاث صور من الكاميرا في كل دورة:
//   الإطار كاملاً (رموز كبيرة أو في طرف الصورة)
//   قصّة الوسط بدقة عالية (رموز بعيدة أو صغيرة)
//   قصّة الوسط بدقة منخفضة: تصغير الصورة يدمج نقاط الغبار الصغيرة مع ما حولها فيختفي أثرها
const VIEWS = [
  { crop: false, max: 1280 },
  { crop: true, max: 1080 },
  { crop: true, max: 540 },
];
const SCAN_GAP = 60;         // استراحة بين محاولتين حتى لا يسخن الهاتف

export const CAMERA_MSG = {
  denied: 'اسمح للتطبيق باستخدام الكاميرا من إعدادات المتصفح ثم أعد المحاولة',
  notFound: 'لم أجد كاميرا في هذا الجهاز',
  insecure: 'الكاميرا تحتاج فتح التطبيق عبر رابط https',
  failed: 'تعذّر تشغيل الكاميرا، أعد المحاولة',
};

let stream = null;
let videoEl = null;
let timer = null;
let generation = 0;          // لإلغاء تشغيل قديم إذا أُوقفت الكاميرا قبل أن تجهز
let tick = 0;                // عدّاد الإطارات للتناوب بين VIEWS وطرق ZXing
const canvas = document.createElement('canvas');
const c2d = canvas.getContext('2d', { willReadFrequently: true });

/* ---------- القارئ المدمج (BarcodeDetector) ---------- */
let nativeDetector = null;
const nativeReady = (async () => {
  try {
    if (!('BarcodeDetector' in window)) return;
    const formats = await window.BarcodeDetector.getSupportedFormats();
    if (formats.includes('qr_code')) nativeDetector = new window.BarcodeDetector({ formats: ['qr_code'] });
  } catch { nativeDetector = null; }
})();

/* ---------- ZXing (WebAssembly) ---------- */
let zxing = null;            // يصبح window.ZXingWASM بعد تحميل ملف wasm بنجاح
let zxingLoading = null;

// خيارات ZXing: tryRotate لكل الاتجاهات، tryDenoise لتنظيف الغبار والنقاط،
// tryInvert للرموز الفاتحة على خلفية داكنة. نبدّل الـ binarizer بين المحاولات
// لأن الإضاءة غير المتساوية تناسبها طريقة والظل/الانعكاس تناسبه أخرى
const ZX_BASE = {
  formats: ['QRCode'],
  tryHarder: true,
  tryRotate: true,
  tryInvert: true,
  tryDownscale: true,
  tryDenoise: true,
  maxNumberOfSymbols: 1,
};
const ZX_OPTS = [
  { ...ZX_BASE, binarizer: 'LocalAverage' },
  { ...ZX_BASE, binarizer: 'GlobalHistogram' },
];

function loadZXing() {
  if (zxingLoading) return zxingLoading;
  zxingLoading = (async () => {
    const Z = window.ZXingWASM;
    if (!Z) return;
    try {
      const wasmUrl = new URL('../vendor/zxing/zxing_reader.wasm', import.meta.url).href;
      Z.prepareZXingModule({
        overrides: { locateFile: (path, prefix) => (path.endsWith('.wasm') ? wasmUrl : prefix + path) },
        fireImmediately: true,
      });
      await Z.getZXingModule();
      zxing = Z;
    } catch (err) {
      console.error('تعذّر تحميل ZXing، سيُستخدم jsQR:', err);
      zxingLoading = null;   // نعيد المحاولة في التشغيل القادم
    }
  })();
  return zxingLoading;
}

/**
 * يشغّل الكاميرا الخلفية ويستدعي onCode(text) عند كل قراءة.
 * يرمي Error برسالة من CAMERA_MSG عند الفشل.
 */
export async function startCamera(video, onCode) {
  stopCamera();
  const gen = ++generation;
  loadZXing();               // يبدأ التحميل بالتوازي مع فتح الكاميرا

  if (!window.isSecureContext || !navigator.mediaDevices?.getUserMedia) {
    throw new Error(CAMERA_MSG.insecure);
  }

  let s;
  try {
    // دقة أعلى = تفاصيل أوضح للرموز الصغيرة أو المتسخة
    s = await navigator.mediaDevices.getUserMedia({
      audio: false,
      video: { facingMode: { ideal: 'environment' }, width: { ideal: 1920 }, height: { ideal: 1080 } },
    });
  } catch (err) {
    console.error(err);
    if (err.name === 'NotAllowedError' || err.name === 'SecurityError') throw new Error(CAMERA_MSG.denied);
    if (err.name === 'NotFoundError' || err.name === 'OverconstrainedError') throw new Error(CAMERA_MSG.notFound);
    throw new Error(CAMERA_MSG.failed);
  }

  // أُوقفت الكاميرا أثناء الانتظار (مثلاً غادر المستخدم الشاشة)
  if (gen !== generation) { s.getTracks().forEach((t) => t.stop()); return; }

  stream = s;
  videoEl = video;
  video.srcObject = s;
  try { await video.play(); } catch { /* autoplay+muted يكفي غالباً */ }
  tuneTrack(s.getVideoTracks()[0]);
  await nativeReady;

  const loop = async () => {
    if (gen !== generation) return;
    let text = null;
    try { text = await readFrame(video); } catch (err) { console.error(err); }
    if (gen !== generation) return;
    if (text !== null) onCode(text);
    timer = setTimeout(loop, SCAN_GAP);
  };
  loop();
}

// تركيز تلقائي مستمر (إن دعمته الكاميرا) حتى يبقى الرمز واضحاً عند الاقتراب
function tuneTrack(track) {
  try {
    const caps = track?.getCapabilities?.() || {};
    const adv = {};
    if (caps.focusMode?.includes('continuous')) adv.focusMode = 'continuous';
    if (caps.exposureMode?.includes('continuous')) adv.exposureMode = 'continuous';
    if (caps.whiteBalanceMode?.includes('continuous')) adv.whiteBalanceMode = 'continuous';
    if (Object.keys(adv).length) track.applyConstraints({ advanced: [adv] }).catch(() => {});
  } catch { /* غير مدعوم */ }
}

/** إيقاف الكاميرا وحلقة المسح (track.stop) */
export function stopCamera() {
  generation++;
  clearTimeout(timer);
  timer = null;
  if (stream) {
    stream.getTracks().forEach((t) => t.stop());
    stream = null;
  }
  if (videoEl) { videoEl.srcObject = null; videoEl = null; }
}

// يرسم جزءاً من إطار الكاميرا على الـ canvas حسب view (انظر VIEWS)
function grab(video, vw, vh, { crop, max }) {
  let sx = 0, sy = 0, sw = vw, sh = vh;
  if (crop) {
    sw = sh = Math.round(Math.min(vw, vh) * CROP_RATIO);
    sx = Math.round((vw - sw) / 2);
    sy = Math.round((vh - sh) / 2);
  }
  const scale = Math.min(1, max / Math.max(sw, sh));
  const w = Math.round(sw * scale), h = Math.round(sh * scale);
  if (canvas.width !== w) canvas.width = w;
  if (canvas.height !== h) canvas.height = h;
  c2d.drawImage(video, sx, sy, sw, sh, 0, 0, w, h);
}

// يقرأ إطاراً واحداً ويعيد نص الرمز أو null
async function readFrame(video) {
  const vw = video.videoWidth, vh = video.videoHeight;
  if (!vw || !vh || video.readyState < 2) return null;

  const n = tick++;
  const view = n % VIEWS.length;
  grab(video, vw, vh, VIEWS[view]);

  // 1) القارئ المدمج
  if (nativeDetector) {
    try {
      const found = await nativeDetector.detect(canvas);
      const hit = found.find((b) => b.rawValue);
      if (hit) return hit.rawValue;
    } catch { /* نكمل بـ ZXing */ }
  }

  const img = c2d.getImageData(0, 0, canvas.width, canvas.height);

  // 2) ZXing — بعد كل دورة كاملة على VIEWS ننتقل لطريقة binarizer الأخرى
  if (zxing) {
    const res = await zxing.readBarcodes(img, ZX_OPTS[Math.floor(n / VIEWS.length) % ZX_OPTS.length]);
    const hit = res.find((r) => r.isValid && r.text);
    return hit ? hit.text : null;
  }

  // 3) jsQR (أثناء تحميل ZXing أو إذا فشل): يجرّب الألوان العادية والمعكوسة
  const code = window.jsQR?.(img.data, img.width, img.height, { inversionAttempts: 'attemptBoth' });
  return code && code.data !== '' ? code.data : null;
}

/* ===================== قواعد المطابقة ===================== */

const REPEAT_MS = 1500;      // تجاهل نفس الرمز إذا ظهر خلال آخر ثانية ونصف
let lastCode = null;
let lastSeen = 0;

/**
 * يطبّق قواعد CONCEPT.md على رمز ممسوح ويعدّل الجلسة.
 * يعيد null إذا تم التجاهل، أو { status, code, row?, changed }
 *   status: 'ok' مطابق | 'warn' ممسوح سابقاً | 'bad' غير مسجل
 *   changed: هل تغيّرت الجلسة (تحتاج حفظاً)
 */
export function applyScan(state, raw) {
  // إذا كان الـ QR رابطاً نأخذ الرمز منه (حتى لا يُحفظ الرابط بدل رقم المادة)
  const code = extractCode(raw);
  if (!code) return null;

  // نفس الرمز ما زال أمام الكاميرا -> تجاهل (ونمدّد المهلة طالما يظهر)
  const now = Date.now();
  const repeated = code === lastCode && now - lastSeen < REPEAT_MS;
  lastCode = code;
  lastSeen = now;
  if (repeated) return null;

  const { session, index } = state;
  const rows = index.get(code);

  // غير موجود في الجدول -> يُضاف لقائمة الغير مسجل مرة واحدة
  if (!rows) {
    const known = session.unregistered.some((u) => u.code === code);
    if (!known) {
      session.unregistered.push({ code, time: now });
      session.history.push({ type: 'unreg', code });
    }
    return { status: 'bad', code, changed: !known, repeat: known };
  }

  // موجود -> أول صف غير معلَّم (للرموز المكررة في الجدول)
  const row = rows.find((r) => !session.matchedRows.includes(r));
  if (row !== undefined) {
    session.matchedRows.push(row);
    (session.matchedTimes ||= {})[row] = now;      // تاريخ ووقت الالتقاط حسب ساعة الهاتف
    session.history.push({ type: 'match', row, code });
    return { status: 'ok', code, row, changed: true };
  }

  return { status: 'warn', code, row: rows[rows.length - 1], changed: false };
}

/** يلغي آخر مسح غيّر الجلسة. يعيد العملية الملغاة أو null */
export function undoLast(state) {
  const { session } = state;
  const last = session.history.pop();
  if (!last) return null;

  if (last.type === 'match') {
    const i = session.matchedRows.lastIndexOf(last.row);
    if (i !== -1) session.matchedRows.splice(i, 1);
    if (session.matchedTimes) delete session.matchedTimes[last.row];
  } else if (last.type === 'unreg') {
    const i = session.unregistered.findIndex((u) => u.code === last.code);
    if (i !== -1) session.unregistered.splice(i, 1);
  }

  // الرمز الملغى غالباً ما زال أمام الكاميرا: نتجاهله حتى يبتعد ثانية ونصف
  // (وإلا يُمسح مرة أخرى فوراً ويُلغي التراجع)
  lastCode = last.code ?? null;
  lastSeen = Date.now();
  return last;
}
