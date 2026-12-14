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
const SCAN_GAP = 30;         // استراحة قصيرة بين محاولتين حتى لا يسخن الهاتف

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
  maxNumberOfSymbols: 4,     // كل الرموز الظاهرة، حتى لا يحجب رمزٌ ممسوح سابقاً الرمزَ الجديد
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
  setupZoom(s.getVideoTracks()[0]);
  setupTorch(s.getVideoTracks()[0]);
  await nativeReady;

  const loop = async () => {
    if (gen !== generation) return;
    let text = null;
    try { text = pickCode(await readFrame(video)); } catch (err) { console.error(err); }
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

/* ---------- التكبير والتصغير (قرص الإصبعين) ----------
   إذا دعمت الكاميرا التكبير (zoom) نستخدم تكبيرها الحقيقي (أوضح للرموز البعيدة).
   وإلا تكبير رقمي: نكبّر الفيديو بالـ CSS ونحلّل نفس الجزء الظاهر فقط */
const DIGITAL_MAX = 4;
let zoomTrack = null;        // track الكاميرا إذا كانت تدعم zoom
let zoom = { min: 1, max: DIGITAL_MAX, value: 1, native: false };
let digitalZoom = 1;         // نسبة القصّ الرقمي من الإطار عند التحليل
let zoomBusy = false, zoomNext = null;

function setupZoom(track) {
  zoomTrack = null;
  digitalZoom = 1;
  zoom = { min: 1, max: DIGITAL_MAX, value: 1, native: false };
  try {
    const caps = track?.getCapabilities?.() || {};
    if (caps.zoom && caps.zoom.max > caps.zoom.min) {
      const cur = track.getSettings?.().zoom ?? caps.zoom.min;
      zoomTrack = track;
      zoom = { min: caps.zoom.min, max: caps.zoom.max, value: cur, native: true };
    }
  } catch { /* غير مدعوم: تكبير رقمي */ }
  if (videoEl) videoEl.style.transform = '';
}

/** حالة التكبير الحالية: { min, max, value, native } */
export function getZoom() { return { ...zoom }; }

/** يضبط التكبير (يُقصّ ضمن الحدود). يعيد القيمة المطبّقة */
export function setZoom(value) {
  const v = Math.min(zoom.max, Math.max(zoom.min, value));
  zoom.value = v;
  if (zoom.native) {
    // نطبّق آخر قيمة فقط حتى لا تتراكم الطلبات أثناء حركة الإصبعين
    zoomNext = v;
    if (!zoomBusy) applyNativeZoom();
  } else {
    digitalZoom = v;
    if (videoEl) videoEl.style.transform = v > 1 ? `scale(${v})` : '';
  }
  return v;
}

async function applyNativeZoom() {
  zoomBusy = true;
  while (zoomNext !== null && zoomTrack) {
    const v = zoomNext;
    zoomNext = null;
    try { await zoomTrack.applyConstraints({ advanced: [{ zoom: v }] }); } catch { /* تجاهل */ }
  }
  zoomBusy = false;
}

/* ---------- الفلاش (torch) ----------
   مدعوم غالباً في أندرويد/كروم. في الآيفون حسب إصدار iOS، وإن لم يُدعم يبقى الزر مخفياً */
let torchTrack = null;
let torchOn = false;

function setupTorch(track) {
  torchTrack = null;
  torchOn = false;
  try {
    if (track?.getCapabilities?.().torch) torchTrack = track;
  } catch { /* غير مدعوم */ }
}

/** هل تدعم الكاميرا الحالية الفلاش؟ */
export function hasTorch() { return torchTrack !== null; }

/** يشغّل/يطفئ الفلاش. يعيد الحالة الفعلية بعد المحاولة */
export async function setTorch(on) {
  if (!torchTrack) return false;
  try {
    await torchTrack.applyConstraints({ advanced: [{ torch: !!on }] });
    torchOn = !!on;
  } catch (err) {
    console.error('تعذّر تغيير الفلاش:', err);
  }
  return torchOn;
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
  if (videoEl) { videoEl.srcObject = null; videoEl.style.transform = ''; videoEl = null; }
  zoomTrack = null;
  zoomNext = null;
  torchTrack = null;          // إيقاف الـ track يطفئ الفلاش تلقائياً
  torchOn = false;
}

// يرسم جزءاً من إطار الكاميرا على الـ canvas حسب view (انظر VIEWS)
// مع التكبير الرقمي نحلّل الجزء الأوسط الظاهر على الشاشة فقط
function grab(video, vw, vh, { crop, max }) {
  let sw = vw / digitalZoom, sh = vh / digitalZoom;
  if (crop) sw = sh = Math.min(sw, sh) * CROP_RATIO;
  sw = Math.round(sw); sh = Math.round(sh);
  const sx = Math.round((vw - sw) / 2), sy = Math.round((vh - sh) / 2);
  const scale = Math.min(1, max / Math.max(sw, sh));
  const w = Math.round(sw * scale), h = Math.round(sh * scale);
  if (canvas.width !== w) canvas.width = w;
  if (canvas.height !== h) canvas.height = h;
  c2d.drawImage(video, sx, sy, sw, sh, 0, 0, w, h);
}

// بُعد مركز الرمز عن منتصف الصورة (0 = في المنتصف)؛ لترتيب الرموز حسب ما يصوّبه المستخدم
function centerDist(points) {
  if (!points?.length) return 1;
  const x = points.reduce((a, p) => a + p.x, 0) / points.length;
  const y = points.reduce((a, p) => a + p.y, 0) / points.length;
  return Math.hypot(x / canvas.width - 0.5, y / canvas.height - 0.5);
}

const byCenter = (list) => list.sort((a, b) => a.d - b.d).map((c) => c.text);

// يقرأ إطاراً واحداً ويعيد نصوص كل الرموز الظاهرة، الأقرب للمنتصف أولاً
async function readFrame(video) {
  const vw = video.videoWidth, vh = video.videoHeight;
  if (!vw || !vh || video.readyState < 2) return [];

  const n = tick++;
  const view = n % VIEWS.length;
  grab(video, vw, vh, VIEWS[view]);

  // 1) القارئ المدمج: نكتفي بنتيجته إذا وجد رمزاً جديداً، وإلا نكمل بـ ZXing
  //    (ربما يرى الرمز الممسوح سابقاً فقط ويفوته الرمز الجديد بجانبه)
  if (nativeDetector) {
    try {
      const found = await nativeDetector.detect(canvas);
      const codes = byCenter(found.filter((b) => b.rawValue)
        .map((b) => ({ text: b.rawValue, d: centerDist(b.cornerPoints) })));
      if (codes.some(isFresh)) return codes;
    } catch { /* نكمل بـ ZXing */ }
  }

  const img = c2d.getImageData(0, 0, canvas.width, canvas.height);

  // 2) ZXing — بعد كل دورة كاملة على VIEWS ننتقل لطريقة binarizer الأخرى
  if (zxing) {
    const res = await zxing.readBarcodes(img, ZX_OPTS[Math.floor(n / VIEWS.length) % ZX_OPTS.length]);
    return byCenter(res.filter((r) => r.isValid && r.text).map((r) => {
      const p = r.position;
      return { text: r.text, d: centerDist(p && [p.topLeft, p.topRight, p.bottomLeft, p.bottomRight]) };
    }));
  }

  // 3) jsQR (أثناء تحميل ZXing أو إذا فشل): يجرّب الألوان العادية والمعكوسة
  const code = window.jsQR?.(img.data, img.width, img.height, { inversionAttempts: 'attemptBoth' });
  return code && code.data !== '' ? [code.data] : [];
}

/* ===================== قواعد المطابقة ===================== */

const REPEAT_MS = 1500;      // تجاهل نفس الرمز إذا ظهر خلال آخر ثانية ونصف
// الرموز التي ما زالت أمام الكاميرا: code -> آخر مرة ظهر فيها.
// لكل رمز مهلته الخاصة، حتى لا يمنع رمزٌ ممسوح ما زال ظاهراً مسحَ رمز جديد بجانبه
const recent = new Map();

// هل الرمز جديد (ليس ممسوحاً قبل لحظات وما زال ظاهراً)؟
function isFresh(raw) {
  const code = extractCode(raw);
  if (!code) return false;
  const t = recent.get(code);
  return t === undefined || Date.now() - t >= REPEAT_MS;
}

/**
 * من الرموز الظاهرة في الإطار (الأقرب للمنتصف أولاً) يختار أول رمز جديد.
 * الرموز الممسوحة قبل لحظات وما زالت ظاهرة تُمدَّد مهلتها وتُتجاهل.
 */
function pickCode(raws) {
  const now = Date.now();
  for (const [c, t] of recent) if (now - t >= REPEAT_MS) recent.delete(c);
  let pick = null;
  for (const raw of raws) {
    const code = extractCode(raw);
    if (!code) continue;
    if (recent.has(code)) recent.set(code, now);     // ما زال أمام الكاميرا
    else if (pick === null) pick = raw;
  }
  if (pick !== null) recent.set(extractCode(pick), now);
  return pick;
}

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

  // تكرار نفس الرمز وهو أمام الكاميرا يُصفّى مسبقاً في pickCode
  const now = Date.now();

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
  if (last.code) recent.set(last.code, Date.now());
  return last;
}
