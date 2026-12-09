// تشغيل الكاميرا الخلفية وحلقة المسح بـ jsQR + قواعد المطابقة
// jsQR محمَّل كملف محلي ومتاح عبر window.jsQR

import { extractCode } from './excel.js';

/* ===================== الكاميرا ===================== */

const SCAN_WIDTH = 640;      // تصغير الإطار قبل التحليل لتجنب سخونة الهاتف
const SCAN_INTERVAL = 100;   // ~10 مرات بالثانية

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
const canvas = document.createElement('canvas');
const c2d = canvas.getContext('2d', { willReadFrequently: true });

/**
 * يشغّل الكاميرا الخلفية ويستدعي onCode(text) عند كل قراءة.
 * يرمي Error برسالة من CAMERA_MSG عند الفشل.
 */
export async function startCamera(video, onCode) {
  stopCamera();
  const gen = ++generation;

  if (!window.isSecureContext || !navigator.mediaDevices?.getUserMedia) {
    throw new Error(CAMERA_MSG.insecure);
  }

  let s;
  try {
    s = await navigator.mediaDevices.getUserMedia({
      audio: false,
      video: { facingMode: { ideal: 'environment' }, width: { ideal: 1280 }, height: { ideal: 720 } },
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

  const loop = () => {
    if (gen !== generation) return;
    const text = readFrame(video);
    if (text !== null) onCode(text);
    timer = setTimeout(loop, SCAN_INTERVAL);
  };
  loop();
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

// يقرأ إطاراً واحداً ويعيد نص الرمز أو null
function readFrame(video) {
  const vw = video.videoWidth, vh = video.videoHeight;
  if (!vw || !vh || video.readyState < 2) return null;

  const scale = Math.min(1, SCAN_WIDTH / vw);
  const w = Math.round(vw * scale), h = Math.round(vh * scale);
  if (canvas.width !== w) canvas.width = w;
  if (canvas.height !== h) canvas.height = h;

  c2d.drawImage(video, 0, 0, w, h);
  const img = c2d.getImageData(0, 0, w, h);
  const code = window.jsQR(img.data, w, h, { inversionAttempts: 'dontInvert' });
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
