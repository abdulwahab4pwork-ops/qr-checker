// الصوت والاهتزاز عند كل نتيجة مسح (كل شيء مولَّد داخل الجهاز، بدون أي تحميل)
// iOS لا يدعم vibrate لذلك الصوت إلزامي
//
// مساران للصوت:
//   1) عناصر <audio> بملفات WAV نولّدها هنا ← المسار الأساسي في iOS
//   2) Web Audio ← الأساسي في بقية الأجهزة، والاحتياطي في iOS
// السبب: سياق Web Audio في iOS قد يصبح "interrupted" بعد تشغيل الكاميرا أو العودة
// من الخلفية ولا يعود للعمل، فتختفي الأصوات بلا أي خطأ.

const IS_IOS = /iP(hone|ad|od)/.test(navigator.userAgent)
  || (navigator.platform === 'MacIntel' && navigator.maxTouchPoints > 1);   // iPad يعرّف نفسه كـ Mac

// نغمات كل نتيجة. f: التردد (Hz)، at: البداية (ثانية)، d: المدة، to: انزلاق التردد، vol: المستوى
const SOUNDS = {
  // مطابق: نغمتان صاعدتان
  ok: [{ f: 988, at: 0, d: 0.12 }, { f: 1319, at: 0.1, d: 0.28 }],
  // ممسوح سابقاً: نغمتان قصيرتان
  warn: [{ f: 880, at: 0, d: 0.08 }, { f: 880, at: 0.14, d: 0.08 }],
  // غير مطابق: طنين خشن هابط مرتين
  bad: [
    { f: 220, at: 0, d: 0.18, type: 'square', to: 150, vol: 0.18 },
    { f: 200, at: 0.22, d: 0.3, type: 'square', to: 110, vol: 0.18 },
  ],
};
const VOL = 0.3;
const WAIT_MS = 300;        // أقصى انتظار لمسار صوت قبل الانتقال للآخر

/** ينتظر الوعد مدة محدودة؛ يعيد true إذا نجح خلالها (وعود iOS قد تبقى معلّقة للأبد) */
function succeeds(promise, ms = WAIT_MS) {
  return Promise.race([
    Promise.resolve(promise).then(() => true, () => false),
    new Promise((r) => setTimeout(() => r(false), ms)),
  ]);
}

/* ===================== المسار 1: عناصر <audio> ===================== */

const RATE = 22050;

// يحوّل عيّنات (-1..1) إلى ملف WAV أحادي 16-bit كـ data URI
function wavUri(samples) {
  const n = samples.length * 2;
  const buf = new DataView(new ArrayBuffer(44 + n));
  const str = (o, t) => [...t].forEach((c, i) => buf.setUint8(o + i, c.charCodeAt(0)));
  str(0, 'RIFF'); buf.setUint32(4, 36 + n, true); str(8, 'WAVEfmt ');
  buf.setUint32(16, 16, true); buf.setUint16(20, 1, true); buf.setUint16(22, 1, true);
  buf.setUint32(24, RATE, true); buf.setUint32(28, RATE * 2, true);
  buf.setUint16(32, 2, true); buf.setUint16(34, 16, true);
  str(36, 'data'); buf.setUint32(40, n, true);
  samples.forEach((s, i) => buf.setInt16(44 + i * 2, Math.max(-1, Math.min(1, s)) * 32767, true));
  let bin = '';
  new Uint8Array(buf.buffer).forEach((b) => (bin += String.fromCharCode(b)));
  return 'data:audio/wav;base64,' + btoa(bin);
}

// يرسم نغمات النتيجة كعيّنات صوت (نفس شكل نغمات Web Audio أدناه)
function render(notes) {
  const end = Math.max(...notes.map((n) => n.at + n.d)) + 0.05;
  const out = new Float32Array(Math.ceil(end * RATE));
  for (const { f, at, d, type, to = f, vol = VOL } of notes) {
    const first = Math.round(at * RATE), len = Math.round(d * RATE);
    let phase = 0;
    for (let i = 0; i < len; i++) {
      const t = i / RATE;
      phase += (2 * Math.PI * f * (to / f) ** (t / d)) / RATE;
      const wave = type === 'square' ? Math.sign(Math.sin(phase)) : Math.sin(phase);
      // ارتفاع سريع ثم خفوت تدريجي لتجنب صوت "طقطقة"
      const env = t < 0.01 ? t / 0.01 : (0.0001 / vol) ** ((t - 0.01) / (d - 0.01));
      out[first + i] += wave * env * vol;
    }
  }
  return out;
}

let players = null;         // { ok: {el, uri, state}, ... }  state: locked | unlocking | ready

// iOS لا يسمح بتشغيل عنصر صوت من الكود إلا إذا شُغّل مرة داخل لمسة.
// نشغّل ملفاً صامتاً في كل عنصر ثم نضع فيه الصوت الحقيقي.
function unlockPlayers() {
  if (!players) {
    players = {};
    for (const [status, notes] of Object.entries(SOUNDS)) {
      const el = document.createElement('audio');
      el.setAttribute('x-webkit-airplay', 'deny');
      el.preload = 'auto';
      players[status] = { el, uri: wavUri(render(notes)), state: 'locked' };
    }
  }
  const silence = wavUri(new Float32Array(RATE / 20));
  for (const p of Object.values(players)) {
    if (p.state !== 'locked') continue;
    p.state = 'unlocking';
    p.el.src = silence;
    succeeds(p.el.play(), 1000).then((ok) => {
      if (p.state !== 'unlocking') return;
      if (!ok) { p.state = 'locked'; return; }   // نعيد المحاولة في اللمسة التالية
      arm(p);
    });
  }
}

function arm(p) {
  p.el.pause();
  p.el.src = p.uri;
  p.el.load();
  p.state = 'ready';
}

async function playElement(status) {
  const p = players?.[status];
  if (!p) return false;
  if (p.state !== 'ready') arm(p);
  try { p.el.currentTime = 0; } catch { /* لم يُحمَّل بعد: يبدأ من الصفر أصلاً */ }
  if (await succeeds(p.el.play())) return true;
  p.el.pause();
  p.state = 'locked';       // يُعاد فتحه في اللمسة التالية
  return false;
}

/* ===================== المسار 2: Web Audio ===================== */

let ctx = null;

function newContext() {
  const old = ctx;
  ctx = new (window.AudioContext || window.webkitAudioContext)();
  if (old && old.state !== 'closed') old.close().catch(() => {});
}

// نغمة قصيرة
function tone({ f, at, d, type = 'sine', to = 0, vol = VOL }) {
  const t = ctx.currentTime + at;
  const osc = ctx.createOscillator();
  const gain = ctx.createGain();
  osc.type = type;
  osc.frequency.setValueAtTime(f, t);
  if (to) osc.frequency.exponentialRampToValueAtTime(to, t + d);
  // ارتفاع وانخفاض سريع لتجنب صوت "طقطقة"
  gain.gain.setValueAtTime(0.0001, t);
  gain.gain.exponentialRampToValueAtTime(vol, t + 0.01);
  gain.gain.exponentialRampToValueAtTime(0.0001, t + d);
  osc.connect(gain).connect(ctx.destination);
  osc.start(t);
  osc.stop(t + d + 0.02);
}

// يعيد true إذا كان السياق يعمل فعلاً (الحالة قد تكون "running" وساعته متوقفة)
async function contextAlive() {
  if (ctx.state !== 'running' && !(await succeeds(ctx.resume()))) return false;
  return ctx.state === 'running';
}

async function playWebAudio(status) {
  if (!ctx) return;
  if (!(await contextAlive())) {
    newContext();           // السياق عالق: نبدأ سياقاً جديداً
    if (!(await contextAlive())) return;
  }
  const used = ctx, before = ctx.currentTime;
  SOUNDS[status].forEach(tone);

  // "running" لكن الساعة لا تتحرك = لا صوت. نعيد الصوت مرة واحدة بسياق جديد
  setTimeout(async () => {
    if (ctx !== used || used.currentTime > before) return;
    newContext();
    if (await contextAlive()) SOUNDS[status].forEach(tone);
  }, WAIT_MS);
}

/* ===================== الواجهة ===================== */

/** يجب استدعاؤها داخل ضغطة (iOS يمنع الصوت قبل تفاعل المستخدم) */
export function unlockAudio() {
  try {
    // iOS 17+: وضع "playback" حتى لا يكتم مفتاح الصامت أصوات المسح
    if (navigator.audioSession) navigator.audioSession.type = 'playback';
  } catch { /* غير مدعوم */ }
  try {
    if (IS_IOS) unlockPlayers();
  } catch (err) { console.warn('audio:', err); }
  try {
    if (!ctx || ctx.state === 'closed') newContext();
    if (ctx.state !== 'running') ctx.resume().catch(() => {});
    // تشغيل عيّنة صامتة داخل الضغطة نفسها: ضروري لفتح الصوت في iOS
    const src = ctx.createBufferSource();
    src.buffer = ctx.createBuffer(1, 1, 22050);
    src.connect(ctx.destination);
    src.start(0);
  } catch { /* بدون صوت */ }
}

// فتح الصوت عند أي لمسة في الصفحة (وليس أزرار الإجراءات فقط)
['touchend', 'pointerdown', 'click'].forEach((ev) =>
  document.addEventListener(ev, unlockAudio, { capture: true, passive: true }));

// بعد العودة للتطبيق أو بعد مقاطعة (مثل مكالمة) يصبح الصوت "interrupted" في iOS
document.addEventListener('visibilitychange', () => {
  if (document.visibilityState === 'visible' && ctx && ctx.state !== 'running') ctx.resume().catch(() => {});
});

async function playSound(status) {
  if (IS_IOS && await playElement(status)) return;
  await playWebAudio(status);
}

function vibrate(pattern) {
  if (navigator.vibrate) navigator.vibrate(pattern);
}

/** status: 'ok' | 'warn' | 'bad' */
export function feedback(status) {
  playSound(status).catch((err) => console.warn('audio:', err));

  if (status === 'ok') vibrate(80);
  else if (status === 'bad') vibrate([90, 70, 90]);
}
