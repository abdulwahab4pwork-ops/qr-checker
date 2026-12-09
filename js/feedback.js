// الصوت والاهتزاز عند كل نتيجة مسح
// iOS لا يدعم vibrate لذلك الصوت إلزامي

let ctx = null;
let silentEl = null;

// iOS يضع الصوت في وضع "ambient" افتراضياً فيكتمه مفتاح الصامت في جانب الهاتف.
// نحوّله إلى "playback" حتى تُسمع أصوات المسح دائماً.
function setPlaybackSession() {
  if (navigator.audioSession) {               // Safari 16.4+ / iOS 17
    try { navigator.audioSession.type = 'playback'; } catch { /* غير مدعوم */ }
    return;
  }
  // الإصدارات الأقدم: تشغيل ملف صامت متكرر عبر <audio> يجعل الجلسة "playback"
  if (silentEl) return;
  silentEl = document.createElement('audio');
  silentEl.setAttribute('x-webkit-airplay', 'deny');
  silentEl.preload = 'auto';
  silentEl.loop = true;
  silentEl.src = silentWav();
  silentEl.play().catch(() => { silentEl = null; });   // نعيد المحاولة في الضغطة التالية
}

// ملف WAV صامت قصير (0.5 ثانية) كـ data URI
function silentWav() {
  const rate = 8000, n = rate / 2;
  const buf = new DataView(new ArrayBuffer(44 + n));
  const str = (o, t) => [...t].forEach((c, i) => buf.setUint8(o + i, c.charCodeAt(0)));
  str(0, 'RIFF'); buf.setUint32(4, 36 + n, true); str(8, 'WAVEfmt ');
  buf.setUint32(16, 16, true); buf.setUint16(20, 1, true); buf.setUint16(22, 1, true);
  buf.setUint32(24, rate, true); buf.setUint32(28, rate, true);
  buf.setUint16(32, 1, true); buf.setUint16(34, 8, true);
  str(36, 'data'); buf.setUint32(40, n, true);
  for (let i = 0; i < n; i++) buf.setUint8(44 + i, 128);   // 8-bit: 128 = صمت
  let bin = '';
  new Uint8Array(buf.buffer).forEach((b) => (bin += String.fromCharCode(b)));
  return 'data:audio/wav;base64,' + btoa(bin);
}

/** يجب استدعاؤها داخل ضغطة (iOS يمنع الصوت قبل تفاعل المستخدم) */
export function unlockAudio() {
  try {
    setPlaybackSession();
    ctx ??= new (window.AudioContext || window.webkitAudioContext)();
    if (ctx.state !== 'running') ctx.resume();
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

// بعد العودة للتطبيق أو بعد مقاطعة (مثل تشغيل الكاميرا أو مكالمة) يصبح الصوت "interrupted" في iOS
document.addEventListener('visibilitychange', () => {
  if (document.visibilityState === 'visible' && ctx && ctx.state !== 'running') ctx.resume().catch(() => {});
});

// نغمة قصيرة: التردد (Hz)، البداية بعد (ثانية)، المدة (ثانية)
// type: شكل الموجة، endFreq: لانزلاق التردد (اختياري)، vol: مستوى الصوت
function tone(freq, start, duration, { type = 'sine', endFreq = 0, vol = 0.3 } = {}) {
  const t = ctx.currentTime + start;
  const osc = ctx.createOscillator();
  const gain = ctx.createGain();
  osc.type = type;
  osc.frequency.setValueAtTime(freq, t);
  if (endFreq) osc.frequency.exponentialRampToValueAtTime(endFreq, t + duration);
  // ارتفاع وانخفاض سريع لتجنب صوت "طقطقة"
  gain.gain.setValueAtTime(0.0001, t);
  gain.gain.exponentialRampToValueAtTime(vol, t + 0.01);
  gain.gain.exponentialRampToValueAtTime(0.0001, t + duration);
  osc.connect(gain).connect(ctx.destination);
  osc.start(t);
  osc.stop(t + duration + 0.02);
}

function vibrate(pattern) {
  if (navigator.vibrate) navigator.vibrate(pattern);
}

/** status: 'ok' | 'warn' | 'bad' */
export function feedback(status) {
  if (ctx && ctx.state !== 'running' && ctx.state !== 'closed') {
    // iOS: الحالة قد تكون "suspended" أو "interrupted" (بعد تشغيل الكاميرا)؛ نستأنف ثم نشغّل الصوت
    ctx.resume().then(() => playSound(status)).catch(() => {});
  } else if (ctx) {
    playSound(status);
  }

  if (status === 'ok') vibrate(80);
  else if (status === 'bad') vibrate([90, 70, 90]);
}

function playSound(status) {
  if (!ctx || ctx.state !== 'running') return;

  if (status === 'ok') {            // مطابق: نغمتان صاعدتان (دينغ-دونغ مبهج)
    tone(988, 0, 0.12); tone(1319, 0.1, 0.28);
  } else if (status === 'warn') {   // ممسوح سابقاً: نغمتان قصيرتان
    tone(880, 0, 0.08); tone(880, 0.14, 0.08);
  } else if (status === 'bad') {    // غير مطابق: طنين خشن هابط مرتين (صوت خطأ)
    tone(220, 0, 0.18, { type: 'square', endFreq: 150, vol: 0.18 });
    tone(200, 0.22, 0.3, { type: 'square', endFreq: 110, vol: 0.18 });
  }
}
