// الصوت والاهتزاز عند كل نتيجة مسح
// iOS لا يدعم vibrate لذلك الصوت إلزامي

let ctx = null;

/** يجب استدعاؤها داخل ضغطة زر (iOS يمنع الصوت قبل تفاعل المستخدم) */
export function unlockAudio() {
  try {
    ctx ??= new (window.AudioContext || window.webkitAudioContext)();
    if (ctx.state === 'suspended') ctx.resume();
  } catch { /* بدون صوت */ }
}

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
  if (ctx && ctx.state === 'suspended') ctx.resume();
  const sound = ctx && ctx.state !== 'closed';

  if (status === 'ok') {            // مطابق: نغمتان صاعدتان (دينغ-دونغ مبهج) + اهتزاز قصير
    if (sound) { tone(988, 0, 0.12); tone(1319, 0.1, 0.28); }
    vibrate(80);
  } else if (status === 'warn') {   // ممسوح سابقاً: نغمتان قصيرتان
    if (sound) { tone(880, 0, 0.08); tone(880, 0.14, 0.08); }
  } else if (status === 'bad') {    // غير مطابق: طنين خشن هابط مرتين (صوت خطأ) + اهتزاز مزدوج
    if (sound) {
      tone(220, 0, 0.18, { type: 'square', endFreq: 150, vol: 0.18 });
      tone(200, 0.22, 0.3, { type: 'square', endFreq: 110, vol: 0.18 });
    }
    vibrate([90, 70, 90]);
  }
}
