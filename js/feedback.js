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
function tone(freq, start, duration) {
  const t = ctx.currentTime + start;
  const osc = ctx.createOscillator();
  const gain = ctx.createGain();
  osc.type = 'sine';
  osc.frequency.value = freq;
  // ارتفاع وانخفاض سريع لتجنب صوت "طقطقة"
  gain.gain.setValueAtTime(0.0001, t);
  gain.gain.exponentialRampToValueAtTime(0.3, t + 0.01);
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

  if (status === 'ok') {            // مطابق: نغمة عالية + اهتزاز قصير
    if (sound) tone(1320, 0, 0.12);
    vibrate(80);
  } else if (status === 'warn') {   // ممسوح سابقاً: نغمتان قصيرتان
    if (sound) { tone(880, 0, 0.08); tone(880, 0.14, 0.08); }
  } else if (status === 'bad') {    // غير مسجل: نغمة منخفضة + اهتزاز مزدوج
    if (sound) tone(260, 0, 0.32);
    vibrate([90, 70, 90]);
  }
}
