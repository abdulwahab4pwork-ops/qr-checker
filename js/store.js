// حفظ واسترجاع الجلسة من IndexedDB (غلاف صغير بدون مكتبة)
//
// نحفظ سجلين منفصلين في نفس المخزن:
//   'file'    ← الملف الأصلي (ArrayBuffer) يُحفظ مرة واحدة عند بدء الجلسة
//   'session' ← بيانات التقدم (صغيرة) تُحفظ بعد كل مسح
// هكذا لا نعيد كتابة الملف الكبير مع كل مسح.

const DB_NAME = 'qr-checker';
const STORE = 'kv';

// الحالة الحالية في الذاكرة (مشتركة بين الشاشات)
export const state = {
  session: null,  // انظر نموذج البيانات في TECH.md
  table: null,    // ناتج readTable في excel.js
  index: null,    // Map: الرمز -> [أرقام الصفوف]
};

let dbPromise = null;

function openDB() {
  if (!dbPromise) {
    dbPromise = new Promise((resolve, reject) => {
      const req = indexedDB.open(DB_NAME, 1);
      req.onupgradeneeded = () => req.result.createObjectStore(STORE);
      req.onsuccess = () => resolve(req.result);
      req.onerror = () => reject(req.error);
    });
  }
  return dbPromise;
}

// تنفيذ عملية واحدة داخل transaction وانتظار اكتمالها
async function run(mode, fn) {
  const db = await openDB();
  return new Promise((resolve, reject) => {
    const tx = db.transaction(STORE, mode);
    const req = fn(tx.objectStore(STORE));
    tx.oncomplete = () => resolve(req?.result);
    tx.onerror = () => reject(tx.error);
    tx.onabort = () => reject(tx.error);
  });
}

/** يحفظ جلسة جديدة كاملة مع الملف الأصلي */
export async function startSession(session) {
  const { fileBuffer, ...rest } = session;
  const db = await openDB();
  await new Promise((resolve, reject) => {
    const tx = db.transaction(STORE, 'readwrite');
    tx.objectStore(STORE).put(fileBuffer, 'file');
    tx.objectStore(STORE).put(rest, 'session');
    tx.oncomplete = resolve;
    tx.onerror = () => reject(tx.error);
    tx.onabort = () => reject(tx.error);
  });
}

/** يحفظ التقدم فقط (بدون الملف) — يُستدعى بعد كل مسح */
export function saveSession(session) {
  const { fileBuffer, ...rest } = session;
  return run('readwrite', (s) => s.put(rest, 'session'));
}

/** يسترجع الجلسة مع الملف الأصلي، أو null إن لم توجد */
export async function loadSession() {
  const session = await run('readonly', (s) => s.get('session'));
  if (!session) return null;
  const fileBuffer = await run('readonly', (s) => s.get('file'));
  if (!fileBuffer) return null;
  return { ...session, fileBuffer };
}

/** بيانات الجلسة المحفوظة بدون الملف (خفيفة) أو undefined */
export function peekSession() {
  return run('readonly', (s) => s.get('session'));
}

/** حذف الجلسة والملف (عند بدء جلسة جديدة) */
export function clearSession() {
  return run('readwrite', (s) => s.clear());
}
