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
  key: '',       // مفتاح الجلسة: '' للملف الواحد أو معرّف الغرفة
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

// مفاتيح سجلات الجلسة: الوضع الفردي يستخدم 'file' و 'session' (كما في الإصدارات السابقة)،
// وكل غرفة تستخدم 'file:<id>' و 'session:<id>'
function keys(key = '') {
  return key ? { file: 'file:' + key, session: 'session:' + key } : { file: 'file', session: 'session' };
}

/** يحفظ جلسة جديدة كاملة مع الملف الأصلي */
export async function startSession(key, session) {
  const { fileBuffer, ...rest } = session;
  const k = keys(key);
  const db = await openDB();
  await new Promise((resolve, reject) => {
    const tx = db.transaction(STORE, 'readwrite');
    tx.objectStore(STORE).put(fileBuffer, k.file);
    tx.objectStore(STORE).put(rest, k.session);
    tx.oncomplete = resolve;
    tx.onerror = () => reject(tx.error);
    tx.onabort = () => reject(tx.error);
  });
}

/** يحفظ التقدم فقط (بدون الملف) — يُستدعى بعد كل مسح */
export function saveSession(key, session) {
  const { fileBuffer, ...rest } = session;
  return run('readwrite', (s) => s.put(rest, keys(key).session));
}

/** يسترجع الجلسة مع الملف الأصلي، أو null إن لم توجد */
export async function loadSession(key) {
  const k = keys(key);
  const session = await run('readonly', (s) => s.get(k.session));
  if (!session) return null;
  const fileBuffer = await run('readonly', (s) => s.get(k.file));
  if (!fileBuffer) return null;
  return { ...session, fileBuffer };
}

/** بيانات الجلسة المحفوظة بدون الملف (خفيفة) أو undefined */
export function peekSession(key) {
  return run('readonly', (s) => s.get(keys(key).session));
}

/** حذف جلسة وملفها (لجلسة واحدة أو عدة غرف دفعة واحدة) */
export function clearSession(...keyList) {
  if (!keyList.length) keyList = [''];
  return run('readwrite', (s) => {
    let req;
    for (const key of keyList) {
      const k = keys(key);
      s.delete(k.file);
      req = s.delete(k.session);
    }
    return req;
  });
}

/* ===== الدوائر والغرف =====
   tree = { depts: [{ id, name, rooms: [{ id, name }] }] } */

export async function loadTree() {
  return (await run('readonly', (s) => s.get('tree'))) || { depts: [] };
}

export function saveTree(tree) {
  return run('readwrite', (s) => s.put(tree, 'tree'));
}

/* ===== ملف الدائرة المشترك (مخفي عن الواجهة) =====
   'dept:<id>' = { sig, buffer } حيث buffer ملف xlsx فيه عناصر كل غرف الدائرة */

export function loadDeptFile(deptId) {
  return run('readonly', (s) => s.get('dept:' + deptId));
}

export function saveDeptFile(deptId, record) {
  return run('readwrite', (s) => s.put(record, 'dept:' + deptId));
}

export function clearDeptFile(deptId) {
  return run('readwrite', (s) => s.delete('dept:' + deptId));
}

/* ===== النسخة الاحتياطية (انظر backup.js) ===== */

/** كل السجلات المحفوظة [[key, value], …] في لقطة واحدة متسقة */
export async function dumpAll() {
  const db = await openDB();
  return new Promise((resolve, reject) => {
    const tx = db.transaction(STORE, 'readonly');
    const s = tx.objectStore(STORE);
    const keysReq = s.getAllKeys();
    const valsReq = s.getAll();   // نفس ترتيب المفاتيح
    tx.oncomplete = () => resolve(keysReq.result.map((k, i) => [k, valsReq.result[i]]));
    tx.onerror = () => reject(tx.error);
    tx.onabort = () => reject(tx.error);
  });
}

/** مفاتيح كل السجلات (بدون قراءة الملفات) */
export function listKeys() {
  return run('readonly', (s) => s.getAllKeys());
}

/** يحذف كل البيانات ويضع السجلات المعطاة بدلها، في عملية واحدة: إما تنجح كلها أو لا يتغير شيء */
export async function replaceAll(entries) {
  const db = await openDB();
  await new Promise((resolve, reject) => {
    const tx = db.transaction(STORE, 'readwrite');
    const s = tx.objectStore(STORE);
    s.clear();
    for (const [k, v] of entries) s.put(v, k);
    tx.oncomplete = resolve;
    tx.onerror = () => reject(tx.error);
    tx.onabort = () => reject(tx.error);
  });
}
