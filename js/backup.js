// النسخة الاحتياطية: تصدير كل بيانات التطبيق في ملف واحد واستعادتها (استبدال كامل)
//
// صيغة الملف (.qrbak):
//   "QRBAK1" (6 بايت) | طول الرأس (Uint32 LE) | الرأس JSON (UTF-8) | الملفات الثنائية متتالية
// الرأس = { app, format, createdAt, entries: [[key, value], …] }
// كل ArrayBuffer داخل القيم (ملفات Excel الأصلية) يُستبدل بـ { $bin: [بداية، طول] } في الجزء الثنائي،
// حتى لا يكبر الملف بترميز base64.
// ملفات الدوائر المشتركة ('dept:<id>') لا تُصدَّر: هي نسخة مشتقة تُبنى تلقائياً عند الحاجة.

import { UserError } from './excel.js';
import { dumpAll, listKeys, replaceAll, loadTree, peekSession } from './store.js';

const MAGIC = 'QRBAK1';
const APP = 'qr-checker';
const FORMAT = 1;
export const BACKUP_EXT = '.qrbak';
export const BACKUP_MIME = 'application/octet-stream';

const NOT_BACKUP = 'هذا الملف ليس نسخة احتياطية من التطبيق';

const exported = (key) => typeof key === 'string' && !key.startsWith('dept:');

/** ملخص للعرض: { depts, rooms, files, scanned, single } */
function summarize(tree, sessions, single) {
  const depts = tree?.depts || [];
  return {
    depts: depts.length,
    rooms: depts.reduce((n, d) => n + d.rooms.length, 0),
    files: sessions.length,
    scanned: sessions.reduce((n, s) => n + (s?.matchedRows?.length || 0), 0),
    single,
  };
}

function summaryOf(entries) {
  const map = new Map(entries);
  const sessions = entries.filter(([k]) => k === 'session' || k.startsWith('session:')).map(([, v]) => v);
  return summarize(map.get('tree'), sessions, map.has('session'));
}

/** ملخص البيانات الموجودة حالياً في الهاتف (بدون قراءة ملفات Excel) */
export async function currentSummary() {
  const keys = (await listKeys()).filter((k) => typeof k === 'string' && k.startsWith('session'));
  const sessions = await Promise.all(keys.map((k) => peekSession(k === 'session' ? '' : k.slice(8))));
  return summarize(await loadTree(), sessions, keys.includes('session'));
}

/** نص الملخص: "3 دوائر · 27 غرفة · 412 عنصراً ممسوحاً" */
export function summaryText(s) {
  const parts = [];
  if (s.depts) parts.push(`${s.depts} ${s.depts === 1 ? 'دائرة' : 'دوائر'}`, `${s.rooms} ${s.rooms === 1 ? 'غرفة' : 'غرف'}`);
  if (s.single) parts.push('جلسة ملف واحد');
  parts.push(`${s.scanned} عنصر ممسوح`);
  return parts.join(' · ');
}

export function isEmpty(s) {
  return !s.depts && !s.files;
}

/** يبني ملف النسخة: { blob, summary } */
export async function buildBackup() {
  const entries = (await dumpAll()).filter(([k]) => exported(k));
  const parts = [];
  let offset = 0;

  const pack = (v) => {
    if (v instanceof ArrayBuffer) {
      parts.push(v);
      const ref = { $bin: [offset, v.byteLength] };
      offset += v.byteLength;
      return ref;
    }
    if (ArrayBuffer.isView(v)) return pack(v.buffer.slice(v.byteOffset, v.byteOffset + v.byteLength));
    if (Array.isArray(v)) return v.map(pack);
    if (v && typeof v === 'object') return Object.fromEntries(Object.entries(v).map(([k, x]) => [k, pack(x)]));
    return v;
  };

  const head = new TextEncoder().encode(JSON.stringify({
    app: APP, format: FORMAT, createdAt: Date.now(),
    entries: entries.map(([k, v]) => [k, pack(v)]),
  }));
  const len = new Uint8Array(4);
  new DataView(len.buffer).setUint32(0, head.byteLength, true);

  // Blob يجمع الأجزاء بدون نسخها في ذاكرة واحدة كبيرة
  const blob = new Blob([new TextEncoder().encode(MAGIC), len, head, ...parts], { type: BACKUP_MIME });
  return { blob, summary: summaryOf(entries) };
}

/** اسم الملف: "نسخة احتياطية QR 2026-12-21 14-30.qrbak" */
export function backupFileName(t = Date.now()) {
  const d = new Date(t);
  const p = (n) => String(n).padStart(2, '0');
  return `نسخة احتياطية QR ${d.getFullYear()}-${p(d.getMonth() + 1)}-${p(d.getDate())} ${p(d.getHours())}-${p(d.getMinutes())}${BACKUP_EXT}`;
}

/** يقرأ ملف النسخة ويتحقق منه: { entries, createdAt, summary } أو UserError */
export async function readBackup(file) {
  const buf = await file.arrayBuffer();
  const magicLen = MAGIC.length;
  if (buf.byteLength < magicLen + 4) throw new UserError(NOT_BACKUP);
  if (new TextDecoder().decode(new Uint8Array(buf, 0, magicLen)) !== MAGIC) throw new UserError(NOT_BACKUP);

  const headLen = new DataView(buf, magicLen, 4).getUint32(0, true);
  const dataStart = magicLen + 4 + headLen;
  if (dataStart > buf.byteLength) throw new UserError('ملف النسخة ناقص أو تالف');

  let head;
  try {
    head = JSON.parse(new TextDecoder().decode(new Uint8Array(buf, magicLen + 4, headLen)));
  } catch {
    throw new UserError('ملف النسخة ناقص أو تالف');
  }
  if (head?.app !== APP || !Array.isArray(head.entries)) throw new UserError(NOT_BACKUP);
  if (head.format > FORMAT) throw new UserError('هذه النسخة من إصدار أحدث للتطبيق، حدّث التطبيق أولاً');

  const unpack = (v) => {
    if (Array.isArray(v)) return v.map(unpack);
    if (v && typeof v === 'object') {
      if (Array.isArray(v.$bin) && Object.keys(v).length === 1) {
        const [start, length] = v.$bin;
        const from = dataStart + start;
        if (!(start >= 0 && length >= 0 && from + length <= buf.byteLength)) throw new UserError('ملف النسخة ناقص أو تالف');
        return buf.slice(from, from + length);
      }
      return Object.fromEntries(Object.entries(v).map(([k, x]) => [k, unpack(x)]));
    }
    return v;
  };

  const entries = head.entries
    .filter((e) => Array.isArray(e) && exported(e[0]))
    .map(([k, v]) => [k, unpack(v)]);
  if (!entries.length) throw new UserError('النسخة لا تحتوي على بيانات');
  return { entries, createdAt: head.createdAt, summary: summaryOf(entries) };
}

/** يستبدل كل بيانات التطبيق بمحتوى النسخة */
export function restoreBackup(entries) {
  return replaceAll(entries);
}
