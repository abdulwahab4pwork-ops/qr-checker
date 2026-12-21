// النسخة الاحتياطية: تصدير كل بيانات التطبيق في ملف واحد واستعادتها (استبدال كامل)
//
// الملف ZIP عادي (بدون ضغط) لأن الآيفون لا يشارك أنواع الملفات غير المعروفة له:
//   backup.json      ← { app, format, createdAt, entries: [[key, value], …] }
//   files/<n>.xlsx   ← ملفات Excel الأصلية
// كل ArrayBuffer داخل القيم يُستبدل في backup.json بـ { $file: "files/<n>.xlsx" }.
// ملفات الدوائر المشتركة ('dept:<id>') لا تُصدَّر: هي نسخة مشتقة تُبنى تلقائياً عند الحاجة.
// القراءة تقبل أيضاً الصيغة الأولى (.qrbak) للنسخ القديمة.

import { UserError } from './excel.js';
import { dumpAll, listKeys, replaceAll, loadTree, peekSession } from './store.js';

const MAGIC = 'QRBAK1';   // الصيغة الأولى (قراءة فقط)
const APP = 'qr-checker';
const FORMAT = 2;
const MANIFEST = 'backup.json';
export const BACKUP_EXT = '.zip';
export const BACKUP_MIME = 'application/zip';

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
  const files = [];

  const pack = (v) => {
    if (v instanceof ArrayBuffer) {
      const isZip = v.byteLength > 1 && new Uint8Array(v, 0, 2).every((x, i) => x === [0x50, 0x4b][i]);
      const name = `files/${files.length + 1}${isZip ? '.xlsx' : '.bin'}`;
      files.push([name, new Uint8Array(v)]);
      return { $file: name };
    }
    if (ArrayBuffer.isView(v)) return pack(v.buffer.slice(v.byteOffset, v.byteOffset + v.byteLength));
    if (Array.isArray(v)) return v.map(pack);
    if (v && typeof v === 'object') return Object.fromEntries(Object.entries(v).map(([k, x]) => [k, pack(x)]));
    return v;
  };

  const manifest = new TextEncoder().encode(JSON.stringify({
    app: APP, format: FORMAT, createdAt: Date.now(),
    entries: entries.map(([k, v]) => [k, pack(v)]),
  }));
  const blob = zip([[MANIFEST, manifest], ...files]);
  return { blob, summary: summaryOf(entries) };
}

/* ===== ZIP بدون ضغط (stored) ===== */

let crcTable = null;
function crc32(bytes) {
  if (!crcTable) {
    crcTable = new Uint32Array(256);
    for (let n = 0; n < 256; n++) {
      let c = n;
      for (let k = 0; k < 8; k++) c = c & 1 ? 0xedb88320 ^ (c >>> 1) : c >>> 1;
      crcTable[n] = c >>> 0;
    }
  }
  let c = 0xffffffff;
  for (let i = 0; i < bytes.length; i++) c = crcTable[(c ^ bytes[i]) & 0xff] ^ (c >>> 8);
  return (c ^ 0xffffffff) >>> 0;
}

function dosTime(d = new Date()) {
  return {
    time: (d.getHours() << 11) | (d.getMinutes() << 5) | (d.getSeconds() >> 1),
    date: ((d.getFullYear() - 1980) << 9) | ((d.getMonth() + 1) << 5) | d.getDate(),
  };
}

/** files: [[name, Uint8Array]] → Blob (أسماء UTF-8، بدون ضغط). يُستخدم أيضاً في share.js */
export function zip(files) {
  const { time, date } = dosTime();
  const parts = [];
  const central = [];
  let offset = 0;

  for (const [name, data] of files) {
    const nameBytes = new TextEncoder().encode(name);
    const crc = crc32(data);
    const local = new DataView(new ArrayBuffer(30));
    local.setUint32(0, 0x04034b50, true);
    local.setUint16(4, 20, true);
    local.setUint16(6, 0x0800, true);          // الاسم بترميز UTF-8
    local.setUint16(8, 0, true);               // بدون ضغط
    local.setUint16(10, time, true);
    local.setUint16(12, date, true);
    local.setUint32(14, crc, true);
    local.setUint32(18, data.length, true);
    local.setUint32(22, data.length, true);
    local.setUint16(26, nameBytes.length, true);
    local.setUint16(28, 0, true);
    parts.push(local, nameBytes, data);

    const cd = new DataView(new ArrayBuffer(46));
    cd.setUint32(0, 0x02014b50, true);
    cd.setUint16(4, 20, true);
    cd.setUint16(6, 20, true);
    cd.setUint16(8, 0x0800, true);
    cd.setUint16(10, 0, true);
    cd.setUint16(12, time, true);
    cd.setUint16(14, date, true);
    cd.setUint32(16, crc, true);
    cd.setUint32(20, data.length, true);
    cd.setUint32(24, data.length, true);
    cd.setUint16(28, nameBytes.length, true);
    cd.setUint32(42, offset, true);
    central.push(cd, nameBytes);

    offset += 30 + nameBytes.length + data.length;
  }

  const cdSize = central.reduce((n, p) => n + p.byteLength, 0);
  const end = new DataView(new ArrayBuffer(22));
  end.setUint32(0, 0x06054b50, true);
  end.setUint16(8, files.length, true);
  end.setUint16(10, files.length, true);
  end.setUint32(12, cdSize, true);
  end.setUint32(16, offset, true);
  // Blob يجمع الأجزاء بدون نسخها في ذاكرة واحدة كبيرة
  return new Blob([...parts, ...central, end], { type: BACKUP_MIME });
}

/** يقرأ ZIP بدون ضغط: Map(name → ArrayBuffer) أو null إن لم يكن ZIP */
function unzip(buf) {
  const view = new DataView(buf);
  let eocd = -1;
  for (let i = buf.byteLength - 22; i >= Math.max(0, buf.byteLength - 22 - 65535); i--) {
    if (view.getUint32(i, true) === 0x06054b50) { eocd = i; break; }
  }
  if (eocd < 0) return null;

  const broken = () => new UserError('ملف النسخة ناقص أو تالف');
  const count = view.getUint16(eocd + 10, true);
  let p = view.getUint32(eocd + 16, true);
  const out = new Map();
  for (let i = 0; i < count; i++) {
    if (p + 46 > buf.byteLength || view.getUint32(p, true) !== 0x02014b50) throw broken();
    const method = view.getUint16(p + 10, true);
    const crc = view.getUint32(p + 16, true);
    const size = view.getUint32(p + 20, true);
    const nameLen = view.getUint16(p + 28, true);
    const extraLen = view.getUint16(p + 30, true);
    const commentLen = view.getUint16(p + 32, true);
    const local = view.getUint32(p + 42, true);
    const name = new TextDecoder().decode(new Uint8Array(buf, p + 46, nameLen));
    p += 46 + nameLen + extraLen + commentLen;

    if (local + 30 > buf.byteLength || view.getUint32(local, true) !== 0x04034b50) throw broken();
    const start = local + 30 + view.getUint16(local + 26, true) + view.getUint16(local + 28, true);
    if (method !== 0 || start + size > buf.byteLength) throw broken();   // أُعيد ضغطه أو ناقص
    const data = buf.slice(start, start + size);
    if (crc32(new Uint8Array(data)) !== crc) throw broken();
    out.set(name, data);
  }
  return out;
}

/** اسم الملف: "نسخة احتياطية QR 2026-12-21 14-30.zip" */
export function backupFileName(t = Date.now()) {
  const d = new Date(t);
  const p = (n) => String(n).padStart(2, '0');
  return `نسخة احتياطية QR ${d.getFullYear()}-${p(d.getMonth() + 1)}-${p(d.getDate())} ${p(d.getHours())}-${p(d.getMinutes())}${BACKUP_EXT}`;
}

/** يقرأ ملف النسخة ويتحقق منه: { entries, createdAt, summary } أو UserError */
export async function readBackup(file) {
  const buf = await file.arrayBuffer();
  const { head, fileData } = parseV2(buf) || parseV1(buf);
  if (head?.app !== APP || !Array.isArray(head.entries)) throw new UserError(NOT_BACKUP);
  if (head.format > FORMAT) throw new UserError('هذه النسخة من إصدار أحدث للتطبيق، حدّث التطبيق أولاً');

  const unpack = (v) => {
    if (Array.isArray(v)) return v.map(unpack);
    if (v && typeof v === 'object') {
      const keys = Object.keys(v);
      if (keys.length === 1 && (keys[0] === '$file' || keys[0] === '$bin')) {
        const data = fileData(v[keys[0]]);
        if (!data) throw new UserError('ملف النسخة ناقص أو تالف');
        return data;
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

const parseJSON = (bytes) => {
  try {
    return JSON.parse(new TextDecoder().decode(bytes));
  } catch {
    throw new UserError('ملف النسخة ناقص أو تالف');
  }
};

// الصيغة الحالية: ZIP
function parseV2(buf) {
  if (buf.byteLength < 22) return null;
  const files = unzip(buf);
  if (!files) return null;
  if (!files.has(MANIFEST)) throw new UserError(NOT_BACKUP);
  return { head: parseJSON(new Uint8Array(files.get(MANIFEST))), fileData: (name) => files.get(name) };
}

// الصيغة الأولى: "QRBAK1" | طول الرأس | الرأس JSON | الملفات متتالية
function parseV1(buf) {
  const magicLen = MAGIC.length;
  if (buf.byteLength < magicLen + 4) throw new UserError(NOT_BACKUP);
  if (new TextDecoder().decode(new Uint8Array(buf, 0, magicLen)) !== MAGIC) throw new UserError(NOT_BACKUP);
  const headLen = new DataView(buf, magicLen, 4).getUint32(0, true);
  const dataStart = magicLen + 4 + headLen;
  if (dataStart > buf.byteLength) throw new UserError('ملف النسخة ناقص أو تالف');
  return {
    head: parseJSON(new Uint8Array(buf, magicLen + 4, headLen)),
    fileData: ([start, length] = []) => {
      const from = dataStart + start;
      return start >= 0 && length >= 0 && from + length <= buf.byteLength ? buf.slice(from, from + length) : null;
    },
  };
}

/** يستبدل كل بيانات التطبيق بمحتوى النسخة */
export function restoreBackup(entries) {
  return replaceAll(entries);
}
