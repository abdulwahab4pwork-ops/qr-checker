// ملف Excel مشترك لكل دائرة فيها أكثر من غرفة لها ملف.
// يُنشأ ويُحدَّث في الخلفية (لا يظهر في الواجهة) ويُحفظ في IndexedDB.
// الأعمدة: معرّف الغرفة | الغرفة | الرمز | الاسم
// يُستخدم أثناء مسح غرفة: الرمز غير الموجود في ملف الغرفة نبحث عنه في باقي غرف الدائرة.

import { readTable, extractCode } from './excel.js';
import { peekSession, loadSession, loadDeptFile, saveDeptFile, clearDeptFile } from './store.js';

// طابور لكل دائرة حتى لا يُبنى الملف مرتين في نفس الوقت
const queues = new Map();

// بصمة محتوى الدائرة: تتغير عند إضافة/حذف/استبدال ملف غرفة أو تغيير اسمها أو أعمدتها
async function signature(dept) {
  const parts = [];
  for (const r of dept.rooms) {
    const s = await peekSession(r.id);
    if (s) parts.push([r.id, r.name, s.fileName, s.startedAt, s.qrCol, s.nameCol, s.editedAt || 0].join('|'));
  }
  return { sig: parts.join('\n'), count: parts.length };
}

async function build(dept) {
  const wb = new window.ExcelJS.Workbook();
  const ws = wb.addWorksheet('ايتمات الدائرة', { views: [{ rightToLeft: true }] });
  ws.columns = [
    { header: 'معرّف الغرفة', key: 'roomId', width: 14 },
    { header: 'الغرفة', key: 'room', width: 20 },
    { header: 'الرمز', key: 'code', width: 30 },
    { header: 'الاسم', key: 'name', width: 30 },
  ];
  // ملف بعد ملف حتى لا تمتلئ ذاكرة الهاتف
  for (const r of dept.rooms) {
    const s = await loadSession(r.id);
    if (!s) continue;
    try {
      const table = await readTable(s.fileBuffer.slice(0), s.sheetName);
      for (const row of table.rows) {
        const code = extractCode(row.cells[s.qrCol]);
        if (code) ws.addRow({ roomId: r.id, room: r.name, code, name: row.cells[s.nameCol] || '' });
      }
    } catch (err) {
      console.warn('ملف الدائرة: تعذّرت قراءة', r.name, err);
    }
  }
  return wb.xlsx.writeBuffer();
}

/**
 * يتأكد أن ملف الدائرة محدَّث (يبنيه عند الحاجة) ويعيد سجله { sig, buffer } أو null
 * إذا كان في الدائرة أقل من غرفتين لهما ملف.
 */
export function syncDeptFile(dept) {
  const prev = queues.get(dept.id) || Promise.resolve();
  const next = prev.catch(() => {}).then(async () => {
    const { sig, count } = await signature(dept);
    if (count < 2) {
      await clearDeptFile(dept.id);
      return null;
    }
    const saved = await loadDeptFile(dept.id);
    if (saved?.sig === sig) return saved;
    const record = { sig, buffer: await build(dept) };
    await saveDeptFile(dept.id, record);
    return record;
  });
  queues.set(dept.id, next);
  return next;
}

/** تحديث في الخلفية بدون انتظار */
export function refreshDeptFile(dept) {
  if (dept) syncDeptFile(dept).catch((err) => console.error('ملف الدائرة:', err));
}

/** حذف ملف الدائرة (عند حذف الدائرة) */
export function removeDeptFile(deptId) {
  return clearDeptFile(deptId).catch((err) => console.error('ملف الدائرة:', err));
}

/**
 * فهرس ايتمات باقي غرف الدائرة: الرمز -> [{ room, name }]
 * (بدون الغرفة الحالية). يعيد Map فارغة إذا لم يوجد ملف مشترك.
 */
export async function loadOtherRooms(dept, roomId) {
  const index = new Map();
  const record = await syncDeptFile(dept);
  if (!record) return index;

  const wb = new window.ExcelJS.Workbook();
  await wb.xlsx.load(record.buffer);
  const ws = wb.worksheets[0];
  // الاسم الحالي للغرفة من الشجرة (في حال تغيّر بعد بناء الملف)
  const names = new Map(dept.rooms.map((r) => [r.id, r.name]));
  ws.eachRow({ includeEmpty: false }, (row, n) => {
    if (n === 1) return;
    const id = String(row.getCell(1).value ?? '');
    if (id === roomId || !names.has(id)) return;
    const code = String(row.getCell(3).value ?? '').trim();
    if (!code) return;
    const item = { room: names.get(id), name: String(row.getCell(4).value ?? '').trim() };
    const list = index.get(code);
    if (!list) index.set(code, [item]);
    else if (!list.some((x) => x.room === item.room)) list.push(item);
  });
  return index;
}

/** نص الغرف التي يوجد فيها الرمز: "غرفة 1، غرفة 2" */
export function roomsText(list) {
  return list.map((x) => x.room).join('، ');
}
