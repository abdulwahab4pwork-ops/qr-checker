// مشاركة ملفات Excel لدائرة أو أكثر في ملف ZIP واحد (حفظ في الجهاز أو إرسال لشخص آخر)
//
// داخل الملف مجلد لكل دائرة، وفيه ملف لكل غرفة لها ملف:
//   progress ← النسخة المعلَّمة (الحالة + التاريخ + الوقت) و"غير مطابق" إن وُجد
//   original ← ملف الغرفة كما هو محفوظ في التطبيق بدون أي إضافة
// ZIP بدون ضغط (نفس صيغة النسخة الاحتياطية) لأن الآيفون يشارك ملفات zip ويفتحها في "الملفات".

import { buildMarked, buildUnregistered, markedFileName } from './excel.js';
import { loadSession } from './store.js';
import { zip } from './backup.js';

// حذف الرموز الممنوعة في أسماء الملفات والمجلدات
const clean = (t) => String(t).replace(/[\\/:*?"<>|\u0000-\u001f]+/g, ' ').replace(/\s+/g, ' ').trim() || 'بدون اسم';

const toBytes = (b) => (b instanceof Uint8Array ? b : new Uint8Array(b));

/**
 * depts: [{ id, name, rooms }] ، withProgress: true = بالتقدم الحالي، false = الملفات الأصلية.
 * onStep(done, total) لعرض التقدم. يعيد { blob, name, files } أو null إذا لم يوجد أي ملف.
 */
export async function buildDeptsZip(depts, withProgress, onStep = () => {}) {
  const out = [];
  const used = new Set();
  // اسم فريد داخل الملف (دائرتان أو غرفتان بنفس الاسم)
  const unique = (path) => {
    let name = path;
    for (let n = 2; used.has(name.toLowerCase()); n++) name = path.replace(/(\.xlsx)?$/i, (ext) => ` (${n})${ext}`);
    used.add(name.toLowerCase());
    return name;
  };

  const total = depts.reduce((n, d) => n + d.rooms.length, 0);
  let done = 0;
  for (const d of depts) {
    const folder = unique(clean(d.name));
    // غرفة بعد غرفة حتى لا تمتلئ ذاكرة الهاتف
    for (const r of d.rooms) {
      const s = await loadSession(r.id).catch(() => null);
      if (s) {
        const base = clean(s.fileName.replace(/\.xlsx$/i, ''));
        if (!withProgress) {
          out.push([unique(`${folder}/${base}.xlsx`), toBytes(s.fileBuffer)]);
        } else {
          out.push([unique(`${folder}/${markedFileName(base + '.xlsx')}`), toBytes(await buildMarked(s))]);
          if (s.unregistered.length) {
            out.push([unique(`${folder}/${base} - غير مطابق.xlsx`), toBytes(await buildUnregistered(s.unregistered))]);
          }
        }
      }
      onStep(++done, total);
    }
  }
  if (!out.length) return null;

  const what = withProgress ? 'بالتقدم' : 'الأصلية';
  const title = depts.length === 1 ? clean(depts[0].name) : `${depts.length} دوائر`;
  return { blob: zip(out), name: `${title} - ${what}.zip`, files: out.length };
}
