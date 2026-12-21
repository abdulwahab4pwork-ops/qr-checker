// مشاركة ملفات Excel لدوائر أو غرف محددة في ملف واحد (حفظ في الجهاز أو إرسال لشخص آخر)
//
// الناتج ZIP فيه ملف لكل غرفة لها ملف (داخل مجلد باسم الدائرة عند مشاركة دوائر):
//   progress ← النسخة المعلَّمة (الحالة + التاريخ + الوقت) و"غير مطابق" إن وُجد
//   original ← ملف الغرفة كما هو محفوظ في التطبيق بدون أي إضافة
// إذا كان الناتج ملفاً واحداً يُشارَك ملف xlsx مباشرة بدل ZIP.
// ZIP بدون ضغط (نفس صيغة النسخة الاحتياطية) لأن الآيفون يشارك ملفات zip ويفتحها في "الملفات".

import { buildMarked, buildUnregistered, markedFileName, XLSX_MIME } from './excel.js';
import { loadSession } from './store.js';
import { zip, BACKUP_MIME } from './backup.js';

// حذف الرموز الممنوعة في أسماء الملفات والمجلدات
const clean = (t) => String(t).replace(/[\\/:*?"<>|\u0000-\u001f]+/g, ' ').replace(/\s+/g, ' ').trim() || 'بدون اسم';

const toBytes = (b) => (b instanceof Uint8Array ? b : new Uint8Array(b));

/**
 * groups: [{ folder, rooms }] (folder فارغ = بدون مجلد)، withProgress: true = بالتقدم الحالي، false = الأصلية.
 * title: بداية اسم الملف. onStep(done, total) لعرض التقدم.
 * يعيد { blob, name, type, files } أو null إذا لم يوجد أي ملف.
 */
export async function buildShareFile(groups, withProgress, title, onStep = () => {}) {
  const out = [];
  const used = new Set();
  // اسم فريد داخل الملف (دائرتان أو غرفتان بنفس الاسم)
  const unique = (path) => {
    let name = path;
    for (let n = 2; used.has(name.toLowerCase()); n++) name = path.replace(/(\.xlsx)?$/i, (ext) => ` (${n})${ext}`);
    used.add(name.toLowerCase());
    return name;
  };

  const total = groups.reduce((n, g) => n + g.rooms.length, 0);
  let done = 0;
  for (const g of groups) {
    const folder = g.folder ? unique(clean(g.folder)) + '/' : '';
    // غرفة بعد غرفة حتى لا تمتلئ ذاكرة الهاتف
    for (const r of g.rooms) {
      const s = await loadSession(r.id).catch(() => null);
      if (s) {
        const base = clean(s.fileName.replace(/\.xlsx$/i, ''));
        if (!withProgress) {
          out.push([unique(`${folder}${base}.xlsx`), toBytes(s.fileBuffer)]);
        } else {
          out.push([unique(`${folder}${markedFileName(base + '.xlsx')}`), toBytes(await buildMarked(s))]);
          if (s.unregistered.length) {
            out.push([unique(`${folder}${base} - غير مطابق.xlsx`), toBytes(await buildUnregistered(s.unregistered))]);
          }
        }
      }
      onStep(++done, total);
    }
  }
  if (!out.length) return null;

  if (out.length === 1) {
    const [path, data] = out[0];
    return { blob: new Blob([data], { type: XLSX_MIME }), name: path.split('/').pop(), type: XLSX_MIME, files: 1 };
  }
  const what = withProgress ? 'بالتقدم' : 'الأصلية';
  return { blob: zip(out), name: `${clean(title)} - ${what}.zip`, type: BACKUP_MIME, files: out.length };
}
