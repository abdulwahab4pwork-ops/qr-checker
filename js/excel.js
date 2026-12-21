// قراءة ملف Excel وتخمين الأعمدة وبناء فهرس الرموز
// (تعليم المطابق وإنشاء ملف الغير مسجل يُضافان في البرومبت 4)
// ExcelJS محمَّل كملف محلي ومتاح عبر window.ExcelJS

/** رسائل الأخطاء المعروضة للمستخدم */
export const MSG = {
  notXlsx: 'اختر ملف بصيغة xlsx',
  empty: 'لم أجد بيانات في الملف',
  broken: 'تعذّرت قراءة الملف، تأكد أنه ملف xlsx سليم',
};

/** خطأ برسالة جاهزة للعرض */
export class UserError extends Error {}

/** يتحقق أن الملف xlsx حقيقي (الامتداد + توقيع ZIP "PK") */
export async function readFileBuffer(file) {
  if (!/\.xlsx$/i.test(file.name)) throw new UserError(MSG.notXlsx);
  const buffer = await file.arrayBuffer();
  const sig = new Uint8Array(buffer, 0, Math.min(2, buffer.byteLength));
  if (sig[0] !== 0x50 || sig[1] !== 0x4b) throw new UserError(MSG.notXlsx);
  return buffer;
}

/** يحوّل قيمة خلية ExcelJS إلى نص مقارَن (بدون مسافات أطراف، والأرقام كنص) */
export function cellText(v) {
  if (v === null || v === undefined) return '';
  if (v instanceof Date) return v.toISOString().slice(0, 10);
  if (typeof v === 'object') {
    if ('result' in v) return cellText(v.result);                       // صيغة: نأخذ الناتج
    if (Array.isArray(v.richText)) return v.richText.map((t) => t.text).join('').trim();
    if ('text' in v) return cellText(v.text);                           // رابط
    return '';                                                          // خطأ أو صيغة بلا ناتج
  }
  return String(v).trim();
}

/** رقم العمود -> حرف (1 -> A، 28 -> AB) */
export function colLetter(n) {
  let s = '';
  while (n > 0) {
    const r = (n - 1) % 26;
    s = String.fromCharCode(65 + r) + s;
    n = Math.floor((n - 1) / 26);
  }
  return s;
}

/**
 * يقرأ الملف ويعيد جدولاً بسيطاً:
 * { sheetName, headerRow, columns: [{col, title}], rows: [{row, cells: {col: text}}] }
 * - الورقة: أول ورقة فيها بيانات (أو المحددة بالاسم عند الاستئناف)
 * - صف العناوين: أول صف غير فارغ
 */
export async function readTable(buffer, sheetName = null) {
  const wb = new window.ExcelJS.Workbook();
  try {
    await wb.xlsx.load(buffer);
  } catch (err) {
    console.error(err);
    throw new UserError(MSG.broken);
  }

  const ws = (sheetName && wb.getWorksheet(sheetName))
    || wb.worksheets.find((w) => w.actualRowCount > 0);
  if (!ws) throw new UserError(MSG.empty);

  // أول صف فيه قيمة = صف العناوين
  let headerRow = 0;
  ws.eachRow({ includeEmpty: false }, (row, n) => {
    if (!headerRow && row.values.some((v) => cellText(v) !== '')) headerRow = n;
  });
  if (!headerRow) throw new UserError(MSG.empty);

  const header = ws.getRow(headerRow);
  const colCount = Math.max(ws.columnCount, header.cellCount);
  const columns = [];
  for (let c = 1; c <= colCount; c++) {
    columns.push({ col: c, title: cellText(header.getCell(c).value) });
  }

  // صفوف البيانات: كل صف بعد العناوين فيه قيمة واحدة على الأقل
  const rows = [];
  ws.eachRow({ includeEmpty: false }, (row, n) => {
    if (n <= headerRow) return;
    const cells = {};
    let any = false;
    for (let c = 1; c <= colCount; c++) {
      const t = cellText(row.getCell(c).value);
      if (t) { cells[c] = t; any = true; }
    }
    if (any) rows.push({ row: n, cells });
  });
  if (!rows.length) throw new UserError(MSG.empty);

  return { sheetName: ws.name, headerRow, columns, rows };
}

// كلمات مفتاحية لتخمين الأعمدة من العناوين (بعد التطبيع)
const CODE_WORDS = ['qr', 'رمز', 'الرمز', 'كود', 'الكود', 'code', 'barcode', 'باركود', 'serial', 'سيريال', 'تسلسلي', 'id'];
const NAME_WORDS = ['اسم', 'الاسم', 'name', 'item', 'ايتم', 'الايتم', 'عنصر', 'العنصر', 'صنف', 'الصنف', 'ماده', 'الماده', 'وصف', 'الوصف', 'description', 'product', 'منتج'];

// تطبيع نص العنوان: حروف صغيرة، توحيد الألف والتاء المربوطة
function norm(s) {
  return s.toLowerCase().replace(/[أإآ]/g, 'ا').replace(/ة/g, 'ه').replace(/ى/g, 'ي');
}

function findCol(columns, words, exclude) {
  // مطابقة كاملة أولاً ثم احتواء
  const cand = columns.filter((c) => c.col !== exclude && c.title);
  const exact = cand.find((c) => words.includes(norm(c.title).trim()));
  if (exact) return exact.col;
  const part = cand.find((c) => words.some((w) => norm(c.title).includes(w)));
  return part ? part.col : null;
}

/** يخمّن عمودي الاسم والرمز. يعيد {nameCol, qrCol} */
export function guessColumns(table) {
  const { columns } = table;
  const qrCol = findCol(columns, CODE_WORDS)
    ?? (columns[1]?.col ?? columns[0].col);           // افتراضي: العمود الثاني
  const nameCol = findCol(columns, NAME_WORDS, qrCol)
    ?? (columns.find((c) => c.col !== qrCol)?.col ?? qrCol);
  return { nameCol, qrCol };
}

// أسماء المعاملات التي يُتوقع أن تحمل الرمز داخل رابط
const URL_CODE_KEYS = ['code', 'qr', 'qrcode', 'qr_code', 'id', 'serial', 'sn', 'no', 'num', 'number', 'barcode', 'c', 'q', 'k'];

/**
 * يستخرج الرمز الحقيقي من نص الـ QR.
 * إذا كان النص رابطاً (مثل https://site.com/item/12345 أو ...?code=12345) نأخذ الرمز منه،
 * وإلا يُعاد النص كما هو.
 */
export function extractCode(text) {
  const s = String(text ?? '').trim();
  if (!/^https?:\/\//i.test(s)) return s;

  let url;
  try { url = new URL(s); } catch { return s; }

  const params = [...url.searchParams].filter(([, v]) => v.trim());
  const named = params.find(([k]) => URL_CODE_KEYS.includes(k.toLowerCase()));
  if (named) return named[1].trim();
  if (params.length === 1) return params[0][1].trim();

  const seg = url.pathname.split('/').filter(Boolean).pop();
  if (seg) {
    try { return decodeURIComponent(seg).trim(); } catch { return seg.trim(); }
  }
  if (url.hash.length > 1) return url.hash.slice(1).trim();
  return s;
}

/** فهرس الرموز: "ABC123" -> [5, 17] (أرقام الصفوف بالترتيب) */
export function buildIndex(table, qrCol) {
  const index = new Map();
  for (const r of table.rows) {
    const code = extractCode(r.cells[qrCol]);
    if (!code) continue;
    const list = index.get(code);
    if (list) list.push(r.row);
    else index.set(code, [r.row]);
  }
  return index;
}

/** عدد الصفوف التي تحمل رمزاً (المجموع الكلي في عداد المطابق) */
export function countCoded(table, qrCol) {
  return table.rows.reduce((n, r) => n + (r.cells[qrCol] ? 1 : 0), 0);
}

/* ===================== كتابة الملفات ===================== */

export const XLSX_MIME = 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet';

/** اسم ملف النتيجة: <اسم الأصل>_معلّم.xlsx */
export function markedFileName(fileName) {
  return fileName.replace(/\.xlsx$/i, '') + '_معلّم.xlsx';
}

// نسخ تنسيق خلية مجاورة (بدون تنسيق الأرقام) حتى يبدو العمود الجديد جزءاً من الجدول
function copyLook(from, to) {
  const { numFmt, ...style } = from.style || {};
  to.style = JSON.parse(JSON.stringify(style));
}

const pad = (n) => String(n).padStart(2, '0');
/** تاريخ محلي بصيغة yyyy-mm-dd */
function localDate(t) {
  const d = new Date(t);
  return `${d.getFullYear()}-${pad(d.getMonth() + 1)}-${pad(d.getDate())}`;
}
/** وقت محلي بصيغة hh:mm:ss (24 ساعة) */
function localTime(t) {
  const d = new Date(t);
  return `${pad(d.getHours())}:${pad(d.getMinutes())}:${pad(d.getSeconds())}`;
}

/** الأعمدة التي يكتبها التطبيق في النسخة المعلَّمة */
export const ADDED_COLS = [
  { title: 'الحالة', width: 12 },
  { title: 'التاريخ', width: 13 },
  { title: 'الوقت', width: 11 },
];

/**
 * يبحث في عناوين الملف عن أعمدة "الحالة" و"التاريخ" و"الوقت" الموجودة مسبقاً.
 * يعيد مصفوفة بأرقام الأعمدة بنفس ترتيب ADDED_COLS (null إذا لم يوجد العمود).
 */
export function findAddedCols(columns) {
  const words = [['حاله', 'الحاله', 'status'], ['تاريخ', 'التاريخ', 'date'], ['وقت', 'الوقت', 'time']];
  return words.map((w) => columns.find((c) => c.title && w.includes(norm(c.title).trim()))?.col ?? null);
}

/**
 * النسخة المعلَّمة: الملف الأصلي كما هو + أعمدة "الحالة" و"التاريخ" و"الوقت" بعد آخر عمود فيه بيانات.
 * لا تُعدَّل أي خلية أصلية؛ نكتب فقط في خلايا العمود الجديد.
 */
export async function buildMarked(session) {
  const wb = new window.ExcelJS.Workbook();
  await wb.xlsx.load(session.fileBuffer.slice(0));
  const ws = wb.getWorksheet(session.sheetName) || wb.worksheets[0];

  // آخر عمود فيه قيمة في أي صف
  let lastCol = 0;
  ws.eachRow({ includeEmpty: false }, (row) => {
    row.eachCell({ includeEmpty: false }, (cell, c) => {
      if (c > lastCol && cellText(cell.value) !== '') lastCol = c;
    });
  });
  // أعمدة الحالة والتاريخ والوقت: إذا كانت موجودة في الملف نكتب فيها، وإلا نضيفها بعد آخر عمود
  const header = ws.getRow(session.headerRow);
  const headerCols = [];
  header.eachCell({ includeEmpty: false }, (cell, c) => headerCols.push({ col: c, title: cellText(cell.value) }));
  const existing = findAddedCols(headerCols);
  let next = lastCol;
  const added = ADDED_COLS.map((a, i) => ({ ...a, col: existing[i] ?? ++next, isNew: !existing[i] }));

  const setCell = (row, i, value) => {
    const cell = ws.getRow(row).getCell(added[i].col);
    cell.value = value;
    if (added[i].isNew && lastCol) copyLook(ws.getRow(row).getCell(lastCol), cell);
  };

  added.forEach((a, i) => { if (a.isNew) setCell(session.headerRow, i, a.title); });

  const times = session.matchedTimes || {};
  for (const r of session.matchedRows) {
    setCell(r, 0, '✓ مطابق');
    const t = times[r];
    if (t) {
      // نص جاهز بتوقيت الهاتف المحلي (حتى لا يزيحه Excel إلى UTC)
      setCell(r, 1, localDate(t));
      setCell(r, 2, localTime(t));
    }
  }

  added.forEach((a) => {
    const column = ws.getColumn(a.col);
    if (!column.width) column.width = a.width;
  });

  return wb.xlsx.writeBuffer();
}

// عناوين عمود التسلسل (ت) المعروفة (بعد التطبيع)
const SEQ_WORDS = ['ت', 'ت.', 'تسلسل', 'التسلسل', 'رت', 'ر.ت', 'م', 'رقم', 'الرقم', '#', 'no', 'no.', 'seq', 'sn', 's.n'];

// عمود التسلسل: يُعاد ترقيمه فقط إذا كانت قيمه أرقاماً متتالية (1، 2، 3…)
function seqInfo(table, { qrCol, nameCol }) {
  const seqCol = table.columns.find((c) => c.col !== qrCol && c.col !== nameCol && c.title
    && SEQ_WORDS.includes(norm(c.title).trim()))?.col;
  let seqStart = null;
  if (seqCol) {
    const nums = table.rows.map((r) => Number(r.cells[seqCol]));
    if (nums.length && nums.every((n, i) => Number.isInteger(n) && n === nums[0] + i)) seqStart = nums[0];
  }
  return { seqCol, seqStart };
}

// ExcelJS في المتصفح يعيد Uint8Array؛ نحفظ دائماً ArrayBuffer مثل الملف الأصلي
function toArrayBuffer(out) {
  return out instanceof ArrayBuffer ? out : out.buffer.slice(out.byteOffset, out.byteOffset + out.byteLength);
}

/**
 * يحذف صفوف عناصر من ملف الغرفة الأصلي (الصفوف التي تحتها تصعد مكانها).
 * rows: أرقام الصفوف في الملف. يعيد { buffer, rowMap } حيث rowMap: رقم الصف القديم -> الجديد
 * للصفوف الباقية فقط (الصف المحذوف غير موجود فيها).
 */
export async function deleteItems(session, rows) {
  const table = await readTable(session.fileBuffer.slice(0), session.sheetName);
  const wb = new window.ExcelJS.Workbook();
  await wb.xlsx.load(session.fileBuffer.slice(0));
  const ws = wb.getWorksheet(table.sheetName) || wb.worksheets[0];
  const { seqCol, seqStart } = seqInfo(table, session);

  const del = new Set(rows.map(Number));
  // من الأسفل للأعلى حتى لا تتغير أرقام الصفوف التي لم تُحذف بعد
  [...del].sort((a, b) => b - a).forEach((r) => ws.spliceRows(r, 1));

  const sorted = [...del].sort((a, b) => a - b);
  const below = (r) => { let n = 0; while (n < sorted.length && sorted[n] < r) n++; return n; };
  const rest = table.rows.filter((r) => !del.has(r.row)).map((r) => ({ orig: r.row, row: r.row - below(r.row) }));
  if (seqStart !== null) rest.forEach((r, i) => { ws.getRow(r.row).getCell(seqCol).value = seqStart + i; });

  const rowMap = new Map(rest.map((r) => [r.orig, r.row]));
  return { buffer: toArrayBuffer(await wb.xlsx.writeBuffer()), rowMap };
}

/**
 * يضيف عناصر جديدة إلى ملف الغرفة الأصلي.
 * items: [{ code, name, place: 'end' | 'sorted' }] بترتيب إضافتها.
 * - end: بعد آخر صف بيانات. sorted: قبل أول عنصر اسمه أكبر أبجدياً من اسم الجديد.
 * - الصف الجديد يأخذ تنسيق الصف المجاور، وإذا كان في الملف عمود تسلسل (1، 2، 3…) يُعاد ترقيمه.
 * يعيد { buffer, rowMap } حيث rowMap: رقم الصف القديم -> رقمه الجديد (لتحديث التقدّم المحفوظ).
 */
export async function addItems(session, items) {
  const { qrCol, nameCol } = session;
  const table = await readTable(session.fileBuffer.slice(0), session.sheetName);
  const wb = new window.ExcelJS.Workbook();
  await wb.xlsx.load(session.fileBuffer.slice(0));
  const ws = wb.getWorksheet(table.sheetName) || wb.worksheets[0];

  const { seqCol, seqStart } = seqInfo(table, session);

  // الرموز الرقمية تُكتب أرقاماً إذا كانت رموز الملف أرقاماً (حتى لا يظهر تحذير "رقم مخزّن كنص")
  const numericCodes = table.rows.some((r) => typeof ws.getRow(r.row).getCell(qrCol).value === 'number');
  const codeValue = (code) => (numericCodes && /^[1-9]\d{0,14}$/.test(code) ? Number(code) : code);

  const collator = new Intl.Collator('ar', { numeric: true, sensitivity: 'base' });
  // صفوف البيانات بالترتيب: { row: الرقم الحالي، orig: الرقم الأصلي أو null للجديد }
  const rows = table.rows.map((r) => ({ row: r.row, orig: r.row, name: r.cells[nameCol] || '' }));

  for (const it of items) {
    const last = rows[rows.length - 1];
    const next = it.place === 'sorted'
      ? rows.find((r) => r.name && collator.compare(r.name, it.name) > 0)
      : null;
    const at = next ? next.row : last.row + 1;
    // تنسيق الصف الذي يُزاح للأسفل، أو الصف الذي فوقه عند الإضافة في النهاية
    ws.insertRow(at, [], next ? 'o' : 'i');
    for (const r of rows) if (r.row >= at) r.row += 1;
    const row = ws.getRow(at);
    row.getCell(qrCol).value = codeValue(it.code);
    row.getCell(nameCol).value = it.name;
    const pos = rows.findIndex((r) => r.row > at);
    rows.splice(pos === -1 ? rows.length : pos, 0, { row: at, orig: null, name: it.name });
  }

  if (seqStart !== null) rows.forEach((r, i) => { ws.getRow(r.row).getCell(seqCol).value = seqStart + i; });

  const rowMap = new Map(rows.filter((r) => r.orig !== null).map((r) => [r.orig, r.row]));
  return { buffer: toArrayBuffer(await wb.xlsx.writeBuffer()), rowMap };
}

/** ملف الغير مسجل: "الرمز" و "وقت المسح"، وإذا وُجد بعضها في غرف أخرى من نفس الدائرة
 *  نضيف عمودي "موجود في غرفة" و "الاسم". list: [{ code, time, other?: [{room, name}] }] */
export async function buildUnregistered(list) {
  const wb = new window.ExcelJS.Workbook();
  const ws = wb.addWorksheet('غير مسجلة', { views: [{ rightToLeft: true, state: 'frozen', ySplit: 1 }] });
  const hasOther = list.some((u) => u.other?.length);
  ws.columns = [
    { header: 'الرمز', key: 'code', width: 32 },
    { header: 'وقت المسح', key: 'time', width: 22, style: { numFmt: 'yyyy-mm-dd hh:mm:ss' } },
    ...(hasOther ? [
      { header: 'موجود في غرفة', key: 'room', width: 24 },
      { header: 'الاسم', key: 'name', width: 30 },
    ] : []),
  ];
  ws.getRow(1).font = { bold: true };

  for (const u of list) {
    // ExcelJS يكتب التاريخ بتوقيت UTC، لذلك نزيح الوقت ليظهر بالتوقيت المحلي
    const local = new Date(u.time - new Date(u.time).getTimezoneOffset() * 60000);
    const other = u.other || [];
    ws.addRow({
      code: u.code,
      time: local,
      room: other.map((x) => x.room).join('، '),
      name: [...new Set(other.map((x) => x.name).filter(Boolean))].join('، '),
    });
  }
  return wb.xlsx.writeBuffer();
}

/** ملف المطابق: الرمز + الاسم + الحالة + التاريخ + الوقت. items: [{ code, name, time }] */
export async function buildMatched(items) {
  const wb = new window.ExcelJS.Workbook();
  const ws = wb.addWorksheet('مطابق', { views: [{ rightToLeft: true, state: 'frozen', ySplit: 1 }] });
  ws.columns = [
    { header: 'الرمز', key: 'code', width: 32 },
    { header: 'الاسم', key: 'name', width: 30 },
    { header: 'الحالة', key: 'status', width: 12 },
    { header: 'التاريخ', key: 'date', width: 13 },
    { header: 'الوقت', key: 'time', width: 11 },
  ];
  ws.getRow(1).font = { bold: true };

  for (const it of items) {
    ws.addRow({
      code: it.code,
      name: it.name,
      status: '✓ مطابق',
      date: it.time ? localDate(it.time) : '',
      time: it.time ? localTime(it.time) : '',
    });
  }
  return wb.xlsx.writeBuffer();
}

/**
 * مشاركة الملف (الأفضل في iOS للحفظ في "الملفات")، وإذا لم تتوفر فتنزيل مباشر.
 * يعيد 'shared' | 'downloaded' | 'cancelled'
 */
export async function shareOrDownload(buffer, fileName, type = XLSX_MIME) {
  const file = new File([buffer], fileName, { type });

  if (navigator.canShare?.({ files: [file] })) {
    try {
      await navigator.share({ files: [file], title: fileName });
      return 'shared';
    } catch (err) {
      if (err.name === 'AbortError') return 'cancelled';   // المستخدم أغلق نافذة المشاركة
      console.warn('share:', err);                          // نكمل بالتنزيل
    }
  }

  const url = URL.createObjectURL(file);
  const a = document.createElement('a');
  a.href = url;
  a.download = fileName;
  document.body.appendChild(a);
  a.click();
  a.remove();
  setTimeout(() => URL.revokeObjectURL(url), 10000);
  return 'downloaded';
}
