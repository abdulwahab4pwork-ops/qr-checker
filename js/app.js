// التنقل بين الشاشات وربط الأزرار والوضع الليلي/النهاري
import { startCamera, stopCamera, applyScan, undoLast, getZoom, setZoom, hasTorch, setTorch } from './scanner.js';
import { feedback, unlockAudio } from './feedback.js';
import {
  readFileBuffer, readTable, guessColumns, buildIndex, countCoded, colLetter, UserError, MSG,
  buildMarked, buildUnregistered, buildMatched, shareOrDownload, markedFileName, findAddedCols,
  extractCode, addItems, deleteItems,
} from './excel.js';
import {
  state, startSession, saveSession, loadSession, peekSession, clearSession, loadTree, saveTree,
} from './store.js';
import { loadOtherRooms, refreshDeptFile, removeDeptFile, roomsText } from './dept.js';
import {
  buildBackup, readBackup, restoreBackup, backupFileName, currentSummary, summaryText, isEmpty, BACKUP_MIME,
} from './backup.js';
import { buildShareFile } from './share.js';

const $ = (sel, root = document) => root.querySelector(sel);
const $$ = (sel, root = document) => [...root.querySelectorAll(sel)];

/* ===== اتجاه النص المختلط (عربي + إنكليزي/أرقام) =====
   في السطر العربي يفصل المتصفح الأرقام عن الحروف الإنكليزية، فيظهر مثلاً "غرفة 12.xlsx" بشكل "xlsx.12 غرفة".
   نعزل كل مقطع إنكليزي/رقمي (مثل 12.xlsx أو QR-101) ليُعرض كوحدة واحدة من اليسار لليمين،
   بينما تبقى الجملة كلها من اليمين لليسار. للعرض فقط: لا يُستخدم في الحفظ أو النسخ أو البحث.
   أما اسم عربي مثل "المخزن.xlsx" فيُعزل فيه "xlsx" وحده لتبقى النقطة بين الاسم والامتداد. */
const LRI = '\u2066', PDI = '\u2069';
const LTR_RUN = /[A-Za-z0-9\u00C0-\u024F](?:[^\u0590-\u08FF\uFB1D-\uFDFF\uFE70-\uFEFF\u2066-\u2069·،؛"«»—\n]*[A-Za-z0-9\u00C0-\u024F%])?/g;
function fix(text) {
  const s = String(text ?? '');
  return /[A-Za-z0-9]/.test(s) ? s.replace(LTR_RUN, (m) => LRI + m + PDI) : s;
}

/* ===== الأيقونات =====
   أيقونات SVG من الـ sprite في index.html (بدل الإيموجي) حتى تظهر بنفس الشكل على كل الهواتف */
const SVG_NS = 'http://www.w3.org/2000/svg';
function icon(name) {
  const svg = document.createElementNS(SVG_NS, 'svg');
  svg.setAttribute('class', 'ic');
  svg.setAttribute('aria-hidden', 'true');
  const use = document.createElementNS(SVG_NS, 'use');
  use.setAttribute('href', `#i-${name}`);
  use.setAttributeNS('http://www.w3.org/1999/xlink', 'xlink:href', `#i-${name}`);   // iOS القديم
  svg.append(use);
  return svg;
}

// نص الحالة كما يُكتب في ملف Excel ("✓ مطابق") يُعرض بأيقونة بدل الرمز
function setStatusText(node, text) {
  const s = String(text ?? '');
  const m = s.match(/^\s*✓\s*/);
  if (m) node.replaceChildren(icon('check'), ' ', fix(s.slice(m[0].length)));
  else node.textContent = fix(s);
  return node;
}

/* ===== التنقل بين الشاشات ===== */
let current = 'mode';
let backupReady = null;   // نسخة احتياطية مجهّزة تنتظر ضغطة الحفظ (انظر backup أدناه)

function show(name) {
  closePopup();
  closeRoomMenu();
  closeShareMenu();
  closeNameDialog();
  closeAddRoomMenu();
  closeConfirm(false);
  if (name !== 'depts') deptSel.clear();
  if (name !== 'rooms') roomSel.clear();
  // مغادرة شاشة المسح تعني إيقاف الكاميرا
  if (current === 'scan' && name !== 'scan') { stopCamera(); torchWanted = false; }
  if (current === 'add' && name !== 'add') stopCamera();

  // النسخة المجهّزة قد تصبح قديمة بعد مغادرة شاشتها
  if (current === 'backup' && name !== 'backup') resetBackup(true);

  $$('.screen').forEach((s) => { s.hidden = s.dataset.screen !== name; });
  current = name;
  window.scrollTo(0, 0);
  syncHistory();
}

/* ===== زر الرجوع في أندرويد (وسحب الرجوع في iOS) =====
   نضع سجلاً واحداً إضافياً في التاريخ طالما لسنا في الشاشة الأولى.
   ضغط الرجوع يحذفه (popstate) فننفّذ رجوع التطبيق بدل الخروج، ثم يُعاد وضعه.
   في الشاشة الأولى لا يوجد سجل إضافي، فالرجوع يغلق التطبيق كالمعتاد. */
let ignorePop = false;

function syncHistory() {
  const guarded = history.state?.qrGuard === true;
  if (current !== 'mode' && !guarded) {
    history.pushState({ qrGuard: true }, '');
  } else if (current === 'mode' && guarded) {
    // رجعنا للشاشة الأولى بزر داخل التطبيق: نحذف السجل الإضافي
    ignorePop = true;
    history.back();
  }
}

window.addEventListener('popstate', () => {
  if (ignorePop) { ignorePop = false; return; }
  if (current === 'mode') return;
  if (importing || adding?.saving || deleting?.saving) return syncHistory();   // لا نغادر أثناء إضافة الغرف أو حفظ العناصر
  if (confirmDone) { closeConfirm(false); return syncHistory(); }   // الرجوع = تراجع
  if (!roomMenu.hidden) { closeRoomMenu(); return syncHistory(); }
  if (!shareMenu.hidden) { closeShareMenu(); return syncHistory(); }
  if (!nameDialog.hidden) { closeNameDialog(); return syncHistory(); }
  if (!addRoomMenu.hidden) { closeAddRoomMenu(); return syncHistory(); }
  if (selectionOf()?.size) { selectionOf().clear(); return syncHistory(); }   // الرجوع يلغي التحديد
  if (popupKind) { closePopup(); return syncHistory(); }   // الرجوع يغلق القائمة المنبثقة أولاً
  goBack();
});

/* ===== الوضع الليلي/النهاري ===== */
const media = matchMedia('(prefers-color-scheme: dark)');

function applyTheme(theme) {
  document.documentElement.setAttribute('data-theme', theme);
  // لون شريط المتصفح/الحالة يطابق خلفية التطبيق
  $('meta[name="theme-color"]').content = theme === 'dark' ? '#01161E' : '#EFF6E0';
  // مفتاح التبديل: مفعَّل = ليلي (المقبض يتحرك والأيقونة تتبدل عبر CSS)
  $$('.theme-toggle').forEach((el) => el.setAttribute('aria-checked', String(theme === 'dark')));
}

function toggleTheme() {
  const next = document.documentElement.getAttribute('data-theme') === 'dark' ? 'light' : 'dark';
  localStorage.setItem('theme', next);   // الاختيار اليدوي يُحفظ
  // تلاشي الصفحة عبر View Transitions: لقطة واحدة يحركها المعالج الرسومي بدل تحريك ألوان كل عنصر.
  // المتصفحات التي لا تدعمها (أو مع تقليل الحركة) تبدّل فوراً، ومقبض المفتاح ينزلق في الحالتين
  const reduce = matchMedia('(prefers-reduced-motion: reduce)').matches;
  if (document.startViewTransition && !reduce) document.startViewTransition(() => applyTheme(next));
  else applyTheme(next);
}

// إذا لم يختر المستخدم يدوياً نتبع إعداد الهاتف
media.addEventListener('change', (e) => {
  if (!localStorage.getItem('theme')) applyTheme(e.matches ? 'dark' : 'light');
});
applyTheme(document.documentElement.getAttribute('data-theme'));

/* ===== السياق الحالي: ملف واحد أو غرفة داخل دائرة ===== */
// key: '' للوضع الفردي، أو معرّف الغرفة (لكل غرفة جلستها وملفها)
let ctx = { key: '', dept: null, room: null };

/* ===== الشاشة الرئيسية ===== */
const fileInput = $('#file-input');
const fileLabel = $('#file-label');
const fileInfo = $('#file-info');
const nameSel = $('#name-col');
const qrSel = $('#qr-col');
const btnStart = $('#btn-start');
const btnResume = $('#btn-resume');
const btnRestart = $('#btn-restart');
const btnDelete = $('#btn-delete-file');

// الملف المختار حالياً قبل بدء الجلسة
let picked = null;   // { fileName, buffer, table }

// رقم آخر عملية قراءة: أي نتيجة لقراءة أقدم (أو لغرفة غادرناها) تُهمل
let loadSeq = 0;

function showMessage(text, isError = false, el = $('#home-message')) {
  el.textContent = fix(text || '');
  el.hidden = !text;
  el.classList.toggle('error', isError);
}

function fillSelect(select, columns, selected) {
  select.replaceChildren(...columns.map((c) => {
    const o = document.createElement('option');
    o.value = c.col;
    o.textContent = fix(`${colLetter(c.col)} — ${c.title || 'بدون عنوان'}`);
    o.selected = c.col === selected;
    return o;
  }));
}

// يحدّث سطر التلميح ويقرر هل زر البدء متاح
function updateHint() {
  if (!picked) return;
  const qrCol = Number(qrSel.value);
  const coded = countCoded(picked.table, qrCol);
  const unique = buildIndex(picked.table, qrCol).size;
  const dup = coded - unique;

  let text = coded
    ? `${coded} صف فيها رمز`
    : 'عمود الرمز المختار فارغ، اختر عموداً آخر';
  if (dup > 0) text += ` · ${dup} رمز مكرر`;
  $('#col-hint').textContent = fix(text);
  btnStart.disabled = coded === 0;
}

// يعرض بطاقة الملف المختار مع العمودين المقترحين
function showPicked(fileName, buffer, table, cols) {
  picked = { fileName, buffer, table };
  fillSelect(nameSel, table.columns, cols.nameCol);
  fillSelect(qrSel, table.columns, cols.qrCol);
  $('#file-name').textContent = fix(fileName);
  $('#row-count').textContent = fix(table.rows.length);
  fileInfo.hidden = false;
  btnDelete.hidden = false;
  btnStart.hidden = false;   // كان مخفياً إذا وُجدت جلسة محفوظة
  showMessage('');
  updateHint();
}

async function onFilePicked(file) {
  const seq = ++loadSeq;
  picked = null;
  fileInfo.hidden = true;
  btnStart.disabled = true;
  showMessage('جاري قراءة الملف…');
  fileLabel.classList.add('busy');

  try {
    const buffer = await readFileBuffer(file);
    // نحتفظ بنسخة من الملف قبل أن يقرأها ExcelJS (للحفظ في الجلسة كما هو)
    const table = await readTable(buffer.slice(0));
    if (seq !== loadSeq) return;
    showPicked(file.name, buffer, table, guessColumns(table));
  } catch (err) {
    console.error(err);
    if (seq === loadSeq) showMessage(err instanceof UserError ? err.message : MSG.broken, true);
  } finally {
    fileLabel.classList.remove('busy');
  }
}

fileInput.addEventListener('change', () => {
  const file = fileInput.files[0];
  fileInput.value = '';   // للسماح باختيار نفس الملف مرة أخرى
  if (file) onFilePicked(file);
});
qrSel.addEventListener('change', updateHint);

// تجهيز الحالة في الذاكرة ثم الانتقال للمسح
function enterScan(session, table) {
  setFree(false);
  state.key = ctx.key;   // مفتاح الحفظ (الغرفة الحالية)
  state.session = session;
  state.table = table;
  state.index = buildIndex(table, session.qrCol);
  state.rows = new Map(table.rows.map((r) => [r.row, r.cells]));   // رقم الصف -> الخلايا
  loadOthers();

  $('#count-total').textContent = fix(countCoded(table, session.qrCol));
  updateCounters();
  showLastScan(session.lastScan);
  setCard('idle');
  renderScanList();
  show('scan');
  openCamera();
}

// عناصر باقي غرف الدائرة (من ملف الدائرة المشترك في الخلفية): الرمز -> [{ room, name }]
function loadOthers() {
  const key = ctx.key;
  state.other = new Map();
  state.otherReady = ctx.dept && ctx.room
    ? loadOtherRooms(ctx.dept, ctx.room.id)
      .then((m) => { if (state.key === key) state.other = m; })
      .catch((err) => console.error('ملف الدائرة:', err))
    : Promise.resolve();
}

// الرموز غير المطابقة مع الغرف الأخرى التي يوجد فيها كل رمز (إن وُجدت)
function unregItems(session = state.session) {
  return session.unregistered.map((u) => ({ ...u, other: state.other?.get(u.code) || [] }));
}

// يمنع تنفيذ زر البدء/المتابعة مرتين بضغطتين سريعتين
let opening = false;

async function startNew() {
  if (!picked || opening) return;
  opening = true;
  try {
    // تنبيه قبل استبدال جلسة سابقة فيها تقدم
    const old = await peekSession(ctx.key);
    if (old && (old.matchedRows.length || old.unregistered.length)
        && !(await askConfirm('توجد جلسة سابقة غير منتهية وسيتم استبدالها. متابعة؟'))) return;
    await createSession();
  } catch (err) {
    console.error(err);
    showMessage('تعذّر حفظ الجلسة على الجهاز، تأكد من وجود مساحة كافية', true);
  } finally {
    opening = false;
  }
}

// جلسة جديدة بلا أي تقدّم
function blankSession({ fileName, buffer, table }, { nameCol, qrCol }) {
  return {
    fileName,
    fileBuffer: buffer,
    sheetName: table.sheetName,
    headerRow: table.headerRow,
    nameCol,
    qrCol,
    total: countCoded(table, qrCol),
    matchedRows: [],
    matchedTimes: {},   // رقم الصف -> وقت المسح (ساعة الهاتف)
    unregistered: [],
    history: [],
    startedAt: Date.now(),
  };
}

async function createSession() {
  const session = blankSession(picked, { nameCol: Number(nameSel.value), qrCol: Number(qrSel.value) });
  await startSession(ctx.key, session);
  // طلب تخزين دائم حتى لا يحذف المتصفح الجلسة عند امتلاء المساحة
  navigator.storage?.persist?.().catch(() => {});
  btnResume.hidden = btnRestart.hidden = false;
  btnResume.textContent = fix(`متابعة الجلسة السابقة (${session.fileName})`);
  btnDelete.hidden = false;
  enterScan(session, picked.table);   // يحدّث ملف الدائرة المشترك أيضاً (loadOthers)
}

async function resume() {
  if (opening) return;
  opening = true;
  showMessage('جاري فتح الجلسة…');
  try {
    const session = await loadSession(ctx.key);
    if (!session) throw new UserError('لم أجد جلسة محفوظة');
    const table = await readTable(session.fileBuffer.slice(0), session.sheetName);
    showMessage('');
    enterScan(session, table);
  } catch (err) {
    console.error(err);
    showMessage(err instanceof UserError ? err.message : MSG.broken, true);
  } finally {
    opening = false;
  }
}

// بدء مسح نفس الملف من جديد: نفس الملف والأعمدة، مع تصفير التقدم السابق
async function restart() {
  if (opening) return;
  opening = true;
  try {
    const old = await loadSession(ctx.key);
    if (!old) throw new UserError('لم أجد جلسة محفوظة');
    // التحذير فقط إذا مُسح عنصر واحد على الأقل
    if ((old.matchedRows.length || old.unregistered.length)
        && !(await askConfirm('سوف تفقد تقدمك في الجلسة السابقة'))) return;
    showMessage('جاري تجهيز الجلسة…');
    const table = await readTable(old.fileBuffer.slice(0), old.sheetName);
    const session = {
      ...blankSession({ fileName: old.fileName, buffer: old.fileBuffer, table }, old),
      sheetName: old.sheetName,
      headerRow: old.headerRow,
    };
    await saveSession(ctx.key, session);   // الملف نفسه محفوظ مسبقاً، نستبدل التقدم فقط
    files = {};
    showMessage('');
    enterScan(session, table);
  } catch (err) {
    console.error(err);
    showMessage(err instanceof UserError ? err.message : MSG.broken, true);
  } finally {
    opening = false;
  }
}

/* ===== رسالة تأكيد بأزرار تراجع/موافق؛ تعيد true عند الموافقة ===== */
const confirmBox = $('#confirm');
let confirmDone = null;

// list (اختياري): [{ code, name }] تُعرض في جدول تحت الرسالة
function askConfirm(text, list = null) {
  confirmDone?.(false);
  $('#confirm-text').textContent = fix(text);
  const box = $('#confirm-list');
  const tbody = $('tbody', box);
  tbody.textContent = '';
  (list || []).forEach((it, i) => {
    const tr = document.createElement('tr');
    for (const [t, cls] of [[i + 1, 'seq'], [it.code || '—'], [it.name || '—']]) {
      const td = document.createElement('td');
      if (cls) td.className = cls;
      td.textContent = fix(t);
      tr.append(td);
    }
    tbody.append(tr);
  });
  box.hidden = !list?.length;
  box.scrollTop = 0;
  confirmBox.hidden = false;
  document.body.classList.add('popup-open');
  return new Promise((resolve) => { confirmDone = resolve; });
}

function closeConfirm(answer) {
  if (!confirmDone) return;
  const done = confirmDone;
  confirmDone = null;
  confirmBox.hidden = true;
  if (!popupKind) document.body.classList.remove('popup-open');
  done(answer);
}

confirmBox.addEventListener('click', (e) => {
  const b = e.target.closest('[data-confirm]');
  if (b) closeConfirm(b.dataset.confirm === 'yes');
});

async function newSession() {
  if (!(await askConfirm('سيتم حذف الجلسة الحالية من الجهاز. هل حفظت الملفات؟'))) return;
  await clearSession(ctx.key);
  state.session = state.table = state.index = state.rows = null;
  files = {};
  refreshDeptFile(ctx.dept);
  openHome();
}

// يفتح الشاشة الرئيسية للسياق الحالي (ملف واحد أو غرفة) بحالة نظيفة
function openHome() {
  loadSeq++;
  picked = null;
  fileInfo.hidden = true;
  btnStart.disabled = true;
  btnStart.hidden = false;
  btnResume.hidden = btnRestart.hidden = true;
  setFileLabel(false);
  $('#room-stats').hidden = true;
  statsData = null;
  btnDelete.hidden = true;
  showMessage('');

  $('#home-title').textContent = fix(ctx.room ? ctx.room.name : 'ملف واحد');
  $('#home-subtitle').textContent = fix(ctx.dept ? `دائرة: ${ctx.dept.name}` : '');
  $('#home-subtitle').hidden = !ctx.dept;

  show('home');
  checkSaved();
}

// نص زر اختيار الملف: عند وجود ملف محفوظ (غرفة أو ملف واحد) يصبح استبدالاً له
// وعند وجود ملف محفوظ (غرفة أو ملف واحد) يُنقل الزر إلى الأسفل تحت "البدء بجلسة جديدة"
function setFileLabel(hasFile) {
  $('#file-label-text').textContent = fix(!hasFile ? 'اختيار ملف Excel'
    : ctx.room ? 'استبدال ملف الـ Excel الخاص بهذه الغرفة'
    : 'استبدال ملف Excel');
  if (hasFile) btnRestart.after(fileLabel);
  else $('#screen-home .content').prepend(fileLabel);
}

/* ===== إحصائيات الغرفة (جلسة بدأ مسحها مرة على الأقل) =====
   العناصر في الملف · المطابقة (مع نسبة التقدم) · الممسوحة وليست في الملف · ومنها التابعة لغرف أخرى */
let statsData = null;   // { key, saved, other: Map|null, table: Promise } لقوائم البطاقات

async function showStats(saved) {
  const key = ctx.key;
  statsData = { key, saved, other: null, table: null };
  const total = saved.total || 0;
  const matched = saved.matchedRows.length;
  const pct = total ? Math.min(100, Math.round((matched / total) * 100)) : 0;
  $('#room-stats-title').textContent = ctx.room ? 'إحصائيات الغرفة' : 'إحصائيات الملف';
  $('#stat-file').textContent = fix(saved.fileName);
  $('#stat-total').textContent = fix(total);
  $('#stat-matched').textContent = fix(matched);
  $('#stat-matched-bar').style.width = pct + '%';
  $('#stat-matched-pct').textContent = fix(total ? `${pct}% · متبقي ${Math.max(0, total - matched)}` : '');
  $('#stat-unreg').textContent = fix(saved.unregistered.length);
  $('#room-stats').classList.toggle('complete', !!total && matched >= total);

  // التابعة لغرف أخرى: فقط داخل دائرة (تحتاج فهرس باقي غرفها)
  const otherCard = $('#stat-other-card');
  otherCard.hidden = !ctx.room;
  $('#room-stats').hidden = false;
  if (!ctx.room) return;
  const out = $('#stat-other');
  if (!saved.unregistered.length) { out.textContent = fix(0); return; }
  out.textContent = '…';
  try {
    const index = await loadOtherRooms(ctx.dept, ctx.room.id);
    if (statsData?.key === key) statsData.other = index;
    if (key !== ctx.key || current !== 'home') return;
    out.textContent = fix(saved.unregistered.filter((u) => index.has(u.code)).length);
  } catch (err) {
    console.error('ملف الدائرة:', err);
    if (key === ctx.key) out.textContent = '—';
  }
}

// إظهار زر المتابعة إذا وُجدت جلسة محفوظة للسياق الحالي
async function checkSaved() {
  const key = ctx.key;
  try {
    const saved = await peekSession(key);
    if (saved && key === ctx.key) setFileLabel(true);
    if (saved?.imported && key === ctx.key) return await showImported(key);
    if (saved && key === ctx.key) {
      btnResume.hidden = btnRestart.hidden = false;
      showStats(saved);
      // "ابدأ المسح" لا عمل له هنا حتى يُختار ملف جديد (يظهر عندها في showPicked)
      if (!picked) btnStart.hidden = true;
      btnResume.textContent = fix(`متابعة الجلسة السابقة (${saved.fileName})`);
      btnDelete.hidden = false;
    }
  } catch (err) {
    console.warn('IndexedDB:', err);
  }
}

// ملف أُضيف من فولدر ولم يبدأ مسحه بعد: نعرضه كملف مختار حتى يمكن تصحيح العمودين قبل البدء
async function showImported(key) {
  if (picked) return;
  const seq = ++loadSeq;
  btnDelete.hidden = false;
  showMessage('جاري قراءة الملف…');
  try {
    const s = await loadSession(key);
    if (!s) throw new UserError(MSG.broken);
    const table = await readTable(s.fileBuffer.slice(0), s.sheetName);
    if (seq === loadSeq) showPicked(s.fileName, s.fileBuffer, table, s);
  } catch (err) {
    console.error(err);
    if (seq === loadSeq) showMessage(err instanceof UserError ? err.message : MSG.broken, true);
  }
}

// حذف ملف Excel من التطبيق: الملف المختار (قبل البدء) والملف المحفوظ مع تقدّم مسحه
async function deleteFile() {
  if (opening) return;
  let saved = null;
  try {
    saved = await peekSession(ctx.key);
  } catch (err) {
    console.warn('IndexedDB:', err);
  }

  const name = [...new Set([picked?.fileName, saved?.fileName].filter(Boolean))].join('" و "');
  const progress = saved && (saved.matchedRows.length || saved.unregistered.length)
    ? '\nسيتم حذف تقدّم المسح المحفوظ أيضاً، تأكد من حفظ النتائج أولاً.'
    : '';
  if (!(await askConfirm(`حذف الملف "${name}" من التطبيق؟${progress}`))) return;

  // نسخة للتراجع: الجلسة مع الملف، والملف المختار وأعمدته (إن لم يُبدأ مسحه بعد)
  const where = ctx;
  const full = saved ? await loadSession(ctx.key).catch(() => null) : null;
  const pick = picked && { ...picked, cols: { nameCol: Number(nameSel.value), qrCol: Number(qrSel.value) } };

  try {
    if (saved) await clearSession(ctx.key);
    if (saved) refreshDeptFile(ctx.dept);
  } catch (err) {
    console.error(err);
    return showMessage('تعذّر حذف الملف من الجهاز، أعد المحاولة', true);
  }
  if (state.key === ctx.key) {
    state.session = state.table = state.index = state.rows = null;
    files = {};
  }
  openHome();
  showUndo(`تم حذف الملف "${name}"`, async () => {
    if (full) await startSession(where.key, full);
    refreshDeptFile(where.dept);
    // نعيد رسم الشاشة فقط إذا كان المستخدم ما زال في نفس الغرفة/الملف
    if (current !== 'home' || ctx.key !== where.key) return;
    openHome();
    if (pick && !full?.imported) showPicked(pick.fileName, pick.buffer, pick.table, pick.cols);
  });
}

function homeBack() {
  if (ctx.dept) openRooms(ctx.dept);
  else show('mode');
}

/* ===== الدوائر والغرف ===== */
let tree = { depts: [] };
const newId = () => Date.now().toString(36) + Math.random().toString(36).slice(2, 7);

async function persistTree() {
  try {
    await saveTree(tree);
  } catch (err) {
    console.error('حفظ الدوائر:', err);
    alert('تعذّر الحفظ على الجهاز، تأكد من وجود مساحة كافية');
  }
}

// عنصر قائمة كالمجلد: زر فتح + زر تعديل الاسم + زر حذف
function folderItem(iconName, name, meta, onOpen, onRename, onDelete) {
  const li = document.createElement('li');
  li.className = 'folder';

  const open = document.createElement('button');
  open.className = 'folder-open';
  open.innerHTML = '<span class="folder-icon" aria-hidden="true"></span>'
    + '<span class="folder-text"><span class="folder-name"></span><span class="folder-meta"></span></span>';
  $('.folder-icon', open).append(icon(iconName));
  $('.folder-name', open).textContent = fix(name);
  $('.folder-meta', open).textContent = fix(meta);
  open.addEventListener('click', onOpen);

  const tool = (label, iconId, fn) => {
    const b = document.createElement('button');
    b.className = 'folder-tool';
    b.setAttribute('aria-label', `${label} ${name}`);
    b.append(icon(iconId));
    b.addEventListener('click', fn);
    return b;
  };
  li.append(open, tool('تعديل', 'edit', onRename), tool('حذف', 'trash', onDelete));
  li.dataset.key = searchKey(name);   // للبحث
  return li;
}

function emptyItem(text) {
  const li = document.createElement('li');
  li.className = 'empty';
  li.textContent = fix(text);
  return li;
}

/* ===== التراجع عن الحذف: شريط أسفل الشاشة لمدة 5 ثوانٍ =====
   الحذف يتم فوراً، ونحتفظ بنسخة مما حُذف في الذاكرة؛ زر التراجع يعيدها. */
const UNDO_MS = 5000;
const undoToast = $('#undo-toast');
let undoAction = null;
let undoTimer = null;
let undoTick = null;

function hideUndo() {
  clearTimeout(undoTimer);
  clearInterval(undoTick);
  undoAction = null;
  undoToast.hidden = true;
}

function showUndo(text, restore) {
  hideUndo();
  undoAction = restore;
  $('#undo-text').textContent = fix(text);
  const end = Date.now() + UNDO_MS;
  const count = $('#undo-count');
  count.textContent = fix(Math.ceil(UNDO_MS / 1000));
  undoTick = setInterval(() => {
    count.textContent = fix(Math.max(1, Math.ceil((end - Date.now()) / 1000)));
  }, 200);
  const bar = $('#undo-bar');
  bar.classList.remove('run');
  undoToast.style.setProperty('--undo-ms', UNDO_MS + 'ms');
  undoToast.hidden = false;
  void bar.offsetWidth;            // إعادة تشغيل الحركة
  bar.classList.add('run');
  undoTimer = setTimeout(hideUndo, UNDO_MS);
}

$('#undo-btn').addEventListener('click', async () => {
  const restore = undoAction;
  hideUndo();
  if (!restore) return;
  try {
    await restore();
  } catch (err) {
    console.error('التراجع:', err);
    alert('تعذّر التراجع عن الحذف');
  }
});

/* ===== البحث في الدوائر والغرف: إخفاء العناصر التي لا يطابق اسمها نص البحث ===== */
function filterFolders(ul, input) {
  const q = searchKey(input.value);
  let shown = 0;
  $$('li.folder', ul).forEach((li) => {
    const hit = !q || li.dataset.key.includes(q);
    li.hidden = !hit;
    if (hit) shown++;
  });
  $('li.no-results', ul)?.remove();
  if (q && !shown && $('li.folder', ul)) {
    const li = emptyItem('لا توجد نتائج');
    li.classList.add('no-results');
    ul.append(li);
  }
}

const deptSearch = $('#dept-search');
const roomSearch = $('#room-search');
deptSearch.addEventListener('input', () => filterFolders($('#dept-list'), deptSearch));
roomSearch.addEventListener('input', () => filterFolders($('#room-list'), roomSearch));

function askName(title, current) {
  const name = prompt(title, current)?.trim();
  return name && name !== current ? name : null;
}

async function openDepts() {
  ctx = { key: '', dept: null, room: null };
  try {
    tree = await loadTree();
  } catch (err) {
    console.warn('IndexedDB:', err);
  }
  if (current === 'mode') {   // نحتفظ بالبحث عند الرجوع من الغرف
    deptSearch.value = '';
    deptSel.message('');
  }
  renderDepts();
  show('depts');
}

function renderDepts() {
  const ul = $('#dept-list');
  deptSearch.hidden = !tree.depts.length;
  if (!tree.depts.length) {
    ul.replaceChildren(emptyItem('لا توجد دوائر بعد، اضغط + لإضافة دائرة'));
    return deptSel.attach([]);
  }

  ul.replaceChildren(...tree.depts.map((d) => folderItem(
    'folder', d.name, `${d.rooms.length} غرفة`,
    () => (deptSel.size ? deptSel.toggle(d.id) : openRooms(d)),
    async () => {
      const name = askName('اسم الدائرة', d.name);
      if (!name) return;
      d.name = name;
      await persistTree();
      renderDepts();
    },
    async () => {
      const extra = d.rooms.length ? ` وكل غرفها (${d.rooms.length}) مع ملفاتها وتقدّم المسح` : '';
      if (!(await askConfirm(`حذف دائرة "${d.name}"${extra}؟`))) return;
      // نسخة للتراجع: الدائرة ومكانها وجلسات غرفها مع ملفاتها
      const at = tree.depts.indexOf(d);
      const sessions = await Promise.all(d.rooms.map((r) => loadSession(r.id).catch(() => null)));
      if (d.rooms.length) await clearSession(...d.rooms.map((r) => r.id)).catch((err) => console.error(err));
      await removeDeptFile(d.id);
      tree.depts = tree.depts.filter((x) => x !== d);
      await persistTree();
      renderDepts();
      showUndo(`تم حذف دائرة "${d.name}"`, async () => {
        if (tree.depts.some((x) => x.id === d.id)) return;
        tree.depts.splice(Math.min(at, tree.depts.length), 0, d);
        sortByName(tree.depts);
        await persistTree();
        for (const [i, r] of d.rooms.entries()) if (sessions[i]) await startSession(r.id, sessions[i]);
        refreshDeptFile(d);
        if (current === 'depts') renderDepts();
      });
    },
  )));
  deptSel.attach(tree.depts);   // الضغط المطوّل على الدائرة يحددها (للمشاركة)
  filterFolders(ul, deptSearch);
}

/* ===== تحديد الدوائر/الغرف بالضغط المطوّل ومشاركة ملفاتها =====
   الضغط المطوّل يحدد العنصر (ينبثق قليلاً)، وبعدها الضغط العادي يحدد/يلغي تحديد عناصر أخرى.
   زر المشاركة يسأل: بالتقدم الحالي أو الملفات الأصلية، ثم يجهّز ملفاً واحداً (ZIP، أو xlsx إن كان ملفاً واحداً).
   المشاركة بضغطتين (تجهيز ثم مشاركة) لأن iOS يرفض المشاركة إذا طال الانتظار بعد الضغطة. */
const LONG_PRESS_MS = 450;
const shareMenu = $('#share-menu');
let shareFor = null;     // القائمة التي فتحت نافذة اختيار نوع الملفات
let swallowClick = false;

// ضغط مطوّل باللمس أو الفأرة؛ التحريك (تمرير القائمة) يلغيه
function onLongPress(el, fn) {
  let timer = null;
  let start = null;
  const stop = () => { clearTimeout(timer); timer = null; };
  el.addEventListener('pointerdown', (e) => {
    if (e.button > 0) return;
    swallowClick = false;
    start = [e.clientX, e.clientY];
    stop();
    timer = setTimeout(() => {
      timer = null;
      swallowClick = true;   // الضغطة نفسها لا تفتح العنصر عند رفع الإصبع
      navigator.vibrate?.(25);
      fn();
    }, LONG_PRESS_MS);
  });
  el.addEventListener('pointermove', (e) => {
    if (timer && Math.hypot(e.clientX - start[0], e.clientY - start[1]) > 10) stop();
  });
  ['pointerup', 'pointercancel', 'pointerleave'].forEach((t) => el.addEventListener(t, stop));
  el.addEventListener('contextmenu', (e) => e.preventDefault());   // أندرويد: لا قائمة نسخ/فتح
  el.addEventListener('click', (e) => {
    if (!swallowClick) return;
    swallowClick = false;
    e.stopImmediatePropagation();
  }, true);
}

const filesText = (n) => (n === 1 ? 'ملف واحد' : n === 2 ? 'ملفان' : `${n} ${n <= 10 ? 'ملفات' : 'ملفاً'}`);

/**
 * تحديد ومشاركة لقائمة واحدة (الدوائر أو الغرف).
 * root: شاشة القائمة، word: (n) => نص العدد، what: (items) => وصف المحدد، build: (items, withProgress, onStep) => ملف
 */
function selectable({ root, list, word, what, build, empty }) {
  const ids = new Set();
  const bar = $('.select-bar', root);
  const fab = $('.fab', root);   // زر الإضافة يختفي أثناء التحديد
  const btn = $('.share-btn', bar);
  const label = $('.share-text', btn);
  const msgEl = $('.share-message', root);
  const hint = $('.select-hint', root);
  let all = [];       // عناصر القائمة الحالية { id, … }
  let ready = null;   // { blob, name, type, files } ملف مجهّز ينتظر ضغطة المشاركة
  let build_ = 0;     // رقم آخر تجهيز (لتجاهل تجهيز أُلغي)

  const message = (text, kind = '') => {
    msgEl.textContent = fix(text || '');
    msgEl.hidden = !text;
    msgEl.className = 'message share-message' + (kind ? ' ' + kind : '');
  };
  const reset = (clearMessage = false) => {
    ready = null;
    label.textContent = 'مشاركة';
    if (clearMessage) message('');
  };
  const busy = () => btn.classList.contains('busy');
  const selected = () => all.filter((x) => ids.has(x.id));

  function sync() {
    const n = ids.size;
    list.classList.toggle('selecting', n > 0);
    $$('li.folder', list).forEach((li) => {
      const on = ids.has(li.dataset.id);
      li.classList.toggle('selected', on);
      const b = $('.folder-open', li);
      if (n) b.setAttribute('aria-pressed', String(on));
      else b.removeAttribute('aria-pressed');
    });
    bar.hidden = !n;
    fab.hidden = !!n;
    hint.hidden = !!n || !all.length;
    $('.select-count', bar).textContent = fix(word(n));
  }

  function toggle(id) {
    if (busy()) return;   // لا نغيّر التحديد أثناء التجهيز
    if (ids.has(id)) ids.delete(id);
    else ids.add(id);
    reset(true);
    sync();
  }

  function clear() {
    if (!ids.size && !ready && !busy()) return;
    ids.clear();
    build_++;
    btn.classList.remove('busy');
    reset(true);
    sync();
  }

  // بعد رسم القائمة: items بنفس ترتيب عناصر li
  function attach(items) {
    all = items;
    $$('li.folder', list).forEach((li, i) => {
      li.dataset.id = items[i].id;
      onLongPress($('.folder-open', li), () => toggle(li.dataset.id));
    });
    for (const id of ids) if (!items.some((x) => x.id === id)) ids.delete(id);   // حُذف من القائمة
    sync();
  }

  async function share() {
    if (!ids.size || busy()) return;
    if (ready) {
      const how = await shareOrDownload(ready.blob, ready.name, ready.type);
      if (how === 'cancelled') return;   // يبقى جاهزاً ليعيد المحاولة
      clear();
      message(how === 'shared' ? 'تمت مشاركة الملفات' : 'تم تنزيل الملفات إلى مجلد التنزيلات', 'success');
      return;
    }
    $('#share-menu-hint').textContent = fix(`${what(selected())}. كيف تريد الملفات؟`);
    shareFor = api;
    shareMenu.hidden = false;
    document.body.classList.add('popup-open');
  }

  async function prepare(withProgress) {
    const items = selected();
    if (!items.length) return;
    const token = ++build_;
    btn.classList.add('busy');
    label.textContent = 'جاري التجهيز…';
    message('');
    try {
      const out = await build(items, withProgress, (done, total) => {
        if (token === build_ && total > 1) label.textContent = fix(`جاري التجهيز ${done}/${total}`);
      });
      if (token !== build_) return;   // أُلغي التحديد أثناء التجهيز
      if (!out) {
        reset();
        message(empty, 'error');
        return;
      }
      ready = out;
      label.textContent = 'اضغط للمشاركة';
      message(`الملفات جاهزة (${filesText(out.files)} · ${sizeText(out.blob.size)}) `
        + (withProgress ? 'بالتقدم الحالي' : 'الأصلية بدون تعليم'), 'success');
    } catch (err) {
      console.error('المشاركة:', err);
      if (token !== build_) return;
      reset();
      message('تعذّر تجهيز الملفات، أعد المحاولة', 'error');
    } finally {
      if (token === build_) btn.classList.remove('busy');
    }
  }

  const api = { get size() { return ids.size; }, toggle, clear, attach, share, prepare, message };
  return api;
}

const deptSel = selectable({
  root: $('#screen-depts'),
  list: $('#dept-list'),
  word: (n) => (n === 1 ? 'دائرة واحدة محددة' : `${n} دوائر محددة`),
  what: (depts) => `${depts.length === 1 ? `دائرة "${depts[0].name}"` : `${depts.length} دوائر`}`
    + ` · ${depts.reduce((n, d) => n + d.rooms.length, 0)} غرفة`,
  build: (depts, withProgress, onStep) => buildShareFile(
    depts.map((d) => ({ folder: d.name, rooms: d.rooms })),
    withProgress, depts.length === 1 ? depts[0].name : `${depts.length} دوائر`, onStep),
  empty: 'لا توجد ملفات Excel في الدوائر المحددة',
});

const roomSel = selectable({
  root: $('#screen-rooms'),
  list: $('#room-list'),
  word: (n) => (n === 1 ? 'غرفة واحدة محددة' : `${n} غرف محددة`),
  what: (rooms) => (rooms.length === 1 ? `غرفة "${rooms[0].name}"` : `${rooms.length} غرف`),
  build: (rooms, withProgress, onStep) => buildShareFile(
    [{ folder: '', rooms }], withProgress,
    `${ctx.dept?.name || ''} - ${rooms.length === 1 ? rooms[0].name : `${rooms.length} غرف`}`, onStep),
  empty: 'لا توجد ملفات Excel في الغرف المحددة',
});

const selectionOf = () => (current === 'depts' ? deptSel : current === 'rooms' ? roomSel : null);

function closeShareMenu() {
  if (shareMenu.hidden) return;
  shareMenu.hidden = true;
  if (!popupKind && !confirmDone) document.body.classList.remove('popup-open');
}

shareMenu.addEventListener('click', (e) => {
  const b = e.target.closest('[data-share]');
  if (!b) return;
  closeShareMenu();
  if (b.dataset.share !== 'close') shareFor?.prepare(b.dataset.share === 'progress');
});

function openRooms(dept) {
  ctx = { key: '', dept, room: null };
  roomSel.clear();   // التحديد يخص دائرة واحدة
  roomSel.message('');
  $('#rooms-title').textContent = fix(dept.name);
  showMessage('', false, $('#rooms-message'));
  if (current === 'depts') roomSearch.value = '';   // نحتفظ بالبحث عند الرجوع من الغرفة
  renderRooms();
  show('rooms');
}

function renderRooms() {
  const dept = ctx.dept;
  const ul = $('#room-list');
  roomSearch.hidden = !dept.rooms.length;
  if (!dept.rooms.length) {
    ul.replaceChildren(emptyItem('لا توجد غرف بعد، اضغط + لرفع ملفات الغرف أو إنشاء غرفة'));
    return roomSel.attach([]);
  }

  const items = dept.rooms.map((r) => folderItem(
    'door', r.name, 'لا يوجد ملف',
    () => (roomSel.size ? roomSel.toggle(r.id) : openRoom(r)),
    () => openRoomMenu(dept, r),
    async () => {
      if (!(await askConfirm(`حذف غرفة "${r.name}" مع ملفها وتقدّم المسح؟`))) return;
      // نسخة للتراجع: الغرفة ومكانها وجلستها مع ملفها
      const at = dept.rooms.indexOf(r);
      const saved = await loadSession(r.id).catch(() => null);
      await clearSession(r.id).catch((err) => console.error(err));
      dept.rooms = dept.rooms.filter((x) => x !== r);
      await persistTree();
      refreshDeptFile(dept);
      renderRooms();
      showUndo(`تم حذف غرفة "${r.name}"`, async () => {
        const d = tree.depts.find((x) => x.id === dept.id);   // الدائرة من الشجرة الحالية
        if (!d || d.rooms.some((x) => x.id === r.id)) return;
        d.rooms.splice(Math.min(at, d.rooms.length), 0, r);
        sortByName(d.rooms);
        await persistTree();
        if (saved) await startSession(r.id, saved);
        refreshDeptFile(d);
        if (current === 'rooms' && ctx.dept === d) renderRooms();
      });
    },
  ));
  ul.replaceChildren(...items);
  roomSel.attach(dept.rooms);   // الضغط المطوّل على الغرفة يحددها (للمشاركة)
  filterFolders(ul, roomSearch);

  // حالة كل غرفة (اسم الملف والتقدّم) تُقرأ بعد الرسم
  dept.rooms.forEach(async (r, i) => {
    try {
      const s = await peekSession(r.id);
      if (!s || ctx.dept !== dept) return;
      const meta = $('.folder-meta', items[i]);
      const m = s.matchedRows.length;
      const done = !!s.total && m >= s.total;
      setStatusText(meta, `${done ? '✓ مكتمل · ' : ''}${s.fileName} · مطابق ${m}${s.total ? '/' + s.total : ''}`
        + (s.unregistered.length ? ` · غير مطابق ${s.unregistered.length}` : ''));
      items[i].classList.toggle('done', done);
    } catch (err) {
      console.warn('IndexedDB:', err);
    }
  });
}

/* ===== خيارات الغرفة (زر القلم): تعديل الاسم أو استبدال الملف ===== */
const roomMenu = $('#room-menu');
const replaceInput = $('#replace-input');
let menuTarget = null;             // { dept, room }

async function openRoomMenu(dept, room) {
  menuTarget = { dept, room };
  $('#room-menu-title').textContent = fix(room.name);
  $('#room-menu-file').textContent = fix('');
  $('#menu-add-items').hidden = $('#menu-del-items').hidden = true;
  roomMenu.hidden = false;
  document.body.classList.add('popup-open');
  try {
    const s = await peekSession(room.id);
    if (menuTarget?.room === room) {
      $('#room-menu-file').textContent = fix(s ? `الملف الحالي: ${s.fileName}` : 'لا يوجد ملف');
      $('#menu-add-items').hidden = $('#menu-del-items').hidden = !s;   // الإضافة والحذف تحتاجان ملفاً للغرفة
    }
  } catch (err) {
    console.warn('IndexedDB:', err);
  }
}

function closeRoomMenu() {
  if (roomMenu.hidden) return;
  roomMenu.hidden = true;
  if (!popupKind && !confirmDone) document.body.classList.remove('popup-open');
}

roomMenu.addEventListener('click', async (e) => {
  const b = e.target.closest('[data-menu]');
  if (!b) return;
  const target = menuTarget;
  closeRoomMenu();
  if (b.dataset.menu === 'add-items' && target) return startAddItems(target.dept, target.room);
  if (b.dataset.menu === 'del-items' && target) return startDelItems(target.dept, target.room);
  if (b.dataset.menu !== 'rename' || !target) return;
  const name = askName('اسم الغرفة', target.room.name);
  if (!name) return;
  target.room.name = name;
  await persistTree();
  refreshDeptFile(target.dept);
  if (current === 'rooms') renderRooms();
});

replaceInput.addEventListener('change', () => {
  const file = replaceInput.files[0];
  replaceInput.value = '';   // للسماح باختيار نفس الملف مرة أخرى
  const target = menuTarget;
  closeRoomMenu();
  if (file && target) replaceRoomFile(target.dept, target.room, file);
});

// استبدال ملف الغرفة: جلسة جديدة بالملف الجديد (التقدم السابق يُحذف بعد التأكيد)، مع إمكانية التراجع
async function replaceRoomFile(dept, room, file) {
  const msg = $('#rooms-message');
  try {
    const old = await loadSession(room.id).catch(() => null);
    // تحذير دائماً بعد اختيار الملف، مع ذكر فقدان التقدم إذا كان في الغرفة مسح سابق
    const progress = old && (old.matchedRows.length || old.unregistered.length);
    const text = `سيتم استبدال ملف غرفة "${room.name}"${old ? ` (${old.fileName})` : ''} بالملف "${file.name}"`
      + (progress ? '، وستفقد كل التقدم في هذه الغرفة' : '');
    if (!(await askConfirm(text))) return;

    showMessage('جاري قراءة الملف…', false, msg);
    const buffer = await readFileBuffer(file);
    const table = await readTable(buffer.slice(0));
    const session = blankSession({ fileName: file.name, buffer, table }, guessColumns(table));
    session.imported = true;   // العمودان مخمّنان: يُعرضان للتأكيد عند فتح الغرفة
    await startSession(room.id, session);
    if (state.key === room.id) { state.session = state.table = state.index = state.rows = null; files = {}; }
    refreshDeptFile(dept);
    showMessage('', false, msg);
    if (current === 'rooms') renderRooms();

    showUndo(`تم استبدال ملف غرفة "${room.name}"`, async () => {
      if (old) await startSession(room.id, old);
      else await clearSession(room.id);
      if (state.key === room.id) { state.session = state.table = state.index = state.rows = null; files = {}; }
      refreshDeptFile(dept);
      if (current === 'rooms') renderRooms();
    });
  } catch (err) {
    console.error(err);
    showMessage(err instanceof UserError ? err.message : MSG.broken, true, msg);
  }
}

/* ===== إضافة عناصر جديدة إلى ملف الغرفة (من زر القلم) =====
   الاسم ← مسح الـ QR (يُرفض الرمز الموجود سابقاً) ← المراجعة والتأكيد ← مكان الإضافة (النهاية / الأبجدية)
   ← إضافة عنصر آخر | حفظ وخروج | إلغاء العملية والخروج.
   العناصر تبقى في الذاكرة حتى "حفظ وخروج"، فتُكتب كلها في ملف الاكسل مرة واحدة. */
const addScreen = $('#screen-add');
const addVideo = $('#add-video');
const addCard = $('#add-result');
const addSaveBtn = $('#btn-add-save');
const addNameInput = $('#add-name');
const PLACE_TEXT = { end: 'نهاية الملف', sorted: 'حسب الأبجدية' };
// { dept, room, fileName, codes: Map(رمز -> اسم), pending: [{code, name, place}], name, code, saving }
let adding = null;

async function startAddItems(dept, room) {
  const msg = $('#rooms-message');
  try {
    showMessage('جاري فتح ملف الغرفة…', false, msg);
    const session = await loadSession(room.id);
    if (!session) throw new UserError('لا يوجد ملف لهذه الغرفة');
    const table = await readTable(session.fileBuffer.slice(0), session.sheetName);
    const codes = new Map();
    for (const r of table.rows) {
      const code = extractCode(r.cells[session.qrCol]);
      if (code && !codes.has(code)) codes.set(code, r.cells[session.nameCol] || '');
    }
    adding = { dept, room, fileName: session.fileName, codes, pending: [], name: '', code: '', saving: false };
    showMessage('', false, msg);
    $('#add-subtitle').textContent = fix(`${room.name} · ${session.fileName}`);
    $('#add-save-msg').hidden = true;
    addNameInput.value = '';
    show('add');
    setAddStep('name');
  } catch (err) {
    console.error(err);
    showMessage(err instanceof UserError ? err.message : MSG.broken, true, msg);
  }
}

function setAddStep(step) {
  addScreen.dataset.step = step;
  addScreen.classList.remove('placing');
  const n = adding.pending.length;
  $('#add-pending').hidden = !n;
  $('#add-pending').textContent = fix(n);
  $('#add-name-msg').hidden = true;
  window.scrollTo(0, 0);
  if (step === 'scan') {
    setAddCard('idle');
    openAddCamera();
  } else {
    stopCamera();
  }
}

function setAddCard(status, label = 'وجّه الكاميرا نحو رمز QR', detail = 'الرمز الموجود سابقاً في الملف لا يُضاف', code = '') {
  addCard.dataset.status = status;
  $('.result-icon', addCard).replaceChildren(icon(status === 'bad' ? 'x' : 'scan'));
  $('.result-label', addCard).textContent = fix(label);
  $('.result-name', addCard).textContent = fix(detail);
  $('.result-code', addCard).textContent = fix(code);
  $('.result-code', addCard).hidden = !code;
}

async function openAddCamera() {
  $('#add-camera-msg').hidden = true;
  try {
    await startCamera(addVideo, onAddCode);
  } catch (err) {
    if (current !== 'add' || addScreen.dataset.step !== 'scan') return;
    $('#add-camera-msg-text').textContent = fix(err.message);
    $('#add-camera-msg').hidden = false;
  }
}

function onAddCode(text) {
  if (!adding || current !== 'add' || addScreen.dataset.step !== 'scan') return;
  const code = extractCode(text);
  if (!code) return;
  // موجود سابقاً في الملف، أو أُضيف قبل قليل في نفس العملية: يُرفض
  const inFile = adding.codes.has(code);
  const inNew = adding.pending.find((p) => p.code === code);
  if (inFile || inNew) {
    const name = inFile ? adding.codes.get(code) : inNew.name;
    setAddCard('bad', 'لا يمكن الإضافة: هذا الرمز موجود سابقاً',
      `${name ? `الاسم: ${name}` : 'بدون اسم'}${inFile ? '' : ' (ضمن العناصر الجديدة)'}`, code);
    feedback('bad');
    return;
  }
  adding.code = code;
  feedback('ok');
  $('#add-review-code').textContent = fix(code);
  $('#add-review-name').textContent = fix(adding.name);
  setAddStep('review');
}

$('#add-name-form').addEventListener('submit', (e) => {
  e.preventDefault();
  if (!adding) return;
  unlockAudio();   // iOS: تفعيل الصوت بضغطة المستخدم قبل المسح
  const name = addNameInput.value.replace(/\s+/g, ' ').trim();
  if (!name) {
    $('#add-name-msg').textContent = fix('اكتب اسم العنصر أولاً');
    $('#add-name-msg').hidden = false;
    return;
  }
  adding.name = name;
  addNameInput.blur();   // إخفاء لوحة المفاتيح قبل فتح الكاميرا
  $('#add-scan-name').textContent = fix(name);
  setAddStep('scan');
});

function addPlace(place) {
  if (!adding?.code) return;
  adding.pending.push({ code: adding.code, name: adding.name, place });
  $('#add-done-msg').textContent = fix(`تمت إضافة "${adding.name}" (${PLACE_TEXT[place]})`);
  adding.code = adding.name = '';
  renderAddList();
  setAddStep('done');
}

function renderAddList() {
  const tbody = $('#add-list');
  tbody.textContent = '';
  adding.pending.forEach((p, i) => {
    const tr = document.createElement('tr');
    for (const [text, cls] of [[i + 1, 'seq'], [p.code], [p.name], [PLACE_TEXT[p.place]]]) {
      const td = document.createElement('td');
      if (cls) td.className = cls;
      td.textContent = fix(text);
      tr.append(td);
    }
    tbody.append(tr);
  });
}

function addAnother() {
  addNameInput.value = '';
  $('#add-save-msg').hidden = true;
  setAddStep('name');
}

function exitAdd() {
  stopCamera();
  adding = null;
  show('rooms');
  renderRooms();
}

// إلغاء العملية والخروج بدون حفظ (مع تنبيه إذا كانت هناك عناصر لم تُحفظ)
async function cancelAdd() {
  if (!adding || adding.saving) return;
  const n = adding.pending.length;
  if (n && !(await askConfirm(`سيتم الخروج بدون حفظ ${n === 1 ? 'العنصر الجديد' : `${n} عناصر جديدة`} في الملف`))) return;
  exitAdd();
}

// الرجوع خطوة واحدة
function addBack() {
  if (!adding || adding.saving) return;
  const step = addScreen.dataset.step;
  if (step === 'scan') {
    addNameInput.value = adding.name;
    setAddStep('name');
  } else if (step === 'review') {
    if (addScreen.classList.contains('placing')) addScreen.classList.remove('placing');
    else { adding.code = ''; setAddStep('scan'); }
  } else {
    cancelAdd();
  }
}

// يعدّل ملف الغرفة (إضافة/حذف صفوف) ويحدّث أرقام صفوف التقدّم المحفوظ، ثم شريط تراجع 5 ثوانٍ.
// change(old) يعيد { buffer, rowMap }: rowMap رقم الصف القديم -> الجديد (الصف غير الموجود فيها حُذف).
async function rewriteRoomFile({ dept, room }, change, undoText, done) {
  const old = await loadSession(room.id);
  if (!old) throw new UserError('لم أجد ملف الغرفة');
  const { buffer, rowMap } = await change(old);
  const table = await readTable(buffer.slice(0), old.sheetName);
  const kept = (r) => rowMap.has(Number(r));
  const move = (r) => rowMap.get(Number(r));
  const session = {
    ...old,
    fileBuffer: buffer,
    total: countCoded(table, old.qrCol),
    matchedRows: old.matchedRows.filter(kept).map(move),
    matchedTimes: Object.fromEntries(Object.entries(old.matchedTimes || {})
      .filter(([r]) => kept(r)).map(([r, t]) => [move(r), t])),
    history: old.history
      .filter((h) => h.row === undefined || kept(h.row))
      .map((h) => (h.row !== undefined ? { ...h, row: move(h.row) } : h)),
    editedAt: Date.now(),
  };
  await startSession(room.id, session);
  const forget = () => {
    if (state.key === room.id) { state.session = state.table = state.index = state.rows = null; files = {}; }
  };
  forget();
  refreshDeptFile(dept);
  done();
  showUndo(undoText, async () => {
    await startSession(room.id, old);
    forget();
    refreshDeptFile(dept);
    if (current === 'rooms') renderRooms();
  });
}

// حفظ وخروج: كتابة العناصر في ملف الغرفة وتحديث أرقام صفوف التقدّم المحفوظ، مع إمكانية التراجع
async function saveAddItems() {
  if (!adding || adding.saving) return;
  const a = adding;
  if (!a.pending.length) return exitAdd();
  a.saving = true;
  addSaveBtn.disabled = true;
  addSaveBtn.textContent = fix('جاري الحفظ…');
  $('#add-save-msg').hidden = true;
  try {
    const n = a.pending.length;
    await rewriteRoomFile(a, (old) => addItems(old, a.pending),
      `تم حفظ ${n === 1 ? 'عنصر جديد' : `${n} عناصر جديدة`} في ملف غرفة "${a.room.name}"`, () => {
        a.saving = false;
        exitAdd();
      });
  } catch (err) {
    console.error(err);
    $('#add-save-msg').textContent = fix(err instanceof UserError ? err.message : 'تعذّر حفظ العناصر في الملف');
    $('#add-save-msg').hidden = false;
  } finally {
    a.saving = false;
    addSaveBtn.disabled = false;
    addSaveBtn.replaceChildren(icon('save'), ' حفظ وخروج');
  }
}

/* ===== حذف عناصر من ملف الغرفة (من زر القلم) =====
   التحديد بطريقتين: كتابة الرمز و/أو الاسم (يُحدَّد العنصر المطابق في الملف)، أو النقر على العنصر في قائمة الملف.
   الحذف بعد رسالة تأكيد فيها قائمة العناصر المحددة، مع شريط تراجع 5 ثوانٍ. */
const delScreen = $('#screen-del');
const delBtn = $('#btn-del');
const DEL_LIMIT = 500;            // أقصى عدد صفوف معروضة في القائمة (للسرعة)
// { dept, room, items: [{row, seq, code, name, key}], byRow: Map, matched: Set, sel: Set(row), saving }
let deleting = null;

async function startDelItems(dept, room) {
  const msg = $('#rooms-message');
  try {
    showMessage('جاري فتح ملف الغرفة…', false, msg);
    const session = await loadSession(room.id);
    if (!session) throw new UserError('لا يوجد ملف لهذه الغرفة');
    const table = await readTable(session.fileBuffer.slice(0), session.sheetName);
    const items = table.rows
      .filter((r) => r.cells[session.qrCol] || r.cells[session.nameCol])
      .map((r, i) => {
        const code = extractCode(r.cells[session.qrCol]);
        const name = r.cells[session.nameCol] || '';
        return { row: r.row, seq: i + 1, code, name, key: searchKey(`${code} ${name}`) };
      });
    deleting = {
      dept, room, items,
      byRow: new Map(items.map((it) => [it.row, it])),
      matched: new Set(session.matchedRows),
      sel: new Set(),
      saving: false,
    };
    showMessage('', false, msg);
    $('#del-subtitle').textContent = fix(`${room.name} · ${session.fileName}`);
    $('#del-code').value = $('#del-name').value = $('#del-search').value = '';
    $('#del-find-msg').hidden = true;
    show('del');
    setDelMode('find');
    renderDelSel();
  } catch (err) {
    console.error(err);
    showMessage(err instanceof UserError ? err.message : MSG.broken, true, msg);
  }
}

function setDelMode(mode) {
  delScreen.dataset.mode = mode;
  $$('[data-del-mode]').forEach((t) => t.setAttribute('aria-selected', String(t.dataset.delMode === mode)));
  if (mode === 'list') renderDelAll();
}

function delRow(it, seqText = it.seq) {
  const tr = document.createElement('tr');
  tr.dataset.row = it.row;
  tr.classList.toggle('sel', deleting.sel.has(it.row));
  for (const [text, cls] of [[seqText, 'seq'], [it.code], [it.name]]) {
    const td = document.createElement('td');
    if (cls) td.className = cls;
    td.textContent = fix(text);
    tr.append(td);
  }
  return tr;
}

// قائمة كل عناصر الملف (مع البحث)
function renderDelAll() {
  const words = searchKey($('#del-search').value).split(' ').filter(Boolean);
  const list = words.length ? deleting.items.filter((it) => words.every((w) => it.key.includes(w))) : deleting.items;
  const tbody = $('#del-all');
  tbody.textContent = '';
  list.slice(0, DEL_LIMIT).forEach((it) => tbody.append(delRow(it)));
  const more = $('#del-more');
  more.hidden = list.length <= DEL_LIMIT && list.length > 0;
  more.textContent = fix(list.length ? `و ${list.length - DEL_LIMIT} عنصر آخر، استخدم البحث` : 'لا توجد نتائج');
}

// العناصر المحددة + نص زر الحذف
function renderDelSel() {
  const sel = [...deleting.sel].map((r) => deleting.byRow.get(r)).sort((a, b) => a.seq - b.seq);
  const tbody = $('#del-sel');
  tbody.textContent = '';
  sel.forEach((it) => tbody.append(delRow(it)));
  $('#del-sel-title').hidden = $('#del-sel-box').hidden = !sel.length;
  delBtn.disabled = !sel.length;
  $('#btn-del-text').textContent = fix(sel.length ? `حذف المحدد (${sel.length})` : 'حذف المحدد');
}

function toggleDel(row) {
  if (!deleting || deleting.saving || !deleting.byRow.has(row)) return;
  if (deleting.sel.has(row)) deleting.sel.delete(row);
  else deleting.sel.add(row);
  renderDelSel();
}

// النقر على صف في أي من الجدولين يحدده أو يلغي تحديده
for (const id of ['#del-all', '#del-sel']) {
  $(id).addEventListener('click', (e) => {
    const tr = e.target.closest('tr[data-row]');
    if (!tr) return;
    const row = Number(tr.dataset.row);
    toggleDel(row);
    if (id === '#del-all') tr.classList.toggle('sel', deleting.sel.has(row));
  });
}

$$('[data-del-mode]').forEach((t) => t.addEventListener('click', () => setDelMode(t.dataset.delMode)));
$('#del-search').addEventListener('input', () => deleting && renderDelAll());

function delFindMessage(text, kind) {
  const m = $('#del-find-msg');
  m.textContent = fix(text);
  m.hidden = !text;
  m.classList.toggle('error', kind === 'error');
  m.classList.toggle('success', kind === 'success');
}

// كتابة الرمز و/أو الاسم: إذا وُجد العنصر في الملف يُحدَّد
$('#del-find-form').addEventListener('submit', (e) => {
  e.preventDefault();
  if (!deleting || deleting.saving) return;
  const code = extractCode($('#del-code').value).toLowerCase();
  const name = searchKey($('#del-name').value);
  if (!code && !name) return delFindMessage('اكتب الرمز أو الاسم أو كليهما', 'error');

  const codeOk = (it) => !code || it.code.toLowerCase() === code;
  const nameOk = (it) => !name || searchKey(it.name) === name;
  const found = deleting.items.filter((it) => codeOk(it) && nameOk(it));
  if (!found.length) {
    // توضيح سبب عدم المطابقة عند كتابة الاثنين
    const byCode = code && name ? deleting.items.filter(codeOk) : [];
    if (byCode.length) {
      return delFindMessage(`الرمز موجود لكن باسم: ${[...new Set(byCode.map((it) => it.name || 'بدون اسم'))].join('، ')}`, 'error');
    }
    const byName = code && name ? deleting.items.filter(nameOk) : [];
    if (byName.length) {
      return delFindMessage(`الاسم موجود لكن برمز: ${byName.map((it) => it.code || 'بدون رمز').join('، ')}`, 'error');
    }
    return delFindMessage('لم أجد عنصراً مطابقاً في ملف الغرفة', 'error');
  }
  const fresh = found.filter((it) => !deleting.sel.has(it.row));
  if (!fresh.length) return delFindMessage('العنصر محدد مسبقاً', 'error');
  fresh.forEach((it) => deleting.sel.add(it.row));
  renderDelSel();
  delFindMessage(fresh.length === 1
    ? `تم تحديد: ${fresh[0].name || 'بدون اسم'} (${fresh[0].code || 'بدون رمز'})`
    : `تم تحديد ${fresh.length} عناصر مطابقة`, 'success');
  $('#del-code').value = $('#del-name').value = '';
  document.activeElement?.blur?.();
});

function exitDel() {
  deleting = null;
  show('rooms');
  renderRooms();
}

async function delBack() {
  if (!deleting || deleting.saving) return;
  if (deleting.sel.size && !(await askConfirm('سيتم الخروج بدون حذف العناصر المحددة'))) return;
  exitDel();
}

// تأكيد الحذف مع قائمة العناصر المحددة، ثم الحذف من الملف
async function confirmDel() {
  if (!deleting || deleting.saving || !deleting.sel.size) return;
  const d = deleting;
  const sel = [...d.sel].map((r) => d.byRow.get(r)).sort((a, b) => a.seq - b.seq);
  const n = sel.length;
  const scanned = sel.filter((it) => d.matched.has(it.row)).length;
  const text = `هل تريد حذف ${n === 1 ? 'هذا العنصر' : `هذه العناصر (${n})`} من ملف غرفة "${d.room.name}"؟`
    + (scanned ? ` ${scanned === 1 ? 'عنصر واحد منها ممسوح' : `${scanned} منها ممسوحة`} وسيُحذف من التقدّم أيضاً.` : '');
  if (!(await askConfirm(text, sel)) || deleting !== d) return;

  d.saving = true;
  delBtn.disabled = true;
  $('#btn-del-text').textContent = fix('جاري الحذف…');
  try {
    await rewriteRoomFile(d, (old) => deleteItems(old, sel.map((it) => it.row)),
      `تم حذف ${n === 1 ? 'عنصر' : `${n} عناصر`} من ملف غرفة "${d.room.name}"`, () => {
        d.saving = false;
        exitDel();
      });
  } catch (err) {
    console.error(err);
    d.saving = false;
    if (deleting === d) {
      renderDelSel();
      delFindMessage(err instanceof UserError ? err.message : 'تعذّر حذف العناصر من الملف', 'error');
      setDelMode('find');
    }
  }
}

function openRoom(room) {
  ctx = { key: room.id, dept: ctx.dept, room };
  openHome();
}

/* ===== رفع فولدر الغرف: غرفة لكل ملف Excel باسم الملف ===== */
let importing = false;

// ملفات Excel في أعلى مستوى داخل الفولدر، بدون الملفات المؤقتة (~$) والمخفية
function excelFiles(list) {
  const depth = (f) => (f.webkitRelativePath || '').split('/').length;
  const excel = list.filter((f) => /\.xlsx?$/i.test(f.name) && !/^(~\$|\.)/.test(f.name));
  const top = Math.min(...excel.map(depth));
  return excel
    .filter((f) => depth(f) === top)
    .sort((a, b) => a.name.localeCompare(b.name, 'ar', { numeric: true }));
}

// ترتيب أبجدي بالاسم (عربي، والأرقام بقيمتها: غرفة 2 قبل غرفة 10) — للغرف والدوائر
const sortByName = (list) => list.sort((a, b) => a.name.localeCompare(b.name, 'ar', { numeric: true }));

const roomNameOf = (file) => file.name.replace(/\.xlsx?$/i, '').normalize('NFC').trim() || file.name;

// يضيف ملفاً واحداً إلى الدائرة. يعيد false إذا كانت الغرفة موجودة ولها ملف
async function importRoom(dept, file) {
  const name = roomNameOf(file);
  const same = dept.rooms.filter((r) => r.name.normalize('NFC') === name);
  let room = null;
  for (const r of same) {
    if (!(await peekSession(r.id))) { room = r; break; }
  }
  if (same.length && !room) return false;

  const buffer = await readFileBuffer(file);
  const table = await readTable(buffer.slice(0));
  const session = blankSession({ fileName: file.name, buffer, table }, guessColumns(table));
  session.imported = true;   // العمودان مخمّنان ولم يؤكدهما المستخدم بعد

  const isNew = !room;
  room ??= { id: newId(), name };
  await startSession(room.id, session);
  if (isNew) {
    dept.rooms.push(room);
    sortByName(dept.rooms);
    try {
      await saveTree(tree);
    } catch (err) {
      dept.rooms = dept.rooms.filter((x) => x !== room);
      await clearSession(room.id).catch(() => {});
      throw err;
    }
  }
  return true;
}

async function importFolder(list) {
  const msg = $('#rooms-message');
  const files = excelFiles(list);
  if (!files.length) return showMessage('لم أجد ملفات Excel فيما اخترته', true, msg);

  const dept = ctx.dept;
  const locked = $$('#screen-rooms .topbar, #screen-rooms .actions, #screen-rooms .fab, #room-list');
  const skipped = [];
  const failed = [];
  let added = 0;

  importing = true;
  locked.forEach((el) => { el.setAttribute('inert', ''); });
  $('#screen-rooms .fab').classList.add('busy');
  try {
    // ملف بعد ملف حتى لا تمتلئ ذاكرة الهاتف
    for (const [i, file] of files.entries()) {
      showMessage(`جاري إضافة الغرف… ${i + 1}/${files.length}`, false, msg);
      try {
        if (await importRoom(dept, file)) added++;
        else skipped.push(roomNameOf(file));
      } catch (err) {
        console.error(file.name, err);
        failed.push(`${file.name}: ${err instanceof UserError ? err.message : 'تعذّرت القراءة أو الحفظ على الجهاز'}`);
      }
    }
  } finally {
    importing = false;
    locked.forEach((el) => { el.removeAttribute('inert'); });
    $('#screen-rooms .fab').classList.remove('busy');
  }
  if (added) {
    navigator.storage?.persist?.().catch(() => {});
    refreshDeptFile(dept);   // ملف الدائرة المشترك يُنشأ/يُحدَّث في الخلفية
  }

  renderRooms();
  const lines = [`تمت إضافة ${added} من ${files.length} ملف`];
  if (skipped.length) lines.push(`غرف موجودة مسبقاً ولها ملف (لم تتغيّر): ${skipped.join('، ')}`);
  if (failed.length) lines.push('ملفات لم تُضف:', ...failed);
  showMessage(lines.join('\n'), failed.length > 0, msg);
}

for (const input of [$('#folder-input'), $('#files-input')]) {
  input.addEventListener('change', () => {
    const list = [...input.files];   // نسخة قبل التفريغ
    input.value = '';
    if (list.length && !importing) importFolder(list);
  });
}

/* ===== إضافة دائرة أو غرفة: زر + عائم يفتح نافذة لإدخال الاسم ===== */
const nameDialog = $('#name-dialog');
const nameInput = $('#name-input');
let nameAdd = null;   // ما يُنفَّذ بالاسم عند الإضافة

function askNewName(title, placeholder, add) {
  nameAdd = add;
  $('#name-title').textContent = title;
  nameInput.placeholder = placeholder;
  nameInput.value = '';
  nameDialog.hidden = false;
  document.body.classList.add('popup-open');
  nameInput.focus();   // داخل الضغطة نفسها حتى تظهر لوحة المفاتيح في الآيفون
}

function closeNameDialog() {
  if (nameDialog.hidden) return;
  nameDialog.hidden = true;
  nameAdd = null;
  nameInput.blur();
  if (!popupKind && !confirmDone) document.body.classList.remove('popup-open');
}

nameDialog.addEventListener('click', (e) => {
  if (e.target.closest('[data-name="close"]')) closeNameDialog();
});

$('#name-form').addEventListener('submit', async (e) => {
  e.preventDefault();
  const name = nameInput.value.trim();
  if (!name || !nameAdd) return;
  const add = nameAdd;
  closeNameDialog();
  add(name);
  await persistTree();
});

function addDept() {
  askNewName('دائرة جديدة', 'اسم الدائرة', (name) => {
    tree.depts.push({ id: newId(), name, rooms: [] });
    sortByName(tree.depts);
    renderDepts();
  });
}

/* زر + في شاشة الغرف: قائمة برفع فولدر، أو عدة ملفات، أو إنشاء غرفة فارغة */
const addRoomMenu = $('#add-room-menu');

function openAddRoomMenu() {
  if (!ctx.dept || importing) return;
  addRoomMenu.hidden = false;
  document.body.classList.add('popup-open');
}

function closeAddRoomMenu() {
  if (addRoomMenu.hidden) return;
  addRoomMenu.hidden = true;
  if (!popupKind && !confirmDone && nameDialog.hidden) document.body.classList.remove('popup-open');
}

addRoomMenu.addEventListener('click', (e) => {
  const b = e.target.closest('[data-addroom]');
  if (!b) return;
  const what = b.dataset.addroom;
  // الاختيار من الملفات: نغلق القائمة بعد أن يفتح الـ label نافذة الاختيار (السلوك الافتراضي للضغطة)
  if (what === 'pick') return setTimeout(closeAddRoomMenu, 0);
  closeAddRoomMenu();
  if (what === 'empty') addRoom();
});

function addRoom() {
  const dept = ctx.dept;
  if (!dept) return;
  askNewName('غرفة جديدة', 'اسم الغرفة', (name) => {
    dept.rooms.push({ id: newId(), name });
    sortByName(dept.rooms);
    if (current === 'rooms' && ctx.dept === dept) renderRooms();
  });
}

/* ===== شاشة المسح ===== */
const video = $('#video');
const card = $('#result');
const CARD_MS = 1500;       // مدة ظهور النتيجة
const FADE_MS = 200;        // مدة الخفوت
let cardTimer = null;

function updateCounters() {
  $('#count-matched').textContent = fix(state.session.matchedRows.length);
  $('#count-unreg').textContent = fix(state.session.unregistered.length);
}

// هل طوبقت كل عناصر الملف؟
function isComplete() {
  if (freeMode || !state.session) return false;
  const { session, table } = state;
  const total = countCoded(table, session.qrCol);
  return total > 0 && session.matchedRows.length >= total;
}

// اسم العنصر في صف معيّن
function itemName(row) {
  const cells = state.rows.get(row);
  return cells?.[state.session.nameCol] || `صف ${row}`;
}

const CARD = {
  idle: { icon: 'scan', label: 'وجّه الكاميرا نحو رمز QR' },
  ok:   { icon: 'check', label: 'مطابق' },
  warn: { icon: 'alert', label: 'ممسوح سابقاً' },
  bad:  { icon: 'x', label: 'غير مطابق' },
  other: { icon: 'x', label: 'غير مطابق · في غرفة أخرى' },
  info: { icon: 'undo', label: 'تم التراجع' },
  free: { icon: 'check', label: 'تمت القراءة' },
  done: { icon: 'check', label: 'اكتمل المسح' },
};

// يعرض حالة في بطاقة النتيجة؛ النتائج تعود للوضع الافتراضي بعد 1.5 ثانية
function setCard(status, detail = '', label = CARD[status].label, code = '') {
  if (status === 'idle' && isComplete()) return setCard('done', 'كل العناصر مطابقة');
  clearTimeout(cardTimer);
  card.classList.remove('fade');
  $('.result-icon', card).replaceChildren(icon(CARD[status].icon));
  $('.result-label', card).textContent = fix(label);
  $('.result-name', card).textContent = fix(status === 'idle' ? 'المسح يعمل تلقائياً' : detail);
  card.dataset.status = status === 'free' ? 'ok' : status;   // المسح الحر بلون المطابق
  $('.result-code', card).textContent = fix(code);   // رمز الـ QR الممسوح تحت اسم العنصر
  $('.result-code', card).hidden = !code;

  if (status !== 'idle' && status !== 'done' && status !== 'free') {
    cardTimer = setTimeout(() => {
      card.classList.add('fade');
      cardTimer = setTimeout(() => setCard('idle'), FADE_MS);
    }, CARD_MS);
  }
}

/* ===== شريط آخر رمز مقروء ===== */
const LAST_STATUS = { ok: 'مطابق', warn: 'ممسوح سابقاً', bad: 'غير مطابق', other: 'في غرفة أخرى', undone: 'تم التراجع' };

function showLastScan(last) {
  const bar = $('#last-scan');
  bar.dataset.status = last?.status || 'none';
  $('#last-scan-code').textContent = fix(last?.code || '—');
  $('#last-scan-name').textContent = fix(last?.name || '');
  $('#last-scan-status').textContent = fix(last ? LAST_STATUS[last.status] || '' : '');
  bar.classList.remove('flash');
  if (last) { void bar.offsetWidth; bar.classList.add('flash'); }
}

// يثبّت الرمز المقروء في الشريط ويحفظه مع الجلسة (يبقى بعد الخروج والمتابعة)
function setLastScan(code, status, name = '') {
  state.session.lastScan = { code, status, name, time: Date.now() };
  showLastScan(state.session.lastScan);
}

function persist() {
  saveSession(state.key, state.session).catch((err) => console.error('حفظ الجلسة:', err));
}

// عند قراءة رمز من الكاميرا
function onCode(text) {
  if (freeMode) return onFreeCode(text);
  const res = applyScan(state, text);
  if (!res) return;
  if (res.changed) { updateCounters(); markScanList(); refreshPopup(); }

  if (res.status === 'ok' || res.status === 'warn') {
    setCard(res.status, itemName(res.row), undefined, res.code);
    setLastScan(res.code, res.status, itemName(res.row));
  } else {
    // غير موجود في هذه الغرفة: هل هو في غرفة أخرى من نفس الدائرة؟
    const other = state.other?.get(res.code);
    if (other?.length) {
      const name = other.find((x) => x.name)?.name;
      setCard('other', `${name ? name + ' · ' : ''}موجود في: ${roomsText(other)}`, undefined, res.code);
      setLastScan(res.code, 'other', `${name ? name + ' · ' : ''}${roomsText(other)}`);
    } else {
      setCard('bad', res.repeat ? `${res.code} · مُسجَّل في القائمة سابقاً` : res.code);
      setLastScan(res.code, 'bad');
    }
  }
  persist();   // التقدم + آخر رمز
  if (res.status === 'ok' || res.status === 'bad') showVerdict(res.status);
  feedback(res.status);
  if (isComplete()) stopScanning();
}

// كل العناصر مطابقة: نوقف الكاميرا ونعرض رسالة الاكتمال
function stopScanning() {
  stopCamera();
  torchBtn.hidden = true;
  $('#scan-done-text').textContent = fix(`${state.session.matchedRows.length} من ${countCoded(state.table, state.session.qrCol)} مطابق`);
  $('#btn-done-rooms').hidden = !ctx.dept;
  $('#scan-done').hidden = false;
}

// علامة صح/خطأ كبيرة فوق الكاميرا لفترة قصيرة
const verdict = $('#verdict');
const VERDICT_MS = 900;
let verdictTimer = null;
function showVerdict(status) {
  clearTimeout(verdictTimer);
  delete verdict.dataset.show;
  void verdict.offsetWidth;          // إعادة تشغيل الحركة عند مسح متتالٍ
  verdict.dataset.show = status;
  verdictTimer = setTimeout(() => { delete verdict.dataset.show; }, VERDICT_MS);
}

/* ===== تكبير/تصغير الكاميرا بقرص الإصبعين ===== */
const cameraBox = $('.camera');
const zoomBadge = $('#zoom-badge');
const pointers = new Map();          // الأصابع الملامسة للشاشة: id -> {x, y}
let pinch = null;                    // { dist, zoom } عند بداية القرص
let badgeTimer = null;
let wasPinch = false;                // اللمسة الحالية كانت قرصاً (لا تُحسب نقرة)

const fingerDist = () => {
  const [a, b] = [...pointers.values()];
  return Math.hypot(a.x - b.x, a.y - b.y);
};

function showZoom(value) {
  const z = getZoom();
  // نعرض النسبة بالنسبة لأقل تكبير (1×) حتى لو كانت الكاميرا تبدأ من رقم آخر
  zoomBadge.textContent = fix(`${(value / z.min).toFixed(1)}×`);
  zoomBadge.hidden = false;
  clearTimeout(badgeTimer);
  badgeTimer = setTimeout(() => { zoomBadge.hidden = true; }, 1200);
}

cameraBox.addEventListener('pointerdown', (e) => {
  if (e.pointerType !== 'touch' || e.target.closest('button')) return;
  pointers.set(e.pointerId, { x: e.clientX, y: e.clientY });
  if (pointers.size === 2) { pinch = { dist: fingerDist(), zoom: getZoom().value }; wasPinch = true; }
});

cameraBox.addEventListener('pointermove', (e) => {
  if (!pointers.has(e.pointerId)) return;
  pointers.set(e.pointerId, { x: e.clientX, y: e.clientY });
  if (pointers.size !== 2 || !pinch || pinch.dist < 10) return;
  e.preventDefault();
  showZoom(setZoom(pinch.zoom * (fingerDist() / pinch.dist)));
});

const endPointer = (e) => {
  pointers.delete(e.pointerId);
  if (pointers.size < 2) pinch = null;
};
cameraBox.addEventListener('pointerup', endPointer);
cameraBox.addEventListener('pointercancel', endPointer);

// نقرتان سريعتان تعيدان التكبير للوضع الطبيعي
let lastTap = 0;
cameraBox.addEventListener('pointerup', (e) => {
  if (e.pointerType !== 'touch' || e.target.closest('button') || pointers.size) return;
  if (wasPinch) { wasPinch = false; lastTap = 0; return; }
  const now = Date.now();
  if (now - lastTap < 300) { showZoom(setZoom(getZoom().min)); lastTap = 0; }
  else lastTap = now;
});

// Safari: منع تكبير الصفحة نفسها عند القرص فوق الكاميرا
cameraBox.addEventListener('gesturestart', (e) => e.preventDefault());

function undo() {
  const wasComplete = isComplete();
  const last = undoLast(state);
  if (!last) return setCard('info', '', 'لا يوجد مسح لإلغائه');
  // الشريط يعرض الرمز الملغى مشطوباً (حتى قراءة رمز جديد)
  if (state.session.lastScan?.code === last.code) {
    state.session.lastScan.status = 'undone';
    showLastScan(state.session.lastScan);
  }
  persist();
  updateCounters();
  markScanList();
  refreshPopup();
  setCard('info', last.type === 'match' ? itemName(last.row) : last.code);
  if (wasComplete && !isComplete()) openCamera();
}

/* ===== المسح الحر: نفس الكاميرا والمسح، بدون ملف؛ يعرض محتوى الرمز فقط ===== */
let freeMode = false;
let freeText = '';                 // آخر رمز مقروء (للنسخ)
const copyBtn = $('#btn-copy');

function setFree(on) {
  freeMode = on;
  $('#screen-scan').classList.toggle('free', on);
}

function enterFree() {
  ctx = { key: '', dept: null, room: null };
  setFree(true);
  freeText = '';
  copyBtn.disabled = true;
  copyBtn.textContent = fix('نسخ الرمز');
  $('#screen-scan').classList.remove('list-open');
  setCard('idle');
  show('scan');
  openCamera();
}

function onFreeCode(text) {
  freeText = text;
  setCard('free', '', undefined, text);
  copyBtn.disabled = false;
  copyBtn.textContent = fix('نسخ الرمز');
  showVerdict('ok');
  feedback('ok');
}

// نسخ الرمز: clipboard إن توفرت، وإلا الطريقة القديمة (لبعض متصفحات أندرويد القديمة)
async function copyCode() {
  if (!freeText) return;
  let ok = false;
  try {
    await navigator.clipboard.writeText(freeText);
    ok = true;
  } catch {
    const ta = document.createElement('textarea');
    ta.value = freeText;
    ta.setAttribute('readonly', '');
    ta.style.cssText = 'position:fixed;top:0;opacity:0';
    document.body.append(ta);
    ta.select();
    ta.setSelectionRange(0, ta.value.length);   // iOS
    try { ok = document.execCommand('copy'); } catch { ok = false; }
    ta.remove();
  }
  if (ok) copyBtn.replaceChildren(icon('check'), ' تم النسخ');
  else copyBtn.textContent = 'تعذّر النسخ';
  const copied = freeText;
  setTimeout(() => { if (freeText === copied) copyBtn.textContent = fix('نسخ الرمز'); }, 1500);
}

/* ===== قائمة مواد الغرفة في شاشة المسح (ت + الرمز + الاسم) ===== */
const scanList = $('#scan-list');
const scanListBtn = $('#btn-scan-list');
let scanListOpen = false;          // يبقى الاختيار بين الغرف والجلسات
let scanListRows = [];             // [{ row, tr }] لتحديث لون المطابق بدون إعادة رسم

// يرسم الجدول من ملف الغرفة الحالية (مرة عند دخول المسح)
function renderScanList() {
  const { session, table } = state;
  const el = (tag, text, cls) => {
    const e = document.createElement(tag);
    if (text !== undefined) e.textContent = fix(text);
    if (cls) e.className = cls;
    return e;
  };
  const items = table.rows.filter((r) => r.cells[session.qrCol]);
  scanListRows = [];
  if (!items.length) {
    scanList.replaceChildren(el('p', 'لا توجد مواد في الملف', 'list-more'));
  } else {
    const tbl = el('table');
    const head = el('tr');
    head.append(el('th', 'ت', 'seq'), el('th', 'الرمز'), el('th', 'الاسم'));
    tbl.append(el('thead'));
    tbl.tHead.append(head);
    const body = el('tbody');
    items.forEach((r, i) => {
      const tr = el('tr');
      tr.append(el('td', i + 1, 'seq'), el('td', r.cells[session.qrCol]), el('td', r.cells[session.nameCol] || ''));
      body.append(tr);
      scanListRows.push({ row: r.row, tr });
    });
    tbl.append(body);
    scanList.replaceChildren(tbl);
  }
  markScanList();
  showScanList(scanListOpen);
}

// تلوين المواد المطابقة بالأخضر (بعد كل مسح أو تراجع)
function markScanList() {
  const matched = new Set(state.session.matchedRows);
  scanListRows.forEach(({ row, tr }) => tr.classList.toggle('row-ok', matched.has(row)));
}

function showScanList(open) {
  scanListOpen = open;
  scanList.hidden = !open;
  $('#screen-scan').classList.toggle('list-open', open);
  scanListBtn.setAttribute('aria-expanded', String(open));
  $('#scan-list-label').textContent = fix(open ? 'إخفاء قائمة المواد' : 'عرض قائمة المواد');
}

/* ===== قائمة منبثقة من عدادات شاشة المسح: المطابق / غير المطابق (ت + الرمز + الاسم) ===== */
const popup = $('#popup');
let popupKind = '';                // '' مغلقة | 'matched' | 'unreg'

// الصفوف حسب ترتيب المسح: [رمز، اسم]
function popupRows(kind) {
  const { session } = state;
  if (kind === 'matched') {
    return session.matchedRows.map((row) => [state.rows.get(row)?.[session.qrCol] || '', itemName(row)]);
  }
  // غير المطابق: الاسم من غرفة أخرى في نفس الدائرة إن وُجد
  return session.unregistered.map((u) => {
    const other = state.other?.get(u.code) || [];
    return [u.code, other.find((x) => x.name)?.name || ''];
  });
}

// يملأ القائمة المنبثقة: عنوان + جدول (عمود "ت" يُضاف تلقائياً). rows: [[خلية, …]]
function fillPopup(title, cols, rows) {
  const el = (tag, text, cls) => {
    const e = document.createElement(tag);
    if (text !== undefined) e.textContent = fix(text);
    if (cls) e.className = cls;
    return e;
  };
  $('#popup-title').textContent = fix(`${title} (${rows.length})`);
  const box = $('#popup-list');
  if (!rows.length) {
    box.replaceChildren(el('p', 'لا توجد عناصر', 'list-more'));
    return;
  }
  const tbl = el('table');
  const head = el('tr');
  head.append(el('th', 'ت', 'seq'), ...cols.map((c) => el('th', c)));
  tbl.append(el('thead'));
  tbl.tHead.append(head);
  const body = el('tbody');
  const status = cols.indexOf('الحالة');
  rows.forEach((cells, i) => {
    const tr = el('tr', undefined, cells.ok ? 'row-ok' : '');
    tr.append(el('td', i + 1, 'seq'));
    cells.forEach((c, j) => tr.append(j === status
      ? setStatusText(el('td', undefined, 'status'), c)
      : el('td', c === '' || c == null ? '—' : c)));
    body.append(tr);
  });
  tbl.append(body);
  box.replaceChildren(tbl);
}

function renderPopup() {
  if (popupKind !== 'matched' && popupKind !== 'unreg') return;
  fillPopup(popupKind === 'matched' ? 'المطابق' : 'غير المطابق', ['الرمز', 'الاسم'],
    popupRows(popupKind).map(([code, name]) => [code, name]));
}

/* ===== قوائم بطاقات إحصائيات الغرفة ===== */
const STAT_TITLES = {
  all: 'عناصر الملف',
  matched: 'العناصر المطابقة',
  unreg: 'ممسوحة وليست في الملف',
  other: 'تابعة لغرف أخرى',
};
const whenText = (t) => (t ? `${dateText(t)} ${timeText(t)}` : '');

async function openStatList(kind) {
  const data = statsData;
  if (!data || data.key !== ctx.key) return;
  popupKind = 'stats';
  popup.dataset.kind = kind;
  $('#popup-title').textContent = fix(STAT_TITLES[kind]);
  const box = $('#popup-list');
  box.replaceChildren(Object.assign(document.createElement('p'), { className: 'list-more', textContent: 'جاري التحميل…' }));
  popup.hidden = false;
  box.scrollTop = 0;
  document.body.classList.add('popup-open');

  try {
    const { saved } = data;
    // جدول الملف يُقرأ مرة واحدة عند أول فتح لقائمة تحتاجه
    const needTable = kind === 'all' || kind === 'matched';
    if (needTable && !data.table) {
      data.table = loadSession(data.key).then((s) => {
        if (!s) throw new UserError(MSG.broken);
        return readTable(s.fileBuffer.slice(0), s.sheetName);
      });
    }
    const table = needTable ? await data.table : null;
    const other = kind === 'unreg' || kind === 'other'
      ? data.other || (ctx.room ? await loadOtherRooms(ctx.dept, ctx.room.id).catch(() => new Map()) : new Map())
      : null;
    if (popupKind !== 'stats' || popup.dataset.kind !== kind || statsData !== data) return;   // أُغلقت أو تغيّرت

    const ok = (cells) => Object.assign(cells, { ok: true });
    const roomsOf = (code) => roomsText(other.get(code) || []);
    let cols, rows;
    if (kind === 'all') {
      const matched = new Set(saved.matchedRows);
      cols = ['الرمز', 'الاسم', 'الحالة'];
      rows = table.rows.filter((r) => r.cells[saved.qrCol]).map((r) => (matched.has(r.row)
        ? ok([r.cells[saved.qrCol], r.cells[saved.nameCol], '✓ مطابق'])
        : [r.cells[saved.qrCol], r.cells[saved.nameCol], 'لم يُمسح']));
    } else if (kind === 'matched') {
      const byRow = new Map(table.rows.map((r) => [r.row, r.cells]));
      const times = saved.matchedTimes || {};
      cols = ['الرمز', 'الاسم', 'وقت المسح'];
      rows = [...saved.matchedRows].reverse().map((row) => {   // الأحدث أولاً
        const c = byRow.get(row) || {};
        return [c[saved.qrCol], c[saved.nameCol] || `صف ${row}`, whenText(times[row])];
      });
    } else if (kind === 'unreg') {
      const anyOther = saved.unregistered.some((u) => other.has(u.code));
      cols = ['الرمز', 'وقت المسح', ...(anyOther ? ['موجود في غرفة'] : [])];
      rows = [...saved.unregistered].reverse().map((u) => [u.code, whenText(u.time), ...(anyOther ? [roomsOf(u.code)] : [])]);
    } else {
      cols = ['الاسم', 'الرمز', 'الغرفة'];
      rows = [...saved.unregistered].reverse().filter((u) => other.has(u.code)).map((u) => {
        const list = other.get(u.code);
        return [[...new Set(list.map((x) => x.name).filter(Boolean))].join('، '), u.code, roomsText(list)];
      });
    }
    fillPopup(STAT_TITLES[kind], cols, rows);
  } catch (err) {
    console.error('قائمة الإحصائيات:', err);
    if (popupKind === 'stats') box.replaceChildren(Object.assign(document.createElement('p'), {
      className: 'list-more', textContent: err instanceof UserError ? err.message : 'تعذّر تحميل القائمة',
    }));
  }
}

$('#room-stats').addEventListener('click', (e) => {
  const card = e.target.closest('[data-stat]');
  if (card) openStatList(card.dataset.stat);
});

function openPopup(kind) {
  popupKind = kind;
  popup.dataset.kind = kind;
  renderPopup();
  popup.hidden = false;
  $('#popup-list').scrollTop = 0;
  document.body.classList.add('popup-open');
  // عناصر الغرف الأخرى تُحمَّل في الخلفية: نحدّث الأسماء عند جاهزيتها
  if (kind === 'unreg') state.otherReady?.then(() => { if (popupKind === 'unreg') renderPopup(); });
}

function closePopup() {
  if (!popupKind) return;
  popupKind = '';
  popup.hidden = true;
  document.body.classList.remove('popup-open');
}

// تحديث القائمة المفتوحة بعد مسح أو تراجع
function refreshPopup() {
  if (popupKind) renderPopup();
}

/* ===== الفلاش ===== */
const torchBtn = $('#btn-torch');
let torchWanted = false;     // اختيار المستخدم؛ يُعاد تطبيقه إذا أُعيد تشغيل الكاميرا (مثلاً بعد الخروج والعودة للتطبيق)

function showTorch(on) {
  torchBtn.setAttribute('aria-pressed', String(on));
  torchBtn.setAttribute('aria-label', on ? 'إطفاء الفلاش' : 'تشغيل الفلاش');
}

async function toggleTorch() {
  torchWanted = await setTorch(!torchWanted);
  showTorch(torchWanted);
}

async function openCamera() {
  $('#camera-msg').hidden = true;
  $('#scan-done').hidden = true;
  torchBtn.hidden = true;
  if (isComplete()) return stopScanning();
  try {
    await startCamera(video, onCode);
  } catch (err) {
    $('#camera-msg-text').textContent = fix(err.message);
    $('#camera-msg').hidden = false;
    return;
  }
  if (current !== 'scan' || !hasTorch()) return;
  torchBtn.hidden = false;
  showTorch(torchWanted ? (torchWanted = await setTorch(true)) : false);
}

/* ===== شاشة النتائج ===== */
const LIST_LIMIT = 500;     // أقصى عدد عناصر معروضة في القائمة (للسرعة)
// الملفات تُجهَّز مسبقاً عند فتح الشاشة، حتى تبدأ المشاركة فوراً عند الضغط
// (iOS يرفض المشاركة إذا تأخرت كثيراً بعد ضغطة الزر)
let files = {};             // { marked: {promise, buffer}, unreg: {promise, buffer} }

function resultsMessage(text, kind = '') {
  const el = $('#results-message');
  el.textContent = fix(text);
  el.hidden = !text;
  el.className = 'message' + (kind ? ' ' + kind : '');
}

function fillList(id, items) {
  const ul = $('#' + id);
  const frag = document.createDocumentFragment();
  const add = (cls, ...parts) => {
    const li = document.createElement('li');
    if (cls) li.className = cls;
    parts.forEach(([c, t]) => {
      const span = document.createElement('span');
      span.className = c;
      span.textContent = fix(t);
      li.append(span);
    });
    frag.append(li);
  };

  if (!items.length) add('empty', ['', 'لا توجد عناصر']);
  items.slice(0, LIST_LIMIT).forEach(([name, meta]) => add('', ['item-name', name], ['item-meta', meta]));
  if (items.length > LIST_LIMIT) add('list-more', ['', `و ${items.length - LIST_LIMIT} عنصر آخر`]);
  ul.replaceChildren(frag);
}

const timeText = (t) => new Date(t).toLocaleTimeString([], { hour: '2-digit', minute: '2-digit' });
const dateText = (t) => new Date(t).toLocaleDateString('en-CA');   // yyyy-mm-dd

/** العناصر المطابقة بترتيب المسح (الأحدث أولاً): [{ row, code, name, time }] */
function matchedItems(session) {
  const times = session.matchedTimes || {};
  return [...session.matchedRows].reverse().map((row) => {
    const cells = state.rows.get(row) || {};
    return { row, code: cells[session.qrCol] || '', name: cells[session.nameCol] || `صف ${row}`, time: times[row] };
  });
}

/** يرسم جدول العناصر المطابقة (الأحدث أولاً): الرمز + الاسم + الحالة + التاريخ + الوقت */
function fillMatched(items) {
  const el = (tag, text, cls) => {
    const e = document.createElement(tag);
    if (text !== undefined) e.textContent = fix(text);
    if (cls) e.className = cls;
    return e;
  };
  const box = $('#sheet-matched');
  if (!items.length) {
    box.replaceChildren(el('p', 'لا توجد عناصر', 'list-more'));
    return;
  }

  const tbl = el('table');
  const head = el('tr');
  head.append(el('th', 'ت', 'seq'));
  ['الرمز', 'الاسم', 'الحالة', 'التاريخ', 'الوقت'].forEach((t) => head.append(el('th', t)));
  tbl.append(el('thead'));
  tbl.tHead.append(head);

  const body = el('tbody');
  items.slice(0, LIST_LIMIT).forEach(({ code, name, time: t }, i) => {
    const tr = el('tr', undefined, 'row-ok');
    tr.append(el('td', i + 1, 'seq'));
    tr.append(el('td', code));
    tr.append(el('td', name));
    tr.append(setStatusText(el('td', undefined, 'status'), '✓ مطابق'));
    tr.append(el('td', t ? dateText(t) : ''));
    tr.append(el('td', t ? timeText(t) : ''));
    body.append(tr);
  });
  tbl.append(body);

  box.replaceChildren(tbl);
  if (items.length > LIST_LIMIT) {
    box.append(el('p', `و ${items.length - LIST_LIMIT} عنصر آخر (موجودة في الملف المحفوظ)`, 'list-more'));
  }
}

/* ===== تبويب المتبقي: المواد التي لم تُمسح بعد مع بحث ===== */
let remainingItems = [];   // [{ seq, code, name, key }] بترتيب الملف الأصلي

// توحيد النص للبحث: حذف التشكيل وتوحيد أشكال الألف والياء والتاء المربوطة
const searchKey = (t) => String(t).toLowerCase()
  .replace(/[\u064B-\u0652\u0640]/g, '')
  .replace(/[أإآ]/g, 'ا').replace(/ى/g, 'ي').replace(/ة/g, 'ه')
  .replace(/\s+/g, ' ').trim();

function setRemaining(session, table, matchedSet) {
  remainingItems = table.rows
    .filter((r) => r.cells[session.qrCol] && !matchedSet.has(r.row))
    .map((r, i) => {
      const code = r.cells[session.qrCol];
      const name = r.cells[session.nameCol] || '';
      return { seq: i + 1, code, name, key: searchKey(code + ' ' + name) };
    });
  $('#remaining-search').value = '';
  fillRemaining();
}

/** يرسم جدول المتبقي حسب نص البحث: ت + الرمز + الاسم */
function fillRemaining() {
  const el = (tag, text, cls) => {
    const e = document.createElement(tag);
    if (text !== undefined) e.textContent = fix(text);
    if (cls) e.className = cls;
    return e;
  };
  const box = $('#sheet-remaining');
  const q = searchKey($('#remaining-search').value);
  const items = q ? remainingItems.filter((it) => it.key.includes(q)) : remainingItems;

  if (!items.length) {
    const p = el('p', remainingItems.length ? 'لا توجد نتائج' : 'تم مسح كل المواد ', 'list-more');
    if (!remainingItems.length) p.append(icon('check'));
    box.replaceChildren(p);
    return;
  }

  const tbl = el('table');
  const head = el('tr');
  head.append(el('th', 'ت', 'seq'));
  ['الرمز', 'الاسم'].forEach((t) => head.append(el('th', t)));
  tbl.append(el('thead'));
  tbl.tHead.append(head);

  const body = el('tbody');
  items.slice(0, LIST_LIMIT).forEach(({ seq, code, name }) => {
    const tr = el('tr');
    tr.append(el('td', seq, 'seq'));
    tr.append(el('td', code));
    tr.append(el('td', name));
    body.append(tr);
  });
  tbl.append(body);

  box.replaceChildren(tbl);
  if (q) box.prepend(el('p', `${items.length} من ${remainingItems.length}`, 'list-more'));
  if (items.length > LIST_LIMIT) {
    box.append(el('p', `و ${items.length - LIST_LIMIT} عنصر آخر، استخدم البحث`, 'list-more'));
  }
  box.scrollTop = 0;
}

/** يرسم جدول الرموز غير المطابقة الموجودة في غرف أخرى من نفس الدائرة: الاسم + الرمز + الغرفة */
function fillOther(items) {
  const el = (tag, text, cls) => {
    const e = document.createElement(tag);
    if (text !== undefined) e.textContent = fix(text);
    if (cls) e.className = cls;
    return e;
  };
  const box = $('#sheet-other');
  const tbl = el('table');
  const head = el('tr');
  head.append(el('th', 'ت', 'seq'));
  ['الاسم', 'الرمز', 'الغرفة'].forEach((t) => head.append(el('th', t)));
  tbl.append(el('thead'));
  tbl.tHead.append(head);

  const body = el('tbody');
  items.slice(0, LIST_LIMIT).forEach(({ code, other }, i) => {
    const tr = el('tr');
    tr.append(el('td', i + 1, 'seq'));
    tr.append(el('td', [...new Set(other.map((x) => x.name).filter(Boolean))].join('، ')));
    tr.append(el('td', code));
    tr.append(el('td', roomsText(other)));
    body.append(tr);
  });
  tbl.append(body);

  box.replaceChildren(tbl);
  if (items.length > LIST_LIMIT) {
    box.append(el('p', `و ${items.length - LIST_LIMIT} عنصر آخر (موجودة في ملف غير المطابق)`));
    box.lastChild.className = 'list-more';
  }
}

/** يرسم معاينة الإكسل: أعمدة الملف الأصلي + الحالة + التاريخ + الوقت (مثل النسخة المحفوظة) */
function fillSheet(table, matchedSet, times) {
  // أعمدة الحالة/التاريخ/الوقت الموجودة في الملف تُملأ بدل إضافة أعمدة مكررة
  const existing = findAddedCols(table.columns);
  const cols = table.columns.filter((c) => !existing.includes(c.col)
    && (c.title || table.rows.some((r) => r.cells[c.col])));
  const el = (tag, text, cls) => {
    const e = document.createElement(tag);
    if (text !== undefined) e.textContent = fix(text);
    if (cls) e.className = cls;
    return e;
  };

  const tbl = el('table');
  const head = el('tr');
  head.append(el('th', 'ت', 'seq'));
  cols.forEach((c) => head.append(el('th', c.title)));
  ['الحالة', 'التاريخ', 'الوقت'].forEach((t) => head.append(el('th', t, 'added')));
  tbl.append(el('thead'));
  tbl.tHead.append(head);

  const body = el('tbody');
  table.rows.slice(0, LIST_LIMIT).forEach((r, i) => {
    const ok = matchedSet.has(r.row);
    const t = times[r.row];
    const tr = el('tr', undefined, ok ? 'row-ok' : '');
    tr.append(el('td', i + 1, 'seq'));
    cols.forEach((c) => tr.append(el('td', r.cells[c.col] || '')));
    // للصفوف غير الممسوحة نعرض ما كان في الملف أصلاً (كما في النسخة المحفوظة)
    const orig = (i) => (existing[i] ? r.cells[existing[i]] || '' : '');
    tr.append(setStatusText(el('td', undefined, 'added status'), ok ? '✓ مطابق' : orig(0)));
    tr.append(el('td', ok && t ? dateText(t) : orig(1), 'added'));
    tr.append(el('td', ok && t ? timeText(t) : orig(2), 'added'));
    body.append(tr);
  });
  tbl.append(body);

  const box = $('#sheet-excel');
  box.replaceChildren(tbl);
  if (table.rows.length > LIST_LIMIT) {
    box.append(el('p', `و ${table.rows.length - LIST_LIMIT} صف آخر (موجودة في الملف المحفوظ)`, 'list-more'));
  }
}

/** صفحة المطابقة: كل عنصر له رمز في الملف الأصلي وبنفس ترتيبه، والحالة حسب المسح */
function openMatch() {
  const { session, table } = state;
  const matchedSet = new Set(session.matchedRows);
  const items = table.rows.filter((r) => r.cells[session.qrCol]);

  const tbl = document.createElement('table');
  const head = tbl.createTHead().insertRow();
  ['ت', 'الرمز', 'الاسم', 'الحالة'].forEach((t, i) => {
    const th = document.createElement('th');
    th.textContent = fix(t);
    if (i === 0) th.className = 'seq';
    head.append(th);
  });

  const body = tbl.createTBody();
  items.forEach((r, i) => {
    const ok = matchedSet.has(r.row);
    const tr = body.insertRow();
    if (ok) tr.className = 'row-ok';
    const seq = tr.insertCell();
    seq.className = 'seq';
    seq.textContent = fix(i + 1);
    tr.insertCell().textContent = fix(r.cells[session.qrCol]);
    tr.insertCell().textContent = fix(r.cells[session.nameCol] || '');
    const status = tr.insertCell();
    status.className = 'status';
    setStatusText(status, ok ? '✓ مطابق' : 'لم يُمسح');
  });

  $('#sheet-match').replaceChildren(tbl);
  $('#match-subtitle').textContent = fix(`${ctx.room ? ctx.room.name + ' · ' : ''}مطابق ${matchedSet.size} من ${items.length}`);
  show('match');
  $('#sheet-match').scrollTop = 0;
}

// يبدأ تجهيز ملف في الخلفية ويحفظ الناتج عند اكتماله
function prepare(kind, build) {
  const entry = { buffer: null };
  entry.promise = build().then((buf) => (entry.buffer = buf));
  entry.promise.catch((err) => console.error('تجهيز الملف:', err));
  files[kind] = entry;
}

let openingResults = false;
async function openResults() {
  if (openingResults) return;
  openingResults = true;
  try {
    await state.otherReady;   // نحتاج فهرس الغرف الأخرى لكتابة التقرير
  } finally {
    openingResults = false;
  }
  if (!state.session) return;
  const { session, table } = state;
  const qrCol = session.qrCol;
  const matchedSet = new Set(session.matchedRows);

  const times = session.matchedTimes || {};
  const remaining = table.rows.filter((r) => r.cells[qrCol] && !matchedSet.has(r.row)).length;
  const unregList = unregItems(session);
  const unreg = unregList.map((u) => [
    u.code,
    `${dateText(u.time)} ${timeText(u.time)}`
      + (u.other.length ? ` · موجود في غرفة: ${roomsText(u.other)}` : ''),
  ]);
  const inOther = unregList.filter((u) => u.other.length).length;

  $('#sum-matched').textContent = fix(session.matchedRows.length);
  $('#sum-remaining').textContent = fix(remaining);
  $('#sum-unreg').textContent = fix(unreg.length);
  $('#tab-unreg').textContent = fix(`غير مطابق (${unreg.length})`);
  $('#tab-matched').textContent = fix(`مطابق (${session.matchedRows.length})`);
  $('#tab-remaining').textContent = fix(`متبقي (${remaining})`);
  setRemaining(session, table, matchedSet);
  fillSheet(table, matchedSet, times);
  const matched = matchedItems(session);
  fillMatched(matched);
  fillList('list-unregistered', unreg);
  fillOther(unregList.filter((u) => u.other.length));
  $('#tab-other').hidden = !inOther;
  $('#tab-other').textContent = fix(`في غرف أخرى (${inOther})`);
  selectTab('excel');
  resultsMessage(inOther ? `${inOther} من الرموز غير المطابقة موجودة في غرف أخرى من نفس الدائرة` : '');

  $('#btn-save-unreg').disabled = unreg.length === 0;
  $('#btn-save-matched').disabled = matched.length === 0;
  files = {};
  prepare('marked', () => buildMarked(session));
  if (matched.length) prepare('matched', () => buildMatched(matched));
  if (unreg.length) prepare('unreg', () => buildUnregistered(unregList));

  show('results');
}

/** اسم ملف النتيجة: <الدائرة> - <الغرفة> - <الحالة>.xlsx
 *  (في وضع الملف الواحد يُستخدم اسم ملف الإكسل الأصلي بدل الدائرة والغرفة) */
function resultFileName(status) {
  const parts = ctx.room
    ? [ctx.dept?.name, ctx.room.name]
    : [state.session.fileName.replace(/\.xlsx$/i, '')];
  // حذف الرموز الممنوعة في أسماء الملفات
  const clean = (t) => String(t).replace(/[\\/:*?"<>|]+/g, ' ').replace(/\s+/g, ' ').trim();
  return [...parts, status].filter(Boolean).map(clean).join(' - ') + '.xlsx';
}

async function saveFile(kind, btn) {
  const entry = files[kind];
  if (!entry || btn.classList.contains('busy')) return;
  const name = kind === 'marked' ? markedFileName(state.session.fileName)
    : resultFileName(kind === 'matched' ? 'مطابق' : 'غير مطابق');

  // الملف لم يجهز بعد: ننتظره ثم نطلب ضغطة جديدة (حتى لا ترفض iOS المشاركة)
  if (!entry.buffer) {
    const label = btn.textContent;
    btn.classList.add('busy');
    btn.textContent = fix('جاري التجهيز…');
    try {
      await entry.promise;
      resultsMessage('الملف جاهز، اضغط الزر مرة أخرى للحفظ');
    } catch {
      resultsMessage('تعذّر تجهيز الملف، أعد المحاولة', 'error');
      prepare(kind, {
        marked: () => buildMarked(state.session),
        matched: () => buildMatched(matchedItems(state.session)),
        unreg: () => buildUnregistered(unregItems()),
      }[kind]);
    } finally {
      btn.classList.remove('busy');
      btn.textContent = fix(label);
    }
    return;
  }

  const result = await shareOrDownload(entry.buffer, name);
  if (result !== 'cancelled') resultsMessage('تم تجهيز الملف', 'success');
}

function backToScan() {
  setCard('idle');
  show('scan');
  openCamera();
}

/* ===== تبويبات النتائج ===== */
function selectTab(name) {
  $$('.tab[data-tab]').forEach((t) => t.setAttribute('aria-selected', String(t.dataset.tab === name)));
  $$('[data-list]').forEach((l) => { l.hidden = l.dataset.list !== name; });
}

/* ===== ربط الأزرار ===== */
/* ===== النسخة الاحتياطية (استبدال كامل) =====
   الحفظ بضغطتين: الأولى تجهّز الملف وتعرض ملخصه، والثانية تفتح المشاركة
   (iOS يرفض المشاركة إذا طال الانتظار بعد الضغطة، كما في ملفات النتائج). */
const backupBtn = $('#btn-backup');
const backupText = $('#btn-backup-text');
const backupMsg = $('#backup-message');
const restoreLabel = $('#restore-label');

function backupMessage(text, kind = '') {
  backupMsg.textContent = fix(text || '');
  backupMsg.hidden = !text;
  backupMsg.className = 'message' + (kind ? ' ' + kind : '');
}

function resetBackup(clearMessage = false) {
  backupReady = null;
  backupText.textContent = 'حفظ نسخة';
  if (clearMessage) backupMessage('');
}

const sizeText = (bytes) => bytes < 1024 * 1024
  ? `${Math.max(1, Math.round(bytes / 1024))} KB`
  : `${(bytes / 1024 / 1024).toFixed(1)} MB`;

async function backup() {
  if (backupBtn.classList.contains('busy')) return;

  if (backupReady) {
    const how = await shareOrDownload(backupReady.blob, backupReady.name, BACKUP_MIME);
    if (how === 'cancelled') return;   // تبقى جاهزة ليعيد المحاولة
    resetBackup();
    backupMessage(how === 'shared'
      ? 'تمت مشاركة النسخة. تأكد أنها حُفظت في مكان آمن (الملفات أو واتساب)'
      : 'تم تنزيل النسخة إلى مجلد التنزيلات', 'success');
    return;
  }

  backupBtn.classList.add('busy');
  backupText.textContent = 'جاري التجهيز…';
  backupMessage('');
  try {
    const { blob, summary } = await buildBackup();
    if (isEmpty(summary)) {
      resetBackup();
      backupMessage('لا توجد بيانات لحفظها بعد');
      return;
    }
    backupReady = { blob, name: backupFileName() };
    backupText.textContent = 'اضغط للحفظ';
    backupMessage(`النسخة جاهزة: ${summaryText(summary)} · الحجم ${sizeText(blob.size)}`, 'success');
  } catch (err) {
    console.error('النسخة الاحتياطية:', err);
    resetBackup();
    backupMessage('تعذّر تجهيز النسخة، أعد المحاولة', 'error');
  } finally {
    backupBtn.classList.remove('busy');
  }
}

$('#restore-input').addEventListener('change', async (e) => {
  const file = e.target.files[0];
  e.target.value = '';   // لاختيار نفس الملف مرة أخرى
  if (!file) return;
  resetBackup(true);

  restoreLabel.classList.add('busy');
  let data;
  try {
    data = await readBackup(file);
  } catch (err) {
    console.warn('قراءة النسخة:', err);
    backupMessage(err instanceof UserError ? err.message : 'تعذّرت قراءة الملف', 'error');
    return;
  } finally {
    restoreLabel.classList.remove('busy');
  }

  let now = null;
  try { now = await currentSummary(); } catch (err) { console.warn('ملخص البيانات الحالية:', err); }
  const t = data.createdAt;
  const when = t ? ` (${dateText(t)} ${timeText(t)})` : '';
  const warn = now && !isEmpty(now)
    ? `\n\nسيتم حذف كل البيانات الحالية في هذا الهاتف (${summaryText(now)}) واستبدالها بالنسخة. لا يمكن التراجع.`
    : '';
  if (!await askConfirm(`استعادة النسخة${when}؟\n${summaryText(data.summary)}${warn}`)) return;

  restoreLabel.classList.add('busy');
  try {
    await restoreBackup(data.entries);
  } catch (err) {
    console.error('الاستعادة:', err);
    restoreLabel.classList.remove('busy');
    backupMessage(err?.name === 'QuotaExceededError'
      ? 'لا توجد مساحة كافية في الهاتف لاستعادة النسخة، ولم يتغير شيء'
      : 'تعذّرت الاستعادة، ولم يتغير شيء', 'error');
    return;
  }
  navigator.storage?.persist?.().catch(() => {});
  // إعادة تحميل التطبيق حتى تُقرأ البيانات الجديدة من البداية (يعمل بدون إنترنت عبر الكاش)
  sessionStorage.setItem('restored', summaryText(data.summary));
  location.reload();
});

{
  const restored = sessionStorage.getItem('restored');
  if (restored) {
    sessionStorage.removeItem('restored');
    show('backup');   // بعد إعادة التحميل: نعرض نتيجة الاستعادة في شاشتها
    backupMessage(`تمت الاستعادة: ${restored}`, 'success');
  }
}

const actions = {
  'toggle-theme': toggleTheme,
  start: startNew,
  resume,
  restart,
  'delete-file': deleteFile,
  finish: openResults,
  undo,
  'toggle-scan-list': () => showScanList(!scanListOpen),
  'popup-matched': () => openPopup('matched'),
  'popup-unreg': () => openPopup('unreg'),
  'popup-close': closePopup,
  'retry-camera': openCamera,
  'toggle-torch': toggleTorch,
  'save-marked': () => saveFile('marked', $('#btn-save-marked')),
  'save-matched': () => saveFile('matched', $('#btn-save-matched')),
  'save-unregistered': () => saveFile('unreg', $('#btn-save-unreg')),
  'back-to-scan': backToScan,
  'new-session': newSession,
  'results-back': () => openHome(),
  'open-match': openMatch,
  'match-back': () => show('results'),
  'home-back': homeBack,
  'mode-single': () => { ctx = { key: '', dept: null, room: null }; openHome(); },
  'mode-depts': openDepts,
  'mode-free': enterFree,
  backup,
  'open-backup': () => show('backup'),
  'add-dept': addDept,
  'add-room': openAddRoomMenu,
  'select-cancel': () => selectionOf()?.clear(),
  'share-selected': () => selectionOf()?.share(),
  'free-back': () => show('mode'),
  'copy-code': copyCode,
  'go-mode': () => show('mode'),
  'go-depts': openDepts,
  'add-back': addBack,
  'add-cancel': cancelAdd,
  'add-retry': openAddCamera,
  'add-confirm': () => addScreen.classList.add('placing'),
  'add-place-end': () => addPlace('end'),
  'add-place-sorted': () => addPlace('sorted'),
  'add-another': addAnother,
  'add-save': saveAddItems,
  'del-back': delBack,
  'del-confirm': confirmDel,
};

document.addEventListener('click', (e) => {
  const tab = e.target.closest('[data-tab]');
  if (tab) return selectTab(tab.dataset.tab);

  const btn = e.target.closest('[data-action]');
  if (!btn || btn.disabled) return;
  unlockAudio();   // iOS: تفعيل الصوت يجب أن يكون داخل ضغطة زر
  actions[btn.dataset.action]?.();
});

$('#remaining-search').addEventListener('input', fillRemaining);

// إيقاف الكاميرا عند إخفاء التطبيق، وإعادة تشغيلها عند العودة لشاشة المسح
document.addEventListener('visibilitychange', () => {
  if (current === 'add' && addScreen.dataset.step === 'scan') {
    if (document.hidden) stopCamera();
    else openAddCamera();
    return;
  }
  if (current !== 'scan') return;
  if (document.hidden) { stopCamera(); torchBtn.hidden = true; }
  else openCamera();
});

// ماذا يفعل الرجوع في كل شاشة (نفس أزرار → داخل التطبيق)
function goBack() {
  const back = {
    depts: () => show('mode'),
    backup: () => show('mode'),
    rooms: openDepts,
    home: homeBack,
    scan: () => (freeMode ? show('mode') : openHome()),   // الجلسة محفوظة تلقائياً، ويظهر زر المتابعة
    results: () => openHome(),
    match: () => show('results'),
    add: addBack,
    del: delBack,
  };
  (back[current] || (() => show('mode')))();
}

/* ===== تسجيل الـ Service Worker للعمل أوفلاين ===== */
if ('serviceWorker' in navigator) {
  window.addEventListener('load', () => {
    navigator.serviceWorker.register('service-worker.js').catch((err) => console.warn('SW:', err));
  });
}
