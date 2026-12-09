// التنقل بين الشاشات وربط الأزرار والوضع الليلي/النهاري
import { startCamera, stopCamera, applyScan, undoLast } from './scanner.js';
import { feedback, unlockAudio } from './feedback.js';
import {
  readFileBuffer, readTable, guessColumns, buildIndex, countCoded, colLetter, UserError, MSG,
  buildMarked, buildUnregistered, shareOrDownload, markedFileName, UNREG_FILE_NAME,
} from './excel.js';
import { state, startSession, saveSession, loadSession, peekSession, clearSession } from './store.js';

const $ = (sel, root = document) => root.querySelector(sel);
const $$ = (sel, root = document) => [...root.querySelectorAll(sel)];

/* ===== التنقل بين الشاشات ===== */
let current = 'home';

function show(name) {
  // مغادرة شاشة المسح تعني إيقاف الكاميرا
  if (current === 'scan' && name !== 'scan') stopCamera();

  $$('.screen').forEach((s) => { s.hidden = s.dataset.screen !== name; });
  current = name;
  window.scrollTo(0, 0);
}

/* ===== الوضع الليلي/النهاري ===== */
const media = matchMedia('(prefers-color-scheme: dark)');

function applyTheme(theme) {
  document.documentElement.setAttribute('data-theme', theme);
  // لون شريط المتصفح/الحالة يطابق خلفية التطبيق
  $('meta[name="theme-color"]').content = theme === 'dark' ? '#131A18' : '#F3F5F4';
  // الأيقونة تعرض الوضع الذي سننتقل إليه
  $$('.theme-icon').forEach((el) => { el.textContent = theme === 'dark' ? '☀' : '☾'; });
}

function toggleTheme() {
  const next = document.documentElement.getAttribute('data-theme') === 'dark' ? 'light' : 'dark';
  localStorage.setItem('theme', next);   // الاختيار اليدوي يُحفظ
  applyTheme(next);
}

// إذا لم يختر المستخدم يدوياً نتبع إعداد الهاتف
media.addEventListener('change', (e) => {
  if (!localStorage.getItem('theme')) applyTheme(e.matches ? 'dark' : 'light');
});
applyTheme(document.documentElement.getAttribute('data-theme'));

/* ===== الشاشة الرئيسية ===== */
const fileInput = $('#file-input');
const fileLabel = $('.btn-file');
const fileInfo = $('#file-info');
const nameSel = $('#name-col');
const qrSel = $('#qr-col');
const btnStart = $('#btn-start');
const btnResume = $('#btn-resume');

// الملف المختار حالياً قبل بدء الجلسة
let picked = null;   // { fileName, buffer, table }

function showMessage(text, isError = false) {
  const el = $('#home-message');
  el.textContent = text || '';
  el.hidden = !text;
  el.classList.toggle('error', isError);
}

function fillSelect(select, columns, selected) {
  select.replaceChildren(...columns.map((c) => {
    const o = document.createElement('option');
    o.value = c.col;
    o.textContent = `${colLetter(c.col)} — ${c.title || 'بدون عنوان'}`;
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
  $('#col-hint').textContent = text;
  btnStart.disabled = coded === 0;
}

async function onFilePicked(file) {
  picked = null;
  fileInfo.hidden = true;
  btnStart.disabled = true;
  showMessage('جاري قراءة الملف…');
  fileLabel.classList.add('busy');

  try {
    const buffer = await readFileBuffer(file);
    // نحتفظ بنسخة من الملف قبل أن يقرأها ExcelJS (للحفظ في الجلسة كما هو)
    const table = await readTable(buffer.slice(0));
    picked = { fileName: file.name, buffer, table };

    const guess = guessColumns(table);
    fillSelect(nameSel, table.columns, guess.nameCol);
    fillSelect(qrSel, table.columns, guess.qrCol);
    $('#file-name').textContent = file.name;
    $('#row-count').textContent = table.rows.length;
    fileInfo.hidden = false;
    showMessage('');
    updateHint();
  } catch (err) {
    console.error(err);
    showMessage(err instanceof UserError ? err.message : MSG.broken, true);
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
  state.session = session;
  state.table = table;
  state.index = buildIndex(table, session.qrCol);
  state.rows = new Map(table.rows.map((r) => [r.row, r.cells]));   // رقم الصف -> الخلايا

  $('#count-total').textContent = countCoded(table, session.qrCol);
  updateCounters();
  setCard('idle');
  show('scan');
  openCamera();
}

// يمنع تنفيذ زر البدء/المتابعة مرتين بضغطتين سريعتين
let opening = false;

async function startNew() {
  if (!picked || opening) return;
  opening = true;
  try {
    // تنبيه قبل استبدال جلسة سابقة فيها تقدم
    const old = await peekSession();
    if (old && (old.matchedRows.length || old.unregistered.length)
        && !confirm('توجد جلسة سابقة غير منتهية وسيتم استبدالها. متابعة؟')) return;
    await createSession();
  } catch (err) {
    console.error(err);
    showMessage('تعذّر حفظ الجلسة على الجهاز، تأكد من وجود مساحة كافية', true);
  } finally {
    opening = false;
  }
}

async function createSession() {
  const session = {
    fileName: picked.fileName,
    fileBuffer: picked.buffer,
    sheetName: picked.table.sheetName,
    headerRow: picked.table.headerRow,
    nameCol: Number(nameSel.value),
    qrCol: Number(qrSel.value),
    matchedRows: [],
    unregistered: [],
    history: [],
    startedAt: Date.now(),
  };
  await startSession(session);
  // طلب تخزين دائم حتى لا يحذف المتصفح الجلسة عند امتلاء المساحة
  navigator.storage?.persist?.().catch(() => {});
  btnResume.hidden = false;
  btnResume.textContent = `متابعة الجلسة السابقة (${session.fileName})`;
  enterScan(session, picked.table);
}

async function resume() {
  if (opening) return;
  opening = true;
  showMessage('جاري فتح الجلسة…');
  try {
    const session = await loadSession();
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

async function newSession() {
  if (!confirm('سيتم حذف الجلسة الحالية من الجهاز. هل حفظت الملفات؟')) return;
  await clearSession();
  state.session = state.table = state.index = state.rows = null;
  files = {};
  picked = null;
  fileInfo.hidden = true;
  btnStart.disabled = true;
  btnResume.hidden = true;
  showMessage('');
  show('home');
}

// إظهار زر المتابعة إذا وُجدت جلسة محفوظة
async function checkSaved() {
  try {
    const saved = await peekSession();
    if (saved) {
      btnResume.hidden = false;
      btnResume.textContent = `متابعة الجلسة السابقة (${saved.fileName})`;
    }
  } catch (err) {
    console.warn('IndexedDB:', err);
  }
}
checkSaved();

/* ===== شاشة المسح ===== */
const video = $('#video');
const card = $('#result');
const CARD_MS = 1500;       // مدة ظهور النتيجة
const FADE_MS = 200;        // مدة الخفوت
let cardTimer = null;

function updateCounters() {
  $('#count-matched').textContent = state.session.matchedRows.length;
  $('#count-unreg').textContent = state.session.unregistered.length;
}

// اسم الايتم في صف معيّن
function itemName(row) {
  const cells = state.rows.get(row);
  return cells?.[state.session.nameCol] || `صف ${row}`;
}

const CARD = {
  idle: { icon: '⌖', label: 'وجّه الكاميرا نحو رمز QR' },
  ok:   { icon: '✓', label: 'مطابق' },
  warn: { icon: '!', label: 'ممسوح سابقاً' },
  bad:  { icon: '✕', label: 'غير مسجل' },
  info: { icon: '↶', label: 'تم التراجع' },
};

// يعرض حالة في بطاقة النتيجة؛ النتائج تعود للوضع الافتراضي بعد 1.5 ثانية
function setCard(status, detail = '', label = CARD[status].label) {
  clearTimeout(cardTimer);
  card.classList.remove('fade');
  card.dataset.status = status;
  $('.result-icon', card).textContent = CARD[status].icon;
  $('.result-label', card).textContent = label;
  $('.result-name', card).textContent = status === 'idle' ? 'المسح يعمل تلقائياً' : detail;

  if (status !== 'idle') {
    cardTimer = setTimeout(() => {
      card.classList.add('fade');
      cardTimer = setTimeout(() => setCard('idle'), FADE_MS);
    }, CARD_MS);
  }
}

function persist() {
  saveSession(state.session).catch((err) => console.error('حفظ الجلسة:', err));
}

// عند قراءة رمز من الكاميرا
function onCode(text) {
  const res = applyScan(state, text);
  if (!res) return;
  if (res.changed) { persist(); updateCounters(); }

  if (res.status === 'ok' || res.status === 'warn') setCard(res.status, itemName(res.row));
  else setCard('bad', res.repeat ? `${res.code} · مُسجَّل في القائمة سابقاً` : res.code);
  feedback(res.status);
}

function undo() {
  const last = undoLast(state);
  if (!last) return setCard('info', '', 'لا يوجد مسح لإلغائه');
  persist();
  updateCounters();
  setCard('info', last.type === 'match' ? itemName(last.row) : last.code);
}

async function openCamera() {
  $('#camera-msg').hidden = true;
  try {
    await startCamera(video, onCode);
  } catch (err) {
    $('#camera-msg-text').textContent = err.message;
    $('#camera-msg').hidden = false;
  }
}

/* ===== شاشة النتائج ===== */
const LIST_LIMIT = 500;     // أقصى عدد عناصر معروضة في القائمة (للسرعة)
// الملفات تُجهَّز مسبقاً عند فتح الشاشة، حتى تبدأ المشاركة فوراً عند الضغط
// (iOS يرفض المشاركة إذا تأخرت كثيراً بعد ضغطة الزر)
let files = {};             // { marked: {promise, buffer}, unreg: {promise, buffer} }

function resultsMessage(text, kind = '') {
  const el = $('#results-message');
  el.textContent = text;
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
      span.textContent = t;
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

// يبدأ تجهيز ملف في الخلفية ويحفظ الناتج عند اكتماله
function prepare(kind, build) {
  const entry = { buffer: null };
  entry.promise = build().then((buf) => (entry.buffer = buf));
  entry.promise.catch((err) => console.error('تجهيز الملف:', err));
  files[kind] = entry;
}

function openResults() {
  const { session, table } = state;
  const qrCol = session.qrCol;
  const codeOf = (row) => state.rows.get(row)?.[qrCol] ?? '';
  const matchedSet = new Set(session.matchedRows);

  const matched = session.matchedRows.map((r) => [itemName(r), codeOf(r)]);
  const remaining = table.rows
    .filter((r) => r.cells[qrCol] && !matchedSet.has(r.row))
    .map((r) => [r.cells[session.nameCol] || `صف ${r.row}`, r.cells[qrCol]]);
  const unreg = session.unregistered.map((u) => [u.code, timeText(u.time)]);

  $('#sum-matched').textContent = matched.length;
  $('#sum-remaining').textContent = remaining.length;
  $('#sum-unreg').textContent = unreg.length;
  fillList('list-matched', matched);
  fillList('list-remaining', remaining);
  fillList('list-unregistered', unreg);
  selectTab('matched');
  resultsMessage('');

  $('#btn-save-unreg').disabled = unreg.length === 0;
  files = {};
  prepare('marked', () => buildMarked(session));
  if (unreg.length) prepare('unreg', () => buildUnregistered(session.unregistered));

  show('results');
}

async function saveFile(kind, btn) {
  const entry = files[kind];
  if (!entry || btn.classList.contains('busy')) return;
  const name = kind === 'marked' ? markedFileName(state.session.fileName) : UNREG_FILE_NAME;

  // الملف لم يجهز بعد: ننتظره ثم نطلب ضغطة جديدة (حتى لا ترفض iOS المشاركة)
  if (!entry.buffer) {
    const label = btn.textContent;
    btn.classList.add('busy');
    btn.textContent = 'جاري التجهيز…';
    try {
      await entry.promise;
      resultsMessage('الملف جاهز، اضغط الزر مرة أخرى للحفظ');
    } catch {
      resultsMessage('تعذّر تجهيز الملف، أعد المحاولة', 'error');
      prepare(kind, kind === 'marked'
        ? () => buildMarked(state.session)
        : () => buildUnregistered(state.session.unregistered));
    } finally {
      btn.classList.remove('busy');
      btn.textContent = label;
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
  $$('.tab').forEach((t) => t.setAttribute('aria-selected', String(t.dataset.tab === name)));
  $$('.list').forEach((l) => { l.hidden = l.dataset.list !== name; });
}

/* ===== ربط الأزرار ===== */
const actions = {
  'toggle-theme': toggleTheme,
  start: startNew,
  resume,
  finish: openResults,
  undo,
  'retry-camera': openCamera,
  'save-marked': () => saveFile('marked', $('#btn-save-marked')),
  'save-unregistered': () => saveFile('unreg', $('#btn-save-unreg')),
  'back-to-scan': backToScan,
  'new-session': newSession,
};

document.addEventListener('click', (e) => {
  const tab = e.target.closest('[data-tab]');
  if (tab) return selectTab(tab.dataset.tab);

  const btn = e.target.closest('[data-action]');
  if (!btn || btn.disabled) return;
  unlockAudio();   // iOS: تفعيل الصوت يجب أن يكون داخل ضغطة زر
  actions[btn.dataset.action]?.();
});

// إيقاف الكاميرا عند إخفاء التطبيق، وإعادة تشغيلها عند العودة لشاشة المسح
document.addEventListener('visibilitychange', () => {
  if (current !== 'scan') return;
  if (document.hidden) stopCamera();
  else openCamera();
});

/* ===== تسجيل الـ Service Worker للعمل أوفلاين ===== */
if ('serviceWorker' in navigator) {
  window.addEventListener('load', () => {
    navigator.serviceWorker.register('service-worker.js').catch((err) => console.warn('SW:', err));
  });
}
