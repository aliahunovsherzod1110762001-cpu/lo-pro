// Lo Pro Документ — просмотр, редактирование и конвертация документов
import * as pdfjsLib from 'pdfjs-dist';
import * as XLSX from 'xlsx-js-style';
import { Capacitor, registerPlugin } from '@capacitor/core';
import { Filesystem, Directory } from '@capacitor/filesystem';
import { Share } from '@capacitor/share';
import { createEvaluator, addr, numToCol, colToNum } from './formula.js';
import { esc, readDoc, readEpub, writeEpub, readFb2, writeFb2, zipList, makeZip, rarList } from './formats.js';
import { renderDocx, makePages, setEditable, stats as wordStats, semanticHtml, buildDocxFromDom, docxFromHtml, textToPagesHtml } from './word.js';
const buildDocx = ({ html, text }) => docxFromHtml(html != null ? html : textToPagesHtml(text));
import { cellCss, mergeMap, sheetHtml, sheetToWs as sheetToWsStyled, domTableToSheet, insertRow, deleteRow, insertCol, deleteCol, ptToPx } from './sheet.js';
import { pdfToSheet } from './pdftable.js';
import { htmlToTextPdf } from './textpdf.js';
import { readXlsxStyles } from './xlsxstyles.js';
import * as library from './library.js';

pdfjsLib.GlobalWorkerOptions.workerSrc = './pdf.worker.min.mjs';

const $ = (id) => document.getElementById(id);
const isNative = Capacitor.isNativePlatform();
const APP_VERSION = '3.1.3';

// ---------- состояние ----------
// doc: {name, base, kind, type, buffer, html, text, sheets, pdf, url, entries, meta}
// type: txt | rich | xlsx | pdf | image | archive ; kind = исходный формат
let doc = null;
let editing = false;
let dirty = false;
let activeSheet = 0;
let sel = { r: 0, c: 0 };
const stack = []; // для возврата в архив

// ---------- общая тема программы и цвет системных полос ----------
const UI_THEMES = {
  blue: { name: 'Синяя', bg: '#f3f5f9', top: '#1f4fd1', card: '#ffffff' },
  white: { name: 'Белая', bg: '#ffffff', top: '#ffffff', card: '#f5f6f8' },
  warm: { name: 'Тёплая', bg: '#f3ead8', top: '#7a5c33', card: '#fbf6ea' },
  gray: { name: 'Серая', bg: '#e3e5e9', top: '#3c4043', card: '#f2f3f5' },
  dark: { name: 'Тёмная', bg: '#16181d', top: '#22252c', card: '#22252c' },
  black: { name: 'Чёрная', bg: '#000000', top: '#000000', card: '#111111' },
};
const UI_KEY = 'lopro.ui';
let UI = 'blue'; try { UI = localStorage.getItem(UI_KEY) || 'blue'; } catch (e) { /* */ }
if (!UI_THEMES[UI]) UI = 'blue';
function applyUi() { document.documentElement.dataset.ui = UI; syncBars(true); }
function setUi(k) { UI = k; try { localStorage.setItem(UI_KEY, k); } catch (e) { /* */ } applyUi(); }
function uiThemeRow(box) {
  const d = document.createElement('div'); d.className = 'rs-row';
  d.innerHTML = `<div class="rs-l">Тема программы</div><div class="ui-themes">${Object.entries(UI_THEMES).map(([k, t]) => `<button class="ui-theme${UI === k ? ' on' : ''}" data-u="${k}"><i style="background:${t.top}"></i><b style="background:${t.bg}"></b><span>${t.name}</span></button>`).join('')}</div>`;
  box.appendChild(d);
  d.querySelectorAll('.ui-theme').forEach((b) => (b.onclick = () => { setUi(b.dataset.u); d.querySelectorAll('.ui-theme').forEach((x) => x.classList.toggle('on', x === b)); }));
}
function uiThemeSheet() {
  $('sheetTitle').textContent = 'Оформление программы'; const box = $('sheetItems'); box.innerHTML = '';
  uiThemeRow(box);
  const n = document.createElement('div'); n.className = 'cfg-note'; n.textContent = 'Цвет страниц книги меняется отдельно: «Вид» во время чтения.'; box.appendChild(n);
  $('sheet').classList.remove('hidden');
}
// верхняя и нижняя системные полосы Android — того же цвета, что край экрана программы
const SysBars = isNative ? registerPlugin('SystemBars') : null;
let barsLast = '';
function solidBg(el) {
  // мелкие элементы и всё, что прокручивается на главном экране, в истории и «О программе»
  // (кнопки, плитки, ярлыки форматов), полосы не перекрашивают — там берётся цвет фона экрана
  const minW = innerWidth * 0.9;
  for (; el && el.nodeType === 1; el = el.parentElement) {
    if (el.getBoundingClientRect().width < minW) continue;
    if (el.closest('#home, #about, #history, #merge') && el.tagName !== 'MAIN') continue;
    const cs = getComputedStyle(el);
    const m = cs.backgroundColor.match(/rgba?\(([\d.]+),\s*([\d.]+),\s*([\d.]+)(?:,\s*([\d.]+))?/);
    if (m && (m[4] == null || +m[4] > 0.5)) return [+m[1], +m[2], +m[3]];
  }
  const m = getComputedStyle(document.body).backgroundColor.match(/([\d.]+),\s*([\d.]+),\s*([\d.]+)/);
  return m ? [+m[1], +m[2], +m[3]] : [255, 255, 255];
}
const hex = (c) => '#' + c.map((v) => Math.round(v).toString(16).padStart(2, '0')).join('');
const isLight = (c) => 0.299 * c[0] + 0.587 * c[1] + 0.114 * c[2] > 150;
function syncBars(force) {
  try {
    const w = innerWidth / 2, top = solidBg(document.elementFromPoint(w, 1)), bot = solidBg(document.elementFromPoint(w, innerHeight - 1));
    const key = hex(top) + hex(bot); if (!force && key === barsLast) return; barsLast = key; if (window.__loproDebug) window.__lastBars = key;
    document.querySelector('meta[name=theme-color]')?.setAttribute('content', hex(top));
    if (SysBars) SysBars.set({ top: hex(top), bottom: hex(bot), lightTop: isLight(top), lightBottom: isLight(bot) }).catch(() => {});
  } catch (e) { /* */ }
}
setInterval(() => { if (!document.hidden) syncBars(); }, 600);
document.addEventListener('visibilitychange', () => { if (!document.hidden) syncBars(true); });
applyUi();
$('themeBtn').onclick = uiThemeSheet;

const EXT = {
  pdf: ['pdf', 'pdf'], docx: ['rich', 'docx'], doc: ['rich', 'doc'], epub: ['rich', 'epub'], fb2: ['rich', 'fb2'],
  xlsx: ['xlsx', 'xlsx'], xls: ['xlsx', 'xlsx'], xlsm: ['xlsx', 'xlsx'], ods: ['xlsx', 'xlsx'], csv: ['xlsx', 'csv'],
  txt: ['txt', 'txt'], md: ['txt', 'txt'], json: ['txt', 'txt'], log: ['txt', 'txt'], xml: ['txt', 'txt'], html: ['txt', 'txt'], htm: ['txt', 'txt'], ini: ['txt', 'txt'], rtf: ['txt', 'txt'],
  jpg: ['image', 'image'], jpeg: ['image', 'image'], png: ['image', 'image'], webp: ['image', 'image'], bmp: ['image', 'image'], gif: ['image', 'image'],
  zip: ['archive', 'zip'], rar: ['archive', 'rar'],
};

// ---------- UI-утилиты ----------
function busy(on, text = 'Подождите…') { $('busyText').textContent = text; $('busy').classList.toggle('hidden', !on); }
let toastTimer;
function toast(msg, action) {
  const t = $('toast'); t.innerHTML = '';
  const s = document.createElement('span'); s.textContent = msg; t.appendChild(s);
  if (action) { const b = document.createElement('button'); b.textContent = action.label; b.onclick = () => { t.classList.add('hidden'); action.fn(); }; t.appendChild(b); }
  t.classList.remove('hidden'); clearTimeout(toastTimer);
  toastTimer = setTimeout(() => t.classList.add('hidden'), action ? 7000 : 2500);
}
function sheetMenu(title, items) {
  $('sheetTitle').textContent = title;
  const box = $('sheetItems'); box.innerHTML = '';
  for (const it of items) {
    const b = document.createElement('button'); b.className = 'sheet-item';
    b.innerHTML = `<span class="ic">${it.icon}</span><span>${esc(it.label)}${it.hint ? `<small>${esc(it.hint)}</small>` : ''}</span>`;
    b.onclick = async () => { closeSheet(); try { await it.fn(); } catch (e) { fail(e); } };
    box.appendChild(b);
  }
  $('sheet').classList.remove('hidden');
}
function closeSheet() { $('sheet').classList.add('hidden'); }
function fail(e) { console.error(e); busy(false); toast('Ошибка: ' + (e && e.message ? e.message : e)); }
const fmtSize = (n) => (n < 1024 ? n + ' Б' : n < 1048576 ? (n / 1024).toFixed(1) + ' КБ' : (n / 1048576).toFixed(1) + ' МБ');

// ---------- сохранение файлов ----------
function blobToBase64(blob) {
  return new Promise((res, rej) => { const r = new FileReader(); r.onload = () => res(String(r.result).split(',')[1]); r.onerror = rej; r.readAsDataURL(blob); });
}
// После конвертации/сохранения: меню «Поделиться / Сохранить в… / Открыть»
const FileSaver = registerPlugin('FileSaver');
const extOf = (n) => n.split('.').pop().toLowerCase();
const mimeOf = (n) => (MIME[extOf(n)] || (EXT[extOf(n)]?.[0] === 'image' ? 'image/' + extOf(n).replace('jpg', 'jpeg') : 'application/octet-stream')).split(';')[0];
const cleanName = (n) => n.replace(/[\\/:*?"<>|]/g, '_');
async function saveBlob(blob, filename) { return deliver([{ blob, name: filename }]); }
async function deliver(files) {
  files = files.map((f) => ({ ...f, name: cleanName(f.name) }));
  const title = files.length === 1 ? '✅ Готово: ' + files[0].name : `✅ Готово: файлов ${files.length}`;
  const one = files.length === 1 ? files[0] : null;
  const canOpen = one && EXT[extOf(one.name)] && extOf(one.name) !== extOf(doc?.name || '');
  if (!isNative) {
    const download = () => files.forEach((f, i) => setTimeout(() => {
      const url = URL.createObjectURL(f.blob); const a = document.createElement('a'); a.href = url; a.download = f.name;
      document.body.appendChild(a); a.click(); a.remove(); setTimeout(() => URL.revokeObjectURL(url), 30000);
    }, i * 300));
    const items = [{ icon: '💾', label: 'Скачать', fn: download }];
    if (canOpen) items.push({ icon: '👁️', label: 'Открыть результат', fn: () => openResult(one) });
    return sheetMenu(title, items);
  }
  busy(true, 'Подготавливаю файл…');
  try { await Filesystem.rmdir({ path: 'out', directory: Directory.Cache, recursive: true }); } catch (e) { /* папки ещё нет */ }
  const written = [];
  for (const f of files) {
    busy(true, files.length > 1 ? `Подготавливаю файл ${written.length + 1} из ${files.length}…` : 'Подготавливаю файл…');
    const r = await writeBlobNative('out/' + f.name, Directory.Cache, f.blob);
    written.push({ uri: r.uri, path: decodeURIComponent(r.uri.replace(/^file:\/\//, '')), name: f.name, mime: mimeOf(f.name) });
  }
  busy(false);
  const items = [
    { icon: '📤', label: 'Поделиться / отправить', hint: 'Telegram, почта, Google Диск…', fn: () => Share.share({ title: files.length === 1 ? files[0].name : 'Файлы', files: written.map((w) => w.uri), dialogTitle: 'Отправить' }).catch(() => {}) },
    { icon: '📁', label: one ? 'Сохранить в…' : 'Сохранить в папку…', hint: 'выберите папку на телефоне', fn: async () => {
      const r = one ? await FileSaver.saveAs({ path: written[0].path, name: one.name, mime: written[0].mime }) : await FileSaver.saveToFolder({ files: written.map(({ path, name, mime }) => ({ path, name, mime })) });
      if (!r.cancelled) toast(one ? 'Файл сохранён' : `Сохранено файлов: ${r.saved}`);
    } },
    { icon: '📥', label: 'Быстро сохранить в «Документы»', hint: 'папка Документы/Lo Pro', fn: async () => {
      busy(true, 'Сохраняю…');
      try { for (const f of files) await writeBlobNative('Lo Pro/' + f.name, Directory.Documents, f.blob); } finally { busy(false); }
      toast('Сохранено в Документы/Lo Pro');
    } },
  ];
  if (canOpen) items.push({ icon: '👁️', label: 'Открыть результат', hint: 'посмотреть или изменить', fn: () => openResult(one) });
  sheetMenu(title, items);
}
async function openResult(f) {
  if (doc) stack.push(doc);
  try { await openFile(new File([f.blob], f.name)); } catch (e) { doc = stack.pop(); fail(e); }
}
const CHUNK = 3 * 256 * 1024; // 768 КБ за раз
async function writeBlobNative(path, directory, blob) {
  if (!blob.size) return Filesystem.writeFile({ path, data: '', directory, recursive: true });
  let r;
  for (let off = 0; off < blob.size; off += CHUNK) {
    const data = await blobToBase64(blob.slice(off, off + CHUNK));
    if (off === 0) r = await Filesystem.writeFile({ path, data, directory, recursive: true });
    else await Filesystem.appendFile({ path, data, directory });
  }
  return r;
}
const MIME = {
  pdf: 'application/pdf', txt: 'text/plain;charset=utf-8', csv: 'text/csv;charset=utf-8', html: 'text/html;charset=utf-8',
  docx: 'application/vnd.openxmlformats-officedocument.wordprocessingml.document',
  xlsx: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet', png: 'image/png',
  epub: 'application/epub+zip', fb2: 'application/x-fictionbook+xml', zip: 'application/zip',
};
const textBlob = (s, type = 'txt') => new Blob(['﻿' + s], { type: MIME[type] });

// ---------- открытие ----------
$('fileInput').addEventListener('change', (e) => { const f = e.target.files[0]; e.target.value = ''; if (f) { stack.length = 0; openFile(f).catch(fail); } });
$('newTextBtn').onclick = () => { stack.length = 0; doc = { name: 'Новый текст.txt', base: 'Новый текст', kind: 'txt', type: 'txt', text: '' }; showViewer(); setEditing(true); };
$('newDocBtn').onclick = () => { stack.length = 0; doc = { name: 'Новый документ.docx', base: 'Новый документ', kind: 'docx', type: 'rich', html: '<h1>Заголовок</h1><p>Начните печатать…</p>' }; showViewer(); setEditing(true); };
$('newSheetBtn').onclick = () => { stack.length = 0; doc = { name: 'Новая таблица.xlsx', base: 'Новая таблица', kind: 'xlsx', type: 'xlsx', sheets: [{ name: 'Лист1', rows: [] }] }; activeSheet = 0; showViewer(); };
$('zipInput').addEventListener('change', async (e) => {
  const files = [...e.target.files]; e.target.value = '';
  if (!files.length) return;
  try {
    busy(true, 'Создаю ZIP-архив…');
    const entries = await Promise.all(files.map(async (f) => ({ name: f.name, data: new Uint8Array(await f.arrayBuffer()) })));
    const out = makeZip(entries); busy(false);
    await saveBlob(new Blob([out], { type: MIME.zip }), (files.length === 1 ? files[0].name.replace(/\.[^.]+$/, '') : 'Архив') + '.zip');
  } catch (err) { fail(err); }
});

async function openFile(file, opts = {}) {
  busy(true, 'Открываю файл…'); const T0 = performance.now(); const tl = (m) => { if (window.__loproDebug) console.log('T ' + m + ' ' + Math.round(performance.now() - T0)); };
  if (doc) { savePos(); stopAuto(); await stopTts(); }
  const d = await loadDoc(file); tl('load');
  if (d.type === 'xlsx') activeSheet = 0;
  if (['epub', 'fb2'].includes(d.kind)) d.reflow = true; // книги — сразу в режиме чтения
  const m = await library.remember(file, { type: d.type, kind: d.kind, title: d.meta?.title || '', author: d.meta?.author || '' });
  tl('remember'); if (m) { d.libId = m.id; d.savedPos = m.pos; d.bookmarks = m.bookmarks || []; if (d.type === 'rich' && typeof m.reflow === 'boolean') d.reflow = m.reflow; d.ttsPos = m.tts || null; d.posAt = m.posAt || 0; } // режим чтения запоминается для каждого файла
  d.srcUri = opts.uri || m?.srcUri || ''; d.srcPath = opts.path || m?.srcPath || '';
  if (m && (opts.uri || opts.path)) library.update(m.id, { ...(opts.uri ? { srcUri: opts.uri } : {}), ...(opts.path ? { srcPath: opts.path } : {}) });
  if (!d.srcPath && d.srcUri && FB) FB.pathFromUri({ uri: d.srcUri }).then((r) => { if (r?.path) { d.srcPath = r.path; if (m) library.update(m.id, { srcPath: r.path }); } }).catch(() => {});
  d.ready = false; doc = d; busy(false); sel = { r: 0, c: 0 };
  try {
    await showViewer(); tl('viewer');
    if (d.savedPos && doc === d && isReadable()) { restorePos(d.savedPos); updateProgress(); if ((d.savedPos.frac || 0) > 0.01) toast('↩ С места, где вы остановились'); }
  } finally { d.ready = true; }
}
// Читает файл в объект документа (без показа на экране)
async function loadDoc(file) {
  const lower = file.name.toLowerCase();
  const ext = lower.split('.').pop();
  let [type, kind] = EXT[ext] || (file.type.startsWith('image/') ? ['image', 'image'] : file.type.startsWith('text/') ? ['txt', 'txt'] : [null]);
  if (!type) throw new Error('Этот формат не поддерживается: .' + ext);
  const buffer = await file.arrayBuffer();
  const d = { name: file.name, base: file.name.replace(/(\.fb2)?\.[^.]+$/i, ''), kind, type, buffer, meta: {} };
  if (kind === 'docx') {
    const mammoth = (await import('mammoth/mammoth.browser.js')).default;
    d.html = (await mammoth.convertToHtml({ arrayBuffer: buffer })).value || '<p></p>';
  } else if (kind === 'doc') {
    d.html = readDoc(buffer);
  } else if (kind === 'epub') {
    const r = readEpub(buffer); d.html = r.html; d.meta = { title: r.title, author: r.author, cover: r.cover };
  } else if (kind === 'fb2') {
    const r = readFb2(buffer); d.html = r.html; d.meta = { title: r.title, author: r.author, cover: r.cover };
  } else if (type === 'xlsx') {
    const wb = ext === 'csv' ? XLSX.read(decodeText(buffer), { type: 'string' }) : XLSX.read(buffer, { type: 'array', cellDates: true, cellFormula: true, sheetStubs: true });
    let styles = {};
    if (/^xls[xm]$/.test(ext)) { try { styles = readXlsxStyles(buffer); } catch (e) { console.warn('styles', e); } }
    d.sheets = wb.SheetNames.map((n) => ({ name: n, rows: sheetToRows(wb.Sheets[n]), st: styles[n]?.st || [], colW: styles[n]?.colW || [], rowH: styles[n]?.rowH || [], merges: wb.Sheets[n]['!merges'] || [] }));
  } else if (type === 'txt') {
    d.text = decodeText(buffer).replace(/\r\n?/g, '\n'); // Windows-переводы строк: поле ввода всё равно хранит \n — иначе смещения (подсветка, место чтения) уезжают
  } else if (type === 'pdf') {
    d.pdf = await pdfjsLib.getDocument({ data: new Uint8Array(buffer.slice(0)) }).promise;
  } else if (type === 'image') {
    d.url = URL.createObjectURL(new Blob([buffer], { type: file.type || 'image/' + ext }));
  } else if (type === 'archive') {
    d.entries = kind === 'zip' ? zipList(buffer) : await rarList(buffer);
  }
  return d;
}
function decodeText(buffer) {
  const u = new Uint8Array(buffer);
  try { return new TextDecoder('utf-8', { fatal: true }).decode(u).replace(/^﻿/, ''); }
  catch { return new TextDecoder('windows-1251').decode(u); }
}
function sheetToRows(ws) {
  const rows = [];
  if (!ws || !ws['!ref']) return rows;
  const R = XLSX.utils.decode_range(ws['!ref']);
  for (let r = R.s.r; r <= R.e.r; r++) {
    for (let c = R.s.c; c <= R.e.c; c++) {
      const cell = ws[XLSX.utils.encode_cell({ r, c })]; if (!cell || (cell.t === 'z' && !cell.f)) continue;
      let v;
      if (cell.f) v = '=' + cell.f;
      else if (cell.t === 'n' && !(cell.z && /[dmyhs]/i.test(String(cell.z)) && !/^0/.test(cell.z))) v = String(cell.v);
      else if (cell.t === 'b') v = cell.v ? 'TRUE' : 'FALSE';
      else v = cell.w ?? String(cell.v ?? '');
      (rows[r - R.s.r] ||= [])[c - R.s.c] = v;
    }
  }
  for (let i = 0; i < rows.length; i++) rows[i] ||= [];
  return rows;
}

// ---------- экраны ----------
function showHome() {
  const saving = doc ? savePos() : null;
  stopAuto(); stopTts(); document.body.classList.remove('immersive'); closeToc(); $('tocBtn').classList.add('hidden'); $('openBtn').classList.add('hidden');
  $('readbar').classList.add('hidden'); $('content').className = ''; document.body.classList.remove('rtheme', 'rdark'); syncBars();
  document.documentElement.style.setProperty('--warm', 0); document.documentElement.style.setProperty('--dim', 0);
  Promise.resolve(saving).then(renderRecent);
  $('merge').classList.add('hidden'); $('about').classList.add('hidden'); $('history').classList.add('hidden'); $('aboutBtn').classList.remove('hidden'); $('themeBtn').classList.remove('hidden');
  doc = null; editing = false; dirty = false; stack.length = 0;
  $('viewer').classList.add('hidden'); $('home').classList.remove('hidden');
  $('backBtn').classList.add('hidden'); $('title').textContent = 'Lo Pro Документ';
}
// ---------- О программе ----------
let licLoaded = false;
async function showAbout() {
  $('home').classList.add('hidden'); $('viewer').classList.add('hidden'); $('about').classList.remove('hidden');
  $('backBtn').classList.remove('hidden'); $('aboutBtn').classList.add('hidden'); $('themeBtn').classList.add('hidden'); $('tocBtn').classList.add('hidden'); $('openBtn').classList.add('hidden');
  $('title').textContent = 'О программе'; $('about').scrollTop = 0;
  let ver = APP_VERSION;
  if (isNative) { try { ver = (await (await import('@capacitor/app')).App.getInfo()).version || ver; } catch (e) { /* */ } }
  $('aboutVer').textContent = 'Версия ' + ver; $('aboutVer2').textContent = ver;
  if (licLoaded) return;
  try {
    const { items, texts } = await (await fetch('./licenses.json')).json();
    const box = $('licList'); box.innerHTML = '';
    for (const [grp, title] of [['js', 'Библиотеки приложения'], ['android', 'Компоненты Android']]) {
      const h = document.createElement('div'); h.className = 'lic-group'; h.textContent = title; box.appendChild(h);
      for (const it of items.filter((x) => x.group === grp)) {
        const d = document.createElement('details'); d.className = 'lic';
        d.innerHTML = `<summary><span class="n">${esc(it.name)}${it.version ? ' <i>' + esc(it.version) + '</i>' : ''}</span><span class="l">${esc(it.license)}</span><small>${esc(it.what)}</small></summary>`
          + (it.url ? `<div class="u">${esc(it.url)}</div>` : '') + `<pre>${esc(texts[it.text])}</pre>`;
        box.appendChild(d);
      }
    }
    licLoaded = true;
  } catch (e) { $('licList').textContent = 'Не удалось загрузить список лицензий'; }
}
$('aboutBtn').onclick = showAbout;

$('backBtn').onclick = () => {
  if (!$('about').classList.contains('hidden') || !$('merge').classList.contains('hidden') || !$('history').classList.contains('hidden')) return showHome();
  if (dirty && !confirm('Есть несохранённые изменения. Выйти без сохранения?')) return;
  if (!$('fbScreen').classList.contains('hidden')) { if (fbPath && fbPath !== fbRoot) return fbShow(dirOfPath(fbPath)); return closeBrowser(); }
  if (!$('ttsCfg').classList.contains('hidden')) return closeTtsCfg();
  if (!$('tocScreen').classList.contains('hidden')) return closeToc();
  if (document.body.classList.contains('immersive')) return document.body.classList.remove('immersive');
  if (doc) { savePos(); stopAuto(); stopTts(); }
  if (stack.length) { doc = stack.pop(); showViewer().then(() => { if (doc?.savedPos && isReadable()) restorePos(doc.savedPos); }); } else showHome();
};
function showViewer() {
  $('merge').classList.add('hidden'); $('about').classList.add('hidden'); $('history').classList.add('hidden'); $('aboutBtn').classList.add('hidden'); $('themeBtn').classList.add('hidden');
  editing = false; dirty = false; zoom = 1; baseW = 0;
  $('zoombar').classList.toggle('hidden', doc.type === 'archive');
  $('home').classList.add('hidden'); $('viewer').classList.remove('hidden');
  $('backBtn').classList.remove('hidden');
  $('title').textContent = doc.name;
  const canEdit = doc.type === 'txt' || doc.type === 'rich';
  $('editBtn').classList.toggle('hidden', !canEdit);
  $('saveBtn').classList.toggle('hidden', doc.type === 'archive');
  $('convertBtn').textContent = doc.type === 'archive' ? '📦 Действия' : '🔄 Конвертировать';
  $('tocBtn').classList.toggle('hidden', !isReadable()); $('openBtn').classList.remove('hidden');
  if ((doc.type === 'txt' || (doc.type === 'rich' && doc.reflow)) && RP.zoom) zoom = RP.zoom;
  $('wReflow')?.classList.toggle('on', !!doc.reflow);
  return render();
}
function setEditing(on) {
  editing = on;
  if (doc.type === 'rich') {
    if (doc.pages) { setEditable(doc.pages, on); $('fmtbar').classList.toggle('hidden', !on); if (on) { const a = doc.pages.querySelector('section.docx > article'); a && a.focus(); } }
    if (!on) $('findbar').classList.add('hidden');
    updateEditBtn(); applyReader(); return;
  }
  if (on) { stopAuto(); stopTts(); }
  const pos = doc.type === 'txt' ? getPos() : null;
  render().then(() => pos && restorePos(pos));
}
function updateEditBtn() { $('editBtn').classList.toggle('active', editing); $('editBtn').textContent = editing ? '✅ Готово' : '✏️ Изменить'; }
$('editBtn').onclick = () => setEditing(!editing);

async function render() {
  const c = $('content'); c.innerHTML = ''; c.className = ''; c.scrollTop = 0;
  $('sheetTabs').classList.toggle('hidden', doc.type !== 'xlsx');
  $('xlbar').classList.toggle('hidden', doc.type !== 'xlsx');
  $('fmtbar').classList.toggle('hidden', !(doc.type === 'rich' && editing));
  $('wordStatus').classList.toggle('hidden', doc.type !== 'rich');
  $('findbar').classList.add('hidden');
  updateEditBtn();
  if (doc.type === 'txt') {
    if (!doc.parts || doc.partsLen !== doc.text.length) { doc.parts = txtParts(doc.text); doc.partsLen = doc.text.length; doc.part = Math.min(doc.part || 0, doc.parts.length - 1); }
    if (doc.parts.length > 1) { // большой текст — по частям, чтобы не тормозил
      const nav = document.createElement('div'); nav.className = 'partnav';
      nav.innerHTML = `<button data-d="-1">◀</button><span></span><button data-d="1">▶</button>`;
      nav.querySelectorAll('button').forEach((b) => (b.onclick = () => showPart(doc.part + +b.dataset.d, +b.dataset.d < 0 ? 'end' : 'top')));
      c.appendChild(nav);
    }
    const ta = document.createElement('textarea'); ta.className = 'txt';
    ta.readOnly = !editing; ta.spellcheck = false;
    ta.oninput = () => { // правка внутри части — переносим в весь текст
      const pp = doc.parts[doc.part]; const d = ta.value.length - (pp.e - pp.s);
      doc.text = doc.text.slice(0, pp.s) + ta.value + doc.text.slice(pp.e);
      pp.e += d; for (let k = doc.part + 1; k < doc.parts.length; k++) { doc.parts[k].s += d; doc.parts[k].e += d; }
      doc.partsLen = doc.text.length; dirty = true;
    };
    c.appendChild(ta); showPart(doc.part, 'keep'); if (editing) ta.focus();
  } else if (doc.type === 'rich') {
    if (doc.meta && (doc.meta.title || doc.meta.author)) {
      const n = document.createElement('div'); n.className = 'note book';
      n.innerHTML = `📖 <b>${esc(doc.meta.title || doc.base)}</b>${doc.meta.author ? ' — ' + esc(doc.meta.author) : ''}`;
      c.appendChild(n);
    }
    if (doc.kind === 'doc') { const n = document.createElement('div'); n.className = 'note'; n.textContent = 'Старый формат .doc: показан текст и таблицы без оформления. Сохранение будет в .docx.'; c.appendChild(n); }
    c.classList.add('wordview');
    // большая книга: телефон рисует только то, что на экране (иначе открытие занимает минуты)
    if (doc.big == null) doc.big = ['epub', 'fb2'].includes(doc.kind) && ((doc.html || '').length > 600000 || (doc.html || '').split('<p', 400).length >= 400); // только электронные книги; Word и PDF не трогаем
    c.classList.toggle('bigbook', !!doc.big);
    const host = document.createElement('div'); host.className = 'pagehost'; c.appendChild(host);
    if (doc.pages) { host.appendChild(doc.pages); $('docxStyles').innerHTML = doc.styleHtml || ''; } // уже открыт (возможно, с правками)
    else {
      if (doc.kind === 'docx' && doc.buffer) {
        try { doc.pages = await renderDocx(doc.buffer, host, $('docxStyles')); }
        catch (e) { console.warn('docx-preview', e); $('docxStyles').innerHTML = ''; doc.pages = makePages(doc.html, host); }
      } else { $('docxStyles').innerHTML = ''; doc.pages = makePages(doc.html, host); }
      doc.styleHtml = $('docxStyles').innerHTML;
      doc.pages.addEventListener('input', () => { dirty = true; doc.edited = true; scheduleWordStatus(); });
    }
    doc.pages.classList.toggle('reflow', !!doc.reflow);
    setEditable(doc.pages, editing);
    // масштаб «по ширине страницы» при открытии
    const sec = doc.pages.querySelector('section.docx');
    if (sec && !doc.reflow && zoom === 1) { const fit = (c.clientWidth - 16) / (sec.offsetWidth + 16); if (fit < 1) zoom = Math.max(ZMIN, Math.floor(fit * 100) / 100); }
    updateWordStatus();
  } else if (doc.type === 'xlsx') {
    renderSheetTabs(); renderGrid();
  } else if (doc.type === 'image') {
    const img = document.createElement('img'); img.className = 'imgview'; img.src = doc.url; c.appendChild(img);
  } else if (doc.type === 'archive') {
    renderArchive(c);
  } else if (doc.type === 'pdf') {
    const note = document.createElement('div'); note.className = 'note';
    note.textContent = `Страниц: ${doc.pdf.numPages}. Чтобы изменить текст PDF: «Конвертировать» → «Редактировать как текст» или «В Word».`;
    c.appendChild(note);
    const width = Math.min(c.clientWidth - 24, 900);
    const pdf = doc.pdf;
    const box = document.createElement('div'); box.className = 'pdfpages'; c.appendChild(box);
    const pages = [];
    for (let i = 1; i <= pdf.numPages; i++) { // сначала все страницы-заготовки, чтобы сразу перейти к нужной
      const page = await pdf.getPage(i);
      if (!doc || doc.pdf !== pdf) return;
      const vp1 = page.getViewport({ scale: 1 });
      const wrap = document.createElement('div'); wrap.className = 'page'; wrap.style.width = width + 'px';
      const cv = document.createElement('canvas'); cv.style.aspectRatio = vp1.width + ' / ' + vp1.height; cv.style.width = '100%';
      cv.dataset.page = i; cv.dataset.css = width;
      wrap.appendChild(cv); box.appendChild(wrap); pages.push({ page, cv });
    }
    applyZoom(); applyReader();
    if (doc.savedPos) restorePos(doc.savedPos);
    doc.pdfPages = pages; doc.pdfWidth = width; pdfKick();
  }
  applyZoom(); applyReader(); updateProgress();
}
// Страницы PDF рисуются только рядом с экраном (по мере листания), далёкие — освобождаются.
// Раньше рисовалась вся книга подряд: долго, много памяти, и картинка по касанию ждала в очереди.
let pdfRun = false, pdfPause = 0;
function pdfKick() {
  if (pdfRun || !doc?.pdfPages) return; pdfRun = true;
  (async () => {
    try {
      const pdf = doc.pdf;
      for (;;) {
        if (!doc || doc.pdf !== pdf || !doc.pdfPages) return;
        if (Date.now() < pdfPause) { await new Promise((r) => setTimeout(r, 120)); continue; }
        const sc = $('content'), cb = sc.getBoundingClientRect(), H = cb.height || innerHeight, mid = cb.top + H / 2;
        const need = Math.min(4, Math.max(1, zoom) * (window.devicePixelRatio || 1));
        let best = null, bd = Infinity;
        for (const p of doc.pdfPages) {
          const r = p.cv.getBoundingClientRect(); const d = r.bottom < mid ? mid - r.bottom : r.top > mid ? r.top - mid : 0;
          if (d > H * 6 && p.cv.width > 2) { p.cv.width = 1; p.cv.height = 1; p.cv.dataset.res = 0; continue; } // далеко — освобождаем память
          if (d > H * 2.5) continue; // нарисуем, когда долистают ближе
          if (Math.abs((+p.cv.dataset.res || 0) - need) < 0.05) continue;
          if (d < bd) { bd = d; best = p; }
        }
        if (!best) return;
        await renderPdfPage(best.page, best.cv, doc.pdfWidth, zoom);
        pdfImageRects(+best.cv.dataset.page).catch(() => {}); // заранее знаем, где картинки — касание открывает сразу
      }
    } finally { pdfRun = false; }
  })();
}
let pdfScrollT = 0;
$('content').addEventListener('scroll', () => { if (doc?.type !== 'pdf') return; clearTimeout(pdfScrollT); pdfScrollT = setTimeout(pdfKick, 80); }, { passive: true });
async function renderPdfPage(page, cv, cssWidth, z) {
  const vp1 = page.getViewport({ scale: 1 });
  const res = Math.min(4, Math.max(1, z) * (window.devicePixelRatio || 1));
  const vp = page.getViewport({ scale: (cssWidth / vp1.width) * res });
  if (cv._task) { try { cv._task.cancel(); } catch (e) { /* */ } }
  const tmp = document.createElement('canvas'); tmp.width = vp.width; tmp.height = vp.height;
  cv._task = page.render({ canvasContext: tmp.getContext('2d'), viewport: vp });
  try { await cv._task.promise; } catch (e) { return; }
  cv.width = tmp.width; cv.height = tmp.height; cv.getContext('2d').drawImage(tmp, 0, 0);
  cv.dataset.res = res;
}

// ---------- масштаб ----------
let zoom = 1;
const ZMIN = 0.3, ZMAX = 4;
const STEPS = [0.3, 0.4, 0.5, 0.67, 0.8, 0.9, 1, 1.1, 1.25, 1.5, 1.75, 2, 2.5, 3, 4];
function zoomTarget() {
  const c = $('content');
  return { txt: c.querySelector('textarea.txt'), rich: c.querySelector('.docx-wrapper'), xlsx: c.querySelector('table.grid'), pdf: c.querySelector('.pdfpages'), image: c.querySelector('.imgview') }[doc?.type] || null;
}
let baseW = 0, pdfTimer;
function applyZoom() {
  if (!doc) return;
  $('zoomLabel').textContent = Math.round(zoom * 100) + '%';
  const t = zoomTarget(); if (!t) return;
  t.style.transform = '';
  if (doc.type === 'txt') { t.style.fontSize = (15 * zoom) + 'px'; return; }
  if (doc.type === 'image') { t.style.maxWidth = zoom === 1 ? '' : 'none'; t.style.width = zoom === 1 ? '' : Math.round(($('content').clientWidth - 24) * zoom) + 'px'; return; }
  if (doc.type === 'rich') { t.style.zoom = zoom === 1 ? '' : zoom; return; }
  t.style.zoom = zoom === 1 ? '' : zoom;
  if (doc.type === 'pdf') {
    clearTimeout(pdfTimer);
    pdfTimer = setTimeout(async () => { // перерисовка в высоком качестве после масштабирования
      pdfKick();
    }, 250);
  }
}
// во время чтения вслух (и без панелей) кнопок масштаба не видно — коротко показываем новый масштаб
let zoomFlashT = 0;
function zoomFlash() {
  const zb = $('zoombar'); if (zb && zb.offsetParent && !document.body.classList.contains('ttsmode')) return;
  let f = $('zoomFlash'); if (!f) { f = document.createElement('div'); f.id = 'zoomFlash'; $('viewer').appendChild(f); }
  f.textContent = Math.round(zoom * 100) + '%'; f.classList.add('on');
  clearTimeout(zoomFlashT); zoomFlashT = setTimeout(() => f.classList.remove('on'), 800);
}
function setZoom(z, anchor) {
  const c = $('content');
  const old = zoom; z = Math.min(ZMAX, Math.max(ZMIN, Math.round(z * 100) / 100));
  if (z === old) return;
  // сохраняем точку под пальцами/центром экрана
  const rect = c.getBoundingClientRect();
  const ax = anchor ? anchor.x - rect.left : 0, ay = anchor ? anchor.y - rect.top : 0;
  const fx = (c.scrollLeft + ax) / old, fy = (c.scrollTop + ay) / old;
  zoom = z; applyZoom();
  zoomFlash();
  if (ttsPanel && ttsZoom != null && Math.abs(old - ttsZoom) < 0.005 && Math.abs(z - ttsZoom) >= 0.005) toast('Масштаб изменён — можно смотреть другие места, чтение не будет перекидывать. 🎯 — вернуться');
  if (doc && (doc.type === 'txt' || doc.reflow)) { RP.zoom = z; saveRP(); }
  c.scrollLeft = fx * z - ax; c.scrollTop = fy * z - ay;
}
$('zoomIn').onclick = () => setZoom(STEPS.find((s) => s > zoom + 0.001) ?? ZMAX);
$('zoomOut').onclick = () => setZoom([...STEPS].reverse().find((s) => s < zoom - 0.001) ?? ZMIN);
$('zoomLabel').onclick = () => setZoom(1);
// масштаб двумя пальцами
(() => {
  const c = $('content'); let g = null;
  const dist = (t) => Math.hypot(t[0].clientX - t[1].clientX, t[0].clientY - t[1].clientY);
  const mid = (t) => ({ x: (t[0].clientX + t[1].clientX) / 2, y: (t[0].clientY + t[1].clientY) / 2 });
  c.addEventListener('touchstart', (e) => {
    if (e.touches.length !== 2 || !zoomTarget()) return;
    const t = zoomTarget(), r = t.getBoundingClientRect(), m = mid(e.touches);
    g = { d: dist(e.touches), z: zoom, m, t, ox: m.x - r.left, oy: m.y - r.top, k: 1 };
    t.style.transformOrigin = `${g.ox / (doc.type === 'txt' ? 1 : (parseFloat(t.style.zoom) || 1))}px ${g.oy / (doc.type === 'txt' ? 1 : (parseFloat(t.style.zoom) || 1))}px`;
  }, { passive: true });
  c.addEventListener('touchmove', (e) => {
    if (!g || e.touches.length !== 2) return;
    e.preventDefault();
    const z = Math.min(ZMAX, Math.max(ZMIN, g.z * dist(e.touches) / g.d));
    g.k = z / g.z; g.t.style.transform = `scale(${g.k})`;
  }, { passive: false });
  const end = () => { if (!g) return; const s = g; g = null; s.t.style.transform = ''; setZoom(s.z * s.k, s.m); };
  c.addEventListener('touchend', (e) => { if (e.touches.length < 2) end(); });
  c.addEventListener('touchcancel', end);
})();


// ---------- Несколько файлов → PDF / EPUB / FB2 / Word / текст ----------
let mergeFiles = [];
function showMerge() {
  doc = null; stack.length = 0;
  $('home').classList.add('hidden'); $('viewer').classList.add('hidden'); $('about').classList.add('hidden'); $('merge').classList.remove('hidden');
  $('backBtn').classList.remove('hidden'); $('aboutBtn').classList.add('hidden'); $('themeBtn').classList.add('hidden'); $('tocBtn').classList.add('hidden'); $('openBtn').classList.add('hidden');
  $('title').textContent = 'Несколько файлов';
  renderMerge();
}
function renderMerge() {
  const box = $('mergeList'); box.innerHTML = '';
  if (!mergeFiles.length) box.innerHTML = '<div class="muted" style="padding:14px">Файлы не выбраны</div>';
  mergeFiles.forEach((f, i) => {
    const ext = extOf(f.name);
    const row = document.createElement('div'); row.className = 'mrow';
    row.innerHTML = `<span class="ic">${ICON[(EXT[ext] || [])[0]] || '📎'}</span><span class="fn">${i + 1}. ${esc(f.name)}<small>${fmtSize(f.size)}</small></span>`
      + `<button data-a="first" ${i ? '' : 'disabled'} title="Сделать первым">⤒</button><button data-a="up" ${i ? '' : 'disabled'}>↑</button><button data-a="down" ${i < mergeFiles.length - 1 ? '' : 'disabled'}>↓</button><button data-a="del">✕</button>`;
    row.onclick = (e) => {
      const a = e.target.dataset?.a; if (!a) return;
      if (a === 'first') mergeFiles.unshift(...mergeFiles.splice(i, 1));
      if (a === 'up') [mergeFiles[i - 1], mergeFiles[i]] = [mergeFiles[i], mergeFiles[i - 1]];
      if (a === 'down') [mergeFiles[i + 1], mergeFiles[i]] = [mergeFiles[i], mergeFiles[i + 1]];
      if (a === 'del') mergeFiles.splice(i, 1);
      renderMerge();
    };
    box.appendChild(row);
  });
  $('mergeGo').disabled = !mergeFiles.length;
  updateMergeUi();
}
// выбор формата и режима
let mergeFmt = 'pdf', mergeMode = 'one';
const FMT_NAME = { pdf: 'PDF', epub: 'EPUB', fb2: 'FB2', docx: 'Word', txt: 'текст' };
function updateMergeUi() {
  document.querySelectorAll('#mergeFmt button').forEach((b) => b.classList.toggle('on', b.dataset.f === mergeFmt));
  document.querySelectorAll('#mergeMode button').forEach((b) => b.classList.toggle('on', b.dataset.m === mergeMode));
  $('mergeTitleRow').classList.toggle('hidden', mergeMode !== 'one');
  $('mergeGo').textContent = mergeMode === 'one'
    ? `Объединить в один ${FMT_NAME[mergeFmt]}${mergeFiles.length ? ` (${mergeFiles.length} ${mergeFiles.length === 1 ? 'файл' : mergeFiles.length < 5 ? 'файла' : 'файлов'})` : ''}`
    : `Конвертировать каждый в ${FMT_NAME[mergeFmt]}`;
  $('mergeHint').textContent = mergeMode === 'one'
    ? ({ pdf: 'Страницы всех файлов идут подряд в указанном порядке.', epub: 'Каждый файл станет отдельной главой книги, с оглавлением.', fb2: 'Каждый файл станет отдельной главой книги.', docx: 'Каждый файл начнётся с новой страницы.', txt: 'Тексты всех файлов идут подряд, с заголовком-разделителем.' })[mergeFmt]
    : `Получится столько же файлов ${FMT_NAME[mergeFmt]}, сколько выбрано.`;
}
document.querySelectorAll('#mergeFmt button').forEach((b) => (b.onclick = () => { mergeFmt = b.dataset.f; updateMergeUi(); }));
document.querySelectorAll('#mergeMode button').forEach((b) => (b.onclick = () => { mergeMode = b.dataset.m; updateMergeUi(); }));

$('mergeInput').addEventListener('change', (e) => { const f = [...e.target.files]; e.target.value = ''; if (f.length) { mergeFiles = f; showMerge(); } });
$('mergeAdd').addEventListener('change', (e) => { mergeFiles.push(...e.target.files); e.target.value = ''; renderMerge(); });

async function imageToJpeg(src) {
  const url = typeof src === 'string' ? src : URL.createObjectURL(src);
  try {
    const img = await new Promise((res, rej) => { const i = new Image(); i.onload = () => res(i); i.onerror = () => rej(new Error('не удалось прочитать картинку')); i.src = url; });
    const k = Math.min(1, 2480 / Math.max(img.naturalWidth, img.naturalHeight));
    const cv = document.createElement('canvas'); cv.width = Math.round(img.naturalWidth * k); cv.height = Math.round(img.naturalHeight * k);
    const c = cv.getContext('2d'); c.fillStyle = '#fff'; c.fillRect(0, 0, cv.width, cv.height); c.drawImage(img, 0, 0, cv.width, cv.height);
    const blob = await new Promise((r) => cv.toBlob(r, 'image/jpeg', 0.9));
    return { bytes: new Uint8Array(await blob.arrayBuffer()), w: cv.width, h: cv.height };
  } finally { if (typeof src !== 'string') URL.revokeObjectURL(url); }
}
async function addImagePage(out, { bytes, w, h }) {
  const img = await out.embedJpg(bytes);
  const [pw, ph] = w > h ? [842, 595] : [595, 842], m = 20;
  const k = Math.min((pw - 2 * m) / w, (ph - 2 * m) / h);
  const page = out.addPage([pw, ph]);
  page.drawImage(img, { x: (pw - w * k) / 2, y: (ph - h * k) / 2, width: w * k, height: h * k });
}
// Добавляет один файл (любого формата) страницами в PDF-документ out
async function addFileToPdf(out, file, PDFDocument) {
  const ext = extOf(file.name);
  const type = (EXT[ext] || [file.type.startsWith('image/') ? 'image' : null])[0];
  if (type === 'image') return addImagePage(out, await imageToJpeg(file));
  if (type === 'archive') throw new Error('архив нельзя добавить в PDF');
  const d = await loadDoc(file);
  let pdfBytes;
  if (d.type === 'pdf') pdfBytes = new Uint8Array(d.buffer);
  else {
    const saved = doc; let html;
    doc = d; try { html = await getHtml(); } finally { doc = saved; }
    pdfBytes = new Uint8Array(await (await htmlToPdf(html)).arrayBuffer());
  }
  try {
    const src = await PDFDocument.load(pdfBytes, { ignoreEncryption: true });
    (await out.copyPages(src, src.getPageIndices())).forEach((p) => out.addPage(p));
  } catch (e) { // защищённый или нестандартный PDF — добавляем страницы как картинки
    const pdf = d.pdf || await pdfjsLib.getDocument({ data: pdfBytes }).promise;
    for (let i = 1; i <= pdf.numPages; i++) {
      const page = await pdf.getPage(i); const vp = page.getViewport({ scale: 2 });
      const cv = document.createElement('canvas'); cv.width = vp.width; cv.height = vp.height;
      const c = cv.getContext('2d'); c.fillStyle = '#fff'; c.fillRect(0, 0, cv.width, cv.height);
      await page.render({ canvasContext: c, viewport: vp }).promise;
      const blob = await new Promise((r) => cv.toBlob(r, 'image/jpeg', 0.9));
      await addImagePage(out, { bytes: new Uint8Array(await blob.arrayBuffer()), w: cv.width, h: cv.height });
    }
  }
}
const baseOf = (n) => n.replace(/(\.fb2)?\.[^.]+$/i, '');
// содержимое файла в HTML (для книг, Word, текста)
async function fileToHtml(file) {
  const ext = extOf(file.name);
  const type = (EXT[ext] || [file.type.startsWith('image/') ? 'image' : null])[0];
  if (type === 'archive') throw new Error('архив нельзя конвертировать');
  if (type === 'image') {
    const j = await imageToJpeg(file);
    let bin = ''; for (let i = 0; i < j.bytes.length; i += 0x8000) bin += String.fromCharCode.apply(null, j.bytes.subarray(i, i + 0x8000));
    return { html: `<p><img src="data:image/jpeg;base64,${btoa(bin)}"></p>`, meta: {} };
  }
  const d = await loadDoc(file);
  const saved = doc; let html;
  doc = d; try { html = await getHtml(true); } finally { doc = saved; }
  return { html, meta: d.meta || {}, text: d.type === 'txt' ? d.text : null };
}
async function htmlToFile(fmt, html, title, author, plainText) {
  if (fmt === 'epub') return new Blob([writeEpub({ title, author, html })], { type: MIME.epub });
  if (fmt === 'fb2') return new Blob([writeFb2({ title, author, html })], { type: MIME.fb2 });
  if (fmt === 'docx') return buildDocx({ html });
  if (fmt === 'txt') return textBlob(plainText ?? htmlToText(html));
  throw new Error('неизвестный формат');
}
async function runMerge() {
  const fmt = mergeFmt, single = mergeMode === 'one';
  const files = [...mergeFiles], errors = [], results = [];
  const title = ($('mergeTitle').value || '').trim() || (files.length === 1 ? baseOf(files[0].name) : 'Объединённый документ');
  try {
    if (fmt === 'pdf') {
      const { PDFDocument } = await import('pdf-lib');
      let out = single ? await PDFDocument.create() : null;
      for (let i = 0; i < files.length; i++) {
        busy(true, `Обрабатываю ${i + 1} из ${files.length}: ${files[i].name}`);
        if (!single) out = await PDFDocument.create();
        try { await addFileToPdf(out, files[i], PDFDocument); } catch (e) { console.error(e); errors.push(files[i].name); continue; }
        if (!single) results.push({ blob: new Blob([await out.save()], { type: MIME.pdf }), name: baseOf(files[i].name) + '.pdf' });
      }
      if (single) {
        if (!out.getPageCount()) throw new Error('не удалось обработать ни один файл');
        busy(true, 'Сохраняю PDF…');
        if (title) out.setTitle(title);
        results.push({ blob: new Blob([await out.save()], { type: MIME.pdf }), name: title + '.pdf' });
      }
    } else {
      const parts = [];
      for (let i = 0; i < files.length; i++) {
        busy(true, `Обрабатываю ${i + 1} из ${files.length}: ${files[i].name}`);
        let r;
        try { r = await fileToHtml(files[i]); } catch (e) { console.error(e); errors.push(files[i].name); continue; }
        const name = baseOf(files[i].name);
        if (!single) {
          busy(true, `Создаю ${i + 1} из ${files.length}…`);
          results.push({ blob: await htmlToFile(fmt, r.html, r.meta.title || name, r.meta.author || '', r.text), name: name + '.' + fmt });
        } else parts.push({ name, ...r });
      }
      if (single) {
        if (!parts.length) throw new Error('не удалось обработать ни один файл');
        busy(true, `Создаю ${FMT_NAME[fmt]}…`);
        const head = (p) => `<h1>${esc(p.meta.title || p.name)}</h1>`;
        let blob;
        if (fmt === 'txt') blob = textBlob(parts.map((p) => `===== ${p.meta.title || p.name} =====\n\n` + (p.text ?? htmlToText(p.html))).join('\n\n\n'));
        else if (fmt === 'docx') blob = await buildDocx({ html: parts.map((p, i) => (i ? '<hr>' : '') + head(p) + p.html).join('') });
        else {
          // главы книги: заголовки внутри файлов опускаем на уровень ниже, чтобы главой был сам файл
          const demote = (h) => h.replace(/<(\/?)h([1-5])(\s|>)/gi, (m, sl, n, t) => `<${sl}h${Math.min(6, +n + 2)}${t}`);
          const authors = [...new Set(parts.map((p) => p.meta.author).filter(Boolean))];
          blob = await htmlToFile(fmt, parts.map((p) => head(p) + (parts.length > 1 ? demote(p.html) : p.html)).join(''), title, authors.join(', '));
        }
        results.push({ blob, name: title + '.' + fmt });
      }
    }
  } finally { busy(false); }
  if (!results.length) throw new Error('не удалось обработать файлы');
  await deliver(results);
  if (errors.length) toast('Пропущены файлы: ' + errors.join(', '));
}
$('mergeGo').onclick = () => runMerge().catch(fail);

// ---------- архивы ----------
const ICON = { pdf: '📕', rich: '📘', xlsx: '📗', txt: '📄', image: '🖼️', archive: '📦' };
function renderArchive(c) {
  const n = document.createElement('div'); n.className = 'note';
  n.textContent = `${doc.kind.toUpperCase()}-архив: файлов ${doc.entries.length}. Нажмите на файл, чтобы открыть его.`;
  c.appendChild(n);
  const list = document.createElement('div'); list.className = 'filelist';
  doc.entries.forEach((e) => {
    const ext = e.name.split('.').pop().toLowerCase();
    const b = document.createElement('button'); b.className = 'fileitem';
    b.innerHTML = `<span class="ic">${ICON[(EXT[ext] || [])[0]] || '📎'}</span><span class="fn">${esc(e.name)}<small>${fmtSize(e.size)}</small></span><span class="dl" title="Сохранить">💾</span>`;
    b.onclick = (ev) => {
      if (ev.target.classList.contains('dl')) { saveBlob(new Blob([e.data]), e.name.split('/').pop()).catch(fail); return; }
      if (!EXT[ext]) { saveBlob(new Blob([e.data]), e.name.split('/').pop()).catch(fail); return; }
      stack.push(doc);
      openFile(new File([e.data], e.name.split('/').pop())).catch((err) => { doc = stack.pop(); fail(err); });
    };
    list.appendChild(b);
  });
  c.appendChild(list);
}

// ---------- Excel: таблица, формулы ----------
let evaluator = null;
const curRows = () => doc.sheets[activeSheet].rows;
const rawAt = (r, c) => curRows()[r]?.[c] ?? '';
const fmtVal = (v) => (typeof v === 'number' ? (Number.isInteger(v) ? String(v) : String(+v.toFixed(10)).replace('.', ',')) : String(v ?? ''));
function setRaw(r, c, v) {
  const rows = curRows();
  while (rows.length <= r) rows.push([]);
  while (rows[r].length <= c) rows[r].push('');
  rows[r][c] = v; dirty = true;
}
const history = []; const future = [];
function snapshot() { history.push(JSON.stringify(doc.sheets)); if (history.length > 50) history.shift(); future.length = 0; }
function undo() { if (!history.length) return; future.push(JSON.stringify(doc.sheets)); doc.sheets = JSON.parse(history.pop()); activeSheet = Math.min(activeSheet, doc.sheets.length - 1); renderSheetTabs(); renderGrid(); }
function redo() { if (!future.length) return; history.push(JSON.stringify(doc.sheets)); doc.sheets = JSON.parse(future.pop()); renderSheetTabs(); renderGrid(); }

function renderSheetTabs() {
  const t = $('sheetTabs'); t.innerHTML = '';
  doc.sheets.forEach((s, i) => {
    const b = document.createElement('button'); b.textContent = s.name; if (i === activeSheet) b.className = 'on';
    b.onclick = () => { if (i === activeSheet) return sheetActions(); activeSheet = i; sel = { r: 0, c: 0 }; renderSheetTabs(); renderGrid(); };
    t.appendChild(b);
  });
  const add = document.createElement('button'); add.textContent = '＋'; add.className = 'add'; add.title = 'Новый лист';
  add.onclick = () => { snapshot(); let k = doc.sheets.length + 1; while (doc.sheets.some((s) => s.name === 'Лист' + k)) k++; doc.sheets.push({ name: 'Лист' + k, rows: [] }); activeSheet = doc.sheets.length - 1; dirty = true; renderSheetTabs(); renderGrid(); };
  t.appendChild(add);
}
function sheetActions() {
  sheetMenu('Лист «' + doc.sheets[activeSheet].name + '»', [
    { icon: '✏️', label: 'Переименовать', fn: () => { const n = prompt('Новое имя листа', doc.sheets[activeSheet].name); if (n && n.trim()) { snapshot(); doc.sheets[activeSheet].name = n.trim().slice(0, 31); dirty = true; renderSheetTabs(); } } },
    { icon: '📑', label: 'Дублировать', fn: () => { snapshot(); const s = doc.sheets[activeSheet]; doc.sheets.splice(activeSheet + 1, 0, { name: (s.name + ' (2)').slice(0, 31), rows: JSON.parse(JSON.stringify(s.rows)) }); activeSheet++; dirty = true; renderSheetTabs(); renderGrid(); } },
    { icon: '🗑️', label: 'Удалить лист', fn: () => { if (doc.sheets.length < 2) return toast('Нельзя удалить единственный лист'); if (!confirm('Удалить лист?')) return; snapshot(); doc.sheets.splice(activeSheet, 1); activeSheet = Math.max(0, activeSheet - 1); dirty = true; renderSheetTabs(); renderGrid(); } },
  ]);
}
let range = null; // выделенный диапазон {r1,c1,r2,c2}
let extendMode = false;
const curSheet = () => doc.sheets[activeSheet];
function renderGrid() {
  const c = $('content'); c.innerHTML = ''; c.className = 'gridwrap';
  evaluator = createEvaluator(doc.sheets);
  const S = curSheet(); S.st ||= []; S.colW ||= []; S.rowH ||= []; S.merges ||= [];
  const rows = S.rows;
  const nCols = Math.max(10, ...rows.map((r) => (r ? r.length + 2 : 0)), ...S.st.map((r) => (r ? r.length + 1 : 0)), S.colW.length, sel.c + 3);
  const nRows = Math.max(40, rows.length + 15, S.st.length + 5, sel.r + 10);
  const MAX = 3000;
  const { covered, span } = mergeMap(S.merges);
  let h = '<colgroup><col class="rhc">';
  for (let j = 0; j < nCols; j++) h += `<col style="width:${S.colW[j] ? ptToPx(S.colW[j]) : 84}px">`;
  h += '</colgroup><thead><tr><th class="corner"></th>';
  for (let j = 0; j < nCols; j++) h += `<th data-col="${j}">${numToCol(j)}</th>`;
  h += '</tr></thead><tbody>';
  for (let i = 0; i < Math.min(nRows, MAX); i++) {
    h += `<tr${S.rowH[i] ? ` style="height:${ptToPx(S.rowH[i])}px"` : ''}><th class="rh" data-row="${i}">${i + 1}</th>`;
    for (let j = 0; j < nCols; j++) {
      const k = i + ',' + j; if (covered.has(k)) continue;
      const sp = span.get(k), st = S.st[i]?.[j];
      const attrs = `data-r="${i}" data-c="${j}"${sp ? ` rowspan="${sp[0]}" colspan="${sp[1]}"` : ''}${st ? ` style="${cellCss(st)}"` : ''}`;
      const raw = rows[i]?.[j];
      if (raw === undefined || raw === '') { h += `<td ${attrs}></td>`; continue; }
      const v = evaluator.get(activeSheet, i, j);
      const nextEmpty = !sp && (rows[i]?.[j + 1] === undefined || rows[i]?.[j + 1] === '') && !covered.has(i + ',' + (j + 1));
      const cls = (typeof v === 'number' ? 'num' : '') + (String(v).startsWith('#') ? ' err' : '') + (st?.wrap ? ' wrap' : nextEmpty && typeof v !== 'number' ? ' spill' : '');
      h += `<td ${attrs} class="${cls}">${esc(fmtVal(v))}</td>`;
    }
    h += '</tr>';
  }
  const tbl = document.createElement('table'); tbl.className = 'grid'; tbl.innerHTML = h + '</tbody>';
  let totalW = 40; for (let j = 0; j < nCols; j++) totalW += S.colW[j] ? ptToPx(S.colW[j]) : 84;
  tbl.style.width = totalW + 'px';
  tbl.onclick = (e) => {
    const td = e.target.closest('td');
    if (td) {
      const r = +td.dataset.r, col = +td.dataset.c;
      if (extendMode) { range = { r1: Math.min(sel.r, r), c1: Math.min(sel.c, col), r2: Math.max(sel.r, r), c2: Math.max(sel.c, col) }; paintRange(); return; }
      if (sel.r === r && sel.c === col && !range) $('fx').focus(); else select(r, col);
      return;
    }
    const th = e.target.closest('th[data-row],th[data-col]');
    if (th) { // строка или столбец целиком
      const used = Math.max(1, ...rows.map((r) => { if (!r) return 0; let n = r.length; while (n && (r[n - 1] === '' || r[n - 1] == null)) n--; return n; }), ...S.st.map((r) => (r ? r.length : 0)), S.colW.length);
      const last = used - 1, lastR = Math.max(rows.length, S.st.length, 1) - 1;
      if (th.dataset.row != null) { select(+th.dataset.row, 0); range = { r1: +th.dataset.row, c1: 0, r2: +th.dataset.row, c2: last }; }
      else { select(0, +th.dataset.col); range = { r1: 0, c1: +th.dataset.col, r2: lastR, c2: +th.dataset.col }; }
      paintRange();
    }
  };
  c.appendChild(tbl);
  if (nRows > MAX) { const n = document.createElement('div'); n.className = 'note'; n.textContent = `Показаны первые ${MAX} строк.`; c.appendChild(n); }
  select(sel.r, sel.c, true, true);
  paintRange();
  applyZoom();
}
function paintRange() {
  document.querySelectorAll('.grid td.insel').forEach((x) => x.classList.remove('insel'));
  if (!range) return;
  for (const td of document.querySelectorAll('.grid td')) { const r = +td.dataset.r, c = +td.dataset.c; if (r >= range.r1 && r <= range.r2 && c >= range.c1 && c <= range.c2) td.classList.add('insel'); }
  $('celladdr').textContent = addr(range.r1, range.c1) + ':' + addr(range.r2, range.c2);
}
function cellEl(r, c) { return document.querySelector(`.grid td[data-r="${r}"][data-c="${c}"]`); }
function select(r, c, noScroll, keepRange) {
  document.querySelectorAll('.grid .sel, .grid th.hl').forEach((x) => x.classList.remove('sel', 'hl'));
  if (!keepRange) { range = null; paintRange(); }
  sel = { r: Math.max(0, r), c: Math.max(0, c) };
  const td = cellEl(sel.r, sel.c);
  if (!td) { renderGrid(); return; }
  td.classList.add('sel');
  document.querySelector(`.grid th[data-col="${sel.c}"]`)?.classList.add('hl');
  document.querySelector(`.grid th[data-row="${sel.r}"]`)?.classList.add('hl');
  $('celladdr').textContent = addr(sel.r, sel.c);
  $('fx').value = rawAt(sel.r, sel.c);
  if (!noScroll) td.scrollIntoView({ block: 'nearest', inline: 'nearest' });
}
// оформление выделенных ячеек
const selRect = () => range || { r1: sel.r, c1: sel.c, r2: sel.r, c2: sel.c };
function styleSel(fn) {
  snapshot();
  const S = curSheet(), R = selRect();
  for (let r = R.r1; r <= R.r2; r++) {
    S.st[r] ||= [];
    for (let c = R.c1; c <= R.c2; c++) { const cur = { ...(S.st[r][c] || {}) }; fn(cur, r, c, R); for (const k of Object.keys(cur)) if (cur[k] === undefined || cur[k] === false) delete cur[k]; S.st[r][c] = Object.keys(cur).length ? cur : undefined; }
  }
  dirty = true;
  const keep = { sel: { ...sel }, range: range && { ...range } };
  renderGrid(); sel = keep.sel; range = keep.range; select(sel.r, sel.c, true, true); paintRange();
}
const firstStyle = () => { const R = selRect(); return curSheet().st?.[R.r1]?.[R.c1] || {}; };
function commitFx(move) {
  const v = $('fx').value;
  if (v !== rawAt(sel.r, sel.c)) { snapshot(); setRaw(sel.r, sel.c, v); }
  const keep = { ...sel };
  renderGrid();
  if (move === 'down') select(keep.r + 1, keep.c); else if (move === 'right') select(keep.r, keep.c + 1); else select(keep.r, keep.c);
}
$('fx').addEventListener('keydown', (e) => {
  if (e.key === 'Enter') { e.preventDefault(); commitFx('down'); }
  else if (e.key === 'Tab') { e.preventDefault(); commitFx('right'); }
  else if (e.key === 'Escape') { $('fx').value = rawAt(sel.r, sel.c); $('fx').blur(); }
});
$('fxOk').onclick = () => commitFx('down');

// сдвиг ссылок в формулах при вставке/удалении строк и столбцов
function shiftRefs(f, axis, at, delta) {
  return f.replace(/("(?:[^"]|"")*")|(\$?)([A-Z]{1,3})(\$?)(\d+)(?![\w(])/g, (m, str, d1, col, d2, row) => {
    if (str) return str;
    let r = +row - 1, c = colToNum(col);
    if (axis === 'row' && r >= at) { r += delta; if (r < at && delta < 0) return '#REF!'; }
    if (axis === 'col' && c >= at) { c += delta; if (c < at && delta < 0) return '#REF!'; }
    return `${d1}${numToCol(c)}${d2}${r + 1}`;
  });
}
function forEachFormula(fn) { doc.sheets.forEach((s) => s.rows.forEach((row) => row.forEach((v, j) => { if (typeof v === 'string' && v.startsWith('=')) row[j] = fn(v); }))); }
const XL = {
  undo, redo,
  insRow() { snapshot(); forEachFormula((f) => shiftRefs(f, 'row', sel.r, 1)); insertRow(curSheet(), sel.r); dirty = true; renderGrid(); },
  delRow() { snapshot(); deleteRow(curSheet(), sel.r); forEachFormula((f) => shiftRefs(f, 'row', sel.r + 1, -1)); dirty = true; renderGrid(); },
  insCol() { snapshot(); forEachFormula((f) => shiftRefs(f, 'col', sel.c, 1)); insertCol(curSheet(), sel.c); dirty = true; renderGrid(); },
  delCol() { snapshot(); deleteCol(curSheet(), sel.c); forEachFormula((f) => shiftRefs(f, 'col', sel.c + 1, -1)); dirty = true; renderGrid(); },
  clear() { snapshot(); const R = selRect(); for (let r = R.r1; r <= R.r2; r++) for (let c = R.c1; c <= R.c2; c++) if (rawAt(r, c) !== '') setRaw(r, c, ''); renderGrid(); },
  bold() { const on = !firstStyle().b; styleSel((s) => { s.b = on || undefined; }); },
  italic() { const on = !firstStyle().i; styleSel((s) => { s.i = on || undefined; }); },
  align(a) { const h = ['left', 'center', 'right'][a]; styleSel((s) => { s.h = s.h === h ? undefined : h; }); },
  wrap() { const on = !firstStyle().wrap; styleSel((s) => { s.wrap = on || undefined; }); },
  borders() { const on = !firstStyle().bd; styleSel((s) => { s.bd = on ? { t: 1, b: 1, l: 1, r: 1 } : undefined; }); },
  unformat() { styleSel((s) => { for (const k of Object.keys(s)) delete s[k]; }); },
  extend() { extendMode = !extendMode; $('xlExtend').classList.toggle('on', extendMode); toast(extendMode ? 'Нажмите на последнюю ячейку диапазона' : 'Выделение диапазона выключено'); },
  widthPlus() { snapshot(); const S = curSheet(), R = selRect(); for (let c = R.c1; c <= R.c2; c++) S.colW[c] = Math.min(600, (S.colW[c] || 63) * 1.25); dirty = true; renderGrid(); },
  widthMinus() { snapshot(); const S = curSheet(), R = selRect(); for (let c = R.c1; c <= R.c2; c++) S.colW[c] = Math.max(15, (S.colW[c] || 63) / 1.25); dirty = true; renderGrid(); },
  autosum() {
    let r = sel.r - 1; while (r >= 0 && typeof evaluator.get(activeSheet, r, sel.c) === 'number') r--;
    let f;
    if (r < sel.r - 1) f = `=SUM(${addr(r + 1, sel.c)}:${addr(sel.r - 1, sel.c)})`;
    else { let c = sel.c - 1; while (c >= 0 && typeof evaluator.get(activeSheet, sel.r, c) === 'number') c--; f = c < sel.c - 1 ? `=SUM(${addr(sel.r, c + 1)}:${addr(sel.r, sel.c - 1)})` : '=SUM()'; }
    $('fx').value = f; commitFx();
  },
  sort(dir) {
    snapshot();
    const S = curSheet(); const pairs = S.rows.map((r, i) => ({ r: r || [], st: S.st?.[i], h: S.rowH?.[i] }));
    const head = pairs.slice(0, 1); const body = pairs.slice(1).filter((p) => p.r.some((v) => v !== '' && v != null));
    const key = (p) => { const v = p.r[sel.c] ?? ''; const n = Number(String(v).replace(',', '.')); return v !== '' && !isNaN(n) ? n : String(v).toLowerCase(); };
    body.sort((a, b) => { const x = key(a), y = key(b); if (typeof x !== typeof y) return typeof x === 'number' ? -1 : 1; return (x < y ? -1 : x > y ? 1 : 0) * dir; });
    const all = [...head, ...body]; S.rows = all.map((p) => p.r); S.st = all.map((p) => p.st); S.rowH = all.map((p) => p.h); dirty = true; renderGrid();
    toast('Отсортировано по столбцу ' + numToCol(sel.c) + ' (первая строка — заголовок)');
  },
  fx() {
    const L = [['SUM', 'СУММ', 'Сумма'], ['AVERAGE', 'СРЗНАЧ', 'Среднее'], ['MIN', 'МИН', 'Минимум'], ['MAX', 'МАКС', 'Максимум'], ['COUNT', 'СЧЁТ', 'Количество чисел'], ['IF', 'ЕСЛИ', 'Условие: =IF(A1>10;"да";"нет")'], ['ROUND', 'ОКРУГЛ', 'Округление: =ROUND(A1;2)'], ['SUMIF', 'СУММЕСЛИ', 'Сумма по условию'], ['COUNTIF', 'СЧЁТЕСЛИ', 'Количество по условию'], ['CONCATENATE', 'СЦЕПИТЬ', 'Склеить текст'], ['TODAY', 'СЕГОДНЯ', 'Сегодняшняя дата']];
    sheetMenu('Вставить функцию', L.map(([en, ru, hint]) => ({ icon: 'ƒ', label: `${ru} (${en})`, hint, fn: () => { $('fx').value = `=${en}(`; $('fx').focus(); } })));
  },
};
$('xlColor').addEventListener('input', (e) => styleSel((s) => { s.color = e.target.value.slice(1).toUpperCase(); }));
$('xlFill').addEventListener('input', (e) => styleSel((s) => { s.bg = e.target.value.slice(1).toUpperCase(); }));
document.querySelectorAll('#xlbar [data-xl]').forEach((b) => b.addEventListener('click', () => { const [a, arg] = b.dataset.xl.split(':'); XL[a](arg !== undefined ? +arg : undefined); }));

function rowsForExport(si) {
  const ev = createEvaluator(doc.sheets);
  const rows = doc.sheets[si].rows;
  return rows.map((r, i) => r.map((v, j) => (typeof v === 'string' && v.startsWith('=') ? ev.get(si, i, j) : v)));
}
function sheetToWs(si, sheets = doc.sheets) {
  const ev = createEvaluator(sheets);
  return sheetToWsStyled(sheets[si], (r, c) => ev.get(si, r, c));
}

// ---------- Word: панель как в Word ----------
let wRange = null;
const wArticleOf = (n) => { const e = n && (n.nodeType === 1 ? n : n.parentElement); return e && e.closest ? e.closest('section.docx > article') : null; };
document.addEventListener('selectionchange', () => {
  const s = getSelection(); if (!s.rangeCount || !doc?.pages) return;
  if (wArticleOf(s.anchorNode) && doc.pages.contains(s.anchorNode)) { wRange = s.getRangeAt(0).cloneRange(); updateFmtState(); }
});
const wRestore = () => { if (wRange && wRange.startContainer.isConnected) { const s = getSelection(); s.removeAllRanges(); s.addRange(wRange); } };
function wChanged() { dirty = true; if (doc) doc.edited = true; scheduleWordStatus(); }
function wExec(cmd, arg = null, css = true) { wRestore(); document.execCommand('styleWithCSS', false, css); document.execCommand(cmd, false, arg); wChanged(); updateFmtState(); }
const BLK = 'p,h1,h2,h3,h4,h5,h6,li,blockquote,div';
function wBlocks() { // абзацы, попавшие в выделение
  wRestore(); const s = getSelection(); if (!s.rangeCount) return [];
  const r = s.getRangeAt(0); const art = wArticleOf(r.startContainer); if (!art) return [];
  const res = [...art.querySelectorAll(BLK)].filter((b) => !b.querySelector(BLK + ',table') && r.intersectsNode(b));
  if (!res.length) { const n = r.startContainer.nodeType === 1 ? r.startContainer : r.startContainer.parentElement; const b = n.closest(BLK); if (b && art.contains(b) && b !== art) res.push(b); }
  return res;
}
// размер/шрифт для выделенного текста (как в Word)
function wInlineStyle(prop, val) {
  wRestore(); const s = getSelection(); if (!s.rangeCount) return;
  const art = wArticleOf(s.anchorNode); if (!art) return;
  if (s.isCollapsed) { // для последующего ввода
    const sp = document.createElement('span'); sp.style[prop] = val; sp.textContent = '​';
    const r = s.getRangeAt(0); r.insertNode(sp); const nr = document.createRange(); nr.setStart(sp.firstChild, 1); nr.collapse(true); s.removeAllRanges(); s.addRange(nr); wRange = nr.cloneRange(); wChanged(); return;
  }
  // оборачиваем выделение в <span style> по абзацам (без execCommand — он ломает соседние стили)
  const r = s.getRangeAt(0), made = [];
  const blocks = wBlocks();
  const parts = blocks.length > 1 ? blocks.map((b) => { const x = document.createRange(); x.selectNodeContents(b); if (b.contains(r.startContainer)) x.setStart(r.startContainer, r.startOffset); if (b.contains(r.endContainer)) x.setEnd(r.endContainer, r.endOffset); return x; }) : [r];
  for (const x of parts.reverse()) {
    if (x.collapsed) continue;
    const refEl = x.startContainer.nodeType === 1 ? (x.startContainer.childNodes[x.startOffset] || x.startContainer) : x.startContainer.parentElement;
    const rc = getComputedStyle(refEl.nodeType === 1 ? refEl : refEl.parentElement);
    const frag = x.extractContents();
    const sp = document.createElement('span');
    // явно задаём размер и шрифт: стили документа (p span {…}) иначе перебивают наследование
    sp.style.fontSize = rc.fontSize; sp.style.fontFamily = rc.fontFamily; sp.style[prop] = val;
    sp.appendChild(frag);
    sp.querySelectorAll('*').forEach((e) => { if (e.style) e.style[prop] = val; });
    sp.querySelectorAll('font').forEach((f) => { if (prop === 'fontFamily') f.removeAttribute('face'); else f.removeAttribute('size'); });
    x.insertNode(sp); made.unshift(sp);
    // пустые остатки после разрезания
    [sp.previousSibling, sp.nextSibling].forEach((n) => { if (n && n.nodeType === 1 && !n.textContent && !n.querySelector('img,br')) n.remove(); });
  }
  if (made.length) { const nr = document.createRange(); nr.setStart(made[0], 0); nr.setEnd(made[made.length - 1], made[made.length - 1].childNodes.length); s.removeAllRanges(); s.addRange(nr); wRange = nr.cloneRange(); }
  wChanged(); updateFmtState();
}
function updateFmtState() {
  if (!doc?.pages || $('fmtbar').classList.contains('hidden')) return;
  const s = getSelection(); if (!s.rangeCount) return;
  const el = s.anchorNode && (s.anchorNode.nodeType === 1 ? s.anchorNode : s.anchorNode.parentElement); if (!el || !doc.pages.contains(el)) return;
  const cs = getComputedStyle(el);
  const fam = cs.fontFamily.split(',')[0].replace(/["']/g, '').trim();
  const fs = $('wFont'); if (fam && ![...fs.options].some((o) => o.value === fam)) fs.add(new Option(fam, fam), 0); fs.value = fam;
  const pt = Math.round(parseFloat(cs.fontSize) * 0.75 * 2) / 2; const ss = $('wSize'); if (![...ss.options].some((o) => +o.value === pt)) { ss.add(new Option(String(pt), String(pt))); [...ss.options].sort((a, b) => a.value - b.value).forEach((o) => ss.add(o)); } ss.value = String(pt);
  const blk = el.closest('h1,h2,h3,blockquote,p'); const m = blk && (blk.className || '').match(/docx_(title|heading(\d))/);
  $('wStyle').value = !blk ? 'P' : /^H[1-3]$/.test(blk.tagName) ? blk.tagName : blk.tagName === 'BLOCKQUOTE' ? 'BLOCKQUOTE' : m ? (m[1] === 'title' ? 'H1' : 'H' + Math.min(3, +m[2])) : 'P';
  for (const c of ['bold', 'italic', 'underline', 'strikeThrough', 'superscript', 'subscript', 'justifyLeft', 'justifyCenter', 'justifyRight', 'justifyFull', 'insertUnorderedList', 'insertOrderedList']) {
    let on = false; try { on = document.queryCommandState(c); } catch (e) { /* */ }
    document.querySelector(`#fmtbar [data-w="${c}"]`)?.classList.toggle('on', on);
  }
}
const W = {
  find() { $('findbar').classList.toggle('hidden'); if (!$('findbar').classList.contains('hidden')) { const t = getSelection().toString(); if (t && t.length < 80) $('findText').value = t; $('findText').focus(); } },
  reflow() {
    if (!doc?.pages) return; doc.reflow = !doc.reflow; doc.pages.classList.toggle('reflow', doc.reflow);
    zoom = 1; if (!doc.reflow) { const c = $('content'), sec = doc.pages.querySelector('section.docx'); const fit = (c.clientWidth - 16) / (sec.offsetWidth + 16); if (fit < 1) zoom = Math.max(ZMIN, Math.floor(fit * 100) / 100); }
    applyZoom(); applyReader(); $('wReflow').classList.toggle('on', doc.reflow); if (doc.libId) library.update(doc.libId, { reflow: !!doc.reflow }); toast(doc.reflow ? 'Режим чтения: текст по ширине экрана' : 'Разметка страницы');
  },
  table() {
    const r = +prompt('Сколько строк?', '3') || 0, c = +prompt('Сколько столбцов?', '3') || 0; if (!(r > 0 && c > 0)) return;
    const td = '<td style="border:1px solid #000;padding:4px 6px;vertical-align:top"><br></td>';
    wExec('insertHTML', `<table style="border-collapse:collapse;width:100%"><tbody>${Array.from({ length: r }, () => '<tr>' + td.repeat(c) + '</tr>').join('')}</tbody></table><p><br></p>`, false);
  },
  image() { $('wImgInput').click(); },
  pagebreak() { wExec('insertHTML', '<div class="lp-pagebreak" contenteditable="false"></div><p><br></p>', false); },
};
document.querySelectorAll('#fmtbar [data-w]').forEach((b) => {
  b.addEventListener('pointerdown', (e) => e.preventDefault());
  b.addEventListener('click', () => { const c = b.dataset.w; if (W[c]) W[c](); else wExec(c); });
});
$('wStyle').addEventListener('change', (e) => {
  const v = e.target.value;
  if (v === 'P') { wBlocks().forEach((b) => b.classList && [...b.classList].forEach((k) => /^docx_(title|heading\d)$/.test(k) && b.classList.remove(k))); }
  wExec('formatBlock', v, false);
});
$('wFont').addEventListener('change', (e) => wInlineStyle('fontFamily', e.target.value));
$('wSize').addEventListener('change', (e) => wInlineStyle('fontSize', e.target.value + 'pt'));
$('wLine').addEventListener('change', (e) => { const v = e.target.value; e.target.value = ''; if (!v) return; wBlocks().forEach((b) => { b.style.lineHeight = v; }); wChanged(); });
for (const [id, cmd] of [['fgColor', 'foreColor'], ['bgColor', 'hiliteColor']]) $(id).addEventListener('input', (e) => wExec(cmd, e.target.value));
$('wImgInput').addEventListener('change', async (e) => {
  const f = e.target.files[0]; e.target.value = ''; if (!f) return;
  try {
    const j = await imageToJpeg(f);
    let bin = ''; for (let i = 0; i < j.bytes.length; i += 0x8000) bin += String.fromCharCode.apply(null, j.bytes.subarray(i, i + 0x8000));
    const w = Math.min(j.w, 600);
    wExec('insertHTML', `<img src="data:image/jpeg;base64,${btoa(bin)}" style="width:${w}px;max-width:100%;height:auto">`, false);
  } catch (err) { fail(err); }
});
// поиск и замена
function wFind(from) {
  const q = $('findText').value; if (!q || !doc?.pages) return false;
  const texts = []; for (const a of doc.pages.querySelectorAll('section.docx > article')) { const tw = document.createTreeWalker(a, NodeFilter.SHOW_TEXT); let n; while ((n = tw.nextNode())) texts.push(n); }
  const s = getSelection(); let startNode = null, startOff = 0;
  if (from !== 'start' && s.rangeCount && doc.pages.contains(s.focusNode)) { const r = s.getRangeAt(0); startNode = r.endContainer; startOff = r.endOffset; }
  else if (from !== 'start' && wRange && doc.pages.contains(wRange.endContainer)) { startNode = wRange.endContainer; startOff = wRange.endOffset; } // в режиме чтения выделение не показывается — помним сами
  let begin = startNode ? texts.indexOf(startNode) : 0; if (begin < 0) begin = 0;
  const lq = q.toLowerCase();
  for (let pass = 0; pass < 2; pass++) {
    for (let i = pass ? 0 : begin; i < texts.length; i++) {
      const t = texts[i].textContent.toLowerCase(); const k = t.indexOf(lq, i === begin && !pass && startNode ? startOff : 0);
      if (k >= 0) { const r = document.createRange(); r.setStart(texts[i], k); r.setEnd(texts[i], k + q.length); s.removeAllRanges(); s.addRange(r); wRange = r.cloneRange(); if (hlOK) CSS.highlights.set('find', new Highlight(r.cloneRange())); texts[i].parentElement.scrollIntoView({ block: 'center' }); return true; }
    }
  }
  toast('Не найдено: ' + q); return false;
}
$('findNext').onclick = () => wFind();
$('findText').addEventListener('keydown', (e) => { if (e.key === 'Enter') { e.preventDefault(); wFind(); } });
$('replOne').onclick = () => {
  const s = getSelection(), q = $('findText').value;
  if (s.toString().toLowerCase() === q.toLowerCase() && q) { wExec('insertText', $('replText').value, false); }
  wFind();
};
$('replAll').onclick = () => {
  const q = $('findText').value, rep = $('replText').value; if (!q || !doc?.pages) return;
  let n = 0; const re = new RegExp(q.replace(/[.*+?^${}()|[\]\\]/g, '\\$&'), 'gi');
  for (const a of doc.pages.querySelectorAll('section.docx > article')) { const tw = document.createTreeWalker(a, NodeFilter.SHOW_TEXT); let t; while ((t = tw.nextNode())) { const v = t.textContent; const nv = v.replace(re, () => { n++; return rep; }); if (nv !== v) t.textContent = nv; } }
  if (n) wChanged(); toast(n ? `Заменено: ${n}` : 'Не найдено: ' + q);
};
$('findClose').onclick = () => { $('findbar').classList.add('hidden'); if (hlOK) CSS.highlights.delete('find'); };
// строка состояния
let wsTimer;
function updateWordStatus() {
  if (!doc?.pages || doc.type !== 'rich') return;
  if (doc.big) { // без пересчёта раскладки всей книги — по тексту
    const n = (doc.html || '').replace(/<[^>]*>/g, '').length; // быстро, без раскладки
    $('wordStatus').textContent = `≈ ${Math.max(1, Math.round(n / 1800))} стр. · ≈ ${Math.round(n / 6.5).toLocaleString('ru-RU')} слов · Знаков: ${n.toLocaleString('ru-RU')}`; return;
  }
  const st = wordStats(doc.pages); $('wordStatus').textContent = `Страниц: ${st.pages} · Слов: ${st.words} · Знаков: ${st.chars}`; }
function scheduleWordStatus() { clearTimeout(wsTimer); wsTimer = setTimeout(updateWordStatus, 500); }
// PDF из страниц Word — как они выглядят на экране
// ---------- PDF из документа: рисуем по частям (телефон не умеет огромные картинки — иначе страницы пустые) ----------
const darkFrac = (ctx, y, w) => { const d = ctx.getImageData(0, y, w, 1).data; let n = 0, k = 0; for (let i = 0; i < d.length; i += 16) { k++; if (d[i] * 0.3 + d[i + 1] * 0.59 + d[i + 2] * 0.11 < 170) n++; } return n / Math.max(1, k); };
function findCut(ctx, w, maxH) { // граница страницы: пустая строка между строками текста или линия таблицы
  for (let k = 0; k < maxH * 0.3; k++) { const y = maxH - k; if (isBlankRow(ctx, y, w)) return y; if (darkFrac(ctx, y, w) > 0.55) return y + 1; }
  return maxH;
}
function subCanvas(src, y, h) { const c = document.createElement('canvas'); c.width = src.width; c.height = Math.max(1, h); if (h > 0) c.getContext('2d').drawImage(src, 0, y, src.width, h, 0, 0, src.width, h); return c; }
// собирает полосы в страницы высотой CH и отдаёт их в emit
function makePager(CH, emit) {
  let buf = null;
  return {
    async push(cv) {
      if (!buf) buf = cv; else { const nb = document.createElement('canvas'); nb.width = buf.width; nb.height = buf.height + cv.height; const g = nb.getContext('2d'); g.drawImage(buf, 0, 0); g.drawImage(cv, 0, buf.height); buf = nb; }
      while (buf.height > CH) {
        const ctx = buf.getContext('2d', { willReadFrequently: true });
        let cut = findCut(ctx, buf.width, CH); if (cut < CH * 0.5) cut = CH;
        await emit(subCanvas(buf, 0, cut));
        let st = cut; while (st < buf.height - 1 && st - cut < 60 && isBlankRow(ctx, st, buf.width)) st++; // без пустоты в начале страницы
        buf = subCanvas(buf, st, buf.height - st);
      }
    },
    async end() {
      if (!buf || buf.height < 4) return;
      const ctx = buf.getContext('2d', { willReadFrequently: true });
      let last = buf.height - 1; while (last > 0 && isBlankRow(ctx, last, buf.width)) last--;
      if (last > 2) await emit(subCanvas(buf, 0, last + 2));
    },
  };
}
async function sliceRender(el, scale, y0, y1, onSlice, label) {
  const html2canvas = (await import('html2canvas')).default;
  const SL = 1800;
  for (let y = y0; y < y1; y += SL) {
    if (label) busy(true, `${label}… ${Math.min(99, Math.round(((y - y0) / Math.max(1, y1 - y0)) * 100))}%`);
    const cv = await html2canvas(el, { scale, y, height: Math.min(SL, y1 - y), width: el.offsetWidth, backgroundColor: '#ffffff', logging: false });
    await onSlice(cv);
  }
}
// страницы Word / книги → PDF с полями на каждой странице
async function pagesToPdf(wrapper) {
  const { jsPDF } = await import('jspdf');
  const c = $('content'); const cCls = c.className;
  const wasReflow = wrapper.classList.contains('reflow'); const z = wrapper.style.zoom; const ed = wrapper.classList.contains('editing');
  wrapper.classList.remove('reflow', 'editing'); wrapper.classList.add('printing'); wrapper.style.zoom = '';
  if (wrapper.closest('#content')) c.className = 'wordview';
  let pdf = null, n = 0; const SC = 1.6;
  try {
    const secs = [...wrapper.querySelectorAll('section.docx')];
    for (const [si, sec] of secs.entries()) {
      const Wpt = parseFloat(sec.style.width) || 595.3, Hpt = parseFloat(sec.style.minHeight) || 841.9;
      const orient = Wpt > Hpt ? 'landscape' : 'portrait';
      const cs = getComputedStyle(sec); const pT = parseFloat(cs.paddingTop) || 0, pB = parseFloat(cs.paddingBottom) || 0;
      const W = Math.round(sec.offsetWidth * SC), H = Math.round(W * Hpt / Wpt);
      const top = sec.getBoundingClientRect().top;
      let end = pT;
      for (const ch of sec.children) { const r = ch.getBoundingClientRect(); if (r.height) end = Math.max(end, r.bottom - top); }
      end = Math.min(sec.scrollHeight, Math.ceil(end + 2));
      const CH = H - Math.round((pT + pB) * SC);
      const pager = makePager(CH, async (part) => {
        const page = document.createElement('canvas'); page.width = W; page.height = H;
        const g = page.getContext('2d'); g.fillStyle = '#fff'; g.fillRect(0, 0, W, H); g.drawImage(part, 0, Math.round(pT * SC));
        if (!pdf) pdf = new jsPDF({ unit: 'pt', format: [Wpt, Hpt], orientation: orient, compress: true }); else pdf.addPage([Wpt, Hpt], orient);
        pdf.addImage(page.toDataURL('image/jpeg', 0.85), 'JPEG', 0, 0, Wpt, Hpt); n++;
      });
      await sliceRender(sec, SC, pT, Math.max(pT + 10, end), (cv) => pager.push(cv), secs.length > 1 ? `Создаю PDF (часть ${si + 1} из ${secs.length})` : 'Создаю PDF');
      await pager.end();
    }
  } finally { wrapper.classList.remove('printing'); if (wasReflow) wrapper.classList.add('reflow'); if (ed) wrapper.classList.add('editing'); wrapper.style.zoom = z; c.className = cCls; }
  if (!pdf) throw new Error('документ пустой');
  return pdf.output('blob');
}
// любой HTML (текст, книга, таблица) → PDF
async function htmlToPdf(html, meta = {}) {
  const host = document.createElement('div'); host.className = 'pdf-host'; document.body.appendChild(host);
  try {
    if (/<table/i.test(html) && !/<p[ >]/i.test(html.replace(/<table[\s\S]*?<\/table>/gi, ''))) return await tableToPdf(html, host);
    return await htmlToTextPdf(html, { ...meta, onProgress: (f, pg) => busy(true, `Создаю PDF… страница ${pg} (${Math.round(f * 100)}%)`) });
  } finally { host.remove(); }
}
// таблицы (Excel): широкие делятся по столбцам, длинные — по строкам на границах ячеек
async function tableToPdf(html, host) {
  const { jsPDF } = await import('jspdf');
  host.innerHTML = `<div id="render-box">${html}</div>`; const box = host.firstElementChild;
  const w = Math.max(794, box.scrollWidth); box.style.width = w + 'px';
  const SC = 2, MAXW = 1500 * SC;
  const land = w * SC > 794 * 2 * 1.3; const [PW, PH] = land ? [297, 210] : [210, 297];
  const pdf = new jsPDF({ unit: 'mm', format: 'a4', orientation: land ? 'landscape' : 'portrait', compress: true });
  const fullW = Math.round(w * SC), pageW = Math.min(fullW, MAXW), CH = Math.floor(pageW * PH / PW);
  let cuts = null, first = true;
  const pager = makePager(CH, async (part) => {
    if (!cuts) cuts = fullW > MAXW ? colCuts(part.getContext('2d', { willReadFrequently: true }), part.width, part.height, MAXW - 48) : [0, part.width];
    for (let k = 0; k + 1 < cuts.length; k++) {
      const pg = document.createElement('canvas'); pg.width = pageW; pg.height = CH;
      const g = pg.getContext('2d'); g.fillStyle = '#fff'; g.fillRect(0, 0, pageW, CH);
      g.drawImage(part, cuts[k], 0, cuts[k + 1] - cuts[k], part.height, k ? 24 : 0, 0, cuts[k + 1] - cuts[k], part.height);
      if (!first) pdf.addPage(); first = false;
      pdf.addImage(pg.toDataURL('image/jpeg', 0.9), 'JPEG', 0, 0, PW, PH);
    }
  });
  await sliceRender(box, SC, 0, box.scrollHeight, (cv) => pager.push(cv), 'Создаю PDF');
  await pager.end();
  return pdf.output('blob');
}

// ---------- содержимое ----------
function cleanRows(rows) {
  const out = rows.map((r) => { const a = (r || []).map((v) => (v == null ? '' : fmtVal(v))); while (a.length && a[a.length - 1] === '') a.pop(); return a; });
  while (out.length && out[out.length - 1].length === 0) out.pop();
  return out;
}
function rowsToHtmlTable(rows) {
  rows = cleanRows(rows);
  const n = Math.max(0, ...rows.map((r) => r.length));
  return '<table>' + rows.map((r) => '<tr>' + Array.from({ length: n }, (_, j) => `<td>${esc(r[j] ?? '')}</td>`).join('') + '</tr>').join('') + '</table>';
}
const textToHtml = (t) => String(t).split(/\n\s*\n/).map((p) => p.trim() ? `<p>${esc(p.trim()).replace(/\n/g, '<br>')}</p>` : '').join('');
async function pdfRawText() {
  const parts = [];
  for (let i = 1; i <= doc.pdf.numPages; i++) {
    const tc = await (await doc.pdf.getPage(i)).getTextContent();
    let s = ''; for (const it of tc.items) { s += it.str; if (it.hasEOL) s += '\n'; }
    parts.push(s.trim());
  }
  return parts.join('\n\n');
}
const hasText = (t) => t.replace(/\s/g, '').length >= 10;
async function pdfPageCanvas(i, scale = 2) {
  const page = await doc.pdf.getPage(i); const vp = page.getViewport({ scale });
  const cv = document.createElement('canvas'); cv.width = vp.width; cv.height = vp.height;
  const c = cv.getContext('2d'); c.fillStyle = '#fff'; c.fillRect(0, 0, cv.width, cv.height);
  await page.render({ canvasContext: c, viewport: vp }).promise; return cv;
}
// В PDF нет текста (скан или страницы-картинки) — распознаём
async function pdfToText() {
  const t = await pdfRawText(); if (hasText(t)) return t;
  if (doc.ocrText) return doc.ocrText;
  const parts = [];
  for (let i = 1; i <= doc.pdf.numPages; i++) {
    parts.push((await ocrImage(await pdfPageCanvas(i), `В PDF нет текста — распознаю страницу ${i} из ${doc.pdf.numPages}`)).trim());
  }
  return (doc.ocrText = parts.join('\n\n'));
}
async function pdfPagesHtml() {
  let h = '';
  for (let i = 1; i <= doc.pdf.numPages; i++) { busy(true, `Переношу страницу ${i} из ${doc.pdf.numPages}…`); h += `<p><img src="${(await pdfPageCanvas(i)).toDataURL('image/jpeg', 0.9)}" style="width:100%;height:auto"></p>`; }
  return h;
}
// Распознавание текста (OCR) — работает без интернета: движок и языки встроены в приложение
let ocrWorker = null, ocrIdle = null, ocrProgress = null;
async function getOcr() {
  clearTimeout(ocrIdle);
  if (!ocrWorker) ocrWorker = (async () => {
    const T = await import('tesseract.js'); const createWorker = T.createWorker || T.default?.createWorker;
    let simd = false; try { simd = WebAssembly.validate(new Uint8Array([0, 97, 115, 109, 1, 0, 0, 0, 1, 5, 1, 96, 0, 1, 123, 3, 2, 1, 0, 10, 10, 1, 8, 0, 65, 0, 253, 15, 253, 98, 11])); } catch (e) { /* */ }
    const base = new URL('./tess/', location.href).href;
    return createWorker(['rus', 'eng'], 1, {
      workerPath: base + 'worker.min.js', corePath: base + (simd ? 'tesseract-core-simd-lstm.wasm.js' : 'tesseract-core-lstm.wasm.js'),
      langPath: new URL('./tessdata', location.href).href, gzip: false, cacheMethod: 'none', workerBlobURL: false,
      logger: (m) => { if (m.status === 'recognizing text' && ocrProgress) ocrProgress(m.progress); },
    });
  })().catch((e) => { ocrWorker = null; throw new Error('распознавание текста не запустилось: ' + (e?.message || e)); });
  return ocrWorker;
}
function releaseOcrLater() { clearTimeout(ocrIdle); ocrIdle = setTimeout(async () => { const w = ocrWorker; ocrWorker = null; try { (await w)?.terminate(); } catch (e) { /* */ } }, 60000); }
async function ocrImage(src, label = 'Распознаю текст', quiet = false) {
  if (!quiet) busy(true, label + '…');
  const w = await getOcr();
  ocrProgress = quiet ? null : (p) => busy(true, `${label}… ${Math.round(p * 100)}%`);
  try { return (await w.recognize(src)).data.text; } finally { ocrProgress = null; releaseOcrLater(); }
}
function htmlToText(html) {
  const d = document.createElement('div');
  d.innerHTML = html.replace(/<br\s*\/?>/gi, '\n').replace(/<\/(p|h\d|li|tr|div|blockquote)>/gi, '</$1>\n').replace(/<\/t[dh]>/gi, '\t</td>');
  return d.textContent.replace(/\t\n/g, '\n').replace(/\n{3,}/g, '\n\n').trim();
}
async function getText() {
  switch (doc.type) {
    case 'txt': return doc.text;
    case 'rich': return htmlToText(doc.pages && doc.pages.isConnected ? semanticHtml(doc.pages) : doc.html);
    case 'xlsx': return doc.sheets.map((s, i) => (doc.sheets.length > 1 ? `== ${s.name} ==\n` : '') + cleanRows(rowsForExport(i)).map((r) => r.join('\t')).join('\n')).join('\n\n');
    case 'pdf': return pdfToText();
    case 'image': return ocrImage(doc.url);
  }
}
// картинки книги хранятся как blob:-ссылки (быстро); для сохранения в другие форматы встраиваем их в файл
async function inlineBlobs(html) {
  const urls = [...new Set((html || '').match(/blob:[^"'\s)<>]+/g) || [])];
  for (const u of urls) {
    try { const b = await (await fetch(u)).blob(); const d = await new Promise((r) => { const fr = new FileReader(); fr.onload = () => r(fr.result); fr.readAsDataURL(b); }); html = html.split(u).join(d); } catch (e) { /* */ }
  }
  return html;
}
async function getHtml(forBook) {
  switch (doc.type) {
    case 'txt': return forBook ? textToHtml(doc.text) : `<pre>${esc(doc.text)}</pre>`;
    case 'rich': return inlineBlobs(doc.pages && doc.pages.isConnected ? semanticHtml(doc.pages) : doc.html);
    case 'xlsx': return doc.sheets.map((s, i) => (doc.sheets.length > 1 ? `<h3>${esc(s.name)}</h3>` : '') + sheetHtml(s, rowsForExport(i))).join('<br>');
    case 'image': return forBook ? textToHtml(await getText()) : `<img src="${doc.url}">`;
    case 'pdf': return textToHtml(await pdfToText());
  }
}

// ---------- рендеринг в картинку / PDF ----------
// HTML → картинки страниц (по частям: телефон не умеет одну огромную картинку)
async function htmlToCanvases(html, maxPages = 500) {
  const box = document.createElement('div'); box.id = 'render-box'; box.innerHTML = html;
  document.body.appendChild(box);
  try {
    await Promise.all([...box.querySelectorAll('img')].map((im) => (im.complete ? 0 : new Promise((r) => { im.onload = im.onerror = r; }))));
    const w = Math.max(794, box.scrollWidth); box.style.width = w + 'px';
    const SC = 2, CH = Math.round(w * SC * 1.414);
    const out = [];
    const pager = makePager(CH, async (part) => { if (out.length < maxPages) out.push(part); });
    await sliceRender(box, SC, 0, box.scrollHeight, (cv) => pager.push(cv), 'Создаю картинки');
    await pager.end();
    if (!out.length) { const c = document.createElement('canvas'); c.width = w * SC; c.height = 200; const g = c.getContext('2d'); g.fillStyle = '#fff'; g.fillRect(0, 0, c.width, c.height); out.push(c); }
    return out;
  } finally { box.remove(); }
}
function isBlankRow(ctx, y, w) {
  const d = ctx.getImageData(0, y, w, 1).data;
  for (let i = 0; i < d.length; i += 16) if (d[i] < 245 || d[i + 1] < 245 || d[i + 2] < 245) return false;
  return true;
}
// Широкие таблицы не сжимаем до нечитаемого размера: делим по столбцам на несколько страниц (как Excel)
function colCuts(ctx, W, H, maxW) {
  const cuts = [0];
  const darkCol = (x) => { const d = ctx.getImageData(x, 0, 1, H).data; let n = 0; for (let i = 0; i < d.length; i += 4) if (d[i] < 200 || d[i + 1] < 200 || d[i + 2] < 200) n++; return n / H; };
  while (W - cuts[cuts.length - 1] > maxW) {
    const s = cuts[cuts.length - 1], lim = s + maxW;
    let cut = 0, blank = 0;
    for (let x = lim; x > s + maxW * 0.4; x -= 1) { const f = darkCol(x); if (f > 0.5) { cut = x + 1; break; } if (!blank && f === 0) blank = x; }
    cuts.push(cut || blank || lim);
  }
  cuts.push(W);
  return cuts;
}
async function canvasToPdf(canvas) {
  const { jsPDF } = await import('jspdf');
  const MAXW = 1500 * 2; // не мельче ~75% от натурального размера (html2canvas рисует с scale 2)
  const land = canvas.width > 794 * 2 * 1.3; // широкое содержимое (таблицы) — альбомная страница
  const [PW, PH] = land ? [297, 210] : [210, 297];
  const pdf = new jsPDF({ unit: 'mm', format: 'a4', orientation: land ? 'landscape' : 'portrait' });
  const ctx = canvas.getContext('2d', { willReadFrequently: true });
  const cuts = canvas.width > MAXW ? colCuts(ctx, canvas.width, canvas.height, MAXW - 48) : [0, canvas.width];
  const pageW = Math.min(canvas.width, MAXW);
  const pageH = Math.floor(pageW * PH / PW);
  let y = 0, first = true;
  while (y < canvas.height - 2) {
    let end = Math.min(y + pageH, canvas.height);
    if (end < canvas.height) for (let k = 0; k < pageH * 0.2; k++) if (isBlankRow(ctx, end - k, canvas.width)) { end -= k; break; }
    for (let c = 0; c + 1 < cuts.length; c++) {
      const x0 = cuts[c], w = cuts[c + 1] - x0;
      const part = document.createElement('canvas'); part.width = pageW; part.height = pageH;
      const pc = part.getContext('2d'); pc.fillStyle = '#fff'; pc.fillRect(0, 0, part.width, part.height);
      pc.drawImage(canvas, x0, y, w, end - y, c ? 24 : 0, 0, w, end - y);
      if (!first) pdf.addPage();
      pdf.addImage(part.toDataURL('image/jpeg', 0.92), 'JPEG', 0, 0, PW, PH);
      first = false;
    }
    y = end;
  }
  return pdf.output('blob');
}
async function imageToPdf(url) {
  const { jsPDF } = await import('jspdf');
  const img = await new Promise((res, rej) => { const i = new Image(); i.onload = () => res(i); i.onerror = rej; i.src = url; });
  const land = img.width > img.height;
  const pdf = new jsPDF({ unit: 'mm', format: 'a4', orientation: land ? 'landscape' : 'portrait' });
  const pw = land ? 297 : 210, ph = land ? 210 : 297, m = 8;
  const k = Math.min((pw - 2 * m) / img.width, (ph - 2 * m) / img.height);
  const cv = document.createElement('canvas'); cv.width = img.width; cv.height = img.height;
  const c = cv.getContext('2d'); c.fillStyle = '#fff'; c.fillRect(0, 0, cv.width, cv.height); c.drawImage(img, 0, 0);
  pdf.addImage(cv.toDataURL('image/jpeg', 0.92), 'JPEG', (pw - img.width * k) / 2, (ph - img.height * k) / 2, img.width * k, img.height * k);
  return pdf.output('blob');
}
const canvasToBlob = (cv) => new Promise((r) => cv.toBlob(r, 'image/png'));
const bookMeta = () => ({ title: doc.meta?.title || doc.base, author: doc.meta?.author || '' });

// ---------- действия ----------
const act = {
  async toPdf() {
    busy(true, 'Создаю PDF…');
    // документ Word — как он выглядит (страницы); книги и тексты — настоящий текстовый PDF
    if (doc.type === 'rich' && doc.kind === 'docx' && doc.pages && doc.pages.isConnected) { const b = await pagesToPdf(doc.pages); busy(false); return saveBlob(b, doc.base + '.pdf'); }
    const blob = doc.type === 'image' ? await imageToPdf(doc.url) : await htmlToPdf(await getHtml(doc.type !== 'xlsx'), bookMeta());
    busy(false); await saveBlob(blob, doc.base + '.pdf');
  },
  async toTxt() { busy(true, 'Извлекаю текст…'); const t = await getText(); busy(false); await saveBlob(textBlob(t), doc.base + '.txt'); },
  async toDocx() {
    if (doc.type === 'pdf' && !hasText(await pdfRawText())) { // PDF из картинок: как вставить?
      return sheetMenu('В этом PDF нет текста (страницы — картинки)', [
        { icon: '🖼️', label: 'Перенести страницы как картинки', hint: 'выглядит как оригинал, текст не изменить', fn: async () => { const b = await buildDocx({ html: await pdfPagesHtml() }); busy(false); await saveBlob(b, doc.base + '.docx'); } },
        { icon: '🔤', label: 'Распознать текст', hint: 'текст можно редактировать', fn: async () => { const b = await buildDocx({ html: textToHtml(await pdfToText()) }); busy(false); await saveBlob(b, doc.base + '.docx'); } },
      ]);
    }
    busy(true, 'Создаю Word…');
    const blob = doc.type === 'rich' && doc.pages && doc.pages.isConnected ? await buildDocxFromDom(doc.pages) : doc.type === 'rich' || doc.type === 'xlsx' ? await buildDocx({ html: await getHtml() }) : doc.type === 'txt' ? await buildDocx({ text: doc.text }) : await buildDocx({ html: await getHtml(true) });
    busy(false); await saveBlob(blob, doc.base + '.docx');
  },
  async toXlsx() {
    busy(true, 'Создаю Excel…');
    const wb = XLSX.utils.book_new();
    let sheets;
    if (doc.type === 'xlsx') sheets = doc.sheets;
    else if (doc.type === 'pdf' && !hasText(await pdfRawText())) { // скан: распознаём текст, строки — в ячейки
      const t = await pdfToText(); busy(true, 'Создаю Excel…');
      sheets = [{ name: 'Лист1', rows: t.split('\n').filter((l) => l.trim()).map((l) => l.split(/\t| {3,}/)), st: [], colW: [], rowH: [], merges: [] }];
    } else if (doc.type === 'pdf') { // таблицы из PDF с оформлением
      const sh = await pdfToSheet(doc.pdf, pdfjsLib, (p, n) => busy(true, `Распознаю таблицы: страница ${p} из ${n}…`));
      sheets = [{ name: 'Лист1', ...sh }];
    } else if (doc.type === 'rich' && /<table/i.test(await getHtml())) {
      const d = doc.pages && doc.pages.isConnected ? doc.pages : (() => { const x = document.createElement('div'); x.innerHTML = doc.html; return x; })();
      sheets = [...d.querySelectorAll('table')].map((t, i) => ({ name: 'Таблица ' + (i + 1), ...domTableToSheet(t) }));
    } else {
      const t = await getText();
      sheets = [{ name: 'Лист1', rows: t.split('\n').map((l) => l.split('\t')), st: [], colW: [], rowH: [], merges: [] }];
    }
    sheets.forEach((s, i) => XLSX.utils.book_append_sheet(wb, sheetToWs(i, sheets), s.name.slice(0, 31)));
    const out = XLSX.write(wb, { bookType: 'xlsx', type: 'array', cellStyles: true });
    busy(false); await saveBlob(new Blob([out], { type: MIME.xlsx }), doc.base + '.xlsx');
  },
  async toCsv() {
    const csv = cleanRows(rowsForExport(activeSheet)).map((r) => r.map((v) => (/[",;\n]/.test(v) ? '"' + v.replace(/"/g, '""') + '"' : v)).join(',')).join('\r\n');
    await saveBlob(textBlob(csv, 'csv'), doc.base + (doc.sheets.length > 1 ? ' - ' + doc.sheets[activeSheet].name : '') + '.csv');
  },
  async toEpub() { busy(true, 'Создаю электронную книгу EPUB…'); const html = await getHtml(true); const out = writeEpub({ ...bookMeta(), html }); busy(false); await saveBlob(new Blob([out], { type: MIME.epub }), doc.base + '.epub'); },
  async toFb2() { busy(true, 'Создаю электронную книгу FB2…'); const html = await getHtml(true); const out = writeFb2({ ...bookMeta(), html }); busy(false); await saveBlob(new Blob([out], { type: MIME.fb2 }), doc.base + '.fb2'); },
  async toZip() {
    busy(true, 'Упаковываю в ZIP…');
    const data = doc.buffer ? new Uint8Array(doc.buffer) : new TextEncoder().encode(doc.text ?? '');
    const out = makeZip([{ name: doc.name, data }]); busy(false);
    await saveBlob(new Blob([out], { type: MIME.zip }), doc.base + '.zip');
  },
  async toPng() {
    if (doc.type === 'pdf') {
      const pages = [];
      for (let i = 1; i <= doc.pdf.numPages; i++) {
        busy(true, `Готовлю страницу ${i} из ${doc.pdf.numPages}…`);
        const page = await doc.pdf.getPage(i); const vp = page.getViewport({ scale: 2 });
        const cv = document.createElement('canvas'); cv.width = vp.width; cv.height = vp.height;
        const ctx = cv.getContext('2d'); ctx.fillStyle = '#fff'; ctx.fillRect(0, 0, cv.width, cv.height);
        await page.render({ canvasContext: ctx, viewport: vp }).promise;
        pages.push({ blob: await canvasToBlob(cv), name: `${doc.base} - стр ${i}.png` });
      }
      busy(false); await deliver(pages);
    } else {
      busy(true, 'Создаю картинку…'); const cvs = await htmlToCanvases(await getHtml());
      if (cvs.length === 1) { busy(false); return saveBlob(await canvasToBlob(cvs[0]), doc.base + '.png'); }
      const pages = []; for (const [i, cv] of cvs.entries()) pages.push({ blob: await canvasToBlob(cv), name: `${doc.base} - стр ${i + 1}.png` });
      busy(false); await deliver(pages);
    }
  },
  async editAsText() {
    busy(true, doc.type === 'image' ? 'Распознаю текст…' : 'Извлекаю текст…');
    const t = await getText(); busy(false);
    doc = { name: doc.base + '.txt', base: doc.base, kind: 'txt', type: 'txt', text: t };
    showViewer(); setEditing(true); dirty = true;
    toast('Текст открыт для редактирования. Не забудьте сохранить.');
  },
  async viewAsImage() {
    busy(true, 'Создаю картинку…');
    const cvs = await htmlToCanvases(await getHtml(), 1); // первая страница
    const blob = await canvasToBlob(cvs[0]); busy(false);
    doc = { name: doc.base + '.png', base: doc.base, kind: 'image', type: 'image', url: URL.createObjectURL(blob), buffer: await blob.arrayBuffer() };
    showViewer();
  },
  async toHtml() {
    const html = `<!DOCTYPE html><html><head><meta charset="utf-8"><title>${esc(doc.base)}</title></head><body>${await getHtml()}</body></html>`;
    await saveBlob(new Blob([html], { type: MIME.html }), doc.base + '.html');
  },
  // архивы
  async extractAll() {
    await deliver(doc.entries.map((e) => ({ blob: new Blob([e.data]), name: e.name.split('/').pop() })));
  },
  async repackZip() { busy(true, 'Создаю ZIP…'); const out = makeZip(doc.entries); busy(false); await saveBlob(new Blob([out], { type: MIME.zip }), doc.base + '.zip'); },
  addToZip() { $('addZipInput').click(); },
};
$('addZipInput').addEventListener('change', async (e) => {
  const files = [...e.target.files]; e.target.value = ''; if (!files.length) return;
  try {
    busy(true, 'Добавляю в архив…');
    for (const f of files) doc.entries.push({ name: f.name, size: f.size, data: new Uint8Array(await f.arrayBuffer()) });
    const out = makeZip(doc.entries); busy(false);
    await saveBlob(new Blob([out], { type: MIME.zip }), doc.base + '.zip');
    render();
  } catch (err) { fail(err); }
});
function autoNum(v) { return v !== '' && /^-?\d+([.,]\d+)?$/.test(v) ? Number(v.replace(',', '.')) : v; }

$('convertBtn').onclick = () => {
  const T = doc.type, K = doc.kind, I = [];
  const add = (icon, label, fn, hint) => I.push({ icon, label, fn, hint });
  if (T === 'archive') {
    add('📤', 'Извлечь все файлы', act.extractAll);
    if (K === 'zip') add('➕', 'Добавить файлы в архив', act.addToZip, 'сохранится новый ZIP');
    if (K === 'rar') add('🗜️', 'Перепаковать в ZIP', act.repackZip);
    return sheetMenu('Архив «' + doc.name + '»', I);
  }
  const ocr = T === 'image' ? 'распознавание текста' : '';
  if (T !== 'pdf') add('📕', 'В PDF', act.toPdf);
  if (K !== 'docx') add('📘', 'В Word (.docx)', act.toDocx, ocr || (T === 'pdf' ? 'текст из PDF' : ''));
  if (T !== 'txt') add('📄', 'В текст (.txt)', act.toTxt, ocr);
  if (T !== 'xlsx' && T !== 'image') add('📗', 'В Excel (.xlsx)', act.toXlsx, T === 'rich' && /<table/i.test(doc.html) ? 'таблицы из документа' : 'строки текста');
  if (T === 'xlsx') { if (K !== 'xlsx') add('📗', 'В Excel (.xlsx)', act.toXlsx); add('🧾', 'В CSV', act.toCsv, 'текущий лист'); }
  if (K !== 'epub') add('📚', 'В электронную книгу EPUB', act.toEpub, ocr);
  if (K !== 'fb2') add('📙', 'В электронную книгу FB2', act.toFb2, ocr);
  add('🖼️', 'В картинку (PNG)', act.toPng, T === 'pdf' ? 'каждая страница отдельно' : '');
  if (T === 'rich' || T === 'xlsx') add('🌐', 'В веб-страницу (.html)', act.toHtml);
  if (doc.buffer || T === 'txt') add('🗜️', 'Упаковать в ZIP', act.toZip);
  if (T !== 'txt') add('✏️', 'Редактировать как текст', act.editAsText, 'открыть содержимое в редакторе');
  if (T === 'txt' || T === 'rich' || T === 'xlsx') add('👁️', 'Показать как картинку', act.viewAsImage);
  sheetMenu('Конвертировать «' + doc.name + '» в…', I);
};

$('saveBtn').onclick = async () => {
  try {
    if ($('fx') === document.activeElement) commitFx();
    if (doc.type === 'txt') await saveBlob(textBlob(doc.text), doc.base + '.' + (EXT[doc.name.split('.').pop().toLowerCase()]?.[0] === 'txt' ? doc.name.split('.').pop() : 'txt'));
    else if (doc.type === 'rich') {
      if (doc.kind === 'epub') return act.toEpub().then(() => { dirty = false; });
      if (doc.kind === 'fb2') return act.toFb2().then(() => { dirty = false; });
      busy(true, 'Сохраняю…'); const b = doc.pages && doc.pages.isConnected ? await buildDocxFromDom(doc.pages) : await buildDocx({ html: doc.html }); busy(false); await saveBlob(b, doc.base + '.docx');
    } else if (doc.type === 'xlsx') { if (doc.kind === 'csv') await act.toCsv(); else await act.toXlsx(); }
    else if (doc.type === 'pdf') await saveBlob(new Blob([doc.buffer], { type: MIME.pdf }), doc.name);
    else if (doc.type === 'image') await saveBlob(new Blob([doc.buffer]), doc.name);
    dirty = false;
  } catch (e) { fail(e); }
};

$('sheetCancel').onclick = closeSheet;
document.querySelector('.sheet-backdrop').onclick = closeSheet;

// Файлы из других приложений («Открыть с помощью», «Поделиться»)
if (isNative) {
  const IncomingFile = registerPlugin('IncomingFile');
  const openIncoming = async (f) => {
    if (!f) return;
    if (f.error) return toast('Не удалось открыть файл: ' + f.error);
    if (!f.path) return;
    try {
      if (dirty && doc && !confirm('Есть несохранённые изменения. Открыть новый файл без сохранения?')) return;
      busy(true, 'Открываю файл…');
      const blob = await (await fetch(Capacitor.convertFileSrc(f.path))).blob();
      stack.length = 0;
      await openFile(new File([blob], f.name || 'Документ'), { uri: f.uri });
    } catch (e) { fail(e); }
  };
  (async () => {
    try {
      await IncomingFile.addListener('fileOpened', openIncoming);
      await openIncoming(await IncomingFile.takePending());
    } catch (e) { console.error(e); }
  })();
}

// Кнопка «Назад» на Android
if (isNative) {
  import('@capacitor/app').then(({ App }) => { App.addListener('pause', () => { if (doc) savePos(); }); return App.addListener('backButton', () => {
    if (!$('imgView').classList.contains('hidden')) closeImage();
    else if (!$('sheet').classList.contains('hidden')) closeSheet();
    else if (doc || !$('about').classList.contains('hidden') || !$('merge').classList.contains('hidden') || !$('history').classList.contains('hidden')) $('backBtn').click();
    else App.exitApp();
  }); }).catch(() => {});
}

// ---------- Читалка: история, темы, оглавление, закладки, автопрокрутка, чтение вслух ----------
const THEMES = {
  white: { name: 'Белая', bg: '#ffffff', fg: '#1b1b1b' },
  book: { name: 'Книжная', bg: '#f6efdf', fg: '#463826' },
  sepia: { name: 'Сепия', bg: '#eadcc0', fg: '#4a3a24' },
  green: { name: 'Зелёная', bg: '#dcecd9', fg: '#1f3a24' },
  gray: { name: 'Серая', bg: '#d6d7d9', fg: '#202124' },
  night: { name: 'Ночная', bg: '#1f2024', fg: '#c9c9c9' },
  black: { name: 'Чёрная', bg: '#000000', fg: '#9e9e9e' },
};
const FONTS = { '': 'Как в книге', 'Georgia, "Times New Roman", serif': 'С засечками', 'Roboto, Arial, sans-serif': 'Без засечек', '"Courier New", monospace': 'Моноширинный' };
const RP_KEY = 'lopro.reader';
let RP = { theme: 'book', font: '', lh: 0, margin: 9, justify: true, warm: 0, dim: 0, zoom: 1, speed: 40, rate: 1, pitch: 1.05 };
try { Object.assign(RP, JSON.parse(localStorage.getItem(RP_KEY) || '{}')); } catch (e) { /* */ }
if (!RP.mar2) { RP.mar2 = 1; let had = null; try { had = JSON.parse(localStorage.getItem(RP_KEY) || '{}').margin; } catch (e) { /* */ } if (had != null) RP.margin = Math.max(4, Math.round(had / 2)); try { localStorage.setItem(RP_KEY, JSON.stringify(RP)); } catch (e) { /* */ } } // поля по бокам вдвое уже — текст шире
const saveRP = () => { try { localStorage.setItem(RP_KEY, JSON.stringify(RP)); } catch (e) { /* */ } };

const isReadable = () => doc && ['rich', 'txt', 'pdf'].includes(doc.type);
const isBookMode = () => doc && ((doc.type === 'rich' && doc.reflow) || doc.type === 'txt' || doc.type === 'pdf') && !editing;
function applyReader() {
  const c = $('content');
  const on = !!doc && isBookMode();
  c.classList.toggle('reader', on);
  const th = THEMES[RP.theme] || THEMES.white;
  c.style.setProperty('--rbg', th.bg); c.style.setProperty('--rfg', th.fg);
  c.style.setProperty('--rmar', RP.margin + 'px'); c.style.setProperty('--rff', RP.font || 'inherit'); c.style.setProperty('--rlh', RP.lh || 'normal');
  c.dataset.theme = RP.theme;
  if (on && doc.type === 'rich' && doc.pages && doc.blockCount == null) doc.blockCount = readerBlocks().length;
  c.classList.toggle('big', on && doc.type === 'rich' && doc.blockCount > 1500);
  const rs = document.documentElement.style; rs.setProperty('--rbg', th.bg); rs.setProperty('--rfg', th.fg);
  document.body.classList.toggle('rtheme', on && RP.theme !== 'white');
  document.body.classList.toggle('rdark', on && ['night', 'black'].includes(RP.theme));
  setTimeout(syncBars, 30);
  c.classList.toggle('themed', on && RP.theme !== 'white');
  c.classList.toggle('ff', on && !!RP.font); c.classList.toggle('lh', on && !!RP.lh); c.classList.toggle('just', on && RP.justify);
  document.documentElement.style.setProperty('--warm', on ? RP.warm : 0); document.documentElement.style.setProperty('--dim', on ? RP.dim : 0);
  $('readbar').classList.toggle('hidden', !(doc && isReadable() && !editing));
  if (!on) document.body.classList.remove('immersive');
  requestAnimationFrame(txtShow);
}

// ---------- позиция ----------
const RB = 'p,h1,h2,h3,h4,h5,h6,li,img,tr,blockquote';
function readerBlocks() { return doc?.pages ? [...doc.pages.querySelectorAll('section.docx > article')].flatMap((a) => [...a.querySelectorAll(RB)]).filter((e) => (!e.closest('li') || e.tagName === 'LI') && (e.tagName === 'TR' || !e.closest('tr'))) : []; }
function scroller() { return doc?.type === 'txt' ? $('content').querySelector('textarea.txt') : $('content'); }
// ---------- большой текст по частям ----------
const PART = 40000;
function txtParts(text) {
  const parts = []; let s0 = 0;
  while (s0 < text.length) {
    let e = Math.min(text.length, s0 + PART);
    if (e < text.length) { const nl = text.lastIndexOf('\n', e); if (nl > s0 + PART * 0.6) e = nl + 1; }
    if (text.length - e < PART * 0.25) e = text.length;
    parts.push({ s: s0, e }); s0 = e;
  }
  return parts.length ? parts : [{ s: 0, e: 0 }];
}
function showPart(k, where = 'top') {
  if (!doc?.parts) return;
  k = Math.max(0, Math.min(doc.parts.length - 1, k));
  const ta = $('content').querySelector('textarea.txt'); if (!ta) return;
  const same = k === doc.part && ta.dataset.part === String(k);
  doc.part = k; const p = doc.parts[k];
  if (!same) { ta.value = doc.text.slice(p.s, p.e); ta.dataset.part = k; }
  if (where === 'top') ta.scrollTop = 0; else if (where === 'end') ta.scrollTop = ta.scrollHeight;
  const nav = $('content').querySelector('.partnav');
  if (nav) { nav.querySelector('span').textContent = `Часть ${k + 1} из ${doc.parts.length}`; nav.querySelector('[data-d="-1"]').disabled = k === 0; nav.querySelector('[data-d="1"]').disabled = k === doc.parts.length - 1; }
  txtShow();
  trackPos();
}
function txtPart(off) { return Math.max(0, doc.parts.findIndex((p) => off < p.e || p.e === doc.text.length)); }
function txtScrollTo(off, mode = 'start') { // глобальное место в тексте → нужная часть и прокрутка
  const k = txtPart(off); if (k !== doc.part) showPart(k, 'keep');
  const ta = scroller(), p = doc.parts[doc.part];
  const y = ((off - p.s) / Math.max(1, p.e - p.s)) * ta.scrollHeight;
  ta.scrollTop = mode === 'third' ? y - ta.clientHeight / 3 : y;
}
function getPos() {
  const sc = scroller(); if (!sc) return null;
  const max = Math.max(1, sc.scrollHeight - sc.clientHeight);
  const pos = { frac: Math.min(1, sc.scrollTop / max) };
  const top = sc.getBoundingClientRect().top + 4;
  if (doc.type === 'txt' && doc.parts) { const p = doc.parts[doc.part]; pos.off = Math.round(p.s + (sc.scrollTop / Math.max(1, sc.scrollHeight)) * (p.e - p.s)); pos.frac = Math.min(1, pos.off / Math.max(1, doc.text.length)); if (sc.scrollTop >= max - 2 && doc.part === doc.parts.length - 1) pos.frac = 1; }
  if (doc.type === 'rich') { const bl = readerBlocks(); const i = bl.findIndex((b) => b.getBoundingClientRect().bottom > top); if (i >= 0) { pos.idx = i; pos.text = (bl[i].textContent || '').trim().replace(/\s+/g, ' ').slice(0, 80); } }
  if (doc.type === 'pdf') { const pages = [...$('content').querySelectorAll('.pdfpages .page')]; const i = pages.findIndex((p) => p.getBoundingClientRect().bottom > top); if (i >= 0) { pos.page = i; const r = pages[i].getBoundingClientRect(); pos.pageOff = Math.max(0, (top - r.top) / r.height); } }
  return pos;
}
function restorePos(pos) {
  const sc = scroller(); if (!sc || !pos) return;
  if (doc.type === 'rich' && pos.idx != null) { const b = readerBlocks()[pos.idx]; if (b) { b.scrollIntoView({ block: 'start' }); return; } }
  if (doc.type === 'txt' && doc.parts) { txtScrollTo(pos.off ?? Math.round((pos.frac || 0) * doc.text.length)); return; }
  if (doc.type === 'pdf' && pos.page != null) { const p = $('content').querySelectorAll('.pdfpages .page')[pos.page]; if (p) { sc.scrollTop += p.getBoundingClientRect().top - sc.getBoundingClientRect().top + (pos.pageOff || 0) * p.getBoundingClientRect().height; return; } }
  sc.scrollTop = (pos.frac || 0) * Math.max(0, sc.scrollHeight - sc.clientHeight);
}
let posTimer;
function trackPos() {
  updateProgress();
  clearTimeout(posTimer);
  posTimer = setTimeout(savePos, 700);
}
function savePos() {
  if (!doc?.libId || doc.ready === false || !isReadable()) return;
  const pos = getPos(); if (!pos) return;
  const now = Date.now(); doc.savedPos = pos;
  const patch = { pos, progress: pos.frac, openedAt: now };
  if (ttsPanel && ttsList.length && ttsDoc === doc) { doc.ttsPos = patch.tts = { i: ttsI, s: Math.max(0, ttsS), n: ttsList.length, at: now }; } // слушали — запоминаем место чтения вслух
  else { doc.posAt = patch.posAt = now; } // листали сами
  return library.update(doc.libId, patch);
}
// место чтения вслух: сохраняется при смене абзаца, паузе и закрытии панели (и в фоне)
let ttsSaveT = 0;
function saveTtsPos(force) {
  if (!doc?.libId || !ttsList.length || ttsDoc !== doc) return;
  const now = Date.now(); if (!force && now - ttsSaveT < 4000) return; ttsSaveT = now;
  doc.ttsPos = { i: ttsI, s: Math.max(0, ttsS), n: ttsList.length, at: now };
  library.update(doc.libId, { tts: doc.ttsPos });
}
// с какого места начинать «Вслух»: где закончили слушать, если после этого не уходили листанием в другое место
function ttsResumeAt(screenI) {
  const t = doc.ttsPos; if (!t || t.n !== ttsList.length || t.i >= ttsList.length) return null;
  const near = Math.abs(t.i - screenI) <= (doc.type === 'pdf' ? 1 : 40);
  return (t.at || 0) >= (doc.posAt || 0) - 1500 || near ? t : null;
}
document.addEventListener('visibilitychange', () => {
  if (document.hidden && doc) savePos();
  if (!document.hidden && doc && ttsPanel) saveTtsPos(true);
  if (!document.hidden && ttsPanel) { ttsHlHold = Date.now() + 250; ttsSyncNative().then(() => { ttsUpdate(); ttsStatus(); ttsHlHold = 0; ttsHlSoon(ttsOn && ttsCanFollow()); }); } // вернулись — один раз показать, где читается (накопившиеся события не дёргают экран)
});
function updateProgress() {
  if (!doc || !isReadable()) return;
  const sc = scroller(); if (!sc) return;
  let f = Math.min(1, sc.scrollTop / Math.max(1, sc.scrollHeight - sc.clientHeight));
  let label = Math.round(f * 100) + '%';
  const scr = Math.max(1, sc.clientHeight - 48); // одна «страница» = один экран
  if (doc.type === 'txt' && doc.parts) {
    const pos = getPos(); f = pos.frac; const p = doc.parts[doc.part];
    const cps = Math.max(200, (p.e - p.s) / Math.max(1, sc.scrollHeight / scr)); // знаков на экран
    label = `${Math.min(Math.ceil(doc.text.length / cps), Math.floor(pos.off / cps) + 1)}/${Math.max(1, Math.ceil(doc.text.length / cps))}`;
  } else if (doc.type === 'rich') label = `${Math.min(Math.ceil(sc.scrollHeight / scr), Math.floor(sc.scrollTop / scr) + 1)}/${Math.max(1, Math.ceil((sc.scrollHeight - sc.clientHeight) / scr) + 1)}`;
  if (document.activeElement !== $('rProgress')) $('rProgress').value = Math.round(f * 1000);
  if (doc.type === 'pdf') { const mid = sc.getBoundingClientRect().top + sc.clientHeight / 2; const i = [...$('content').querySelectorAll('.pdfpages .page')].findIndex((p) => p.getBoundingClientRect().bottom > mid); if (i >= 0) label = `${i + 1}/${doc.pdf.numPages}`; }
  $('rPct').textContent = label;
}
$('content').addEventListener('scroll', () => { if (isReadable()) trackPos(); }, { passive: true });
document.addEventListener('scroll', (e) => { if (e.target?.classList?.contains('txt')) trackPos(); }, { capture: true, passive: true });
$('rProgress').addEventListener('input', (e) => {
  const sc = scroller(); if (!sc) return;
  if (doc.type === 'txt' && doc.parts) txtScrollTo(Math.round((+e.target.value / 1000) * doc.text.length));
  else sc.scrollTop = (+e.target.value / 1000) * (sc.scrollHeight - sc.clientHeight);
  trackPos();
});

// ---------- касания: листание и полный экран ----------
let lastTap = { t: 0, x: 0, y: 0 };
// ссылки в книге: переход внутри книги, внешние — в браузере телефона (а не внутри приложения)
$('content').addEventListener('click', (e) => {
  const a = e.target.closest('a[href]'); if (!a || !doc) return;
  const h = a.getAttribute('href') || '';
  if (h.startsWith('#')) {
    e.preventDefault(); e.stopPropagation();
    if (editing || ttsPanel) return;
    let id = decodeURIComponent(h.slice(1)); let t = id && (doc.pages || $('content')).querySelector('#' + CSS.escape(id));
    if (!t && id) t = (doc.pages || $('content')).querySelector(`[name="${CSS.escape(id)}"]`);
    if (t) { t.scrollIntoView({ block: 'start' }); trackPos(); } else toast('Ссылка ведёт за пределы книги');
  } else if (/^https?:/i.test(h)) { e.preventDefault(); e.stopPropagation(); if (!editing) window.open(h, '_blank'); }
  else { e.preventDefault(); e.stopPropagation(); }
}, true);
$('content').addEventListener('click', (e) => {
  if (!doc || e.target.closest('a,button,input,select,textarea:not([readonly])')) return;
  if (Date.now() - lpFired < 800 || SEL) return; // это было долгое нажатие (выделение)
  if (getSelection().toString()) return;
  // картинка (в книге/документе или на странице PDF) — открываем одним касанием
  const im = !editing && imgAt(e);
  if (im) { e.preventDefault(); openImage(im); return; }
  if (doc.type === 'pdf' && !editing) { const pg = e.target.closest?.('.pdfpages .page'); if (pg) { pdfImageAt(pg, e.clientX, e.clientY).then((hit) => { if (hit) openPdfImage(hit); else if (!ttsPanel) pageTap(e); }).catch(() => { if (!ttsPanel) pageTap(e); }); return; } }
  if (ttsPanel) return; // в режиме «Вслух» касания не листают — двойное касание выбирает место
  if (!isBookMode()) return;
  pageTap(e);
});
let lastMidTap = 0;
let ivOpenedAt = 0;
function pageTap(e) {
  const sc = scroller(), r = $('content').getBoundingClientRect(), x = (e.clientX - r.left) / r.width;
  const atEnd = sc.scrollTop >= sc.scrollHeight - sc.clientHeight - 2, atTop = sc.scrollTop <= 1;
  if (x < 0.28) { if (atTop && doc.parts && doc.part > 0) showPart(doc.part - 1, 'end'); else sc.scrollBy({ top: -(sc.clientHeight - 48), behavior: 'smooth' }); }
  else if (x > 0.72) { if (atEnd && doc.parts && doc.part < doc.parts.length - 1) showPart(doc.part + 1, 'top'); else sc.scrollBy({ top: sc.clientHeight - 48, behavior: 'smooth' }); }
  else { // середина экрана: двойное касание — убрать/вернуть панели (одно касание ничего не делает)
    const now = Date.now();
    if (now - lastMidTap < 400) { lastMidTap = 0; document.body.classList.toggle('immersive'); }
    else lastMidTap = now;
  }
}

// ---------- долгое нажатие: выделить предложение (строку) и скопировать ----------
function textRange(el, s0, e0) { // Range по смещениям внутри текста элемента
  const tw = document.createTreeWalker(el, NodeFilter.SHOW_TEXT); let n, pos = 0, started = false; const r = document.createRange();
  while ((n = tw.nextNode())) {
    const len = n.textContent.length;
    if (!started && s0 < pos + len) { r.setStart(n, Math.max(0, s0 - pos)); started = true; }
    if (started && e0 <= pos + len) { r.setEnd(n, Math.max(0, e0 - pos)); return r; }
    pos += len;
  }
  if (started) { r.setEndAfter(el.lastChild || el); return r; }
  return null;
}
async function copyText(t) {
  t = (t || '').replace(/​/g, '').trim(); if (!t) return;
  let ok = false;
  try { await navigator.clipboard.writeText(t); ok = true; } catch (e) { /* */ }
  if (!ok) { const ta = document.createElement('textarea'); ta.value = t; ta.setAttribute('readonly', ''); ta.style.cssText = 'position:fixed;left:-9999px;top:0;opacity:0'; document.body.appendChild(ta); ta.select(); try { ok = document.execCommand('copy'); } catch (e) { /* */ } ta.remove(); }
  toast(ok ? '📋 Скопировано' : 'Не удалось скопировать');
}
let SEL = null; // { text, para, i, s, kind }
function selClear() {
  SEL = null; if (hlOK) CSS.highlights.delete('sel');
  document.querySelectorAll('.sel-pdfhl').forEach((x) => x.remove());
  $('selBar')?.classList.add('hidden');
}
function selShow(rect, sel) {
  SEL = sel;
  let b = $('selBar');
  if (!b) {
    b = document.createElement('div'); b.id = 'selBar'; b.className = 'hidden';
    b.innerHTML = '<button data-a="copy">📋 Копировать</button><button data-a="para">¶ Весь абзац</button><button data-a="read">▶ Читать отсюда</button><button data-a="x">✕</button>';
    b.addEventListener('pointerdown', (e) => e.stopPropagation(), true);
    b.addEventListener('click', (e) => {
      e.stopPropagation(); const a = e.target.closest('button')?.dataset.a; if (!a || !SEL) return;
      if (a === 'copy') { copyText(SEL.text); selClear(); }
      else if (a === 'para') { copyText(SEL.para); selClear(); }
      else if (a === 'read') { const q = SEL; selClear(); if (!ttsPanel) openTtsPanel(); setTimeout(() => { const i = ttsList.findIndex((c) => (q.el && c.el === q.el) || (q.off != null && c.off != null && q.off >= c.off && q.off <= c.off + c.text.length) || (q.page && c.page === q.page)); if (i >= 0) { const sents = splitSentences(ttsList[i].text || ''); const off = q.off != null && ttsList[i].off != null ? q.off - ttsList[i].off : q.s || 0; ttsGo(i, Math.max(0, sents.findIndex((z) => z.e > off))); ttsPlay(); } }, 60); }
      else selClear();
    });
    $('viewer').appendChild(b);
  }
  b.querySelector('[data-a="para"]').classList.toggle('hidden', !sel.para || sel.para === sel.text);
  b.classList.remove('hidden');
  const vb = $('viewer').getBoundingClientRect(), bh = b.offsetHeight || 44;
  let top = rect.top - vb.top - bh - 10; if (top < 60) top = rect.bottom - vb.top + 10;
  b.style.top = Math.max(8, Math.min(vb.height - bh - 8, top)) + 'px';
}
async function longPressAt(x, y) {
  selClear();
  if (doc.type === 'rich') {
    const r = document.caretRangeFromPoint?.(x, y); const node = r?.startContainer; const el = (node?.nodeType === 1 ? node : node?.parentElement)?.closest?.(RB);
    if (!el || !doc.pages?.contains(el) || el.tagName === 'IMG') return false;
    const pre = document.createRange(); pre.setStart(el, 0); pre.setEnd(r.startContainer, r.startOffset); const off = pre.toString().length;
    const text = el.textContent; const ss = splitSentences(text); const q = ss.find((z) => z.e > off) || ss[ss.length - 1]; if (!q) return false;
    const rg = textRange(el, q.s, q.e); if (!rg) return false;
    if (hlOK) CSS.highlights.set('sel', new Highlight(rg));
    selShow(rg.getBoundingClientRect(), { text: q.t, para: text.trim(), el, s: q.s });
    return true;
  }
  if (doc.type === 'txt') {
    const ta = scroller(); const m = txtMirror(); if (!m || !m.firstChild) return false;
    m.style.pointerEvents = 'auto'; const r = document.caretRangeFromPoint?.(x, y); m.style.pointerEvents = '';
    if (!r || r.startContainer !== m.firstChild) return false;
    const val = ta.value, off = r.startOffset;
    const ps = val.lastIndexOf('\n', off - 1) + 1; let pe = val.indexOf('\n', off); if (pe < 0) pe = val.length;
    const para = val.slice(ps, pe); const ss = splitSentences(para); const q = ss.find((z) => z.e > off - ps) || ss[ss.length - 1]; if (!q) return false;
    const rg = document.createRange(); rg.setStart(m.firstChild, ps + q.s); rg.setEnd(m.firstChild, ps + q.e);
    if (hlOK) CSS.highlights.set('sel', new Highlight(rg));
    const base = doc.parts ? doc.parts[doc.part].s : 0;
    selShow(rg.getBoundingClientRect(), { text: q.t, para: para.trim(), off: base + ps + q.s });
    return true;
  }
  if (doc.type === 'pdf') {
    const pg = document.elementFromPoint(x, y)?.closest?.('.pdfpages .page'); if (!pg) return false;
    const n = [...$('content').querySelectorAll('.pdfpages .page')].indexOf(pg) + 1;
    const page = await doc.pdf.getPage(n); const vp = page.getViewport({ scale: 1 }); const tc = await page.getTextContent();
    const b = pg.getBoundingClientRect(); const fx = (x - b.left) / b.width * vp.width, fy = (y - b.top) / b.height * vp.height;
    const its = tc.items.filter((it) => it.str && it.str.trim()).map((it) => { const t = pdfjsLib.Util.transform(vp.transform, it.transform); const h = Math.hypot(t[2], t[3]) || 10; return { s: it.str, x: t[4], y: t[5] - h, w: it.width * vp.scale, h }; });
    let best = null, bd = 1e9;
    for (const it of its) { const dy = fy < it.y ? it.y - fy : fy > it.y + it.h ? fy - it.y - it.h : 0; const dx = fx < it.x ? it.x - fx : fx > it.x + it.w ? fx - it.x - it.w : 0; const d = dy * 3 + dx; if (d < bd) { bd = d; best = it; } }
    if (!best || bd > 40) return false;
    const line = its.filter((it) => Math.abs((it.y + it.h / 2) - (best.y + best.h / 2)) < best.h * 0.6).sort((a, c) => a.x - c.x);
    const text = line.map((it) => it.s).join(' ').replace(/\s+/g, ' ').trim();
    const x0 = Math.min(...line.map((i) => i.x)), x1 = Math.max(...line.map((i) => i.x + i.w)), y0 = Math.min(...line.map((i) => i.y)), y1 = Math.max(...line.map((i) => i.y + i.h));
    const d = document.createElement('div'); d.className = 'sel-pdfhl'; Object.assign(d.style, { left: x0 / vp.width * 100 + '%', top: y0 / vp.height * 100 + '%', width: (x1 - x0) / vp.width * 100 + '%', height: (y1 - y0) / vp.height * 100 + '%' }); pg.appendChild(d);
    selShow(d.getBoundingClientRect(), { text, para: '', page: n });
    return true;
  }
  return false;
}
let lpT = 0, lpAt = null, lpFired = 0;
$('content').addEventListener('pointerdown', (e) => {
  clearTimeout(lpT); lpAt = null;
  if (!doc || editing || e.button > 0 || !isBookMode() || (e.pointerType === 'mouse' && !e.isPrimary)) return;
  if (e.target.closest('button,input,select,a,img,.partnav')) return;
  if (SEL && !e.target.closest('#selBar')) { selClear(); lpFired = Date.now(); return; } // касание мимо — просто убрать выделение
  lpAt = { x: e.clientX, y: e.clientY, st: scroller()?.scrollTop };
  lpT = setTimeout(() => { if (!lpAt) return; const p = lpAt; lpAt = null; longPressAt(p.x, p.y).then((ok) => { if (ok) { lpFired = Date.now(); navigator.vibrate?.(15); } }).catch(() => {}); }, 550);
}, true);
$('content').addEventListener('pointermove', (e) => { if (lpAt && Math.hypot(e.clientX - lpAt.x, e.clientY - lpAt.y) > 10) { clearTimeout(lpT); lpAt = null; } }, true);
['pointerup', 'pointercancel'].forEach((ev) => $('content').addEventListener(ev, () => { clearTimeout(lpT); lpAt = null; }, true));
$('content').addEventListener('scroll', () => { clearTimeout(lpT); lpAt = null; }, true);
// в режиме чтения долгое нажатие — наше выделение, системное меню не нужно
$('content').addEventListener('contextmenu', (e) => { if (doc && isBookMode() && !editing) e.preventDefault(); }, true);

// ---------- оформление ----------
function readerSettings() {
  const box = $('sheetItems'); $('sheetTitle').textContent = 'Оформление чтения'; box.innerHTML = '';
  const row = (label, html) => { const d = document.createElement('div'); d.className = 'rs-row'; d.innerHTML = `<div class="rs-l">${label}</div><div class="rs-c">${html}</div>`; box.appendChild(d); return d; };
  uiThemeRow(box);
  row('Цвет страницы', Object.entries(THEMES).map(([k, t]) => `<button class="rs-theme${RP.theme === k ? ' on' : ''}" data-k="${k}" style="background:${t.bg};color:${t.fg}">${t.name}</button>`).join(''));
  row('Размер текста', `<button data-z="-1">A−</button><span class="rs-v">${Math.round(zoom * 100)}%</span><button data-z="1">A+</button>`);
  row('Шрифт', `<select data-s="font">${Object.entries(FONTS).map(([v, n]) => `<option value='${v}' ${RP.font === v ? 'selected' : ''}>${n}</option>`).join('')}</select>`);
  row('Межстрочный', `<select data-s="lh">${[[0, 'Как в книге'], [1.3, '1,3'], [1.5, '1,5'], [1.7, '1,7'], [2, '2,0']].map(([v, n]) => `<option value="${v}" ${+RP.lh === v ? 'selected' : ''}>${n}</option>`).join('')}</select>`);
  row('Поля', `<input type="range" min="0" max="60" value="${RP.margin}" data-r="margin">`);
  row('По ширине', `<label class="rs-sw"><input type="checkbox" data-c="justify" ${RP.justify ? 'checked' : ''}> выравнивать текст</label>`);
  row('Тёплый свет', `<input type="range" min="0" max="0.45" step="0.01" value="${RP.warm}" data-r="warm"><small>меньше синего, легче глазам</small>`);
  row('Затемнение', `<input type="range" min="0" max="0.7" step="0.01" value="${RP.dim}" data-r="dim">`);
  { const d = document.createElement('div'); d.className = 'ts-btns'; d.innerHTML = '<button id="rsVoice">🔊 Голос и чтение вслух…</button>'; box.appendChild(d); d.querySelector('button').onclick = () => ttsSettings().catch(fail); }
  box.querySelectorAll('.rs-theme').forEach((b) => (b.onclick = () => { RP.theme = b.dataset.k; saveRP(); applyReader(); box.querySelectorAll('.rs-theme').forEach((x) => x.classList.toggle('on', x === b)); }));
  box.querySelectorAll('[data-z]').forEach((b) => (b.onclick = () => { (+b.dataset.z > 0 ? $('zoomIn') : $('zoomOut')).click(); box.querySelector('.rs-v').textContent = Math.round(zoom * 100) + '%'; }));
  box.querySelectorAll('[data-s]').forEach((s) => (s.onchange = () => { RP[s.dataset.s] = s.dataset.s === 'lh' ? +s.value : s.value; saveRP(); applyReader(); }));
  box.querySelectorAll('[data-r]').forEach((s) => (s.oninput = () => { RP[s.dataset.r] = +s.value; saveRP(); applyReader(); }));
  box.querySelectorAll('[data-c]').forEach((s) => (s.onchange = () => { RP[s.dataset.c] = s.checked; saveRP(); applyReader(); }));
  $('sheet').classList.remove('hidden');
}

// ---------- оглавление ----------
// оглавление: главы книги, страницы PDF или части текста — на весь экран, как в @Voice
async function tocItems() {
  const items = []; // {label, lvl, at (число для сравнения с текущим местом), go}
  if (doc.type === 'rich' && doc.pages) {
    const bl = readerBlocks(); const idx = new Map(bl.map((b, i) => [b, i]));
    for (const a of doc.pages.querySelectorAll('section.docx > article')) {
      for (const h of a.querySelectorAll('h1,h2,h3,p[class*="docx_heading"],p[class*="docx_title"]')) {
        const m = h.tagName[0] === 'H' ? +h.tagName[1] : /title/.test(h.className) ? 1 : +(h.className.match(/docx_heading(\d)/) || [0, 3])[1];
        const t = h.textContent.trim(); if (t && m <= 3) items.push({ label: t.slice(0, 120), lvl: m - 1, at: idx.get(h) ?? idx.get(h.closest(RB)) ?? 0, go: () => h.scrollIntoView({ block: 'start' }) });
      }
    }
    if (!items.length && bl.length) { // без глав — части по ~5%
      const step = Math.max(1, Math.ceil(bl.length / 20));
      for (let i = 0; i < bl.length; i += step) { const b = bl[i]; items.push({ label: `Часть ${items.length + 1}: ${(b.textContent || '').trim().slice(0, 70) || '…'}`, lvl: 0, at: i, go: () => b.scrollIntoView({ block: 'start' }) }); }
    }
  } else if (doc.type === 'pdf') {
    const ol = await doc.pdf.getOutline().catch(() => null);
    const walk = async (arr, lvl) => {
      for (const o of arr || []) {
        let page = null;
        try { const dest = typeof o.dest === 'string' ? await doc.pdf.getDestination(o.dest) : o.dest; if (dest) page = await doc.pdf.getPageIndex(dest[0]); } catch (e) { /* */ }
        items.push({ label: o.title, lvl, hint: page != null ? `стр. ${page + 1}` : '', at: page ?? 0, go: () => page != null && restorePos({ page }) });
        if (lvl < 2) await walk(o.items, lvl + 1);
      }
    };
    await walk(ol, 0);
    if (!items.length) for (let i = 0; i < doc.pdf.numPages; i++) items.push({ label: `Страница ${i + 1}`, lvl: 0, at: i, go: () => restorePos({ page: i }) });
  } else if (doc.type === 'txt') {
    let off = 0;
    for (const l of doc.text.split('\n')) {
      const o = off; off += l.length + 1;
      if (/^\s*(глава|chapter|часть|part|пролог|эпилог|prologue|epilogue|bob|qism)(?=[\s.:\d]|$)/i.test(l) && l.trim().length < 80) items.push({ label: l.trim(), lvl: 0, at: o, go: () => txtScrollTo(o) });
    }
    if (!items.length && doc.parts) doc.parts.forEach((p, k) => items.push({ label: `Часть ${k + 1}: ${doc.text.slice(p.s, p.s + 70).trim().replace(/\s+/g, ' ')}…`, lvl: 0, at: p.s, go: () => showPart(k, 'top') }));
  }
  return items;
}
async function readerToc() {
  const items = await tocItems();
  if (!items.length) return toast('В этом файле нет оглавления');
  const pos = getPos() || {};
  const cur = doc.type === 'pdf' ? (pos.page ?? 0) : doc.type === 'txt' ? (pos.off ?? 0) : (pos.idx ?? 0);
  let active = 0; items.forEach((it, i) => { if (it.at <= cur) active = i; });
  const scr = $('tocScreen'); const list = $('tocList'); list.innerHTML = '';
  $('tocTitle').textContent = doc.meta?.title || doc.base;
  items.forEach((it, i) => {
    const b = document.createElement('button'); b.className = 'toc-row' + (i === active ? ' on' : ''); b.style.paddingLeft = 16 + it.lvl * 18 + 'px';
    b.innerHTML = `<span>${esc(it.label)}</span>${it.hint ? `<small>${esc(it.hint)}</small>` : ''}`;
    b.onclick = () => { closeToc(); it.go(); trackPos(); };
    list.appendChild(b);
  });
  scr.classList.remove('hidden');
  list.children[active]?.scrollIntoView({ block: 'center' });
}
function closeToc() { $('tocScreen').classList.add('hidden'); }
$('tocClose').onclick = closeToc;
$('tocBtn').onclick = () => readerToc().catch(fail);

// ---------- «Открыть»: выбор файла в той же папке, откуда взят текущий ----------
const FileSaverP = isNative ? registerPlugin('FileSaver') : null;
async function pickAndOpen(initialUri) {
  if (!FileSaverP) return $('fileInput').click();
  if (dirty && doc && !confirm('Есть несохранённые изменения. Открыть другой файл без сохранения?')) return;
  try {
    const r = await FileSaverP.pickFile({ initialUri: initialUri || localStorage.getItem('lopro.lastUri') || '' });
    if (!r || r.cancelled || !r.path) return;
    busy(true, 'Открываю файл…');
    const blob = await (await fetch(Capacitor.convertFileSrc(r.path))).blob();
    try { localStorage.setItem('lopro.lastUri', r.uri || ''); } catch (e) { /* */ }
    if (doc) { savePos(); stopAuto(); stopTts(); }
    stack.length = 0;
    await openFile(new File([blob], r.name || 'Документ'), { uri: r.uri });
  } catch (e) { fail(e); }
}
// ---------- встроенный проводник (как в @Voice): папки телефона, файл открывается прямо оттуда ----------
const FB = isNative ? registerPlugin('FileBrowser') : null;
let fbPath = '', fbRoot = '/storage/emulated/0', fbSort = localStorage.getItem('lopro.fbSort') || 'name';
const dirOfPath = (p) => (p && p.includes('/') ? p.slice(0, p.lastIndexOf('/')) : '');
async function fbAccess(ask) {
  const r = await FB.hasAccess(); fbRoot = r.root || fbRoot; if (r.granted || !ask) return r.granted;
  const ok = await new Promise((res) => sheetMenu('Нужен доступ к файлам', [
    { icon: '📂', label: 'Разрешить доступ к файлам', hint: 'чтобы открывать книги и документы прямо из папок телефона', fn: () => res(true) },
    { icon: '✕', label: 'Не сейчас', hint: 'будет системный выбор файла', fn: () => res(false) },
  ]));
  if (!ok) return false;
  toast('Включите «Lo Pro Документ» в списке и вернитесь назад');
  const g = await FB.requestAccess().catch(() => ({ granted: false }));
  return !!g.granted || (await FB.hasAccess()).granted;
}
async function openBrowser(startDir) {
  if (!FB) return $('fileInput').click();
  if (!(await fbAccess(true))) return pickAndOpen(doc?.srcUri);
  $('fbScreen').classList.remove('hidden');
  await fbShow(startDir || localStorage.getItem('lopro.lastDir') || fbRoot + '/Download');
}
async function fbShow(path) {
  let r;
  try { r = await FB.list({ path }); } catch (e) { if (path !== fbRoot) return fbShow(fbRoot); return toast('Не удалось открыть папку: ' + e.message); }
  fbPath = r.path; $('fbWhere').textContent = 'Место: ' + r.path; $('fbUp').disabled = !r.parent || r.path === fbRoot;
  const known = (n) => !!EXT[extOf(n)];
  const items = r.items.filter((x) => x.dir || known(x.name));
  items.sort((a, b) => (b.dir - a.dir) || (fbSort === 'date' ? b.time - a.time : a.name.localeCompare(b.name, 'ru', { numeric: true })));
  const list = $('fbList'); list.innerHTML = items.length ? '' : '<div class="fb-empty">Здесь нет документов и книг</div>';
  const cur = doc?.srcPath || '';
  for (const it of items) {
    const b = document.createElement('button'); const full = r.path + '/' + it.name;
    b.className = 'fb-row' + (full === cur ? ' on' : '');
    b.innerHTML = `<span class="ic">${it.dir ? '📁' : ICON[(EXT[extOf(it.name)] || [])[0]] || '📄'}</span><span class="fn"><b>${esc(it.name)}</b>${it.dir ? '' : `<small>${fmtSize(it.size)}  ·  ${new Date(it.time).toLocaleDateString('ru-RU', { day: 'numeric', month: 'short', year: 'numeric' })}  ${new Date(it.time).toLocaleTimeString('ru-RU', { hour: '2-digit', minute: '2-digit' })}</small>`}</span>`;
    b.onclick = () => (it.dir ? fbShow(full) : fbOpen(full, it.name));
    list.appendChild(b);
  }
  list.scrollTop = 0; list.querySelector('.on')?.scrollIntoView({ block: 'center' });
}
async function fbOpen(path, name) {
  if (dirty && doc && !confirm('Есть несохранённые изменения. Открыть другой файл без сохранения?')) return;
  try {
    busy(true, 'Открываю файл…');
    const blob = await (await fetch(Capacitor.convertFileSrc(path).replace(/#/g, '%23').replace(/\?/g, '%3F'))).blob();
    try { localStorage.setItem('lopro.lastDir', dirOfPath(path)); } catch (e) { /* */ }
    $('fbScreen').classList.add('hidden');
    if (doc) { savePos(); stopAuto(); stopTts(); }
    stack.length = 0;
    await openFile(new File([blob], name), { path });
  } catch (e) { fail(e); }
}
function closeBrowser() { $('fbScreen').classList.add('hidden'); }
$('fbClose').onclick = closeBrowser;
$('fbUp').onclick = () => fbShow(dirOfPath(fbPath) || fbRoot);
$('fbHome').onclick = () => fbShow(fbRoot);
$('fbSys').onclick = () => { closeBrowser(); pickAndOpen(doc?.srcUri); };
$('fbSortBtn').onclick = () => { fbSort = fbSort === 'name' ? 'date' : 'name'; localStorage.setItem('lopro.fbSort', fbSort); toast(fbSort === 'name' ? 'По имени' : 'Сначала новые'); fbShow(fbPath); };
document.querySelectorAll('#fbQuick [data-p]').forEach((b) => (b.onclick = () => fbShow(fbRoot + '/' + b.dataset.p)));
$('openBtn').onclick = async () => {
  let dir = dirOfPath(doc?.srcPath);
  if (!dir && doc?.srcUri && FB) { try { const r = await FB.pathFromUri({ uri: doc.srcUri }); if (r?.path) { doc.srcPath = r.path; dir = dirOfPath(r.path); } } catch (e) { /* */ } }
  openBrowser(dir);
};
if (isNative) document.querySelector('label.big-btn:has(#fileInput)')?.addEventListener('click', (e) => { e.preventDefault(); openBrowser(); });
// первый запуск: спросить доступ к файлам
if (FB && !localStorage.getItem('lopro.askedFiles')) setTimeout(async () => {
  try { localStorage.setItem('lopro.askedFiles', '1'); if (!(await FB.hasAccess()).granted) await fbAccess(true); } catch (e) { /* */ }
}, 1200);

// ---------- закладки ----------
async function readerBookmarks(delMode) {
  const m = doc.libId ? await library.getMeta(doc.libId) : null;
  const bms = m?.bookmarks || doc.bookmarks || [];
  const items = [];
  if (!delMode) items.push({ icon: '➕', label: 'Добавить закладку здесь', fn: async () => {
    const pos = getPos(); if (!pos) return;
    const label = pos.text || (doc.type === 'pdf' ? `Страница ${(pos.page || 0) + 1}` : `${Math.round(pos.frac * 100)}%`);
    bms.push({ pos, label, at: Date.now() }); doc.bookmarks = bms;
    if (doc.libId) await library.update(doc.libId, { bookmarks: bms });
    toast('Закладка добавлена');
  } });
  bms.forEach((b, i) => items.push({ icon: delMode ? '🗑️' : '🔖', label: b.label, hint: `${Math.round((b.pos.frac || 0) * 100)}% · ${new Date(b.at).toLocaleDateString('ru-RU')}`,
    fn: async () => { if (delMode) { bms.splice(i, 1); doc.bookmarks = bms; if (doc.libId) await library.update(doc.libId, { bookmarks: bms }); toast('Закладка удалена'); } else restorePos(b.pos); } }));
  if (!delMode && bms.length) items.push({ icon: '🗑️', label: 'Удалить закладку…', fn: () => readerBookmarks(true) });
  sheetMenu(delMode ? 'Какую закладку удалить?' : 'Закладки', items);
}

// ---------- автопрокрутка ----------
let autoRAF = null, autoLast = 0, autoAcc = 0;
function autoStep(t) {
  const sc = scroller(); if (!sc || !autoRAF) return;
  const dt = autoLast ? (t - autoLast) / 1000 : 0; autoLast = t;
  autoAcc += RP.speed * dt; const px = Math.floor(autoAcc); if (px >= 1) { sc.scrollTop += px; autoAcc -= px; }
  if (sc.scrollTop >= sc.scrollHeight - sc.clientHeight - 1) { if (doc.type === 'txt' && doc.parts && doc.part < doc.parts.length - 1) showPart(doc.part + 1, 'top'); else return stopAuto(); }
  autoRAF = requestAnimationFrame(autoStep);
}
function startAuto() { stopTts(); autoLast = 0; autoAcc = 0; autoRAF = requestAnimationFrame(autoStep); $('autobar').classList.remove('hidden'); $('autoSpeed').textContent = RP.speed; }
function stopAuto() { if (autoRAF) cancelAnimationFrame(autoRAF); autoRAF = null; $('autobar').classList.add('hidden'); }
$('autoStop').onclick = stopAuto;
$('autoSlow').onclick = () => { RP.speed = Math.max(5, Math.round(RP.speed / 1.25)); saveRP(); $('autoSpeed').textContent = RP.speed; };
$('autoFast').onclick = () => { RP.speed = Math.min(400, Math.round(RP.speed * 1.25)); saveRP(); $('autoSpeed').textContent = RP.speed; };

// ---------- чтение вслух (любой синтезатор речи телефона: Google TTS, Samsung, RHVoice…) ----------
const Speech = isNative ? registerPlugin('Speech') : null;
RP = Object.assign({ ttsEngine: '', ttsVoices: {}, ttsNet: false, pitch: 1.05, ttsLang: 'auto', ttsSleep: 0, ttsDict: '' }, RP);
let ttsOn = false, ttsJump = null, ttsReady = null, ttsSleepTimer = null, ttsInfo = null;
async function ttsInit() {
  if (!Speech) return null;
  if (!ttsReady) ttsReady = Speech.init({ engine: RP.ttsEngine || '' }).then((r) => (ttsInfo = r)).catch((e) => { ttsReady = null; throw e; });
  return ttsReady;
}
function webVoices() {
  if (!('speechSynthesis' in window)) return [];
  return speechSynthesis.getVoices().map((v) => ({ name: v.voiceURI, lang: v.lang, language: (v.lang || '').split('-')[0].toLowerCase(), label: v.lang, network: !v.localService, quality: 300, notInstalled: false }));
}
async function ttsVoices() {
  if (Speech) { await ttsInit(); return (await Speech.getVoices()).voices || []; }
  let v = webVoices();
  if (!v.length && 'speechSynthesis' in window) { await new Promise((r) => { speechSynthesis.onvoiceschanged = r; setTimeout(r, 1200); }); v = webVoices(); }
  return v;
}
const LANG_RU = { ru: 'Русский', en: 'Английский', uz: 'Узбекский', kk: 'Казахский', ky: 'Киргизский', tg: 'Таджикский', tr: 'Турецкий', de: 'Немецкий', fr: 'Французский', es: 'Испанский', it: 'Итальянский', uk: 'Украинский', ar: 'Арабский', zh: 'Китайский', ja: 'Японский', ko: 'Корейский' };
function detectLang(t) {
  if (/[ўқғҳ]/i.test(t)) return 'uz';
  if (/[а-яё]/i.test(t)) return 'ru';
  if (/\b(va|bilan|uchun|emas|ham|bu|bo['ʻ‘’]lib|qilib)\b/i.test(t) && /(o['ʻ‘’]|g['ʻ‘’]|q)/i.test(t)) return 'uz';
  return 'en';
}
// «Произношение»: обычные строки «слово = как читать» и регулярные выражения «/шаблон/флаги = замена» ($1 или \1)
let dictCache = { src: null, rules: [] };
function parseDict(src) {
  const rules = [];
  (src || '').split('\n').forEach((line, n) => {
    if (!line.trim() || /^\s*(#|\/\/)/.test(line)) return; // пустые строки и комментарии
    const rx = line.match(/^\s*\/(.+)\/([a-z]*)\s*=\s?(.*?)\s*$/);
    if (rx) {
      try {
        const flags = [...new Set((rx[2] + 'gu').split(''))].join('');
        const re = new RegExp(rx[1], flags);
        if (re.test('')) { rules.push({ line: n + 1, err: 'шаблон находит пустую строку' }); return; }
        rules.push({ re, rep: rx[3].replace(/\\(\d)/g, '$$$1'), line: n + 1 });
      } catch (e) { rules.push({ line: n + 1, err: e.message.replace(/^Invalid regular expression: /, '') }); }
      return;
    }
    const m = line.match(/^\s*(.+?)\s*=\s*(.*?)\s*$/); if (!m || !m[1]) { rules.push({ line: n + 1, err: 'нет знака «=»' }); return; }
    rules.push({ re: new RegExp(`(?<![\\p{L}\\d])${m[1].replace(/[.*+?^${}()|[\]\\]/g, '\\$&')}(?![\\p{L}\\d])`, 'giu'), rep: m[2].replace(/\$/g, '$$$$'), line: n + 1 });
  });
  return rules;
}
function applyDict(t) {
  if (dictCache.src !== RP.ttsDict) dictCache = { src: RP.ttsDict, rules: parseDict(RP.ttsDict) };
  for (const r of dictCache.rules) if (r.re) { r.re.lastIndex = 0; try { t = t.replace(r.re, r.rep); } catch (e) { /* */ } }
  return t;
}
async function speak(text) {
  const lang = RP.ttsLang === 'auto' ? detectLang(text) : RP.ttsLang;
  const voice = RP.ttsVoices[lang] || '';
  text = applyDict(text);
  if (Speech) {
    await ttsInit();
    try { return await Speech.speak({ text, lang, voice, rate: RP.rate, pitch: RP.pitch, id: 'u' + Date.now() + Math.random() }); }
    catch (e) { if (/NO_LANG/.test(e.message)) throw new Error(`нет голоса для языка «${LANG_RU[lang] || lang}». Откройте «⚙ Голос» → «Добавить язык/голос»`); throw e; }
  }
  if (!('speechSynthesis' in window)) throw new Error('чтение вслух не поддерживается на этом устройстве');
  await new Promise((res, rej) => {
    const u = new SpeechSynthesisUtterance(text); u.lang = lang; u.rate = RP.rate; u.pitch = RP.pitch;
    const v = speechSynthesis.getVoices().find((x) => x.voiceURI === voice); if (v) u.voice = v;
    u.onend = res; u.onerror = (e) => (e.error === 'interrupted' || e.error === 'canceled' ? res() : rej(new Error(e.error)));
    speechSynthesis.speak(u);
  });
}
async function haltSpeech() { try { if (Speech) await Speech.stop(); else if ('speechSynthesis' in window) speechSynthesis.cancel(); } catch (e) { /* */ } }
// --- список абзацев для чтения и разбивка на предложения ---
// обложка для уведомления и экрана блокировки (как в @Voice): обложка книги, первая картинка или первая страница PDF
let artSent = null;
async function ttsArt() {
  if (doc.art !== undefined) return doc.art;
  doc.art = null;
  let src = doc.meta?.cover || null, canvas = null;
  if (!src && doc.type === 'rich' && doc.pages) src = doc.pages.querySelector('img[src]')?.src || null;
  if (!src && doc.type === 'pdf' && doc.pdf) {
    const pg = await doc.pdf.getPage(1); const v0 = pg.getViewport({ scale: 1 }); const vp = pg.getViewport({ scale: Math.min(2, 480 / Math.max(v0.width, v0.height)) });
    canvas = document.createElement('canvas'); canvas.width = Math.round(vp.width); canvas.height = Math.round(vp.height);
    const cx = canvas.getContext('2d'); cx.fillStyle = '#fff'; cx.fillRect(0, 0, canvas.width, canvas.height);
    await pg.render({ canvasContext: cx, viewport: vp }).promise;
  }
  if (!src && !canvas) return null;
  if (!canvas) {
    const img = new Image(); img.decoding = 'async'; img.src = src;
    await img.decode();
    const k = Math.min(1, 512 / Math.max(img.naturalWidth, img.naturalHeight)); if (!img.naturalWidth) return null;
    canvas = document.createElement('canvas'); canvas.width = Math.max(1, Math.round(img.naturalWidth * k)); canvas.height = Math.max(1, Math.round(img.naturalHeight * k));
    const cx = canvas.getContext('2d'); cx.fillStyle = '#fff'; cx.fillRect(0, 0, canvas.width, canvas.height); cx.drawImage(img, 0, 0, canvas.width, canvas.height);
  }
  doc.art = canvas.toDataURL('image/jpeg', 0.85).split(',')[1] || null;
  return doc.art;
}
if (window.__loproDebug) window.__loproArt = () => { if (doc) delete doc.art; return ttsArt(); };
function ttsBuildList() {
  if (doc.type === 'rich') return readerBlocks().filter((b) => b.tagName !== 'IMG' && b.tagName !== 'TR' && b.textContent.trim()).map((el) => ({ el, text: el.textContent }));
  if (doc.type === 'txt') { const out = []; let off = 0; for (const line of doc.text.split('\n')) { if (line.trim()) out.push({ text: line, off }); off += line.length + 1; } return out; }
  if (doc.type === 'pdf') { const c = []; for (let i = 1; i <= doc.pdf.numPages; i++) c.push({ page: i }); return c; }
  return [];
}
function splitSentences(text) {
  const out = []; const re = /[^.!?…\n]+(?:[.!?…]+["»”’)\]]*|\n|$)/g; let m;
  while ((m = re.exec(text))) {
    if (!m[0]) { re.lastIndex++; continue; }
    const s = m.index, e = m.index + m[0].length;
    if (!m[0].trim()) continue;
    const prev = out[out.length - 1];
    if (prev && (prev.e - prev.s < 14 || m[0].trim().length < 4) && e - prev.s < 600) prev.e = e; else out.push({ s, e });
  }
  return out.map((x) => ({ ...x, t: text.slice(x.s, x.e).trim() })).filter((x) => x.t);
}
function ttsStartIndex() { // первый абзац на экране
  const top = scroller().getBoundingClientRect().top + 4;
  if (doc.type === 'rich') { const i = ttsList.findIndex((c) => c.el.getBoundingClientRect().bottom > top); return Math.max(0, i); }
  if (doc.type === 'txt') { const pos = getPos()?.off || 0; const i = ttsList.findIndex((c) => c.off + c.text.length >= pos); return Math.max(0, i); }
  if (doc.type === 'pdf') return Math.max(0, getPos()?.page || 0);
  return 0;
}
// подсветка читаемого предложения
const hlOK = typeof Highlight !== 'undefined' && CSS.highlights;
// следовать ли за читаемой строкой: не мешаем, если человек сам листает, уменьшил масштаб или включил «Листать свободно»
// масштаб, при котором начали слушать, — «свой»: на нём текст всегда идёт за чтением.
// Изменили масштаб (щипком или −/+) — можно смотреть другие места, чтение не перекидывает назад.
let ttsZoom = null;
function ttsCanFollow() { return RP.ttsFollow !== false && (ttsZoom == null || Math.abs(zoom - ttsZoom) < 0.005); }
// прокрутка к месту: в больших книгах главы рисуются по мере прокрутки, поэтому проверяем ещё раз и докручиваем
let ttsNoMove = 0; // после касания «читать отсюда» строка уже на экране — не двигаем текст
function ttsScrollTo(getRect) {
  const sc = scroller(); if (!sc) return; let tries = 0;
  const step = () => {
    const rb = getRect(); if (!rb || (!rb.width && !rb.height)) return;
    const cb = sc.getBoundingClientRect();
    if (Date.now() < ttsNoMove && rb.bottom > cb.top && rb.top < cb.bottom) return;
    if (rb.top >= cb.top + 40 && rb.bottom <= cb.bottom - 40) return;
    const far = Math.abs(rb.top - cb.top) > cb.height * 1.5;
    // далеко — прыгаем сразу и докручиваем в следующих кадрах (незаметно, без «моргания»); близко — плавно
    sc.scrollBy({ top: rb.top - cb.top - cb.height / 3, behavior: far || tries ? 'auto' : 'smooth' });
    if (tries++ < 4) { if (far || tries > 1) requestAnimationFrame(() => requestAnimationFrame(step)); else setTimeout(step, 450); }
  };
  step();
}
function ttsJumpBtn(rect) { // кнопка «к месту чтения», когда читаемая строка за экраном
  const b = $('ttsJump'); if (!b) return;
  let off = false;
  if (rect && ttsPanel) { const cb = scroller()?.getBoundingClientRect(); off = !!cb && (rect.bottom < cb.top || rect.top > cb.bottom); }
  b.classList.toggle('hidden', !off);
}
// В режиме чтения TXT виден текст прозрачной копии (а поле ввода под ней только прокручивается):
// так подсветка, выделение и «читать отсюда» всегда совпадают с тем, что на экране
function txtShow() {
  const c = $('content'); const on = doc?.type === 'txt' && !editing && !!c.querySelector('textarea.txt');
  if (on) { const m = txtMirror(); c.classList.toggle('txtshow', !!m); } else c.classList.remove('txtshow');
}
addEventListener('resize', () => requestAnimationFrame(txtShow));
// TXT показывается в поле ввода — поверх него кладём прозрачную копию текста и подсвечиваем в ней
function txtMirror() {
  const ta = scroller(); if (!ta || ta.tagName !== 'TEXTAREA') return null;
  let m = $('content').querySelector('.txtmirror');
  const cs = getComputedStyle(ta);
  const key = [ta.dataset.part, ta.value.length, ta.clientWidth, cs.fontSize, cs.lineHeight, cs.fontFamily, cs.paddingLeft, cs.paddingRight, cs.paddingBottom, cs.textAlign, cs.letterSpacing, cs.wordSpacing, cs.fontWeight, cs.color].join('|');
  if (!m) { m = document.createElement('div'); m.className = 'txtmirror'; m.setAttribute('aria-hidden', 'true'); $('content').appendChild(m); ta.addEventListener('scroll', () => { const mm = $('content').querySelector('.txtmirror'); if (mm) mm.scrollTop = ta.scrollTop; }, { passive: true }); }
  if (m.dataset.key !== key) {
    for (const k of ['fontFamily', 'fontSize', 'fontWeight', 'fontStyle', 'fontStretch', 'fontVariant', 'fontKerning', 'fontFeatureSettings', 'fontVariantLigatures', 'textRendering', 'lineHeight', 'letterSpacing', 'wordSpacing', 'textAlign', 'textAlignLast', 'textJustify', 'textIndent', 'textTransform', 'tabSize', 'hyphens', 'webkitHyphens', 'paddingTop', 'paddingRight', 'paddingBottom', 'paddingLeft', 'whiteSpace', 'overflowWrap', 'wordBreak', 'lineBreak']) { try { m.style[k] = cs[k]; } catch (e) { /* */ } }
    m.textContent = ta.value; m.dataset.key = key; m.style.color = cs.color;
    m.style.paddingBottom = (parseFloat(cs.paddingBottom) || 0) + 80 + 'px'; // запас, чтобы в самом конце прокрутка не упиралась раньше поля
  }
  // позиция по реальным координатам на экране (offsetTop считается от другого родителя и на телефоне давал сдвиг вниз-вправо)
  const tr = ta.getBoundingClientRect(), op = m.offsetParent || document.body, orc = op.getBoundingClientRect();
  Object.assign(m.style, { top: tr.top - orc.top + op.scrollTop - op.clientTop + ta.clientTop + 'px', left: tr.left - orc.left + op.scrollLeft - op.clientLeft + ta.clientLeft + 'px', width: ta.clientWidth + 'px', height: ta.clientHeight + 'px' });
  m.scrollTop = ta.scrollTop;
  return m;
}
function ttsHighlight(ch, sent, force) {
  const follow = force || ttsCanFollow();
  document.querySelectorAll('.tts-cur').forEach((x) => x !== ch.el && x.classList.remove('tts-cur'));
  if (hlOK) CSS.highlights.delete('tts');
  if (ch.el) {
    ch.el.classList.add('tts-cur');
    if (hlOK && sent) {
      try {
        const tw = document.createTreeWalker(ch.el, NodeFilter.SHOW_TEXT); let n, pos = 0; const r = document.createRange(); let started = false;
        while ((n = tw.nextNode())) {
          const len = n.textContent.length;
          if (!started && sent.s < pos + len) { r.setStart(n, Math.max(0, sent.s - pos)); started = true; }
          if (started && sent.e <= pos + len) { r.setEnd(n, Math.max(0, sent.e - pos)); break; }
          pos += len;
        }
        if (started) { CSS.highlights.set('tts', new Highlight(r)); if (follow) ttsScrollTo(() => r.getBoundingClientRect()); ttsJumpBtn(r.getBoundingClientRect()); return; }
      } catch (e) { /* */ }
    }
    if (follow) ttsScrollTo(() => ch.el.getBoundingClientRect());
    ttsJumpBtn(ch.el.getBoundingClientRect());
  } else if (ch.off != null) {
    const g = ch.off + (sent?.s || 0), ge = ch.off + (sent?.e ?? ch.text.length);
    if (txtPart(g) !== doc.part) { if (!follow) return ttsJumpBtn({ top: -1e9, bottom: -1e9 }); showPart(txtPart(g), 'keep'); }
    const m = txtMirror(); const p = doc.parts[doc.part];
    if (!m || !m.firstChild) { if (follow) txtScrollTo(g, 'third'); return; }
    try {
      const r = document.createRange(); const len = m.firstChild.length;
      r.setStart(m.firstChild, Math.min(len, Math.max(0, g - p.s))); r.setEnd(m.firstChild, Math.min(len, Math.max(0, ge - p.s)));
      if (hlOK) CSS.highlights.set('tts', new Highlight(r));
      const rb = r.getBoundingClientRect(), mb = m.getBoundingClientRect(), ta = scroller();
      if (follow && Date.now() < ttsNoMove && rb.bottom > mb.top && rb.top < mb.bottom) { /* уже видно */ } else if (follow && (rb.top < mb.top + 30 || rb.bottom > mb.bottom - 30)) { ta.scrollTop += rb.top - mb.top - ta.clientHeight / 3; m.scrollTop = ta.scrollTop; }
      ttsJumpBtn(r.getBoundingClientRect());
    } catch (e) { if (follow) txtScrollTo(g, 'third'); }
  } else if (ch.page) {
    const p = $('content').querySelectorAll('.pdfpages .page')[ch.page - 1];
    document.querySelectorAll('.tts-pdfhl').forEach((x) => x.remove());
    if (!p) return;
    const hits = sent && ch.items ? ch.items.filter((it) => it.e > sent.s && it.s < sent.e && it.w > 0) : [];
    for (const it of hits) { const d = document.createElement('div'); d.className = 'tts-pdfhl'; Object.assign(d.style, { left: it.x * 100 + '%', top: it.y * 100 + '%', width: it.w * 100 + '%', height: it.h * 100 + '%' }); p.appendChild(d); }
    const first = p.querySelector('.tts-pdfhl'); const tgt = first || p;
    if (follow) { const cb = scroller().getBoundingClientRect(), r = tgt.getBoundingClientRect(); if (r.top < cb.top + 40 || r.bottom > cb.bottom - 40) { if (first) ttsScrollTo(() => first.getBoundingClientRect()); else restorePos({ page: ch.page - 1 }); } }
    ttsJumpBtn(tgt.getBoundingClientRect());
  }
}
function ttsClearHl() { $('ttsJump')?.classList.add('hidden'); document.querySelectorAll('.tts-pdfhl').forEach((x) => x.remove()); document.querySelectorAll('.tts-cur').forEach((x) => x.classList.remove('tts-cur')); if (hlOK) CSS.highlights.delete('tts'); }

// --- состояние и цикл чтения ---
let ttsDoc = null, ttsList = [], ttsI = 0, ttsS = 0, ttsRun = 0, ttsPanel = false;
async function ttsLoad(ch) {
  if (ch.sents) return ch.sents;
  let text = ch.text;
  if (ch.page) {
    const pg = await doc.pdf.getPage(ch.page); const tc = await pg.getTextContent(); const vp = pg.getViewport({ scale: 1 });
    text = ''; ch.items = [];
    for (const it of tc.items) { // запоминаем, где на странице лежит каждый кусок текста
      if (it.str == null) continue;
      const t = pdfjsLib.Util.transform(vp.transform, it.transform); const fh = Math.hypot(t[2], t[3]) || 10;
      const start = text.length; text += it.str;
      ch.items.push({ s: start, e: text.length, x: t[4] / vp.width, y: (t[5] - fh) / vp.height, w: (it.width * (vp.scale || 1)) / vp.width, h: (fh * 1.2) / vp.height });
      text += it.hasEOL ? '\n' : (it.str && !/\s$/.test(it.str) ? ' ' : '');
    }
    if (text.replace(/\s/g, '').length < 3) { // страница-картинка (скан) — распознаём текст, как в @Voice
      $('tpStatus').textContent = `Распознаю текст на странице ${ch.page}…`;
      text = (await ocrImage(await pdfPageCanvas(ch.page), '', true)).replace(/-\n(?=\p{Ll})/gu, '').replace(/([^.!?…:\n])\n(?!\n)/g, '$1 ');
    }
  }
  // в PDF перенос строки — не конец предложения; слово с переносом «заме-/ти» склеиваем (длина текста не меняется)
  if (ch.page) text = (text || '').replace(/-\n(?=\p{Ll})/gu, '\u200b\u200b').replace(/\n(?!\s*\n)/g, ' ');
  ch.sents = splitSentences(text || '');
  return ch.sents;
}
// ---------- движок чтения: очередь фраз с паузами и повторами ----------
// На телефоне очередь читает фоновая служба (уведомление, экран блокировки, наушники);
// в браузере — тот же порядок через голоса браузера.
RP = Object.assign({ pSent: 0, pPara: 100, pChap: 0, repDoc: false, repSentOn: false, repSent: 2, repParaOn: false, repPara: 2, skipNotes: true, ttsHl: true, ttsFollow: true, ttsRateMode: 'global', ttsRates: {}, ttsMix: false }, RP);
const RA = isNative ? registerPlugin('ReadAloud') : null;
let ttsMeta = [], ttsNext = null, ttsDirty = true, ttsBuilding = false, ttsChars = [];
const docLang = () => (RP.ttsLang !== 'auto' ? RP.ttsLang : detectLang((ttsList[ttsI]?.text || $('content').textContent || '').slice(0, 2000)));
function rateFor(lang) { if (RP.ttsRateMode === 'lang' && RP.ttsRates[lang]) return RP.ttsRates[lang]; return { rate: RP.rate, pitch: RP.pitch }; }
function noteRanges(el) { // номера сносок внутри абзаца (не читаем)
  const out = []; const notes = el.querySelectorAll('sup, a[href^="#"]'); if (!notes.length) return out;
  const tw = document.createTreeWalker(el, NodeFilter.SHOW_TEXT); const pos = new Map(); let p = 0, n;
  while ((n = tw.nextNode())) { pos.set(n, p); p += n.textContent.length; }
  for (const x of notes) {
    const txt = x.textContent; if (!/^\s*[[({]?\s*(\d{1,4}|\*{1,3})\s*[\])}]?\s*$/.test(txt)) continue;
    const f = document.createTreeWalker(x, NodeFilter.SHOW_TEXT).nextNode(); if (!f || !pos.has(f)) continue;
    out.push([pos.get(f), pos.get(f) + txt.length]);
  }
  return out;
}
function spokenText(ch, sent) {
  let t = sent.t;
  if (RP.skipNotes) {
    if (ch.el) { ch.skip ??= noteRanges(ch.el); if (ch.skip.length) { let r = ''; for (let q = sent.s; q < sent.e; q++) if (!ch.skip.some(([a, b]) => q >= a && q < b)) r += ch.text[q]; t = r.trim(); } }
    t = t.replace(/\[\d{1,4}\]|\{\d{1,4}\}/g, '');
  }
  return applyDict(t.replace(/​/g, '')).slice(0, 3900);
}
const isHeading = (ch) => !!ch && ((ch.el && (/^H[1-6]$/.test(ch.el.tagName) || /docx_heading|docx_title/.test(ch.el.className))) || (ch.off != null && /^\s*(глава|chapter|часть|part|пролог|эпилог)(?=[\s.:\d]|$)/i.test(ch.text)));
async function ttsBatch(fromI, fromS, max = 400) {
  const items = [], meta = []; let i = fromI, s = fromS, pages = 0;
  try { if (ttsMapFor !== ttsList) ttsBuildMap(); } catch (e) { /* */ }
  const sub = (n) => { const m = ttsMap; if (!m || m.chapters < 2) return 'Lo Pro Документ'; return `${m.label} ${m.chap[n] + 1} из ${m.chapters}`; };
  while (i < ttsList.length && items.length < max) {
    const ch = ttsList[i]; const sents = await ttsLoad(ch); if (ch.page) pages++;
    if (s < 0) s = Math.max(0, sents.length - 1);
    const para = [];
    for (let j = s; j < sents.length; j++) {
      const t = spokenText(ch, sents[j]); if (!t.trim()) continue;
      const lang = RP.ttsLang === 'auto' ? detectLang(t) : RP.ttsLang; const { rate, pitch } = rateFor(lang);
      const last = j === sents.length - 1;
      const pause = last ? (isHeading(ttsList[i + 1]) || isHeading(ch) ? +RP.pChap || +RP.pPara : +RP.pPara) : +RP.pSent;
      const rs = RP.repSentOn ? Math.max(1, Math.min(20, +RP.repSent || 1)) : 1;
      for (let r = 0; r < rs; r++) para.push({ it: { t, lang, voice: RP.ttsVoices[lang] || '', rate, pitch, p: i, pause: r < rs - 1 ? Math.max(400, +RP.pSent) : pause, c: sents[j].t.length, sub: sub(i) }, m: { i, s: j } });
    }
    const rp = RP.repParaOn ? Math.max(1, Math.min(20, +RP.repPara || 1)) : 1;
    for (let r = 0; r < rp; r++) for (const x of para) { items.push({ ...x.it }); meta.push(x.m); }
    i++; s = 0;
    if (pages >= 3) break;
  }
  return { items, meta, next: { i } };
}
// события движка (одинаковые для телефона и браузера)
function onProgress(k) {
  const m = ttsMeta[k]; if (!m) return;
  const moved = m.i !== ttsI; ttsI = m.i; ttsS = m.s; const ch = ttsList[ttsI]; saveTtsPos(moved); ttsMeasure();
  if (ch?.sents && !document.hidden) ttsHlSoon();
  ttsStatus();
}
let ttsHlReq = 0, ttsHlHold = 0, ttsHlForce = false;
function ttsHlSoon(force) {
  if (force) ttsHlForce = true;
  if (ttsHlReq) return;
  ttsHlReq = requestAnimationFrame(() => {
    ttsHlReq = 0;
    if (Date.now() < ttsHlHold) { ttsHlReq = 0; setTimeout(() => ttsHlSoon(), ttsHlHold - Date.now() + 5); return; }
    const ch = ttsList[ttsI]; const f = ttsHlForce; ttsHlForce = false;
    if (ch?.sents && ttsPanel) { ttsHighlight(ch, ch.sents[ttsS], f); if (!RP.ttsHl) ttsClearHl(); }
  });
}
async function onNeedMore() {
  if (ttsBuilding || !ttsNext || ttsNext.i >= ttsList.length) return;
  ttsBuilding = true;
  try { const b = await ttsBatch(ttsNext.i, 0); ttsMeta.push(...b.meta); ttsNext = b.next; if (b.items.length) await ENG.append({ items: b.items }); } finally { ttsBuilding = false; }
}
function onEnded() {
  if (ttsBuilding || (ttsNext && ttsNext.i < ttsList.length)) return;
  if (RP.repDoc && ttsList.length) { ttsDirty = true; ttsGo(0, 0); return; }
  ttsOn = false; ENG.pause(); ttsUpdate(); toast('Дочитано до конца');
}
function onState(v) { if (v === 'stopped') { ttsOn = false; ttsDirty = true; } else ttsOn = v === 'playing'; ttsUpdate(); }
function onCommand(v) {
  if (v === 'next') ttsGo(ttsI + 1, 0); else if (v === 'prev') ttsGo(Math.max(0, ttsI - 1), 0);
  else if (v === 'sleep') { ttsOn = false; ttsUpdate(); toast('Таймер сна: чтение остановлено'); }
}
// браузер: та же очередь
const sleepMs = (ms) => new Promise((r) => setTimeout(r, ms));
const WebEng = {
  items: [], k: 0, run: 0, playing: false, asked: false, timer: null,
  async start(o) { this.items = o.items.slice(); this.k = 0; this.asked = false; this.playing = true; this.setSleep({ min: o.sleep }); this.loop(); },
  async append(o) { this.items.push(...o.items); this.asked = false; if (this.playing && this.waiting) { this.waiting = false; this.loop(); } },
  async pause() { this.playing = false; this.run++; if ('speechSynthesis' in window) speechSynthesis.cancel(); onState('paused'); },
  async resume() { if (!this.playing) { this.playing = true; this.loop(); onState('playing'); } },
  async stop() { this.playing = false; this.run++; clearTimeout(this.timer); if ('speechSynthesis' in window) speechSynthesis.cancel(); },
  async setSleep({ min }) { clearTimeout(this.timer); if (min) this.timer = setTimeout(() => { this.pause(); onCommand('sleep'); }, min * 60000); },
  async loop() {
    const run = ++this.run;
    while (this.playing && run === this.run) {
      if (this.k >= this.items.length) { this.waiting = true; onNeedMore().then(() => { if (this.waiting && this.k >= this.items.length) onEnded(); }); return; }
      if (!this.asked && this.items.length - this.k < 120) { this.asked = true; onNeedMore(); }
      onProgress(this.k); const it = this.items[this.k];
      try { await webSay(it); } catch (e) { this.playing = false; toast('Чтение вслух: ' + e.message); onState('paused'); return; }
      if (run !== this.run) return;
      if (it.pause) await sleepMs(it.pause);
      if (run !== this.run) return;
      this.k++;
    }
  },
};
async function webSay(it) {
  if (!('speechSynthesis' in window)) throw new Error('чтение вслух не поддерживается');
  await new Promise((res, rej) => {
    const u = new SpeechSynthesisUtterance(it.t); u.lang = it.lang; u.rate = it.rate; u.pitch = it.pitch;
    const v = speechSynthesis.getVoices().find((x) => x.voiceURI === it.voice); if (v) u.voice = v;
    u.onend = res; u.onerror = (e) => (e.error === 'interrupted' || e.error === 'canceled' ? res() : rej(new Error(e.error)));
    speechSynthesis.speak(u);
  });
}
const ENG = RA ? { start: (o) => RA.start(o), append: (o) => RA.append(o), pause: () => RA.pause(), resume: () => RA.resume(), stop: () => RA.stop(), setSleep: (o) => RA.setSleep(o) } : WebEng;
if (RA) {
  RA.addListener('progress', (e) => onProgress(+e.value));
  RA.addListener('needMore', () => onNeedMore());
  RA.addListener('ended', () => onEnded());
  RA.addListener('state', (e) => onState(e.value));
  RA.addListener('command', (e) => onCommand(e.value));
  RA.addListener('error', (e) => toast('Чтение вслух: ' + e.value));
}
async function ttsStart() { // читать с ttsI/ttsS
  const b = await ttsBatch(ttsI, ttsS); ttsMeta = b.meta; ttsNext = b.next;
  if (!b.items.length) { if (ttsNext.i < ttsList.length) { ttsI = ttsNext.i; ttsS = 0; return ttsStart(); } return toast('Нечего читать'); }
  let base = ttsChars[ttsI] || 0, total = ttsChars[ttsChars.length - 1] || 0;
  try { const L = ttsLeft(); base = Math.round(L.pos); total = Math.round(L.pos + L.book); } catch (e) { /* */ } // как в панели «Вслух»
  ttsDirty = false; ttsOn = true; ttsUpdate();
  const art = await ttsArt().catch(() => null), artKey = doc.libId || doc.base;
  const sendArt = art && artSent !== artKey;
  await ENG.start({ items: b.items, engine: RP.ttsEngine || '', title: doc.meta?.title || doc.base, author: doc.meta?.author || '', cps: ttsCps, artKey, art: sendArt ? art : '', base, total, mix: !!RP.ttsMix, sleep: +RP.ttsSleep || 0 });
  if (sendArt) artSent = artKey;
}
function ttsGo(i, s = 0) {
  ttsI = Math.max(0, Math.min(ttsList.length - 1, i)); ttsS = s; ttsDirty = true; spdMark = null; ttsStatus();
  if (ttsOn) ttsStart().catch(fail);
  else { const ch = ttsList[ttsI]; if (ch) ttsLoad(ch).then((ss) => { if (!ttsOn) ttsHighlight(ch, ss[Math.max(0, ttsS < 0 ? ss.length - 1 : ttsS)], ttsCanFollow()); }); }
}
async function ttsSyncNative() { // где сейчас фоновая служба (она могла закрыться, пока программа была свёрнута)
  if (!RA) return;
  try {
    const st = await RA.status();
    if (!st.active || (st.n != null && st.k >= st.n)) { ttsDirty = true; ttsOn = false; return; }
    const m = ttsMeta[st.k]; if (m) { ttsI = m.i; ttsS = m.s; } else ttsDirty = true;
    ttsOn = !!st.playing;
  } catch (e) { ttsDirty = true; }
}
async function ttsPlay() {
  if (!ttsList.length) return toast('Нечего читать');
  stopAuto();
  if (!ttsDirty) await ttsSyncNative();
  if (!ttsDirty) { ttsOn = true; ttsUpdate(); try { await ENG.resume(); return; } catch (e) { ttsDirty = true; } }
  ttsStart().catch(fail);
}
function ttsPause() { ttsOn = false; spdMark = null; ENG.pause(); ttsUpdate(); saveTtsPos(true); }
function ttsSkip(d) { if (d === 0) { ttsDirty = true; if (ttsOn) ttsGo(ttsI, ttsS); return; } ttsGo(ttsI + d, 0); }
// открыть панель «Вслух» (без автостарта)
function openTtsPanel() {
  stopAuto();
  ttsList = ttsBuildList(); ttsDoc = doc; if (!ttsList.length) return toast('Нечего читать');
  ttsChars = [0]; for (const c of ttsList) ttsChars.push(ttsChars[ttsChars.length - 1] + (c.text ? c.text.length : 1500));
  ttsI = ttsStartIndex(); ttsS = 0; const rs = ttsResumeAt(ttsI); if (rs) { ttsI = rs.i; ttsS = rs.s; } ttsPanel = true; ttsDirty = true;
  document.body.classList.add('ttsmode'); $('ttspanel').classList.remove('hidden');
  ttsUpdate(); ttsStatus();
  const ch = ttsList[ttsI]; ttsZoom = zoom; ttsLoad(ch).then((ss) => { if (ttsS >= ss.length) ttsS = 0; ttsHighlight(ch, ss[ttsS], true); ttsStatus(); });
  if (rs) toast('Продолжаю чтение вслух с места, где вы остановились');
}
async function stopTts() { // закрыть панель полностью
  const was = ttsPanel || ttsOn; if (ttsPanel) saveTtsPos(true);
  ttsOn = false; ttsPanel = false; ttsDirty = true;
  document.body.classList.remove('ttsmode'); $('ttspanel').classList.add('hidden');
  ttsClearHl(); if (was) { try { await ENG.stop(); } catch (e) { /* */ } }
}
function ttsBarLabel() { const r = ttsList.length && RP.ttsRateMode === 'lang' ? rateFor(docLang()) : RP; $('ttsRate').textContent = r.rate.toFixed(2); $('tpRate').value = r.rate; $('ttsPitchV').textContent = r.pitch.toFixed(2); $('tpPitch').value = r.pitch; }
function ttsUpdate() { $('ttsPlay').textContent = ttsOn ? '⏸' : '▶'; $('ttsPlay').classList.toggle('on', ttsOn); ttsBarLabel(); $('ttsSleepBtn').textContent = RP.ttsSleep ? `🌙 ${RP.ttsSleep} мин` : '🌙 Таймер'; }
// ---------- сколько осталось слушать: глава и вся книга ----------
let ttsMap = null, ttsMapFor = null;
let ttsCps = 14; try { ttsCps = +localStorage.getItem('lopro.ttscps') || 14; } catch (e) { /* */ } // символов в секунду при скорости 1.0
let spdMark = null, cpsSaveT = 0;
function ttsBuildMap() {
  const n = ttsList.length, chap = new Int32Array(n); let label = 'Глава', chapters = 1;
  if (doc.type === 'rich') {
    const eps = doc.pages ? [...doc.pages.querySelectorAll('.epch')] : [];
    if (eps.length > 1) {
      const idx = new Map(eps.map((e, k) => [e, k])); let last = 0;
      for (let i = 0; i < n; i++) { const k = idx.get(ttsList[i].el.closest('.epch')); if (k != null) last = k; chap[i] = last; }
      chapters = eps.length;
    } else { // Word и книги без разметки глав — по заголовкам
      let k = -1; for (let i = 0; i < n; i++) { if (/^H[1-3]$/.test(ttsList[i].el.tagName)) k++; chap[i] = Math.max(0, k); }
      chapters = Math.max(1, k + 1);
    }
  } else if (doc.type === 'txt') {
    label = 'Часть'; const parts = doc.parts?.length > 1 ? doc.parts : null;
    if (parts) { let k = 0; for (let i = 0; i < n; i++) { while (k < parts.length - 1 && ttsList[i].off >= parts[k].e) k++; chap[i] = k; } chapters = parts.length; }
  } else if (doc.type === 'pdf') { label = 'Страница'; for (let i = 0; i < n; i++) chap[i] = i; chapters = n; }
  const first = new Int32Array(chapters).fill(-1), last = new Int32Array(chapters);
  for (let i = 0; i < n; i++) { const k = chap[i]; if (first[k] < 0) first[k] = i; last[k] = i; }
  ttsMap = { chap, first, last, label, chapters }; ttsMapFor = ttsList;
}
function ttsItemLen(ch, avg) { return ch.text != null ? ch.text.length : ch.sents ? ch.sents.reduce((a, x) => a + x.t.length + 1, 0) : avg; }
function ttsLeft() { // символы: [до конца главы, до конца книги, сделано в главе (доля), сделано в книге (доля)]
  if (ttsMapFor !== ttsList) ttsBuildMap();
  const n = ttsList.length; let avg = 1500;
  if (doc.type !== 'pdf') { // длины абзацев не меняются — считаем суммы один раз, дальше мгновенно
    if (!ttsMap.cum) { const c = new Float64Array(n + 1); for (let i = 0; i < n; i++) c[i + 1] = c[i] + ttsItemLen(ttsList[i], avg); ttsMap.cum = c; }
    const c = ttsMap.cum, cur = ttsList[ttsI] || {}, inItem = Math.min(cur.sents?.[Math.max(0, ttsS)]?.s || 0, c[ttsI + 1] - c[ttsI]);
    const k = ttsMap.chap[ttsI] || 0, a = Math.max(0, ttsMap.first[k]), b = ttsMap.last[k];
    const done = c[ttsI] + inItem, chTot = c[b + 1] - c[a], chDone = done - c[a];
    return { ch: chTot - chDone, book: c[n] - done, chFrac: chTot ? chDone / chTot : 0, bookFrac: c[n] ? done / c[n] : 0, k, pos: done };
  }
  if (doc.type === 'pdf') { let sum = 0, cnt = 0; for (const c of ttsList) if (c.sents) { sum += ttsItemLen(c); cnt++; } if (cnt) avg = sum / cnt; }
  const cur = ttsList[ttsI] || {}; const inItem = cur.sents?.[Math.max(0, ttsS)]?.s || 0;
  const k = ttsMap.chap[ttsI] || 0, a = ttsMap.first[k], b = ttsMap.last[k];
  let book = 0, done = 0, chTot = 0, chDone = 0;
  for (let i = 0; i < n; i++) {
    const L = ttsItemLen(ttsList[i], avg); book += L;
    if (i < ttsI) done += L; else if (i === ttsI) done += Math.min(inItem, L);
    if (i >= a && i <= b) { chTot += L; if (i < ttsI) chDone += L; else if (i === ttsI) chDone += Math.min(inItem, L); }
  }
  return { ch: chTot - chDone, book: book - done, chFrac: chTot ? chDone / chTot : 0, bookFrac: book ? done / book : 0, k, pos: done };
}
function fmtDur(sec) {
  sec = Math.max(0, Math.round(sec)); const h = Math.floor(sec / 3600), m = Math.floor((sec % 3600) / 60), s = sec % 60;
  return h ? `${h} ч ${m} мин` : m ? `${m} мин ${s} с` : `${s} с`;
}
function ttsCurRate() { return (ttsList.length && RP.ttsRateMode === 'lang' ? rateFor(docLang()) : RP).rate || 1; }
function ttsMeasure() { // скорость чтения подстраивается под реальный голос
  try {
    if (!ttsOn) { spdMark = null; return; }
    const pos = ttsLeft().pos, now = performance.now();
    if (spdMark && pos > spdMark.pos && now - spdMark.t > 300 && now - spdMark.t < 60000) {
      const cps = (pos - spdMark.pos) / ((now - spdMark.t) / 1000) / ttsCurRate();
      if (cps > 4 && cps < 45) { ttsCps = ttsCps * 0.92 + cps * 0.08; if (now - cpsSaveT > 15000) { cpsSaveT = now; try { localStorage.setItem('lopro.ttscps', ttsCps.toFixed(2)); } catch (e) { /* */ } } }
    }
    spdMark = { pos, t: now };
  } catch (e) { spdMark = null; }
}
function ttsStatus() {
  if (!ttsList.length) return;
  let L; try { L = ttsLeft(); } catch (e) { return; }
  const cps = ttsCps * ttsCurRate();
  $('tpBarCh').style.width = (L.chFrac * 100).toFixed(2) + '%';
  $('tpBarBook').style.width = (L.bookFrac * 100).toFixed(2) + '%';
  const many = ttsMap.chapters > 1;
  $('tpBars').classList.toggle('one', !many);
  $('tpStatus').textContent = many
    ? `${ttsMap.label} ${L.k + 1} из ${ttsMap.chapters} · осталось ${fmtDur(L.ch / cps)} · книга: ${fmtDur(L.book / cps)}`
    : `Осталось: ${fmtDur(L.book / cps)}`;
}
$('ttsPlay').onclick = () => (ttsOn ? ttsPause() : ttsPlay());
// «Листать свободно»: читать дальше, а текст не прокручивать
function ttsFreeUi() { $('ttsFree').classList.toggle('on', RP.ttsFollow === false); $('ttsFree').textContent = RP.ttsFollow === false ? '📖 Листаю свободно ✓' : '📖 Листать свободно'; }
$('ttsFree').onclick = () => { RP.ttsFollow = RP.ttsFollow === false; saveRP(); ttsFreeUi(); toast(RP.ttsFollow ? 'Текст снова идёт за чтением' : 'Можно листать — текст не будет перескакивать'); if (RP.ttsFollow) $('ttsJump').click(); };
$('ttsJump').onclick = () => { ttsZoom = zoom; const ch = ttsList[ttsI]; if (ch) ttsLoad(ch).then((ss) => ttsHighlight(ch, ss[Math.max(0, ttsS)], true)); };
ttsFreeUi();
$('ttsStop').onclick = stopTts;
$('ttsPrev').onclick = () => ttsGo(ttsS > 0 ? ttsI : ttsI - 1, 0);
$('ttsNext').onclick = () => ttsGo(ttsI + 1, 0);
$('ttsBack').onclick = () => (ttsS > 0 ? ttsGo(ttsI, ttsS - 1) : ttsGo(ttsI - 1, -1));
$('ttsFwd').onclick = () => { const n = ttsList[ttsI]?.sents?.length || 1; ttsS + 1 < n ? ttsGo(ttsI, ttsS + 1) : ttsGo(ttsI + 1, 0); };
$('tpToggle').onclick = () => { const open = $('ttspanel').classList.toggle('open'); $('tpToggle').textContent = open ? '▼' : '▲'; };
$('ttsSet').onclick = () => ttsSettings('voice').catch(fail);
$('ttsSet2').onclick = () => ttsSettings('voice').catch(fail);
$('ttsSleepBtn').onclick = () => sheetMenu('Таймер сна', [[0, 'Выключить'], [10, '10 минут'], [15, '15 минут'], [30, '30 минут'], [60, '1 час'], [90, '1,5 часа'], [120, '2 часа']].map(([v, n]) => ({ icon: v ? '🌙' : '✕', label: n, fn: () => {
  RP.ttsSleep = v; saveRP(); if (ttsOn) ENG.setSleep({ min: v });
  ttsUpdate(); toast(v ? `Чтение остановится через ${n}` : 'Таймер сна выключен');
} })));
function setRP(key, v) { if (RP.ttsRateMode === 'lang') { const l = docLang(); RP.ttsRates = { ...RP.ttsRates, [l]: { ...rateFor(l), [key]: v } }; } RP[key] = v; saveRP(); ttsBarLabel(); }
const setRate = (v) => setRP('rate', Math.min(3, Math.max(0.3, Math.round(v * 20) / 20)));
const setPitch = (v) => setRP('pitch', Math.min(2, Math.max(0.5, Math.round(v * 20) / 20)));
$('ttsSlow').onclick = () => { setRate(RP.rate - 0.05); ttsSkip(0); };
$('ttsFast').onclick = () => { setRate(RP.rate + 0.05); ttsSkip(0); };
$('tpRate').oninput = (e) => setRate(+e.target.value); $('tpRate').onchange = () => ttsSkip(0);
$('ttsReset').onclick = () => { setRate(1); setPitch(1.05); ttsSkip(0); toast('Скорость 1.00, тон 1.05'); };
$('ttsPitchDown').onclick = () => { setPitch(RP.pitch - 0.05); ttsSkip(0); };
$('ttsPitchUp').onclick = () => { setPitch(RP.pitch + 0.05); ttsSkip(0); };
$('tpPitch').oninput = (e) => setPitch(+e.target.value); $('tpPitch').onchange = () => ttsSkip(0);
// двойное касание — начать чтение с этого места
async function ttsPickAt(e) {
  if (!ttsPanel || !ttsList.length) return false;
  let i = -1, s = 0;
  const x = e.clientX, y = e.clientY;
  if (doc.type === 'rich') {
    const el = document.elementFromPoint(x, y)?.closest?.(RB);
    if (el) i = ttsList.findIndex((c) => c.el === el || c.el.contains(el) || el.contains(c.el));
    if (i < 0) i = ttsList.findIndex((c) => { const r = c.el.getBoundingClientRect(); return r.bottom >= y - 4; }); // касание мимо текста — ближайший абзац
    if (i < 0) return false;
    const ch = ttsList[i];
    const r = document.caretRangeFromPoint ? document.caretRangeFromPoint(x, y) : null;
    if (r && ch.el.contains(r.startContainer)) { const pre = document.createRange(); pre.setStart(ch.el, 0); pre.setEnd(r.startContainer, r.startOffset); const off = pre.toString().length; s = Math.max(0, splitSentences(ch.text).findIndex((q) => q.e > off)); }
  } else if (doc.type === 'txt') {
    const ta = scroller(), keep = ta.scrollTop; let local = null;
    const m = txtMirror(); // место под пальцем — по прозрачной копии текста, без курсора (курсор заставлял телефон прокручивать к центру)
    if (m) { m.style.pointerEvents = 'auto'; const r = document.caretRangeFromPoint?.(x, y); m.style.pointerEvents = ''; if (r && m.contains(r.startContainer)) local = r.startOffset; }
    if (local == null) { await new Promise((r) => setTimeout(r, 60)); local = ta.selectionStart || 0; }
    ta.blur(); ta.scrollTop = keep; ttsNoMove = Date.now() + 1500;
    const pos = (doc.parts ? doc.parts[doc.part].s : 0) + local; i = ttsList.findIndex((c) => c.off + c.text.length >= pos);
    if (i >= 0) { const off = pos - ttsList[i].off; s = Math.max(0, splitSentences(ttsList[i].text).findIndex((q) => q.e > off)); }
  } else if (doc.type === 'pdf') {
    const pages = [...$('content').querySelectorAll('.pdfpages .page')];
    i = pages.findIndex((p) => { const r = p.getBoundingClientRect(); return y >= r.top && y <= r.bottom; });
    if (i < 0) return false;
    const ch = ttsList[i]; const sents = await ttsLoad(ch);
    if (ch.items?.length) { // строка под пальцем
      const r = pages[i].getBoundingClientRect(); const fx = (x - r.left) / r.width, fy = (y - r.top) / r.height;
      let best = null, bd = 1e9;
      for (const it of ch.items) { if (!it.w) continue; const dy = fy < it.y ? it.y - fy : fy > it.y + it.h ? fy - it.y - it.h : 0; const dx = fx < it.x ? it.x - fx : fx > it.x + it.w ? fx - it.x - it.w : 0; const d = dy * 4 + dx; if (d < bd) { bd = d; best = it; } }
      if (best) s = Math.max(0, sents.findIndex((q) => q.e > best.s));
    }
  }
  if (i < 0) return false;
  getSelection().removeAllRanges();
  ttsGo(i, s); if (!ttsOn) ttsPlay();
  return true;
}
// двойное касание пальцем (надёжнее, чем click на телефоне)
let tapA = null, tapI = null;
// картинка: двойное касание открывает её на весь экран (в любой книге, и при чтении вслух тоже)
function imgAt(e) { const t = e.target; return t?.tagName === 'IMG' && t.closest('#content') && !t.closest('.pdfpages') ? t : null; }
// просмотр картинки: щипок — увеличить, палец — двигать, двойное касание — 2× / обратно
const IV = { k: 1, x: 0, y: 0, pts: new Map(), start: null, tap: 0 };
function ivApply() { $('imgView').querySelector('img').style.transform = `translate(${IV.x}px, ${IV.y}px) scale(${IV.k})`; }
function openImage(im) {
  const v = $('imgView'), img = v.querySelector('img');
  ivOpenedAt = Date.now();
  img.src = im.currentSrc || im.src; IV.k = 1; IV.x = 0; IV.y = 0; IV.pts.clear(); ivApply();
  v.classList.remove('hidden'); setTimeout(() => syncBars(true), 30);
}
async function pdfImageRects(n) {
  doc.pdfImgs = doc.pdfImgs || {};
  if (!doc.pdfImgs[n]) doc.pdfImgs[n] = (async () => {
    const page = await doc.pdf.getPage(n); const vp = page.getViewport({ scale: 1 });
    const ops = await page.getOperatorList(); const O = pdfjsLib.OPS, U = pdfjsLib.Util;
    let m = [1, 0, 0, 1, 0, 0]; const st = [], out = [];
    for (let i = 0; i < ops.fnArray.length; i++) {
      const f = ops.fnArray[i], a = ops.argsArray[i];
      if (f === O.save) st.push(m.slice());
      else if (f === O.restore) m = st.pop() || [1, 0, 0, 1, 0, 0];
      else if (f === O.transform) m = U.transform(m, a);
      else if (f === O.paintFormXObjectBegin && a?.[0]) { st.push(m.slice()); m = U.transform(m, a[0]); }
      else if (f === O.paintFormXObjectEnd) m = st.pop() || m;
      else if (f === O.paintImageXObject || f === O.paintInlineImageXObject || f === O.paintImageMaskXObject || f === O.paintJpegXObject || f === O.paintImageXObjectRepeat) {
        const pts = [[0, 0], [1, 0], [0, 1], [1, 1]].map(([x, y]) => U.applyTransform(U.applyTransform([x, y], m), vp.transform));
        const xs = pts.map((p) => p[0]), ys = pts.map((p) => p[1]);
        const r = { x: Math.min(...xs) / vp.width, y: Math.min(...ys) / vp.height, w: (Math.max(...xs) - Math.min(...xs)) / vp.width, h: (Math.max(...ys) - Math.min(...ys)) / vp.height };
        if (r.w > 0.06 && r.h > 0.04) out.push(r); // мелкие значки и линии не считаем
      }
    }
    return { rects: out, full: out.some((r) => r.w > 0.9 && r.h > 0.9) };
  })();
  return doc.pdfImgs[n];
}
async function pdfImageAt(pg, x, y) {
  const pages = [...$('content').querySelectorAll('.pdfpages .page')]; const n = pages.indexOf(pg) + 1; if (!n) return null;
  const b = pg.getBoundingClientRect(); const fx = (x - b.left) / b.width, fy = (y - b.top) / b.height;
  const { rects, full } = await pdfImageRects(n);
  if (full) return null; // скан — вся страница картинка: обычное листание (увеличить можно щипком)
  const r = rects.filter((q) => fx >= q.x && fx <= q.x + q.w && fy >= q.y && fy <= q.y + q.h).sort((a, c) => a.w * a.h - c.w * c.h)[0];
  return r ? { n, r } : null;
}
let pdfImgSeq = 0;
async function openPdfImage({ n, r }) {
  const seq = ++pdfImgSeq; pdfPause = Date.now() + 4000; // фоновые страницы ждут — картинка важнее
  const cvPage = doc.pdfPages?.[n - 1]?.cv;
  // 1) сразу — вырезаем из уже нарисованной страницы (без ожидания)
  if (cvPage && cvPage.width > 2) {
    const W = cvPage.width, H = cvPage.height, c = document.createElement('canvas');
    c.width = Math.max(1, Math.round(r.w * W)); c.height = Math.max(1, Math.round(r.h * H));
    c.getContext('2d').drawImage(cvPage, r.x * W, r.y * H, r.w * W, r.h * H, 0, 0, c.width, c.height);
    openImage({ src: c.toDataURL('image/jpeg', 0.9) });
  } else busy(true, 'Открываю картинку…');
  // 2) потом — чёткая версия для увеличения (если страница была нарисована мельче)
  try {
    const page = await doc.pdf.getPage(n); const v1 = page.getViewport({ scale: 1 });
    const k = Math.min(3, 1800 / Math.max(r.w * v1.width, r.h * v1.height, 1)); const vp = page.getViewport({ scale: Math.max(1.5, k) });
    if (cvPage && cvPage.width > 2 && cvPage.width >= vp.width * 0.9) return; // и так достаточно чётко
    const cv = document.createElement('canvas'); cv.width = Math.ceil(r.w * vp.width); cv.height = Math.ceil(r.h * vp.height);
    const cx = cv.getContext('2d'); cx.fillStyle = '#fff'; cx.fillRect(0, 0, cv.width, cv.height); cx.translate(-r.x * vp.width, -r.y * vp.height);
    await page.render({ canvasContext: cx, viewport: vp }).promise;
    if (seq !== pdfImgSeq) return;
    const blob = await new Promise((res) => cv.toBlob(res, 'image/jpeg', 0.92));
    const img = $('imgView').querySelector('img');
    if (seq !== pdfImgSeq || (cvPage && cvPage.width > 2 && $('imgView').classList.contains('hidden'))) return; // уже закрыли
    const u = URL.createObjectURL(blob);
    if (cvPage && cvPage.width > 2) { const pre = new Image(); pre.onload = () => { if (seq === pdfImgSeq && !$('imgView').classList.contains('hidden')) img.src = u; }; pre.src = u; } // тихо заменяем на чёткую
    else openImage({ src: u });
  } finally { busy(false); pdfPause = 0; pdfKick(); }
}
function closeImage() { pdfImgSeq++; $('imgView').classList.add('hidden'); $('imgView').querySelector('img').removeAttribute('src'); setTimeout(() => syncBars(true), 30); }
$('ivClose').onclick = closeImage;
$('ivSave').onclick = async () => {
  try { const src = $('imgView').querySelector('img').src; const blob = await (await fetch(src)).blob(); const ext = (blob.type.split('/')[1] || 'png').replace('jpeg', 'jpg').replace('svg+xml', 'svg'); await saveBlob(blob, `${(doc?.base || 'картинка')} - картинка.${ext}`); } catch (e) { fail(e); }
};
(() => {
  const v = $('imgView');
  v.addEventListener('pointerdown', (e) => {
    if (e.target.closest('button')) return;
    v.setPointerCapture(e.pointerId); IV.pts.set(e.pointerId, { x: e.clientX, y: e.clientY });
    IV.start = { k: IV.k, x: IV.x, y: IV.y, pts: new Map([...IV.pts].map(([k, p]) => [k, { ...p }])) };
  });
  v.addEventListener('pointermove', (e) => {
    if (!IV.pts.has(e.pointerId) || !IV.start) return;
    IV.pts.set(e.pointerId, { x: e.clientX, y: e.clientY });
    const now = [...IV.pts.values()], was = [...IV.start.pts.values()];
    if (now.length >= 2 && was.length >= 2) {
      const d0 = Math.hypot(was[0].x - was[1].x, was[0].y - was[1].y) || 1, d1 = Math.hypot(now[0].x - now[1].x, now[0].y - now[1].y);
      const c0 = { x: (was[0].x + was[1].x) / 2, y: (was[0].y + was[1].y) / 2 }, c1 = { x: (now[0].x + now[1].x) / 2, y: (now[0].y + now[1].y) / 2 };
      const k = Math.max(1, Math.min(8, IV.start.k * d1 / d0)); const r = v.getBoundingClientRect(); const cx = c0.x - r.left - r.width / 2, cy = c0.y - r.top - r.height / 2;
      IV.x = c1.x - r.left - r.width / 2 - (cx - IV.start.x) * (k / IV.start.k); IV.y = c1.y - r.top - r.height / 2 - (cy - IV.start.y) * (k / IV.start.k); IV.k = k;
    } else if (now.length === 1 && was.length >= 1 && IV.k > 1) { IV.x = IV.start.x + now[0].x - was[0].x; IV.y = IV.start.y + now[0].y - was[0].y; }
    ivApply();
  });
  const up = (e) => {
    if (!IV.pts.has(e.pointerId)) return;
    const was = IV.start?.pts.get(e.pointerId), moved = was ? Math.hypot(e.clientX - was.x, e.clientY - was.y) : 99;
    IV.pts.delete(e.pointerId); IV.start = IV.pts.size ? { k: IV.k, x: IV.x, y: IV.y, pts: new Map([...IV.pts].map(([k, p]) => [k, { ...p }])) } : null;
    if (IV.k <= 1.01) { IV.k = 1; IV.x = 0; IV.y = 0; ivApply(); }
    if (moved < 10 && !IV.pts.size) { // двойное касание — увеличить в точке или вернуть
      const now = Date.now();
      if (now - IV.tap < 350) { const r = v.getBoundingClientRect(); if (IV.k > 1) { IV.k = 1; IV.x = 0; IV.y = 0; } else { IV.k = 2.5; IV.x = -(e.clientX - r.left - r.width / 2) * 1.5; IV.y = -(e.clientY - r.top - r.height / 2) * 1.5; } ivApply(); IV.tap = 0; }
      else IV.tap = now;
    }
  };
  v.addEventListener('pointerup', up); v.addEventListener('pointercancel', up);
})();
$('content').addEventListener('pointerup', (e) => {
  if (!doc || !ttsPanel || e.button > 0) return;
  if (e.target.closest('button,input,select,a') || imgAt(e)) return;
  if (Date.now() - lpFired < 800 || SEL) { tapA = null; return; }
  const now = Date.now();
  if (tapA && now - tapA.t < 450 && Math.abs(e.clientX - tapA.x) < 45 && Math.abs(e.clientY - tapA.y) < 45 && Math.abs(scroller().scrollTop - tapA.st) < 10) { tapA = null; e.preventDefault(); ttsPickAt(e); }
  else tapA = { t: now, x: e.clientX, y: e.clientY, st: scroller().scrollTop };
}, true);
$('content').addEventListener('dblclick', (e) => { if (ttsPanel) e.preventDefault(); }, true);
// при чтении вслух касание TXT не ставит курсор в поле (иначе телефон сам прокручивает текст к курсору)
$('content').addEventListener('pointerdown', (e) => { if (ttsPanel && e.target.tagName === 'TEXTAREA' && e.target.readOnly) e.preventDefault(); }, true);

// окно «Голос и чтение вслух» — как в @Voice Aloud Reader
let ttsCfgLang = null, ttsCfgTab = 'voice';
// глубокие настройки чтения вслух — отдельный экран с вкладками (как в @Voice)
async function ttsSettings(tab) {
  if (tab) ttsCfgTab = tab;
  const T = [['voice', 'Голос'], ['read', 'Чтение'], ['pause', 'Паузы'], ['repeat', 'Повтор'], ['audio', 'Аудио']];
  $('cfgTabs').innerHTML = T.map(([k, n]) => `<button data-t="${k}" class="${k === ttsCfgTab ? 'on' : ''}">${n}</button>`).join('');
  $('cfgTabs').querySelectorAll('button').forEach((b) => (b.onclick = () => ttsSettings(b.dataset.t).catch(fail)));
  $('ttsCfg').classList.remove('hidden');
  const box = $('cfgBody'); box.innerHTML = '';
  const row = (label, html, note) => { const d = document.createElement('div'); d.className = 'rs-row'; d.innerHTML = `${label ? `<div class="rs-l">${label}</div>` : ''}<div class="rs-c">${html}</div>${note ? `<div class="cfg-note">${note}</div>` : ''}`; box.appendChild(d); return d; };
  const chk = (id, on, text) => `<label class="rs-sw"><input type="checkbox" id="${id}" ${on ? 'checked' : ''}> ${text}</label>`;
  const ms = (id, v) => `<input type="number" id="${id}" class="cfg-num" min="0" max="10000" step="50" value="${+v || 0}"><span class="cfg-unit">миллисекунд (мс)</span>`;
  const restart = () => { saveRP(); ttsSkip(0); };
  if (ttsCfgTab === 'voice') {
    busy(true, 'Загружаю голоса…');
    let voices = []; try { voices = await ttsVoices(); } finally { busy(false); }
    const langs = [...new Set(voices.map((v) => v.language))].sort((a, b) => (a === 'ru' ? -1 : b === 'ru' ? 1 : a === 'uz' ? -1 : b === 'uz' ? 1 : a === 'en' ? -1 : b === 'en' ? 1 : (LANG_RU[a] || a).localeCompare(LANG_RU[b] || b)));
    const lname = (l) => LANG_RU[l] || voices.find((v) => v.language === l)?.label?.split(/[ (]/)[0] || l;
    if (!ttsCfgLang || !langs.includes(ttsCfgLang)) ttsCfgLang = doc && isReadable() ? docLang() : 'ru';
    if (!langs.includes(ttsCfgLang)) ttsCfgLang = langs[0] || 'ru';
    if (Speech && ttsInfo) row('Синтезатор речи', `<select id="tsEngine">${(ttsInfo.engines || []).map((e) => `<option value="${esc(e.name)}" ${e.name === ttsInfo.engine ? 'selected' : ''}>${esc(e.label)}</option>`).join('') || '<option>не найден</option>'}</select>`, 'Google, Samsung, RHVoice и другие синтезаторы, установленные на телефоне');
    else row('Синтезатор речи', '<small>В браузере используются его голоса. В приложении на телефоне — Google TTS и другие синтезаторы.</small>');
    row('Язык текста', `<select id="tsLangMode"><option value="auto">Определять автоматически</option>${langs.map((l) => `<option value="${l}" ${RP.ttsLang === l ? 'selected' : ''}>${esc(lname(l))}</option>`).join('')}</select>`);
    const list = voices.filter((v) => v.language === ttsCfgLang && (RP.ttsNet || !v.network || v.name === RP.ttsVoices[ttsCfgLang])).sort((a, b) => a.network - b.network || b.quality - a.quality || a.name.localeCompare(b.name));
    row('Голос для языка', `<select id="tsCfgLang">${langs.map((l) => `<option value="${l}" ${l === ttsCfgLang ? 'selected' : ''}>${esc(lname(l))}</option>`).join('') || '<option>нет голосов</option>'}</select>
      <select id="tsVoice"><option value="">По умолчанию</option>${list.map((v, i) => `<option value="${esc(v.name)}" ${RP.ttsVoices[ttsCfgLang] === v.name ? 'selected' : ''}>${i + 1}. ${esc(v.name)}${v.network ? ' 🌐' : ''}${v.notInstalled ? ' ⬇ не скачан' : ''}</option>`).join('')}</select>
      ${chk('tsNet', RP.ttsNet, 'Также показать голоса, требующие интернета 🌐')}`);
    const r = rateFor(ttsCfgLang);
    row('Скорость речи', `<input type="range" id="tsRate" min="0.3" max="3" step="0.05" value="${r.rate}"><b class="rs-v" id="tsRateV">${r.rate.toFixed(2)}</b>`);
    row('Тон голоса', `<input type="range" id="tsPitch" min="0.5" max="2" step="0.05" value="${r.pitch}"><b class="rs-v" id="tsPitchV">${r.pitch.toFixed(2)}</b>`);
    const btns = document.createElement('div'); btns.className = 'ts-btns';
    btns.innerHTML = `<button id="tsTest">▶ Проверить голос</button><button id="tsReset2">↺ Скорость 1.00, тон 1.05</button>${Speech ? '<button id="tsInstall">➕ Добавить язык/голос</button><button id="tsSys">⚙ Настройки синтезатора речи</button>' : ''}<button id="tsDict">🗣 Произношение</button>`;
    box.appendChild(btns);
    const setR = (key, v) => { if (RP.ttsRateMode === 'lang') RP.ttsRates = { ...RP.ttsRates, [ttsCfgLang]: { ...rateFor(ttsCfgLang), [key]: v } }; else RP[key] = v; saveRP(); ttsBarLabel(); };
    $('tsEngine') && ($('tsEngine').onchange = async (e) => { RP.ttsEngine = e.target.value; RP.ttsVoices = {}; saveRP(); ttsReady = null; ttsDirty = true; if (ttsOn) ttsPause(); ttsSettings().catch(fail); });
    $('tsLangMode').onchange = (e) => { RP.ttsLang = e.target.value; if (e.target.value !== 'auto') ttsCfgLang = e.target.value; restart(); ttsSettings().catch(fail); };
    $('tsCfgLang').onchange = (e) => { ttsCfgLang = e.target.value; ttsSettings().catch(fail); };
    $('tsVoice').onchange = (e) => { RP.ttsVoices = { ...RP.ttsVoices, [ttsCfgLang]: e.target.value }; restart(); };
    $('tsNet').onchange = (e) => { RP.ttsNet = e.target.checked; saveRP(); ttsSettings().catch(fail); };
    $('tsRate').oninput = (e) => { setR('rate', +e.target.value); $('tsRateV').textContent = (+e.target.value).toFixed(2); };
    $('tsPitch').oninput = (e) => { setR('pitch', +e.target.value); $('tsPitchV').textContent = (+e.target.value).toFixed(2); };
    $('tsRate').onchange = $('tsPitch').onchange = restart;
    $('tsReset2').onclick = () => { setR('rate', 1); setR('pitch', 1.05); restart(); ttsSettings().catch(fail); };
    $('tsTest').onclick = async () => {
      const sample = { ru: 'Здравствуйте! Так звучит выбранный голос.', uz: 'Assalomu alaykum! Tanlangan ovoz shunday eshitiladi.', en: 'Hello! This is how the selected voice sounds.' }[ttsCfgLang] || 'Hello! 1, 2, 3.';
      const keep = [RP.ttsLang, RP.rate, RP.pitch]; const rr = rateFor(ttsCfgLang); RP.ttsLang = ttsCfgLang; RP.rate = rr.rate; RP.pitch = rr.pitch;
      try { if (ttsOn) ttsPause(); await haltSpeech(); await speak(sample); } catch (e) { toast(e.message); } finally { [RP.ttsLang, RP.rate, RP.pitch] = keep; }
    };
    $('tsInstall') && ($('tsInstall').onclick = () => Speech.openInstall().catch((e) => toast(e.message)));
    $('tsSys') && ($('tsSys').onclick = () => Speech.openSettings().catch((e) => toast(e.message)));
    $('tsDict').onclick = ttsDictEditor;
  } else if (ttsCfgTab === 'read') {
    row('', chk('cSkip', RP.skipNotes, 'Не читать номера сносок'), 'Цифры сносок в тексте ([12], ¹², *) пропускаются — чтение не спотыкается.');
    row('', chk('cHl', RP.ttsHl, 'Подсвечивать читаемое предложение'));
    row('', chk('cFollow', RP.ttsFollow, 'Прокручивать текст за чтением'));
    row('Язык текста', `<select id="cLang"><option value="auto" ${RP.ttsLang === 'auto' ? 'selected' : ''}>Определять автоматически</option><option value="ru" ${RP.ttsLang === 'ru' ? 'selected' : ''}>Всегда русский</option><option value="uz" ${RP.ttsLang === 'uz' ? 'selected' : ''}>Всегда узбекский</option><option value="en" ${RP.ttsLang === 'en' ? 'selected' : ''}>Всегда английский</option></select>`, 'Автоматически: русский, узбекский и английский текст читается своим голосом.');
    $('cSkip').onchange = (e) => { RP.skipNotes = e.target.checked; restart(); };
    $('cHl').onchange = (e) => { RP.ttsHl = e.target.checked; saveRP(); if (!RP.ttsHl) ttsClearHl(); };
    $('cFollow').onchange = (e) => { RP.ttsFollow = e.target.checked; saveRP(); };
    $('cLang').onchange = (e) => { RP.ttsLang = e.target.value; restart(); };
  } else if (ttsCfgTab === 'pause') {
    row('Пауза в конце предложения', ms('cPs', RP.pSent));
    row('Пауза в конце абзаца', ms('cPp', RP.pPara));
    row('Пауза перед следующей главой', ms('cPc', RP.pChap), '1000 мс = 1 секунда. Пауза при звонке ставится сама и снимается после разговора.');
    for (const [id, key] of [['cPs', 'pSent'], ['cPp', 'pPara'], ['cPc', 'pChap']]) $(id).onchange = (e) => { RP[key] = Math.max(0, Math.min(10000, +e.target.value || 0)); e.target.value = RP[key]; restart(); };
  } else if (ttsCfgTab === 'repeat') {
    row('', `<label class="rs-sw"><input type="radio" name="cRep" value="0" ${!RP.repDoc ? 'checked' : ''}> Повтор: нет</label><label class="rs-sw"><input type="radio" name="cRep" value="1" ${RP.repDoc ? 'checked' : ''}> Повтор: весь документ (с начала после конца)</label>`);
    row('', `${chk('cRs', RP.repSentOn, 'Повторять каждое предложение:')} <input type="number" id="cRsN" class="cfg-num small" min="1" max="20" value="${RP.repSent}"> <span class="cfg-unit">раз</span>`);
    row('', `${chk('cRp', RP.repParaOn, 'Повторять каждый абзац:')} <input type="number" id="cRpN" class="cfg-num small" min="1" max="20" value="${RP.repPara}"> <span class="cfg-unit">раз</span>`, 'Удобно для заучивания и изучения языка.');
    box.querySelectorAll('[name=cRep]').forEach((r) => (r.onchange = () => { RP.repDoc = r.value === '1'; saveRP(); }));
    $('cRs').onchange = (e) => { RP.repSentOn = e.target.checked; restart(); };
    $('cRp').onchange = (e) => { RP.repParaOn = e.target.checked; restart(); };
    $('cRsN').onchange = (e) => { RP.repSent = Math.max(1, Math.min(20, +e.target.value || 1)); restart(); };
    $('cRpN').onchange = (e) => { RP.repPara = Math.max(1, Math.min(20, +e.target.value || 1)); restart(); };
  } else if (ttsCfgTab === 'audio') {
    row('Помнить скорость и тон чтения', `<select id="cRm"><option value="global" ${RP.ttsRateMode !== 'lang' ? 'selected' : ''}>Глобально, одинаково для всех языков</option><option value="lang" ${RP.ttsRateMode === 'lang' ? 'selected' : ''}>Отдельно для каждого языка</option></select>`);
    row('', chk('cMix', RP.ttsMix, 'Не прерывать фоновую музыку'), 'Обычно чтение ставит музыку на паузу и само останавливается при звонке. Включите, чтобы чтение звучало поверх музыки.');
    row('Таймер сна', `<select id="tsSleep">${[[0, 'Выключен'], [10, '10 минут'], [15, '15 минут'], [30, '30 минут'], [45, '45 минут'], [60, '1 час'], [90, '1,5 часа'], [120, '2 часа']].map(([v, n]) => `<option value="${v}" ${+RP.ttsSleep === v ? 'selected' : ''}>${n}</option>`).join('')}</select>`);
    row('Чтение в фоне', '<small>Чтение продолжается при выключенном экране и в других приложениях. В шторке уведомлений и на экране блокировки — кнопки «пауза», «назад», «вперёд», «закрыть», как у музыкального плеера. Работают и кнопки на наушниках.</small>');
    $('cRm').onchange = (e) => { RP.ttsRateMode = e.target.value; if (RP.ttsRateMode === 'lang') { const l = docLang(); RP.ttsRates = { ...RP.ttsRates, [l]: { rate: RP.rate, pitch: RP.pitch } }; } saveRP(); ttsBarLabel(); };
    $('cMix').onchange = (e) => { RP.ttsMix = e.target.checked; restart(); };
    $('tsSleep').onchange = (e) => { RP.ttsSleep = +e.target.value; saveRP(); if (ttsOn) ENG.setSleep({ min: RP.ttsSleep }); ttsUpdate(); toast(RP.ttsSleep ? `Чтение остановится через ${RP.ttsSleep} мин.` : 'Таймер сна выключен'); };
  }
}
function closeTtsCfg() { $('ttsCfg').classList.add('hidden'); }
$('cfgClose').onclick = closeTtsCfg;
function ttsDictEditor() {
  const box = $('cfgBody');
  box.innerHTML = `<div class="dict-help">Каждая строка — одно правило: <b>как написано = как читать</b>
    <pre>ООО = о-о-о
т.е. = то есть
Lo Pro = ло про</pre>
    <b>Регулярные выражения</b> (для опытных): шаблон между косыми чертами, в замене <code>$1</code> или <code>\\1</code> — найденная часть.
    <pre>/([а-яА-ЯёЁa-zA-Z]{2,})\\./ = $1 .</pre>
    — пробел перед точкой после слов из 2 и более букв: голос не путает их с сокращениями, а «г.», «т.» и инициалы не трогает.
    Строки, начинающиеся с <code>#</code>, — комментарии.</div>
    <textarea id="tsDictText" class="ts-dict" spellcheck="false" placeholder="слово = произношение">${esc(RP.ttsDict || '')}</textarea>
    <div class="dict-test"><input id="tsDictSample" class="text-input" placeholder="Проверить на тексте: Он вышел в пол. Ул. Ленина, г. Ташкент."><button id="tsDictTry">Проверить</button></div>
    <div id="tsDictOut" class="dict-out"></div>
    <div class="ts-btns"><button id="tsDictSave">💾 Сохранить</button><button id="tsDictListen">▶ Послушать пример</button><button id="tsDictBack">← Назад к голосу</button></div>`;
  const check = () => { const errs = parseDict($('tsDictText').value).filter((r) => r.err); $('tsDictOut').innerHTML = errs.length ? errs.map((r) => `⚠️ Строка ${r.line}: ${esc(r.err)}`).join('<br>') : ''; return errs; };
  const sample = () => $('tsDictSample').value || $('tsDictSample').placeholder.replace(/^Проверить на тексте: /, '');
  const tryIt = () => { const keep = RP.ttsDict; RP.ttsDict = $('tsDictText').value; const out = applyDict(sample()); RP.ttsDict = keep; if (!check().length) $('tsDictOut').innerHTML = `Будет прочитано: <b>${esc(out)}</b>`; return out; };
  $('tsDictText').oninput = () => check();
  $('tsDictTry').onclick = tryIt;
  $('tsDictSave').onclick = () => { const e = check(); RP.ttsDict = $('tsDictText').value; saveRP(); toast(e.length ? `Сохранено, но в ${e.length} строк(ах) ошибка — они пропускаются` : 'Произношение сохранено'); ttsSkip(0); };
  $('tsDictListen').onclick = async () => { const out = tryIt(); try { if (ttsOn) ttsPause(); await haltSpeech(); const keep = RP.ttsDict; RP.ttsDict = ''; try { await speak(out); } finally { RP.ttsDict = keep; } } catch (e) { toast(e.message); } };
  $('tsDictBack').onclick = () => { RP.ttsDict = $('tsDictText').value; saveRP(); ttsSettings('voice').catch(fail); };
  check();
}

$('rToc').onclick = () => readerToc().catch(fail);
$('rMarks').onclick = () => readerBookmarks().catch(fail);
$('rLook').onclick = () => {
  if (doc.type === 'rich' && !doc.reflow) { W.reflow(); }
  readerSettings();
};
$('rAuto').onclick = () => (autoRAF ? stopAuto() : startAuto());
$('rTts').onclick = () => (ttsPanel ? stopTts() : openTtsPanel());
$('rFind').onclick = () => { if (doc.type === 'rich') { W.find(); } else toast('Поиск доступен в документах и книгах'); };

// ---------- «Недавние» на главном экране ----------
const relDate = (t) => { const d = (Date.now() - t) / 864e5; return d < 1 ? 'сегодня' : d < 2 ? 'вчера' : d < 7 ? `${Math.floor(d)} дн. назад` : new Date(t).toLocaleDateString('ru-RU'); };
const isBookType = (t) => ['rich', 'txt', 'pdf'].includes(t);
async function openFromHistory(m) {
  if (m.noCopy) { toast('Файл слишком большой для истории — откройте его снова'); return $('fileInput').click(); }
  try { busy(true, 'Открываю…'); const f = await library.getFile(m.id); if (!f) throw new Error('файл не найден в истории'); stack.length = 0; $('history').classList.add('hidden'); await openFile(f); } catch (err) { fail(err); }
}
async function renderRecent() { // главный экран: компактно — «Продолжить» и кнопка «История»
  const all = await library.list();
  const last = all.find((m) => isBookType(m.type)) || all[0];
  $('continueBtn').classList.toggle('hidden', !last); $('historyBtn').classList.toggle('hidden', !all.length);
  $('histCount').textContent = all.length || '';
  if (last) {
    const pct = Math.round((last.progress || 0) * 100);
    $('contIc').textContent = ICON[(EXT[extOf(last.name)] || [])[0]] || '📎';
    $('contTitle').textContent = last.title || last.name; $('contBar').style.width = pct + '%'; $('contPct').textContent = isBookType(last.type) ? pct + '%' : '';
    $('continueBtn').onclick = () => openFromHistory(last);
  }
  if (!$('history').classList.contains('hidden')) renderHistory(all);
}
async function renderHistory(all) {
  all ||= await library.list();
  $('histTitle').textContent = `История чтения (${all.length})`;
  const list = $('recentList'); list.innerHTML = all.length ? '' : '<div class="muted" style="padding:16px">История пуста</div>';
  for (const m of all) {
    const ext = extOf(m.name);
    const b = document.createElement('div'); b.className = 'rec';
    const pct = Math.round((m.progress || 0) * 100);
    b.innerHTML = `<span class="ic">${ICON[(EXT[ext] || [])[0]] || '📎'}</span><span class="fn"><b>${esc(m.title || m.name)}</b>${m.author ? `<small>${esc(m.author)}</small>` : ''}<small>${esc(ext.toUpperCase())} · ${relDate(m.openedAt)}${m.bookmarks?.length ? ` · 🔖${m.bookmarks.length}` : ''}</small>${isBookType(m.type) ? `<span class="bar"><i style="width:${pct}%"></i></span>` : ''}</span><span class="pct">${isBookType(m.type) ? pct + '%' : ''}</span><button class="x" title="Убрать из истории">✕</button>`;
    b.onclick = async (e) => {
      if (e.target.classList.contains('x')) { await library.forget(m.id); renderRecent(); renderHistory(); return; }
      openFromHistory(m);
    };
    list.appendChild(b);
  }
}
function showHistory() {
  $('home').classList.add('hidden'); $('viewer').classList.add('hidden'); $('about').classList.add('hidden'); $('merge').classList.add('hidden');
  $('history').classList.remove('hidden'); $('backBtn').classList.remove('hidden'); $('aboutBtn').classList.add('hidden'); $('themeBtn').classList.add('hidden'); $('tocBtn').classList.add('hidden'); $('openBtn').classList.add('hidden');
  $('title').textContent = 'История'; renderHistory();
}
$('historyBtn').onclick = showHistory;
$('recentClear').onclick = async () => { if (!confirm('Очистить историю чтения? Сами файлы на телефоне не удалятся.')) return; await library.clearAll(); renderRecent(); renderHistory(); };
renderRecent();
