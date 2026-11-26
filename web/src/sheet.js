// Оформление листов: стиль ячейки s = {b,i,u,s,sz,color,bg,h,v,wrap,bd:{t,b,l,r}}
// Лист: { name, rows:[[raw]], st:[[s]], colW:[pt], rowH:[pt], merges:[{s:{r,c},e:{r,c}}] }
import * as XLSX from 'xlsx-js-style';
import { esc } from './formats.js';

export const ptToPx = (pt) => Math.round(pt / 0.75);

export function cellCss(s) {
  if (!s) return '';
  let css = '';
  if (s.b) css += 'font-weight:700;';
  if (s.i) css += 'font-style:italic;';
  if (s.u || s.s) css += `text-decoration:${s.u ? 'underline ' : ''}${s.s ? 'line-through' : ''};`;
  if (s.sz) css += `font-size:${(s.sz * 1.333).toFixed(1)}px;`;
  if (s.color) css += `color:#${s.color};`;
  if (s.bg) css += `background:#${s.bg};`;
  if (s.h) css += `text-align:${s.h};`;
  if (s.v) css += `vertical-align:${s.v === 'center' ? 'middle' : s.v};`;
  if (s.wrap) css += 'white-space:pre-wrap;word-break:break-word;';
  if (s.bd) for (const [k, side] of [['t', 'top'], ['b', 'bottom'], ['l', 'left'], ['r', 'right']]) if (s.bd[k]) css += `border-${side}:1px solid #222;`;
  return css;
}

// карта объединений: covered[r][c] = true для скрытых ячеек, span[r][c] = [rows, cols] для главных
export function mergeMap(merges = []) {
  const covered = new Set(), span = new Map();
  for (const m of merges) {
    span.set(m.s.r + ',' + m.s.c, [m.e.r - m.s.r + 1, m.e.c - m.s.c + 1]);
    for (let r = m.s.r; r <= m.e.r; r++) for (let c = m.s.c; c <= m.e.c; c++) if (r !== m.s.r || c !== m.s.c) covered.add(r + ',' + c);
  }
  return { covered, span };
}

// HTML-таблица листа (для PDF/картинки/веб-страницы)
export function sheetHtml(sheet, values) {
  const rows = values;
  let nR = rows.length; while (nR && !(rows[nR - 1] || []).some((v) => v !== '' && v != null) && !(sheet.st?.[nR - 1] || []).some((s) => s && (s.bg || s.bd))) nR--;
  let nC = 0;
  for (let r = 0; r < nR; r++) { const row = rows[r] || [], srow = sheet.st?.[r] || []; for (let c = Math.max(row.length, srow.length) - 1; c >= nC; c--) if ((row[c] !== '' && row[c] != null) || (srow[c] && (srow[c].bg || srow[c].bd))) { nC = c + 1; break; } }
  for (const m of sheet.merges || []) { nC = Math.max(nC, m.e.c + 1); }
  const { covered, span } = mergeMap(sheet.merges);
  const plain = !(sheet.st || []).some((r) => r && r.some((s) => s && s.bd));
  const widths = Array.from({ length: nC }, (_, c) => (sheet.colW?.[c] ? ptToPx(sheet.colW[c]) : 90));
  let h = `<table class="xl${plain ? ' plain' : ''}" style="width:${widths.reduce((x, y) => x + y, 0)}px"><colgroup>`;
  for (let c = 0; c < nC; c++) h += `<col style="width:${widths[c]}px">`;
  h += '</colgroup>';
  for (let r = 0; r < nR; r++) {
    h += `<tr${sheet.rowH?.[r] ? ` style="height:${ptToPx(sheet.rowH[r])}px"` : ''}>`;
    for (let c = 0; c < nC; c++) {
      const k = r + ',' + c; if (covered.has(k)) continue;
      const sp = span.get(k), v = rows[r]?.[c];
      const nxt = rows[r]?.[c + 1], spill = !sp && !sheet.st?.[r]?.[c]?.wrap && (nxt === undefined || nxt === '') && typeof v !== 'number';
      h += `<td${sp ? ` rowspan="${sp[0]}" colspan="${sp[1]}"` : ''} style="${cellCss(sheet.st?.[r]?.[c])}${typeof v === 'number' && !sheet.st?.[r]?.[c]?.h ? 'text-align:right;' : ''}${spill ? 'overflow:visible;' : ''}">${esc(fmt(v))}</td>`;
    }
    h += '</tr>';
  }
  return h + '</table>';
}
const fmt = (v) => (typeof v === 'number' ? (Number.isInteger(v) ? String(v) : String(+v.toFixed(10)).replace('.', ',')) : String(v ?? ''));

// стиль редактора → стиль xlsx-js-style
function toXs(s) {
  if (!s) return undefined;
  const o = {}, font = {}, al = {};
  if (s.b) font.bold = true; if (s.i) font.italic = true; if (s.u) font.underline = true; if (s.s) font.strike = true;
  if (s.sz) font.sz = s.sz; if (s.color) font.color = { rgb: s.color };
  if (Object.keys(font).length) o.font = font;
  if (s.bg) o.fill = { patternType: 'solid', fgColor: { rgb: s.bg } };
  if (s.h) al.horizontal = s.h; if (s.v) al.vertical = s.v; if (s.wrap) al.wrapText = true;
  if (Object.keys(al).length) o.alignment = al;
  if (s.bd) { const side = { style: 'thin', color: { rgb: '000000' } }, b = {}; if (s.bd.t) b.top = side; if (s.bd.b) b.bottom = side; if (s.bd.l) b.left = side; if (s.bd.r) b.right = side; if (Object.keys(b).length) o.border = b; }
  return Object.keys(o).length ? o : undefined;
}

// лист → worksheet (с формулами и оформлением); ev(r,c) — вычисленное значение формулы
export function sheetToWs(sheet, ev) {
  const ws = {}; let maxR = 0, maxC = 0;
  const nR = Math.max(sheet.rows.length, sheet.st?.length || 0);
  for (let r = 0; r < nR; r++) {
    const row = sheet.rows[r] || [], srow = sheet.st?.[r] || [];
    for (let c = 0; c < Math.max(row.length, srow.length); c++) {
      const raw = row[c], s = toXs(srow[c]);
      if ((raw === '' || raw == null) && !s) continue;
      const ref = XLSX.utils.encode_cell({ r, c });
      let cell;
      if (typeof raw === 'string' && raw.startsWith('=') && raw.length > 1) { const v = ev(r, c); cell = typeof v === 'number' ? { t: 'n', v, f: raw.slice(1) } : { t: 's', v: String(v), f: raw.slice(1) }; }
      else if (typeof raw === 'number') cell = { t: 'n', v: raw };
      else if (raw != null && /^-?\d+([.,]\d+)?$/.test(String(raw).trim()) && !/^0\d/.test(String(raw).trim())) cell = { t: 'n', v: Number(String(raw).trim().replace(',', '.')) };
      else cell = { t: 's', v: raw == null ? '' : String(raw) };
      if (s) cell.s = s;
      ws[ref] = cell; maxR = Math.max(maxR, r); maxC = Math.max(maxC, c);
    }
  }
  ws['!ref'] = XLSX.utils.encode_range({ s: { r: 0, c: 0 }, e: { r: maxR, c: maxC } });
  if (sheet.colW?.some(Boolean)) ws['!cols'] = Array.from({ length: Math.max(sheet.colW.length, maxC + 1) }, (_, i) => (sheet.colW[i] ? { width: Math.max(1, Math.round((ptToPx(sheet.colW[i]) - 5) / 7 * 100) / 100) } : {}));
  if (sheet.rowH?.some(Boolean)) ws['!rows'] = Array.from({ length: sheet.rowH.length }, (_, i) => (sheet.rowH[i] ? { hpt: sheet.rowH[i] } : {}));
  if (sheet.merges?.length) ws['!merges'] = sheet.merges;
  return ws;
}

// HTML-таблица (из Word) → лист с оформлением
export function domTableToSheet(table) {
  const rows = [], st = [], merges = [], taken = new Set();
  [...table.querySelectorAll('tr')].forEach((tr, r) => {
    rows[r] ||= []; st[r] ||= [];
    let c = 0;
    for (const td of tr.children) {
      while (taken.has(r + ',' + c)) c++;
      const rs = +td.getAttribute('rowspan') || 1, cs = +td.getAttribute('colspan') || 1;
      rows[r][c] = td.innerText.replace(/\n+/g, '\n').trim();
      const head = r === 0 || td.tagName === 'TH';
      st[r][c] = { bd: { t: 1, b: 1, l: 1, r: 1 }, wrap: true, v: 'center', ...(head ? { b: true, bg: 'DDEBF7' } : {}) };
      if (td.querySelector('b,strong') && td.innerText.trim() === (td.querySelector('b,strong').innerText || '').trim()) st[r][c].b = true;
      if (rs > 1 || cs > 1) merges.push({ s: { r, c }, e: { r: r + rs - 1, c: c + cs - 1 } });
      for (let i = 0; i < rs; i++) for (let j = 0; j < cs; j++) { taken.add((r + i) + ',' + (c + j)); if (i || j) { (st[r + i] ||= [])[c + j] = { bd: { t: 1, b: 1, l: 1, r: 1 } }; } }
      c += cs;
    }
  });
  const nC = Math.max(...rows.map((r) => r.length), 1);
  const colW = Array.from({ length: nC }, (_, c) => Math.min(260, Math.max(48, ...rows.map((r) => Math.max(...String(r[c] ?? '').split('\n').map((l) => l.length)) * 6 + 12))));
  return { rows, st, merges, colW, rowH: [] };
}

// ---------- изменение структуры с сохранением оформления ----------
const ensure = (arr, n) => { while (arr.length < n) arr.push(undefined); return arr; };
export function insertRow(sheet, r) {
  ensure(sheet.rows, r).splice(r, 0, []); if (sheet.st) ensure(sheet.st, r).splice(r, 0, sheet.st[r] ? sheet.st[r].map((s) => (s ? { ...s } : s)) : undefined);
  if (sheet.rowH) ensure(sheet.rowH, r).splice(r, 0, undefined);
  for (const m of sheet.merges || []) { if (m.s.r >= r) m.s.r++; if (m.e.r >= r) m.e.r++; }
}
export function deleteRow(sheet, r) {
  sheet.rows.splice(r, 1); sheet.st?.splice(r, 1); sheet.rowH?.splice(r, 1);
  sheet.merges = (sheet.merges || []).filter((m) => !(m.s.r === r && m.e.r === r)).map((m) => ({ s: { r: m.s.r > r ? m.s.r - 1 : m.s.r, c: m.s.c }, e: { r: m.e.r >= r ? m.e.r - 1 : m.e.r, c: m.e.c } })).filter((m) => m.e.r >= m.s.r && (m.e.r > m.s.r || m.e.c > m.s.c));
}
export function insertCol(sheet, c) {
  for (const row of sheet.rows) if (row && row.length > c) row.splice(c, 0, '');
  for (const row of sheet.st || []) if (row && row.length > c) row.splice(c, 0, row[c] ? { ...row[c] } : undefined);
  if (sheet.colW && sheet.colW.length > c) sheet.colW.splice(c, 0, sheet.colW[c]);
  for (const m of sheet.merges || []) { if (m.s.c >= c) m.s.c++; if (m.e.c >= c) m.e.c++; }
}
export function deleteCol(sheet, c) {
  for (const row of sheet.rows) row?.splice(c, 1);
  for (const row of sheet.st || []) row?.splice(c, 1);
  sheet.colW?.splice(c, 1);
  sheet.merges = (sheet.merges || []).filter((m) => !(m.s.c === c && m.e.c === c)).map((m) => ({ s: { r: m.s.r, c: m.s.c > c ? m.s.c - 1 : m.s.c }, e: { r: m.e.r, c: m.e.c >= c ? m.e.c - 1 : m.e.c } })).filter((m) => m.e.c >= m.s.c && (m.e.r > m.s.r || m.e.c > m.s.c));
}
