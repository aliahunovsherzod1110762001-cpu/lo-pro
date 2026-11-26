// Распознавание таблиц в PDF: по нарисованным линиям/заливкам строится сетка ячеек,
// текст раскладывается по ячейкам, переносятся заливка, жирность, цвет и выравнивание.
// Результат: { rows, st, cols, rowH, merges } — формат листа редактора.

const T = 2.5; // допуск в пунктах

function mul(m, n) { // произведение матриц PDF [a b c d e f]
  return [m[0] * n[0] + m[2] * n[1], m[1] * n[0] + m[3] * n[1], m[0] * n[2] + m[2] * n[3], m[1] * n[2] + m[3] * n[3],
    m[0] * n[4] + m[2] * n[5] + m[4], m[1] * n[4] + m[3] * n[5] + m[5]];
}
const apply = (m, x, y) => [m[0] * x + m[2] * y + m[4], m[1] * x + m[3] * y + m[5]];
const hex = (rgb) => rgb.map((v) => Math.round(v).toString(16).padStart(2, '0')).join('').toUpperCase();
const lum = (h) => { const n = parseInt(h, 16); return (0.299 * (n >> 16) + 0.587 * ((n >> 8) & 255) + 0.114 * (n & 255)) / 255; };

function cluster(vals, tol = T) {
  const s = [...vals].sort((a, b) => a - b), out = [];
  for (const v of s) { const last = out[out.length - 1]; if (last && v - last.max <= tol) { last.sum += v; last.n++; last.max = v; } else out.push({ sum: v, n: 1, max: v }); }
  return out.map((c) => c.sum / c.n);
}

// ---------- геометрия страницы ----------
async function pageGeometry(page, OPS, viewport) {
  const ol = await page.getOperatorList();
  const H = [], V = [], fills = [];
  let ctm = viewport.transform.slice(); const stack = [];
  let fillColor = '000000';
  let pending = []; // подпути текущего пути: {rect:[x0,y0,x1,y1]} | {seg:[x0,y0,x1,y1]}
  const addLine = (x0, y0, x1, y1) => {
    if (Math.abs(y0 - y1) < 1.2 && Math.abs(x1 - x0) > 6) H.push({ y: (y0 + y1) / 2, a: Math.min(x0, x1), b: Math.max(x0, x1) });
    else if (Math.abs(x0 - x1) < 1.2 && Math.abs(y1 - y0) > 6) V.push({ x: (x0 + x1) / 2, a: Math.min(y0, y1), b: Math.max(y0, y1) });
  };
  const rectEdges = ([x0, y0, x1, y1]) => { addLine(x0, y0, x1, y0); addLine(x0, y1, x1, y1); addLine(x0, y0, x0, y1); addLine(x1, y0, x1, y1); };
  for (let i = 0; i < ol.fnArray.length; i++) {
    const fn = ol.fnArray[i], a = ol.argsArray[i];
    if (fn === OPS.save) stack.push(ctm);
    else if (fn === OPS.restore) ctm = stack.pop() || ctm;
    else if (fn === OPS.transform) ctm = mul(ctm, a);
    else if (fn === OPS.paintFormXObjectBegin) { stack.push(ctm); if (a && a[0]) ctm = mul(ctm, a[0]); }
    else if (fn === OPS.paintFormXObjectEnd) ctm = stack.pop() || ctm;
    else if (fn === OPS.setFillRGBColor) fillColor = hex(Array.from(a));
    else if (fn === OPS.constructPath) {
      const ops = a[0], args = a[1]; let k = 0, cur = null, start = null;
      for (const op of ops) {
        if (op === OPS.rectangle) {
          const [x, y, w, h] = args.slice(k, k + 4); k += 4;
          const p = [apply(ctm, x, y), apply(ctm, x + w, y + h)];
          pending.push({ rect: [Math.min(p[0][0], p[1][0]), Math.min(p[0][1], p[1][1]), Math.max(p[0][0], p[1][0]), Math.max(p[0][1], p[1][1])] });
        } else if (op === OPS.moveTo) { cur = start = apply(ctm, args[k], args[k + 1]); k += 2; }
        else if (op === OPS.lineTo) { const p = apply(ctm, args[k], args[k + 1]); k += 2; if (cur) pending.push({ seg: [cur[0], cur[1], p[0], p[1]] }); cur = p; }
        else if (op === OPS.curveTo) k += 6; else if (op === OPS.curveTo2 || op === OPS.curveTo3) k += 4;
        else if (op === OPS.closePath) { if (cur && start) pending.push({ seg: [cur[0], cur[1], start[0], start[1]] }); cur = start; }
      }
    } else if (fn >= OPS.stroke && fn <= OPS.endPath) {
      const stroke = [OPS.stroke, OPS.closeStroke, OPS.fillStroke, OPS.eoFillStroke, OPS.closeFillStroke, OPS.closeEOFillStroke].includes(fn);
      const fill = [OPS.fill, OPS.eoFill, OPS.fillStroke, OPS.eoFillStroke, OPS.closeFillStroke, OPS.closeEOFillStroke].includes(fn);
      for (const p of pending) {
        if (p.seg && stroke) addLine(...p.seg);
        if (p.rect) {
          const [x0, y0, x1, y1] = p.rect, w = x1 - x0, h = y1 - y0;
          if (w < 2.5 || h < 2.5) { if (stroke || fill) addLine(x0, (y0 + y1) / 2, x1, (y0 + y1) / 2), addLine((x0 + x1) / 2, y0, (x0 + x1) / 2, y1); } // тонкий прямоугольник = линия
          else {
            if (stroke) rectEdges(p.rect);
            if (fill && fillColor !== 'FFFFFF' && w * h < viewport.width * viewport.height * 0.8) { fills.push({ r: p.rect, c: fillColor }); rectEdges(p.rect); }
          }
        }
      }
      pending = [];
    }
  }
  return { H, V, fills };
}

// ---------- текст страницы ----------
async function pageText(page, viewport) {
  const tc = await page.getTextContent();
  const items = [];
  for (const it of tc.items) {
    if (!it.str || !it.str.trim()) continue;
    const m = mul(viewport.transform, it.transform);
    const fs = Math.hypot(m[2], m[3]) || 10;
    const w = it.width * viewport.scale;
    if (Math.abs(m[1]) > 0.1 * fs) continue; // повёрнутый текст пропускаем
    let bold = false;
    try { const f = page.commonObjs.get(it.fontName); bold = !!(f && (f.bold || f.black || /bold|black|heavy|semibold/i.test(f.name || ''))); } catch (e) { /* шрифт ещё не загружен */ }
    items.push({ s: it.str, x0: m[4], x1: m[4] + w, base: m[5], top: m[5] - fs * 0.85, bot: m[5] + fs * 0.2, fs, bold });
  }
  return items;
}

// группировка элементов текста в строки и склейка
function linesOf(items) {
  const s = [...items].sort((a, b) => a.base - b.base || a.x0 - b.x0), lines = [];
  for (const it of s) {
    const l = lines.find((L) => Math.abs(L.base - it.base) < it.fs * 0.45);
    if (l) { l.items.push(it); l.x0 = Math.min(l.x0, it.x0); l.x1 = Math.max(l.x1, it.x1); }
    else lines.push({ base: it.base, items: [it], x0: it.x0, x1: it.x1, fs: it.fs });
  }
  for (const l of lines) {
    l.items.sort((a, b) => a.x0 - b.x0);
    let t = '', prev = null;
    for (const it of l.items) {
      if (prev && it.x0 - prev.x1 > it.fs * 0.18 && !t.endsWith(' ') && !it.s.startsWith(' ')) t += ' ';
      t += it.s; prev = it;
    }
    l.text = t.replace(/\s+/g, ' ').trim();
  }
  return lines.sort((a, b) => a.base - b.base);
}
function joinCellLines(lines, cellX0, cellX1) {
  const widest = Math.max(...lines.map((l) => l.x1 - l.x0));
  const wRight = (l) => l.x0 + widest; // правый край самой широкой строки при том же начале
  const full = (cellX1 - cellX0) - widest < 12 + (lines[0]?.fs || 9); // текст занимает почти всю ширину ячейки
  let out = '';
  lines.forEach((l, i) => {
    if (i === 0) { out = l.text; return; }
    const prev = lines[i - 1];
    const fillsLine = (prev.x1 - prev.x0) > widest - prev.fs * 0.35;
    // слово/число разрезано посреди: предыдущая строка заполнена до края, а ячейка узкая
    const cut = /[\p{L}\p{N}]$/u.test(prev.text) && /^[\p{L}\p{N}]/u.test(l.text) && fillsLine && full;
    const dash = /\p{N}-$/u.test(prev.text) && /^\p{N}/u.test(l.text); // «24-05-» + «2025»
    out += cut || dash ? l.text : ' ' + l.text;
  });
  return out;
}

// ---------- построение таблиц ----------
function buildTables(H, V, fills) {
  // объединяем линии в связные группы (таблицы)
  const segs = [...H.map((h) => ({ h: 1, ...h })), ...V.map((v) => ({ h: 0, ...v }))];
  const parent = segs.map((_, i) => i);
  const find = (i) => (parent[i] === i ? i : (parent[i] = find(parent[i])));
  const touch = (p, q) => {
    if (p.h && !q.h) return q.x >= p.a - T && q.x <= p.b + T && p.y >= q.a - T && p.y <= q.b + T;
    if (!p.h && q.h) return touch(q, p);
    if (p.h && q.h) return Math.abs(p.y - q.y) < T && p.a <= q.b + T && q.a <= p.b + T;
    return Math.abs(p.x - q.x) < T && p.a <= q.b + T && q.a <= p.b + T;
  };
  for (let i = 0; i < segs.length; i++) for (let j = i + 1; j < segs.length; j++) if (touch(segs[i], segs[j])) parent[find(i)] = find(j);
  const groups = {};
  segs.forEach((s, i) => (groups[find(i)] ||= []).push(s));
  const tables = [];
  for (const g of Object.values(groups)) {
    const hs = g.filter((s) => s.h), vs = g.filter((s) => !s.h);
    const ys = cluster(hs.map((s) => s.y)), xs = cluster(vs.map((s) => s.x));
    if (ys.length < 2 || xs.length < 2) continue;
    if (ys.length === 2 && xs.length === 2) continue; // одиночная рамка — не таблица
    const hasV = (x, y0, y1) => vs.some((s) => Math.abs(s.x - x) < T && s.a <= y0 + T && s.b >= y1 - T);
    const hasH = (y, x0, x1) => hs.some((s) => Math.abs(s.y - y) < T && s.a <= x0 + T && s.b >= x1 - T);
    tables.push({ xs, ys, hasV, hasH, x0: xs[0], x1: xs[xs.length - 1], y0: ys[0], y1: ys[ys.length - 1] });
  }
  // таблица, у которой нет вертикальных линий внутри, будет дополнена колонками по тексту (ниже)
  return tables.map((t) => ({ ...t, fills: fills.filter((f) => f.r[0] >= t.x0 - T && f.r[2] <= t.x1 + T && f.r[1] >= t.y0 - T && f.r[3] <= t.y1 + T) }));
}

function inferColumns(lines, x0, x1) { // колонки по промежуткам между текстом
  const segs = lines.flatMap((l) => l.items.map((i) => [i.x0, i.x1])).sort((a, b) => a[0] - b[0]);
  const bounds = [x0]; let end = -Infinity;
  for (const [a, b] of segs) { if (end > -Infinity && a - end > 12) bounds.push((a + end) / 2); end = Math.max(end, b); }
  bounds.push(x1);
  return bounds;
}

function tableToSheet(t, items, ink) {
  const nR = t.ys.length - 1, nC = t.xs.length - 1;
  const rows = Array.from({ length: nR }, () => Array(nC).fill(''));
  const st = Array.from({ length: nR }, () => Array(nC).fill(null));
  // объединённые ячейки: нет линии между соседями
  const owner = Array.from({ length: nR }, (_, r) => Array.from({ length: nC }, (_, c) => [r, c]));
  for (let r = 0; r < nR; r++) for (let c = 1; c < nC; c++) {
    const ym = [t.ys[r] + 1, t.ys[r + 1] - 1];
    if (!t.hasV(t.xs[c], ym[0], ym[1])) owner[r][c] = owner[r][c - 1];
  }
  for (let r = 1; r < nR; r++) for (let c = 0; c < nC; c++) {
    if (!t.hasH(t.ys[r], t.xs[c] + 1, t.xs[c + 1] - 1)) { const o = owner[r - 1][c]; if (owner[r][c][0] === r && owner[r][c][1] === c) owner[r][c] = o; }
  }
  const merges = [], seen = new Map();
  for (let r = 0; r < nR; r++) for (let c = 0; c < nC; c++) {
    const key = owner[r][c].join(',');
    const m = seen.get(key); if (m) { m.e = { r: Math.max(m.e.r, r), c: Math.max(m.e.c, c) }; } else seen.set(key, { s: { r: owner[r][c][0], c: owner[r][c][1] }, e: { r, c } });
  }
  for (const m of seen.values()) if (m.s.r !== m.e.r || m.s.c !== m.e.c) merges.push(m);
  // текст по ячейкам
  const buckets = new Map();
  for (const it of items) {
    const cx = (it.x0 + it.x1) / 2, cy = (it.top + it.bot) / 2;
    if (cx < t.x0 || cx > t.x1 || cy < t.y0 || cy > t.y1) continue;
    const c = t.xs.findIndex((x, i) => i < nC && cx >= x && cx <= t.xs[i + 1]);
    const r = t.ys.findIndex((y, i) => i < nR && cy >= y && cy <= t.ys[i + 1]);
    if (r < 0 || c < 0) continue;
    const [orr, oc] = owner[r][c]; const k = orr + ',' + oc;
    (buckets.get(k) || buckets.set(k, []).get(k)).push(it);
    it.used = true;
  }
  for (const [k, its] of buckets) {
    const [r, c] = k.split(',').map(Number);
    const m = merges.find((mm) => mm.s.r === r && mm.s.c === c);
    const cx0 = t.xs[c], cx1 = t.xs[(m ? m.e.c : c) + 1], cy0 = t.ys[r], cy1 = t.ys[(m ? m.e.r : r) + 1];
    const lines = linesOf(its);
    rows[r][c] = joinCellLines(lines, cx0, cx1);
    const lx0 = Math.min(...lines.map((l) => l.x0)), lx1 = Math.max(...lines.map((l) => l.x1));
    const left = lx0 - cx0, right = cx1 - lx1;
    const h = Math.abs(left - right) < Math.max(4, (cx1 - cx0) * 0.12) && left > 3 ? 'center' : right < left - 4 ? 'right' : 'left';
    const bold = its.filter((i) => i.bold).length > its.length / 2;
    const fsz = Math.round(its.reduce((s, i) => s + i.fs, 0) / its.length);
    st[r][c] = { ...(st[r][c] || {}), b: bold || undefined, h, wrap: true, sz: fsz, color: ink ? ink(lx0, Math.min(...lines.map((l) => l.base)) - fsz * 0.7, lx1, Math.max(...lines.map((l) => l.base)), cx0, cy0, cx1, cy1) : undefined };
  }
  // заливка и рамки
  for (let r = 0; r < nR; r++) for (let c = 0; c < nC; c++) {
    const mx = (t.xs[c] + t.xs[c + 1]) / 2, my = (t.ys[r] + t.ys[r + 1]) / 2;
    const f = [...t.fills].reverse().find((ff) => mx >= ff.r[0] - 1 && mx <= ff.r[2] + 1 && my >= ff.r[1] - 1 && my <= ff.r[3] + 1);
    const s = st[r][c] || {};
    if (f) { s.bg = f.c; if (!s.color && lum(f.c) < 0.5) s.color = 'FFFFFF'; }
    s.bd = { t: t.hasH(t.ys[r], t.xs[c] + 1, t.xs[c + 1] - 1), b: t.hasH(t.ys[r + 1], t.xs[c] + 1, t.xs[c + 1] - 1), l: t.hasV(t.xs[c], t.ys[r] + 1, t.ys[r + 1] - 1), r: t.hasV(t.xs[c + 1], t.ys[r] + 1, t.ys[r + 1] - 1) };
    s.v = 'center';
    st[r][c] = s;
  }
  const colW = t.xs.slice(1).map((x, i) => x - t.xs[i]);
  const rowH = t.ys.slice(1).map((y, i) => y - t.ys[i]);
  return { rows, st, colW, rowH, merges, y0: t.y0, y1: t.y1, x0: t.x0 };
}

// ---------- главная функция ----------
export async function pdfToSheet(pdf, pdfjsLib, onProgress) {
  const OPS = pdfjsLib.OPS;
  const blocks = []; // по порядку: {type:'table', ...} | {type:'line', text,...}
  for (let p = 1; p <= pdf.numPages; p++) {
    onProgress && onProgress(p, pdf.numPages);
    const page = await pdf.getPage(p);
    const viewport = page.getViewport({ scale: 1 });
    const { H, V, fills } = await pageGeometry(page, OPS, viewport);
    // рендер страницы — чтобы узнать цвет текста
    const k = 2, cv = document.createElement('canvas'); cv.width = Math.ceil(viewport.width * k); cv.height = Math.ceil(viewport.height * k);
    const ctx = cv.getContext('2d', { willReadFrequently: true });
    await page.render({ canvasContext: ctx, viewport: page.getViewport({ scale: k }) }).promise;
    const items = await pageText(page, viewport);
    const ink = (x0, y0, x1, y1) => { // цвет «чернил» внутри области текста
      const X = Math.max(0, Math.floor(x0 * k)), Y = Math.max(0, Math.floor(y0 * k)), W = Math.max(1, Math.ceil((x1 - x0) * k)), Hh = Math.max(1, Math.ceil((y1 - y0) * k));
      let d; try { d = ctx.getImageData(X, Y, Math.min(W, cv.width - X), Math.min(Hh, cv.height - Y)).data; } catch (e) { return undefined; }
      const hist = new Map();
      for (let i = 0; i < d.length; i += 4) { const key = (d[i] >> 4) << 8 | (d[i + 1] >> 4) << 4 | (d[i + 2] >> 4); hist.set(key, (hist.get(key) || 0) + 1); }
      const sorted = [...hist.entries()].sort((a, b) => b[1] - a[1]);
      if (sorted.length < 2) return undefined;
      const bg = sorted[0][0];
      const dist = (a, b) => Math.abs((a >> 8) - (b >> 8)) + Math.abs(((a >> 4) & 15) - ((b >> 4) & 15)) + Math.abs((a & 15) - (b & 15));
      const fg = sorted.slice(1).filter(([kk]) => dist(kk, bg) > 12).sort((a, b) => dist(b[0], bg) * Math.sqrt(b[1]) - dist(a[0], bg) * Math.sqrt(a[1]))[0];
      if (!fg) return undefined;
      const c = fg[0], h = [(c >> 8) * 17, ((c >> 4) & 15) * 17, (c & 15) * 17];
      const out = hex(h);
      return lum(out) < 0.25 && Math.max(...h) - Math.min(...h) < 40 ? undefined : out; // почти чёрный = обычный цвет
    };
    const tables = buildTables(H, V, fills).sort((a, b) => a.y0 - b.y0);
    for (const t of tables) {
      if (t.xs.length === 2) { // нет внутренних вертикальных линий — колонки по тексту
        const inside = items.filter((i) => (i.x0 + i.x1) / 2 > t.x0 && (i.x0 + i.x1) / 2 < t.x1 && (i.top + i.bot) / 2 > t.y0 && (i.top + i.bot) / 2 < t.y1);
        const xs = inferColumns(linesOf(inside), t.x0, t.x1);
        if (xs.length > 2) { const vx = new Set(xs); const old = t.hasV; t.xs = xs; t.hasV = (x, a, b) => vx.has(x) ? (x === xs[0] || x === xs[xs.length - 1] ? old(x, a, b) : false) : old(x, a, b); }
      }
      blocks.push({ type: 'table', page: p, ...tableToSheet(t, items, ink) });
    }
    // текст вне таблиц — строками (с разбиением на колонки по большим промежуткам)
    for (const l of linesOf(items.filter((i) => !i.used))) {
      const parts = []; let cur = null;
      for (const it of l.items) { if (cur && it.x0 - cur.x1 > it.fs * 2.5) { parts.push(cur); cur = null; } cur = cur ? { s: cur.s + (it.x0 - cur.x1 > it.fs * 0.18 ? ' ' : '') + it.s, x1: it.x1, b: cur.b && it.bold, fs: cur.fs } : { s: it.s, x1: it.x1, b: it.bold, fs: it.fs }; }
      if (cur) parts.push(cur);
      blocks.push({ type: 'line', page: p, y0: l.base - l.fs, cells: parts.map((pp) => ({ s: pp.s.replace(/\s+/g, ' ').trim(), b: pp.b, sz: Math.round(pp.fs) })) });
    }
    // сортировка блоков страницы сверху вниз
    const start = blocks.findIndex((b) => b.page === p);
    if (start >= 0) blocks.splice(start, blocks.length - start, ...blocks.slice(start).sort((a, b) => a.y0 - b.y0));
    page.cleanup();
  }
  // таблица, разрезанная по ширине на соседние страницы (одинаковые строки) — склеиваем по горизонтали
  const tablesOnly = blocks.filter((b) => b.type === 'table');
  for (let i = tablesOnly.length - 1; i > 0; i--) {
    const a = tablesOnly[i - 1], b = tablesOnly[i];
    if (b.page !== a.page + 1 || a.rowH.length !== b.rowH.length) continue;
    if (!a.rowH.every((h, j) => Math.abs(h - b.rowH[j]) < 3)) continue;
    const otherOnB = blocks.some((x) => x.page === b.page && x !== b && (x.type === 'table' || x.y0 > b.y0));
    if (otherOnB) continue;
    const off = a.colW.length;
    a.rows.forEach((r, j) => r.push(...b.rows[j])); a.st.forEach((r, j) => r.push(...b.st[j]));
    a.colW.push(...b.colW);
    a.merges.push(...b.merges.map((m) => ({ s: { r: m.s.r, c: m.s.c + off }, e: { r: m.e.r, c: m.e.c + off } })));
    blocks.splice(blocks.indexOf(b), 1);
  }
  // сборка листа
  const sheet = { rows: [], st: [], merges: [], colW: [], rowH: [] };
  let minX = Infinity;
  for (const b of blocks) if (b.type === 'table') minX = Math.min(minX, b.x0);
  let prevPage = 0;
  for (const b of blocks) {
    if (prevPage && b.page !== prevPage && sheet.rows.length) { sheet.rows.push([]); sheet.st.push([]); sheet.rowH.push(null); }
    prevPage = b.page;
    const r0 = sheet.rows.length;
    if (b.type === 'line') {
      sheet.rows.push(b.cells.map((c) => c.s)); sheet.st.push(b.cells.map((c) => ({ b: c.b || undefined, sz: c.sz }))); sheet.rowH.push(null);
    } else {
      b.rows.forEach((r, j) => { sheet.rows.push(r); sheet.st.push(b.st[j]); sheet.rowH.push(b.rowH[j]); });
      b.colW.forEach((w, j) => { sheet.colW[j] = Math.max(sheet.colW[j] || 0, w); });
      sheet.merges.push(...b.merges.map((m) => ({ s: { r: m.s.r + r0, c: m.s.c }, e: { r: m.e.r + r0, c: m.e.c } })));
    }
  }
  return sheet;
}
