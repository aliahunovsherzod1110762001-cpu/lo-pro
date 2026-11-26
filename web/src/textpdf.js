// Настоящий текстовый PDF (текст можно выделять, искать, читать вслух) из HTML книги или документа.
// Шрифт Liberation Serif (SIL OFL 1.1) встроен в приложение; в PDF попадают только нужные буквы.
const PAGE = { w: 595.28, h: 841.89, l: 62, r: 52, t: 60, b: 60 };
const BASE = 12, LH = 1.38;
const FONT_FILES = { normal: 'LiberationSerif-Regular.ttf', bold: 'LiberationSerif-Bold.ttf', italic: 'LiberationSerif-Italic.ttf', bolditalic: 'LiberationSerif-BoldItalic.ttf' };
const fontCache = {};
async function loadFont(style) {
  if (!fontCache[style]) fontCache[style] = fetch('./fonts/' + FONT_FILES[style]).then((r) => { if (!r.ok) throw new Error('шрифт не найден'); return r.arrayBuffer(); }).then((buf) => {
    const u = new Uint8Array(buf); let s = ''; for (let i = 0; i < u.length; i += 0x8000) s += String.fromCharCode.apply(null, u.subarray(i, i + 0x8000)); return btoa(s);
  });
  return fontCache[style];
}
const fstyle = (b, i) => (b && i ? 'bolditalic' : b ? 'bold' : i ? 'italic' : 'normal');
const BLOCK = new Set(['P', 'DIV', 'H1', 'H2', 'H3', 'H4', 'H5', 'H6', 'LI', 'UL', 'OL', 'BLOCKQUOTE', 'PRE', 'TABLE', 'HR', 'IMG', 'SECTION', 'ARTICLE', 'HEADER', 'FOOTER', 'FIGURE', 'FIGCAPTION', 'DL', 'DT', 'DD', 'TR', 'TBODY', 'THEAD', 'CENTER', 'ASIDE', 'NAV', 'MAIN']);
const HEAD = { H1: [20, 18, 10], H2: [16.5, 16, 8], H3: [14, 12, 6], H4: [12.5, 10, 4], H5: [12, 8, 4], H6: [12, 8, 4] };

function isBoldEl(el) { return /^(B|STRONG|TH)$/.test(el.tagName) || /^(H[1-6])$/.test(el.tagName) || /font-weight:\s*(bold|[6-9]00)/i.test(el.getAttribute?.('style') || ''); }
function isItalicEl(el) { return /^(I|EM|CITE|DFN|VAR)$/.test(el.tagName) || /font-style:\s*italic/i.test(el.getAttribute?.('style') || ''); }

// собирает «отрезки» текста с оформлением из строчного содержимого
function collectRuns(node, st, out) {
  for (const n of node.childNodes) {
    if (n.nodeType === 3) { const t = n.textContent.replace(/[\s ]+/g, (m) => (m.includes(' ') && !/\s/.test(m.replace(/ /g, '')) ? ' ' : ' ')); if (t) out.push({ t, b: st.b, i: st.i, sup: st.sup }); continue; }
    if (n.nodeType !== 1) continue;
    const tag = n.tagName;
    if (tag === 'BR') { out.push({ br: true }); continue; }
    if (tag === 'IMG' || tag === 'SCRIPT' || tag === 'STYLE') continue;
    collectRuns(n, { b: st.b || isBoldEl(n), i: st.i || isItalicEl(n), sup: st.sup || tag === 'SUP' }, out);
  }
  return out;
}

export async function htmlToTextPdf(html, { title = '', author = '', onProgress } = {}) {
  const { jsPDF } = await import('jspdf');
  const pdf = new jsPDF({ unit: 'pt', format: 'a4', compress: true });
  const fonts = await Promise.all(Object.keys(FONT_FILES).map(async (k) => [k, await loadFont(k)]));
  for (const [k, b64] of fonts) { pdf.addFileToVFS(FONT_FILES[k], b64); pdf.addFont(FONT_FILES[k], 'LS', k); }
  pdf.setProperties({ title: title || '', author: author || '', creator: 'Lo Pro Документ' });
  const CW = PAGE.w - PAGE.l - PAGE.r;
  let y = PAGE.t, page = 1;
  const newPage = () => { pdf.addPage(); page++; y = PAGE.t; };
  const room = () => PAGE.h - PAGE.b - y;
  const setF = (b, i, size) => { pdf.setFont('LS', fstyle(b, i)); pdf.setFontSize(size); };
  const wcache = new Map();
  const width = (t, b, i, size) => { const k = (b ? 'b' : '') + (i ? 'i' : '') + t; let w = wcache.get(k); if (w == null) { setF(b, i, 1); w = pdf.getTextWidth(t); if (wcache.size < 50000) wcache.set(k, w); } return w * size; };

  // абзац: перенос по словам, выравнивание
  function paragraph(runs, { size = BASE, align = 'justify', indent = 0, first = 0, before = 0, after = 6, bold = false, italic = false, keepNext = false }) {
    const lh = size * LH;
    // слова
    const words = []; let cur = null;
    const flush = () => { if (cur && cur.parts.length) words.push(cur); cur = null; };
    for (const r of runs) {
      if (r.br) { flush(); words.push({ br: true }); continue; }
      const pieces = r.t.split(/( )/);
      for (const p of pieces) {
        if (p === ' ') { if (cur) cur.space = true; flush(); continue; }
        if (!p) continue;
        if (!cur) cur = { parts: [], space: false };
        cur.parts.push({ t: p, b: r.b || bold, i: r.i || italic, sup: r.sup });
      }
    }
    flush();
    if (!words.length) return;
    const ww = (w) => w.parts.reduce((s, p) => s + width(p.t, p.b, p.i, p.sup ? size * 0.7 : size), 0);
    const sp = width(' ', false, false, size);
    // строки
    const lines = []; let line = [], lw = 0, maxW = CW - indent - first;
    const push = (hard) => { lines.push({ words: line, w: lw, hard, maxW }); line = []; lw = 0; maxW = CW - indent; };
    for (const w of words) {
      if (w.br) { push(true); continue; }
      w.w = ww(w);
      if (w.w > maxW) { // очень длинное слово — режем по буквам
        if (line.length) push(false);
        let part = { parts: [], w: 0 };
        for (const p of w.parts) for (const ch of p.t) { const cw = width(ch, p.b, p.i, size); if (part.w + cw > maxW && part.parts.length) { line = [part]; lw = part.w; push(false); part = { parts: [], w: 0 }; } part.parts.push({ ...p, t: ch }); part.w += cw; }
        line = [part]; lw = part.w; continue;
      }
      const add = (line.length ? sp : 0) + w.w;
      if (lw + add > maxW && line.length) push(false);
      lw += (line.length ? sp : 0) + w.w; line.push(w);
    }
    if (line.length) push(true);
    // вывод
    if (y > PAGE.t + 1) y += before;
    const need = Math.min(lines.length, keepNext ? lines.length + 3 : 2) * lh;
    if (room() < need) newPage();
    lines.forEach((ln, li) => {
      if (room() < lh) newPage();
      const x0 = PAGE.l + indent + (li === 0 ? first : 0);
      let x = x0, gap = sp;
      const free = ln.maxW - ln.w;
      if (align === 'center') x += free / 2; else if (align === 'right') x += free;
      else if (align === 'justify' && !ln.hard && ln.words.length > 1 && free < ln.maxW * 0.35) gap = sp + free / (ln.words.length - 1);
      const base = y + size * 0.95;
      ln.words.forEach((w, wi) => {
        let xx = x;
        w.parts.forEach((p, pi) => {
          const sz = p.sup ? size * 0.7 : size; setF(p.b, p.i, sz);
          const last = pi === w.parts.length - 1 && wi < ln.words.length - 1;
          pdf.text(p.t + (last ? ' ' : ''), xx, p.sup ? base - size * 0.35 : base);
          xx += width(p.t, p.b, p.i, sz);
        });
        x += w.w + gap;
      });
      y += lh;
    });
    y += after;
  }

  async function image(img) {
    const src = img.getAttribute('src'); if (!src) return;
    try {
      const im = await new Promise((res, rej) => { const i = new Image(); i.onload = () => res(i); i.onerror = rej; i.src = src; });
      let w = im.naturalWidth * 0.75, h = im.naturalHeight * 0.75;
      const k = Math.min(1, CW / w, (PAGE.h - PAGE.t - PAGE.b) / h); w *= k; h *= k;
      if (w < 2 || h < 2) return;
      if (room() < h) newPage();
      const cv = document.createElement('canvas'); cv.width = Math.min(im.naturalWidth, 1600); cv.height = Math.round(cv.width * im.naturalHeight / im.naturalWidth);
      const g = cv.getContext('2d'); g.fillStyle = '#fff'; g.fillRect(0, 0, cv.width, cv.height); g.drawImage(im, 0, 0, cv.width, cv.height);
      pdf.addImage(cv.toDataURL('image/jpeg', 0.85), 'JPEG', PAGE.l + (CW - w) / 2, y, w, h);
      y += h + 8;
    } catch (e) { /* картинка не загрузилась — пропускаем */ }
  }

  function table(tb) {
    const rows = [...tb.querySelectorAll(':scope > tr, :scope > tbody > tr, :scope > thead > tr, :scope > tfoot > tr')];
    if (!rows.length) return;
    const cells = rows.map((r) => [...r.children].filter((c) => /^T[DH]$/.test(c.tagName)));
    const n = Math.max(...cells.map((c) => c.length)); if (!n) return;
    const size = n > 6 ? 8.5 : n > 4 ? 9.5 : 10.5, lh = size * 1.25, pad = 3;
    // ширина столбцов по объёму текста
    const len = Array(n).fill(4);
    cells.forEach((r) => r.forEach((c, j) => { len[j] = Math.max(len[j], Math.min(40, c.textContent.trim().length)); }));
    const tot = len.reduce((a, b) => a + b, 0); const cw = len.map((l) => (CW * l) / tot);
    pdf.setLineWidth(0.5); pdf.setDrawColor(120);
    if (y > PAGE.t + 1) y += 4;
    for (let ri = 0; ri < cells.length; ri++) {
      const r = cells[ri];
      const lay = r.map((c, j) => {
        const bold = c.tagName === 'TH';
        setF(bold, false, size);
        const txt = c.innerText != null && c.isConnected ? c.innerText : c.textContent;
        const lines = String(txt).trim().split('\n').flatMap((l) => pdf.splitTextToSize(l.replace(/\s+/g, ' '), Math.max(10, cw[j] - pad * 2)));
        return { lines, bold };
      });
      const rh = Math.max(...lay.map((l) => l.lines.length), 1) * lh + pad * 2;
      if (room() < rh && y > PAGE.t + 1) newPage();
      let x = PAGE.l;
      lay.forEach((l, j) => {
        pdf.rect(x, y, cw[j], rh);
        setF(l.bold, false, size);
        l.lines.forEach((t, k) => pdf.text(t, x + pad, y + pad + size * 0.95 + k * lh));
        x += cw[j];
      });
      for (let j = lay.length; j < n; j++) { pdf.rect(x, y, cw[j], rh); x += cw[j]; }
      y += rh;
    }
    y += 8;
  }

  // обход блоков
  const root = document.createElement('div'); root.innerHTML = html;
  const all = root.querySelectorAll('*').length || 1; let done = 0, lastTick = 0;
  async function walk(node, ctx) {
    let inline = [];
    const flushInline = () => { if (inline.length) { const runs = []; inline.forEach((n) => (n.nodeType === 3 ? runs.push({ t: n.textContent.replace(/\s+/g, ' ') }) : collectRuns({ childNodes: [n] }, { b: ctx.b, i: ctx.i }, runs))); if (runs.some((r) => r.t && r.t.trim())) paragraph(runs, { ...ctx.p }); inline = []; } };
    for (const n of [...node.childNodes]) {
      if (n.nodeType === 3) { if (n.textContent.trim() || inline.length) inline.push(n); continue; }
      if (n.nodeType !== 1) continue;
      if (!BLOCK.has(n.tagName)) { if (n.querySelector && n.querySelector('img,table,p,div,h1,h2,h3,li')) { flushInline(); await walk(n, ctx); } else inline.push(n); continue; }
      flushInline();
      done += n.querySelectorAll('*').length + 1;
      if (onProgress && Date.now() - lastTick > 300) { lastTick = Date.now(); onProgress(Math.min(0.99, done / all), page); await new Promise((r) => setTimeout(r, 0)); }
      const tag = n.tagName; const style = n.getAttribute('style') || '';
      const al = /text-align:\s*center/i.test(style) || n.getAttribute('align') === 'center' || tag === 'CENTER' ? 'center' : /text-align:\s*right/i.test(style) ? 'right' : null;
      if (HEAD[tag]) { const [sz, bf, af] = HEAD[tag]; paragraph(collectRuns(n, { b: true, i: false }, []), { size: sz, align: al || (tag === 'H1' || tag === 'H2' ? 'center' : 'left'), before: bf, after: af, bold: true, keepNext: true }); }
      else if (tag === 'P' || tag === 'DT' || tag === 'FIGCAPTION') {
        if (n.querySelector('img,table')) { await walk(n, ctx); continue; }
        paragraph(collectRuns(n, { b: ctx.b || isBoldEl(n), i: ctx.i || isItalicEl(n) }, []), { ...ctx.p, align: al || ctx.p.align });
      } else if (tag === 'IMG') await image(n);
      else if (tag === 'TABLE') table(n);
      else if (tag === 'HR') { if (room() < 12) newPage(); pdf.setDrawColor(150); pdf.line(PAGE.l + CW * 0.3, y + 5, PAGE.l + CW * 0.7, y + 5); y += 12; }
      else if (tag === 'UL' || tag === 'OL') {
        let k = +(n.getAttribute('start') || 1);
        for (const li of n.children) {
          if (li.tagName !== 'LI') continue;
          const mark = tag === 'OL' ? `${k++}.` : '•';
          const sub = [...li.children].filter((c) => c.tagName === 'UL' || c.tagName === 'OL');
          sub.forEach((s) => s.remove());
          const runs = collectRuns(li, { b: ctx.b, i: ctx.i }, []);
          paragraph([{ t: mark + ' ' }, ...runs], { ...ctx.p, indent: ctx.p.indent + 18, first: -12, align: 'left', after: 3 });
          for (const s of sub) await walk({ childNodes: [s] }, { ...ctx, p: { ...ctx.p, indent: ctx.p.indent + 18 } });
        }
        y += 3;
      } else if (tag === 'BLOCKQUOTE' || tag === 'DD') await walk(n, { ...ctx, i: tag === 'BLOCKQUOTE' || ctx.i, p: { ...ctx.p, indent: ctx.p.indent + 24 } });
      else if (tag === 'PRE') paragraph(n.textContent.split('\n').flatMap((l, i) => (i ? [{ br: true }, { t: l }] : [{ t: l }])), { ...ctx.p, align: 'left', size: BASE - 1 });
      else await walk(n, { ...ctx, p: { ...ctx.p, align: al || ctx.p.align } });
    }
    flushInline();
  }
  await walk(root, { b: false, i: false, p: { size: BASE, align: 'justify', indent: 0, first: 0, before: 0, after: 6 } });
  // номера страниц
  const total = pdf.getNumberOfPages();
  for (let i = 1; i <= total; i++) { pdf.setPage(i); setF(false, false, 9); pdf.setTextColor(120); pdf.text(String(i), PAGE.w / 2, PAGE.h - 30, { align: 'center' }); }
  pdf.setTextColor(0);
  return pdf.output('blob');
}
