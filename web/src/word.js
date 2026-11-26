// Word-подобный редактор: отображение страниц (docx-preview), сохранение в .docx по реальным стилям
import { esc } from './formats.js';

const PX2TW = 15; // 1 px = 15 twips (96 dpi)
const PT2TW = 20;

// ---------- отображение ----------
export async function renderDocx(buffer, container, styleContainer) {
  const { renderAsync } = await import('docx-preview');
  container.innerHTML = ''; styleContainer.innerHTML = '';
  await renderAsync(new Blob([buffer]), container, styleContainer, {
    className: 'docx', inWrapper: true, breakPages: true, ignoreLastRenderedPageBreak: true,
    renderHeaders: true, renderFooters: true, renderFootnotes: true, renderEndnotes: true,
    useBase64URL: true, experimental: true, ignoreWidth: false, ignoreHeight: false,
  });
  const w = container.querySelector('.docx-wrapper');
  w.querySelectorAll('section.docx').forEach(markPage);
  return w;
}
// HTML (новый документ, .doc, EPUB, FB2) → страница A4
export function makePages(html, container) {
  container.innerHTML = `<div class="docx-wrapper lp-pages"><section class="docx lp-page" style="padding: 56.7pt 42.5pt 56.7pt 85pt; width: 595.3pt; min-height: 841.9pt;"><article>${html || '<p><br></p>'}</article></section></div>`;
  const w = container.firstElementChild;
  markPage(w.querySelector('section.docx'));
  return w;
}
function markPage(sec) { // линии границ страниц внутри длинной секции
  const h = parseFloat(sec.style.minHeight) || 841.9;
  sec.style.setProperty('--pageh', h + 'pt');
  sec.classList.add('lp-sec');
}
export function setEditable(wrapper, on) {
  wrapper.querySelectorAll('section.docx > article').forEach((a) => { a.contentEditable = on; a.spellcheck = false; });
  wrapper.classList.toggle('editing', on);
}
export function pageCount(wrapper) {
  let n = 0;
  for (const s of wrapper.querySelectorAll('section.docx')) { const h = (parseFloat(s.style.minHeight) || 841.9) / 0.75; n += Math.max(1, Math.ceil((s.scrollHeight - 2) / h)); }
  return n;
}
export function stats(wrapper) {
  let t = ''; wrapper.querySelectorAll('section.docx > article').forEach((a) => { t += a.innerText + '\n'; });
  const words = (t.match(/[\p{L}\p{N}]+(?:[-'’][\p{L}\p{N}]+)*/gu) || []).length;
  return { words, chars: t.replace(/\s/g, '').length, pages: pageCount(wrapper) };
}

// ---------- нумерация списков docx-preview ----------
const ruleCache = new Map();
function beforeContent(cls) {
  if (ruleCache.has(cls)) return ruleCache.get(cls);
  let content = null;
  for (const sh of document.styleSheets) {
    let rules; try { rules = sh.cssRules; } catch (e) { continue; }
    for (const r of rules || []) if (r.selectorText && r.selectorText.replace('::', ':') === `p.${cls}:before`) { content = r.style.content; }
  }
  ruleCache.set(cls, content); return content;
}
const roman = (n) => { const m = [[1000, 'm'], [900, 'cm'], [500, 'd'], [400, 'cd'], [100, 'c'], [90, 'xc'], [50, 'l'], [40, 'xl'], [10, 'x'], [9, 'ix'], [5, 'v'], [4, 'iv'], [1, 'i']]; let s = ''; for (const [v, r] of m) while (n >= v) { s += r; n -= v; } return s; };
const alpha = (n) => { let s = ''; while (n > 0) { s = String.fromCharCode(97 + ((n - 1) % 26)) + s; n = Math.floor((n - 1) / 26); } return s; };
function fmtNum(n, f) {
  switch (f) { case 'lower-alpha': case 'lower-latin': return alpha(n); case 'upper-alpha': case 'upper-latin': return alpha(n).toUpperCase(); case 'lower-roman': return roman(n); case 'upper-roman': return roman(n).toUpperCase(); default: return String(n); }
}
export function listInfo(p) {
  const m = (p.className || '').match(/docx-num-(\d+)-(\d+)/); if (!m) return null;
  const c = beforeContent(m[0]) || '';
  const fm = c.match(/counter\([^,)]+,\s*([\w-]+)\)/);
  return { id: m[1], level: +m[2], numbered: /counter\(/.test(c), fmt: fm ? fm[1] : 'decimal', content: c };
}
// подставляет текст маркеров (для текста/книг)
function materializeLists(root) {
  const counters = {};
  for (const p of root.querySelectorAll('p')) {
    const li = listInfo(p); if (!li) continue;
    let marker = '•';
    if (li.numbered) {
      const key = li.id; counters[key] ||= [];
      counters[key][li.level] = (counters[key][li.level] || 0) + 1; counters[key].length = li.level + 1;
      marker = '';
      for (const m of li.content.matchAll(/"((?:[^"\\]|\\.)*)"|counter\(\s*docx-num-(\d+)-(\d+)\s*(?:,\s*([\w-]+))?\)/g)) {
        marker += m[1] !== undefined ? m[1].replace(/\\9|\\a/g, ' ').replace(/\\(.)/g, '$1') : fmtNum((counters[m[2]] || [])[+m[3]] || 1, m[4] || 'decimal');
      }
      marker = marker.trim() || String(counters[key][li.level]) + '.';
    } else { const b = li.content.replace(/"/g, '').replace(/\\(\w{1,6})\s?/g, (x, h) => String.fromCodePoint(parseInt(h, 16))).trim(); if (b && b !== 'none') marker = b; }
    p.insertBefore(document.createTextNode(marker + ' '), p.firstChild);
  }
}

// семантический HTML из страниц (для EPUB, FB2, текста, Excel)
export function semanticHtml(wrapper) {
  const out = document.createElement('div');
  wrapper.querySelectorAll('section.docx > article').forEach((a, i) => { if (i) out.appendChild(document.createElement('hr')); out.append(...a.cloneNode(true).childNodes); });
  materializeLists(out);
  for (const p of [...out.querySelectorAll('p[class]')]) {
    const m = p.className.match(/docx_(title|heading(\d))/); if (!m) continue;
    const h = document.createElement('h' + Math.min(6, m[1] === 'title' ? 1 : +m[2]));
    h.append(...p.childNodes); p.replaceWith(h);
  }
  out.querySelectorAll('.lp-pagebreak').forEach((x) => x.replaceWith(document.createElement('hr')));
  return out.innerHTML;
}

// ---------- сохранение в .docx ----------
const toHex = (c) => { const m = c && c.match(/rgba?\((\d+),\s*(\d+),\s*(\d+)(?:,\s*([\d.]+))?/); if (!m || (m[4] !== undefined && +m[4] < 0.1)) return null; return [m[1], m[2], m[3]].map((x) => (+x).toString(16).padStart(2, '0')).join('').toUpperCase(); };
const px = (v) => parseFloat(v) || 0;
const BLOCK = /^(P|H[1-6]|LI|DIV|BLOCKQUOTE|PRE|TABLE|UL|OL|SECTION|ARTICLE|HEADER|FOOTER|FIGURE)$/;

async function imageData(img) {
  try {
    const r = await fetch(img.src); const b = await r.blob();
    let type = (b.type.split('/')[1] || 'png').replace('jpeg', 'jpg');
    let data = new Uint8Array(await b.arrayBuffer());
    if (!['png', 'jpg', 'gif', 'bmp'].includes(type)) { // webp/svg → png
      const bmp = await createImageBitmap(b); const cv = document.createElement('canvas'); cv.width = bmp.width; cv.height = bmp.height; cv.getContext('2d').drawImage(bmp, 0, 0);
      data = new Uint8Array(await (await new Promise((res) => cv.toBlob(res, 'image/png'))).arrayBuffer()); type = 'png';
    }
    return { data, type };
  } catch (e) { return null; }
}

export async function buildDocxFromDom(wrapper) {
  const D = await import('docx');
  const ALIGN = { center: D.AlignmentType.CENTER, right: D.AlignmentType.RIGHT, end: D.AlignmentType.RIGHT, justify: D.AlignmentType.JUSTIFIED };
  const HEAD = [D.HeadingLevel.TITLE, D.HeadingLevel.HEADING_1, D.HeadingLevel.HEADING_2, D.HeadingLevel.HEADING_3, D.HeadingLevel.HEADING_4, D.HeadingLevel.HEADING_5, D.HeadingLevel.HEADING_6];
  const LF = { decimal: D.LevelFormat.DECIMAL, 'lower-alpha': D.LevelFormat.LOWER_LETTER, 'lower-latin': D.LevelFormat.LOWER_LETTER, 'upper-alpha': D.LevelFormat.UPPER_LETTER, 'upper-latin': D.LevelFormat.UPPER_LETTER, 'lower-roman': D.LevelFormat.LOWER_ROMAN, 'upper-roman': D.LevelFormat.UPPER_ROMAN };
  const numbering = new Map(); // reference → {numbered, fmt}
  let olN = 0;

  const runProps = (el, block) => {
    const cs = getComputedStyle(el), o = {};
    if (+cs.fontWeight >= 600 || cs.fontWeight === 'bold') o.bold = true;
    if (cs.fontStyle === 'italic') o.italics = true;
    let deco = '', bg = null, vert = null;
    for (let a = el; a && a !== block.parentElement; a = a.parentElement) {
      const s = getComputedStyle(a); deco += ' ' + (s.textDecorationLine || '');
      if (!bg && a !== block) bg = toHex(s.backgroundColor);
      if (!vert && (a.tagName === 'SUP' || s.verticalAlign === 'super')) vert = 'sup';
      if (!vert && (a.tagName === 'SUB' || s.verticalAlign === 'sub')) vert = 'sub';
      if (a === block) break;
    }
    if (deco.includes('underline')) o.underline = {};
    if (deco.includes('line-through')) o.strike = true;
    const col = toHex(cs.color); if (col && col !== '000000') o.color = col;
    if (bg && bg !== 'FFFFFF') { if (bg === 'FFFF00') o.highlight = 'yellow'; else o.shading = { type: D.ShadingType.CLEAR, color: 'auto', fill: bg }; }
    o.size = Math.round(px(cs.fontSize) * 0.75 * 2);
    if (vert) { o.superScript = vert === 'sup'; o.subScript = vert === 'sub'; o.size = Math.round(o.size / 0.75); }
    const fam = cs.fontFamily.split(',')[0].replace(/["']/g, '').trim(); if (fam && !/^(serif|sans-serif|monospace|system-ui)$/.test(fam)) o.font = fam;
    return o;
  };
  const runs = async (node, block) => {
    const out = [];
    for (const n of node.childNodes) {
      if (n.nodeType === 3) { const t = n.textContent.replace(/ /g, ' ').replace(/[\r\n\t]+/g, ' '); if (t) out.push(new D.TextRun({ text: t, ...runProps(n.parentElement, block) })); continue; }
      if (n.nodeType !== 1) continue;
      const tag = n.tagName, cs = getComputedStyle(n);
      if (cs.display === 'none') continue;
      if (tag === 'BR') out.push(new D.TextRun({ text: '', break: 1 }));
      else if (tag === 'IMG') {
        const im = await imageData(n); if (!im) continue;
        let w = px(cs.width) || n.naturalWidth || 200, h = px(cs.height) || n.naturalHeight || 150;
        if (w > 640) { h = h * 640 / w; w = 640; }
        out.push(new D.ImageRun({ type: im.type, data: im.data, transformation: { width: Math.round(w), height: Math.round(h) } }));
      } else if (BLOCK.test(tag) && tag !== 'DIV') continue;
      else out.push(...await runs(n, block));
    }
    return out;
  };
  const paraProps = (el, extra = {}) => {
    const cs = getComputedStyle(el), o = { ...extra };
    const a = ALIGN[cs.textAlign]; if (a) o.alignment = a;
    const ind = {}; const left = Math.round((px(cs.marginLeft) + px(cs.paddingLeft)) * PX2TW); if (left > 0 && !o.numbering) ind.left = left;
    const ti = Math.round(px(cs.textIndent) * PX2TW); if (ti > 0) ind.firstLine = ti; else if (ti < 0) ind.hanging = -ti;
    if (Object.keys(ind).length) o.indent = ind;
    const sp = {}; const before = Math.round(px(cs.marginTop) * PX2TW), after = Math.round(px(cs.marginBottom) * PX2TW);
    sp.before = before; sp.after = after;
    if (cs.lineHeight !== 'normal') { const lh = px(cs.lineHeight) / (px(cs.fontSize) || 16); if (lh > 0.5 && lh < 5) { sp.line = Math.round(lh * 240); sp.lineRule = D.LineRuleType.AUTO; } }
    o.spacing = sp;
    const bg = toHex(cs.backgroundColor); if (bg && bg !== 'FFFFFF') o.shading = { type: D.ShadingType.CLEAR, color: 'auto', fill: bg };
    const m = (el.className || '').match(/docx_(title|heading(\d))/);
    const hl = /^H[1-6]$/.test(el.tagName) ? +el.tagName[1] : m ? (m[1] === 'title' ? 0 : +m[2]) : null;
    if (hl !== null && HEAD[hl]) o.heading = HEAD[hl];
    return o;
  };
  const blocks = async (container, ctx = {}) => {
    const out = [];
    let inline = [];
    const flushInline = async () => { // текст/строчные элементы прямо в контейнере
      if (!inline.length) return; const tmp = document.createElement('span'); container.insertBefore(tmp, inline[0]); inline.forEach((n) => tmp.appendChild(n));
      const r = await runs(tmp, container); tmp.replaceWith(...tmp.childNodes); if (r.length) out.push(new D.Paragraph({ ...paraProps(container), children: r })); inline = [];
    };
    for (const n of [...container.childNodes]) {
      if (n.nodeType === 3) { if (n.textContent.trim()) inline.push(n); continue; }
      if (n.nodeType !== 1) continue;
      const tag = n.tagName, cs = getComputedStyle(n);
      if (cs.display === 'none' || /^(HEADER|FOOTER|STYLE|SCRIPT)$/.test(tag)) continue;
      if (!BLOCK.test(tag) && tag !== 'HR' && !n.classList.contains('lp-pagebreak')) { inline.push(n); continue; }
      await flushInline();
      if (tag === 'HR' || n.classList.contains('lp-pagebreak')) { out.push(new D.Paragraph({ children: [new D.PageBreak()] })); continue; }
      if (tag === 'TABLE') { out.push(await table(n)); out.push(new D.Paragraph({ spacing: { before: 0, after: 0 }, children: [] })); continue; }
      if (tag === 'UL' || tag === 'OL') {
        const ref = tag === 'OL' ? `ol-${olN++}` : 'bullet';
        numbering.set(ref, { numbered: tag === 'OL', fmt: (getComputedStyle(n).listStyleType || 'decimal') });
        for (const li of n.children) {
          if (li.tagName !== 'LI') continue;
          const lvl = (ctx.level || 0);
          const nested = [...li.children].filter((c) => c.tagName === 'UL' || c.tagName === 'OL');
          const tmp = li.cloneNode(true); tmp.querySelectorAll('ul,ol').forEach((x) => x.remove());
          li.parentNode.insertBefore(tmp, li); li.style.display = 'none';
          out.push(new D.Paragraph({ ...paraProps(tmp, { numbering: { reference: ref, level: Math.min(lvl, 8) } }), children: await runs(tmp, tmp) }));
          tmp.remove(); li.style.display = '';
          for (const ns of nested) out.push(...await blocks({ childNodes: [ns], tagName: 'DIV' }, { level: lvl + 1 }));
        }
        continue;
      }
      const hasBlockKids = [...n.children].some((c) => BLOCK.test(c.tagName) || c.tagName === 'HR');
      if (hasBlockKids && tag !== 'P') { out.push(...await blocks(n, ctx)); continue; }
      let extra = {};
      const li = tag === 'P' && listInfo(n);
      if (li) { const ref = `dnum-${li.id}`; numbering.set(ref, { numbered: li.numbered, fmt: li.fmt, bullet: li.numbered ? null : li.content }); extra = { numbering: { reference: ref, level: Math.min(li.level, 8) } }; }
      out.push(new D.Paragraph({ ...paraProps(n, extra), children: await runs(n, n) }));
    }
    await flushInline();
    return out;
  };
  const table = async (t) => {
    const rowsEl = [...t.rows];
    const cellBorder = rowsEl.some((r) => [...r.cells].some((c) => px(getComputedStyle(c).borderTopWidth) > 0 || px(getComputedStyle(c).borderLeftWidth) > 0));
    const none = { style: D.BorderStyle.NONE, size: 0, color: 'FFFFFF' }, line = { style: D.BorderStyle.SINGLE, size: 4, color: '000000' };
    const b = cellBorder ? line : none;
    const widest = rowsEl.reduce((a, r) => (r.cells.length > a.cells.length ? r : a), rowsEl[0]);
    const colW = widest ? [...widest.cells].map((c) => Math.max(200, Math.round(px(getComputedStyle(c).width) * PX2TW))) : [];
    const rows = [];
    for (const r of rowsEl) {
      const cells = [];
      for (const c of r.cells) {
        const cs = getComputedStyle(c);
        const kids = await blocks(c);
        const bg = toHex(cs.backgroundColor);
        cells.push(new D.TableCell({
          children: kids.length ? kids : [new D.Paragraph('')],
          columnSpan: c.colSpan > 1 ? c.colSpan : undefined, rowSpan: c.rowSpan > 1 ? c.rowSpan : undefined,
          shading: bg && bg !== 'FFFFFF' ? { type: D.ShadingType.CLEAR, color: 'auto', fill: bg } : undefined,
          verticalAlign: cs.verticalAlign === 'middle' ? D.VerticalAlign.CENTER : cs.verticalAlign === 'bottom' ? D.VerticalAlign.BOTTOM : D.VerticalAlign.TOP,
          width: { size: Math.round(px(cs.width) * PX2TW), type: D.WidthType.DXA },
          margins: { top: 40, bottom: 40, left: 80, right: 80 },
        }));
      }
      rows.push(new D.TableRow({ children: cells, height: px(getComputedStyle(r).height) > 30 ? { value: Math.round(px(getComputedStyle(r).height) * PX2TW), rule: D.HeightRule.ATLEAST } : undefined }));
    }
    return new D.Table({ rows, columnWidths: colW, width: { size: Math.round(px(getComputedStyle(t).width) * PX2TW), type: D.WidthType.DXA }, borders: { top: b, bottom: b, left: b, right: b, insideHorizontal: b, insideVertical: b } });
  };

  // страницы → секции документа
  const sections = [];
  const secs = [...wrapper.querySelectorAll('section.docx')];
  let first = null;
  for (const sec of secs) {
    const st = sec.style;
    const pt = (v, d) => (v && v.endsWith('pt') ? parseFloat(v) : v ? px(v) * 0.75 : d);
    const W = pt(st.width, 595.3), H = pt(st.minHeight, 841.9);
    const pads = (st.padding || '').split(/\s+/).map((v) => pt(v, 56.7));
    const [pT, pR, pB, pL] = pads.length === 4 ? pads : pads.length === 2 ? [pads[0], pads[1], pads[0], pads[1]] : [56.7, 42.5, 56.7, 85];
    const article = sec.querySelector(':scope > article') || sec;
    const header = sec.querySelector(':scope > header'), footer = sec.querySelector(':scope > footer');
    const props = { page: { size: { width: Math.round(W * PT2TW), height: Math.round(H * PT2TW) }, margin: { top: Math.round(pT * PT2TW), right: Math.round(pR * PT2TW), bottom: Math.round(pB * PT2TW), left: Math.round(pL * PT2TW) } } };
    const s = { properties: props, children: await blocks(article) };
    if (header && header.innerText.trim()) s.headers = { default: new D.Header({ children: await blocks(header) }) };
    if (footer && footer.innerText.trim()) s.footers = { default: new D.Footer({ children: await blocks(footer) }) };
    if (!s.children.length) s.children.push(new D.Paragraph(''));
    sections.push(s); first ||= article;
  }
  const config = [...numbering.entries()].map(([reference, n]) => ({
    reference,
    levels: Array.from({ length: 9 }, (_, level) => ({
      level, format: n.numbered ? LF[n.fmt] || D.LevelFormat.DECIMAL : D.LevelFormat.BULLET,
      text: n.numbered ? `%${level + 1}.` : ['•', '◦', '▪'][level % 3], alignment: D.AlignmentType.START,
      style: { paragraph: { indent: { left: 720 * (level + 1), hanging: 360 } } },
    })),
  }));
  const fcs = first ? getComputedStyle(first) : null;
  const defFont = fcs ? fcs.fontFamily.split(',')[0].replace(/["']/g, '').trim() : 'Calibri';
  const doc = new D.Document({
    styles: { default: { document: { run: { font: defFont || 'Calibri', size: fcs ? Math.round(px(fcs.fontSize) * 1.5) : 22 } } } },
    numbering: { config: config.length ? config : [{ reference: 'bullet', levels: [{ level: 0, format: D.LevelFormat.BULLET, text: '•', alignment: D.AlignmentType.START }] }] },
    sections,
  });
  return D.Packer.toBlob(doc);
}

// HTML → .docx через временную отрисовку страницы (для конвертаций из других форматов)
export async function docxFromHtml(html) {
  const host = document.createElement('div'); host.style.cssText = 'position:fixed;left:-10000px;top:0;width:1000px;';
  document.body.appendChild(host);
  try { const w = makePages(html, host); return await buildDocxFromDom(w); } finally { host.remove(); }
}
export function textToPagesHtml(text) { return String(text).split('\n').map((l) => `<p>${esc(l) || '<br>'}</p>`).join(''); }
