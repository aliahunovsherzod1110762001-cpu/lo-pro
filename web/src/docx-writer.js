// HTML (из редактора) -> .docx, с сохранением форматирования
const KW = { 'xx-small': 7, 'x-small': 7.5, small: 10, medium: 12, large: 13.5, 'x-large': 18, 'xx-large': 24, 'xxx-large': 36 };
const FONT_SIZE_ATTR = { 1: 7.5, 2: 10, 3: 12, 4: 13.5, 5: 18, 6: 24, 7: 36 };
function toHex(c) {
  if (!c) return null;
  c = c.trim();
  if (c.startsWith('#')) { let h = c.slice(1); if (h.length === 3) h = h.split('').map((x) => x + x).join(''); return h.toUpperCase(); }
  const m = c.match(/rgba?\((\d+),\s*(\d+),\s*(\d+)(?:,\s*([\d.]+))?/);
  if (m) { if (m[4] !== undefined && +m[4] === 0) return null; return [m[1], m[2], m[3]].map((x) => (+x).toString(16).padStart(2, '0')).join('').toUpperCase(); }
  return null;
}
function sizePt(s) {
  if (!s) return null;
  if (KW[s]) return KW[s];
  const m = s.match(/([\d.]+)(px|pt|em|rem)?/); if (!m) return null;
  const v = +m[1]; return m[2] === 'pt' ? v : m[2] === 'em' || m[2] === 'rem' ? v * 12 : v * 0.75;
}

export async function buildDocx({ text, html }) {
  const D = await import('docx');
  const ALIGN = { center: D.AlignmentType.CENTER, right: D.AlignmentType.RIGHT, justify: D.AlignmentType.JUSTIFIED, left: D.AlignmentType.LEFT };
  const HEAD = { H1: D.HeadingLevel.HEADING_1, H2: D.HeadingLevel.HEADING_2, H3: D.HeadingLevel.HEADING_3, H4: D.HeadingLevel.HEADING_4, H5: D.HeadingLevel.HEADING_5, H6: D.HeadingLevel.HEADING_6 };
  const children = [];

  const fmtOf = (el, fmt) => {
    const f = { ...fmt }; const t = el.tagName; const st = el.style || {};
    if (t === 'B' || t === 'STRONG' || st.fontWeight === 'bold' || +st.fontWeight >= 600) f.bold = true;
    if (t === 'I' || t === 'EM' || st.fontStyle === 'italic') f.italics = true;
    const deco = (st.textDecoration || st.textDecorationLine || '');
    if (t === 'U' || deco.includes('underline')) f.underline = {};
    if (t === 'S' || t === 'STRIKE' || t === 'DEL' || deco.includes('line-through')) f.strike = true;
    if (t === 'SUB') f.subScript = true;
    if (t === 'SUP') f.superScript = true;
    const color = toHex(st.color || (t === 'FONT' ? el.getAttribute('color') : null)); if (color) f.color = color;
    const bg = toHex(st.backgroundColor); if (bg && bg !== 'FFFFFF') f.shading = { type: D.ShadingType.CLEAR, color: 'auto', fill: bg };
    const sz = sizePt(st.fontSize) || (t === 'FONT' && el.getAttribute('size') ? FONT_SIZE_ATTR[el.getAttribute('size')] : null);
    if (sz) f.size = Math.round(sz * 2);
    return f;
  };
  const runs = (node, fmt = {}) => {
    const out = [];
    node.childNodes.forEach((n) => {
      if (n.nodeType === 3) { if (n.textContent) out.push(new D.TextRun({ text: n.textContent.replace(/ /g, ' '), ...fmt })); }
      else if (n.nodeType === 1) {
        if (n.tagName === 'BR') out.push(new D.TextRun({ text: '', break: 1 }));
        else if (n.tagName === 'IMG') { /* картинки пропускаем */ }
        else out.push(...runs(n, fmtOf(n, fmt)));
      }
    });
    return out;
  };
  const alignOf = (el) => ALIGN[(el.style && el.style.textAlign) || el.getAttribute('align') || ''];
  const BLOCK = 'P,DIV,H1,H2,H3,H4,H5,H6,UL,OL,TABLE,PRE,BLOCKQUOTE,LI';
  const para = (el, extra = {}) => new D.Paragraph({ alignment: alignOf(el), children: runs(el, fmtOf(el, {})), ...extra });

  const walk = (node, ctx = {}) => {
    node.childNodes.forEach((n) => {
      if (n.nodeType === 3) { if (n.textContent.trim()) children.push(new D.Paragraph({ children: [new D.TextRun(n.textContent)] })); return; }
      if (n.nodeType !== 1) return;
      const t = n.tagName;
      if (HEAD[t]) children.push(para(n, { heading: HEAD[t] }));
      else if (t === 'PRE') n.textContent.split('\n').forEach((l) => children.push(new D.Paragraph({ children: [new D.TextRun(l)] })));
      else if (t === 'UL' || t === 'OL') {
        [...n.children].forEach((li, i) => {
          if (li.tagName !== 'LI') return;
          const p = new D.Paragraph({ alignment: alignOf(li), children: [new D.TextRun({ text: t === 'OL' ? `${i + 1}. ` : '• ' }), ...runs(li, fmtOf(li, {}))], indent: { left: 360 } });
          children.push(p);
        });
      } else if (t === 'TABLE') {
        const trs = [...n.querySelectorAll('tr')];
        const cols = Math.max(1, ...trs.map((tr) => tr.children.length));
        if (trs.length) children.push(new D.Table({
          width: { size: 100, type: D.WidthType.PERCENTAGE },
          rows: trs.map((tr) => new D.TableRow({
            children: Array.from({ length: cols }, (_, j) => {
              const td = tr.children[j];
              return new D.TableCell({ children: [new D.Paragraph({ alignment: td ? alignOf(td) : undefined, children: td ? runs(td, fmtOf(td, td.tagName === 'TH' ? { bold: true } : {})) : [] })] });
            }),
          })),
        }));
        children.push(new D.Paragraph(''));
      } else if (t === 'BLOCKQUOTE') walk(n);
      else if (t === 'P' || ((t === 'DIV' || t === 'LI') && !n.querySelector(BLOCK))) children.push(para(n));
      else if (t === 'HR') children.push(new D.Paragraph({ children: [new D.PageBreak()] }));
      else if (t === 'IMG') { /* пропуск */ }
      else if (n.querySelector(BLOCK)) walk(n);
      else children.push(para(n));
    });
  };
  if (html != null) { const root = document.createElement('div'); root.innerHTML = html; walk(root); }
  else String(text).split('\n').forEach((l) => children.push(new D.Paragraph({ children: [new D.TextRun(l)] })));
  if (!children.length) children.push(new D.Paragraph(''));
  const d = new D.Document({ styles: { default: { document: { run: { font: 'Calibri', size: 24 } } } }, sections: [{ children }] });
  return D.Packer.toBlob(d);
}
