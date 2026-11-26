// Чтение оформления из .xlsx (шрифт, заливка, рамки, выравнивание, ширина столбцов, высота строк)
// Возвращает { [имяЛиста]: { st: [[style]], colW: [pt], rowH: [pt] } }
import { unzipSync, strFromU8 } from 'fflate';

const INDEXED = ['000000', 'FFFFFF', 'FF0000', '00FF00', '0000FF', 'FFFF00', 'FF00FF', '00FFFF', '000000', 'FFFFFF', 'FF0000', '00FF00', '0000FF', 'FFFF00', 'FF00FF', '00FFFF',
  '800000', '008000', '000080', '808000', '800080', '008080', 'C0C0C0', '808080', '9999FF', '993366', 'FFFFCC', 'CCFFFF', '660066', 'FF8080', '0066CC', 'CCCCFF',
  '000080', 'FF00FF', 'FFFF00', '00FFFF', '800080', '800000', '008080', '0000FF', '00CCFF', 'CCFFFF', 'CCFFCC', 'FFFF99', '99CCFF', 'FF99CC', 'CC99FF', 'FFCC99',
  '3366FF', '33CCCC', '99CC00', 'FFCC00', 'FF9900', 'FF6600', '666699', '969696', '003366', '339966', '003300', '333300', '993300', '993366', '333399', '333333'];

const xml = (s) => new DOMParser().parseFromString(s, 'application/xml');
const kids = (el, name) => (el ? Array.from(el.children).filter((c) => c.localName === name) : []);
const kid = (el, name) => kids(el, name)[0];

function tint(hex, t) {
  if (!t) return hex;
  const c = [0, 2, 4].map((i) => parseInt(hex.slice(i, i + 2), 16));
  const r = c.map((v) => Math.round(t < 0 ? v * (1 + t) : v + (255 - v) * t));
  return r.map((v) => Math.max(0, Math.min(255, v)).toString(16).padStart(2, '0')).join('').toUpperCase();
}

export function readXlsxStyles(buffer) {
  const files = unzipSync(new Uint8Array(buffer));
  const get = (p) => files[p] && strFromU8(files[p]);
  // тема (цвета theme="N")
  let theme = [];
  const th = get('xl/theme/theme1.xml');
  if (th) {
    const cs = xml(th).getElementsByTagNameNS('*', 'clrScheme')[0];
    const val = (n) => { const e = kid(cs, n); const c = e && e.firstElementChild; return c ? (c.getAttribute('lastClr') || c.getAttribute('val') || '000000').toUpperCase() : '000000'; };
    if (cs) theme = [val('lt1'), val('dk1'), val('lt2'), val('dk2'), val('accent1'), val('accent2'), val('accent3'), val('accent4'), val('accent5'), val('accent6'), val('hlink'), val('folHlink')];
  }
  const color = (el) => {
    if (!el) return null;
    if (el.getAttribute('auto') === '1') return null;
    let c = null;
    const rgb = el.getAttribute('rgb');
    if (rgb) c = rgb.slice(-6).toUpperCase();
    else if (el.hasAttribute('theme')) c = theme[+el.getAttribute('theme')] || null;
    else if (el.hasAttribute('indexed')) { const i = +el.getAttribute('indexed'); c = i === 64 ? null : INDEXED[i] || null; }
    return c ? tint(c, parseFloat(el.getAttribute('tint') || '0')) : null;
  };
  const sx = get('xl/styles.xml');
  const out = {};
  if (!sx) return out;
  const S = xml(sx).documentElement;
  const fonts = kids(kid(S, 'fonts'), 'font').map((f) => ({
    b: !!kid(f, 'b') && kid(f, 'b').getAttribute('val') !== '0', i: !!kid(f, 'i') && kid(f, 'i').getAttribute('val') !== '0',
    u: !!kid(f, 'u'), s: !!kid(f, 'strike'), sz: kid(f, 'sz') ? parseFloat(kid(f, 'sz').getAttribute('val')) : undefined, color: color(kid(f, 'color')),
  }));
  const defSz = fonts[0]?.sz || 11;
  const fills = kids(kid(S, 'fills'), 'fill').map((f) => {
    const p = kid(f, 'patternFill'); if (!p || (p.getAttribute('patternType') || 'none') === 'none') return null;
    return color(kid(p, 'fgColor')) || color(kid(p, 'bgColor'));
  });
  const borders = kids(kid(S, 'borders'), 'border').map((b) => {
    const side = (n) => { const e = kid(b, n); return !!(e && e.getAttribute('style') && e.getAttribute('style') !== 'none'); };
    const r = { t: side('top'), b: side('bottom'), l: side('left') || side('start'), r: side('right') || side('end') };
    return r.t || r.b || r.l || r.r ? r : null;
  });
  const xfs = kids(kid(S, 'cellXfs'), 'xf').map((x) => {
    const f = fonts[+x.getAttribute('fontId') || 0] || {}, al = kid(x, 'alignment');
    const s = {};
    if (f.b) s.b = true; if (f.i) s.i = true; if (f.u) s.u = true; if (f.s) s.s = true;
    if (f.sz && f.sz !== defSz) s.sz = f.sz;
    if (f.color && f.color !== '000000') s.color = f.color;
    const bg = fills[+x.getAttribute('fillId') || 0]; if (bg && bg !== 'FFFFFF') s.bg = bg;
    const bd = borders[+x.getAttribute('borderId') || 0]; if (bd) s.bd = bd;
    if (al) {
      const h = al.getAttribute('horizontal'); if (h && ['left', 'center', 'right'].includes(h)) s.h = h; else if (h === 'centerContinuous') s.h = 'center';
      const v = al.getAttribute('vertical'); if (v === 'center' || v === 'top') s.v = v;
      if (al.getAttribute('wrapText') === '1' || al.getAttribute('wrapText') === 'true') s.wrap = true;
    }
    return Object.keys(s).length ? s : null;
  });
  // листы: имя → файл
  const wbx = xml(get('xl/workbook.xml')).documentElement;
  const rels = {};
  const rx = get('xl/_rels/workbook.xml.rels');
  if (rx) for (const r of xml(rx).getElementsByTagNameNS('*', 'Relationship')) rels[r.getAttribute('Id')] = r.getAttribute('Target');
  for (const sh of wbx.getElementsByTagNameNS('*', 'sheet')) {
    const rid = sh.getAttributeNS('http://schemas.openxmlformats.org/officeDocument/2006/relationships', 'id') || sh.getAttribute('r:id');
    let target = rels[rid]; if (!target) continue;
    target = target.startsWith('/') ? target.slice(1) : 'xl/' + target.replace(/^\.\//, '');
    const sxml = get(target); if (!sxml) continue;
    const D = xml(sxml).documentElement;
    const st = [], colW = [], rowH = [];
    for (const c of kids(kid(D, 'cols'), 'col')) {
      const w = parseFloat(c.getAttribute('width')); if (!w) continue;
      const pt = Math.round((w * 7 + 5) * 0.75);
      for (let i = +c.getAttribute('min'); i <= +c.getAttribute('max') && i <= 200; i++) colW[i - 1] = c.getAttribute('hidden') === '1' ? 0 : pt;
    }
    for (const row of kids(kid(D, 'sheetData'), 'row')) {
      const r = +row.getAttribute('r') - 1;
      if (row.getAttribute('customHeight') === '1' && row.getAttribute('ht')) rowH[r] = parseFloat(row.getAttribute('ht'));
      const rowS = row.getAttribute('s') && row.getAttribute('customFormat') === '1' ? xfs[+row.getAttribute('s')] : null;
      for (const c of kids(row, 'c')) {
        const ref = c.getAttribute('r'); const m = ref && ref.match(/^([A-Z]+)(\d+)$/); if (!m) continue;
        let col = 0; for (const ch of m[1]) col = col * 26 + ch.charCodeAt(0) - 64;
        const s = c.hasAttribute('s') ? xfs[+c.getAttribute('s')] : rowS;
        if (s) ((st[+m[2] - 1] ||= [])[col - 1] = { ...s });
      }
    }
    out[sh.getAttribute('name')] = { st, colW, rowH };
  }
  return out;
}
