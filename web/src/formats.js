// Чтение и запись: старый Word (.doc), EPUB, FB2, ZIP, RAR
import * as XLSX from 'xlsx-js-style';
import { unzipSync, zipSync, strToU8, strFromU8 } from 'fflate';

export const esc = (s) => String(s ?? '').replace(/[&<>"]/g, (c) => ({ '&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;' }[c]));
const u8 = (b) => (b instanceof Uint8Array ? b : new Uint8Array(b));

// ---------- старый Word (.doc, Word 97–2003) ----------
export function readDoc(buffer) {
  const cfb = XLSX.CFB.read(u8(buffer), { type: 'array' });
  const find = (n) => XLSX.CFB.find(cfb, n);
  const wdE = find('WordDocument');
  if (!wdE) throw new Error('Это не файл Word 97–2003');
  const wd = u8(wdE.content);
  const dv = new DataView(wd.buffer, wd.byteOffset, wd.byteLength);
  const flags = dv.getUint16(0x0A, true);
  if (flags & 0x0100) throw new Error('Файл .doc защищён паролем');
  const tbl = find((flags & 0x0200) ? '1Table' : '0Table');
  if (!tbl) throw new Error('Не удалось прочитать .doc');
  const t = u8(tbl.content);
  const tv = new DataView(t.buffer, t.byteOffset, t.byteLength);
  const ccpText = dv.getInt32(0x4C, true);
  const fcClx = dv.getUint32(0x01A2, true), lcbClx = dv.getUint32(0x01A6, true);
  let p = fcClx; const end = fcClx + lcbClx;
  while (p < end && t[p] === 0x01) p += 3 + tv.getUint16(p + 1, true);
  if (t[p] !== 0x02) throw new Error('Не удалось прочитать структуру .doc');
  const lcb = tv.getUint32(p + 1, true); p += 5;
  const n = (lcb - 4) / 12;
  const cps = []; for (let i = 0; i <= n; i++) cps.push(tv.getUint32(p + i * 4, true));
  const pcd = p + (n + 1) * 4;
  const cp1252 = new TextDecoder('windows-1252'), utf16 = new TextDecoder('utf-16le');
  let text = '';
  for (let i = 0; i < n && cps[i] < ccpText; i++) {
    let fc = tv.getUint32(pcd + i * 8 + 2, true);
    const compressed = (fc & 0x40000000) !== 0;
    const count = Math.min(cps[i + 1], ccpText) - cps[i];
    if (compressed) { fc = (fc & ~0x40000000) >>> 1; text += cp1252.decode(wd.subarray(fc, fc + count)); }
    else text += utf16.decode(wd.subarray(fc, fc + count * 2));
  }
  // убираем коды полей: \x13 код \x14 результат \x15
  let out = '', depth = 0, showRes = [];
  for (const ch of text) {
    if (ch === '\x13') { depth++; showRes.push(false); continue; }
    if (ch === '\x14') { showRes[showRes.length - 1] = true; continue; }
    if (ch === '\x15') { depth--; showRes.pop(); continue; }
    if (depth && !showRes[showRes.length - 1]) continue;
    out += ch;
  }
  // в HTML: абзацы и таблицы (ячейки разделены \x07)
  const paras = out.replace(/[\x01\x08]/g, '').replace(/\x0c/g, '\r').replace(/\x0b/g, '\n').split('\r');
  let html = '', row = [];
  for (const para of paras) {
    if (para.includes('\x07')) {
      const cells = para.split('\x07');
      for (let k = 0; k < cells.length - 1; k++) row.push(cells[k]);
      if (cells.length === 2 && cells[0] === '' && row.length) { // конец строки таблицы
        row.pop(); html += '<tr>' + row.map((c) => `<td>${esc(c).replace(/\n/g, '<br>')}</td>`).join('') + '</tr>'; row = [];
      }
      continue;
    }
    if (html.endsWith('</tr>')) html = html.replace(/((?:<tr>.*?<\/tr>)+)$/s, '<table>$1</table>');
    html += para.trim() ? `<p>${esc(para).replace(/\n/g, '<br>')}</p>` : '';
  }
  if (html.endsWith('</tr>')) html = html.replace(/((?:<tr>.*?<\/tr>)+)$/s, '<table>$1</table>');
  return html || '<p></p>';
}

// ---------- ZIP ----------
export function zipList(buffer) {
  const files = unzipSync(u8(buffer));
  return Object.entries(files).filter(([n]) => !n.endsWith('/')).map(([name, data]) => ({ name, size: data.length, data }));
}
export function makeZip(entries) { // entries: [{name, data:Uint8Array}]
  const obj = {}; const used = new Set();
  for (const e of entries) {
    let n = e.name, k = 1; while (used.has(n)) n = e.name.replace(/(\.[^.]+)?$/, ` (${k++})$1`);
    used.add(n); obj[n] = [u8(e.data), { level: /\.(jpe?g|png|zip|rar|docx|xlsx|epub|mp4|mp3|gif|webp)$/i.test(n) ? 0 : 6 }];
  }
  return zipSync(obj);
}

// ---------- RAR (только чтение) ----------
export async function rarList(buffer) {
  const { createExtractorFromData } = await import('node-unrar-js/esm/index.js');
  const wasmBinary = await (await fetch('./unrar.wasm')).arrayBuffer();
  const ex = await createExtractorFromData({ wasmBinary, data: buffer });
  const out = [];
  for (const f of ex.extract().files) if (!f.fileHeader.flags.directory && f.extraction) out.push({ name: f.fileHeader.name, size: f.extraction.length, data: f.extraction });
  return out;
}

// ---------- EPUB ----------
const parseXml = (s) => new DOMParser().parseFromString(s, 'application/xml');
const dirOf = (p) => (p.includes('/') ? p.slice(0, p.lastIndexOf('/') + 1) : '');
function resolvePath(base, rel) {
  const parts = (base + rel).split('/'); const out = [];
  for (const x of parts) { if (x === '..') out.pop(); else if (x !== '.') out.push(x); }
  return out.join('/');
}
const MIME_IMG = { jpg: 'image/jpeg', jpeg: 'image/jpeg', png: 'image/png', gif: 'image/gif', svg: 'image/svg+xml', webp: 'image/webp' };
function toDataUrl(data, name) {
  const ext = name.split('.').pop().toLowerCase();
  let bin = ''; for (let i = 0; i < data.length; i += 0x8000) bin += String.fromCharCode.apply(null, data.subarray(i, i + 0x8000));
  return `data:${MIME_IMG[ext] || 'application/octet-stream'};base64,${btoa(bin)}`;
}
export function readEpub(buffer) {
  const files = unzipSync(u8(buffer));
  const get = (p) => files[p] || files[decodeURIComponent(p)];
  const container = parseXml(strFromU8(get('META-INF/container.xml')));
  const opfPath = container.querySelector('rootfile').getAttribute('full-path');
  const opf = parseXml(strFromU8(get(opfPath)));
  const base = dirOf(opfPath);
  // мусорные метаданные (хеш вместо названия, «Unknown») не показываем
  const clean = (t) => { t = (t || '').trim(); return /^[0-9a-f-]{16,}$/i.test(t) || /^(unknown|неизвестн\S*|untitled|без названия|n\/a|-)$/i.test(t) ? '' : t; };
  const title = clean(opf.getElementsByTagNameNS('*', 'title')[0]?.textContent);
  const author = clean(opf.getElementsByTagNameNS('*', 'creator')[0]?.textContent);
  const manifest = {};
  for (const it of opf.getElementsByTagNameNS('*', 'item')) manifest[it.getAttribute('id')] = it.getAttribute('href');
  let html = '';
  // ссылки внутри книги (оглавление, сноски) ведут на другие файлы: превращаем их в переходы внутри одной страницы
  const spine = [...opf.getElementsByTagNameNS('*', 'itemref')].map((r) => manifest[r.getAttribute('idref')]).filter(Boolean).map((h) => resolvePath(base, h.split('#')[0]));
  const keyOf = new Map(spine.map((p, i) => [p, 'f' + i]));
  // Быстрая обработка без построения DOM для каждой главы (большие книги — тысячи глав)
  const blobs = new Map();
  const blobFor = (ip) => {
    if (blobs.has(ip)) return blobs.get(ip);
    const idata = get(ip); if (!idata) return null;
    const url = URL.createObjectURL(new Blob([idata], { type: MIME_IMG[ip.split('.').pop().toLowerCase()] || 'image/jpeg' }));
    blobs.set(ip, url); return url;
  };
  const VOID = /^(br|img|hr|input|meta|link|col|area|base|wbr|source|param|embed|track)$/i;
  const parts = [];
  for (const path of spine) {
    const data = get(path); if (!data) continue;
    const key = keyOf.get(path); const dir = dirOf(path);
    let text = strFromU8(data);
    const bm = text.match(/<body[^>]*>([\s\S]*)<\/body>/i); let inner = bm ? bm[1] : text.replace(/^[\s\S]*?<html[^>]*>|<\/html>\s*$/gi, '');
    inner = inner.replace(/<(script|style)\b[\s\S]*?<\/\1>/gi, '').replace(/<(link|meta)\b[^>]*>/gi, '').replace(/<!\[CDATA\[[\s\S]*?\]\]>/g, '');
    // самозакрытые теги XHTML (<a id="x"/>) понятны HTML только как пара
    inner = inner.replace(/<([a-zA-Z][\w:-]*)((?:\s[^<>]*?)?)\s*\/>/g, (m, t, at) => (VOID.test(t) ? `<${t}${at}>` : `<${t}${at}></${t}>`));
    // картинки внутри svg (обложки) → обычные
    inner = inner.replace(/<svg\b[\s\S]*?<\/svg>/gi, (svg) => { const m = svg.match(/<image\b[^>]*?(?:xlink:)?href=(["'])(.*?)\1/i); return m ? `<img src="${m[2]}">` : ''; });
    inner = inner.replace(/<img\b([^>]*)>/gi, (m, at) => {
      const sm = at.match(/\ssrc=(["'])(.*?)\1/i); if (!sm || /^(data|blob|https?):/i.test(sm[2])) return m;
      const url = blobFor(resolvePath(dir, decodeURIComponent(sm[2].split('#')[0])));
      return url ? `<img${at.replace(sm[0], ` src="${url}"`)} loading="lazy" decoding="async">` : '';
    });
    inner = inner.replace(/(\s)id=(["'])(.*?)\2/gi, (m, sp, q, v) => `${sp}id="${key}_${v}"`);
    inner = inner.replace(/(<a\b[^>]*?\s)href=(["'])(.*?)\2/gi, (m, pre, q, h) => {
      h = h.replace(/&amp;/g, '&');
      if (/^[a-z][a-z0-9+.-]*:/i.test(h)) return m; // внешняя ссылка
      const [p, hash] = h.split('#'); let tk = key;
      if (p) { try { tk = keyOf.get(resolvePath(dir, decodeURIComponent(p))); } catch (e) { tk = null; } }
      return tk ? `${pre}href="#${hash ? tk + '_' + hash : tk + '__start'}"` : pre.trimEnd();
    });
    inner = inner.replace(/\sxmlns(:\w+)?=(["'])[^"']*\2/g, '').replace(/<\/?(epub|ops):[^>]*>/gi, '');
    // каждая глава — отдельный блок: телефон рисует только видимые главы
    parts.push(`<div class="epch" id="${key}__start" style="contain-intrinsic-block-size:auto ${Math.max(300, Math.round(inner.length / 3))}px">${inner}</div>`);
  }
  html = parts.join('');
  // обложка: из описания книги (meta cover / cover-image), иначе первая картинка
  let cover = null;
  try {
    const items = [...opf.getElementsByTagNameNS('*', 'item')];
    const cid = [...opf.getElementsByTagNameNS('*', 'meta')].find((m) => m.getAttribute('name') === 'cover')?.getAttribute('content');
    const it = items.find((x) => /cover-image/.test(x.getAttribute('properties') || '')) || (cid && items.find((x) => x.getAttribute('id') === cid))
      || items.find((x) => /^image\//.test(x.getAttribute('media-type') || '') && /cover/i.test((x.getAttribute('id') || '') + (x.getAttribute('href') || '')));
    if (it && /^image\//.test(it.getAttribute('media-type') || 'image/')) cover = blobFor(resolvePath(base, decodeURIComponent(it.getAttribute('href'))));
  } catch (e) { cover = null; }
  if (!cover) cover = (html.match(/<img\b[^>]*?\ssrc="(blob:[^"]+)"/i) || [])[1] || null;
  return { html: html || '<p></p>', title, author, cover };
}
function htmlToXhtml(html) {
  const d = document.implementation.createHTMLDocument('');
  d.body.innerHTML = html;
  d.body.querySelectorAll('script,style').forEach((n) => n.remove());
  d.body.querySelectorAll('font').forEach((f) => { const s = d.createElement('span'); if (f.color) s.style.color = f.color; s.append(...f.childNodes); f.replaceWith(s); });
  return Array.from(d.body.childNodes).map((n) => new XMLSerializer().serializeToString(n)).join('').replace(/ xmlns="http:\/\/www\.w3\.org\/1999\/xhtml"/g, '');
}
export function writeEpub({ title, author = '', html }) {
  const id = 'urn:uuid:' + (crypto.randomUUID ? crypto.randomUUID() : Date.now());
  // делим на главы по заголовкам h1/h2
  const d = document.createElement('div'); d.innerHTML = html;
  const chapters = []; let cur = { title: title, nodes: [] };
  for (const n of [...d.childNodes]) {
    if (n.nodeType === 1 && /^H[12]$/.test(n.tagName) && cur.nodes.some((x) => x.textContent.trim())) { chapters.push(cur); cur = { title: n.textContent.trim(), nodes: [] }; }
    else if (n.nodeType === 1 && /^H[12]$/.test(n.tagName)) cur.title = n.textContent.trim() || cur.title;
    cur.nodes.push(n);
  }
  chapters.push(cur);
  const xh = (t, body) => `<?xml version="1.0" encoding="utf-8"?>\n<!DOCTYPE html>\n<html xmlns="http://www.w3.org/1999/xhtml" xmlns:epub="http://www.idpf.org/2007/ops"><head><title>${esc(t)}</title><style>body{font-family:serif;line-height:1.5}img{max-width:100%}table{border-collapse:collapse}td,th{border:1px solid #999;padding:3px}</style></head><body>${body}</body></html>`;
  const f = {
    mimetype: [strToU8('application/epub+zip'), { level: 0 }],
    'META-INF/container.xml': strToU8('<?xml version="1.0"?><container version="1.0" xmlns="urn:oasis:names:tc:opendocument:xmlns:container"><rootfiles><rootfile full-path="OEBPS/content.opf" media-type="application/oebps-package+xml"/></rootfiles></container>'),
  };
  let manifest = '', spine = '', nav = '', ncx = '';
  chapters.forEach((c, i) => {
    const name = `ch${i + 1}.xhtml`;
    const body = htmlToXhtml(c.nodes.map((n) => (n.nodeType === 1 ? n.outerHTML : esc(n.textContent))).join(''));
    f['OEBPS/' + name] = strToU8(xh(c.title, body));
    manifest += `<item id="c${i + 1}" href="${name}" media-type="application/xhtml+xml"/>`;
    spine += `<itemref idref="c${i + 1}"/>`;
    nav += `<li><a href="${name}">${esc(c.title || 'Глава ' + (i + 1))}</a></li>`;
    ncx += `<navPoint id="n${i + 1}" playOrder="${i + 1}"><navLabel><text>${esc(c.title || 'Глава ' + (i + 1))}</text></navLabel><content src="${name}"/></navPoint>`;
  });
  f['OEBPS/nav.xhtml'] = strToU8(xh('Содержание', `<nav epub:type="toc" id="toc"><h1>Содержание</h1><ol>${nav}</ol></nav>`));
  f['OEBPS/toc.ncx'] = strToU8(`<?xml version="1.0" encoding="utf-8"?><ncx xmlns="http://www.daisy.org/z3986/2005/ncx/" version="2005-1"><head><meta name="dtb:uid" content="${id}"/></head><docTitle><text>${esc(title)}</text></docTitle><navMap>${ncx}</navMap></ncx>`);
  f['OEBPS/content.opf'] = strToU8(`<?xml version="1.0" encoding="utf-8"?><package xmlns="http://www.idpf.org/2007/opf" version="3.0" unique-identifier="bookid"><metadata xmlns:dc="http://purl.org/dc/elements/1.1/"><dc:identifier id="bookid">${id}</dc:identifier><dc:title>${esc(title)}</dc:title><dc:creator>${esc(author)}</dc:creator><dc:language>ru</dc:language><meta property="dcterms:modified">${new Date().toISOString().slice(0, 19)}Z</meta></metadata><manifest><item id="nav" href="nav.xhtml" media-type="application/xhtml+xml" properties="nav"/><item id="ncx" href="toc.ncx" media-type="application/x-dtbncx+xml"/>${manifest}</manifest><spine toc="ncx">${spine}</spine></package>`);
  return zipSync(f);
}

// ---------- FB2 ----------
export function readFb2(buffer) {
  const bytes = u8(buffer);
  const head = new TextDecoder('ascii').decode(bytes.subarray(0, 200));
  const enc = (head.match(/encoding=["']([^"']+)/i) || [])[1] || 'utf-8';
  let xml; try { xml = new TextDecoder(enc).decode(bytes); } catch { xml = new TextDecoder('utf-8').decode(bytes); }
  const d = parseXml(xml);
  if (d.getElementsByTagName('parsererror').length) throw new Error('Файл FB2 повреждён');
  const bins = {};
  for (const b of d.getElementsByTagName('binary')) { // картинки — blob:-ссылки (быстрее и экономнее, чем огромные строки)
    try { const bin = atob(b.textContent.replace(/\s/g, '')); const u = new Uint8Array(bin.length); for (let i = 0; i < bin.length; i++) u[i] = bin.charCodeAt(i); bins[b.getAttribute('id')] = URL.createObjectURL(new Blob([u], { type: b.getAttribute('content-type') || 'image/jpeg' })); } catch (e) { /* повреждённая картинка */ }
  }
  const ti = d.getElementsByTagName('title-info')[0];
  const title = ti?.getElementsByTagName('book-title')[0]?.textContent || '';
  const a = ti?.getElementsByTagName('author')[0];
  const author = a ? ['first-name', 'middle-name', 'last-name'].map((t) => a.getElementsByTagName(t)[0]?.textContent).filter(Boolean).join(' ') : '';
  const href = (n) => (n.getAttribute('l:href') || n.getAttributeNS('http://www.w3.org/1999/xlink', 'href') || n.getAttribute('xlink:href') || '').replace(/^#/, '');
  const inline = (n) => [...n.childNodes].map((c) => {
    if (c.nodeType === 3) return esc(c.textContent);
    if (c.nodeType !== 1) return '';
    const t = c.localName, inner = inline(c);
    return { strong: `<b>${inner}</b>`, emphasis: `<i>${inner}</i>`, strikethrough: `<s>${inner}</s>`, sub: `<sub>${inner}</sub>`, sup: `<sup>${inner}</sup>`, code: `<code>${inner}</code>`, a: inner, image: bins[href(c)] ? `<img src="${bins[href(c)]}" loading="lazy" decoding="async">` : '' }[t] ?? inner;
  }).join('');
  const block = (n, level) => [...n.children].map((c) => {
    switch (c.localName) {
      case 'title': return `<h${Math.min(level, 6)}>${[...c.children].map(inline).join('<br>')}</h${Math.min(level, 6)}>`;
      case 'subtitle': return `<h${Math.min(level + 1, 6)}>${inline(c)}</h${Math.min(level + 1, 6)}>`;
      case 'p': return `<p>${inline(c)}</p>`;
      case 'empty-line': return '<p><br></p>';
      case 'section': { const inner = block(c, level + 1); return level === 1 ? `<div class="epch" style="contain-intrinsic-block-size:auto ${Math.max(300, Math.round(inner.length / 3))}px">${inner}</div>` : inner; } // глава — отдельный блок
      case 'epigraph': case 'cite': return `<blockquote>${block(c, level)}</blockquote>`;
      case 'text-author': return `<p><i>${inline(c)}</i></p>`;
      case 'poem': case 'stanza': return block(c, level);
      case 'v': return `<p>${inline(c)}</p>`;
      case 'image': return bins[href(c)] ? `<p><img src="${bins[href(c)]}" loading="lazy" decoding="async"></p>` : '';
      case 'table': return '<table>' + [...c.children].map((tr) => '<tr>' + [...tr.children].map((td) => `<td>${inline(td)}</td>`).join('') + '</tr>').join('') + '</table>';
      default: return '';
    }
  }).join('');
  let html = '';
  for (const body of d.getElementsByTagName('body')) { if (body.getAttribute('name') === 'notes') html += '<hr>'; html += block(body, 1); }
  const cp = ti?.getElementsByTagName('coverpage')[0]?.getElementsByTagName('image')[0];
  const cover = (cp && bins[href(cp)]) || Object.values(bins)[0] || null; // обложка или первая картинка
  return { html: html || '<p></p>', title, author, cover };
}
export function writeFb2({ title, author = '', html }) {
  const x = (s) => String(s).replace(/[&<>]/g, (c) => ({ '&': '&amp;', '<': '&lt;', '>': '&gt;' }[c]));
  const d = document.createElement('div'); d.innerHTML = html;
  const binaries = []; let imgN = 0;
  const inline = (n) => [...n.childNodes].map((c) => {
    if (c.nodeType === 3) return x(c.textContent);
    if (c.nodeType !== 1) return '';
    const t = c.tagName, inner = inline(c);
    if (t === 'B' || t === 'STRONG') return `<strong>${inner}</strong>`;
    if (t === 'I' || t === 'EM') return `<emphasis>${inner}</emphasis>`;
    if (t === 'S' || t === 'STRIKE' || t === 'DEL') return `<strikethrough>${inner}</strikethrough>`;
    if (t === 'SUB' || t === 'SUP') return `<${t.toLowerCase()}>${inner}</${t.toLowerCase()}>`;
    if (t === 'BR') return ' ';
    return inner;
  }).join('');
  const sections = []; let cur = { title: null, body: '' };
  const push = (s) => { cur.body += s; };
  const walk = (node) => {
    for (const n of node.childNodes) {
      if (n.nodeType === 3) { if (n.textContent.trim()) push(`<p>${x(n.textContent.trim())}</p>`); continue; }
      if (n.nodeType !== 1) continue;
      const t = n.tagName;
      if (/^H[1-6]$/.test(t)) {
        if (cur.body || cur.title) sections.push(cur);
        cur = { title: inline(n), body: '' };
      } else if (t === 'IMG') {
        const m = (n.getAttribute('src') || '').match(/^data:([^;]+);base64,(.*)$/);
        if (m) { const id = 'img' + ++imgN; binaries.push(`<binary id="${id}" content-type="${m[1]}">${m[2]}</binary>`); push(`<image l:href="#${id}"/>`); }
      } else if (t === 'TABLE') {
        n.querySelectorAll('tr').forEach((tr) => push(`<p>${[...tr.children].map((td) => inline(td)).join(' | ')}</p>`));
      } else if (t === 'UL' || t === 'OL') {
        [...n.children].forEach((li, i) => push(`<p>${t === 'OL' ? i + 1 + '.' : '•'} ${inline(li)}</p>`));
      } else if (t === 'BLOCKQUOTE') { push('<cite>'); walk(n); push('</cite>'); }
      else if (t === 'HR') push('<empty-line/>');
      else if (t === 'PRE') n.textContent.split('\n').forEach((l) => push(l.trim() ? `<p>${x(l)}</p>` : '<empty-line/>'));
      else if (n.querySelector('p,div,h1,h2,h3,h4,h5,h6,table,ul,ol,img,pre,blockquote')) {
        if (n.querySelector('img') && !n.querySelector('p,div,h1,h2,h3,table,ul,ol')) { walk(n); }
        else walk(n);
      } else { const s = inline(n).trim(); push(s ? `<p>${s}</p>` : '<empty-line/>'); }
    }
  };
  walk(d);
  sections.push(cur);
  const parts = author.trim().split(/\s+/);
  const body = sections.map((s) => `<section>${s.title ? `<title><p>${s.title}</p></title>` : ''}${s.body || '<empty-line/>'}</section>`).join('\n');
  return `<?xml version="1.0" encoding="utf-8"?>
<FictionBook xmlns="http://www.gribuser.ru/xml/fictionbook/2.0" xmlns:l="http://www.w3.org/1999/xlink">
<description><title-info><genre>prose</genre><author><first-name>${x(parts[0] || '')}</first-name><last-name>${x(parts.slice(1).join(' ') || '')}</last-name></author><book-title>${x(title)}</book-title><lang>ru</lang></title-info>
<document-info><author><nickname>DocMaster</nickname></author><program-used>DocMaster</program-used><date>${new Date().toISOString().slice(0, 10)}</date><id>${Date.now()}</id><version>1.0</version></document-info></description>
<body><title><p>${x(title)}</p></title>
${body}
</body>
${binaries.join('\n')}
</FictionBook>`;
}
