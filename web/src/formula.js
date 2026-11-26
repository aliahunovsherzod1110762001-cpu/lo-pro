// Небольшой движок формул в стиле Excel (поддерживает английские и русские имена функций)
export function colToNum(s) { let n = 0; for (const ch of s.toUpperCase()) n = n * 26 + (ch.charCodeAt(0) - 64); return n - 1; }
export function numToCol(i) { let s = ''; i++; while (i > 0) { const m = (i - 1) % 26; s = String.fromCharCode(65 + m) + s; i = Math.floor((i - 1) / 26); } return s; }
export const addr = (r, c) => numToCol(c) + (r + 1);

const flat = (args) => args.flat(Infinity);
const nums = (args) => flat(args).filter((v) => typeof v === 'number' && !isNaN(v));
const truthy = (v) => (typeof v === 'string' ? v !== '' && v.toUpperCase() !== 'FALSE' && v.toUpperCase() !== 'ЛОЖЬ' : !!v);
function crit(c) {
  if (typeof c === 'number') return (v) => v === c;
  const m = String(c).match(/^(<=|>=|<>|<|>|=)?(.*)$/);
  const op = m[1] || '=', raw = m[2], n = Number(raw.replace(',', '.'));
  const val = raw !== '' && !isNaN(n) ? n : raw.toLowerCase();
  return (v) => {
    const x = typeof val === 'number' ? v : String(v).toLowerCase();
    switch (op) { case '<': return x < val; case '>': return x > val; case '<=': return x <= val; case '>=': return x >= val; case '<>': return x !== val; default: return x === val; }
  };
}
const F = {
  SUM: (...a) => nums(a).reduce((s, x) => s + x, 0),
  AVERAGE: (...a) => { const n = nums(a); return n.length ? n.reduce((s, x) => s + x, 0) / n.length : '#DIV/0!'; },
  MIN: (...a) => { const n = nums(a); return n.length ? Math.min(...n) : 0; },
  MAX: (...a) => { const n = nums(a); return n.length ? Math.max(...n) : 0; },
  COUNT: (...a) => nums(a).length,
  COUNTA: (...a) => flat(a).filter((v) => v !== '' && v != null).length,
  PRODUCT: (...a) => nums(a).reduce((s, x) => s * x, 1),
  IF: (c, a = true, b = false) => (truthy(c) ? a : b),
  AND: (...a) => flat(a).every(truthy), OR: (...a) => flat(a).some(truthy), NOT: (a) => !truthy(a),
  ROUND: (x, d = 0) => { const k = 10 ** d; return Math.round(x * k) / k; },
  ROUNDUP: (x, d = 0) => { const k = 10 ** d; return Math.ceil(x * k) / k; },
  ROUNDDOWN: (x, d = 0) => { const k = 10 ** d; return Math.floor(x * k) / k; },
  INT: (x) => Math.floor(x), ABS: (x) => Math.abs(x), SQRT: (x) => Math.sqrt(x), POWER: (x, y) => x ** y, MOD: (x, y) => x % y,
  LEN: (s) => String(s).length, UPPER: (s) => String(s).toUpperCase(), LOWER: (s) => String(s).toLowerCase(), TRIM: (s) => String(s).trim(),
  CONCATENATE: (...a) => flat(a).join(''), CONCAT: (...a) => flat(a).join(''),
  LEFT: (s, n = 1) => String(s).slice(0, n), RIGHT: (s, n = 1) => String(s).slice(-n),
  TODAY: () => new Date().toLocaleDateString('ru-RU'), NOW: () => new Date().toLocaleString('ru-RU'),
  SUMIF: (range, c, sumRange) => { const r = flat([range]), s = sumRange ? flat([sumRange]) : r, t = crit(c); return r.reduce((acc, v, i) => acc + (t(v) && typeof s[i] === 'number' ? s[i] : 0), 0); },
  COUNTIF: (range, c) => { const t = crit(c); return flat([range]).filter(t).length; },
};
const RU = { СУММ: 'SUM', СРЗНАЧ: 'AVERAGE', МИН: 'MIN', МАКС: 'MAX', СЧЁТ: 'COUNT', СЧЕТ: 'COUNT', СЧЁТЗ: 'COUNTA', СЧЕТЗ: 'COUNTA', ПРОИЗВЕД: 'PRODUCT', ЕСЛИ: 'IF', И: 'AND', ИЛИ: 'OR', НЕ: 'NOT', ОКРУГЛ: 'ROUND', ОКРУГЛВВЕРХ: 'ROUNDUP', ОКРУГЛВНИЗ: 'ROUNDDOWN', ЦЕЛОЕ: 'INT', ABS: 'ABS', КОРЕНЬ: 'SQRT', СТЕПЕНЬ: 'POWER', ОСТАТ: 'MOD', ДЛСТР: 'LEN', ПРОПИСН: 'UPPER', СТРОЧН: 'LOWER', СЖПРОБЕЛЫ: 'TRIM', СЦЕПИТЬ: 'CONCATENATE', СЦЕП: 'CONCAT', ЛЕВСИМВ: 'LEFT', ПРАВСИМВ: 'RIGHT', СЕГОДНЯ: 'TODAY', ТДАТА: 'NOW', СУММЕСЛИ: 'SUMIF', СЧЁТЕСЛИ: 'COUNTIF', СЧЕТЕСЛИ: 'COUNTIF' };
export const FUNCTION_NAMES = Object.keys(F);

const TOKEN = /\s*(?:("(?:[^"]|"")*")|((?:'[^']+'|[A-Za-zА-Яа-яЁё_][\wА-Яа-яЁё. ]*?)!)?(\$?[A-Za-z]{1,3}\$?\d+(?::\$?[A-Za-z]{1,3}\$?\d+)?)(?![\wА-Яа-яЁё(])|(\d+(?:[.,]\d+)?(?:[eE][+-]?\d+)?)|([A-Za-zА-Яа-яЁё_][\wА-Яа-яЁё.]*)\s*\(|(<=|>=|<>|[-+*/^&=<>(),;%]))/y;

function translate(src) {
  let out = '', i = 0; const refs = [];
  while (i < src.length) {
    TOKEN.lastIndex = i;
    const m = TOKEN.exec(src);
    if (!m) { if (/^\s*$/.test(src.slice(i))) break; throw new Error('#ERROR'); }
    i = TOKEN.lastIndex;
    if (m[1]) out += JSON.stringify(m[1].slice(1, -1).replace(/""/g, '"'));
    else if (m[3]) {
      const sheet = m[2] ? m[2].slice(0, -1).replace(/^'|'$/g, '') : null;
      const ref = m[3].replace(/\$/g, '').toUpperCase();
      refs.push(ref);
      out += `$ref(${JSON.stringify(ref)},${JSON.stringify(sheet)})`;
    } else if (m[4]) out += m[4].replace(',', '.');
    else if (m[5]) {
      const up = m[5].toUpperCase(); const name = RU[up] || up;
      if (!F[name]) throw new Error('#NAME?');
      out += `$f.${name}(`;
    } else {
      const op = m[6];
      out += { '^': '**', '&': '+""+', '=': '==', '<>': '!=', ';': ',', '%': '/100' }[op] ?? op;
    }
  }
  return out;
}

// sheets: [{name, rows}] ; возвращает функцию get(sheetIndex, r, c) -> вычисленное значение
export function createEvaluator(sheets) {
  const cache = new Map(), stack = new Set();
  const compiled = new Map();
  const parseVal = (raw) => {
    if (raw == null || raw === '') return '';
    if (typeof raw === 'number') return raw;
    const s = String(raw);
    if (/^-?\d+([.,]\d+)?$/.test(s.trim())) return Number(s.trim().replace(',', '.'));
    return s;
  };
  function get(si, r, c) {
    const key = si + ':' + r + ':' + c;
    if (cache.has(key)) return cache.get(key);
    const raw = sheets[si]?.rows[r]?.[c];
    let val;
    if (typeof raw === 'string' && raw.startsWith('=') && raw.length > 1) {
      if (stack.has(key)) return '#REF!';
      stack.add(key);
      try {
        let fn = compiled.get(raw);
        if (!fn) { fn = new Function('$ref', '$f', 'return (' + translate(raw.slice(1)) + ');'); compiled.set(raw, fn); }
        const $ref = (ref, sheet) => {
          let s2 = si;
          if (sheet) { s2 = sheets.findIndex((s) => s.name.toLowerCase() === sheet.toLowerCase()); if (s2 < 0) throw new Error('#REF!'); }
          const [a, b] = ref.split(':');
          const pa = a.match(/([A-Z]+)(\d+)/); const r1 = +pa[2] - 1, c1 = colToNum(pa[1]);
          if (!b) return get(s2, r1, c1);
          const pb = b.match(/([A-Z]+)(\d+)/); const r2 = +pb[2] - 1, c2 = colToNum(pb[1]);
          const res = [];
          for (let y = Math.min(r1, r2); y <= Math.max(r1, r2); y++) for (let x = Math.min(c1, c2); x <= Math.max(c1, c2); x++) res.push(get(s2, y, x));
          return res;
        };
        val = fn($ref, F);
        if (typeof val === 'number' && !isFinite(val)) val = '#DIV/0!';
        if (typeof val === 'boolean') val = val ? 'TRUE' : 'FALSE';
        if (typeof val === 'number') val = Math.round(val * 1e10) / 1e10;
      } catch (e) { val = e.message && e.message.startsWith('#') ? e.message : '#ERROR'; }
      stack.delete(key);
    } else val = parseVal(raw);
    cache.set(key, val);
    return val;
  }
  return { get, reset: () => cache.clear() };
}
