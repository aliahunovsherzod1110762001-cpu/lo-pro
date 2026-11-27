// История чтения: копии файлов и позиции (IndexedDB внутри приложения, никуда не отправляется)
const DB = 'lopro-library', VER = 1, MAX_FILE = 150 * 1024 * 1024, MAX_ITEMS = 60;
let dbp = null;
function db() {
  if (dbp) return dbp;
  dbp = new Promise((res, rej) => {
    const r = indexedDB.open(DB, VER);
    r.onupgradeneeded = () => { const d = r.result; if (!d.objectStoreNames.contains('meta')) d.createObjectStore('meta', { keyPath: 'id' }); if (!d.objectStoreNames.contains('files')) d.createObjectStore('files'); };
    r.onsuccess = () => res(r.result); r.onerror = () => rej(r.error);
  });
  return dbp;
}
const tx = async (store, mode, fn) => { const d = await db(); return new Promise((res, rej) => { const t = d.transaction(store, mode); const s = t.objectStore(store); const out = fn(s); t.oncomplete = () => res(out && 'result' in out ? out.result : out); t.onerror = () => rej(t.error); t.onabort = () => rej(t.error); }); };

export const fileId = (f) => `${f.name}|${f.size}`;
export async function list() {
  try { const all = await tx('meta', 'readonly', (s) => s.getAll()); return (all || []).sort((a, b) => b.openedAt - a.openedAt); } catch (e) { return []; }
}
export async function getMeta(id) { try { return await tx('meta', 'readonly', (s) => s.get(id)); } catch (e) { return null; } }
export async function getFile(id) {
  const m = await getMeta(id); const blob = await tx('files', 'readonly', (s) => s.get(id));
  return blob && m ? new File([blob], m.name, { type: blob.type }) : null;
}
// запомнить открытый файл (копия + сведения)
export async function remember(file, info = {}) {
  if (!file || !file.size) return null;
  const id = fileId(file);
  try {
    const old = await getMeta(id);
    const m = { id, name: file.name, size: file.size, progress: 0, pos: null, bookmarks: [], ...(old || {}), ...info, openedAt: Date.now() };
    if (!old && file.size > MAX_FILE) m.noCopy = true;
    await tx('meta', 'readwrite', (s) => s.put(m));
    // копия файла для «Истории» сохраняется в фоне — открытие большой книги не ждёт
    if (!old && file.size <= MAX_FILE) tx('files', 'readwrite', (s) => s.put(file.slice(0, file.size, file.type), id)).catch((e) => console.warn('library file', e));
    // ограничиваем размер истории
    const all = await list();
    for (const x of all.slice(MAX_ITEMS)) await forget(x.id);
    return m;
  } catch (e) { console.warn('library', e); return null; }
}
export async function update(id, patch) {
  try { const m = await getMeta(id); if (!m) return; Object.assign(m, patch); await tx('meta', 'readwrite', (s) => s.put(m)); return m; } catch (e) { return null; }
}
export async function forget(id) {
  try { await tx('meta', 'readwrite', (s) => s.delete(id)); await tx('files', 'readwrite', (s) => s.delete(id)); } catch (e) { /* */ }
}
export async function clearAll() { const all = await list(); for (const m of all) await forget(m.id); }
