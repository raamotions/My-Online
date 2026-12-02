/* My Online — ubah massal produk dari file Excel (template marketplace) */
(() => {
'use strict';

const $ = (s, r = document) => r.querySelector(s);
const $$ = (s, r = document) => [...r.querySelectorAll(s)];
const COLS = 9;                       // A:I
const LETTERS = 'ABCDEFGHI'.split('');
const COL_NAME = 4, COL_DESC = 6;     // E, G
const DATA_START = 6;                 // data produk mulai baris 6
const TAG_RE = /<\/?[a-zA-Z!][^>]*>/g;
const WORD = /[\p{L}\p{N}_]/u;
const NAME_MAX = 255, NAME_MIN = 25;   // batas panjang nama produk TikTok
const NS_R = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships';

const state = {
  id: null, log: [], saveText: '', dirtyAt: 0, onlyBad: false,
  fileName: '', zip: null, sheetPath: '', sheetXml: '',
  headers: [], rows: [], orig: [], undo: [],
  filter: '', view: [], page: 1, pageSize: 50,
  bulk: { open: false, collapsed: false, col: COL_NAME, mode: 'replace',
          matches: [], idx: 0, counts: [], rowsCount: 0, kws: [], opts: {}, pos: 'before' },
};

/* ---------- util ---------- */
const esc = s => String(s).replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/>/g, '&gt;').replace(/"/g, '&quot;');
const escRe = s => s.replace(/[.*+?^${}()|[\]\\]/g, '\\$&');
const fmt = n => n.toLocaleString('id-ID');
const debounce = (fn, ms) => { let t; return (...a) => { clearTimeout(t); t = setTimeout(() => fn(...a), ms); }; };
const nameBad = v => v.length > NAME_MAX || (v.length > 0 && v.length < NAME_MIN);
/* ---------- saran penyesuaian nama (panjang 25–255) ---------- */
const CONNECT = new Set(['/', '-', ',', '&', '+', 'untuk', 'dan', 'yang', 'dengan', 'dgn', 'cocok', 'buat', 'for']);
const normW = w => w.toLowerCase().replace(/[^\p{L}\p{N}]/gu, '');
function tidyName(s) {
  s = s.replace(/\s+/g, ' ').replace(/(?:\s*\/\s*){2,}/g, ' / ').trim();
  const t = s.split(' ');
  while (t.length && CONNECT.has(t[t.length - 1].toLowerCase())) t.pop();
  while (t.length && (t[0] === '/' || t[0] === '-' || t[0] === ',')) t.shift();
  return t.join(' ');
}
function dedupePhrases(s) {            // "cocok untuk cocok untuk X" -> "cocok untuk X"
  let prev;
  do { prev = s; s = s.replace(/(^|\s)((?:\S+\s+){0,3}\S+)(?:\s+\2)+(?=\s|$)/gi, '$1$2'); } while (s !== prev);
  return s;
}
function dedupeSegments(s) {           // "A / B / A" -> "A / B"
  if (!s.includes('/')) return s;
  const seen = new Set();
  return s.split('/').map(x => x.trim()).filter(x => {
    const k = x.toLowerCase(); if (!k || seen.has(k)) return false; seen.add(k); return true;
  }).join(' / ');
}
function shortenName(name) {
  let s = name.replace(/\s+/g, ' ').trim();
  if (s.length <= NAME_MAX) return s;
  s = tidyName(dedupePhrases(dedupeSegments(dedupePhrases(s))));          // 1) buang pengulangan
  if (s.length <= NAME_MAX) return s;
  let t = s.split(' '), len = s.length;                                   // 2) buang kata ganda dari belakang
  const first = new Set(), dup = [];
  t.forEach((w, i) => { const k = normW(w); if (!k) return; if (first.has(k)) dup.push(i); else first.add(k); });
  const drop = new Set();
  for (let j = dup.length - 1; j >= 0 && len > NAME_MAX; j--) { drop.add(dup[j]); len -= t[dup[j]].length + 1; }
  s = tidyName(t.filter((_, i) => !drop.has(i)).join(' '));
  if (s.length <= NAME_MAX) return s;
  t = s.split(' ');                                                       // 3) potong di batas kata
  while (t.length > 1 && t.join(' ').length > NAME_MAX) t.pop();
  return tidyName(t.join(' '));
}
function lengthenName(name, v) {
  let s = name.replace(/\s+/g, ' ').trim();
  const has = w => s.toLowerCase().split(/[^\p{L}\p{N}]+/u).includes(normW(w));
  const add = phrase => {
    const ws = phrase.split(' ').filter(w => normW(w) && !has(w));
    if (!ws.length) return;
    const cand = s + ' ' + ws.join(' ');
    if (cand.length <= NAME_MAX) s = cand;
  };
  const TARGET = 40;
  const cat = (v[2] || '').replace(/\s*\(\d+\)\s*$/, '').trim();       // kategori tanpa kode
  if (cat && s.length < TARGET) add(cat);
  const brand = (v[3] || '').replace(/\s*\(\d+\)\s*$/, '').trim();
  if (brand && !/tidak ada|no brand/i.test(brand) && s.length < TARGET) add(brand);
  if (s.length < TARGET) {
    const words = htmlToText(v[6] || '').replace(/\s+/g, ' ').trim().split(' ').slice(0, 14);
    for (const w of words) { if (s.length >= TARGET) break; add(w); }
  }
  return s;
}
function suggestName(text, v) {
  if (text.length > NAME_MAX) return shortenName(text);
  if (text.trim().length < NAME_MIN) return lengthenName(text, v);
  return text;
}
const colIdx = letters => { let n = 0; for (const ch of letters) n = n * 26 + ch.charCodeAt(0) - 64; return n - 1; };

let toastTimer;
function toast(msg, actionLabel, action) {
  const t = $('#toast');
  t.innerHTML = '<span></span>';
  t.firstChild.textContent = msg;
  if (actionLabel) {
    const b = document.createElement('button');
    b.textContent = actionLabel;
    b.onclick = () => { action(); t.classList.add('hidden'); };
    t.appendChild(b);
  }
  t.classList.remove('hidden');
  clearTimeout(toastTimer);
  toastTimer = setTimeout(() => t.classList.add('hidden'), actionLabel ? 7000 : 3200);
}

/* ---------- baca xlsx ---------- */
const parseXml = s => new DOMParser().parseFromString(s, 'application/xml');

function textOf(si) {
  let out = '';
  for (const t of si.getElementsByTagName('t')) {
    if (t.parentNode.nodeName === 'rPh') continue;
    out += t.textContent;
  }
  return out;
}

async function parseWorkbook(buf) {
  const zip = await JSZip.loadAsync(buf);
  const wb = parseXml(await zip.file('xl/workbook.xml').async('string'));
  const rels = parseXml(await zip.file('xl/_rels/workbook.xml.rels').async('string'));
  const sheets = [...wb.getElementsByTagName('sheet')];
  const sh = sheets.find(s => s.getAttribute('name') === 'Template') || sheets[0];
  const rid = sh.getAttributeNS(NS_R, 'id') || sh.getAttribute('r:id');
  const rel = [...rels.getElementsByTagName('Relationship')].find(r => r.getAttribute('Id') === rid);
  const target = rel.getAttribute('Target');
  const sheetPath = target.startsWith('/') ? target.slice(1) : 'xl/' + target.replace(/^\.\//, '');

  const sst = [];
  const ssFile = zip.file('xl/sharedStrings.xml');
  if (ssFile) {
    const ss = parseXml(await ssFile.async('string'));
    for (const si of ss.getElementsByTagName('si')) sst.push(textOf(si));
  }

  const sheetXml = await zip.file(sheetPath).async('string');
  const doc = parseXml(sheetXml);
  const grid = new Map();
  for (const row of doc.getElementsByTagName('row')) {
    const rn = +row.getAttribute('r');
    const arr = new Array(COLS).fill('');
    for (const c of row.getElementsByTagName('c')) {
      const m = /^([A-Z]+)(\d+)$/.exec(c.getAttribute('r'));
      if (!m) continue;
      const ci = colIdx(m[1]);
      if (ci >= COLS) continue;
      const t = c.getAttribute('t');
      let val = '';
      if (t === 'inlineStr') {
        const is = c.getElementsByTagName('is')[0];
        val = is ? textOf(is) : '';
      } else {
        const v = c.getElementsByTagName('v')[0];
        val = v ? v.textContent : '';
        if (t === 's') val = sst[+val] ?? '';
      }
      arr[ci] = val;
    }
    grid.set(rn, arr);
  }
  const labelRow = grid.get(3) || grid.get(1) || new Array(COLS).fill('');
  const keyRow = grid.get(1) || new Array(COLS).fill('');
  const headers = LETTERS.map((_, i) => labelRow[i] || keyRow[i] || '');
  const rows = [];
  const maxRow = Math.max(...grid.keys());
  for (let r = DATA_START; r <= maxRow; r++) {
    const arr = grid.get(r);
    if (arr && arr.some(v => v !== '')) rows.push({ n: r, v: arr.slice() });
  }
  return { zip, sheetPath, sheetXml, headers, rows, template: (keyRow[0] || '') === 'product_id' };
}

/* ---------- penyimpanan otomatis (IndexedDB, cadangan: memori) ---------- */
let dbOK = true, dbp = null, metas = [], saveT = null;
const mem = { files: new Map(), blobs: new Map() };
const reqP = r => new Promise((res, rej) => { r.onsuccess = () => res(r.result); r.onerror = () => rej(r.error); });
function openDB() {
  if (dbp) return dbp;
  dbp = new Promise((res, rej) => {
    if (!window.indexedDB) return rej(new Error('IndexedDB tidak ada'));
    const r = indexedDB.open('my-online', 1);
    r.onupgradeneeded = () => { r.result.createObjectStore('files', { keyPath: 'id' }); r.result.createObjectStore('blobs'); };
    r.onsuccess = () => res(r.result);
    r.onerror = () => rej(r.error);
    r.onblocked = () => rej(new Error('blocked'));
  });
  return dbp;
}
async function st(op, store, a, b) {
  if (dbOK) {
    try {
      const d = await openDB();
      if (op === 'all') return await reqP(d.transaction(store).objectStore(store).getAll());
      if (op === 'get') return await reqP(d.transaction(store).objectStore(store).get(a));
      const t = d.transaction(store, 'readwrite');
      const os = t.objectStore(store);
      if (op === 'put') (b === undefined ? os.put(a) : os.put(a, b)); else os.delete(a);
      return await new Promise((res, rej) => { t.oncomplete = () => res(); t.onerror = t.onabort = () => rej(t.error); });
    } catch (e) {
      console.warn(e); dbOK = false;
      toast('Penyimpanan otomatis tidak tersedia di browser ini (mode privat?).');
    }
  }
  const m = mem[store];
  if (op === 'all') return [...m.values()];
  if (op === 'get') return m.get(a);
  if (op === 'put') m.set(store === 'files' ? a.id : b, a); else m.delete(a);
}

const when = t => new Date(t).toLocaleString('id-ID', { day: 'numeric', month: 'short', hour: '2-digit', minute: '2-digit' });
function logAdd(text) { state.log.push({ t: Date.now(), text }); if (state.log.length > 100) state.log.shift(); }
function setSaveStatus(t) { state.saveText = t; const el = $('#saveStat'); if (el) el.textContent = t; }
function scheduleSave() {
  if (!state.id) return;
  state.dirtyAt = Date.now();
  setSaveStatus('Menyimpan…');
  clearTimeout(saveT);
  saveT = setTimeout(saveNow, 500);
}
async function saveNow() {
  clearTimeout(saveT); saveT = null;
  const id = state.id;
  const m = id && metas.find(x => x.id === id);
  if (!m) return;
  const edits = {}; let n = 0;
  state.rows.forEach((r, ri) => r.v.forEach((v, c) => { if (v !== state.orig[ri][c]) { edits[ri + ':' + c] = v; n++; } }));
  Object.assign(m, { edits, changed: n, undo: state.undo.slice(-10), log: state.log.slice(-100), page: state.page,
                     updatedAt: state.dirtyAt || m.updatedAt });
  state.dirtyAt = 0;
  await st('put', 'files', m);
  if (state.id === id) setSaveStatus('✓ Tersimpan otomatis');
  renderTabs();
}

async function addFiles(list) {
  const files = [...list].filter(f => {
    if (/\.(xlsx|xlsm)$/i.test(f.name)) return true;
    toast(`"${f.name}" dilewati: harus berformat .xlsx`); return false;
  });
  let last = null, ok = 0;
  for (const f of files) {
    try {
      const buf = await f.arrayBuffer();
      const p = await parseWorkbook(buf);
      const id = Date.now().toString(36) + Math.random().toString(36).slice(2, 6);
      const now = Date.now();
      const meta = { id, name: f.name, size: f.size, rowsCount: p.rows.length, createdAt: now, updatedAt: now,
                     changed: 0, edits: {}, undo: [], log: [{ t: now, text: 'File diunggah' }], page: 1 };
      if (!p.template) meta.log.push({ t: now, text: 'Format berbeda dari template, tetap ditampilkan' });
      await st('put', 'blobs', buf, id);
      await st('put', 'files', meta);
      metas.push(meta); last = id; ok++;
    } catch (err) {
      console.error(err);
      toast(`Gagal membaca "${f.name}". Pastikan file .xlsx yang valid.`);
    }
  }
  if (last) {
    await activate(last, true);
    if (ok > 1) toast(`${ok} file ditambahkan. Pindah file lewat tab di atas tabel.`);
  }
}

async function activate(id, scroll) {
  if (state.id && state.id !== id) await saveNow();
  const meta = metas.find(m => m.id === id);
  if (!meta) return;
  const buf = await st('get', 'blobs', id);
  if (!buf) { toast('Data file tidak ditemukan.'); return; }
  let p;
  try { p = await parseWorkbook(buf); } catch (e) { console.error(e); toast('Gagal membuka file.'); return; }
  const orig = p.rows.map(r => r.v.slice());
  for (const [k, val] of Object.entries(meta.edits || {})) {
    const [ri, c] = k.split(':').map(Number);
    if (p.rows[ri]) p.rows[ri].v[c] = val;
  }
  Object.assign(state, {
    onlyBad: false, id, fileName: meta.name, zip: p.zip, sheetPath: p.sheetPath, sheetXml: p.sheetXml, headers: p.headers,
    rows: p.rows, orig, undo: meta.undo || [], log: meta.log || [], filter: '', page: meta.page || 1,
    saveText: meta.changed ? '✓ Tersimpan otomatis' : '',
  });
  try { localStorage.setItem('mo_active', id); } catch (e) {}
  $('#search').value = '';
  $('#fiName').textContent = meta.name;
  $('#uploadCard').classList.add('loaded');
  $('#fileInfo').classList.remove('hidden');
  $('#workArea').classList.remove('hidden');
  applyFilter(true);
  if (state.bulk.open) recompute(true);
  updateUndo(); renderTabs();
  if (scroll) $('#workArea').scrollIntoView({ behavior: 'smooth', block: 'start' });
}

function resetUI() {
  Object.assign(state, { id: null, zip: null, rows: [], orig: [], undo: [], log: [], view: [], filter: '', page: 1 });
  try { localStorage.removeItem('mo_active'); } catch (e) {}
  $('#workArea').classList.add('hidden');
  $('#uploadCard').classList.remove('loaded');
  $('#fileInfo').classList.add('hidden');
  if (state.bulk.open) closeBulk();
}

function askConfirm(text, name) {
  return new Promise(res => {
    $('#cfText').textContent = text;
    $('#cfName').textContent = name || '';
    const m = $('#confirmModal');
    m.classList.remove('hidden');
    const done = v => { m.classList.add('hidden'); m.onclick = null; $('#cfYes').onclick = $('#cfNo').onclick = null; res(v); };
    $('#cfYes').onclick = () => done(true);
    $('#cfNo').onclick = () => done(false);
    m.onclick = e => { if (e.target === m) done(false); };
  });
}

async function deleteFile(id) {
  const m0 = metas.find(m => m.id === id);
  if (!(await askConfirm('Apakah kamu yakin menghapus file ini?', m0 ? m0.name : ''))) return;
  if (state.id === id) state.id = null;
  await st('del', 'files', id); await st('del', 'blobs', id);
  metas = metas.filter(m => m.id !== id);
  if (!state.id) {
    const next = metas.slice().sort((a, b) => b.updatedAt - a.updatedAt)[0];
    if (next) await activate(next.id, false); else resetUI();
  }
  renderTabs(); renderHist();
}

function renderTabs() {
  const t = $('#tabs');
  t.innerHTML = metas.slice().sort((a, b) => a.createdAt - b.createdAt).map(m => {
    const ch = m.id === state.id ? changedCount() : m.changed;
    return `<div class="tab${m.id === state.id ? ' on' : ''}" role="button" tabindex="0" data-id="${m.id}" title="${esc(m.name)}">` +
           `<span class="tn">${esc(m.name)}</span>${ch ? '<i class="dot"></i>' : ''}` +
           `<span class="tx" role="button" aria-label="Hapus file" title="Hapus file">✕</span></div>`;
  }).join('');
  const on = t.querySelector('.on');
  if (on) t.scrollLeft = Math.max(0, on.offsetLeft - 24);
}

function renderHist() {
  const box = $('#histList');
  const list = metas.slice().sort((a, b) => b.updatedAt - a.updatedAt);
  if (!list.length) { box.innerHTML = '<p class="empty">Belum ada file. Upload file Excel untuk mulai.</p>'; return; }
  box.innerHTML = list.map(m => {
    const act = m.id === state.id;
    const ch = act ? changedCount() : m.changed;
    const log = (act ? state.log : (m.log || [])).slice().reverse();
    return `<div class="h-item${act ? ' on' : ''}" data-id="${m.id}">
      <div class="h-main"><strong>${esc(m.name)}</strong>${act ? ' <em class="pill">Sedang dibuka</em>' : ''}
        <span>${fmt(m.rowsCount)} produk · ${fmt(ch)} sel berubah</span>
        <span>Diubah ${when(m.updatedAt)} · diunggah ${when(m.createdAt)}</span></div>
      <div class="h-btns">${act ? '' : '<button class="btn primary small" data-a="open" type="button">Buka</button>'}
        <button class="btn ghost small" data-a="dl" type="button">Unduh</button>
        <button class="btn ghost small" data-a="del" type="button">Hapus</button></div>
      <details><summary>Aktivitas (${log.length})</summary>
        <ul>${log.map(l => `<li><time>${when(l.t)}</time> ${esc(l.text)}</li>`).join('')}</ul></details>
    </div>`;
  }).join('');
}

async function init() {
  try { if (navigator.storage && navigator.storage.persist) navigator.storage.persist(); } catch (e) {}
  metas = (await st('all', 'files')) || [];
  if (!metas.length) return;
  let id = null;
  try { id = localStorage.getItem('mo_active'); } catch (e) {}
  if (!metas.find(m => m.id === id)) id = metas.slice().sort((a, b) => b.updatedAt - a.updatedAt)[0].id;
  await activate(id, false);
}

/* ---------- tulis xlsx (ubah sel apa adanya, sisanya tidak disentuh) ---------- */
const xmlEsc = s => s.replace(/[\x00-\x08\x0B\x0C\x0E-\x1F]/g, '')
  .replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/>/g, '&gt;');

function setCellXml(xml, ref, text) {
  const key = '<c r="' + ref + '"';
  const i = xml.indexOf(key);
  const build = attrs => {
    attrs = attrs.replace(/\st="[^"]*"/, '');
    return text === ''
      ? '<c' + attrs + '/>'
      : '<c' + attrs + ' t="inlineStr"><is><t xml:space="preserve">' + xmlEsc(text) + '</t></is></c>';
  };
  if (i >= 0) {
    const tagEnd = xml.indexOf('>', i);
    const self = xml[tagEnd - 1] === '/';
    const attrs = xml.slice(i + 2, self ? tagEnd - 1 : tagEnd);
    const end = self ? tagEnd + 1 : xml.indexOf('</c>', tagEnd) + 4;
    return xml.slice(0, i) + build(attrs) + xml.slice(end);
  }
  // sel belum ada: sisipkan sesuai urutan kolom
  const m = /^([A-Z]+)(\d+)$/.exec(ref);
  const rowKey = '<row r="' + m[2] + '"';
  const ri = xml.indexOf(rowKey);
  const cell = build(' r="' + ref + '"');
  if (ri < 0) return xml.replace('</sheetData>', '<row r="' + m[2] + '">' + cell + '</row></sheetData>');
  const rowTagEnd = xml.indexOf('>', ri);
  if (xml[rowTagEnd - 1] === '/') {
    return xml.slice(0, rowTagEnd - 1) + '>' + cell + '</row>' + xml.slice(rowTagEnd + 1);
  }
  const rowEnd = xml.indexOf('</row>', rowTagEnd);
  const inner = xml.slice(rowTagEnd + 1, rowEnd);
  const want = colIdx(m[1]);
  let insertAt = inner.length;
  const re = /<c r="([A-Z]+)\d+"/g; let mm;
  while ((mm = re.exec(inner))) { if (colIdx(mm[1]) > want) { insertAt = mm.index; break; } }
  return xml.slice(0, rowTagEnd + 1 + insertAt) + cell + xml.slice(rowTagEnd + 1 + insertAt);
}

async function downloadXlsx() {
  if (!state.zip) return;
  let xml = state.sheetXml, n = 0;
  state.rows.forEach((row, ri) => row.v.forEach((val, c) => {
    if (val !== state.orig[ri][c]) { xml = setCellXml(xml, LETTERS[c] + row.n, val); n++; }
  }));
  state.zip.file(state.sheetPath, xml);
  const blob = await state.zip.generateAsync({
    type: 'blob', compression: 'DEFLATE',
    mimeType: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet',
  });
  const d = new Date(), p2 = x => String(x).padStart(2, '0');
  const name = `Produk-Tiktok-MyOnline-${p2(d.getDate())}${p2(d.getMonth() + 1)}${p2(d.getFullYear() % 100)}.xlsx`;
  const a = document.createElement('a');
  a.href = URL.createObjectURL(blob); a.download = name;
  document.body.appendChild(a); a.click(); a.remove();
  setTimeout(() => URL.revokeObjectURL(a.href), 4000);
  logAdd(n ? `Diunduh (${fmt(n)} sel berubah)` : 'Diunduh (tanpa perubahan)'); scheduleSave();
  const bad = badCount();
  toast((n ? `Diunduh: ${name} (${fmt(n)} sel berubah)` : 'Diunduh (belum ada perubahan).') +
        (bad ? ` ⚠ ${fmt(bad)} nama produk tidak valid (maks ${NAME_MAX} karakter) — TikTok bisa menolaknya.` : ''));
}

/* ---------- perubahan & undo ---------- */
function setCell(ri, c, val, rec) {
  const old = state.rows[ri].v[c];
  if (old === val) return;
  rec.push({ ri, c, old });
  state.rows[ri].v[c] = val;
}
function pushUndo(rec) {
  if (!rec.length) return;
  state.undo.push(rec);
  if (state.undo.length > 40) state.undo.shift();
  updateUndo();
  scheduleSave();
}
function undo() {
  const rec = state.undo.pop();
  if (!rec) return;
  for (let i = rec.length - 1; i >= 0; i--) state.rows[rec[i].ri].v[rec[i].c] = rec[i].old;
  logAdd(`Undo: ${fmt(rec.length)} sel dikembalikan`);
  updateUndo();
  scheduleSave();
  applyFilter(true);
  if (state.bulk.open) recompute(false);
  toast(`Undo: ${fmt(rec.length)} sel dikembalikan.`);
}
function updateUndo() { $('#btnUndo').disabled = !state.undo.length; }
function changedCount() {
  let n = 0;
  state.rows.forEach((r, ri) => r.v.forEach((v, c) => { if (v !== state.orig[ri][c]) n++; }));
  return n;
}

/* ---------- tabel ---------- */
function applyFilter(keepPage) {
  const q = state.filter.trim().toLowerCase();
  state.view = [];
  state.rows.forEach((r, ri) => {
    if (state.onlyBad && !nameBad(r.v[COL_NAME])) return;
    if (!q || r.v.some(v => v.toLowerCase().includes(q))) state.view.push(ri);
  });
  const pages = Math.max(1, Math.ceil(state.view.length / state.pageSize));
  state.page = keepPage ? Math.min(state.page, pages) : 1;
  renderTable();
}

function segmentsHtml(text, ms, cur, stripTags) {
  // ms: match urut, sudah di dalam text; tag HTML disembunyikan bila stripTags
  let html = '';
  const emit = (seg, off) => {
    let pos = 0, out = '';
    for (const m of ms) {
      const s = m.s - off, e = m.e - off;
      if (e <= 0 || s >= seg.length) continue;
      const a = Math.max(0, s), b = Math.min(seg.length, e);
      out += esc(seg.slice(pos, a)) + '<mark' + (m === cur ? ' class="cur"' : '') + '>' + esc(seg.slice(a, b)) + '</mark>';
      pos = b;
    }
    return out + esc(seg.slice(pos));
  };
  if (!stripTags) return emit(text, 0);
  const re = new RegExp(TAG_RE.source, 'g');
  let last = 0, t;
  const sep = () => { if (html && !html.endsWith(' ')) html += ' '; };
  while ((t = re.exec(text))) {
    if (t.index > last) html += emit(text.slice(last, t.index), last);
    sep();
    last = t.index + t[0].length;
  }
  if (last < text.length) html += emit(text.slice(last), last);
  return html;
}

function badCount() { let n = 0; for (const r of state.rows) if (nameBad(r.v[COL_NAME])) n++; return n; }

function renderTable() {
  if (state.onlyBad && !badCount()) { state.onlyBad = false; applyFilter(true); return; }
  const b = state.bulk;
  const byRow = new Map();
  if (b.open) b.matches.forEach(m => { (byRow.get(m.ri) || byRow.set(m.ri, []).get(m.ri)).push(m); });
  const cur = b.open ? b.matches[b.idx] : null;
  const showRaw = b.open && b.col === COL_DESC && !b.opts.html;

  const total = state.view.length;
  const pages = Math.max(1, Math.ceil(total / state.pageSize));
  state.page = Math.min(state.page, pages);
  const from = (state.page - 1) * state.pageSize;
  const slice = state.view.slice(from, from + state.pageSize);

  let h = '<thead><tr><th class="rn">#</th>';
  state.headers.forEach((t, i) => {
    h += `<th class="c-${LETTERS[i]}"><small>${LETTERS[i]}</small>${esc(t)}</th>`;
  });
  h += '</tr></thead><tbody>';
  if (!slice.length) h += `<tr class="emptyrow"><td colspan="${COLS + 1}">Tidak ada baris yang cocok.</td></tr>`;
  for (const ri of slice) {
    const row = state.rows[ri];
    const isCur = cur && cur.ri === ri;
    h += `<tr data-ri="${ri}"${isCur ? ' class="curRow"' : ''}><td class="rn">${row.n}</td>`;
    for (let c = 0; c < COLS; c++) {
      const raw = row.v[c];
      const changed = raw !== state.orig[ri][c];
      let inner;
      const ms = (b.open && c === b.col && byRow.get(ri)) || null;
      if (ms) inner = segmentsHtml(raw, ms, cur, c === COL_DESC && !showRaw);
      else if (c === COL_DESC) inner = esc(raw.replace(TAG_RE, ' ').replace(/\s{2,}/g, ' ').trim());
      else inner = esc(raw);
      const cls = ['cell', 'c-' + LETTERS[c]];
      if (c !== COL_NAME && c !== COL_DESC) cls.push('nowrap');
      if (changed) cls.push('changed');
      const isBad = c === COL_NAME && nameBad(raw);
      if (isBad) cls.push('bad');
      if (isCur && c === b.col) cls.push('open');
      h += `<td class="${cls.join(' ')}" data-c="${c}"><div class="clip">${inner}</div>${isBad ? `<span class="lenbadge">${raw.length} / ${NAME_MAX} karakter</span> <button type="button" class="fixbtn">✨ Sesuaikan</button>` : ''}</td>`;
    }
    h += '</tr>';
  }
  h += '</tbody>';

  const wrap = $('#tableWrap');
  const sl = wrap.scrollLeft, st = wrap.scrollTop;
  $('#table').innerHTML = h;
  wrap.scrollLeft = sl; wrap.scrollTop = st;

  renderPager(total, pages, from, slice.length);
  const ch = changedCount(), bad = badCount();
  $('#statLine').innerHTML =
    `<span><b>${fmt(state.rows.length)}</b> produk</span>` +
    (state.filter ? `<span>cocok pencarian: <b>${fmt(total)}</b></span>` : '') +
    `<span>sel berubah: <b class="${ch ? 'chg' : ''}">${fmt(ch)}</b></span>` +
    (bad ? `<button type="button" class="warnchip fix" id="btnFixAll">✨ Sesuaikan semua</button>` : '') +
    (bad ? `<button type="button" class="warnchip" id="btnBad">⚠ ${fmt(bad)} nama tidak valid (maks ${NAME_MAX}, min ${NAME_MIN} karakter) · ${state.onlyBad ? 'tampilkan semua' : 'lihat'}</button>` : '') +
    `<span id="saveStat" class="save">${esc(state.saveText || '')}</span>`;
  $('#fiMeta').textContent = `${fmt(state.rows.length)} produk · kolom A–I`;
}

function renderPager(total, pages, from, n) {
  $('#pager').innerHTML =
    `<div class="info">${total ? `Baris ${fmt(from + 1)}–${fmt(from + n)} dari ${fmt(total)}` : '0 baris'}</div>` +
    `<div class="ctrl">
       <select id="pgSize" aria-label="Baris per halaman">
         ${[25, 50, 100, 200].map(s => `<option value="${s}"${s === state.pageSize ? ' selected' : ''}>${s}/hal</option>`).join('')}
       </select>
       <button class="btn ghost small" id="pgPrev" ${state.page <= 1 ? 'disabled' : ''}>‹</button>
       <span class="info">${state.page} / ${pages}</span>
       <button class="btn ghost small" id="pgNext" ${state.page >= pages ? 'disabled' : ''}>›</button>
     </div>`;
}

function scrollToCur() {
  const wrap = $('#tableWrap');
  const el = wrap.querySelector('mark.cur');
  if (!el) return;
  const wr = wrap.getBoundingClientRect(), er = el.getBoundingClientRect();
  wrap.scrollTop += (er.top - wr.top) - wrap.clientHeight / 2 + er.height / 2;
  wrap.scrollLeft += (er.left - wr.left) - wrap.clientWidth / 2 + er.width / 2;
  const r2 = wrap.getBoundingClientRect();
  if (r2.top < 60 || r2.top > innerHeight * 0.45) window.scrollBy({ top: r2.top - 70, behavior: 'smooth' });
}

function showRow(ri) {
  let pos = state.view.indexOf(ri);
  if (pos < 0) { state.filter = ''; $('#search').value = ''; applyFilter(); pos = state.view.indexOf(ri); }
  state.page = Math.floor(pos / state.pageSize) + 1;
}

/* ---------- Ubah Massal: pencarian ---------- */
function readBulk() {
  const b = state.bulk;
  b.opts = {
    cs: !$('#optCase').checked,
    whole: $('#optWhole').checked,
    html: b.col === COL_DESC && $('#optHtml').checked,
    tidy: $('#optTidy').checked,
  };
  const seen = new Set();
  b.kws = $('#bkFind').value.split(',').map(s => s.trim()).filter(s => {
    const k = b.opts.cs ? s : s.toLowerCase();
    if (!s || seen.has(k)) return false;
    seen.add(k); return true;
  });
}

function findInText(text, re, o) {
  const out = [];
  const scan = (seg, off) => {
    re.lastIndex = 0; let m;
    while ((m = re.exec(seg))) {
      if (!m[0]) { re.lastIndex++; continue; }
      const s = off + m.index, e = s + m[0].length;
      if (o.whole) {
        const pb = text[s - 1], na = text[e];
        if ((pb && WORD.test(pb)) || (na && WORD.test(na))) continue;
      }
      out.push({ s, e, t: m[0] });
    }
  };
  if (o.html) {
    const tre = new RegExp(TAG_RE.source, 'g');
    let last = 0, t;
    while ((t = tre.exec(text))) {
      if (t.index > last) scan(text.slice(last, t.index), last);
      last = t.index + t[0].length;
    }
    if (last < text.length) scan(text.slice(last), last);
  } else scan(text, 0);
  return out;
}

function recompute(navigate) {
  const b = state.bulk;
  readBulk();
  const prevKey = b.matches[b.idx] ? b.matches[b.idx].ri + ':' + b.matches[b.idx].s : null;
  b.matches = []; b.counts = b.kws.map(() => 0); b.rowsCount = 0;
  if (b.kws.length && state.rows.length) {
    const re = new RegExp(b.kws.slice().sort((a, c) => c.length - a.length).map(escRe).join('|'), b.opts.cs ? 'g' : 'gi');
    const keyOf = t => (b.opts.cs ? t : t.toLowerCase());
    const kwKeys = b.kws.map(keyOf);
    state.rows.forEach((row, ri) => {
      const found = findInText(row.v[b.col], re, b.opts);
      if (!found.length) return;
      b.rowsCount++;
      for (const m of found) {
        m.ri = ri; m.k = kwKeys.indexOf(keyOf(m.t));
        if (m.k >= 0) b.counts[m.k]++;
        b.matches.push(m);
      }
    });
  }
  if (!b.matches.length) b.idx = 0;
  else if (navigate === 'keep' && prevKey) {
    const f = b.matches.findIndex(m => m.ri + ':' + m.s === prevKey);
    b.idx = f >= 0 ? f : Math.min(b.idx, b.matches.length - 1);
  } else if (navigate) b.idx = 0;
  else b.idx = Math.min(b.idx, Math.max(0, b.matches.length - 1));

  if (navigate === true && b.matches.length) showRow(b.matches[b.idx].ri);
  renderTable();
  renderBulk();
  if (navigate === true && b.matches.length) scrollToCur();
}

function goTo(i) {
  const b = state.bulk;
  if (!b.matches.length) return;
  b.idx = (i + b.matches.length) % b.matches.length;
  showRow(b.matches[b.idx].ri);
  renderTable(); renderBulk(); scrollToCur();
}

/* ---------- Ubah Massal: tampilan panel ---------- */
function clean(s, isDesc) {
  if (!isDesc) return s;
  return s.replace(TAG_RE, ' ').replace(/<[^>]*$/, '').replace(/^[^<]*?>(?=\s|$)/, '').replace(/\s{2,}/g, ' ');
}

function renderBulk() {
  const b = state.bulk;
  const has = b.kws.length > 0;
  const n = b.matches.length;
  const del = b.mode === 'delete', add = b.mode === 'add';
  const verb = del ? 'Hapus' : add ? 'Tambah' : 'Ganti';
  const noop = add && !$('#bkRepl').value.trim();
  const colName = b.col === COL_NAME ? 'Nama Produk' : 'Deskripsi';

  $('#replField').classList.toggle('hidden', del);
  $('#posField').classList.toggle('hidden', !add);
  $('#bkReplLbl').textContent = add ? 'Kata yang ditambahkan' : 'Diganti dengan';
  $('#bkRepl').placeholder = add ? 'Contoh: cocok untuk' : 'Kata baru (kosong = hapus kata)';
  $('#optHtmlRow').classList.toggle('hidden', b.col !== COL_DESC);
  $('#optTidyRow').classList.toggle('hidden', !del);
  $('#bkOne').textContent = verb + ' yang ini';
  $('#bkAll').textContent = verb + ' semua' + (n ? ` (${fmt(n)})` : '');
  $$('[data-act="one"]').forEach(x => { if (x.id !== 'bkOne') x.textContent = verb + ' ini'; x.disabled = !n || noop; });
  $('#bkAll').disabled = !n || noop;
  $$('[data-nav]').forEach(x => x.disabled = !n);
  $$('[data-navcount]').forEach(x => x.textContent = n ? `${b.idx + 1} / ${fmt(n)}` : '0 / 0');

  $('#bkSummary').textContent = !has ? 'Isi kata yang dicari'
    : n ? `${fmt(n)} kata ditemukan di ${fmt(b.rowsCount)} produk · ${colName}`
        : `Tidak ditemukan di ${colName}`;

  $('#bkResult').classList.toggle('hidden', !n);
  const empty = $('#bkEmpty');
  empty.classList.toggle('hidden', !has || n > 0);
  empty.textContent = has && !n ? `Kata "${b.kws.join('", "')}" tidak ada di kolom ${colName}.` : '';

  // jumlah per kata
  const kw = $('#bkKw');
  kw.innerHTML = '';
  b.kws.forEach((k, i) => {
    const el = document.createElement('button');
    el.type = 'button';
    el.className = 'kw' + (b.counts[i] ? '' : ' zero');
    el.innerHTML = `${esc(k)} · <b>${fmt(b.counts[i])}×</b>`;
    el.onclick = () => { const f = b.matches.findIndex(m => m.k === i); if (f >= 0) goTo(f); };
    kw.appendChild(el);
  });
  if (!n) return;

  const m = b.matches[b.idx];
  const row = state.rows[m.ri];
  const isDesc = b.col === COL_DESC;
  const text = row.v[b.col];
  const pre = clean((m.s > 50 ? '…' : '') + text.slice(Math.max(0, m.s - 50), m.s), isDesc);
  const post = clean(text.slice(m.e, m.e + 50) + (m.e + 50 < text.length ? '…' : ''), isDesc);
  const repl = $('#bkRepl').value;
  $('#bkWhere').textContent = `Baris ${row.n} · ${colName}`;
  $('#bkBefore').innerHTML = esc(pre) + '<mark>' + esc(m.t) + '</mark>' + esc(post);
  const addT = repl.trim();
  $('#bkAfter').innerHTML = add
    ? (b.pos === 'before'
        ? esc(pre) + '<ins>' + esc(addT) + '</ins> ' + esc(m.t) + esc(post)
        : esc(pre) + esc(m.t) + ' <ins>' + esc(addT) + '</ins>' + esc(post))
    : del
    ? esc(pre) + '<del>' + esc(m.t) + '</del>' + esc(post)
    : esc(pre) + (repl ? '<ins>' + esc(repl) + '</ins>' : '<del>' + esc(m.t) + '</del>') + esc(post);
}

/* ---------- Ubah Massal: terapkan ---------- */
function applyMatches(text, ms, repl, del, tidy, add, where) {
  let out = '', pos = 0;
  for (const m of ms) {
    out += text.slice(pos, m.s);
    let e = m.e;
    if (add) {
      out += where === 'after' ? m.t + ' ' + repl : repl + ' ' + m.t;
    } else if (del) {
      if (tidy) {
        const atStart = out === '' || /\s$/.test(out);
        if (e < text.length && /\s/.test(text[e]) && atStart) e++;
        else if (e >= text.length) out = out.replace(/ $/, '');
      }
    } else out += repl;
    pos = e;
  }
  return out + text.slice(pos);
}

function lenWarn() {
  const n = badCount();
  return n ? ` ⚠ ${fmt(n)} nama produk tidak valid (>${NAME_MAX} karakter).` : '';
}

function applyBulk(scope) {
  const b = state.bulk;
  if (!b.matches.length) return;
  const del = b.mode === 'delete', add = b.mode === 'add';
  const repl = del ? '' : add ? $('#bkRepl').value.trim() : $('#bkRepl').value;
  if (add && !repl) { toast('Isi dulu kata yang ditambahkan.'); return; }
  const apply = (t, ms) => applyMatches(t, ms, repl, del, b.opts.tidy, add, b.pos);
  const rec = [];
  let count = 0, after = null;

  if (scope === 'one') {
    const m = b.matches[b.idx];
    setCell(m.ri, b.col, apply(state.rows[m.ri].v[b.col], [m]), rec);
    count = 1;
    after = { ri: m.ri, s: m.s + (del ? 0 : add ? repl.length + 1 + m.t.length : repl.length) };
  } else {
    const groups = new Map();
    b.matches.forEach(m => { (groups.get(m.ri) || groups.set(m.ri, []).get(m.ri)).push(m); });
    groups.forEach((ms, ri) => setCell(ri, b.col, apply(state.rows[ri].v[b.col], ms), rec));
    count = b.matches.length;
  }
  const what = b.kws.join(', ');
  const colLbl = b.col === COL_NAME ? 'Nama Produk' : 'Deskripsi';
  const act = del ? `Hapus "${what}"`
    : add ? `Tambah "${repl}" ${b.pos === 'before' ? 'di depan' : 'di belakang'} "${what}"`
    : `Ganti "${what}" → "${repl}"`;
  logAdd(`${act} · ${colLbl} · ` + (scope === 'one'
    ? `1 kata (baris ${state.rows[b.matches[b.idx].ri].n})` : `${fmt(count)} kata di ${fmt(rec.length)} produk`));
  pushUndo(rec);

  if (scope === 'one' && after) {
    recompute(false);
    const nx = b.matches.findIndex(m => m.ri > after.ri || (m.ri === after.ri && m.s >= after.s));
    b.idx = nx >= 0 ? nx : 0;
    if (b.matches.length) { showRow(b.matches[b.idx].ri); renderTable(); renderBulk(); scrollToCur(); }
    toast((del ? 'Satu kata dihapus.' : add ? 'Satu kata ditambah.' : 'Satu kata diganti.') + lenWarn(), 'Undo', undo);
  } else {
    recompute(false);
    toast(`${fmt(count)} kata ${del ? 'dihapus' : add ? 'ditambah' : 'diganti'} di ${fmt(rec.length)} produk.` + lenWarn(), 'Undo', undo);
  }
}

/* ---------- panel buka/tutup ---------- */
function openBulk() {
  if (!state.rows.length) { toast('Upload file Excel dulu.'); return; }
  const b = state.bulk;
  b.open = true; b.collapsed = false;
  $('#bulk').classList.remove('hidden', 'collapsed');
  document.body.classList.add('sheet-open');
  document.body.classList.remove('collapsed');
  recompute(true);
  setTimeout(() => $('#bkFind').focus(), 50);
}
function closeBulk() {
  state.bulk.open = false;
  $('#bulk').classList.add('hidden');
  document.body.classList.remove('sheet-open', 'collapsed');
  renderTable();
}
function toggleCollapse() {
  const c = !state.bulk.collapsed;
  state.bulk.collapsed = c;
  $('#bulk').classList.toggle('collapsed', c);
  document.body.classList.toggle('collapsed', c);
  if (state.bulk.matches.length) setTimeout(scrollToCur, 60);
}

/* ---------- detail sel ---------- */
let editing = null;
const hasHtml = s => /<\/?[a-zA-Z!][^>]*>/.test(s);
function htmlToText(h) {
  if (!hasHtml(h)) return h;
  const s = h.replace(/<br\s*\/?>/gi, '\n').replace(/<\/(p|div|li|h[1-6]|tr)>/gi, '\n')
    .replace(TAG_RE, '');
  const ta = document.createElement('textarea');
  ta.innerHTML = s.replace(/</g, '&lt;');
  return ta.value.replace(/\u00a0/g, ' ').replace(/\n{3,}/g, '\n\n').trim();
}
function textToHtml(text, orig) {
  if (!hasHtml(orig)) return text;                       // aslinya teks biasa
  const imgs = orig.match(/<img\b[^>]*>/gi) || [];       // gambar dipertahankan
  const paras = text.replace(/\r/g, '').split('\n')
    .map(l => '<p>' + (l.trim() ? esc(l).replace(/&quot;/g, '"') : '<br>') + '</p>').join('');
  return paras + imgs.join('');
}
function afterEdit() {
  if (state.bulk.open) recompute('keep'); else renderTable();
}
function fixOne(ri) {
  const row = state.rows[ri], old = row.v[COL_NAME];
  const nw = suggestName(old, row.v);
  if (nw === old || nw.length < NAME_MIN && nw.length <= old.length) { toast('Tidak ada saran untuk nama ini. Edit manual ya.'); return; }
  const rec = [];
  setCell(ri, COL_NAME, nw, rec);
  logAdd(`Sesuaikan nama baris ${row.n}: ${old.length} → ${nw.length} karakter`);
  pushUndo(rec);
  afterEdit();
  toast(`Nama baris ${row.n} disesuaikan: ${old.length} → ${nw.length} karakter.`, 'Undo', undo);
}
function fixAll() {
  const rec = []; let n = 0;
  state.rows.forEach((row, ri) => {
    const old = row.v[COL_NAME];
    if (!nameBad(old)) return;
    const nw = suggestName(old, row.v);
    if (nw !== old) { setCell(ri, COL_NAME, nw, rec); n++; }
  });
  if (!n) { toast('Tidak ada saran otomatis. Edit manual ya.'); return; }
  logAdd(`Sesuaikan otomatis ${fmt(n)} nama produk (maks ${NAME_MAX} / min ${NAME_MIN} karakter)`);
  pushUndo(rec);
  afterEdit();
  const left = badCount();
  toast(`${fmt(n)} nama disesuaikan.` + (left ? ` Sisa ${fmt(left)} perlu diedit manual.` : ' Semua nama sudah valid.'), 'Undo', undo);
}

function openCell(ri, c) {
  editing = { ri, c };
  $('#cmTitle').textContent = `${LETTERS[c]}${state.rows[ri].n} · ${state.headers[c] || ''}`;
  editing.shown = c === COL_DESC ? htmlToText(state.rows[ri].v[c]) : state.rows[ri].v[c];
  $('#cmText').value = editing.shown;
  updCount();
  $('#cellModal').classList.remove('hidden');
}
function updCount() {
  const el = $('#cmCount');
  if (!editing || editing.c !== COL_NAME) { el.textContent = ''; $('#cmFix').classList.add('hidden'); return; }
  const n = $('#cmText').value.length;
  el.textContent = `${n} / ${NAME_MAX} karakter` + (n > NAME_MAX ? ' — terlalu panjang' : n && n < NAME_MIN ? ' — terlalu pendek' : '');
  el.style.color = nameBad($('#cmText').value) ? 'var(--red)' : '';
  $('#cmFix').classList.toggle('hidden', !nameBad($('#cmText').value));
}
function closeCell() { $('#cellModal').classList.add('hidden'); editing = null; }
function saveCell() {
  if (!editing) return;
  const rec = [];
  const val = $('#cmText').value;
  if (val !== editing.shown) {
    logAdd(`Edit manual ${LETTERS[editing.c]}${state.rows[editing.ri].n}`);
    setCell(editing.ri, editing.c, editing.c === COL_DESC ? textToHtml(val, state.rows[editing.ri].v[editing.c]) : val, rec);
  }
  pushUndo(rec);
  closeCell();
  if (state.bulk.open) recompute('keep'); else renderTable();
}

/* ---------- pasang di HP ---------- */
let deferredPrompt = null;
window.addEventListener('beforeinstallprompt', e => { e.preventDefault(); deferredPrompt = e; });
window.addEventListener('appinstalled', () => { $('#btnInstall').classList.add('hidden'); });
const isStandalone = () => matchMedia('(display-mode: standalone)').matches || navigator.standalone;

/* ---------- event ---------- */
function bind() {
  const fi = $('#fileInput');
  fi.addEventListener('change', () => { if (fi.files.length) addFiles([...fi.files]); fi.value = ''; });
  const drop = $('#drop');
  ['dragenter', 'dragover'].forEach(ev => document.addEventListener(ev, e => { e.preventDefault(); drop.classList.add('over'); }));
  ['dragleave', 'drop'].forEach(ev => document.addEventListener(ev, e => { e.preventDefault(); drop.classList.remove('over'); }));
  document.addEventListener('drop', e => { const f = e.dataTransfer && e.dataTransfer.files; if (f && f.length) addFiles([...f]); });

  $('#search').addEventListener('input', debounce(e => { state.filter = e.target.value; applyFilter(); }, 200));
  $('#btnBulk').onclick = openBulk;
  $('#btnUndo').onclick = undo;
  $('#btnDownload').onclick = downloadXlsx;

  $('#pager').addEventListener('click', e => {
    const id = e.target.id;
    if (id === 'pgPrev') { state.page--; renderTable(); }
    if (id === 'pgNext') { state.page++; renderTable(); }
  });
  $('#pager').addEventListener('change', e => {
    if (e.target.id === 'pgSize') { state.pageSize = +e.target.value; state.page = 1; renderTable(); }
  });

  $('#table').addEventListener('click', e => {
    const fx = e.target.closest('.fixbtn');
    if (fx) return fixOne(+fx.closest('tr').dataset.ri);
    const td = e.target.closest('td.cell');
    if (!td) return;
    openCell(+td.parentNode.dataset.ri, +td.dataset.c);
  });

  // panel massal
  const seg = (id, key) => $(id).addEventListener('click', e => {
    const bt = e.target.closest('button'); if (!bt) return;
    $$('button', $(id)).forEach(x => x.classList.toggle('on', x === bt));
    state.bulk[key] = key === 'col' ? +bt.dataset.val : bt.dataset.val;
    recompute(true);
  });
  seg('#segTarget', 'col'); seg('#segMode', 'mode'); seg('#segPos', 'pos');
  const rc = debounce(() => recompute(true), 250);
  $('#bkFind').addEventListener('input', rc);
  $('#bkRepl').addEventListener('input', () => renderBulk());
  ['#optCase', '#optWhole', '#optHtml', '#optTidy'].forEach(s => $(s).addEventListener('change', () => recompute(true)));
  $('#bkClose').onclick = closeBulk;
  $('#bkCollapse').onclick = toggleCollapse;
  $('#bulk').addEventListener('click', e => {
    const nav = e.target.closest('[data-nav]');
    if (nav) return goTo(state.bulk.idx + (nav.dataset.nav === 'next' ? 1 : -1));
    const act = e.target.closest('[data-act]');
    if (act) applyBulk(act.dataset.act);
  });

  // modal
  $('#cmClose').onclick = $('#cmCancel').onclick = closeCell;
  $('#cmSave').onclick = saveCell;
  $('#cmText').addEventListener('input', updCount);
  $('#cmFix').onclick = () => {
    const t = $('#cmText').value, nw = suggestName(t, state.rows[editing.ri].v);
    if (nw === t) { toast('Tidak ada saran untuk nama ini.'); return; }
    $('#cmText').value = nw; updCount();
  };
  $('#statLine').addEventListener('click', e => {
    if (e.target.closest('#btnFixAll')) return fixAll();
    if (!e.target.closest('#btnBad')) return;
    state.onlyBad = !state.onlyBad; applyFilter();
  });
  $('#cellModal').addEventListener('click', e => { if (e.target.id === 'cellModal') closeCell(); });
  const help = $('#helpModal');
  $('#hpClose').onclick = $('#hpOk').onclick = () => help.classList.add('hidden');
  help.addEventListener('click', e => { if (e.target === help) help.classList.add('hidden'); });
  $('#btnInstall').onclick = async () => {
    if (deferredPrompt) { deferredPrompt.prompt(); await deferredPrompt.userChoice; deferredPrompt = null; }
    else help.classList.remove('hidden');
  };
  if (isStandalone()) $('#btnInstall').classList.add('hidden');

  document.addEventListener('keydown', e => {
    if (e.key === 'Escape') { closeCell(); help.classList.add('hidden'); hist.classList.add('hidden'); }
    if (state.bulk.open && e.target.tagName !== 'TEXTAREA' && (e.altKey)) {
      if (e.key === 'ArrowRight') goTo(state.bulk.idx + 1);
      if (e.key === 'ArrowLeft') goTo(state.bulk.idx - 1);
    }
  });
  // simpan segera saat halaman ditutup / pindah aplikasi
  document.addEventListener('visibilitychange', () => { if (document.visibilityState === 'hidden') saveNow(); });
  window.addEventListener('pagehide', () => saveNow());

  // tab file & riwayat
  $('#tabs').addEventListener('click', e => {
    const t = e.target.closest('.tab');
    if (!t) return;
    if (e.target.closest('.tx')) return deleteFile(t.dataset.id);
    if (t.dataset.id !== state.id) activate(t.dataset.id, false);
  });
  const hist = $('#histModal');
  $('#btnHist').onclick = () => { renderHist(); hist.classList.remove('hidden'); };
  $('#hsClose').onclick = $('#hsOk').onclick = () => hist.classList.add('hidden');
  hist.addEventListener('click', async e => {
    if (e.target === hist) return hist.classList.add('hidden');
    const bt = e.target.closest('[data-a]'); if (!bt) return;
    const id = bt.closest('.h-item').dataset.id;
    if (bt.dataset.a === 'open') { await activate(id, true); hist.classList.add('hidden'); }
    if (bt.dataset.a === 'dl') { if (state.id !== id) await activate(id, false); await downloadXlsx(); renderHist(); }
    if (bt.dataset.a === 'del') await deleteFile(id);
  });

  if ('serviceWorker' in navigator && /^https?:$/.test(location.protocol)) {
    navigator.serviceWorker.register('sw.js').catch(() => {});
  }
}

bind();
init();
// untuk pengujian
window.__MO = { state, addFiles, recompute, applyBulk, downloadXlsx };
})();