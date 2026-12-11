'use strict';
// 現場写真 撮影 — 電波がなくても動く撮影指示アプリ
// 撮影リスト(.json) を読み込み、写真枠ごとに「入替・追加・削除」の指示と写真を端末内(IndexedDB)に保存する。
// 項目の名称変更・削除・新規追加・並べ替えもできる。
// 「書き出し」で写真と指示をまとめた ZIP を作り、パソコンの反映スクリプトに渡す。

const MAX_SIDE = 1600;      // 保存する写真の長辺(px)
const JPEG_Q = 0.85;
const SIDE_LABEL = ['左', '右'];
const PAGE_ROWS = 39;       // Excel 1ページの行数 (左3項目 + 右3項目)

// ---------------- IndexedDB ----------------
const DB_NAME = 'genba-photo';
let dbp = null;
function db() {
  if (!dbp) {
    dbp = new Promise((resolve, reject) => {
      const req = indexedDB.open(DB_NAME, 2);
      req.onupgradeneeded = e => {
        const d = req.result;
        if (e.oldVersion < 1) {
          d.createObjectStore('lists', { keyPath: 'book' });
          const a = d.createObjectStore('actions', { keyPath: 'key' });
          a.createIndex('book', 'book');
          const m = d.createObjectStore('memos', { keyPath: 'key' });
          m.createIndex('book', 'book');
          d.createObjectStore('meta', { keyPath: 'key' });
        }
        if (e.oldVersion < 2) {
          // 機械名称・採取箇所の変更、項目の削除、新しい項目
          const ed = d.createObjectStore('edits', { keyPath: 'key' });
          ed.createIndex('book', 'book');
        }
      };
      req.onsuccess = () => resolve(req.result);
      req.onerror = () => reject(req.error);
    });
  }
  return dbp;
}
async function tx(store, mode, fn) {
  const d = await db();
  return new Promise((resolve, reject) => {
    const t = d.transaction(store, mode);
    const s = t.objectStore(store);
    let result;
    Promise.resolve(fn(s)).then(r => { result = r; });
    t.oncomplete = () => resolve(result);
    t.onerror = () => reject(t.error);
    t.onabort = () => reject(t.error || new Error('保存できませんでした（容量不足の可能性）'));
  });
}
const reqP = r => new Promise((res, rej) => { r.onsuccess = () => res(r.result); r.onerror = () => rej(r.error); });
const idb = {
  get: (store, key) => tx(store, 'readonly', s => reqP(s.get(key))),
  all: (store) => tx(store, 'readonly', s => reqP(s.getAll())),
  byBook: (store, book) => tx(store, 'readonly', s => reqP(s.index('book').getAll(book))),
  put: (store, val) => tx(store, 'readwrite', s => { s.put(val); }),
  del: (store, key) => tx(store, 'readwrite', s => { s.delete(key); }),
  delBook: (store, book) => tx(store, 'readwrite', s => new Promise(res => {
    const c = s.index('book').openCursor(IDBKeyRange.only(book));
    c.onsuccess = () => { const cur = c.result; if (cur) { cur.delete(); cur.continue(); } else res(); };
  })),
};

// ---------------- state ----------------
const state = {
  lists: [],            // [{book, list, importedAt}]
  book: null,           // 選択中のExcel名
  actions: new Map(),   // `${itemId}|${frame}` -> {action, blob, takenAt}
  urls: new Map(),      // 同キー -> objectURL
  memos: new Map(),     // itemId -> text
  edits: new Map(),     // itemId -> {name, spot, deleted}  (既存項目の変更・削除)
  newItems: new Map(),  // itemId -> 新しい項目
  order: {},            // groupKey -> [itemId...]  (部屋ごとの並び)
  marks: {},            // "itemId|枠" -> [赤丸...]  (スマホで直した赤丸)
  rooms: emptyRooms(),  // 部屋の変更 {edits:{key:新しい名前}, deleted:{key:true}, added:[{key,sheet,id,name}], order:{sheet:[key...]}}
  roomReorder: null,    // 部屋の並べ替え中のシート名
  roomEditing: null,    // 部屋ダイアログの対象 groupKey
  editing: null,        // 名称変更ダイアログの対象 item
  room: '',             // 部屋フィルタ (groupKey, '' = すべて)
  reorder: null,        // 並べ替え中の groupKey
  sheet: null,          // 操作パネルの対象 {item, frame}
};

function emptyRooms() { return { edits: {}, deleted: {}, added: [], order: {} }; }
const ROOM_NAME_MAX = 8;   // 部屋_TBL の決まり (検査表のシート名に使われる)
const $ = id => document.getElementById(id);
const esc = s => String(s ?? '').replace(/[&<>"']/g, c => ({ '&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;', "'": '&#39;' }[c]));
const akey = (itemId, frame) => `${itemId}|${frame}`;

function toast(msg, ms = 2600) {
  const t = $('toast'); t.textContent = msg; t.classList.remove('hidden');
  clearTimeout(toast._t); toast._t = setTimeout(() => t.classList.add('hidden'), ms);
}
function busy(on, msg = '処理中…') { $('busyMsg').textContent = msg; $('busy').classList.toggle('hidden', !on); }

function currentList() { return state.lists.find(l => l.book === state.book)?.list || null; }
// Excelでの読む順 (ページ → 左列/右列 → 上から)
function sheetPos(it) { return Math.floor((it.row - 1) / PAGE_ROWS) * 1e6 + (it.col === 2 ? 0 : 1e5) + it.row; }
function groupKey(it) { return `${it.sheet}|${it.roomId || it.room || '-'}`; }
function allItems() {
  const list = currentList(); if (!list) return [];
  const base = list.sheets.flatMap(sh => sh.items.map(it => ({ ...it, sheet: sh.name, pos: sheetPos(it) })));
  return base.concat([...state.newItems.values()]);
}
function findItem(id) { return allItems().find(i => i.id === id); }
function roomName(it) { return state.rooms.edits[groupKey(it)] ?? state.rooms.added.find(r => r.key === groupKey(it))?.name ?? it.room; }
function labelNo(it) { return it.isNew ? '新規' : `No.${it.no ?? '-'}`; }

// 部屋ごとのまとまり (Excelでの部屋の順)。各まとまりの items は並べ替え後の順
function groups() {
  const items = allItems();
  const map = new Map();
  for (const it of items.filter(i => !i.isNew).sort((a, b) => a.pos - b.pos)) {
    const k = groupKey(it);
    if (!map.has(k)) map.set(k, { key: k, sheet: it.sheet, roomId: it.roomId, room: it.room || '(部屋なし)', base: [], items: [] });
    map.get(k).base.push(it);
  }
  // 新しい部屋 (項目がまだ無くても表示する)
  for (const r of state.rooms.added) {
    if (!map.has(r.key)) map.set(r.key, { key: r.key, sheet: r.sheet, roomId: r.id, room: r.name, isNew: true, base: [], items: [] });
  }
  for (const it of items.filter(i => i.isNew)) {
    const g = map.get(groupKey(it)); if (g) g.base.push(it);
  }
  for (const g of map.values()) {
    const byId = new Map(g.base.map(i => [i.id, i]));
    const saved = (state.order[g.key] || []).filter(id => byId.has(id));
    const rest = g.base.filter(i => !saved.includes(i.id));
    g.items = saved.map(id => byId.get(id)).concat(rest);
    g.name = state.rooms.edits[g.key] ?? g.room;            // 表示する部屋名 (変更後)
    g.renamed = !g.isNew && state.rooms.edits[g.key] !== undefined && state.rooms.edits[g.key] !== g.room;
    g.deleted = !!state.rooms.deleted[g.key];
  }
  // 部屋の並び (シートごと)
  const all = [...map.values()];
  const out = [];
  for (const sheet of [...new Set(all.map(g => g.sheet))]) {
    const sgs = all.filter(g => g.sheet === sheet);
    const saved = (state.rooms.order[sheet] || []).map(k => sgs.find(g => g.key === k)).filter(Boolean);
    out.push(...saved, ...sgs.filter(g => !saved.includes(g)));
  }
  return out;
}
// 既存の部屋の順番が変わったか
function roomOrderChanged(gs, sheet) {
  const ex = gs.filter(g => g.sheet === sheet && !g.isNew && !g.deleted).map(g => g.key);
  const def = [...ex].sort((a, b) => roomDefaultPos(a) - roomDefaultPos(b));
  return ex.join(',') !== def.join(',');
}
function roomDefaultPos(key) {
  const its = allItems().filter(i => !i.isNew && groupKey(i) === key);
  return its.length ? Math.min(...its.map(i => i.pos)) : 1e12;
}
// シートに並べ替え (部屋・項目)・追加・削除の変更があるか → Excelで詰め直しが必要
function sheetChanged(gs, sheet) {
  const sgs = gs.filter(g => g.sheet === sheet);
  return roomOrderChanged(gs, sheet) || sgs.some(g => (g.deleted && !g.isNew) || (!g.deleted && groupChanged(g)));
}
function roomChangeCount(gs) {
  const sheets = [...new Set(gs.map(g => g.sheet))];
  return gs.filter(g => g.renamed).length + gs.filter(g => g.deleted && !g.isNew).length
    + gs.filter(g => g.isNew).length + sheets.filter(s => roomOrderChanged(gs, s)).length;
}
// 既存の項目の順番が変わったか、新しい項目があるか
function groupChanged(g) {
  if (g.items.some(i => i.isNew)) return true;
  const now = g.items.filter(i => !i.isNew).map(i => i.id).join(',');
  const def = g.base.filter(i => !i.isNew).map(i => i.id).join(',');
  return now !== def;
}
function groupReordered(g) {
  const now = g.items.filter(i => !i.isNew).map(i => i.id).join(',');
  const def = g.base.filter(i => !i.isNew).map(i => i.id).join(',');
  return now !== def;
}

// ---------------- meta (書き出し状態・並び順) ----------------
async function getMeta(book) { return (await idb.get('meta', book)) || { key: book, changedAt: 0, exportedAt: 0 }; }
async function touch(book) { const m = await getMeta(book); m.changedAt = Date.now(); await idb.put('meta', m); }
async function saveMarks() {
  const m = await getMeta(state.book);
  m.marks = state.marks; m.changedAt = Date.now();
  await idb.put('meta', m);
}
async function saveRooms() {
  const m = await getMeta(state.book);
  m.rooms = state.rooms; m.changedAt = Date.now();
  await idb.put('meta', m);
}
async function saveOrder(key, ids) {
  state.order[key] = ids;
  const m = await getMeta(state.book);
  m.order = { ...(m.order || {}), [key]: ids };
  m.changedAt = Date.now();
  await idb.put('meta', m);
}

// ---------------- load ----------------
async function loadAll() {
  state.lists = (await idb.all('lists')).sort((a, b) => a.book.localeCompare(b.book, 'ja'));
  const saved = localStorage.getItem('currentBook');
  state.book = state.lists.some(l => l.book === saved) ? saved : (state.lists[0]?.book || null);
  await loadBook();
}

async function loadBook() {
  for (const u of state.urls.values()) URL.revokeObjectURL(u);
  state.actions.clear(); state.urls.clear(); state.memos.clear(); state.edits.clear(); state.newItems.clear();
  state.order = {}; state.marks = {}; state.reorder = null; state.rooms = emptyRooms(); state.roomReorder = null;
  if (state.book) {
    localStorage.setItem('currentBook', state.book);
    for (const a of await idb.byBook('actions', state.book)) {
      state.actions.set(akey(a.itemId, a.frame), a);
      if (a.blob) state.urls.set(akey(a.itemId, a.frame), URL.createObjectURL(a.blob));
    }
    for (const m of await idb.byBook('memos', state.book)) state.memos.set(m.itemId, m.text);
    for (const ed of await idb.byBook('edits', state.book)) {
      if (ed.isNew) state.newItems.set(ed.itemId, newItemObj(ed));
      else state.edits.set(ed.itemId, { name: ed.name, spot: ed.spot, deleted: !!ed.deleted });
    }
    const meta = await getMeta(state.book);
    state.order = meta.order || {};
    state.marks = meta.marks || {};
    state.rooms = { ...emptyRooms(), ...(meta.rooms || {}) };
  }
  state.room = '';
  render();
}
function newItemObj(ed) {
  return {
    id: ed.itemId, isNew: true, sheet: ed.sheet, room: ed.room, roomId: ed.roomId,
    name: ed.name, spot: ed.spot, no: null, row: null, col: null, createdAt: ed.createdAt,
    frames: [{ frame: 0, photos: 0, thumb: null }, { frame: 1, photos: 0, thumb: null }],
  };
}

// ---------------- render ----------------
function shortBook(name) {
  return name.replace(/\.(xls|xlsm|xlsx)$/i, '').replace(/^[■●◆◎○]?新?REC10_?/, '').replace(/作業場検査チェック表_?/, ' ');
}

function itemDone(it) { return it.isNew || isDeleted(it) || [0, 1].some(f => state.actions.has(akey(it.id, f)) || marksEdited(it, f)) || state.edits.has(it.id); }
// 変更後の名称・採取箇所 (変更がなければ元のまま)
function curName(it) { return state.edits.get(it.id)?.name ?? it.name; }
function curSpot(it) { return state.edits.get(it.id)?.spot ?? it.spot; }
// 項目ごと削除する指示があるか
function isDeleted(it) { return !!state.edits.get(it.id)?.deleted || !!state.rooms.deleted[groupKey(it)]; }

function countChanges(gs) {
  return state.actions.size + state.edits.size + state.newItems.size + gs.filter(groupReordered).length + roomChangeCount(gs) + Object.keys(state.marks).filter(k => findItem(k.slice(0, k.lastIndexOf('|')))).length;
}

async function render() {
  const sel = $('bookSel');
  sel.innerHTML = state.lists.map(l => `<option value="${esc(l.book)}">${esc(shortBook(l.book))}</option>`).join('');
  if (state.book) sel.value = state.book;
  sel.classList.toggle('hidden', state.lists.length === 0);

  const gs = groups();
  const items = gs.flatMap(g => g.items);
  $('empty').classList.toggle('hidden', gs.length > 0);
  $('exportBtn').disabled = items.length === 0;

  // 部屋チップ
  $('roomChips').innerHTML = items.length ? [`<button class="chip ${state.room === '' ? 'on' : ''}" data-room="">すべて</button>`,
    ...gs.map(g => `<button class="chip ${state.room === g.key ? 'on' : ''} ${g.deleted ? 'del' : ''}" data-room="${esc(g.key)}">${esc(g.name)}</button>`)].join('') : '';

  // 進捗
  const done = items.filter(itemDone).length;
  const nAct = countChanges(gs);
  $('stat').textContent = items.length ? `対応済 ${done} / ${items.length} 項目（指示 ${nAct} 件）` : '';
  $('progBar').style.width = items.length ? `${(done / items.length) * 100}%` : '0';

  // 未書き出し警告
  if (state.book) {
    const m = await getMeta(state.book);
    $('unsaved').classList.toggle('hidden', !(nAct > 0 && m.changedAt > m.exportedAt));
  } else $('unsaved').classList.add('hidden');

  // 並べ替え画面 (部屋の中の項目 / 部屋そのもの)
  const rg = state.reorder && gs.find(g => g.key === state.reorder && !g.deleted);
  const rs = !rg && state.roomReorder && gs.some(g => g.sheet === state.roomReorder) ? state.roomReorder : null;
  document.body.classList.toggle('reordering', !!(rg || rs));
  if (rg) { $('list').innerHTML = reorderHtml(rg); return; }
  if (rs) { $('list').innerHTML = roomReorderHtml(gs, rs); return; }
  state.reorder = null; state.roomReorder = null;

  // 一覧 (部屋ごと)
  const onlyTodo = $('onlyTodo').checked;
  const html = [];
  let lastSheet = null;
  for (const g of gs) {
    if (!state.room && g.sheet !== lastSheet) {
      lastSheet = g.sheet;
      const tag = roomOrderChanged(gs, g.sheet) ? '<span class="tag">部屋の順番変更あり</span>' : '';
      html.push(`<div class="sheet-bar"><span>${esc(g.sheet)}シート${tag}</span>
        <button class="rooms-btn" data-sheet="${esc(g.sheet)}">部屋の並べ替え・追加</button></div>`);
    }
    if (state.room && state.room !== g.key) continue;
    if (g.deleted) {
      html.push(`<div class="room-h deleted"><span class="rn">${esc(g.name)}<span class="tag del">部屋ごと削除</span></span>
        <button class="room-btn" data-key="${esc(g.key)}">取り消す</button></div>
        <div class="del-note room-del">🗑 この部屋の ${g.items.length} 項目を、写真ごと削除します</div>`);
      continue;
    }
    const its = g.items.filter(it => !onlyTodo || !itemDone(it));
    if (!its.length && onlyTodo && !g.isNew) continue;
    const d = g.items.filter(itemDone).length;
    const tags = (g.isNew ? '<span class="tag new">新しい部屋</span>' : '')
      + (g.renamed ? `<span class="tag">旧：${esc(g.room)}</span>` : '')
      + (!g.isNew && groupChanged(g) ? '<span class="tag">並び変更あり</span>' : '');
    html.push(`<div class="room-h"><span class="rn ${g.renamed ? 'chg' : ''}">${esc(g.name)}${tags}</span><span class="cnt">${d}/${g.items.length}</span>
      <button class="room-btn" data-key="${esc(g.key)}">部屋</button>
      <button class="reorder-btn" data-key="${esc(g.key)}">並べ替え・追加</button></div>`);
    if (!g.items.length) html.push('<p class="empty-room">まだ項目がありません。「並べ替え・追加」→「＋ この部屋に新しい項目を追加」で追加してください。</p>');
    for (const it of its) html.push(itemHtml(it));
  }
  if (items.length && !html.length) html.push('<p class="empty">表示する項目はありません。</p>');
  $('list').innerHTML = html.join('');
}

// ---- 写真の上の印 (赤丸など) ----
// fr.box = [枠の幅, 高さ] (pt)、fr.marks = [{k:'oval'|'rect'|'line'|'text', x, y, w, h, rot, c, lw, fill, fa, t, fs, ...}] (枠の左上からの pt)
// 赤丸 (oval) はスマホで直せる。直した赤丸は state.marks["itemId|枠"] に入る (それ以外の印は元のまま)
const PHOTO_MARGIN = 3;   // Excelに入れるときの枠との余白 (pt)。apply-results.ps1 の $MARGIN と同じ
const DEFAULT_MARK = { c: '#ff0000', lw: 2.25 };
function frameBox(it, f) {
  const fr = it.frames?.[f];
  if (fr?.box) return fr.box;
  // 新しい項目など: 同じシートのほかの枠の大きさを借りる
  const other = allItems().find(i => i.sheet === it.sheet && i.frames?.some(x => x.box));
  return other ? other.frames.find(x => x.box).box : [180, 162];
}
function marksEdited(it, f) { return !!state.marks[akey(it.id, f)]; }
function frameMarks(it, f) {
  const base = it.frames?.[f]?.marks || [];
  const ed = state.marks[akey(it.id, f)];
  return ed ? base.filter(m => m.k !== 'oval').concat(ed) : base;
}
function markShape(m, n, extra = '') {
  const cx = m.x + m.w / 2, cy = m.y + m.h / 2;
  const tr = m.rot ? ` transform="rotate(${n(m.rot)} ${n(cx)} ${n(cy)})"` : '';
  const stroke = m.c ? `stroke="${m.c}" stroke-width="${n(Math.max(m.lw || 1, 1))}"` : 'stroke="none"';
  const fill = m.fill ? `fill="${m.fill}" fill-opacity="${m.fa ?? 1}"` : 'fill="none"';
  if (m.k === 'oval') return `<ellipse cx="${n(cx)}" cy="${n(cy)}" rx="${n(m.w / 2)}" ry="${n(m.h / 2)}" ${fill} ${stroke}${tr}${extra}/>`;
  if (m.k === 'rect') return `<rect x="${n(m.x)}" y="${n(m.y)}" width="${n(m.w)}" height="${n(m.h)}" ${fill} ${stroke}${tr}/>`;
  if (m.k === 'line') {
    let [x1, y1, x2, y2] = [m.x, m.y, m.x + m.w, m.y + m.h];
    if (m.fh) [x1, x2] = [x2, x1];
    if (m.fv) [y1, y2] = [y2, y1];
    const mk = (m.ae ? ' marker-end="url(#ah)"' : '') + (m.ab ? ' marker-start="url(#ah)"' : '');
    return `<line x1="${n(x1)}" y1="${n(y1)}" x2="${n(x2)}" y2="${n(y2)}" ${stroke}${mk}${tr}/>`;
  }
  if (m.k === 'text') return `<text x="${n(m.x)}" y="${n(m.y + (m.fs || 10))}" font-size="${n(m.fs || 10)}" fill="${m.c || '#000'}"${tr}>${esc(m.t || '')}</text>`;
  return '';
}
const r1 = v => Math.round(v * 10) / 10;
function marksSvg(box, marks) {
  if (!box || !marks?.length) return '';
  const [W, H] = box;
  return `<svg class="mk" viewBox="0 0 ${W} ${H}" aria-hidden="true"><defs><marker id="ah" viewBox="0 0 10 10" refX="8" refY="5" markerWidth="4" markerHeight="4" orient="auto-start-reverse"><path d="M0,0L10,5L0,10z" fill="#f00"/></marker></defs>${marks.map(m => markShape(m, r1)).join('')}</svg>`;
}
// 新しく撮った写真を、Excelに入る形 (枠に合わせて縮小・中央、余白3pt) で表示する
function newPhotoInner(box, src) {
  const [W, H] = box;
  const ix = (PHOTO_MARGIN / W * 100).toFixed(2), iy = (PHOTO_MARGIN / H * 100).toFixed(2);
  return `<span class="newph" style="inset:${iy}% ${ix}%"><img src="${src}" alt=""></span>`;
}
// 枠の中身 (写真 + 印)。今回の写真があればそれ、なければ前回の写真
function frameVisual(it, f, which = 'auto') {
  const fr = it.frames?.[f] || {};
  const a = state.actions.get(akey(it.id, f));
  const hasBox = !!fr.box || it.isNew;
  const box = frameBox(it, f);
  const useNew = which === 'new' || (which === 'auto' && a?.blob);
  let photo = '';
  if (useNew && a?.blob) photo = hasBox ? newPhotoInner(box, state.urls.get(akey(it.id, f))) : `<img src="${state.urls.get(akey(it.id, f))}" alt="">`;
  else if (!useNew && fr.thumb) photo = `<img src="${fr.thumb}" alt="">`;
  const marks = hasBox && !(a?.action === 'delete' && which !== 'prev') ? marksSvg(box, useNew || which === 'auto' ? frameMarks(it, f) : (fr.marks || [])) : '';
  return { photo, marks, hasBox, box };
}
function boxStyleOf(it, f) { const fr = it.frames?.[f]; return (fr?.box || it.isNew) ? ` style="aspect-ratio:${frameBox(it, f).join(' / ')}"` : ''; }

function frameHtml(it, f) {
  const k = akey(it.id, f);
  const a = state.actions.get(k);
  const fr = it.frames[f] || { photos: 0 };
  const v = frameVisual(it, f);
  let cls = 'prev' + (v.hasBox ? ' boxed' : ''), img = '', badge = '';
  if (a && (a.action === 'replace' || a.action === 'add')) {
    cls += ' ' + a.action; img = v.photo + v.marks;
    badge = `<span class="badge">${a.action === 'replace' ? '入替' : '追加'}${marksEdited(it, f) ? '・赤丸' : ''}</span>`;
  } else if (a && a.action === 'delete') {
    cls = 'delete'; img = fr.thumb ? `<img src="${fr.thumb}" alt="">` : '';
    badge = '<span class="badge">削除</span>';
  } else if (fr.thumb || v.marks) {
    img = v.photo + v.marks;
    if (marksEdited(it, f)) { cls += ' marked'; badge = '<span class="badge">赤丸</span>'; }
  } else {
    img = '<span class="ph">＋ 写真なし</span>';
  }
  return `<button class="frame ${cls}"${boxStyleOf(it, f)} data-item="${esc(it.id)}" data-frame="${f}">${img}<span class="side">${SIDE_LABEL[f]}</span>${badge}</button>`;
}

function itemHtml(it) {
  const memo = state.memos.get(it.id) || '';
  if (isDeleted(it)) {
    return `<div class="item done deleted" data-id="${esc(it.id)}">
      <div class="item-h"><span class="no">${labelNo(it)}</span>
        <span class="nm">${esc(it.name || '(名称なし)')}</span>
        <button class="edit-btn" data-item="${esc(it.id)}">取り消す</button></div>
      <div class="spot">採取箇所：${esc(it.spot || '－')}</div>
      <div class="del-note">🗑 この項目を写真ごと削除します（Excelでは空欄になります）</div>
      <input class="memo" data-item="${esc(it.id)}" placeholder="メモ（削除の理由など）" value="${esc(memo)}">
    </div>`;
  }
  const ed = state.edits.get(it.id);
  const nameChanged = ed && ed.name !== it.name, spotChanged = ed && ed.spot !== it.spot;
  const old = (changed, v) => changed ? `<span class="old">（旧：${esc(v || '－')}）</span>` : '';
  return `<div class="item ${itemDone(it) ? 'done' : ''} ${it.isNew ? 'new' : ''}" data-id="${esc(it.id)}">
    <div class="item-h"><span class="no">${labelNo(it)}</span>
      <span class="nm ${nameChanged ? 'chg' : ''}">${esc(curName(it) || '(名称なし)')}${old(nameChanged, it.name)}</span>
      <button class="edit-btn" data-item="${esc(it.id)}" aria-label="名称の変更・項目の削除">変更・削除</button></div>
    <div class="spot">採取箇所：<span class="${spotChanged ? 'chg' : ''}">${esc(curSpot(it) || '－')}</span>${old(spotChanged, it.spot)}</div>
    <div class="frames">${frameHtml(it, 0)}${frameHtml(it, 1)}</div>
    <input class="memo" data-item="${esc(it.id)}" placeholder="メモ（気づいたこと・新しい機械など）" value="${esc(memo)}">
  </div>`;
}

function rerenderItem() { render(); }

// ---------------- 並べ替え・新しい項目 ----------------
function reorderHtml(g) {
  const rows = g.items.filter(i => !isDeleted(i)).map((it, idx, arr) => {
    const fr = it.frames.find(f => f.thumb) || null;
    const a = [0, 1].map(f => state.actions.get(akey(it.id, f))).find(x => x?.blob);
    const src = a ? state.urls.get(akey(it.id, a.frame)) : fr?.thumb;
    return `<li class="ro-item ${it.isNew ? 'new' : ''}" data-id="${esc(it.id)}">
      <span class="handle" aria-label="ドラッグして移動">≡</span>
      <span class="ro-thumb">${src ? `<img src="${src}" alt="">` : ''}</span>
      <span class="ro-txt"><span class="ro-no">${labelNo(it)}</span> ${esc(curName(it) || '(名称なし)')}<small>${esc(curSpot(it) || '－')}</small></span>
      <button class="ro-up" ${idx === 0 ? 'disabled' : ''} aria-label="上へ">▲</button>
      <button class="ro-dn" ${idx === arr.length - 1 ? 'disabled' : ''} aria-label="下へ">▼</button>
    </li>`;
  }).join('');
  const nDel = g.items.filter(isDeleted).length;
  return `<div class="ro-panel">
    <div class="ro-head"><b>並べ替え・追加：${esc(g.name)}</b><button id="roDone" class="primary">完了</button></div>
    <p class="small">「≡」を押したまま上下に動かすか、▲▼で順番を変えます。番号はExcelに反映したあと、並び順に振り直されます。</p>
    <ul id="roList" data-key="${esc(g.key)}">${rows}</ul>
    ${nDel ? `<p class="small">削除する予定の ${nDel} 項目はここには出ません。</p>` : ''}
    <button id="roAdd" class="primary big">＋ この部屋に新しい項目を追加</button>
    ${groupReordered(g) ? '<button id="roReset" class="big">↩ 元の順番に戻す</button>' : ''}
  </div>`;
}

async function saveOrderFromDom() {
  const ul = $('roList'); if (!ul) return;
  const key = ul.dataset.key;
  const g = groups().find(x => x.key === key); if (!g) return;
  const shownIds = [...ul.querySelectorAll('.ro-item')].map(li => li.dataset.id);
  const deletedIds = g.items.filter(isDeleted).map(i => i.id);
  await saveOrder(key, shownIds.concat(deletedIds));
}

function saveFromDom(ul) { return ul.id === 'rsList' ? saveRoomOrderFromDom() : saveOrderFromDom(); }

// ---------------- 部屋の並べ替え・追加・名前の変更・削除 ----------------
function roomReorderHtml(gs, sheet) {
  const sgs = gs.filter(g => g.sheet === sheet);
  const live = sgs.filter(g => !g.deleted);
  const rows = live.map((g, idx, arr) => `<li class="ro-item ${g.isNew ? 'new' : ''}" data-id="${esc(g.key)}">
      <span class="handle" aria-label="ドラッグして移動">≡</span>
      <span class="ro-txt">${esc(g.name)}<small>${g.isNew ? '新しい部屋・' : ''}${g.items.filter(i => !isDeleted(i)).length} 項目</small></span>
      <button class="ro-up" ${idx === 0 ? 'disabled' : ''} aria-label="上へ">▲</button>
      <button class="ro-dn" ${idx === arr.length - 1 ? 'disabled' : ''} aria-label="下へ">▼</button>
    </li>`).join('');
  const nDel = sgs.length - live.length;
  return `<div class="ro-panel">
    <div class="ro-head"><b>部屋の並べ替え・追加（${esc(sheet)}）</b><button id="rsDone" class="primary">完了</button></div>
    <p class="small">「≡」を押したまま上下に動かすか、▲▼で部屋の順番を変えます。Excelでは部屋ごとに新しいページから、この順番で並びます。</p>
    <ul id="rsList" data-sheet="${esc(sheet)}">${rows}</ul>
    ${nDel ? `<p class="small">削除する予定の ${nDel} 部屋はここには出ません。</p>` : ''}
    <button id="rsAdd" class="primary big">＋ 新しい部屋を追加</button>
    ${roomOrderChanged(gs, sheet) ? '<button id="rsReset" class="big">↩ 元の順番に戻す</button>' : ''}
  </div>`;
}
async function saveRoomOrderFromDom() {
  const ul = $('rsList'); if (!ul) return;
  const sheet = ul.dataset.sheet;
  const shown = [...ul.querySelectorAll('.ro-item')].map(li => li.dataset.id);
  const rest = groups().filter(g => g.sheet === sheet && !shown.includes(g.key)).map(g => g.key);
  state.rooms.order[sheet] = shown.concat(rest);
  await saveRooms();
}
// 部屋名の決まり: 8文字以下、シート名に使えない文字なし、ほかの部屋と同じ名前にしない
function roomNameError(name, sheet, selfKey, allowRegistered) {
  if (!name) return '部屋名を入力してください';
  if (name.length > ROOM_NAME_MAX) return `部屋名は ${ROOM_NAME_MAX} 文字以下にしてください（今 ${name.length} 文字）`;
  if (/[:\\/?*\[\]]/.test(name)) return '部屋名に : \\ / ? * [ ] は使えません';
  const gs = groups().filter(g => g.sheet === sheet && g.key !== selfKey);
  if (gs.some(g => g.name === name && !g.deleted)) return `「${name}」という部屋はすでにあります`;
  const reg = tblRooms(sheet).filter(r => r.name === name);
  const self = groups().find(g => g.key === selfKey);
  if (reg.length && !allowRegistered && !(self && reg.some(r => String(r.id) === String(self.roomId)))) {
    return `「${name}」は部屋の一覧（部屋_TBL）に登録済みの名前です。別の名前にしてください`;
  }
  return '';
}
// 撮影リストに入っている部屋_TBL の部屋 (ID 1～15)
function tblRooms(sheet) { return currentList()?.sheets.find(s => s.name === sheet)?.rooms || []; }
// 部屋_TBL に登録済みで、今シートで使っていない部屋
function unusedRegisteredRooms(sheet) {
  const gs = groups().filter(g => g.sheet === sheet);
  return tblRooms(sheet).filter(r => r.name && !gs.some(g => (!g.isNew && String(g.roomId) === String(r.id) && !g.deleted) || g.name === r.name));
}
function freeRoomSlots(sheet) {
  const t = tblRooms(sheet); if (!t.length) return Infinity;   // 古い撮影リストでは数えられない
  const regNames = new Set(t.map(r => r.name).filter(Boolean));
  const newOnes = state.rooms.added.filter(r => r.sheet === sheet && !regNames.has(r.name)).length;
  return t.filter(r => !r.name).length - newOnes;
}

function openRoomAdd() {
  const sheet = state.roomReorder; if (!sheet) return;
  const live = groups().filter(g => g.sheet === sheet && !g.deleted);
  $('roomAddName').value = '';
  $('roomAddErr').textContent = '';
  const regs = unusedRegisteredRooms(sheet);
  $('roomAddReg').innerHTML = regs.length
    ? '<span class="small">登録済みの部屋から選ぶ：</span>' + regs.map(r => `<button class="chip pick" data-name="${esc(r.name)}">${esc(r.name)}</button>`).join('')
    : '';
  const free = freeRoomSlots(sheet);
  $('roomAddInfo').textContent = free === Infinity ? '' : `新しい名前で追加できるのは、あと ${Math.max(0, free)} 部屋です（部屋_TBL の空き）。`;
  $('roomAddPos').innerHTML = `<option value="0">一番上</option>` +
    live.map((g, i) => `<option value="${i + 1}">${esc(g.name)} の後ろ</option>`).join('');
  $('roomAddPos').value = String(live.length);
  $('roomAddDlg').classList.remove('hidden');
}
function closeRoomAdd() { $('roomAddDlg').classList.add('hidden'); }
async function saveRoomAdd() {
  const sheet = state.roomReorder; if (!sheet) return;
  const name = $('roomAddName').value.trim();
  const registered = tblRooms(sheet).some(r => r.name === name);
  const err = roomNameError(name, sheet, null, true)
    || (!registered && freeRoomSlots(sheet) <= 0 ? '部屋_TBL に空きがないため、新しい名前の部屋は追加できません（最大15部屋）' : '');
  if (err) { $('roomAddErr').textContent = err; return; }
  const id = `new-${Date.now().toString(36)}${Math.random().toString(36).slice(2, 6)}`;
  const key = `${sheet}|${id}`;
  state.rooms.added.push({ key, sheet, id, name });
  const live = groups().filter(g => g.sheet === sheet && !g.deleted && g.key !== key).map(g => g.key);
  const pos = Math.max(0, Math.min(live.length, +$('roomAddPos').value));
  live.splice(pos, 0, key);
  const rest = groups().filter(g => g.sheet === sheet && !live.includes(g.key)).map(g => g.key);
  state.rooms.order[sheet] = live.concat(rest);
  await saveRooms();
  closeRoomAdd();
  // そのまま新しい部屋の項目追加へ
  state.roomReorder = null; state.reorder = key;
  render(); window.scrollTo(0, 0);
  toast(`部屋「${name}」を追加しました。項目を追加してください`, 3500);
}

function openRoom(key) {
  const g = groups().find(x => x.key === key); if (!g) return;
  state.roomEditing = key;
  $('roomTitle').textContent = g.deleted ? `部屋「${g.name}」は削除する予定です` : `部屋「${g.name}」`;
  $('roomName').value = g.name;
  $('roomErr').textContent = '';
  $('roomOld').textContent = g.isNew ? '（新しい部屋）' : g.room;
  $('roomFields').classList.toggle('hidden', g.deleted);
  $('roomSave').classList.toggle('hidden', g.deleted);
  $('roomReset').classList.toggle('hidden', g.deleted || !g.renamed);
  $('roomDelete').classList.toggle('hidden', g.deleted);
  $('roomDelete').textContent = g.isNew ? '🗑 この新しい部屋を取りやめる' : '🗑 この部屋を項目・写真ごと削除';
  $('roomUndelete').classList.toggle('hidden', !g.deleted);
  $('roomDlg').classList.remove('hidden');
}
function closeRoom() { $('roomDlg').classList.add('hidden'); state.roomEditing = null; }
async function saveRoomName() {
  const g = groups().find(x => x.key === state.roomEditing); if (!g) return;
  const name = $('roomName').value.trim();
  const err = roomNameError(name, g.sheet, g.key, g.isNew);
  if (err) { $('roomErr').textContent = err; return; }
  if (g.isNew) {
    const r = state.rooms.added.find(x => x.key === g.key); r.name = name;
    // 新しい部屋の項目の部屋名もそろえる
    for (const it of g.items.filter(i => i.isNew)) {
      const rec = await idb.get('edits', `${state.book}|${it.id}`);
      if (rec) { rec.room = name; await idb.put('edits', rec); state.newItems.set(it.id, newItemObj(rec)); }
    }
  } else if (name === g.room) delete state.rooms.edits[g.key];
  else state.rooms.edits[g.key] = name;
  await saveRooms();
  closeRoom(); render();
  toast(`部屋名を「${name}」にしました`);
}
async function resetRoomName() {
  const g = groups().find(x => x.key === state.roomEditing); if (!g) return;
  delete state.rooms.edits[g.key];
  await saveRooms(); closeRoom(); render();
  toast('部屋名を元に戻しました');
}
async function deleteRoom() {
  const g = groups().find(x => x.key === state.roomEditing); if (!g) return;
  const its = g.items;
  const nPhoto = its.reduce((s, it) => s + (it.frames || []).reduce((a, f) => a + (f.photos || 0), 0), 0);
  if (g.isNew) {
    if (!confirm(`新しい部屋「${g.name}」を取りやめます。中の新しい項目 ${its.length} 個と撮った写真も消えます。`)) return;
    for (const it of its) {
      for (const f of [0, 1]) if (state.actions.has(akey(it.id, f))) await clearAction(it, f);
      await idb.del('edits', `${state.book}|${it.id}`); state.newItems.delete(it.id);
      await idb.del('memos', `${state.book}|${it.id}`); state.memos.delete(it.id);
    }
    state.rooms.added = state.rooms.added.filter(r => r.key !== g.key);
    delete state.order[g.key];
    for (const sh of Object.keys(state.rooms.order)) state.rooms.order[sh] = state.rooms.order[sh].filter(k => k !== g.key);
    await saveRooms(); await saveOrder(g.key, []);
    closeRoom(); render(); toast('新しい部屋を取りやめました');
    return;
  }
  const nNew = its.filter(i => i.isNew).length;
  if (!confirm(`部屋「${g.name}」の ${its.length} 項目を、写真${nPhoto}枚と丸・矢印の印ごと削除します。\n` +
    (nNew ? `この部屋に追加した新しい項目 ${nNew} 個も取りやめます。\n` : '') +
    'Excelではこの部屋のページがなくなり、検査表のシートも作られなくなります。\n（反映するまでは「取り消す」で元に戻せます）')) return;
  for (const it of its) {
    for (const f of [0, 1]) if (state.actions.has(akey(it.id, f))) await clearAction(it, f);
    if (it.isNew) { await idb.del('edits', `${state.book}|${it.id}`); state.newItems.delete(it.id); }
  }
  state.rooms.deleted[g.key] = true;
  delete state.rooms.edits[g.key];
  await saveRooms();
  closeRoom(); render();
  toast(`部屋「${g.name}」を削除する予定にしました`);
}
async function undeleteRoom() {
  const g = groups().find(x => x.key === state.roomEditing); if (!g) return;
  delete state.rooms.deleted[g.key];
  await saveRooms(); closeRoom(); render();
  toast('部屋の削除を取り消しました');
}

// ---------------- 赤丸を直す ----------------
// 編集中: state.mk = { it, f, box, list:[赤丸], sel: 番号 | -1 }
function openMarks() {
  const sh = state.sheet; if (!sh) return;
  const it = sh.item, f = sh.frame;
  const fr = it.frames?.[f] || {};
  const cur = state.marks[akey(it.id, f)] || (fr.marks || []).filter(m => m.k === 'oval');
  state.mk = { it, f, box: frameBox(it, f), list: cur.map(m => ({ ...m, k: 'oval' })), sel: -1 };
  $('mkTitle').textContent = `${labelNo(it)} ${curName(it) || ''}・${SIDE_LABEL[f]}の写真の赤丸`;
  $('mkReset').classList.toggle('hidden', !state.marks[akey(it.id, f)]);
  const v = frameVisual(it, f, state.actions.get(akey(it.id, f))?.blob ? 'new' : 'prev');
  const st = $('mkStage');
  st.style.aspectRatio = state.mk.box.join(' / ');
  st.innerHTML = v.photo + '<svg id="mkSvg" class="mk mk-edit"></svg>';
  $('mkSvg').setAttribute('viewBox', `0 0 ${state.mk.box[0]} ${state.mk.box[1]}`);
  drawMarks();
  $('markDlg').classList.remove('hidden');
}
function closeMarks() { $('markDlg').classList.add('hidden'); state.mk = null; }
function drawMarks() {
  const mk = state.mk; if (!mk) return;
  const svg = $('mkSvg');
  const others = (mk.it.frames?.[mk.f]?.marks || []).filter(m => m.k !== 'oval');
  const px = mk.box[0] / Math.max(1, svg.clientWidth || 300);     // 画面1px = 何pt か
  let h = others.map(m => markShape(m, r1)).join('');
  mk.list.forEach((m, i) => {
    h += markShape(m, r1, ` data-i="${i}" class="mk-o${i === mk.sel ? ' sel' : ''}"`);
    // 指でつかみやすいよう、透明の太い線も重ねる
    const cx = m.x + m.w / 2, cy = m.y + m.h / 2;
    const tr = m.rot ? ` transform="rotate(${r1(m.rot)} ${r1(cx)} ${r1(cy)})"` : '';
    h += `<ellipse cx="${r1(cx)}" cy="${r1(cy)}" rx="${r1(m.w / 2)}" ry="${r1(m.h / 2)}" fill="transparent" stroke="transparent" stroke-width="${r1(18 * px)}" data-i="${i}" class="mk-hit"${tr}/>`;
  });
  const m = mk.list[mk.sel];
  if (m) {
    const cx = m.x + m.w / 2, cy = m.y + m.h / 2;
    const tr = m.rot ? ` transform="rotate(${r1(m.rot)} ${r1(cx)} ${r1(cy)})"` : '';
    h += `<g${tr}><rect x="${r1(m.x)}" y="${r1(m.y)}" width="${r1(m.w)}" height="${r1(m.h)}" fill="none" stroke="#06f" stroke-width="${r1(1.2 * px)}" stroke-dasharray="${r1(4 * px)} ${r1(3 * px)}"/>`;
    for (const [hx, hy] of [[m.x, m.y], [m.x + m.w, m.y], [m.x, m.y + m.h], [m.x + m.w, m.y + m.h]]) {
      h += `<circle cx="${r1(hx)}" cy="${r1(hy)}" r="${r1(9 * px)}" fill="#06f" stroke="#fff" stroke-width="${r1(2 * px)}" class="mk-h"/>`;
    }
    h += '</g>';
  }
  svg.innerHTML = h;
  $('mkDel').disabled = !m;
}
// 画面上の位置 → 枠の中の pt
function svgPoint(e) {
  const svg = $('mkSvg'); const p = svg.createSVGPoint(); p.x = e.clientX; p.y = e.clientY;
  return p.matrixTransform(svg.getScreenCTM().inverse());
}
// 点 (px,py) を、中心 (cx,cy) のまわりに -rot 度まわした位置 (赤丸自身の向きでの座標)
function unrotate(px, py, cx, cy, rot) {
  const t = -(rot || 0) * Math.PI / 180, dx = px - cx, dy = py - cy;
  return [dx * Math.cos(t) - dy * Math.sin(t), dx * Math.sin(t) + dy * Math.cos(t)];
}
function startMarkDrag(e) {
  const mk = state.mk; if (!mk) return;
  const t = e.target;
  const isHandle = t.classList.contains('mk-h');
  const idx = isHandle ? mk.sel : (t.dataset.i !== undefined ? +t.dataset.i : -1);
  if (idx < 0) { mk.sel = -1; drawMarks(); return; }
  e.preventDefault();
  mk.sel = idx; const m = mk.list[idx];
  const p0 = svgPoint(e); const start = { ...m };
  const pid = e.pointerId;
  const move = ev => {
    if (ev.pointerId !== pid) return;
    ev.preventDefault();
    const p = svgPoint(ev);
    const [W, H] = mk.box;
    if (isHandle) {
      // 中心はそのまま、つまんだ角までの距離で幅・高さを決める (赤丸の向きに沿って)
      const cx = start.x + start.w / 2, cy = start.y + start.h / 2;
      const [lx, ly] = unrotate(p.x, p.y, cx, cy, start.rot);
      const w = Math.max(6, Math.abs(lx) * 2), h = Math.max(6, Math.abs(ly) * 2);
      m.w = w; m.h = h; m.x = cx - w / 2; m.y = cy - h / 2;
    } else {
      m.x = Math.min(W - m.w / 2, Math.max(-m.w / 2, start.x + p.x - p0.x));
      m.y = Math.min(H - m.h / 2, Math.max(-m.h / 2, start.y + p.y - p0.y));
    }
    drawMarks();
  };
  const up = ev => {
    if (ev.pointerId !== pid) return;
    window.removeEventListener('pointermove', move); window.removeEventListener('pointerup', up); window.removeEventListener('pointercancel', up);
  };
  window.addEventListener('pointermove', move, { passive: false });
  window.addEventListener('pointerup', up); window.addEventListener('pointercancel', up);
  drawMarks();
}
function addMark() {
  const mk = state.mk; if (!mk) return;
  const [W, H] = mk.box;
  const base = mk.list[0] || (mk.it.frames?.[mk.f]?.marks || []).find(m => m.k === 'oval') || DEFAULT_MARK;
  const w = Math.round(W * 0.25), h = Math.round(H * 0.2);
  mk.list.push({ k: 'oval', x: (W - w) / 2, y: (H - h) / 2, w, h, rot: 0, c: base.c || DEFAULT_MARK.c, lw: base.lw || DEFAULT_MARK.lw });
  mk.sel = mk.list.length - 1; drawMarks();
}
function delMark() {
  const mk = state.mk; if (!mk || mk.sel < 0) return;
  mk.list.splice(mk.sel, 1); mk.sel = -1; drawMarks();
}
async function saveMarksEdit() {
  const mk = state.mk; if (!mk) return;
  const k = akey(mk.it.id, mk.f);
  const orig = (mk.it.frames?.[mk.f]?.marks || []).filter(m => m.k === 'oval');
  const pick = l => JSON.stringify(l.map(m => [r1(m.x), r1(m.y), r1(m.w), r1(m.h), r1(m.rot || 0)]));
  if (pick(mk.list) === pick(orig)) delete state.marks[k];      // 元と同じなら変更なし
  else state.marks[k] = mk.list.map(({ sel, ...m }) => ({ ...m, k: 'oval' }));
  await saveMarks();
  const it = mk.it, f = mk.f;
  closeMarks(); render(); openSheet(it.id, f);
  toast(state.marks[k] ? '赤丸の変更を保存しました' : '赤丸は前回のままです');
}
async function resetMarks() {
  const mk = state.mk; if (!mk) return;
  delete state.marks[akey(mk.it.id, mk.f)];
  await saveMarks();
  const it = mk.it, f = mk.f;
  closeMarks(); render(); openSheet(it.id, f);
  toast('赤丸を前回のままに戻しました');
}

// ドラッグで並べ替え (指・マウス共通)
function startDrag(e, li) {
  e.preventDefault();
  const ul = li.parentElement;
  li.classList.add('dragging');
  const pid = e.pointerId;
  let lastY = e.clientY, scrollTimer = null;
  const move = y => {
    lastY = y;
    // 指の位置まで1つずつ入れ替える (速く動かしても追いつくように繰り返す)
    for (let guard = 0; guard < 500; guard++) {
      const prev = li.previousElementSibling, next = li.nextElementSibling;
      if (prev && y < prev.getBoundingClientRect().top + prev.offsetHeight / 2) { ul.insertBefore(prev, li.nextElementSibling); continue; }
      if (next && y > next.getBoundingClientRect().top + next.offsetHeight / 2) { ul.insertBefore(next, li); continue; }
      break;
    }
  };
  const autoScroll = () => {
    const edge = 90;
    if (lastY < edge) window.scrollBy(0, -12); else if (lastY > innerHeight - edge) window.scrollBy(0, 12);
    move(lastY);
    scrollTimer = requestAnimationFrame(autoScroll);
  };
  scrollTimer = requestAnimationFrame(autoScroll);
  const onMove = ev => { if (ev.pointerId === pid) { ev.preventDefault(); move(ev.clientY); } };
  const onUp = async () => {
    cancelAnimationFrame(scrollTimer);
    window.removeEventListener('pointermove', onMove);
    window.removeEventListener('pointerup', onUp);
    window.removeEventListener('pointercancel', onUp);
    li.classList.remove('dragging');
    await saveFromDom(ul); render();
  };
  window.addEventListener('pointermove', onMove, { passive: false });
  window.addEventListener('pointerup', onUp);
  window.addEventListener('pointercancel', onUp);
}

async function moveStep(li, dir) {
  const ul = li.parentElement;
  if (dir < 0 && li.previousElementSibling) ul.insertBefore(li, li.previousElementSibling);
  if (dir > 0 && li.nextElementSibling) ul.insertBefore(li.nextElementSibling, li);
  await saveFromDom(ul); render();
  const again = document.querySelector(`.ro-item[data-id="${CSS.escape(li.dataset.id)}"]`);
  again?.scrollIntoView({ block: 'nearest' });
  again?.classList.add('flash');
}

function openAdd() {
  const g = groups().find(x => x.key === state.reorder); if (!g) return;
  const its = g.items.filter(i => !isDeleted(i));
  $('addTitle').textContent = `${g.name} に新しい項目を追加`;
  $('addName').value = ''; $('addSpot').value = '';
  $('addPos').innerHTML = `<option value="0">一番上</option>` +
    its.map((it, i) => `<option value="${i + 1}">${labelNo(it)} ${esc(curName(it))}（${esc(curSpot(it) || '－')}）の後ろ</option>`).join('');
  $('addPos').value = String(its.length);
  $('addDlg').classList.remove('hidden');
  setTimeout(() => $('addName').focus(), 50);
}
function closeAdd() { $('addDlg').classList.add('hidden'); }
async function saveAdd() {
  const g = groups().find(x => x.key === state.reorder); if (!g) return;
  const name = $('addName').value.trim(), spot = $('addSpot').value.trim();
  if (!name) { alert('機械名称を入力してください'); return; }
  const id = `new-${Date.now().toString(36)}${Math.random().toString(36).slice(2, 6)}`;
  const rec = { key: `${state.book}|${id}`, book: state.book, itemId: id, isNew: true, sheet: g.sheet, room: g.room, roomId: g.roomId, name, spot, createdAt: new Date().toISOString() };
  await idb.put('edits', rec);
  state.newItems.set(id, newItemObj(rec));
  const shown = g.items.filter(i => !isDeleted(i)).map(i => i.id);
  const pos = Math.max(0, Math.min(shown.length, +$('addPos').value));
  shown.splice(pos, 0, id);
  await saveOrder(g.key, shown.concat(g.items.filter(isDeleted).map(i => i.id)));
  closeAdd(); render();
  toast(`「${name}」を追加しました。完了を押して写真を撮ってください`, 3500);
}

// ---------------- 操作パネル ----------------
function openSheet(itemId, frame) {
  const it = findItem(itemId); if (!it) return;
  state.sheet = { item: it, frame };
  const fr = it.frames[frame] || { photos: 0 };
  const a = state.actions.get(akey(it.id, frame));
  $('sheetTitle').textContent = `${labelNo(it)} ${curName(it) || ''}（${curSpot(it) || '－'}）・${SIDE_LABEL[frame]}の写真`;
  const hasBox = !!fr.box || it.isNew;
  for (const id of ['prevBox', 'newBox']) {
    $(id).style.aspectRatio = hasBox ? frameBox(it, frame).join(' / ') : '';
    $(id).classList.toggle('boxed', hasBox);
  }
  const pv = frameVisual(it, frame, 'prev');
  $('prevBox').innerHTML = (pv.photo + pv.marks) || '写真なし';
  if (a?.blob) { const nv = frameVisual(it, frame, 'new'); $('newBox').innerHTML = nv.photo + nv.marks; }
  else if (a?.action === 'delete') $('newBox').textContent = '削除する';
  else if (marksEdited(it, frame)) { const nv = frameVisual(it, frame, 'auto'); $('newBox').innerHTML = nv.photo + nv.marks + '<span class="badge-in">赤丸を変更</span>'; }
  else $('newBox').innerHTML = frameMarks(it, frame).length ? `${marksSvg(frameBox(it, frame), frameMarks(it, frame))}<span class="mk-note">撮ると、赤丸などの印が<br>ここに重なります</span>` : '（まだありません）';
  $('actMarks').classList.toggle('hidden', !hasBox || a?.action === 'delete' || !(a?.blob || fr.thumb));
  $('actCamera').textContent = fr.photos > 0 ? '📷 撮影して入れ替える' : '📷 撮影して追加する';
  $('actDelete').classList.toggle('hidden', !(fr.photos > 0) || a?.action === 'delete');
  $('actUndo').classList.toggle('hidden', !a);
  $('sheet').classList.remove('hidden');
}
function closeSheet() { $('sheet').classList.add('hidden'); state.sheet = null; }

// ---------------- 名称・採取箇所の変更、項目の削除 ----------------
function openEdit(itemId) {
  const it = findItem(itemId); if (!it) return;
  state.editing = it;
  const del = isDeleted(it);
  $('editTitle').textContent = del ? `${labelNo(it)} は削除する予定です`
    : it.isNew ? '新しい項目の名称・採取箇所' : `${labelNo(it)} の名称・採取箇所を変更`;
  $('editOldName').textContent = it.isNew ? '（新規）' : (it.name || '－');
  $('editOldSpot').textContent = it.isNew ? '（新規）' : (it.spot || '－');
  $('editName').value = curName(it);
  $('editSpot').value = curSpot(it);
  $('editFields').classList.toggle('hidden', del);
  $('editSave').classList.toggle('hidden', del);
  $('editReset').classList.toggle('hidden', del || it.isNew || !state.edits.has(it.id));
  $('itemDelete').classList.toggle('hidden', del);
  $('itemDelete').textContent = it.isNew ? '🗑 この新しい項目を取りやめる' : '🗑 この項目を写真ごと削除';
  $('itemUndelete').classList.toggle('hidden', !del);
  $('editDlg').classList.remove('hidden');
}

async function deleteItem() {
  const it = state.editing; if (!it) return;
  if (it.isNew) {
    if (!confirm(`新しい項目「${it.name}」を取りやめます。撮った写真も消えます。`)) return;
    for (const f of [0, 1]) if (state.actions.has(akey(it.id, f))) await clearAction(it, f);
    await idb.del('edits', `${state.book}|${it.id}`); state.newItems.delete(it.id);
    await idb.del('memos', `${state.book}|${it.id}`); state.memos.delete(it.id);
    const k = groupKey(it);
    if (state.order[k]) await saveOrder(k, state.order[k].filter(id => id !== it.id));
    await touch(state.book);
    closeEdit(); render();
    toast('新しい項目を取りやめました');
    return;
  }
  const photos = (it.frames || []).reduce((s, f) => s + (f.photos || 0), 0);
  if (!confirm(`${labelNo(it)} ${it.name}（${it.spot || '－'}）を、写真${photos}枚と丸・矢印の印ごと削除します。\n` +
    'Excelではこの項目の欄が空欄になります。\n（反映するまでは「取り消す」で元に戻せます）')) return;
  // この項目の写真の指示は不要になるので消す
  for (const f of [0, 1]) if (state.actions.has(akey(it.id, f))) await clearAction(it, f);
  const key = `${state.book}|${it.id}`;
  await idb.put('edits', { key, book: state.book, itemId: it.id, name: it.name, spot: it.spot, deleted: true });
  state.edits.set(it.id, { name: it.name, spot: it.spot, deleted: true });
  await touch(state.book);
  closeEdit(); render();
  toast(`${labelNo(it)} を削除する予定にしました`);
}
async function undeleteItem() {
  const it = state.editing; if (!it) return;
  await idb.del('edits', `${state.book}|${it.id}`); state.edits.delete(it.id);
  await touch(state.book);
  closeEdit(); render();
  toast(`${labelNo(it)} の削除を取り消しました`);
}
function closeEdit() { $('editDlg').classList.add('hidden'); state.editing = null; }

async function saveEdit() {
  const it = state.editing; if (!it) return;
  const name = $('editName').value.trim(), spot = $('editSpot').value.trim();
  if (!name) { alert('機械名称を入力してください'); return; }
  const key = `${state.book}|${it.id}`;
  if (it.isNew) {
    const rec = { key, book: state.book, itemId: it.id, isNew: true, sheet: it.sheet, room: it.room, roomId: it.roomId, name, spot, createdAt: it.createdAt };
    await idb.put('edits', rec); state.newItems.set(it.id, newItemObj(rec));
  } else if (name === it.name && spot === it.spot) {
    await idb.del('edits', key); state.edits.delete(it.id);
  } else {
    await idb.put('edits', { key, book: state.book, itemId: it.id, name, spot });
    state.edits.set(it.id, { name, spot });
  }
  await touch(state.book);
  closeEdit(); render();
  toast(`${labelNo(it)} の名称・採取箇所を保存しました`);
}
async function resetEdit() {
  const it = state.editing; if (!it) return;
  await idb.del('edits', `${state.book}|${it.id}`); state.edits.delete(it.id);
  await touch(state.book);
  closeEdit(); render();
  toast('名称・採取箇所を元に戻しました');
}

// ---------------- 写真 ----------------
async function shrinkImage(file) {
  let src, w, h;
  try {
    src = await createImageBitmap(file, { imageOrientation: 'from-image' });
    w = src.width; h = src.height;
  } catch {
    src = await new Promise((res, rej) => {
      const im = new Image(); im.onload = () => res(im); im.onerror = () => rej(new Error('画像を読み込めません'));
      im.src = URL.createObjectURL(file);
    });
    w = src.naturalWidth; h = src.naturalHeight;
  }
  const scale = Math.min(1, MAX_SIDE / Math.max(w, h));
  const cw = Math.round(w * scale), ch = Math.round(h * scale);
  const cv = document.createElement('canvas'); cv.width = cw; cv.height = ch;
  const ctx = cv.getContext('2d');
  ctx.imageSmoothingQuality = 'high';
  ctx.drawImage(src, 0, 0, cw, ch);
  if (src.close) src.close();
  const blob = await new Promise(res => cv.toBlob(res, 'image/jpeg', JPEG_Q));
  if (!blob) throw new Error('画像の変換に失敗しました');
  return { blob, w: cw, h: ch };
}

async function setAction(it, frame, action, blob = null, extra = {}) {
  const k = akey(it.id, frame);
  const rec = { key: `${state.book}|${k}`, book: state.book, itemId: it.id, frame, action, blob, takenAt: new Date().toISOString(), ...extra };
  await idb.put('actions', rec);
  if (state.urls.has(k)) { URL.revokeObjectURL(state.urls.get(k)); state.urls.delete(k); }
  state.actions.set(k, rec);
  if (blob) state.urls.set(k, URL.createObjectURL(blob));
  await touch(state.book);
}
async function clearAction(it, frame) {
  const k = akey(it.id, frame);
  await idb.del('actions', `${state.book}|${k}`);
  if (state.urls.has(k)) { URL.revokeObjectURL(state.urls.get(k)); state.urls.delete(k); }
  state.actions.delete(k);
  await touch(state.book);
}

async function onPhotoChosen(file) {
  if (!file || !state.sheet) return;
  const { item, frame } = state.sheet;
  busy(true, '写真を保存中…');
  try {
    const { blob, w, h } = await shrinkImage(file);
    const action = (item.frames[frame]?.photos || 0) > 0 ? 'replace' : 'add';
    await setAction(item, frame, action, blob, { w, h, origName: file.name || '' });
    closeSheet();
    rerenderItem(item.id);
    toast(`${labelNo(item)} ${SIDE_LABEL[frame]}：${action === 'replace' ? '入れ替え' : '追加'}を保存しました`);
  } catch (e) {
    alert('保存できませんでした：' + e.message);
  } finally { busy(false); }
}

// ---------------- 読み込み ----------------
async function clearBookData(book) {
  await idb.delBook('actions', book); await idb.delBook('memos', book); await idb.delBook('edits', book);
  await idb.put('meta', { key: book, changedAt: 0, exportedAt: 0 });
}

async function importList(file) {
  busy(true, '撮影リストを読み込み中…');
  try {
    const list = JSON.parse(await file.text());
    if (list.kind !== 'photo-list' || !list.book || !Array.isArray(list.sheets)) throw new Error('撮影リストのファイルではありません');
    const prev = state.lists.find(l => l.book === list.book);
    let cleared = false;
    // 違う撮影リスト (作り直したもの) を読み込むとき、前回の撮影データが残っていればどうするか決める
    if (prev && prev.list.exportedAt !== list.exportedAt) {
      const m = await getMeta(list.book);
      const r = m.rooms || {};
      const nOld = (await idb.byBook('actions', list.book)).length + (await idb.byBook('edits', list.book)).length + Object.keys(m.order || {}).length
        + Object.keys(r.edits || {}).length + Object.keys(r.deleted || {}).length + (r.added || []).length + Object.keys(r.order || {}).length
        + (await idb.byBook('memos', list.book)).length + Object.keys(m.marks || {}).length;
      if (nOld > 0 && m.exportedAt > 0) {
        const listMadeAt = Date.parse(list.exportedAt) || 0;              // パソコンで撮影リストを作った時刻
        const allExported = m.changedAt <= m.exportedAt;                    // 書き出した後に何も変えていない
        if (allExported && listMadeAt > m.exportedAt) {
          // 書き出し済み、かつ その後に作られたリスト = Excelへ反映済み → 確認せずに前回分を消す
          await clearBookData(list.book); cleared = true;
        } else {
          busy(false);
          const msg = !allExported
            ? `「${shortBook(list.book)}」に、まだ書き出していない写真・指示があります！\n` +
              '消すと元に戻せません。先に「書き出し」をしてExcelへ反映するのがおすすめです。\n\n' +
              'それでも前回の撮影データを消しますか？\n（「キャンセル」なら残したまま新しいリストを読み込みます）'
            : `「${shortBook(list.book)}」に前回の撮影データ（写真・名称変更・並べ替えなど）が残っています。\n` +
              'この撮影リストは前回の書き出しより前に作られたものです。Excelへの反映が済んでいれば、消してから始めるのがおすすめです。\n\n前回の撮影データを消しますか？';
          if (confirm(msg)) { await clearBookData(list.book); cleared = true; }
          busy(true, '撮影リストを読み込み中…');
        }
      }
    }
    await idb.put('lists', { book: list.book, list, importedAt: new Date().toISOString() });
    // 新しいリストに無い項目の指示は残さない (新しい項目は残す)
    const ids = new Set(list.sheets.flatMap(s => s.items.map(i => i.id)));
    const edits = await idb.byBook('edits', list.book);
    const newIds = new Set(edits.filter(e => e.isNew).map(e => e.itemId));
    for (const a of await idb.byBook('actions', list.book)) if (!ids.has(a.itemId) && !newIds.has(a.itemId)) await idb.del('actions', a.key);
    for (const ed of edits) if (!ed.isNew && !ids.has(ed.itemId)) await idb.del('edits', ed.key);
    localStorage.setItem('currentBook', list.book);
    if (navigator.storage?.persist) { try { await navigator.storage.persist(); } catch { } }
    await loadAll();
    toast(cleared ? '撮影リストを更新しました（前回の撮影データは書き出し済みなので消しました）'
      : prev ? '撮影リストを更新しました' : '撮影リストを読み込みました', cleared ? 4000 : undefined);
  } catch (e) {
    alert('読み込めませんでした：' + e.message);
  } finally { busy(false); }
}

// ---------------- 書き出し ----------------
function safeName(s) { return String(s || '').replace(/[\\/:*?"<>|\s　（）()]+/g, '').slice(0, 30) || 'x'; }
function stamp(d = new Date()) {
  const p = n => String(n).padStart(2, '0');
  return `${d.getFullYear()}${p(d.getMonth() + 1)}${p(d.getDate())}_${p(d.getHours())}${p(d.getMinutes())}`;
}

async function buildExport() {
  const list = currentList();
  const gs = groups();
  const items = gs.flatMap(g => g.items);
  const byId = new Map(items.map(i => [i.id, i]));
  const files = [];
  const actions = [];
  const used = new Set();
  for (const a of state.actions.values()) {
    const it = byId.get(a.itemId); if (!it || isDeleted(it)) continue;
    let file = null;
    if (a.blob) {
      const noPart = it.isNew ? '新規' : `No${String(it.no ?? 0).padStart(2, '0')}`;
      let base = `${it.sheet}_${noPart}_${SIDE_LABEL[a.frame]}_${safeName(curName(it))}_${safeName(curSpot(it))}`;
      let name = `${base}.jpg`, n = 2;
      while (used.has(name)) name = `${base}_${n++}.jpg`;
      used.add(name);
      file = `写真/${name}`;
      files.push({ name: file, data: a.blob, date: new Date(a.takenAt) });
    }
    actions.push({
      itemId: it.id, isNew: !!it.isNew, sheet: it.sheet, row: it.row, col: it.col, no: it.no,
      room: roomName(it), name: it.isNew ? curName(it) : it.name, spot: it.isNew ? curSpot(it) : it.spot,
      frame: a.frame, side: SIDE_LABEL[a.frame], action: a.action, file, takenAt: a.takenAt,
    });
  }
  actions.sort((x, y) => (x.no ?? 9999) - (y.no ?? 9999) || x.frame - y.frame);
  const memos = items.filter(i => (state.memos.get(i.id) || '').trim())
    .map(i => ({ itemId: i.id, sheet: i.sheet, no: i.no, room: i.room, name: curName(i), spot: curSpot(i), memo: state.memos.get(i.id).trim() }));
  // 名称・採取箇所の変更 (name/spot は撮影リスト作成時の値。反映時の照合に使う)
  const edits = items.filter(i => !i.isNew && state.edits.has(i.id) && !isDeleted(i)).map(i => ({
    itemId: i.id, sheet: i.sheet, row: i.row, col: i.col, no: i.no, room: i.room,
    name: i.name, spot: i.spot, newName: curName(i), newSpot: curSpot(i),
  }));
  // 項目ごとの削除
  const deletes = items.filter(i => !i.isNew && isDeleted(i)).map(i => ({
    itemId: i.id, sheet: i.sheet, row: i.row, col: i.col, no: i.no, room: i.room,
    name: i.name, spot: i.spot,
  }));
  // 並べ替え・新しい項目: 変更のあるシートは、そのシートの全部屋の並び (削除分を除く) を渡す
  const layout = [];
  for (const sheet of [...new Set(gs.map(g => g.sheet))]) {
    const sgs = gs.filter(g => g.sheet === sheet);
    if (!sheetChanged(gs, sheet)) continue;
    layout.push({
      sheet,
      rooms: sgs.filter(g => !g.deleted).map(g => ({
        roomId: g.roomId, room: g.name, isNewRoom: !!g.isNew,
        items: g.items.filter(i => !isDeleted(i)).map(i => ({
          itemId: i.id, isNew: !!i.isNew, row: i.row, col: i.col, no: i.no,
          name: i.name, curName: curName(i), curSpot: curSpot(i),
        })),
      })),
    });
  }
  // 赤丸の変更: その枠の赤丸 (だ円) を全部消して、この一覧のとおりに描き直す。box は位置の基準にした枠の大きさ (pt)
  const markEdits = [];
  for (const [k, list] of Object.entries(state.marks)) {
    const i = k.lastIndexOf('|'); const id = k.slice(0, i), f = +k.slice(i + 1);
    const it = byId.get(id); if (!it || isDeleted(it)) continue;
    if (state.actions.get(k)?.action === 'delete') continue;
    markEdits.push({
      itemId: it.id, isNew: !!it.isNew, sheet: it.sheet, row: it.row, col: it.col, no: it.no,
      name: it.isNew ? curName(it) : it.name, spot: it.isNew ? curSpot(it) : it.spot,
      frame: f, side: SIDE_LABEL[f], box: frameBox(it, f),
      marks: list.map(m => ({ x: r1(m.x), y: r1(m.y), w: r1(m.w), h: r1(m.h), rot: m.rot || 0, c: m.c || DEFAULT_MARK.c, lw: m.lw || DEFAULT_MARK.lw, fill: m.fill || null, fa: m.fa ?? null })),
    });
  }
  // 部屋名の変更 (name は撮影リスト作成時の部屋名。反映時の照合に使う)
  const roomEdits = gs.filter(g => g.renamed && !g.deleted).map(g => ({ sheet: g.sheet, roomId: g.roomId, name: g.room, newName: g.name }));
  const result = {
    kind: 'photo-results', version: 4,
    book: list.book, listExportedAt: list.exportedAt,
    exportedAt: new Date().toISOString(), actions, edits, deletes, roomEdits, markEdits, layout, memos,
  };
  files.unshift({ name: '撮影結果.json', data: JSON.stringify(result, null, 2) });
  const zip = await makeZip(files);
  const fname = `撮影結果_${safeName(shortBook(list.book))}_${stamp()}.zip`;
  const nNew = items.filter(i => i.isNew).length;
  return { zip, fname, count: actions.length + edits.length + deletes.length + nNew + gs.filter(groupReordered).length + roomChangeCount(gs) + markEdits.length, memoCount: memos.length };
}

async function markExported() {
  const m = await getMeta(state.book); m.exportedAt = Date.now(); await idb.put('meta', m);
}

async function doExport(share) {
  if (!state.book) return;
  if (countChanges(groups()) === 0 && !confirm('撮影や削除の指示がまだありません。メモだけを書き出しますか？')) return;
  busy(true, '書き出し中…');
  try {
    const { zip, fname, count, memoCount } = await buildExport();
    if (share) {
      const f = new File([zip], fname, { type: 'application/zip' });
      if (!navigator.canShare || !navigator.canShare({ files: [f] })) throw new Error('この端末では共有できません。「書き出し」でダウンロードしてください。');
      busy(false);
      await navigator.share({ files: [f], title: fname });
    } else {
      const a = document.createElement('a');
      a.href = URL.createObjectURL(zip); a.download = fname;
      document.body.appendChild(a); a.click(); a.remove();
      setTimeout(() => URL.revokeObjectURL(a.href), 60000);
    }
    await markExported();
    render();
    toast(`書き出しました（指示 ${count} 件・メモ ${memoCount} 件）\n${fname}`, 4500);
  } catch (e) {
    if (e.name !== 'AbortError') alert('書き出せませんでした：' + e.message);
  } finally { busy(false); }
}

// ---------------- events ----------------
function bind() {
  $('bookSel').onchange = e => { state.book = e.target.value; loadBook(); };
  $('onlyTodo').onchange = () => render();
  $('roomChips').onclick = e => {
    const b = e.target.closest('.chip'); if (!b) return;
    state.room = b.dataset.room; state.reorder = null; state.roomReorder = null; render(); window.scrollTo(0, 0);
  };
  $('list').onclick = async e => {
    const t = e.target;
    const rb = t.closest('.reorder-btn'); if (rb) { state.reorder = rb.dataset.key; render(); window.scrollTo(0, 0); return; }
    const rsb = t.closest('.rooms-btn'); if (rsb) { state.roomReorder = rsb.dataset.sheet; render(); window.scrollTo(0, 0); return; }
    const rmb = t.closest('.room-btn'); if (rmb) { openRoom(rmb.dataset.key); return; }
    if (t.closest('#rsDone')) { state.roomReorder = null; render(); return; }
    if (t.closest('#rsAdd')) { openRoomAdd(); return; }
    if (t.closest('#rsReset')) {
      if (!confirm('部屋の順番を元に戻します（新しい部屋は一番下に移ります）。')) return;
      delete state.rooms.order[$('rsList').dataset.sheet];
      await saveRooms(); render(); return;
    }
    if (t.closest('#roDone')) { state.reorder = null; render(); return; }
    if (t.closest('#roAdd')) { openAdd(); return; }
    if (t.closest('#roReset')) {
      const key = $('roList').dataset.key;
      if (!confirm('この部屋の並びを元に戻します（新しい項目は一番下に移ります）。')) return;
      delete state.order[key];
      const m = await getMeta(state.book); if (m.order) delete m.order[key]; m.changedAt = Date.now(); await idb.put('meta', m);
      render(); return;
    }
    const up = t.closest('.ro-up'), dn = t.closest('.ro-dn');
    if (up || dn) { await moveStep((up || dn).closest('.ro-item'), up ? -1 : 1); return; }
    const eb = t.closest('.edit-btn'); if (eb) { openEdit(eb.dataset.item); return; }
    const b = t.closest('.frame'); if (b) openSheet(b.dataset.item, +b.dataset.frame);
  };
  $('list').addEventListener('pointerdown', e => {
    const h = e.target.closest('.handle'); if (!h) return;
    startDrag(e, h.closest('.ro-item'));
  });
  $('actEdit').onclick = () => { const id = state.sheet.item.id; closeSheet(); openEdit(id); };
  $('editSave').onclick = saveEdit;
  $('editReset').onclick = resetEdit;
  $('itemDelete').onclick = deleteItem;
  $('itemUndelete').onclick = undeleteItem;
  $('editClose').onclick = closeEdit;
  $('editDlg').onclick = e => { if (e.target.id === 'editDlg') closeEdit(); };
  $('addSave').onclick = saveAdd;
  $('actMarks').onclick = openMarks;
  $('mkAdd').onclick = addMark;
  $('mkDel').onclick = delMark;
  $('mkSave').onclick = saveMarksEdit;
  $('mkReset').onclick = resetMarks;
  $('mkClose').onclick = closeMarks;
  $('mkStage').addEventListener('pointerdown', startMarkDrag);
  $('roomSave').onclick = saveRoomName;
  $('roomReset').onclick = resetRoomName;
  $('roomDelete').onclick = deleteRoom;
  $('roomUndelete').onclick = undeleteRoom;
  $('roomClose').onclick = closeRoom;
  $('roomDlg').onclick = e => { if (e.target.id === 'roomDlg') closeRoom(); };
  $('roomName').oninput = () => { $('roomErr').textContent = ''; };
  $('roomAddSave').onclick = saveRoomAdd;
  $('roomAddClose').onclick = closeRoomAdd;
  $('roomAddDlg').onclick = e => {
    if (e.target.id === 'roomAddDlg') { closeRoomAdd(); return; }
    const pk = e.target.closest('.pick'); if (pk) { $('roomAddName').value = pk.dataset.name; $('roomAddErr').textContent = ''; }
  };
  $('roomAddName').oninput = () => { $('roomAddErr').textContent = ''; };
  $('addClose').onclick = closeAdd;
  $('addDlg').onclick = e => { if (e.target.id === 'addDlg') closeAdd(); };
  $('list').addEventListener('change', async e => {
    if (!e.target.classList.contains('memo')) return;
    const id = e.target.dataset.item, text = e.target.value;
    const key = `${state.book}|${id}`;
    if (text.trim()) await idb.put('memos', { key, book: state.book, itemId: id, text });
    else await idb.del('memos', key);
    if (text.trim()) state.memos.set(id, text); else state.memos.delete(id);
    await touch(state.book); render();
  });

  $('actCamera').onclick = () => { $('fileCamera').value = ''; $('fileCamera').click(); };
  $('actGallery').onclick = () => { $('fileGallery').value = ''; $('fileGallery').click(); };
  $('fileCamera').onchange = e => onPhotoChosen(e.target.files[0]);
  $('fileGallery').onchange = e => onPhotoChosen(e.target.files[0]);
  $('actDelete').onclick = async () => {
    const { item, frame } = state.sheet;
    await setAction(item, frame, 'delete'); closeSheet(); rerenderItem(item.id);
    toast(`${labelNo(item)} ${SIDE_LABEL[frame]}：削除を保存しました`);
  };
  $('actUndo').onclick = async () => {
    const { item, frame } = state.sheet;
    await clearAction(item, frame); closeSheet(); rerenderItem(item.id);
    toast('指示を取り消しました');
  };
  $('actClose').onclick = closeSheet;
  $('sheet').onclick = e => { if (e.target.id === 'sheet') closeSheet(); };

  $('menuBtn').onclick = async () => {
    let info = '';
    try {
      const est = await navigator.storage?.estimate?.();
      const persisted = await navigator.storage?.persisted?.();
      if (est) info = `端末内の使用量：約 ${(est.usage / 1048576).toFixed(1)} MB` + (persisted ? '（消えにくい保存：有効）' : '（消えにくい保存：未設定）');
    } catch { }
    $('storageInfo').textContent = info;
    $('menu').classList.remove('hidden');
  };
  $('menuClose').onclick = () => $('menu').classList.add('hidden');
  $('menu').onclick = e => { if (e.target.id === 'menu') $('menu').classList.add('hidden'); };
  const pickList = () => { $('menu').classList.add('hidden'); $('fileList').value = ''; $('fileList').click(); };
  $('importBtn').onclick = pickList; $('importBtn2').onclick = pickList;
  $('fileList').onchange = e => { if (e.target.files[0]) importList(e.target.files[0]); };
  $('exportBtn').onclick = () => doExport(false);
  $('shareBtn').onclick = () => { $('menu').classList.add('hidden'); doExport(true); };
  $('clearBtn').onclick = async () => {
    $('menu').classList.add('hidden');
    if (!state.book) return;
    const m = await getMeta(state.book);
    const warn = m.changedAt > m.exportedAt ? '\n\n※まだ書き出していない指示があります！' : '';
    if (!confirm(`「${shortBook(state.book)}」の撮影写真・指示・メモ・並べ替えをすべて消去します。元に戻せません。${warn}`)) return;
    await clearBookData(state.book);
    await loadBook(); toast('消去しました');
  };
  $('removeBookBtn').onclick = async () => {
    $('menu').classList.add('hidden');
    if (!state.book) return;
    if (!confirm(`「${shortBook(state.book)}」を撮影リストから外します。撮影写真・指示も消えます。元に戻せません。`)) return;
    await clearBookData(state.book);
    await idb.del('lists', state.book); await idb.del('meta', state.book);
    localStorage.removeItem('currentBook');
    await loadAll(); toast('外しました');
  };
}

// ---------------- start ----------------
if ('serviceWorker' in navigator) {
  window.addEventListener('load', () => navigator.serviceWorker.register('sw.js').catch(() => { }));
}
bind();
loadAll().catch(e => alert('起動できませんでした：' + e.message));
