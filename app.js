'use strict';
// 現場写真 撮影 — 電波がなくても動く撮影指示アプリ
// 撮影リスト(.json) を読み込み、写真枠ごとに「入替・追加・削除」の指示と写真を端末内(IndexedDB)に保存する。
// 「書き出し」で写真と指示をまとめた ZIP を作り、パソコンの反映スクリプトに渡す。

const MAX_SIDE = 1600;      // 保存する写真の長辺(px)
const JPEG_Q = 0.85;
const SIDE_LABEL = ['左', '右'];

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
          // 機械名称・採取箇所の変更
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
  lists: [],          // [{book, list, importedAt}]
  book: null,         // 選択中のExcel名
  actions: new Map(), // `${itemId}|${frame}` -> {action, blob, takenAt}
  urls: new Map(),    // 同キー -> objectURL
  memos: new Map(),   // itemId -> text
  edits: new Map(),   // itemId -> {name, spot}  (変更後の機械名称・採取箇所)
  editing: null,      // 名称変更ダイアログの対象 item
  room: '',           // 部屋フィルタ ('' = すべて)
  sheet: null,        // 操作パネルの対象 {item, frame}
};

const $ = id => document.getElementById(id);
const esc = s => String(s ?? '').replace(/[&<>"']/g, c => ({ '&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;', "'": '&#39;' }[c]));
const akey = (itemId, frame) => `${itemId}|${frame}`;

function toast(msg, ms = 2600) {
  const t = $('toast'); t.textContent = msg; t.classList.remove('hidden');
  clearTimeout(toast._t); toast._t = setTimeout(() => t.classList.add('hidden'), ms);
}
function busy(on, msg = '処理中…') { $('busyMsg').textContent = msg; $('busy').classList.toggle('hidden', !on); }

function currentList() { return state.lists.find(l => l.book === state.book)?.list || null; }
function allItems() {
  const list = currentList(); if (!list) return [];
  return list.sheets.flatMap(sh => sh.items.map(it => ({ ...it, sheet: sh.name })));
}

// ---------------- meta (書き出し状態) ----------------
async function getMeta(book) { return (await idb.get('meta', book)) || { key: book, changedAt: 0, exportedAt: 0 }; }
async function touch(book) { const m = await getMeta(book); m.changedAt = Date.now(); await idb.put('meta', m); }

// ---------------- load ----------------
async function loadAll() {
  state.lists = (await idb.all('lists')).sort((a, b) => a.book.localeCompare(b.book, 'ja'));
  const saved = localStorage.getItem('currentBook');
  state.book = state.lists.some(l => l.book === saved) ? saved : (state.lists[0]?.book || null);
  await loadBook();
}

async function loadBook() {
  for (const u of state.urls.values()) URL.revokeObjectURL(u);
  state.actions.clear(); state.urls.clear(); state.memos.clear(); state.edits.clear();
  if (state.book) {
    localStorage.setItem('currentBook', state.book);
    for (const a of await idb.byBook('actions', state.book)) {
      state.actions.set(akey(a.itemId, a.frame), a);
      if (a.blob) state.urls.set(akey(a.itemId, a.frame), URL.createObjectURL(a.blob));
    }
    for (const m of await idb.byBook('memos', state.book)) state.memos.set(m.itemId, m.text);
    for (const ed of await idb.byBook('edits', state.book)) state.edits.set(ed.itemId, { name: ed.name, spot: ed.spot, deleted: !!ed.deleted });
  }
  state.room = '';
  render();
}

// ---------------- render ----------------
function shortBook(name) {
  return name.replace(/\.(xls|xlsm|xlsx)$/i, '').replace(/^[■●◆◎○]?新?REC10_?/, '').replace(/作業場検査チェック表_?/, ' ');
}

function itemDone(it) { return [0, 1].some(f => state.actions.has(akey(it.id, f))) || state.edits.has(it.id); }
// 変更後の名称・採取箇所 (変更がなければ元のまま)
function curName(it) { return state.edits.get(it.id)?.name ?? it.name; }
function curSpot(it) { return state.edits.get(it.id)?.spot ?? it.spot; }
// 項目ごと削除する指示があるか
function isDeleted(it) { return !!state.edits.get(it.id)?.deleted; }

async function render() {
  const sel = $('bookSel');
  sel.innerHTML = state.lists.map(l => `<option value="${esc(l.book)}">${esc(shortBook(l.book))}</option>`).join('');
  if (state.book) sel.value = state.book;
  sel.classList.toggle('hidden', state.lists.length === 0);

  const items = allItems();
  $('empty').classList.toggle('hidden', items.length > 0);
  $('exportBtn').disabled = items.length === 0;

  // 部屋チップ
  const rooms = [...new Set(items.map(i => i.room || '(部屋なし)'))];
  $('roomChips').innerHTML = items.length ? [`<button class="chip ${state.room === '' ? 'on' : ''}" data-room="">すべて</button>`,
    ...rooms.map(r => `<button class="chip ${state.room === r ? 'on' : ''}" data-room="${esc(r)}">${esc(r)}</button>`)].join('') : '';

  // 進捗
  const done = items.filter(itemDone).length;
  const nAct = state.actions.size + state.edits.size;
  $('stat').textContent = items.length ? `対応済 ${done} / ${items.length} 項目（指示 ${nAct} 件）` : '';
  $('progBar').style.width = items.length ? `${(done / items.length) * 100}%` : '0';

  // 未書き出し警告
  if (state.book) {
    const m = await getMeta(state.book);
    $('unsaved').classList.toggle('hidden', !(nAct > 0 && m.changedAt > m.exportedAt));
  } else $('unsaved').classList.add('hidden');

  // 一覧 (部屋ごと)
  const onlyTodo = $('onlyTodo').checked;
  const shown = items.filter(it => (!state.room || (it.room || '(部屋なし)') === state.room) && (!onlyTodo || !itemDone(it)));
  const groups = new Map();
  for (const it of shown) {
    const r = it.room || '(部屋なし)';
    if (!groups.has(r)) groups.set(r, []);
    groups.get(r).push(it);
  }
  const html = [];
  for (const [room, its] of groups) {
    const d = its.filter(itemDone).length;
    html.push(`<div class="room-h">${esc(room)}<span>${d}/${its.length}</span></div>`);
    for (const it of its) html.push(itemHtml(it));
  }
  if (items.length && !shown.length) html.push('<p class="empty">表示する項目はありません。</p>');
  $('list').innerHTML = html.join('');
}

function frameHtml(it, f) {
  const k = akey(it.id, f);
  const a = state.actions.get(k);
  const fr = it.frames[f] || { photos: 0 };
  let cls = 'prev', img = '', badge = '';
  if (a && (a.action === 'replace' || a.action === 'add')) {
    cls = a.action; img = `<img src="${state.urls.get(k)}" alt="">`;
    badge = `<span class="badge">${a.action === 'replace' ? '入替' : '追加'}</span>`;
  } else if (a && a.action === 'delete') {
    cls = 'delete'; img = fr.thumb ? `<img src="${fr.thumb}" alt="">` : '';
    badge = '<span class="badge">削除</span>';
  } else if (fr.thumb) {
    img = `<img src="${fr.thumb}" alt="" loading="lazy">`;
  } else {
    img = '<span class="ph">＋ 写真なし</span>';
  }
  return `<button class="frame ${cls}" data-item="${esc(it.id)}" data-frame="${f}">${img}<span class="side">${SIDE_LABEL[f]}</span>${badge}</button>`;
}

function itemHtml(it) {
  const memo = state.memos.get(it.id) || '';
  if (isDeleted(it)) {
    return `<div class="item done deleted" data-id="${esc(it.id)}">
      <div class="item-h"><span class="no">No.${it.no ?? '-'}</span>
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
  return `<div class="item ${itemDone(it) ? 'done' : ''}" data-id="${esc(it.id)}">
    <div class="item-h"><span class="no">No.${it.no ?? '-'}</span>
      <span class="nm ${nameChanged ? 'chg' : ''}">${esc(curName(it) || '(名称なし)')}${old(nameChanged, it.name)}</span>
      <button class="edit-btn" data-item="${esc(it.id)}" aria-label="名称の変更・項目の削除">変更・削除</button></div>
    <div class="spot">採取箇所：<span class="${spotChanged ? 'chg' : ''}">${esc(curSpot(it) || '－')}</span>${old(spotChanged, it.spot)}</div>
    <div class="frames">${frameHtml(it, 0)}${frameHtml(it, 1)}</div>
    <input class="memo" data-item="${esc(it.id)}" placeholder="メモ（気づいたこと・新しい機械など）" value="${esc(memo)}">
  </div>`;
}

function rerenderItem(itemId) {
  const it = allItems().find(i => i.id === itemId);
  const el = document.querySelector(`.item[data-id="${CSS.escape(itemId)}"]`);
  if (it && el) el.outerHTML = itemHtml(it);
  render(); // 進捗・部屋カウントの更新 (一覧は同じ内容で描き直す)
}

// ---------------- 操作パネル ----------------
function openSheet(itemId, frame) {
  const it = allItems().find(i => i.id === itemId); if (!it) return;
  state.sheet = { item: it, frame };
  const fr = it.frames[frame] || { photos: 0 };
  const a = state.actions.get(akey(it.id, frame));
  $('sheetTitle').textContent = `No.${it.no ?? '-'} ${curName(it) || ''}（${curSpot(it) || '－'}）・${SIDE_LABEL[frame]}の写真`;
  $('prevBox').innerHTML = fr.thumb ? `<img src="${fr.thumb}" alt="">` : '写真なし';
  if (a?.blob) $('newBox').innerHTML = `<img src="${state.urls.get(akey(it.id, frame))}" alt="">`;
  else if (a?.action === 'delete') $('newBox').textContent = '削除する';
  else $('newBox').textContent = '（まだありません）';
  $('actCamera').textContent = fr.photos > 0 ? '📷 撮影して入れ替える' : '📷 撮影して追加する';
  $('actDelete').classList.toggle('hidden', !(fr.photos > 0) || a?.action === 'delete');
  $('actUndo').classList.toggle('hidden', !a);
  $('sheet').classList.remove('hidden');
}
function closeSheet() { $('sheet').classList.add('hidden'); state.sheet = null; }

// ---------------- 名称・採取箇所の変更 ----------------
function openEdit(itemId) {
  const it = allItems().find(i => i.id === itemId); if (!it) return;
  state.editing = it;
  const del = isDeleted(it);
  $('editTitle').textContent = del ? `No.${it.no ?? '-'} は削除する予定です` : `No.${it.no ?? '-'} の名称・採取箇所を変更`;
  $('editOldName').textContent = it.name || '－';
  $('editOldSpot').textContent = it.spot || '－';
  $('editName').value = curName(it);
  $('editSpot').value = curSpot(it);
  $('editFields').classList.toggle('hidden', del);
  $('editSave').classList.toggle('hidden', del);
  $('editReset').classList.toggle('hidden', del || !state.edits.has(it.id));
  $('itemDelete').classList.toggle('hidden', del);
  $('itemUndelete').classList.toggle('hidden', !del);
  $('editDlg').classList.remove('hidden');
}

async function deleteItem() {
  const it = state.editing; if (!it) return;
  const photos = (it.frames || []).reduce((s, f) => s + (f.photos || 0), 0);
  if (!confirm(`No.${it.no ?? '-'} ${it.name}（${it.spot || '－'}）を、写真${photos}枚と丸・矢印の印ごと削除します。\n` +
    'Excelではこの項目の欄が空欄になります。\n（反映するまでは「取り消す」で元に戻せます）')) return;
  // この項目の写真の指示は不要になるので消す
  for (const f of [0, 1]) if (state.actions.has(akey(it.id, f))) await clearAction(it, f);
  const key = `${state.book}|${it.id}`;
  await idb.put('edits', { key, book: state.book, itemId: it.id, name: it.name, spot: it.spot, deleted: true });
  state.edits.set(it.id, { name: it.name, spot: it.spot, deleted: true });
  await touch(state.book);
  closeEdit(); render();
  toast(`No.${it.no ?? '-'} を削除する予定にしました`);
}
async function undeleteItem() {
  const it = state.editing; if (!it) return;
  await idb.del('edits', `${state.book}|${it.id}`); state.edits.delete(it.id);
  await touch(state.book);
  closeEdit(); render();
  toast(`No.${it.no ?? '-'} の削除を取り消しました`);
}
function closeEdit() { $('editDlg').classList.add('hidden'); state.editing = null; }

async function saveEdit() {
  const it = state.editing; if (!it) return;
  const name = $('editName').value.trim(), spot = $('editSpot').value.trim();
  if (!name) { alert('機械名称を入力してください'); return; }
  const key = `${state.book}|${it.id}`;
  if (name === it.name && spot === it.spot) {
    await idb.del('edits', key); state.edits.delete(it.id);
  } else {
    await idb.put('edits', { key, book: state.book, itemId: it.id, name, spot });
    state.edits.set(it.id, { name, spot });
  }
  await touch(state.book);
  closeEdit(); render();
  toast(`No.${it.no ?? '-'} の名称・採取箇所を保存しました`);
}
async function resetEdit() {
  const it = state.editing; if (!it) return;
  await idb.del('edits', `${state.book}|${it.id}`); state.edits.delete(it.id);
  await touch(state.book);
  closeEdit(); render();
  toast('名称・採取箇所を元に戻しました');
}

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
    toast(`No.${item.no ?? '-'} ${SIDE_LABEL[frame]}：${action === 'replace' ? '入れ替え' : '追加'}を保存しました`);
  } catch (e) {
    alert('保存できませんでした：' + e.message);
  } finally { busy(false); }
}

// ---------------- 読み込み ----------------
async function importList(file) {
  busy(true, '撮影リストを読み込み中…');
  try {
    const list = JSON.parse(await file.text());
    if (list.kind !== 'photo-list' || !list.book || !Array.isArray(list.sheets)) throw new Error('撮影リストのファイルではありません');
    const existed = state.lists.some(l => l.book === list.book);
    await idb.put('lists', { book: list.book, list, importedAt: new Date().toISOString() });
    // 新しいリストに無い項目の指示は残さない
    const ids = new Set(list.sheets.flatMap(s => s.items.map(i => i.id)));
    for (const a of await idb.byBook('actions', list.book)) if (!ids.has(a.itemId)) await idb.del('actions', a.key);
    for (const ed of await idb.byBook('edits', list.book)) if (!ids.has(ed.itemId)) await idb.del('edits', ed.key);
    localStorage.setItem('currentBook', list.book);
    if (navigator.storage?.persist) { try { await navigator.storage.persist(); } catch { } }
    await loadAll();
    toast(existed ? '撮影リストを更新しました（撮影済みの写真はそのまま）' : '撮影リストを読み込みました');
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
  const items = allItems();
  const byId = new Map(items.map(i => [i.id, i]));
  const files = [];
  const actions = [];
  const used = new Set();
  for (const a of state.actions.values()) {
    const it = byId.get(a.itemId); if (!it || isDeleted(it)) continue;
    let file = null;
    if (a.blob) {
      let base = `${it.sheet}_No${String(it.no ?? 0).padStart(2, '0')}_${SIDE_LABEL[a.frame]}_${safeName(curName(it))}_${safeName(curSpot(it))}`;
      let name = `${base}.jpg`, n = 2;
      while (used.has(name)) name = `${base}_${n++}.jpg`;
      used.add(name);
      file = `写真/${name}`;
      files.push({ name: file, data: a.blob, date: new Date(a.takenAt) });
    }
    actions.push({
      itemId: it.id, sheet: it.sheet, row: it.row, col: it.col, no: it.no,
      room: it.room, name: it.name, spot: it.spot,
      frame: a.frame, side: SIDE_LABEL[a.frame], action: a.action, file, takenAt: a.takenAt,
    });
  }
  actions.sort((x, y) => (x.no ?? 9999) - (y.no ?? 9999) || x.frame - y.frame);
  const memos = items.filter(i => (state.memos.get(i.id) || '').trim())
    .map(i => ({ itemId: i.id, sheet: i.sheet, no: i.no, room: i.room, name: i.name, spot: i.spot, memo: state.memos.get(i.id).trim() }));
  // 名称・採取箇所の変更 (name/spot は撮影リスト作成時の値。反映時の照合に使う)
  const edits = items.filter(i => state.edits.has(i.id) && !isDeleted(i)).map(i => ({
    itemId: i.id, sheet: i.sheet, row: i.row, col: i.col, no: i.no, room: i.room,
    name: i.name, spot: i.spot, newName: curName(i), newSpot: curSpot(i),
  }));
  // 項目ごとの削除
  const deletes = items.filter(isDeleted).map(i => ({
    itemId: i.id, sheet: i.sheet, row: i.row, col: i.col, no: i.no, room: i.room,
    name: i.name, spot: i.spot,
  }));
  const result = {
    kind: 'photo-results', version: 3,
    book: list.book, listExportedAt: list.exportedAt,
    exportedAt: new Date().toISOString(), actions, edits, deletes, memos,
  };
  files.unshift({ name: '撮影結果.json', data: JSON.stringify(result, null, 2) });
  const zip = await makeZip(files);
  const fname = `撮影結果_${safeName(shortBook(list.book))}_${stamp()}.zip`;
  return { zip, fname, count: actions.length + edits.length + deletes.length, memoCount: memos.length };
}

async function markExported() {
  const m = await getMeta(state.book); m.exportedAt = Date.now(); await idb.put('meta', m);
}

async function doExport(share) {
  if (!state.book) return;
  if (state.actions.size === 0 && state.edits.size === 0 && !confirm('撮影や削除の指示がまだありません。メモだけを書き出しますか？')) return;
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
  $('roomChips').onclick = e => { const b = e.target.closest('.chip'); if (!b) return; state.room = b.dataset.room; render(); window.scrollTo(0, 0); };
  $('list').onclick = e => {
    const eb = e.target.closest('.edit-btn'); if (eb) { openEdit(eb.dataset.item); return; }
    const b = e.target.closest('.frame'); if (b) openSheet(b.dataset.item, +b.dataset.frame);
  };
  $('actEdit').onclick = () => { const id = state.sheet.item.id; closeSheet(); openEdit(id); };
  $('editSave').onclick = saveEdit;
  $('editReset').onclick = resetEdit;
  $('itemDelete').onclick = deleteItem;
  $('itemUndelete').onclick = undeleteItem;
  $('editClose').onclick = closeEdit;
  $('editDlg').onclick = e => { if (e.target.id === 'editDlg') closeEdit(); };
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
    toast(`No.${item.no ?? '-'} ${SIDE_LABEL[frame]}：削除を保存しました`);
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
    if (!confirm(`「${shortBook(state.book)}」の撮影写真・指示・メモをすべて消去します。元に戻せません。${warn}`)) return;
    await idb.delBook('actions', state.book); await idb.delBook('memos', state.book); await idb.delBook('edits', state.book);
    await idb.put('meta', { key: state.book, changedAt: 0, exportedAt: 0 });
    await loadBook(); toast('消去しました');
  };
  $('removeBookBtn').onclick = async () => {
    $('menu').classList.add('hidden');
    if (!state.book) return;
    if (!confirm(`「${shortBook(state.book)}」を撮影リストから外します。撮影写真・指示も消えます。元に戻せません。`)) return;
    await idb.delBook('actions', state.book); await idb.delBook('memos', state.book); await idb.delBook('edits', state.book);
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
