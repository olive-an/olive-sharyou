/**
 * おりーぶ庵 車両管理表 ⇄ AI-OS 連携（Apps Script）
 *
 * ■ 貼り方（1回だけ）
 *   1) Googleドライブの「車両管理表」（スプレッドシート）を開く
 *   2) 拡張機能 → Apps Script → 中身をすべて消して、このファイルを貼る
 *   3) 下の AIOS_KEY の 'ここに合言葉' を、決めた合言葉に書きかえて保存（💾）
 *   4) デプロイ → 新しいデプロイ → 種類「ウェブアプリ」
 *        次のユーザーとして実行：自分
 *        アクセスできるユーザー：全員
 *      →「デプロイ」→ 許可の画面が出たら、ご自分のアカウントで許可
 *   5) 表示された「ウェブアプリのURL」（…/exec）と合言葉を、
 *      AI-OSの「車両」→「⚙ 連携」に入れて「つなぐ」
 *
 * ■ 新しくするとき（このファイルが新しくなったら）
 *   1) いまの AIOS_KEY の '……' の中身（合言葉）を、メモしておく
 *   2) コード.gs の中身をすべて消して、新しいファイルを貼る → AIOS_KEY の 'ここに合言葉' を、メモした合言葉にもどす → 保存
 *   3) 上の関数の選択で「aiosPhotoSetup」を選んで ▶実行 → 許可の画面が出たら許可（写真をGoogleドライブに入れるため）
 *   4) デプロイ → デプロイを管理 → ✏️（編集）→ バージョン「新バージョン」→ デプロイ
 *      （URLは変わりません。車両アプリやスマホの設定はそのまま使えます）
 *
 * ■ 守っていること（おりーぶ庵の様式ルール）
 *   ・値だけを読み書きします。書式・罫線・色・列幅・数式・入力規則・印刷設定には触れません
 *   ・行の追加・削除はしません。新しい記録は表の空いている行に書き、削除は値だけを消します
 *   ・数式の入っている列（例：車検まで残日数・走行距離）には書き込みません
 *   ・合言葉が合わないときは、何も読み書きしません
 *   ・車の写真は、車両管理表と同じフォルダーの「車両写真」フォルダーに保存します（写真の一覧.json で車ごとに管理）
 *     写真を消したときは、Googleドライブの「ゴミ箱」に入れるだけです（30日間はもどせます）
 */
const AIOS_KEY = 'ここに合言葉';
const AIOS_SHEETS = { cars: '車両台帳', logs: '使用記録', repairs: '点検・修理記録' };
// 売却・リース満了・契約終了した車を移すシート（見出しの行なし。1列目が「売却済」などの区分、2列目からは車両台帳と同じ並び）
const AIOS_ENDED = '売却済車両';

function doPost(e) {
  try {
    const q = JSON.parse((e && e.postData && e.postData.contents) || '{}');
    if (!AIOS_KEY || AIOS_KEY === 'ここに合言葉' || q.key !== AIOS_KEY) return out_({ ok: false, err: '合言葉が違います' });
    if (q.op === 'get') {
      return out_({ ok: true, cars: read_('cars'), logs: read_('logs'), repairs: read_('repairs'), ended: readEnded_(), photos: readPhotosSafe_(), at: new Date().toISOString() });
    }
    if (q.op === 'photoGet') return out_(Object.assign({ ok: true }, photoGet_(q)));
    const extra = { retire: retire_, photoPut: photoPut_, photoSet: photoSet_ }[q.op];
    if (extra) {
      const lk = LockService.getScriptLock();
      lk.waitLock(20000);
      try { return out_(Object.assign({ ok: true }, extra(q))); } finally { lk.releaseLock(); }
    }
    if (q.op !== 'save' && q.op !== 'del') return out_({ ok: false, err: '不明な操作です' });
    if (!AIOS_SHEETS[q.sheet]) return out_({ ok: false, err: '不明なシートです' });
    const lock = LockService.getScriptLock();
    lock.waitLock(20000);
    try {
      return out_(Object.assign({ ok: true }, q.op === 'save' ? save_(q) : del_(q)));
    } finally {
      lock.releaseLock();
    }
  } catch (err) {
    return out_({ ok: false, err: String((err && err.message) || err) });
  }
}
function doGet() { return out_({ ok: false, err: 'AI-OSから使います' }); }

function out_(o) {
  return ContentService.createTextOutput(JSON.stringify(o)).setMimeType(ContentService.MimeType.JSON);
}
// 見出しの比べ方（空白・改行・かっこを無視）※AI-OS側と同じ
function nz_(s) { return String(s == null ? '' : s).replace(/[\s　\n]/g, '').replace(/[（）()]/g, ''); }

function sheet_(k) {
  const sh = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(AIOS_SHEETS[k]);
  if (!sh) throw new Error('シート「' + AIOS_SHEETS[k] + '」が見つかりません');
  return sh;
}
// 見出しの行（「車種名」か「日付」がある行）を上から15行で探す
function head_(sh) {
  const n = Math.min(15, sh.getMaxRows()), w0 = sh.getLastColumn();
  const v = sh.getRange(1, 1, n, w0).getDisplayValues();
  for (let r = 0; r < n; r++) {
    const row = v[r].map(nz_);
    if (row.indexOf('車種名') >= 0 || row.indexOf('日付') >= 0) {
      let w = row.length;
      while (w > 0 && !row[w - 1]) w--;
      const labels = v[r].slice(0, w).map(function (x) { return String(x).replace(/\n/g, ''); });
      return { row: r + 1, heads: row.slice(0, w), labels: labels };
    }
  }
  throw new Error('シート「' + sh.getName() + '」の見出しの行が見つかりません');
}
function body_(sh, h) {
  const n = sh.getMaxRows() - h.row;
  return n > 0 ? sh.getRange(h.row + 1, 1, n, h.heads.length) : null;
}
function formulaCols_(h, f) { return h.heads.map(function (_, c) { return f.some(function (r) { return !!r[c]; }); }); }

function read_(k) {
  const sh = sheet_(k), h = head_(sh), rg = body_(sh, h);
  if (!rg) return { heads: h.heads, labels: h.labels, formula: h.heads.map(function () { return false; }), rows: [] };
  const v = rg.getDisplayValues(), f = rg.getFormulas(), formula = formulaCols_(h, f);
  const rows = [];
  v.forEach(function (r, i) {
    if (r.some(function (x, c) { return x !== '' && !formula[c] && h.heads[c]; })) rows.push({ row: h.row + 1 + i, v: r });
  });
  return { heads: h.heads, labels: h.labels, formula: formula, rows: rows };
}
// AI-OSから来た値をセルの値に（日付は日付、数字は数字。頭に0がつく番号は文字のまま）
function cell_(x) {
  if (x == null) return '';
  const s = String(x).trim();
  const m = s.match(/^(\d{4})-(\d{2})-(\d{2})$/);
  if (m) return new Date(+m[1], +m[2] - 1, +m[3]);
  if (/^-?\d+(\.\d+)?$/.test(s) && !/^-?0\d/.test(s)) return Number(s);
  if (/^-?\d{1,3}(,\d{3})+(\.\d+)?$/.test(s)) return Number(s.replace(/,/g, ''));
  return s;
}
function check_(sh, h, row, chk) {
  if (!chk) return;
  const c = h.heads.indexOf(nz_(chk.col));
  if (c < 0) return;
  const now = sh.getRange(row, c + 1).getDisplayValue();
  if (now !== String(chk.val == null ? '' : chk.val)) throw new Error('スプレッドシートの内容が変わっています。読み直してから、もう一度お試しください');
}
function save_(q) {
  const sh = sheet_(q.sheet), h = head_(sh), width = h.heads.length;
  let row = q.row | 0;
  if (row) {
    if (row <= h.row || row > sh.getMaxRows()) throw new Error('行が見つかりません');
    check_(sh, h, row, q.check);
  } else {
    const rg = body_(sh, h);
    if (!rg) throw new Error('表に空いている行がありません（様式の行を増やしてください）');
    const v = rg.getDisplayValues(), formula = formulaCols_(h, rg.getFormulas());
    const i = v.findIndex(function (r) { return r.every(function (x, c) { return x === '' || formula[c] || !h.heads[c]; }); });
    if (i < 0) throw new Error('表に空いている行がありません（様式の行を増やしてください）');
    row = h.row + 1 + i;
  }
  const fs = sh.getRange(row, 1, 1, width).getFormulas()[0];
  const data = q.data || {};
  let n = 0;
  h.heads.forEach(function (hd, c) {
    if (!hd || fs[c] || !Object.prototype.hasOwnProperty.call(data, hd)) return;
    sh.getRange(row, c + 1).setValue(cell_(data[hd]));
    n++;
  });
  return { row: row, n: n };
}
function del_(q) {
  const sh = sheet_(q.sheet), h = head_(sh), row = q.row | 0;
  if (!row || row <= h.row || row > sh.getMaxRows()) throw new Error('行が見つかりません');
  check_(sh, h, row, q.check);
  const fs = sh.getRange(row, 1, 1, h.heads.length).getFormulas()[0];
  h.heads.forEach(function (hd, c) { if (hd && !fs[c]) sh.getRange(row, c + 1).clearContent(); });
  return { row: row };
}

/* ---- 売却・リース満了・契約終了：車両台帳の行を「売却済車両」シートへ移す ----
   ・移す先は、売却済車両シートの上から最初の空いている行（行は増やしません）
   ・1列目に区分（売却済・リース満了 など）、2列目から車両台帳と同じ並びで値だけを書きます
   ・数式の列（車検まで残日数など）は写しません。書いたあと、車両台帳の行は値だけを消します */
function endedSheet_() { return SpreadsheetApp.getActiveSpreadsheet().getSheetByName(AIOS_ENDED); }
function readEnded_() {
  const es = endedSheet_();
  if (!es) return null;
  const n = es.getLastRow(), w = es.getLastColumn();
  if (n < 1 || w < 1) return { rows: [] };
  const v = es.getRange(1, 1, n, w).getDisplayValues(), rows = [];
  v.forEach(function (r, i) { if (r.some(function (x) { return x !== ''; })) rows.push({ row: i + 1, v: r }); });
  return { rows: rows };
}
function retire_(q) {
  const reason = String(q.reason || '').trim().slice(0, 20);
  if (!reason) throw new Error('区分（売却済・リース満了など）を選んでください');
  const sh = sheet_('cars'), h = head_(sh), row = q.row | 0, width = h.heads.length;
  if (!row || row <= h.row || row > sh.getMaxRows()) throw new Error('行が見つかりません');
  check_(sh, h, row, q.check);
  const es = endedSheet_();
  if (!es) throw new Error('シート「' + AIOS_ENDED + '」が見つかりません');
  const src = sh.getRange(row, 1, 1, width), vals = src.getValues()[0], fs = src.getFormulas()[0];
  if (!vals.some(function (x, c) { return x !== '' && !fs[c]; })) throw new Error('この行は空です。読み直してください');
  const out = [reason].concat(vals.map(function (x, c) { return fs[c] ? '' : x; }));
  // 売却済車両シートの、最初の空いている行（数式のセルはあっても可）
  const max = es.getMaxRows(), all = es.getRange(1, 1, max, out.length);
  const dv = all.getDisplayValues(), ef = all.getFormulas();
  const i = dv.findIndex(function (r, ri) { return r.every(function (x, c) { return x === '' || ef[ri][c]; }); });
  if (i < 0) throw new Error('「' + AIOS_ENDED + '」シートに空いている行がありません');
  out.forEach(function (x, c) { if (!ef[i][c] && x !== '') es.getRange(i + 1, c + 1).setValue(x); });
  // 車両台帳の行は、値だけ消す（書式・数式・行はそのまま）
  h.heads.forEach(function (hd, c) { if (!fs[c]) sh.getRange(row, c + 1).clearContent(); });
  return { row: row, to: i + 1 };
}

/* ---- 車の写真：Googleドライブの「車両写真」フォルダー ----
   ・車両管理表と同じフォルダーに「車両写真」フォルダーを作り、そこに写真（JPEG）を入れます
   ・どの写真がどの車か・並び順は「写真の一覧.json」に書きます（車のキーは車両アプリの内部番号）
   ・読み出せるのは、このフォルダーの中の写真だけです */
const AIOS_PHOTO_FOLDER = '車両写真';
const AIOS_PHOTO_INDEX = '写真の一覧.json';
function photoFolder_(create) {
  const props = PropertiesService.getScriptProperties(), id = props.getProperty('AIOS_PHOTO_FOLDER_ID');
  if (id) { try { const f = DriveApp.getFolderById(id); if (!f.isTrashed()) return f; } catch (e) { } }
  if (!create) return null;
  let parent = DriveApp.getRootFolder();
  try { const ps = DriveApp.getFileById(SpreadsheetApp.getActiveSpreadsheet().getId()).getParents(); if (ps.hasNext()) parent = ps.next(); } catch (e) { }
  const it = parent.getFoldersByName(AIOS_PHOTO_FOLDER);
  const f = it.hasNext() ? it.next() : parent.createFolder(AIOS_PHOTO_FOLDER);
  props.setProperty('AIOS_PHOTO_FOLDER_ID', f.getId());
  return f;
}
// 最初に1回だけ、Apps Scriptの画面で ▶実行 します（Googleドライブを使う許可と、「車両写真」フォルダー作り）
function aiosPhotoSetup() {
  const f = photoFolder_(true);
  if (!photoIndexFile_(f)) photoIndexSave_(f, { cars: {} });
  Logger.log('「車両写真」フォルダーの準備ができました：' + f.getUrl());
  return f.getUrl();
}
function photoIndexFile_(folder) { const it = folder.getFilesByName(AIOS_PHOTO_INDEX); return it.hasNext() ? it.next() : null; }
function photoIndex_(folder) {
  const f = photoIndexFile_(folder);
  if (!f) return { cars: {} };
  try { const o = JSON.parse(f.getBlob().getDataAsString()); return (o && o.cars) ? o : { cars: {} }; } catch (e) { return { cars: {} }; }
}
function photoIndexSave_(folder, idx) {
  const s = JSON.stringify(idx), f = photoIndexFile_(folder);
  if (f) f.setContent(s); else folder.createFile(AIOS_PHOTO_INDEX, s, 'application/json');
}
function readPhotosSafe_() { try { const f = photoFolder_(false); return f ? photoIndex_(f).cars : {}; } catch (e) { return null; } }
function photoKey_(x) { const k = String(x || '').trim(); if (!k || k.length > 60) throw new Error('車がわかりません'); return k; }
function photoPut_(q) {
  const car = photoKey_(q.car), slot = String(q.slot || 'その他').slice(0, 20);
  if (!q.data) throw new Error('写真がありません');
  const folder = photoFolder_(true);
  const stamp = Utilities.formatDate(new Date(), Session.getScriptTimeZone() || 'Asia/Tokyo', 'yyyyMMdd_HHmmss');
  const name = (String(q.name || '車').replace(/[\\/:*?"<>|]/g, '').slice(0, 30) + '_' + slot + '_' + stamp + '.jpg').replace(/\s+/g, ' ');
  const file = folder.createFile(Utilities.newBlob(Utilities.base64Decode(q.data), 'image/jpeg', name));
  const idx = photoIndex_(folder);
  (idx.cars[car] = idx.cars[car] || []).push({ f: file.getId(), slot: slot, at: String(q.at || new Date().toISOString()) });
  photoIndexSave_(folder, idx);
  return { f: file.getId() };
}
// 車の写真の並び順を決める。一覧から外れた写真はゴミ箱へ（30日間はもどせます）
function photoSet_(q) {
  const car = photoKey_(q.car), folder = photoFolder_(true), idx = photoIndex_(folder);
  const old = idx.cars[car] || [], byId = {};
  old.forEach(function (x) { byId[x.f] = x; });
  const next = [];
  (q.list || []).forEach(function (x) { const o = byId[x && x.f]; if (o && next.indexOf(o) < 0) next.push(o); });
  old.forEach(function (o) { if (next.indexOf(o) < 0) { try { DriveApp.getFileById(o.f).setTrashed(true); } catch (e) { } } });
  if (next.length) idx.cars[car] = next; else delete idx.cars[car];
  photoIndexSave_(folder, idx);
  return { n: next.length };
}
function photoGet_(q) {
  const folder = photoFolder_(false);
  if (!folder) throw new Error('写真のフォルダーがありません');
  const file = DriveApp.getFileById(String(q.f || ''));
  let inside = false;
  const ps = file.getParents();
  while (ps.hasNext()) { if (ps.next().getId() === folder.getId()) inside = true; }
  if (!inside || file.isTrashed()) throw new Error('写真が見つかりません');
  return { data: Utilities.base64Encode(file.getBlob().getBytes()) };
}
