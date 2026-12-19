// ===== 福岡おすすめスポットMAP：保存係（Googleスプレッドシート用） =====
// このプログラムは、アプリから届いた「一覧ちょうだい」「スポット追加」「コメント追加」「知りたい掲示板」を
// 受け取って、スプレッドシートに読み書きします。合言葉が合わない人には何も返しません。

const SHEET_SPOTS = 'スポット';
const SHEET_COMMENTS = 'コメント';
const SHEET_CONFIG = '設定';
const SHEET_ASKS = '知りたい';
const SHEET_REPLIES = '返信';
const PLACEHOLDER = 'ここに合言葉を書く';
// 「知りたい」掲示板と返信の見出し。時刻は新着の判定に使うので、数字（1970年からのミリ秒）で入れる
const ASK_HEADER = ['id', 'ニックネーム', '本文', '時刻', '解決', '削除'];
const REPLY_HEADER = ['id', '知りたいid', 'ニックネーム', '本文', 'スポットid', '時刻', '削除'];

// 最初に1回だけ実行する：必要なシート（表）を3つ作る
function setup() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  makeSheet(ss, SHEET_SPOTS, ['id', '名前', 'ジャンル', '予算', '緯度', '経度', 'Googleマップ', 'おすすめした人', 'ひとこと', '登録日', '削除', 'エリア']);
  makeSheet(ss, SHEET_COMMENTS, ['スポットid', 'ニックネーム', 'コメント', '日付', 'id', '削除', '写真', '時刻']);
  makeSheet(ss, SHEET_ASKS, ASK_HEADER);
  makeSheet(ss, SHEET_REPLIES, REPLY_HEADER);
  const config = makeSheet(ss, SHEET_CONFIG, ['合言葉', PLACEHOLDER]);
  config.getRange('A2').setValue('↑ B1のマスに合言葉を書いてください。変えたいときもここを書き換えるだけです。');
}

function makeSheet(ss, name, header) {
  let sheet = ss.getSheetByName(name);
  if (!sheet) {
    sheet = ss.insertSheet(name);
    sheet.appendRow(header);
    sheet.setFrozenRows(name === SHEET_CONFIG ? 0 : 1);
  }
  return sheet;
}

// ブラウザでURLを開いたときの動作確認用
function doGet() {
  return ContentService.createTextOutput('福岡おすすめスポットMAPの保存係は動いています。');
}

// アプリからの通信はすべてここに届く
function doPost(e) {
  let out;
  try {
    out = handle(JSON.parse(e.postData.contents));
  } catch (err) {
    out = { ok: false, error: String(err.message || err) };
  }
  return ContentService.createTextOutput(JSON.stringify(out)).setMimeType(ContentService.MimeType.JSON);
}

function handle(req) {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const pass = String(ss.getSheetByName(SHEET_CONFIG).getRange('B1').getValue()).trim();
  if (!pass || pass === PLACEHOLDER) throw new Error('setup');
  if (String(req.pass || '').trim() !== pass) throw new Error('pass');

  ensureColumns(ss);
  let newId = '';
  if (req.action === 'addSpot') newId = addSpot(ss, req);
  else if (req.action === 'addComment') addComment(ss, req);
  else if (req.action === 'deleteSpot') hide(ss, SHEET_SPOTS, 1, 11, req);
  else if (req.action === 'deleteComment') hide(ss, SHEET_COMMENTS, 5, 6, req);
  else if (req.action === 'photo') return getPhoto(ss, req);   // 写真1枚だけ返す（一覧は返さない）
  else if (req.action === 'addAsk') addAsk(ss, req);
  else if (req.action === 'addReply') addReply(ss, req);
  else if (req.action === 'resolveAsk') resolveAsk(ss, req);
  else if (req.action === 'deleteAsk') hide(ss, SHEET_ASKS, 1, 6, req);
  else if (req.action === 'deleteReply') hide(ss, SHEET_REPLIES, 1, 7, req);
  else if (req.action === 'editSpot') editSpot(ss, req);
  else if (req.action === 'editComment') editComment(ss, req);
  else if (req.action === 'editAsk') editAsk(ss, req);
  else if (req.action === 'editReply') editReply(ss, req);
  else if (req.action !== 'list') throw new Error('unknown action');
  if (req.action === 'list' || req.action === 'addSpot') fillAreas(ss);
  return { ok: true, id: newId, spots: listSpots(ss), asks: listAsks(ss) };
}

function addSpot(ss, req) {
  const name = clean(req.name, 40), by = clean(req.by, 20), hitokoto = clean(req.hitokoto, 100);
  const genre = clean(req.genre, 20), budget = clean(req.budget, 20);
  if (!name || !by || !hitokoto || !genre || !budget) throw new Error('入力が足りません');
  const lat = Number(req.lat), lng = Number(req.lng);
  const hasPos = req.lat !== null && req.lat !== '' && isFinite(lat) && isFinite(lng) && Math.abs(lat) <= 90 && Math.abs(lng) <= 180;
  const gmap = /^https:\/\//.test(String(req.gmap || '')) ? String(req.gmap).slice(0, 300) : '';
  if (!hasPos && !gmap) throw new Error('場所がありません');
  const id = Utilities.getUuid();
  withLock(() => ss.getSheetByName(SHEET_SPOTS).appendRow(
    [id, name, genre, budget, hasPos ? lat : '', hasPos ? lng : '', gmap, by, hitokoto, today()]));
  return id;
}

function addComment(ss, req) {
  const spotId = clean(req.spotId, 60), by = clean(req.by, 20), text = clean(req.text, 100);
  if (!spotId || !by || (!text && !req.photo)) throw new Error('入力が足りません');
  const id = Utilities.getUuid();
  const photoId = req.photo ? savePhoto(req.photo, id) : '';
  withLock(() => ss.getSheetByName(SHEET_COMMENTS).appendRow([spotId, by, text, today(), id, '', photoId, Date.now()]));
}

// ----- 「知りたい」掲示板 -----
function addAsk(ss, req) {
  const by = clean(req.by, 20), text = clean(req.text, 200);
  if (!by || !text) throw new Error('入力が足りません');
  withLock(() => ss.getSheetByName(SHEET_ASKS).appendRow([Utilities.getUuid(), by, text, Date.now(), '', '']));
}
function addReply(ss, req) {
  const askId = clean(req.askId, 60), by = clean(req.by, 20), text = clean(req.text, 200), spotId = clean(req.spotId, 60);
  if (!askId || !by || (!text && !spotId)) throw new Error('入力が足りません');
  withLock(() => ss.getSheetByName(SHEET_REPLIES).appendRow([Utilities.getUuid(), askId, by, text, spotId, Date.now(), '']));
}
// 「解決！」は投稿した人（同じニックネーム）だけが押せる。もう一度押すと解決を取り消す
function resolveAsk(ss, req) {
  const id = String(req.id || ''), by = clean(req.by, 20);
  withLock(() => {
    const sheet = ss.getSheetByName(SHEET_ASKS);
    const v = sheet.getDataRange().getValues();
    for (let i = 1; i < v.length; i++) {
      if (str(v[i][0]) !== id) continue;
      if (str(v[i][1]) !== by) throw new Error('解決にできるのは投稿した人だけです');
      sheet.getRange(i + 1, 5).setValue(str(v[i][4]) ? '' : today());
      return;
    }
  });
}
function listAsks(ss) {
  const replies = {};
  rows(ss, SHEET_REPLIES).filter(r => str(r[0]) && !str(r[6] || '')).forEach(r => {
    const askId = str(r[1]);
    (replies[askId] = replies[askId] || []).push({ id: str(r[0]), by: str(r[2]), text: str(r[3]), spotId: str(r[4]), ts: Number(r[5]) || 0 });
  });
  return rows(ss, SHEET_ASKS).filter(r => str(r[0]) && !str(r[5] || '')).map(r => ({
    id: str(r[0]), by: str(r[1]), text: str(r[2]), ts: Number(r[3]) || 0, solved: !!str(r[4]),
    replies: replies[str(r[0])] || [],
  })).reverse(); // 新しい順
}

// ----- 編集（書いた本人＝同じニックネームの人だけ） -----
// sheetName の表から id の行を探し、本人か確かめてから change(行の値) が返す {列番号: 新しい値} を書き込む
function editRow(ss, sheetName, idCol, byCol, delCol, req, change) {
  const id = String(req.id || '').trim(), by = clean(req.by, 20);
  if (!id || !by) throw new Error('入力が足りません');
  withLock(() => {
    const sheet = ss.getSheetByName(sheetName);
    const v = sheet.getDataRange().getValues();
    for (let i = 1; i < v.length; i++) {
      if (str(v[i][idCol - 1]) !== id || str(v[i][delCol - 1] || '')) continue;
      if (str(v[i][byCol - 1]) !== by) throw new Error('編集できるのは書いた人だけです');
      const upd = change(v[i]);
      Object.keys(upd).forEach(col => sheet.getRange(i + 1, Number(col)).setValue(upd[col]));
      return;
    }
    throw new Error('見つかりません');
  });
}
function editSpot(ss, req) {
  const name = clean(req.name, 40), hitokoto = clean(req.hitokoto, 100), genre = clean(req.genre, 20), budget = clean(req.budget, 20);
  if (!name || !hitokoto || !genre || !budget) throw new Error('入力が足りません');
  const gmap = /^https:\/\//.test(String(req.gmap || '')) ? String(req.gmap).slice(0, 300) : '';
  editRow(ss, SHEET_SPOTS, 1, 8, 11, req, r => {
    if (r[4] === '' && !gmap) throw new Error('場所がありません');   // ピンがないスポットは、リンクを消せない
    return { 2: name, 3: genre, 4: budget, 7: gmap, 9: hitokoto };
  });
}
function editComment(ss, req) {
  const text = clean(req.text, 100);
  editRow(ss, SHEET_COMMENTS, 5, 2, 6, req, r => {
    if (!text && !str(r[6] || '')) throw new Error('入力が足りません');   // 写真もないのに文章を空にはできない
    return { 3: text };
  });
}
function editAsk(ss, req) {
  const text = clean(req.text, 200);
  if (!text) throw new Error('入力が足りません');
  editRow(ss, SHEET_ASKS, 1, 2, 6, req, () => ({ 3: text }));
}
function editReply(ss, req) {
  const text = clean(req.text, 200);
  editRow(ss, SHEET_REPLIES, 1, 3, 7, req, r => {
    if (!text && !str(r[4])) throw new Error('入力が足りません');
    return { 4: text };
  });
}

// ----- 写真 -----
// 写真はあなたのGoogleドライブの「福岡スポットMAP写真」フォルダに保存する（共有はしない）。
// アプリには、合言葉が合う人にだけ、保存係を通して渡す。
const PHOTO_FOLDER = '福岡スポットMAP写真';
const PHOTO_MAX_BYTES = 1500000; // 1枚1.5MBまで（アプリ側で小さくしてから送るので普通は200KBほど）

function photoFolder() {
  const props = PropertiesService.getScriptProperties();
  const saved = props.getProperty('photoFolderId');
  if (saved) { try { return DriveApp.getFolderById(saved); } catch (e) { /* 消されていたら作り直す */ } }
  const folder = DriveApp.createFolder(PHOTO_FOLDER);
  props.setProperty('photoFolderId', folder.getId());
  return folder;
}
function savePhoto(base64, commentId) {
  const bytes = Utilities.base64Decode(String(base64));
  if (bytes.length > PHOTO_MAX_BYTES) throw new Error('写真が大きすぎます');
  if ((bytes[0] & 0xff) !== 0xff || (bytes[1] & 0xff) !== 0xd8) throw new Error('写真の形式が違います'); // JPEGだけ受け付ける
  return photoFolder().createFile(Utilities.newBlob(bytes, 'image/jpeg', today() + '_' + commentId + '.jpg')).getId();
}
// 表に載っている（削除されていない）コメントの写真だけ返す。ドライブの他のファイルは決して返さない
function getPhoto(ss, req) {
  const want = String(req.photoId || '');
  const found = want && rows(ss, SHEET_COMMENTS).some(r => str(r[6] || '') === want && !str(r[5] || ''));
  if (!found) throw new Error('写真が見つかりません');
  const blob = DriveApp.getFileById(want).getBlob();
  return { ok: true, data: Utilities.base64Encode(blob.getBytes()), type: 'image/jpeg' };
}

// 削除は「非表示」にするだけ。「削除」の列に日付と名前が入る。
// 元に戻したいときは、スプレッドシートでその行の「削除」のマスを空にする。
function hide(ss, sheetName, idCol, delCol, req) {
  const id = String(req.id || '').trim();
  const by = clean(req.by, 20) || '（名前なし）';
  if (!id) throw new Error('入力が足りません');
  withLock(() => {
    const sheet = ss.getSheetByName(sheetName);
    const ids = sheet.getRange(1, idCol, sheet.getLastRow(), 1).getValues();
    for (let i = 1; i < ids.length; i++) {
      if (str(ids[i][0]) === id) { sheet.getRange(i + 1, delCol).setValue(today() + ' ' + by + 'が削除'); return; }
    }
  });
}

// 削除機能を足す前に作った表にも、必要な列（見出しとコメントのid）を足す
function ensureColumns(ss) {
  const spots = ss.getSheetByName(SHEET_SPOTS), comments = ss.getSheetByName(SHEET_COMMENTS);
  if (!ss.getSheetByName(SHEET_ASKS) || !ss.getSheetByName(SHEET_REPLIES)) withLock(() => {
    makeSheet(ss, SHEET_ASKS, ASK_HEADER);
    makeSheet(ss, SHEET_REPLIES, REPLY_HEADER);
  });
  if (spots.getRange(1, 11).getValue() !== '' && spots.getRange(1, 12).getValue() !== '' && comments.getRange(1, 5).getValue() !== '' && comments.getRange(1, 8).getValue() !== '') {
    const last = comments.getLastRow();
    if (last < 2 || comments.getRange(2, 5, last - 1, 1).getValues().every(r => r[0] !== '')) return;
  }
  withLock(() => {
    if (spots.getRange(1, 11).getValue() === '') spots.getRange(1, 11).setValue('削除');
    if (spots.getRange(1, 12).getValue() === '') spots.getRange(1, 12).setValue('エリア');
    if (comments.getRange(1, 5).getValue() === '') comments.getRange(1, 5, 1, 2).setValues([['id', '削除']]);
    if (comments.getRange(1, 7).getValue() === '') comments.getRange(1, 7).setValue('写真');
    if (comments.getRange(1, 8).getValue() === '') comments.getRange(1, 8).setValue('時刻');
    const last = comments.getLastRow();
    if (last < 2) return;
    const range = comments.getRange(2, 5, last - 1, 1);
    range.setValues(range.getValues().map(r => [r[0] === '' ? Utilities.getUuid() : r[0]]));
  });
}

// ----- エリア（〜県〜市〜区）を、緯度・経度から自動で調べて表に書いておく -----
// Apps Script に入っている地図サービスを使う（APIキー不要）。1回の通信で最大8件ずつ、まだのものだけ調べる
function fillAreas(ss) {
  try {
    const sheet = ss.getSheetByName(SHEET_SPOTS), last = sheet.getLastRow();
    if (last < 2) return;
    const v = sheet.getRange(2, 1, last - 1, 12).getValues();
    let n = 0;
    for (let i = 0; i < v.length && n < 8; i++) {
      const r = v[i];
      if (!str(r[0]) || str(r[10] || '') || str(r[11] || '') || r[4] === '' || r[5] === '') continue;
      n++;
      sheet.getRange(i + 2, 12).setValue(areaOf(Number(r[4]), Number(r[5])) || '-');   // 分からなかったら「-」
    }
  } catch (e) { /* 調べられなくても、アプリはそのまま動かす */ }
}
function areaOf(lat, lng) {
  const res = Maps.newGeocoder().setLanguage('ja').setRegion('jp').reverseGeocode(lat, lng);
  for (const r of (res.results || [])) {
    const c = r.address_components || [], has = t => x => x.types.indexOf(t) >= 0;
    const ward = c.find(has('ward')) || c.find(x => x.types.indexOf('sublocality_level_1') >= 0 && /区$/.test(x.long_name));
    const pref = c.find(has('administrative_area_level_1'));
    const city = c.find(x => x !== ward && x.types.indexOf('locality') >= 0) || c.find(has('administrative_area_level_2'));
    if (pref && city) return [pref.long_name, city.long_name, ward ? ward.long_name : ''].filter(Boolean).join(' ');
  }
  return '';
}

function listSpots(ss) {
  const comments = {};
  rows(ss, SHEET_COMMENTS).filter(r => !str(r[5] || '')).forEach(r => {
    const id = str(r[0]);
    (comments[id] = comments[id] || []).push({ id: str(r[4] || ''), by: str(r[1]), text: str(r[2]), date: str(r[3]), photo: str(r[6] || ''), ts: Number(r[7]) || 0 });
  });
  return rows(ss, SHEET_SPOTS).filter(r => str(r[0]) && !str(r[10] || '')).map(r => ({
    id: str(r[0]), name: str(r[1]), genre: str(r[2]), budget: str(r[3]),
    lat: r[4] === '' ? null : Number(r[4]), lng: r[5] === '' ? null : Number(r[5]),
    gmap: str(r[6]), by: str(r[7]), hitokoto: str(r[8]), date: str(r[9]),
    area: str(r[11] || '') === '-' ? '' : str(r[11] || ''),
    comments: comments[str(r[0])] || [],
  })).reverse(); // 新しい順
}

// ----- 小さな道具 -----
function rows(ss, name) {
  const v = ss.getSheetByName(name).getDataRange().getValues();
  return v.slice(1); // 1行目は見出しなので外す
}
function str(v) {
  if (Object.prototype.toString.call(v) === '[object Date]') return Utilities.formatDate(v, 'Asia/Tokyo', 'yyyy-MM-dd');
  return String(v).trim();
}
// 文字数を制限し、表計算の「式」として動いてしまう文字で始まる入力を無害にする
function clean(v, max) {
  const s = String(v == null ? '' : v).trim().slice(0, max);
  return /^[=+\-@]/.test(s) ? ' ' + s : s;
}
function today() {
  return Utilities.formatDate(new Date(), 'Asia/Tokyo', 'yyyy-MM-dd');
}
// 2人が同時に書き込んでも表が壊れないように、順番待ちをさせる
function withLock(fn) {
  const lock = LockService.getScriptLock();
  lock.waitLock(10000);
  try { fn(); } finally { lock.releaseLock(); }
}
