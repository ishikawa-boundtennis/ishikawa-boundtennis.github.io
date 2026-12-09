/**
 * 管理画面の各データ（大会・イベント／お知らせ／他県案内）を Google スプレッドシートに
 * 保存/取得するための Google Apps Script（Web App として公開する）
 *
 * セットアップ手順は apps-script/セットアップ手順.md を参照。
 *
 * API仕様:
 *   GET  ?type=events|news|away|content            → 該当データをJSONで返す（認証不要・誰でも閲覧可）
 *   POST { idToken, type, items: [] / content: {} } → 該当データを丸ごと保存（上書き）する
 *     idToken には index.html 側でGoogleサインインして取得したID tokenを渡す。
 *     ALLOWED_EMAILS に含まれるメールアドレスのアカウントのみ書き込みを許可する。
 */

// index.html の GOOGLE_CLIENT_ID と同じ値にしてください（Google Cloud ConsoleのOAuthクライアントID）。
const GOOGLE_CLIENT_ID = '684319382004-0619hecm5kivaefuaaaojneemn3rghqr.apps.googleusercontent.com';

// 管理画面での書き込みを許可するGoogleアカウントのメールアドレス一覧。
const ALLOWED_EMAILS = ['ishikawaboundtennis@gmail.com', 'ishikawa.bt.koho@gmail.com'];

// Googleが発行したID tokenを検証し、認証済みメールアドレスを返す（不正な場合はnull）。
function verifyIdToken_(idToken) {
  if (!idToken) return null;
  try {
    const res = UrlFetchApp.fetch(
      'https://oauth2.googleapis.com/tokeninfo?id_token=' + encodeURIComponent(idToken),
      { muteHttpExceptions: true }
    );
    if (res.getResponseCode() !== 200) return null;
    const info = JSON.parse(res.getContentText());
    if (info.aud !== GOOGLE_CLIENT_ID) return null;
    if (info.email_verified !== 'true' && info.email_verified !== true) return null;
    if (ALLOWED_EMAILS.indexOf(info.email) === -1) return null;
    return info.email;
  } catch (e) {
    return null;
  }
}

// 「その他資料」の枠の数。増やすときはここだけ変える。
// index.html の EXTRA_LINK_COUNT と必ず同じ値にすること。
const EXTRA_LINK_COUNT = 6;

const EVENT_COLUMNS = [
  'id', 'date', 'dateEnd', 'dow', 'name', 'venue', 'address',
  'status', 'body', 'youkou', 'draw', 'entry', 'entryLabel', 'result', 'photo',
].concat(
  // extra1_label, extra1_url, extra2_label, … と並べる
  Array.from({ length: EXTRA_LINK_COUNT }, (_, i) => ['extra' + (i + 1) + '_label', 'extra' + (i + 1) + '_url'])
    .reduce((a, b) => a.concat(b), [])
);

const NEWS_COLUMNS = ['id', 'date', 'category', 'title', 'important', 'body'];

const AWAY_COLUMNS = ['id', 'date', 'dateEnd', 'region', 'name', 'youkou', 'entry', 'entryLabel'];

// type ごとの設定（シート名・カラム・行⇔オブジェクトの変換）
const REGISTRY = {
  events: { sheetName: 'events', columns: EVENT_COLUMNS, rowToObj: rowToEvent_, objToRow: eventToRow_ },
  news:   { sheetName: 'news',   columns: NEWS_COLUMNS,   rowToObj: rowToNews_,  objToRow: newsToRow_ },
  away:   { sheetName: 'away',   columns: AWAY_COLUMNS,   rowToObj: rowToAway_,  objToRow: awayToRow_ },
};

// constructor など、どのオブジェクトにも元からある名前を type に渡されても通さない。
function registryFor_(type) {
  return Object.prototype.hasOwnProperty.call(REGISTRY, type) ? REGISTRY[type] : null;
}

function getSheet_(cfg) {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  let sheet = ss.getSheetByName(cfg.sheetName);
  if (!sheet) {
    sheet = ss.insertSheet(cfg.sheetName);
  }

  const lastCol = sheet.getLastColumn();
  const lastRow = sheet.getLastRow();

  // まだ何も入っていないシートは、見出し行を作るだけでよい。
  if (lastCol === 0 || lastRow === 0) {
    ensureColumns_(sheet, cfg.columns.length);
    sheet.getRange(1, 1, 1, cfg.columns.length).setValues([cfg.columns]);
    return sheet;
  }

  const oldHeader = sheet.getRange(1, 1, 1, lastCol).getValues()[0].map(v => String(v).trim());

  // 見出しが定義どおりならそのまま使う。（定義より右にある余分な列は見ない）
  if (cfg.columns.every((name, i) => oldHeader[i] === name)) return sheet;

  migrateSheetColumns_(sheet, cfg, oldHeader, lastRow);
  return sheet;
}

// 列を増やしたとき、シートの実際の列数が足りないと setValues が失敗する。
// （シートの列数は既定26列で、定義がそれを超えることがある）
function ensureColumns_(sheet, needed) {
  const max = sheet.getMaxColumns();
  if (max < needed) sheet.insertColumnsAfter(max, needed - max);
}

// cfg.columns を変更したとき、既存行を「古い見出し名」を手がかりに新しい列順へ並べ替える。
//
// 以前はここで見出し行だけを黙って上書きしていた。行データは常に cfg.columns の順で
// 読み書きするため、途中に列を1つ挿入すると、それ以降の既存データが1つずつずれたまま
// 別の項目名として読まれてしまう（2026-09に entryLabel を追加して実際に起きた）。
// 見出しは正しく見えるので気づけない。そのため、ずれを直してから見出しを書き換える。
function migrateSheetColumns_(sheet, cfg, oldHeader, lastRow) {
  ensureColumns_(sheet, cfg.columns.length);

  const index = {};
  oldHeader.forEach((name, i) => {
    if (name && !(name in index)) index[name] = i;
  });

  const known = cfg.columns.filter(name => name in index);
  // 見出しが定義とまったく対応しない場合、並べ替えの手がかりが無い。
  // ここで黙って詰め直すと中身を失うので、止めて人が確認できるようにする。
  if (known.length === 0) {
    throw new Error(
      'シート「' + cfg.sheetName + '」の見出し行が列定義と一致しません（実際: ' + oldHeader.join(', ') + '）。' +
      '見出し行を ' + cfg.columns.join(', ') + ' に戻してから再実行してください。'
    );
  }

  const dropped = oldHeader.filter(name => name && cfg.columns.indexOf(name) === -1);
  if (dropped.length > 0) {
    Logger.log('シート「%s」: 列定義から消えたため破棄する列 = %s', cfg.sheetName, dropped.join(', '));
  }

  if (lastRow > 1) {
    const oldRows = sheet.getRange(2, 1, lastRow - 1, oldHeader.length).getValues();
    const newRows = oldRows.map(row => cfg.columns.map(name => (name in index) ? row[index[name]] : ''));
    sheet.getRange(2, 1, newRows.length, cfg.columns.length).setValues(newRows);
  }
  sheet.getRange(1, 1, 1, cfg.columns.length).setValues([cfg.columns]);

  // 旧定義のほうが列数が多かった場合、右側に取り残された列を消す。
  if (oldHeader.length > cfg.columns.length) {
    sheet.getRange(1, cfg.columns.length + 1, lastRow, oldHeader.length - cfg.columns.length).clearContent();
  }
  Logger.log('シート「%s」の列を %s 列から %s 列へ並べ替えました。', cfg.sheetName, oldHeader.length, cfg.columns.length);
}

// 初回セットアップ時に一度だけ手動実行してください（各シート・ヘッダー行を作成します）。
function setup() {
  Object.values(REGISTRY).forEach(cfg => getSheet_(cfg));
  getContentSheet_();
}

function doGet(e) {
  const type = (e && e.parameter && e.parameter.type) || 'events';

  if (type === 'content') {
    return jsonOutput_(getContent_());
  }

  // 大会写真フォルダの中身一覧。共有リンクをそのまま folder に渡せる。
  if (type === 'photos') {
    return jsonOutput_(listFolderPhotos_(e && e.parameter && e.parameter.folder));
  }

  const cfg = registryFor_(type);
  if (!cfg) return jsonOutput_({ ok: false, error: 'unknown_type' });

  const sheet = getSheet_(cfg);
  const lastRow = sheet.getLastRow();
  if (lastRow < 2) return jsonOutput_([]);

  const rows = sheet.getRange(2, 1, lastRow - 1, cfg.columns.length).getValues();
  const items = rows
    .filter(row => row[0] !== '' && row[0] !== null)
    .map(row => cfg.rowToObj(row));
  return jsonOutput_(items);
}

function doPost(e) {
  let body;
  try {
    body = JSON.parse(e.postData.contents);
  } catch (err) {
    return jsonOutput_({ ok: false, error: 'invalid_json' });
  }

  const email = verifyIdToken_(body.idToken);
  if (!email) {
    return jsonOutput_({ ok: false, error: 'unauthorized' });
  }

  if (body.type === 'content') {
    if (typeof body.content !== 'object' || body.content === null) {
      return jsonOutput_({ ok: false, error: 'invalid_content' });
    }
    setContent_(body.content);
    logUpdate_(email, 'content', '');
    return jsonOutput_({ ok: true });
  }

  // 管理画面「写真の仕分け」。仕分け待ちフォルダは非公開なので、閲覧もログイン必須。
  if (body.type === 'photoSort') {
    const result = handlePhotoSort_(body);
    // 一覧を開いただけ（list）は更新ではないので記録しない。
    if (body.action !== 'list') logUpdate_(email, 'photoSort', body.action || '');
    return jsonOutput_(result);
  }

  const cfg = registryFor_(body.type);
  if (!cfg) return jsonOutput_({ ok: false, error: 'unknown_type' });
  if (!Array.isArray(body.items)) {
    return jsonOutput_({ ok: false, error: 'invalid_items' });
  }

  const sheet = getSheet_(cfg);
  const lastRow = sheet.getLastRow();
  if (lastRow > 1) {
    sheet.getRange(2, 1, lastRow - 1, cfg.columns.length).clearContent();
  }
  if (body.items.length > 0) {
    const rows = body.items.map(cfg.objToRow);
    sheet.getRange(2, 1, rows.length, cfg.columns.length).setValues(rows);
  }
  logUpdate_(email, body.type, body.items.length + '件');
  return jsonOutput_({ ok: true });
}

// ---- 更新記録（誰がいつ何を保存したか） ----
// Web App は協会アカウントの権限で動くため、スプレッドシートの変更履歴では
// 誰が保存したか区別できない。ここでログインしたアカウントを1行ずつ書き残す。

const LOG_SHEET_NAME = '更新記録';

function logUpdate_(email, type, detail) {
  // 記録に失敗しても保存そのものは成功させる。
  try {
    const ss = SpreadsheetApp.getActiveSpreadsheet();
    let sheet = ss.getSheetByName(LOG_SHEET_NAME);
    if (!sheet) {
      sheet = ss.insertSheet(LOG_SHEET_NAME);
      sheet.getRange(1, 1, 1, 4).setValues([['日時', 'アカウント', '保存した場所', '内容']]);
      sheet.setFrozenRows(1);
    }
    const labels = { events: '大会・イベント', news: 'お知らせ', away: '他県案内', content: 'ページ本文・情報', photoSort: '写真の仕分け' };
    sheet.appendRow([new Date(), email, labels[type] || type, detail]);
  } catch (err) {
    Logger.log('更新記録の書き込みに失敗: %s', err);
  }
}

// ---- content（ページ本文・情報管理。単一のJSON設定オブジェクトとして1セルに保存） ----

const CONTENT_SHEET_NAME = 'content';

function getContentSheet_() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  let sheet = ss.getSheetByName(CONTENT_SHEET_NAME);
  if (!sheet) {
    sheet = ss.insertSheet(CONTENT_SHEET_NAME);
    sheet.getRange(1, 1).setValue('content_json');
  }
  return sheet;
}

function getContent_() {
  const sheet = getContentSheet_();
  const v = sheet.getRange(2, 1).getValue();
  if (!v) return {};
  try {
    return JSON.parse(v);
  } catch (e) {
    return {};
  }
}

function setContent_(content) {
  const sheet = getContentSheet_();
  sheet.getRange(2, 1).setValue(JSON.stringify(content));
}

// ---- events ----

function rowToEvent_(row) {
  const obj = {};
  EVENT_COLUMNS.forEach((key, i) => { obj[key] = row[i]; });

  const extras = Array.from({ length: EXTRA_LINK_COUNT }, (_, i) => ({
    label: obj['extra' + (i + 1) + '_label'],
    url:   obj['extra' + (i + 1) + '_url'],
  })).filter(x => x.label && x.url);

  return {
    id: Number(obj.id),
    date: formatDate_(obj.date),
    dateEnd: formatDate_(obj.dateEnd),
    dow: obj.dow,
    name: obj.name,
    venue: obj.venue,
    address: obj.address,
    status: obj.status,
    body: obj.body,
    youkou: obj.youkou,
    draw: obj.draw,
    entry: obj.entry,
    entryLabel: obj.entryLabel,
    result: obj.result,
    photo: obj.photo,
    extras: extras,
  };
}

function eventToRow_(ev) {
  const ex = ev.extras || [];
  return [
    ev.id, ev.date, ev.dateEnd || '', ev.dow, ev.name, ev.venue, ev.address || '',
    ev.status, ev.body || '', ev.youkou || '', ev.draw || '', ev.entry || '', ev.entryLabel || '', ev.result || '', ev.photo || '',
  ].concat(
    Array.from({ length: EXTRA_LINK_COUNT }, (_, i) => [ex[i] ? ex[i].label : '', ex[i] ? ex[i].url : ''])
      .reduce((a, b) => a.concat(b), [])
  );
}

// ---- news ----

function rowToNews_(row) {
  const obj = {};
  NEWS_COLUMNS.forEach((key, i) => { obj[key] = row[i]; });
  return {
    id: Number(obj.id),
    date: formatDate_(obj.date),
    category: obj.category,
    title: obj.title,
    important: obj.important === true || obj.important === 'TRUE' || obj.important === 'true',
    body: obj.body,
  };
}

function newsToRow_(n) {
  return [n.id, n.date, n.category, n.title, !!n.important, n.body || ''];
}

// ---- away（他県案内） ----

function rowToAway_(row) {
  const obj = {};
  AWAY_COLUMNS.forEach((key, i) => { obj[key] = row[i]; });
  return {
    id: Number(obj.id),
    date: formatDate_(obj.date),
    dateEnd: formatDate_(obj.dateEnd),
    region: obj.region,
    name: obj.name,
    youkou: obj.youkou,
    entry: obj.entry,
    entryLabel: obj.entryLabel,
  };
}

function awayToRow_(a) {
  return [a.id, a.date, a.dateEnd || '', a.region, a.name, a.youkou || '', a.entry || '', a.entryLabel || ''];
}

// ---- 共通 ----

// スプレッドシートの日付セルは Date 型で返ってくることがあるため文字列(YYYY-MM-DD)に揃える
// ※ Apps Script(V8)では getValues() で返る Date が instanceof Date にならない場合があるため
//    Object.prototype.toString で判定する
function formatDate_(v) {
  if (!v) return '';
  if (Object.prototype.toString.call(v) === '[object Date]') {
    return Utilities.formatDate(v, Session.getScriptTimeZone(), 'yyyy-MM-dd');
  }
  return String(v);
}

// ---- 大会写真フォルダ ----

// 1つの大会で読み込む写真の上限。これを超えた分は表示されない。
const PHOTO_MAX = 600;
// Driveのフォルダ列挙は写真が多いと数秒かかるため、結果をこの秒数だけキャッシュする。
const PHOTO_CACHE_SEC = 600;

// 写真の並び順。DSC_9.jpg より DSC_10.jpg が後になるように、数字部分を桁揃えして比較する。
function photoSortKey_(name) {
  return String(name).replace(/\d+/g, function (n) {
    return ('000000000000' + n).slice(-12);
  });
}

// Googleドライブのフォルダに入っている画像ファイルの一覧を返す。
// folderRef はフォルダIDでも共有URLでもよい。
//
// 「リンクを知っている全員」に共有されていないフォルダは一覧を返さない。
// このスクリプトは所有者の権限で動くため、共有していないフォルダの中身も
// 技術的には読めてしまう。共有していない＝公開する意図がないフォルダなので、
// ファイル名が外部に出ないよう入口で止める。
// （共有していないフォルダの写真は、そもそもサイト上で表示もできない）
function listFolderPhotos_(folderRef) {
  const u = String(folderRef || '').trim();
  const m = u.match(/\/folders\/([A-Za-z0-9_-]+)/)   // フォルダの共有URL
         || u.match(/[?&]id=([A-Za-z0-9_-]+)/)       // ?id=... 形式のURL
         || u.match(/^([A-Za-z0-9_-]{10,})$/);       // フォルダIDだけを渡した場合
  if (!m) return { ok: false, error: 'invalid_folder' };
  const id = m[1];

  const cache = CacheService.getScriptCache();
  const hit = cache.get('photos_' + id);
  if (hit) return JSON.parse(hit);

  let folder;
  try {
    folder = DriveApp.getFolderById(id);
  } catch (err) {
    return { ok: false, error: 'folder_not_found' };
  }

  let access;
  try {
    access = folder.getSharingAccess();
  } catch (err) {
    return { ok: false, error: 'folder_not_found' };
  }
  if (access !== DriveApp.Access.ANYONE_WITH_LINK && access !== DriveApp.Access.ANYONE) {
    return { ok: false, error: 'folder_not_shared' };
  }

  const photos = [];
  const it = folder.getFiles();
  while (it.hasNext() && photos.length < PHOTO_MAX) {
    const f = it.next();
    if (String(f.getMimeType()).indexOf('image/') !== 0) continue;
    photos.push({ id: f.getId(), name: f.getName() });
  }
  photos.sort(function (a, b) {
    const ka = photoSortKey_(a.name), kb = photoSortKey_(b.name);
    return ka < kb ? -1 : ka > kb ? 1 : 0;
  });

  const res = { ok: true, name: folder.getName(), photos: photos };
  const json = JSON.stringify(res);
  // キャッシュの上限は1件あたり100KB。超える場合はキャッシュせずに返す。
  if (json.length < 90000) cache.put('photos_' + id, json, PHOTO_CACHE_SEC);
  return res;
}

// ---- 共通（JSON出力） ----

function jsonOutput_(obj) {
  return ContentService.createTextOutput(JSON.stringify(obj))
    .setMimeType(ContentService.MimeType.JSON);
}

// ---- 大会写真の自動縮小 ----
//
// 大会写真フォルダに入れられた写真を、サイトの表示に必要な大きさまで縮小して
// 置き換える。フォルダに入れるだけで済ませたいので、定期実行にまかせている。
//
// Apps Script には画像を縮小する機能が無い。そのため、ドライブ自身が作る縮小版
// （Drive API の thumbnailLink）を取り出して保存し直している。
//
// 元の写真はゴミ箱へ送る。原本が必要なら、アップロードする前に事務局側で
// 保管しておくこと。ゴミ箱の中身は30日間は容量を使い続けるので、すぐ空き容量を
// 増やしたいときは手動でゴミ箱を空にする。

// ギャラリーの拡大表示が要求する幅。これより大きい部分は誰にも表示されない。
const PHOTO_RESIZE_WIDTH     = 1600;
// これ以下の写真は縮小しても効果が薄いので触らない。
const PHOTO_RESIZE_MIN_BYTES = 700 * 1024;
// 1回の実行で処理する枚数と時間の上限。Apps Script は1回6分で打ち切られる。
const PHOTO_RESIZE_MAX_FILES = 40;
const PHOTO_RESIZE_MAX_MS    = 4 * 60 * 1000;
// 処理済みの目印。ファイルの説明欄に入れる（ファイル名は変えたくないため）。
const PHOTO_RESIZE_MARK      = '[web用に縮小済み]';
// 縮小版がこれより小さいときは、幅の指定が効いていないとみなして置き換えない。
const PHOTO_RESIZE_MIN_SANE_BYTES = 60 * 1024;

// 1回だけ手動で実行すると、1時間おきの自動縮小が有効になる。
function setupPhotoResizeTrigger() {
  ScriptApp.getProjectTriggers().forEach(function (t) {
    if (t.getHandlerFunction() === 'resizeTournamentPhotos') ScriptApp.deleteTrigger(t);
  });
  ScriptApp.newTrigger('resizeTournamentPhotos').timeBased().everyHours(1).create();
  Logger.log('大会写真の自動縮小を1時間おきに実行するよう設定しました。');
}

// 定期実行の入口。大会データに登録されている写真フォルダだけを見る。
// 登録されていないフォルダには触らない（公開する意図が無いものを変えないため）。
function resizeTournamentPhotos() {
  const started = Date.now();
  let resized = 0, skipped = 0, failed = 0;

  const folderIds = photoFolderIdsFromSheet_();
  for (let i = 0; i < folderIds.length; i++) {
    let folder;
    try {
      folder = DriveApp.getFolderById(folderIds[i]);
    } catch (err) {
      continue;   // 消された・権限が無いフォルダは黙って飛ばす
    }

    const it = folder.getFiles();
    while (it.hasNext()) {
      if (resized >= PHOTO_RESIZE_MAX_FILES || Date.now() - started > PHOTO_RESIZE_MAX_MS) {
        Logger.log('上限に達したので中断（残りは次回）: 縮小%s枚 / 対象外%s枚 / 失敗%s枚',
                   resized, skipped, failed);
        return;
      }
      const result = resizeOnePhoto_(it.next(), folder);
      if (result === 'resized')     resized++;
      else if (result === 'failed') failed++;
      else                          skipped++;
    }
  }
  Logger.log('大会写真の縮小: 縮小%s枚 / 対象外%s枚 / 失敗%s枚', resized, skipped, failed);
}

// 大会データの photo 欄から、写真フォルダのIDを集める。
function photoFolderIdsFromSheet_() {
  const cfg = REGISTRY.events;
  const sheet = getSheet_(cfg);
  const lastRow = sheet.getLastRow();
  if (lastRow < 2) return [];

  const col = cfg.columns.indexOf('photo') + 1;
  const values = sheet.getRange(2, col, lastRow - 1, 1).getValues();
  const ids = [];
  values.forEach(function (row) {
    const m = String(row[0] || '').match(/\/folders\/([A-Za-z0-9_-]+)/);
    if (m && ids.indexOf(m[1]) === -1) ids.push(m[1]);
  });
  return ids;
}

// 写真1枚を縮小版に置き換える。戻り値は 'resized' / 'skipped' / 'failed'。
function resizeOnePhoto_(file, folder) {
  const type = String(file.getMimeType());
  if (type !== MimeType.JPEG && type !== MimeType.PNG) return 'skipped';
  if (String(file.getDescription() || '').indexOf(PHOTO_RESIZE_MARK) !== -1) return 'skipped';
  if (file.getSize() < PHOTO_RESIZE_MIN_BYTES) return 'skipped';

  const name = file.getName();

  // 前回が「縮小版を作った直後・元を捨てる前」で止まっていた場合の後始末。
  // 同じ名前で目印の付いたファイルが既にあるなら、元を捨てるだけでよい。
  const same = folder.getFilesByName(name);
  while (same.hasNext()) {
    const other = same.next();
    if (other.getId() !== file.getId()
        && String(other.getDescription() || '').indexOf(PHOTO_RESIZE_MARK) !== -1) {
      file.setTrashed(true);
      return 'resized';
    }
  }

  const blob = fetchResizedBlob_(file.getId());
  // アップロード直後は縮小版がまだ作られていない。次回の実行に回す。
  if (!blob) return 'failed';

  // 小さすぎるものが返ったときは、幅の指定が効かず既定の縮小版（220px程度）を
  // 掴んでいる疑いがある。元の写真を置き換えてしまわないよう、失敗として扱う。
  if (blob.getBytes().length < PHOTO_RESIZE_MIN_SANE_BYTES) return 'failed';

  if (blob.getBytes().length >= file.getSize()) {
    // 縮小しても小さくならない写真。毎回取りに行かないよう目印だけ付ける。
    file.setDescription(PHOTO_RESIZE_MARK + '（元のまま。縮小しても小さくならないため）');
    return 'skipped';
  }

  // 縮小版はJPEGで返る。元がPNGのときは拡張子も合わせておく。
  let newName = name;
  if (blob.getContentType() === MimeType.JPEG && /\.png$/i.test(newName)) {
    newName = newName.replace(/\.png$/i, '.jpg');
  }

  const created = folder.createFile(blob.setName(newName));
  created.setDescription(PHOTO_RESIZE_MARK + ' 幅' + PHOTO_RESIZE_WIDTH + 'px');
  file.setTrashed(true);
  return 'resized';
}

// ドライブが作った縮小版を取り出す。thumbnailLink は末尾のサイズ指定
// （=s220 など）を書き換えると、その大きさで取得できる。
function fetchResizedBlob_(fileId) {
  try {
    const metaRes = UrlFetchApp.fetch(
      'https://www.googleapis.com/drive/v3/files/' + fileId + '?fields=thumbnailLink',
      {
        headers: { Authorization: 'Bearer ' + ScriptApp.getOAuthToken() },
        muteHttpExceptions: true,
      }
    );
    if (metaRes.getResponseCode() !== 200) return null;

    const link = JSON.parse(metaRes.getContentText()).thumbnailLink;
    if (!link) return null;   // 縮小版がまだ生成されていない

    // 末尾のサイズ指定を書き換える。指定が無い形のリンクには付け足す。
    // 書き換えそこねると既定の220px版が返り、それを保存してしまうため。
    const sized = /=[^=/]*$/.test(link)
      ? link.replace(/=[^=/]*$/, '=w' + PHOTO_RESIZE_WIDTH)
      : link + '=w' + PHOTO_RESIZE_WIDTH;

    const imgRes = UrlFetchApp.fetch(sized, { muteHttpExceptions: true });
    if (imgRes.getResponseCode() !== 200) return null;

    const blob = imgRes.getBlob();
    if (String(blob.getContentType() || '').indexOf('image/') !== 0) return null;
    return blob;
  } catch (err) {
    return null;
  }
}

// ---- 写真の仕分け（管理画面のタブ） ----
//
// 撮った写真をまず非公開の「仕分け待ち」フォルダに入れ、管理画面で1枚ずつ
// 「アルバムに載せる」「トップ背景にする」を選ぶ。選んだ結果は photo_sort シートに
// 残すので、途中でやめても別のパソコンから続きができる。
//
// 「ホームページに反映」で、選んだ写真を大会の写真フォルダ（公開用）へコピーする。
// 仕分け待ちの原本は動かさない。外した写真は、公開用にコピーした分だけゴミ箱へ送る。

const SORT_SHEET_NAME = 'photo_sort';
const SORT_COLUMNS = ['folderId', 'fileId', 'name', 'album', 'hero', 'publicId', 'updatedAt'];

// 共有URL・?id=…・IDそのもの のどれからでもフォルダIDを取り出す。
function folderIdFromRef_(ref) {
  const u = String(ref || '').trim();
  const m = u.match(/\/folders\/([A-Za-z0-9_-]+)/)
         || u.match(/[?&]id=([A-Za-z0-9_-]+)/)
         || u.match(/^([A-Za-z0-9_-]{10,})$/);
  return m ? m[1] : null;
}

function handlePhotoSort_(body) {
  const folderId = folderIdFromRef_(body.folder);
  if (!folderId) return { ok: false, error: 'invalid_folder' };

  let folder;
  try {
    folder = DriveApp.getFolderById(folderId);
  } catch (err) {
    return { ok: false, error: 'folder_not_found' };
  }

  if (body.action === 'list')  return listSortFolder_(folder);
  if (body.action === 'save')  return saveSortChoices_(folderId, body.choices);
  if (body.action === 'apply') return applySortChoices_(folder, body);
  return { ok: false, error: 'unknown_action' };
}

function getSortSheet_() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  let sheet = ss.getSheetByName(SORT_SHEET_NAME);
  if (!sheet) {
    sheet = ss.insertSheet(SORT_SHEET_NAME);
    sheet.getRange(1, 1, 1, SORT_COLUMNS.length).setValues([SORT_COLUMNS]);
  }
  return sheet;
}

function readSortRows_() {
  const sheet = getSortSheet_();
  const lastRow = sheet.getLastRow();
  if (lastRow < 2) return [];
  return sheet.getRange(2, 1, lastRow - 1, SORT_COLUMNS.length).getValues()
    .filter(r => r[1])
    .map(r => ({
      folderId: String(r[0]), fileId: String(r[1]), name: String(r[2]),
      album: r[3] === true || r[3] === 'TRUE', hero: r[4] === true || r[4] === 'TRUE',
      publicId: String(r[5] || ''), updatedAt: r[6],
    }));
}

function writeSortRows_(rows) {
  const sheet = getSortSheet_();
  const lastRow = sheet.getLastRow();
  if (lastRow > 1) sheet.getRange(2, 1, lastRow - 1, SORT_COLUMNS.length).clearContent();
  if (!rows.length) return;
  sheet.getRange(2, 1, rows.length, SORT_COLUMNS.length).setValues(
    rows.map(r => [r.folderId, r.fileId, r.name, !!r.album, !!r.hero, r.publicId || '', r.updatedAt || new Date()])
  );
}

// 仕分け待ちフォルダの写真一覧と、これまでの選択結果を返す。
// サムネイルは Drive が作る一時URL（数時間で切れる）をそのまま渡す。
function listSortFolder_(folder) {
  const folderId = folder.getId();
  const files = [];
  let pageToken = '';
  do {
    const url = 'https://www.googleapis.com/drive/v3/files'
      + '?q=' + encodeURIComponent("'" + folderId + "' in parents and trashed = false and mimeType contains 'image/'")
      + '&fields=' + encodeURIComponent('nextPageToken,files(id,name,thumbnailLink)')
      + '&pageSize=1000'
      + (pageToken ? '&pageToken=' + encodeURIComponent(pageToken) : '');
    const res = UrlFetchApp.fetch(url, {
      headers: { Authorization: 'Bearer ' + ScriptApp.getOAuthToken() },
      muteHttpExceptions: true,
    });
    if (res.getResponseCode() !== 200) return { ok: false, error: 'drive_list_failed' };
    const data = JSON.parse(res.getContentText());
    (data.files || []).forEach(f => files.push({ id: f.id, name: f.name, thumb: f.thumbnailLink || '' }));
    pageToken = data.nextPageToken || '';
  } while (pageToken);

  files.sort(function (a, b) {
    const ka = photoSortKey_(a.name), kb = photoSortKey_(b.name);
    return ka < kb ? -1 : ka > kb ? 1 : 0;
  });

  const choices = {};
  readSortRows_().forEach(r => {
    if (r.folderId === folderId) choices[r.fileId] = { album: r.album, hero: r.hero, publicId: r.publicId };
  });
  return { ok: true, name: folder.getName(), files: files, choices: choices };
}

// 選択結果を保存する。このフォルダの行だけを入れ替え、公開済みの記録は引き継ぐ。
function saveSortChoices_(folderId, choices) {
  if (!Array.isArray(choices)) return { ok: false, error: 'invalid_choices' };
  const lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try {
    const rows = readSortRows_();
    const prev = {};
    rows.forEach(r => { if (r.folderId === folderId) prev[r.fileId] = r; });
    const others = rows.filter(r => r.folderId !== folderId);
    const seen = {};
    const mine = choices
      .filter(c => c && c.fileId)
      .map(c => {
        const fid = String(c.fileId);
        seen[fid] = true;
        return {
          folderId: folderId, fileId: fid, name: String(c.name || ''),
          album: !!c.album || !!c.hero, hero: !!c.hero,
          publicId: prev[fid] ? prev[fid].publicId : '', updatedAt: new Date(),
        };
      });
    // 画面から送られてこなかったが公開済みの写真は、記録を消さずに残す
    Object.keys(prev).forEach(fid => { if (!seen[fid] && prev[fid].publicId) mine.push(prev[fid]); });
    writeSortRows_(others.concat(mine.filter(r => r.album || r.hero || r.publicId)));
    return { ok: true };
  } finally {
    lock.releaseLock();
  }
}

// 大会データの photo 欄から、その大会の公開用フォルダを探す。
function eventPhotoFolder_(eventId) {
  const cfg = REGISTRY.events;
  const sheet = getSheet_(cfg);
  const lastRow = sheet.getLastRow();
  if (lastRow < 2) return null;
  const rows = sheet.getRange(2, 1, lastRow - 1, cfg.columns.length).getValues();
  const photoCol = cfg.columns.indexOf('photo');
  const row = rows.find(r => String(r[0]) === String(eventId));
  if (!row) return null;
  const id = folderIdFromRef_(row[photoCol]);
  if (!id) return null;
  try {
    return DriveApp.getFolderById(id);
  } catch (err) {
    return null;
  }
}

// 写真1枚を公開用フォルダへコピーする。大きい写真は縮小してから置き、目印も付けるので、
// 自動縮小でファイルが作り直されて（＝トップ背景のリンクが変わって）しまうことがない。
function publishSortPhoto_(file, target) {
  const name = file.getName();
  const same = target.getFilesByName(name);
  while (same.hasNext()) {
    const f = same.next();
    if (!f.isTrashed()) return f.getId();   // 既に同じ名前があれば、それを使う
  }

  if (file.getSize() >= PHOTO_RESIZE_MIN_BYTES) {
    const blob = fetchResizedBlob_(file.getId());
    const size = blob ? blob.getBytes().length : 0;
    if (blob && size >= PHOTO_RESIZE_MIN_SANE_BYTES && size < file.getSize()) {
      const created = target.createFile(blob.setName(name));
      created.setDescription(PHOTO_RESIZE_MARK + ' 幅' + PHOTO_RESIZE_WIDTH + 'px');
      return created.getId();
    }
  }
  const copy = file.makeCopy(name, target);
  copy.setDescription(PHOTO_RESIZE_MARK + '（元のまま）');
  return copy.getId();
}

function isInFolder_(file, folderId) {
  const ps = file.getParents();
  while (ps.hasNext()) if (ps.next().getId() === folderId) return true;
  return false;
}

// 選んだ写真を公開用フォルダへコピーし、外した写真のコピーをゴミ箱へ送る。
// 1回の実行時間に上限があるので、画面側から少しずつ（addIds/removeIds を分けて）呼ぶ。
function applySortChoices_(source, body) {
  const target = eventPhotoFolder_(body.eventId);
  if (!target) return { ok: false, error: 'no_event_folder' };
  const access = target.getSharingAccess();
  if (access !== DriveApp.Access.ANYONE_WITH_LINK && access !== DriveApp.Access.ANYONE) {
    return { ok: false, error: 'event_folder_not_shared' };
  }
  const sourceId = source.getId();
  const targetId = target.getId();
  if (sourceId === targetId) return { ok: false, error: 'same_folder' };
  const addIds = Array.isArray(body.addIds) ? body.addIds.map(String) : [];
  const removeIds = Array.isArray(body.removeIds) ? body.removeIds.map(String) : [];

  const lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try {
    const rows = readSortRows_();
    const byFile = {};
    rows.forEach(r => { if (r.folderId === sourceId) byFile[r.fileId] = r; });

    const published = {}, errors = [];
    addIds.forEach(fid => {
      try {
        const file = DriveApp.getFileById(fid);
        if (!isInFolder_(file, sourceId)) throw new Error('not_in_source');   // 仕分け待ち以外は扱わない
        const pid = publishSortPhoto_(file, target);
        published[fid] = pid;
        if (byFile[fid]) byFile[fid].publicId = pid;
        else rows.push(byFile[fid] = { folderId: sourceId, fileId: fid, name: file.getName(), album: true, hero: false, publicId: pid });
      } catch (err) {
        errors.push({ fileId: fid, error: String(err.message || err) });
      }
    });

    const removed = [];
    removeIds.forEach(fid => {
      const r = byFile[fid];
      if (!r || !r.publicId) return;
      try {
        const copy = DriveApp.getFileById(r.publicId);
        if (isInFolder_(copy, targetId)) copy.setTrashed(true);   // 公開用のコピーだけを捨てる
      } catch (err) {
        // 既に消されている場合は記録だけ消す
      }
      r.publicId = '';
      removed.push(fid);
    });

    writeSortRows_(rows.filter(r => r.album || r.hero || r.publicId));
    CacheService.getScriptCache().remove('photos_' + targetId);
    return { ok: true, published: published, removed: removed, errors: errors };
  } finally {
    lock.releaseLock();
  }
}
