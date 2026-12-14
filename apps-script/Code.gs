// Beppu Wah 提出の受け口 (Google Apps Script)
// 使い方 (パソコン): Google スプレッドシートを新しく作る → 拡張機能 → Apps Script → このファイルの中身を貼り付けて保存
// 使い方 (スマホ): ブラウザで script.google.com → 新しいプロジェクト → このファイルの中身を貼り付けて保存 (シート「Beppu Wah 提出」は最初の提出のとき自動でできる)
//        → デプロイ → 新しいデプロイ → 種類「ウェブアプリ」, 実行ユーザー「自分」, アクセス「全員」 → 承認 → ウェブアプリの URL をコピー
// 保存先: このスプレッドシートの「submissions」シート (1 提出 = 1 行) と、Drive の「Beppu Wah 提出 写真」フォルダ
// 公開されるもの: 名前・決定事項の文・レンダリング 2 枚 (サイトの提出一覧に出る)。アップロードされたイラストの原本はフォルダに保存するだけで公開しない
const SHEET = 'submissions', FOLDER_PROP = 'folderId', MAX_IMG = 6 * 1024 * 1024, MAX_TEXT = 4000, MAX_NAME = 40, LIST_N = 200, PER_MIN = 20;

function folder_() {
  const p = PropertiesService.getScriptProperties();
  const id = p.getProperty(FOLDER_PROP);
  if (id) { try { return DriveApp.getFolderById(id); } catch (e) {} }
  const f = DriveApp.createFolder('Beppu Wah 提出 写真');
  p.setProperty(FOLDER_PROP, f.getId());
  return f;
}
// スプレッドシートから開いた場合はそのシート、script.google.com で単体で作った場合 (スマホ向け) は自分でシートを作って覚えておく
function book_() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  if (ss) return ss;
  const p = PropertiesService.getScriptProperties(), id = p.getProperty('sheetId');
  if (id) { try { return SpreadsheetApp.openById(id); } catch (e) {} }
  const n = SpreadsheetApp.create('Beppu Wah 提出');
  p.setProperty('sheetId', n.getId());
  return n;
}
function sheet_() {
  const ss = book_();
  let sh = ss.getSheetByName(SHEET);
  if (!sh) { sh = ss.insertSheet(SHEET); sh.appendRow(['time', 'id', 'name', 'text', 'iso', 'top', 'art', 'art_name']); }
  return sh;
}
function out_(o) { return ContentService.createTextOutput(JSON.stringify(o)).setMimeType(ContentService.MimeType.JSON); }
// シートが数式として読まないように (=, +, -, @ で始まる文字)
function cell_(s) { s = String(s || ''); return /^[=+\-@]/.test(s) ? "'" + s : s; }
function img_(dataUrl, name, share) {
  if (!dataUrl) return '';
  const m = String(dataUrl).match(/^data:(image\/(?:jpeg|png));base64,([A-Za-z0-9+/=]+)$/);
  if (!m) throw new Error('bad image');
  const bytes = Utilities.base64Decode(m[2]);
  if (bytes.length > MAX_IMG) throw new Error('image too large');
  const f = folder_().createFile(Utilities.newBlob(bytes, m[1], name));
  if (share) f.setSharing(DriveApp.Access.ANYONE_WITH_LINK, DriveApp.Permission.VIEW);
  return f.getId();
}
function doPost(e) {
  const lock = LockService.getScriptLock();
  if (!lock.tryLock(20000)) return out_({ ok: false, error: 'busy' });
  try {
    const c = CacheService.getScriptCache(), k = 'n' + Math.floor(Date.now() / 60000), n = +(c.get(k) || 0);
    if (n >= PER_MIN) return out_({ ok: false, error: 'too many' });
    c.put(k, String(n + 1), 120);
    const d = JSON.parse(e.postData.contents);
    const name = String(d.name || '').trim().slice(0, MAX_NAME), text = String(d.text || '').slice(0, MAX_TEXT);
    if (!name || !text) return out_({ ok: false, error: 'name and text required' });
    const id = Utilities.getUuid().slice(0, 8);
    const iso = img_(d.iso, id + '_iso.jpg', true), top = img_(d.top, id + '_top.jpg', true);
    const art = img_(d.art, id + '_art' + (String(d.art || '').startsWith('data:image/png') ? '.png' : '.jpg'), false);
    sheet_().appendRow([new Date(), id, cell_(name), cell_(text), iso, top, art, cell_(String(d.artName || '').slice(0, 100))]);
    return out_({ ok: true, id: id });
  } catch (err) {
    return out_({ ok: false, error: String(err && err.message || err) });
  } finally { lock.releaseLock(); }
}
function doGet() {
  const sh = sheet_(), n = sh.getLastRow();
  if (n < 2) return out_({ ok: true, items: [] });
  const s = Math.max(2, n - LIST_N + 1), v = sh.getRange(s, 1, n - s + 1, 6).getDisplayValues(), t = sh.getRange(s, 1, n - s + 1, 1).getValues();
  const th = id => id ? 'https://drive.google.com/thumbnail?id=' + encodeURIComponent(id) + '&sz=w600' : '';
  const strip = x => String(x).replace(/^'/, '');
  return out_({ ok: true, items: v.map((r, i) => ({ time: new Date(t[i][0]).toISOString(), id: r[1], name: strip(r[2]), text: strip(r[3]), iso: th(r[4]), top: th(r[5]) })).reverse() });
}
