// Beppu Wah 提出の受け口 (Google Apps Script)
// 使い方 (パソコン): Google スプレッドシートを新しく作る → 拡張機能 → Apps Script → このファイルの中身を貼り付けて保存
// 使い方 (スマホ): ブラウザで script.google.com → 新しいプロジェクト → このファイルの中身を貼り付けて保存 (シート「Beppu Wah 提出」は最初の提出のとき自動でできる)
//        → デプロイ → 新しいデプロイ → 種類「ウェブアプリ」, 実行ユーザー「自分」, アクセス「全員」 → 承認 → ウェブアプリの URL をコピー
// 保存先: このスプレッドシートの「submissions」シート (1 提出 = 1 行) と、Drive の「Beppu Wah 提出 写真」フォルダ
// 公開されるもの: 名前・決定事項の文・レンダリング 2 枚 (サイトの提出一覧に出る)。背景を抜いた表示用イラスト (art_view) は「この決定を適用」で読み出せる。
// アップロードされたイラストの原本 (art) はフォルダに保存するだけで公開しない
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
  if (!sh) { sh = ss.insertSheet(SHEET); sh.appendRow(['time', 'id', 'name', 'text', 'iso', 'top', 'art', 'art_name', 'art_view']); }
  if (sh.getRange(1, 9).getValue() !== 'art_view') sh.getRange(1, 9).setValue('art_view');
  if (sh.getRange(1, 10).getValue() !== 'del_hash') sh.getRange(1, 10).setValue('del_hash');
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
function hash_(t) { return Utilities.base64Encode(Utilities.computeDigest(Utilities.DigestAlgorithm.SHA_256, String(t))); }
// 提出した本人 (鍵を持つ端末) だけが消せる。行を消し、写真 4 枚はゴミ箱へ (30 日で消える)
function delete_(d) {
  const sh = sheet_(), n = sh.getLastRow();
  if (n < 2 || !d.id || !d.token) return out_({ ok: false, error: 'not found' });
  const rows = sh.getRange(2, 1, n - 1, 10).getValues();
  const i = rows.findIndex(x => String(x[1]) === String(d.id));
  if (i < 0) return out_({ ok: false, error: 'not found' });
  if (!rows[i][9] || rows[i][9] !== hash_(d.token)) return out_({ ok: false, error: 'not allowed' });
  [4, 5, 6, 8].forEach(c => { if (rows[i][c]) { try { DriveApp.getFileById(String(rows[i][c])).setTrashed(true); } catch (e) {} } });
  sh.deleteRow(i + 2);
  return out_({ ok: true });
}
function doPost(e) {
  const lock = LockService.getScriptLock();
  if (!lock.tryLock(20000)) return out_({ ok: false, error: 'busy' });
  try {
    const c = CacheService.getScriptCache(), k = 'n' + Math.floor(Date.now() / 60000), n = +(c.get(k) || 0);
    if (n >= PER_MIN) return out_({ ok: false, error: 'too many' });
    c.put(k, String(n + 1), 120);
    const d = JSON.parse(e.postData.contents);
    if (d.action === 'delete') return delete_(d);
    const name = String(d.name || '').trim().slice(0, MAX_NAME), text = String(d.text || '').slice(0, MAX_TEXT);
    if (!name || !text) return out_({ ok: false, error: 'name and text required' });
    const id = Utilities.getUuid().slice(0, 8);
    const iso = img_(d.iso, id + '_iso.jpg', true), top = img_(d.top, id + '_top.jpg', true);
    const art = img_(d.art, id + '_art' + (String(d.art || '').startsWith('data:image/png') ? '.png' : '.jpg'), false);
    const view = img_(d.artv, id + '_view.png', false);
    const token = Utilities.getUuid();   // 削除の鍵: 提出した端末にだけ返す。シートにはハッシュだけ残す
    sheet_().appendRow([new Date(), id, cell_(name), cell_(text), iso, top, art, cell_(String(d.artName || '').slice(0, 100)), view, hash_(token)]);
    return out_({ ok: true, id: id, token: token });
  } catch (err) {
    return out_({ ok: false, error: String(err && err.message || err) });
  } finally { lock.releaseLock(); }
}
function doGet(e) {
  const sh = sheet_(), n = sh.getLastRow();
  // ?art=<提出 id> : 表示用イラスト (背景を抜いた PNG) を返す。原本は返さない
  const want = e && e.parameter && e.parameter.art;
  if (want) {
    if (n < 2) return out_({ ok: false });
    const rows = sh.getRange(2, 1, n - 1, 9).getValues();
    const r = rows.find(x => String(x[1]) === String(want));
    if (!r || !r[8]) return out_({ ok: false });
    const blob = DriveApp.getFileById(String(r[8])).getBlob();
    return out_({ ok: true, data: 'data:image/png;base64,' + Utilities.base64Encode(blob.getBytes()) });
  }
  if (n < 2) return out_({ ok: true, items: [] });
  const s = Math.max(2, n - LIST_N + 1), v = sh.getRange(s, 1, n - s + 1, 9).getDisplayValues(), t = sh.getRange(s, 1, n - s + 1, 1).getValues();
  const th = id => id ? 'https://drive.google.com/thumbnail?id=' + encodeURIComponent(id) + '&sz=w600' : '';
  const strip = x => String(x).replace(/^'/, '');
  return out_({ ok: true, items: v.map((r, i) => ({ time: new Date(t[i][0]).toISOString(), id: r[1], name: strip(r[2]), text: strip(r[3]), iso: th(r[4]), top: th(r[5]), art: !!r[8] })).reverse() });
}
