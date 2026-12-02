/**
 * 選手SNS管理ダッシュボード（index.html）用の Apps Script
 *
 * スプレッドシート「選手SNS管理ダッシュボード」に紐づいたプロジェクト（拡張機能 → Apps Script）の
 * コード.gs をこのファイルの中身で丸ごと置き換える。触るのは Players タブだけ。
 *
 *   読み取り … GET  /exec                → Players タブの全行を JSON 配列で返す（従来と同じ形・認証なし）
 *   書き込み … POST /exec  本文: {"secret":"…","rows":[…]}
 *              → 書き込みキーが合っていれば、ロックを取って Players タブの
 *                データ行を rows で丸ごと置き換える（1回の書き込み）
 *
 * 以前の ?action=clearAll / ?action=addBatch（認証なしの GET）は受け付けない。
 *
 * 初回だけ必要な設定:
 *   1. エディタ上部の関数選択で setupSecret を選んで「実行」
 *      → 実行ログに書き込みキーが表示される（スクリプトプロパティ WRITE_SECRET に保存済み）
 *   2. そのキーを、ダッシュボードの「⚙ 設定」→「書き込みキー」に入力する
 *   キーを変えたいときは setupSecret をもう一度実行し、使う人全員の設定を更新する。
 */

const SHEET_NAME = 'Players';
const HEADERS = [
  'id', 'name', 'game',
  'xHandle', 'xFollowers',
  'ytChannel', 'ytSubscribers', 'ytViews', 'ytVideos',
  'twitchName', 'twitchFollowers',
  'lastUpdated'
];
const MAX_ROWS = 20000; // 想定外に大きい書き込みを弾く上限

function getSheet() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  let sheet = ss.getSheetByName(SHEET_NAME);
  if (!sheet) {
    sheet = ss.insertSheet(SHEET_NAME);
    sheet.appendRow(HEADERS);
    sheet.setFrozenRows(1);
    sheet.getRange(1, 1, 1, HEADERS.length)
      .setBackground('#1a1a2e')
      .setFontColor('#ffffff')
      .setFontWeight('bold');
  }
  return sheet;
}

function doGet(e) {
  try {
    const action = (e && e.parameter && e.parameter.action) || 'getAll';
    if (action === 'getAll') return handleGetAll();
    if (action === 'clearAll' || action === 'addBatch') {
      return respond({ error: 'GET での書き込みは廃止しました。管理画面を最新版にしてください。' });
    }
    return respond({ error: 'Unknown action: ' + action });
  } catch (err) {
    return respond({ error: err.toString() });
  }
}

function doPost(e) {
  let body;
  try {
    body = JSON.parse((e && e.postData && e.postData.contents) || '');
  } catch (err) {
    return respond({ ok: false, error: '本文が JSON ではありません' });
  }
  if (!checkSecret_(body && body.secret)) return respond({ ok: false, error: '書き込みキーが違います' });

  const rows = body.rows;
  if (!Array.isArray(rows) || rows.length === 0) return respond({ ok: false, error: '保存する行がありません' });
  if (rows.length > MAX_ROWS) return respond({ ok: false, error: '行数が多すぎます' });
  if (rows.some(r => !r || typeof r !== 'object' || !r.id)) return respond({ ok: false, error: 'id のない行があります' });

  const lock = LockService.getScriptLock();
  if (!lock.tryLock(30000)) return respond({ ok: false, error: '他の保存が進行中です。少し待ってからもう一度保存してください。' });
  try {
    replaceAll_(rows);
    return respond({ ok: true, rows: rows.length });
  } catch (err) {
    return respond({ ok: false, error: err.toString() });
  } finally {
    lock.releaseLock();
  }
}

// 従来と同じ形で返す: 空欄は null、それ以外は文字列（日付セルだけ ISO 形式にする）
function handleGetAll() {
  const sheet = getSheet();
  const data = sheet.getDataRange().getValues();
  if (data.length <= 1) return respond([]);
  const players = data.slice(1)
    .map(row => {
      const obj = {};
      HEADERS.forEach((h, i) => {
        const val = row[i];
        if (val === '' || val === null || val === undefined) obj[h] = null;
        else if (val instanceof Date) obj[h] = val.toISOString();
        else obj[h] = String(val);
      });
      return obj;
    })
    .filter(p => p.id && p.id !== 'null');
  return respond(players);
}

// ヘッダー行は残し、2行目以降をまとめて置き換える（clearAll ＋ addBatch の代わり）
function replaceAll_(players) {
  const sheet = getSheet();
  sheet.setFrozenRows(1);
  const rows = players.map(p => HEADERS.map(h => {
    const v = p[h];
    if (v === null || v === undefined) return '';
    if (typeof v === 'object') return JSON.stringify(v);
    return v;
  }));
  const lastRow = sheet.getLastRow();
  // 行削除ではなく中身だけ消す（非固定行を全部消すとエラーになるのを避ける）
  if (lastRow > 1) sheet.getRange(2, 1, lastRow - 1, HEADERS.length).clearContent();
  sheet.getRange(2, 1, rows.length, HEADERS.length).setValues(rows);
  SpreadsheetApp.flush();
}

function checkSecret_(given) {
  const expected = PropertiesService.getScriptProperties().getProperty('WRITE_SECRET');
  if (!expected || typeof given !== 'string' || given.length !== expected.length) return false;
  let diff = 0;
  for (let i = 0; i < expected.length; i++) diff |= expected.charCodeAt(i) ^ given.charCodeAt(i);
  return diff === 0;
}

// エディタから手動で実行する。新しい書き込みキーを作って保存し、ログに出す
function setupSecret() {
  const secret = Utilities.getUuid().replace(/-/g, '') + Utilities.getUuid().replace(/-/g, '');
  PropertiesService.getScriptProperties().setProperty('WRITE_SECRET', secret);
  Logger.log('書き込みキー（ダッシュボードの設定に入力）: ' + secret);
}

function respond(data) {
  return ContentService
    .createTextOutput(JSON.stringify(data))
    .setMimeType(ContentService.MimeType.JSON);
}
