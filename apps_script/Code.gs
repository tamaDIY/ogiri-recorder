/**
 * 大喜利レコーダー ⇒ Googleスプレッドシート の「受け口」
 *
 * 使い方（くわしくは設定手順を見てください）
 *  1. TOKEN（合言葉）を、自分だけの文字列に書き換える
 *  2. 「デプロイ」→「新しいデプロイ」→ 種類「ウェブアプリ」
 *       次のユーザーとして実行：自分 ／ アクセスできるユーザー：全員
 *  3. 表示された「ウェブアプリのURL」（…/exec で終わる）をレコーダーに登録する
 *
 * 動き
 *  - 収録アプリから送られた「第N回の回答・点数・コメント」を、シート「履歴」に追記する
 *  - 同じ回（第N回）を、もう一度送ったときは、前の行を消して置き換える（二重にならない）
 *  - 合言葉が違う送信は、受け付けない
 */
const TOKEN = 'ここを自分の合言葉に変える';
const SHEET_NAME = '履歴';
const HEADERS = ['回', 'お題', '番号', '回答', '点数', 'コメント', '収録日時'];
const FORMATS = ['0', '@', '0', '@', '0', '@', '@'];   // 数字は数値、文字は「書式なしテキスト」（=で始まる文字が式にならないように）

function doGet() {
  return json_({ ok: true, message: 'ogiri endpoint ready' });
}

function doPost(e) {
  const lock = LockService.getScriptLock();
  let locked = false;
  try {
    lock.waitLock(15000);
    locked = true;
    const req = JSON.parse((e && e.postData && e.postData.contents) || '{}');
    if (!TOKEN || TOKEN === 'ここを自分の合言葉に変える') return json_({ ok: false, error: 'token-not-set' });
    if (req.token !== TOKEN) return json_({ ok: false, error: 'unauthorized' });
    const sh = sheet_();
    if (req.action === 'ping') return json_({ ok: true, sheet: sh.getName(), rows: Math.max(0, sh.getLastRow() - 1) });
    if (req.action === 'append') return json_(append_(sh, req));
    return json_({ ok: false, error: 'unknown-action' });
  } catch (err) {
    return json_({ ok: false, error: String((err && err.message) || err) });
  } finally {
    if (locked) { try { lock.releaseLock(); } catch (_) { /* ignore */ } }
  }
}

function sheet_() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  let sh = ss.getSheetByName(SHEET_NAME);
  if (!sh) sh = ss.insertSheet(SHEET_NAME);
  if (sh.getLastRow() === 0) {
    sh.getRange(1, 1, 1, HEADERS.length).setValues([HEADERS]);
    sh.setFrozenRows(1);
  }
  return sh;
}

function append_(sh, req) {
  const episode = Number(req.episode);
  if (!isFinite(episode) || !Array.isArray(req.rows) || req.rows.length === 0) return { ok: false, error: 'bad-request' };

  // 同じ回の古い行を消す（再送・取り直しで二重にならない）。下から消せば、行番号がずれない
  let replaced = 0;
  const last = sh.getLastRow();
  if (last > 1) {
    const eps = sh.getRange(2, 1, last - 1, 1).getValues();
    for (let i = eps.length - 1; i >= 0; i--) {
      if (Number(eps[i][0]) === episode) { sh.deleteRow(i + 2); replaced++; }
    }
  }

  const topic = clean_(req.topic), when = clean_(req.recorded_at);
  const values = req.rows.map(function (r) {
    const sc = (r.score === null || r.score === undefined || r.score === '') ? '' : Number(r.score);
    return [episode, topic, Number(r.id), clean_(r.text), sc, clean_(r.comment), when];
  });
  const range = sh.getRange(sh.getLastRow() + 1, 1, values.length, HEADERS.length);
  range.setNumberFormats(values.map(function () { return FORMATS; }));
  range.setValues(values);
  return { ok: true, written: values.length, replaced: replaced, episode: episode };
}

function clean_(s) {
  return String(s === null || s === undefined ? '' : s).slice(0, 500);
}

function json_(obj) {
  return ContentService.createTextOutput(JSON.stringify(obj)).setMimeType(ContentService.MimeType.JSON);
}
