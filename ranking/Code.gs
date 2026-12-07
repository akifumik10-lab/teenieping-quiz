// ティニピン クイズ の みんなの ランキング(Google スプレッドシート + Apps Script)
// つかいかた は README.md の「みんなの ランキング」を みてね。
const SHEET = 'scores';
const SPEEDS = [3, 5, 8];

function sheet_() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  return ss.getSheetByName(SHEET) || ss.insertSheet(SHEET);
}
function json_(v) {
  return ContentService.createTextOutput(JSON.stringify(v)).setMimeType(ContentService.MimeType.JSON);
}

// ランキングを よむ: ?speed=5 → うえから 10にん
function doGet(e) {
  const speed = Number(e && e.parameter && e.parameter.speed);
  if (SPEEDS.indexOf(speed) < 0) return json_([]);
  const sh = sheet_();
  if (sh.getLastRow() < 1) return json_([]);
  const rows = sh.getRange(1, 1, sh.getLastRow(), 4).getValues()
    .filter(r => Number(r[2]) === speed && String(r[0]) !== '')
    .map(r => ({ name: String(r[0]).slice(0, 10), score: Number(r[1]), speed: speed, at: Number(r[3]) }));
  rows.sort((a, b) => b.score - a.score || a.at - b.at);
  return json_(rows.slice(0, 10));
}

// スコアを かく: {"name":"..","score":123,"speed":5}
function doPost(e) {
  const lock = LockService.getScriptLock();
  lock.waitLock(10000);
  try {
    const d = JSON.parse(e.postData.contents);
    const name = String(d.name || '').replace(/[\u0000-\u001f]/g, '').trim().slice(0, 10);
    const score = Math.round(Number(d.score));
    const speed = Number(d.speed);
    if (!name || !(score >= 0 && score <= 1000) || SPEEDS.indexOf(speed) < 0) return json_({ ok: false });
    // スプレッドシートの しきとして よまれないように する
    const safe = /^[=+\-@]/.test(name) ? "'" + name : name;
    sheet_().appendRow([safe, score, speed, Date.now()]);
    return json_({ ok: true });
  } catch (err) {
    return json_({ ok: false });
  } finally {
    lock.releaseLock();
  }
}
