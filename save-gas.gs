// にゃんこ大行進 セーブ用（Googleスプレッドシートの Apps Script に貼る）
const PLAYERS = ['たくひろ', 'かな'];

function sheet_() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  return ss.getSheetByName('save') || ss.insertSheet('save');
}
function out_(o) {
  return ContentService.createTextOutput(JSON.stringify(o)).setMimeType(ContentService.MimeType.JSON);
}
function doGet(e) {
  const p = String((e && e.parameter && e.parameter.p) || '');
  const rows = sheet_().getDataRange().getValues();
  for (const r of rows) if (r[0] === p) return out_({ d: r[1] ? JSON.parse(r[1]) : null });
  return out_({ d: null });
}
function doPost(e) {
  const o = JSON.parse(e.postData.contents);
  const p = String(o.p || '');
  if (PLAYERS.indexOf(p) < 0) return out_({ ok: false });
  const lock = LockService.getScriptLock();
  lock.waitLock(10000);
  try {
    const sh = sheet_();
    const rows = sh.getDataRange().getValues();
    const s = JSON.stringify(o.d);
    for (let i = 0; i < rows.length; i++) {
      if (rows[i][0] === p) { sh.getRange(i + 1, 2, 1, 2).setValues([[s, new Date()]]); return out_({ ok: true }); }
    }
    sh.appendRow([p, s, new Date()]);
    return out_({ ok: true });
  } finally { lock.releaseLock(); }
}
