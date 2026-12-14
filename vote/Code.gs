// 貼到 Google 試算表的「擴充功能 → Apps Script」
const CHANNEL_ID = '2013174072';   // LINE Login 頻道的 Channel ID（數字）

// 第一次使用先手動執行一次，建立兩個工作表
function setup() {
  const ss = SpreadsheetApp.getActive();
  const votes = ss.getSheetByName('votes') || ss.insertSheet('votes');
  if (votes.getLastRow() === 0) votes.appendRow(['時間', 'userId', 'LINE 名稱', '第一票', '第二票']);
  const settings = ss.getSheetByName('settings') || ss.insertSheet('settings');
  settings.getRange('A1').setValue('公布結果（打勾即公布，投票同時截止）');
  settings.getRange('B1').insertCheckboxes();
  settings.getRange('A2').setValue('開放投票時間（留空＝立即開放）');
  settings.getRange('B2').setNumberFormat('yyyy/mm/dd hh:mm')
    .setDataValidation(SpreadsheetApp.newDataValidation().requireDate().setAllowInvalid(false).build());
  settings.autoResizeColumn(1);
  settings.setColumnWidth(2, 160);
}

function doPost(e) {
  try {
    const body = JSON.parse(e.postData.contents);
    const user = verify(body.idToken);
    if (!user) return reply({ ok: false, error: 'auth' });

    if (body.action === 'vote') {
      const lock = LockService.getScriptLock();
      lock.waitLock(20000);   // 排隊寫入，避免同一人連點投兩次
      try {
        if (isRevealed()) return reply({ ok: false, message: '投票已經截止' });
        if (Date.now() < openAt()) return reply({ ok: false, message: '投票還沒開始' });
        if (findVote(user.sub)) return reply({ ok: false, message: '這個 LINE 帳號已經投過了' });
        const t = body.teams;
        const valid = Array.isArray(t) && t.length === 2 && t[0] !== t[1] &&
          t.every(n => Number.isInteger(n) && n >= 1 && n <= 9);
        if (!valid) return reply({ ok: false, message: '請選 2 個不同的組別' });
        sheet('votes').appendRow([new Date(), user.sub, safe(user.name), t[0], t[1]]);
        SpreadsheetApp.flush();
      } finally {
        lock.releaseLock();
      }
    }

    const revealed = isRevealed();
    // 公布前不回傳票數，懂技術的人也看不到
    return reply({ ok: true, openAt: openAt(), now: Date.now(), voted: findVote(user.sub), revealed: revealed, counts: revealed ? tally() : null });
  } catch (err) {
    return reply({ ok: false, message: '系統忙碌，請再試一次' });
  }
}

// 向 LINE 確認身分，避免有人假冒別人投票
function verify(idToken) {
  if (!idToken) return null;
  const res = UrlFetchApp.fetch('https://api.line.me/oauth2/v2.1/verify', {
    method: 'post', muteHttpExceptions: true,
    payload: { id_token: idToken, client_id: CHANNEL_ID }
  });
  return res.getResponseCode() === 200 ? JSON.parse(res.getContentText()) : null;
}

function sheet(name) { return SpreadsheetApp.getActive().getSheetByName(name); }
function isRevealed() { return sheet('settings').getRange('B1').getValue() === true; }
function openAt() {
  const v = sheet('settings').getRange('B2').getValue();
  return v instanceof Date ? v.getTime() : 0;
}
function rows() { return sheet('votes').getDataRange().getValues().slice(1); }
function findVote(userId) {
  const row = rows().find(r => r[1] === userId);
  return row ? [Number(row[3]), Number(row[4])] : null;
}
function tally() {
  const counts = [0, 0, 0, 0, 0, 0, 0, 0, 0];
  rows().forEach(r => [r[3], r[4]].forEach(n => { if (n >= 1 && n <= 9) counts[n - 1]++; }));
  return counts;
}
function safe(s) { s = String(s || ''); return /^[=+\-@]/.test(s) ? "'" + s : s; }
function reply(data) {
  return ContentService.createTextOutput(JSON.stringify(data)).setMimeType(ContentService.MimeType.JSON);
}
