// 貼到 Google 試算表的「擴充功能 → Apps Script」
const CHANNEL_ID = '2013174072';   // LINE Login 頻道的 Channel ID（數字）
const FOLDER_NAME = '尾牙投票合照';   // 雲端硬碟資料夾，照片檔名 = 組別編號
const DEFAULT_NAME = 'ＯＯＯ組';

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
  const folder = photoFolder();
  settings.getRange('A3').setValue('合照資料夾（照片檔名 = 組別編號）');
  settings.getRange('B3').setValue(folder.getUrl());
  settings.autoResizeColumn(1);
  settings.setColumnWidth(2, 160);
  const teams = ss.getSheetByName('teams') || ss.insertSheet('teams');
  if (teams.getLastRow() === 0) {
    teams.appendRow(['照片檔名', '組名']);
    for (let n = 1; n <= 9; n++) teams.appendRow([n, DEFAULT_NAME]);
  }
  CacheService.getScriptCache().remove('photos');
}

// 找到或建立合照資料夾，並設為知道連結的人可檢視（網頁才讀得到照片）
function photoFolder() {
  const props = PropertiesService.getScriptProperties();
  const id = props.getProperty('folderId');
  if (id) {
    try {
      const f = DriveApp.getFolderById(id);
      if (!f.isTrashed()) return f;
    } catch (e) {}
  }
  const folder = DriveApp.createFolder(FOLDER_NAME);
  folder.setSharing(DriveApp.Access.ANYONE_WITH_LINK, DriveApp.Permission.VIEW);
  props.setProperty('folderId', folder.getId());
  return folder;
}

// 依檔名（組別編號）找照片；同一組有多張時用最新上傳的。快取 30 秒，避免大家同時讀雲端硬碟
function photos() {
  const cache = CacheService.getScriptCache();
  const hit = cache.get('photos');
  if (hit) return JSON.parse(hit);
  const found = {}, times = {};
  const id = PropertiesService.getScriptProperties().getProperty('folderId');
  if (id) {
    const files = DriveApp.getFolderById(id).getFiles();
    while (files.hasNext()) {
      const f = files.next();
      const m = f.getName().trim().match(/^(\d{1,3})(\.[A-Za-z0-9]+)?$/);
      if (!m || f.getMimeType().indexOf('image/') !== 0) continue;
      const n = Number(m[1]);
      const t = f.getDateCreated().getTime();
      if (t > (times[n] || 0)) { times[n] = t; found[n] = f.getId(); }
    }
  }
  cache.put('photos', JSON.stringify(found), 30);
  return found;
}

// 組別清單：teams 分頁 A 欄是編號、B 欄是組名；組名留空的列不算
function teamIds() {
  const s = sheet('teams');
  const seen = {}, list = [];
  if (!s || s.getLastRow() < 2) return list;
  s.getRange(2, 1, s.getLastRow() - 1, 2).getValues().forEach(r => {
    const n = Number(r[0]);
    if (Number.isInteger(n) && n >= 1 && String(r[1]).trim() && !seen[n]) { seen[n] = true; list.push({ id: n, name: String(r[1]).trim() }); }
  });
  return list;
}

// 投票開放前不回傳照片
function teamList(open) {
  let ids = {};
  if (open) {
    try { ids = photos(); } catch (e) {}   // 讀不到照片時仍可投票
  }
  return teamIds().map(t => ({ id: t.id, name: t.name, photo: ids[t.id] || null }));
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
        const ok = teamIds().map(x => x.id);
        const valid = Array.isArray(t) && t.length === 2 && t[0] !== t[1] &&
          t.every(n => ok.indexOf(n) >= 0);
        if (!valid) return reply({ ok: false, message: '請選 2 個不同的組別' });
        sheet('votes').appendRow([new Date(), user.sub, safe(user.name), t[0], t[1]]);
        SpreadsheetApp.flush();
      } finally {
        lock.releaseLock();
      }
    }

    const revealed = isRevealed();
    // 公布前不回傳票數，懂技術的人也看不到
    const voted = findVote(user.sub);
    const open = revealed || !!voted || Date.now() >= openAt();
    return reply({ ok: true, openAt: openAt(), now: Date.now(), voted: voted, revealed: revealed, counts: revealed ? tally() : null, teams: teamList(open) });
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
  const counts = {};
  teamIds().forEach(t => { counts[t.id] = 0; });
  rows().forEach(r => [r[3], r[4]].forEach(n => { if (n in counts) counts[n]++; }));
  return counts;
}
function safe(s) { s = String(s || ''); return /^[=+\-@]/.test(s) ? "'" + s : s; }
function reply(data) {
  return ContentService.createTextOutput(JSON.stringify(data)).setMimeType(ContentService.MimeType.JSON);
}
