// 聚寶盆接元寶：排行榜後端（Google Apps Script，免費）
// 用法：新建一個 Google 試算表 → 擴充功能 → Apps Script → 貼上這整段 →
// 部署 → 新增部署作業 → 類型選「網頁應用程式」→ 執行身分「我」、存取權「所有人」→ 部署，
// 把得到的網址貼到遊戲 index.html 的 CONFIG.API_URL。

const SHEET = '排行榜';
const MAX_SCORE = 20000; // 擋掉不合理的高分

function sheet_() {
  const ss = SpreadsheetApp.openById('1L3gyhDF94lg4htdRa81TpB-tYfWgPNBS4uwzZGUtnuE');
  let sh = ss.getSheetByName(SHEET);
  if (!sh) {
    sh = ss.insertSheet(SHEET);
    sh.appendRow(['id', 'name', 'pic', 'best', 'plays', 'updated']);
  }
  return sh;
}

function rows_() {
  const v = sheet_().getDataRange().getValues();
  v.shift();
  return v.map(r => ({ id: r[0], name: r[1], pic: r[2], score: Number(r[3]) || 0 }))
          .sort((a, b) => b.score - a.score);
}

function json_(o) {
  return ContentService.createTextOutput(JSON.stringify(o)).setMimeType(ContentService.MimeType.JSON);
}

function doGet(e) {
  const top = Math.min(Number(e.parameter.top) || 30, 100);
  return json_({ rows: rows_().slice(0, top) });
}

function doPost(e) {
  const lock = LockService.getScriptLock();
  lock.waitLock(5000);
  try {
    const d = JSON.parse(e.postData.contents);
    const id = String(d.id || '').slice(0, 64);
    const name = String(d.name || '').slice(0, 20);
    const pic = String(d.pic || '').slice(0, 300);
    const score = Math.floor(Number(d.score));
    if (!id || !name || !(score >= 0) || score > MAX_SCORE) return json_({ error: 'bad' });

    const sh = sheet_();
    const ids = sh.getRange(1, 1, sh.getLastRow(), 1).getValues().map(r => r[0]);
    const i = ids.indexOf(id);
    if (i < 1) {
      sh.appendRow([id, name, pic, score, 1, new Date()]);
    } else {
      const row = i + 1;
      const cur = sh.getRange(row, 1, 1, 6).getValues()[0];
      sh.getRange(row, 2, 1, 5).setValues([[name, pic, Math.max(Number(cur[3]) || 0, score), (Number(cur[4]) || 0) + 1, new Date()]]);
    }
    const all = rows_();
    return json_({ ok: true, rank: all.findIndex(r => r.id === id) + 1, total: all.length });
  } finally {
    lock.releaseLock();
  }
}
