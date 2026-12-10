/**
 * Brick Factory 積木工廠 — 排行榜後台（Google Apps Script）
 * 貼到「擴充功能 → Apps Script」，然後「部署 → 新增部署作業 → 網頁應用程式」
 * 執行身分：我；誰可以存取：任何人。
 */
const SHEET = 'scores';
const MAX_REV = 10000;      // 5 天總營收的合理上限，超過視為假資料
const TOP = 50;             // 排行榜回傳幾名

function sheet_() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  let s = ss.getSheetByName(SHEET);
  if (!s) {
    s = ss.insertSheet(SHEET);
    s.appendRow(['時間', '暱稱', '學號', '分數', '營收', '正確率(%)']);
    s.setFrozenRows(1);
  }
  return s;
}

function json_(o) {
  return ContentService.createTextOutput(JSON.stringify(o)).setMimeType(ContentService.MimeType.JSON);
}

// 防止有人在暱稱裡塞試算表公式
function safe_(t) {
  t = String(t || '').trim().slice(0, 12);
  return /^[=+\-@]/.test(t) ? "'" + t : t;
}

function doGet() {
  const rows = sheet_().getDataRange().getValues().slice(1)
    .filter(r => r[2] !== '')
    .map(r => ({ name: String(r[1]).replace(/^'/, ''), sid: String(r[2]), score: Number(r[3]), rev: Number(r[4]), acc: Number(r[5]) }))
    .sort((a, b) => b.score - a.score)
    .slice(0, TOP);
  return json_({ ok: true, rows });
}

function doPost(e) {
  let d;
  try { d = JSON.parse(e.postData.contents); } catch (err) { return json_({ ok: false, err: 'json' }); }
  const name = safe_(d.name);
  const sid = String(d.sid || '').trim().toUpperCase();
  const rev = Math.round(Number(d.rev));
  const acc = Number(d.acc);
  const score = Math.round(Number(d.score));

  // 基本檢查
  if (!name) return json_({ ok: false, err: 'name' });
  if (!/^[A-Z0-9]{4,12}$/.test(sid)) return json_({ ok: false, err: 'sid' });
  if (!(rev >= 0 && rev <= MAX_REV) || !(acc >= 0 && acc <= 100)) return json_({ ok: false, err: 'range' });
  if (Math.abs(score - Math.round(rev * acc / 100)) > 2) return json_({ ok: false, err: 'score' });

  const lock = LockService.getScriptLock();
  lock.waitLock(10000);
  try {
    const s = sheet_();
    const v = s.getDataRange().getValues();
    for (let i = 1; i < v.length; i++) {
      if (String(v[i][2]).toUpperCase() === sid) {          // 同一學號只留最高分
        if (Number(v[i][3]) >= score) return json_({ ok: true, kept: true });
        s.getRange(i + 1, 1, 1, 6).setValues([[new Date(), name, sid, score, rev, acc]]);
        return json_({ ok: true });
      }
    }
    s.appendRow([new Date(), name, sid, score, rev, acc]);
    return json_({ ok: true });
  } finally {
    lock.releaseLock();
  }
}
