/**
 * Brick Factory 積木工廠 — 排行榜後台（Google Apps Script）
 * 貼到「擴充功能 → Apps Script」，然後「部署 → 管理部署作業 → 編輯 → 版本：新版本 → 部署」
 * 執行身分：我；誰可以存取：任何人。
 */
const SHEET = 'scores';
const MAX_REV = 10000;                                    // 5 天總營收的合理上限，超過視為假資料
const TOP = 50;                                           // 排行榜回傳幾名
const DEADLINE = new Date('2026-12-25T12:00:00+08:00');   // 12/25（五）中午 12:00 截止上傳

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

// 有 callback 參數就回 JSONP（遊戲用這個，Safari 也能讀），沒有就回一般 JSON
function reply_(o, cb) {
  const body = JSON.stringify(o);
  if (cb && /^[A-Za-z0-9_]{1,64}$/.test(cb)) {
    return ContentService.createTextOutput(cb + '(' + body + ')').setMimeType(ContentService.MimeType.JAVASCRIPT);
  }
  return ContentService.createTextOutput(body).setMimeType(ContentService.MimeType.JSON);
}

// 防止有人在暱稱裡塞試算表公式
function safe_(t) {
  t = String(t || '').trim().slice(0, 12);
  return /^[=+\-@]/.test(t) ? "'" + t : t;
}

function top_() {
  return sheet_().getDataRange().getValues().slice(1)
    .filter(r => r[2] !== '')
    .map(r => ({ name: String(r[1]).replace(/^'/, ''), sid: String(r[2]), score: Number(r[3]), rev: Number(r[4]), acc: Number(r[5]) }))
    .sort((a, b) => b.score - a.score)
    .slice(0, TOP);
}

function submit_(d) {
  if (new Date() >= DEADLINE) return { ok: false, err: 'closed' };
  const name = safe_(d.name);
  const sid = String(d.sid || '').trim().toUpperCase();
  const rev = Math.round(Number(d.rev));
  const acc = Number(d.acc);
  const score = Math.round(Number(d.score));

  // 基本檢查
  if (!name) return { ok: false, err: 'name' };
  if (!/^[A-Z0-9]{4,12}$/.test(sid)) return { ok: false, err: 'sid' };
  if (!(rev >= 0 && rev <= MAX_REV) || !(acc >= 0 && acc <= 100)) return { ok: false, err: 'range' };
  if (Math.abs(score - Math.round(rev * acc / 100)) > 2) return { ok: false, err: 'score' };

  const lock = LockService.getScriptLock();
  lock.waitLock(10000);
  try {
    const s = sheet_();
    const v = s.getDataRange().getValues();
    for (let i = 1; i < v.length; i++) {
      if (String(v[i][2]).toUpperCase() === sid) {          // 同一學號只留最高分
        if (Number(v[i][3]) >= score) return { ok: true, kept: true };
        s.getRange(i + 1, 1, 1, 6).setValues([[new Date(), name, sid, score, rev, acc]]);
        return { ok: true };
      }
    }
    s.appendRow([new Date(), name, sid, score, rev, acc]);
    return { ok: true };
  } finally {
    lock.releaseLock();
  }
}

function doGet(e) {
  const p = (e && e.parameter) || {};
  if (p.action === 'submit') {
    let d;
    try { d = JSON.parse(p.data || '{}'); } catch (err) { return reply_({ ok: false, err: 'json' }, p.callback); }
    return reply_(submit_(d), p.callback);
  }
  return reply_({ ok: true, closed: new Date() >= DEADLINE, rows: top_() }, p.callback);
}

function doPost(e) {
  let d;
  try { d = JSON.parse(e.postData.contents); } catch (err) { return reply_({ ok: false, err: 'json' }); }
  return reply_(submit_(d));
}
