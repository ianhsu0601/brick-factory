/**
 * Brick Factory 積木工廠 — 排行榜＋線上存檔後台（Google Apps Script）v3
 * 更新方式：整段貼上取代舊程式 → 存檔 → 部署 → 管理部署作業 → 編輯（鉛筆）→ 版本：新版本 → 部署
 * 執行身分：我；誰可以存取：任何人。
 *
 * 會用到兩個工作表（第一次執行時自動建立）：
 *   scores：排行榜（每個學號一列，存最新分數）
 *   saves ：線上存檔（學號、暱稱、密碼雜湊、天數、遊戲進度 JSON）
 */
const DEADLINE = new Date('2026-12-25T12:00:00+08:00');   // 12/25（五）中午 12:00 結算
const TOP = 50;

function ss_() { return SpreadsheetApp.getActiveSpreadsheet(); }
function sheet_(name, header) {
  let s = ss_().getSheetByName(name);
  if (!s) { s = ss_().insertSheet(name); s.appendRow(header); s.setFrozenRows(1); }
  return s;
}
const scores_ = () => sheet_('scores', ['更新時間', '暱稱', '學號', '分數', '累計營收', '正確率(%)', '天數']);
const saves_ = () => sheet_('saves', ['更新時間', '學號', '暱稱', '密碼雜湊', '天數', '進度']);

function reply_(o, cb) {
  const body = JSON.stringify(o);
  if (cb && /^[A-Za-z0-9_]{1,64}$/.test(cb)) {
    return ContentService.createTextOutput(cb + '(' + body + ')').setMimeType(ContentService.MimeType.JAVASCRIPT);
  }
  return ContentService.createTextOutput(body).setMimeType(ContentService.MimeType.JSON);
}
function safe_(t) { t = String(t || '').trim().slice(0, 12); return /^[=+\-@]/.test(t) ? "'" + t : t; }
function hash_(sid, pin) {
  return Utilities.computeDigest(Utilities.DigestAlgorithm.SHA_256, 'brick-factory:' + sid + ':' + pin)
    .map(b => ('0' + (b & 255).toString(16)).slice(-2)).join('');
}
function findRow_(s, col, key) {
  const v = s.getDataRange().getValues();
  for (let i = 1; i < v.length; i++) if (String(v[i][col]).toUpperCase() === key) return { row: i + 1, val: v[i] };
  return null;
}
// 合理營收上限：每天最多約 (30+4×天) 塊 × 28 元
function maxRev_(day) { return 28 * (30 * day + 2 * day * (day + 1)) + 1000; }

function top_() {
  return scores_().getDataRange().getValues().slice(1).filter(r => r[2] !== '')
    .map(r => ({ name: String(r[1]).replace(/^'/, ''), sid: String(r[2]), score: Number(r[3]), rev: Number(r[4]), acc: Number(r[5]), day: Number(r[6]) }))
    .sort((a, b) => b.score - a.score).slice(0, TOP);
}

function load_(p) {
  const sid = String(p.sid || '').trim().toUpperCase(), pin = String(p.pin || '');
  if (!/^[A-Z0-9]{4,12}$/.test(sid) || !/^\d{4}$/.test(pin)) return { ok: false, err: 'input' };
  const f = findRow_(saves_(), 1, sid);
  if (!f) return { ok: true, exists: false };
  if (String(f.val[3]) !== hash_(sid, pin)) return { ok: false, err: 'pin' };
  let state = null; try { state = JSON.parse(f.val[5]); } catch (e) {}
  return { ok: true, exists: true, name: String(f.val[2]).replace(/^'/, ''), state };
}

function save_(d) {
  if (new Date() >= DEADLINE) return { ok: false, err: 'closed' };
  const sid = String(d.sid || '').trim().toUpperCase(), pin = String(d.pin || ''), name = safe_(d.name);
  const st = d.state || {}, day = Math.round(Number(st.day)), rev = Math.round(Number(st.rev));
  const okN = Number(st.acc && st.acc.ok), nN = Number(st.acc && st.acc.n);
  if (!/^[A-Z0-9]{4,12}$/.test(sid) || !/^\d{4}$/.test(pin) || !name) return { ok: false, err: 'input' };
  if (!(day >= 1 && day <= 2000) || !(rev >= 0 && rev <= maxRev_(day))) return { ok: false, err: 'range' };
  if (!(nN >= 0 && okN >= 0 && okN <= nN)) return { ok: false, err: 'range' };
  const acc = nN ? Math.round(okN / nN * 1000) / 10 : 0, score = Math.round(rev * acc / 100);
  const json = JSON.stringify(st);
  if (json.length > 20000) return { ok: false, err: 'size' };

  const lock = LockService.getScriptLock(); lock.waitLock(10000);
  try {
    const sv = saves_(), f = findRow_(sv, 1, sid), now = new Date(), h = hash_(sid, pin);
    if (f) {
      if (String(f.val[3]) !== h) return { ok: false, err: 'pin' };
      if (Number(f.val[4]) > day) return { ok: false, err: 'old' };          // 不能用舊進度蓋掉新進度
      sv.getRange(f.row, 1, 1, 6).setValues([[now, sid, name, h, day, json]]);
    } else {
      sv.appendRow([now, sid, name, h, day, json]);
    }
    const sc = scores_(), g = findRow_(sc, 2, sid), rowv = [now, name, sid, score, rev, acc, day];
    if (g) sc.getRange(g.row, 1, 1, 7).setValues([rowv]); else sc.appendRow(rowv);
    return { ok: true, score };
  } finally { lock.releaseLock(); }
}

function doGet(e) {
  const p = (e && e.parameter) || {};
  let out;
  try {
    if (p.action === 'load') out = load_(p);
    else if (p.action === 'save') out = save_(JSON.parse(p.data || '{}'));
    else out = { ok: true, closed: new Date() >= DEADLINE, rows: top_() };
  } catch (err) { out = { ok: false, err: 'server' }; }
  return reply_(out, p.callback);
}
