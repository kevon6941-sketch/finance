/**
 * 我的開銷統計 — Google Apps Script 後端
 * 資料存在這份試算表的「_data」工作表（隱藏），
 * 另外會同步產生「每月收支」「國泰證券」兩張可直接閱讀的工作表。
 *
 * 網頁可以從兩個地方打開，讀寫的都是這份試算表：
 *   1. 這個 Apps Script 的網址（/exec）
 *   2. GitHub 上的 App 版（透過下面的 doPost 存取資料）
 * 兩邊都必須輸入 ACCESS_KEY 才能讀寫資料。
 */

// ▼▼▼ 存取金鑰：請改成只有你知道的一串文字（建議 20 個字以上，英文大小寫＋數字）▼▼▼
const ACCESS_KEY = '請改成你自己的金鑰';
// ▲▲▲ 改完要「部署 → 管理部署作業 → 新版本」才會生效 ▲▲▲

const DATA_SHEET = '_data';
const BACKUP_SHEET = '_backup';
const BACKUP_KEEP = 30;          // 保留最近 30 份
const BACKUP_EVERY_MS = 20 * 60 * 60 * 1000; // 距離上次備份超過 20 小時，下一次儲存前就先備份
const CHUNK = 40000; // 每格最多 50,000 字元，保留餘裕

// 選填：手動指定瀏覽器分頁圖示網址。留空時，會自動使用網頁「預算設定 → 網址」裡填的啟動頁網址 + favicon.png
const FAVICON_URL = 'https://kevon6941-sketch.github.io/finance/favicon.png';

// ═══ 對外入口（只有這幾個函式能從網頁呼叫，其他都有金鑰保護）═══
const API_FUNCS = {
  loadStore: function () { return loadStore_(); },
  getUpdatedAt: function () { return getUpdatedAt_(); },
  saveStore: function (json, base, force) { return saveStore_(json, base, force); },
  clearStore: function () { return clearStore_(); },
  listBackups: function () { return listBackups_(); },
  getBackup: function (id) { return getBackup_(id); },
  backupNowManual: function () { return backupNow_(); },
  getAppUrl: function () { return ScriptApp.getService().getUrl(); },
  ping: function () { return true; }
};
const FAIL_LIMIT = 20;            // 10 分鐘內金鑰錯 20 次就暫時鎖住
const FAIL_WINDOW_SEC = 600;

function checkKey_(key) {
  if (!ACCESS_KEY || ACCESS_KEY === '請改成你自己的金鑰' || ACCESS_KEY.length < 8) throw new Error('no_key_set');
  const cache = CacheService.getScriptCache();
  const fails = Number(cache.get('key_fails')) || 0;
  if (fails >= FAIL_LIMIT) throw new Error('locked');
  if (String(key || '') !== ACCESS_KEY) {
    cache.put('key_fails', String(fails + 1), FAIL_WINDOW_SEC);
    throw new Error('bad_key');
  }
}

function dispatch_(key, fn, args) {
  checkKey_(key);
  const f = API_FUNCS[fn];
  if (!f) throw new Error('unknown_fn');
  return f.apply(null, Array.isArray(args) ? args : []);
}

/** 給 Apps Script 網頁（/exec）用：google.script.run.rpc(金鑰, 函式名, 參數) */
function rpc(key, fn, args) {
  return dispatch_(key, fn, args);
}

/** 給 GitHub App 版用：POST { key, fn, args } → { ok, result | error } */
function doPost(e) {
  let out;
  try {
    const body = JSON.parse((e && e.postData && e.postData.contents) || '{}');
    out = { ok: true, result: dispatch_(body.key, body.fn, body.args) };
  } catch (err) {
    out = { ok: false, error: String((err && err.message) || err) };
  }
  return ContentService.createTextOutput(JSON.stringify(out)).setMimeType(ContentService.MimeType.JSON);
}

function doGet() {
  const out = HtmlService.createHtmlOutputFromFile('index')
    .setTitle('我的開銷統計')
    .addMetaTag('viewport', 'width=device-width, initial-scale=1');
  const icon = FAVICON_URL || launcherFavicon_();
  if (icon) { try { out.setFaviconUrl(icon); } catch (e) { console.error(e); } }
  return out;
}

function launcherFavicon_() {
  try {
    const r = loadStore_();
    if (!r) return '';
    const u = ((JSON.parse(r.json).settings || {}).launcherUrl || '').trim();
    if (!/^https:\/\//.test(u)) return '';
    return u.replace(/[^/]*$/, '') + 'favicon.png';
  } catch (e) { return ''; }
}

function getDataSheet_() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  let sh = ss.getSheetByName(DATA_SHEET);
  if (!sh) {
    sh = ss.insertSheet(DATA_SHEET);
    sh.hideSheet();
  }
  return sh;
}

/** 讀取資料：回傳 { json, updatedAt } 或 null */
function loadStore_() {
  const sh = getDataSheet_();
  const last = sh.getLastRow();
  if (last < 2) return null;
  const vals = sh.getRange(1, 1, last, 1).getDisplayValues();
  const updatedAt = Number(vals[0][0]) || 0;
  const json = vals.slice(1).map(function (r) { return r[0]; }).join('');
  if (!json) return null;
  return { json: json, updatedAt: updatedAt };
}

/** 目前試算表資料的版本時間（給各裝置檢查有沒有新資料） */
function getUpdatedAt_() {
  const sh = getDataSheet_();
  if (sh.getLastRow() < 1) return 0;
  return Number(sh.getRange(1, 1).getDisplayValue()) || 0;
}

/**
 * 儲存資料。base = 這台裝置上次讀到的版本時間。
 * 如果試算表已被其他裝置更新（版本比 base 新）且沒有 force，就不寫入，回傳 { conflict: true }。
 */
function saveStore_(json, base, force) {
  JSON.parse(json); // 格式不對就直接丟錯，不寫入
  const lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try {
    const current = getUpdatedAt_();
    if (!force && base && current > Number(base)) {
      return { conflict: true, updatedAt: current };
    }
    try { backupIfDue_(); } catch (e) { console.error(e); }
    const sh = getDataSheet_();
    const updatedAt = Math.max(Date.now(), current + 1);
    const rows = [[String(updatedAt)]];
    for (let i = 0; i < json.length; i += CHUNK) rows.push([json.slice(i, i + CHUNK)]);
    sh.clearContents();
    const range = sh.getRange(1, 1, rows.length, 1);
    range.setNumberFormat('@'); // 純文字，避免被當成數字或公式
    range.setValues(rows);
    try { writeReadable_(JSON.parse(json)); } catch (e) { console.error(e); }
    return { updatedAt: updatedAt };
  } finally {
    lock.releaseLock();
  }
}

// ═══ 自動備份 ═══
function getBackupSheet_() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  let sh = ss.getSheetByName(BACKUP_SHEET);
  if (!sh) { sh = ss.insertSheet(BACKUP_SHEET); sh.hideSheet(); }
  return sh;
}

/** 把目前 _data 的內容存成一份備份（第 1 欄時間、第 2 欄資料版本、第 3 欄起為資料） */
function backupNow_() {
  const cur = loadStore_();
  if (!cur || !cur.json) return false;
  const sh = getBackupSheet_();
  const row = [String(Date.now()), String(cur.updatedAt || 0)];
  for (let i = 0; i < cur.json.length; i += CHUNK) row.push(cur.json.slice(i, i + CHUNK));
  const r = sh.getLastRow() + 1;
  const range = sh.getRange(r, 1, 1, row.length);
  range.setNumberFormat('@');
  range.setValues([row]);
  const extra = sh.getLastRow() - BACKUP_KEEP;
  if (extra > 0) sh.deleteRows(1, extra);
  return true;
}

function backupIfDue_() {
  const sh = getBackupSheet_();
  const last = sh.getLastRow();
  const lastTime = last ? Number(sh.getRange(last, 1).getDisplayValue()) || 0 : 0;
  if (Date.now() - lastTime >= BACKUP_EVERY_MS) backupNow_();
}

/** 列出備份（新的在前）：[{ id, time, size }] */
function listBackups_() {
  const sh = getBackupSheet_();
  const last = sh.getLastRow();
  if (!last) return [];
  const cols = Math.max(2, sh.getLastColumn());
  const vals = sh.getRange(1, 1, last, cols).getDisplayValues();
  return vals.map(function (r, i) {
    return { id: i + 1, time: Number(r[0]) || 0, size: r.slice(2).join('').length };
  }).filter(function (b) { return b.time; }).reverse();
}

/** 取出某一份備份的資料（還原由網頁確認後再儲存） */
function getBackup_(id) {
  const sh = getBackupSheet_();
  const cols = Math.max(2, sh.getLastColumn());
  const r = sh.getRange(Number(id), 1, 1, cols).getDisplayValues()[0];
  const json = r.slice(2).join('');
  JSON.parse(json);
  return { json: json, time: Number(r[0]) || 0 };
}

function clearStore_() {
  try { backupNow_(); } catch (e) { console.error(e); }
  getDataSheet_().clearContents();
}

/** 產生方便在試算表裡直接看的工作表（僅供閱讀，修改請用網頁） */
function writeReadable_(store) {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const n = function (v) { return Number(v) || 0; };

  if (Array.isArray(store.monthly)) {
    const custom = Array.isArray(store.customItems) ? store.customItems : [];
    const head = ['月份', '薪資收入', '交通津貼', '基金配息', '年終分紅', '生活支出', '其他支出', '水費', '電費', '房貸', '信貸', '車貸']
      .concat(custom.map(function (c) { return c.name + (c.sign === '+' ? '(+)' : '(-)'); }))
      .concat(['收支', '備註']);
    const rows = store.monthly.map(function (m) {
      let inc = n(m.salary) + n(m.transport) + n(m.fund) + n(m.bonus);
      let exp = n(m.living) + n(m.detail) + n(m.water) + n(m.elec) + n(m.mortgage) + n(m.credit) + n(m.car);
      const extra = custom.map(function (c) {
        const v = n(m[c.id]);
        if (c.sign === '+') inc += v; else exp += v;
        return v;
      });
      return ["'" + m.date, n(m.salary), n(m.transport), n(m.fund), n(m.bonus), n(m.living), n(m.detail), n(m.water), n(m.elec),
              n(m.mortgage), n(m.credit), n(m.car)].concat(extra).concat([inc - exp, m.memo || '']);
    });
    writeTable_(ss, '每月收支', head, rows);
  }

  if (Array.isArray(store.securities)) {
    const head = ['年度', 'Q1', 'Q2', 'Q3', 'Q4', '美股', '股利', '小計'];
    const rows = store.securities.map(function (s) {
      const t = n(s.q1) + n(s.q2) + n(s.q3) + n(s.q4) + n(s.us) + n(s.div);
      return [s.year, n(s.q1), n(s.q2), n(s.q3), n(s.q4), n(s.us), n(s.div), t];
    });
    writeTable_(ss, '國泰證券', head, rows);
  }
}

function writeTable_(ss, name, head, rows) {
  let sh = ss.getSheetByName(name);
  if (!sh) sh = ss.insertSheet(name);
  sh.clearContents();
  const data = [head].concat(rows);
  sh.getRange(1, 1, data.length, head.length).setValues(data);
  sh.getRange(1, 1, 1, head.length).setFontWeight('bold').setBackground('#edf2ff');
  if (rows.length) sh.getRange(2, 2, rows.length, head.length - 1).setNumberFormat('#,##0;-#,##0');
  sh.setFrozenRows(1);
}
