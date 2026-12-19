/**
 * 車城國小｜永不猜輸的猜拳系統 — GAS 後端
 * 版本：v1.0（2026-12-20）
 * 前端：GitHub Pages（index.html），GET 走 JSONP、POST 走 text/plain
 *
 * 第一次使用：
 *  1. 在試算表「車城國小｜永不猜輸的猜拳系統」→ 擴充功能 → Apps Script，貼上本檔
 *  2. 執行 setup() 一次（授權後會建立 Students、Config 工作表與截圖資料夾）
 *  3. 到 Config 工作表看 teacherPassword（setup 會產生一組 6 位數，可自行改）
 *  4. 部署 → 新增部署作業 → 網頁應用程式：執行身分「我」、存取權「所有人」
 *  5. 把 Web App 網址交給 Claude 填進 index.html 的 GAS_URL
 *  之後改程式：管理部署作業 → 編輯 → 新版本
 */

const SHEET_STUDENTS = 'Students';
const SHEET_CONFIG = 'Config';
const FOLDER_NAME = '車城國小｜永不猜輸的猜拳系統｜第二關截圖';
const TOTAL_STAGES = 5;

const COLUMNS = [
  'studentKey', 'name', 'group', 'step', 'xp', 'completed', 'createdAt', 'lastLogin',
  's1Score', 's2Counts', 's2Checks', 's2Photo',
  'modelUrl', 's3Trials', 's3Correct', 's3Reflect',
  's4Match', 's4Checks',
  'q1', 'q2', 'q3', 'q4', 'q5a', 'q5b', 'q6', 'completedAt'
];
// 學生端可以寫入的欄位（其餘由後端控制）
const WRITABLE = [
  's1Score', 's2Counts', 's2Checks', 's2Photo',
  'modelUrl', 's3Trials', 's3Correct', 's3Reflect',
  's4Match', 's4Checks',
  'q1', 'q2', 'q3', 'q4', 'q5a', 'q5b', 'q6'
];
const PTC_RE = /^ptc\d+$/;
const MODEL_RE = /^https:\/\/teachablemachine\.withgoogle\.com\/models\/[A-Za-z0-9_-]+\/?$/;

/* ---------------- 初始化 ---------------- */
function setup() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  let st = ss.getSheetByName(SHEET_STUDENTS);
  if (!st) st = ss.insertSheet(SHEET_STUDENTS);
  if (st.getLastRow() === 0) {
    st.getRange(1, 1, 1, COLUMNS.length).setValues([COLUMNS]).setFontWeight('bold');
    st.setFrozenRows(1);
  } else {
    // 補上新版本才有的欄位（不動既有資料）
    const head = st.getRange(1, 1, 1, st.getLastColumn()).getValues()[0];
    COLUMNS.forEach(c => { if (head.indexOf(c) < 0) st.getRange(1, st.getLastColumn() + 1).setValue(c).setFontWeight('bold'); });
  }
  st.getRange('A:A').setNumberFormat('@');

  let cf = ss.getSheetByName(SHEET_CONFIG);
  if (!cf) cf = ss.insertSheet(SHEET_CONFIG);
  if (cf.getLastRow() === 0) {
    cf.getRange(1, 1, 1, 3).setValues([['key', 'value', '說明']]).setFontWeight('bold');
  }
  const cfg = readConfig_();
  if (!cfg.teacherPassword) {
    const pw = String(Math.floor(100000 + Math.random() * 900000));
    cf.appendRow(['teacherPassword', pw, '教師主控台密碼，可直接改這格']);
    cf.getRange(cf.getLastRow(), 2).setNumberFormat('@').setValue(pw);
  }
  if (!cfg.folderId) {
    const folder = DriveApp.createFolder(FOLDER_NAME);
    cf.appendRow(['folderId', folder.getId(), '第二關截圖存放資料夾（setup 自動建立，請勿刪除）']);
  }
  Logger.log('setup 完成。教師密碼請看 Config 工作表。');
}

/** 診斷：確認能建立與刪除 Drive 檔案 */
function testDriveAccess() {
  const folder = getFolder_();
  const f = folder.createFile('test.txt', 'ok');
  Logger.log('Drive 可寫入：' + f.getUrl());
  f.setTrashed(true);
}

/* ---------------- 路由 ---------------- */
function doGet(e) {
  const p = (e && e.parameter) || {};
  const cb = String(p.callback || '');
  let out;
  try { out = routeGet_(p); } catch (err) { out = { ok: false, message: '伺服器錯誤：' + err.message }; }
  const json = JSON.stringify(out);
  if (/^[A-Za-z_$][\w$]*$/.test(cb)) {
    return ContentService.createTextOutput(cb + '(' + json + ')').setMimeType(ContentService.MimeType.JAVASCRIPT);
  }
  return ContentService.createTextOutput(json).setMimeType(ContentService.MimeType.JSON);
}

function doPost(e) {
  let out;
  try {
    const data = JSON.parse((e && e.postData && e.postData.contents) || '{}');
    out = routePost_(data);
  } catch (err) { out = { ok: false, message: '伺服器錯誤：' + err.message }; }
  return ContentService.createTextOutput(JSON.stringify(out)).setMimeType(ContentService.MimeType.JSON);
}

function routeGet_(p) {
  switch (p.action) {
    case 'ping': return { ok: true, time: new Date().toISOString() };
    case 'login': return login_(p);
    case 'verifyTeacherPassword': return { ok: checkPw_(p.password) , message: checkPw_(p.password) ? '' : '密碼不對' };
    case 'getStudents':
      if (!checkPw_(p.tpw)) return { ok: false, authError: true, message: '教師密碼已失效，請重新登入' };
      return { ok: true, data: getStudents_() };
    default: return { ok: false, message: '未知的動作' };
  }
}

function routePost_(d) {
  switch (d.action) {
    case 'saveProgress': return saveProgress_(d);
    case 'uploadPhoto': return uploadPhoto_(d);
    case 'resetStudent':
      if (!checkPw_(d.tpw)) return { ok: false, authError: true, message: '教師密碼已失效，請重新登入' };
      return resetStudent_(d);
    default: return { ok: false, message: '未知的動作' };
  }
}

/* ---------------- 學生 ---------------- */
function login_(p) {
  const key = cleanPtc_(p.ptc);
  if (!PTC_RE.test(key)) return { ok: false, message: 'PTC 帳號要以 ptc 開頭、後面接數字' };
  const name = String(p.name || '').trim().slice(0, 20);
  const group = String(p.group || '').trim().slice(0, 10);
  const lock = LockService.getScriptLock(); lock.waitLock(15000);
  try {
    const sh = sheet_(SHEET_STUDENTS);
    const head = header_(sh);
    const row = findRow_(sh, key);
    const now = nowStr_();
    if (row < 0) {
      if (!name) return { ok: false, needName: true, message: '第一次登入要填姓名' };
      const rec = {}; COLUMNS.forEach(c => rec[c] = '');
      Object.assign(rec, { studentKey: key, name: name, group: group, step: 1, xp: 0, completed: false, createdAt: now, lastLogin: now });
      sh.appendRow(head.map(h => rec[h] === undefined ? '' : rec[h]));
      return { ok: true, isNew: true, student: rec };
    }
    const rng = sh.getRange(row, 1, 1, head.length);
    const vals = rng.getValues()[0];
    const rec = toObj_(head, vals);
    rec.lastLogin = now;
    if (group) rec.group = group;
    vals[head.indexOf('lastLogin')] = now;
    if (group) vals[head.indexOf('group')] = group;
    rng.setValues([vals]);
    return { ok: true, isNew: false, student: rec };
  } finally { lock.releaseLock(); }
}

function saveProgress_(d) {
  const key = cleanPtc_(d.studentKey);
  if (!PTC_RE.test(key)) return { ok: false, message: '帳號格式錯誤' };
  const lock = LockService.getScriptLock(); lock.waitLock(15000);
  try {
    const sh = sheet_(SHEET_STUDENTS);
    const head = header_(sh);
    const row = findRow_(sh, key);
    if (row < 0) return { ok: false, message: '找不到這個帳號，請重新登入' };
    const rng = sh.getRange(row, 1, 1, head.length);
    const vals = rng.getValues()[0];
    const set = (k, v) => { const i = head.indexOf(k); if (i >= 0) vals[i] = v; };
    const oldStep = Number(vals[head.indexOf('step')]) || 1;
    const oldXp = Number(vals[head.indexOf('xp')]) || 0;
    // 進度只增不減（老師重設用 resetStudent）
    const step = Math.min(Math.max(oldStep, Number(d.step) || 1), TOTAL_STAGES + 1);
    set('step', step);
    set('xp', Math.max(oldXp, (step - 1) * 100));
    const done = step > TOTAL_STAGES;
    set('completed', done);
    if (done && !vals[head.indexOf('completedAt')]) set('completedAt', nowStr_());
    if (d.group) set('group', String(d.group).slice(0, 10));
    const fields = d.fields || {};
    WRITABLE.forEach(k => {
      if (fields[k] === undefined) return;
      let v = fields[k];
      if (typeof v === 'object') v = JSON.stringify(v);
      v = String(v).slice(0, 3000);
      if (k === 'modelUrl' && v && !MODEL_RE.test(v)) return;
      set(k, v);
    });
    set('lastLogin', nowStr_());
    rng.setValues([vals]);
    return { ok: true, step: step };
  } finally { lock.releaseLock(); }
}

function uploadPhoto_(d) {
  const key = cleanPtc_(d.studentKey);
  if (!PTC_RE.test(key)) return { ok: false, message: '帳號格式錯誤' };
  if (findRow_(sheet_(SHEET_STUDENTS), key) < 0) return { ok: false, message: '找不到這個帳號' };
  const m = String(d.imageBase64 || '').match(/^data:image\/(png|jpeg);base64,(.+)$/);
  if (!m) return { ok: false, message: '圖片格式不對' };
  const bytes = Utilities.base64Decode(m[2]);
  if (bytes.length > 4 * 1024 * 1024) return { ok: false, message: '圖片太大' };
  const ext = m[1] === 'png' ? 'png' : 'jpg';
  const blob = Utilities.newBlob(bytes, 'image/' + m[1], key + '_第二關_' + nowStr_().replace(/[: ]/g, '') + '.' + ext);
  const file = getFolder_().createFile(blob); // 預設只有老師看得到，不開分享
  return { ok: true, url: file.getUrl() };
}

/* ---------------- 教師 ---------------- */
function getStudents_() {
  const sh = sheet_(SHEET_STUDENTS);
  if (sh.getLastRow() < 2) return [];
  const head = header_(sh);
  return sh.getRange(2, 1, sh.getLastRow() - 1, head.length).getValues()
    .filter(r => r[0])
    .map(r => toObj_(head, r));
}

function resetStudent_(d) {
  const key = cleanPtc_(d.studentKey);
  const toStep = Math.min(Math.max(Number(d.toStep) || 1, 1), TOTAL_STAGES);
  const lock = LockService.getScriptLock(); lock.waitLock(15000);
  try {
    const sh = sheet_(SHEET_STUDENTS);
    const head = header_(sh);
    const row = findRow_(sh, key);
    if (row < 0) return { ok: false, message: '找不到這個帳號' };
    const rng = sh.getRange(row, 1, 1, head.length);
    const vals = rng.getValues()[0];
    vals[head.indexOf('step')] = toStep;
    vals[head.indexOf('xp')] = (toStep - 1) * 100;
    vals[head.indexOf('completed')] = false;
    vals[head.indexOf('completedAt')] = '';
    rng.setValues([vals]);
    return { ok: true };
  } finally { lock.releaseLock(); }
}

/* ---------------- 工具 ---------------- */
function sheet_(name) {
  const sh = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(name);
  if (!sh) throw new Error('找不到工作表 ' + name + '，請先執行 setup()');
  return sh;
}
function header_(sh) { return sh.getRange(1, 1, 1, sh.getLastColumn()).getValues()[0].map(String); }
function findRow_(sh, key) {
  const n = sh.getLastRow();
  if (n < 2) return -1;
  const keys = sh.getRange(2, 1, n - 1, 1).getValues();
  for (let i = 0; i < keys.length; i++) if (String(keys[i][0]).trim().toLowerCase() === key) return i + 2;
  return -1;
}
function toObj_(head, vals) {
  const o = {};
  head.forEach((h, i) => { const v = vals[i]; o[h] = v instanceof Date ? Utilities.formatDate(v, 'Asia/Taipei', 'yyyy-MM-dd HH:mm') : v; });
  return o;
}
function cleanPtc_(v) { return String(v || '').trim().toLowerCase().split('@')[0]; }
function nowStr_() { return Utilities.formatDate(new Date(), 'Asia/Taipei', 'yyyy-MM-dd HH:mm:ss'); }
function readConfig_() {
  const cf = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(SHEET_CONFIG);
  const o = {};
  if (!cf || cf.getLastRow() < 2) return o;
  cf.getRange(2, 1, cf.getLastRow() - 1, 2).getValues().forEach(r => { if (r[0]) o[String(r[0]).trim()] = String(r[1]).trim(); });
  return o;
}
function checkPw_(pw) {
  const real = readConfig_().teacherPassword;
  return !!real && String(pw || '') === real;
}
function getFolder_() {
  const id = readConfig_().folderId;
  if (!id) throw new Error('尚未建立截圖資料夾，請先執行 setup()');
  return DriveApp.getFolderById(id);
}
