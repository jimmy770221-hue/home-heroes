/**
 * 家事小英雄 後端（Google Apps Script）
 * 綁定在「家事小英雄_資料庫」試算表。部署為網頁應用程式：執行身分＝我、存取權＝任何人。
 */
var VERSION = 'v9';
var TZ = 'Asia/Taipei';
var SHEET_ID = '1gxRxD0pm9gcxui_Z0upFfw0IuaaBvWJsw_7n1rtuQgk'; // 家事小英雄_資料庫

var TABLES = {
  users:       { name: '帳號',     cols: ['id','role','name','account','pwHash','salt','color','emoji','order','active','createdAt','status'] },
  tasks:       { name: '任務',     cols: ['id','kidIds','title','points','period','emoji','order','active','days','important'] },
  penalties:   { name: '扣分項目', cols: ['id','title','points','emoji','order','active'] },
  rewards:     { name: '禮物',     cols: ['id','title','cost','emoji','order','active'] },
  submissions: { name: '登記',     cols: ['id','kidId','date','taskId','title','points','status','submittedAt','reviewedAt','reviewer','note'] },
  ledger:      { name: '點數紀錄', cols: ['id','kidId','date','type','title','points','by','at','refId'] },
  redemptions: { name: '兌換申請', cols: ['id','kidId','rewardId','title','cost','status','requestedAt','decidedAt','by'] },
  vacations:   { name: '寒暑假',   cols: ['id','name','start','end'] },
  settings:    { name: '設定',     cols: ['key','value'] },
  semesters:   { name: '學期',     cols: ['id','name','start','end'] },
  holidays:    { name: '國定假日', cols: ['id','date','name','type'] }
};

/* ---------------- 入口 ---------------- */
/** 第一次部署前在編輯器按「執行」這個函式，完成授權並建立工作表 */
function init() { ensureSheets(); Logger.log('完成'); }

function doGet(e) {
  return out({ ok: true, app: '家事小英雄', version: VERSION });
}

function doPost(e) {
  var req;
  try { req = JSON.parse(e.postData.contents); } catch (err) { return out({ ok: false, error: '資料格式錯誤' }); }
  try {
    return out(handle(req));
  } catch (err) {
    return out({ ok: false, error: String(err && err.message || err) });
  }
}

function out(obj) {
  return ContentService.createTextOutput(JSON.stringify(obj)).setMimeType(ContentService.MimeType.JSON);
}

var WRITE_ACTIONS = {
  setup:1, register:1, submit:1, requestRedeem:1, cancelRedeem:1, changePassword:1,
  review:1, penalty:1, saveTask:1, deleteTask:1, reorderTasks:1, savePenalty:1, deletePenalty:1,
  saveReward:1, deleteReward:1, decideRedeem:1, directRedeem:1, saveKid:1, deleteKid:1,
  saveVacation:1, deleteVacation:1, setMode:1, setSettings:1, undoLedger:1, resetInvite:1, deleteParent:1, approveUser:1, redeemFree:1, saveSemester:1, deleteSemester:1, saveHoliday:1, deleteHoliday:1
};

function handle(req) {
  var a = req.action;
  ensureSheets();
  if (a === 'status') return statusInfo();
  if (a === 'view') return load(null, req.knownVer);
  if (a === 'login') return login(req);
  var lock = null;
  if (WRITE_ACTIONS[a]) { lock = LockService.getScriptLock(); lock.waitLock(25000); }
  try {
    if (a === 'setup') return setupFamily(req);
    if (a === 'register') return applyAccount(req);
    var me = auth(req.token);
    var r;
    switch (a) {
      case 'load': return load(me, req.knownVer);
      case 'changePassword': r = changePassword(me, req); break;
      case 'submit': r = submit(me, req); break;
      case 'requestRedeem': kidOnly(me); r = requestRedeem(me, req); break;
      case 'cancelRedeem': kidOnly(me); r = cancelRedeem(me, req); break;
      default:
        parentOnly(me);
        switch (a) {
          case 'review': r = review(me, req); break;
          case 'penalty': r = penalty(me, req); break;
          case 'saveTask': r = saveItem('tasks', req.item, ['kidIds','title','points','period','emoji','days','important']); break;
          case 'deleteTask': r = deleteById('tasks', req.id); break;
          case 'reorderTasks': r = reorderTasks(req); break;
          case 'savePenalty': r = saveItem('penalties', req.item, ['title','points','emoji']); break;
          case 'deletePenalty': r = deleteById('penalties', req.id); break;
          case 'saveReward': r = saveItem('rewards', req.item, ['title','cost','emoji']); break;
          case 'deleteReward': r = deleteById('rewards', req.id); break;
          case 'decideRedeem': r = decideRedeem(me, req); break;
          case 'directRedeem': r = directRedeem(me, req); break;
          case 'redeemFree': r = redeemFree(me, req); break;
          case 'saveSemester': r = saveSemester(req); break;
          case 'deleteSemester': r = deleteById('semesters', req.id); break;
          case 'saveHoliday': r = saveHoliday(req); break;
          case 'deleteHoliday': r = deleteById('holidays', req.id); break;
          case 'saveKid': r = saveKid(me, req); break;
          case 'deleteKid': r = deleteKid(me, req); break;
          case 'saveVacation': r = saveVacation(req); break;
          case 'deleteVacation': r = deleteById('vacations', req.id); break;
          case 'setMode': r = setSetting('modeOverride', req.mode); break;
          case 'setSettings': if (req.familyName != null) setSetting('familyName', String(req.familyName).slice(0, 30)); r = { ok: true }; break;
          case 'undoLedger': r = undoLedger(me, req); break;
          case 'resetInvite': setSetting('inviteCode', makeCode()); r = { ok: true }; break;
          case 'deleteParent': r = deleteParent(me, req); break;
          case 'approveUser': r = approveUser(me, req); break;
          default: throw new Error('未知的動作：' + a);
        }
    }
    bump();
    r = r || { ok: true };
    _cache = {};
    try { r.data = load(me, null); } catch (e) {}
    return r;
  } finally {
    if (lock) lock.releaseLock();
  }
}

/* ---------------- 試算表工具 ---------------- */
var _ss = null;
function ss() {
  if (_ss) return _ss;
  _ss = SpreadsheetApp.openById(SHEET_ID);
  return _ss;
}

var _ensured = false;
function ensureSheets() {
  if (_ensured) return;
  var props = PropertiesService.getScriptProperties();
  if (props.getProperty('SHEETS_OK') === VERSION) { _ensured = true; return; }
  var book = ss();
  for (var k in TABLES) {
    var t = TABLES[k];
    var sh = book.getSheetByName(t.name);
    if (!sh) {
      sh = book.insertSheet(t.name);
      sh.getRange(1, 1, Math.max(sh.getMaxRows(), 2), t.cols.length).setNumberFormat('@');
      sh.getRange(1, 1, 1, t.cols.length).setValues([t.cols]).setFontWeight('bold').setBackground('#fde68a');
      sh.setFrozenRows(1);
      if (k === 'holidays') seedHolidays(sh);
    } else {
      var head = sh.getRange(1, 1, 1, t.cols.length).getValues()[0];
      if (head.join('|') !== t.cols.join('|')) {
        sh.getRange(1, 1, Math.max(sh.getMaxRows(), 2), t.cols.length).setNumberFormat('@');
        sh.getRange(1, 1, 1, t.cols.length).setValues([t.cols]).setFontWeight('bold').setBackground('#fde68a');
      }
    }
  }
  var def = book.getSheetByName('工作表1') || book.getSheetByName('Sheet1');
  if (def && book.getSheets().length > 1 && def.getLastRow() === 0) book.deleteSheet(def);
  props.setProperty('SHEETS_OK', VERSION);
  _ensured = true;
}

var _cache = {};
function readAll(key) {
  if (_cache[key]) return _cache[key];
  var t = TABLES[key];
  var sh = ss().getSheetByName(t.name);
  var last = sh.getLastRow();
  var rows = [];
  if (last >= 2) {
    var vals = sh.getRange(2, 1, last - 1, t.cols.length).getValues();
    for (var i = 0; i < vals.length; i++) {
      var o = { _row: i + 2 };
      var empty = true;
      for (var j = 0; j < t.cols.length; j++) {
        var v = vals[i][j];
        if (v instanceof Date) v = Utilities.formatDate(v, TZ, 'yyyy-MM-dd');
        if (v !== '' && v != null) empty = false;
        o[t.cols[j]] = v === null ? '' : v;
      }
      if (!empty) rows.push(o);
    }
  }
  _cache[key] = rows;
  return rows;
}

function rowValues(key, o) {
  return TABLES[key].cols.map(function (c) { var v = o[c]; return v == null ? '' : String(v); });
}

function insertRows(key, objs) {
  if (!objs.length) return;
  var t = TABLES[key];
  var sh = ss().getSheetByName(t.name);
  var start = sh.getLastRow() + 1;
  var rng = sh.getRange(start, 1, objs.length, t.cols.length);
  rng.setNumberFormat('@');
  rng.setValues(objs.map(function (o) { return rowValues(key, o); }));
  delete _cache[key];
}

function updateRow(key, o) {
  var t = TABLES[key];
  var sh = ss().getSheetByName(t.name);
  var rng = sh.getRange(o._row, 1, 1, t.cols.length);
  rng.setNumberFormat('@');
  rng.setValues([rowValues(key, o)]);
  delete _cache[key];
}

function deleteRowsOf(key, rowsNums) {
  var sh = ss().getSheetByName(TABLES[key].name);
  rowsNums.sort(function (a, b) { return b - a; }).forEach(function (r) { sh.deleteRow(r); });
  delete _cache[key];
}

function findById(key, id) {
  var rows = readAll(key);
  for (var i = 0; i < rows.length; i++) if (String(rows[i].id) === String(id)) return rows[i];
  return null;
}

function strip(o) { var c = {}; for (var k in o) if (k !== '_row') c[k] = o[k]; return c; }
function num(v) { var n = Number(v); return isNaN(n) ? 0 : n; }
function uid(p) { return (p || '') + Date.now().toString(36) + Math.random().toString(36).slice(2, 6); }
function nowStr() { return Utilities.formatDate(new Date(), TZ, 'yyyy-MM-dd HH:mm:ss'); }
function today() { return Utilities.formatDate(new Date(), TZ, 'yyyy-MM-dd'); }
function addDays(d, n) { var x = new Date(d + 'T12:00:00+08:00'); x.setDate(x.getDate() + n); return Utilities.formatDate(x, TZ, 'yyyy-MM-dd'); }

/* ---------------- 設定 / 版本 ---------------- */
function getSettings() {
  var s = {};
  readAll('settings').forEach(function (r) { s[r.key] = r.value; });
  return s;
}
function setSetting(key, value) {
  var rows = readAll('settings');
  for (var i = 0; i < rows.length; i++) if (rows[i].key === key) { rows[i].value = value; updateRow('settings', rows[i]); return { ok: true }; }
  insertRows('settings', [{ key: key, value: value }]);
  return { ok: true };
}
function bump() {
  var p = PropertiesService.getScriptProperties();
  var v = num(p.getProperty('VER')) + 1;
  p.setProperty('VER', String(v));
  return v;
}
function curVer() { return num(PropertiesService.getScriptProperties().getProperty('VER')); }
function makeCode() { var s = ''; for (var i = 0; i < 6; i++) s += Math.floor(Math.random() * 10); return s; }

/* ---------------- 學期／平假日 ---------------- */
// 2026（115年）、2027（116年）政府行政機關辦公日曆表的放假日（含補假）
var TW_HOLIDAYS = [
  ['2026-01-01','開國紀念日'],
  ['2026-02-14','春節'],['2026-02-15','春節'],['2026-02-16','除夕'],['2026-02-17','春節'],['2026-02-18','春節'],['2026-02-19','春節'],['2026-02-20','春節（補假）'],['2026-02-21','春節'],['2026-02-22','春節'],
  ['2026-02-27','和平紀念日（補假）'],['2026-02-28','和平紀念日'],
  ['2026-04-03','兒童節（補假）'],['2026-04-04','兒童節'],['2026-04-05','清明節'],['2026-04-06','清明節（補假）'],
  ['2026-05-01','勞動節'],['2026-06-19','端午節'],
  ['2026-09-25','中秋節'],['2026-09-28','教師節'],
  ['2026-10-09','國慶日（補假）'],['2026-10-10','國慶日'],
  ['2026-10-25','臺灣光復節'],['2026-10-26','臺灣光復節（補假）'],
  ['2026-12-25','行憲紀念日'],
  ['2027-01-01','開國紀念日'],
  ['2027-02-04','春節'],['2027-02-05','除夕'],['2027-02-06','春節'],['2027-02-07','春節'],['2027-02-08','春節'],['2027-02-09','春節（補假）'],['2027-02-10','春節（補假）'],
  ['2027-02-28','和平紀念日'],['2027-03-01','和平紀念日（補假）'],
  ['2027-04-04','兒童節'],['2027-04-05','清明節'],['2027-04-06','兒童節（補假）'],
  ['2027-04-30','勞動節（補假）'],['2027-05-01','勞動節'],
  ['2027-06-09','端午節'],['2027-09-15','中秋節'],['2027-09-28','教師節'],
  ['2027-10-10','國慶日'],['2027-10-11','國慶日（補假）'],
  ['2027-10-25','臺灣光復節'],
  ['2027-12-24','行憲紀念日（補假）'],['2027-12-25','行憲紀念日'],
  ['2027-12-31','開國紀念日（補假）']
];
function seedHolidays(sh) {
  var rows = TW_HOLIDAYS.map(function (h, i) { return ['h' + i + Date.now().toString(36), h[0], h[1], 'off']; });
  var rng = sh.getRange(2, 1, rows.length, 4);
  rng.setNumberFormat('@');
  rng.setValues(rows);
}
function weekdayOf(date) { var p = String(date).split('-'); return new Date(Date.UTC(+p[0], +p[1] - 1, +p[2])).getUTCDay(); }
function dayInfo(date) {
  var h = readAll('holidays').filter(function (x) { return x.date === date; })[0];
  if (h && h.type === 'work') return { type: 'weekday', name: h.name || '補班' };
  if (h) return { type: 'holiday', name: h.name || '假日' };
  var w = weekdayOf(date);
  return { type: (w === 0 || w === 6) ? 'holiday' : 'weekday', name: '' };
}
function semesterOf(date) {
  var list = readAll('semesters');
  for (var i = 0; i < list.length; i++) if (list[i].start && list[i].end && date >= String(list[i].start) && date <= String(list[i].end)) return list[i];
  return null;
}
function saveSemester(req) {
  var v = req.item || {};
  var re = /^\d{4}-\d{2}-\d{2}$/;
  if (!re.test(String(v.start)) || !re.test(String(v.end))) throw new Error('請選擇開學日和最後一天');
  if (v.end < v.start) throw new Error('最後一天要在開學日之後');
  var name = String(v.name || '').trim() || '學期';
  if (v.id) {
    var o = findById('semesters', v.id);
    if (!o) throw new Error('找不到資料');
    o.name = name; o.start = v.start; o.end = v.end;
    updateRow('semesters', o);
  } else {
    insertRows('semesters', [{ id: uid('m'), name: name, start: v.start, end: v.end }]);
  }
  setSetting('modeOverride', 'auto');
  return { ok: true };
}
function saveHoliday(req) {
  var v = req.item || {};
  if (!/^\d{4}-\d{2}-\d{2}$/.test(String(v.date))) throw new Error('請選擇日期');
  var name = String(v.name || '').trim() || '假日';
  var type = v.type === 'work' ? 'work' : 'off';
  var old = readAll('holidays').filter(function (x) { return x.date === v.date; })[0];
  if (old) { old.name = name; old.type = type; updateRow('holidays', old); }
  else insertRows('holidays', [{ id: uid('h'), date: v.date, name: name, type: type }]);
  return { ok: true };
}

function modeFor(date) {
  var s = getSettings();
  var ov = s.modeOverride || 'auto';
  if (ov === 'school' || ov === 'vacation') return ov;
  if (readAll('semesters').length) return semesterOf(date) ? 'school' : 'vacation';
  var vs = readAll('vacations');
  for (var i = 0; i < vs.length; i++) {
    if (vs[i].start && vs[i].end && date >= String(vs[i].start) && date < String(vs[i].end)) return 'vacation';
  }
  return 'school';
}

/* ---------------- 帳號 / 驗證 ---------------- */
function hashPw(pw, salt) {
  var bytes = Utilities.computeDigest(Utilities.DigestAlgorithm.SHA_256, salt + '|' + pw, Utilities.Charset.UTF_8);
  return Utilities.base64Encode(bytes);
}
function secret() {
  var p = PropertiesService.getScriptProperties();
  var s = p.getProperty('SECRET');
  if (!s) { s = Utilities.getUuid() + Utilities.getUuid(); p.setProperty('SECRET', s); }
  return s;
}
function sign(str) {
  return Utilities.base64EncodeWebSafe(Utilities.computeHmacSha256Signature(str, secret())).replace(/=+$/, '');
}
function makeToken(u) {
  var exp = Date.now() + 1000 * 60 * 60 * 24 * 365; // 一年
  var payload = u.id + '.' + exp;
  return payload + '.' + sign(payload);
}
function auth(token) {
  if (!token) throw new Error('請先登入');
  var parts = String(token).split('.');
  if (parts.length !== 3) throw new Error('請重新登入');
  var payload = parts[0] + '.' + parts[1];
  if (sign(payload) !== parts[2]) throw new Error('請重新登入');
  if (num(parts[1]) < Date.now()) throw new Error('登入已過期，請重新登入');
  var u = findById('users', parts[0]);
  if (!u || String(u.active) !== '1') throw new Error('帳號已停用，請重新登入');
  return u;
}
function kidOnly(me) { if (me.role !== 'kid') throw new Error('這是小朋友專用的功能'); }
function parentOnly(me) { if (me.role !== 'parent') throw new Error('只有大人可以操作'); }

function activeUsers() { return readAll('users').filter(function (u) { return String(u.active) === '1'; }); }
function accountTaken(account, exceptId) {
  var a = String(account).trim().toLowerCase();
  return readAll('users').filter(function (u) { return String(u.active) === '1' || String(u.active) === 'P'; }).some(function (u) { return String(u.account).trim().toLowerCase() === a && u.id !== exceptId; });
}

function statusInfo() {
  var s = getSettings();
  var hasParent = activeUsers().some(function (u) { return u.role === 'parent'; });
  return { ok: true, hasParent: hasParent, familyName: s.familyName || '', version: VERSION };
}

function checkNewAccount(name, account, password) {
  name = String(name || '').trim(); account = String(account || '').trim(); password = String(password || '');
  if (!name) throw new Error('請輸入名字');
  if (!account) throw new Error('請輸入帳號');
  if (password.length < 4) throw new Error('密碼至少 4 個字');
  if (accountTaken(account)) throw new Error('這個帳號已經有人用了');
  return { name: name, account: account, password: password };
}

function newUser(role, info, extra) {
  var salt = Utilities.getUuid();
  var u = {
    id: uid(role === 'kid' ? 'k' : 'p'), role: role, name: info.name, account: info.account,
    pwHash: hashPw(info.password, salt), salt: salt, color: (extra && extra.color) || '', emoji: (extra && extra.emoji) || '',
    order: (extra && extra.order) || String(Date.now()), active: (extra && extra.active) || '1', createdAt: nowStr(), status: (extra && extra.status) || (role === 'kid' ? 'school' : '')
  };
  insertRows('users', [u]);
  return u;
}

function setupFamily(req) {
  if (activeUsers().some(function (u) { return u.role === 'parent'; })) throw new Error('家庭已經建立過了，請直接登入');
  var info = checkNewAccount(req.name, req.account, req.password);
  setSetting('familyName', String(req.familyName || '我們家').slice(0, 30));
  setSetting('inviteCode', makeCode());
  setSetting('modeOverride', 'auto');
  var u = newUser('parent', info);
  seedDefaults();
  bump();
  return { ok: true, token: makeToken(u) };
}

function seedDefaults() {
  if (!readAll('penalties').length) {
    insertRows('penalties', [
      { id: uid('n'), title: '說謊', points: 5, emoji: '🤥', order: 1, active: '1' },
      { id: uid('n'), title: '打架、罵人', points: 5, emoji: '😠', order: 2, active: '1' },
      { id: uid('n'), title: '頂嘴、態度不好', points: 3, emoji: '😤', order: 3, active: '1' },
      { id: uid('n'), title: '超時玩 3C', points: 3, emoji: '📱', order: 4, active: '1' }
    ]);
  }
  if (!readAll('rewards').length) {
    insertRows('rewards', [
      { id: uid('r'), title: '多玩 30 分鐘', cost: 20, emoji: '🎮', order: 1, active: '1' },
      { id: uid('r'), title: '選晚餐吃什麼', cost: 30, emoji: '🍕', order: 2, active: '1' },
      { id: uid('r'), title: '小玩具一個', cost: 100, emoji: '🧸', order: 3, active: '1' }
    ]);
  }
}

function applyAccount(req) {
  if (!activeUsers().some(function (u) { return u.role === 'parent'; })) throw new Error('請先建立家庭');
  var role = req.role === 'parent' ? 'parent' : 'kid';
  var info = checkNewAccount(req.name, req.account, req.password);
  newUser(role, info, { active: 'P', emoji: role === 'kid' ? '🙂' : '', color: '' });
  notifyParents('👤 有新的帳號申請', '「' + info.name + '」申請了' + (role === 'parent' ? '大人' : '小孩') + '帳號，等你在後台核准。');
  bump();
  return { ok: true, pending: true };
}

function approveUser(me, req) {
  var u = findById('users', req.id);
  if (!u || String(u.active) !== 'P') throw new Error('這個申請已經處理過了');
  if (req.decision === 'rejected') { deleteRowsOf('users', [u._row]); return { ok: true }; }
  u.role = req.role === 'parent' ? 'parent' : 'kid';
  u.active = '1';
  if (req.color != null) u.color = req.color;
  if (req.emoji != null) u.emoji = req.emoji;
  if (u.role === 'kid') u.status = req.status === 'home' ? 'home' : 'school';
  u.order = String(Date.now());
  updateRow('users', u);
  return { ok: true };
}

function login(req) {
  var a = String(req.account || '').trim().toLowerCase();
  var u = activeUsers().filter(function (x) { return String(x.account).trim().toLowerCase() === a; })[0];
  if (!u) {
    var p = readAll('users').filter(function (x) { return String(x.active) === 'P' && String(x.account).trim().toLowerCase() === a; })[0];
    if (p && hashPw(String(req.password || ''), p.salt) === p.pwHash) throw new Error('帳號還在等大人核准，核准後就能登入');
  }
  if (!u || hashPw(String(req.password || ''), u.salt) !== u.pwHash) throw new Error('帳號或密碼不正確');
  return { ok: true, token: makeToken(u) };
}

function changePassword(me, req) {
  if (hashPw(String(req.oldPassword || ''), me.salt) !== me.pwHash) throw new Error('舊密碼不正確');
  if (String(req.newPassword || '').length < 4) throw new Error('新密碼至少 4 個字');
  me.salt = Utilities.getUuid();
  me.pwHash = hashPw(String(req.newPassword), me.salt);
  updateRow('users', me);
  return { ok: true };
}

/* ---------------- 讀取 ---------------- */
function publicUser(u) {
  return { id: u.id, role: u.role, name: u.name, account: u.account, color: u.color, emoji: u.emoji, order: num(u.order), status: u.status === 'home' ? 'home' : 'school' };
}

function listActive(key) {
  return readAll(key).filter(function (r) { return String(r.active) === '1'; })
    .map(function (r) { var o = strip(r); o.order = num(o.order); if ('points' in o) o.points = num(o.points); if ('cost' in o) o.cost = num(o.cost); return o; })
    .sort(function (a, b) { return a.order - b.order; });
}

function taskFor(t, kidId, mode, dayType, home) {
  // 在家的小孩：全年都是假日任務，不分上課期間或寒暑假
  if (home) { mode = t.period; dayType = 'holiday'; }
  var ids = String(t.kidIds || 'ALL');
  var forKid = ids === 'ALL' || ids.split(',').indexOf(kidId) >= 0;
  var forMode = t.period === 'both' || t.period === mode;
  var days = t.days || 'both';
  var forDay = !dayType || days === 'both' || days === dayType;
  return forKid && forMode && forDay;
}

function load(me, knownVer) {
  var ver = VERSION + ':' + curVer();
  if (knownVer != null && String(knownVer) === ver) return { ok: true, same: true, ver: ver };
  var scope = me && me.role === 'parent' ? 'P' : 'G';
  var key = 'L:' + ver + ':' + scope + ':' + today();
  var cache = CacheService.getScriptCache();
  var hit = null;
  try { hit = cache.get(key); } catch (e) {}
  var base = hit ? JSON.parse(hit) : buildLoad(me, ver);
  if (!hit) { try { cache.put(key, JSON.stringify(base), 600); } catch (e) {} }
  base.me = me ? publicUser(me) : { id: '', role: 'guest', name: '' };
  return base;
}

function buildLoad(me, ver) {
  var s = getSettings();
  var d = today();
  var mode = modeFor(d);
  var di = dayInfo(d);
  var sem = semesterOf(d);
  var users = activeUsers().map(publicUser).sort(function (a, b) { return a.order - b.order; });
  var kids = users.filter(function (u) { return u.role === 'kid'; });
  var ledgerAll = readAll('ledger');
  var balances = {};
  kids.forEach(function (k) { balances[k.id] = 0; });
  ledgerAll.forEach(function (l) { if (balances[l.kidId] != null) balances[l.kidId] += num(l.points); });
  var since = addDays(d, -45);
  var mapL = function (l) { var o = strip(l); o.points = num(o.points); return o; };
  var mapS = function (x) { var o = strip(x); o.points = num(o.points); return o; };
  var mapR = function (x) { var o = strip(x); o.cost = num(o.cost); return o; };
  var subs = readAll('submissions').filter(function (x) { return x.status === 'pending' || x.date >= since; }).map(mapS);
  var reds = readAll('redemptions').filter(function (x) { return x.status === 'pending' || String(x.requestedAt).slice(0, 10) >= since; }).map(mapR);
  var ledger = ledgerAll.filter(function (l) { return l.date >= since; }).map(mapL);
  var tasks = listActive('tasks');
  var base = {
    ok: true, ver: ver, today: d, mode: mode, dayType: di.type, dayName: di.name, semName: sem ? sem.name : '', modeOverride: s.modeOverride || 'auto', familyName: s.familyName || '',
    me: me ? publicUser(me) : { id: '', role: 'guest', name: '' }, kids: kids,
    hasParent: users.some(function (u) { return u.role === 'parent'; }), rewards: listActive('rewards'), penalties: listActive('penalties'), balances: balances
  };
  base.submissions = subs; base.redemptions = reds; base.ledger = ledger;
  base.taskSets = {};
  kids.forEach(function (k) { base.taskSets[k.id] = tasks.filter(function (t) { return taskFor(t, k.id, mode, di.type, k.status === 'home'); }).map(function (t) { return t.id; }); });
  if (me && me.role === 'parent') {
    base.parents = users.filter(function (u) { return u.role === 'parent'; });
    base.tasks = tasks;
    base.vacations = readAll('vacations').map(strip).sort(function (a, b) { return a.start < b.start ? -1 : 1; });
    base.semesters = readAll('semesters').map(strip).sort(function (a, b) { return a.start < b.start ? -1 : 1; });
    base.holidays = readAll('holidays').map(strip).sort(function (a, b) { return a.date < b.date ? -1 : 1; });
    base.pendingUsers = readAll('users').filter(function (u) { return String(u.active) === 'P'; }).map(function (u) { var o = publicUser(u); o.createdAt = u.createdAt; return o; });
  } else {
    base.tasks = tasks.filter(function (t) { return kids.some(function (k) { return taskFor(t, k.id, mode, di.type, k.status === 'home'); }); });
  }
  return base;
}

/* ---------------- 小朋友 ---------------- */
// 寄通知信給大人（失敗不影響原本動作）
function notifyParents(subject, body) {
  try {
    var to = Session.getEffectiveUser().getEmail();
    if (to) MailApp.sendEmail(to, subject, body + '\n\n打開「家事小英雄」進後台審核。');
  } catch (e) {}
}
// 在 Apps Script 編輯器按一次「執行」可授權寄信並寄一封測試信
function testMail() {
  MailApp.sendEmail(Session.getEffectiveUser().getEmail(), '🦸 家事小英雄通知測試', '收到這封信，代表通知功能正常。');
}

function submit(me, req) {
  // 小孩只能登記自己的；大人可以登記任何一個小孩的（大人登記直接加分）
  var par = me.role === 'parent';
  var kidId = par ? String(req.kidId || '') : me.id;
  var kid = findById('users', kidId);
  if (!kid || kid.role !== 'kid' || String(kid.active) !== '1') throw new Error('找不到這個小朋友');
  var d = today();
  var mode = modeFor(d);
  var ids = (req.taskIds || []).map(String);
  if (!ids.length) throw new Error('請先勾選完成的任務');
  var tasks = listActive('tasks').filter(function (t) { return taskFor(t, kidId, mode, dayInfo(d).type, kid.status === 'home'); });
  var existing = readAll('submissions').filter(function (x) { return x.kidId === kidId && x.date === d && x.status !== 'rejected'; });
  var done = {}; existing.forEach(function (x) { done[x.taskId] = 1; });
  var rows = [], led = [];
  ids.forEach(function (id) {
    var t = tasks.filter(function (x) { return x.id === id; })[0];
    if (!t || done[id]) return;
    done[id] = 1;
    var sid = uid('s');
    rows.push({ id: sid, kidId: kidId, date: d, taskId: t.id, title: t.title, points: num(t.points), status: par ? 'approved' : 'pending',
      submittedAt: nowStr(), reviewedAt: par ? nowStr() : '', reviewer: par ? me.name : '', note: '' });
    if (par) led.push({ id: uid('l'), kidId: kidId, date: d, type: 'task', title: t.title, points: num(t.points), by: me.name, at: nowStr(), refId: sid });
  });
  if (!rows.length) throw new Error('這些任務今天已經登記過了');
  insertRows('submissions', rows);
  insertRows('ledger', led);
  if (!par) notifyParents('🦸 ' + kid.name + ' 登記了 ' + rows.length + ' 項任務，等你審核',
    kid.name + ' 剛剛登記：\n' + rows.map(function (r) { return '・' + r.title + '（+' + r.points + ' 點）'; }).join('\n'));
  return { ok: true, count: rows.length };
}

function requestRedeem(me, req) {
  var r = findById('rewards', req.rewardId);
  if (!r || String(r.active) !== '1') throw new Error('找不到這個禮物');
  var bal = 0; readAll('ledger').forEach(function (l) { if (l.kidId === me.id) bal += num(l.points); });
  var pendingCost = 0; readAll('redemptions').forEach(function (x) { if (x.kidId === me.id && x.status === 'pending') pendingCost += num(x.cost); });
  if (bal - pendingCost < num(r.cost)) throw new Error('點數不夠喔');
  insertRows('redemptions', [{ id: uid('x'), kidId: me.id, rewardId: r.id, title: r.title, cost: num(r.cost), status: 'pending', requestedAt: nowStr(), decidedAt: '', by: '' }]);
  notifyParents('🎁 ' + me.name + ' 想兌換「' + r.title + '」', me.name + ' 申請兌換「' + r.title + '」，需要 ' + num(r.cost) + ' 點，等你同意。');
  return { ok: true };
}

function cancelRedeem(me, req) {
  var x = findById('redemptions', req.id);
  if (!x || x.kidId !== me.id || x.status !== 'pending') throw new Error('無法取消');
  x.status = 'cancelled'; x.decidedAt = nowStr(); x.by = me.name;
  updateRow('redemptions', x);
  return { ok: true };
}

/* ---------------- 大人 ---------------- */
function review(me, req) {
  var ids = (req.ids || []).map(String);
  var dec = req.decision === 'rejected' ? 'rejected' : 'approved';
  var subs = readAll('submissions');
  var ledgerRows = [];
  var n = 0;
  subs.forEach(function (x) {
    if (ids.indexOf(String(x.id)) < 0 || x.status !== 'pending') return;
    x.status = dec; x.reviewedAt = nowStr(); x.reviewer = me.name; x.note = String(req.note || '');
    updateRow('submissions', x);
    n++;
    if (dec === 'approved') ledgerRows.push({ id: uid('l'), kidId: x.kidId, date: x.date, type: 'task', title: x.title, points: num(x.points), by: me.name, at: nowStr(), refId: x.id });
  });
  insertRows('ledger', ledgerRows);
  if (!n) throw new Error('這些項目已經審核過了');
  return { ok: true, count: n };
}

function penalty(me, req) {
  var kidIds = (req.kidIds || []).map(String);
  if (!kidIds.length) throw new Error('請選擇小朋友');
  var title, pts, type;
  if (req.penaltyId) {
    var p = findById('penalties', req.penaltyId);
    if (!p) throw new Error('找不到扣分項目');
    title = p.title; pts = -Math.abs(num(p.points)); type = 'penalty';
  } else {
    title = String(req.title || '').trim();
    pts = num(req.points);
    if (!title) throw new Error('請輸入原因');
    if (!pts) throw new Error('請輸入點數');
    type = pts < 0 ? 'penalty' : 'bonus';
  }
  if (req.note) title += '（' + String(req.note).slice(0, 40) + '）';
  var d = today();
  var kids = activeUsers().filter(function (u) { return u.role === 'kid'; }).map(function (u) { return u.id; });
  var rows = kidIds.filter(function (k) { return kids.indexOf(k) >= 0; }).map(function (k) {
    return { id: uid('l'), kidId: k, date: d, type: type, title: title, points: pts, by: me.name, at: nowStr(), refId: '' };
  });
  insertRows('ledger', rows);
  return { ok: true };
}

function saveItem(key, item, fields) {
  if (!item) throw new Error('資料不完整');
  if (!String(item.title || '').trim()) throw new Error('請輸入名稱');
  if (key === 'tasks') {
    if (['school', 'vacation', 'both'].indexOf(item.period) < 0) throw new Error('請選擇上課期間或寒暑假');
    if (!item.kidIds) throw new Error('請選擇小朋友');
  }
  var o = item.id ? findById(key, item.id) : null;
  if (!o) {
    o = { id: uid(key.charAt(0)), order: String(Date.now()), active: '1' };
    fields.forEach(function (f) { o[f] = item[f] == null ? '' : item[f]; });
    o.title = String(o.title).trim();
    insertRows(key, [o]);
  } else {
    fields.forEach(function (f) { if (item[f] != null) o[f] = item[f]; });
    o.title = String(o.title).trim();
    updateRow(key, o);
  }
  return { ok: true, id: o.id };
}

// 調整任務順序：依傳入的 id 順序，重新分配這些任務原本佔的排序位置
function reorderTasks(req) {
  var ids = req.ids || [];
  var rows = [];
  ids.forEach(function (id) { var o = findById('tasks', id); if (o) rows.push(o); });
  var slots = rows.map(function (o) { return num(o.order); }).sort(function (a, b) { return a - b; });
  for (var i = 1; i < slots.length; i++) if (slots[i] <= slots[i - 1]) slots[i] = slots[i - 1] + 1;
  rows.forEach(function (o, i) { o.order = String(slots[i]); updateRow('tasks', o); });
  return { ok: true };
}

function deleteById(key, id) {
  var o = findById(key, id);
  if (!o) throw new Error('找不到資料');
  deleteRowsOf(key, [o._row]);
  return { ok: true };
}

function decideRedeem(me, req) {
  var x = findById('redemptions', req.id);
  if (!x || x.status !== 'pending') throw new Error('這個申請已經處理過了');
  if (req.decision === 'approved') {
    var bal = 0; readAll('ledger').forEach(function (l) { if (l.kidId === x.kidId) bal += num(l.points); });
    if (bal < num(x.cost)) throw new Error('點數不夠，無法兌換');
    insertRows('ledger', [{ id: uid('l'), kidId: x.kidId, date: today(), type: 'redeem', title: '兌換：' + x.title, points: -num(x.cost), by: me.name, at: nowStr(), refId: x.id }]);
    x.status = 'approved';
  } else {
    x.status = 'rejected';
  }
  x.decidedAt = nowStr(); x.by = me.name;
  updateRow('redemptions', x);
  return { ok: true };
}

function directRedeem(me, req) {
  var r = findById('rewards', req.rewardId);
  if (!r) throw new Error('找不到禮物');
  var bal = 0; readAll('ledger').forEach(function (l) { if (l.kidId === req.kidId) bal += num(l.points); });
  if (bal < num(r.cost)) throw new Error('點數不夠，無法兌換');
  var xid = uid('x');
  insertRows('redemptions', [{ id: xid, kidId: req.kidId, rewardId: r.id, title: r.title, cost: num(r.cost), status: 'approved', requestedAt: nowStr(), decidedAt: nowStr(), by: me.name }]);
  insertRows('ledger', [{ id: uid('l'), kidId: req.kidId, date: today(), type: 'redeem', title: '兌換：' + r.title, points: -num(r.cost), by: me.name, at: nowStr(), refId: xid }]);
  return { ok: true };
}

function redeemFree(me, req) {
  // 像記帳一樣：填入買了什麼、用了多少點數
  var kid = findById('users', req.kidId);
  if (!kid || kid.role !== 'kid' || String(kid.active) !== '1') throw new Error('找不到這個小朋友');
  var title = String(req.title || '').trim().slice(0, 40);
  var cost = Math.abs(num(req.points));
  if (!title) throw new Error('請填入買了什麼');
  if (!cost) throw new Error('請填入用了多少點數');
  var bal = 0; readAll('ledger').forEach(function (l) { if (l.kidId === kid.id) bal += num(l.points); });
  if (bal < cost) throw new Error('點數不夠（目前只有 ' + bal + ' 點）');
  var xid = uid('x');
  insertRows('redemptions', [{ id: xid, kidId: kid.id, rewardId: '', title: title, cost: cost, status: 'approved', requestedAt: nowStr(), decidedAt: nowStr(), by: me.name }]);
  insertRows('ledger', [{ id: uid('l'), kidId: kid.id, date: today(), type: 'redeem', title: '兌換：' + title, points: -cost, by: me.name, at: nowStr(), refId: xid }]);
  return { ok: true };
}

function saveKid(me, req) {
  var k = req.kid || {};
  if (k.id) {
    var u = findById('users', k.id);
    if (!u || u.role !== 'kid') throw new Error('找不到這個小朋友');
    if (k.name != null) { if (!String(k.name).trim()) throw new Error('請輸入名字'); u.name = String(k.name).trim(); }
    if (k.account != null) {
      if (!String(k.account).trim()) throw new Error('請輸入帳號');
      if (accountTaken(k.account, u.id)) throw new Error('這個帳號已經有人用了');
      u.account = String(k.account).trim();
    }
    if (k.color != null) u.color = k.color;
    if (k.emoji != null) u.emoji = k.emoji;
    if (k.status != null) u.status = k.status === 'home' ? 'home' : 'school';
    if (k.password) {
      if (String(k.password).length < 4) throw new Error('密碼至少 4 個字');
      u.salt = Utilities.getUuid(); u.pwHash = hashPw(String(k.password), u.salt);
    }
    updateRow('users', u);
    return { ok: true, id: u.id };
  }
  var info = checkNewAccount(k.name, k.account, k.password);
  var nu = newUser('kid', info, { color: k.color, emoji: k.emoji, status: k.status === 'home' ? 'home' : 'school' });
  return { ok: true, id: nu.id };
}

function deleteKid(me, req) {
  var u = findById('users', req.id);
  if (!u || u.role !== 'kid') throw new Error('找不到這個小朋友');
  u.active = '0';
  u.account = u.account + '#已刪除' + Date.now();
  updateRow('users', u);
  return { ok: true };
}

function deleteParent(me, req) {
  var u = findById('users', req.id);
  if (!u || u.role !== 'parent') throw new Error('找不到這個大人帳號');
  var parents = activeUsers().filter(function (x) { return x.role === 'parent'; });
  if (parents.length <= 1) throw new Error('至少要保留一個大人帳號');
  u.active = '0';
  u.account = u.account + '#已刪除' + Date.now();
  updateRow('users', u);
  return { ok: true };
}

function saveVacation(req) {
  var v = req.item || {};
  var re = /^\d{4}-\d{2}-\d{2}$/;
  if (!re.test(String(v.start)) || !re.test(String(v.end))) throw new Error('請選擇放假日和開學日');
  if (v.end <= v.start) throw new Error('開學日要在放假日之後');
  var name = String(v.name || '').trim() || '假期';
  if (v.id) {
    var o = findById('vacations', v.id);
    if (!o) throw new Error('找不到資料');
    o.name = name; o.start = v.start; o.end = v.end;
    updateRow('vacations', o);
  } else {
    insertRows('vacations', [{ id: uid('v'), name: name, start: v.start, end: v.end }]);
  }
  return { ok: true };
}

function undoLedger(me, req) {
  var l = findById('ledger', req.id);
  if (!l) throw new Error('找不到這筆紀錄');
  if (l.type === 'task' && l.refId) {
    var s = findById('submissions', l.refId);
    if (s) { s.status = 'pending'; s.reviewedAt = ''; s.reviewer = ''; updateRow('submissions', s); }
  }
  if (l.type === 'redeem' && l.refId) {
    var x = findById('redemptions', l.refId);
    if (x) { x.status = 'rejected'; x.by = me.name + '（撤銷）'; updateRow('redemptions', x); }
  }
  deleteRowsOf('ledger', [findById('ledger', req.id)._row]);
  return { ok: true };
}
