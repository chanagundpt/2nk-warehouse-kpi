/**
 * 2NK Warehouse Job Descriptions + KPI — data API
 *
 * The page lives on GitHub Pages (docs/index.html) and talks to this web app with
 * POST requests (body = JSON text). Nothing but `status` works without logging in.
 *
 * Tabs in the bound spreadsheet:
 *   _data              the whole page data as JSON, split into 40,000-character rows (source of truth)
 *   _users             app accounts: username, name, role, password hash (never the password itself)
 *   _log               one row per save / account change: time, who, what
 *   ข้อมูลดิบ <ปี>       read-only copy of the monthly raw values, rewritten on every save
 *   น้ำหนัก <ปี>         read-only copy of the KPI weights, rewritten on every save
 *
 * Roles: admin (everything + manage users), editor (view + save), viewer (view only).
 *
 * First admin: run setup() in the Apps Script editor. It prints a one-time setup code
 * in the execution log; enter it on the login page to create the admin account.
 * Lost the admin password? Run recoveryCode() and use the new code the same way.
 */

var DATA_SHEET = '_data';
var USERS_SHEET = '_users';
var LOG_SHEET = '_log';
var CHUNK = 40000;
var USER_COLS = ['username', 'name', 'role', 'salt', 'hash', 'iter', 'disabled', 'tokenVer', 'created', 'lastLogin'];
var ROLES = { admin: 3, editor: 2, viewer: 1 };
var HASH_ITER = 2000;
var TOKEN_DAYS = 7;
var MAX_FAILS = 5;
var LOCK_SECONDS = 15 * 60;
var PAGE_URL = 'https://chanagundpt.github.io/2nk-warehouse-kpi/';

/* ---------- entry points ---------- */

function doGet() {
  return HtmlService.createHtmlOutput(
    '<meta charset="utf-8"><p style="font:16px system-ui;margin:40px">' +
    'หน้านี้ย้ายไปที่ <a href="' + PAGE_URL + '" target="_top">' + PAGE_URL + '</a></p>')
    .setTitle('2NK Warehouse Job Descriptions+KPI');
}

function doPost(e) {
  var out;
  try {
    var req = JSON.parse((e && e.postData && e.postData.contents) || '{}');
    out = api_(req);
  } catch (err) {
    console.error(err && err.stack || err);
    out = { error: 'server_error', message: String(err && err.message || err) };
  }
  return ContentService.createTextOutput(JSON.stringify(out)).setMimeType(ContentService.MimeType.JSON);
}

/** Every request: { action, token?, ...args }. Kept apart from doPost so tests can call it directly. */
function api_(req) {
  var a = String(req.action || '');
  if (a === 'status') return status_();
  if (a === 'bootstrap') return bootstrap_(req);
  if (a === 'login') return login_(req);

  var me = auth_(req.token);
  if (!me) return { error: 'auth', message: 'login required' };

  switch (a) {
    case 'me': return { user: publicUser_(me) };
    case 'getVersion': return getVersion_();
    case 'getData': return getData_();
    case 'saveData':
      if (ROLES[me.role] < ROLES.editor) return { error: 'not_writer', message: me.username };
      return saveData_(req.json, req.baseVersion, req.label, me);
    case 'changePassword': return changePassword_(me, req);
    case 'listUsers': case 'addUser': case 'updateUser':
      if (me.role !== 'admin') return { error: 'forbidden', message: 'admin only' };
      if (a === 'listUsers') return { users: readUsers_().map(publicUser_) };
      if (a === 'addUser') return addUser_(me, req);
      return updateUser_(me, req);
  }
  return { error: 'bad_request', message: 'unknown action ' + a };
}

/* ---------- owner functions (run from the Apps Script editor) ---------- */

/** Run once from the editor: creates the tabs and, if there is no admin yet, prints a setup code. */
function setup() {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  if (ss) PropertiesService.getScriptProperties().setProperty('SHEET_ID', ss.getId());
  ss = ss_();
  ensureSheets_(ss);
  secret_();
  var hasAdmin = readUsers_().some(function (u) { return u.role === 'admin' && !u.disabled; });
  if (hasAdmin) {
    console.log('ready. An admin account already exists. Lost the password? Run recoveryCode().');
    return 'ready';
  }
  return recoveryCode();
}

/** Prints a new one-time code for creating an admin account on the login page (valid 24 hours). */
function recoveryCode() {
  var code = randomCode_(10);
  PropertiesService.getScriptProperties().setProperty('SETUP_CODE', JSON.stringify({ code: code, exp: Date.now() + 864e5 }));
  var msg = 'SETUP CODE: ' + code + '  — open ' + PAGE_URL + ' , choose "สร้างบัญชีผู้ดูแล" and enter this code (valid 24 hours, one use).';
  console.log(msg);
  return msg;
}

/* ---------- storage ---------- */

function ss_() {
  var id = PropertiesService.getScriptProperties().getProperty('SHEET_ID');
  if (id) return SpreadsheetApp.openById(id);
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  if (!ss) throw new Error('Run setup() once from the spreadsheet\'s Apps Script editor.');
  return ss;
}

function ensureSheets_(ss) {
  if (!ss.getSheetByName(DATA_SHEET)) {
    var d = ss.insertSheet(DATA_SHEET);
    d.getRange(1, 1, 3, 2).setValues([['version', 0], ['updatedAt', ''], ['updatedBy', '']]);
    d.getRange(4, 1).setValue('data (JSON, split across the rows below)');
    d.hideSheet();
  }
  if (!ss.getSheetByName(USERS_SHEET)) {
    var u = ss.insertSheet(USERS_SHEET);
    u.getRange(1, 1, 1, USER_COLS.length).setValues([USER_COLS]);
    u.hideSheet();
  }
  if (!ss.getSheetByName(LOG_SHEET)) {
    ss.insertSheet(LOG_SHEET).getRange(1, 1, 1, 4).setValues([['เวลา', 'ผู้บันทึก', 'รายการ', 'version']]);
  }
}

/** Text typed by people must never become a formula in the sheet. */
function txt_(s) {
  s = String(s == null ? '' : s);
  return /^[=+\-@]/.test(s) ? "'" + s : s;
}

function readData_() {
  var sh = ss_().getSheetByName(DATA_SHEET);
  if (!sh) return null;
  var version = Number(sh.getRange(1, 2).getValue()) || 0;
  var last = sh.getLastRow();
  if (version === 0 || last < 5) return null;
  var json = sh.getRange(5, 1, last - 4, 1).getValues().map(function (r) { return String(r[0]); }).join('');
  if (!json) return null;
  return { json: json, version: version, at: String(sh.getRange(2, 2).getValue() || ''), by: String(sh.getRange(3, 2).getValue() || '') };
}

function log_(who, what, version) {
  var ss = ss_();
  ensureSheets_(ss);
  ss.getSheetByName(LOG_SHEET).appendRow([new Date(), txt_(who), txt_(what), version == null ? '' : version]);
}

/* ---------- data actions ---------- */

function status_() {
  var users = readUsers_();
  var d = ss_().getSheetByName(DATA_SHEET);
  return {
    ok: true,
    needsSetup: !users.some(function (u) { return u.role === 'admin' && !u.disabled; }),
    hasData: !!(d && Number(d.getRange(1, 2).getValue()) > 0)
  };
}

function getVersion_() {
  var d = readData_();
  return d ? { version: d.version, at: d.at, by: d.by } : { version: 0 };
}

function getData_() {
  var d = readData_();
  return d ? { json: d.json, version: d.version, at: d.at, by: d.by } : { json: '', version: 0 };
}

/** baseVersion is the version the page started from; a newer saved version means someone else saved first. */
function saveData_(json, baseVersion, label, me) {
  var lock = LockService.getScriptLock();
  if (!lock.tryLock(20000)) return { error: 'rate_limited', message: 'busy' };
  try {
    var ss = ss_();
    ensureSheets_(ss);
    json = String(json || '');
    var obj;
    try { obj = JSON.parse(json); } catch (e) { return { error: 'invalid_content', message: 'bad JSON' }; }
    if (!obj || !obj.years || typeof obj.years !== 'object') return { error: 'invalid_content', message: 'missing years' };

    var sh = ss.getSheetByName(DATA_SHEET);
    var current = Number(sh.getRange(1, 2).getValue()) || 0;
    if (current > 0 && Number(baseVersion) !== current) {
      return { error: 'conflict', version: current, by: String(sh.getRange(3, 2).getValue() || '') };
    }

    var rows = [];
    for (var i = 0; i < json.length; i += CHUNK) rows.push([json.substring(i, i + CHUNK)]);
    var last = sh.getLastRow();
    if (last >= 5) sh.getRange(5, 1, last - 4, 1).clearContent();
    sh.getRange(5, 1, rows.length, 1).setNumberFormat('@').setValues(rows);

    var next = current + 1;
    var at = new Date();
    var who = me.name || me.username;
    sh.getRange(1, 2, 3, 1).setValues([[next], [at.toISOString()], [txt_(who)]]);
    ss.getSheetByName(LOG_SHEET).appendRow([at, txt_(who + ' (' + me.username + ')'), txt_(String(label || '').slice(0, 300)), next]);

    try { writeReadable_(ss, obj); } catch (e) { console.warn('readable copy failed: ' + e); }
    return { version: next, at: at.toISOString(), by: who };
  } finally {
    lock.releaseLock();
  }
}

/** Plain tables for people who open the spreadsheet. Output only. */
function writeReadable_(ss, obj) {
  Object.keys(obj.years).forEach(function (y) {
    var st = obj.years[y];
    var K = st.kpi || {};
    var months = K.months || ['JUL', 'AUG', 'SEP', 'OCT', 'NOV', 'DEC'];
    var ids = K.groups ? K.groups.reduce(function (a, g) { return a.concat(g.ids); }, []) : (K.order || Object.keys(K.metrics || {}));

    var raw = [['รหัส', 'ตัวชี้วัด'].concat(months)];
    ids.forEach(function (id) {
      var m = (K.metrics || {})[id];
      if (!m || m.from) return;
      var v = m.agg === 'single' ? [m.v[0]].concat(months.slice(1).map(function () { return ''; })) : m.v;
      raw.push([id, m.name].concat(months.map(function (_, i) { return v[i] == null ? '' : String(v[i]); })));
    });
    put_(ss, 'ข้อมูลดิบ ' + y, raw);

    var w = [['ตำแหน่ง', 'รหัส', 'ข้อ', 'หัวข้อ KPI', 'น้ำหนัก (%)']];
    (st.positions || []).forEach(function (p) {
      (p.duties || []).forEach(function (d) {
        if (d.extra) return;
        w.push([p.th, p.code, String(d.no), d.kpi, Number(d.w) || 0]);
      });
    });
    put_(ss, 'น้ำหนัก ' + y, w);
  });
}

function put_(ss, name, values) {
  var sh = ss.getSheetByName(name) || ss.insertSheet(name);
  sh.clearContents();
  var width = values.reduce(function (a, r) { return Math.max(a, r.length); }, 0);
  var norm = values.map(function (r) { while (r.length < width) r.push(''); return r; });
  sh.getRange(1, 1, norm.length, width).setNumberFormat('@').setValues(norm);
  sh.getRange(1, 1, 1, width).setFontWeight('bold');
  sh.setFrozenRows(1);
}

/* ---------- accounts ---------- */

function readUsers_() {
  var sh = ss_().getSheetByName(USERS_SHEET);
  if (!sh || sh.getLastRow() < 2) return [];
  return sh.getRange(2, 1, sh.getLastRow() - 1, USER_COLS.length).getValues()
    .map(function (r, i) {
      var u = { row: i + 2 };
      USER_COLS.forEach(function (k, j) { u[k] = r[j]; });
      u.username = String(u.username || '').trim().toLowerCase();
      u.name = String(u.name || '').replace(/^'/, '');
      u.role = ROLES[u.role] ? String(u.role) : 'viewer';
      u.disabled = u.disabled === true || String(u.disabled).toUpperCase() === 'TRUE';
      u.iter = Number(u.iter) || HASH_ITER;
      u.tokenVer = Number(u.tokenVer) || 0;
      return u;
    })
    .filter(function (u) { return u.username; });
}

function findUser_(username) {
  username = String(username || '').trim().toLowerCase();
  var list = readUsers_();
  for (var i = 0; i < list.length; i++) if (list[i].username === username) return list[i];
  return null;
}

function writeUser_(u) {
  var ss = ss_();
  ensureSheets_(ss);
  var sh = ss.getSheetByName(USERS_SHEET);
  var row = USER_COLS.map(function (k) {
    var v = u[k] == null ? '' : u[k];
    return (k === 'name' || k === 'username') ? txt_(v) : v;
  });
  var r = u.row || (sh.getLastRow() + 1);
  sh.getRange(r, 1, 1, 6).setNumberFormat('@');
  sh.getRange(r, 1, 1, USER_COLS.length).setValues([row]);
  u.row = r;
}

function publicUser_(u) {
  return { username: u.username, name: u.name, role: u.role, disabled: !!u.disabled, lastLogin: fmtTime_(u.lastLogin), created: fmtTime_(u.created) };
}

function fmtTime_(v) {
  if (!v) return '';
  var d = v instanceof Date ? v : new Date(v);
  return isNaN(d.getTime()) ? String(v) : d.toISOString();
}

function validUsername_(s) { return /^[a-z0-9][a-z0-9._-]{2,31}$/.test(s); }
function validPassword_(s) { return typeof s === 'string' && s.length >= 8 && s.length <= 128; }

function setPassword_(u, password) {
  u.salt = randomCode_(24);
  u.iter = HASH_ITER;
  u.hash = hashPassword_(password, u.salt, u.iter);
}

function checkPassword_(u, password) {
  return !!(u && u.hash) && safeEqual_(hashPassword_(String(password || ''), String(u.salt), u.iter), String(u.hash));
}

function bootstrap_(req) {
  var lock = LockService.getScriptLock();
  if (!lock.tryLock(20000)) return { error: 'rate_limited', message: 'busy' };
  try {
    var props = PropertiesService.getScriptProperties();
    var cache = CacheService.getScriptCache();
    var tries = Number(cache.get('fail:#setup')) || 0;
    if (tries >= MAX_FAILS) return { error: 'locked', message: String(Math.round(LOCK_SECONDS / 60)) };
    var saved = null;
    try { saved = JSON.parse(props.getProperty('SETUP_CODE') || 'null'); } catch (e) { saved = null; }
    var code = String(req.code || '').replace(/\s+/g, '').toUpperCase();
    if (!saved || !code || !(saved.exp > Date.now()) || !safeEqual_(code, saved.code)) {
      cache.put('fail:#setup', String(tries + 1), LOCK_SECONDS);
      Utilities.sleep(800);
      return { error: 'bad_code' };
    }
    var username = String(req.username || '').trim().toLowerCase();
    if (!validUsername_(username)) return { error: 'bad_username' };
    if (!validPassword_(req.password)) return { error: 'weak_password' };

    var u = findUser_(username) || { username: username, created: new Date(), tokenVer: 0 };
    u.name = String(req.name || username).slice(0, 80);
    u.role = 'admin';
    u.disabled = false;
    u.tokenVer = (Number(u.tokenVer) || 0) + 1;
    setPassword_(u, req.password);
    u.lastLogin = new Date();
    writeUser_(u);
    props.deleteProperty('SETUP_CODE');
    clearFails_(username);
    clearFails_('#setup');
    log_(u.name + ' (' + username + ')', 'สร้างบัญชีผู้ดูแลด้วยรหัสตั้งค่า', '');
    return { token: makeToken_(u), user: publicUser_(u) };
  } finally {
    lock.releaseLock();
  }
}

function login_(req) {
  var username = String(req.username || '').trim().toLowerCase();
  var password = String(req.password || '');
  if (!username || !password) return { error: 'bad_login' };
  var cache = CacheService.getScriptCache();
  var key = 'fail:' + username;
  var fails = Number(cache.get(key)) || 0;
  if (fails >= MAX_FAILS) return { error: 'locked', message: String(Math.round(LOCK_SECONDS / 60)) };

  var u = findUser_(username);
  var pwOk = checkPassword_(u, password);
  if (!pwOk || u.disabled) {
    if (!pwOk) { cache.put(key, String(fails + 1), LOCK_SECONDS); Utilities.sleep(600); }
    if (pwOk && u.disabled) return { error: 'disabled' };
    return { error: 'bad_login', left: Math.max(0, MAX_FAILS - fails - 1) };
  }
  clearFails_(username);
  u.lastLogin = new Date();
  try { writeUser_(u); } catch (e) { console.warn('lastLogin not saved: ' + e); }
  return { token: makeToken_(u), user: publicUser_(u) };
}

function clearFails_(username) {
  try { CacheService.getScriptCache().remove('fail:' + username); } catch (e) {}
}

function changePassword_(me, req) {
  if (!checkPassword_(me, req.oldPassword)) { Utilities.sleep(600); return { error: 'bad_login' }; }
  if (!validPassword_(req.newPassword)) return { error: 'weak_password' };
  setPassword_(me, req.newPassword);
  me.tokenVer += 1;           // log out other devices
  writeUser_(me);
  log_(me.name + ' (' + me.username + ')', 'เปลี่ยนรหัสผ่านของตัวเอง', '');
  return { token: makeToken_(me), user: publicUser_(me) };
}

function addUser_(me, req) {
  var lock = LockService.getScriptLock();
  if (!lock.tryLock(20000)) return { error: 'rate_limited', message: 'busy' };
  try {
    var username = String(req.username || '').trim().toLowerCase();
    if (!validUsername_(username)) return { error: 'bad_username' };
    if (findUser_(username)) return { error: 'exists' };
    if (!ROLES[req.role]) return { error: 'bad_role' };
    if (!validPassword_(req.password)) return { error: 'weak_password' };
    var u = { username: username, name: String(req.name || username).slice(0, 80), role: req.role, disabled: false, tokenVer: 1, created: new Date(), lastLogin: '' };
    setPassword_(u, req.password);
    writeUser_(u);
    log_(me.name + ' (' + me.username + ')', 'เพิ่มผู้ใช้ ' + username + ' สิทธิ์ ' + req.role, '');
    return { users: readUsers_().map(publicUser_) };
  } finally {
    lock.releaseLock();
  }
}

/** req: { username, name?, role?, disabled?, password? } */
function updateUser_(me, req) {
  var lock = LockService.getScriptLock();
  if (!lock.tryLock(20000)) return { error: 'rate_limited', message: 'busy' };
  try {
    var u = findUser_(req.username);
    if (!u) return { error: 'not_found' };
    var changes = [];
    var losesAdmin = u.role === 'admin' && !u.disabled &&
      ((req.role != null && req.role !== 'admin') || req.disabled === true);
    if (losesAdmin) {
      if (u.username === me.username) return { error: 'self_admin' };
      var admins = readUsers_().filter(function (x) { return x.role === 'admin' && !x.disabled; });
      if (admins.length <= 1) return { error: 'last_admin' };
    }
    if (req.role != null && !ROLES[req.role]) return { error: 'bad_role' };
    if (req.password != null && req.password !== '' && !validPassword_(req.password)) return { error: 'weak_password' };

    if (req.name != null && String(req.name) !== u.name) { u.name = String(req.name).slice(0, 80); changes.push('ชื่อ'); }
    if (req.role != null && u.role !== req.role) { u.role = req.role; changes.push('สิทธิ์ ' + req.role); }
    if (req.disabled != null) {
      var dis = req.disabled === true;
      if (dis !== u.disabled) { u.disabled = dis; u.tokenVer += 1; changes.push(dis ? 'ปิดบัญชี' : 'เปิดบัญชี'); }
    }
    if (req.password != null && req.password !== '') {
      setPassword_(u, req.password);
      u.tokenVer += 1;
      clearFails_(u.username);
      changes.push('ตั้งรหัสผ่านใหม่');
    }
    writeUser_(u);
    if (changes.length) log_(me.name + ' (' + me.username + ')', 'แก้ผู้ใช้ ' + u.username + ': ' + changes.join(', '), '');
    return { users: readUsers_().map(publicUser_) };
  } finally {
    lock.releaseLock();
  }
}

/* ---------- crypto ---------- */

function bytes_(s) { return Utilities.newBlob(String(s)).getBytes(); }

function b64url_(b) { return Utilities.base64EncodeWebSafe(b); }

/** Iterated HMAC-SHA256 keyed with the password (PBKDF2-style, one block). */
function hashPassword_(password, salt, iter) {
  var key = bytes_(password);
  var h = Utilities.computeHmacSha256Signature(bytes_(salt + ':1'), key);
  var acc = h.slice();
  for (var i = 1; i < iter; i++) {
    h = Utilities.computeHmacSha256Signature(h, key);
    for (var j = 0; j < acc.length; j++) acc[j] ^= h[j];
  }
  return 'h1$' + b64url_(acc);
}

function safeEqual_(a, b) {
  a = String(a); b = String(b);
  var diff = a.length ^ b.length;
  for (var i = 0; i < Math.max(a.length, b.length); i++) diff |= (a.charCodeAt(i) || 0) ^ (b.charCodeAt(i) || 0);
  return diff === 0;
}

function randomCode_(n) {
  var chars = 'ABCDEFGHJKLMNPQRSTUVWXYZ23456789';
  var out = '';
  while (out.length < n) {
    var seed = Utilities.computeDigest(Utilities.DigestAlgorithm.SHA_256, Utilities.getUuid() + Utilities.getUuid());
    for (var i = 0; i < seed.length && out.length < n; i++) out += chars.charAt(((seed[i] % 32) + 32) % 32);
  }
  return out;
}

function secret_() {
  var props = PropertiesService.getScriptProperties();
  var s = props.getProperty('TOKEN_SECRET');
  if (!s) {
    s = Utilities.getUuid() + Utilities.getUuid() + Utilities.getUuid();
    props.setProperty('TOKEN_SECRET', s);
  }
  return s;
}

/** token = payload.signature ; payload carries username, the user's token version and the expiry. */
function makeToken_(u) {
  var payload = b64url_(bytes_(JSON.stringify({ u: u.username, v: u.tokenVer, e: Date.now() + TOKEN_DAYS * 864e5 })));
  return payload + '.' + b64url_(Utilities.computeHmacSha256Signature(bytes_(payload), bytes_(secret_())));
}

function auth_(token) {
  token = String(token || '');
  var dot = token.indexOf('.');
  if (dot < 1) return null;
  var payload = token.slice(0, dot), sig = token.slice(dot + 1);
  if (!safeEqual_(sig, b64url_(Utilities.computeHmacSha256Signature(bytes_(payload), bytes_(secret_()))))) return null;
  var p;
  try { p = JSON.parse(Utilities.newBlob(Utilities.base64DecodeWebSafe(payload)).getDataAsString()); } catch (e) { return null; }
  if (!p || !(p.e > Date.now())) return null;
  var u = findUser_(p.u);
  if (!u || u.disabled || u.tokenVer !== p.v) return null;
  return u;
}
