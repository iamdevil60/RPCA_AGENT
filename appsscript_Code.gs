/************************************************************
 * RPCA60 — ระบบลงทะเบียน + แก้ไขข้อมูล (Apps Script Backend)
 * ----------------------------------------------------------
 * วิธีติดตั้ง:
 *   1) เปิด Google Sheet "edit RPCA_TUM"
 *   2) เมนู Extensions > Apps Script
 *   3) วางโค้ดนี้ทับ Code.gs
 *   4) ตั้ง Script Property: SALT (สุ่มข้อความลับยาวๆ)  **จำเป็น**
 *        - รัน setupSalt() ครั้งเดียว (gen อัตโนมัติ) หรือ
 *        - Project Settings > Script Properties > Add: SALT = <ข้อความลับ>
 *   5) Deploy > New deployment > Web app
 *        - Execute as: Me
 *        - Who has access: Anyone
 *      คัดลอก Web app URL ไปใช้เป็น backend ของหน้า GitHub Pages
 *
 * ความปลอดภัย:
 *   - ทุก action ที่แตะข้อมูลคน ต้องส่ง accessToken ของ LIFF มาด้วย
 *   - backend เอา token ไปยืนยันกับ LINE จริง (verify) แล้วดึง UID จาก LINE
 *     => ปลอม UID ไม่ได้
 *   - รหัส 6 หลัก เก็บเป็น hash (SHA-256 + SALT + UID) ไม่เก็บตัวจริง
 ************************************************************/

// ====== CONFIG ======
var MEMBER_SHEET   = 'ชีต1';          // ตารางสมาชิก
var REGISTRY_SHEET = 'UID_Registry';  // ตารางผูก UID
var VERIFIED_SHEET = 'VerifiedMembers'; // ตารางเล็ก (ชื่อที่ verified) ให้ #โทร อ่าน
var LINE_LOGIN_CHANNEL_ID = '2013079956'; // LINE Login channel ID (RPCA60 ลงทะเบียน)
var SHEET_ID = '1aKgcbAi9PlZxxjfpLY8Gf5MxbYjKfu-H_0QhPzXPtCk'; // Google Sheet "edit RPCA_TUM"

// คอลัมน์ในตารางสมาชิก (header ตรงตามชีต)
var COL_NAME   = 'name';
var COL_RANK   = 'rank';
var COL_PHONE  = 'phone';
var COL_PHONE2 = 'โทรศัพท์(สำรอง)';
var COL_LINEID = 'id Line';
var COL_POSITION = 'position';
var COL_UID    = 'uid';

// ====== ENTRY POINTS ======
function doGet(e)  { return handle(e, (e && e.parameter) ? e.parameter : {}); }
function doPost(e) {
  var body = {};
  try { body = JSON.parse(e.postData.contents); } catch (err) { body = {}; }
  return handle(e, body);
}

function handle(e, p) {
  var action = p.action || '';
  var out;
  try {
    switch (action) {
      case 'list':      out = actionList(); break;
      case 'status':    out = actionStatus(p); break;
      case 'checkName': out = actionCheckName(p); break;
      case 'register':  out = actionRegister(p); break;
      case 'getMember': out = actionGetMember(p); break;
      case 'update':    out = actionUpdate(p); break;
      case 'adminAuth':  out = actionAdminAuth(p); break;
      case 'adminList':  out = actionAdminList(p); break;
      case 'adminReset': out = actionAdminReset(p); break;
      case 'access':     out = actionAccess(p); break;
      case 'eventCreate': out = actionEventCreate(p); break;
      case 'eventList':   out = actionEventList(p); break;
      case 'eventDigest': out = actionEventDigest(p); break;
      default:          out = { ok: false, error: 'unknown_action' };
    }
  } catch (err) {
    out = { ok: false, error: 'server_error', detail: String(err) };
  }
  return json(out);
}

function json(obj) {
  return ContentService
    .createTextOutput(JSON.stringify(obj))
    .setMimeType(ContentService.MimeType.JSON);
}

// ====== SHEET HELPERS ======
function ss() { return SpreadsheetApp.getActiveSpreadsheet(); }

function getSheetData(name) {
  var sh = ss().getSheetByName(name);
  if (!sh) throw new Error('sheet not found: ' + name);
  var values = sh.getDataRange().getValues();
  var headers = values.shift().map(function (h) { return String(h).trim(); });
  return { sh: sh, headers: headers, rows: values };
}

function colIndex(headers, name) {
  for (var i = 0; i < headers.length; i++) if (headers[i] === name) return i;
  return -1;
}

// ====== LINE TOKEN VERIFY ======
// ยืนยัน accessToken ของ LIFF กับ LINE แล้วคืน UID จริง (ปลอมไม่ได้)
function verifyToken(accessToken) {
  if (!accessToken) throw new Error('no_token');
  // 1) verify ว่า token ออกให้ channel ของเราและยังไม่หมดอายุ
  var vr = UrlFetchApp.fetch(
    'https://api.line.me/oauth2/v2.1/verify?access_token=' + encodeURIComponent(accessToken),
    { muteHttpExceptions: true });
  if (vr.getResponseCode() !== 200) throw new Error('token_invalid');
  var v = JSON.parse(vr.getContentText());
  if (String(v.client_id) !== String(LINE_LOGIN_CHANNEL_ID)) throw new Error('token_wrong_channel');
  if (Number(v.expires_in) <= 0) throw new Error('token_expired');
  // 2) ดึง profile (UID + ชื่อ)
  var pr = UrlFetchApp.fetch('https://api.line.me/v2/profile', {
    headers: { Authorization: 'Bearer ' + accessToken },
    muteHttpExceptions: true
  });
  if (pr.getResponseCode() !== 200) throw new Error('profile_failed');
  var prof = JSON.parse(pr.getContentText());
  return { uid: prof.userId, displayName: prof.displayName || '', picture: prof.pictureUrl || '' };
}

// ====== PASSWORD HASH ======
function getSalt() {
  var s = PropertiesService.getScriptProperties().getProperty('SALT');
  if (!s) throw new Error('SALT_not_set');
  return s;
}
function hashPassword(uid, password) {
  var raw = getSalt() + '|' + uid + '|' + String(password);
  var bytes = Utilities.computeDigest(Utilities.DigestAlgorithm.SHA_256, raw, Utilities.Charset.UTF_8);
  return bytes.map(function (b) { return ('0' + (b & 0xff).toString(16)).slice(-2); }).join('');
}
// รัน 1 ครั้งเพื่อสร้าง SALT อัตโนมัติ (ถ้ายังไม่มี)
function setupSalt() {
  var props = PropertiesService.getScriptProperties();
  if (!props.getProperty('SALT')) {
    props.setProperty('SALT', Utilities.getUuid() + Utilities.getUuid());
  }
  return props.getProperty('SALT') ? 'SALT ready' : 'failed';
}

// ====== REGISTRY HELPERS ======
// คืน sheet object + ตำแหน่งคอลัมน์ (เพิ่มคอลัมน์ที่ขาดอัตโนมัติ)
function getRegistry() {
  var sh = ss().getSheetByName(REGISTRY_SHEET);
  if (!sh) { sh = ss().insertSheet(REGISTRY_SHEET); sh.appendRow(['userId']); }
  var headers = sh.getRange(1, 1, 1, Math.max(1, sh.getLastColumn())).getValues()[0]
                  .map(function (h) { return String(h).trim(); });
  var need = ['userId', 'registeredName', 'passwordHash', 'verified', 'confirmedAt', 'displayName'];
  need.forEach(function (c) {
    if (headers.indexOf(c) === -1) {
      sh.getRange(1, headers.length + 1).setValue(c);
      headers.push(c);
    }
  });
  return { sh: sh, headers: headers };
}

function registryFindByUid(reg, uid) {
  var last = reg.sh.getLastRow();
  if (last < 2) return null;
  var uidCol = reg.headers.indexOf('userId') + 1;
  var vals = reg.sh.getRange(2, uidCol, last - 1, 1).getValues();
  for (var i = 0; i < vals.length; i++) {
    if (String(vals[i][0]) === String(uid)) return 2 + i; // row number
  }
  return null;
}

function registryRowObj(reg, rowNum) {
  var vals = reg.sh.getRange(rowNum, 1, 1, reg.headers.length).getValues()[0];
  var o = {};
  reg.headers.forEach(function (h, i) { o[h] = vals[i]; });
  o._row = rowNum;
  return o;
}

// หา UID อื่นที่ผูกชื่อนี้อยู่แล้ว (กันแย่งชื่อ)
function registryFindByName(reg, name) {
  var last = reg.sh.getLastRow();
  if (last < 2) return null;
  var nameCol = reg.headers.indexOf('registeredName') + 1;
  var vals = reg.sh.getRange(2, nameCol, last - 1, 1).getValues();
  for (var i = 0; i < vals.length; i++) {
    if (String(vals[i][0]).trim() === String(name).trim()) return 2 + i;
  }
  return null;
}

function setRegistryCell(reg, rowNum, col, value) {
  var idx = reg.headers.indexOf(col);
  if (idx === -1) return;
  reg.sh.getRange(rowNum, idx + 1).setValue(value);
}

// ====== VerifiedMembers (sheet เล็กให้ #โทร อ่าน) ======
function upsertVerified(name) {
  var sh = ss().getSheetByName(VERIFIED_SHEET);
  if (!sh) { sh = ss().insertSheet(VERIFIED_SHEET); sh.appendRow(['name', 'verifiedAt']); }
  var last = sh.getLastRow();
  var names = last >= 2 ? sh.getRange(2, 1, last - 1, 1).getValues() : [];
  for (var i = 0; i < names.length; i++) {
    if (String(names[i][0]).trim() === String(name).trim()) return; // มีแล้ว
  }
  sh.appendRow([name, new Date()]);
}

// ====== MEMBER HELPERS ======
function memberFindByName(data, name) {
  var ci = colIndex(data.headers, COL_NAME);
  for (var r = 0; r < data.rows.length; r++) {
    if (String(data.rows[r][ci]).trim() === String(name).trim()) return r; // index ใน rows
  }
  return -1;
}
function memberObj(data, rowIdx) {
  var o = {};
  data.headers.forEach(function (h, i) { o[h] = data.rows[rowIdx][i]; });
  o._rowNum = rowIdx + 2; // +2 (header + 0-based)
  return o;
}

// ====== ACTIONS ======

// รายชื่อทั้งหมด (dropdown)
function actionList() {
  var data = getSheetData(MEMBER_SHEET);
  var ciName = colIndex(data.headers, COL_NAME);
  var ciRank = colIndex(data.headers, COL_RANK);
  var list = [];
  for (var r = 0; r < data.rows.length; r++) {
    var nm = String(data.rows[r][ciName] || '').trim();
    if (!nm) continue;
    list.push({ name: nm, rank: ciRank >= 0 ? String(data.rows[r][ciRank] || '').trim() : '' });
  }
  return { ok: true, members: list };
}

// สถานะของผู้ล็อกอิน: เคยลงทะเบียนหรือยัง
function actionStatus(p) {
  var who = verifyToken(p.accessToken);
  var reg = getRegistry();
  var rowNum = registryFindByUid(reg, who.uid);
  if (!rowNum) return { ok: true, registered: false, displayName: who.displayName };
  var o = registryRowObj(reg, rowNum);
  // "ลงทะเบียนสมบูรณ์" = ต้องมีรหัสผ่านแล้วเท่านั้น (คนจากระบบเก่ามีชื่อแต่ไม่มีรหัส → ให้ไปตั้งรหัสก่อน)
  return {
    ok: true,
    registered: !!String(o.passwordHash).trim(),
    name: String(o.registeredName).trim(),
    verified: String(o.verified) === 'true' || o.verified === true,
    displayName: who.displayName
  };
}

// เช็คว่าชื่อนี้ว่างไหม (ก่อนลงทะเบียน)
function actionCheckName(p) {
  var who = verifyToken(p.accessToken);
  var reg = getRegistry();
  var owner = registryFindByName(reg, p.name);
  if (owner) {
    var o = registryRowObj(reg, owner);
    var mine = String(o.userId) === String(who.uid);
    return { ok: true, available: mine, alreadyYours: mine };
  }
  return { ok: true, available: true, alreadyYours: false };
}

// ลงทะเบียนครั้งแรก: ผูก UID↔ชื่อ + ตั้งรหัส
function actionRegister(p) {
  var who = verifyToken(p.accessToken);
  var name = String(p.name || '').trim();
  var pwd  = String(p.password || '').trim();
  if (!name) return { ok: false, error: 'no_name' };
  if (!/^\d{6}$/.test(pwd)) return { ok: false, error: 'bad_password' };

  var data = getSheetData(MEMBER_SHEET);
  var mIdx = memberFindByName(data, name);
  if (mIdx === -1) return { ok: false, error: 'name_not_in_sheet' };

  var reg = getRegistry();

  // ชื่อนี้ถูกจองโดย UID อื่นหรือยัง
  var owner = registryFindByName(reg, name);
  if (owner) {
    var oo = registryRowObj(reg, owner);
    if (String(oo.userId) !== String(who.uid)) return { ok: false, error: 'name_taken' };
  }
  // UID นี้ผูกชื่ออื่นไว้แล้วหรือยัง
  var myRow = registryFindByUid(reg, who.uid);
  if (myRow) {
    var mo = registryRowObj(reg, myRow);
    if (String(mo.registeredName).trim() && String(mo.registeredName).trim() !== name) {
      return { ok: false, error: 'uid_has_other_name', current: String(mo.registeredName).trim() };
    }
  }

  var hash = hashPassword(who.uid, pwd);
  var now = new Date();
  if (!myRow) {
    // สร้างแถวใหม่
    var rowArr = new Array(reg.headers.length).fill('');
    rowArr[reg.headers.indexOf('userId')] = who.uid;
    rowArr[reg.headers.indexOf('registeredName')] = name;
    rowArr[reg.headers.indexOf('passwordHash')] = hash;
    rowArr[reg.headers.indexOf('verified')] = 'true';
    rowArr[reg.headers.indexOf('confirmedAt')] = now;
    rowArr[reg.headers.indexOf('displayName')] = who.displayName;
    reg.sh.appendRow(rowArr);
  } else {
    setRegistryCell(reg, myRow, 'registeredName', name);
    setRegistryCell(reg, myRow, 'passwordHash', hash);
    setRegistryCell(reg, myRow, 'verified', 'true');
    setRegistryCell(reg, myRow, 'confirmedAt', now);
    setRegistryCell(reg, myRow, 'displayName', who.displayName);
  }

  // เขียน uid ลงตารางสมาชิก + VerifiedMembers
  var ci_uid = colIndex(data.headers, COL_UID);
  if (ci_uid >= 0) data.sh.getRange(mIdx + 2, ci_uid + 1).setValue(who.uid);
  // ติ๊ก verified ลงชีตสมาชิกตรง ๆ เพื่อให้ #โทร ใน n8n อ่านไปแสดง ✅ ได้เลย (ไม่ต้องเรียก API เพิ่ม)
  var ci_ver = colIndex(data.headers, 'verified');
  if (ci_ver === -1) {
    data.sh.getRange(1, data.headers.length + 1).setValue('verified');
    data.headers.push('verified');
    ci_ver = data.headers.length - 1;
  }
  data.sh.getRange(mIdx + 2, ci_ver + 1).setValue('✅ ยืนยันข้อมูลแล้ว');
  upsertVerified(name);

  return { ok: true, member: publicMember(data, mIdx) };
}

// ดึงข้อมูลของผู้ล็อกอิน (โหมดแก้ไข)
function actionGetMember(p) {
  var who = verifyToken(p.accessToken);
  var reg = getRegistry();
  var rowNum = registryFindByUid(reg, who.uid);
  if (!rowNum) return { ok: false, error: 'not_registered' };
  var o = registryRowObj(reg, rowNum);
  var name = String(o.registeredName).trim();
  if (!name) return { ok: false, error: 'not_registered' };

  var data = getSheetData(MEMBER_SHEET);
  var mIdx = memberFindByName(data, name);
  if (mIdx === -1) return { ok: false, error: 'member_missing' };
  return { ok: true, name: name, member: publicMember(data, mIdx) };
}

// อัปเดตข้อมูล (ต้องใส่รหัสถูก)
function actionUpdate(p) {
  var who = verifyToken(p.accessToken);
  var pwd = String(p.password || '').trim();
  var reg = getRegistry();
  var rowNum = registryFindByUid(reg, who.uid);
  if (!rowNum) return { ok: false, error: 'not_registered' };
  var o = registryRowObj(reg, rowNum);
  var name = String(o.registeredName).trim();
  if (!name) return { ok: false, error: 'not_registered' };

  // ตรวจรหัส
  if (hashPassword(who.uid, pwd) !== String(o.passwordHash)) {
    return { ok: false, error: 'wrong_password' };
  }

  var data = getSheetData(MEMBER_SHEET);
  var mIdx = memberFindByName(data, name);
  if (mIdx === -1) return { ok: false, error: 'member_missing' };
  var rowNumSheet = mIdx + 2;

  // อัปเดตเฉพาะช่องที่แก้ได้ (ใส่ ' นำเบอร์ กัน 0 หาย)
  var updates = {};
  if (p.phone  !== undefined) updates[COL_PHONE]  = p.phone  ? "'" + String(p.phone).replace(/\D/g, '')  : '';
  if (p.phone2 !== undefined) updates[COL_PHONE2] = p.phone2 ? "'" + String(p.phone2).replace(/\D/g, '') : '';
  if (p.lineId !== undefined) updates[COL_LINEID] = String(p.lineId).trim();

  Object.keys(updates).forEach(function (col) {
    var ci = colIndex(data.headers, col);
    if (ci >= 0) data.sh.getRange(rowNumSheet, ci + 1).setValue(updates[col]);
  });

  return { ok: true, member: publicMember(getSheetData(MEMBER_SHEET), mIdx) };
}

// ====== ADMIN (เฉพาะ ADMIN_UID) ======
function getAdminUid() { return PropertiesService.getScriptProperties().getProperty('ADMIN_UID') || ''; }
function requireAdmin(accessToken) {
  var who = verifyToken(accessToken);
  if (!getAdminUid()) throw new Error('admin_not_setup');
  if (String(who.uid) !== String(getAdminUid())) throw new Error('not_admin');
  return who;
}
// one-off: ตั้ง ADMIN_UID = uid ของคนที่ลงทะเบียนแถวแรก (รันครั้งเดียวตอนตั้งค่า)
function setupAdminFromFirstReg() {
  var reg = getRegistry();
  var last = reg.sh.getLastRow();
  if (last < 2) return 'no registrant yet';
  var ci = reg.headers.indexOf('userId');
  var uid = String(reg.sh.getRange(2, ci + 1).getValue()).trim();
  if (!uid) return 'first row has no uid';
  PropertiesService.getScriptProperties().setProperty('ADMIN_UID', uid);
  Logger.log('ADMIN_UID set to ' + uid);
  return 'ADMIN_UID set';
}

// เช็คว่าเป็นแอดมินไหม
function actionAdminAuth(p) {
  var who = requireAdmin(p.accessToken);
  return { ok: true, admin: true, displayName: who.displayName };
}

// รายชื่อคนที่ลงทะเบียนทั้งหมด (สำหรับหน้าแอดมิน)
function actionAdminList(p) {
  requireAdmin(p.accessToken);
  var reg = getRegistry();
  var last = reg.sh.getLastRow();
  var out = [];
  function ci(n) { return reg.headers.indexOf(n); }
  if (last >= 2) {
    var vals = reg.sh.getRange(2, 1, last - 1, reg.headers.length).getValues();
    for (var i = 0; i < vals.length; i++) {
      var name = String(vals[i][ci('registeredName')] || '').trim();
      if (!name) continue;
      out.push({
        name: name,
        displayName: String(vals[i][ci('displayName')] || ''),
        hasPassword: !!String(vals[i][ci('passwordHash')] || '').trim(),
        verified: String(vals[i][ci('verified')]) === 'true' || vals[i][ci('verified')] === true
      });
    }
  }
  out.sort(function (a, b) { return a.name.localeCompare(b.name, 'th'); });
  return { ok: true, count: out.length, members: out };
}

// รีเซ็ตรหัสผ่านของคน (ล้าง passwordHash → เขาตั้งใหม่ตอนเปิดเมนูลงทะเบียน)
function actionAdminReset(p) {
  requireAdmin(p.accessToken);
  var name = String(p.name || '').trim();
  if (!name) return { ok: false, error: 'no_name' };
  var reg = getRegistry();
  var rowNum = registryFindByName(reg, name);
  if (!rowNum) return { ok: false, error: 'not_found' };
  setRegistryCell(reg, rowNum, 'passwordHash', '');
  return { ok: true, name: name };
}

// ====== GATE / BLACKLIST (ให้ n8n เรียกเช็คก่อนตอบคำสั่ง) ======
// ชีต blacklist: คอลัมน์ name, uid, note (ใส่ชื่อ "หรือ" uid ก็ได้)
function getBlacklistSheet() {
  var sh = ss().getSheetByName('blacklist');
  if (!sh) { sh = ss().insertSheet('blacklist'); sh.appendRow(['name', 'uid', 'note']); }
  return sh;
}
function isBlacklisted(name, uid) {
  var sh = getBlacklistSheet();
  var last = sh.getLastRow();
  if (last < 2) return false;
  var ncol = Math.max(1, sh.getLastColumn());
  var vals = sh.getRange(2, 1, last - 1, ncol).getValues();
  var N = String(name || '').trim();
  var U = String(uid || '').trim();
  for (var i = 0; i < vals.length; i++) {
    var bn = String(vals[i][0] || '').trim();
    var bu = ncol >= 2 ? String(vals[i][1] || '').trim() : '';
    if (bn && N && bn === N) return true;
    if (bu && U && bu === U) return true;
  }
  return false;
}
// n8n ส่ง uid (ดิบจาก webhook) มาเช็ค: ลงทะเบียนยัง + ติด blacklist ไหม (ไม่ต้องใช้ token)
function actionAccess(p) {
  var uid = String(p.uid || '').trim();
  if (!uid) return { ok: false, error: 'no_uid', registered: false, blacklisted: false };
  var reg = getRegistry();
  var rowNum = registryFindByUid(reg, uid);
  var registered = false, name = '';
  if (rowNum) {
    var o = registryRowObj(reg, rowNum);
    registered = !!String(o.passwordHash).trim();
    name = String(o.registeredName).trim();
  }
  var black = (name || uid) ? isBlacklisted(name, uid) : false;
  return { ok: true, registered: registered, blacklisted: black, name: name };
}

// ====== EVENTS (ระบบงาน/กิจกรรมรุ่น) ======
// ชีต events: id, createdByUid, createdByName, type, title, detail,
//             dateStart, dateEnd, time, location, mapUrl, contact, imageUrl, status, createdAt
var EVENT_SHEET = 'events';
var EVENT_COLS = ['id', 'createdByUid', 'createdByName', 'type', 'title', 'detail',
  'dateStart', 'dateEnd', 'time', 'location', 'mapUrl', 'contact', 'imageUrl', 'status', 'createdAt'];

function getEventSheet() {
  var sh = ss().getSheetByName(EVENT_SHEET);
  if (!sh) { sh = ss().insertSheet(EVENT_SHEET); sh.appendRow(EVENT_COLS); return { sh: sh, headers: EVENT_COLS.slice() }; }
  var headers = sh.getRange(1, 1, 1, Math.max(1, sh.getLastColumn())).getValues()[0]
                  .map(function (h) { return String(h).trim(); });
  EVENT_COLS.forEach(function (c) {
    if (headers.indexOf(c) === -1) { sh.getRange(1, headers.length + 1).setValue(c); headers.push(c); }
  });
  return { sh: sh, headers: headers };
}

function todayBKK() {
  return Utilities.formatDate(new Date(), 'Asia/Bangkok', 'yyyy-MM-dd');
}

// สร้างงานใหม่ (ต้องมี accessToken เพื่อรู้ว่าใครสร้าง)
function actionEventCreate(p) {
  var prof = verifyToken(p.accessToken); // ปลอม uid ไม่ได้
  var ev = getEventSheet();
  var now = Utilities.formatDate(new Date(), 'Asia/Bangkok', "yyyy-MM-dd'T'HH:mm:ss");
  var id = 'EV' + new Date().getTime();
  var rec = {
    id: id,
    createdByUid: prof.uid,
    createdByName: String(p.createdByName || prof.displayName || '').trim(),
    type: String(p.type || '').trim(),
    title: String(p.title || '').trim(),
    detail: String(p.detail || '').trim(),
    dateStart: String(p.dateStart || '').trim(),
    dateEnd: String(p.dateEnd || '').trim(),
    time: String(p.time || '').trim(),
    location: String(p.location || '').trim(),
    mapUrl: String(p.mapUrl || '').trim(),
    contact: String(p.contact || '').trim(),
    imageUrl: String(p.imageUrl || '').trim(),
    status: 'active',
    createdAt: now
  };
  if (!rec.title) return { ok: false, error: 'no_title' };
  if (!rec.dateStart) return { ok: false, error: 'no_date' };
  var row = ev.headers.map(function (h) { return rec.hasOwnProperty(h) ? rec[h] : ''; });
  ev.sh.appendRow(row);
  return { ok: true, id: id };
}

// คืนรายการงาน เรียงตามวันที่
//  - default: งานที่ยังไม่ผ่าน (dateEnd/dateStart >= วันนี้)
//  - p.date = 'YYYY-MM-DD' : เฉพาะงานของวันนั้น (ใช้ทำ digest)
//  - p.all = '1' : ทั้งหมด
function actionEventList(p) {
  var ev = getEventSheet();
  var last = ev.sh.getLastRow();
  var today = todayBKK();
  var wantDate = String((p && p.date) || '').trim();
  var all = String((p && p.all) || '') === '1';
  var out = [];
  if (last >= 2) {
    var vals = ev.sh.getRange(2, 1, last - 1, ev.headers.length).getValues();
    for (var i = 0; i < vals.length; i++) {
      var o = {};
      ev.headers.forEach(function (h, j) {
        var val = vals[i][j];
        if ((h === 'dateStart' || h === 'dateEnd') && Object.prototype.toString.call(val) === '[object Date]') {
          // Google Sheets แปลงสตริงวันที่เป็น Date — format กลับด้วย timezone ของชีตเพื่อกันวันเลื่อน
          o[h] = Utilities.formatDate(val, ss().getSpreadsheetTimeZone(), 'yyyy-MM-dd');
        } else {
          o[h] = String(val || '').trim();
        }
      });
      if (!o.title) continue;
      if (String(o.status) === 'deleted') continue;
      var ds = o.dateStart, de = o.dateEnd || o.dateStart;
      if (wantDate) {
        // งานที่ครอบคลุมวันนั้น (ds <= wantDate <= de)
        if (!(ds <= wantDate && wantDate <= de)) continue;
      } else if (!all) {
        // ยังไม่ผ่าน: วันสิ้นสุด >= วันนี้
        if (de < today) continue;
      }
      out.push(o);
    }
  }
  out.sort(function (a, b) { return (a.dateStart < b.dateStart) ? -1 : (a.dateStart > b.dateStart ? 1 : 0); });
  // แปลง createdByUid เป็นชื่อจริงในรุ่น (ถ้าลงทะเบียน) → field creator
  if (out.length) {
    var reg = getRegistry();
    var lastR = reg.sh.getLastRow();
    var uidName = {};
    if (lastR >= 2) {
      var uidCol = reg.headers.indexOf('userId');
      var nameCol = reg.headers.indexOf('registeredName');
      if (uidCol >= 0 && nameCol >= 0) {
        var rv = reg.sh.getRange(2, 1, lastR - 1, reg.headers.length).getValues();
        for (var k = 0; k < rv.length; k++) {
          var u = String(rv[k][uidCol] || '').trim();
          if (u) uidName[u] = String(rv[k][nameCol] || '').trim();
        }
      }
    }
    out.forEach(function (o) {
      o.creator = uidName[o.createdByUid] || o.createdByName || '';
    });
  }
  return { ok: true, today: today, count: out.length, events: out };
}

// ====== DIGEST (ตอบงานวันนี้ ครั้งแรกของวันต่อกลุ่ม หลัง 09.00) ======
function getLastDigestSheet() {
  var sh = ss().getSheetByName('lastDigest');
  if (!sh) { sh = ss().insertSheet('lastDigest'); sh.appendRow(['chatId', 'lastSent']); }
  return sh;
}
// n8n เรียกเมื่อมีข้อความ (ไม่ใช่คำสั่ง) หลัง 09.00: คืน events ของวันนี้ถ้ายังไม่เคยส่งวันนี้
function actionEventDigest(p) {
  var chatId = String((p && p.chatId) || '').trim();
  var today = todayBKK();
  if (!chatId) return { ok: true, send: false, today: today };
  var list = actionEventList({ date: today });
  var evs = list.events || [];
  if (evs.length === 0) return { ok: true, send: false, today: today };
  var sh = getLastDigestSheet();
  var last = sh.getLastRow();
  var rowNum = -1;
  if (last >= 2) {
    var vals = sh.getRange(2, 1, last - 1, 2).getValues();
    for (var i = 0; i < vals.length; i++) {
      if (String(vals[i][0]).trim() === chatId) {
        rowNum = 2 + i;
        if (String(vals[i][1]).trim() === today) return { ok: true, send: false, today: today };
        break;
      }
    }
  }
  if (rowNum > 0) { sh.getRange(rowNum, 2).setValue(today); }
  else { sh.appendRow([chatId, today]); }
  return { ok: true, send: true, today: today, events: evs };
}

// รันครั้งเดียวในตัวแก้ไข Apps Script: ใส่งานแต่งจริง (เกตุ & ปาล์มมี่) โดยผู้สร้าง = ภานุภัท กิตติพันธ์
// ค้น uid จากชื่อใน UID_Registry เอง (ไม่ hardcode uid ลงโค้ด)
function addRealWedding() {
  var ev = getEventSheet();
  var last = ev.sh.getLastRow();
  if (last >= 2) {
    var titles = ev.sh.getRange(2, ev.headers.indexOf('title') + 1, last - 1, 1).getValues();
    for (var i = 0; i < titles.length; i++) {
      if (String(titles[i][0]).indexOf('ปาล์มมี่') !== -1) return 'already added';
    }
  }
  var CREATOR_NAME = 'ภานุภัท กิตติพันธ์';
  var reg = getRegistry();
  var rowNum = registryFindByName(reg, CREATOR_NAME);
  var uid = rowNum ? String(registryRowObj(reg, rowNum).userId || '') : '';
  var rec = {
    id: 'EV' + new Date().getTime(),
    createdByUid: uid,
    createdByName: CREATOR_NAME,
    type: 'งานมงคลสมรส',
    title: 'พ.ต.ท.ภานุพงศ์ ชมดารา (เกตุ) ❤️ ประวีณา ยอดเยี่ยม (ปาล์มมี่)',
    detail: '🕗 08.09 น. พิธีหมั้น\n🕙 10.09 น. พิธีมงคลสมรส\n🍽️ 12.00 น. รับประทานอาหารเที่ยง (บุฟเฟต์)',
    dateStart: '2026-12-12',
    dateEnd: '2026-12-12',
    time: '08.09 น.',
    location: 'โพธาลัย กรุงเทพฯ (CHILL OUT ROOM) PHOTHALAI BANGKOK',
    mapUrl: 'https://maps.app.goo.gl/s7ARCJC5oYSi86n89',
    contact: '',
    imageUrl: '',
    status: 'active',
    createdAt: Utilities.formatDate(new Date(), 'Asia/Bangkok', "yyyy-MM-dd'T'HH:mm:ss")
  };
  var row = ev.headers.map(function (h) { return rec.hasOwnProperty(h) ? rec[h] : ''; });
  ev.sh.appendRow(row);
  return 'added wedding, creator uid found: ' + (uid ? 'yes' : 'NO(name not in registry)');
}

// รันครั้งเดียวในตัวแก้ไข Apps Script: ล้างงานทั้งหมด แล้วใส่งาน "ทดสอบระบบ" (mockup)
function resetEventsToMock() {
  var ev = getEventSheet();
  var last = ev.sh.getLastRow();
  // ล้างข้อมูลเดิมทั้งหมด (เก็บหัวตาราง)
  if (last >= 2) { ev.sh.deleteRows(2, last - 1); }
  var mocks = [
    {
      type: 'งานมงคลสมรส',
      title: 'พ.ต.อ.ทดสอบ ระบบ (เทส) ❤️ น.ส.ตัวอย่าง ทดลอง (ม็อค)',
      detail: '🧪 ข้อมูลทดสอบระบบ\n🕗 09.00 น. พิธีหมั้น\n🕙 10.30 น. พิธีมงคลสมรส\n🍽️ 12.00 น. รับประทานอาหารกลางวัน',
      dateStart: '2026-12-20', dateEnd: '2026-12-20', time: '09.00 น.',
      location: 'หอประชุมทดสอบ (MOCK VENUE) กรุงเทพฯ',
      mapUrl: 'https://maps.google.com/?q=bangkok', contact: '0800000000'
    },
    {
      type: 'งานบวช',
      title: 'งานอุปสมบท นายทดสอบ สอง (ม็อค)',
      detail: '🧪 ข้อมูลทดสอบระบบ\nนาคเอก — บวช ณ วัดทดสอบ',
      dateStart: '2026-12-28', dateEnd: '2026-12-29', time: '08.00 น.',
      location: 'วัดทดสอบธรรม (MOCK) จ.ทดสอบ',
      mapUrl: '', contact: ''
    }
  ];
  mocks.forEach(function (m) {
    var rec = {
      id: 'EV' + new Date().getTime() + Math.floor(Math.random() * 1000),
      createdByUid: 'mock', createdByName: 'ระบบทดสอบ',
      type: m.type, title: m.title, detail: m.detail,
      dateStart: m.dateStart, dateEnd: m.dateEnd, time: m.time,
      location: m.location, mapUrl: m.mapUrl, contact: m.contact,
      imageUrl: '', status: 'active',
      createdAt: Utilities.formatDate(new Date(), 'Asia/Bangkok', "yyyy-MM-dd'T'HH:mm:ss")
    };
    var row = ev.headers.map(function (h) { return rec.hasOwnProperty(h) ? rec[h] : ''; });
    ev.sh.appendRow(row);
  });
  return 'reset done: ' + mocks.length + ' mock events';
}

// ส่งเฉพาะฟิลด์ที่โชว์ได้ (ตัด ' นำเบอร์ออก)
function publicMember(data, mIdx) {
  var o = memberObj(data, mIdx);
  function clean(v) { return String(v || '').replace(/^'/, ''); }
  return {
    name:     clean(o[COL_NAME]),
    rank:     clean(o[COL_RANK]),
    position: clean(o[COL_POSITION]),
    phone:    clean(o[COL_PHONE]).replace(/\D/g, ''),
    phone2:   clean(o[COL_PHONE2]).replace(/\D/g, ''),
    lineId:   clean(o[COL_LINEID])
  };
}
