/**
 * 직원식당 매입 보고 — Google 스프레드시트 저장소 (Apps Script)
 *
 * 이 스크립트는 스프레드시트에 붙여서(확장 프로그램 > Apps Script) 씁니다.
 * 시트 4개를 자동으로 만들어 씁니다.
 *   entries  : 매입 내역 (거래명세서·법인카드 한 줄 = 한 행)
 *   meals    : 일별 식수 인원
 *   months   : 월별 보고서 메모
 *   uploads  : 한꺼번에 올린 자료 기록
 * 1행은 머리글(id + 항목 이름)이고, 새 항목이 생기면 열이 오른쪽에 자동으로 붙습니다.
 *
 * 프로젝트 설정 > 스크립트 속성
 *   API_KEY   : 로그인 표시(토큰)를 서명하는 비밀값. 아무에게도 알려 줄 필요 없음
 *   PW_ADMIN  : 관리자 비밀번호 (아이디 admin)
 * 직원은 웹앱에서 가입 신청 → 관리자가 '사용자 관리'에서 승인하면 로그인할 수 있습니다.
 * 가입한 사용자는 users 시트에 저장됩니다 (비밀번호는 암호화된 값만 저장).
 */

var COLLECTIONS = ['entries', 'meals', 'months', 'uploads'];
var USERS_SHEET = 'users';
var USER_COLS = ['id', 'name', 'status', 'role', 'salt', 'hash', 'createdAt', 'approvedAt', 'lastLogin'];
var TOKEN_DAYS = 30;

function doGet(e) {
  var p = (e && e.parameter) || {};
  if (p.q) return handle_(JSON.parse(p.q));
  return json_({ ok: true, app: 'maeip', note: '직원식당 매입 보고 저장소입니다.' });
}

function doPost(e) {
  var body = {};
  try { body = JSON.parse(e.postData.contents || '{}'); } catch (err) { return json_({ ok: false, error: 'bad_json' }); }
  return handle_(body);
}

function handle_(req) {
  try {
    var props = PropertiesService.getScriptProperties();
    var secret = props.getProperty('API_KEY');
    if (!secret) return json_({ ok: false, error: 'no_key_set' });
    if (req.op === 'login') return json_(login_(req, props, secret));
    if (req.op === 'signup') return json_(signup_(req));
    var who = verify_(req.token, props, secret);
    if (!who) return json_({ ok: false, error: 'login_required' });
    if (req.op === 'ping') return json_({ ok: true, sheet: SpreadsheetApp.getActive().getName(), user: who.id, name: who.name, admin: who.admin });
    if (req.op === 'passwd') return json_(passwd_(req, who, props, secret));
    if (req.op === 'users') {
      if (!who.admin) return json_({ ok: false, error: 'forbidden' });
      return json_(manageUsers_(req));
    }
    if (req.op === 'read') {
      var cache = {};
      var results = (req.queries || []).map(function (q) { return runQuery_(q, cache, who); });
      return json_({ ok: true, results: results });
    }
    if (req.op === 'batch') {
      var lock = LockService.getScriptLock();
      lock.waitLock(30000);
      try { applyBatch_(req.writes || [], who); } finally { lock.releaseLock(); }
      return json_({ ok: true, count: (req.writes || []).length });
    }
    return json_({ ok: false, error: 'unknown_op' });
  } catch (err) {
    return json_({ ok: false, error: String(err && err.message || err) });
  }
}

/* ---------- 사용자 ---------- */

function usersSheet_() {
  var ss = SpreadsheetApp.getActive();
  var sh = ss.getSheetByName(USERS_SHEET);
  if (!sh) {
    sh = ss.insertSheet(USERS_SHEET);
    sh.getRange(1, 1, 1, USER_COLS.length).setValues([USER_COLS]);
    sh.setFrozenRows(1);
  }
  return sh;
}
function readUsers_() {
  var sh = usersSheet_();
  var v = sh.getDataRange().getValues();
  var out = [];
  for (var r = 1; r < v.length; r++) {
    if (!String(v[r][0] || '').trim()) continue;
    var u = { row: r + 1 };
    USER_COLS.forEach(function (c, i) { u[c] = v[r][i] instanceof Date ? v[r][i].toISOString() : String(v[r][i] === undefined ? '' : v[r][i]); });
    out.push(u);
  }
  return out;
}
function writeUser_(u) {
  var sh = usersSheet_();
  var row = USER_COLS.map(function (c) { var x = u[c] == null ? '' : String(u[c]); return /^[=+\-@\d]/.test(x) ? "'" + x : x; });
  if (u.row) sh.getRange(u.row, 1, 1, USER_COLS.length).setValues([row]);
  else sh.getRange(sh.getLastRow() + 1, 1, 1, USER_COLS.length).setValues([row]);
}
function findUser_(id) {
  return readUsers_().filter(function (u) { return u.id === id; })[0] || null;
}
function hash_(salt, pw) {
  return Utilities.base64Encode(Utilities.computeDigest(Utilities.DigestAlgorithm.SHA_256, salt + '|' + pw, Utilities.Charset.UTF_8));
}
function cleanId_(x) { return String(x || '').trim().toLowerCase(); }

function signup_(req) {
  var id = cleanId_(req.user), name = String(req.name || '').trim(), pw = String(req.pw || '');
  if (!/^[a-z0-9._-]{3,20}$/.test(id)) return { ok: false, error: 'bad_id' };
  if (!name || name.length > 20) return { ok: false, error: 'bad_name' };
  if (pw.length < 4) return { ok: false, error: 'short_pw' };
  if (id === 'admin') return { ok: false, error: 'id_taken' };
  var lock = LockService.getScriptLock();
  lock.waitLock(30000);
  try {
    if (findUser_(id)) return { ok: false, error: 'id_taken' };
    var salt = Utilities.getUuid();
    writeUser_({ id: id, name: name, status: 'pending', role: 'user', salt: salt, hash: hash_(salt, pw), createdAt: new Date().toISOString() });
  } finally { lock.releaseLock(); }
  return { ok: true, status: 'pending' };
}

function login_(req, props, secret) {
  var id = cleanId_(req.user), pw = String(req.pw || '');
  var fail = function (code) { Utilities.sleep(1000); return { ok: false, error: code }; };
  if (id === 'admin') {
    var apw = props.getProperty('PW_ADMIN');
    if (!apw || pw !== apw) return fail('bad_login');
    return issue_('admin', '관리자', true, secret + apw);
  }
  var u = findUser_(id);
  if (!u || hash_(u.salt, pw) !== u.hash) return fail('bad_login');
  if (u.status === 'pending') return { ok: false, error: 'pending' };
  if (u.status !== 'active') return { ok: false, error: 'disabled' };
  u.lastLogin = new Date().toISOString();
  writeUser_(u);
  return issue_(u.id, u.name, u.role === 'admin', secret + u.hash);
}

function issue_(id, name, admin, key) {
  var exp = Date.now() + TOKEN_DAYS * 86400000;
  var body = id + '|' + exp;
  return { ok: true, token: body + '|' + sign_(body, key), user: id, name: name, admin: !!admin, exp: exp };
}

function verify_(token, props, secret) {
  var parts = String(token || '').split('|');
  if (parts.length !== 3) return null;
  var id = parts[0], exp = Number(parts[1]);
  if (!(exp > Date.now())) return null;
  var key, who;
  if (id === 'admin') {
    var apw = props.getProperty('PW_ADMIN');
    if (!apw) return null;
    key = secret + apw; who = { id: 'admin', name: '관리자', admin: true };
  } else {
    var u = findUser_(id);
    if (!u || u.status !== 'active') return null;
    key = secret + u.hash; who = { id: u.id, name: u.name, admin: u.role === 'admin' };
  }
  return sign_(id + '|' + exp, key) === parts[2] ? who : null;
}

function sign_(text, key) {
  return Utilities.base64EncodeWebSafe(Utilities.computeHmacSha256Signature(text, key)).replace(/=+$/, '');
}

function passwd_(req, who, props, secret) {
  if (who.id === 'admin') return { ok: false, error: 'admin_pw_in_props' };
  var u = findUser_(who.id);
  if (!u || hash_(u.salt, String(req.old || '')) !== u.hash) return { ok: false, error: 'bad_login' };
  if (String(req.pw || '').length < 4) return { ok: false, error: 'short_pw' };
  u.salt = Utilities.getUuid(); u.hash = hash_(u.salt, String(req.pw));
  writeUser_(u);
  return issue_(u.id, u.name, u.role === 'admin', secret + u.hash);
}

function manageUsers_(req) {
  var lock = LockService.getScriptLock();
  lock.waitLock(30000);
  try {
    if (req.action && req.action !== 'list') {
      var u = findUser_(cleanId_(req.id));
      if (!u) return { ok: false, error: 'no_user' };
      if (req.action === 'approve' || req.action === 'enable') { u.status = 'active'; if (!u.approvedAt) u.approvedAt = new Date().toISOString(); }
      else if (req.action === 'disable') u.status = 'disabled';
      else if (req.action === 'admin') u.role = 'admin';
      else if (req.action === 'user') u.role = 'user';
      else if (req.action === 'reset') {
        if (String(req.pw || '').length < 4) return { ok: false, error: 'short_pw' };
        u.salt = Utilities.getUuid(); u.hash = hash_(u.salt, String(req.pw));
      } else if (req.action === 'delete') {
        usersSheet_().deleteRow(u.row);
        u = null;
      } else return { ok: false, error: 'bad_action' };
      if (u) writeUser_(u);
    }
    return { ok: true, users: readUsers_().map(function (x) {
      return { id: x.id, name: x.name, status: x.status, role: x.role, createdAt: x.createdAt, approvedAt: x.approvedAt, lastLogin: x.lastLogin };
    }) };
  } finally { lock.releaseLock(); }
}

/* 일반 사용자: '지난기록'(올린 자료) 지우기는 관리자만 */
function allowed_(col, op, who) {
  if (who.admin) return true;
  if (col === 'uploads' && op === 'delete') return false;
  return true;
}

function json_(o) {
  return ContentService.createTextOutput(JSON.stringify(o)).setMimeType(ContentService.MimeType.JSON);
}

/* ---------- 시트 읽기 ---------- */

function sheet_(name) {
  if (COLLECTIONS.indexOf(name) < 0) throw new Error('unknown collection: ' + name);
  var ss = SpreadsheetApp.getActive();
  var sh = ss.getSheetByName(name);
  if (!sh) {
    sh = ss.insertSheet(name);
    sh.getRange(1, 1).setValue('id');
    sh.setFrozenRows(1);
  }
  return sh;
}

function load_(name) {
  var sh = sheet_(name);
  var values = sh.getDataRange().getValues();
  var headers = (values[0] || ['id']).map(String);
  var tz = SpreadsheetApp.getActive().getSpreadsheetTimeZone();
  var docs = [];
  for (var r = 1; r < values.length; r++) {
    var row = values[r];
    var id = String(row[0] || '').trim();
    if (!id) continue;
    var d = {};
    for (var c = 1; c < headers.length; c++) {
      var h = headers[c];
      if (!h) continue;
      var v = fromCell_(row[c], tz);
      if (v !== undefined) d[h] = v;
    }
    docs.push({ id: id, data: d, row: r + 1 });
  }
  return { sheet: sh, headers: headers, docs: docs };
}

function fromCell_(v, tz) {
  if (v === '' || v === null) return undefined;
  if (v instanceof Date) {
    if (v.getHours() === 0 && v.getMinutes() === 0 && v.getSeconds() === 0) return Utilities.formatDate(v, tz, 'yyyy-MM-dd');
    return v.toISOString();
  }
  if (typeof v === 'string') {
    var t = v.charAt(0);
    if ((t === '[' || t === '{') && v.length > 1) {
      try { return JSON.parse(v); } catch (e) { return v; }
    }
  }
  return v;
}

/* ---------- 검색 ---------- */

function runQuery_(q, cache, who) {
  var tbl = cache[q.col] || (cache[q.col] = load_(q.col));
  var mine = function () { return true; };
  if (q.id) {
    var hit = tbl.docs.filter(function (d) { return d.id === q.id; })[0];
    return hit && mine(hit) ? [hit] : [];
  }
  var docs = tbl.docs.filter(function (d) {
    return mine(d) && (q.where || []).every(function (w) { return match_(d.data[w[0]], w[1], w[2]); });
  });
  if (q.orderBy) {
    var f = q.orderBy[0], dir = q.orderBy[1] === 'desc' ? -1 : 1;
    docs.sort(function (a, b) {
      var x = a.data[f], y = b.data[f];
      if (x === undefined) return 1; if (y === undefined) return -1;
      return x < y ? -dir : x > y ? dir : 0;
    });
  }
  if (q.limit) docs = docs.slice(0, q.limit);
  return docs;
}

function match_(v, op, x) {
  switch (op) {
    case '==': return v === x;
    case '!=': return v !== x;
    case '<': return v !== undefined && v < x;
    case '<=': return v !== undefined && v <= x;
    case '>': return v !== undefined && v > x;
    case '>=': return v !== undefined && v >= x;
    case 'in': return (x || []).indexOf(v) >= 0;
    case 'not-in': return (x || []).indexOf(v) < 0;
    case 'array-contains': return Array.isArray(v) && v.indexOf(x) >= 0;
  }
  return false;
}

/* ---------- 쓰기 ---------- */

function applyBatch_(writes, who) {
  var byCol = {}, tables = {};
  writes.forEach(function (w) { (byCol[w.col] = byCol[w.col] || []).push(w); });
  Object.keys(byCol).forEach(function (col) { tables[col] = load_(col); });
  writes.forEach(function (w) { if (!allowed_(w.col, w.op, who)) throw new Error('forbidden'); });
  Object.keys(byCol).forEach(function (col) {
    var tbl = tables[col];
    var index = {};
    tbl.docs.forEach(function (d, i) { index[d.id] = i; });
    var docs = tbl.docs, hasDelete = false;
    byCol[col].forEach(function (w) {
      var id = String(w.id || '');
      if (!id) return;
      var i = index[id];
      if (w.op === 'delete') {
        if (i !== undefined) { docs[i] = null; hasDelete = true; }
        delete index[id];
        return;
      }
      var data = w.data || {};
      if (w.op === 'set' && i === undefined && !data.by) data.by = who.name;
      if (w.op !== 'delete' && i !== undefined) data.editedBy = who.name;
      if (w.op === 'update' && i !== undefined && docs[i]) {
        var merged = docs[i].data;
        Object.keys(data).forEach(function (k) { if (data[k] === null) delete merged[k]; else merged[k] = data[k]; });
        docs[i].dirty = true;
      } else if (i !== undefined && docs[i]) {
        docs[i].data = clean_(data); docs[i].dirty = true;
      } else {
        index[id] = docs.length;
        docs.push({ id: id, data: clean_(data), dirty: true });
      }
    });
    save_(tbl, docs.filter(Boolean), hasDelete);
  });
}

function clean_(o) {
  var r = {};
  Object.keys(o).forEach(function (k) { if (o[k] !== null && o[k] !== undefined) r[k] = o[k]; });
  return r;
}

/* 바뀐 줄만 씁니다: 새 줄은 맨 아래에 한 번에 붙이고, 고친 줄은 그 줄만. 지운 줄이 있거나 고친 줄이 많으면 시트를 한 번에 다시 씁니다. */
function save_(tbl, docs, hasDelete) {
  var sh = tbl.sheet, headers = tbl.headers.slice();
  if (headers[0] !== 'id') headers[0] = 'id';
  var headerCount = headers.length;
  docs.forEach(function (d) {
    if (!d.dirty) return;
    Object.keys(d.data).forEach(function (k) { if (headers.indexOf(k) < 0) headers.push(k); });
  });
  var toRow = function (d) { return headers.map(function (h, c) { return c === 0 ? toCell_(d.id) : toCell_(d.data[h]); }); };
  var changed = docs.filter(function (d) { return d.dirty && d.row; });
  var added = docs.filter(function (d) { return d.dirty && !d.row; });
  if (!hasDelete && changed.length <= 40) {
    if (headers.length > headerCount) sh.getRange(1, 1, 1, headers.length).setValues([headers]);
    changed.forEach(function (d) { sh.getRange(d.row, 1, 1, headers.length).setValues([toRow(d)]); });
    if (added.length) sh.getRange(Math.max(sh.getLastRow(), 1) + 1, 1, added.length, headers.length).setValues(added.map(toRow));
    return;
  }
  docs.forEach(function (d) { Object.keys(d.data).forEach(function (k) { if (headers.indexOf(k) < 0) headers.push(k); }); });
  var rows = [headers];
  docs.forEach(function (d) {
    var row = headers.map(function (h, c) { return c === 0 ? toCell_(d.id) : toCell_(d.data[h]); });
    rows.push(row);
  });
  var oldRows = sh.getLastRow(), oldCols = sh.getLastColumn();
  sh.getRange(1, 1, rows.length, headers.length).setValues(rows);
  if (oldRows > rows.length) sh.getRange(rows.length + 1, 1, oldRows - rows.length, Math.max(oldCols, headers.length)).clearContent();
  sh.setFrozenRows(1);
}

function toCell_(v) {
  if (v === undefined || v === null) return '';
  if (typeof v === 'number' || typeof v === 'boolean') return v;
  if (typeof v === 'object') return "'" + JSON.stringify(v);
  var s = String(v);
  // 날짜·숫자처럼 보이는 글자, 수식처럼 시작하는 글자는 글자 그대로 저장
  if (/^[=+\-@]/.test(s) || /^[\d\s.,:\/\-+TZ]+$/.test(s)) return "'" + s;
  return s;
}

/** 스크립트 편집기에서 한 번 실행하면 시트 4개를 미리 만듭니다 (선택). */
function setup() {
  COLLECTIONS.forEach(sheet_);
}
