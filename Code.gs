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
 * 처음 한 번: 프로젝트 설정 > 스크립트 속성에 API_KEY 를 추가하세요 (팀이 함께 쓸 접근 키).
 */

var COLLECTIONS = ['entries', 'meals', 'months', 'uploads'];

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
    var key = PropertiesService.getScriptProperties().getProperty('API_KEY');
    if (!key) return json_({ ok: false, error: 'no_key_set' });
    if (req.key !== key) return json_({ ok: false, error: 'unauthorized' });
    if (req.op === 'ping') return json_({ ok: true, sheet: SpreadsheetApp.getActive().getName() });
    if (req.op === 'read') {
      var cache = {};
      var results = (req.queries || []).map(function (q) { return runQuery_(q, cache); });
      return json_({ ok: true, results: results });
    }
    if (req.op === 'batch') {
      var lock = LockService.getScriptLock();
      lock.waitLock(30000);
      try { applyBatch_(req.writes || []); } finally { lock.releaseLock(); }
      return json_({ ok: true, count: (req.writes || []).length });
    }
    return json_({ ok: false, error: 'unknown_op' });
  } catch (err) {
    return json_({ ok: false, error: String(err && err.message || err) });
  }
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
    docs.push({ id: id, data: d });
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

function runQuery_(q, cache) {
  var tbl = cache[q.col] || (cache[q.col] = load_(q.col));
  if (q.id) {
    var hit = tbl.docs.filter(function (d) { return d.id === q.id; })[0];
    return hit ? [hit] : [];
  }
  var docs = tbl.docs.filter(function (d) {
    return (q.where || []).every(function (w) { return match_(d.data[w[0]], w[1], w[2]); });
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

function applyBatch_(writes) {
  var byCol = {};
  writes.forEach(function (w) { (byCol[w.col] = byCol[w.col] || []).push(w); });
  Object.keys(byCol).forEach(function (col) {
    var tbl = load_(col);
    var index = {};
    tbl.docs.forEach(function (d, i) { index[d.id] = i; });
    var docs = tbl.docs;
    byCol[col].forEach(function (w) {
      var id = String(w.id || '');
      if (!id) return;
      var i = index[id];
      if (w.op === 'delete') {
        if (i !== undefined) docs[i] = null;
        delete index[id];
        return;
      }
      var data = w.data || {};
      if (w.op === 'update' && i !== undefined && docs[i]) {
        var merged = docs[i].data;
        Object.keys(data).forEach(function (k) { if (data[k] === null) delete merged[k]; else merged[k] = data[k]; });
      } else if (i !== undefined && docs[i]) {
        docs[i].data = clean_(data);
      } else {
        index[id] = docs.length;
        docs.push({ id: id, data: clean_(data) });
      }
    });
    save_(tbl, docs.filter(Boolean));
  });
}

function clean_(o) {
  var r = {};
  Object.keys(o).forEach(function (k) { if (o[k] !== null && o[k] !== undefined) r[k] = o[k]; });
  return r;
}

function save_(tbl, docs) {
  var sh = tbl.sheet, headers = tbl.headers.slice();
  if (headers[0] !== 'id') headers[0] = 'id';
  docs.forEach(function (d) {
    Object.keys(d.data).forEach(function (k) { if (headers.indexOf(k) < 0) headers.push(k); });
  });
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
