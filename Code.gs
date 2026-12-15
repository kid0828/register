/**
 * 출결체크 시스템 - 서버 코드 (Google Apps Script)
 * Apps Script 프로젝트의 Code.gs 에 전체를 붙여넣으세요.
 */

var DOMAIN = 'hyewon.sen.hs.kr';   // 이 도메인의 계정만 로그인할 수 있습니다.
var TZ = 'Asia/Seoul';

var SHEETS = {
  students: { name: '학생', head: ['학번', '성명', '전화번호', '부모님 전화번호', '담임 전화번호'] },
  records:  { name: '출결', head: ['날짜', '교시ID', '교시', '반', '미출석 학번', '미출석 명단', '미출석 수', '전체 수', '입력자', '입력시각', '마지막 정정'] },
  edits:    { name: '정정기록', head: ['시각', '날짜', '교시', '학번', '성명', '이전', '이후', '정정자'] },
  sends:    { name: '문자기록', head: ['시각', '날짜', '교시ID', '교시', '학번', '성명', '종류', '대상', '방식', '결과', '보낸 사람'] }
};

var TARGET_LABEL = { student: '학생', parent: '부모님', teacher: '담임' };

var DEFAULTS = {
  school: '혜원여고',
  periods: [
    { id: 'p1', name: '1교시', start: '08:30' },
    { id: 'p2', name: '2교시', start: '09:30' },
    { id: 'p3', name: '3교시', start: '10:30' },
    { id: 'p4', name: '4교시', start: '11:30' },
    { id: 'p5', name: '5교시', start: '13:20' },
    { id: 'p6', name: '6교시', start: '14:20' },
    { id: 'p7', name: '7교시', start: '15:20' }
  ],
  mode: 'phone',                    // phone: 선생님 휴대폰 문자앱(무료) / solapi: 자동 발송(유료)
  targets: ['student'],
  absentText: '[{학교}] {이름} 학생, {날짜} {교시} 미출석입니다. 담임선생님께 연락 바랍니다.',
  fixText: '[{학교}] {이름} 학생, {날짜} {교시} 출석으로 정정되었습니다.',
  allowed: [],                      // 비어 있으면 도메인 계정 전체 허용
  sender: ''
};

/* ---------- 화면 ---------- */

function doGet() {
  var email = currentEmail_();
  var out;
  if (!isAllowed_(email)) {
    out = HtmlService.createHtmlOutput(
      '<meta charset="utf-8"><div style="font:17px/1.7 sans-serif;max-width:420px;margin:15vh auto;padding:0 20px">' +
      '<h1 style="font-size:24px">접속할 수 없는 계정입니다</h1>' +
      '<p><b>@' + DOMAIN + '</b> 계정 중 사용이 허용된 계정만 들어올 수 있습니다. ' +
      '브라우저에서 학교 계정으로 바꿔 로그인한 뒤 다시 열어 주세요.</p></div>');
  } else {
    out = HtmlService.createHtmlOutputFromFile('index');
  }
  return out.setTitle('출결체크').addMetaTag('viewport', 'width=device-width, initial-scale=1');
}

/* ---------- 로그인 확인 ---------- */

function currentEmail_() {
  return String(Session.getActiveUser().getEmail() || '').toLowerCase();
}

function isAdmin_(email) {
  return !!email && email === String(Session.getEffectiveUser().getEmail() || '').toLowerCase();
}

function isAllowed_(email) {
  var at = email.lastIndexOf('@');
  if (at < 1 || email.slice(at + 1) !== DOMAIN) return false;
  if (isAdmin_(email)) return true;
  var allowed = settings_().allowed;
  return !allowed.length || allowed.indexOf(email) >= 0;
}

/* ---------- 화면에서 부르는 유일한 함수 ---------- */

function api(action, payload) {
  var email = currentEmail_();
  if (!isAllowed_(email)) throw new Error('@' + DOMAIN + ' 허용 계정으로 로그인해 주세요.');
  var p = payload || {};
  switch (action) {
    case 'boot':          return boot_(email);
    case 'day':           return day_(checkDate_(p.date));
    case 'complete':      return complete_(p, email);
    case 'correct':       return correct_(p, email);
    case 'send':          return send_(p, email);
    case 'opened':        return opened_(p, email);
    case 'saveStudents':  return saveStudents_(p);
    case 'deleteStudent': return deleteStudent_(p);
    case 'saveSettings':  return saveSettings_(p, email);
  }
  throw new Error('알 수 없는 요청입니다.');
}

function boot_(email) {
  return {
    email: email, admin: isAdmin_(email), domain: DOMAIN,
    today: today_(), now: Utilities.formatDate(new Date(), TZ, 'HH:mm'),
    students: students_(), settings: publicSettings_(isAdmin_(email)), day: day_(today_())
  };
}

/* ---------- 시트 ---------- */

/** 시트에서 만든 프로젝트면 그 시트를, 아니면 '출결체크 데이터' 시트를 한 번 만들어 계속 씁니다. */
var BOOK = null;
function book_() {
  if (BOOK) return BOOK;
  BOOK = SpreadsheetApp.getActiveSpreadsheet();
  if (BOOK) return BOOK;
  var props = PropertiesService.getScriptProperties(), id = props.getProperty('BOOK_ID');
  if (id) return (BOOK = SpreadsheetApp.openById(id));
  BOOK = SpreadsheetApp.create('출결체크 데이터');
  props.setProperty('BOOK_ID', BOOK.getId());
  return BOOK;
}

function sheet_(key) {
  var def = SHEETS[key], ss = book_(), sh = ss.getSheetByName(def.name);
  if (!sh) {
    sh = ss.insertSheet(def.name);
    // 전화번호 맨 앞의 0과 날짜가 바뀌지 않도록 모든 칸을 텍스트로 둡니다.
    sh.getRange(1, 1, sh.getMaxRows(), def.head.length).setNumberFormat('@');
    sh.getRange(1, 1, 1, def.head.length).setValues([def.head]).setFontWeight('bold');
    sh.setFrozenRows(1);
  }
  return sh;
}

function append_(key, rows) {
  if (!rows.length) return;
  var sh = sheet_(key), start = sh.getLastRow() + 1, width = SHEETS[key].head.length;
  var lack = start + rows.length - 1 - sh.getMaxRows();
  if (lack > 0) sh.insertRowsAfter(sh.getMaxRows(), lack + 200);
  sh.getRange(start, 1, rows.length, width).setNumberFormat('@').setValues(rows.map(function (r) { return r.map(safe_); }));
}

/** 시트가 수식으로 읽을 수 있는 값은 글자로 저장합니다. */
function safe_(v) {
  v = String(v === null || v === undefined ? '' : v);
  return /^[=+]/.test(v) ? "'" + v : v;
}

/** 해당 날짜의 행만 읽습니다(기록이 많아져도 느려지지 않도록). */
function rowsOf_(key, date) {
  var sh = sheet_(key), last = sh.getLastRow(), col = key === 'records' ? 1 : 2, first = 0, end = 0;
  if (last < 2) return [];
  sh.getRange(2, col, last - 1, 1).getDisplayValues().forEach(function (r, i) {
    if (r[0] === date) { if (!first) first = i + 2; end = i + 2; }
  });
  if (!first) return [];
  return sh.getRange(first, 1, end - first + 1, SHEETS[key].head.length).getDisplayValues()
    .map(function (r, i) { return { row: first + i, v: r }; })
    .filter(function (r) { return r.v[col - 1] === date; });
}

function locked_(fn) {
  var lock = LockService.getScriptLock();
  if (!lock.tryLock(20000)) throw new Error('다른 선생님이 저장 중입니다. 잠시 후 다시 눌러 주세요.');
  try { var r = fn(); SpreadsheetApp.flush(); return r; } finally { lock.releaseLock(); }
}

/* ---------- 날짜 ---------- */

function today_() { return Utilities.formatDate(new Date(), TZ, 'yyyy-MM-dd'); }
function stamp_() { return Utilities.formatDate(new Date(), TZ, 'yyyy-MM-dd HH:mm:ss'); }
function checkDate_(d) {
  if (!/^\d{4}-\d{2}-\d{2}$/.test(String(d))) throw new Error('날짜가 올바르지 않습니다.');
  return d;
}

/* ---------- 학생 ---------- */

function students_() {
  var sh = sheet_('students'), last = sh.getLastRow();
  if (last < 2) return [];
  return sh.getRange(2, 1, last - 1, 5).getDisplayValues()
    .filter(function (r) { return r[0] && r[1]; })
    .map(function (r) {
      return { id: r[0].trim(), name: r[1].trim(), phone: digits_(r[2]), parent: digits_(r[3]), teacher: digits_(r[4]), cls: classOf_(r[0].trim()) };
    })
    .sort(function (a, b) { return a.id.length - b.id.length || (a.id < b.id ? -1 : a.id > b.id ? 1 : 0); });
}

/** 30215 -> 3-2, 3215 -> 3-2 (학년·반·번호). 그 밖의 학번은 '기타'. */
function classOf_(id) {
  if (/^\d{5}$/.test(id)) return id[0] + '-' + Number(id.slice(1, 3));
  if (/^\d{4}$/.test(id)) return id[0] + '-' + id[1];
  return '기타';
}

function digits_(v) {
  v = String(v || '').replace(/\D/g, '');
  if (/^82(10|2)/.test(v)) v = '0' + v.slice(2);
  if (/^10\d{8}$/.test(v)) v = '0' + v;        // 엑셀에서 맨 앞 0이 빠진 휴대폰 번호
  return v;
}

function cleanStudent_(s) {
  var out = { id: String(s.id || '').trim(), name: String(s.name || '').trim().replace(/^[=+\-@']+/, '').slice(0, 30) };
  if (!/^\d{3,10}$/.test(out.id)) throw new Error('학번은 숫자로 입력해 주세요: ' + (out.id || '(빈칸)'));
  if (!out.name) throw new Error(out.id + ': 성명을 입력해 주세요.');
  [['phone', '전화번호'], ['parent', '부모님 전화번호'], ['teacher', '담임 전화번호']].forEach(function (f) {
    out[f[0]] = digits_(s[f[0]]);
    if (out[f[0]] && !/^0\d{8,10}$/.test(out[f[0]])) throw new Error(out.name + ' 학생의 ' + f[1] + '를 확인해 주세요.');
  });
  return out;
}

/** p.list: 저장할 학생들, p.original: 수정 중인 학생의 원래 학번, p.create: 새 학생 1명 등록 */
function saveStudents_(p) {
  var list = (p.list || []).map(cleanStudent_);
  if (!list.length) throw new Error('저장할 학생이 없습니다.');
  if (list.length > 2000) throw new Error('한 번에 2,000명까지 등록할 수 있습니다.');
  return locked_(function () {
    var sh = sheet_('students'), last = sh.getLastRow(), rowOf = {}, fresh = [], seen = {};
    if (last > 1) sh.getRange(2, 1, last - 1, 1).getDisplayValues().forEach(function (r, i) { if (r[0]) rowOf[r[0].trim()] = i + 2; });
    if (p.create && rowOf[list[0].id]) throw new Error('이미 등록된 학번입니다: ' + list[0].id);
    if (p.original && p.original !== list[0].id && rowOf[list[0].id]) throw new Error('이미 등록된 학번입니다: ' + list[0].id);
    list.forEach(function (s) { if (seen[s.id]) throw new Error('목록에 같은 학번이 두 번 있습니다: ' + s.id); seen[s.id] = 1; });
    list.forEach(function (s) {
      var row = rowOf[p.original || s.id], v = [s.id, s.name, s.phone, s.parent, s.teacher];
      if (row) sh.getRange(row, 1, 1, 5).setNumberFormat('@').setValues([v]);
      else fresh.push(v);
    });
    append_('students', fresh);
    SpreadsheetApp.flush();
    return { students: students_(), added: fresh.length, updated: list.length - fresh.length };
  });
}

function deleteStudent_(p) {
  return locked_(function () {
    var sh = sheet_('students'), last = sh.getLastRow();
    for (var r = last; r >= 2; r--) {
      if (sh.getRange(r, 1).getDisplayValue().trim() === String(p.id)) {
        if (sh.getMaxRows() <= 2) sh.insertRowsAfter(2, 50);
        sh.deleteRow(r);
      }
    }
    SpreadsheetApp.flush();
    return { students: students_() };
  });
}

/* ---------- 출결 ---------- */

function day_(date) {
  var sessions = rowsOf_('records', date).map(function (r) {
    return { periodId: r.v[1], period: r.v[2], cls: r.v[3], absent: r.v[4] ? r.v[4].split(',') : [], by: r.v[8], at: r.v[9], edited: r.v[10] };
  });
  var sent = {};
  rowsOf_('sends', date).forEach(function (r) {
    if (r.v[9] === '실패') return;
    var k = r.v[2] + '|' + r.v[4];
    (sent[k] = sent[k] || []).push({ kind: r.v[6], target: r.v[7], result: r.v[9] });
  });
  return { date: date, sessions: sessions, sent: sent };
}

function period_(id, date) {
  var found = settings_().periods.filter(function (x) { return x.id === id; })[0];
  if (found) return found;
  var old = rowsOf_('records', date).filter(function (r) { return r.v[1] === id; })[0];
  if (old) return { id: id, name: old.v[2] };
  throw new Error('교시를 찾을 수 없습니다. 화면을 새로 고쳐 주세요.');
}

/** p: {date, periodId, classes:[반], absent:[학번], targets:[]} */
function complete_(p, email) {
  var date = checkDate_(p.date), period = period_(p.periodId, date), saved = [], skipped = [];
  if (date > today_()) throw new Error('미래 날짜의 출결은 입력할 수 없습니다.');
  locked_(function () {
    var all = students_(), done = {}, rows = [];
    rowsOf_('records', date).forEach(function (r) { if (r.v[1] === period.id) done[r.v[3]] = 1; });
    (p.classes || []).forEach(function (cls) {
      if (done[cls]) { skipped.push(cls); return; }
      var members = all.filter(function (s) { return s.cls === cls; });
      if (!members.length) return;
      var out = members.filter(function (s) { return (p.absent || []).indexOf(s.id) >= 0; });
      done[cls] = 1;
      saved = saved.concat(out);
      rows.push([date, period.id, period.name, cls, out.map(function (s) { return s.id; }).join(','),
        out.map(function (s) { return s.name; }).join(', '), out.length, members.length, email, stamp_(), '']);
    });
    if (!rows.length && !skipped.length) throw new Error('저장할 반이 없습니다.');
    append_('records', rows);
  });
  // 출결 저장이 끝난 뒤에 문자를 보냅니다. 문자가 실패해도 출결은 남습니다.
  var msg = deliver_(saved, date, period, '미출석', p.targets, email);
  return { day: day_(date), skipped: skipped, messages: msg };
}

/** p: {date, periodId, id, absent:true|false, notify, targets} */
function correct_(p, email) {
  var date = checkDate_(p.date), period = period_(p.periodId, date), student, changed = false;
  locked_(function () {
    student = find_([p.id])[0];
    if (!student) throw new Error('학생을 찾을 수 없습니다.');
    var rec = rowsOf_('records', date).filter(function (r) { return r.v[1] === period.id && r.v[3] === student.cls; })[0];
    if (!rec) throw new Error('아직 출결 입력이 완료되지 않았습니다.');
    var ids = rec.v[4] ? rec.v[4].split(',') : [], i = ids.indexOf(student.id), names = rec.v[5] ? rec.v[5].split(', ') : [];
    if ((i >= 0) === !!p.absent) return;         // 다른 선생님이 이미 같은 값으로 정정함
    changed = true;
    if (p.absent) { ids.push(student.id); names.push(student.name); } else { ids.splice(i, 1); names.splice(i, 1); }
    sheet_('records').getRange(rec.row, 5, 1, 3).setNumberFormat('@').setValues([[ids.join(','), names.join(', '), String(ids.length)]]);
    sheet_('records').getRange(rec.row, 11).setNumberFormat('@').setValue(stamp_() + ' ' + email);
    append_('edits', [[stamp_(), date, period.name, student.id, student.name, p.absent ? '출석' : '미출석', p.absent ? '미출석' : '출석', email]]);
  });
  var msg = changed && p.notify ? deliver_([student], date, period, p.absent ? '미출석' : '정정', p.targets, email) : null;
  return { day: day_(date), changed: changed, messages: msg };
}

function find_(ids) {
  return students_().filter(function (s) { return ids.indexOf(s.id) >= 0; });
}

/* ---------- 문자 ---------- */

/** 완료된 교시의 미출석자에게 다시 보내기. p: {date, periodId, ids, targets} */
function send_(p, email) {
  var date = checkDate_(p.date), period = period_(p.periodId, date), absent = {};
  rowsOf_('records', date).forEach(function (r) {
    if (r.v[1] === period.id && r.v[4]) r.v[4].split(',').forEach(function (id) { absent[id] = 1; });
  });
  var list = find_(p.ids || []).filter(function (s) { return absent[s.id]; });
  var msg = deliver_(list, date, period, '미출석', p.targets, email);
  return { day: day_(date), messages: msg };
}

/** 휴대폰 문자앱을 연 기록 */
function opened_(p, email) {
  var date = checkDate_(p.date), period = period_(p.periodId, date), s = find_([p.id])[0];
  if (!s || !TARGET_LABEL[p.target]) throw new Error('학생을 찾을 수 없습니다.');
  locked_(function () {
    append_('sends', [[stamp_(), date, period.id, period.name, s.id, s.name, p.kind === '정정' ? '정정' : '미출석', TARGET_LABEL[p.target], '휴대폰 문자앱', '문자앱 열기', email]]);
  });
  return { day: day_(date) };
}

function fill_(tpl, s, date, period, school) {
  var d = date.split('-');
  var map = { '학교': school, '이름': s.name, '학번': s.id, '날짜': Number(d[1]) + '/' + Number(d[2]), '교시': period.name };
  return tpl.replace(/\{(학교|이름|학번|날짜|교시)\}/g, function (m, k) { return map[k]; });
}

function deliver_(list, date, period, kind, targets, email) {
  var st = settings_(), items = [], missing = [];
  targets = (targets || st.targets).filter(function (t) { return TARGET_LABEL[t]; });
  list.forEach(function (s) {
    var text = fill_(kind === '정정' ? st.fixText : st.absentText, s, date, period, st.school);
    targets.forEach(function (t) {
      var to = t === 'student' ? s.phone : s[t];
      if (to) items.push({ id: s.id, name: s.name, target: t, label: TARGET_LABEL[t], to: to, text: text, kind: kind });
      else missing.push(s.name + ' (' + TARGET_LABEL[t] + ')');
    });
  });
  var out = { mode: st.mode, items: items, missing: missing };
  if (st.mode !== 'solapi' || !items.length) return out;

  var res = solapi_(items, st.sender);
  items.forEach(function (m, i) { m.result = res[i].result; m.reason = res[i].reason; });
  locked_(function () {
    append_('sends', items.map(function (m) {
      return [stamp_(), date, period.id, period.name, m.id, m.name, kind, m.label, '자동 문자', m.result, email];
    }));
  });
  return out;
}

/** 솔라피 문자 API. 항목마다 {result:'접수'|'실패'|'확인 필요', reason} 를 돌려줍니다. */
function solapi_(items, sender) {
  var props = PropertiesService.getScriptProperties(), key = props.getProperty('SOLAPI_KEY'), secret = props.getProperty('SOLAPI_SECRET');
  function every(result, reason) { return items.map(function () { return { result: result, reason: reason }; }); }
  if (!key || !secret || !sender) return every('실패', '설정에서 API 키와 발신번호를 먼저 등록해 주세요.');
  var when = new Date().toISOString(), salt = Utilities.getUuid().replace(/-/g, '');
  var sign = Utilities.computeHmacSha256Signature(when + salt, secret).map(function (b) { return ('0' + (b & 255).toString(16)).slice(-2); }).join('');
  var res, body;
  try {
    res = UrlFetchApp.fetch('https://api.solapi.com/messages/v4/send-many/detail', {
      method: 'post', contentType: 'application/json', muteHttpExceptions: true,
      headers: { Authorization: 'HMAC-SHA256 apiKey=' + key + ', date=' + when + ', salt=' + salt + ', signature=' + sign },
      payload: JSON.stringify({ allowDuplicates: true, messages: items.map(function (m) { return { to: m.to, from: sender, text: m.text }; }) })
    });
    body = JSON.parse(res.getContentText() || '{}');
  } catch (e) {
    return every('확인 필요', '문자 업체 응답이 없습니다. 솔라피 발송내역을 확인한 뒤 다시 보내 주세요.');
  }
  var failed = body.failedMessageList || [];
  if (res.getResponseCode() >= 300 && !failed.length) return every('실패', body.errorMessage || '문자 업체 오류 (' + res.getResponseCode() + ')');
  return items.map(function (m) {
    for (var i = 0; i < failed.length; i++) {
      if (failed[i].to === m.to) return { result: '실패', reason: failed[i].statusMessage || '접수되지 않음' };
    }
    return { result: '접수', reason: '' };
  });
}

/* ---------- 설정 ---------- */

function settings_() {
  var raw = PropertiesService.getScriptProperties().getProperty('SETTINGS'), saved = raw ? JSON.parse(raw) : {}, out = {};
  Object.keys(DEFAULTS).forEach(function (k) { out[k] = saved[k] === undefined ? DEFAULTS[k] : saved[k]; });
  return out;
}

function publicSettings_(admin) {
  var s = settings_();
  s.hasKey = !!PropertiesService.getScriptProperties().getProperty('SOLAPI_SECRET');   // 키 값 자체는 화면으로 보내지 않습니다.
  if (!admin) { delete s.allowed; delete s.sender; }
  return s;
}

function saveSettings_(p, email) {
  if (!isAdmin_(email)) throw new Error('설정은 관리자(시스템을 배포한 계정)만 바꿀 수 있습니다.');
  var s = p.settings || {}, out = {}, props = PropertiesService.getScriptProperties(), ids = {};
  out.school = String(s.school || '').trim().slice(0, 20) || DEFAULTS.school;
  out.periods = (s.periods || []).map(function (x) {
    var r = { id: String(x.id || ''), name: String(x.name || '').trim().slice(0, 12), start: String(x.start || '') };
    if (!/^p\w{1,20}$/.test(r.id) || ids[r.id]) throw new Error('교시 정보를 다시 확인해 주세요.');
    if (!r.name) throw new Error('교시 이름을 입력해 주세요.');
    if (!/^([01]\d|2[0-3]):[0-5]\d$/.test(r.start)) throw new Error(r.name + ' 시작 시각을 입력해 주세요.');
    ids[r.id] = 1;
    return r;
  }).sort(function (a, b) { return a.start < b.start ? -1 : 1; });
  if (!out.periods.length) throw new Error('교시를 하나 이상 남겨 주세요.');
  out.mode = s.mode === 'solapi' ? 'solapi' : 'phone';
  out.targets = (s.targets || []).filter(function (t) { return TARGET_LABEL[t]; });
  if (!out.targets.length) throw new Error('문자 받을 사람을 한 명 이상 선택해 주세요.');
  out.absentText = String(s.absentText || '').trim().slice(0, 500) || DEFAULTS.absentText;
  out.fixText = String(s.fixText || '').trim().slice(0, 500) || DEFAULTS.fixText;
  out.sender = digits_(s.sender);
  out.allowed = (s.allowed || []).map(function (e) { return String(e).trim().toLowerCase(); }).filter(String).map(function (e) {
    if (e.indexOf('@') < 0) e += '@' + DOMAIN;
    if (e.split('@').length !== 2 || e.split('@')[1] !== DOMAIN) throw new Error('@' + DOMAIN + ' 계정만 허용할 수 있습니다: ' + e);
    return e;
  });
  if (p.apiKey && p.apiSecret) props.setProperties({ SOLAPI_KEY: String(p.apiKey).trim(), SOLAPI_SECRET: String(p.apiSecret).trim() });
  if (out.mode === 'solapi' && (!out.sender || !props.getProperty('SOLAPI_SECRET'))) throw new Error('자동 발송에는 API 키, API Secret, 발신번호가 모두 필요합니다.');
  props.setProperty('SETTINGS', JSON.stringify(out));
  return { settings: publicSettings_(true) };
}
