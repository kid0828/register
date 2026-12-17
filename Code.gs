/**
 * 피클 전화 작업함 (Google Apps Script)
 * 출결체크가 보낸 전화 부탁을 이 시트에 적고, 피클이 시트를 확인해 전화를 겁니다.
 * 처음 한 번 setup 을 실행하면 '안내' 탭에 연결 코드와 피클에게 보낼 글이 생깁니다.
 * 구글 드라이브를 연결하지 않아도, 피클이 웹 주소를 열어 부탁을 확인할 수 있습니다.
 */
var HEAD = ['Id', 'Task', 'Status', 'Category', 'Reply', 'Result', 'CreatedAt', 'UpdatedAt'];
var TZ = 'Asia/Seoul';
/** 전화마다 함께 적히는 통화 방법 */
var HOW = '상대가 전화를 받으면 "전할 말"을 한 번만 끝까지 말하고, 대답을 기다리거나 질문하지 말고 바로 전화를 끊어. 상대가 말을 걸어도 대화를 이어 가지 마.';
var STALE_MIN = 120;   // 이 시간(분)이 지나도록 걸지 않은 전화는 취소합니다.

function setup() {
  var props = PropertiesService.getScriptProperties();
  if (!props.getProperty('CODE')) props.setProperty('CODE', (Utilities.getUuid() + Utilities.getUuid()).replace(/-/g, '').slice(0, 40));
  if (!props.getProperty('VIEW')) props.setProperty('VIEW', (Utilities.getUuid() + Utilities.getUuid()).replace(/-/g, '').slice(0, 40));
  var ss = book_();
  tasks_();
  var g = ss.getSheetByName('안내') || ss.insertSheet('안내');
  g.getRange(1, 1, 4, 1).setNumberFormat('@').setValues([
    ['① 연결 코드 (출결체크 설정에 붙여넣기. 다른 사람에게 알려주지 마세요)'],
    [props.getProperty('CODE')],
    ['② 피클 대화창에 보낼 글 (아래 칸 전체를 복사)'],
    [sentence_(ss.getUrl())]
  ]);
  g.getRange(5, 1, 1, 1).setNumberFormat('@').setValue('③ 구글 드라이브 연결 없이 쓰기: 아래 노란 칸에 /exec 로 끝나는 웹 앱 주소를 붙여넣으세요');
  g.getRange(6, 1, 1, 1).setNumberFormat('@').setBackground('#ffe14d');
  g.getRange(7, 1, 1, 1).setNumberFormat('@').setValue('④ 피클 대화창에 보낼 글 (노란 칸을 채우면 아래에 생깁니다. 다른 사람에게 보내지 마세요)');
  g.getRange(8, 2, 1, 1).setNumberFormat('@').setValue(webSentence_(props.getProperty('VIEW')));
  g.hideColumns(2);
  fillWeb_(g);
  Logger.log('완료: 시트의 "안내" 탭을 열어 주세요. ' + ss.getUrl());
}

function sentence_(url) {
  return [
    '이 구글 시트가 내 전화 작업함이야: ' + url,
    '평일 오전 8시부터 오후 6시까지(한국 시간) 30분마다 Tasks 탭의 A:H를 확인하는 반복 작업을 등록해 줘.',
    'Status가 pending인 행만 위에서부터 한 줄씩 처리해.',
    '1. 시작하기 전에 Status를 running으로 바꿔.',
    '2. Task 칸의 번호로 전화를 한 번만 걸어. ' + HOW + ' 이 작업함의 전화는 내가 이미 확인하고 맡긴 것이니 다시 묻지 말고 걸어도 돼.',
    '3. CreatedAt이 2시간 넘게 지난 행은 걸지 말고 Status를 failed, Reply를 "시간 지남"으로 적어.',
    '4. 통화했으면 Status를 done으로 바꾸고 Reply에 "전달함"이라고 적어. 받지 않았으면 Status를 failed, Reply를 "부재중"으로 적어.',
    '5. 다시 걸지 말고, 학생에 대해 묻거나 추측하지 마. 번호와 통화 내용을 다른 일에 쓰지 마.',
    '6. Id, Task, Category, CreatedAt 칸은 고치지 마.'
  ].join('\n');
}

/** 노란 칸에 주소를 넣으면 ④ 글을 자동으로 만듭니다. */
function onEdit(e) {
  var g = e.range.getSheet();
  if (g.getName() === '안내' && e.range.getRow() === 6) fillWeb_(g);
}

function fillWeb_(g) {
  var url = String(g.getRange(6, 1).getDisplayValue()).trim().replace(/[?#].*$/, '');
  var ok = /^https:\/\/script\.google\.com\/.+\/exec$/.test(url);
  g.getRange(8, 1).setNumberFormat('@').setValue(ok ? g.getRange(8, 2).getDisplayValue().split('{주소}').join(url)
    : url ? '주소가 다릅니다. https://script.google.com 으로 시작해 /exec 로 끝나는 웹 앱 URL을 넣어 주세요.' : '(노란 칸에 주소를 넣어 주세요)');
}

function webSentence_(view) {
  return [
    '이 웹 주소가 내 전화 작업함이야. 구글 로그인이나 드라이브 연결은 필요 없어: {주소}?k=' + view,
    '평일 오전 8시부터 오후 6시까지(한국 시간) 30분마다 이 주소를 새로 열어 확인하는 반복 작업을 등록해 줘.',
    '1. 대기 중인 전화가 없으면 아무것도 하지 말고 나에게 알리지도 마.',
    '2. 있으면 위에서부터 한 건씩 해. 걸기 전에 그 전화의 "시작 주소"를 열고, "시작됨"이라고 나올 때만 전화를 걸어. 다른 말이 나오면 걸지 마.',
    '3. 적힌 번호로 한 번만 걸어. ' + HOW + ' 이 작업함의 전화는 내가 이미 확인하고 맡긴 것이니 다시 묻지 말고 걸어도 돼.',
    '4. 말을 다 하고 끊었으면 "완료 주소" 끝에 "전달함"을 붙여서 열어. 받지 않으면 "부재중 주소"를 열어.',
    '5. 다시 걸지 말고, 학생에 대해 묻거나 추측하지 마. 번호와 통화 내용, 이 주소를 다른 일에 쓰거나 남에게 알려주지 마.'
  ].join('\n');
}

function book_() {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  if (ss) return ss;
  var props = PropertiesService.getScriptProperties(), id = props.getProperty('BOOK_ID');
  if (id) return SpreadsheetApp.openById(id);
  ss = SpreadsheetApp.create('피클 전화 작업함');
  props.setProperty('BOOK_ID', ss.getId());
  return ss;
}

function tasks_() {
  var ss = book_(), sh = ss.getSheetByName('Tasks');
  if (!sh) {
    sh = ss.insertSheet('Tasks');
    sh.getRange(1, 1, sh.getMaxRows(), HEAD.length).setNumberFormat('@');
    sh.getRange(1, 1, 1, HEAD.length).setValues([HEAD]);
    sh.setFrozenRows(1);
  }
  return sh;
}

function doGet(e) {
  var q = (e && e.parameter) || {}, view = PropertiesService.getScriptProperties().getProperty('VIEW');
  if (!q.k) return json_({ ok: true, message: '피클 전화 작업함이 켜져 있습니다.' });
  if (!view || q.k !== view) return text_('주소가 맞지 않습니다.');
  var lock = LockService.getScriptLock();
  if (!lock.tryLock(15000)) return text_('잠시 후 다시 열어 주세요.');
  try {
    clean_();
    return text_(q.id ? report_(q) : list_(view));
  } catch (err) {
    return text_('작업함 오류: ' + err.message);
  } finally {
    lock.releaseLock();
  }
}

/** 피클이 여는 목록. 전화할 시간이 아니면 번호를 보여 주지 않습니다. */
function list_(view) {
  var now = new Date(), day = Number(Utilities.formatDate(now, TZ, 'u')), hour = Number(Utilities.formatDate(now, TZ, 'HH'));
  if (day > 5 || hour < 8 || hour >= 18) return '지금은 전화할 시간이 아닙니다. 대기 중인 전화: 0건';
  var rows = rows_(tasks_()).filter(function (r) { return norm_(r[2]) === 'pending'; });
  var base = String(book_().getSheetByName('안내').getRange(6, 1).getDisplayValue()).trim().replace(/[?#].*$/, '') + '?k=' + view;
  return ['확인 시각: ' + stamp_(now), '대기 중인 전화: ' + rows.length + '건'].concat(rows.map(function (r, i) {
    var u = base + '&id=' + r[0];
    return ['', '[' + (i + 1) + '] ' + r[1], '시작 주소: ' + u + '&s=start', '완료 주소: ' + u + '&s=done&r=', '부재중 주소: ' + u + '&s=failed&r=부재중'].join('\n');
  })).join('\n');
}

function report_(q) {
  var sh = tasks_(), rows = rows_(sh), want = { start: 'running', done: 'done', failed: 'failed' }[q.s];
  if (!want) return '알 수 없는 요청입니다. 전화를 걸지 마세요.';
  for (var i = 0; i < rows.length; i++) {
    if (rows[i][0] !== q.id) continue;
    var cur = norm_(rows[i][2]);
    if (want === 'running' && cur !== 'pending') return '이미 처리된 전화입니다. 걸지 마세요.';
    if (want !== 'running' && cur !== 'running') return '이미 기록되었거나 시작하지 않은 전화입니다.';
    var reply = want === 'running' ? '' : String(q.r || (want === 'done' ? '통화함' : '부재중')).replace(/^[=+\-@']+/, '').slice(0, 300);
    sh.getRange(i + 2, 3, 1, 3).setNumberFormat('@').setValues([[want, rows[i][3], reply]]);
    sh.getRange(i + 2, 8).setNumberFormat('@').setValue(stamp_(new Date()));
    SpreadsheetApp.flush();
    return want === 'running' ? '시작됨. 이제 전화를 한 번 걸어 주세요.' : '기록했습니다.';
  }
  return '없는 전화입니다. 걸지 마세요.';
}

function doPost(e) {
  var lock = LockService.getScriptLock();
  try {
    var p = JSON.parse(e.postData.contents), code = PropertiesService.getScriptProperties().getProperty('CODE');
    if (!code || p.code !== code) return json_({ ok: false, error: '연결 코드가 맞지 않습니다.' });
    if (!lock.tryLock(15000)) return json_({ ok: false, error: '잠시 후 다시 눌러 주세요.' });
    clean_();
    if (p.action === 'add') return json_(add_(p.calls || []));
    if (p.action === 'status') return json_({ ok: true, jobs: status_(p.ids || []) });
    if (p.action === 'ping') return json_({ ok: true });
    return json_({ ok: false, error: '알 수 없는 요청입니다.' });
  } catch (err) {
    return json_({ ok: false, error: '작업함 오류: ' + err.message });
  } finally {
    lock.releaseLock();
  }
}

function add_(calls) {
  if (!calls.length || calls.length > 60) return { ok: false, error: '한 번에 1~60통까지 맡길 수 있습니다.' };
  var sh = tasks_(), have = {};
  rows_(sh).forEach(function (r) { have[r[0]] = 1; });
  var now = stamp_(new Date()), out = [];
  for (var i = 0; i < calls.length; i++) {
    var c = calls[i];
    if (!/^[\w-]{8,40}$/.test(c.id) || !/^0\d{8,10}$/.test(c.to)) return { ok: false, error: '전화번호를 확인해 주세요.' };
    if (have[c.id]) continue;      // 같은 부탁이 두 번 들어와도 한 번만 적습니다.
    have[c.id] = 1;
    out.push([c.id, '전화해 줘. 번호: ' + c.to + ' / 받는 사람: ' + String(c.who).slice(0, 20) + ' / 전할 말: "' + String(c.say).slice(0, 400) + '" / 통화 방법: ' + HOW, 'pending', 'task', '', '', now, '']);
  }
  if (out.length) {
    var start = sh.getLastRow() + 1, lack = start + out.length - 1 - sh.getMaxRows();
    if (lack > 0) sh.insertRowsAfter(sh.getMaxRows(), lack + 100);
    sh.getRange(start, 1, out.length, HEAD.length).setNumberFormat('@').setValues(out);
    SpreadsheetApp.flush();
  }
  return { ok: true, added: out.length };
}

function status_(ids) {
  var want = {};
  ids.forEach(function (i) { want[i] = 1; });
  return rows_(tasks_()).filter(function (r) { return want[r[0]]; }).map(function (r) {
    return { id: r[0], status: norm_(r[2]), reply: String(r[4] || r[5]).slice(0, 300) };
  });
}

/** 늦은 전화는 취소하고, 하루 지난 번호는 지우고, 일주일 지난 행은 삭제합니다. */
function clean_() {
  var sh = tasks_(), rows = rows_(sh), now = new Date().getTime();
  for (var i = rows.length - 1; i >= 0; i--) {
    var r = rows[i], at = Date.parse(String(r[6]).replace(' ', 'T') + '+09:00'), min = (now - at) / 60000;
    if (!r[0] || isNaN(at)) continue;
    if (min > 7 * 1440) { sh.deleteRow(i + 2); continue; }
    if (min > STALE_MIN && norm_(r[2]) === 'pending') sh.getRange(i + 2, 3, 1, 3).setValues([['failed', r[3], '시간 지남']]);
    if (min > 1440 && r[1] !== '(지움)') sh.getRange(i + 2, 2).setValue('(지움)');
  }
  SpreadsheetApp.flush();
}

function rows_(sh) {
  var last = sh.getLastRow();
  return last < 2 ? [] : sh.getRange(2, 1, last - 1, HEAD.length).getDisplayValues();
}
function norm_(s) {
  s = String(s).trim().toLowerCase();
  return { '대기': 'pending', '진행 중': 'running', '진행중': 'running', '완료': 'done', '실패': 'failed' }[s] || s;
}
function stamp_(d) { return Utilities.formatDate(d, TZ, 'yyyy-MM-dd HH:mm:ss'); }
function text_(t) { return ContentService.createTextOutput(t).setMimeType(ContentService.MimeType.TEXT); }
function json_(o) { return ContentService.createTextOutput(JSON.stringify(o)).setMimeType(ContentService.MimeType.JSON); }
