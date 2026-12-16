// 로그인과 저장을 맡는 파일 (Firebase)
import { initializeApp } from 'https://www.gstatic.com/firebasejs/13.4.0/firebase-app.js';
import {
  getAuth, onAuthStateChanged, signInWithPopup, GoogleAuthProvider, signOut,
  signInWithEmailAndPassword, createUserWithEmailAndPassword, sendEmailVerification, sendPasswordResetEmail
} from 'https://www.gstatic.com/firebasejs/13.4.0/firebase-auth.js';
import {
  getFirestore, doc, collection, getDoc, getDocs, addDoc, query, where, runTransaction, writeBatch
} from 'https://www.gstatic.com/firebasejs/13.4.0/firebase-firestore.js';
import { firebaseConfig } from './config.js';

export const DOMAIN = 'hyewon.sen.hs.kr';     // 바꾸려면 firestore.rules 의 주소도 함께 바꿔야 합니다.
export const ready = !!(firebaseConfig.apiKey && firebaseConfig.projectId);

// 이름을 따로 두어, 같은 프로젝트를 쓰는 외출증 앱의 로그인과 섞이지 않게 합니다.
const app = ready ? initializeApp(firebaseConfig, 'attendance') : null;
export const auth = ready ? getAuth(app) : null;
const db = ready ? getFirestore(app) : null;
if (auth) auth.languageCode = 'ko';

const TARGET = { student: '학생', parent: '부모님', teacher: '담임' };
export const EALIMI = 'https://www.ealimi.com/';
const DEFAULTS = {
  school: '혜원여고',
  periods: [['p1', '1교시', '08:30'], ['p2', '2교시', '09:30'], ['p3', '3교시', '10:30'], ['p4', '4교시', '11:30'],
    ['p5', '5교시', '13:20'], ['p6', '6교시', '14:20'], ['p7', '7교시', '15:20']].map(([id, name, start]) => ({ id, name, start })),
  targets: ['student'],
  absentText: '[{학교}] {이름} 학생, {날짜} {교시} 미출석입니다. 담임선생님께 연락 바랍니다.',
  noticeText: '{날짜} {교시} 미출석으로 확인되어 안내드립니다. 담임선생님께 연락 바랍니다.',   // 이알리미용: 여러 명이 함께 받으므로 이름을 넣지 않음
  fixText: '[{학교}] {이름} 학생, {날짜} {교시} 출석으로 정정되었습니다.'
};
let me = '', access = null, settings = null, students = [];

/* ---------- 로그인 ---------- */

const fail = m => { throw new Error(m); };
const mail = u => String(u?.email || '').toLowerCase();
const schoolMail = u => mail(u).split('@').length === 2 && mail(u).split('@')[1] === DOMAIN;
const address = id => {
  id = String(id).trim().toLowerCase();
  if (id.endsWith('@' + DOMAIN)) id = id.slice(0, -DOMAIN.length - 1);
  if (!id || /[@\s]/.test(id)) fail(`@${DOMAIN} 앞의 아이디만 입력해 주세요.`);
  return id + '@' + DOMAIN;
};

/** 학교 메일이고 본인 확인까지 끝난 사용자만 넘겨줍니다. */
export const watch = fn => onAuthStateChanged(auth, u => fn(u && schoolMail(u) && u.emailVerified ? u : null));

export async function googleLogin() {
  const p = new GoogleAuthProvider();
  p.setCustomParameters({ hd: DOMAIN, prompt: 'select_account' });
  const { user } = await signInWithPopup(auth, p);
  if (!schoolMail(user)) { await signOut(auth); fail(`@${DOMAIN} 계정으로만 로그인할 수 있습니다.`); }
}
export async function login(id, pw) {
  const { user } = await signInWithEmailAndPassword(auth, address(id), pw);
  if (!user.emailVerified) {
    await sendEmailVerification(user).catch(() => {});
    await signOut(auth);
    fail('메일 확인이 아직 끝나지 않았습니다. 학교 메일함에서 확인 링크를 누른 뒤 다시 로그인해 주세요.');
  }
}
export async function join(id, pw) {
  const to = address(id);
  if (String(pw).length < 8) fail('비밀번호를 8자 이상으로 정해 주세요.');
  const { user } = await createUserWithEmailAndPassword(auth, to, pw);
  await sendEmailVerification(user);
  await signOut(auth);
  return to;
}
export async function reset(id) { const to = address(id); await sendPasswordResetEmail(auth, to); return to; }
export const logout = () => signOut(auth);

const KO = {
  'auth/popup-closed-by-user': '로그인 창이 닫혔습니다. 다시 시도해 주세요.',
  'auth/cancelled-popup-request': '로그인 창이 이미 열려 있습니다.',
  'auth/popup-blocked': '로그인 창이 차단되었습니다. 브라우저에서 팝업을 허용해 주세요.',
  'auth/unauthorized-domain': 'Firebase의 승인된 도메인에 이 사이트 주소가 없습니다.',
  'auth/operation-not-allowed': 'Firebase에서 이 로그인 방법이 켜져 있지 않습니다.',
  'auth/configuration-not-found': 'Firebase에서 Authentication을 먼저 시작해 주세요.',
  'auth/invalid-credential': '아이디나 비밀번호가 맞지 않습니다. 처음이라면 가입을 먼저 해 주세요.',
  'auth/email-already-in-use': '이미 가입한 계정입니다. 로그인하거나 비밀번호를 재설정해 주세요.',
  'auth/weak-password': '더 긴 비밀번호로 정해 주세요.',
  'auth/too-many-requests': '시도가 너무 많습니다. 잠시 후 다시 해 주세요.',
  'auth/network-request-failed': '인터넷 연결을 확인해 주세요.',
  'permission-denied': '사용 권한이 없는 계정이거나 Firebase 보안 규칙이 게시되지 않았습니다. 관리자에게 확인해 주세요.',
  'not-found': 'Firebase에서 Firestore 데이터베이스를 먼저 만들어 주세요.',
  'unavailable': '저장소에 연결하지 못했습니다. 인터넷 연결을 확인한 뒤 다시 해 주세요.',
  'resource-exhausted': '오늘의 무료 사용량을 모두 썼습니다.'
};
export const explain = e => KO[e?.code] || String(e?.message || e);

/* ---------- 공통 ---------- */

const stamp = () => {
  const p = Object.fromEntries(new Intl.DateTimeFormat('en-GB', {
    timeZone: 'Asia/Seoul', year: 'numeric', month: '2-digit', day: '2-digit', hour: '2-digit', minute: '2-digit', second: '2-digit', hourCycle: 'h23'
  }).formatToParts(new Date()).map(x => [x.type, x.value]));
  return `${p.year}-${p.month}-${p.day} ${p.hour}:${p.minute}:${p.second}`;
};
const today = () => stamp().slice(0, 10);
const dateOk = d => /^\d{4}-\d{2}-\d{2}$/.test(String(d)) ? d : fail('날짜가 올바르지 않습니다.');
const rec = (date, period, cls) => doc(db, 'records', `${date}_${period}_${cls}`);

/* ---------- 학생 (반마다 문서 하나) ---------- */

const classOf = id => /^\d{5}$/.test(id) ? id[0] + '-' + Number(id.slice(1, 3)) : /^\d{4}$/.test(id) ? id[0] + '-' + id[1] : '기타';
const digits = v => {
  v = String(v || '').replace(/\D/g, '');
  if (/^82(10|2)/.test(v)) v = '0' + v.slice(2);
  return /^10\d{8}$/.test(v) ? '0' + v : v;      // 엑셀에서 맨 앞 0이 빠진 번호
};
function clean(s) {
  const out = { id: String(s.id || '').trim(), name: String(s.name || '').trim().replace(/^[=+\-@']+/, '').slice(0, 30) };
  if (!/^\d{3,10}$/.test(out.id)) fail('학번은 숫자로 입력해 주세요: ' + (out.id || '(빈칸)'));
  if (!out.name) fail(out.id + ': 성명을 입력해 주세요.');
  for (const [k, t] of [['phone', '전화번호'], ['parent', '부모님 전화번호'], ['teacher', '담임 전화번호']]) {
    out[k] = digits(s[k]);
    if (out[k] && !/^0\d{8,10}$/.test(out[k])) fail(`${out.name} 학생의 ${t}를 확인해 주세요.`);
  }
  return out;
}
async function loadStudents() {
  const snap = await getDocs(collection(db, 'roster')), list = [];
  snap.forEach(d => { for (const [id, s] of Object.entries(d.data().students || {})) list.push({ id, cls: d.id, ...s }); });
  return students = list.sort((a, b) => a.id.length - b.id.length || (a.id < b.id ? -1 : 1));
}
async function saveStudents(p) {
  const list = (p.list || []).map(clean), ids = new Set(list.map(s => s.id));
  if (!list.length) fail('저장할 학생이 없습니다.');
  if (ids.size !== list.length) fail('목록에 같은 학번이 두 번 있습니다.');
  let added = 0;
  await runTransaction(db, async t => {
    added = 0;
    const names = [...new Set([...list.map(s => classOf(s.id)), ...(p.original ? [classOf(p.original)] : [])])], map = {};
    for (const c of names) { const d = await t.get(doc(db, 'roster', c)); map[c] = d.exists() ? { ...d.data().students } : {}; }
    if ((p.create || (p.original && p.original !== list[0].id)) && map[classOf(list[0].id)][list[0].id]) fail('이미 등록된 학번입니다: ' + list[0].id);
    if (p.original) delete map[classOf(p.original)][p.original];
    for (const { id, ...s } of list) { const c = classOf(id); if (!map[c][id] && !p.original) added++; map[c][id] = s; }
    for (const c of names) t.set(doc(db, 'roster', c), { students: map[c] });
  });
  return { students: await loadStudents(), added, updated: list.length - added };
}
/** p.ids 의 학생을 한 번에 삭제합니다. 하나라도 실패하면 아무도 삭제되지 않습니다. */
async function deleteStudents(p) {
  const ids = [...new Set((p.ids || []).map(String))], refs = [...new Set(ids.map(classOf))].map(c => doc(db, 'roster', c));
  if (!ids.length) fail('삭제할 학생을 선택해 주세요.');
  let removed;
  await runTransaction(db, async t => {
    removed = 0;
    const out = [];
    for (const ref of refs) {
      const d = await t.get(ref); if (!d.exists()) continue;
      const s = { ...d.data().students };
      for (const id of ids) if (s[id]) { delete s[id]; removed++; }
      out.push([ref, s]);
    }
    for (const [ref, s] of out) t.set(ref, { students: s });
  });
  return { students: await loadStudents(), removed };
}

/* ---------- 출결 ---------- */

async function day(date) {
  const on = c => getDocs(query(collection(db, c), where('date', '==', dateOk(date))));
  const [r, s] = await Promise.all([on('records'), on('sends')]), sessions = [], sent = {};
  r.forEach(d => { const { periodId, period, cls, absent, names, by, at, edited } = d.data(); sessions.push({ periodId, period, cls, absent, names: names || [], by, at, edited }); });
  s.forEach(d => { const x = d.data(); (sent[x.periodId + '|' + x.id] ||= []).push({ kind: x.kind, target: x.target, job: x.job || '', who: x.who || '', at: x.at }); });
  return { date, sessions, sent };
}
const period = p => settings.periods.find(x => x.id === p.periodId) || (p.periodName ? { id: p.periodId, name: p.periodName } : fail('교시를 찾을 수 없습니다. 새로고침해 주세요.'));

async function complete(p) {
  const date = dateOk(p.date), pr = period(p);
  if (date > today()) fail('미래 날짜의 출결은 입력할 수 없습니다.');
  let saved, skipped;
  await runTransaction(db, async t => {
    saved = []; skipped = [];
    const rows = [];
    for (const cls of p.classes) {
      const ref = rec(date, pr.id, cls), all = students.filter(s => s.cls === cls);
      if ((await t.get(ref)).exists()) { skipped.push(cls); continue; }
      if (all.length) rows.push([ref, cls, all, all.filter(s => p.absent.includes(s.id))]);
    }
    for (const [ref, cls, all, out] of rows) {
      saved.push(...out);
      t.set(ref, { date, periodId: pr.id, period: pr.name, cls, absent: out.map(s => s.id), names: out.map(s => s.name), total: all.length, by: me, at: stamp(), edited: '', editedBy: '' });
    }
  });
  return { day: await day(date), skipped, messages: messages(saved, date, pr, '미출석', p.targets) };
}
async function correct(p) {
  const date = dateOk(p.date), pr = period(p), s = students.find(x => x.id === p.id) || fail('학생을 찾을 수 없습니다.');
  let changed;
  await runTransaction(db, async t => {
    changed = false;
    const ref = rec(date, pr.id, s.cls), d = await t.get(ref);
    if (!d.exists()) fail('아직 출결 입력이 완료되지 않았습니다.');
    const absent = [...d.data().absent], names = [...d.data().names], i = absent.indexOf(s.id);
    if ((i >= 0) === !!p.absent) return;         // 다른 선생님이 이미 같은 값으로 정정함
    changed = true;
    if (p.absent) { absent.push(s.id); names.push(s.name); } else { absent.splice(i, 1); names.splice(i, 1); }
    t.update(ref, { absent, names, edited: stamp(), editedBy: me });
    t.set(doc(collection(db, 'edits')), { at: stamp(), date, period: pr.name, id: s.id, name: s.name, from: p.absent ? '출석' : '미출석', to: p.absent ? '미출석' : '출석', by: me });
  });
  return { day: await day(date), changed, messages: changed && p.notify ? messages([s], date, pr, p.absent ? '미출석' : '정정', p.targets) : null };
}

/* ---------- 문자 ---------- */

function messages(list, date, pr, kind, targets) {
  const items = [], missing = [], [, m, d] = date.split('-');
  for (const s of list) {
    const map = { 학교: settings.school, 이름: s.name, 학번: s.id, 날짜: Number(m) + '/' + Number(d), 교시: pr.name };
    const text = (kind === '정정' ? settings.fixText : settings.absentText).replace(/\{(학교|이름|학번|날짜|교시)\}/g, (_, k) => map[k]);
    for (const t of targets || settings.targets) {
      const to = t === 'student' ? s.phone : s[t];
      if (to) items.push({ id: s.id, name: s.name, target: t, label: TARGET[t], to, text, kind }); else missing.push(`${s.name} (${TARGET[t]})`);
    }
  }
  const fill = t => t.replace(/\{(학교|날짜|교시)\}/g, (_, k) => ({ 학교: settings.school, 날짜: Number(m) + '/' + Number(d), 교시: pr.name })[k]).replace(/\{(이름|학번)\}/g, '');
  const notice = {
    kind, when: `${Number(m)}월 ${Number(d)}일 ${pr.name}에`, to: (targets || settings.targets).map(t => TARGET[t]), people: list.map(s => ({ id: s.id, name: s.name })),
    title: fill('[{학교}] {교시} 출결 ' + (kind === '정정' ? '정정 ' : '') + '안내'),
    body: kind === '정정' ? fill('{날짜} {교시} 출결이 출석으로 정정되었습니다.') : fill(settings.noticeText)
  };
  return { items, missing, notice };
}
async function send(p) {
  const d = await day(p.date), pr = period(p), out = new Set(d.sessions.filter(s => s.periodId === pr.id).flatMap(s => s.absent));
  return { day: d, messages: messages(students.filter(s => p.ids.includes(s.id) && out.has(s.id)), p.date, pr, '미출석', p.targets) };
}
async function opened(p) {
  await addDoc(collection(db, 'sends'), { at: stamp(), date: dateOk(p.date), periodId: p.periodId, id: p.id, kind: p.kind === '정정' ? '정정' : '미출석', target: TARGET[p.target], by: me });
  return { day: await day(p.date) };
}

/** 이알리미 발송이나 통화를 했다고 선생님이 직접 표시한 기록 */
async function notified(p) {
  const b = writeBatch(db);
  for (const id of p.ids) b.set(doc(collection(db, 'sends')), { at: stamp(), date: dateOk(p.date), periodId: p.periodId, id, kind: p.kind === '정정' ? '정정' : '미출석', target: p.via === '전화' ? '전화' : '이알리미', by: me });
  await b.commit();
  return { day: await day(p.date) };
}

/* ---------- 피클 전화 작업함 ---------- */

async function mailbox(body, box = settings) {
  if (!box.pickleUrl || !box.pickleCode) fail('설정에서 피클 자동 전화를 먼저 연결해 주세요.');
  let r;
  try { r = await (await fetch(box.pickleUrl, { method: 'POST', body: JSON.stringify({ code: box.pickleCode, ...body }) })).json(); }
  catch (e) { fail('피클 작업함의 응답을 받지 못했습니다. 이미 접수되었을 수 있으니 잠시 후 결과를 확인해 주세요. 계속되면 주소와 "모든 사용자" 권한을 확인해 주세요.'); }
  if (!r.ok) fail(r.error || '피클 작업함 오류입니다.');
  return r;
}
/** 전화 부탁. 작업함에는 번호와 전할 말만 가고 학생 이름과 학번은 가지 않습니다. 기록을 먼저 남겨 두 번 걸리는 일을 막습니다. */
async function pickleCall(p) {
  const calls = p.calls.map(c => ({ ...c, job: [...crypto.getRandomValues(new Uint8Array(16))].map(x => x.toString(16).padStart(2, '0')).join('') })), b = writeBatch(db);
  for (const c of calls) b.set(doc(collection(db, 'sends')), { at: stamp(), date: dateOk(p.date), periodId: p.periodId, id: c.sid, kind: '미출석', target: '피클 전화', who: c.target, job: c.job, by: me });
  await b.commit();
  await mailbox({ action: 'add', calls: calls.map(c => ({ id: c.job, to: c.to, who: c.who, say: c.say })) });
  return { day: await day(p.date) };
}
const pickleStatus = async p => (await mailbox({ action: 'status', ids: p.ids })).jobs;

/* ---------- 연속 미출석 ---------- */

const addDays = (d, n) => { const t = new Date(d + 'T00:00:00Z'); t.setUTCDate(t.getUTCDate() + n); return t.toISOString().slice(0, 10); };

/** 출결을 입력한 날만 세므로 주말과 휴일은 건너뜁니다. all=true 면 입력된 모든 교시를 빠진 날만 셉니다. */
export function streaks(records, list, all) {
  const byCls = {};
  for (const r of records) ((byCls[r.cls] ||= {})[r.date] ||= []).push(r);
  const out = [];
  for (const s of list) {
    const days = Object.entries(byCls[s.cls] || {}).sort((a, b) => a[0] < b[0] ? -1 : 1);
    let run = [];
    const close = now => { if (run.length >= 2) out.push({ id: s.id, now, days: run }); run = []; };
    for (const [date, rs] of days) {
      const miss = rs.filter(r => r.absent.includes(s.id));
      if (all ? miss.length === rs.length : miss.length) run.push({ date, periods: miss.sort((a, b) => a.at < b.at ? -1 : 1).map(r => r.period), total: rs.length }); else close(false);
    }
    close(true);
  }
  return out.sort((a, b) => b.now - a.now || b.days.length - a.days.length || (a.id < b.id ? -1 : 1));
}
async function care(p) {
  const from = addDays(today(), -Math.min(62, p.days || 14)), on = c => getDocs(query(collection(db, c), where('date', '>=', from), where('date', '<=', today())));
  const [r, s] = await Promise.all([on('records'), on('sends')]), records = [], notes = {};
  r.forEach(d => records.push(d.data()));
  s.forEach(d => { const x = d.data(); if (x.kind === '상담') (notes[x.id] ||= []).push({ at: x.at, by: x.by, text: x.text }); });
  for (const l of Object.values(notes)) l.sort((a, b) => a.at < b.at ? 1 : -1);
  return { records, notes, from };
}
async function careNote(p) {
  const text = String(p.text || '').trim().slice(0, 300);
  if (!text) fail('메모를 입력해 주세요.');
  const n = { at: stamp(), date: today(), periodId: '', id: p.id, kind: '상담', target: '메모', text, by: me };
  await addDoc(collection(db, 'sends'), n);
  return { at: n.at, by: me, text };
}
/** 연속 미출석 학생에게 보낼 내용 */
function careMessage(p) {
  const s = students.find(x => x.id === p.id) || fail('학생을 찾을 수 없습니다.');
  const f = d => Number(d.slice(5, 7)) + '/' + Number(d.slice(8)), k = d => `${Number(d.slice(5, 7))}월 ${Number(d.slice(8))}일`;
  const m = messages([s], today(), { id: 'care', name: '' }, '미출석', p.targets), span = `${f(p.from)}~${f(p.to)} ${p.count}일 연속`;
  for (const x of m.items) x.text = `[${settings.school}] ${s.name} 학생, ${span} 미출석입니다. 담임선생님께 연락 바랍니다.`;
  m.notice.when = `${k(p.from)}부터 ${k(p.to)}까지 ${p.count}일 연속`;
  m.notice.title = `[${settings.school}] 출결 안내`;
  m.notice.body = `${span} 미출석으로 확인되어 안내드립니다. 담임선생님께 연락 바랍니다.`;
  return m;
}

/* ---------- 설정, 내려받기 ---------- */

async function boot() {
  me = mail(auth.currentUser);
  const ref = doc(db, 'config', 'access');
  let a = await getDoc(ref);
  if (!a.exists()) {      // 맨 처음 로그인한 계정이 관리자가 됩니다.
    await runTransaction(db, async t => { if (!(await t.get(ref)).exists()) t.set(ref, { admin: me, allowed: [] }); });
    a = await getDoc(ref);
  }
  access = a.data();
  const s = await getDoc(doc(db, 'config', 'settings'));
  settings = { ...DEFAULTS, ...(s.exists() ? s.data() : {}) };
  await loadStudents();
  return { email: me, admin: access.admin === me, today: today(), now: stamp().slice(11, 16), students, settings: { ...settings, allowed: access.allowed }, day: await day(today()) };
}
async function saveSettings(p) {
  const s = p.settings, ids = new Set(), out = {};
  out.school = String(s.school).trim().slice(0, 20) || DEFAULTS.school;
  out.periods = s.periods.map(x => {
    const r = { id: String(x.id), name: String(x.name).trim().slice(0, 12), start: String(x.start) };
    if (!r.name) fail('교시 이름을 입력해 주세요.');
    if (!/^([01]\d|2[0-3]):[0-5]\d$/.test(r.start)) fail(r.name + ' 시작 시각을 입력해 주세요.');
    if (ids.has(r.id)) fail('교시 정보를 다시 확인해 주세요.');
    ids.add(r.id); return r;
  }).sort((a, b) => a.start < b.start ? -1 : 1);
  if (!out.periods.length) fail('교시를 하나 이상 남겨 주세요.');
  out.targets = s.targets.filter(t => TARGET[t]);
  if (!out.targets.length) fail('문자 받을 사람을 한 명 이상 선택해 주세요.');
  out.absentText = String(s.absentText).trim().slice(0, 500) || DEFAULTS.absentText;
  out.noticeText = String(s.noticeText).trim().slice(0, 500) || DEFAULTS.noticeText;
  if (/\{(이름|학번)\}/.test(out.noticeText)) fail('이알리미 안내문은 여러 명이 함께 받으므로 {이름}과 {학번}을 넣을 수 없습니다.');
  out.fixText = String(s.fixText).trim().slice(0, 500) || DEFAULTS.fixText;
  out.pickleUrl = String(s.pickleUrl || '').trim(); out.pickleCode = String(s.pickleCode || '').trim();
  if (out.pickleUrl || out.pickleCode) {
    if (!/^https:\/\/script\.google\.com\/(a\/)?macros\/[\w./-]+\/exec$/.test(out.pickleUrl)) fail('피클 작업함 주소는 https://script.google.com 으로 시작해 /exec 로 끝나야 합니다.');
    if (!out.pickleCode) fail('피클 연결 코드를 입력해 주세요.');
    if (out.pickleUrl !== settings.pickleUrl || out.pickleCode !== settings.pickleCode) await mailbox({ action: 'ping' }, out);
  }
  const allowed = [...new Set(s.allowed.map(e => e.trim()).filter(Boolean).map(address))];
  const b = writeBatch(db);
  b.set(doc(db, 'config', 'settings'), out);
  b.set(doc(db, 'config', 'access'), { admin: me, allowed });
  await b.commit();
  settings = { ...DEFAULTS, ...out }; access = { admin: me, allowed };
  return { settings: { ...settings, allowed } };
}
async function csv(p) {
  const snap = await getDocs(query(collection(db, 'records'), where('date', '>=', dateOk(p.from)), where('date', '<=', dateOk(p.to)))), rows = [];
  snap.forEach(d => rows.push(d.data()));
  rows.sort((a, b) => [a.date, a.at].join() < [b.date, b.at].join() ? -1 : 1);
  const q = v => { v = String(v); if (/^[=+\-@]/.test(v)) v = "'" + v; return '"' + v.replace(/"/g, '""') + '"'; };
  return { count: rows.length, text: '﻿' + [['날짜', '교시', '반', '전체', '미출석', '미출석 학생', '입력자', '입력시각', '정정시각', '정정자'],
    ...rows.map(r => [r.date, r.period, r.cls + '반', r.total, r.absent.length, r.absent.map((id, i) => id + ' ' + r.names[i]).join(', '), r.by, r.at, r.edited, r.editedBy])].map(r => r.map(q).join(',')).join('\r\n') };
}

const ACTIONS = { boot, day: p => day(p.date), complete, correct, send, opened, notified, pickleCall, pickleStatus, care, careNote, careMessage: async p => careMessage(p), saveStudents, deleteStudents, saveSettings, csv };
export const api = (a, p) => ACTIONS[a](p || {});
