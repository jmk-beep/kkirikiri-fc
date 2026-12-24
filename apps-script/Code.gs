/**
 * 끼리끼리FC 회비 웹앱 - 구글시트 백엔드
 * 회비 시트에서 [확장 프로그램 > Apps Script]를 열고 이 파일과 Index.html을 넣습니다.
 *
 * 이름이 _로 끝나는 함수는 브라우저에서 호출할 수 없습니다.
 * 브라우저가 쓰는 입구는 login, api 두 개뿐이고, api는 매번 권한을 확인합니다.
 * 토큰이 없으면 회원(조회만), 총무 비밀번호로 받은 토큰이 있으면 총무(조회와 입력)입니다.
 * 회장과 운영진은 이름을 고르고 운영진 비밀번호를 넣으면 총무처럼 입력합니다. 직책과 비밀번호는 총무만 바꿉니다.
 * 명단 비밀번호로 받은 토큰이 있으면 회원 명단의 핸드폰 번호까지 봅니다.
 */
const LEDGER = '모임상세';
const LOG = '앱 기록';
const PEOPLE = '회원명단'; // 이름, 직책, 핸드폰, 비고
const TOKEN_DAYS = 60;

function doGet() {
  return HtmlService.createHtmlOutputFromFile('Index')
    .setTitle('끼리끼리FC 회비')
    .addMetaTag('viewport', 'width=device-width, initial-scale=1, viewport-fit=cover');
}

/** GitHub Pages 화면이 쓰는 입구입니다. login과 api만 부를 수 있습니다. */
function doPost(e) {
  let out;
  try {
    const q = JSON.parse(e.postData.contents);
    const a = q.args || [];
    if (q.fn === 'login') out = { value: login(a[0], a[1], a[2]) };
    else if (q.fn === 'api') out = { value: api(a[0], a[1], a[2]) };
    else throw new Error('알 수 없는 요청입니다.');
  } catch (err) {
    out = { error: String((err && err.message) || err) };
  }
  return ContentService.createTextOutput(JSON.stringify(out)).setMimeType(ContentService.MimeType.JSON);
}

function onOpen() {
  SpreadsheetApp.getUi().createMenu('회비앱').addItem('총무 비밀번호 설정', 'setCode').addToUi();
}

/** 시트 메뉴에서만 동작합니다. 웹앱에서 부르면 getUi가 실패합니다. */
function setCode() {
  const ui = SpreadsheetApp.getUi();
  const r = ui.prompt('회비앱', '총무 비밀번호 (숫자 4자리). 회원은 비밀번호 없이 봅니다.', ui.ButtonSet.OK_CANCEL);
  if (r.getSelectedButton() !== ui.Button.OK) return;
  const admin = r.getResponseText().trim();
  if (!/^\d{4}$/.test(admin)) {
    ui.alert('숫자 4자리여야 합니다. 저장하지 않았습니다.');
    return;
  }
  const p = PropertiesService.getScriptProperties();
  p.setProperty('SECRET', Utilities.getUuid() + Utilities.getUuid());
  p.setProperty('ADMIN', hmac_('code:' + admin));
  p.deleteProperty('MEMBER');
  const more = p.getProperty('CLUB') || p.getProperty('STAFF');
  p.deleteProperty('CLUB');
  p.deleteProperty('STAFF');
  CacheService.getScriptCache().remove('fails');
  ui.alert('저장했습니다. 이전에 로그인한 기기는 다시 로그인해야 합니다.' + (more ? ' 명단 비밀번호와 운영진 비밀번호도 앱에서 다시 정해 주세요.' : ''));
}

/* ---------- 로그인 ---------- */

function hmac_(text) {
  const secret = PropertiesService.getScriptProperties().getProperty('SECRET');
  if (!secret) throw new Error('비밀번호가 아직 없습니다. 시트의 [회비앱 > 총무 비밀번호 설정]을 먼저 해 주세요.');
  return Utilities.base64EncodeWebSafe(
    Utilities.computeHmacSha256Signature(text, secret, Utilities.Charset.UTF_8));
}

/** 4자리는 짐작하기 쉬우므로 10번 틀리면 6시간 잠급니다. 한꺼번에 여러 번 시도하지 못하게 한 명씩 처리합니다. */
function login(code, kind, name) {
  const lock = LockService.getScriptLock();
  if (!lock.tryLock(20000)) throw new Error('잠시 뒤 다시 해 주세요.');
  try { return login_(code, KINDS_[kind] ? kind : 'admin', name); } finally { lock.releaseLock(); }
}

/** 종류별 비밀번호 저장 이름과 틀린 횟수 이름. 회원이 틀려도 총무 로그인은 잠기지 않도록 따로 셉니다. */
const KINDS_ = {
  admin: { prop: 'ADMIN', salt: 'code:', fails: 'fails', days: TOKEN_DAYS },
  staff: { prop: 'STAFF', salt: 'staff:', fails: 'failsStaff', days: TOKEN_DAYS, name: '운영진 비밀번호' },
  club: { prop: 'CLUB', salt: 'club:', fails: 'failsClub', days: 365, name: '명단 비밀번호' },
};
const STAFF_ = /^(회장|부회장|총무|운영진)$/;

/** 회원명단 시트에 회장이나 운영진으로 적혀 있는지. 직책을 지우면 바로 입력할 수 없게 됩니다. */
function isStaff_(n) {
  const sh = book_().getSheetByName(PEOPLE), last = sh ? sh.getLastRow() : 0;
  return last > 1 && sh.getRange(2, 1, last - 1, 2).getDisplayValues().some((r) => r[0].trim() === n && STAFF_.test(r[1].trim()));
}

function login_(code, kind, name) {
  const cache = CacheService.getScriptCache(), k = KINDS_[kind], key = k.fails;
  const fails = Number(cache.get(key) || 0);
  if (fails >= 10) throw new Error('10번 틀려서 6시간 동안 잠겼습니다. 총무가 비밀번호를 다시 정하면 바로 풀립니다.');
  const p = PropertiesService.getScriptProperties();
  const want = p.getProperty(k.prop), who = String(name || '').trim();
  if (!want && k.name) throw new Error(k.name + '가 아직 없습니다. 총무에게 문의해 주세요.');
  if (kind === 'staff' && !isStaff_(who)) throw new Error('회원 명단에 회장이나 운영진으로 적힌 분만 들어갈 수 있습니다.');
  if (codeHash_(kind, code) !== want) {
    cache.put(key, String(fails + 1), 21600);
    throw new Error('비밀번호가 맞지 않습니다.');
  }
  cache.remove(key);
  const body = kind + '.' + (Date.now() + k.days * 864e5)
    + (kind === 'staff' ? '.' + encodeURIComponent(who).replace(/\./g, '%2E') : '');
  return { token: body + '.' + sign_(body) };
}

const codeHash_ = (kind, code) => hmac_(KINDS_[kind].salt + String(code || '').trim());
/** 명단이나 운영진 비밀번호를 바꾸면 전에 받은 토큰은 못 쓰게 됩니다. */
const sign_ = (body) => {
  const kind = body.split('.')[0];
  return hmac_('token:' + body + (kind === 'admin' ? '' : '.' + PropertiesService.getScriptProperties().getProperty(KINDS_[kind].prop)));
};

function auth_(token) {
  if (!token) return { role: 'member', who: '' };
  const a = String(token).split('.'), sig = a.pop(), role = a[0];
  if (!Object.prototype.hasOwnProperty.call(KINDS_, role) || a.length !== (role === 'staff' ? 3 : 2)
    || !(Number(a[1]) > Date.now()) || sign_(a.join('.')) !== sig) throw new Error('LOGIN');
  const who = role === 'staff' ? decodeURIComponent(a[2]) : role === 'admin' ? '총무' : '';
  if (role === 'staff' && !isStaff_(who)) throw new Error('LOGIN');
  return { role: role, who: who };
}

/* ---------- 입구 ---------- */

const WRITES_ = { cells: cells_, expense: expense_, income: income_, member: member_, year: year_, undo: undo_, person: person_, code: code_ };

function api(token, action, arg) {
  const auth = auth_(token), role = auth.role;
  if (action === 'load') return load_(role, auth.who);
  const fn = Object.prototype.hasOwnProperty.call(WRITES_, action) && WRITES_[action];
  if (!fn) throw new Error('알 수 없는 요청입니다.');
  if (role !== 'admin' && role !== 'staff') throw new Error('총무와 운영진만 입력할 수 있습니다.');
  if (role !== 'admin' && action === 'code') throw new Error('비밀번호는 총무만 바꿀 수 있습니다.');
  const lock = LockService.getScriptLock();
  if (!lock.tryLock(20000)) throw new Error('다른 입력을 처리하고 있습니다. 잠시 뒤 다시 해 주세요.');
  try {
    const ops = [];
    const text = fn(arg || {}, ops, role);
    SpreadsheetApp.flush();
    log_('[' + auth.who + '] ' + text);
    let undo = null;
    if (ops.length && action !== 'undo') {
      undo = Utilities.getUuid();
      CacheService.getScriptCache().put('undo:' + undo, JSON.stringify(ops), 600);
    }
    return { data: load_(role, auth.who), text: text, undo: undo };
  } finally {
    lock.releaseLock();
  }
}

/* ---------- 읽기 ---------- */

const strip_ = (v) => String(v).replace(/\s/g, '');
const clean_ = (v) => (typeof v === 'number' ? v : v instanceof Date ? '' : String(v).trim());

function book_() { return SpreadsheetApp.getActiveSpreadsheet(); }

function yearSheet_(y) {
  const sh = /^\d{4}$/.test(String(y)) && book_().getSheetByName(String(y));
  if (!sh) throw new Error(y + '년 시트가 없습니다.');
  return sh;
}

/** 행 위치를 고정하지 않고 '회비합계' 같은 이름으로 찾습니다. */
function layout_(sh, v) {
  const find = (col, name) => {
    const i = v.findIndex((r) => strip_(r[col]) === name);
    if (i < 0) throw new Error(sh.getName() + ' 시트에서 "' + name + '" 행을 찾지 못했습니다.');
    return i + 1;
  };
  return { fee: find(2, '회비합계'), inc: find(2, '모임합계'), exp: find(2, '지출합계'), bal: find(1, '잔액') };
}

function readYear_(sh) {
  const v = sh.getRange(1, 1, sh.getLastRow(), 17).getValues();
  const at = layout_(sh, v);
  const rows = (from, to) => {
    const out = [];
    for (let r = from; r < to; r++) {
      const x = v[r - 1];
      if (strip_(x[2])) out.push({ row: r, n: String(x[2]).trim(), c: x.slice(3, 15).map(clean_), note: clean_(x[16]) + '' });
    }
    return out;
  };
  const members = rows(3, at.fee);
  const byRow = {};
  members.forEach((m) => { byRow[m.row] = m; });
  // 입금한 날은 입금 칸의 메모에 "2026-12-01 30,000원" 형식으로 들어 있습니다.
  sh.getRange(3, 4, at.fee - 3, 12).getNotes().forEach((r, i) => r.forEach((t, k) => {
    const d = dates_(t), m = byRow[i + 3];
    if (m && d.length) (m.d = m.d || {})[k + 1] = d;
  }));
  // 병합된 칸은 첫 칸에만 값이 있으므로 나머지 달에도 채워 보냅니다.
  sh.getRange(3, 4, at.fee - 3, 12).getMergedRanges().forEach((g) => {
    const m = byRow[g.getRow()];
    if (!m) return;
    const s = g.getColumn() - 4;
    for (let i = s + 1; i < s + g.getNumColumns() && i < 12; i++) m.c[i] = m.c[s];
  });
  return {
    y: Number(sh.getName()), prev: Number(v[0][15]) || 0, members: members,
    inc: rows(at.fee + 1, at.inc), exp: rows(at.inc + 1, at.exp),
    bal: v[at.bal - 1].slice(3, 15).map(Number), at: at,
  };
}

const DATE_ = /^(\d{4}-\d{2}-\d{2}) ([\d,]+)원$/;
/** 메모에서 날짜 줄만 읽습니다. 직접 적어 둔 다른 메모는 화면으로 보내지 않습니다. */
function dates_(note) {
  return String(note || '').split('\n').map((l) => l.trim().match(DATE_)).filter(Boolean)
    .map((x) => [x[1], Number(x[2].replace(/,/g, ''))]);
}

function readLedger_() {
  const sh = book_().getSheetByName(LEDGER);
  if (!sh) return [];
  // 시트 시간대의 영향을 받지 않도록 날짜는 화면에 보이는 글자로 읽습니다.
  const v = sh.getRange(1, 2, sh.getLastRow(), 5).getDisplayValues();
  const out = [];
  v.forEach((r) => {
    const d = r[0].match(/^\s*(\d{4})\D+(\d{1,2})\D+(\d{1,2})/);
    const amt = Number(r[1].replace(/[^\d-]/g, ''));
    if (d && amt) out.push({ y: +d[1], m: +d[2], d: +d[3], a: amt, v: r[2].trim(), t: r[3].trim() });
  });
  return out;
}

function load_(role, who) {
  const p = PropertiesService.getScriptProperties();
  const years = book_().getSheets().filter((s) => /^\d{4}$/.test(s.getName()))
    .map(readYear_).sort((a, b) => a.y - b.y);
  return { role: role, who: who, years: years, ledger: readLedger_(), dates: true,
    people: readPeople_(role, years), club: !!p.getProperty('CLUB'), staff: !!p.getProperty('STAFF'), url: role === 'admin' ? book_().getUrl() : '' };
}

/** 010-1234-5678 모양으로 맞춥니다. 시트가 숫자로 바꿔 앞의 0이 빠진 번호도 되살립니다. */
function tel_(s) {
  let d = String(s || '').replace(/\D/g, '');
  if (/^1[016789]\d{7,8}$/.test(d)) d = '0' + d;
  return d.replace(/^(02|\d{3})(\d{3,4})(\d{4})$/, '$1-$2-$3');
}

/** 핸드폰과 비고는 총무와 명단 비밀번호를 넣은 회원에게만 보냅니다. 탈퇴한 회원은 뺍니다. */
function readPeople_(role, years) {
  const sh = book_().getSheetByName(PEOPLE), last = sh ? sh.getLastRow() : 0;
  if (last < 2) return [];
  const now = years.length ? years[years.length - 1].members : [];
  const gone = (n) => {
    const m = now.find((x) => x.n === n);
    return m ? m.c.concat(m.note).some((x) => /탈퇴/.test(x)) : years.some((y) => y.members.some((x) => x.n === n));
  };
  return sh.getRange(2, 1, last - 1, 4).getDisplayValues()
    .map((r) => r.map((x) => String(x).trim())).filter((r) => r[0] && !gone(r[0]))
    .map((r) => (role === 'member' ? { n: r[0], job: r[1] } : { n: r[0], job: r[1], tel: tel_(r[2]), memo: r[3] }));
}

/* ---------- 쓰기 ---------- */

/** arg: {n, job, tel, memo} : 회원 명단에 적습니다. 시트가 없으면 만듭니다. */
function person_(arg, ops, role) {
  const n = text_(arg.n, 20), tel = tel_(arg.tel);
  if (!n) throw new Error('이름을 적어 주세요.');
  if (tel && !/^0\d{1,2}-\d{3,4}-\d{4}$/.test(tel)) throw new Error('핸드폰 번호를 확인해 주세요.');
  let sh = book_().getSheetByName(PEOPLE);
  if (!sh) {
    sh = book_().insertSheet(PEOPLE, book_().getSheets().length);
    sh.appendRow(['이름', '직책', '핸드폰', '비고']);
  }
  const names = sh.getRange(1, 1, sh.getLastRow(), 1).getDisplayValues().map((r) => r[0].trim());
  let r = names.indexOf(n, 1) + 1;
  // 직책이 곧 입력 권한이므로 총무만 바꿉니다.
  if (role !== 'admin' && text_(arg.job, 10) !== (r ? sh.getRange(r, 2).getDisplayValues()[0][0].trim() : '')) throw new Error('직책은 총무만 바꿀 수 있습니다.');
  if (!r) { sh.appendRow([n]); r = sh.getLastRow(); }
  sh.getRange(r, 2, 1, 3).setNumberFormat('@');
  put_(ops, sh, r, 2, text_(arg.job, 10));
  put_(ops, sh, r, 3, tel);
  put_(ops, sh, r, 4, text_(arg.memo, 60));
  return '회원 명단 수정: ' + n;
}

/** arg: {code, kind} : club은 회원이 핸드폰 번호를 볼 때, staff는 회장과 운영진이 입력할 때 쓰는 비밀번호 */
function code_(arg) {
  const code = String(arg.code || '').trim(), p = PropertiesService.getScriptProperties();
  if (!/^\d{4}$/.test(code)) throw new Error('숫자 4자리여야 합니다.');
  const kind = arg.kind === 'staff' ? 'staff' : 'club';
  if (Object.keys(KINDS_).some((x) => x !== kind && codeHash_(x, code) === p.getProperty(KINDS_[x].prop))) throw new Error('다른 비밀번호와 겹칩니다. 다른 숫자로 정해 주세요.');
  p.setProperty(KINDS_[kind].prop, codeHash_(kind, code));
  CacheService.getScriptCache().remove(KINDS_[kind].fails);
  return KINDS_[kind].name + '를 바꿨습니다';
}

/** 수식으로 해석되지 않게 앞 기호를 떼고 길이를 제한합니다. */
function text_(s, max) { return String(s == null ? '' : s).trim().replace(/^[=+\-@'\s]+/, '').slice(0, max); }

function amount_(n) {
  n = Number(n);
  if (!Number.isInteger(n) || n <= 0 || n > 20000000) throw new Error('금액을 확인해 주세요.');
  return n;
}

function month_(m) {
  m = Number(m);
  if (!Number.isInteger(m) || m < 1 || m > 12) throw new Error('월을 확인해 주세요.');
  return m;
}

const raw_ = (g) => g.getFormula() || g.getValue();

/** 값을 쓰면서 되돌리기용으로 전후 값을 남깁니다. */
function put_(ops, sh, r, c, v, before) {
  const g = sh.getRange(r, c);
  const b = before === undefined ? raw_(g) : before;
  g.setValue(v);
  ops.push({ s: sh.getName(), r: r, c: c, b: b, a: raw_(g) });
}

/** 병합 칸의 한 달만 바꿀 때, 앞뒤 달의 표시는 그대로 두고 그 칸만 떼어 냅니다. */
function split_(ops, sh, r, c) {
  const g = sh.getRange(r, c).getMergedRanges()[0];
  if (!g) return undefined;
  if (g.getNumRows() > 1) throw new Error('여러 행이 병합된 칸이라 앱에서 바꿀 수 없습니다.');
  const s = g.getColumn(), e = s + g.getNumColumns() - 1, v = g.getValue();
  g.breakApart();
  if (c - s > 1) sh.getRange(r, s, 1, c - s).merge();
  if (c < e) {
    put_(ops, sh, r, c + 1, v, v);
    if (e - c > 1) sh.getRange(r, c + 1, 1, e - c).merge();
  }
  return v;
}

/** 칸의 메모에서 날짜 줄만 바꾸고, 직접 적어 둔 다른 메모는 그대로 둡니다. */
function putDates_(ops, sh, r, c, list) {
  const g = sh.getRange(r, c), b = g.getNote();
  const rest = b.split('\n').filter((l) => l.trim() && !DATE_.test(l.trim()));
  const a = rest.concat(list.map((x) => x[0] + ' ' + String(x[1]).replace(/\B(?=(\d{3})+$)/g, ',') + '원')).join('\n');
  if (a === b) return;
  g.setNote(a);
  ops.push({ s: sh.getName(), r: r, c: c, k: 'note', b: b, a: a });
}

/** arg: {y, row, n, cells:[{m, old, v}], note:{old, v}, dates:{m, list:[['YYYY-MM-DD', 금액]]}, next:내년 연납이면 true} */
function cells_(arg, ops) {
  const sh = yearSheet_(arg.y);
  const cur = readYear_(sh).members.find((m) => m.row === arg.row && m.n === arg.n);
  const stale = new Error('그 사이 시트가 바뀌었습니다. 새로고침한 뒤 다시 해 주세요.');
  if (!cur) throw stale;
  const list = (arg.cells || []).map((x) => {
    const m = month_(x.m);
    if (cur.c[m - 1] !== x.old) throw stale;
    return { m: m, v: typeof x.v === 'number' ? amount_(x.v) : text_(x.v, 30) };
  });
  if (arg.note && cur.note !== arg.note.old) throw stale;
  const days = arg.dates && {
    m: month_(arg.dates.m),
    list: (arg.dates.list || []).slice(0, 20).map((x) => {
      const d = String(x[0]).match(/^(\d{4})-(\d{2})-(\d{2})$/);
      if (!d || +d[1] !== Number(arg.y) || +d[2] !== Number(arg.dates.m) || +d[3] < 1 || +d[3] > 31) throw new Error('입금한 날을 확인해 주세요.');
      return [d[0], amount_(x[1])];
    }),
  };
  list.forEach((x) => {
    const before = split_(ops, sh, arg.row, x.m + 3);
    put_(ops, sh, arg.row, x.m + 3, x.v, before);
  });
  if (days) putDates_(ops, sh, arg.row, days.m + 3, days.list);
  if (arg.note) put_(ops, sh, arg.row, 17, text_(arg.note.v, 60));
  // 내년 시트가 이미 있으면 그쪽 비고에도 연납이라고 적습니다.
  const nsh = arg.next && book_().getSheetByName(String(Number(arg.y) + 1));
  if (nsh) {
    const x = readYear_(nsh).members.find((m) => m.n === arg.n);
    if (x && !/연납|완납/.test(x.note)) put_(ops, nsh, x.row, 17, x.note ? x.note + ' / 연납' : '연납');
  }
  return arg.y + '년 ' + arg.n + ': ' + list.map((x) => x.m + '월 ' + (x.v === '' ? '비움' : x.v)).join(', ')
    + (days ? ' / ' + days.m + '월 입금한 날 ' + (days.list.map((x) => x[0]).join(', ') || '지움') : '')
    + (arg.note ? ' / 비고 "' + text_(arg.note.v, 60) + '"' : '');
}

/** 기존 습관대로 =5000+106600 처럼 이어 붙입니다. */
function addTo_(ops, sh, r, c, amt) {
  const old = raw_(sh.getRange(r, c));
  put_(ops, sh, r, c, old === '' ? amt : typeof old === 'string' && old[0] === '=' ? old + '+' + amt : '=' + (Number(old) || 0) + '+' + amt);
}

function item_(list, name) {
  const x = list.find((i) => i.n === name);
  if (!x) throw new Error('항목을 찾지 못했습니다.');
  return x;
}

/** arg: {y, m, item, amount} */
function income_(arg, ops) {
  const sh = yearSheet_(arg.y), m = month_(arg.m), amt = amount_(arg.amount);
  addTo_(ops, sh, item_(readYear_(sh).inc, arg.item).row, m + 3, amt);
  return arg.y + '년 ' + m + '월 수입 ' + arg.item + ' ' + amt;
}

/** arg: {date:'YYYY-MM-DD', amount, vendor, desc, item} : 연도 시트와 모임상세에 함께 기록 */
function expense_(arg, ops) {
  const d = String(arg.date).match(/^(\d{4})-(\d{2})-(\d{2})$/);
  if (!d) throw new Error('날짜를 확인해 주세요.');
  const m = month_(d[2]), amt = amount_(arg.amount), desc = text_(arg.desc, 60);
  if (!desc) throw new Error('지출 내역을 적어 주세요.');
  const sh = yearSheet_(d[1]);
  const row = item_(readYear_(sh).exp, arg.item).row;
  const led = book_().getSheetByName(LEDGER);
  if (!led) throw new Error(LEDGER + ' 시트가 없습니다.');
  const r = ledgerRow_(led, d[1]);
  put_(ops, led, r, 2, arg.date);
  put_(ops, led, r, 3, amt);
  put_(ops, led, r, 4, text_(arg.vendor, 40));
  put_(ops, led, r, 5, desc);
  addTo_(ops, sh, row, m + 3, amt);
  return arg.date + ' 지출 ' + arg.item + ' ' + desc + ' ' + amt;
}

/** 해당 연도 구역에서 쓸 빈 행을 찾습니다. 모자라면 행을, 없으면 구역을 만듭니다. */
function ledgerRow_(sh, y) {
  const read = () => sh.getRange(1, 2, sh.getLastRow(), 4).getDisplayValues();
  let v = read();
  let head = v.findIndex((r) => strip_(r[0]) === y + '년') + 1;
  if (!head) {
    const heads = v.map((r, i) => (/^\d{4}년$/.test(strip_(r[0])) ? i + 1 : 0)).filter(Boolean);
    const total = v.map((r, i) => (strip_(r[0]) === '현재지출합계' ? i + 1 : 0)).filter(Boolean).pop();
    if (!heads.length || !total) throw new Error(LEDGER + ' 시트의 모양이 달라 기록할 곳을 찾지 못했습니다.');
    const prev = heads[heads.length - 1];
    head = total + 1;
    sh.insertRowsAfter(total, 5);
    const copy = (from, to) => sh.getRange(from, 1, 1, 6).copyTo(sh.getRange(to, 1, 1, 6));
    copy(prev, head);
    [1, 2, 3].forEach((i) => { copy(prev + 1, head + i); sh.getRange(head + i, 1, 1, 6).clearContent(); });
    copy(total, head + 4);
    sh.getRange(head, 2).setValue(String(y).split('').join(' ') + ' 년');
    sh.getRange(head + 4, 3).setFormula('=SUM(C' + (head + 1) + ':C' + (head + 3) + ')');
    return head + 1;
  }
  let total = head;
  while (total < v.length && strip_(v[total][0]) !== '현재지출합계') total++;
  if (total >= v.length) throw new Error(LEDGER + ' 시트에서 ' + y + '년 합계 행을 찾지 못했습니다.');
  total++;
  let last = total - 1;
  while (last > head && !v[last - 1].some((x) => strip_(x))) last--;
  if (last + 1 >= total) {
    sh.insertRowsAfter(total - 1, 5);
    total += 5;
    sh.getRange(total, 3).setFormula('=SUM(C' + (head + 1) + ':C' + (total - 1) + ')');
  }
  return last + 1;
}

/** arg: {y, n, m} : m월에 가입한 회원 추가 */
function member_(arg) {
  const sh = yearSheet_(arg.y), n = text_(arg.n, 20), m = month_(arg.m);
  const cur = readYear_(sh);
  if (!n) throw new Error('이름을 적어 주세요.');
  if (cur.members.some((x) => x.n === n)) throw new Error('같은 이름의 회원이 이미 있습니다.');
  // 합계 수식 범위가 저절로 늘어나도록 마지막 회원 바로 위에 넣습니다.
  const r = cur.at.fee - 1;
  sh.insertRowBefore(r);
  const g = sh.getRange(r, 4, 1, 12);
  g.breakApart();
  g.clearContent();
  sh.getRange(r, 3).setValue(n);
  sh.getRange(r, 16).setFormula('=SUM(D' + r + ':O' + r + ')');
  sh.getRange(r, 17).setValue('');
  if (m > 1) {
    sh.getRange(r, 4).setValue('신입회원');
    if (m > 2) sh.getRange(r, 4, 1, m - 1).merge();
  }
  return arg.y + '년 회원 추가: ' + n + ' (' + m + '월부터)';
}

/** 10~12월에 다음 해(y) 회비를 미리 연납했는지 */
function paidNext_(m, y) {
  const big = m.c.map((v, i) => (typeof v === 'number' && v >= 300000 ? i : -1)).filter((i) => i >= 0);
  if (!big.length || big[big.length - 1] < 9) return false;
  return m.note.replace(/\s/g, '').includes(y + '년연납')
    || /연납|완납/.test(m.note.replace(/\d{4}년\s*연납/, '')) || big.length > 1;
}

/** arg: {y} : 직전 연도 시트를 복사해 새해 시트를 만듭니다. */
function year_(arg) {
  const y = Number(arg.y), src = yearSheet_(y - 1), old = readYear_(src);
  if (book_().getSheetByName(String(y))) throw new Error(y + '년 시트가 이미 있습니다.');
  const sh = src.copyTo(book_()).setName(String(y));
  const at = old.at;
  sh.getRange(1, 4).setValue(y + '년 끼리끼리FC 회비내역');
  sh.getRange(2, 2).setValue(y + '년');
  sh.getRange(1, 16).setFormula("='" + (y - 1) + "'!P" + at.bal);
  const fees = sh.getRange(3, 4, at.fee - 3, 12);
  fees.breakApart();
  fees.clearContent();
  fees.clearNote();
  sh.getRange(3, 17, at.fee - 3, 1).clearContent();
  [[at.fee + 1, at.inc], [at.inc + 1, at.exp]].forEach((p) => {
    sh.getRange(p[0], 4, p[1] - p[0], 12).clearContent();
    for (let r = p[0]; r < p[1]; r++) sh.getRange(r, 16).setFormula('=SUM(D' + r + ':O' + r + ')');
  });
  // 휴면 회원은 휴면으로 이어 가고, 탈퇴 회원은 뺍니다. 아래에서부터 지워야 행 번호가 밀리지 않습니다.
  let gone = 0;
  old.members.slice().reverse().forEach((m) => {
    if (m.c.concat(m.note).some((x) => /탈퇴/.test(x)) && m.row > 3) { sh.deleteRow(m.row); gone++; }
    else if (paidNext_(m, y)) sh.getRange(m.row, 17).setValue('연납');
    else if (/휴면/.test(m.c[11])) {
      sh.getRange(m.row, 4).setValue('휴면');
      sh.getRange(m.row, 4, 1, 12).merge();
    }
  });
  return y + '년 시트를 만들었습니다' + (gone ? ' (탈퇴 회원 ' + gone + '명 제외)' : '');
}

function undo_(arg) {
  const cache = CacheService.getScriptCache(), key = 'undo:' + arg.id, s = cache.get(key);
  if (!s) throw new Error('되돌릴 수 있는 시간이 지났습니다. 시트에서 직접 고쳐 주세요.');
  const ops = JSON.parse(s).reverse();
  const cell = (o) => book_().getSheetByName(o.s).getRange(o.r, o.c);
  const now = (o) => (o.k ? cell(o).getNote() : raw_(cell(o)));
  const seen = {};
  ops.forEach((o) => {
    const k = o.s + '!' + o.r + ',' + o.c + (o.k || '');
    if (!seen[k] && JSON.stringify(now(o)) !== JSON.stringify(o.a)) {
      throw new Error('그 뒤에 시트가 바뀌어 되돌리지 않았습니다. 시트에서 직접 고쳐 주세요.');
    }
    seen[k] = 1;
  });
  ops.forEach((o) => { if (o.k) cell(o).setNote(o.b); else cell(o).setValue(o.b); });
  cache.remove(key);
  return '직전 입력을 되돌렸습니다';
}

function log_(text) {
  const b = book_();
  let sh = b.getSheetByName(LOG);
  if (!sh) {
    sh = b.insertSheet(LOG, b.getSheets().length);
    sh.appendRow(['시각', '내용']);
  }
  sh.appendRow([Utilities.formatDate(new Date(), 'Asia/Seoul', 'yyyy-MM-dd HH:mm:ss'), text]);
}
