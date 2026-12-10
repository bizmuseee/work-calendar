/**
 * 업무 캘린더 — 구글 시트 저장소 (초대 가입 지원)
 * 1) 아래 PASSWORD를 나만 아는 비밀번호로 바꾸세요. (앱의 '연결 설정'에 같은 비밀번호를 넣습니다)
 * 2) 저장 → 위쪽 함수 목록에서 '처음설정'을 고르고 ▶실행 → 권한 승인
 * 3) 배포 → 새 배포(처음) 또는 배포 관리 → 수정 → 새 버전 (웹 앱 / 실행: 나 / 액세스 권한: 모든 사용자)
 *
 * 초대받은 사람의 기록은 내 구글 드라이브에 '업무 캘린더 - 이름' 시트로 따로 저장돼요.
 */
const PASSWORD = '여기에-비밀번호를-적으세요';

const TABS = {
  logs:   { name: '업무일지',   head: ['날짜', '요일', '업무 내용'] },
  events: { name: '일정',       head: ['ID', '종류', '제목', '시작', '끝', '메모'] },
  bdays:  { name: '생일',       head: ['ID', '이름', '관계', '달력', '월', '일', '메모'] },
  hols:   { name: '휴일 지정',  head: ['날짜', '휴일 이름'] },
  work:   { name: '근무일 지정', head: ['날짜'] },
  conf:   { name: '설정',       head: ['항목', '값'] }
};
const TYPE_KO = { leave: '연차', half: '반차', event: '행사', fam: '경조사', trip: '출장', etc: '기타' };
const REL_KO = ['동료', '친구', '가족', '기타'];
const WD = ['일', '월', '화', '수', '목', '금', '토'];

/** 편집기에서 한 번 실행해 권한을 승인하세요. (시트를 새로 만드는 권한이 필요해요) */
function 처음설정() {
  SpreadsheetApp.getActive();
  Logger.log('권한 확인 완료. 이제 배포하세요.');
}

function doGet() {
  return out({ ok: true, app: 'workcal', hint: '앱의 연결 설정에 이 주소를 넣으세요.' });
}

function doPost(e) {
  let body = {};
  try { body = JSON.parse(e.postData.contents); } catch (err) { return out({ ok: false, error: 'bad_request' }); }
  if (PASSWORD === '여기에-비밀번호를-적으세요' || !PASSWORD) return out({ ok: false, error: 'no_password' });
  const lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try {
    const P = PropertiesService.getScriptProperties();
    if (body.action === 'register') return out(register(P, body));
    let ss;
    if (body.user) {
      const u = getUser(P, body.user);
      if (!u || hash(u.salt, body.key) !== u.hash) return out({ ok: false, error: 'bad_login' });
      ss = SpreadsheetApp.openById(u.sheetId);
    } else {
      if (body.key !== PASSWORD) return out({ ok: false, error: 'bad_key' });
      ss = SpreadsheetApp.getActive();
      if (body.action === 'setInvite') { P.setProperty('INVITE', String(body.code || '')); return out({ ok: true }); }
      if (body.action === 'users') return out({ ok: true, users: listUsers(P), invite: P.getProperty('INVITE') || '' });
      if (body.action === 'resetUser') return out(resetUser(P, body.name));
    }
    if (body.action === 'save') {
      writeState(ss, body.state || {});
      return out({ ok: true, savedAt: Date.now() });
    }
    return out({ ok: true, state: readState(ss) });
  } catch (err) {
    return out({ ok: false, error: 'server', message: String(err) });
  } finally {
    lock.releaseLock();
  }
}

function out(o) {
  return ContentService.createTextOutput(JSON.stringify(o)).setMimeType(ContentService.MimeType.JSON);
}

// ---------- 가입자 ----------
const uKey = n => 'U:' + String(n).trim().toLowerCase();
const dKey = n => 'D:' + String(n).trim().toLowerCase();
function getUser(P, n) { const v = P.getProperty(uKey(n)); return v ? JSON.parse(v) : null; }
function hash(salt, pw) {
  return Utilities.base64Encode(Utilities.computeDigest(Utilities.DigestAlgorithm.SHA_256, salt + '|' + pw, Utilities.Charset.UTF_8));
}
function register(P, b) {
  const inv = P.getProperty('INVITE') || '';
  if (!inv || b.invite !== inv) return { ok: false, error: 'bad_invite' };
  const name = String(b.user || '').trim();
  if (!name || name.length > 20) return { ok: false, error: 'bad_name' };
  if (!b.key || String(b.key).length < 4) return { ok: false, error: 'short_pw' };
  if (getUser(P, name)) return { ok: false, error: 'name_taken' };
  let ss, old = P.getProperty(dKey(name));
  if (old) { try { ss = SpreadsheetApp.openById(JSON.parse(old).sheetId); } catch (err) { ss = null; } P.deleteProperty(dKey(name)); }
  if (!ss) ss = SpreadsheetApp.create('업무 캘린더 - ' + name);
  const salt = Utilities.getUuid();
  P.setProperty(uKey(name), JSON.stringify({ name: name, sheetId: ss.getId(), salt: salt, hash: hash(salt, b.key), created: new Date().toISOString() }));
  const state = readState(ss);
  const extra = ss.getSheets().filter(sh => !Object.keys(TABS).some(k => TABS[k].name === sh.getName()));
  if (extra.length && ss.getSheets().length > extra.length) extra.forEach(sh => ss.deleteSheet(sh));
  return { ok: true, user: name, state: state };
}
function listUsers(P) {
  const all = P.getProperties();
  return Object.keys(all).filter(k => k.indexOf('U:') === 0).map(k => {
    const u = JSON.parse(all[k]);
    return { name: u.name, created: u.created, sheet: 'https://docs.google.com/spreadsheets/d/' + u.sheetId };
  }).sort((a, b) => a.name < b.name ? -1 : 1);
}
/** 비밀번호를 잊은 사람: 계정을 풀어 두면 같은 이름으로 다시 가입할 때 기존 시트를 그대로 이어 써요. */
function resetUser(P, name) {
  const u = getUser(P, name);
  if (!u) return { ok: false, error: 'no_user' };
  P.setProperty(dKey(name), JSON.stringify({ sheetId: u.sheetId }));
  P.deleteProperty(uKey(name));
  return { ok: true };
}

// ---------- 시트 읽기·쓰기 ----------
function tab(ss, k) {
  const t = TABS[k];
  let sh = ss.getSheetByName(t.name);
  if (!sh) {
    sh = ss.insertSheet(t.name);
    sh.getRange(1, 1, 1, t.head.length).setValues([t.head]).setFontWeight('bold');
    sh.setFrozenRows(1);
  }
  return sh;
}

function rows(ss, k) {
  const sh = tab(ss, k), n = sh.getLastRow() - 1, w = TABS[k].head.length;
  if (n < 1) return [];
  const tz = Session.getScriptTimeZone();
  return sh.getRange(2, 1, n, w).getValues()
    .map(r => r.map(v => v instanceof Date ? Utilities.formatDate(v, tz, 'yyyy-MM-dd') : String(v).trim()))
    .filter(r => r.some(v => v !== ''));
}

function put(ss, k, data) {
  const sh = tab(ss, k), w = TABS[k].head.length;
  sh.clearContents();
  const all = [TABS[k].head].concat(data);
  const rg = sh.getRange(1, 1, all.length, w);
  rg.setNumberFormat('@');
  rg.setValues(all);
  sh.getRange(1, 1, 1, w).setFontWeight('bold');
}

const koKey = (map, v, d) => { for (const k in map) if (map[k] === v) return k; return d; };
const newId = () => 'g' + Date.now().toString(36) + Math.random().toString(36).slice(2, 6);

function readState(ss) {
  const s = { v: 1, total: 15, lstart: '', lend: '', logs: {}, events: [], bdays: [], hols: {}, work: {}, updatedAt: 0 };
  rows(ss, 'logs').forEach(r => { if (r[0] && r[2]) s.logs[r[0]] = r[2]; });
  rows(ss, 'events').forEach(r => {
    if (!r[3]) return;
    s.events.push({ id: r[0] || newId(), type: koKey(TYPE_KO, r[1], 'etc'), title: r[2], s: r[3], e: r[4] || r[3], memo: r[5] });
  });
  rows(ss, 'bdays').forEach(r => {
    const m = Number(r[4]), d = Number(r[5]);
    if (!r[1] || !m || !d) return;
    const rel = REL_KO.indexOf(r[2]);
    s.bdays.push({ id: r[0] || newId(), name: r[1], rel: rel < 0 ? 3 : rel, cal: r[3] === '음력' ? 'l' : 's', m: m, d: d, memo: r[6] });
  });
  rows(ss, 'hols').forEach(r => { if (r[0]) s.hols[r[0]] = r[1] || '휴일'; });
  rows(ss, 'work').forEach(r => { if (r[0]) s.work[r[0]] = 1; });
  rows(ss, 'conf').forEach(r => {
    if (r[0] === '연간 연차') s.total = Number(r[1]) || 15;
    if (r[0] === '연차 기간 시작') s.lstart = r[1];
    if (r[0] === '연차 기간 끝') s.lend = r[1];
    if (r[0] === 'updatedAt') s.updatedAt = Number(r[1]) || 0;
    if (r[0] === '기타') { try { const x = JSON.parse(r[1]); for (const k in x) if (!(k in s) || s[k] === '') s[k] = x[k]; } catch (err) {} }
  });
  return s;
}

function writeState(ss, s) {
  const wd = k => { const p = k.split('-'); return WD[new Date(+p[0], +p[1] - 1, +p[2]).getDay()]; };
  put(ss, 'logs', Object.keys(s.logs || {}).sort().map(k => [k, wd(k), s.logs[k]]));
  put(ss, 'events', (s.events || []).slice().sort((a, b) => a.s < b.s ? -1 : 1)
    .map(e => [e.id, TYPE_KO[e.type] || '기타', e.title || '', e.s, e.e, e.memo || '']));
  put(ss, 'bdays', (s.bdays || []).map(b => [b.id, b.name, REL_KO[b.rel] || '기타', b.cal === 'l' ? '음력' : '양력', String(b.m), String(b.d), b.memo || '']));
  put(ss, 'hols', Object.keys(s.hols || {}).sort().map(k => [k, s.hols[k]]));
  put(ss, 'work', Object.keys(s.work || {}).sort().map(k => [k]));
  const known = ['v', 'total', 'lstart', 'lend', 'logs', 'events', 'bdays', 'hols', 'work', 'updatedAt'], extra = {};
  for (const k in s) if (known.indexOf(k) < 0) extra[k] = s[k];
  put(ss, 'conf', [['연간 연차', String(s.total == null ? 15 : s.total)], ['연차 기간 시작', s.lstart || ''], ['연차 기간 끝', s.lend || ''],
    ['updatedAt', String(s.updatedAt || Date.now())], ['기타', JSON.stringify(extra)]]);
}
