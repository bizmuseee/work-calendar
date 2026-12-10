/**
 * 업무 캘린더 — 구글 시트 저장소
 * 1) 아래 PASSWORD를 나만 아는 비밀번호로 바꾸세요. (앱의 '연결 설정'에 같은 비밀번호를 넣습니다)
 * 2) 저장 → 배포 → 새 배포 → 웹 앱 (실행: 나 / 액세스 권한: 모든 사용자)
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

function doGet() {
  return out({ ok: true, app: 'workcal', hint: '앱의 연결 설정에 이 주소를 넣으세요.' });
}

function doPost(e) {
  let body = {};
  try { body = JSON.parse(e.postData.contents); } catch (err) { return out({ ok: false, error: 'bad_request' }); }
  if (PASSWORD === '여기에-비밀번호를-적으세요' || !PASSWORD) return out({ ok: false, error: 'no_password' });
  if (body.key !== PASSWORD) return out({ ok: false, error: 'bad_key' });
  const lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try {
    if (body.action === 'save') {
      writeState(body.state || {});
      return out({ ok: true, savedAt: Date.now() });
    }
    return out({ ok: true, state: readState() });
  } catch (err) {
    return out({ ok: false, error: 'server', message: String(err) });
  } finally {
    lock.releaseLock();
  }
}

function out(o) {
  return ContentService.createTextOutput(JSON.stringify(o)).setMimeType(ContentService.MimeType.JSON);
}

function tab(k) {
  const ss = SpreadsheetApp.getActive();
  const t = TABS[k];
  let sh = ss.getSheetByName(t.name);
  if (!sh) {
    sh = ss.insertSheet(t.name);
    sh.getRange(1, 1, 1, t.head.length).setValues([t.head]).setFontWeight('bold');
    sh.setFrozenRows(1);
  }
  return sh;
}

function rows(k) {
  const sh = tab(k), n = sh.getLastRow() - 1, w = TABS[k].head.length;
  if (n < 1) return [];
  const tz = Session.getScriptTimeZone();
  return sh.getRange(2, 1, n, w).getValues()
    .map(r => r.map(v => v instanceof Date ? Utilities.formatDate(v, tz, 'yyyy-MM-dd') : String(v).trim()))
    .filter(r => r.some(v => v !== ''));
}

function put(k, data) {
  const sh = tab(k), w = TABS[k].head.length;
  sh.clearContents();
  const all = [TABS[k].head].concat(data);
  const rg = sh.getRange(1, 1, all.length, w);
  rg.setNumberFormat('@');
  rg.setValues(all);
  sh.getRange(1, 1, 1, w).setFontWeight('bold');
}

const koKey = (map, v, d) => { for (const k in map) if (map[k] === v) return k; return d; };
const newId = () => 'g' + Date.now().toString(36) + Math.random().toString(36).slice(2, 6);

function readState() {
  const s = { v: 1, total: 15, lstart: '', lend: '', logs: {}, events: [], bdays: [], hols: {}, work: {}, updatedAt: 0 };
  rows('logs').forEach(r => { if (r[0] && r[2]) s.logs[r[0]] = r[2]; });
  rows('events').forEach(r => {
    if (!r[3]) return;
    s.events.push({ id: r[0] || newId(), type: koKey(TYPE_KO, r[1], 'etc'), title: r[2], s: r[3], e: r[4] || r[3], memo: r[5] });
  });
  rows('bdays').forEach(r => {
    const m = Number(r[4]), d = Number(r[5]);
    if (!r[1] || !m || !d) return;
    const rel = REL_KO.indexOf(r[2]);
    s.bdays.push({ id: r[0] || newId(), name: r[1], rel: rel < 0 ? 3 : rel, cal: r[3] === '음력' ? 'l' : 's', m: m, d: d, memo: r[6] });
  });
  rows('hols').forEach(r => { if (r[0]) s.hols[r[0]] = r[1] || '휴일'; });
  rows('work').forEach(r => { if (r[0]) s.work[r[0]] = 1; });
  rows('conf').forEach(r => {
    if (r[0] === '연간 연차') s.total = Number(r[1]) || 15;
    if (r[0] === '연차 기간 시작') s.lstart = r[1];
    if (r[0] === '연차 기간 끝') s.lend = r[1];
    if (r[0] === 'updatedAt') s.updatedAt = Number(r[1]) || 0;
    if (r[0] === '기타') { try { const x = JSON.parse(r[1]); for (const k in x) if (!(k in s) || s[k] === '') s[k] = x[k]; } catch (err) {} }
  });
  return s;
}

function writeState(s) {
  const wd = k => { const p = k.split('-'); return WD[new Date(+p[0], +p[1] - 1, +p[2]).getDay()]; };
  put('logs', Object.keys(s.logs || {}).sort().map(k => [k, wd(k), s.logs[k]]));
  put('events', (s.events || []).slice().sort((a, b) => a.s < b.s ? -1 : 1)
    .map(e => [e.id, TYPE_KO[e.type] || '기타', e.title || '', e.s, e.e, e.memo || '']));
  put('bdays', (s.bdays || []).map(b => [b.id, b.name, REL_KO[b.rel] || '기타', b.cal === 'l' ? '음력' : '양력', String(b.m), String(b.d), b.memo || '']));
  put('hols', Object.keys(s.hols || {}).sort().map(k => [k, s.hols[k]]));
  put('work', Object.keys(s.work || {}).sort().map(k => [k]));
  const known = ['v', 'total', 'lstart', 'lend', 'logs', 'events', 'bdays', 'hols', 'work', 'updatedAt'], extra = {};
  for (const k in s) if (known.indexOf(k) < 0) extra[k] = s[k];
  put('conf', [['연간 연차', String(s.total == null ? 15 : s.total)], ['연차 기간 시작', s.lstart || ''], ['연차 기간 끝', s.lend || ''],
    ['updatedAt', String(s.updatedAt || Date.now())], ['기타', JSON.stringify(extra)]]);
}
