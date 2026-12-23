/**
 * AIES 체험 게임 + 오늘의 학습 — 기록 서버 (Google 시트 + Apps Script)
 *
 * 1. Google 시트를 새로 만들고  확장 프로그램 → Apps Script
 * 2. 이 파일 내용을 전부 붙여넣고, 아래 ADMIN_KEY 를 팀만 아는 값으로 바꾸기
 *    (이미 쓰던 서버를 업데이트할 때는, 원래 쓰던 ADMIN_KEY 값을 그대로 다시 넣으세요)
 * 3. 배포 → 새 배포 → 유형: 웹 앱
 *      실행 사용자: 나 / 액세스 권한: 모든 사용자
 *    (이미 배포한 서버를 업데이트할 때는: 배포 → 배포 관리 → 연필(수정) → 버전: 새 버전 → 배포.
 *     이렇게 하면 웹 앱 주소가 바뀌지 않아요)
 * 4. 나온 웹 앱 URL(…/exec)을 맨 바깥 config.js 의 serverUrl 에 넣기
 *
 * 받는 것  POST  {"game","id","name","lang","ts","day","result"}  (같은 id 는 그 줄을 갱신)
 *          POST  {"action":"hw","key":ADMIN_KEY,"hw":{id,to,subj,type,lv,count,note,due,status}}
 *                → 오늘의 학습 숙제 저장 (homework 탭, 같은 id 는 갱신)
 * 주는 것  GET ?counts=1             → 게임별·날짜별 체험자 수 (이름 없음, 게임 첫 화면용)
 *          GET ?key=ADMIN_KEY        → 전체 기록 (관리자 화면용)
 *          GET ?key=ADMIN_KEY&hw=all → 숙제 전체 (오늘의 학습 관리자 화면용)
 *          GET ?hw=1&name=이름       → 그 학습자(와 전체 대상)의 숙제만 (학습 사이트 로그인 화면용)
 */
const ADMIN_KEY = 'aies-change-me';
const COLS = ['game', 'id', 'name', 'lang', 'time', 'day', 'result'];
const HW_COLS = ['id', 'to', 'subj', 'type', 'lv', 'count', 'note', 'due', 'created', 'status'];
const NOTE_COLS = ['pid', 'name', 'text', 'ts'];
const SERVER_VER = 3;
const TZ = 'Asia/Seoul';

function sheet_() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  let s = ss.getSheetByName('visits');
  if (!s) {
    s = ss.insertSheet('visits');
    s.appendRow(COLS);
    s.setFrozenRows(1);
    s.getRange('B:B').setNumberFormat('@');
    s.getRange('F:F').setNumberFormat('@');
  }
  return s;
}
function hwSheet_() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  let s = ss.getSheetByName('homework');
  if (!s) {
    s = ss.insertSheet('homework');
    s.appendRow(HW_COLS);
    s.setFrozenRows(1);
    s.getRange('A:J').setNumberFormat('@');
  }
  return s;
}
const out_ = o => ContentService.createTextOutput(JSON.stringify(o)).setMimeType(ContentService.MimeType.JSON);
const clean_ = (v, n) => String(v == null ? '' : v).replace(/^[=+\-@]/, "'").slice(0, n);
function dayOf_(v) {
  if (v instanceof Date) return Utilities.formatDate(v, Session.getScriptTimeZone(), 'yyyy-MM-dd');
  return String(v);
}
function noteSheet_() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  let s = ss.getSheetByName('notes');
  if (!s) {
    s = ss.insertSheet('notes');
    s.appendRow(NOTE_COLS);
    s.setFrozenRows(1);
    s.getRange('A:D').setNumberFormat('@');
  }
  return s;
}
function hwRows_() {
  const s = hwSheet_(), n = s.getLastRow() - 1;
  const rows = n > 0 ? s.getRange(2, 1, n, HW_COLS.length).getValues() : [];
  return rows.map(r => { const o = {}; HW_COLS.forEach((c, i) => o[c] = c === 'due' ? (r[i] ? dayOf_(r[i]) : '') : String(r[i])); o.count = Number(o.count) || 0; o.created = Number(o.created) || 0; return o; });
}

function doPost(e) {
  const lock = LockService.getScriptLock();
  lock.waitLock(10000);
  try {
    const d = JSON.parse(e.postData.contents);
    if (d.action === 'hw') {
      if (d.key !== ADMIN_KEY) return out_({ ok: false, error: 'key' });
      const h = d.hw || {};
      if (!h.id) return out_({ ok: false });
      const s = hwSheet_();
      const row = [clean_(h.id, 20), clean_(h.to || '*', 20), clean_(h.subj, 8), clean_(h.type, 10), clean_(h.lv, 4),
                   String(Number(h.count) || 0), clean_(h.note, 200), clean_(h.due, 10), String(Number(h.created) || Date.now()),
                   clean_(h.status || 'active', 10)];
      const n = s.getLastRow() - 1;
      const ids = n > 0 ? s.getRange(2, 1, n, 1).getValues().map(r => String(r[0])) : [];
      const i = ids.indexOf(String(h.id));
      if (i >= 0) s.getRange(i + 2, 1, 1, HW_COLS.length).setValues([row]);
      else s.appendRow(row);
      return out_({ ok: true });
    }
    if (d.action === 'note') {
      if (d.key !== ADMIN_KEY) return out_({ ok: false, error: 'key' });
      const t = d.note || {};
      if (!t.pid) return out_({ ok: false });
      const s = noteSheet_();
      const row = [clean_(t.pid, 30), clean_(t.name, 20), clean_(t.text, 1000), String(Date.now())];
      const n = s.getLastRow() - 1;
      const ids = n > 0 ? s.getRange(2, 1, n, 1).getValues().map(r => String(r[0])) : [];
      const i = ids.indexOf(String(t.pid));
      if (i >= 0) s.getRange(i + 2, 1, 1, NOTE_COLS.length).setValues([row]);
      else s.appendRow(row);
      return out_({ ok: true });
    }
    if (!d.id) return out_({ ok: false });
    const s = sheet_();
    const row = [clean_(d.game || 'zeus', 10), clean_(d.id, 40), clean_(d.name, 20), clean_(d.lang, 4),
                 new Date(Number(d.ts) || Date.now()), clean_(d.day, 10), clean_(d.result, d.game === 'study' ? 500 : 12)];
    const n = s.getLastRow() - 1;
    const ids = n > 0 ? s.getRange(2, 2, n, 1).getValues().map(r => String(r[0])) : [];
    const i = ids.lastIndexOf(String(d.id));
    if (i >= 0) s.getRange(i + 2, 1, 1, COLS.length).setValues([row]);
    else s.appendRow(row);
    return out_({ ok: true });
  } finally {
    lock.releaseLock();
  }
}

function doGet(e) {
  const p = e.parameter || {};
  if (p.ver) return out_({ ver: SERVER_VER });
  if (p.notes) {
    if (p.key !== ADMIN_KEY) return out_({ error: 'key' });
    const s = noteSheet_(), n = s.getLastRow() - 1;
    const rows = n > 0 ? s.getRange(2, 1, n, NOTE_COLS.length).getValues() : [];
    return out_(rows.map(r => ({ pid: String(r[0]), name: String(r[1]), text: String(r[2]), ts: Number(r[3]) || 0 })));
  }
  if (p.hw && !p.key) {
    const name = String(p.name || ''), pid = String(p.pid || '');
    return out_(hwRows_().filter(h => h.status !== 'deleted' && (h.to === '*' || (name && h.to === name) || (pid && h.to === pid)))
      .map(h => ({ id: h.id, to: h.to, subj: h.subj, type: h.type, lv: h.lv, count: h.count, note: h.note, due: h.due, created: h.created })));
  }
  if (p.hw && p.key === ADMIN_KEY) return out_(hwRows_().filter(h => h.status !== 'deleted'));
  const s = sheet_();
  const n = s.getLastRow() - 1;
  const rows = n > 0 ? s.getRange(2, 1, n, COLS.length).getValues() : [];
  if (p.counts) {
    const c = {};
    rows.forEach(r => { const g = String(r[0]), d = dayOf_(r[5]); (c[g] = c[g] || {})[d] = (c[g][d] || 0) + 1; });
    return out_(c);
  }
  if (p.key !== ADMIN_KEY) return out_({ error: 'key' });
  return out_(rows.map(r => ({ game: String(r[0]), id: String(r[1]), name: String(r[2]), lang: String(r[3]),
    ts: r[4] instanceof Date ? r[4].getTime() : Number(r[4]) || 0, day: dayOf_(r[5]), result: String(r[6]) })));
}

/* ---------- 매일 밤 요약 메일 (오늘의 학습) ----------
 * 처음 한 번만: 편집기 위쪽 함수 목록에서 setupDailyDigest 를 고르고 [실행] → 권한 허용.
 * 그러면 매일 밤 9시쯤 이 스크립트 주인의 Gmail 로 요약이 와요. 끄려면 stopDailyDigest 실행.
 * 지금 바로 한 번 받아 보려면 dailyDigest 실행. */
function setupDailyDigest() {
  stopDailyDigest();
  ScriptApp.newTrigger('dailyDigest').timeBased().atHour(21).everyDays(1).inTimezone(TZ).create();
}
function stopDailyDigest() {
  ScriptApp.getProjectTriggers().filter(t => t.getHandlerFunction() === 'dailyDigest').forEach(t => ScriptApp.deleteTrigger(t));
}
function dailyDigest() {
  const today = Utilities.formatDate(new Date(), TZ, 'yyyy-MM-dd');
  const s = sheet_(), n = s.getLastRow() - 1;
  const rows = (n > 0 ? s.getRange(2, 1, n, COLS.length).getValues() : []).filter(r => String(r[0]) === 'study');
  const TN = { p5: '토익 Part 5', wd: '토익 단어', cp: '토익 영작', rd: '토익 독해', ss: 'Skim & Scan', rc: 'RC 모의고사', swd: 'SAT 단어', rw: 'SAT R&W', mt: 'SAT Math', md: 'SAT 미니 모듈', mix: '오답 복습' };
  const P = {};
  rows.forEach(r => {
    const id = String(r[1]), pid = id.split('.')[0], lang = String(r[3]), ts = r[4] instanceof Date ? r[4].getTime() : Number(r[4]) || 0;
    const o = P[pid] || (P[pid] = { name: String(r[2]), ts: 0, today: [], hw: {} });
    if (ts >= o.ts) { o.ts = ts; if (r[2]) o.name = String(r[2]); }
    const day = Utilities.formatDate(new Date(ts), TZ, 'yyyy-MM-dd');
    const m = String(r[6]).match(/^(\d+)\/(\d+)/);
    if (lang === 'hw') o.hw[id.split('.hw.')[1]] = String(r[6]);
    else if (TN[lang] && m && day === today) o.today.push({ t: TN[lang], sc: +m[1], tt: +m[2] });
  });
  const people = Object.keys(P).map(k => Object.assign({ pid: k }, P[k]));
  const studied = people.filter(o => o.today.length), idle = people.filter(o => !o.today.length);
  const lines = [];
  lines.push('[오늘의 학습] ' + today + ' 요약', '');
  lines.push('오늘 공부한 학습자 ' + studied.length + '명 / 전체 ' + people.length + '명', '');
  studied.forEach(o => {
    const sc = o.today.reduce((a, x) => a + x.sc, 0), tt = o.today.reduce((a, x) => a + x.tt, 0);
    const by = {};
    o.today.forEach(x => { by[x.t] = by[x.t] || [0, 0]; by[x.t][0] += x.sc; by[x.t][1] += x.tt; });
    lines.push('• ' + o.name + ': ' + o.today.length + '회 · ' + tt + '문제 · 정답률 ' + (tt ? Math.round(sc / tt * 100) : 0) + '%');
    lines.push('   ' + Object.keys(by).map(k => k + ' ' + by[k][0] + '/' + by[k][1]).join(', '));
  });
  if (idle.length) lines.push('', '오늘 안 한 학습자: ' + idle.map(o => o.name).join(', '));
  const tomorrow = Utilities.formatDate(new Date(Date.now() + 864e5), TZ, 'yyyy-MM-dd');
  const todo = [];
  hwRows_().filter(h => h.status !== 'deleted').forEach(h => {
    const due = h.due ? dayOf_(h.due) : '';
    if (due && due > tomorrow) return;
    const targets = h.to === '*' ? people : people.filter(o => o.pid === h.to || o.name === h.to);
    targets.filter(o => !o.hw[h.id]).forEach(o => todo.push((due && due < today ? '[마감 지남] ' : due === today ? '[오늘 마감] ' : due ? '[내일 마감] ' : '') + o.name + ' · ' + ({ words: '토익 단어', compose: '토익 영작', reading: '토익 독해', skim: 'Skim & Scan', rc: 'RC 모의고사', satwords: 'SAT 단어', rw: 'SAT R&W', math: 'SAT Math', module: 'SAT 미니 모듈' }[h.type] || h.type) + ' · ' + ({ low: '하', mid: '중', high: '상' }[h.lv] || h.lv) + (h.note ? ' (' + h.note + ')' : '')));
  });
  lines.push('', '숙제 확인 필요 ' + todo.length + '건');
  todo.forEach(t => lines.push('• ' + t));
  lines.push('', '자세히 보기: https://gioworld-creator.github.io/aies-games/study/admin/');
  const to = Session.getEffectiveUser().getEmail();
  if (to) MailApp.sendEmail(to, '[오늘의 학습] ' + today.slice(5) + ' 요약 · ' + studied.length + '명 학습 · 숙제 미완료 ' + todo.length + '건', lines.join('\n'));
}
