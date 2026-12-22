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
    if (!d.id) return out_({ ok: false });
    const s = sheet_();
    const row = [clean_(d.game || 'zeus', 10), clean_(d.id, 40), clean_(d.name, 20), clean_(d.lang, 4),
                 new Date(Number(d.ts) || Date.now()), clean_(d.day, 10), clean_(d.result, 12)];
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
  if (p.hw && !p.key) {
    const name = String(p.name || '');
    return out_(hwRows_().filter(h => h.status !== 'deleted' && (h.to === '*' || (name && h.to === name)))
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
