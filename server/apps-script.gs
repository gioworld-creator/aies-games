/**
 * AIES 체험 게임 — 체험자 기록 서버 (Google 시트 + Apps Script)
 *
 * 1. Google 시트를 새로 만들고  확장 프로그램 → Apps Script
 * 2. 이 파일 내용을 전부 붙여넣고, 아래 ADMIN_KEY 를 팀만 아는 값으로 바꾸기
 * 3. 배포 → 새 배포 → 유형: 웹 앱
 *      실행 사용자: 나 / 액세스 권한: 모든 사용자
 * 4. 나온 웹 앱 URL(…/exec)을
 *      zeus/index.html, grid/index.html 의 SERVER_URL 에 넣고
 *      admin 화면에 URL + ADMIN_KEY 를 입력
 *
 * 받는 것  POST  {"game","id","name","lang","ts","day","result"}  (같은 id 는 결과만 갱신)
 * 주는 것  GET ?counts=1        → 게임별·날짜별 체험자 수 (이름 없음, 게임 첫 화면용)
 *          GET ?key=ADMIN_KEY   → 전체 기록 (관리자 화면용)
 */
const ADMIN_KEY = 'aies-change-me';
const COLS = ['game', 'id', 'name', 'lang', 'time', 'day', 'result'];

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
const out_ = o => ContentService.createTextOutput(JSON.stringify(o)).setMimeType(ContentService.MimeType.JSON);
const clean_ = (v, n) => String(v == null ? '' : v).replace(/^[=+\-@]/, "'").slice(0, n);
function dayOf_(v) {
  if (v instanceof Date) return Utilities.formatDate(v, Session.getScriptTimeZone(), 'yyyy-MM-dd');
  return String(v);
}

function doPost(e) {
  const lock = LockService.getScriptLock();
  lock.waitLock(10000);
  try {
    const d = JSON.parse(e.postData.contents);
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
