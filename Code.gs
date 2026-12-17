/**
 * 메이저맵 플래너 · 저장 서버 (Google Apps Script)
 *
 * 1) 구글시트를 하나 만들고  확장 프로그램 → Apps Script 를 엽니다.
 * 2) 이 파일 내용을 Code.gs 에 통째로 붙여 넣고 저장합니다.
 * 3) 배포 → 새 배포 → 유형: 웹 앱
 *      - 다음 사용자 인증 정보로 실행: 나
 *      - 액세스 권한이 있는 사용자: 모든 사용자
 * 4) 나온 웹 앱 URL(…/exec)을 index.html 의 API_URL 에 붙여 넣습니다.
 *
 * 코드를 고친 뒤에는 꼭  배포 → 배포 관리 → 연필 → 버전: 새 버전 → 배포  를 해야 반영돼요.
 *
 * 학생이 숫자 4자리를 잊어버리면: 시트에서 그 학생의 "PIN" 칸을 지우세요.
 * 다음에 들어올 때 새로 입력한 숫자가 새 PIN이 됩니다.
 */

const SHEET = '학생';
const HEAD = ['반', '번호', '이름', 'PIN', '토큰', '마지막 저장', '작성 정도(%)',
              '만다라트 최종 목표', '이번 달 목표', '이번 주 Goals', '오늘 Goal', 'data'];
const C = Object.fromEntries(HEAD.map((h, i) => [h, i + 1]));   // 열 번호

function doGet() {
  return json_({ ok: true, msg: '메이저맵 플래너 서버가 켜져 있어요.' });
}

function doPost(e) {
  const lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try {
    const req = JSON.parse(e.postData.contents || '{}');
    if (req.action === 'login') return json_(login_(req));
    if (req.action === 'load')  return json_(load_(req));
    if (req.action === 'save')  return json_(save_(req));
    return json_({ ok: false, error: 'action' });
  } catch (err) {
    return json_({ ok: false, error: String(err && err.message || err) });
  } finally {
    lock.releaseLock();
  }
}

/* ---------- 동작 ---------- */

function login_(r) {
  const cls = clean_(r.cls, 10), no = clean_(r.no, 3).replace(/\D/g, ''), name = clean_(r.name, 20);
  const pin = String(r.pin || '');
  if (!cls || !no || !name || !/^\d{4}$/.test(pin)) return { ok: false, error: '입력값을 확인해 주세요' };

  const sh = sheet_();
  const row = findRow_(sh, C['반'], cls, C['번호'], no);
  const hash = hash_(cls + '|' + no + '|' + pin);

  if (!row) {                                   // 처음 온 학생 → 줄 만들기
    const token = Utilities.getUuid();
    const line = HEAD.map(() => '');
    line[C['반'] - 1] = cls; line[C['번호'] - 1] = no; line[C['이름'] - 1] = name;
    line[C['PIN'] - 1] = hash; line[C['토큰'] - 1] = token;
    sh.appendRow(line);
    return { ok: true, token: token, data: null, isNew: true };
  }

  const v = sh.getRange(row, 1, 1, HEAD.length).getValues()[0];
  if (String(v[C['이름'] - 1]).trim() !== name) return { ok: false, error: 'name' };
  const saved = String(v[C['PIN'] - 1]);
  if (saved && saved !== hash) return { ok: false, error: 'pin' };
  if (!saved) sh.getRange(row, C['PIN']).setValue(hash);    // 선생님이 PIN을 지웠으면 새로 설정

  const token = Utilities.getUuid();                         // 로그인할 때마다 새 토큰
  sh.getRange(row, C['토큰']).setValue(token);
  return { ok: true, token: token, data: parse_(v[C['data'] - 1]) };
}

function load_(r) {
  const sh = sheet_();
  const row = findRow_(sh, C['토큰'], String(r.token || ''));
  if (!row || !r.token) return { ok: false, error: 'token' };
  return { ok: true, data: parse_(sh.getRange(row, C['data']).getValue()) };
}

function save_(r) {
  const sh = sheet_();
  const row = findRow_(sh, C['토큰'], String(r.token || ''));
  if (!row || !r.token) return { ok: false, error: 'token' };

  const data = JSON.stringify(r.data || {});
  if (data.length > 45000) return { ok: false, error: '내용이 너무 길어요' };  // 시트 한 칸 한도 5만 자
  const s = r.summary || {};
  const set = (h, val) => sh.getRange(row, C[h]).setValue(val);
  set('data', data);
  set('마지막 저장', new Date());
  set('작성 정도(%)', Number(s.pct) || 0);
  set('만다라트 최종 목표', clean_(s.mandal, 200));
  set('이번 달 목표', clean_(s.month, 200));
  set('이번 주 Goals', clean_(s.week, 300));
  set('오늘 Goal', clean_(s.today, 300));
  return { ok: true };
}

/* ---------- 도우미 ---------- */

function sheet_() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  let sh = ss.getSheetByName(SHEET);
  if (!sh) {
    sh = ss.insertSheet(SHEET);
    sh.appendRow(HEAD);
    sh.getRange('A:E').setNumberFormat('@');   // 반 '2-3'이 날짜로 바뀌지 않게
    sh.setFrozenRows(1);
    sh.getRange(1, 1, 1, HEAD.length).setFontWeight('bold').setBackground('#1d3c5a').setFontColor('#ffffff');
    sh.hideColumns(C['PIN'], 2);   // PIN, 토큰 숨기기
    sh.setColumnWidth(C['data'], 80);
  }
  return sh;
}

function findRow_(sh, col1, val1, col2, val2) {
  const n = sh.getLastRow();
  if (n < 2) return 0;
  const vals = sh.getRange(2, 1, n - 1, HEAD.length).getValues();
  for (let i = 0; i < vals.length; i++) {
    if (String(vals[i][col1 - 1]).trim() === String(val1) &&
        (!col2 || String(vals[i][col2 - 1]).trim() === String(val2))) return i + 2;
  }
  return 0;
}

function hash_(text) {
  const props = PropertiesService.getScriptProperties();
  let salt = props.getProperty('SALT');
  if (!salt) { salt = Utilities.getUuid(); props.setProperty('SALT', salt); }
  const bytes = Utilities.computeDigest(Utilities.DigestAlgorithm.SHA_256, salt + text, Utilities.Charset.UTF_8);
  return bytes.map(b => ('0' + (b & 255).toString(16)).slice(-2)).join('');
}

function parse_(v) { try { return v ? JSON.parse(v) : null; } catch (e) { return null; } }
function clean_(v, max) { return String(v == null ? '' : v).replace(/^[=+\-@]/, "'$&").trim().slice(0, max); }
function json_(o) { return ContentService.createTextOutput(JSON.stringify(o)).setMimeType(ContentService.MimeType.JSON); }

/** 시트 메뉴에서 실행해 보는 테스트: 편집기에서 runTest 를 선택하고 ▶ 실행 */
function runTest() {
  const a = login_({ cls: '테스트', no: '99', name: '홍길동', pin: '1234' });
  Logger.log(a);
  Logger.log(save_({ token: a.token, data: { hello: '세상' }, summary: { pct: 10, mandal: '테스트 목표' } }));
  Logger.log(load_({ token: a.token }));
}
