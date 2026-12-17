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
  let req;
  try { req = JSON.parse(e.postData.contents || '{}'); } catch (err) { return json_({ ok: false, error: 'json' }); }
  if (req.action === 'ai') {                      // AI는 오래 걸려서 잠금 없이 처리
    try { return json_(ai_(req)); } catch (err) { return json_({ ok: false, error: String(err && err.message || err) }); }
  }
  const lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try {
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

/* ---------- AI (Gemini) ----------
 * 프로젝트 설정(톱니바퀴) → 스크립트 속성 → 속성 추가
 *   GEMINI_API_KEY : Google AI Studio(aistudio.google.com)에서 만든 API 키
 *   GEMINI_MODEL   : (선택) 기본값 gemini-flash-latest
 *   AI_DAILY_LIMIT : (선택) 학생 1명당 하루 AI 사용 횟수, 기본 20
 */
function ai_(r) {
  const sh = sheet_();
  const row = findRow_(sh, C['토큰'], String(r.token || ''));
  if (!row || !r.token) return { ok: false, error: 'token' };
  const props = PropertiesService.getScriptProperties();
  const key = props.getProperty('GEMINI_API_KEY');
  if (!key) return { ok: false, error: 'nokey' };

  const limit = Number(props.getProperty('AI_DAILY_LIMIT') || 20);
  const cache = CacheService.getScriptCache();
  const ck = 'ai:' + row + ':' + Utilities.formatDate(new Date(), 'Asia/Seoul', 'yyyyMMdd');
  const used = Number(cache.get(ck) || 0);
  if (used >= limit) return { ok: false, error: 'limit' };
  cache.put(ck, String(used + 1), 21600);

  if (r.mode === 'photo') {
    if (!r.image || r.image.length > 4000000) return { ok: false, error: 'image' };
    const prompt = [
      '이 사진은 한국 학생이 손으로 쓴 종이 플래너의 Daily 페이지야.',
      '보이는 내용을 그대로 읽어서 아래 JSON 하나로만 답해. 추측하지 말고, 안 보이거나 읽기 어려운 칸은 빈 값으로 둬.',
      '{"dday":"D- 칸 글자","goal":"GOAL 칸","rows":[{"subject":"TASK 칸(과목)","todo":"TO DO 칸","done":true/false(체크 표시가 있으면 true)}],',
      '"plan":[{"from":"HH:MM","to":"HH:MM"}] (TIME TABLE에서 빗금이나 테두리로 계획한 시간),',
      '"actual":[{"from":"HH:MM","to":"HH:MM"}] (TIME TABLE에서 색칠한 실제 공부 시간, 24시간제, 새벽은 00:00~05:00),',
      '"review":"REVIEW 칸"}'
    ].join('\n');
    const out = gemini_(key, props, [{ inline_data: { mime_type: 'image/jpeg', data: r.image } }, { text: prompt }], true);
    let data;
    try { data = JSON.parse(out); } catch (e) { return { ok: false, error: 'parse' }; }
    return { ok: true, data: data };
  }

  if (r.mode === 'coach') {
    const prompt = [
      '너는 메이저맵 플래너를 쓰는 중고등학생의 학습 코치야. 학생 이름: ' + clean_(r.name, 20) + ', 만다라트 최종 목표: ' + clean_(r.mandal, 100),
      '코칭 원칙: 1) 시간이 아니라 행동의 양(문제 수, 지문 수)으로 보기 2) 잘했나 못했나가 아니라 반복되는 오류와 패턴 찾기',
      '3) 계획(P)과 실제(A)의 차이가 난 시간대와 이유 짚기 4) 다음에 바로 할 수 있는 구체적인 행동 3가지 제안.',
      '아래 기록(JSON, 시간 단위는 분)을 보고 한국어로, 친근한 존댓말로, 600자 이내로 써. 첫 문장은 잘한 점 하나.',
      '마지막에 "다음 제안" 아래 번호 3개. 기록이 거의 없으면 기록을 시작하는 방법을 알려 줘. 마크다운 기호(#, *)는 쓰지 마.',
      JSON.stringify(r.ctx || {}).slice(0, 12000)
    ].join('\n');
    return { ok: true, text: gemini_(key, props, [{ text: prompt }], false) };
  }
  return { ok: false, error: 'mode' };
}

function gemini_(key, props, parts, wantJson) {
  const model = props.getProperty('GEMINI_MODEL') || 'gemini-flash-latest';
  const res = UrlFetchApp.fetch('https://generativelanguage.googleapis.com/v1beta/models/' + model + ':generateContent', {
    method: 'post', contentType: 'application/json', muteHttpExceptions: true,
    headers: { 'x-goog-api-key': key },
    payload: JSON.stringify({
      contents: [{ role: 'user', parts: parts }],
      generationConfig: Object.assign({ temperature: 0.3 }, wantJson ? { responseMimeType: 'application/json' } : {})
    })
  });
  if (res.getResponseCode() !== 200) throw new Error('AI ' + res.getResponseCode() + ': ' + res.getContentText().slice(0, 200));
  const j = JSON.parse(res.getContentText());
  return (j.candidates && j.candidates[0] && j.candidates[0].content.parts.map(p => p.text || '').join('')) || '';
}

/** AI 연결 확인: 편집기에서 testAI 선택 → ▶ 실행 → 실행 로그에 답이 나오면 성공 */
function testAI() {
  const props = PropertiesService.getScriptProperties();
  Logger.log(gemini_(props.getProperty('GEMINI_API_KEY'), props, [{ text: '한 문장으로 인사해 줘.' }], false));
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
