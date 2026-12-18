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
 * 관리자 페이지(admin.html): 프로젝트 설정 → 스크립트 속성에 ADMIN_KEY(선생님 비밀번호)를 넣으면 열려요.
 *
 * 학생이 숫자 4자리를 잊어버리면: 시트에서 그 학생의 "PIN" 칸을 지우세요.
 * 다음에 들어올 때 새로 입력한 숫자가 새 PIN이 됩니다.
 */

const SHEET = '학생';
const HEAD = ['반', '번호', '이름', 'PIN', '토큰', '마지막 저장', '작성 정도(%)',
              '만다라트 최종 목표', '이번 달 목표', '이번 주 Goals', '오늘 Goal', 'data',
              '첫 접속', '마지막 활동', '접속 횟수', '저장 횟수', '사용 시간(분)', '탭별 사용(분)', 'AI 사용'];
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
    if (req.action === 'ping')  return json_(ping_(req));
    if (req.action === 'admin') return json_(admin_(req));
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
    line[C['첫 접속'] - 1] = new Date(); line[C['마지막 활동'] - 1] = new Date(); line[C['접속 횟수'] - 1] = 1;
    sh.appendRow(line);
    sh.getRange(sh.getLastRow(), 1, 1, 2).setNumberFormat('@').setValues([[cls, no]]);   // 반 '1-1'이 날짜로 바뀌지 않게
    return { ok: true, token: token, data: null, isNew: true };
  }

  const v = sh.getRange(row, 1, 1, HEAD.length).getValues()[0];
  if (String(v[C['이름'] - 1]).trim() !== name) return { ok: false, error: 'name' };
  const saved = String(v[C['PIN'] - 1]);
  if (saved && saved !== hash) return { ok: false, error: 'pin' };
  if (!saved) sh.getRange(row, C['PIN']).setValue(hash);    // 선생님이 PIN을 지웠으면 새로 설정

  const token = Utilities.getUuid();                         // 로그인할 때마다 새 토큰
  sh.getRange(row, C['토큰']).setValue(token);
  bump_(sh, row, '접속 횟수');
  if (!v[C['첫 접속'] - 1]) sh.getRange(row, C['첫 접속']).setValue(new Date());
  touch_(sh, row, '');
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
  bump_(sh, row, '저장 횟수');
  touch_(sh, row, clean_(r.tab, 10));
  return { ok: true };
}

/* ---------- 사용 기록 ---------- */
// 앱이 열려 있는 동안 1분마다 ping. 직전 활동과 3분 안이면 그 시간을 사용 시간에 더해요.
function ping_(r) {
  const sh = sheet_();
  const row = findRow_(sh, C['토큰'], String(r.token || ''));
  if (!row || !r.token) return { ok: false, error: 'token' };
  touch_(sh, row, clean_(r.tab, 10));
  return { ok: true };
}

function touch_(sh, row, tab) {
  const now = new Date();
  const last = sh.getRange(row, C['마지막 활동']).getValue();
  const gap = last instanceof Date ? (now - last) / 60000 : 99;
  if (gap > 0 && gap <= 3) {
    const add = Math.round(gap * 10) / 10;
    const cur = Number(sh.getRange(row, C['사용 시간(분)']).getValue()) || 0;
    sh.getRange(row, C['사용 시간(분)']).setValue(Math.round((cur + add) * 10) / 10);
    if (tab) {
      const map = parse_(sh.getRange(row, C['탭별 사용(분)']).getValue()) || {};
      map[tab] = Math.round(((map[tab] || 0) + add) * 10) / 10;
      sh.getRange(row, C['탭별 사용(분)']).setValue(JSON.stringify(map));
    }
  }
  sh.getRange(row, C['마지막 활동']).setValue(now);
}

function bump_(sh, row, h) {
  const r = sh.getRange(row, C[h]);
  r.setValue((Number(r.getValue()) || 0) + 1);
}

/* ---------- 관리자 ---------- */
function admin_(r) {
  const props = PropertiesService.getScriptProperties();
  const key = props.getProperty('ADMIN_KEY');
  if (!key) return { ok: false, error: 'nokey' };
  const cache = CacheService.getScriptCache();
  const fails = Number(cache.get('adminFail') || 0);
  if (fails >= 8) return { ok: false, error: 'locked' };
  if (String(r.key || '') !== key) { cache.put('adminFail', String(fails + 1), 600); return { ok: false, error: 'key' }; }
  const sh = sheet_();
  const n = sh.getLastRow();
  if (n < 2) return { ok: true, students: [], now: new Date().toISOString() };
  const vals = sh.getRange(2, 1, n - 1, HEAD.length).getValues();
  const shown = sh.getRange(2, 1, n - 1, 2).getDisplayValues();   // 반·번호는 보이는 글자 그대로
  const iso = v => v instanceof Date ? v.toISOString() : (v ? String(v) : '');
  const students = vals.map((v, i) => [v, i]).filter(([v]) => v[C['반'] - 1] !== '').map(([v, i]) => ({
    row: i + 2,
    cls: shown[i][0], no: shown[i][1], name: String(v[C['이름'] - 1]),
    first: iso(v[C['첫 접속'] - 1]), last: iso(v[C['마지막 활동'] - 1] || v[C['마지막 저장'] - 1]),
    logins: Number(v[C['접속 횟수'] - 1]) || 0, saves: Number(v[C['저장 횟수'] - 1]) || 0,
    minutes: Number(v[C['사용 시간(분)'] - 1]) || 0, tabs: parse_(v[C['탭별 사용(분)'] - 1]) || {},
    ai: Number(v[C['AI 사용'] - 1]) || 0, pct: Number(v[C['작성 정도(%)'] - 1]) || 0,
    mandal: String(v[C['만다라트 최종 목표'] - 1]), month: String(v[C['이번 달 목표'] - 1]),
    week: String(v[C['이번 주 Goals'] - 1]), today: String(v[C['오늘 Goal'] - 1]),
    data: parse_(v[C['data'] - 1])
  }));
  return { ok: true, students: students, now: new Date().toISOString() };
}

/* ---------- AI (Gemini) ----------
 * 프로젝트 설정(톱니바퀴) → 스크립트 속성 → 속성 추가
 *   GEMINI_API_KEY : Google AI Studio(aistudio.google.com)에서 만든 API 키
 *   GEMINI_MODEL   : (선택) 먼저 쓸 모델. 바쁘면 다른 Flash 모델로 자동 전환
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
  try {
    const out = ai2_(r, key, props);
    if (out.ok) { const lock = LockService.getScriptLock(); if (lock.tryLock(5000)) { try { bump_(sh, row, 'AI 사용'); } finally { lock.releaseLock(); } } }
    return out;
  }
  catch (e) { cache.put(ck, String(used), 21600); return { ok: false, error: String(e.message || e).slice(0, 300) }; }
}

function ai2_(r, key, props) {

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
      DIARY_,
      '아래 기록(JSON, 시간 단위는 분)을 보고 한국어로, 친근한 존댓말로, 650자 이내로 써. 첫 문장은 잘한 점 하나.',
      '본문에서 기록에 가장 맞는 서울대생 다이어리 액션 1~2개를 "서울대생 다이어리 액션 7처럼"과 같이 번호와 함께 자연스럽게 연결해.',
      '그다음 "다음 제안" 아래 번호 3개. 맨 끝에 "오늘의 질문:" 뒤에 스스로 답해 볼 질문 하나(위 질문 목록에서 상황에 맞게 고르기).',
      '기록이 거의 없으면 액션 5·7을 바탕으로 기록을 시작하는 방법을 알려 줘. 마크다운 기호(#, *)는 쓰지 마.',
      JSON.stringify(r.ctx || {}).slice(0, 12000)
    ].join('\n');
    return { ok: true, text: gemini_(key, props, [{ text: prompt }], false) };
  }
  return { ok: false, error: 'mode' };
}

// 서울대생 100인의 시크릿 다이어리: 다이어리 액션 리스트(3단계 15개)와 스스로 묻는 질문
const DIARY_ = [
  '코칭할 때 참고할 "서울대생 다이어리 액션 리스트"(서울대생 100명의 다이어리에서 뽑은 공통 습관):',
  '1단계 목표 설정과 동기부여: 1 열정과 설렘을 주는 장기 목표 세우기 / 2 성취감을 느낄 수 있는 단기 목표 세우기 / 3 명언과 자기 격려로 마인드 컨트롤 / 4 놀고 싶은 유혹은 위시 리스트로 적어 두고 이겨내기',
  '2단계 계획과 성취도 측정: 5 변명할 수 없도록 학습량은 숫자로 계획 / 6 촘촘한 시간 계획으로 시간 낭비 줄이기 / 7 매일 일관된 목표 항목 만들기 / 8 실행 여부를 표시하고 못 한 것은 만회 계획 세우기 / 9 목표 성취도를 세분화해 기록(예: O, △, X 또는 %) / 10 순수 공부 시간을 측정하고 통계 내기',
  '3단계 자기 분석과 학습 전략: 11 정말 최선을 다했는지 스스로 묻기 / 12 문제점과 약점을 발견하는 질문 / 13 잘한 점과 강점을 발견하는 질문 / 14 헷갈리는 내용과 질문은 수시로 메모 / 15 과목별 약점을 보완하는 구체적 학습 전략',
  '스스로 묻는 질문 예: 어제보다 나아졌나? 오늘 정말 최선을 다했나? 이대로 하면 장기 목표에 닿을 수 있나? 성적을 가로막는 가장 큰 문제는? 집중이 떨어지는 이유는? 오늘 가장 잘한 점은? 새로 시도해서 좋았던 것은?'
].join('\n');

const MODELS_ = ['gemini-flash-latest', 'gemini-2.5-flash', 'gemini-flash-lite-latest', 'gemini-2.5-flash-lite'];

// 사용자가 몰려 503/429가 나면 잠깐 쉬고 다른 모델로 다시 시도 (최대 약 45초)
function gemini_(key, props, parts, wantJson) {
  const first = props.getProperty('GEMINI_MODEL');
  const list = (first ? [first] : []).concat(MODELS_.filter(m => m !== first));
  const t0 = Date.now();
  let last = '';
  for (let i = 0; i < list.length * 2 && Date.now() - t0 < 45000; i++) {
    const model = list[i % list.length];
    const res = UrlFetchApp.fetch('https://generativelanguage.googleapis.com/v1beta/models/' + model + ':generateContent', {
      method: 'post', contentType: 'application/json', muteHttpExceptions: true,
      headers: { 'x-goog-api-key': key },
      payload: JSON.stringify({
        contents: [{ role: 'user', parts: parts }],
        generationConfig: Object.assign({ temperature: 0.3 }, wantJson ? { responseMimeType: 'application/json' } : {})
      })
    });
    const code = res.getResponseCode();
    if (code === 200) {
      const j = JSON.parse(res.getContentText());
      return (j.candidates && j.candidates[0] && j.candidates[0].content && j.candidates[0].content.parts.map(p => p.text || '').join('')) || '';
    }
    last = 'AI ' + code + ' (' + model + '): ' + res.getContentText().slice(0, 160);
    if (code === 400 || code === 401 || code === 403) break;   // 키 문제는 다시 해도 같음
    Utilities.sleep(800 + i * 700);
  }
  throw new Error(last || 'AI timeout');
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
  const have = sh.getLastColumn();
  if (have < HEAD.length) {                          // 예전 시트에 새 열 이름 붙이기
    sh.getRange(1, have + 1, 1, HEAD.length - have).setValues([HEAD.slice(have)])
      .setFontWeight('bold').setBackground('#1d3c5a').setFontColor('#ffffff');
  }
  return sh;
}

function findRow_(sh, col1, val1, col2, val2) {
  const n = sh.getLastRow();
  if (n < 2) return 0;
  const vals = sh.getRange(2, 1, n - 1, HEAD.length).getDisplayValues();   // 날짜로 바뀐 반('1-1')도 보이는 그대로 비교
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
