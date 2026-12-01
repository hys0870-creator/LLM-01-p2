// 영업 오토시트 — 한 파일 버전 (apps-script/ 폴더의 .gs 파일을 합친 것)

// ===== 공통.gs =====
/**
 * 영업 오토시트 — 공통 함수
 * 구글 시트 하나로 신규 발굴 메일, 견적서, 거래명세서, 세금계산서 자료, 미수금 리마인드를 처리합니다.
 */

const TAB = {
  설정: '설정',
  리드: '리드',
  거래처: '거래처',
  품목: '품목',
  견적: '견적',
  납품: '납품',
  세금계산서: '세금계산서자료',
  수금: '수금',
  로그: '작업로그',
};

const TZ = 'Asia/Seoul';

function ss_() {
  const active = SpreadsheetApp.getActive();
  if (active) return active;
  const id = PropertiesService.getScriptProperties().getProperty('SSID');
  return SpreadsheetApp.openById(id);
}

function sheet_(name) {
  const s = ss_().getSheetByName(name);
  if (!s) throw new Error(`'${name}' 탭이 없습니다. 메뉴에서 [처음 설치]를 먼저 실행하세요.`);
  return s;
}

/** 설정 탭(A열 항목, B열 값)을 객체로 읽습니다. */
function settings_() {
  const values = sheet_(TAB.설정).getDataRange().getValues();
  const out = {};
  values.slice(1).forEach(r => { if (r[0]) out[String(r[0]).trim()] = r[1]; });
  return out;
}

function setSetting_(key, value) {
  const s = sheet_(TAB.설정);
  const keys = s.getRange(1, 1, s.getLastRow(), 1).getValues().map(r => String(r[0]).trim());
  const i = keys.indexOf(key);
  if (i >= 0) s.getRange(i + 1, 2).setValue(value);
  else s.appendRow([key, value]);
}

/** 탭을 머리글 기준 표로 읽습니다. row 는 실제 시트 행 번호입니다. */
function table_(name) {
  const s = sheet_(name);
  const values = s.getDataRange().getValues();
  const header = values[0].map(h => String(h).trim());
  const rows = values.slice(1)
    .map((r, i) => ({ row: i + 2, d: Object.fromEntries(header.map((h, j) => [h, r[j]])) }))
    .filter(x => Object.values(x.d).some(v => v !== '' && v !== null));
  return { sheet: s, header, rows };
}

function set_(t, row, col, value) {
  const c = t.header.indexOf(col);
  if (c < 0) throw new Error(`'${t.sheet.getName()}' 탭에 '${col}' 열이 없습니다.`);
  t.sheet.getRange(row, c + 1).setValue(value);
}

function mapBy_(name, key) {
  const m = {};
  table_(name).rows.forEach(x => { if (x.d[key] !== '') m[String(x.d[key]).trim()] = x.d; });
  return m;
}

function groupBy_(rows, fn) {
  const g = {};
  rows.forEach(x => { const k = fn(x); (g[k] = g[k] || []).push(x); });
  return g;
}

/** 작업 기록: 걸린 시간과 수작업 추정 시간을 같이 남겨 전후 비교에 씁니다. */
function log_(작업, 작업코드, 건수, startMs, 메모) {
  const S = settings_();
  const perItem = Number(S['수작업_' + 작업코드 + '_분']) || 0;
  const 소요초 = Math.round((Date.now() - startMs) / 100) / 10;
  sheet_(TAB.로그).appendRow([new Date(), 작업, 작업코드, 건수, 소요초, perItem * 건수, 메모 || '']);
  return { 소요초, 수작업분: perItem * 건수 };
}

function fill_(template, data) {
  return String(template || '').replace(/\{([^}]+)\}/g, (m, k) =>
    data[k] !== undefined && data[k] !== '' ? data[k] : m);
}

function ymd_(d) {
  return Utilities.formatDate(d instanceof Date ? d : new Date(d), TZ, 'yyyy-MM-dd');
}

function won_(n) {
  return String(Math.round(Number(n) || 0)).replace(/\B(?=(\d{3})+(?!\d))/g, ',');
}

function today_() {
  const d = new Date();
  return new Date(d.getFullYear(), d.getMonth(), d.getDate());
}

function confirm_(msg) {
  try {
    const ui = SpreadsheetApp.getUi();
    return ui.alert('영업 오토시트', msg, ui.ButtonSet.YES_NO) === ui.Button.YES;
  } catch (e) {
    return true; // 화면이 없는 실행(트리거·연동)에서는 확인 없이 진행
  }
}

function notify_(msg) {
  try { ss_().toast(msg, '영업 오토시트', 6); } catch (e) { /* 화면 없음 */ }
  return msg;
}

/** 문서 보관 폴더. 설정에 없으면 만들고 저장합니다. */
function folder_() {
  const S = settings_();
  if (S.문서폴더ID) {
    try { return DriveApp.getFolderById(S.문서폴더ID); } catch (e) { /* 지워졌으면 새로 만듦 */ }
  }
  const f = DriveApp.createFolder('영업오토시트_문서');
  setSetting_('문서폴더ID', f.getId());
  return f;
}

/**
 * 메일 보내기. 항상 초안을 먼저 만들고, 방식이 '즉시'면 바로 보냅니다.
 * 반환값의 threadId 로 나중에 회신 여부를 확인합니다.
 */
function mail_(to, subject, body, attachments, mode) {
  const S = settings_();
  const full = body + '\n\n' + (S.서명 || '');
  const draft = GmailApp.createDraft(to, subject, full, {
    attachments: attachments || [],
    name: S.보내는사람 || undefined,
  });
  if (mode === '즉시') {
    const m = draft.send();
    return { threadId: m.getThread().getId(), sent: true };
  }
  return { threadId: draft.getMessage().getThread().getId(), sent: false };
}

// ===== 메뉴.gs =====
/** 시트를 열면 상단에 메뉴가 생깁니다. */
function onOpen() {
  SpreadsheetApp.getUi()
    .createMenu('영업 오토시트')
    .addItem('작업 패널 열기', 'openPanel')
    .addSeparator()
    .addSubMenu(SpreadsheetApp.getUi().createMenu('신규 발굴')
      .addItem('메일 초안 채우기', 'draftLeadMails')
      .addItem('승인된 메일 보내기', 'sendApprovedLeads')
      .addItem('회신 확인', 'checkReplies'))
    .addSubMenu(SpreadsheetApp.getUi().createMenu('거래처 서류')
      .addItem('견적서 만들기', 'makeQuotes')
      .addItem('월 거래명세서 만들기', 'makeMonthlyStatementsPrompt')
      .addItem('홈택스 업로드 파일 만들기', 'makeHometaxFile'))
    .addSubMenu(SpreadsheetApp.getUi().createMenu('수금')
      .addItem('미수금 확인·리마인드 초안', 'remindOverdue'))
    .addSeparator()
    .addItem('오늘 작업 요약', 'showTodaySummary')
    .addItem('처음 설치 (탭·샘플 데이터 만들기)', 'setup')
    .addToUi();
}

function openPanel() {
  const html = HtmlService.createHtmlOutputFromFile('패널').setTitle('영업 오토시트');
  SpreadsheetApp.getUi().showSidebar(html);
}

/** 패널 버튼이 부르는 함수. 결과 문장을 돌려줍니다. */
function runFromPanel(fnName, arg) {
  const allowed = {
    draftLeadMails, sendApprovedLeads, checkReplies,
    makeQuotes, makeMonthlyStatements, makeHometaxFile,
    remindOverdue, todaySummary,
  };
  if (!allowed[fnName]) throw new Error('알 수 없는 작업: ' + fnName);
  return allowed[fnName](arg);
}

function makeMonthlyStatementsPrompt() {
  const ui = SpreadsheetApp.getUi();
  const last = new Date(); last.setDate(0);
  const def = Utilities.formatDate(last, TZ, 'yyyy-MM');
  const r = ui.prompt('월 거래명세서', `몇 월 납품분을 만들까요? (예: ${def})`, ui.ButtonSet.OK_CANCEL);
  if (r.getSelectedButton() !== ui.Button.OK) return;
  makeMonthlyStatements(r.getResponseText().trim() || def);
}

function showTodaySummary() {
  SpreadsheetApp.getUi().alert('오늘 작업 요약', todaySummary(), SpreadsheetApp.getUi().ButtonSet.OK);
}

/** 오늘 작업로그를 모아 '자동 처리 시간 vs 수작업 추정 시간'을 보여 줍니다. */
function todaySummary() {
  const t = table_(TAB.로그);
  const today = ymd_(new Date());
  const rows = t.rows.filter(x => x.d['일시'] && ymd_(x.d['일시']) === today);
  if (!rows.length) return '오늘 실행한 작업이 아직 없어요.';
  const by = groupBy_(rows, x => x.d['작업']);
  let sec = 0, manual = 0;
  const lines = Object.keys(by).map(k => {
    const n = by[k].reduce((a, x) => a + Number(x.d['건수'] || 0), 0);
    const s = by[k].reduce((a, x) => a + Number(x.d['소요초'] || 0), 0);
    const m = by[k].reduce((a, x) => a + Number(x.d['수작업추정분'] || 0), 0);
    sec += s; manual += m;
    return `· ${k}: ${n}건, ${s.toFixed(1)}초`;
  });
  return lines.join('\n') +
    `\n\n자동 처리 합계: ${(sec / 60).toFixed(1)}분` +
    (manual ? `\n수작업이었다면(추정): 약 ${manual}분` : '');
}

// ===== 설치.gs =====
/**
 * 처음 설치: 빈 구글 시트에 탭, 머리글, 설정, 샘플 데이터를 만듭니다.
 * 샘플 거래처·리드의 이메일은 '지금 로그인한 내 주소'로 넣어서, 시연 메일이 나에게만 갑니다.
 */

const HEADERS = {
  [TAB.리드]: ['수집일', '회사', '업종', '웹사이트', '담당이메일', '시그널', '출처', '메일제목', '메일본문', '상태', '발송일', '스레드ID', '회신일', '메모'],
  [TAB.거래처]: ['거래처코드', '상호', '사업자번호', '대표자', '주소', '업태', '종목', '담당자', '이메일', '결제기한일'],
  [TAB.품목]: ['품목코드', '품명', '규격', '단위', '단가'],
  [TAB.견적]: ['견적번호', '견적일', '거래처코드', '품목코드', '수량', '단가', '공급가액', '세액', '합계', '유효기간', '상태', 'PDF'],
  [TAB.납품]: ['납품일', '거래처코드', '품목코드', '수량', '단가', '공급가액', '세액', '합계', '명세서번호', '비고'],
  [TAB.세금계산서]: ['작성일자', '공급받는자등록번호', '상호', '대표자', '사업장주소', '업태', '종목', '이메일', '품목', '공급가액', '세액', '비고', '명세서번호', '상태'],
  [TAB.수금]: ['명세서번호', '거래처코드', '거래처', '청구금액', '청구일', '결제예정일', '입금일', '입금액', '상태', '리마인드일', '명세서PDF'],
  [TAB.로그]: ['일시', '작업', '작업코드', '건수', '소요초', '수작업추정분', '메모'],
};

function setup() {
  const book = SpreadsheetApp.getActive();
  const exists = Object.values(TAB).filter(n => book.getSheetByName(n));
  if (exists.length && !confirm_(`이미 있는 탭(${exists.join(', ')})을 지우고 샘플로 다시 만들까요?`)) return;

  PropertiesService.getScriptProperties().setProperty('SSID', book.getId());
  const me = Session.getActiveUser().getEmail() || Session.getEffectiveUser().getEmail();

  const tmp = book.insertSheet('_설치중');
  exists.forEach(n => book.deleteSheet(book.getSheetByName(n)));
  book.getSheets().filter(s => s.getName() !== '_설치중' && s.getLastRow() === 0).forEach(s => book.deleteSheet(s));

  buildSettings_(book, me);
  Object.keys(HEADERS).forEach(name => {
    const s = book.insertSheet(name);
    const h = HEADERS[name];
    s.getRange(1, 1, 1, h.length).setValues([h]).setFontWeight('bold').setBackground('#1f4fd1').setFontColor('#ffffff');
    s.setFrozenRows(1);
  });
  book.deleteSheet(tmp);

  fillSamples_(book, me);
  formatTabs_(book);
  book.setActiveSheet(book.getSheetByName(TAB.리드));
  notify_('설치를 마쳤어요. 메뉴 [영업 오토시트 > 작업 패널 열기]로 시작하세요.');
  openPanel();
}

function buildSettings_(book, me) {
  const s = book.insertSheet(TAB.설정, 0);
  const rows = [
    ['항목', '값', '설명'],
    ['상호', '(가상) 한결산업', '우리 회사 이름 — 문서의 공급자란에 들어갑니다'],
    ['사업자번호', '000-00-00000', '시연용 가짜 번호'],
    ['대표자', '홍길동', ''],
    ['주소', '경기도 시흥시 (가상 주소)', ''],
    ['연락처', '031-000-0000', ''],
    ['보내는사람', '한결산업 영업팀', '메일의 보낸 사람 이름'],
    ['서명', '한결산업 영업팀\n031-000-0000', '모든 메일 끝에 붙습니다'],
    ['발송방식', '초안', '초안: Gmail 임시보관함에만 만듦 / 즉시: 바로 보냄 (견적·명세서 메일)'],
    ['광고표기', 'Y', 'Y면 콜드메일 제목 앞에 (광고)를 붙입니다'],
    ['수신거부문구', '더 이상 이런 메일을 원하지 않으시면 "수신거부"라고 회신해 주세요.', '콜드메일 끝에 붙습니다'],
    ['후속기준일', 3, '보낸 뒤 며칠 무응답이면 후속대상으로 표시할지'],
    ['리마인드간격일', 7, '같은 미수 건에 리마인드를 다시 만들 간격'],
    ['콜드메일_제목', '{회사} 담당자님께, {내회사}입니다', '{회사} {업종} {시그널} {내회사} {내이름} 을 쓸 수 있어요'],
    ['콜드메일_본문', '안녕하세요, {내회사} 영업팀입니다.\n\n{시그널} 소식을 보고 연락드렸습니다.\n저희는 공장·물류 현장의 소모품을 정기 납품하고 있어 {회사}의 운영 부담을 덜어 드릴 수 있을 것 같습니다.\n간단한 단가표를 보내드려도 될까요?', '어사이드가 맞춤 본문을 채운 리드는 이 템플릿을 쓰지 않아요'],
    ['견적메일_제목', '[{내회사}] {거래처} 견적서 송부 ({견적번호})', ''],
    ['견적메일_본문', '{담당자}님 안녕하세요.\n요청하신 견적서를 첨부드립니다. 합계 금액은 {합계}원(부가세 포함)입니다.\n검토 후 궁금하신 점 말씀 부탁드립니다.', ''],
    ['견적_비고', '납기: 발주 후 5영업일 / 배송비 포함', ''],
    ['명세서메일_제목', '[{내회사}] {월} 거래명세서 송부', ''],
    ['명세서메일_본문', '{담당자}님 안녕하세요.\n{월} 납품분 거래명세서를 첨부드립니다. 합계 {합계}원입니다.\n세금계산서는 홈택스로 별도 발행됩니다.', ''],
    ['명세서_비고', '입금 계좌: (가상) 00은행 000-000000-00', ''],
    ['리마인드_제목', '[{내회사}] 결제 일정 확인 부탁드립니다 ({명세서번호})', ''],
    ['리마인드_본문', '{담당자}님 안녕하세요.\n{명세서번호} 건({금액}원)의 결제 예정일이 {결제예정일}이었는데, 아직 입금 확인이 되지 않아 연락드립니다.\n혹시 이미 처리하셨다면 이 메일은 넘겨 주세요. 확인 부탁드립니다.', '항상 초안으로만 만들어요'],
    ['수작업_리드수집_분', 15, '아래는 수작업일 때 1건당 걸리는 시간(분) 추정치 — 전후 비교용. 직접 재서 고치세요'],
    ['수작업_콜드메일_분', 10, ''],
    ['수작업_발송_분', 2, ''],
    ['수작업_회신확인_분', 1, ''],
    ['수작업_견적서_분', 15, ''],
    ['수작업_명세서_분', 12, ''],
    ['수작업_세금계산서_분', 3, ''],
    ['수작업_리마인드_분', 5, ''],
    ['문서폴더ID', '', '비워 두면 처음 문서를 만들 때 자동으로 생겨요'],
    ['연동토큰', Utilities.getUuid(), '어사이드 연동용 비밀값 — 공유하지 마세요'],
  ];
  s.getRange(1, 1, rows.length, 3).setValues(rows);
  s.getRange(1, 1, 1, 3).setFontWeight('bold').setBackground('#1f4fd1').setFontColor('#ffffff');
  s.setColumnWidth(1, 160); s.setColumnWidth(2, 420); s.setColumnWidth(3, 420);
  s.getRange(2, 2, rows.length - 1, 1).setWrap(true);
  s.getRange(2, 3, rows.length - 1, 1).setFontColor('#666666');
  s.setFrozenRows(1);
}

function fillSamples_(book, me) {
  const now = new Date();
  const lm = (d) => new Date(now.getFullYear(), now.getMonth() - 1, d);
  const daysAgo = (n) => { const d = today_(); d.setDate(d.getDate() - n); return d; };

  put_(book, TAB.거래처, [
    ['C001', '(샘플) 동방정밀', '000-00-00001', '김대표', '경기도 안산시 (가상)', '제조업', '금속가공', '박과장', me, 30],
    ['C002', '(샘플) 서해물류', '000-00-00002', '이대표', '인천광역시 (가상)', '운수업', '창고·물류', '최대리', me, 45],
    ['C003', '(샘플) 푸른식품', '000-00-00003', '정대표', '충청북도 음성군 (가상)', '제조업', '식품', '한주임', me, 30],
  ]);
  put_(book, TAB.품목, [
    ['P01', '산업용 장갑(코팅)', '10켤레/팩', '팩', 12000],
    ['P02', '절삭유 수용성', '18L', '통', 68000],
    ['P03', '스트레치 필름', '500mm×300m', '롤', 9500],
    ['P04', '방진 마스크 KF94', '50매/박스', '박스', 21000],
    ['P05', '케이블 타이', '300mm 1000개', '봉', 7800],
  ]);
  put_(book, TAB.견적, [
    ['Q-001', now, 'C001', 'P01', 40, '', '', '', '', '견적일로부터 30일', '', ''],
    ['Q-001', now, 'C001', 'P02', 10, '', '', '', '', '견적일로부터 30일', '', ''],
    ['Q-002', now, 'C003', 'P04', 30, '', '', '', '', '견적일로부터 14일', '', ''],
  ]);
  put_(book, TAB.납품, [
    [lm(3), 'C001', 'P01', 30, '', '', '', '', '', ''],
    [lm(10), 'C001', 'P02', 8, '', '', '', '', '', ''],
    [lm(17), 'C001', 'P05', 20, '', '', '', '', '', ''],
    [lm(5), 'C002', 'P03', 120, '', '', '', '', '', ''],
    [lm(19), 'C002', 'P03', 80, '', '', '', '', '', ''],
    [lm(12), 'C003', 'P04', 25, '', '', '', '', '', ''],
  ]);
  put_(book, TAB.수금, [
    ['TS-샘플-C002', 'C002', '(샘플) 서해물류', 1452000, daysAgo(60), daysAgo(15), '', '', '미수', '', ''],
    ['TS-샘플-C001', 'C001', '(샘플) 동방정밀', 880000, daysAgo(60), daysAgo(30), daysAgo(28), 880000, '미수', '', ''],
  ]);
  put_(book, TAB.리드, [
    [now, '(샘플) 가온전자', '전자부품 제조', 'https://example.com', me, '평택 2공장 증설 발표 (2026-10)', 'https://example.com/news/1', '', '', '수집됨', '', '', '', '템플릿으로 본문을 채우는 예시'],
    [now, '(샘플) 다온유통', '식자재 유통', 'https://example.com', me, '김해 물류센터 신규 개설 (2026-11)', 'https://example.com/news/2',
      '김해 물류센터 개설 축하드립니다 — 현장 소모품 정기 납품 제안',
      '안녕하세요, 한결산업 영업팀입니다.\n\n이번 달 김해 물류센터를 새로 여신다는 기사를 봤습니다.\n센터가 늘면 스트레치 필름·장갑 같은 소모품 발주가 센터별로 흩어지기 쉬운데, 저희는 월 1회 통합 납품과 센터별 명세서로 이 부분을 정리해 드리고 있습니다.\n물류센터 기준 단가표를 한 장 보내드려도 될까요?',
      '초안', '', '', '', '어사이드가 맞춤 본문까지 채운 예시'],
  ]);
}

function put_(book, name, rows) {
  if (!rows.length) return;
  book.getSheetByName(name).getRange(2, 1, rows.length, rows[0].length).setValues(rows);
}

function formatTabs_(book) {
  const listRule = (vals) => SpreadsheetApp.newDataValidation().requireValueInList(vals, true).setAllowInvalid(true).build();
  const lead = book.getSheetByName(TAB.리드);
  lead.getRange('J2:J1000').setDataValidation(listRule(['수집됨', '초안', '승인', '발송', '회신', '후속대상', '수신거부', '제외']));
  lead.setColumnWidth(9, 380); lead.getRange('I2:I1000').setWrap(true);
  lead.setColumnWidth(8, 260); lead.setColumnWidth(6, 220);

  const money = '#,##0';
  book.getSheetByName(TAB.품목).getRange('E2:E1000').setNumberFormat(money);
  book.getSheetByName(TAB.견적).getRange('F2:I1000').setNumberFormat(money);
  book.getSheetByName(TAB.납품).getRange('E2:H1000').setNumberFormat(money);
  book.getSheetByName(TAB.세금계산서).getRange('J2:K1000').setNumberFormat(money);
  book.getSheetByName(TAB.수금).getRange('D2:D1000').setNumberFormat(money);
  book.getSheetByName(TAB.수금).getRange('H2:H1000').setNumberFormat(money);

  const dateCols = { [TAB.리드]: ['A', 'K', 'M'], [TAB.견적]: ['B'], [TAB.납품]: ['A'], [TAB.세금계산서]: ['A'],
    [TAB.수금]: ['E', 'F', 'G', 'J'] };
  Object.keys(dateCols).forEach(n => dateCols[n].forEach(c =>
    book.getSheetByName(n).getRange(`${c}2:${c}1000`).setNumberFormat('yyyy-mm-dd')));
  book.getSheetByName(TAB.로그).getRange('A2:A1000').setNumberFormat('yyyy-mm-dd hh:mm:ss');

  Object.values(TAB).forEach(n => { const s = book.getSheetByName(n); if (n !== TAB.설정) s.autoResizeColumns(1, Math.min(s.getLastColumn(), 6)); });
}

// ===== 신규발굴.gs =====
/**
 * 신규 발굴: 리드 탭
 * 상태 흐름: 수집됨 → 초안 → (사람이) 승인 → 발송 → 회신 / 후속대상 / 수신거부 / 제외
 * 리드 수집과 맞춤 본문은 어사이드가 채우고(연동.gs), 발송·추적은 이 파일이 맡습니다.
 */

/** 본문이 비어 있는 '수집됨' 리드에 설정의 템플릿으로 제목·본문을 채웁니다. */
function draftLeadMails() {
  const start = Date.now();
  const S = settings_();
  const t = table_(TAB.리드);
  let n = 0;
  t.rows.filter(x => x.d['상태'] === '수집됨').forEach(x => {
    const data = Object.assign({}, x.d, { 내이름: S.보내는사람, 내회사: S.상호 });
    if (!x.d['메일제목']) set_(t, x.row, '메일제목', fill_(S.콜드메일_제목, data));
    if (!x.d['메일본문']) set_(t, x.row, '메일본문', fill_(S.콜드메일_본문, data));
    set_(t, x.row, '상태', '초안');
    n++;
  });
  log_('콜드메일 초안', '콜드메일', n, start);
  return notify_(n ? `${n}건의 초안을 채웠어요. 내용을 확인하고 상태를 '승인'으로 바꾸면 보낼 수 있어요.`
                   : `'수집됨' 상태인 리드가 없어요.`);
}

/** 상태가 '승인'인 리드만 보냅니다. 수신거부한 주소는 건너뜁니다. */
function sendApprovedLeads() {
  const start = Date.now();
  const S = settings_();
  const t = table_(TAB.리드);
  const blocked = new Set(t.rows.filter(x => x.d['상태'] === '수신거부')
    .map(x => String(x.d['담당이메일']).trim().toLowerCase()));
  const targets = t.rows.filter(x => x.d['상태'] === '승인' && x.d['담당이메일']);
  if (!targets.length) return notify_(`상태가 '승인'인 리드가 없어요.`);

  const quota = MailApp.getRemainingDailyQuota();
  if (targets.length > quota) return notify_(`오늘 보낼 수 있는 메일이 ${quota}건 남았어요. 승인 건수를 줄여 주세요.`);
  if (!confirm_(`${targets.length}건의 메일을 지금 보낼까요?`)) return notify_('발송을 취소했어요.');

  const prefix = String(S.광고표기).toUpperCase() === 'Y' ? '(광고) ' : '';
  let sent = 0, skipped = 0;
  targets.forEach(x => {
    const to = String(x.d['담당이메일']).trim();
    if (blocked.has(to.toLowerCase())) { set_(t, x.row, '상태', '제외'); skipped++; return; }
    const body = x.d['메일본문'] + '\n\n' + (S.수신거부문구 || '');
    const r = mail_(to, prefix + x.d['메일제목'], body, [], '즉시');
    set_(t, x.row, '상태', '발송');
    set_(t, x.row, '발송일', new Date());
    set_(t, x.row, '스레드ID', r.threadId);
    sent++;
  });
  const lg = log_('콜드메일 발송', '발송', sent, start, skipped ? `수신거부로 ${skipped}건 제외` : '');
  return notify_(`${sent}건 보냈어요 (${lg.소요초}초).` + (skipped ? ` 수신거부 ${skipped}건은 뺐어요.` : ''));
}

/** 보낸 메일의 스레드를 확인해 회신·수신거부·후속대상을 표시합니다. */
function checkReplies() {
  const start = Date.now();
  const S = settings_();
  const t = table_(TAB.리드);
  const followDays = Number(S.후속기준일) || 3;
  const today = today_();
  let replied = 0, optout = 0, follow = 0;

  t.rows.filter(x => ['발송', '후속대상'].includes(x.d['상태']) && x.d['스레드ID']).forEach(x => {
    let thread;
    try { thread = GmailApp.getThreadById(String(x.d['스레드ID'])); } catch (e) { return; }
    if (!thread) return;
    const later = thread.getMessages().slice(1).filter(m => !m.isDraft());
    if (later.length) {
      const text = later.map(m => m.getPlainBody()).join('\n');
      if (/수신\s*거부|unsubscribe/i.test(text)) {
        set_(t, x.row, '상태', '수신거부'); optout++;
      } else {
        set_(t, x.row, '상태', '회신'); replied++;
      }
      set_(t, x.row, '회신일', later[later.length - 1].getDate());
      return;
    }
    const sentAt = x.d['발송일'] ? new Date(x.d['발송일']) : null;
    if (sentAt && x.d['상태'] === '발송' && (today - sentAt) / 86400000 >= followDays) {
      set_(t, x.row, '상태', '후속대상');
      set_(t, x.row, '메모', `${followDays}일 무응답 — 후속 연락 필요`);
      follow++;
    }
  });
  log_('회신 확인', '회신확인', replied + optout + follow, start);
  return notify_(`회신 ${replied}건, 수신거부 ${optout}건, 후속 연락 필요 ${follow}건이에요.`);
}

// ===== 서류.gs =====
/**
 * 거래처 서류: 견적서, 월 거래명세서, 세금계산서 자료, 홈택스 업로드 파일
 * 문서는 임시 탭에 양식을 그린 뒤 PDF로 내보내고, 임시 탭은 지웁니다.
 */

/** 견적 탭에서 상태가 비어 있거나 '작성대기'인 견적번호마다 견적서 PDF를 만들고 메일을 준비합니다. */
function makeQuotes() {
  const start = Date.now();
  const S = settings_();
  const t = table_(TAB.견적);
  const clients = mapBy_(TAB.거래처, '거래처코드');
  const items = mapBy_(TAB.품목, '품목코드');
  const pending = t.rows.filter(x => x.d['견적번호'] && (!x.d['상태'] || x.d['상태'] === '작성대기'));
  if (!pending.length) return notify_(`새로 만들 견적이 없어요. 견적 탭에 행을 추가하고 상태를 비워 두세요.`);

  const groups = groupBy_(pending, x => String(x.d['견적번호']));
  const folder = folder_();
  const mode = S.발송방식 || '초안';
  let n = 0;

  Object.keys(groups).forEach(no => {
    const rows = groups[no];
    const c = clients[String(rows[0].d['거래처코드']).trim()];
    if (!c) { rows.forEach(x => set_(t, x.row, '상태', '오류: 거래처코드 없음')); return; }
    const lines = rows.map(x => line_(x, items, t));
    const date = rows[0].d['견적일'] ? ymd_(rows[0].d['견적일']) : ymd_(new Date());
    const valid = rows[0].d['유효기간'] || '견적일로부터 30일';
    const blob = renderDoc_({
      title: '견   적   서', docNo: no, date, buyer: c, seller: S, lines,
      notes: [`유효기간: ${valid}`, S.견적_비고 || ''],
    }, `견적서_${c['상호']}_${no}`);
    const file = folder.createFile(blob);
    const data = { 거래처: c['상호'], 담당자: c['담당자'], 견적번호: no, 합계: won_(sum_(lines, '합계')), 내회사: S.상호 };
    const r = mail_(c['이메일'], fill_(S.견적메일_제목, data), fill_(S.견적메일_본문, data), [blob], mode);
    rows.forEach(x => {
      set_(t, x.row, 'PDF', file.getUrl());
      set_(t, x.row, '상태', r.sent ? '발송' : '메일초안');
    });
    n++;
    Utilities.sleep(800); // PDF 내보내기 속도 제한 방지
  });

  const lg = log_('견적서 작성', '견적서', n, start);
  return notify_(`견적서 ${n}건을 만들었어요 (${lg.소요초}초). ` +
    (mode === '즉시' ? '메일도 보냈어요.' : 'Gmail 임시보관함에 메일 초안이 있어요.'));
}

/** 해당 월 납품분을 거래처별로 묶어 거래명세서를 만들고, 세금계산서 자료와 수금 행을 추가합니다. */
function makeMonthlyStatements(month) {
  const start = Date.now();
  if (!/^\d{4}-\d{2}$/.test(String(month || ''))) throw new Error('월은 2026-11 처럼 입력해 주세요.');
  const S = settings_();
  const t = table_(TAB.납품);
  const clients = mapBy_(TAB.거래처, '거래처코드');
  const items = mapBy_(TAB.품목, '품목코드');
  const rows = t.rows.filter(x => x.d['납품일'] && ymd_(x.d['납품일']).startsWith(month) && !x.d['명세서번호']);
  if (!rows.length) return notify_(`${month} 납품분 중 아직 명세서가 없는 건이 없어요.`);

  const [y, m] = month.split('-').map(Number);
  const lastDay = new Date(y, m, 0);
  const folder = folder_();
  const mode = S.발송방식 || '초안';
  const tax = sheet_(TAB.세금계산서);
  const ar = sheet_(TAB.수금);
  const groups = groupBy_(rows, x => String(x.d['거래처코드']).trim());
  let n = 0;

  Object.keys(groups).forEach(code => {
    const c = clients[code];
    const g = groups[code];
    if (!c) { g.forEach(x => set_(t, x.row, '비고', '오류: 거래처코드 없음')); return; }
    const lines = g.map(x => line_(x, items, t, ymd_(x.d['납품일']).slice(5)));
    const no = `TS-${month.replace('-', '')}-${code}`;
    const supply = sum_(lines, '공급가액'), vat = sum_(lines, '세액'), total = supply + vat;

    const blob = renderDoc_({
      title: '거 래 명 세 서', docNo: no, date: ymd_(lastDay), buyer: c, seller: S, lines,
      notes: [`${month} 납품분 (${lines.length}건)`, S.명세서_비고 || ''],
    }, `거래명세서_${c['상호']}_${month}`);
    const file = folder.createFile(blob);

    const data = { 거래처: c['상호'], 담당자: c['담당자'], 월: month, 합계: won_(total), 내회사: S.상호 };
    mail_(c['이메일'], fill_(S.명세서메일_제목, data), fill_(S.명세서메일_본문, data), [blob], mode);
    g.forEach(x => set_(t, x.row, '명세서번호', no));

    const first = lines[0]['품명'] + (lines.length > 1 ? ` 외 ${lines.length - 1}건` : '');
    tax.appendRow([lastDay, c['사업자번호'], c['상호'], c['대표자'], c['주소'], c['업태'], c['종목'],
      c['이메일'], first, supply, vat, `${month} 월합계`, no, '발행대기']);

    const due = new Date(lastDay); due.setDate(due.getDate() + (Number(c['결제기한일']) || 30));
    ar.appendRow([no, code, c['상호'], total, lastDay, due, '', '', '미수', '', file.getUrl()]);
    n++;
    Utilities.sleep(800);
  });

  const lg = log_('거래명세서 작성', '명세서', n, start, month);
  return notify_(`${month} 거래명세서 ${n}건을 만들었어요 (${lg.소요초}초). 세금계산서 자료와 수금 탭에도 추가했어요.`);
}

/** 세금계산서자료 탭의 '발행대기' 행을 엑셀 파일로 내보냅니다. 홈택스 일괄발급 업로드용입니다. */
function makeHometaxFile() {
  const start = Date.now();
  const t = table_(TAB.세금계산서);
  const rows = t.rows.filter(x => x.d['상태'] === '발행대기');
  if (!rows.length) return notify_(`'발행대기' 상태인 세금계산서 자료가 없어요.`);

  const cols = t.header.filter(h => !['명세서번호', '상태'].includes(h));
  const values = [cols].concat(rows.map(x => cols.map(h => h === '작성일자' ? ymd_(x.d[h]) : x.d[h])));
  const name = `홈택스_일괄발급_${Utilities.formatDate(new Date(), TZ, 'yyyyMMdd_HHmm')}`;
  const tmp = SpreadsheetApp.create(name);
  tmp.getSheets()[0].getRange(1, 1, values.length, cols.length).setValues(values);
  SpreadsheetApp.flush();

  const res = UrlFetchApp.fetch(`https://docs.google.com/spreadsheets/d/${tmp.getId()}/export?format=xlsx`,
    { headers: { Authorization: 'Bearer ' + ScriptApp.getOAuthToken() }, muteHttpExceptions: true });
  DriveApp.getFileById(tmp.getId()).setTrashed(true);
  if (res.getResponseCode() !== 200) throw new Error('엑셀 변환에 실패했어요: ' + res.getResponseCode());
  const file = folder_().createFile(res.getBlob().setName(name + '.xlsx'));
  rows.forEach(x => set_(t, x.row, '상태', '파일생성'));

  const lg = log_('홈택스 파일 생성', '세금계산서', rows.length, start);
  return notify_(`세금계산서 ${rows.length}건을 엑셀로 만들었어요 (${lg.소요초}초). 파일: ${file.getUrl()}`);
}

/* ---------- 내부 함수 ---------- */

/** 행 하나를 문서용 품목 줄로 바꾸고, 계산한 금액을 시트에도 적습니다. */
function line_(x, items, t, prefix) {
  const it = items[String(x.d['품목코드']).trim()] || {};
  const qty = Number(x.d['수량']) || 0;
  const price = Number(x.d['단가']) || Number(it['단가']) || 0;
  const supply = qty * price;
  const vat = Math.round(supply * 0.1);
  set_(t, x.row, '단가', price);
  set_(t, x.row, '공급가액', supply);
  set_(t, x.row, '세액', vat);
  set_(t, x.row, '합계', supply + vat);
  return {
    품명: (prefix ? prefix + ' ' : '') + (it['품명'] || x.d['품목코드']),
    규격: it['규격'] || '', 수량: qty, 단가: price, 공급가액: supply, 세액: vat, 합계: supply + vat,
  };
}

function sum_(lines, k) { return lines.reduce((a, l) => a + (Number(l[k]) || 0), 0); }

/** 임시 탭에 A4 문서 양식을 그려 PDF로 내보냅니다. */
function renderDoc_(o, fileName) {
  const book = ss_();
  const s = book.insertSheet('_문서_' + Date.now());
  try {
    s.setHiddenGridlines(true);
    [70, 190, 90, 60, 95, 105, 95].forEach((w, i) => s.setColumnWidth(i + 1, w));
    const B = (r) => r.setBorder(true, true, true, true, true, true, '#8a8f98', SpreadsheetApp.BorderStyle.SOLID);

    s.getRange('A1:G1').merge().setValue(o.title).setFontSize(20).setFontWeight('bold').setHorizontalAlignment('center');
    s.setRowHeight(1, 44);
    s.getRange('A2:G2').merge().setValue(`문서번호 ${o.docNo}    작성일 ${o.date}`)
      .setHorizontalAlignment('center').setFontColor('#555555');

    s.getRange('A4:C4').merge().setValue('공급받는자').setFontWeight('bold').setBackground('#eef1f6').setHorizontalAlignment('center');
    s.getRange('D4:G4').merge().setValue('공급자').setFontWeight('bold').setBackground('#eef1f6').setHorizontalAlignment('center');
    const buyer = [['상호', o.buyer['상호']], ['사업자번호', o.buyer['사업자번호']], ['대표자', o.buyer['대표자']],
      ['주소', o.buyer['주소']], ['담당자', o.buyer['담당자']]];
    const seller = [['상호', o.seller.상호], ['사업자번호', o.seller.사업자번호], ['대표자', o.seller.대표자],
      ['주소', o.seller.주소], ['연락처', o.seller.연락처]];
    buyer.forEach((b, i) => {
      const r = 5 + i;
      s.getRange(r, 1).setValue(b[0]).setBackground('#f6f7f9');
      s.getRange(r, 2, 1, 2).merge().setValue(b[1] || '');
      s.getRange(r, 4, 1, 2).merge().setValue(seller[i][0]).setBackground('#f6f7f9');
      s.getRange(r, 6, 1, 2).merge().setValue(seller[i][1] || '');
    });
    B(s.getRange('A4:G9'));

    const supply = sum_(o.lines, '공급가액'), vat = sum_(o.lines, '세액');
    s.getRange('A11:C11').merge().setValue('합계금액 (공급가액 + 세액)').setFontWeight('bold').setBackground('#eef1f6');
    s.getRange('D11:G11').merge().setValue(`₩ ${won_(supply + vat)}`).setFontSize(14).setFontWeight('bold').setHorizontalAlignment('right');
    B(s.getRange('A11:G11'));

    const head = ['No', '품명', '규격', '수량', '단가', '공급가액', '세액'];
    const body = o.lines.map((l, i) => [i + 1, l.품명, l.규격, l.수량, l.단가, l.공급가액, l.세액]);
    const top = 13;
    s.getRange(top, 1, 1, 7).setValues([head]).setFontWeight('bold').setBackground('#eef1f6').setHorizontalAlignment('center');
    s.getRange(top + 1, 1, body.length, 7).setValues(body);
    s.getRange(top + 1, 4, body.length, 4).setNumberFormat('#,##0');
    const tr = top + 1 + body.length;
    s.getRange(tr, 1, 1, 5).merge().setValue('합계').setFontWeight('bold').setHorizontalAlignment('center').setBackground('#f6f7f9');
    s.getRange(tr, 6, 1, 2).setValues([[supply, vat]]).setNumberFormat('#,##0').setFontWeight('bold');
    B(s.getRange(top, 1, body.length + 2, 7));

    const notes = (o.notes || []).filter(Boolean);
    notes.forEach((t, i) => s.getRange(tr + 2 + i, 1, 1, 7).merge().setValue('· ' + t).setFontColor('#444444'));
    s.getRange(tr + 3 + notes.length, 1, 1, 7).merge().setValue(`${o.seller.상호}  ${o.seller.연락처 || ''}`)
      .setHorizontalAlignment('right').setFontColor('#777777');

    SpreadsheetApp.flush();
    return exportPdf_(book.getId(), s.getSheetId(), fileName);
  } finally {
    book.deleteSheet(s);
  }
}

function exportPdf_(bookId, gid, fileName) {
  const url = `https://docs.google.com/spreadsheets/d/${bookId}/export?format=pdf&gid=${gid}` +
    '&size=A4&portrait=true&fitw=true&gridlines=false&printtitle=false&sheetnames=false&pagenum=UNDEFINED' +
    '&top_margin=0.6&bottom_margin=0.6&left_margin=0.5&right_margin=0.5';
  const opt = { headers: { Authorization: 'Bearer ' + ScriptApp.getOAuthToken() }, muteHttpExceptions: true };
  let res = UrlFetchApp.fetch(url, opt);
  if (res.getResponseCode() === 429) { Utilities.sleep(3000); res = UrlFetchApp.fetch(url, opt); }
  if (res.getResponseCode() !== 200) throw new Error('PDF 변환에 실패했어요: ' + res.getResponseCode());
  return res.getBlob().setName(fileName + '.pdf');
}

// ===== 수금.gs =====
/**
 * 수금: 결제예정일이 지난 미수 건을 찾아 정중한 리마인드 메일 '초안'을 만듭니다.
 * 돈 이야기는 민감하므로 설정과 상관없이 항상 초안으로만 만들고, 보내는 건 사람이 합니다.
 */
function remindOverdue() {
  const start = Date.now();
  const S = settings_();
  const t = table_(TAB.수금);
  const clients = mapBy_(TAB.거래처, '거래처코드');
  const today = today_();
  const gap = Number(S.리마인드간격일) || 7;
  let drafts = 0, paid = 0, overdue = 0;

  t.rows.forEach(x => {
    if (x.d['입금일']) {
      if (x.d['상태'] !== '완료') { set_(t, x.row, '상태', '완료'); paid++; }
      return;
    }
    if (!x.d['결제예정일']) return;
    const days = Math.floor((today - new Date(x.d['결제예정일'])) / 86400000);
    if (days <= 0) return;
    overdue++;
    set_(t, x.row, '상태', `연체 ${days}일`);
    const last = x.d['리마인드일'] ? new Date(x.d['리마인드일']) : null;
    if (last && (today - last) / 86400000 < gap) return;

    const c = clients[String(x.d['거래처코드']).trim()] || {};
    if (!c['이메일']) return;
    const data = {
      거래처: x.d['거래처'], 담당자: c['담당자'], 명세서번호: x.d['명세서번호'],
      금액: won_(x.d['청구금액']), 결제예정일: ymd_(x.d['결제예정일']), 내회사: S.상호,
    };
    mail_(c['이메일'], fill_(S.리마인드_제목, data), fill_(S.리마인드_본문, data), [], '초안');
    set_(t, x.row, '리마인드일', new Date());
    drafts++;
  });

  log_('미수금 리마인드', '리마인드', drafts, start);
  return notify_(`연체 ${overdue}건 중 ${drafts}건의 리마인드 초안을 Gmail 임시보관함에 만들었어요.` +
    (paid ? ` 입금 확인 ${paid}건은 '완료'로 바꿨어요.` : ''));
}

// ===== 연동.gs =====
/**
 * 어사이드 연동 입구
 * 어사이드(로그인된 브라우저 에이전트)가 웹에서 찾은 리드를 이 주소로 보내면 리드 탭에 쌓입니다.
 * 배포: Apps Script 편집기 > 배포 > 새 배포 > 웹 앱 (실행: 나, 액세스: 모든 사용자)
 * 보안: 설정 탭의 '연동토큰'이 맞는 요청만 받습니다. 토큰은 외부에 공유하지 마세요.
 *
 * 요청 예시 (POST, JSON):
 * { "token": "...", "action": "addLeads",
 *   "leads": [{ "회사": "", "업종": "", "웹사이트": "", "담당이메일": "", "시그널": "", "출처": "",
 *               "메일제목": "", "메일본문": "" }] }
 */
function doPost(e) {
  let body;
  try { body = JSON.parse(e.postData.contents); } catch (err) { return json_({ ok: false, error: 'JSON 형식이 아니에요.' }); }
  const S = settings_();
  if (!S.연동토큰 || body.token !== S.연동토큰) return json_({ ok: false, error: '토큰이 맞지 않아요.' });
  if (body.action === 'addLeads') return json_(Object.assign({ ok: true }, addLeads_(body.leads || [])));
  return json_({ ok: false, error: '알 수 없는 action 이에요.' });
}

function addLeads_(leads) {
  const start = Date.now();
  const t = table_(TAB.리드);
  const norm = v => String(v || '').replace(/\s|\(주\)|주식회사|㈜/g, '').toLowerCase();
  const seen = new Set();
  t.rows.forEach(x => { seen.add(norm(x.d['회사'])); if (x.d['담당이메일']) seen.add(norm(x.d['담당이메일'])); });

  let added = 0, dup = 0;
  leads.slice(0, 50).forEach(l => {
    if (!l['회사']) return;
    if (seen.has(norm(l['회사'])) || (l['담당이메일'] && seen.has(norm(l['담당이메일'])))) { dup++; return; }
    const row = t.header.map(h => {
      if (h === '상태') return '수집됨';
      if (h === '수집일') return new Date();
      return l[h] !== undefined ? String(l[h]).slice(0, 5000) : '';
    });
    t.sheet.appendRow(row);
    seen.add(norm(l['회사']));
    added++;
  });
  log_('리드 수집(어사이드)', '리드수집', added, start, dup ? `중복 ${dup}건 제외` : '');
  return { added, duplicates: dup };
}

function json_(o) {
  return ContentService.createTextOutput(JSON.stringify(o)).setMimeType(ContentService.MimeType.JSON);
}
