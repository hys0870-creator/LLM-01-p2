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
