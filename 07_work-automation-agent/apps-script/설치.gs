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
