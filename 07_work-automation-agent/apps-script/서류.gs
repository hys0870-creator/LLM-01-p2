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
