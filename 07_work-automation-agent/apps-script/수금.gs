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
