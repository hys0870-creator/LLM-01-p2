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
