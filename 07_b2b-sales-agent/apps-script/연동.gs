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
