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
