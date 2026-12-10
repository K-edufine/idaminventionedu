/**
 * 이담초 발명교육센터 — 문의·결석사유서 접수와 담당자 화면
 *
 * 이 스크립트는 '발명센터 접수' 구글 시트에 붙여서(확장 프로그램 > Apps Script) 씁니다.
 * 설치 순서는 저장소의 README.md를 보세요.
 * 담당자가 바뀌면 시트의 '설정' 탭에서 메일 주소만 바꾸면 됩니다.
 */

const SHEET = { inquiry: '문의', absence: '결석사유서', settings: '설정' };

const COLS = {
  inquiry: [
    ['id', '접수번호'], ['at', '접수시각'], ['status', '상태'],
    ['parentName', '보호자 성함'], ['phone', '전화번호'], ['cls', '관련 반'], ['message', '문의 내용'],
    ['memo', '담당자 메모'], ['doneAt', '처리 시각'], ['doneBy', '처리자'],
  ],
  absence: [
    ['id', '접수번호'], ['at', '접수시각'], ['status', '상태'],
    ['studentName', '학생 이름'], ['school', '소속 학교'], ['grade', '학년'], ['cls', '센터 반'],
    ['date', '결석 날짜'], ['reasonType', '사유 구분'], ['reason', '사유 내용'], ['fileUrl', '증빙자료'],
    ['parentName', '보호자 성함'], ['phone', '보호자 전화번호'],
    ['memo', '담당자 메모'], ['doneAt', '처리 시각'], ['doneBy', '처리자'],
  ],
};

const REQUIRED = {
  inquiry: ['parentName', 'phone', 'cls', 'message'],
  absence: ['studentName', 'school', 'grade', 'cls', 'date', 'reasonType', 'reason', 'parentName', 'phone'],
};

const MAXLEN = 1000;
const MAX_FILE_BYTES = 5 * 1024 * 1024;
const STATUS_NEW = '접수';
const STATUS_DONE = '처리 완료';

/* ------------------------------------------------------------------ */
/* 처음 한 번 실행: 탭과 설정을 만듭니다.                                   */
/* ------------------------------------------------------------------ */
function setup() {
  const ss = SpreadsheetApp.getActive();
  const me = Session.getEffectiveUser().getEmail();

  Object.keys(COLS).forEach(kind => {
    let sh = ss.getSheetByName(SHEET[kind]);
    if (!sh) sh = ss.insertSheet(SHEET[kind]);
    const head = COLS[kind].map(c => c[1]);
    sh.getRange(1, 1, 1, head.length).setValues([head]).setFontWeight('bold').setBackground('#16306f').setFontColor('#ffffff');
    sh.setFrozenRows(1);
  });

  let st = ss.getSheetByName(SHEET.settings);
  if (!st) st = ss.insertSheet(SHEET.settings);
  if (st.getLastRow() < 2) {
    const folder = DriveApp.createFolder('발명센터 결석사유서 증빙자료');
    st.getRange(1, 1, 7, 3).setValues([
      ['항목', '값', '설명'],
      ['알림 받을 메일', me, '새 접수가 오면 이 주소로 메일이 갑니다. 여러 명이면 쉼표(,)로 구분'],
      ['관리 화면 허용 계정', me, '담당자 화면을 열 수 있는 구글 계정. 여러 명이면 쉼표(,)로 구분'],
      ['관리 화면 주소', '', '담당자용 웹 앱 주소(배포 후 붙여 넣기). 알림 메일에 링크로 들어갑니다'],
      ['증빙자료 폴더 ID', folder.getId(), '결석사유서 첨부파일이 저장되는 드라이브 폴더'],
      ['하루 최대 접수', 100, '장난 접수를 막기 위한 하루 최대 건수'],
      ['담당 교사 전화', '031-859-9758', '오류 안내에 쓰입니다'],
    ]);
    st.getRange(1, 1, 1, 3).setFontWeight('bold');
    st.setColumnWidth(1, 160); st.setColumnWidth(2, 320); st.setColumnWidth(3, 420);
  }
  const sheet1 = ss.getSheetByName('시트1') || ss.getSheetByName('Sheet1');
  if (sheet1 && ss.getSheets().length > 1 && sheet1.getLastRow() === 0) ss.deleteSheet(sheet1);
  return '설정 완료';
}

function setting_(name) {
  const st = SpreadsheetApp.getActive().getSheetByName(SHEET.settings);
  const rows = st.getRange(2, 1, Math.max(st.getLastRow() - 1, 1), 2).getValues();
  const hit = rows.find(r => String(r[0]).trim() === name);
  return hit ? String(hit[1]).trim() : '';
}
const list_ = s => s.split(',').map(x => x.trim().toLowerCase()).filter(Boolean);

/* ------------------------------------------------------------------ */
/* 접수 (웹페이지에서 보내는 요청)                                          */
/* ------------------------------------------------------------------ */
function doPost(e) {
  try {
    const body = JSON.parse(e.postData.contents);
    const kind = body.kind;
    if (!COLS[kind]) return json_({ ok: false, error: 'bad kind' });
    if (body.website) return json_({ ok: true }); // 자동 등록 봇
    if (body.agree !== 'on') return json_({ ok: false, error: 'no consent' });

    const data = {};
    for (const key of REQUIRED[kind]) {
      const v = clean_(body[key]);
      if (!v) return json_({ ok: false, error: 'missing ' + key });
      data[key] = v;
    }
    if (kind === 'absence' && body.confirm !== 'on') return json_({ ok: false, error: 'no confirm' });

    const lock = LockService.getScriptLock();
    lock.waitLock(20000);
    try {
      if (!underDailyLimit_()) return json_({ ok: false, error: 'limit' });
      const now = new Date();
      data.id = (kind === 'inquiry' ? 'Q' : 'A') + Utilities.formatDate(now, 'Asia/Seoul', 'yyMMdd-HHmmss') + '-' + Math.floor(Math.random() * 90 + 10);
      data.at = Utilities.formatDate(now, 'Asia/Seoul', 'yyyy-MM-dd HH:mm');
      data.status = STATUS_NEW;
      if (kind === 'absence' && body.file && body.file.data) data.fileUrl = saveFile_(body.file, data);

      const sh = SpreadsheetApp.getActive().getSheetByName(SHEET[kind]);
      const row = COLS[kind].map(c => data[c[0]] || '');
      sh.appendRow(row);
    } finally {
      lock.releaseLock();
    }
    notify_(kind, data);
    return json_({ ok: true, id: data.id });
  } catch (err) {
    console.error(err);
    return json_({ ok: false, error: 'server' });
  }
}

function clean_(v) {
  let s = String(v == null ? '' : v).trim().slice(0, MAXLEN);
  if (/^[=+\-@]/.test(s)) s = "'" + s; // 시트 수식 실행 방지
  return s;
}

function underDailyLimit_() {
  const props = PropertiesService.getScriptProperties();
  const key = 'count-' + Utilities.formatDate(new Date(), 'Asia/Seoul', 'yyyyMMdd');
  const n = Number(props.getProperty(key) || 0);
  const max = Number(setting_('하루 최대 접수') || 100);
  if (n >= max) return false;
  props.setProperty(key, String(n + 1));
  return true;
}

function saveFile_(file, data) {
  const type = String(file.type || '');
  if (!/^image\//.test(type) && type !== 'application/pdf') return '(허용되지 않는 파일 형식)';
  const bytes = Utilities.base64Decode(file.data);
  if (bytes.length > MAX_FILE_BYTES) return '(5MB 초과로 저장하지 않음)';
  const ext = (String(file.name || '').match(/\.[a-z0-9]{1,5}$/i) || [''])[0];
  const name = `${data.id}_${data.studentName}${ext}`;
  const folder = DriveApp.getFolderById(setting_('증빙자료 폴더 ID'));
  return folder.createFile(Utilities.newBlob(bytes, type, name)).getUrl();
}

function notify_(kind, d) {
  const to = setting_('알림 받을 메일');
  if (!to) return;
  const admin = setting_('관리 화면 주소');
  const title = kind === 'inquiry' ? '새 문의' : '새 결석사유서';
  const lines = kind === 'inquiry'
    ? [`보호자: ${d.parentName} (${d.phone})`, `관련 반: ${d.cls}`, '', d.message]
    : [`학생: ${d.studentName} (${d.school} ${d.grade}학년, ${d.cls})`, `결석 날짜: ${d.date}`, `사유: ${d.reasonType} — ${d.reason}`,
       `증빙: ${d.fileUrl || '없음'}`, `보호자: ${d.parentName} (${d.phone})`];
  const text = [`[발명센터] ${title}가 접수되었습니다. (${d.id}, ${d.at})`, '', ...lines, '', admin ? `담당자 화면: ${admin}` : ''].join('\n');
  MailApp.sendEmail({ to, subject: `[발명센터] ${title} 접수 · ${kind === 'inquiry' ? d.cls : d.studentName}`, body: text, name: '발명센터 안내 페이지' });
}

const json_ = o => ContentService.createTextOutput(JSON.stringify(o)).setMimeType(ContentService.MimeType.JSON);

/* ------------------------------------------------------------------ */
/* 담당자 화면                                                            */
/* ------------------------------------------------------------------ */
function doGet() {
  const email = currentUser_();
  if (!isAdmin_(email)) {
    return HtmlService.createHtmlOutput(
      '<meta name="viewport" content="width=device-width,initial-scale=1">' +
      '<div style="font-family:sans-serif;padding:32px;line-height:1.6">' +
      '<h2>담당자만 볼 수 있는 화면입니다</h2>' +
      '<p>학교 구글 계정으로 로그인한 상태에서 <b>담당자용 주소</b>로 열어 주세요.</p>' +
      (email ? `<p style="color:#888">현재 계정: ${escape_(email)} — 설정 탭의 '관리 화면 허용 계정'에 없습니다.</p>` : '') +
      '</div>').setTitle('발명센터 담당자');
  }
  return HtmlService.createTemplateFromFile('Admin').evaluate()
    .setTitle('발명센터 접수 관리')
    .addMetaTag('viewport', 'width=device-width, initial-scale=1');
}

function currentUser_() { return String(Session.getActiveUser().getEmail() || '').toLowerCase(); }
function isAdmin_(email) { return !!email && list_(setting_('관리 화면 허용 계정')).includes(email); }
function assertAdmin_() { if (!isAdmin_(currentUser_())) throw new Error('권한이 없습니다.'); }
const escape_ = s => String(s).replace(/[&<>"']/g, c => ({ '&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;', "'": '&#39;' }[c]));

/** 담당자 화면이 불러오는 목록 */
function adminList() {
  assertAdmin_();
  const ss = SpreadsheetApp.getActive();
  const out = { user: currentUser_() };
  Object.keys(COLS).forEach(kind => {
    const sh = ss.getSheetByName(SHEET[kind]);
    const n = sh.getLastRow() - 1;
    const values = n > 0 ? sh.getRange(2, 1, n, COLS[kind].length).getDisplayValues() : [];
    out[kind] = values.map(r => Object.fromEntries(COLS[kind].map((c, i) => [c[0], r[i]]))).reverse();
  });
  return out;
}

/** 처리 상태·메모 바꾸기 */
function adminUpdate(kind, id, done, memo) {
  assertAdmin_();
  if (!COLS[kind]) throw new Error('bad kind');
  const sh = SpreadsheetApp.getActive().getSheetByName(SHEET[kind]);
  const ids = sh.getRange(2, 1, Math.max(sh.getLastRow() - 1, 1), 1).getValues().map(r => String(r[0]));
  const idx = ids.indexOf(String(id));
  if (idx < 0) throw new Error('접수 건을 찾을 수 없습니다.');
  const row = idx + 2;
  const col = key => COLS[kind].findIndex(c => c[0] === key) + 1;
  sh.getRange(row, col('status')).setValue(done ? STATUS_DONE : STATUS_NEW);
  sh.getRange(row, col('memo')).setValue(clean_(memo));
  sh.getRange(row, col('doneAt')).setValue(done ? Utilities.formatDate(new Date(), 'Asia/Seoul', 'yyyy-MM-dd HH:mm') : '');
  sh.getRange(row, col('doneBy')).setValue(done ? currentUser_() : '');
  return true;
}
