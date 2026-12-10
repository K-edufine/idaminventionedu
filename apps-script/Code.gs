/**
 * 이담초 발명교육센터 — 접수(문의·결석사유서), 답변, 페이지 내용 관리
 *
 * 이 스크립트는 '발명센터 접수' 구글 시트에 붙여서(확장 프로그램 > Apps Script) 씁니다.
 * 설치·업데이트 순서는 저장소의 README.md를 보세요.
 * 담당자가 바뀌면 시트의 '설정' 탭에서 메일 주소만 바꾸면 됩니다.
 */

const SHEET = { inquiry: '문의', absence: '결석사유서', notice: '공지', event: '일정', settings: '설정' };

// 열 순서는 바꾸지 말고, 새 열은 맨 뒤에만 추가합니다(기존 자료와 맞추기 위해).
const COLS = {
  inquiry: [
    ['id', '접수번호'], ['at', '접수시각'], ['status', '상태'],
    ['parentName', '보호자 성함'], ['phone', '전화번호'], ['cls', '관련 반'], ['message', '문의 내용'],
    ['memo', '담당자 메모'], ['doneAt', '처리 시각'], ['doneBy', '처리자'],
    ['email', '이메일'], ['answer', '답변'], ['answeredAt', '답변 시각'],
  ],
  absence: [
    ['id', '접수번호'], ['at', '접수시각'], ['status', '상태'],
    ['studentName', '학생 이름'], ['school', '소속 학교'], ['grade', '학년'], ['cls', '센터 반'],
    ['date', '결석 날짜'], ['reasonType', '사유 구분'], ['reason', '사유 내용'], ['fileUrl', '증빙자료'],
    ['parentName', '보호자 성함'], ['phone', '보호자 전화번호'],
    ['memo', '담당자 메모'], ['doneAt', '처리 시각'], ['doneBy', '처리자'],
  ],
  notice: [
    ['id', '번호'], ['date', '날짜'], ['pinned', '고정(Y)'], ['tag', '분류'], ['title', '제목'], ['body', '내용'],
  ],
  event: [
    ['id', '번호'], ['date', '날짜'], ['time', '시간'], ['title', '일정'], ['cls', '반'], ['type', '종류'],
    ['place', '장소'], ['note', '비고'], ['tbd', '날짜 미정(Y)'],
  ],
};

const SETTINGS = [
  ['알림 받을 메일', '@me', '새 접수가 오면 이 주소로 메일이 갑니다. 여러 명이면 쉼표(,)로 구분'],
  ['관리 화면 허용 계정', '@me', '담당자 화면을 열 수 있는 구글 계정. 여러 명이면 쉼표(,)로 구분'],
  ['관리 화면 주소', '', '담당자용 웹 앱 주소. 알림 메일에 링크로 들어갑니다'],
  ['증빙자료 폴더 ID', '@folder', '결석사유서 첨부파일이 저장되는 드라이브 폴더'],
  ['하루 최대 접수', 100, '장난 접수를 막기 위한 하루 최대 건수'],
  ['담당 교사 전화', '031-859-9758', '답변 메일에 들어갑니다'],
  ['알림 띠 문구', '', '페이지 맨 위 노란 띠. 비우면 GitHub 쪽 알림을 씁니다 (담당자 화면에서 수정)'],
  ['알림 띠 종료일', '', 'YYYY-MM-DD. 이 날이 지나면 띠가 사라집니다'],
  ['반 안내 문구', '', '반별 수업 위 안내 문장. 비우면 GitHub 쪽 문구를 씁니다'],
  ['초급반 요일', '', ''], ['초급반 시간', '', ''],
  ['중급반 요일', '', ''], ['중급반 시간', '', ''],
  ['고급반 요일', '', ''], ['고급반 시간', '', ''],
];
const PAGE_KEYS = ['알림 띠 문구', '알림 띠 종료일', '반 안내 문구', '초급반 요일', '초급반 시간', '중급반 요일', '중급반 시간', '고급반 요일', '고급반 시간'];

const REQUIRED = {
  inquiry: ['parentName', 'phone', 'cls', 'message'],
  absence: ['studentName', 'school', 'grade', 'cls', 'date', 'reasonType', 'reason', 'parentName', 'phone'],
};

const MAXLEN = 2000;
const MAX_FILE_BYTES = 5 * 1024 * 1024;
const STATUS_NEW = '접수';
const STATUS_DONE = '처리 완료';
const TZ = 'Asia/Seoul';
const now_ = (f = 'yyyy-MM-dd HH:mm') => Utilities.formatDate(new Date(), TZ, f);

/* ------------------------------------------------------------------ */
/* 설치·업데이트 때 실행: 없는 탭·열·설정만 채웁니다(기존 자료는 그대로).      */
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
    sh.getRange(2, 1, sh.getMaxRows() - 1, head.length).setNumberFormat('@');
  });

  let st = ss.getSheetByName(SHEET.settings);
  if (!st) {
    st = ss.insertSheet(SHEET.settings);
    st.getRange(1, 1, 1, 3).setValues([['항목', '값', '설명']]).setFontWeight('bold');
    st.setColumnWidth(1, 160); st.setColumnWidth(2, 320); st.setColumnWidth(3, 420);
  }
  st.getRange('B:B').setNumberFormat('@');
  const have = st.getLastRow() > 1 ? st.getRange(2, 1, st.getLastRow() - 1, 1).getValues().map(r => String(r[0]).trim()) : [];
  SETTINGS.forEach(([k, v, d]) => {
    if (have.includes(k)) return;
    if (v === '@me') v = me;
    if (v === '@folder') v = DriveApp.createFolder('발명센터 결석사유서 증빙자료').getId();
    st.appendRow([k, String(v), d]);
  });

  const sheet1 = ss.getSheetByName('시트1') || ss.getSheetByName('Sheet1');
  if (sheet1 && sheet1.getLastRow() === 0 && ss.getSheets().length > 1) ss.deleteSheet(sheet1);
  return '설정 완료';
}

function settingsMap_() {
  const st = SpreadsheetApp.getActive().getSheetByName(SHEET.settings);
  const rows = st.getLastRow() > 1 ? st.getRange(2, 1, st.getLastRow() - 1, 2).getDisplayValues() : [];
  const m = {};
  rows.forEach(r => { m[String(r[0]).trim()] = String(r[1]).trim(); });
  return m;
}
const setting_ = name => settingsMap_()[name] || '';
const list_ = s => s.split(',').map(x => x.trim().toLowerCase()).filter(Boolean);

function setSettings_(obj) {
  const st = SpreadsheetApp.getActive().getSheetByName(SHEET.settings);
  const keys = st.getRange(2, 1, st.getLastRow() - 1, 1).getValues().map(r => String(r[0]).trim());
  Object.keys(obj).forEach(k => {
    const i = keys.indexOf(k);
    if (i >= 0) st.getRange(i + 2, 2).setNumberFormat('@').setValue(clean_(obj[k]));
  });
}

/* ---------- 시트 읽기·쓰기 도우미 ---------- */
function sheet_(kind) { return SpreadsheetApp.getActive().getSheetByName(SHEET[kind]); }
function rows_(kind) {
  const sh = sheet_(kind), n = sh.getLastRow() - 1;
  if (n < 1) return [];
  const vals = sh.getRange(2, 1, n, COLS[kind].length).getDisplayValues();
  return vals.map((r, i) => Object.assign({ _row: i + 2 }, Object.fromEntries(COLS[kind].map((c, j) => [c[0], r[j]]))));
}
function append_(kind, data) {
  const sh = sheet_(kind), row = sh.getLastRow() + 1;
  sh.getRange(row, 1, 1, COLS[kind].length).setNumberFormat('@').setValues([COLS[kind].map(c => data[c[0]] == null ? '' : String(data[c[0]]))]);
}
function update_(kind, id, patch) {
  const hit = rows_(kind).find(r => r.id === String(id));
  if (!hit) throw new Error('항목을 찾을 수 없습니다.');
  const sh = sheet_(kind);
  Object.keys(patch).forEach(k => {
    const col = COLS[kind].findIndex(c => c[0] === k) + 1;
    if (col > 0) sh.getRange(hit._row, col).setNumberFormat('@').setValue(patch[k] == null ? '' : String(patch[k]));
  });
  return hit;
}
function newId_(kind, prefix) {
  const ids = new Set(rows_(kind).map(r => r.id));
  let id;
  do { id = prefix + now_('yyMMdd') + '-' + Math.floor(Math.random() * 9000 + 1000); } while (ids.has(id));
  return id;
}

function clean_(v) {
  let s = String(v == null ? '' : v).trim().slice(0, MAXLEN);
  if (/^[=+\-@]/.test(s)) s = "'" + s; // 시트 수식 실행 방지
  return s;
}
const json_ = o => ContentService.createTextOutput(JSON.stringify(o)).setMimeType(ContentService.MimeType.JSON);
const escape_ = s => String(s).replace(/[&<>"']/g, c => ({ '&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;', "'": '&#39;' }[c]));
const digits_ = s => String(s || '').replace(/[^0-9]/g, '');

/* ------------------------------------------------------------------ */
/* 공개 요청: 페이지 내용 읽기(GET ?api=content)                          */
/* ------------------------------------------------------------------ */
function publicContent_() {
  const cache = CacheService.getScriptCache();
  const hit = cache.get('content');
  if (hit) return JSON.parse(hit);
  const s = settingsMap_();
  const out = {
    alert: { text: s['알림 띠 문구'] || '', until: s['알림 띠 종료일'] || '' },
    classNotice: s['반 안내 문구'] || '',
    classes: {
      '초급': { day: s['초급반 요일'] || '', time: s['초급반 시간'] || '' },
      '중급': { day: s['중급반 요일'] || '', time: s['중급반 시간'] || '' },
      '고급': { day: s['고급반 요일'] || '', time: s['고급반 시간'] || '' },
    },
    notices: rows_('notice').filter(n => n.title).map(n => ({ id: n.id, date: n.date, pinned: n.pinned === 'Y', tag: n.tag, title: n.title, body: n.body })),
    events: rows_('event').filter(e => e.title && e.date).map(e => ({ date: e.date, time: e.time, title: e.title, cls: e.cls || '전체', type: e.type || '행사', place: e.place, note: e.note, tbd: e.tbd === 'Y' })),
  };
  cache.put('content', JSON.stringify(out), 60);
  return out;
}
const clearContentCache_ = () => CacheService.getScriptCache().remove('content');

/* ------------------------------------------------------------------ */
/* 공개 요청: 접수, 답변 확인 (POST)                                       */
/* ------------------------------------------------------------------ */
function doPost(e) {
  try {
    const body = JSON.parse(e.postData.contents);
    if (body.kind === 'lookup') return json_(lookup_(body));
    const kind = body.kind;
    if (kind !== 'inquiry' && kind !== 'absence') return json_({ ok: false, error: 'bad kind' });
    if (body.website) return json_({ ok: true, id: '' }); // 자동 등록 봇
    if (body.agree !== 'on') return json_({ ok: false, error: 'no consent' });
    if (kind === 'absence' && body.confirm !== 'on') return json_({ ok: false, error: 'no confirm' });

    const data = {};
    for (const key of REQUIRED[kind]) {
      const v = clean_(body[key]);
      if (!v) return json_({ ok: false, error: 'missing ' + key });
      data[key] = v;
    }
    if (kind === 'inquiry' && body.email) {
      const em = String(body.email).trim().slice(0, 100);
      if (/^[^\s@]+@[^\s@]+\.[^\s@]+$/.test(em)) data.email = em;
    }

    const lock = LockService.getScriptLock();
    lock.waitLock(20000);
    try {
      if (!underDailyLimit_()) return json_({ ok: false, error: 'limit' });
      data.id = newId_(kind, kind === 'inquiry' ? 'Q' : 'A');
      data.at = now_();
      data.status = STATUS_NEW;
      if (kind === 'absence' && body.file && body.file.data) data.fileUrl = saveFile_(body.file, data);
      append_(kind, data);
    } finally {
      lock.releaseLock();
    }
    try { notify_(kind, data); } catch (err) { console.error(err); }
    return json_({ ok: true, id: data.id });
  } catch (err) {
    console.error(err);
    return json_({ ok: false, error: 'server' });
  }
}

function lookup_(body) {
  const id = String(body.id || '').trim().toUpperCase();
  const p4 = digits_(body.phone4).slice(-4);
  if (!id || p4.length !== 4) return { ok: false, error: 'input' };
  const r = rows_('inquiry').find(x => x.id === id);
  if (!r || digits_(r.phone).slice(-4) !== p4) return { ok: false, error: 'notfound' };
  return { ok: true, id: r.id, at: r.at, message: r.message, answer: r.answer, answeredAt: r.answeredAt, status: r.status };
}

function underDailyLimit_() {
  const props = PropertiesService.getScriptProperties();
  const key = 'count-' + now_('yyyyMMdd');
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
  const folder = DriveApp.getFolderById(setting_('증빙자료 폴더 ID'));
  return folder.createFile(Utilities.newBlob(bytes, type, `${data.id}_${data.studentName}${ext}`)).getUrl();
}

function notify_(kind, d) {
  const s = settingsMap_();
  const to = s['알림 받을 메일'];
  if (!to) return;
  const title = kind === 'inquiry' ? '새 문의' : '새 결석사유서';
  const lines = kind === 'inquiry'
    ? [`보호자: ${d.parentName} (${d.phone})${d.email ? ' · ' + d.email : ''}`, `관련 반: ${d.cls}`, '', d.message]
    : [`학생: ${d.studentName} (${d.school} ${d.grade}학년, ${d.cls})`, `결석 날짜: ${d.date}`, `사유: ${d.reasonType} — ${d.reason}`,
       `증빙: ${d.fileUrl || '없음'}`, `보호자: ${d.parentName} (${d.phone})`];
  const admin = s['관리 화면 주소'];
  const text = [`[발명센터] ${title}가 접수되었습니다. (${d.id}, ${d.at})`, '', ...lines, '', admin ? `담당자 화면: ${admin}` : ''].join('\n');
  MailApp.sendEmail({ to, subject: `[발명센터] ${title} 접수 · ${kind === 'inquiry' ? d.cls : d.studentName}`, body: text, name: '발명센터 안내 페이지' });
}

/* ------------------------------------------------------------------ */
/* GET: 페이지 내용(?api=content) 또는 담당자 화면                         */
/* ------------------------------------------------------------------ */
function doGet(e) {
  if (e && e.parameter && e.parameter.api === 'content') {
    try { return json_(Object.assign({ ok: true }, publicContent_())); }
    catch (err) { console.error(err); return json_({ ok: false }); }
  }
  const email = currentUser_();
  if (!isAdmin_(email)) {
    return HtmlService.createHtmlOutput(
      '<meta name="viewport" content="width=device-width,initial-scale=1">' +
      '<div style="font-family:sans-serif;padding:32px;line-height:1.6">' +
      '<h2>담당자만 볼 수 있는 화면입니다</h2>' +
      '<p>학교 구글 계정으로 로그인한 상태에서 <b>담당자용 주소</b>로 열어 주세요.<br>' +
      '구글 계정이 여러 개 로그인돼 있으면 시크릿 창에서 학교 계정만 로그인해 열어 주세요.</p>' +
      (email ? `<p style="color:#888">현재 계정: ${escape_(email)} — 설정 탭의 '관리 화면 허용 계정'에 없습니다.</p>` : '') +
      '</div>').setTitle('발명센터 담당자');
  }
  return HtmlService.createTemplateFromFile('Admin').evaluate()
    .setTitle('발명센터 담당자')
    .addMetaTag('viewport', 'width=device-width, initial-scale=1');
}

function currentUser_() { return String(Session.getActiveUser().getEmail() || '').toLowerCase(); }
function isAdmin_(email) { return !!email && list_(setting_('관리 화면 허용 계정')).includes(email); }
function assertAdmin_() { if (!isAdmin_(currentUser_())) throw new Error('권한이 없습니다.'); }

/* ------------------------------------------------------------------ */
/* 담당자 화면이 부르는 함수                                               */
/* ------------------------------------------------------------------ */
function adminLoad() {
  assertAdmin_();
  const strip = r => { const o = Object.assign({}, r); delete o._row; return o; };
  const inquiry = rows_('inquiry').map(strip).reverse();
  const absence = rows_('absence').map(strip).reverse();
  const today = now_('yyyy-MM-dd');
  const s = settingsMap_();
  const page = {};
  PAGE_KEYS.forEach(k => { page[k] = s[k] || ''; });
  return {
    user: currentUser_(),
    counts: {
      inquiryOpen: inquiry.filter(r => r.status !== STATUS_DONE).length,
      absenceOpen: absence.filter(r => r.status !== STATUS_DONE).length,
      today: inquiry.concat(absence).filter(r => String(r.at).startsWith(today)).length,
    },
    inquiry, absence,
    notices: rows_('notice').map(strip).sort((a, b) => String(b.date).localeCompare(a.date)),
    events: rows_('event').map(strip).sort((a, b) => String(a.date).localeCompare(b.date)),
    page,
  };
}

/** 접수 건 처리 상태·메모 */
function adminUpdate(kind, id, done, memo) {
  assertAdmin_();
  if (kind !== 'inquiry' && kind !== 'absence') throw new Error('bad kind');
  update_(kind, id, {
    status: done ? STATUS_DONE : STATUS_NEW,
    memo: clean_(memo),
    doneAt: done ? now_() : '',
    doneBy: done ? currentUser_() : '',
  });
  return true;
}

/** 문의 답변 저장(+이메일이 있으면 발송) */
function adminAnswer(id, answer, done) {
  assertAdmin_();
  const a = clean_(answer);
  if (!a) throw new Error('답변을 입력해 주세요.');
  const r = update_('inquiry', id, { answer: a, answeredAt: now_() });
  if (done) update_('inquiry', id, { status: STATUS_DONE, doneAt: now_(), doneBy: currentUser_() });
  let mailed = false;
  if (r.email) {
    const phone = setting_('담당 교사 전화');
    MailApp.sendEmail({
      to: r.email,
      subject: '[이담초 발명교육센터] 문의하신 내용에 답변드립니다',
      name: '이담초 발명교육센터',
      body: [`${r.parentName}님, 안녕하세요. 이담초등학교 발명교육센터입니다.`, '', '■ 문의하신 내용', r.message, '', '■ 답변', a, '',
        `추가로 궁금하신 점은 ${phone ? '전화(' + phone + ') 또는 ' : ''}안내 페이지의 문의하기를 이용해 주세요.`, '', `접수번호: ${r.id}`, '', '※ 이 메일은 발신 전용입니다.'].join('\n'),
    });
    mailed = true;
  }
  return { mailed };
}

/** 공지 저장(새로 쓰기/고치기) */
function adminSaveNotice(n) {
  assertAdmin_();
  if (!n || !clean_(n.title)) throw new Error('제목을 입력해 주세요.');
  const data = { date: clean_(n.date) || now_('yyyy-MM-dd'), pinned: n.pinned ? 'Y' : '', tag: clean_(n.tag) || '안내', title: clean_(n.title), body: clean_(n.body) };
  if (n.id) update_('notice', n.id, data);
  else append_('notice', Object.assign({ id: newId_('notice', 'N') }, data));
  clearContentCache_();
  return true;
}
function adminDeleteNotice(id) { assertAdmin_(); deleteRow_('notice', id); clearContentCache_(); return true; }

/** 일정 저장 */
function adminSaveEvent(ev) {
  assertAdmin_();
  if (!ev || !clean_(ev.title) || !/^\d{4}-\d{2}-\d{2}$/.test(String(ev.date))) throw new Error('날짜와 일정 이름을 입력해 주세요.');
  const data = { date: ev.date, time: clean_(ev.time), title: clean_(ev.title), cls: clean_(ev.cls) || '전체', type: clean_(ev.type) || '행사', place: clean_(ev.place), note: clean_(ev.note), tbd: ev.tbd ? 'Y' : '' };
  if (ev.id) update_('event', ev.id, data);
  else append_('event', Object.assign({ id: newId_('event', 'E') }, data));
  clearContentCache_();
  return true;
}
function adminDeleteEvent(id) { assertAdmin_(); deleteRow_('event', id); clearContentCache_(); return true; }

/** 알림 띠·반 시간 저장 */
function adminSavePage(page) {
  assertAdmin_();
  const out = {};
  PAGE_KEYS.forEach(k => { if (page && k in page) out[k] = page[k]; });
  setSettings_(out);
  clearContentCache_();
  return true;
}

function deleteRow_(kind, id) {
  const hit = rows_(kind).find(r => r.id === String(id));
  if (!hit) throw new Error('항목을 찾을 수 없습니다.');
  sheet_(kind).deleteRow(hit._row);
}
