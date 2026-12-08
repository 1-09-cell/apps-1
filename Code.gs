/**
 * 마음챙김 · 오늘의 기분 수집기 (Google Apps Script)
 *
 * 1) script.google.com 에서 새 프로젝트를 만들고 이 코드를 붙여넣기
 * 2) 위쪽 함수 선택에서 setup 을 고르고 ▶ 실행 → 권한 허용
 *    → 내 구글 드라이브에 '마음챙김' 스프레드시트가 자동 생성됩니다.
 * 3) 배포 → 새 배포 → 유형: 웹 앱
 *    - 실행 계정: 나
 *    - 액세스 권한: 모든 사용자
 *    → 생성된 웹 앱 URL을 index.html 의 SCRIPT_URL 에 붙여넣기
 */

const SPREADSHEET_NAME = '마음챙김';
const SHEET_NAME = '기분기록';
const HEADERS = ['제출 시각', '날짜', '학년', '반', '번호', '이름', '기분', '이유'];
const MOODS = ['행복해요', '편안해요', '그저 그래요', '피곤해요', '속상해요', '화나요'];
const MOOD_COLORS = {
  '행복해요': '#FFF6DD', '편안해요': '#E8F6EE', '그저 그래요': '#EAF1F9',
  '피곤해요': '#F3EEFA', '속상해요': '#E7F1FA', '화나요': '#FDECEA'
};

/** 처음 한 번 실행: 스프레드시트를 만들고 주소를 기록합니다. */
function setup() {
  const ss = getSpreadsheet_();
  Logger.log('스프레드시트 준비 완료: ' + ss.getUrl());
}

/** 학생 화면에서 보낸 데이터를 받아 저장합니다. */
function doPost(e) {
  const lock = LockService.getScriptLock();
  try {
    lock.waitLock(20000); // 여러 학생이 동시에 보내도 안전하게

    const d = JSON.parse(e.postData.contents);
    const grade = toInt_(d.grade), klass = toInt_(d.klass), number = toInt_(d.number);
    const name = clean_(d.name, 20);
    const mood = String(d.mood || '');
    const reason = clean_(d.reason, 300);

    if (!(grade >= 1 && grade <= 3)) throw new Error('학년이 올바르지 않아요');
    if (!(klass >= 1 && klass <= 7)) throw new Error('반이 올바르지 않아요');
    if (!(number >= 1 && number <= 32)) throw new Error('번호가 올바르지 않아요');
    if (!name) throw new Error('이름을 적어주세요');
    if (MOODS.indexOf(mood) === -1) throw new Error('기분을 골라주세요');
    if (!reason) throw new Error('이유를 적어주세요');

    const sheet = getSheet_();
    const now = new Date();
    const tz = Session.getScriptTimeZone() || 'Asia/Seoul';
    sheet.appendRow([
      Utilities.formatDate(now, tz, 'yyyy-MM-dd HH:mm:ss'),
      Utilities.formatDate(now, tz, 'yyyy-MM-dd'),
      grade, klass, number, name, mood, reason
    ]);
    const row = sheet.getLastRow();
    sheet.getRange(row, 1, 1, HEADERS.length).setBackground(MOOD_COLORS[mood] || null);

    return json_({ ok: true });
  } catch (err) {
    return json_({ ok: false, error: String(err.message || err) });
  } finally {
    try { lock.releaseLock(); } catch (e) {}
  }
}

/** 웹 앱 주소를 브라우저로 열었을 때 동작 확인용 */
function doGet() {
  return json_({ ok: true, message: '마음챙김 수집기가 작동 중이에요 🌱' });
}

/* ---------- 내부 함수 ---------- */

function getSpreadsheet_() {
  const props = PropertiesService.getScriptProperties();
  const id = props.getProperty('SPREADSHEET_ID');
  if (id) {
    try { return SpreadsheetApp.openById(id); } catch (e) { /* 삭제된 경우 새로 만듦 */ }
  }
  const ss = SpreadsheetApp.create(SPREADSHEET_NAME);
  ss.setSpreadsheetTimeZone('Asia/Seoul');
  const sheet = ss.getSheets()[0];
  sheet.setName(SHEET_NAME);
  initSheet_(sheet);
  props.setProperty('SPREADSHEET_ID', ss.getId());
  return ss;
}

function getSheet_() {
  const ss = getSpreadsheet_();
  let sheet = ss.getSheetByName(SHEET_NAME);
  if (!sheet) { sheet = ss.insertSheet(SHEET_NAME); initSheet_(sheet); }
  return sheet;
}

function initSheet_(sheet) {
  sheet.getRange(1, 1, 1, HEADERS.length)
    .setValues([HEADERS])
    .setFontWeight('bold')
    .setBackground('#F08A5D')
    .setFontColor('#FFFFFF')
    .setHorizontalAlignment('center');
  sheet.setFrozenRows(1);
  const widths = [150, 100, 50, 50, 50, 90, 90, 420];
  widths.forEach((w, i) => sheet.setColumnWidth(i + 1, w));
  sheet.getRange('H:H').setWrap(true);
}

function toInt_(v) { const n = parseInt(v, 10); return isNaN(n) ? 0 : n; }

function clean_(v, max) {
  let s = String(v == null ? '' : v).trim().slice(0, max);
  // 스프레드시트 수식으로 해석되지 않도록 방지
  if (/^[=+\-@]/.test(s)) s = "'" + s;
  return s;
}

function json_(obj) {
  return ContentService.createTextOutput(JSON.stringify(obj))
    .setMimeType(ContentService.MimeType.JSON);
}
