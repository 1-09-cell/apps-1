/**
 * 🌷 마음 쉼터 · 학생 상담 신청 수집기 (Google Apps Script)
 *
 * 데이터는 구글 드라이브의 '학생상담' 스프레드시트에 저장됩니다.
 * https://docs.google.com/spreadsheets/d/1iD2PpA5ycC_2lWSSMyS9ukVYZcvZNbxmvPsG3bxm4Ek/edit
 *
 * [설정 순서]
 * 1) '학생상담' 스프레드시트를 열고 → 확장 프로그램 → Apps Script
 *    (또는 script.google.com 새 프로젝트) 에 이 코드를 붙여넣고 저장
 * 2) 함수 선택에서 setup 을 고르고 ▶ 실행 → 권한 허용
 * 3) 배포 → 새 배포 → 유형: 웹 앱
 *    - 실행 계정: 나
 *    - 액세스 권한이 있는 사용자: 모든 사용자
 *    → 생성된 웹 앱 URL(.../exec)을 index.html 의 SCRIPT_URL 에 붙여넣기
 */

const SPREADSHEET_ID = '1iD2PpA5ycC_2lWSSMyS9ukVYZcvZNbxmvPsG3bxm4Ek'; // 학생상담
const SHEET_NAME = '상담신청';
const HEADERS = ['제출 시각', '학년', '반', '번호', '이름', '희망 날짜', '요일', '희망 교시', '상담 희망 내용', '처리 상태'];
const DAYS = ['일', '월', '화', '수', '목', '금', '토'];

/** 처음 한 번 실행: 시트와 머리글을 준비합니다. */
function setup() {
  const sheet = getSheet_();
  Logger.log('준비 완료: ' + sheet.getParent().getUrl());
}

/** 학생 화면에서 보낸 상담 신청을 받아 저장합니다. */
function doPost(e) {
  const lock = LockService.getScriptLock();
  try {
    lock.waitLock(20000); // 여러 학생이 동시에 보내도 안전하게

    const d = JSON.parse(e.postData.contents);
    const grade = toInt_(d.grade), klass = toInt_(d.klass), number = toInt_(d.number);
    const period = toInt_(d.period);
    const name = clean_(d.name, 20);
    const content = clean_(d.content, 1000);
    const dateStr = String(d.date || '');

    if (!(grade >= 1 && grade <= 3)) throw new Error('학년이 올바르지 않아요');
    if (!(klass >= 1 && klass <= 7)) throw new Error('반이 올바르지 않아요');
    if (!(number >= 1 && number <= 32)) throw new Error('번호가 올바르지 않아요');
    if (!name) throw new Error('이름을 적어주세요');
    if (!/^\d{4}-\d{2}-\d{2}$/.test(dateStr)) throw new Error('희망 날짜를 골라주세요');
    if (!(period >= 1 && period <= 9)) throw new Error('희망 교시를 골라주세요');
    if (!content) throw new Error('상담 희망 내용을 적어주세요');

    const tz = 'Asia/Seoul';
    const today = Utilities.formatDate(new Date(), tz, 'yyyy-MM-dd');
    if (dateStr < today) throw new Error('지난 날짜는 신청할 수 없어요');
    const p = dateStr.split('-').map(Number);
    const dow = new Date(p[0], p[1] - 1, p[2]).getDay();
    if (dow === 0 || dow === 6) throw new Error('주말은 상담 신청을 받지 않아요');

    const sheet = getSheet_();
    sheet.appendRow([
      Utilities.formatDate(new Date(), tz, 'yyyy-MM-dd HH:mm:ss'),
      grade, klass, number, name,
      "'" + dateStr, DAYS[dow], period + '교시',
      content, '대기'
    ]);

    return json_({ ok: true });
  } catch (err) {
    return json_({ ok: false, error: String(err.message || err) });
  } finally {
    try { lock.releaseLock(); } catch (e) {}
  }
}

/** 웹 앱 주소를 브라우저로 열었을 때 동작 확인용 */
function doGet() {
  return json_({ ok: true, message: '상담 신청 수집기가 작동 중이에요 🌷' });
}

/* ---------- 내부 함수 ---------- */

function getSheet_() {
  const ss = SpreadsheetApp.openById(SPREADSHEET_ID);
  let sheet = ss.getSheetByName(SHEET_NAME);
  if (!sheet) {
    // 처음에는 첫 번째 탭을 '상담신청'으로 바꿔 사용
    sheet = ss.getSheets()[0];
    if (sheet.getLastRow() > 1) sheet = ss.insertSheet(SHEET_NAME);
    else sheet.setName(SHEET_NAME);
  }
  if (sheet.getRange(1, 1).getValue() !== HEADERS[0]) initSheet_(sheet);
  return sheet;
}

function initSheet_(sheet) {
  // 시트 크기가 작으면(예: CSV로 만든 시트) 열·행을 늘림
  const needCols = HEADERS.length - sheet.getMaxColumns();
  if (needCols > 0) sheet.insertColumnsAfter(sheet.getMaxColumns(), needCols);
  const needRows = 1000 - sheet.getMaxRows();
  if (needRows > 0) sheet.insertRowsAfter(sheet.getMaxRows(), needRows);

  sheet.getRange(1, 1, 1, HEADERS.length)
    .setValues([HEADERS])
    .setFontWeight('bold')
    .setBackground('#E9896A')
    .setFontColor('#FFFFFF')
    .setHorizontalAlignment('center');
  sheet.setFrozenRows(1);
  const widths = [150, 50, 50, 50, 90, 100, 50, 80, 420, 80];
  widths.forEach((w, i) => sheet.setColumnWidth(i + 1, w));
  sheet.getRange('I:I').setWrap(true);

  // 처리 상태 드롭다운 (선생님이 직접 변경)
  const rule = SpreadsheetApp.newDataValidation()
    .requireValueInList(['대기', '일정 확정', '상담 완료', '취소'], true)
    .setAllowInvalid(false).build();
  sheet.getRange(2, 10, sheet.getMaxRows() - 1, 1).setDataValidation(rule);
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
