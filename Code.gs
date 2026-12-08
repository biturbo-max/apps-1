/**
 * 오늘의 마음 — 학생 기분 수집 (Google Apps Script)
 * 첫 제출 때 선생님 드라이브에 '마음챙김' 스프레드시트를 만들고, 이후 모든 응답을 그 파일에 쌓습니다.
 */
const FILE_NAME = '마음챙김';
const SHEET_NAME = '응답';
const HEADER = ['제출 시각', '학년', '반', '번호', '이름', '기분', '이유'];
const MOODS = ['행복해요', '평온해요', '피곤해요', '불안해요', '슬퍼요', '화나요'];

function doPost(e) {
  const lock = LockService.getScriptLock();
  lock.waitLock(10000);
  try {
    const d = JSON.parse(e.postData.contents);
    const grade = int_(d.grade, 1, 3, '학년');
    const cls = int_(d.cls, 1, 7, '반');
    const num = int_(d.num, 1, 32, '번호');
    const name = text_(d.name, 20, '이름');
    const reason = text_(d.reason, 300, '이유');
    if (MOODS.indexOf(d.mood) < 0) throw new Error('기분 값이 올바르지 않아요');

    getSheet_().appendRow([new Date(), grade, cls, num, name, d.mood, reason]);
    return json_({ ok: true });
  } catch (err) {
    return json_({ ok: false, error: String(err.message || err) });
  } finally {
    lock.releaseLock();
  }
}

/** 편집기에서 한 번 실행하면 권한 승인 + '마음챙김' 파일 생성 + URL 확인까지 끝납니다. */
function setup() {
  Logger.log('마음챙김 파일: ' + getSheet_().getParent().getUrl());
}

function getSheet_() {
  const props = PropertiesService.getScriptProperties();
  const id = props.getProperty('SHEET_ID');
  let ss = null;
  if (id) {
    try { ss = SpreadsheetApp.openById(id); } catch (e) { ss = null; } // 파일이 삭제됐으면 새로 생성
  }
  if (!ss) {
    ss = SpreadsheetApp.create(FILE_NAME);
    props.setProperty('SHEET_ID', ss.getId());
    const sh = ss.getSheets()[0].setName(SHEET_NAME);
    sh.appendRow(HEADER);
    sh.setFrozenRows(1);
    sh.getRange(1, 1, 1, HEADER.length).setFontWeight('bold').setBackground('#ffe3cc');
    sh.setColumnWidth(1, 150).setColumnWidth(5, 100).setColumnWidth(7, 420);
    sh.getRange('A:A').setNumberFormat('yyyy-mm-dd hh:mm');
  }
  return ss.getSheetByName(SHEET_NAME) || ss.getSheets()[0];
}

function int_(v, min, max, label) {
  const n = Number(v);
  if (!Number.isInteger(n) || n < min || n > max) throw new Error(label + ' 값이 올바르지 않아요');
  return n;
}

function text_(v, maxLen, label) {
  const s = String(v == null ? '' : v).trim().slice(0, maxLen);
  if (!s) throw new Error(label + '을(를) 입력해 주세요');
  // 시트 수식 주입 방지: =, +, -, @ 로 시작하면 문자열로 저장
  return /^[=+\-@]/.test(s) ? "'" + s : s;
}

function json_(obj) {
  return ContentService.createTextOutput(JSON.stringify(obj)).setMimeType(ContentService.MimeType.JSON);
}
