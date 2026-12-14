/**
 * 무시험검정 서류 접수 화면 ↔ 구글 드라이브 연결 스크립트
 *
 * 하는 일
 *  - 태블릿 접수 화면이 보낸 내용을 아래 파일 하나에 한 줄씩 쌓습니다. 학년도·학기 구분 없이 접수일로 구분합니다.
 *      내 드라이브
 *        └ 교원자격증 심사
 *            └ 무시험검정 서류 접수   ← 여기에 쌓임
 *    폴더나 파일이 없으면 자동으로 만들고, 이미 있으면 그대로 씁니다.
 *  - 서류 3종을 모두 낸 접수만 받고, 같은 학번이 또 접수하면 '중복 여부' 칸에 앞 접수번호를 적습니다.
 *  - 창구에서 서류를 돌려보낸 경우에만 그 줄의 '비고' 칸에 「반려」라고 적습니다.
 *    심사 대시보드에 엑셀을 올리면 반려된 줄은 빼고 무시험검정원서 수령일을 채웁니다.
 *
 * 이 스크립트는 받아 적기만 합니다. 바깥에서 시트 내용을 읽어 가는 길은 없습니다.
 */

var FOLDER_NAME = '교원자격증 심사';
var TITLE = '무시험검정 서류 접수';
var SHEET_NAME = '접수';
var HEADERS = ['접수번호', '접수일', '접수시각', '학과', '학번', '이름', '무시험검정원서', '성범죄 경력 조회 동의서', '마약류 서류', '중복 여부', '비고'];
var DEPTS = ['영미문학·문화학과', '영어통번역학과', 'ELLT학과', '독일어과', '스페인어과', 'FATI전공', '프랑스·EU전공', '베트남어과', '영어교육과', '프랑스어교육과', '독일어교육과', '한국어교육과', '중국어교육과', '외국어교육학부(프랑스어교육전공)', '외국어교육학부(독일어교육전공)', '외국어교육학부(중국어교육전공)', '중국언어문화전공', '중국외교통상전공', '일본언어문화전공', '융합일본지역전공'];
var TZ = 'Asia/Seoul';
var MAX_PER_DAY = 300;      // 하루에 받을 접수 건수 한도 (장난·도배 방지)

/* ---------- 시트 위쪽 '서류 접수' 메뉴 ---------- */
function onOpen() {
  SpreadsheetApp.getUi().createMenu('서류 접수')
    .addItem('① 처음 설정', 'firstSetup')
    .addItem('접수 파일 보기', 'showFile')
    .addToUi();
}

/** 내 드라이브 > 교원자격증 심사 폴더에 접수 파일을 만들어 둡니다. */
function firstSetup() {
  var ss = dataFile_().ss;
  SpreadsheetApp.getUi().alert('준비되었습니다',
    '접수 내용은 아래 파일에 쌓입니다.\n\n내 드라이브 / ' + FOLDER_NAME + ' / ' + ss.getName() + '\n' + ss.getUrl()
    + '\n\n이제 Apps Script 창에서 배포 → 새 배포 → 웹 앱으로 배포해 주세요.\n(이미 배포했다면 배포 관리 → 수정 → 새 버전 → 배포)', SpreadsheetApp.getUi().ButtonSet.OK);
}

function showFile() {
  var ss = dataFile_().ss;
  SpreadsheetApp.getUi().alert('접수 파일', '내 드라이브 / ' + FOLDER_NAME + ' / ' + ss.getName() + '\n' + ss.getUrl(), SpreadsheetApp.getUi().ButtonSet.OK);
}

/* ---------- 폴더와 파일 찾기 ---------- */
/** 내 드라이브 맨 위의 '교원자격증 심사' 폴더 (심사 대시보드가 쓰는 폴더와 같은 곳) */
function folder_() {
  var it = DriveApp.getRootFolder().getFoldersByName(FOLDER_NAME);
  while (it.hasNext()) { var f = it.next(); if (!f.isTrashed()) return f; }
  return DriveApp.getRootFolder().createFolder(FOLDER_NAME);
}

/** 접수 파일을 찾고, 없으면 새로 만듭니다. */
function dataFile_() {
  var props = PropertiesService.getScriptProperties();
  var ss = null, id = props.getProperty('DATA_FILE');
  if (id) { try { if (!DriveApp.getFileById(id).isTrashed()) ss = SpreadsheetApp.openById(id); } catch (e) { ss = null; } }
  if (!ss) {
    var folder = folder_();
    var files = folder.getFilesByName(TITLE);
    while (files.hasNext() && !ss) { var f = files.next(); if (!f.isTrashed()) ss = SpreadsheetApp.openById(f.getId()); }
    if (!ss) { ss = SpreadsheetApp.create(TITLE); DriveApp.getFileById(ss.getId()).moveTo(folder); }
    props.setProperty('DATA_FILE', ss.getId());
  }
  var sh = ss.getSheetByName(SHEET_NAME);
  if (!sh) { sh = ss.getSheets()[0]; if (sh.getLastRow() > 0) sh = ss.insertSheet(SHEET_NAME); else sh.setName(SHEET_NAME); }
  if (sh.getLastRow() === 0) {
    sh.appendRow(HEADERS);
    sh.setFrozenRows(1);
    // 학번·접수번호가 숫자나 날짜로 바뀌지 않게 글자 서식으로 둡니다
    sh.getRange(1, 1, sh.getMaxRows(), HEADERS.length).setNumberFormat('@');
  }
  return { ss: ss, sh: sh };
}

/* ---------- 태블릿에서 들어오는 요청 ---------- */
function doGet() {
  return json_({ ok: true, message: '무시험검정 서류 접수 연결 스크립트가 켜져 있습니다.' });
}

function doPost(e) {
  var body;
  try { body = JSON.parse(e.postData.contents); } catch (err) { return json_({ ok: false, error: 'bad_request' }); }
  try {
    if (body.action === 'submit') return json_(submit_(body));
    return json_({ ok: false, error: 'unknown_action' });
  } catch (err) {
    return json_({ ok: false, error: 'server_error' });
  }
}

function submit_(b) {
  var dept = String(b.dept || ''), sid = String(b.sid || ''), name = clean_(b.name, 20);
  if (DEPTS.indexOf(dept) < 0 || !/^\d{9}$/.test(sid) || !name) return { ok: false, error: 'invalid' };
  if (b.app !== true || b.consent !== true || b.drug !== true) return { ok: false, error: 'missing_docs' };

  var lock = LockService.getScriptLock();
  lock.waitLock(10000);
  try {
    var sh = dataFile_().sh;
    var now = new Date();
    var day = Utilities.formatDate(now, TZ, 'yyyy-MM-dd');
    var ymd = Utilities.formatDate(now, TZ, 'yyMMdd');
    var time = Utilities.formatDate(now, TZ, 'HH:mm');
    var n = 1, dup = '', last = sh.getLastRow();
    if (last > 1) {
      var v = sh.getRange(2, 1, last - 1, HEADERS.length).getDisplayValues();
      for (var i = 0; i < v.length; i++) {
        if (v[i][1] === day) n++;
        if (v[i][4] === sid) dup = '이전 접수 ' + v[i][0] + (/반려/.test(v[i][10]) ? ' (반려)' : '');
      }
    }
    if (n > MAX_PER_DAY) return { ok: false, error: 'full' };
    var no = ymd + '-' + (n < 10 ? '0' + n : String(n));
    sh.appendRow([no, day, time, dept, sid, name, 'O', 'O', 'O', dup, '']);
    return { ok: true, no: no };
  } finally {
    lock.releaseLock();
  }
}

/* ---------- 도우미 ---------- */
// 길이를 자르고, 시트에서 수식으로 실행될 수 있는 첫 글자(= + - @)를 막습니다
function clean_(v, max) {
  var s = String(v == null ? '' : v).replace(/[\u0000-\u001f]/g, ' ').trim().slice(0, max);
  if (/^[=+\-@]/.test(s)) s = "'" + s;
  return s;
}

function json_(obj) {
  return ContentService.createTextOutput(JSON.stringify(obj)).setMimeType(ContentService.MimeType.JSON);
}
