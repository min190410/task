/**
 * 무시험검정 서류 접수 화면 ↔ 구글 드라이브 연결 스크립트
 *
 * 하는 일
 *  - 태블릿 접수 화면이 보낸 내용을 학년도·학기별 파일에 한 줄씩 쌓습니다.
 *  - 이 코드를 붙여 넣은 시트가 있는 드라이브 폴더 안에 아래처럼 폴더와 파일을 자동으로 만듭니다.
 *      (이 시트가 있는 폴더)
 *        └ 2026학년도
 *            └ 2학기
 *                └ 2026학년도 2학기 무시험검정 서류 접수   ← 여기에 쌓임
 *  - 학년도·학기는 접수한 날짜로 자동으로 정합니다. (3~8월 1학기, 9~2월 2학기 / 1~2월은 전년도 2학기)
 *    직접 정하고 싶으면 시트 메뉴 「서류 접수 → 학년도·학기 정하기」를 씁니다.
 *  - 서류 3종을 모두 낸 접수만 받고, 같은 학기에 같은 학번이 또 접수하면 '중복 여부' 칸에 앞 접수번호를 적습니다.
 *  - 창구에서 서류를 돌려보낸 경우에만 그 줄의 '비고' 칸에 「반려」라고 적습니다.
 *    심사 대시보드에 엑셀을 올리면 반려된 줄은 빼고 무시험검정원서 수령일을 채웁니다.
 *
 * 이 스크립트는 받아 적기만 합니다. 바깥에서 시트 내용을 읽어 가는 길은 없습니다.
 */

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
    .addItem('학년도·학기 정하기', 'setTerm')
    .addItem('지금 쌓이는 파일 보기', 'showFile')
    .addToUi();
}

/** 저장할 폴더를 정하고, 지금 학기 파일을 만들어 둡니다. */
function firstSetup() {
  var props = PropertiesService.getScriptProperties();
  props.deleteProperty('ROOT_ID');
  var root = rootFolder_();
  var t = termFile_();
  SpreadsheetApp.getUi().alert('준비되었습니다',
    '접수 내용은 아래 파일에 쌓입니다.\n\n' + root.getName() + ' / ' + t.term.year + '학년도 / ' + t.term.sem + '학기 / ' + t.ss.getName() + '\n' + t.ss.getUrl()
    + '\n\n이제 Apps Script 창에서 배포 → 새 배포 → 웹 앱으로 배포해 주세요.\n(이미 배포했다면 배포 관리 → 수정 → 새 버전 → 배포)', SpreadsheetApp.getUi().ButtonSet.OK);
}

function setTerm() {
  var ui = SpreadsheetApp.getUi(), props = PropertiesService.getScriptProperties();
  var now = props.getProperty('TERM');
  var r = ui.prompt('학년도·학기 정하기',
    '지금: ' + (now ? now.replace('-', '학년도 ') + '학기 (직접 정함)' : '날짜에 따라 자동') + '\n\n'
    + '직접 정하려면 2026-2 처럼 적어 주세요. (2026학년도 2학기)\n비워 두고 확인을 누르면 날짜에 따라 자동으로 정합니다.', ui.ButtonSet.OK_CANCEL);
  if (r.getSelectedButton() !== ui.Button.OK) return;
  var v = r.getResponseText().replace(/\s/g, '');
  if (!v) { props.deleteProperty('TERM'); }
  else if (/^\d{4}-[12]$/.test(v)) { props.setProperty('TERM', v); }
  else { ui.alert('2026-2 처럼 「연도-학기」로 적어 주세요. 다시 메뉴에서 눌러 주세요.'); return; }
  showFile();
}

function showFile() {
  var t = termFile_();
  SpreadsheetApp.getUi().alert('지금 쌓이는 파일', t.term.year + '학년도 ' + t.term.sem + '학기\n\n' + t.ss.getName() + '\n' + t.ss.getUrl(), SpreadsheetApp.getUi().ButtonSet.OK);
}

/* ---------- 학년도·학기와 파일 찾기 ---------- */
function currentTerm_() {
  var v = PropertiesService.getScriptProperties().getProperty('TERM');
  if (v && /^\d{4}-[12]$/.test(v)) return { year: Number(v.slice(0, 4)), sem: Number(v.slice(5)) };
  var now = new Date();
  var y = Number(Utilities.formatDate(now, TZ, 'yyyy')), m = Number(Utilities.formatDate(now, TZ, 'M'));
  if (m >= 3 && m <= 8) return { year: y, sem: 1 };
  if (m >= 9) return { year: y, sem: 2 };
  return { year: y - 1, sem: 2 };     // 1~2월은 전년도 2학기
}

/** 이 코드를 붙여 넣은 시트가 들어 있는 폴더 (처음 한 번 정해 두고 계속 씁니다) */
function rootFolder_() {
  var props = PropertiesService.getScriptProperties(), id = props.getProperty('ROOT_ID');
  if (id) { try { var f = DriveApp.getFolderById(id); if (!f.isTrashed()) return f; } catch (e) {} }
  var parents = DriveApp.getFileById(SpreadsheetApp.getActiveSpreadsheet().getId()).getParents();
  var root = parents.hasNext() ? parents.next() : DriveApp.getRootFolder();
  props.setProperty('ROOT_ID', root.getId());
  return root;
}

function subFolder_(parent, name) {
  var it = parent.getFoldersByName(name);
  while (it.hasNext()) { var f = it.next(); if (!f.isTrashed()) return f; }
  return parent.createFolder(name);
}

/** 지금 학기 파일을 찾고, 없으면 폴더와 파일을 새로 만듭니다. */
function termFile_() {
  var props = PropertiesService.getScriptProperties();
  var term = currentTerm_(), key = 'FILE_' + term.year + '-' + term.sem;
  var name = term.year + '학년도 ' + term.sem + '학기 ' + TITLE;
  var ss = null, id = props.getProperty(key);
  if (id) { try { if (!DriveApp.getFileById(id).isTrashed()) ss = SpreadsheetApp.openById(id); } catch (e) { ss = null; } }
  if (!ss) {
    var folder = subFolder_(subFolder_(rootFolder_(), term.year + '학년도'), term.sem + '학기');
    var files = folder.getFilesByName(name);
    while (files.hasNext() && !ss) { var f = files.next(); if (!f.isTrashed()) ss = SpreadsheetApp.openById(f.getId()); }
    if (!ss) { ss = SpreadsheetApp.create(name); DriveApp.getFileById(ss.getId()).moveTo(folder); }
    props.setProperty(key, ss.getId());
  }
  var sh = ss.getSheetByName(SHEET_NAME);
  if (!sh) { sh = ss.getSheets()[0]; if (sh.getLastRow() > 0) sh = ss.insertSheet(SHEET_NAME); else sh.setName(SHEET_NAME); }
  if (sh.getLastRow() === 0) {
    sh.appendRow(HEADERS);
    sh.setFrozenRows(1);
    // 학번·접수번호가 숫자나 날짜로 바뀌지 않게 글자 서식으로 둡니다
    sh.getRange(1, 1, sh.getMaxRows(), HEADERS.length).setNumberFormat('@');
  }
  return { ss: ss, sh: sh, term: term };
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
    var sh = termFile_().sh;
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
