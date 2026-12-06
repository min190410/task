/**
 * 업무 요청함 ↔ 구글 시트 ↔ 업무 오피스 연결 스크립트
 *
 * 하는 일
 *  - 태블릿 접수 화면이 보낸 민원을 '접수' 시트에 한 줄씩 쌓습니다. (누구나 보낼 수 있음)
 *  - 오피스 화면이 '연결 열쇠'와 PIN을 보내면, 둘 다 맞을 때만 접수 목록을 돌려줍니다.
 *  - 오피스에서 '처리 완료'를 누르면 그 줄의 '처리일' 칸을 채웁니다.
 *  - 우편함 이름과 민원 종류별 우편함 번호를 저장해, 접수 화면과 오피스가 같은 설정을 씁니다.
 *
 * 처음 한 번 할 일은 '설치 안내' 문서를 보세요.
 * 연결 열쇠와 PIN은 이 코드가 아니라 구글 계정 안(스크립트 속성)에만 저장됩니다.
 */

var SHEET_NAME = '접수';
var HEADERS = ['접수번호', '접수일', '접수시각', '민원인', '민원종류코드', '민원종류', '직접작성', '학과', '학번', '이메일', '요청내용', '언어', '처리일', '안내메일'];
var DONE_COL = 13, MAIL_COL = 14;   // 처리일, 안내메일 칸의 순서
var MAX_DRAFTS = 30;        // 한 번에 만드는 메일 초안 수 한도
var TZ = 'Asia/Seoul';
var MAX_FAILS = 5;          // 비밀번호를 이만큼 틀리면
var LOCK_SECONDS = 600;     // 이 시간(초) 동안 잠급니다
var MAX_PER_DAY = 300;      // 하루에 받을 접수 건수 한도 (장난·도배 방지)

/* ---------- 시트 위쪽 '업무 오피스' 메뉴 ---------- */
function onOpen() {
  SpreadsheetApp.getUi().createMenu('업무 오피스')
    .addItem('① 처음 설정', 'firstSetup')
    .addItem('비밀번호 바꾸기', 'changePin')
    .addItem('연결 열쇠 보기', 'showKey')
    .addItem('연결 열쇠 새로 만들기', 'newKey')
    .addSeparator()
    .addItem('안내 메일 초안 켜기 (메일 보낼 계정으로)', 'mailOn')
    .addItem('지금 초안 만들기 (바로 확인)', 'draftsNow')
    .addItem('안내 메일 초안 끄기', 'mailOff')
    .addToUi();
}

/** 시트를 만들고, 연결 열쇠를 만들고, PIN을 정합니다. */
function firstSetup() {
  getSheet_();
  var props = PropertiesService.getScriptProperties();
  if (!props.getProperty('OFFICE_KEY')) props.setProperty('OFFICE_KEY', makeKey_());
  if (!props.getProperty('OFFICE_PIN')) { if (!askPin_()) return; }
  showKey();
}

function changePin() { if (askPin_()) SpreadsheetApp.getUi().alert('비밀번호를 바꿨습니다.'); }

function askPin_() {
  var ui = SpreadsheetApp.getUi();
  var r = ui.prompt('오피스 비밀번호 정하기', '오피스 화면을 열 때 쓸 비밀번호를 적어 주세요. (4~40자, 띄어쓰기 없이)', ui.ButtonSet.OK_CANCEL);
  if (r.getSelectedButton() !== ui.Button.OK) return false;
  var pin = r.getResponseText();
  if (pin.length < 4 || pin.length > 40 || /\s/.test(pin)) { ui.alert('4~40자, 띄어쓰기 없이 적어 주세요. 다시 메뉴에서 눌러 주세요.'); return false; }
  PropertiesService.getScriptProperties().setProperty('OFFICE_PIN', pin);
  CacheService.getScriptCache().remove('fails');
  return true;
}

function showKey() {
  var key = PropertiesService.getScriptProperties().getProperty('OFFICE_KEY');
  SpreadsheetApp.getUi().alert('연결 열쇠', (key || '아직 없습니다. 「① 처음 설정」을 먼저 눌러 주세요.') + '\n\n오피스 화면을 새 컴퓨터에서 처음 열 때 한 번만 붙여 넣습니다.\n다른 사람에게 보여 주거나 깃허브에 올리지 마세요.', SpreadsheetApp.getUi().ButtonSet.OK);
}

function newKey() {
  var ui = SpreadsheetApp.getUi();
  var r = ui.alert('연결 열쇠 새로 만들기', '지금 쓰는 열쇠는 더 이상 쓸 수 없게 됩니다. 계속할까요?', ui.ButtonSet.OK_CANCEL);
  if (r !== ui.Button.OK) return;
  PropertiesService.getScriptProperties().setProperty('OFFICE_KEY', makeKey_());
  showKey();
}

function makeKey_() { return (Utilities.getUuid() + Utilities.getUuid()).replace(/-/g, '').slice(0, 32); }

function getSheet_() {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var sh = ss.getSheetByName(SHEET_NAME);
  if (!sh) sh = ss.insertSheet(SHEET_NAME);
  if (sh.getLastRow() === 0) {
    sh.appendRow(HEADERS);
    sh.setFrozenRows(1);
    // 학번·접수번호가 숫자나 날짜로 바뀌지 않게 글자 서식으로 둡니다
    sh.getRange(1, 1, sh.getMaxRows(), HEADERS.length).setNumberFormat('@');
  } else if (sh.getRange(1, MAIL_COL).getDisplayValues()[0][0] !== HEADERS[MAIL_COL - 1]) {
    sh.getRange(1, MAIL_COL).setValue(HEADERS[MAIL_COL - 1]);   // 예전에 만든 시트에 '안내메일' 칸 추가
  }
  return sh;
}

function doGet() {
  return json_({ ok: true, message: '업무 요청함 연결 스크립트가 켜져 있습니다.' });
}

function doPost(e) {
  var body;
  try { body = JSON.parse(e.postData.contents); } catch (err) { return json_({ ok: false, error: 'bad_request' }); }
  try {
    switch (body.action) {
      case 'submit': return json_(submit_(body));
      case 'config': return json_({ ok: true, config: readConfig_() });
      case 'list': return json_(withKey_(body, function () { return { ok: true, rows: listRows_(), config: readConfig_() }; }));
      case 'done': return json_(withKey_(body, function () { return setDone_(body.no, body.date); }));
      case 'setConfig': return json_(withKey_(body, function () { return writeConfig_(body.config); }));
      default: return json_({ ok: false, error: 'unknown_action' });
    }
  } catch (err) {
    return json_({ ok: false, error: 'server_error' });
  }
}

/* ---------- 접수 (누구나) ---------- */
function submit_(b) {
  var who = clean_(b.who, 20), kind = clean_(b.kind, 20), kindLabel = clean_(b.kindLabel, 40);
  var custom = clean_(b.custom, 200), dept = clean_(b.dept, 30), sid = clean_(b.sid, 9);
  var email = clean_(b.email, 120), memo = clean_(b.memo, 500), lang = clean_(b.lang, 5);
  if (!who || !kind || !dept || !/^\d{9}$/.test(sid) || email.indexOf('@') < 1) return { ok: false, error: 'invalid' };

  var lock = LockService.getScriptLock();
  lock.waitLock(10000);
  try {
    var sh = getSheet_();
    var now = new Date();
    var day = Utilities.formatDate(now, TZ, 'yyyy-MM-dd');
    var ymd = Utilities.formatDate(now, TZ, 'yyMMdd');
    var time = Utilities.formatDate(now, TZ, 'HH:mm');
    var n = 1;
    var last = sh.getLastRow();
    if (last > 1) {
      var days = sh.getRange(2, 2, last - 1, 1).getDisplayValues();
      for (var i = 0; i < days.length; i++) if (days[i][0] === day) n++;
    }
    if (n > MAX_PER_DAY) return { ok: false, error: 'full' };
    var no = ymd + '-' + (n < 10 ? '0' + n : String(n));
    sh.appendRow([no, day, time, who, kind, kindLabel, custom, dept, sid, email, memo, lang, '', '']);
    return { ok: true, no: no };
  } finally {
    lock.releaseLock();
  }
}

/* ---------- 오피스 (연결 열쇠와 PIN 확인 뒤) ---------- */
function withKey_(b, fn) {
  var props = PropertiesService.getScriptProperties();
  var key = props.getProperty('OFFICE_KEY'), pin = props.getProperty('OFFICE_PIN');
  if (!key || !pin) return { ok: false, error: 'no_key_set' };
  // 연결 열쇠가 틀리면 그냥 거절합니다. (길어서 맞힐 수 없고, 남이 일부러 잠그는 것도 막습니다)
  if (String(b.key || '') !== key) return { ok: false, error: 'wrong_key' };
  // 연결 열쇠는 맞는데 비밀번호가 틀린 경우에만 횟수를 셉니다
  var cache = CacheService.getScriptCache();
  var fails = Number(cache.get('fails') || 0);
  if (fails >= MAX_FAILS) return { ok: false, error: 'locked' };
  if (String(b.pin || '') !== pin) {
    cache.put('fails', String(fails + 1), LOCK_SECONDS);
    return { ok: false, error: fails + 1 >= MAX_FAILS ? 'locked' : 'wrong_pin' };
  }
  if (fails) cache.remove('fails');
  return fn();
}

function listRows_() {
  var sh = getSheet_();
  var last = sh.getLastRow();
  if (last < 2) return [];
  var v = sh.getRange(2, 1, last - 1, HEADERS.length).getDisplayValues();
  var out = [];
  for (var i = 0; i < v.length; i++) {
    var r = v[i];
    if (!r[0]) continue;
    out.push({ no: r[0], date: r[1], time: r[2], who: r[3], kind: r[4], kindLabel: r[5], custom: r[6], dept: r[7], sid: r[8], email: r[9], memo: r[10], lang: r[11], done: r[12] });
  }
  return out;
}

function setDone_(no, date) {
  no = clean_(no, 20); date = clean_(date, 10);
  if (date && !/^\d{4}-\d{2}-\d{2}$/.test(date)) return { ok: false, error: 'invalid' };
  var sh = getSheet_();
  var last = sh.getLastRow();
  if (last < 2) return { ok: false, error: 'not_found' };
  var nos = sh.getRange(2, 1, last - 1, 1).getDisplayValues();
  for (var i = 0; i < nos.length; i++) {
    if (nos[i][0] === no) { sh.getRange(i + 2, DONE_COL).setValue(date); return { ok: true }; }
  }
  return { ok: false, error: 'not_found' };
}

/* ---------- 처리 완료 안내 메일 초안 ----------
   '안내 메일 초안 켜기'를 누른 계정의 Gmail 임시보관함에 초안을 만듭니다. (보내지는 않습니다)
   시트 주인과 다른 계정으로 만들고 싶으면, 그 계정을 시트 편집자로 공유한 뒤 그 계정으로 시트를 열어 메뉴를 누릅니다. */
function mailOn() {
  var ui = SpreadsheetApp.getUi();
  var me = Session.getEffectiveUser().getEmail();
  removeMyTriggers_();
  // 켜기 전에 이미 처리 완료된 건은 초안을 만들지 않도록 표시해 둡니다
  var sh = getSheet_(), last = sh.getLastRow();
  if (last > 1) {
    var v = sh.getRange(2, DONE_COL, last - 1, 2).getDisplayValues();
    for (var i = 0; i < v.length; i++) if (v[i][0] && !v[i][1]) sh.getRange(i + 2, MAIL_COL).setValue('건너뜀');
  }
  ScriptApp.newTrigger('makeDrafts').timeBased().everyMinutes(5).create();
  ui.alert('안내 메일 초안을 켰습니다', '지금부터 처리 완료한 건은 5분 안에 아래 계정의 Gmail 임시보관함에 초안으로 만들어집니다.\n\n' + me + '\n\n메일은 자동으로 보내지 않습니다. 임시보관함에서 확인하고 직접 보내 주세요.', ui.ButtonSet.OK);
}

function mailOff() {
  var n = removeMyTriggers_();
  SpreadsheetApp.getUi().alert(n ? '안내 메일 초안을 껐습니다.' : '이 계정으로 켜 둔 것이 없습니다. 켰던 계정으로 시트를 열어 다시 눌러 주세요.');
}

function removeMyTriggers_() {
  var t = ScriptApp.getProjectTriggers(), n = 0;
  for (var i = 0; i < t.length; i++) if (t[i].getHandlerFunction() === 'makeDrafts') { ScriptApp.deleteTrigger(t[i]); n++; }
  return n;
}

/** 5분마다 자동 실행: 처리일은 있고 안내메일 칸이 빈 줄마다 초안을 하나 만듭니다. */
function makeDrafts() {
  var out = { made: 0, bad: 0, waiting: 0, skipped: 0, already: 0, busy: false };
  var lock = LockService.getScriptLock();
  if (!lock.tryLock(5000)) { out.busy = true; return out; }
  try {
    var sh = getSheet_(), last = sh.getLastRow();
    if (last < 2) return out;
    var v = sh.getRange(2, 1, last - 1, HEADERS.length).getDisplayValues(), made = 0;
    for (var i = 0; i < v.length && made < MAX_DRAFTS; i++) {
      var r = v[i];
      if (!r[0]) continue;
      if (!r[DONE_COL - 1]) { out.waiting++; continue; }
      if (r[MAIL_COL - 1]) { if (r[MAIL_COL - 1] === '건너뜀') out.skipped++; else out.already++; continue; }
      var to = r[9];
      if (!/^[^\s@,;<>]+@[^\s@,;<>]+\.[^\s@,;<>]+$/.test(to)) { sh.getRange(i + 2, MAIL_COL).setValue('주소 확인 필요'); out.bad++; continue; }
      var kind = r[4] === 'custom' && r[6] ? r[6] : r[5];
      var subject = '[학사종합지원센터] 민원 처리 완료 안내 (접수번호 ' + r[0] + ')';
      var body = '안녕하세요. 학사종합지원센터입니다.\n\n'
        + '접수하신 민원의 처리가 완료되어 안내드립니다.\n\n'
        + '접수번호: ' + r[0] + '\n민원 종류: ' + kind + '\n접수일: ' + r[1] + '\n처리일: ' + r[DONE_COL - 1] + '\n\n'
        + '평안한 하루되세요.\n감사합니다.';
      GmailApp.createDraft(to, subject, body);
      sh.getRange(i + 2, MAIL_COL).setValue('초안 ' + Utilities.formatDate(new Date(), TZ, 'yyyy-MM-dd HH:mm'));
      made++;
    }
    out.made = made;
    return out;
  } finally {
    lock.releaseLock();
  }
}

/** 메뉴에서 바로 실행: 지금 로그인한 계정의 임시보관함에 초안을 만들고, 결과를 알려 줍니다. */
function draftsNow() {
  var ui = SpreadsheetApp.getUi();
  var me = Session.getEffectiveUser().getEmail();
  var o = makeDrafts();
  if (o.busy) { ui.alert('다른 작업이 진행 중입니다. 잠시 뒤 다시 눌러 주세요.'); return; }
  var on = false, t = ScriptApp.getProjectTriggers();
  for (var i = 0; i < t.length; i++) if (t[i].getHandlerFunction() === 'makeDrafts') on = true;
  ui.alert('안내 메일 초안 결과',
    '초안을 만든 계정: ' + me + '\n\n'
    + '방금 만든 초안: ' + o.made + '건\n'
    + '이미 만들어 둔 건: ' + o.already + '건\n'
    + '켜기 전에 완료해서 건너뛴 건: ' + o.skipped + '건 (안내메일 칸의 「건너뜀」을 지우면 만들어집니다)\n'
    + '이메일 주소가 이상한 건: ' + o.bad + '건\n'
    + '아직 처리 완료 전인 건: ' + o.waiting + '건 (처리일 칸이 비어 있음)\n\n'
    + '이 계정의 자동 만들기: ' + (on ? '켜져 있음 (5분마다)' : '꺼져 있음 → 「안내 메일 초안 켜기」를 눌러 주세요'),
    ui.ButtonSet.OK);
}

/* ---------- 우편함 설정 ---------- */
function readConfig_() {
  var raw = PropertiesService.getScriptProperties().getProperty('CONFIG');
  if (!raw) return null;
  try { return JSON.parse(raw); } catch (e) { return null; }
}

function writeConfig_(c) {
  var names = {}, tray = {};
  if (c && c.names) for (var n = 1; n <= 8; n++) if (c.names[n] != null) names[n] = String(c.names[n]).replace(/[\u0000-\u001f]/g, ' ').trim().slice(0, 24);   // 시트에 적는 값이 아니라서 글자 그대로 둡니다
  if (c && c.tray) for (var k in c.tray) { var t = Number(c.tray[k]); if (/^[a-z]{2,12}$/.test(k) && t >= 1 && t <= 8) tray[k] = t; }
  PropertiesService.getScriptProperties().setProperty('CONFIG', JSON.stringify({ names: names, tray: tray }));
  return { ok: true };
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
