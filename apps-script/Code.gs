/**
 * TMI 문답 사이트용 구글 시트 연동 스크립트
 * - 시트에 '응답' 탭이 없으면 자동으로 만듭니다.
 * - 한 줄 = 질문 하나에 대한 답변 하나 (질문ID 열 필터로 질문별 모아보기 가능)
 */
var SHEET_NAME = '응답';
var HEADERS = ['제출시각', '이름', '질문ID', '카테고리', '질문', '답변'];
var MAX_ROWS_PER_REQUEST = 40;

function getSheet_() {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var sh = ss.getSheetByName(SHEET_NAME);
  if (!sh) {
    sh = ss.insertSheet(SHEET_NAME);
    sh.appendRow(HEADERS);
    sh.setFrozenRows(1);
    sh.getRange(1, 1, 1, HEADERS.length).setFontWeight('bold').setBackground('#f3e9d8');
    sh.setColumnWidth(1, 150);
    sh.setColumnWidth(5, 320);
    sh.setColumnWidth(6, 320);
    sh.getRange(1, 1, sh.getMaxRows(), HEADERS.length).createFilter();
  }
  return sh;
}

function json_(obj) {
  return ContentService.createTextOutput(JSON.stringify(obj)).setMimeType(ContentService.MimeType.JSON);
}

// 수식으로 해석되지 않도록 = + - @ 로 시작하는 값 앞에 작은따옴표를 붙임
function safe_(v, max) {
  var s = String(v == null ? '' : v).replace(/[\u0000-\u0008\u000B\u000C\u000E-\u001F]/g, '').trim().slice(0, max);
  return /^[=+\-@]/.test(s) ? "'" + s : s;
}

function doPost(e) {
  var lock = LockService.getScriptLock();
  try {
    lock.waitLock(20000);
    var data = JSON.parse(e.postData.contents);
    var name = safe_(data.name, 20);
    var answers = (data.answers || []).slice(0, MAX_ROWS_PER_REQUEST);
    if (!name || !answers.length) return json_({ ok: false, error: 'empty' });

    var now = Utilities.formatDate(new Date(), 'Asia/Seoul', 'yyyy-MM-dd HH:mm:ss');
    var rows = [];
    answers.forEach(function (a) {
      var ans = safe_(a.a, 120);
      if (!ans) return;
      rows.push([now, name, safe_(a.id, 10), safe_(a.cat, 20), safe_(a.q, 200), ans]);
    });
    if (rows.length) {
      var sh = getSheet_();
      sh.getRange(sh.getLastRow() + 1, 1, rows.length, HEADERS.length).setValues(rows);
    }
    return json_({ ok: true, saved: rows.length });
  } catch (err) {
    return json_({ ok: false, error: String(err) });
  } finally {
    try { lock.releaseLock(); } catch (x) {}
  }
}

// 질문별 응답 수 (응답이 적은 질문을 먼저 보여주기 위해 사이트가 사용)
function doGet(e) {
  var counts = {};
  var sh = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(SHEET_NAME);
  if (sh && sh.getLastRow() > 1) {
    sh.getRange(2, 3, sh.getLastRow() - 1, 1).getValues().forEach(function (r) {
      var id = r[0];
      if (id) counts[id] = (counts[id] || 0) + 1;
    });
  }
  return json_({ ok: true, counts: counts });
}

// 편집기에서 한 번 실행해 권한을 승인하고 '응답' 탭을 미리 만들어 둘 때 사용
function setup() {
  getSheet_();
}
