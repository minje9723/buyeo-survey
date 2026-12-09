/**
 * 능사 금동광배편 현상 복원 재현도 설문 — 응답 수신용 Google Apps Script 웹 앱
 *
 * 이 스크립트는 응답을 저장할 Google 스프레드시트에 "확장 프로그램 > Apps Script"로
 * 붙여 만든다(컨테이너 바인딩). 처음 한 번 setup()을 실행해 시트를 만든 뒤 웹 앱으로 배포한다.
 *
 * 받는 것: 설문 응답만. IP, 기기 정보, 이름은 받지도 저장하지도 않는다.
 */

var RESPONSES_SHEET = 'responses';
var CODES_SHEET = 'codes';
var TZ = 'Asia/Seoul';

var HEADERS = [
  'submitted_at', 'version', 'code',
  'R1', 'R1_etc', 'R2', 'R3', 'R4',
  'Q01', 'Q02', 'Q03', 'Q04', 'Q04_reason', 'Q05',
  'Q06', 'Q06_reason', 'Q07', 'Q07_reason', 'Q08',
  'Q09', 'Q09_etc', 'Q09_reason', 'Q10', 'Q10_reason', 'comment'
];

var SCALE_KEYS = ['Q01', 'Q02', 'Q03', 'Q05', 'Q08'];
var MULTI_KEYS = ['Q06', 'Q10'];
var REQUIRED = ['R1', 'R2', 'R3', 'R4', 'Q01', 'Q02', 'Q03', 'Q04', 'Q05', 'Q06', 'Q07', 'Q08', 'Q09', 'Q10'];
var VERSIONS = ['compare', 'solo'];
var CODE_RE = /^[A-Z][0-9]{2}$/;

/** 응답 받기 */
function doPost(e) {
  var data;
  try {
    data = JSON.parse(e && e.postData && e.postData.contents);
  } catch (err) {
    return json_({ ok: false, error: 'bad_request' });
  }
  if (!data || typeof data !== 'object') return json_({ ok: false, error: 'bad_request' });

  var lock = LockService.getScriptLock();
  if (!lock.tryLock(30000)) return json_({ ok: false, error: 'busy' });

  try {
    var ss = SpreadsheetApp.getActiveSpreadsheet();
    var codesSheet = ss.getSheetByName(CODES_SHEET);
    var respSheet = ss.getSheetByName(RESPONSES_SHEET);
    if (!codesSheet || !respSheet) return json_({ ok: false, error: 'not_ready' });

    // 1) 코드 확인
    var code = String(data.code || '').trim().toUpperCase();
    var lastRow = codesSheet.getLastRow();
    var codeRow = -1, usedAt = '';
    if (CODE_RE.test(code) && lastRow > 0) {
      var rows = codesSheet.getRange(1, 1, lastRow, 2).getValues();
      for (var i = 0; i < rows.length; i++) {
        if (String(rows[i][0]).trim().toUpperCase() === code) {
          codeRow = i + 1;
          usedAt = rows[i][1];
          break;
        }
      }
    }
    if (codeRow === -1) return json_({ ok: false, error: 'invalid_code' });
    if (usedAt !== '' && usedAt !== null) return json_({ ok: false, error: 'duplicate' });

    // 2) 값 확인
    var version = String(data.version || '');
    if (VERSIONS.indexOf(version) === -1) return json_({ ok: false, error: 'bad_request' });
    for (var r = 0; r < REQUIRED.length; r++) {
      var val = data[REQUIRED[r]];
      if (val === undefined || val === null || val === '' || (Array.isArray(val) && val.length === 0)) {
        return json_({ ok: false, error: 'bad_request' });
      }
    }
    for (var s = 0; s < SCALE_KEYS.length; s++) {
      var n = Number(data[SCALE_KEYS[s]]);
      if (!(n >= 1 && n <= 5 && Math.floor(n) === n)) return json_({ ok: false, error: 'bad_request' });
    }

    // 3) 한 행 만들기
    var now = Utilities.formatDate(new Date(), TZ, 'yyyy-MM-dd HH:mm:ss');
    var row = HEADERS.map(function (h) {
      if (h === 'submitted_at') return now;
      if (h === 'version') return version;
      if (h === 'code') return code;
      if (SCALE_KEYS.indexOf(h) !== -1) return Number(data[h]);
      if (MULTI_KEYS.indexOf(h) !== -1) {
        var arr = Array.isArray(data[h]) ? data[h] : [data[h]];
        return safeText_(arr.map(function (x) { return String(x); }).join(' | '));
      }
      return safeText_(data[h]);
    });

    // 4) 저장
    var newRow = respSheet.getLastRow() + 1;
    var range = respSheet.getRange(newRow, 1, 1, HEADERS.length);
    // 제출 시각이 날짜로 바뀌어 형식이 달라지지 않도록 글자 형식으로 둔다
    respSheet.getRange(newRow, 1).setNumberFormat('@');
    range.setValues([row]);

    var usedCell = codesSheet.getRange(codeRow, 2);
    usedCell.setNumberFormat('@');
    usedCell.setValue(now);

    SpreadsheetApp.flush();
    return json_({ ok: true });
  } catch (err) {
    console.error(err);
    return json_({ ok: false, error: 'server_error' });
  } finally {
    lock.releaseLock();
  }
}

/** 주소 확인용(브라우저로 열면 ok) */
function doGet() {
  return json_({ ok: true, service: 'buyeo-survey' });
}

/**
 * 처음 한 번 실행: 'responses' 머리행과 'codes' 목록(A01~A15)을 만든다.
 * 이미 있는 시트의 내용은 지우지 않는다.
 */
function setup() {
  var ss = SpreadsheetApp.getActiveSpreadsheet();

  var resp = ss.getSheetByName(RESPONSES_SHEET) || ss.insertSheet(RESPONSES_SHEET);
  resp.getRange(1, 1, 1, HEADERS.length).setValues([HEADERS]).setFontWeight('bold');
  resp.setFrozenRows(1);

  var codes = ss.getSheetByName(CODES_SHEET) || ss.insertSheet(CODES_SHEET);
  if (codes.getLastRow() === 0) {
    var list = [];
    for (var i = 1; i <= 15; i++) list.push(['A' + (i < 10 ? '0' + i : String(i)), '']);
    codes.getRange(1, 1, list.length, 2).setNumberFormat('@').setValues(list);
  }
}

/** 시트 수식으로 해석되지 않도록 앞에 ' 를 붙인다 */
function safeText_(x) {
  if (x === undefined || x === null) return '';
  var t = String(x);
  return /^[=+\-@]/.test(t) ? "'" + t : t;
}

function json_(obj) {
  return ContentService.createTextOutput(JSON.stringify(obj)).setMimeType(ContentService.MimeType.JSON);
}
