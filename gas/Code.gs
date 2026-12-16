/**
 * 사회복지사 AI 실천윤리 동참 서명 — Google Apps Script (Code.gs)
 *
 * 붙여 넣는 곳:
 *   Google Sheets 「사회복지사_AI_실천윤리_동참명단」 → 확장 프로그램 → Apps Script
 * 배포:
 *   배포 → 새 배포 → 유형: 웹 앱
 *   · 실행 사용자: 나
 *   · 액세스 권한: 모든 사용자
 *   → 배포 후 나오는 /exec 주소를 index.html 의 var GAS_URL = ''; 에 붙여 넣습니다.
 *
 * 동작:
 *   · GET  : { ok: true, count: N }  (동참 인원 수)
 *   · POST : { name, org, pledge, consent, website } JSON → 시트에 한 줄 저장
 *            { ok: true, id, count, name } 또는 { ok: false, field, message }
 *
 * 스팸·중복 방지:
 *   · 허니팟(website) 필드가 채워지면 저장하지 않습니다.
 *   · 같은 이름(또는 별명) + 소속 조합은 이미 있을 때 다시 저장하지 않습니다.
 *   · LockService 로 동시 요청을 순서대로 처리합니다.
 *   · 수식으로 해석될 수 있는 값은 앞에 작은따옴표를 붙여 저장합니다.
 */

var SPREADSHEET_ID = '1Un5YDW-O9lk5v80LErMZuFsLz__Gh5pW11yaDGhQFws';
var SHEET_NAME = '동참서명';
var TIMEZONE = 'Asia/Seoul';
var HEADERS = [
  '접수시각 (Asia/Seoul)',
  '이름(또는 별명)',
  '소속 기관/분야 (선택)',
  '실천 다짐 한 줄 (선택)',
  '안내 동의',
  '접수 ID'
];
var LIMITS = { name: 30, org: 60, pledge: 120 };
var MAX_BODY_CHARS = 4000;

/* ───────── GET: 동참 인원 수 ───────── */
function doGet() {
  try {
    var sheet = getSheet_();
    return json_({ ok: true, count: countRows_(sheet) });
  } catch (err) {
    return json_({ ok: false, message: '동참 현황을 불러오지 못했습니다.' });
  }
}

/* ───────── POST: 동참 서명 저장 ───────── */
function doPost(e) {
  var lock = LockService.getScriptLock();
  if (!lock.tryLock(10000)) {
    return json_({ ok: false, message: '잠시 후 다시 시도해 주세요.' });
  }
  try {
    var raw = (e && e.postData && e.postData.contents) ? String(e.postData.contents) : '';
    if (!raw || raw.length > MAX_BODY_CHARS) {
      return json_({ ok: false, message: '요청 형식이 올바르지 않습니다.' });
    }

    var d;
    try {
      d = JSON.parse(raw);
    } catch (err) {
      return json_({ ok: false, message: '요청 형식이 올바르지 않습니다.' });
    }
    if (!d || typeof d !== 'object') {
      return json_({ ok: false, message: '요청 형식이 올바르지 않습니다.' });
    }

    var sheet = getSheet_();

    /* 1) 허니팟: 숨김 필드(website)가 채워졌으면 저장하지 않습니다. */
    if (clean_(d.website)) {
      return json_({ ok: true, id: '', count: countRows_(sheet) });
    }

    var name = clean_(d.name);
    var org = clean_(d.org);
    var pledge = clean_(d.pledge);
    var consent = (d.consent === true || d.consent === 'true');

    if (!name) return json_({ ok: false, field: 'name', message: '이름(또는 별명)을 입력해 주세요.' });
    if (name.length > LIMITS.name) return json_({ ok: false, field: 'name', message: '이름(또는 별명)은 30자 이내로 입력해 주세요.' });
    if (org.length > LIMITS.org) return json_({ ok: false, field: 'org', message: '소속 기관/분야는 60자 이내로 입력해 주세요.' });
    if (pledge.length > LIMITS.pledge) return json_({ ok: false, field: 'pledge', message: '실천 다짐은 120자 이내로 입력해 주세요.' });
    if (!consent) return json_({ ok: false, field: 'consent', message: '안내 내용을 확인하고 동의해야 서명할 수 있습니다.' });

    /* 2) 중복 방지: 같은 이름(또는 별명) + 소속이 이미 있으면 다시 저장하지 않습니다. */
    var data = sheet.getDataRange().getValues();
    var key = dupeKey_(name, org);
    for (var i = 1; i < data.length; i++) {
      var existing = dupeKey_(String(data[i][1] || ''), String(data[i][2] || ''));
      if (existing === key) {
        return json_({
          ok: false,
          field: 'name',
          message: '이미 같은 이름(또는 별명)과 소속으로 동참 서명을 남기셨습니다.'
        });
      }
    }

    var now = new Date();
    var id = makeId_(now);
    sheet.appendRow([
      Utilities.formatDate(now, TIMEZONE, 'yyyy-MM-dd HH:mm:ss'),
      safeCell_(name),
      safeCell_(org),
      safeCell_(pledge),
      '동의',
      id
    ]);

    return json_({ ok: true, id: id, count: countRows_(sheet), name: name });
  } catch (err) {
    return json_({ ok: false, message: '서명을 저장하지 못했습니다. 잠시 후 다시 시도해 주세요.' });
  } finally {
    lock.releaseLock();
  }
}

/* ───────── 도우미 ───────── */
function getSheet_() {
  var ss = SPREADSHEET_ID
    ? SpreadsheetApp.openById(SPREADSHEET_ID)
    : SpreadsheetApp.getActiveSpreadsheet();
  var sheet = ss.getSheetByName(SHEET_NAME);
  if (!sheet) sheet = ss.insertSheet(SHEET_NAME);
  if (sheet.getLastRow() === 0) {
    sheet.appendRow(HEADERS);
    sheet.setFrozenRows(1);
  }
  return sheet;
}

function countRows_(sheet) {
  var last = sheet.getLastRow();
  if (last <= 1) return 0;
  var names = sheet.getRange(2, 2, last - 1, 1).getValues();
  var n = 0;
  for (var i = 0; i < names.length; i++) {
    if (String(names[i][0]).trim()) n++;
  }
  return n;
}

function clean_(v) {
  return String(v == null ? '' : v)
    .replace(/[\u0000-\u001f\u007f]/g, ' ')
    .replace(/\s+/g, ' ')
    .trim();
}

function dupeKey_(name, org) {
  var a = String(name == null ? '' : name).replace(/\s+/g, ' ').trim().toLowerCase();
  var b = String(org == null ? '' : org).replace(/\s+/g, ' ').trim().toLowerCase();
  return a + '\u0000' + b;
}

/* 수식 주입(=HYPERLINK 등)을 막기 위해 앞에 작은따옴표를 붙입니다. */
function safeCell_(v) {
  var s = String(v == null ? '' : v);
  if (/^[=+\-@\t\r]/.test(s)) return "'" + s;
  return s;
}

function makeId_(d) {
  var stamp = Utilities.formatDate(d, TIMEZONE, 'yyMMdd');
  var rand = Utilities.getUuid().replace(/-/g, '').slice(0, 4).toUpperCase();
  return 'P-' + stamp + '-' + rand;
}

function json_(obj) {
  return ContentService.createTextOutput(JSON.stringify(obj))
    .setMimeType(ContentService.MimeType.JSON);
}
