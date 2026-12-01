/**
 * 삿포로 가족여행 「우리 가족 위시리스트」 — Apps Script 웹 앱 백엔드
 *
 * 배포: 배포 > 새 배포 > 유형 '웹 앱'
 *   - 다음 사용자로 실행: 나
 *   - 액세스 권한이 있는 사용자: 모든 사용자
 *
 * GET  /exec            → {"ok":true,"items":[{id,category,author,title,memo,created_at}, ...]}
 * GET  /exec?callback=fn → fn({...});  (JSONP, GitHub Pages에서 CORS 없이 읽기)
 * POST /exec  (text/plain, JSON body {"category","author","title","memo"}) → 행 추가
 */

var SPREADSHEET_ID = '16rNGnwIqTjPVWbJz1ytOYo2tkrScLcDhpzSDjifO8sI';
var SHEET_NAME = '위시리스트';
var MAX_ITEMS = 300;

function doGet(e) {
  var p = (e && e.parameter) || {};
  var cb = safeCallback(p.callback);
  var payload;
  try {
    var items = readItems();
    payload = { ok: true, items: items, count: items.length, serverTime: nowKst() };
  } catch (err) {
    payload = { ok: false, error: String(err) };
  }
  return respond(payload, cb);
}

function doPost(e) {
  var payload;
  try {
    var body = parseBody(e);
    var item = normalize(body);
    appendItem(item);
    payload = { ok: true, item: item };
  } catch (err) {
    payload = { ok: false, error: String(err) };
  }
  return respond(payload, '');
}

/* ── helpers ─────────────────────────────── */

function sheet() {
  var ss = SpreadsheetApp.openById(SPREADSHEET_ID);
  try {
    if (ss.getSpreadsheetTimeZone() !== 'Asia/Seoul') ss.setSpreadsheetTimeZone('Asia/Seoul');
  } catch (tzErr) {}
  var sh = ss.getSheetByName(SHEET_NAME) || ss.getActiveSheet();
  if (sh.getLastRow() === 0) {
    sh.getRange(1, 1, 1, 6).setValues([['id', 'category', 'author', 'title', 'memo', 'created_at']]);
  }
  return sh;
}

function readItems() {
  var sh = sheet();
  var last = sh.getLastRow();
  if (last < 2) return [];
  var lastCol = Math.max(sh.getLastColumn(), 6);
  var values = sh.getRange(2, 1, last - 1, lastCol).getValues();
  var out = [];
  for (var i = values.length - 1; i >= 0; i--) {          // 최신 글이 위로
    var r = values[i];
    if (!String(r[3] || '').trim()) continue;             // 제목 없는 행은 건너뜀
    var when = r[5];
    out.push({
      id: String(r[0] || ''),
      category: String(r[1] || '기타'),
      author: String(r[2] || ''),
      title: String(r[3] || ''),
      memo: String(r[4] || ''),
      created_at: (when instanceof Date) ? Utilities.formatDate(when, 'Asia/Seoul', 'yyyy-MM-dd HH:mm') : String(when || '')
    });
    if (out.length >= MAX_ITEMS) break;
  }
  return out;
}

function appendItem(item) {
  var sh = sheet();
  var row = sh.getLastRow() + 1;
  sh.getRange(row, 1, 1, 6).setValues([[
    item.id, item.category, item.author, item.title, item.memo, item.created_at
  ]]);
  sh.getRange(row, 1).setNumberFormat('@');                // id는 텍스트로 유지
  sh.getRange(row, 6).setNumberFormat('yyyy-mm-dd hh:mm');
}

function parseBody(e) {
  if (e && e.postData && e.postData.contents) {
    try { return JSON.parse(e.postData.contents); } catch (x) {}
  }
  if (e && e.parameter) return e.parameter;
  return {};
}

function normalize(b) {
  var CATS = { '식당': 1, '가볼 곳': 1, '쇼핑': 1, '기타': 1 };
  var category = txt(b.category, 20) || '기타';
  if (!CATS[category]) category = '기타';
  var author = txt(b.author, 16);
  var title = txt(b.title, 80);
  var memo = txt(b.memo, 300);
  if (!author) throw new Error('이름을 적어 주세요.');
  if (!title) throw new Error('어디 / 무엇을 적어 주세요.');
  return {
    id: Utilities.getUuid(),
    category: category,
    author: author,
    title: title,
    memo: memo,
    created_at: new Date()
  };
}

function txt(v, max) {
  var s = (v === null || v === undefined) ? '' : String(v);
  s = s.replace(/[\u0000-\u001F\u007F]/g, ' ').replace(/\s+/g, ' ').trim();
  if (s.charAt(0) === '=') s = '＝' + s.slice(1);   // 수식으로 해석되지 않게
  if (s.length > max) s = s.slice(0, max);
  return s;
}

function nowKst() {
  return Utilities.formatDate(new Date(), 'Asia/Seoul', 'yyyy-MM-dd HH:mm');
}

function safeCallback(cb) {
  cb = String(cb || '');
  return /^[A-Za-z_$][A-Za-z0-9_$]*(\.[A-Za-z_$][A-Za-z0-9_$]*)*$/.test(cb) ? cb : '';
}

function respond(payload, cb) {
  var json = JSON.stringify(payload);
  if (cb) {
    return ContentService.createTextOutput(cb + '(' + json + ');')
      .setMimeType(ContentService.MimeType.JAVASCRIPT);
  }
  return ContentService.createTextOutput(json).setMimeType(ContentService.MimeType.JSON);
}
