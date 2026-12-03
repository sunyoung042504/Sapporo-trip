/**
 * 삿포로 가족여행 「우리 가족 위시리스트」 — Apps Script 웹 앱 백엔드
 *
 * 배포: 배포 > 배포 관리 > 수정 > 새 버전  (기존 /exec URL 유지)
 *   - 다음 사용자로 실행: 나
 *   - 액세스 권한이 있는 사용자: 모든 사용자
 *
 * GET  /exec                     → {"ok":true,"items":[{id,category,author,title,memo,created_at,row}, ...]}
 * GET  /exec?callback=fn         → fn({...});  (JSONP, GitHub Pages에서 CORS 없이 읽기)
 *
 * POST /exec  (text/plain, JSON body)
 *   {"action":"add","category","author","title","memo"}                       → 새 행 추가
 *   {"action":"update","id","prevTitle","prevAuthor","category","author","title","memo"}
 *                                                                            → 기존 행 수정 (created_at 유지)
 *   {"action":"delete","id","row","prevTitle","prevAuthor"}                   → 기존 행 삭제
 *
 * 행 식별 규칙
 *   - id(UUID)가 넘어오면 그 id로만 찾는다. 없으면 다른 행을 건드리지 않고 "찾지 못함"으로 응답.
 *   - id가 없으면(예전에 손으로 넣은 행) row 힌트 → prevTitle(+prevAuthor) 순으로 찾는다.
 */

var SPREADSHEET_ID = '16rNGnwIqTjPVWbJz1ytOYo2tkrScLcDhpzSDjifO8sI';
var SHEET_NAME = '위시리스트';
var MAX_ITEMS = 300;
var CATS = { '식당': 1, '가볼 곳': 1, '쇼핑': 1, '기타': 1 };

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
    var action = String(body.action || 'add').toLowerCase();
    if (action === 'update' || action === 'edit') payload = updateItem(body);
    else if (action === 'delete' || action === 'remove') payload = deleteItem(body);
    else if (action === 'add') payload = addItem(body);
    else throw new Error('알 수 없는 요청이에요.');
  } catch (err) {
    payload = { ok: false, error: String(err) };
  }
  return respond(payload, '');
}

/* ── actions ─────────────────────────────── */

function addItem(b) {
  var item = normalize(b);
  appendItem(item);
  return { ok: true, action: 'add', item: item };
}

function updateItem(b) {
  var sh = sheet();
  var row = findRow(sh, b);
  if (!row) throw new Error('이 항목을 찾지 못했어요. 새로고침 후 다시 시도해 주세요.');
  var old = sh.getRange(row, 1, 1, 6).getValues()[0];
  var author = txt(b.author, 16) || String(old[2] || '');
  var title = txt(b.title, 80);
  var memo = txt(b.memo, 300);
  if (!author) throw new Error('이름을 적어 주세요.');
  if (!title) throw new Error('어디 / 무엇을 적어 주세요.');

  var item = {
    id: String(old[0] || '').trim() || Utilities.getUuid(),   // 예전 행이면 id를 새로 붙여 둔다
    category: pickCategory(b.category, old[1]),
    author: author,
    title: title,
    memo: memo,
    created_at: toKst(old[5]) || nowKst()
  };
  sh.getRange(row, 1, 1, 6).setNumberFormat('@');   // id·시각을 글자 그대로 저장
  sh.getRange(row, 1, 1, 6).setValues([[
    item.id, item.category, item.author, item.title, item.memo, item.created_at
  ]]);
  return { ok: true, action: 'update', row: row, item: item };
}

function deleteItem(b) {
  var sh = sheet();
  var row = findRow(sh, b);
  if (!row) throw new Error('이 항목을 찾지 못했어요. 새로고침 후 다시 시도해 주세요.');
  var old = sh.getRange(row, 1, 1, 6).getValues()[0];
  sh.deleteRow(row);
  return {
    ok: true,
    action: 'delete',
    row: row,
    deleted: { id: String(old[0] || ''), title: String(old[3] || ''), author: String(old[2] || '') }
  };
}

/* ── helpers ─────────────────────────────── */

function sheet() {
  var ss = SpreadsheetApp.openById(SPREADSHEET_ID);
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
    out.push({
      id: String(r[0] || ''),
      category: String(r[1] || '기타'),
      author: String(r[2] || ''),
      title: String(r[3] || ''),
      memo: String(r[4] || ''),
      created_at: toKst(r[5]),
      row: i + 2                                        // 시트에서의 실제 행 번호(참고용)
    });
    if (out.length >= MAX_ITEMS) break;
  }
  return out;
}

function findRow(sh, b) {
  var last = sh.getLastRow();
  if (last < 2) return 0;

  var id = String(b.id || '').trim();
  if (id) {
    var ids = sh.getRange(2, 1, last - 1, 1).getValues();
    for (var i = ids.length - 1; i >= 0; i--) {
      if (String(ids[i][0] || '').trim() === id) return i + 2;
    }
    return 0;   // id를 넘겼는데 그 행이 없으면 다른 행을 지우지 않는다
  }

  var wantTitle = txt(b.prevTitle, 80) || txt(b.title, 80);
  if (!wantTitle) return 0;
  var wantAuthor = txt(b.prevAuthor, 16) || txt(b.author, 16);
  var hint = Number(b.row) || 0;
  var rows = sh.getRange(2, 1, last - 1, 6).getValues();

  if (hint >= 2 && hint <= last) {
    var h = rows[hint - 2];
    if (String(h[3] || '') === wantTitle && (!wantAuthor || String(h[2] || '') === wantAuthor)) return hint;
  }
  for (var j = rows.length - 1; j >= 0; j--) {
    if (String(rows[j][3] || '') === wantTitle && (!wantAuthor || String(rows[j][2] || '') === wantAuthor)) return j + 2;
  }
  return 0;
}

function appendItem(item) {
  var sh = sheet();
  var row = sh.getLastRow() + 1;
  sh.getRange(row, 1, 1, 6).setNumberFormat('@');   // id·시각을 글자 그대로 저장
  sh.getRange(row, 1, 1, 6).setValues([[
    item.id, item.category, item.author, item.title, item.memo, item.created_at
  ]]);
}

function parseBody(e) {
  if (e && e.postData && e.postData.contents) {
    try { return JSON.parse(e.postData.contents); } catch (x) {}
  }
  if (e && e.parameter) return e.parameter;
  return {};
}

function normalize(b) {
  var category = pickCategory(b.category, '기타');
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
    created_at: nowKst()
  };
}

function pickCategory(v, fallback) {
  var s = txt(v, 20);
  if (s && CATS[s]) return s;
  var f = txt(fallback, 20);
  return (f && CATS[f]) ? f : '기타';
}

function txt(v, max) {
  var s = (v === null || v === undefined) ? '' : String(v);
  s = s.replace(/[\u0000-\u001F\u007F]/g, ' ').replace(/\s+/g, ' ').trim();
  if (s.charAt(0) === '=') s = '＝' + s.slice(1);   // 수식으로 해석되지 않게
  if (s.length > max) s = s.slice(0, max);
  return s;
}

function toKst(v) {
  if (v instanceof Date) return Utilities.formatDate(v, 'Asia/Seoul', 'yyyy-MM-dd HH:mm');
  return String(v === null || v === undefined ? '' : v);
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
