/**
 * 한밤의 박물관: 모든 태블릿이 함께 쓰는 랭킹
 * 구글 스프레드시트의 [확장 프로그램 > Apps Script]에 붙여 넣어 사용합니다.
 * 기록은 이 스프레드시트의 '기록' 시트에 한 줄씩 쌓입니다. 줄을 지우면 랭킹에서도 사라집니다.
 */
var SHEET = '기록';
var HEAD = ['저장 시각', '반', '번호', '기록(초)', '힌트', '오답', '기록 ID'];

function doGet() {
  return HtmlService.createHtmlOutputFromFile('index')
    .setTitle('한밤의 박물관')
    .addMetaTag('viewport', 'width=device-width, initial-scale=1');
}

function sheet_() {
  var book = SpreadsheetApp.getActiveSpreadsheet();
  var s = book.getSheetByName(SHEET);
  if (!s) {
    s = book.insertSheet(SHEET);
    s.appendRow(HEAD);
    s.setFrozenRows(1);
  }
  return s;
}

function int_(v, min, max) {
  v = Math.floor(Number(v));
  if (!(v >= min && v <= max)) throw new Error('기록 형식이 올바르지 않습니다.');
  return v;
}

/** 탈출한 태블릿이 부르는 함수. 저장한 뒤 최신 랭킹을 돌려준다. 같은 기록이 두 번 와도 한 번만 저장한다. */
function submitRecord(r) {
  var id = 'id' + String(r.id || '').replace(/[^a-z0-9]/gi, '').slice(0, 24);
  var row = [new Date(), int_(r.c, 1, 15), int_(r.n, 1, 40), int_(r.t, 1, 86400), int_(r.h, 0, 99), int_(r.w, 0, 9999), id];
  var lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try {
    var s = sheet_(), last = s.getLastRow();
    var ids = last > 1 ? s.getRange(2, 7, last - 1, 1).getValues() : [];
    if (!ids.some(function (x) { return x[0] === id; })) s.appendRow(row);
    SpreadsheetApp.flush();
    CacheService.getScriptCache().remove('rank');
  } finally {
    lock.releaseLock();
  }
  return getRanking();
}

/** 학생마다 가장 빠른 기록 하나씩을 빠른 순서로 돌려준다. */
function getRanking() {
  var cache = CacheService.getScriptCache(), hit = cache.get('rank');
  if (hit) return JSON.parse(hit);
  var s = sheet_(), last = s.getLastRow(), best = {};
  var rows = last > 1 ? s.getRange(2, 1, last - 1, 7).getValues() : [];
  rows.forEach(function (x) {
    if (x[1] === '' || x[3] === '') return;
    var r = { c: Number(x[1]), n: Number(x[2]), t: Number(x[3]) }, k = r.c + '-' + r.n;
    if (!best[k] || r.t < best[k].t) best[k] = r;
  });
  var list = Object.keys(best).map(function (k) { return best[k]; });
  list.sort(function (a, b) { return a.t - b.t; });
  try { cache.put('rank', JSON.stringify(list), 5); } catch (e) {}
  return list;
}
