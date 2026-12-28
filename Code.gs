/**
 * 멈춘 학교 종: 모든 태블릿이 함께 쓰는 랭킹
 * 구글 스프레드시트의 [확장 프로그램 > Apps Script]에 붙여 넣어 사용합니다.
 * 기록은 이 스프레드시트의 '기록' 시트에 한 줄씩 쌓입니다. 줄을 지우면 랭킹에서도 사라집니다.
 */
var SHEET = '기록';
var HEAD = ['저장 시각', '반', '번호', '이름', '점수', '걸린 시간(초)', '힌트', '오답', '기록 ID'];

function doGet() {
  return HtmlService.createHtmlOutputFromFile('index')
    .setTitle('멈춘 학교 종')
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

/** 게임을 끝낸 태블릿이 부르는 함수. 저장한 뒤 최신 랭킹을 돌려준다. */
function submitRecord(r) {
  // 이름이 수식으로 해석되지 않도록 앞의 기호를 뗀다
  var name = String(r.name || '').replace(/[\r\n\t]/g, ' ').replace(/^[=+\-@'\s]+/, '').slice(0, 8);
  if (!name) name = '이름 없음';
  var id = String(r.id || '').replace(/[^a-z0-9]/gi, '').slice(0, 24);
  var row = [new Date(), int_(r.c, 1, 15), int_(r.n, 1, 40), name, int_(r.s, 100, 1600),
    int_(r.t, 0, 86400), int_(r.h, 0, 99), int_(r.w, 0, 9999), 'id' + id];
  var lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try {
    var s = sheet_(), last = s.getLastRow();
    var ids = last > 1 ? s.getRange(2, 9, last - 1, 1).getValues() : [];
    var dup = ids.some(function (x) { return x[0] === row[8]; });
    if (!dup) s.appendRow(row);
    SpreadsheetApp.flush();
    CacheService.getScriptCache().remove('rank');
  } finally {
    lock.releaseLock();
  }
  return getRanking();
}

/** 학생마다 가장 좋은 기록 하나씩을 돌려준다. */
function getRanking() {
  var cache = CacheService.getScriptCache(), hit = cache.get('rank');
  if (hit) return JSON.parse(hit);
  var s = sheet_(), last = s.getLastRow(), best = {};
  var rows = last > 1 ? s.getRange(2, 1, last - 1, 9).getValues() : [];
  rows.forEach(function (x) {
    if (x[1] === '' || x[4] === '') return;
    var r = { c: Number(x[1]), n: Number(x[2]), name: String(x[3]), s: Number(x[4]), t: Number(x[5]) };
    var k = r.c + '-' + r.n + '-' + r.name, b = best[k];
    if (!b || r.s > b.s || (r.s === b.s && r.t < b.t)) best[k] = r;
  });
  var list = Object.keys(best).map(function (k) { return best[k]; });
  list.sort(function (a, b) { return b.s - a.s || a.t - b.t; });
  list = list.slice(0, 500);
  try { cache.put('rank', JSON.stringify(list), 5); } catch (e) {}
  return list;
}
