/**
 * 코스트코 스캔 수신 — 상품작업실 시트에 붙이는 Apps Script 웹앱.
 *
 * 하는 일
 *   - save : 폰에서 보낸 (상품번호 ↔ 바코드) 를 '스캔수신' 탭에 한 줄씩 쌓는다. 같은 id 는 한 번만 쌓는다.
 *            되돌리기(cancel)는 줄을 지우지 않고 '상태' 칸에 '취소' 로 적는다.
 *   - index: '상품마스터' 탭에서 소싱처가 costco 인 상품의 (상품번호, 바코드, 상품명) 목록을 돌려준다(읽기만 함).
 *   - ping : 연결 확인.
 * '상품마스터' 탭은 읽기만 하고 고치지 않는다.
 *
 * 설치
 *   1. 시트 → 확장 프로그램 → Apps Script → 이 파일 내용을 붙여넣기
 *   2. 프로젝트 설정(톱니) → 스크립트 속성 → SCAN_KEY 에 원하는 비밀키 입력
 *   3. 배포 → 새 배포 → 유형: 웹 앱, 실행: 나, 액세스: 모든 사용자 → 배포 후 나온 /exec 주소를 앱 설정에 입력
 */
var MASTER_TAB = '상품마스터';
var INBOX_TAB = '스캔수신';
var INBOX_HEAD = ['수신시각', 'id', '스캔시각', '상품번호', '바코드', '입력', '구분', '상태'];

function doPost(e) {
  var out;
  try {
    var body = JSON.parse(e.postData.contents || '{}');
    var key = PropertiesService.getScriptProperties().getProperty('SCAN_KEY');
    if (!key || body.key !== key) throw new Error('key');
    if (body.action === 'save') out = save_(body.rows || []);
    else if (body.action === 'index') out = index_();
    else if (body.action === 'ping') out = { ok: true, sheet: SpreadsheetApp.getActive().getName() };
    else throw new Error('unknown action');
  } catch (err) {
    out = { ok: false, error: String(err && err.message || err) };
  }
  return ContentService.createTextOutput(JSON.stringify(out)).setMimeType(ContentService.MimeType.JSON);
}

function inbox_() {
  var book = SpreadsheetApp.getActive();
  var sh = book.getSheetByName(INBOX_TAB);
  if (!sh) {
    sh = book.insertSheet(INBOX_TAB);
    sh.getRange(1, 1, 1, INBOX_HEAD.length).setValues([INBOX_HEAD]);
    sh.setFrozenRows(1);
    sh.getRange('B:E').setNumberFormat('@');   // 바코드·상품번호가 숫자로 바뀌지 않게
  }
  return sh;
}

function save_(rows) {
  var lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try {
    var sh = inbox_();
    var last = sh.getLastRow();
    var ids = last > 1 ? sh.getRange(2, 2, last - 1, 1).getValues().map(function (r) { return String(r[0]); }) : [];
    var where = {};
    ids.forEach(function (id, i) { where[id] = i + 2; });
    var now = new Date();
    var add = [];
    var saved = [];
    rows.slice(0, 500).forEach(function (r) {
      var id = String(r.id || '');
      var no = String(r.no || '').replace(/\D/g, '');
      var bc = String(r.bc || '').replace(/\D/g, '');
      if (!id || !no || !bc || no.length > 8 || bc.length > 14) return;
      if (where[id]) {
        if (r.cancel) sh.getRange(where[id], 8).setValue('취소');
      } else {
        add.push([now, id, String(r.at || ''), no, bc, String(r.how || '').slice(0, 10), String(r.kind || '').slice(0, 10), r.cancel ? '취소' : '']);
        where[id] = -1;
      }
      saved.push(id);
    });
    if (add.length) {
      var start = sh.getLastRow() + 1;
      sh.getRange(start, 2, add.length, 4).setNumberFormat('@');
      sh.getRange(start, 1, add.length, INBOX_HEAD.length).setValues(add);
    }
    return { ok: true, saved: saved };
  } finally {
    lock.releaseLock();
  }
}

function index_() {
  var sh = SpreadsheetApp.getActive().getSheetByName(MASTER_TAB);
  if (!sh || sh.getLastRow() < 2) return { ok: true, items: [] };
  var values = sh.getDataRange().getDisplayValues();
  var head = values[0];
  var col = function (name) { return head.indexOf(name); };
  var cNo = col('소싱처상품번호'), cBc = col('바코드'), cSrc = col('소싱처'), cName = col('등록상품명'), cOrig = col('원본상품명');
  if (cNo < 0) return { ok: true, items: [] };
  var items = [];
  for (var i = 1; i < values.length; i++) {
    var row = values[i];
    if (cSrc >= 0 && String(row[cSrc]).toLowerCase() !== 'costco') continue;
    var no = String(row[cNo]).trim();
    if (!no) continue;
    items.push({ no: no, bc: cBc >= 0 ? String(row[cBc]).trim() : '', name: String((cName >= 0 && row[cName]) || (cOrig >= 0 && row[cOrig]) || '').slice(0, 60) });
  }
  return { ok: true, items: items };
}
