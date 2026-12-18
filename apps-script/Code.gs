/**
 * 코스트코 스캔 수신 — 상품작업실 시트에 붙이는 Apps Script 웹앱.
 *
 * 하는 일
 *   - save : 폰에서 보낸 (상품번호 ↔ 바코드) 를 '스캔수신' 탭에 한 줄씩 쌓는다. 같은 id 는 한 번만 쌓는다.
 *            되돌리기(cancel)는 줄을 지우지 않고 '상태' 칸에 '취소' 로 적는다.
 *   - index: '상품마스터' 탭에서 소싱처가 costco 인 상품의 (상품번호, 바코드, 상품명) 목록을 돌려준다(읽기만 함).
 *   - ping : 연결 확인.
 *   매장 재촬영 (상품작업실 검수 화면 → 폰 촬영 목록)
 *   - shot_put : PC 검수 화면이 보낸 (상품번호, 상품명, 검수상태, 메모, 작은 썸네일)을 '촬영목록' 탭에 상품번호 기준으로 넣거나 고친다.
 *   - shot_list: '촬영목록'을 돌려준다. 기본은 재촬영·정보확인만, all 이면 전부(PC 가 촬영 결과를 다시 읽을 때).
 *   - photo_put: 폰에서 찍은 사진 한 장을 구글 드라이브 '<루트>/<상품번호>/' 폴더에 올리고 촬영장수를 센다. 같은 id 는 한 번만 올린다.
 *   - shot_note: 매장에서 적은 메모를 '현장메모' 칸에 덧붙인다.
 *   매장 상품 등록·조회
 *   - catalog : 소싱처(costco·star…)와 상품번호별로 지금까지 모은 것(상품마스터 등록·바코드·가공 사진·검수·매장 사진)을 한 번에 돌려준다. 폰이 와이파이에서 받아 두고 매장에서 오프라인으로 찾는다.
 *   - ocr     : 바코드면·가격표 사진(작게 줄인 것)에서 상품번호·상품명·바코드 숫자를 Gemini 로 읽는다. 스크립트 속성 GEMINI_API_KEY 필요.
 *   - reg_put : 폰 '상품 등록'으로 묶은 (상품번호, 바코드, 상품명, 사진 장수)를 '매장등록' 탭에 쌓는다. 같은 id 는 한 번만.
 * '상품마스터' 탭은 읽기만 하고 고치지 않는다.
 *
 * 설치
 *   1. 시트 → 확장 프로그램 → Apps Script → 이 파일 내용을 붙여넣기
 *   2. 프로젝트 설정(톱니) → 스크립트 속성 → SCAN_KEY 에 원하는 비밀키 입력
 *   3. 배포 → 새 배포 → 유형: 웹 앱, 실행: 나, 액세스: 모든 사용자 → 배포 후 나온 /exec 주소를 앱 설정에 입력
 *   (선택) 스크립트 속성 GEMINI_API_KEY 에 Gemini API 키를 넣으면 '상품 등록'에서 사진 속 상품번호·상품명을 글자로 읽는다.
 *   (선택) 스크립트 속성 PHOTO_FOLDER_ID 에 드라이브 폴더 id 를 넣으면 그 아래에 상품번호 폴더를 만든다.
 *          비워 두면 내 드라이브에 '코스트코 매장촬영' 폴더를 만들어 쓴다.
 *   이 파일을 고친 뒤에는 배포 → 배포 관리 → 수정 → 버전: 새 버전 으로 다시 배포해야 반영된다.
 *   사진 업로드(photo_put)는 드라이브 권한이 필요해 처음 한 번 권한 승인 창이 뜬다.
 */
var MASTER_TAB = '상품마스터';
var INBOX_TAB = '스캔수신';
var INBOX_HEAD = ['수신시각', 'id', '스캔시각', '상품번호', '바코드', '입력', '구분', '상태'];
var SHOT_TAB = '촬영목록';
var SHOT_HEAD = ['상품번호', '상품명', '검수상태', '메모', '썸네일', '검수시각', '촬영상태', '촬영장수', '드라이브폴더', '마지막촬영', '현장메모', '올린사진id', '가공상태'];
var REG_TAB = '매장등록';
var REG_HEAD = ['수신시각', 'id', '등록시각', '상품번호', '바코드', '상품명', '사진장수', '읽은방법'];
var OCR_MODEL = 'gemini-flash-latest';
var SHOT_OPEN = { '재촬영': 1, '정보확인': 1 };

function doPost(e) {
  var out;
  try {
    var body = JSON.parse(e.postData.contents || '{}');
    var key = PropertiesService.getScriptProperties().getProperty('SCAN_KEY');
    if (!key || body.key !== key) throw new Error('key');
    if (body.action === 'save') out = save_(body.rows || []);
    else if (body.action === 'index') out = index_();
    else if (body.action === 'shot_put') out = shotPut_(body.rows || []);
    else if (body.action === 'shot_list') out = shotList_(!!body.all);
    else if (body.action === 'photo_put') out = photoPut_(body);
    else if (body.action === 'shot_note') out = shotNote_(body);
    else if (body.action === 'catalog') out = catalog_();
    else if (body.action === 'ocr') out = ocr_(body);
    else if (body.action === 'reg_put') out = regPut_(body.rows || []);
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

/* ---------- 매장 재촬영 ---------- */

function shotSheet_() {
  var book = SpreadsheetApp.getActive();
  var sh = book.getSheetByName(SHOT_TAB);
  if (!sh) {
    sh = book.insertSheet(SHOT_TAB);
    sh.getRange(1, 1, 1, SHOT_HEAD.length).setValues([SHOT_HEAD]);
    sh.setFrozenRows(1);
    sh.getRange('A:A').setNumberFormat('@');
  }
  return sh;
}

// 머리글 이름 → 열 번호(1부터). 사람이 열 순서를 바꿔도 이름으로 찾는다.
function shotCols_(sh) {
  var head = sh.getRange(1, 1, 1, sh.getLastColumn()).getValues()[0];
  var missing = SHOT_HEAD.filter(function (h) { return head.indexOf(h) < 0; });
  if (missing.length) {
    sh.getRange(1, head.length + 1, 1, missing.length).setValues([missing]);
    head = head.concat(missing);
  }
  var c = {};
  head.forEach(function (h, i) { c[h] = i + 1; });
  return c;
}

function shotRows_(sh, c) {
  var last = sh.getLastRow();
  var where = {};
  if (last > 1) sh.getRange(2, c['상품번호'], last - 1, 1).getDisplayValues().forEach(function (r, i) {
    var no = String(r[0]).trim();
    if (no) where[no] = i + 2;
  });
  return where;
}

function cleanNo_(v) { return String(v || '').replace(/\D/g, '').slice(0, 12); }

function shotPut_(rows) {
  var lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try {
    var sh = shotSheet_(), c = shotCols_(sh), where = shotRows_(sh, c), now = new Date(), saved = [];
    rows.slice(0, 500).forEach(function (r) {
      var no = cleanNo_(r.no);
      var status = String(r.status || '');
      if (!no || ['통과', '재촬영', '정보확인', ''].indexOf(status) < 0) return;
      var thumb = String(r.thumb || '');
      if (thumb.length > 45000 || (thumb && thumb.indexOf('data:image/') !== 0)) thumb = '';   // 셀 한 칸은 5만 자까지
      var row = where[no];
      if (!row) {
        row = sh.getLastRow() + 1;
        where[no] = row;
        sh.getRange(row, c['상품번호']).setNumberFormat('@').setValue(no);
      }
      sh.getRange(row, c['상품명']).setValue(String(r.name || '').slice(0, 120));
      sh.getRange(row, c['검수상태']).setValue(status);
      sh.getRange(row, c['메모']).setValue(String(r.memo || '').slice(0, 500));
      if (r.have !== undefined) sh.getRange(row, c['가공상태']).setValue(String(r.have || '').slice(0, 100));
      if (thumb) sh.getRange(row, c['썸네일']).setValue(thumb);
      sh.getRange(row, c['검수시각']).setValue(now);
      saved.push(no);
    });
    return { ok: true, saved: saved };
  } finally {
    lock.releaseLock();
  }
}

function shotList_(all) {
  var sh = SpreadsheetApp.getActive().getSheetByName(SHOT_TAB);
  if (!sh || sh.getLastRow() < 2) return { ok: true, items: [] };
  var values = sh.getDataRange().getDisplayValues(), head = values[0];
  var g = function (row, name) { var i = head.indexOf(name); return i < 0 ? '' : row[i]; };
  var bcs = barcodesByNo_();
  var items = [];
  for (var i = 1; i < values.length; i++) {
    var row = values[i], no = cleanNo_(g(row, '상품번호')), status = g(row, '검수상태');
    if (!no || (!all && !SHOT_OPEN[status])) continue;
    items.push({
      no: no, name: g(row, '상품명'), status: status, memo: g(row, '메모'), thumb: all ? '' : g(row, '썸네일'),
      at: g(row, '검수시각'), shot: g(row, '촬영상태'), shots: Number(g(row, '촬영장수')) || 0,
      folder: g(row, '드라이브폴더'), lastShot: g(row, '마지막촬영'), note: g(row, '현장메모'), bc: bcs[no] || []
    });
  }
  return { ok: true, items: items };
}

// 상품번호 → 바코드 목록 (상품마스터 + 스캔수신). 폰에서 바코드를 찍으면 촬영 목록의 상품을 바로 연다.
function barcodesByNo_() {
  var out = {};
  var add = function (no, bc) {
    no = cleanNo_(no); bc = String(bc || '').replace(/\D/g, '');
    if (!no || !bc) return;
    out[no] = out[no] || [];
    if (out[no].indexOf(bc) < 0) out[no].push(bc);
  };
  var book = SpreadsheetApp.getActive();
  var m = book.getSheetByName(MASTER_TAB);
  if (m && m.getLastRow() > 1) {
    var v = m.getDataRange().getDisplayValues(), h = v[0], cNo = h.indexOf('소싱처상품번호'), cBc = h.indexOf('바코드'), cSrc = h.indexOf('소싱처');
    if (cNo >= 0 && cBc >= 0) for (var i = 1; i < v.length; i++) {
      if (cSrc >= 0 && String(v[i][cSrc]).toLowerCase() !== 'costco') continue;
      add(v[i][cNo], v[i][cBc]);
    }
  }
  var s = book.getSheetByName(INBOX_TAB);
  if (s && s.getLastRow() > 1) {
    s.getRange(2, 4, s.getLastRow() - 1, 5).getDisplayValues().forEach(function (r) {
      if (r[4] !== '취소') add(r[0], r[1]);
    });
  }
  return out;
}

function photoRoot_() {
  var props = PropertiesService.getScriptProperties();
  var id = props.getProperty('PHOTO_FOLDER_ID');
  if (id) {
    try { return DriveApp.getFolderById(id); } catch (e) { /* 지워졌으면 새로 만든다 */ }
  }
  var it = DriveApp.getRootFolder().getFoldersByName('코스트코 매장촬영');
  var root = it.hasNext() ? it.next() : DriveApp.getRootFolder().createFolder('코스트코 매장촬영');
  props.setProperty('PHOTO_FOLDER_ID', root.getId());
  return root;
}

function productFolder_(root, no) {
  var it = root.getFoldersByName(no);
  return it.hasNext() ? it.next() : root.createFolder(no);
}

function photoPut_(b) {
  var no = cleanNo_(b.no), id = String(b.id || '').replace(/[^\w-]/g, '').slice(0, 40);
  if (!no || !id || !b.data) throw new Error('bad photo');
  var mime = /^image\/(jpeg|png|heic|heif|webp)$/.test(String(b.mime)) ? String(b.mime) : 'image/jpeg';
  var ext = { 'image/jpeg': 'jpg', 'image/png': 'png', 'image/heic': 'heic', 'image/heif': 'heif', 'image/webp': 'webp' }[mime];
  var at = String(b.at || '').replace(/[^\dT]/g, '').slice(0, 15) || Utilities.formatDate(new Date(), 'Asia/Seoul', "yyyyMMdd'T'HHmmss");
  var role = String(b.role || '').replace(/[^\w가-힣]/g, '').slice(0, 10);
  var name = no + '_' + (role ? role + '_' : '') + at + '_' + id + '.' + ext;
  var lock = LockService.getScriptLock();
  lock.waitLock(30000);
  try {
    var folder = productFolder_(photoRoot_(), no);
    var exists = folder.getFilesByName(name).hasNext();
    if (!exists) folder.createFile(Utilities.newBlob(Utilities.base64Decode(String(b.data)), mime, name));
    var sh = shotSheet_(), c = shotCols_(sh), where = shotRows_(sh, c), row = where[no];
    if (!row) {
      row = sh.getLastRow() + 1;
      sh.getRange(row, c['상품번호']).setNumberFormat('@').setValue(no);
    }
    var ids = String(sh.getRange(row, c['올린사진id']).getValue() || '').split(',').filter(String);
    if (ids.indexOf(id) < 0) ids.push(id);
    sh.getRange(row, c['올린사진id']).setValue(ids.slice(-200).join(','));
    sh.getRange(row, c['촬영장수']).setValue(ids.length);
    sh.getRange(row, c['촬영상태']).setValue('촬영완료');
    sh.getRange(row, c['드라이브폴더']).setValue(folder.getUrl());
    sh.getRange(row, c['마지막촬영']).setValue(new Date());
    return { ok: true, id: id, folder: folder.getUrl(), shots: ids.length, dup: exists };
  } finally {
    lock.releaseLock();
  }
}

function shotNote_(b) {
  var no = cleanNo_(b.no), text = String(b.text || '').trim().slice(0, 500);
  if (!no) throw new Error('bad no');
  var lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try {
    var sh = shotSheet_(), c = shotCols_(sh), row = shotRows_(sh, c)[no];
    if (!row) throw new Error('촬영목록에 없는 상품번호');
    if (text) {
      var old = String(sh.getRange(row, c['현장메모']).getValue() || '');
      var stamp = Utilities.formatDate(new Date(), 'Asia/Seoul', 'MM-dd HH:mm');
      sh.getRange(row, c['현장메모']).setValue((old ? old + '\n' : '') + stamp + ' ' + text);
    }
    if (b.done) sh.getRange(row, c['촬영상태']).setValue('확인완료');
    return { ok: true };
  } finally {
    lock.releaseLock();
  }
}

/* ---------- 매장 상품 등록·조회 ---------- */

function catalog_() {
  var book = SpreadsheetApp.getActive(), by = {};
  // 소싱처별로 따로 센다 (코스트코 상품번호와 스타배송 상품코드가 겹칠 수 있어서). 상품마스터 밖의 탭은 모두 코스트코.
  var get = function (no, src) { no = cleanNo_(no); if (!no) return null; src = src || 'costco'; var k = src + ':' + no; return by[k] = by[k] || { no: no, src: src, bc: [] }; };
  var addBc = function (it, bc) { bc = String(bc || '').replace(/\D/g, ''); if (it && bc && it.bc.indexOf(bc) < 0) it.bc.push(bc); };
  var m = book.getSheetByName(MASTER_TAB);
  if (m && m.getLastRow() > 1) {
    var v = m.getDataRange().getDisplayValues(), h = v[0], col = function (n) { return h.indexOf(n); };
    var cNo = col('소싱처상품번호'), cSrc = col('소싱처');
    if (cNo >= 0) for (var i = 1; i < v.length; i++) {
      var src = cSrc >= 0 ? String(v[i][cSrc]).trim().toLowerCase() : 'costco';
      var it = get(v[i][cNo], src || 'etc'); if (!it) continue;
      var g = function (n) { var k = col(n); return k < 0 ? '' : String(v[i][k]).trim(); };
      it.sku = g('SKU'); it.mstatus = g('상태'); it.name = g('등록상품명') || g('원본상품명') || it.name || '';
      it.mainImg = !!g('대표이미지URL');
      addBc(it, g('바코드'));
    }
  }
  var s = book.getSheetByName(INBOX_TAB);
  if (s && s.getLastRow() > 1) s.getRange(2, 4, s.getLastRow() - 1, 5).getDisplayValues().forEach(function (r) { if (r[4] !== '취소') addBc(get(r[0]), r[1]); });
  var t = book.getSheetByName(SHOT_TAB);
  if (t && t.getLastRow() > 1) {
    var w = t.getDataRange().getDisplayValues(), hh = w[0];
    for (var j = 1; j < w.length; j++) {
      var row = w[j], gg = function (n) { var k = hh.indexOf(n); return k < 0 ? '' : row[k]; };
      var x = get(gg('상품번호')); if (!x) continue;
      x.name = x.name || gg('상품명');
      x.review = gg('검수상태'); x.memo = gg('메모'); x.thumb = gg('썸네일'); x.have = gg('가공상태');
      x.shots = Number(gg('촬영장수')) || 0; x.note = gg('현장메모'); x.folder = gg('드라이브폴더');
    }
  }
  var r = book.getSheetByName(REG_TAB);
  if (r && r.getLastRow() > 1) r.getRange(2, 4, r.getLastRow() - 1, 3).getDisplayValues().forEach(function (q) {
    var y = get(q[0]); if (!y) return; addBc(y, q[1]); y.name = y.name || q[2]; y.reg = (y.reg || 0) + 1;
  });
  return { ok: true, at: new Date().toISOString(), items: Object.keys(by).map(function (k) { return by[k]; }) };
}

function ocr_(b) {
  var key = PropertiesService.getScriptProperties().getProperty('GEMINI_API_KEY');
  if (!key) throw new Error('no ocr key');
  var data = String(b.data || '');
  if (!data || data.length > 3000000) throw new Error('bad image');
  var prompt = '코스트코 코리아 매장에서 찍은 사진입니다(상품 바코드면과 한글 표시 스티커, 또는 진열대 가격표). ' +
    '보이는 그대로만 읽어 JSON 으로 답하세요. 추측하지 말고 안 보이면 빈 문자열.\n' +
    '{"item_no": 코스트코 상품번호(보통 5~7자리 숫자, 가격표 왼쪽 위나 스티커의 품번), "name": 한글 상품명(용량 포함), "barcode": 바코드 아래 숫자(8~14자리), "price": 가격 숫자}';
  var res = UrlFetchApp.fetch('https://generativelanguage.googleapis.com/v1beta/models/' + OCR_MODEL + ':generateContent', {
    method: 'post', contentType: 'application/json', muteHttpExceptions: true, headers: { 'x-goog-api-key': key },
    payload: JSON.stringify({
      contents: [{ parts: [{ text: prompt }, { inline_data: { mime_type: 'image/jpeg', data: data } }] }],
      generationConfig: { responseMimeType: 'application/json', temperature: 0 }
    })
  });
  if (res.getResponseCode() !== 200) throw new Error('ocr ' + res.getResponseCode());
  var j = JSON.parse(res.getContentText());
  var text = (((j.candidates || [])[0] || {}).content || {}).parts;
  text = text && text[0] && text[0].text || '{}';
  var o = {};
  try { o = JSON.parse(text); } catch (e) { o = {}; }
  return { ok: true, no: cleanNo_(o.item_no), name: String(o.name || '').slice(0, 120), bc: String(o.barcode || '').replace(/\D/g, '').slice(0, 14), price: String(o.price || '').replace(/[^\d]/g, '') };
}

function regPut_(rows) {
  var lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try {
    var book = SpreadsheetApp.getActive(), sh = book.getSheetByName(REG_TAB);
    if (!sh) {
      sh = book.insertSheet(REG_TAB);
      sh.getRange(1, 1, 1, REG_HEAD.length).setValues([REG_HEAD]);
      sh.setFrozenRows(1);
      sh.getRange('B:E').setNumberFormat('@');
    }
    var last = sh.getLastRow(), have = {};
    if (last > 1) sh.getRange(2, 2, last - 1, 1).getValues().forEach(function (r) { have[String(r[0])] = 1; });
    var now = new Date(), add = [], saved = [];
    rows.slice(0, 200).forEach(function (r) {
      var id = String(r.id || ''), no = cleanNo_(r.no);
      if (!id || !no) return;
      if (!have[id]) { add.push([now, id, String(r.at || ''), no, String(r.bc || '').replace(/\D/g, '').slice(0, 14), String(r.name || '').slice(0, 120), Number(r.photos) || 0, String(r.how || '').slice(0, 40)]); have[id] = 1; }
      saved.push(id);
    });
    if (add.length) {
      var start = sh.getLastRow() + 1;
      sh.getRange(start, 2, add.length, 4).setNumberFormat('@');
      sh.getRange(start, 1, add.length, REG_HEAD.length).setValues(add);
    }
    return { ok: true, saved: saved };
  } finally {
    lock.releaseLock();
  }
}
