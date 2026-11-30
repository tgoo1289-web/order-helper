/**
 * 매장 발주 기록 – 발주도우미 → 공유 시트 저장 / 공지 공유
 *
 * POST  { date: '2026-11-22', rows: [ {vendor:'여주농산', name:'레몬', qty:1, unit:'박스'}, ... ] }
 *   → 요청한 날짜 탭(M/D (요일))이 없으면 가장 최근 날짜 탭을 복제해
 *     수량(D)·단위(E) 칸만 비운 새 날짜 탭을 만들고,
 *     각 품목명을 B열에서 찾아 D열에 수량, E열에 단위를 써 넣는다.
 * POST  { action: 'add_notice', text: '내용', author: '이름(선택)' }
 *   → '공지' 탭에 한 줄 추가 (없으면 자동 생성)
 * POST  { action: 'delete_notice', id: '<공지 id>' }
 *   → '공지' 탭에서 해당 줄 삭제
 * GET   → 배포 상태 확인
 * GET   ?action=notices → 공지 목록(최신순) + 배포 상태
 *
 * 작업(할일) 공유 — '작업' 탭 (없으면 자동 생성)
 * GET   ?action=tasks → { ok, version, tasks: [{id, name, qty, unit, checked, updated}] }
 * POST  { action: 'save_tasks', tasks: [...] }   → 목록 전체 교체 (최초 이관·병합용)
 * POST  { action: 'add_task', task: { id, name, qty, unit, checked } }
 * POST  { action: 'update_task', id, name?, qty?, unit?, checked? }
 * POST  { action: 'delete_task', id }
 * POST  { action: 'reset_tasks' }                → 모든 작업의 체크·작업량만 비움 (목록·단위 유지)
 *
 * 재고조사 공유 — '재고조사' 탭 (없으면 자동 생성, 원가툴 2.매출원가표 재고 칸 순서로 121개 품목 고정)
 * GET   ?action=stock → { ok, version, stock: { rows:[{cell,group,vendor,name,qty,unit}],
 *                          extras:[{group,vendor,name,qty,unit}], updated, count } }
 * POST  { action: 'update_stock', cell|group+name, vendor, qty, unit, converted }
 *   → 원가툴 표의 해당 줄(또는 아래 추가 품목 구역)에 입력수량·입력단위·환산수량을 적는다. qty 0이면 비움.
 * POST  { action: 'delete_stock', cell|group+name }  → 그 품목 수량 비우기
 * POST  { action: 'save_stock', rows: [...], mode: 'fill'|'replace' }  → 여러 품목 한꺼번에 (폰에만 있던 수량 첫 업로드)
 * POST  { action: 'reset_stock' }                → 입력수량·단위·환산수량만 비움 (표는 그대로)
 */
var TIMEZONE = 'Asia/Seoul';
var DAYS = ['일', '월', '화', '수', '목', '금', '토'];
var QTY_COL = 4;   // D열 수량
var UNIT_COL = 5;  // E열 단위
var EXTRA_LABEL = '추가 발주';

var NOTICE_SHEET = '공지';
var NOTICE_HEADER = ['id', '시각', '내용', '작성자'];
var NOTICE_MAX_LEN = 1000;

var TASK_SHEET = '작업';
var TASK_HEADER = ['id', '작업명', '작업량', '단위', '체크', '갱신'];
var TASK_NAME_MAX = 60;

var STOCK_SHEET = '재고조사';
/* 원가툴 '2.매출원가표' 재고 칸 순서 (M 블록 → U 블록 → AC 블록, 행 순서)
   [셀, 구분, 거래처, 품목명, 원가툴 기준] */
var STOCK_BASE = [
  ['M4', '육류', '태운미트', '항정살', '1kg'],
  ['M5', '육류', '태운미트', '돈민찌', '1kg'],
  ['M6', '육류', '금옥축산', '한우대창', '1kg'],
  ['M7', '육류', '태운미트', '닭정육', '1kg'],
  ['M8', '육류', '태운미트', '등심', '1kg'],
  ['M9', '육류', '태운미트', '안심', '1kg'],
  ['M10', '육류', '태운미트', '삼겹살', '1kg'],
  ['M12', '청량', '청량', '냉동키위', '1kg'],
  ['M13', '청량', '청량', '디벨라파스타면', '500g'],
  ['M14', '청량', '청량', '소고기다시다', '2kg'],
  ['M15', '청량', '청량', '참기름', '1kg'],
  ['M16', '청량', '청량', '베트남고추', '1kg'],
  ['M17', '청량', '청량', '쿠킹크림', '1L'],
  ['M18', '청량', '청량', '올리브오일', '5L'],
  ['M19', '청량', '청량', '파마산치즈', '1kg'],
  ['M23', '청량', '청량', '통깨', '1kg'],
  ['M24', '청량', '청량', '굵은후추', '400g'],
  ['M25', '청량', '청량', '생와사비', '700g'],
  ['M26', '청량', '청량', '돈부리노타래', '1.8L'],
  ['M27', '청량', '청량', '시치미', '240g'],
  ['M28', '청량', '청량', '초밥소스', '1.8L'],
  ['M29', '청량', '청량', '백설탕', '3kg'],
  ['M30', '청량', '청량', '고춧가루', '1kg'],
  ['M31', '청량', '청량', '우동다시', '1.8L'],
  ['M32', '청량', '청량', '치킨부용', '800g'],
  ['M33', '청량', '청량', '조미유부', '60ea'],
  ['M34', '청량', '청량', '초생강', '1kg'],
  ['M35', '청량', '청량', '이온물엿', '8kg'],
  ['M36', '청량', '청량', '갈아만든배', '1.5L'],
  ['M37', '청량', '청량', '기꼬만간장', '18L'],
  ['M38', '청량', '청량', '김밥용우엉', '1kg'],
  ['M39', '청량', '청량', '꽃소금', '3kg'],
  ['M40', '청량', '청량', '빵가루', '2kg'],
  ['M41', '청량', '청량', '두반장', '2.4kg'],
  ['M42', '청량', '청량', '미림', '1.8L'],
  ['M43', '청량', '청량', '케찹', '3.3.kg'],
  ['M44', '청량', '청량', '빙초산', '400ml'],
  ['M45', '청량', '청량', '생기리다이꽁', '1kg'],
  ['M46', '청량', '청량', '신화당', '50g'],
  ['M47', '청량', '청량', '돈까스소스', '2.1L'],
  ['M48', '청량', '청량', '메기치킨스탁', '1.2kg'],
  ['M49', '청량', '청량', '캐슈넛', '1kg'],
  ['M50', '청량', '청량', '파인애플캔', '3kg'],
  ['M51', '청량', '청량', '환만식초', '1.8L'],
  ['M52', '청량', '청량', '굴소스파우치', '2kg'],
  ['M53', '청량', '청량', '슬라이스치즈', '100ea'],
  ['M54', '청량', '청량', '우스타', '355g'],
  ['M55', '청량', '청량', '밧타믹스', '20kg'],
  ['M56', '청량', '청량', 'a1스테이크소스', '283g'],
  ['M57', '청량', '청량', '식빵', '18ea'],
  ['M58', '청량', '청량', '가라아게밧타', '1kg'],
  ['M59', '청량', '청량', '치킨튀김가루', '5kg'],
  ['M60', '청량', '청량', '홀피클', '2kg'],
  ['M61', '청량', '청량', '푸로찜', '1kg'],
  ['M62', '청량', '청량', '순후추', '200g'],
  ['M63', '청량', '청량', '맛소금', '2kg'],
  ['M64', '청량', '청량', '마늘종', '4kg'],
  ['M65', '청량', '청량', '참깨드레싱', '1kg'],
  ['M66', '청량', '청량', '마요네즈스타우트팩', '3.2kg'],
  ['M67', '청량', '청량', '3배사과식초', '1.8L'],
  ['M68', '청량', '청량', '디종머스타드', '900g'],
  ['M69', '청량', '청량', '토마토홀', '2.4kg'],
  ['M70', '청량', '청량', '데미그라스', '3kg'],
  ['M71', '청량', '청량', '앵커버터', '454g'],
  ['M72', '청량', '청량', '유자청', '2kg'],
  ['M73', '청량', '청량', '홀그레인머스타드', '820g'],
  ['M74', '청량', '청량', '미원', '3kg'],
  ['M75', '청량', '청량', '미소된장', '1kg'],
  ['U4', '여주농산', '여주농산', '레몬', '1ea'],
  ['U5', '여주농산', '여주농산', '알밥용김치', '10kg'],
  ['U6', '여주농산', '여주농산', '마늘', '1kg'],
  ['U7', '여주농산', '여주농산', '양파', '1kg'],
  ['U8', '여주농산', '여주농산', '쪽파', '1kg'],
  ['U9', '여주농산', '여주농산', '대파', '1kg'],
  ['U10', '여주농산', '여주농산', '숙주', '4kg'],
  ['U11', '여주농산', '여주농산', '오크리프', '2kg'],
  ['U12', '여주농산', '여주농산', '청양고추', '1kg'],
  ['U13', '여주농산', '여주농산', '청오이', '10kg'],
  ['U14', '여주농산', '여주농산', '특란', '30ea'],
  ['U15', '여주농산', '여주농산', '쌀', '20kg'],
  ['U16', '여주농산', '여주농산', '무', '20kg'],
  ['U17', '여주농산', '여주농산', '양배추', '2kg'],
  ['U18', '여주농산', '여주농산', '방울토마토', '1kg'],
  ['U19', '여주농산', '여주농산', '깻잎', '1'],
  ['U24', '수산', 'osk수산', '노바시새우', '20ea'],
  ['U25', '수산', 'osk수산', '김밥용김', '50ea'],
  ['U26', '수산', 'osk수산', '눈다랑어참블럭', '1kg'],
  ['U27', '수산', 'osk수산', '빵가루새우', '20ea'],
  ['U28', '수산', '제이유수산', '붕장어', '20kg'],
  ['U35', '소스류', '소스', '초양파', 'kg'],
  ['U36', '소스류', '소스', '대창소스', 'ml'],
  ['U37', '소스류', '소스', '지소스', 'ml'],
  ['U38', '소스류', '소스', '다시마끼', 'ea'],
  ['U39', '소스류', '소스', '밥소스', 'ml'],
  ['U40', '소스류', '소스', '코울슬로', 'ml'],
  ['U41', '소스류', '소스', '카츠소스', 'kg'],
  ['U42', '소스류', '소스', '크림', 'ml'],
  ['U43', '소스류', '소스', '장어소스', 'ea'],
  ['U44', '소스류', '소스', '마제소스', 'kg'],
  ['U45', '소스류', '소스', '마제고명', 'kg'],
  ['U46', '소스류', '소스', '김치찌개', 'ml'],
  ['U47', '소스류', '소스', '피클', 'kg'],
  ['U48', '소스류', '소스', '쯔유', 'ml'],
  ['U49', '소스류', '소스', '장국', 'ml'],
  ['U50', '소스류', '소스', '스탁', 'ml'],
  ['U51', '소스류', '소스', '유자드레싱', 'g'],
  ['U52', '소스류', '소스', '마구로소스', 'g'],
  ['U53', '소스류', '소스', '가라아게물', 'g'],
  ['AC4', '인터넷발주', '인터넷발주', '후리가케', '500g'],
  ['AC5', '인터넷발주', '인터넷발주', '감뽀', '1kg'],
  ['AC6', '인터넷발주', '인터넷발주', '우스구찌', '1.8L'],
  ['AC7', '인터넷발주', '인터넷발주', '가쓰오부시', '500g'],
  ['AC20', '주류/음료', '코카콜라', '제로스프라이트', '1ea'],
  ['AC21', '주류/음료', '코카콜라', '콜라', '1ea'],
  ['AC22', '주류/음료', '코카콜라', '제로콜라', '1ea'],
  ['AC23', '주류/음료', '코카콜라', '스프라이트', '1ea'],
  ['AC24', '주류/음료', '대진주류', '백화수복', '1.8L'],
  ['AC25', '주류/음료', '대진주류', '오키나와생맥주', '20L'],
  ['AC26', '주류/음료', '대진주류', '테라', '500ml'],
  ['AC38', '식용유/김', '식용유', '식용유', '18L'],
  ['AC39', '식용유/김', '만전김', '생김실채', '100g']
];

var STOCK_HEAD = ['블록/셀', '거래처', '품목명', '환산수량(원가툴용)', '원가툴 기준', '입력수량(원본)', '입력단위'];
var STOCK_COL = { cell: 1, vendor: 2, name: 3, conv: 4, base: 5, qty: 6, unit: 7 };
var STOCK_LAYOUT_VERSION = '2';
var STOCK_LAYOUT_CELL = 'Z1';          // 레이아웃 판 표시 (표 밖)
var STOCK_EXTRA_MARK = '📌 원가툴 미포함';
var STOCK_EXTRA_LABEL = STOCK_EXTRA_MARK + ' 추가 품목 (원가툴 2.매출원가표에 없는 품목 — 여기에 따로 모음)';
var STOCK_EXTRA_HEAD = ['구분', '거래처', '품목명', '—', '—', '입력수량', '입력단위'];
var STOCK_NOTE_CELL = 'I1';

/* 구역 안에서 원가툴 행 번호가 비는 자리 (앱 목록에 없는 품목 / 빈 줄)
   → 회색 자리 줄로 넣어 붙여넣기 할 때 행이 밀리지 않게 한다. */
var STOCK_FILL = {
  '청량': [['M20', '현미식초'], ['M21', '연두'], ['M22', '우유']],
  '수산': [['U29', '카다이프새우'], ['U30', '']],
  '인터넷발주': [['AC8', '잠봉'], ['AC9', '타카나']],
  '주류/음료': [['AC27', '아사히 생']]
};



function doGet(e) {
  try {
    var action = (e && e.parameter && e.parameter.action) || '';
    if (action === 'notices' || action === 'list_notices') {
      return out_({ ok: true, service: 'order-helper', version: 9, notices: readNotices_() });
    }
    if (action === 'tasks' || action === 'list_tasks' || action === 'getTasks') {
      return out_({ ok: true, service: 'order-helper', version: 9, tasks: readTasks_() });
    }
    if (action === 'stock' || action === 'list_stock' || action === 'getStock') {
      // 재구성 중인 시트를 반쯤 읽어 가지 않도록 읽기도 락 안에서
      var stockLock = LockService.getScriptLock();
      try { stockLock.waitLock(20000); } catch (lockErr) { }
      try {
        return out_({ ok: true, service: 'order-helper', version: 9, stock: readStock_() });
      } finally {
        try { stockLock.releaseLock(); } catch (relErr) { }
      }
    }
    return out_({ ok: true, service: 'order-helper', version: 9 });
  } catch (err) {
    return out_({ ok: false, error: String(err) });
  }
}

function doPost(e) {
  try {
    var body = JSON.parse((e && e.postData && e.postData.contents) || '{}');
    var action = String(body.action || '');
    if (action === 'add_notice') return out_(addNotice_(body));
    if (action === 'delete_notice') return out_(deleteNotice_(body));
    if (action === 'save_tasks' || action === 'saveTasks') return out_(saveTasksAll_(body));
    if (action === 'add_task') return out_(addTask_(body));
    if (action === 'update_task') return out_(updateTask_(body));
    if (action === 'delete_task') return out_(deleteTask_(body));
    if (action === 'reset_tasks') return out_(resetTasks_(body));
    if (action === 'update_stock') return out_(updateStock_(body));
    if (action === 'delete_stock') return out_(deleteStock_(body));
    if (action === 'save_stock' || action === 'saveStock') return out_(saveStockAll_(body));
    if (action === 'reset_stock') return out_(resetStock_());
    return out_(saveRows_(body));
  } catch (err) {
    return out_({ ok: false, error: String(err) });
  }
}

/* ── 발주/재고 수량을 날짜 탭에 저장 ── */
function saveRows_(body) {
  var rows = Array.isArray(body.rows) ? body.rows : [];
  if (!rows.length) return { ok: false, error: 'rows 없음' };

  var now = new Date();
  var date = parseDate_(body.date, now);
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var created = false;
  var sheet = ss.getSheetByName(sheetName_(date));
  if (!sheet) {
    sheet = createDaySheet_(ss, date);
    created = true;
  }

  var idx = nameIndex_(sheet, 1, sheet.getLastRow(), 2);
  var filled = 0;
  var missing = [];

  rows.forEach(function (r) {
    var name = String((r && r.name) || '').trim();
    if (!name) return;
    var qty = Number(r.qty);
    if (!isFinite(qty)) qty = '';
    var unit = String((r && r.unit) || '');
    var row = idx[name];
    if (row) {
      sheet.getRange(row, QTY_COL).setValue(qty);
      sheet.getRange(row, UNIT_COL).setValue(unit);
      filled++;
    } else {
      missing.push({ vendor: String((r && r.vendor) || ''), name: name, qty: qty, unit: unit });
    }
  });

  if (missing.length) appendExtras_(sheet, missing);
  SpreadsheetApp.flush();

  return {
    ok: true,
    sheet: sheet.getName(),
    added: filled + missing.length,
    filled: filled,
    addedExtra: missing.length,
    created: created,
    notFound: missing.map(function (m) { return m.name; })
  };
}

/* ── 공지: 탭 확보(없으면 자동 생성) ── */
function noticeSheet_(create) {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var sh = ss.getSheetByName(NOTICE_SHEET);
  if (!sh && create) {
    sh = ss.insertSheet(NOTICE_SHEET, 0);
    var head = sh.getRange(1, 1, 1, NOTICE_HEADER.length);
    head.setValues([NOTICE_HEADER])
      .setFontWeight('bold')
      .setBackground('#d1d5db')
      .setHorizontalAlignment('center')
      .setVerticalAlignment('middle');
    sh.setFrozenRows(1);
    sh.setColumnWidth(1, 160);
    sh.setColumnWidth(2, 130);
    sh.setColumnWidth(3, 520);
    sh.setColumnWidth(4, 110);
    sh.getRange(1, 3).setHorizontalAlignment('left');
    sh.getRange(2, 3, sh.getMaxRows() - 1, 1).setWrap(true);
  }
  return sh;
}

function addNotice_(body) {
  var text = String(body.text || body.content || '').trim();
  if (!text) return { ok: false, error: '내용 없음' };
  if (text.length > NOTICE_MAX_LEN) text = text.slice(0, NOTICE_MAX_LEN);
  var author = String(body.author || '').trim().slice(0, 20);

  var lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try {
    var sh = noticeSheet_(true);
    var now = new Date();
    var id = String(now.getTime()) + '-' + Math.floor(Math.random() * 10000);
    var row = Math.max(sh.getLastRow() + 1, 2);
    sh.getRange(row, 1, 1, 4).setNumberFormat('@');
    sh.getRange(row, 1).setValue(id);
    sh.getRange(row, 2).setValue(formatStamp_(now));
    // '=' 로 시작하는 글도 수식이 아니라 글자로 저장
    sh.getRange(row, 3).setValue(/^[=+\-@]/.test(text) ? "'" + text : text);
    sh.getRange(row, 4).setValue(author);
    sh.getRange(row, 1, 1, 4).setVerticalAlignment('top');
    sh.setRowHeight(row, 24);
    SpreadsheetApp.flush();
    return { ok: true, notice: { id: id, time: formatStamp_(now), text: text, author: author } };
  } finally {
    lock.releaseLock();
  }
}

function deleteNotice_(body) {
  var id = String(body.id || '').trim();
  if (!id) return { ok: false, error: 'id 없음' };

  var lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try {
    var sh = noticeSheet_(false);
    if (!sh) return { ok: false, error: '공지 탭 없음' };
    var last = sh.getLastRow();
    if (last < 2) return { ok: false, error: '삭제할 공지 없음' };
    var ids = sh.getRange(2, 1, last - 1, 1).getDisplayValues();
    for (var i = 0; i < ids.length; i++) {
      if (String(ids[i][0]).trim() === id) {
        sh.deleteRow(i + 2);
        SpreadsheetApp.flush();
        return { ok: true, deleted: id };
      }
    }
    return { ok: false, error: '해당 공지 없음' };
  } finally {
    lock.releaseLock();
  }
}

function readNotices_() {
  var sh = noticeSheet_(false);
  if (!sh) return [];
  var last = sh.getLastRow();
  if (last < 2) return [];
  var vals = sh.getRange(2, 1, last - 1, 4).getDisplayValues();
  var list = [];
  for (var i = 0; i < vals.length; i++) {
    var id = String(vals[i][0]).trim();
    var text = String(vals[i][2]).trim();
    if (!id || !text) continue;
    list.push({
      id: id,
      time: String(vals[i][1]).trim(),
      text: text,
      author: String(vals[i][3]).trim()
    });
  }
  // 최신순 (id 앞자리가 등록 시각)
  list.sort(function (a, b) {
    return (parseFloat(b.id) || 0) - (parseFloat(a.id) || 0);
  });
  return list;
}

/* ── 작업(할일): 탭 확보(없으면 자동 생성) ── */
function taskSheet_(create) {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var sh = ss.getSheetByName(TASK_SHEET);
  if (!sh && create) {
    sh = ss.insertSheet(TASK_SHEET, 0);
    var head = sh.getRange(1, 1, 1, TASK_HEADER.length);
    head.setValues([TASK_HEADER])
      .setFontWeight('bold')
      .setBackground('#d1d5db')
      .setHorizontalAlignment('center')
      .setVerticalAlignment('middle');
    sh.setFrozenRows(1);
    sh.setColumnWidth(1, 170);
    sh.setColumnWidth(2, 260);
    sh.setColumnWidth(3, 76);
    sh.setColumnWidth(4, 66);
    sh.setColumnWidth(5, 56);
    sh.setColumnWidth(6, 132);
    sh.getRange(1, 1).setNumberFormat('@');
  }
  return sh;
}

function readTasks_(sh) {
  sh = sh || taskSheet_(false);
  if (!sh) return [];
  var last = sh.getLastRow();
  if (last < 2) return [];
  var vals = sh.getRange(2, 1, last - 1, 6).getValues();
  var list = [];
  for (var i = 0; i < vals.length; i++) {
    var name = String(vals[i][1] == null ? '' : vals[i][1]).trim();
    if (!name) continue;
    var id = String(vals[i][0] == null ? '' : vals[i][0]).trim() || ('row_' + (i + 2));
    var qty = Number(vals[i][2]);
    if (!isFinite(qty) || qty < 0) qty = 0;
    list.push({
      id: id,
      name: name,
      qty: qty,
      unit: String(vals[i][3] == null ? '' : vals[i][3]).trim(),
      checked: toBool_(vals[i][4]),
      updated: String(vals[i][5] == null ? '' : vals[i][5]).trim()
    });
  }
  return list;
}

function toBool_(v) {
  if (v === true) return true;
  var s = String(v == null ? '' : v).trim().toUpperCase();
  return s === 'TRUE' || s === '1' || s === 'O' || s === 'Y' || s === '✓';
}

function taskRow_(t, stamp) {
  return [
    String((t && t.id) || ''),
    String((t && t.name) || '').trim().slice(0, TASK_NAME_MAX),
    Math.max(0, Number(t && t.qty) || 0),
    String((t && t.unit) || ''),
    (t && t.checked) ? 'O' : '',
    stamp || formatStamp_(new Date())
  ];
}

function newTaskId_() {
  return String(new Date().getTime()) + '-' + Math.floor(Math.random() * 10000);
}

/* 목록 전체 교체 — 이 폰에만 있던 작업을 처음 올리거나 합칠 때 */
function saveTasksAll_(body) {
  var tasks = Array.isArray(body.tasks) ? body.tasks : [];
  if (!tasks.length) return { ok: false, error: 'tasks 없음' };

  var lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try {
    var sh = taskSheet_(true);
    var stamp = formatStamp_(new Date());
    var vals = [];
    var seen = {};
    tasks.forEach(function (t) {
      var name = String((t && t.name) || '').trim().slice(0, TASK_NAME_MAX);
      if (!name || seen[name]) return;
      seen[name] = true;
      vals.push(taskRow_({
        id: String((t && t.id) || '').trim() || newTaskId_(),
        name: name,
        qty: t && t.qty,
        unit: t && t.unit,
        checked: t && t.checked
      }, stamp));
    });
    if (!vals.length) return { ok: false, error: '저장할 작업 없음' };

    var last = sh.getLastRow();
    if (last > 1) sh.getRange(2, 1, last - 1, 6).clearContent();
    sh.getRange(2, 1, vals.length, 6).setValues(vals);
    sh.getRange(2, 5, Math.max(vals.length, 1), 1).setNumberFormat('@');
    SpreadsheetApp.flush();
    return { ok: true, count: vals.length, tasks: readTasks_(sh) };
  } finally {
    lock.releaseLock();
  }
}

/* 작업 한 건 추가 (이미 같은 이름이 있으면 그것을 돌려준다) */
function addTask_(body) {
  var t = body.task || body;
  var name = String((t && t.name) || '').trim().slice(0, TASK_NAME_MAX);
  if (!name) return { ok: false, error: '작업 이름 없음' };

  var lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try {
    var sh = taskSheet_(true);
    var list = readTasks_(sh);
    for (var i = 0; i < list.length; i++) {
      if (list[i].name === name) return { ok: true, duplicate: true, task: list[i] };
    }
    var id = String((t && t.id) || '').trim() || newTaskId_();
    var row = Math.max(sh.getLastRow() + 1, 2);
    var vals = taskRow_({ id: id, name: name, qty: t && t.qty, unit: t && t.unit, checked: t && t.checked });
    sh.getRange(row, 1, 1, 6).setValues([vals]);
    sh.getRange(row, 5).setNumberFormat('@');
    SpreadsheetApp.flush();
    return {
      ok: true,
      task: { id: id, name: name, qty: Number(vals[2]) || 0, unit: vals[3], checked: !!vals[4], updated: vals[5] }
    };
  } finally {
    lock.releaseLock();
  }
}

/* 작업 한 건 수정 — 이름·작업량·단위·체크 중 넘어온 값만 바꾼다 */
function updateTask_(body) {
  var id = String(body.id || '').trim();
  if (!id) return { ok: false, error: 'id 없음' };

  var lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try {
    var sh = taskSheet_(true);
    var last = sh.getLastRow();
    if (last < 2) return { ok: false, error: '해당 작업 없음', missing: true };
    var ids = sh.getRange(2, 1, last - 1, 1).getDisplayValues();
    var row = -1;
    for (var i = 0; i < ids.length; i++) {
      if (String(ids[i][0]).trim() === id) { row = i + 2; break; }
    }
    if (row < 0) return { ok: false, error: '해당 작업 없음', missing: true };

    var cur = sh.getRange(row, 1, 1, 6).getValues()[0];
    var name = String(cur[1] == null ? '' : cur[1]).trim();
    var qty = Math.max(0, Number(cur[2]) || 0);
    var unit = String(cur[3] == null ? '' : cur[3]);
    var checked = toBool_(cur[4]);

    if (body.name !== undefined) {
      var nextName = String(body.name || '').trim().slice(0, TASK_NAME_MAX);
      if (nextName && nextName !== name) {
        var list = readTasks_(sh);
        for (var j = 0; j < list.length; j++) {
          if (list[j].id !== id && list[j].name === nextName) {
            return { ok: false, error: '이미 같은 이름의 작업이 있음', duplicate: true };
          }
        }
        name = nextName;
      }
    }
    if (body.qty !== undefined) qty = Math.max(0, Number(body.qty) || 0);
    if (body.unit !== undefined) unit = String(body.unit || '');
    if (body.checked !== undefined) checked = !!body.checked;

    var vals = taskRow_({ id: id, name: name, qty: qty, unit: unit, checked: checked });
    sh.getRange(row, 1, 1, 6).setValues([vals]);
    sh.getRange(row, 5).setNumberFormat('@');
    SpreadsheetApp.flush();
    return {
      ok: true,
      task: { id: id, name: name, qty: qty, unit: unit, checked: checked, updated: vals[5] }
    };
  } finally {
    lock.releaseLock();
  }
}

function deleteTask_(body) {
  var id = String(body.id || '').trim();
  if (!id) return { ok: false, error: 'id 없음' };

  var lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try {
    var sh = taskSheet_(true);
    var last = sh.getLastRow();
    if (last < 2) return { ok: false, error: '삭제할 작업 없음', missing: true };
    var ids = sh.getRange(2, 1, last - 1, 1).getDisplayValues();
    for (var i = 0; i < ids.length; i++) {
      if (String(ids[i][0]).trim() === id) {
        sh.deleteRow(i + 2);
        SpreadsheetApp.flush();
        return { ok: true, deleted: id };
      }
    }
    return { ok: false, error: '해당 작업 없음', missing: true };
  } finally {
    lock.releaseLock();
  }
}

/* 오늘치 체크·작업량만 비움 — 작업 목록과 단위는 그대로 */
function resetTasks_(body) {
  var lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try {
    var sh = taskSheet_(true);
    var last = sh.getLastRow();
    if (last < 2) return { ok: true, count: 0 };
    var vals = sh.getRange(2, 1, last - 1, 6).getValues();
    var stamp = formatStamp_(new Date());
    var count = 0;
    for (var i = 0; i < vals.length; i++) {
      if (!String(vals[i][1] == null ? '' : vals[i][1]).trim()) continue;
      vals[i][2] = 0;
      vals[i][4] = '';
      vals[i][5] = stamp;
      count++;
    }
    sh.getRange(2, 1, vals.length, 6).setValues(vals);
    sh.getRange(2, 5, vals.length, 1).setNumberFormat('@');
    SpreadsheetApp.flush();
    return { ok: true, count: count, tasks: readTasks_(sh) };
  } finally {
    lock.releaseLock();
  }
}

/* ── 재고조사: 공유 시트 '재고조사' 탭 ─────────────────────────────
   원가툴 2.매출원가표의 재고 칸(M·U·AC 블록) 순서 그대로 121개 품목을 깔아 두고,
   앱에서 입력한 수량·단위만 그 줄에 채운다. 원가툴에 없는 품목은 표 아래
   '원가툴 미포함 추가 품목' 구역에 따로 모은다. */

function stockSheet_(create) {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var sh = ss.getSheetByName(STOCK_SHEET);
  if (sh) {
    if (create) ensureStockLayout_(sh);
    return sh;
  }
  if (!create) return null;
  sh = ss.insertSheet(STOCK_SHEET, 0);
  buildStockLayout_(sh);
  return sh;
}

/* 구역(=품목 구분) 순서대로 묶기 — STOCK_BASE 순서 그대로 */
function stockGroups_() {
  var out = [];
  var cur = null;
  for (var i = 0; i < STOCK_BASE.length; i++) {
    var b = STOCK_BASE[i];
    if (!cur || cur.name !== b[1]) {
      cur = { name: b[1], items: [], fills: STOCK_FILL[b[1]] || [] };
      out.push(cur);
    }
    cur.items.push(b);
  }
  return out;
}

function cellRowNum_(cell) {
  var m = /(\d+)$/.exec(String(cell || ''));
  return m ? Number(m[1]) : 0;
}

/* ── 레이아웃 판 확인 → 옛 판이면 값 보존하고 다시 그리기 ── */
function ensureStockLayout_(sh) {
  var a1 = String(sh.getRange(1, 1).getDisplayValue() == null ? '' : sh.getRange(1, 1).getDisplayValue()).trim();
  if (a1 && a1 !== STOCK_HEAD[0]) return;          // 다른 내용이 있는 탭은 건드리지 않는다
  var ver = String(sh.getRange(STOCK_LAYOUT_CELL).getDisplayValue() == null ? '' : sh.getRange(STOCK_LAYOUT_CELL).getDisplayValue()).trim();
  if (a1 === STOCK_HEAD[0] && ver === 'LAYOUT ' + STOCK_LAYOUT_VERSION) return;
  rebuildStockLayout_(sh);
}

/* 지금 탭에 적힌 수량·단위·환산·추가 품목을 읽어 두고 → 새 레이아웃으로 다시 그림 */
function rebuildStockLayout_(sh) {
  var saved = readStockRaw_(sh);
  /* 값 백업 — 재구성이 중간에 실패해도 되살릴 수 있게 스크립트 속성에 남긴다 */
  try { PropertiesService.getScriptProperties().setProperty('stock_backup', JSON.stringify(saved)); } catch (e) { }
  buildStockLayout_(sh);
  applyStockRaw_(sh, saved);
  SpreadsheetApp.flush();
  return saved;
}

/* 편집기에서 실행: 마지막 재구성 직전에 백업한 값으로 되돌린다 */
function stockRestoreFromBackup() {
  var raw = PropertiesService.getScriptProperties().getProperty('stock_backup');
  if (!raw) return '백업 없음';
  var saved = JSON.parse(raw);
  var sh = stockSheet_(false) || stockSheet_(true);
  applyStockRaw_(sh, saved);
  SpreadsheetApp.flush();
  return '백업 복원 완료 · ' + readStock_(sh).count + '건';
}

/* 어느 판이든 읽히도록: 1행 머리글에서 열 위치를 찾아 값만 뽑는다 */
function readStockRaw_(sh) {
  var last = Math.max(sh.getLastRow(), 1);
  var head = sh.getRange(1, 1, 1, 7).getDisplayValues()[0];
  var cQty = -1, cUnit = -1, cConv = -1;
  for (var c = 0; c < head.length; c++) {
    var h = String(head[c] == null ? '' : head[c]);
    if (cQty < 0 && h.indexOf('입력수량') === 0) cQty = c + 1;
    if (cUnit < 0 && h.indexOf('입력단위') === 0) cUnit = c + 1;
    if (cConv < 0 && h.indexOf('환산수량') === 0) cConv = c + 1;
  }
  if (cQty < 0) cQty = 4;
  if (cUnit < 0) cUnit = 5;
  if (cConv < 0) cConv = 7;

  var scan = stockScan_(sh);
  var vals = sh.getRange(1, 1, last, 7).getDisplayValues();
  var cells = {};
  for (var key in scan.cellRow) {
    var row = scan.cellRow[key];
    var v = vals[row - 1] || [];
    var qty = Number(String(v[cQty - 1] || '').replace(/,/g, ''));
    var conv = Number(String(v[cConv - 1] || '').replace(/,/g, ''));
    cells[key] = {
      qty: isFinite(qty) ? qty : '',
      unit: String(v[cUnit - 1] == null ? '' : v[cUnit - 1]).trim(),
      conv: isFinite(conv) ? conv : ''
    };
  }
  var extras = readStockExtras_(sh);
  var note = String(sh.getRange(STOCK_NOTE_CELL).getDisplayValue() == null ? '' : sh.getRange(STOCK_NOTE_CELL).getDisplayValue()).trim();
  return { cells: cells, extras: extras, note: note };
}

function applyStockRaw_(sh, saved) {
  var scan = stockScan_(sh);
  for (var key in saved.cells) {
    var row = scan.cellRow[key];
    if (!row) continue;                              // 원가툴에 없는 자리면 건너뜀
    var v = saved.cells[key];
    if (!(Number(v.qty) > 0)) continue;
    var conv = (v.conv === '' || v.conv == null) ? '' : v.conv;
    sh.getRange(row, STOCK_COL.conv, 1, 1).setValue(conv);               // 환산수량
    sh.getRange(row, STOCK_COL.qty, 1, 1).setValue(v.qty);               // 입력수량
    sh.getRange(row, STOCK_COL.unit, 1, 1).setValue(v.unit);             // 입력단위
  }
  if (saved.extras && saved.extras.length) renderStockExtras_(sh, saved.extras);
  if (saved.note) sh.getRange(STOCK_NOTE_CELL).setValue(saved.note).setFontSize(9).setFontColor('#6b7280');
}

/* ── 레이아웃 그리기 ── */
function buildStockLayout_(sh) {
  STOCK_SCAN_CACHE = null;
  sh.clear();
  sh.setHiddenGridlines(false);

  var head = sh.getRange(1, 1, 1, 7);
  head.setValues([STOCK_HEAD])
    .setFontWeight('bold')
    .setBackground('#d1d5db')
    .setFontColor('#111827')
    .setHorizontalAlignment('center')
    .setVerticalAlignment('middle')
    .setFontSize(10);
  sh.setRowHeight(1, 32);
  sh.setFrozenRows(1);

  var widths = [64, 96, 176, 112, 88, 92, 74];
  for (var w = 0; w < widths.length; w++) sh.setColumnWidth(w + 1, widths[w]);
  sh.setColumnWidth(9, 300);

  var groups = stockGroups_();
  var row = 2;
  for (var g = 0; g < groups.length; g++) {
    var grp = groups[g];
    var entries = [];
    grp.items.forEach(function (it) {
      entries.push({ cell: it[0], row: cellRowNum_(it[0]), kind: 'item', vendor: it[2], name: it[3], base: it[4] });
    });
    grp.fills.forEach(function (f) {
      entries.push({ cell: f[0], row: cellRowNum_(f[0]), kind: 'fill', vendor: '', name: f[1], base: '' });
    });
    entries.sort(function (a, b) { return a.row - b.row; });
    var first = entries[0], lastE = entries[entries.length - 1];

    /* 소제목 */
    var band = sh.getRange(row, 1, 1, 7);
    band.breakApart();
    band.merge()
      .setValue('▶ ' + grp.name + ' · ' + grp.items.length + '품목   (원가툴 ' + first.cell + ' ~ ' + lastE.cell + ' · D열 복사 → ' + first.cell + '에 붙여넣기)')
      .setBackground('#dbe7f5')
      .setFontColor('#134074')
      .setFontWeight('bold')
      .setFontSize(10)
      .setHorizontalAlignment('left')
      .setVerticalAlignment('middle');
    sh.setRowHeight(row, 28);
    sh.getRange(row, 1, 1, 7).setBorder(null, null, true, null, null, null, '#b6c6dd', SpreadsheetApp.BorderStyle.SOLID);
    row++;

    var start = row;
    var vals = entries.map(function (e) {
      return [e.cell, e.vendor || '', e.kind === 'fill' ? (e.name ? e.name : '(원가툴 빈 줄)') : e.name, '', e.base || '', '', ''];
    });
    sh.getRange(start, 1, vals.length, 7).setValues(vals);
    sh.setRowHeights(start, vals.length, 27);

    var block = sh.getRange(start, 1, vals.length, 7);
    block
      .setVerticalAlignment('middle')
      .setBorder(true, true, true, true, true, true, '#cbd5e1', SpreadsheetApp.BorderStyle.SOLID);
    sh.getRange(start, 1, vals.length, 1).setHorizontalAlignment('center').setFontColor('#374151');
    sh.getRange(start, 2, vals.length, 2).setHorizontalAlignment('left');
    sh.getRange(start, 4, vals.length, 1).setHorizontalAlignment('right').setNumberFormat('#,##0.###');
    sh.getRange(start, 5, vals.length, 1).setHorizontalAlignment('center').setFontColor('#6b7280');
    sh.getRange(start, 6, vals.length, 1).setHorizontalAlignment('right').setNumberFormat('#,##0.###');
    sh.getRange(start, 7, vals.length, 1).setHorizontalAlignment('center');

    /* 회색 자리 줄 (원가툴에만 있는 행) */
    for (var e2 = 0; e2 < entries.length; e2++) {
      if (entries[e2].kind !== 'fill') continue;
      var fr = start + e2;
      sh.getRange(fr, 1, 1, 7).setBackground('#f3f4f6');
      sh.getRange(fr, 1, 1, 3).setFontColor('#9aa3ad').setFontStyle('italic');
      sh.getRange(fr, 3).setValue(entries[e2].name ? entries[e2].name + ' (원가툴만)' : '(원가툴 빈 줄)');
    }
    row = start + vals.length;

    /* 구역 사이 빈 줄 */
    if (g < groups.length - 1) {
      sh.setRowHeight(row, 12);
      row++;
    }
  }

  /* 표 오른쪽 안내 */
  sh.getRange(STOCK_NOTE_CELL).setValue('마지막 수정: —').setFontSize(9).setFontColor('#6b7280');
  sh.getRange('I2').setValue('👇 이 표는 앱 재고조사와 실시간으로 이어집니다').setFontSize(9).setFontColor('#9ca3af');
  sh.getRange('I3').setValue("복붙 방법: 구역마다 D열(환산수량)만 긁어 복사 → 원가툴 '2.매출원가표'의 같은 셀(예: M4)에 붙여넣기")
    .setFontSize(9).setFontColor('#2563eb').setFontWeight('bold');
  sh.getRange('I4').setValue("회색 이탤릭 줄 = 원가툴에만 있고 앱 목록에는 없는 품목 자리 (행이 밀리지 않게 넣어 둔 빈 줄)")
    .setFontSize(9).setFontColor('#9ca3af');
  sh.getRange('I5').setValue("'블록/셀' = 원가툴 '2.매출원가표'의 재고 칸 (M·U·AC 블록)")
    .setFontSize(9).setFontColor('#9ca3af');

  sh.getRange(STOCK_LAYOUT_CELL).setValue('LAYOUT ' + STOCK_LAYOUT_VERSION).setFontSize(8).setFontColor('#ffffff');

  renderStockExtras_(sh, []);
}

/* ── A열을 훑어 '셀 코드 → 행 번호'와 노란 띠 행을 찾는다 ── */
var STOCK_SCAN_CACHE = null;
function stockScan_(sh) {
  if (STOCK_SCAN_CACHE) return STOCK_SCAN_CACHE;
  var last = Math.max(sh.getLastRow(), 1);
  var vals = sh.getRange(1, 1, last, 1).getDisplayValues();
  var scan = { cellRow: {}, bandRow: 0, lastRow: last };
  for (var i = 0; i < vals.length; i++) {
    var s = String(vals[i][0] == null ? '' : vals[i][0]).trim();
    if (!s) continue;
    if (s.indexOf(STOCK_EXTRA_MARK) === 0) { scan.bandRow = i + 1; break; }
    var m = /^([A-Z]{1,3}\d{1,4})$/.exec(s.toUpperCase());
    if (m && !scan.cellRow[m[1]]) scan.cellRow[m[1]] = i + 1;
  }
  STOCK_SCAN_CACHE = scan;
  return scan;
}

function stockRowOf_(sh, cell) {
  var scan = stockScan_(sh);
  var r = scan.cellRow[String(cell || '').toUpperCase()];
  return r || 0;
}

var STOCK_CELL_INDEX = null;
function stockIndexByCell_(cell) {
  if (!STOCK_CELL_INDEX) {
    STOCK_CELL_INDEX = {};
    for (var i = 0; i < STOCK_BASE.length; i++) STOCK_CELL_INDEX[String(STOCK_BASE[i][0]).toUpperCase()] = i;
  }
  var v = STOCK_CELL_INDEX[String(cell || '').toUpperCase()];
  return v === undefined ? -1 : v;
}

function touchStockNote_(sh, stamp) {
  sh.getRange(STOCK_NOTE_CELL).setValue('마지막 수정: ' + stamp)
    .setFontSize(9).setFontColor('#6b7280');
}

/* ── 원가툴 미포함 추가 품목 구역 (표 맨 아래, 빈 줄 2행 띄고 노란 띠) ── */
function renderStockExtras_(sh, extras) {
  /* 행을 지우지 않는다: deleteRows로 시트의 최대 행이 줄면 bandRow·헤더·품목 줄 getRange가
     "범위 좌표가 시트 크기를 벗어납니다"로 실패해 구역이 사라진 채 끝난다.
     대신 (1) 기존 노란 띠 이하를 서식·병합까지 비우고 (2) 필요한 행을 먼저 확보한 뒤 쓴다. */
  var scan = stockScan_(sh);
  var bandRow = scan.bandRow;
  var need = (extras && extras.length) ? extras.length : 0;

  if (!bandRow) {
    bandRow = Math.max(sh.getLastRow(), 1) + 3;   // 표 끝 + 빈 줄 2행
    STOCK_SCAN_CACHE = null;
  } else {
    var maxR = sh.getMaxRows();
    if (maxR >= bandRow) {
      var oldRng = sh.getRange(bandRow, 1, maxR - bandRow + 1, 7);
      oldRng.breakApart();
      oldRng.clearContent();
      oldRng.clearFormat();
    }
    STOCK_SCAN_CACHE = null;
  }

  var headRow = bandRow + 1;
  var needLast = headRow + need;                  // 헤더 + 추가 품목
  var maxRows = sh.getMaxRows();
  if (maxRows < needLast) sh.insertRowsAfter(maxRows, needLast - maxRows);

  var band = sh.getRange(bandRow, 1, 1, 7);
  band.breakApart();
  band.merge()
    .setValue(STOCK_EXTRA_LABEL)
    .setBackground('#fde68a')
    .setFontColor('#7c4a03')
    .setFontWeight('bold')
    .setFontSize(10)
    .setHorizontalAlignment('left')
    .setVerticalAlignment('middle');
  sh.setRowHeight(bandRow, 28);

  sh.getRange(headRow, 1, 1, 7)
    .setValues([STOCK_EXTRA_HEAD])
    .setFontWeight('bold')
    .setBackground('#f3f4f6')
    .setFontColor('#374151')
    .setHorizontalAlignment('center')
    .setVerticalAlignment('middle');
  sh.setRowHeight(headRow, 26);

  if (!need) { STOCK_SCAN_CACHE = null; return; }
  var vals = extras.map(function (e) {
    return [
      e.group || '',
      e.vendor || e.group || '',
      e.name || '',
      '',
      '',
      e.qty || '',
      e.unit || ''
    ];
  });
  var firstRow = headRow + 1;
  var rng = sh.getRange(firstRow, 1, vals.length, 7);
  rng.setValues(vals);
  rng.setVerticalAlignment('middle');
  rng.setBorder(true, true, true, true, true, true, '#cbd5e1', SpreadsheetApp.BorderStyle.SOLID);
  sh.setRowHeights(firstRow, vals.length, 27);
  sh.getRange(firstRow, 1, vals.length, 2).setHorizontalAlignment('center').setFontColor('#6b7280');
  sh.getRange(firstRow, 3, vals.length, 1).setHorizontalAlignment('left');
  sh.getRange(firstRow, 6, vals.length, 1).setHorizontalAlignment('right').setNumberFormat('#,##0.###');
  sh.getRange(firstRow, 7, vals.length, 1).setHorizontalAlignment('center');
  STOCK_SCAN_CACHE = null;
}

function readStockExtras_(sh) {
  var scan = stockScan_(sh);
  var bandRow = scan.bandRow;
  if (!bandRow) return [];
  var firstRow = bandRow + 2;
  var last = sh.getLastRow();
  if (last < firstRow) return [];
  var vals = sh.getRange(firstRow, 1, last - firstRow + 1, 7).getValues();
  var out = [];
  for (var i = 0; i < vals.length; i++) {
    var name = String(vals[i][2] == null ? '' : vals[i][2]).trim();
    if (!name) continue;
    var qty = Number(vals[i][5]);
    out.push({
      group: String(vals[i][0] == null ? '' : vals[i][0]).trim(),
      vendor: String(vals[i][1] == null ? '' : vals[i][1]).trim(),
      name: name,
      qty: isFinite(qty) ? qty : 0,
      unit: String(vals[i][6] == null ? '' : vals[i][6]).trim()
    });
  }
  return out;
}

/* 시트 → { rows:[{cell,group,vendor,name,qty,unit}], extras:[...], updated, count } */
function readStock_(sh) {
  sh = sh || stockSheet_(false);
  if (!sh) return { rows: [], extras: [], updated: '', count: 0 };
  var scan = stockScan_(sh);
  var table = stockTableValues_(sh, scan);
  var rows = [];
  for (var i = 0; i < STOCK_BASE.length; i++) {
    var b = STOCK_BASE[i];
    var row = scan.cellRow[String(b[0]).toUpperCase()];
    if (!row) continue;
    var v = table[row - 2] || [];
    var qty = Number(v[STOCK_COL.qty - 1]);
    if (!isFinite(qty) || qty <= 0) continue;
    rows.push({
      cell: b[0], group: b[1], vendor: b[2], name: b[3],
      qty: qty,
      unit: String(v[STOCK_COL.unit - 1] == null ? '' : v[STOCK_COL.unit - 1]).trim(),
      converted: isFinite(Number(v[STOCK_COL.conv - 1])) ? Number(v[STOCK_COL.conv - 1]) : ''
    });
  }
  var extras = readStockExtras_(sh).filter(function (e) { return e.qty > 0; });
  var note = String(sh.getRange(STOCK_NOTE_CELL).getValue() == null ? '' : sh.getRange(STOCK_NOTE_CELL).getValue());
  return {
    rows: rows,
    extras: extras,
    updated: note.replace(/^마지막 수정:\s*/, '').trim(),
    count: rows.length + extras.length
  };
}

/* 품목 한 건 반영 — 셀이 있으면 원가툴 표 줄, 없으면 아래 '추가 품목' 구역 */
function applyStockUpdate_(sh, r, stamp) {
  var qty = Number(r && r.qty);
  if (!isFinite(qty) || qty < 0) qty = 0;
  var unit = String(r && r.unit != null ? r.unit : '').trim();
  var cell = String(r && r.cell != null ? r.cell : '').trim().toUpperCase();

  if (cell) {
    if (stockIndexByCell_(cell) < 0) return { ok: false, error: '원가툴 셀 없음: ' + cell };
    var row = stockRowOf_(sh, cell);
    if (!row) return { ok: false, error: '원가툴 셀 없음: ' + cell };
    if (qty <= 0) {
      sh.getRange(row, STOCK_COL.conv, 1, 1).clearContent();
      sh.getRange(row, STOCK_COL.qty, 1, 2).clearContent();
    } else {
      var conv = Number(r && r.converted);
      if (!isFinite(conv)) conv = qty;
      sh.getRange(row, STOCK_COL.conv).setValue(conv);
      sh.getRange(row, STOCK_COL.qty).setValue(qty);
      sh.getRange(row, STOCK_COL.unit).setValue(unit);
    }
    touchStockNote_(sh, stamp);
    return { ok: true, cell: cell, qty: qty, unit: unit, removed: qty <= 0 };
  }

  var name = String(r && r.name != null ? r.name : '').trim();
  if (!name) return { ok: false, error: '품목명 없음' };
  var group = String(r && r.group != null ? r.group : '').trim();
  var extras = readStockExtras_(sh);
  var hit = -1;
  for (var i = 0; i < extras.length; i++) {
    if (extras[i].name === name && (!group || extras[i].group === group)) { hit = i; break; }
  }
  if (qty <= 0) {
    if (hit >= 0) extras.splice(hit, 1);
  } else if (hit >= 0) {
    extras[hit].qty = qty;
    extras[hit].unit = unit;
    if (group) extras[hit].group = group;
    if (r && r.vendor) extras[hit].vendor = String(r.vendor);
  } else {
    extras.push({
      group: group, vendor: String((r && r.vendor) || group), name: name, qty: qty, unit: unit
    });
  }
  renderStockExtras_(sh, extras);
  touchStockNote_(sh, stamp);
  return { ok: true, name: name, group: group, qty: qty, unit: unit, removed: qty <= 0 };
}

/* 수량·단위 한 건 저장 (앱에서 수량을 넣을 때마다) */
function updateStock_(body) {
  var lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try {
    var sh = stockSheet_(true);
    var stamp = formatStamp_(new Date());
    var res = applyStockUpdate_(sh, body || {}, stamp);
    SpreadsheetApp.flush();
    res.updated = stamp;
    res.count = readStock_(sh).count;
    return res;
  } finally {
    lock.releaseLock();
  }
}

function deleteStock_(body) {
  var b = body || {};
  return updateStock_({ cell: b.cell, group: b.group, vendor: b.vendor, name: b.name, qty: 0, unit: '' });
}

/* 여러 품목 한꺼번에 (폰에만 있던 수량을 처음 한 번 올릴 때 등)
   mode 'fill' = 시트에 아직 수량이 없는 품목만 채운다 / 'replace' = 넘어온 것만 남긴다 */
function saveStockAll_(body) {
  var rows = Array.isArray(body && body.rows) ? body.rows : [];
  if (!rows.length) return { ok: false, error: 'rows 없음' };
  var mode = String((body && body.mode) || 'fill');

  var lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try {
    var sh = stockSheet_(true);
    var stamp = formatStamp_(new Date());
    if (mode === 'replace') {
      clearStockQuantities_(sh);
      renderStockExtras_(sh, []);
    }
    var have = readStockQtyKeys_(sh);
    var applied = 0;
    rows.forEach(function (r) {
      var cell = String((r && r.cell) || '').trim().toUpperCase();
      var name = String((r && r.name) || '').trim();
      if (!cell && !name) return;
      var key = cell ? ('c:' + cell) : ('n:' + String((r && r.group) || '') + '|' + name);
      if (mode !== 'replace' && have[key] > 0) return;
      var res = applyStockUpdate_(sh, r, stamp);
      if (res && res.ok) {
        applied++;
        have[key] = Number((r && r.qty) || 0);
      }
    });
    SpreadsheetApp.flush();
    return { ok: true, applied: applied, count: readStock_(sh).count, updated: stamp };
  } finally {
    lock.releaseLock();
  }
}

function stockTableValues_(sh, scan) {
  var n = Math.max((scan.lastRow || 1) - 1, 1);
  return sh.getRange(2, 1, n, 7).getValues();
}

function readStockQtyKeys_(sh) {
  var out = {};
  var scan = stockScan_(sh);
  var table = stockTableValues_(sh, scan);
  for (var i = 0; i < STOCK_BASE.length; i++) {
    var key = String(STOCK_BASE[i][0]).toUpperCase();
    var row = scan.cellRow[key];
    if (!row) continue;
    var q = Number((table[row - 2] || [])[STOCK_COL.qty - 1]);
    out['c:' + key] = isFinite(q) ? q : 0;
  }
  readStockExtras_(sh).forEach(function (e) { out['n:' + e.group + '|' + e.name] = e.qty; });
  return out;
}

function clearStockQuantities_(sh) {
  var scan = stockScan_(sh);
  var first = 2;
  var count = Math.max((scan.lastRow || 1) - first + 1, 1);
  sh.getRange(first, STOCK_COL.conv, count, 1).clearContent();
  sh.getRange(first, STOCK_COL.qty, count, 2).clearContent();
}

/* 초기화 — 입력수량·단위·환산수량만 비운다 (표·추가 품목 구역은 그대로) */
function resetStock_() {
  var lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try {
    var sh = stockSheet_(true);
    var stamp = formatStamp_(new Date());
    var before = readStock_(sh).count;
    clearStockQuantities_(sh);
    renderStockExtras_(sh, []);
    touchStockNote_(sh, stamp);
    SpreadsheetApp.flush();
    return { ok: true, cleared: before, count: 0, updated: stamp };
  } finally {
    lock.releaseLock();
  }
}

/* 유지보수용 — 편집기에서 한 번 실행하면 새 레이아웃으로 다시 그린다 (값은 그대로 옮김) */
function stockRebuildNow() {
  var sh = stockSheet_(false);
  if (!sh) return '재고조사 탭 없음';
  rebuildStockLayout_(sh);
  return '재고조사 레이아웃 재구성 완료 · ' + readStock_(sh).count + '건';
}

/* ── 새 날짜 탭: 가장 최근 날짜 탭을 복제하고 수량·단위만 비운다 ── */
function createDaySheet_(ss, date) {
  var template = pickTemplate_(ss);
  var sheet = template.copyTo(ss);
  sheet.setName(sheetName_(date));
  clearQuantities_(sheet);
  ss.setActiveSheet(sheet);
  ss.moveActiveSheet(ss.getNumSheets());
  return sheet;
}

function clearQuantities_(sheet) {
  var last = sheet.getLastRow();
  if (last < 1) return;
  var vals = sheet.getRange(1, 1, last, 6).getValues();
  var extraRow = -1;
  for (var i = 0; i < vals.length; i++) {
    if (String(vals[i][0]).trim() === EXTRA_LABEL) extraRow = i + 1;
  }
  var end = extraRow > 0 ? extraRow - 1 : last;
  for (var r = 1; r <= end; r++) {
    var b = String(vals[r - 1][1]).trim();
    if (!b) continue;                      // 빈 줄
    if (b.indexOf('합계') >= 0) continue;   // 합계 줄의 =SUM 수식은 그대로 둔다
    sheet.getRange(r, QTY_COL, 1, 2).clearContent();
  }
  if (extraRow > 0 && extraRow <= last) {
    sheet.deleteRows(extraRow, last - extraRow + 1);
  }
}

function pickTemplate_(ss) {
  var best = null;
  var bestScore = -1;
  ss.getSheets().forEach(function (s) {
    if (s.getName() === NOTICE_SHEET || s.getName() === TASK_SHEET || s.getName() === STOCK_SHEET) return;
    var md = monthDay_(s.getName());
    if (!md) return;
    var score = md.m * 100 + md.d;
    if (score > bestScore) { bestScore = score; best = s; }
  });
  if (best) return best;
  var sheets = ss.getSheets();
  for (var i = 0; i < sheets.length; i++) {
    if (sheets[i].getName() !== NOTICE_SHEET && sheets[i].getName() !== TASK_SHEET && sheets[i].getName() !== STOCK_SHEET) return sheets[i];
  }
  return sheets[0];
}

/* ── 표에 없는 신규 품목은 맨 아래 '추가 발주' 칸에 덧붙인다 ── */
function appendExtras_(sheet, missing) {
  var last = Math.max(sheet.getLastRow(), 1);
  var colA = sheet.getRange(1, 1, last, 1).getValues();
  var labelRow = -1;
  for (var i = 0; i < colA.length; i++) {
    if (String(colA[i][0]).trim() === EXTRA_LABEL) { labelRow = i + 1; break; }
  }
  if (labelRow < 0) {
    labelRow = last + 1;
    var band = sheet.getRange(labelRow, 1, 1, 6);
    band.breakApart();
    band.merge()
      .setValue(EXTRA_LABEL)
      .setBackground('#d1d5db')
      .setFontWeight('bold')
      .setHorizontalAlignment('center')
      .setVerticalAlignment('middle');
    sheet.setRowHeight(labelRow, 27);
    sheet.getRange(labelRow, 1, 1, 6)
      .setBorder(true, true, true, true, true, true, '#1a1a1a', SpreadsheetApp.BorderStyle.SOLID);
  }

  var startRow = labelRow + 1;
  var span = Math.max(sheet.getLastRow() - startRow + 1, 0);
  var idx = {};
  if (span > 0) idx = nameIndex_(sheet, startRow, sheet.getLastRow(), 2);

  var cur = startRow;
  missing.forEach(function (m) {
    var row = idx[m.name];
    if (!row) {
      row = cur;
      while (true) {
        var taken = String(sheet.getRange(row, 2).getValue()).trim();
        if (!taken) break;
        row++;
      }
      cur = row + 1;
      idx[m.name] = row;
    }
    sheet.getRange(row, 2).setValue(m.name);
    sheet.getRange(row, 3).setValue(m.vendor);
    sheet.getRange(row, QTY_COL).setValue(m.qty);
    sheet.getRange(row, UNIT_COL).setValue(m.unit);
    sheet.setRowHeight(row, 27);
    sheet.getRange(row, 1, 1, 6)
      .setBorder(true, true, true, true, true, true, '#1a1a1a', SpreadsheetApp.BorderStyle.SOLID);
  });
}

/* ── 도우미 ── */
function nameIndex_(sheet, firstRow, lastRow, col) {
  var idx = {};
  var n = lastRow - firstRow + 1;
  if (n < 1) return idx;
  var vals = sheet.getRange(firstRow, col, n, 1).getValues();
  for (var i = 0; i < vals.length; i++) {
    var name = String(vals[i][0]).trim();
    if (name && !idx[name]) idx[name] = firstRow + i;
  }
  return idx;
}

function monthDay_(name) {
  var m = /^(\d{1,2})\s*\/\s*(\d{1,2})/.exec(String(name));
  return m ? { m: Number(m[1]), d: Number(m[2]) } : null;
}

function sheetName_(d) {
  return (d.getMonth() + 1) + '/' + d.getDate() + ' (' + DAYS[d.getDay()] + ')';
}

function parseDate_(value, fallback) {
  var s = String(value || '');
  var m = /^(\d{4})-(\d{1,2})-(\d{1,2})/.exec(s);
  if (m) return new Date(Number(m[1]), Number(m[2]) - 1, Number(m[3]));
  return fallback || new Date();
}

function formatStamp_(d) {
  var md = Utilities.formatDate(d, TIMEZONE, 'M/d');
  var hm = Utilities.formatDate(d, TIMEZONE, 'HH:mm');
  var iso = Number(Utilities.formatDate(d, TIMEZONE, 'u')); // 1=월 ... 7=일
  return md + ' (' + DAYS[iso % 7] + ') ' + hm;
}

function out_(obj) {
  return ContentService.createTextOutput(JSON.stringify(obj))
    .setMimeType(ContentService.MimeType.JSON);
}
