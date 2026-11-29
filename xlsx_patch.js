/* ============================================================================
 * 원가툴 엑셀 무손상 패치 (브라우저용, JSZip 3.x 필요)
 * ----------------------------------------------------------------------------
 * 대상 파일: 'AJL_ ... 브랜드 원가툴.xlsx'
 *   - 1.사입식자재단가  (sheet1) : 절대 건드리지 않음
 *   - 2.매출원가표      (sheet2) : 재고 셀(M/U/AC)의 <v> 값만 삽입/교체
 *
 * 원칙
 *   1) zip 안의 다른 엔트리(시트1, styles, sharedStrings, theme, drawings,
 *      calcChain, docProps ...)는 압축 해제 내용을 그대로 다시 넣는다.
 *   2) sheet2.xml 은 문자열 수준에서 "지정 셀의 <c> 요소"만 교체한다.
 *      - 셀 속성(r, s=서식, t 등)은 그대로 유지
 *      - 수식(<f>), 병합, 행높이·열너비, 테두리·색 등은 손대지 않는다
 *      - 수식이 들어 있는 셀은 절대 덮어쓰지 않고 예외를 던진다
 *      - 쓰기 전에 그 행의 품목명(K/S/AA열)을 읽어 기대값과 대조한다
 *        (다음 달 원가툴에서 행이 밀리면 엉뚱한 칸에 쓰지 않고 중단)
 *   3) workbook.xml 에는 calcPr fullCalcOnLoad="1" 한 속성만 추가한다.
 *      → 엑셀이 파일을 열 때 수식 체인(P=M*O, SUMIF, 합계 …)을 다시 계산한다.
 *
 * 사용
 *   const values = { "M4": { qty: 3, name: "항정살" }, "U20": { qty: 0.5, name: "당근" } };
 *   // 숫자만 넘겨도 동작: { "M4": 3 }
 *   const out = await patchCostToolXlsx(await file.arrayBuffer(), values);
 *   saveBlob(new Blob([out], { type: "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet" }), name);
 * ========================================================================== */

var COST_TOOL_SHEET_PATH = "xl/worksheets/sheet2.xml";
var COST_TOOL_WORKBOOK_PATH = "xl/workbook.xml";

/* 재고(수량)를 넣어도 되는 셀 범위 — 합계·수식 셀 보호용 화이트리스트 */
var COST_TOOL_ALLOWED = (function () {
  var set = {};
  function add(col, from, to) {
    for (var r = from; r <= to; r++) set[col + r] = true;
  }
  add("M", 4, 81);    // 1블록(태운미트/금옥축산/청량) ※ 11행·76행은 합계 병합행
  add("U", 4, 29);    // 2블록(여주농산/osk·제이유수산)
  add("U", 35, 59);   // 2블록(소스류)
  add("AC", 4, 9);    // 3블록(인터넷발주)
  add("AC", 20, 27);  // 3블록(코카콜라/대진주류)
  add("AC", 38, 39);  // 3블록(식용유/만전김)
  delete set["M11"];
  delete set["M76"];
  return set;
})();

/* 품목명 열: M열 → K열, U열 → S열, AC열 → AA열 */
var COST_TOOL_NAME_COL = { M: "K", U: "S", AC: "AA" };

function costToolFormatNumber(v) {
  var n = Number(v);
  if (!isFinite(n)) throw new Error("숫자가 아닙니다: " + v);
  if (n === 0) return "0";
  return String(Math.round(n * 1000) / 1000);
}

function costToolUnescape(s) {
  return s.replace(/&lt;/g, "<").replace(/&gt;/g, ">").replace(/&quot;/g, '"')
          .replace(/&apos;/g, "'").replace(/&amp;/g, "&");
}

function costToolSharedStrings(xml) {
  var out = [], re = /<si>([\s\S]*?)<\/si>/g, m;
  while ((m = re.exec(xml))) {
    var texts = [], t = /<t[^>]*>([\s\S]*?)<\/t>/g, mm;
    while ((mm = t.exec(m[1]))) texts.push(mm[1]);
    out.push(costToolUnescape(texts.join("")));
  }
  return out;
}

/* 그 행의 품목명 읽기 (캐시된 값 기준) */
function costToolReadName(xml, ref, shared) {
  var mm = /^([A-Z]+)(\d+)$/.exec(ref);
  if (!mm || !COST_TOOL_NAME_COL[mm[1]]) return null;
  var nameRef = COST_TOOL_NAME_COL[mm[1]] + mm[2];
  var re = new RegExp('<c r="' + nameRef + '"([^>]*)>([\\s\\S]*?)<\\/c>');
  var m = re.exec(xml);
  if (!m) return null;
  var attrs = m[1] || "", inner = m[2] || "";
  var v = /<v>([\s\S]*?)<\/v>/.exec(inner);
  if (!v) return null;
  if (/\st="s"/.test(attrs) && shared) return shared[Number(v[1])] || null;
  return costToolUnescape(v[1]);
}

function costToolNormName(s) {
  return String(s || "").toLowerCase().replace(/\s+/g, "").trim();
}

/* sheet2.xml 문자열에서 셀 하나의 값만 교체 */
function costToolSetCell(xml, ref, value) {
  if (!COST_TOOL_ALLOWED[ref]) throw new Error("허용되지 않은 셀: " + ref);
  var re = new RegExp('<c r="' + ref + '"([^>]*?)(?:/>|>([\\s\\S]*?)</c>)');
  var m = re.exec(xml);
  if (!m) throw new Error("셀을 찾지 못했습니다: " + ref);
  var attrs = m[1] || "";
  if (/(^|\s)t="/.test(attrs)) throw new Error("문자 셀은 건드리지 않습니다: " + ref);
  var inner = m[2] || "";
  if (inner.indexOf("<f") !== -1) throw new Error("수식 셀은 덮어쓰지 않습니다: " + ref);
  if (inner.indexOf("<v>") !== -1) {
    var nv = inner.replace(/<v>[\s\S]*?<\/v>/, "<v>" + costToolFormatNumber(value) + "</v>");
    return xml.slice(0, m.index) + '<c r="' + ref + '"' + attrs + ">" + nv + "</c>" + xml.slice(m.index + m[0].length);
  }
  if (inner.trim() !== "") throw new Error("예상 밖 셀 내용: " + ref + " → " + inner);
  return xml.slice(0, m.index) + '<c r="' + ref + '"' + attrs + "><v>" + costToolFormatNumber(value) + "</v></c>" + xml.slice(m.index + m[0].length);
}

/* workbook.xml 의 calcPr 에 fullCalcOnLoad="1" 추가 */
function costToolForceRecalc(xml) {
  if (/<calcPr[^>]*\sfullCalcOnLoad="/.test(xml)) return xml;
  return xml.replace(/<calcPr\b([^>]*?)\/>/, function (all, attrs) {
    return "<calcPr" + attrs + ' fullCalcOnLoad="1"/>';
  });
}

async function patchCostToolXlsx(input, values, options) {
  options = options || {};
  var forceRecalc = options.forceRecalc !== false;   // 기본 true
  var zip = await JSZip.loadAsync(input);

  var sheetEntry = zip.file(COST_TOOL_SHEET_PATH);
  if (!sheetEntry) throw new Error("2.매출원가표 시트를 찾지 못했습니다.");
  var xml = await sheetEntry.async("string");
  var before = xml;

  var ssEntry = zip.file("xl/sharedStrings.xml");
  var shared = ssEntry ? costToolSharedStrings(await ssEntry.async("string")) : null;

  var refs = Object.keys(values || {});
  var mismatched = [];
  for (var i = 0; i < refs.length; i++) {
    var ref = refs[i];
    var raw = values[ref];
    if (raw === null || raw === undefined || raw === "") continue;
    var qty = (typeof raw === "object") ? raw.qty : raw;
    var wantName = (typeof raw === "object") ? raw.name : null;
    if (qty === null || qty === undefined || qty === "" || Number(qty) === 0) continue;
    if (wantName) {
      var got = costToolReadName(xml, ref, shared);
      if (got !== null && costToolNormName(got) !== costToolNormName(wantName)) {
        mismatched.push(ref + ' (원가툴 "' + got + '" ≠ 앱 "' + wantName + '")');
        continue;
      }
    }
    xml = costToolSetCell(xml, ref, qty);
  }
  if (mismatched.length) {
    throw new Error("원가툴 파일 구조가 바뀐 것 같습니다. 다음 셀의 품목명이 다릅니다: " + mismatched.join(", "));
  }
  var changedCells = before !== xml;

  var wbEntry = zip.file(COST_TOOL_WORKBOOK_PATH);
  if (forceRecalc && wbEntry) {
    var wb = await wbEntry.async("string");
    var wbNew = costToolForceRecalc(wb);
    if (wbNew !== wb) zip.file(COST_TOOL_WORKBOOK_PATH, wbNew, { createFolders: false });
  }

  if (changedCells) zip.file(COST_TOOL_SHEET_PATH, xml, { createFolders: false });

  return await zip.generateAsync({
    type: "uint8array",
    compression: "DEFLATE",
    compressionOptions: { level: 6 },
    platform: "DOS"
  });
}

if (typeof module !== "undefined" && module.exports) {
  module.exports = {
    patchCostToolXlsx: patchCostToolXlsx,
    COST_TOOL_ALLOWED: COST_TOOL_ALLOWED,
    costToolReadName: costToolReadName,
    costToolSharedStrings: costToolSharedStrings
  };
}
