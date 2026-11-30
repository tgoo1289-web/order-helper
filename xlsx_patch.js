/* ============================================================================
 * 원가툴 엑셀 무손상 패치 (브라우저용, JSZip 3.x 필요)
 * ----------------------------------------------------------------------------
 * 대상 파일: 'AJL_ ... 브랜드 원가툴.xlsx'
 *   - 1.사입식자재단가  (sheet1) : 절대 건드리지 않음
 *   - 2.매출원가표      (sheet2) : 재고 셀(M/U/AC)의 <v> 값만 삽입/교체
 *   - 3.재고조사(점장님 참고용) (새 시트) : 앱에서 입력한 모든 품목(원가툴 반영 + 미포함)의
 *                                  입력수량·단위·환산수량·적용셀을 표로 정리
 *                                  (이미 있으면 내용만 교체, 중복 생성 없음)
 *                                  예전 이름 '3.앱입력내역' 시트가 있는 파일은 그 시트를
 *                                  새 이름으로 바꿔 내용만 갱신한다(시트 중복 없음)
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
 *   3) 3.재고조사(점장님 참고용) 시트는 inlineStr 로만 써서 sharedStrings.xml 을 건드리지 않고,
 *      workbook.xml · workbook.xml.rels · [Content_Types].xml 에만 최소한을 더한다.
 *   4) workbook.xml 에는 calcPr fullCalcOnLoad="1" 한 속성만 추가한다.
 *      → 엑셀이 파일을 열 때 수식 체인(P=M*O, SUMIF, 합계 …)을 다시 계산한다.
 *
 * 사용
 *   const values = { "M4": { qty: 3, name: "항정살" }, "U20": { qty: 0.5, name: "당근" } };
 *   // 숫자만 넘겨도 동작: { "M4": 3 }
 *   const out = await patchCostToolXlsx(await file.arrayBuffer(), values);
 *   saveBlob(new Blob([out], { type: "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet" }), name);
 *
 *   // 앱 입력 내역까지 3번째 시트에 정리
 *   const out2 = await patchCostToolXlsx(buf, values, {
 *     forceRecalc: true,
 *     inputs: [{ kind: "원가툴 반영", group: "청량", name: "통깨", qty: 500, unit: "g",
 *                base: "1kg", converted: 0.5, ref: "M23" }]
 *   });
 * ========================================================================== */

var COST_TOOL_SHEET_PATH = "xl/worksheets/sheet2.xml";
var COST_TOOL_WORKBOOK_PATH = "xl/workbook.xml";
var COST_TOOL_WORKBOOK_RELS_PATH = "xl/_rels/workbook.xml.rels";
var COST_TOOL_CONTENT_TYPES_PATH = "[Content_Types].xml";
var COST_TOOL_INPUT_SHEET_NAME = "3.재고조사(점장님 참고용)";
/* 예전 이름 — 이 이름의 시트가 있는 파일은 새로 만들지 않고 이름만 바꿔 갱신한다 */
var COST_TOOL_INPUT_SHEET_LEGACY = ["3.앱입력내역"];
var COST_TOOL_INPUT_HEADERS = ["구분", "거래처", "품목명", "입력수량", "입력단위", "원가툴기준", "환산수량", "적용셀"];
var COST_TOOL_INPUT_COLS = ["A", "B", "C", "D", "E", "F", "G", "H"];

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

/* sheet2.xml 문자열에서 셀 하나의 값만 교체 (styleId 를 주면 셀 서식만 바꿔 끼운다) */
function costToolSetCell(xml, ref, value, styleId) {
  if (!COST_TOOL_ALLOWED[ref]) throw new Error("허용되지 않은 셀: " + ref);
  var re = new RegExp('<c r="' + ref + '"([^>]*?)(?:/>|>([\\s\\S]*?)</c>)');
  var m = re.exec(xml);
  if (!m) throw new Error("셀을 찾지 못했습니다: " + ref);
  var attrs = m[1] || "";
  if (/(^|\s)t="/.test(attrs)) throw new Error("문자 셀은 건드리지 않습니다: " + ref);
  var inner = m[2] || "";
  if (inner.indexOf("<f") !== -1) throw new Error("수식 셀은 덮어쓰지 않습니다: " + ref);
  if (styleId !== undefined && styleId !== null) {
    // 같은 xf 의 복사본(숫자 서식만 소수 허용)으로 바꿔 단다
    if (/\bs="\d+"/.test(attrs)) attrs = attrs.replace(/\bs="\d+"/, 's="' + styleId + '"');
    else attrs = ' s="' + styleId + '"' + attrs;
  }
  if (inner.indexOf("<v>") !== -1) {
    var nv = inner.replace(/<v>[\s\S]*?<\/v>/, "<v>" + costToolFormatNumber(value) + "</v>");
    return xml.slice(0, m.index) + '<c r="' + ref + '"' + attrs + ">" + nv + "</c>" + xml.slice(m.index + m[0].length);
  }
  if (inner.trim() !== "") throw new Error("예상 밖 셀 내용: " + ref + " → " + inner);
  return xml.slice(0, m.index) + '<c r="' + ref + '"' + attrs + '><v>' + costToolFormatNumber(value) + "</v></c>" + xml.slice(m.index + m[0].length);
}

/* 3.재고조사(점장님 참고용) 표 서식: 가는 테두리(+머리글 굵게) xf 를 준비한다.
   기존 fonts/borders 에 맞는 것이 있으면 재사용하고, 없으면 하나만 더한다. */
function costToolEnsureThinBorder(xml) {
  var m = /<borders\b([^>]*?)>([\s\S]*?)<\/borders>/.exec(xml);
  var thin = '<border><left style="thin"><color indexed="64"/></left>' +
    '<right style="thin"><color indexed="64"/></right>' +
    '<top style="thin"><color indexed="64"/></top>' +
    '<bottom style="thin"><color indexed="64"/></bottom><diagonal/></border>';
  if (!m) {
    return { xml: xml.replace(/<cellStyleXfs\b/,
      '<borders count="2"><border><left/><right/><top/><bottom/><diagonal/></border>' + thin + '</borders><cellStyleXfs'), id: 1 };
  }
  var list = [], re = /<border\b[^>]*?(?:\/>|>[\s\S]*?<\/border>)/g, b;
  while ((b = re.exec(m[2]))) list.push(b[0]);
  for (var i = 0; i < list.length; i++) {
    if ((list[i].match(/style="thin"/g) || []).length >= 4) return { xml: xml, id: i };
  }
  var attrs = m[1].replace(/count="\d+"/, 'count="' + (list.length + 1) + '"');
  return {
    xml: xml.slice(0, m.index) + "<borders" + attrs + ">" + m[2] + thin + "</borders>" +
      xml.slice(m.index + m[0].length),
    id: list.length
  };
}

function costToolEnsureBoldFont(xml) {
  var m = /<fonts\b([^>]*?)>([\s\S]*?)<\/fonts>/.exec(xml);
  if (!m) return { xml: xml, id: 0 };
  var list = [], re = /<font\b[^>]*?(?:\/>|>[\s\S]*?<\/font>)/g, f;
  while ((f = re.exec(m[2]))) list.push(f[0]);
  for (var i = 0; i < list.length; i++) {
    if (/<b\/>/.test(list[i]) && !/<i\/>/.test(list[i]) && /Malgun Gothic/.test(list[i])) return { xml: xml, id: i };
  }
  for (var j = 0; j < list.length; j++) {
    if (/<b\/>/.test(list[j]) && !/<i\/>/.test(list[j])) return { xml: xml, id: j };
  }
  var bold = '<font><b/><sz val="11"/><color rgb="FF000000"/><name val="Malgun Gothic"/><family val="3"/><charset val="129"/></font>';
  var attrs = m[1].replace(/count="\d+"/, 'count="' + (list.length + 1) + '"');
  return {
    xml: xml.slice(0, m.index) + "<fonts" + attrs + ">" + m[2] + bold + "</fonts>" +
      xml.slice(m.index + m[0].length),
    id: list.length
  };
}

/* 한글이 그대로 보이도록 맑은 고딕(가본) 폰트를 고른다 (없으면 하나 더한다) */
function costToolEnsureNormalFont(xml) {
  var m = /<fonts\b([^>]*?)>([\s\S]*?)<\/fonts>/.exec(xml);
  if (!m) return { xml: xml, id: 0 };
  var list = [], re = /<font\b[^>]*?(?:\/>|>[\s\S]*?<\/font>)/g, f;
  while ((f = re.exec(m[2]))) list.push(f[0]);
  for (var i = 0; i < list.length; i++) {
    if (/Malgun Gothic/.test(list[i]) && !/<b\/>/.test(list[i]) && !/<i\/>/.test(list[i])) return { xml: xml, id: i };
  }
  var normal = '<font><sz val="11"/><color rgb="FF000000"/><name val="Malgun Gothic"/><family val="3"/><charset val="129"/></font>';
  var attrs = m[1].replace(/count="\d+"/, 'count="' + (list.length + 1) + '"');
  return {
    xml: xml.slice(0, m.index) + "<fonts" + attrs + ">" + m[2] + normal + "</fonts>" +
      xml.slice(m.index + m[0].length),
    id: list.length
  };
}

function costToolAppendXf(xml, xf) {
  var m = /<cellXfs\b([^>]*?)>([\s\S]*?)<\/cellXfs>/.exec(xml);
  if (!m) throw new Error("styles.xml 의 cellXfs 를 찾지 못했습니다.");
  var list = [], re = /<xf\b[^>]*?(?:\/>|>[\s\S]*?<\/xf>)/g, x;
  while ((x = re.exec(m[2]))) list.push(x[0]);
  var attrs = m[1].replace(/count="\d+"/, 'count="' + (list.length + 1) + '"');
  return {
    xml: xml.slice(0, m.index) + "<cellXfs" + attrs + ">" + m[2] + xf + "</cellXfs>" +
      xml.slice(m.index + m[0].length),
    id: list.length
  };
}

/* 테두리(+머리글 굵게·가운데) 서식 xf 를 만들어 그 번호를 준다 */
function costToolEnsureTableStyle(stylesXml, opts) {
  var xml = stylesXml, fontId = 0, borderId = 0;
  var f = opts.bold ? costToolEnsureBoldFont(xml) : costToolEnsureNormalFont(xml);
  xml = f.xml; fontId = f.id;
  if (opts.border) {
    var b = costToolEnsureThinBorder(xml);
    xml = b.xml; borderId = b.id;
  }
  var xf = '<xf numFmtId="0" fontId="' + fontId + '" fillId="0" borderId="' + borderId + '" xfId="0"' +
    (fontId ? ' applyFont="1"' : '') + (borderId ? ' applyBorder="1"' : '') +
    ' applyAlignment="1"><alignment vertical="center"' + (opts.center ? ' horizontal="center"' : '') + '/></xf>';
  var appended = costToolAppendXf(xml, xf);
  return { xml: appended.xml, styleId: appended.id };
}

/* workbook.xml 의 calcPr 에 fullCalcOnLoad="1" 추가 */
function costToolForceRecalc(xml) {
  if (/<calcPr[^>]*\sfullCalcOnLoad="/.test(xml)) return xml;
  return xml.replace(/<calcPr\b([^>]*?)\/>/, function (all, attrs) {
    return "<calcPr" + attrs + ' fullCalcOnLoad="1"/>';
  });
}

/* --------------------------------------------------------------------------
 * 소수 수량 서식
 *   원가툴 수량 간은 #,##0(정수) 서식이라 0.5 를 넣으면 화면에 1 로 보인다.
 *   (1kg 기준에 500g 을 넣는 단위 환산이 생기면서 생긴 문제)
 *   → 기존 셀 서식(xf)을 그대로 복사해 숫자 서식만 #,##0.### 으로 바꾸고,
 *     그 셀에만 복사본을 달아 준다. 다른 셀·테두리·색은 그대로다.
 * ------------------------------------------------------------------------ */
var COST_TOOL_FRAC_FMT_CODE = "#,##0.###";

/* 그 셀의 현재 스타일 번호 (s 속성, 없으면 0) */
function costToolReadStyle(xml, ref) {
  var re = new RegExp('<c r="' + ref + '"([^>]*?)(?:/>|>)');
  var m = re.exec(xml);
  if (!m) return 0;
  var sm = /\bs="(\d+)"/.exec(m[1] || "");
  return sm ? Number(sm[1]) : 0;
}

function costToolEnsureFracStyle(stylesXml, baseStyleId) {
  var xml = stylesXml, fmtId = null, maxId = 163;

  var numFmtsM = /<numFmts\b([^>]*?)>([\s\S]*?)<\/numFmts>/.exec(xml);
  if (numFmtsM) {
    var each = /<numFmt\b[^>]*\/>/g, e, cnt = 0;
    while ((e = each.exec(numFmtsM[2]))) {
      cnt++;
      var idm = /\bnumFmtId="(\d+)"/.exec(e[0]);
      if (idm) maxId = Math.max(maxId, Number(idm[1]));
      var cdm = /\bformatCode="([^"]*)"/.exec(e[0]);
      if (cdm && costToolUnescape(cdm[1]) === COST_TOOL_FRAC_FMT_CODE && fmtId === null) {
        fmtId = Number(idm[1]);
      }
    }
    if (fmtId === null) {
      fmtId = maxId + 1;
      var cntM = /\bcount="(\d+)"/.exec(numFmtsM[1]);
      var openTag = "<numFmts" + (cntM
        ? numFmtsM[1].replace(/count="\d+"/, 'count="' + (Number(cntM[1]) + 1) + '"')
        : numFmtsM[1] + ' count="' + (cnt + 1) + '"') + ">";
      xml = xml.slice(0, numFmtsM.index) + openTag + numFmtsM[2] +
        '<numFmt numFmtId="' + fmtId + '" formatCode="' + costToolEscape(COST_TOOL_FRAC_FMT_CODE) + '"/>' +
        "</numFmts>" + xml.slice(numFmtsM.index + numFmtsM[0].length);
    }
  } else {
    fmtId = 164;
    xml = xml.replace(/<cellXfs\b/, '<numFmts count="1"><numFmt numFmtId="' + fmtId +
      '" formatCode="' + costToolEscape(COST_TOOL_FRAC_FMT_CODE) + '"/></numFmts><cellXfs');
  }

  var xfsM = /<cellXfs\b([^>]*?)>([\s\S]*?)<\/cellXfs>/.exec(xml);
  if (!xfsM) throw new Error("styles.xml 의 cellXfs 를 찾지 못했습니다.");
  var list = [], re = /<xf\b[^>]*?(?:\/>|>[\s\S]*?<\/xf>)/g, m;
  while ((m = re.exec(xfsM[2]))) list.push(m[0]);
  var base = list[baseStyleId];
  if (!base) return { xml: xml, styleId: baseStyleId };

  var newXf = /\bnumFmtId="\d+"/.test(base)
    ? base.replace(/\bnumFmtId="\d+"/, 'numFmtId="' + fmtId + '"')
    : base.replace(/^<xf\b/, '<xf numFmtId="' + fmtId + '"');
  if (!/applyNumberFormat=/.test(newXf)) newXf = newXf.replace(/^<xf\b/, '<xf applyNumberFormat="1"');

  var newId = list.length;
  var attrs = xfsM[1].replace(/\bcount="\d+"/, 'count="' + (newId + 1) + '"');
  xml = xml.slice(0, xfsM.index) + "<cellXfs" + attrs + ">" + xfsM[2] + newXf + "</cellXfs>" +
    xml.slice(xfsM.index + xfsM[0].length);
  return { xml: xml, styleId: newId };
}

/* ==========================================================================
 * 3.재고조사(점장님 참고용) 시트
 * ========================================================================== */
function costToolEscape(s) {
  return String(s === null || s === undefined ? "" : s)
    .replace(/&/g, "&amp;").replace(/</g, "&lt;").replace(/>/g, "&gt;")
    .replace(/"/g, "&quot;");
}

/* A=1, Z=26, AA=27 ... */
function costToolColIndex(col) {
  var n = 0;
  for (var i = 0; i < col.length; i++) n = n * 26 + (col.charCodeAt(i) - 64);
  return n;
}

function costToolCellNum(ref, v) {
  return '<c r="' + ref + '"><v>' + costToolFormatNumber(v) + "</v></c>";
}

/* sharedStrings 를 건드리지 않도록 inline 문자열로 쓴다 */
function costToolCellStr(ref, text) {
  return '<c r="' + ref + '" t="inlineStr"><is><t xml:space="preserve">' +
    costToolEscape(text) + "</t></is></c>";
}

/* 숫자는 숫자 셀, 그 밖의 값은 문자열 셀 ('-' 같은 표시값). s 는 셀 서식 번호 */
function costToolCellAuto(ref, v, s) {
  var st = (s === null || s === undefined) ? "" : ' s="' + s + '"';
  if (typeof v === "number" && isFinite(v)) {
    return '<c r="' + ref + '"' + st + "><v>" + costToolFormatNumber(v) + "</v></c>";
  }
  return '<c r="' + ref + '"' + st + ' t="inlineStr"><is><t xml:space="preserve">' +
    costToolEscape(v === null || v === undefined ? "" : String(v)) + "</t></is></c>";
}

/* 앱이 넘긴 입력 내역을 표 행으로 정리한다 */
function costToolInputRows(inputs) {
  var out = [], src = inputs || [];
  for (var i = 0; i < src.length; i++) {
    var r = src[i] || {};
    var name = String(r.name === null || r.name === undefined ? "" : r.name).trim();
    var qty = Number(r.qty);
    if (!name || !isFinite(qty)) continue;
    var ref = r.ref === null || r.ref === undefined ? "" : String(r.ref).trim();
    var mapped = ref !== "" && ref !== "-";
    var base = r.base === null || r.base === undefined || String(r.base).trim() === "" ? "-" : String(r.base).trim();
    var conv = r.converted;
    var hasConv = conv !== null && conv !== undefined && conv !== "" && conv !== "-" && isFinite(Number(conv));
    out.push({
      kind: String(r.kind || (mapped ? "원가툴 반영" : "추가 품목(미포함)")),
      group: String(r.group === null || r.group === undefined ? "" : r.group).trim(),
      name: name,
      qty: qty,
      unit: String(r.unit === null || r.unit === undefined ? "" : r.unit).trim(),
      base: mapped ? base : "-",
      converted: (mapped && hasConv) ? Number(conv) : "-",
      ref: mapped ? ref : "-"
    });
  }
  return out;
}

function costToolInputSheetXml(rows, styles) {
  styles = styles || {};
  var hs = styles.header, bs = styles.body;
  var lastRow = rows.length + 1;
  var out = [];
  out.push('<?xml version="1.0" encoding="UTF-8" standalone="yes"?>');
  out.push('<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" ' +
    'xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">');
  out.push('<dimension ref="A1:H' + lastRow + '"/>');
  out.push('<sheetViews><sheetView workbookViewId="0">' +
    '<pane ySplit="1" topLeftCell="A2" activePane="bottomLeft" state="frozen"/>' +
    '<selection pane="bottomLeft" activeCell="A2" sqref="A2"/></sheetView></sheetViews>');
  out.push('<sheetFormatPr defaultRowHeight="15"/>');
  out.push('<cols>' +
    '<col min="1" max="1" width="20" customWidth="1"/>' +
    '<col min="2" max="2" width="14" customWidth="1"/>' +
    '<col min="3" max="3" width="24" customWidth="1"/>' +
    '<col min="4" max="4" width="10" customWidth="1"/>' +
    '<col min="5" max="5" width="9" customWidth="1"/>' +
    '<col min="6" max="6" width="12" customWidth="1"/>' +
    '<col min="7" max="7" width="10" customWidth="1"/>' +
    '<col min="8" max="8" width="9" customWidth="1"/>' +
    '</cols>');
  out.push('<sheetData>');

  var headCells = "";
  for (var c = 0; c < COST_TOOL_INPUT_HEADERS.length; c++) {
    headCells += costToolCellAuto(COST_TOOL_INPUT_COLS[c] + "1", COST_TOOL_INPUT_HEADERS[c], hs);
  }
  out.push('<row r="1" spans="1:8" ht="20" customHeight="1">' + headCells + "</row>");

  for (var i = 0; i < rows.length; i++) {
    var r = rows[i], rowNum = i + 2;
    var vals = [r.kind, r.group, r.name, r.qty, r.unit, r.base, r.converted, r.ref];
    var cells = "";
    for (var k = 0; k < vals.length; k++) {
      cells += costToolCellAuto(COST_TOOL_INPUT_COLS[k] + rowNum, vals[k], bs);
    }
    out.push('<row r="' + rowNum + '" spans="1:8">' + cells + "</row>");
  }

  out.push("</sheetData>");
  out.push('<pageMargins left="0.7" right="0.7" top="0.85" bottom="0.85" header="0.3" footer="0.3"/>');
  out.push("</worksheet>");
  return out.join("");
}

/* 이름으로 시트 태그를 찾는다 → { tag, index, name } (없으면 null) */
function costToolFindSheet(wbXml, name) {
  var re = /<sheet\b[^>]*\/>/g, m;
  while ((m = re.exec(wbXml))) {
    var nm = /\bname="([^"]*)"/.exec(m[0]);
    if (nm && costToolUnescape(nm[1]) === name) return { tag: m[0], index: m.index, name: name };
  }
  return null;
}

function costToolFindSheetTag(wbXml, name) {
  var hit = costToolFindSheet(wbXml, name);
  return hit ? hit.tag : null;
}

/* 시트 이름만 바꾼다. sheetId·r:id·파일 위치는 그대로 두고,
   definedName 에 남은 옛 이름 참조('3.앱입력내역'!$A$1 같은 형태)도 함께 바꾼다. */
function costToolRenameSheet(wbXml, from, to) {
  if (from === to) return wbXml;
  var hit = costToolFindSheet(wbXml, from);
  if (!hit) return wbXml;
  var newTag = hit.tag.replace(/(\bname=")[^"]*(")/, "$1" + costToolEscape(to) + "$2");
  var xml = wbXml.slice(0, hit.index) + newTag + wbXml.slice(hit.index + hit.tag.length);
  var quoted = function (s) { return "'" + String(s).replace(/'/g, "''") + "'"; };
  xml = xml.split(quoted(from)).join(quoted(to));      // '옛이름'!A1 → '새이름'!A1
  xml = xml.split(from + "!").join(to + "!");          // 따옴표 없이 적힌 참조
  return xml;
}

/* rels 에서 Id 로 Relationship 태그를 찾는다 */
function costToolFindRelTag(relsXml, id) {
  var re = /<Relationship\b[^>]*\/>/g, m;
  while ((m = re.exec(relsXml))) {
    var idm = /\bId="([^"]*)"/.exec(m[0]);
    if (idm && idm[1] === id) return m[0];
  }
  return null;
}

/* Target("worksheets/sheet3.xml" 또는 "/xl/worksheets/sheet3.xml") → zip 경로 */
function costToolPartPath(target) {
  var t = String(target || "").trim();
  if (t.charAt(0) === "/") return t.slice(1);
  return "xl/" + t;
}

/* 3.재고조사(점장님 참고용) 시트를 새로 만들거나 기존 시트 내용을 교체한다.
   · 새 이름 시트가 이미 있으면 그 시트를 교체
   · 예전 이름('3.앱입력내역') 시트만 있으면 이름을 바꿔 교체 (중복 생성 없음)
   · 둘 다 없으면 새로 만든다
   workbook.xml / rels / [Content_Types].xml 은 필요한 최소한만 고친다. */
async function costToolPutInputSheet(zip, rows, wbXml, styles) {
  var wb = wbXml;
  var relsEntry = zip.file(COST_TOOL_WORKBOOK_RELS_PATH);
  var rels = relsEntry ? await relsEntry.async("string") :
    '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>' +
    '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"></Relationships>';

  var found = costToolFindSheet(wb, COST_TOOL_INPUT_SHEET_NAME);
  for (var a = 0; !found && a < COST_TOOL_INPUT_SHEET_LEGACY.length; a++) {
    found = costToolFindSheet(wb, COST_TOOL_INPUT_SHEET_LEGACY[a]);
  }
  var sheetTag = found ? found.tag : null;
  var sheetPath = null;

  if (sheetTag) {   // 새 이름이 없을 때 찾은 예전 이름 시트는 같은 자리에서 이름만 바꾼다
    if (found.name !== COST_TOOL_INPUT_SHEET_NAME) {
      wb = costToolRenameSheet(wb, found.name, COST_TOOL_INPUT_SHEET_NAME);
    }
    var ridM = /\br:id="([^"]*)"/.exec(sheetTag);
    if (ridM) {
      var relTag = costToolFindRelTag(rels, ridM[1]);
      var tgtM = relTag ? /\bTarget="([^"]*)"/.exec(relTag) : null;
      if (tgtM) sheetPath = costToolPartPath(costToolUnescape(tgtM[1]));
    }
    if (!sheetPath) throw new Error("3.재고조사(점장님 참고용) 시트의 위치를 찾지 못했습니다.");
  }

  if (!sheetPath) {
    // 새 시트: 비어 있는 sheetN.xml 경로와 sheetId·rId 를 고른다
    var n = 3;
    while (zip.file("xl/worksheets/sheet" + n + ".xml")) n++;
    sheetPath = "xl/worksheets/sheet" + n + ".xml";

    var maxId = 0, sre = /<sheet\b[^>]*\bsheetId="(\d+)"/g, sm;
    while ((sm = sre.exec(wb))) maxId = Math.max(maxId, Number(sm[1]));

    var used = {}, rre = /\bId="(rId\d+)"/g, rm;
    while ((rm = rre.exec(rels))) used[rm[1]] = true;
    var k = 1;
    while (used["rId" + k]) k++;
    var newRid = "rId" + k;

    if (wb.indexOf("</sheets>") === -1) throw new Error("workbook.xml 에 시트 목록이 없습니다.");
    wb = wb.replace("</sheets>",
      '<sheet name="' + costToolEscape(COST_TOOL_INPUT_SHEET_NAME) + '" sheetId="' + (maxId + 1) +
      '" r:id="' + newRid + '"/></sheets>');

    rels = rels.replace("</Relationships>",
      '<Relationship Id="' + newRid +
      '" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet"' +
      ' Target="' + costToolEscape(sheetPath.replace(/^xl\//, "")) + '"/></Relationships>');
    zip.file(COST_TOOL_WORKBOOK_RELS_PATH, rels, { createFolders: false });

    var ctEntry = zip.file(COST_TOOL_CONTENT_TYPES_PATH);
    if (!ctEntry) throw new Error("[Content_Types].xml 을 찾지 못했습니다.");
    var ct = await ctEntry.async("string");
    if (ct.indexOf('PartName="/' + sheetPath + '"') === -1) {
      ct = ct.replace("</Types>",
        '<Override PartName="/' + sheetPath +
        '" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/></Types>');
      zip.file(COST_TOOL_CONTENT_TYPES_PATH, ct, { createFolders: false });
    }
  }

  zip.file(sheetPath, costToolInputSheetXml(rows, styles), { createFolders: false });
  return { workbookXml: wb, path: sheetPath };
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
  var stylesEntry = zip.file("xl/styles.xml");
  var stylesXml = stylesEntry ? await stylesEntry.async("string") : null;
  var styleCache = {};        // 기존 xf 번호 → 소수 서식 xf 번호
  var styleDirty = false;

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
    // 소수로 환산된 수량은 화면에도 소수가 보이도록 그 셀만 서식을 바꿔 단다
    var useStyle = null;
    var n = Number(qty);
    if (n !== Math.round(n)) {
      if (!stylesXml) throw new Error("styles.xml 을 찾지 못했습니다.");
      var baseS = costToolReadStyle(xml, ref);
      if (!(baseS in styleCache)) {
        var sr = costToolEnsureFracStyle(stylesXml, baseS);
        stylesXml = sr.xml;
        styleCache[baseS] = sr.styleId;
        if (sr.styleId !== baseS) styleDirty = true;
      }
      if (styleCache[baseS] !== baseS) useStyle = styleCache[baseS];
    }
    xml = costToolSetCell(xml, ref, qty, useStyle);
  }
  if (mismatched.length) {
    throw new Error("원가툴 파일 구조가 바뀐 것 같습니다. 다음 셀의 품목명이 다릅니다: " + mismatched.join(", "));
  }
  var changedCells = before !== xml;

  if (changedCells) zip.file(COST_TOOL_SHEET_PATH, xml, { createFolders: false });
  if (styleDirty) zip.file("xl/styles.xml", stylesXml, { createFolders: false });

  // 3.재고조사(점장님 참고용) 시트 (있으면 교체, 예전 이름 시트는 이름 바꿔 교체, 없으면 추가)
  // — 표 서식(테두리·머리글 굵게)을 먼저 준비한다
  var rows = costToolInputRows(options.inputs);
  var sheet3Styles = null;
  if (rows.length) {
    if (!stylesXml) throw new Error("styles.xml 을 찾지 못했습니다.");
    var hdr = costToolEnsureTableStyle(stylesXml, { bold: true, border: true, center: true });
    stylesXml = hdr.xml;
    var bdy = costToolEnsureTableStyle(stylesXml, { border: true });
    stylesXml = bdy.xml;
    sheet3Styles = { header: hdr.styleId, body: bdy.styleId };
    styleDirty = true;
  }

  var wbEntry = zip.file(COST_TOOL_WORKBOOK_PATH);
  if (wbEntry) {
    var wbOrig = await wbEntry.async("string");
    var wb = wbOrig;
    if (rows.length) {
      var res = await costToolPutInputSheet(zip, rows, wbOrig, sheet3Styles);
      wb = res.workbookXml;
    }
    if (forceRecalc) wb = costToolForceRecalc(wb);
    if (wb !== wbOrig) zip.file(COST_TOOL_WORKBOOK_PATH, wb, { createFolders: false });
  }

  if (styleDirty) zip.file("xl/styles.xml", stylesXml, { createFolders: false });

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
    costToolSharedStrings: costToolSharedStrings,
    costToolInputRows: costToolInputRows,
    costToolInputSheetXml: costToolInputSheetXml
  };
}
