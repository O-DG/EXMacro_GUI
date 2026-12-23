// 명단으로 명세서 여러 장 만들기 - EXMacro로 만든 매크로

/** 시트를 열면 매크로 메뉴를 만든다. */
function onOpen() {
  SpreadsheetApp.getUi().createMenu("명단으로 명세서 여러 장 만들기")
    .addItem("명단으로 명세서 여러 장 만들기", "명단으로_명세서_여러_장_만들기")
    .addToUi();
}

/**
 * '명단'의 사람마다 '양식' 시트를 복사해 사번, 이름, 금액을 채운 급여 명세서를 한 장씩 만듭니다.
 */
function 명단으로_명세서_여러_장_만들기() {
  const wb = SpreadsheetApp.getActiveSpreadsheet();
  let ws = wb.getActiveSheet();
  let v_장수 = "";

  if (!exConfirm_("명단으로 명세서 여러 장 만들기", "명단의 사람마다 명세서 시트를 만듭니다. 전에 만든 같은 이름의 시트는 새로 바뀝니다. 계속할까요?")) return;
  v_장수 = 0;
  const sh1 = exSheet_(wb, "명단");
  const last1 = exLastRow_(sh1, 1);
  for (let r1 = 2; r1 <= last1; r1++) {
    exDeleteSheet_(wb, exText_(sh1.getRange("A" + r1).getValue()) + "_" + exText_(sh1.getRange("B" + r1).getValue()));
    exCopySheet_(wb, exSheet_(wb, "양식"), exText_(sh1.getRange("A" + r1).getValue()) + "_" + exText_(sh1.getRange("B" + r1).getValue()));
    exSheet_(wb, exText_(sh1.getRange("A" + r1).getValue()) + "_" + exText_(sh1.getRange("B" + r1).getValue())).getRange("B3").setValue(sh1.getRange("A" + r1).getValue());
    exSheet_(wb, exText_(sh1.getRange("A" + r1).getValue()) + "_" + exText_(sh1.getRange("B" + r1).getValue())).getRange("B4").setValue(sh1.getRange("B" + r1).getValue());
    exSheet_(wb, exText_(sh1.getRange("A" + r1).getValue()) + "_" + exText_(sh1.getRange("B" + r1).getValue())).getRange("B5").setValue(sh1.getRange("C" + r1).getValue());
    exSheet_(wb, exText_(sh1.getRange("A" + r1).getValue()) + "_" + exText_(sh1.getRange("B" + r1).getValue())).getRange("B7").setValue(sh1.getRange("D" + r1).getValue());
    exSheet_(wb, exText_(sh1.getRange("A" + r1).getValue()) + "_" + exText_(sh1.getRange("B" + r1).getValue())).getRange("B8").setValue(sh1.getRange("E" + r1).getValue());
    exSheet_(wb, exText_(sh1.getRange("A" + r1).getValue()) + "_" + exText_(sh1.getRange("B" + r1).getValue())).getRange("B9").setValue(sh1.getRange("F" + r1).getValue());
    exSheet_(wb, exText_(sh1.getRange("A" + r1).getValue()) + "_" + exText_(sh1.getRange("B" + r1).getValue())).getRange("B10").setFormula("=B7+B8-B9");
    exSheet_(wb, exText_(sh1.getRange("A" + r1).getValue()) + "_" + exText_(sh1.getRange("B" + r1).getValue())).getRange("B7:B10").setNumberFormat("#,##0");
    v_장수 = exCalc_(v_장수, "+", 1);
  }
  ws = exSheet_(wb, "명단");
  ws.activate();
  exMessage_("명단으로 명세서 여러 장 만들기", "명세서 " + exText_(v_장수) + "장을 만들었습니다.");
}

// ---------- 도우미 함수 ----------

/** 이름으로 시트를 찾는다. 없으면 알기 쉬운 오류를 낸다. */
function exSheet_(wb, name) {
  const sh = exFindSheet_(wb, name);
  if (!sh) throw new Error(`'${name}' 시트를 찾을 수 없습니다.`);
  return sh;
}

function exFindSheet_(wb, name) {
  const key = String(name).toLowerCase();
  return wb.getSheets().find((s) => s.getName().toLowerCase() === key) || null;
}

function exCopySheet_(wb, src, name) {
  if (exFindSheet_(wb, name)) throw new Error(`'${name}' 시트가 이미 있습니다.`);
  src.copyTo(wb).setName(name).activate();
}

function exDeleteSheet_(wb, name) {
  const sh = exFindSheet_(wb, name);
  if (sh) wb.deleteSheet(sh);
}

/** 지정한 열에서 데이터가 있는 마지막 행. 없으면 0. */
function exLastRow_(ws, col) {
  const n = ws.getLastRow();
  if (n === 0) return 0;
  const rng = ws.getRange(1, col, n, 1);
  const values = rng.getValues();
  const formulas = rng.getFormulas();
  for (let i = n - 1; i >= 0; i--) {
    if (values[i][0] !== "" || formulas[i][0] !== "") return i + 1;
  }
  return 0;
}

/** 값을 글자로 바꾼다. 날짜는 yyyy-mm-dd 형식. */
function exText_(v) {
  if (v instanceof Date) {
    const tz = SpreadsheetApp.getActiveSpreadsheet().getSpreadsheetTimeZone();
    const time = Utilities.formatDate(v, tz, "HH:mm:ss");
    return Utilities.formatDate(v, tz, time === "00:00:00" ? "yyyy-MM-dd" : "yyyy-MM-dd HH:mm");
  }
  if (v === true) return "TRUE";
  if (v === false) return "FALSE";
  return v === null || v === undefined ? "" : String(v);
}

/** 계산에 쓸 숫자로 바꾼다. 빈 값은 0. */
function exNum_(v) {
  if (typeof v === "number") return v;
  const s = exText_(v).trim().replace(/,/g, "");
  if (s === "") return 0;
  const n = Number(s);
  if (isNaN(n)) throw new Error(`'${exText_(v)}'은(는) 숫자가 아닙니다.`);
  return n;
}

/** 사칙연산. 날짜에 숫자를 더하거나 빼면 날짜, 날짜끼리 빼면 일수가 된다. */
function exCalc_(a, op, b) {
  const day = 86400000;
  if (a instanceof Date && b instanceof Date && op === "-") return Math.round((a - b) / day * 1e6) / 1e6;
  if (a instanceof Date && (op === "+" || op === "-")) {
    const d = new Date(a.getTime());
    d.setDate(d.getDate() + (op === "+" ? 1 : -1) * exNum_(b));
    return d;
  }
  if (b instanceof Date && op === "+") return exCalc_(b, "+", a);
  const x = exNum_(a);
  const y = exNum_(b);
  if (op === "+") return x + y;
  if (op === "-") return x - y;
  if (op === "*") return x * y;
  if (y === 0) throw new Error("0으로 나눌 수 없습니다.");
  return x / y;
}

function exMessage_(title, text) {
  const ui = SpreadsheetApp.getUi();
  ui.alert(title, text, ui.ButtonSet.OK);
}

function exConfirm_(title, text) {
  const ui = SpreadsheetApp.getUi();
  return ui.alert(title, text, ui.ButtonSet.YES_NO) === ui.Button.YES;
}
