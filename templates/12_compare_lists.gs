// 두 명단 대조 - EXMacro로 만든 매크로

/** 시트를 열면 매크로 메뉴를 만든다. */
function onOpen() {
  SpreadsheetApp.getUi().createMenu("두 명단 대조")
    .addItem("두 명단 대조", "두_명단_대조")
    .addToUi();
}

/**
 * '지난달'과 '이번달' 시트를 사번(A열)으로 비교해 신규, 변경, 빠진 사람을 찾아 색으로 표시합니다.
 */
function 두_명단_대조() {
  const wb = SpreadsheetApp.getActiveSpreadsheet();
  let ws = wb.getActiveSheet();
  let v_신규 = "";
  let v_변경 = "";
  let v_빠짐 = "";

  exSheet_(wb, "이번달").getRange("D1").setValue("결과");
  exSheet_(wb, "지난달").getRange("D1").setValue("결과");
  exRange_(exSheet_(wb, "이번달"), "D2:D").setFormula("=IF($A2=\"\",\"\",IF(COUNTIF('지난달'!$A:$A,$A2)=0,\"신규\",IFERROR(IF(VLOOKUP($A2,'지난달'!$A:$C,3,FALSE)<>$C2,\"변경\",\"유지\"),\"확인 필요\")))");
  exRange_(exSheet_(wb, "지난달"), "D2:D").setFormula("=IF($A2=\"\",\"\",IF(COUNTIF('이번달'!$A:$A,$A2)=0,\"빠짐\",\"유지\"))");
  exHighlight_(exRange_(exSheet_(wb, "이번달"), "A2:D"), "=AND($D2<>\"\",$D2=\"신규\")", "#c6efce");
  exHighlight_(exRange_(exSheet_(wb, "이번달"), "A2:D"), "=AND($D2<>\"\",$D2=\"변경\")", "#ffeb9c");
  exHighlight_(exRange_(exSheet_(wb, "지난달"), "A2:D"), "=AND($D2<>\"\",$D2=\"빠짐\")", "#ffd6be");
  v_신규 = 0;
  v_변경 = 0;
  v_빠짐 = 0;
  const sh1 = exSheet_(wb, "이번달");
  const last1 = exLastRow_(sh1, 1);
  for (let r1 = 2; r1 <= last1; r1++) {
    if (exTest_(sh1.getRange("D" + r1).getValue(), "=", "신규")) {
      v_신규 = exCalc_(v_신규, "+", 1);
    }
    if (exTest_(sh1.getRange("D" + r1).getValue(), "=", "변경")) {
      v_변경 = exCalc_(v_변경, "+", 1);
    }
  }
  const sh2 = exSheet_(wb, "지난달");
  const last2 = exLastRow_(sh2, 1);
  for (let r2 = 2; r2 <= last2; r2++) {
    if (exTest_(sh2.getRange("D" + r2).getValue(), "=", "빠짐")) {
      v_빠짐 = exCalc_(v_빠짐, "+", 1);
    }
  }
  ws = exSheet_(wb, "이번달");
  ws.activate();
  exMessage_("두 명단 대조", "신규 " + exText_(v_신규) + "명, 변경 " + exText_(v_변경) + "명, 빠짐 " + exText_(v_빠짐) + "명입니다. 빠진 사람은 '지난달' 시트에 표시했습니다.");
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

/** "*"는 전체 데이터, "A2:D"처럼 끝 행이 없으면 마지막 데이터 행까지로 바꾼다. */
function exRange_(ws, addr) {
  const lastRow = Math.max(ws.getLastRow(), 1);
  if (addr === "*") return ws.getRange(1, 1, lastRow, Math.max(ws.getLastColumn(), 1));
  const p = addr.split(":");
  if (p.length === 2 && !/[0-9]/.test(p[1])) {
    addr += Math.max(lastRow, ws.getRange(p[0]).getRow());
  }
  return ws.getRange(addr);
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

/** 숫자나 날짜로 비교할 수 있으면 그 값을, 아니면 null을 돌려준다. */
function exSerial_(v) {
  if (typeof v === "number") return v;
  if (v instanceof Date) {
    return Date.UTC(v.getFullYear(), v.getMonth(), v.getDate(), v.getHours(), v.getMinutes(), v.getSeconds()) / 86400000 + 25569;
  }
  if (typeof v !== "string") return null;
  const s = v.trim().replace(/,/g, "");
  if (s !== "" && !isNaN(Number(s))) return Number(s);
  const m = s.match(/^(\d{4})-(\d{2})-(\d{2})(?: (\d{2}):(\d{2}))?$/);
  return m ? Date.UTC(+m[1], m[2] - 1, +m[3], +(m[4] || 0), +(m[5] || 0)) / 86400000 + 25569 : null;
}

/** 두 값을 비교한다. 양쪽이 숫자/날짜면 크기로, 아니면 대소문자 구분 없이 글자로 비교한다. */
function exTest_(a, op, b) {
  const isError = (v) => typeof v === "string" && /^#(N\/A|REF!|VALUE!|DIV\/0!|NAME\?|NUM!|NULL!|ERROR!)$/.test(v);
  if (isError(a) || isError(b)) return false;
  const s = exText_(a).toLowerCase();
  const t = exText_(b).toLowerCase();
  if (op === "empty") return s.trim() === "";
  if (op === "!empty") return s.trim() !== "";
  if (op === "contains") return s.includes(t);
  if (op === "!contains") return !s.includes(t);
  if (op === "starts") return s.startsWith(t);
  if ((s === "") !== (t === "")) return op === "<>";
  const x = exSerial_(a);
  const y = exSerial_(b);
  const c = x !== null && y !== null ? x - y : s < t ? -1 : s > t ? 1 : 0;
  if (op === "=") return c === 0;
  if (op === "<>") return c !== 0;
  if (op === ">") return c > 0;
  if (op === ">=") return c >= 0;
  if (op === "<") return c < 0;
  return c <= 0;
}

/** 조건부 서식을 넣는다. 같은 규칙이 있으면 지우고 다시 만든다. */
function exHighlight_(rng, formula, color) {
  const ws = rng.getSheet();
  const rules = ws.getConditionalFormatRules().filter((rule) => {
    const cond = rule.getBooleanCondition();
    const first = rule.getRanges()[0];
    return !(cond && cond.getCriteriaValues()[0] === formula &&
      first.getRow() === rng.getRow() && first.getColumn() === rng.getColumn());
  });
  rules.push(SpreadsheetApp.newConditionalFormatRule()
    .whenFormulaSatisfied(formula).setBackground(color).setRanges([rng]).build());
  ws.setConditionalFormatRules(rules);
}

function exMessage_(title, text) {
  const ui = SpreadsheetApp.getUi();
  ui.alert(title, text, ui.ButtonSet.OK);
}
