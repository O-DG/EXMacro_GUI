// 금액 계산과 합계 - EXMacro로 만든 매크로

/** 시트를 열면 매크로 메뉴를 만든다. */
function onOpen() {
  SpreadsheetApp.getUi().createMenu("금액 계산과 합계")
    .addItem("금액 계산과 합계", "금액_계산과_합계")
    .addToUi();
}

/**
 * 수량×단가 수식을 F열에 채우고 총합계를 H열에 적은 뒤, 큰 금액을 강조합니다.
 */
function 금액_계산과_합계() {
  const wb = SpreadsheetApp.getActiveSpreadsheet();
  let ws = wb.getActiveSheet();
  let v_총액 = "";

  ws.getRange("F1").setValue("금액");
  exRange_(ws, "F2:F").setFormula("=D2*E2");
  exRange_(ws, "F2:F").setNumberFormat("#,##0");
  v_총액 = exStat_(exRange_(ws, "F2:F"), "sum");
  ws.getRange("H1").setValue("총합계");
  ws.getRange("H2").setValue(v_총액);
  ws.getRange("H1:H2").setFontWeight("bold").setNumberFormat("#,##0");
  exHighlight_(exRange_(ws, "A2:F"), "=AND(ISNUMBER($F2),$F2>=1000000)", "#ffd6be");
  exAutoFit_(exRange_(ws, "*"));
}

// ---------- 도우미 함수 ----------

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

function exStat_(rng, func) {
  const all = rng.getValues().flat();
  if (func === "count") return all.filter((v) => v !== "").length;
  const nums = all.filter((v) => typeof v === "number");
  if (nums.length === 0) return 0;
  const sum = nums.reduce((a, b) => a + b, 0);
  if (func === "sum") return sum;
  if (func === "average") return sum / nums.length;
  return nums.reduce((a, b) => (func === "max" ? Math.max(a, b) : Math.min(a, b)));
}

function exAutoFit_(rng) {
  rng.getSheet().autoResizeColumns(rng.getColumn(), rng.getNumColumns());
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
