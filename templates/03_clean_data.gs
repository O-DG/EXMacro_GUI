// 데이터 정리 - EXMacro로 만든 매크로

/** 시트를 열면 매크로 메뉴를 만든다. */
function onOpen() {
  SpreadsheetApp.getUi().createMenu("데이터 정리")
    .addItem("데이터 정리", "데이터_정리")
    .addToUi();
}

/**
 * 빈 행을 지우고, 글자 앞뒤 공백을 없애고, 글자로 저장된 숫자를 숫자로 바꿉니다.
 */
function 데이터_정리() {
  const wb = SpreadsheetApp.getActiveSpreadsheet();
  let ws = wb.getActiveSheet();

  exDeleteEmptyRows_(exRange_(ws, "*"));
  exTextTransform_(exRange_(ws, "*"), "trim");
  exTextTransform_(exRange_(ws, "C2:C"), "number");
  exReplace_(exRange_(ws, "B2:B"), "(주)", "㈜", false, false);
  exAutoFit_(exRange_(ws, "*"));
  exMessage_("데이터 정리", "데이터를 정리했습니다.");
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

/** "00123"이나 "=…" 같은 글자가 숫자·수식으로 바뀌지 않게 보호한다. */
function exSafe_(v) {
  if (typeof v !== "string" || v === "") return v;
  const auto = /^[=+@'-]/.test(v) || exSerial_(v) !== null || /^\d+[-\/.:]\d+/.test(v) || /^(true|false)$/i.test(v);
  return auto ? "'" + v : v;
}

/** 수식이 아닌 셀의 글자를 바꾼다. */
function exReplace_(rng, find, text, wholeCell, matchCase) {
  if (find === "") return;
  const re = new RegExp(find.replace(/[.*+?^${}()|[\]\\]/g, "\\$&"), matchCase ? "g" : "gi");
  const same = (s) => (matchCase ? s === find : s.toLowerCase() === find.toLowerCase());
  const formulas = rng.getFormulas();
  rng.getValues().forEach((row, r) => row.forEach((v, c) => {
    if ((typeof v !== "string" && typeof v !== "number") || v === "" || formulas[r][c] !== "") return;
    const s = String(v);
    const t = wholeCell ? (same(s) ? text : s) : s.replace(re, () => text);
    if (t !== s) rng.getCell(r + 1, c + 1).setValue(typeof v === "string" ? exSafe_(t) : t);
  }));
}

/** 수식이 아닌 글자 셀만 다듬는다. */
function exTextTransform_(rng, op) {
  const values = rng.getValues();
  const formulas = rng.getFormulas();
  values.forEach((row, r) => row.forEach((v, c) => {
    if (typeof v !== "string" || v === "" || formulas[r][c] !== "") return;
    const cell = () => rng.getCell(r + 1, c + 1);
    if (op === "number") {
      const s = v.trim().replace(/,/g, "");
      if (s !== "" && !isNaN(Number(s))) {
        if (cell().getNumberFormat() === "@") cell().setNumberFormat("General");
        cell().setValue(Number(s));
      }
      return;
    }
    const t = op === "trim" ? v.trim() : op === "upper" ? v.toUpperCase() : v.toLowerCase();
    if (t !== v) cell().setValue(exSafe_(t));
  }));
}

function exAutoFit_(rng) {
  rng.getSheet().autoResizeColumns(rng.getColumn(), rng.getNumColumns());
}

function exDeleteEmptyRows_(rng) {
  const ws = rng.getSheet();
  const values = rng.getValues();
  const formulas = rng.getFormulas();
  for (let i = values.length - 1; i >= 0; i--) {
    if (values[i].every((v) => v === "") && formulas[i].every((f) => f === "")) ws.deleteRow(rng.getRow() + i);
  }
}

function exMessage_(title, text) {
  const ui = SpreadsheetApp.getUi();
  ui.alert(title, text, ui.ButtonSet.OK);
}
