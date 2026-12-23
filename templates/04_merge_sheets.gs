// 시트 합치기 - EXMacro로 만든 매크로

/** 시트를 열면 매크로 메뉴를 만든다. */
function onOpen() {
  SpreadsheetApp.getUi().createMenu("시트 합치기")
    .addItem("시트 합치기", "시트_합치기")
    .addToUi();
}

/**
 * 모든 시트의 데이터를 '통합' 시트 하나에 모읍니다. 제목 행은 한 번만 넣습니다.
 */
function 시트_합치기() {
  const wb = SpreadsheetApp.getActiveSpreadsheet();
  let ws = wb.getActiveSheet();
  let v_건수 = "";

  exMergeSheets_(wb, "통합", true);
  ws = exSheet_(wb, "통합");
  ws.activate();
  ws.getRange("A1:C1").setFontWeight("bold").setFontColor("#ffffff").setBackground("#1f4e79").setHorizontalAlignment("center");
  exAutoFit_(exRange_(ws, "*"));
  v_건수 = exStat_(exRange_(ws, "A2:A"), "count");
  exMessage_("시트 합치기", exText_(v_건수) + "행을 '통합' 시트에 모았습니다.");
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

/** 시트를 추가한다. 이미 있으면 mode에 따라 그대로 쓰거나(keep) 비우거나(clear) 멈춘다(error). */
function exAddSheet_(wb, name, mode) {
  const sh = exFindSheet_(wb, name);
  if (!sh) return wb.insertSheet(name, wb.getSheets().length);
  if (mode === "clear") sh.clear();
  if (mode === "error") throw new Error(`'${name}' 시트가 이미 있습니다.`);
  return sh;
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

/** 제목 행을 뺀 나머지 범위. 데이터가 없으면 null. */
function exBody_(rng, header) {
  if (!header) return rng;
  const n = rng.getNumRows();
  return n < 2 ? null : rng.offset(1, 0, n - 1);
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

/** 다른 모든 시트의 데이터를 한 시트에 이어 붙인다. header면 제목 행은 한 번만 넣는다. */
function exMergeSheets_(wb, name, header) {
  const dst = exAddSheet_(wb, name, "clear");
  let next = 1;
  wb.getSheets().forEach((sh) => {
    if (sh.getSheetId() === dst.getSheetId() || sh.getLastRow() === 0) return;
    const src = exBody_(exRange_(sh, "*"), header && next > 1);
    if (!src) return;
    const rows = src.getNumRows();
    const cols = src.getNumColumns();
    const lack = next + rows - 1 - dst.getMaxRows();
    if (lack > 0) dst.insertRowsAfter(dst.getMaxRows(), lack);
    if (cols > dst.getMaxColumns()) dst.insertColumnsAfter(dst.getMaxColumns(), cols - dst.getMaxColumns());
    const to = dst.getRange(next, 1, rows, cols);
    src.copyTo(to, { contentsOnly: true });
    to.setNumberFormats(src.getNumberFormats());
    next += rows;
  });
}

function exMessage_(title, text) {
  const ui = SpreadsheetApp.getUi();
  ui.alert(title, text, ui.ButtonSet.OK);
}
