// PDF로 저장 - EXMacro로 만든 매크로

/** 시트를 열면 매크로 메뉴를 만든다. */
function onOpen() {
  SpreadsheetApp.getUi().createMenu("PDF로 저장")
    .addItem("PDF로 저장", "PDF로_저장")
    .addToUi();
}

/**
 * 현재 시트를 날짜순으로 정렬한 뒤 오늘 날짜를 붙인 PDF로 저장합니다.
 */
function PDF로_저장() {
  const wb = SpreadsheetApp.getActiveSpreadsheet();
  let ws = wb.getActiveSheet();

  exSort_(exRange_(ws, "*"), 1, true, true);
  exAutoFit_(exRange_(ws, "*"));
  exExportPdf_(wb, ws, "판매보고서_" + exText_(exToday_()));
  exMessage_("PDF로 저장", "PDF를 저장했습니다: 판매보고서_" + exText_(exToday_()) + ".pdf");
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

function exToday_() {
  const d = new Date();
  d.setHours(0, 0, 0, 0);
  return d;
}

function exAutoFit_(rng) {
  rng.getSheet().autoResizeColumns(rng.getColumn(), rng.getNumColumns());
}

function exSort_(rng, column, ascending, header) {
  const body = exBody_(rng, header);
  if (body) body.sort({ column: column, ascending: ascending });
}

function exMessage_(title, text) {
  const ui = SpreadsheetApp.getUi();
  ui.alert(title, text, ui.ButtonSet.OK);
}

/** 시트를 PDF로 만들어 내 드라이브에 저장한다. */
function exExportPdf_(wb, ws, fileName) {
  SpreadsheetApp.flush();
  const url = `https://docs.google.com/spreadsheets/d/${wb.getId()}/export?format=pdf&gid=${ws.getSheetId()}` +
    "&size=A4&portrait=true&fitw=true&gridlines=false";
  const res = UrlFetchApp.fetch(url, { headers: { Authorization: "Bearer " + ScriptApp.getOAuthToken() } });
  DriveApp.createFile(res.getBlob().setName(fileName.replace(/[\\\/:*?"<>|]/g, "_") + ".pdf"));
}
