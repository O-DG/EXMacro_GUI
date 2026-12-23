// 표 서식 꾸미기 - EXMacro로 만든 매크로

/** 시트를 열면 매크로 메뉴를 만든다. */
function onOpen() {
  SpreadsheetApp.getUi().createMenu("표 서식 꾸미기")
    .addItem("표 서식 꾸미기", "표_서식_꾸미기")
    .addToUi();
}

/**
 * 첫 행을 제목으로 강조하고 테두리와 열 너비를 맞춥니다.
 */
function 표_서식_꾸미기() {
  const wb = SpreadsheetApp.getActiveSpreadsheet();
  let ws = wb.getActiveSheet();

  exRange_(ws, "*").setFontSize(11).setBorder(true, true, true, true, true, true);
  ws.getRange("A1:E1").setFontWeight("bold").setFontColor("#ffffff").setBackground("#1f4e79").setHorizontalAlignment("center");
  exRange_(ws, "D2:E").setHorizontalAlignment("right").setNumberFormat("#,##0");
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

function exAutoFit_(rng) {
  rng.getSheet().autoResizeColumns(rng.getColumn(), rng.getNumColumns());
}
