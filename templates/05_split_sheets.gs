// 지점별 시트 나누기 - EXMacro로 만든 매크로

/** 시트를 열면 매크로 메뉴를 만든다. */
function onOpen() {
  SpreadsheetApp.getUi().createMenu("지점별 시트 나누기")
    .addItem("지점별 시트 나누기", "지점별_시트_나누기")
    .addToUi();
}

/**
 * 지점(B열) 값마다 시트를 만들어 해당하는 행을 나눠 담습니다.
 */
function 지점별_시트_나누기() {
  const wb = SpreadsheetApp.getActiveSpreadsheet();
  let ws = wb.getActiveSheet();

  if (!exConfirm_("지점별 시트 나누기", "B열 값별로 시트를 나눕니다. 계속할까요?")) return;
  exSplitByColumn_(wb, exRange_(ws, "*"), 2, "지점_");
  exMessage_("지점별 시트 나누기", "시트를 나눴습니다.");
}

// ---------- 도우미 함수 ----------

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

/** 첫 행을 제목으로 보고, keyCol 값마다 시트를 만들어 행을 나눠 담는다. 같은 이름의 시트는 비우고 다시 채운다. */
function exSplitByColumn_(wb, src, keyCol, prefix) {
  const data = src.getValues();
  if (data.length < 2) return;
  const formats = src.getNumberFormats();
  const groups = new Map();
  for (let i = 1; i < data.length; i++) {
    const key = exText_(data[i][keyCol - 1]).trim();
    if (key === "") continue;
    const name = (prefix + key).replace(/[\\\/?*\[\]:']/g, "_").trim().slice(0, 31);
    if (name.toLowerCase() === src.getSheet().getName().toLowerCase()) {
      throw new Error(`나눌 시트 이름이 원본 시트와 같습니다: ${name}`);
    }
    const id = name.toLowerCase();
    if (!groups.has(id)) groups.set(id, { name: name, rows: [data[0].map(exSafe_)] });
    groups.get(id).rows.push(data[i].map(exSafe_));
  }
  const cols = data[0].length;
  groups.forEach((g) => {
    const dst = exAddSheet_(wb, g.name, "clear");
    const n = g.rows.length;
    if (n > dst.getMaxRows()) dst.insertRowsAfter(dst.getMaxRows(), n - dst.getMaxRows());
    if (cols > dst.getMaxColumns()) dst.insertColumnsAfter(dst.getMaxColumns(), cols - dst.getMaxColumns());
    dst.getRange(1, 1, n, cols).setValues(g.rows);
    dst.getRange(2, 1, n - 1, cols).setNumberFormats(Array(n - 1).fill(formats[1]));
    dst.autoResizeColumns(1, cols);
  });
  src.getSheet().activate();
}

function exMessage_(title, text) {
  const ui = SpreadsheetApp.getUi();
  ui.alert(title, text, ui.ButtonSet.OK);
}

function exConfirm_(title, text) {
  const ui = SpreadsheetApp.getUi();
  return ui.alert(title, text, ui.ButtonSet.YES_NO) === ui.Button.YES;
}
