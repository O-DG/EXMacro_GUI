// 품목별 집계와 차트 - EXMacro로 만든 매크로

/** 시트를 열면 매크로 메뉴를 만든다. */
function onOpen() {
  SpreadsheetApp.getUi().createMenu("품목별 집계와 차트")
    .addItem("품목별 집계와 차트", "품목별_집계와_차트")
    .addToUi();
}

/**
 * 품목(C열)별 수량(D열) 합계를 '집계' 시트에 만들고 많은 순으로 정렬해 차트를 그립니다.
 */
function 품목별_집계와_차트() {
  const wb = SpreadsheetApp.getActiveSpreadsheet();
  let ws = wb.getActiveSheet();

  exGroupSummary_(exRange_(ws, "*"), 3, 4, "sum", true, exAddSheet_(wb, "집계", "keep").getRange("A1"));
  ws = exSheet_(wb, "집계");
  ws.activate();
  exSort_(exRange_(ws, "A1:B"), 2, false, true);
  ws.getRange("A1:B1").setFontWeight("bold").setFontColor("#ffffff").setBackground("#1f4e79").setHorizontalAlignment("center");
  exAutoFit_(exRange_(ws, "A1:B"));
  exChart_(exRange_(ws, "A1:B"), ws.getRange("D2"), Charts.ChartType.COLUMN, "품목별 수량");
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

function exAutoFit_(rng) {
  rng.getSheet().autoResizeColumns(rng.getColumn(), rng.getNumColumns());
}

function exSort_(rng, column, ascending, header) {
  const body = exBody_(rng, header);
  if (body) body.sort({ column: column, ascending: ascending });
}

/** keyCol 값별로 valCol을 집계해 dst부터 두 열로 적는다. */
function exGroupSummary_(src, keyCol, valCol, func, header, dst) {
  const label = { sum: "합계", count: "개수", average: "평균", max: "최댓값", min: "최솟값" }[func];
  const data = src.getValues();
  const groups = new Map();
  data.slice(header ? 1 : 0).forEach((row) => {
    const key = exText_(row[keyCol - 1]).trim();
    if (key === "") return;
    if (!groups.has(key)) groups.set(key, { first: row[keyCol - 1], count: 0, nums: [] });
    const g = groups.get(key);
    g.count++;
    const v = row[valCol - 1];
    if (typeof v === "number") g.nums.push(v);
  });
  const out = [header ? [data[0][keyCol - 1], exText_(data[0][valCol - 1]) + " " + label] : ["항목", label]];
  groups.forEach((g) => {
    const sum = g.nums.reduce((a, b) => a + b, 0);
    const v = func === "sum" ? sum
      : func === "count" ? g.count
      : g.nums.length === 0 ? 0
      : func === "average" ? sum / g.nums.length
      : g.nums.reduce((a, b) => (func === "max" ? Math.max(a, b) : Math.min(a, b)));
    out.push([exSafe_(g.first), v]);
  });
  // 이전 집계 결과(이어진 행)를 지운다.
  const ws = dst.getSheet();
  const row = dst.getRow();
  const col = dst.getColumn();
  let n = 0;
  if (ws.getLastRow() >= row) {
    const old = ws.getRange(row, col, ws.getLastRow() - row + 1, 1).getValues();
    while (n < old.length && old[n][0] !== "") n++;
  }
  if (n > 0) ws.getRange(row, col, n, 2).clearContent();
  ws.getRange(row, col, out.length, 2).setValues(out);
}

/** 같은 자리에 같은 제목의 차트가 있으면 새로 바꾼다. */
function exChart_(src, at, type, title) {
  const ws = at.getSheet();
  ws.getCharts().forEach((c) => {
    const p = c.getContainerInfo();
    if (p.getAnchorRow() === at.getRow() && p.getAnchorColumn() === at.getColumn() &&
      (c.getOptions().get("title") || "") === title) ws.removeChart(c);
  });
  ws.insertChart(ws.newChart().setChartType(type).addRange(src).setNumHeaders(1)
    .setPosition(at.getRow(), at.getColumn(), 0, 0).setOption("title", title).build());
}
