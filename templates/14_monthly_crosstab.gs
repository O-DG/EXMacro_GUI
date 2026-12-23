// 월별 집계표 만들기 - EXMacro로 만든 매크로

/** 시트를 열면 매크로 메뉴를 만든다. */
function onOpen() {
  SpreadsheetApp.getUi().createMenu("월별 집계표 만들기")
    .addItem("월별 집계표 만들기", "월별_집계표_만들기")
    .addToUi();
}

/**
 * '지출' 시트를 부서(B열)별, 1~12월로 나눠 더한 표를 '월별집계' 시트에 만듭니다. 피벗 테이블을 몰라도 됩니다.
 */
function 월별_집계표_만들기() {
  const wb = SpreadsheetApp.getActiveSpreadsheet();
  let ws = wb.getActiveSheet();
  let v_연도 = "";
  let v_끝행 = "";
  let v_합계행 = "";

  const ans1 = exAsk_("월별 집계표 만들기", "어느 해를 집계할까요? (예: 2026)", "2026");
  if (ans1 === null) return;
  v_연도 = ans1;
  exAddSheet_(wb, "월별집계", "clear");
  exGroupSummary_(exRange_(exSheet_(wb, "지출"), "*"), 2, 4, "sum", true, exAddSheet_(wb, "월별집계", "keep").getRange("A1"));
  ws = exSheet_(wb, "월별집계");
  ws.activate();
  ws.getRange("B1:M1").setFormula("=COLUMN()-1&\"월\"");
  ws.getRange("N1").setValue("합계");
  exRange_(ws, "B2:M").setFormula("=SUMIFS('지출'!$D:$D,'지출'!$B:$B,$A2,'지출'!$A:$A,\">=\"&DATE(" + exText_(v_연도) + ",COLUMN()-1,1),'지출'!$A:$A,\"<\"&DATE(" + exText_(v_연도) + ",COLUMN(),1))");
  exRange_(ws, "N2:N").setFormula("=SUM(B2:M2)");
  v_끝행 = exStat_(exRange_(ws, "A1:A"), "count");
  v_합계행 = exCalc_(v_끝행, "+", 1);
  exRange_(ws, "A" + exText_(v_합계행)).setValue("합계");
  exRange_(ws, "B" + exText_(v_합계행) + ":N" + exText_(v_합계행)).setFormula("=SUM(B$2:B" + exText_(v_끝행) + ")");
  exRange_(ws, "*").setBorder(true, true, true, true, true, true);
  exRange_(ws, "B2:N").setNumberFormat("#,##0");
  ws.getRange("A1:N1").setFontWeight("bold").setFontColor("#ffffff").setBackground("#1f4e79").setHorizontalAlignment("center");
  exRange_(ws, "A" + exText_(v_합계행) + ":N" + exText_(v_합계행)).setFontWeight("bold").setBackground("#ffeb9c");
  exAutoFit_(exRange_(ws, "*"));
  exMessage_("월별 집계표 만들기", exText_(v_연도) + "년 월별 집계표를 만들었습니다.");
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

/** "00123"이나 "=…" 같은 글자가 숫자·수식으로 바뀌지 않게 보호한다. */
function exSafe_(v) {
  if (typeof v !== "string" || v === "") return v;
  const auto = /^[=+@'-]/.test(v) || exSerial_(v) !== null || /^\d+[-\/.:]\d+/.test(v) || /^(true|false)$/i.test(v);
  return auto ? "'" + v : v;
}

function exAutoFit_(rng) {
  rng.getSheet().autoResizeColumns(rng.getColumn(), rng.getNumColumns());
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

function exMessage_(title, text) {
  const ui = SpreadsheetApp.getUi();
  ui.alert(title, text, ui.ButtonSet.OK);
}

/** 값을 입력받는다. 비워 두면 기본값, 취소하면 null. */
function exAsk_(title, prompt, def) {
  const ui = SpreadsheetApp.getUi();
  const res = ui.prompt(title, def === "" ? prompt : `${prompt}\n(비워 두면 ${def})`, ui.ButtonSet.OK_CANCEL);
  if (res.getSelectedButton() !== ui.Button.OK) return null;
  return res.getResponseText() === "" ? def : res.getResponseText();
}
