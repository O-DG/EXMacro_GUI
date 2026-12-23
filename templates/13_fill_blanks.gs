// 병합 풀고 빈칸 채우기 - EXMacro로 만든 매크로

/** 시트를 열면 매크로 메뉴를 만든다. */
function onOpen() {
  SpreadsheetApp.getUi().createMenu("병합 풀고 빈칸 채우기")
    .addItem("병합 풀고 빈칸 채우기", "병합_풀고_빈칸_채우기")
    .addToUi();
}

/**
 * A, B열의 병합을 풀고 빈칸을 바로 위 값으로 채워, 정렬·필터·집계를 할 수 있는 표로 바꿉니다.
 */
function 병합_풀고_빈칸_채우기() {
  const wb = SpreadsheetApp.getActiveSpreadsheet();
  let ws = wb.getActiveSheet();
  let v_위a = "";
  let v_위b = "";
  let v_채움 = "";

  ws.getRange("A:B").breakApart();
  v_위a = "";
  v_위b = "";
  v_채움 = 0;
  const sh1 = ws;
  const last1 = exLastRow_(sh1, 3);
  for (let r1 = 2; r1 <= last1; r1++) {
    if (exTest_(sh1.getRange("A" + r1).getValue(), "empty", "")) {
      exRange_(ws, "A" + String(r1)).setValue(v_위a);
      v_채움 = exCalc_(v_채움, "+", 1);
    } else {
      v_위a = sh1.getRange("A" + r1).getValue();
    }
    if (exTest_(sh1.getRange("B" + r1).getValue(), "empty", "")) {
      exRange_(ws, "B" + String(r1)).setValue(v_위b);
      v_채움 = exCalc_(v_채움, "+", 1);
    } else {
      v_위b = sh1.getRange("B" + r1).getValue();
    }
  }
  exMessage_("병합 풀고 빈칸 채우기", "빈칸 " + exText_(v_채움) + "개를 채웠습니다.");
}

// ---------- 도우미 함수 ----------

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

function exMessage_(title, text) {
  const ui = SpreadsheetApp.getUi();
  ui.alert(title, text, ui.ButtonSet.OK);
}
