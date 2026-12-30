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
  let ws = exUse_(wb.getActiveSheet());
  let v_연도 = "";
  let v_끝행 = "";
  let v_합계행 = "";

  const ans1 = exAsk_("월별 집계표 만들기", "어느 해를 집계할까요? (예: 2026)", "2026");
  if (ans1 === null) return;
  v_연도 = ans1;
  exAddSheet_(wb, "월별집계", "clear");
  exCrossSummary_(exData_(exSheet_(wb, "지출"), "*"), [2], 4, "sum", true, exRange_(exAddSheet_(wb, "월별집계", "keep"), "A1"), 1, exText_(v_연도));
  ws = exSheet_(wb, "월별집계");
  ws.activate();
  v_끝행 = exStat_(exData_(ws, "A1:A"), "count");
  v_합계행 = exCalc_(v_끝행, "+", 1);
  exRange_(ws, "*").setBorder(true, true, true, true, true, true);
  exRange_(ws, "B2:N").setNumberFormat("#,##0");
  exRange_(ws, "A1:N1").setFontWeight("bold").setFontColor("#ffffff").setBackground("#1f4e79").setHorizontalAlignment("center");
  exRange_(ws, "A" + exText_(v_합계행) + ":N" + exText_(v_합계행)).setFontWeight("bold").setBackground("#ffeb9c");
  exAutoFit_(exRange_(ws, "*"));
  exMessage_("월별 집계표 만들기", exText_(v_연도) + "년 월별 집계표를 만들었습니다.");
}

// ---------- 도우미 함수 ----------

/** 이름으로 시트를 찾는다. 없으면 알기 쉬운 오류를 낸다. */
function exSheet_(wb, name) {
  const sh = exFindSheet_(wb, name);
  if (!sh) throw new Error(`'${name}' 시트를 찾을 수 없습니다.`);
  return exUse_(sh);
}

/** 셀이 있는 시트만 모은다. 차트 시트는 뺀다. */
function exSheets_(wb) {
  return wb.getSheets().filter((s) => s.getType() === SpreadsheetApp.SheetType.GRID);
}

/** 시트를 처음 쓸 때 필터로 숨은 행을 모두 보이게 한다. 숨은 행이 정렬·복사에서 빠지지 않게 하기 위해서다. 매크로가 건 필터는 그대로 둔다. */
function exUse_(sh) {
  if (sh.getType() !== SpreadsheetApp.SheetType.GRID) {
    throw new Error(`지금 열린 '${sh.getName()}'은(는) 차트 시트입니다. 데이터가 있는 시트를 연 뒤 다시 실행하세요.`);
  }
  exUse_.used = exUse_.used || new Set();
  if (exUse_.used.has(sh.getSheetId())) return sh;
  exUse_.used.add(sh.getSheetId());
  const filter = sh.getFilter();
  if (filter) {
    const from = filter.getRange().getColumn();
    for (let c = from; c < from + filter.getRange().getNumColumns(); c++) {
      if (filter.getColumnFilterCriteria(c)) filter.removeColumnFilterCriteria(c);
    }
  }
  return sh;
}

function exFindSheet_(wb, name) {
  const key = String(name).toLowerCase();
  return exSheets_(wb).find((s) => s.getName().toLowerCase() === key) || null;
}

/** 시트를 추가한다. 이미 있으면 mode에 따라 그대로 쓰거나(keep) 비우거나(clear) 멈춘다(error). */
function exAddSheet_(wb, name, mode) {
  const sh = exFindSheet_(wb, name);
  if (!sh) return wb.insertSheet(name, wb.getSheets().length);
  if (mode === "clear") sh.clear();
  if (mode === "error") throw new Error(`'${name}' 시트가 이미 있습니다.`);
  return exUse_(sh);
}

/**
 * "*"는 전체 데이터, "A2:D"처럼 끝 행이 없으면 그 표의 마지막 행까지로 바꾼다. by를 적으면 그 칸이 든 표를 따른다.
 * 시트에 없는 행이나 열이면 시트를 늘린다.
 */
function exRange_(ws, addr, by) {
  if (addr === "*") return ws.getRange(1, 1, Math.max(ws.getLastRow(), 1), Math.max(ws.getLastColumn(), 1));
  const rows = (addr.match(/\d+/g) || [1]).map(Number);
  const cols = addr.toUpperCase().match(/[A-Z]+/g).map((c) => [...c].reduce((n, x) => n * 26 + x.charCodeAt(0) - 64, 0));
  const [top, bottom = top] = rows;
  const [left, right = left] = cols;
  const at = [top, left, bottom - top + 1, right - left + 1];
  let rng;
  try {
    rng = ws.getRange(...at);
  } catch (e) {
    rng = exRoom_(ws, ...at);
  }
  return cols.length > rows.length ? rng.offset(0, 0, exTable_(by ? ws.getRange(by) : rng).getNumRows()) : rng;
}

/** exRange_에서 맨 아래의 합계 줄을 뺀 범위. 합계 줄까지 데이터로 보면 합계가 두 배가 되고 정렬할 때 섞인다. 끝 행을 적은 범위는 그대로 쓴다. */
function exData_(ws, addr, by) {
  const rng = exRange_(ws, addr, by);
  if (/\d$/.test(addr)) return rng;
  return rng.offset(0, 0, Math.max(exDataRow_(exTable_(by ? ws.getRange(by) : rng)) - rng.getRow() + 1, 1));
}

/** 표의 마지막 데이터 행. 맨 아래의 합계 줄과 그 위의 빈 행은 뺀다. */
function exDataRow_(tbl) {
  let n = tbl.getNumRows();
  if (!exTotalName_(tbl.offset(n - 1, 0, 1).getValues()[0])) return tbl.getLastRow();
  const skip = (row) => row.every((v) => v === "") || exTotalName_(row);
  const rows = tbl.getValues();
  while (n > 0 && skip(rows[n - 1])) n--;
  return tbl.getRow() + n - 1;
}

/**
 * rng이 든 표를 rng의 첫 행부터 마지막 행까지 돌려준다. 시트에 표가 하나면 모든 열이고, 빈 열을 사이에 두고 길이가 다른 표가 나란히 있으면 rng의 열이 든 표만이다.
 * rng의 열이 비었으면 왼쪽의 가까운 표를 따른다. 표가 아닌 덩어리(exTableRows_)와 길이가 비슷한 덩어리(exApart_)는 빈 열로 나눠 꾸민 한 표로 본다.
 */
function exTable_(rng) {
  const ws = rng.getSheet();
  const top = rng.getRow();
  const width = Math.max(ws.getLastColumn(), 1);
  const rows = Math.max(ws.getLastRow() - top + 1, 1);
  const all = ws.getRange(top, 1, rows, width);
  // 제목만 있고 비어 있는 열에서 끊기지 않게 바로 윗줄도 본다. 이 두 줄에 빈 열이 없으면 표는 하나다.
  const up = top > 1 ? 1 : 0;
  const head = all.offset(-up, 0, up + 1).getValues();
  const used = head[0].map((_, c) => head.some((row) => row[c] !== ""));
  if (!used.includes(false)) return all;
  const formulas = all.getFormulas();
  all.getValues().forEach((row, r) => row.forEach((v, c) => {
    if (v !== "" || formulas[r][c] !== "") used[c] = true;
  }));
  const left = rng.getColumn() - 1;
  const end = used.lastIndexOf(true, Math.min(left + rng.getNumColumns(), width) - 1);
  for (let c = left; c <= end; c++) used[c] = true; // rng에 든 열은 모두 한 표다.
  const parts = [];
  used.forEach((u, c) => {
    if (u && !used[c - 1]) parts.push([c, c]);
    if (u) parts[parts.length - 1][1] = c;
  });
  if (parts.length < 2) return all;
  const cells = (p) => all.offset(0, p[0], rows, p[1] - p[0] + 1);
  const k = Math.max(parts.filter((p) => p[0] <= left).length - 1, 0);
  const mine = cells(parts[k]);
  let [a, b] = [k, k];
  while (a > 0 && !exApart_(mine, cells(parts[a - 1]))) a--;
  while (b < parts.length - 1 && !exApart_(mine, cells(parts[b + 1]))) b++;
  if (a === 0 && b === parts.length - 1) return all;
  const tbl = all.offset(0, parts[a][0], rows, parts[b][1] - parts[a][0] + 1);
  return tbl.offset(0, 0, exUsedRows_(tbl));
}

/** 나란한 두 덩어리가 서로 다른 표인가? 둘 다 표이고, 합계 줄을 넣고 세든 빼고 세든 길이가 두 행 이상, 10% 넘게 달라야 한다. */
function exApart_(p, q) {
  return [true, false].every((totals) => {
    const [m, n] = [exTableRows_(p, totals), exTableRows_(q, totals)];
    return m > 0 && n > 0 && Math.abs(m - n) >= 2 && Math.abs(m - n) * 10 > Math.max(m, n);
  });
}

/** 이어진 열들이 표면 행 수, 아니면 0. 두 열 이상이고 절반이 넘는 행에 값이 있어야 표다. totals가 false면 맨 아래의 합계 줄은 빼고 센다. */
function exTableRows_(part, totals) {
  const last = exUsedRows_(part);
  if (part.getNumColumns() < 2 || last === 0) return 0;
  const formulas = part.getFormulas();
  const used = part.getValues().map((row, r) => row.map((v, c) => v !== "" || formulas[r][c] !== ""));
  const first = used.findIndex((row) => row.includes(true)) + 1;
  const most = Math.max(...used[0].map((_, c) => used.filter((row) => row[c]).length));
  if (most * 2 <= last - first) return 0;
  return totals ? last : exDataRow_(part.offset(0, 0, last)) - part.getRow() + 1;
}

/** 범위에서 값이나 수식이 있는 마지막 행까지의 행 수. 없으면 0 */
function exUsedRows_(rng) {
  const values = rng.getValues();
  const formulas = rng.getFormulas();
  let n = values.length;
  while (n > 0 && values[n - 1].every((v, c) => v === "" && formulas[n - 1][c] === "")) n--;
  return n;
}

/**
 * 합계 줄이면 그 종류(합계, 소계, 평균 따위)를 돌려준다. '7월 합계'처럼 앞에 다른 말이 붙었으면 '~합계'다.
 * 첫 칸에 그런 이름이 있거나, 뒤의 칸에 '합계' 따위만 적혀 있고 숫자도 든 행이다.
 */
function exTotalName_(row) {
  const blank = (v) => typeof v === "string" && v.trim() === "";
  const cells = row.filter((v) => !blank(v));
  const first = exTotalWord_(cells[0], false);
  if (first && first[0] !== "?") return first;
  if (!cells.some((v) => typeof v === "number")) return "";
  // '회의 요약'처럼 다른 글자도 있는 행은 합계 줄이 아니다.
  if (first) return cells.slice(1).some((v) => typeof v === "string") ? "" : first.replace("?", "~");
  // 숫자가 든 행에서 빈칸을 두고 떨어져 있는 '합계'는 표 옆에 따로 적은 것이다.
  const start = row.findIndex((v) => !blank(v));
  const beside = (i) => i > 0 && blank(row[i - 1]) && row.slice(start + 1, i).some((v) => typeof v === "number");
  return row.map((v, i) => (beside(i) ? "" : exTotalWord_(v, true))).find((t) => t !== "") || "";
}

/**
 * 합계 줄의 이름이면 그 종류를 돌려준다. '합계(원)'은 '합계', '7월 합계'는 '~합계', 분명하지 않은 '수입 계'와 '부산 요약'은 '?계'와 '?소계'다.
 * exact면 '합계'처럼 그 말만 적은 것만 본다.
 */
function exTotalWord_(v, exact) {
  if (typeof v !== "string" || v.length > 60) return "";
  let s = v.replace(/[:：]/g, "").replace(/\s+/g, " ").trim().toLowerCase();
  if (!exact) s = s.replace(/ ?\([^(]*\)$/, "");
  const t = s.replace(/ /g, "");
  if (t === "" || t.length > 20) return "";
  if (exact) return /^(합계|총계|총합계|소계|계|누계|total|subtotal|grandtotal)$/.test(t) ? t : "";
  if (/(^| )[산수염불탄질규효요원비]소계$/.test(s)) return ""; // 산소계, 염소계 따위는 물질의 이름이다.
  const hit = t.match(/^(.*?)(총합계|합계|총계|소계|누계|평균|grandtotal|subtotal|total|average)(금액|액)?$/);
  if (hit) return (hit[1] ? "~" : "") + hit[2];
  if (/^(계|총액|총금액|최댓값|최솟값|최대값|최소값)$/.test(t)) return t;
  // '회 계'처럼 띄어 쓴 낱말은 합계가 아니다. '요약'은 Excel의 부분합이 적는다.
  return /[^ ]{2} 계$/.test(s) ? "?계" : /. 요약$/.test(s) ? "?소계" : "";
}

/** 값을 글자로 바꾼다. 날짜는 yyyy-mm-dd 형식. */
function exText_(v) {
  if (v instanceof Date) {
    const tz = SpreadsheetApp.getActiveSpreadsheet().getSpreadsheetTimeZone();
    const time = Utilities.formatDate(v, tz, "HH:mm:ss");
    return Utilities.formatDate(v, tz, time === "00:00:00" ? "yyyy-MM-dd" : "yyyy-MM-dd HH:mm");
  }
  if (typeof v === "number") return String(Number(v.toPrecision(15))); // 0.1 + 0.2가 0.30000000000000004로 보이지 않게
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

/** 숫자나 날짜로 비교할 수 있으면 그 값을, 아니면 null을 돌려준다. 15자리가 넘는 번호는 끝자리를 잃으므로 글자로 본다. */
function exSerial_(v) {
  if (typeof v === "number") return v;
  if (v instanceof Date) {
    return Date.UTC(v.getFullYear(), v.getMonth(), v.getDate(), v.getHours(), v.getMinutes(), v.getSeconds()) / 86400000 + 25569;
  }
  if (typeof v !== "string") return null;
  const s = v.trim().replace(/,/g, "");
  if (/^\d{16,}$/.test(s)) return null;
  if (s !== "" && !isNaN(Number(s))) return Number(s);
  const m = s.match(/^(\d{4})-(\d{2})-(\d{2})(?: (\d{1,2}):(\d{2})(?::(\d{2}))?)?$/);
  return m ? Date.UTC(+m[1], m[2] - 1, +m[3], +(m[4] || 0), +(m[5] || 0), +(m[6] || 0)) / 86400000 + 25569 : null;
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

/** "00123", "50%", "=…" 같은 글자가 숫자·날짜·수식으로 바뀌지 않게 보호한다. */
function exSafe_(v) {
  if (typeof v !== "string") return v;
  const month = /^(\d+ ?[년월시]|오전|오후)|\b(jan|feb|mar|apr|may|jun|jul|aug|sep|oct|nov|dec)/i;
  const auto = /^[=+@'#-]/.test(v) || /^(true|false)$/i.test(v) || exSerial_(v) !== null ||
    (/\d/.test(v) && (!/[a-z가-힣]/i.test(v) || month.test(v)));
  return auto ? "'" + v : v;
}

/** 2026.1.5, 2026년 1월 5일, 26/1/5(월), 20260105처럼 적은 날짜의 [값, 표시 형식]. 뒤에 시각이 있어도 된다. 날짜가 아니면 null */
function exTextDate_(v) {
  if (Number.isInteger(v) && v >= 19010101 && v <= 99991231) v = String(v);
  if (typeof v !== "string") return null;
  const t = v.replace(/\u00a0/g, " ").replace(/^ +| +$/g, "");
  if (t.length > 40) return null;
  let clock = t.replace(/(:\d\d)\.\d+$/, "$1");
  const part = clock.replace(/^(\d{4})(\d\d)(\d\d)$/, "$1-$2-$3").replace(/[월화수목금토일]요일/g, "")
    .replace(/\([월화수목금토일]?\)/g, "").split(/[-년월일.\/T ]+/).filter((p) => p !== "");
  const dated = part.length > 2;
  let day = 0;
  if (dated) {
    const [y, m, d] = part;
    if (!/^(\d\d|\d{4})$/.test(y) || !/^\d\d?$/.test(m) || !/^\d\d?$/.test(d)) return null;
    const year = Number(y) + (y.length === 4 ? 0 : y < "50" ? 2000 : 1900);
    const at = new Date(Date.UTC(year, m - 1, d));
    if (year < 1901 || at.getUTCMonth() !== m - 1 || at.getUTCDate() !== Number(d)) return null;
    day = at.getTime() / 86400000 + 25569;
    clock = part.slice(3).join(" ");
    if (clock === "") return [day, "yyyy-mm-dd"];
  }
  const m = clock.match(/^(?:(오전|오후) )?(\d\d?):([0-5]\d)(?::([0-5]\d))?$/);
  if (!m || (m[1] ? m[2] < 1 || m[2] > 12 : m[2] > 23)) return null;
  const hour = m[1] ? (m[2] % 12) + (m[1] === "오후" ? 12 : 0) : Number(m[2]);
  const time = (hour * 3600 + m[3] * 60 + Number(m[4] || 0)) / 86400;
  const format = `${dated ? "yyyy-mm-dd hh" : m[2].length === 2 ? "hh" : "h"}:mm${m[4] ? ":ss" : ""}`;
  return [day + time, dated && time === 0 ? "yyyy-mm-dd" : format];
}

function exAutoFit_(rng) {
  rng.getSheet().autoResizeColumns(rng.getColumn(), rng.getNumColumns());
}

/** 시트의 행과 열이 모자라면 늘린 뒤 그 범위를 돌려준다. */
function exRoom_(ws, row, col, rows, cols) {
  const down = row + rows - 1 - ws.getMaxRows();
  const right = col + cols - 1 - ws.getMaxColumns();
  if (down > 0) ws.insertRowsAfter(ws.getMaxRows(), down);
  if (right > 0) ws.insertColumnsAfter(ws.getMaxColumns(), right);
  return ws.getRange(row, col, rows, cols);
}

/** 묶을 열들의 값을 이은 글자. 모두 비었으면 빈 글자 */
function exGroupKey_(row, keyCols) {
  const parts = keyCols.map((c) => exText_(row[c - 1]).trim());
  return parts.every((t) => t === "") ? "" : parts.join("\0");
}

/** 행에서 묶을 열들의 값. row가 null이면 '항목'이라고 적는다. */
function exGroupNames_(row, keyCols) {
  const many = keyCols.length > 1;
  return keyCols.map((c, i) => {
    if (!row) return "항목" + (many ? i + 1 : "");
    return many && exText_(row[c - 1]).trim() === "" ? "(빈칸)" : exSafe_(row[c - 1]);
  });
}

/** 이전 집계 결과(첫 열에서 이어진 행)를 지운다. */
function exClearOld_(dst, wide) {
  const ws = dst.getSheet();
  const row = dst.getRow();
  if (ws.getLastRow() < row) return;
  const old = ws.getRange(row, dst.getColumn(), ws.getLastRow() - row + 1, 1).getValues();
  const n = [...old, [""]].findIndex((r) => r[0] === "");
  if (n > 0) exRoom_(ws, row, dst.getColumn(), n, wide).clearContent();
}

/**
 * keyCols 값별로, byCol의 값마다 가로로 나눠 valCol을 집계한다. 맨 뒤와 맨 아래에 합계를 둔다.
 * year가 "-"가 아니면 byCol은 날짜고 1~12월로 나눈다. 그때 year는 집계할 해이고, 비었으면 모든 해를 더한다.
 */
function exCrossSummary_(src, keyCols, valCol, func, header, dst, byCol, year) {
  const months = year !== "-";
  let y = months ? parseInt(year.trim(), 10) || 0 : 0;
  if (months && y === 0 && year.trim() !== "") throw new Error(`집계할 해를 숫자로 적으세요: ${year}`);
  if (y > 0 && y < 100) y += 2000;
  const label = { average: "평균", max: "최댓값", min: "최솟값" }[func] || "합계";
  const data = src.getValues();
  const rows = data.slice(header ? 1 : 0).filter((row) => exGroupKey_(row, keyCols) !== "");
  const part = (row) => exText_(row[byCol - 1]).trim() || "(빈칸)";
  // 숫자는 크기로 견주어 2월이 10월보다 앞선다.
  const order = (t) => t.replace(/\d+/g, (d) => d.padStart(10, "0")).toLowerCase();
  const names = months ? Array.from({ length: 12 }, (_, i) => `${i + 1}월`)
    : [...new Set(rows.map(part))].sort((a, b) => (order(a) < order(b) ? -1 : 1));
  if (names.length > 300) throw new Error("가로로 나눌 열에 서로 다른 값이 300가지가 넘습니다. 값의 종류가 적은 열을 고르세요.");
  const last = names.length;
  const lists = () => Array.from({ length: last + 1 }, () => []);
  const bottom = lists();
  const groups = new Map();
  rows.forEach((row) => {
    const day = months ? exDay_(row[byCol - 1]) : null;
    if (months && (day === null || (y > 0 && day[0] !== y))) return;
    const at = months ? day[1] - 1 : names.indexOf(part(row));
    const key = exGroupKey_(row, keyCols);
    if (!groups.has(key)) groups.set(key, { names: exGroupNames_(row, keyCols), lists: lists() });
    const v = func === "count" ? 1 : row[valCol - 1];
    if (typeof v === "number") [groups.get(key).lists, bottom].forEach((g) => [at, last].forEach((c) => g[c].push(v)));
  });
  if (months && !data.slice(header ? 1 : 0).some((row) => exDay_(row[byCol - 1]) !== null)) {
    throw new Error("월별로 나눌 열에 날짜가 없습니다. 날짜가 든 열을 고르세요.");
  }
  const sum = (list) => list.reduce((a, b) => a + b, 0);
  const one = (list) => (list.length === 0 ? ""
    : func === "max" || func === "min" ? list.reduce((a, b) => Math[func](a, b))
    : func === "average" ? sum(list) / list.length : sum(list));
  const out = [[...exGroupNames_(header ? data[0] : null, keyCols), ...names.map(exSafe_), label]];
  groups.forEach((g) => out.push([...g.names, ...g.lists.map(one)]));
  out.push([label, ...keyCols.slice(1).map(() => ""), ...bottom.map(one)]);
  // 지난번에 가로로 나눈 값이 더 많았으면 그 열까지 지운다.
  const ws = dst.getSheet();
  const [row, col] = [dst.getRow(), dst.getColumn()];
  const head = months || ws.getLastColumn() < col ? [] : ws.getRange(row, col, 1, ws.getLastColumn() - col + 1).getValues()[0];
  exClearOld_(dst, Math.max(out[0].length, [...head, ""].indexOf("")));
  exRoom_(ws, row, col, out.length, out[0].length).setValues(out);
}

/** 날짜, 날짜로 읽히는 글자, 20260105 같은 숫자의 [해, 달]. 날짜가 아니면 null */
function exDay_(v) {
  const x = v instanceof Date ? null : exTextDate_(v);
  if (x && !/^y/.test(x[1])) return null;
  const t = v instanceof Date ? exText_(v) : x ? new Date(Math.round((x[0] - 25569) * 86400000)).toISOString() : "";
  return t === "" ? null : [Number(t.slice(0, 4)), Number(t.slice(5, 7))];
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
