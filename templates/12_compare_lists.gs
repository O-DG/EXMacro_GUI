// 두 명단 대조 - EXMacro로 만든 매크로

/** 시트를 열면 매크로 메뉴를 만든다. */
function onOpen() {
  SpreadsheetApp.getUi().createMenu("두 명단 대조")
    .addItem("두 명단 대조", "두_명단_대조")
    .addToUi();
}

/**
 * '이번달' 시트와 '지난달' 시트를 사번(A열)로 대조해 신규, 변경, 빠진 사람을 찾아 색으로 표시합니다.
 */
function 두_명단_대조() {
  const wb = SpreadsheetApp.getActiveSpreadsheet();
  let ws = exUse_(wb.getActiveSheet());
  let v_신규 = "";
  let v_변경 = "";
  let v_빠짐 = "";

  exColumn_(exRange_(exSheet_(wb, "이번달"), "D2:D", "A2"), exData_(exSheet_(wb, "이번달"), "D2:D", "A2"), "결과", "=IF($A2=\"\",\"\",IF(COUNTIF('지난달'!$A:$A,$A2)=0,\"신규\",IFERROR(IF(OR(TRIM(INDEX('지난달'!$B:$B,MATCH($A2,'지난달'!$A:$A,0)))<>TRIM($B2),TRIM(INDEX('지난달'!$C:$C,MATCH($A2,'지난달'!$A:$A,0)))<>TRIM($C2)),\"변경\",\"유지\"),\"확인 필요\")))");
  exColumn_(exRange_(exSheet_(wb, "지난달"), "D2:D", "A2"), exData_(exSheet_(wb, "지난달"), "D2:D", "A2"), "결과", "=IF($A2=\"\",\"\",IF(COUNTIF('이번달'!$A:$A,$A2)=0,\"빠짐\",\"유지\"))");
  exHighlight_(exData_(exSheet_(wb, "이번달"), "A2:D"), ["$D2", "=", "신규"], false, "#c6efce");
  exHighlight_(exData_(exSheet_(wb, "이번달"), "A2:D"), ["$D2", "=", "변경"], false, "#ffeb9c");
  exHighlight_(exData_(exSheet_(wb, "지난달"), "A2:D"), ["$D2", "=", "빠짐"], false, "#ffd6be");
  v_신규 = 0;
  v_변경 = 0;
  v_빠짐 = 0;
  const sh1 = exSheet_(wb, "이번달");
  const last1 = exLastRow_(sh1, 1, 2);
  for (let r1 = 2; r1 <= last1; r1++) {
    if (exTest_(sh1.getRange("D" + r1).getValue(), "=", "신규")) {
      v_신규 = exCalc_(v_신규, "+", 1);
    }
    if (exTest_(sh1.getRange("D" + r1).getValue(), "=", "변경")) {
      v_변경 = exCalc_(v_변경, "+", 1);
    }
  }
  const sh2 = exSheet_(wb, "지난달");
  const last2 = exLastRow_(sh2, 1, 2);
  for (let r2 = 2; r2 <= last2; r2++) {
    if (exTest_(sh2.getRange("D" + r2).getValue(), "=", "빠짐")) {
      v_빠짐 = exCalc_(v_빠짐, "+", 1);
    }
  }
  ws = exSheet_(wb, "이번달");
  ws.activate();
  exMessage_("두 명단 대조", "신규 " + exText_(v_신규) + "명, 변경 " + exText_(v_변경) + "명, 빠짐 " + exText_(v_빠짐) + "명입니다. 빠진 사람은 '지난달' 시트에 표시했습니다.");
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

/** col열에서 top행부터 데이터가 있는 마지막 행. 맨 아래의 합계 줄은 뺀다. 없으면 0. */
function exLastRow_(ws, col, top) {
  if (ws.getLastRow() < top) return 0;
  const tbl = exTable_(ws.getRange(top, col));
  const at = col - tbl.getColumn();
  if (at < 0 || at >= tbl.getNumColumns()) return 0; // 빈 열
  const key = tbl.offset(0, at, tbl.getNumRows(), 1);
  const n = exUsedRows_(key);
  if (n === 0) return 0;
  const rows = exDataRow_(tbl.offset(0, 0, n)) - top + 1;
  const last = rows > 0 ? exUsedRows_(key.offset(0, 0, rows)) : 0;
  return last > 0 ? top + last - 1 : 0;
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

/** 두 값을 비교한다. 양쪽이 숫자/날짜면 크기로, 아니면 대소문자 구분 없이 글자로 비교한다. b가 날짜뿐이면 a의 시각은 보지 않는다. */
function exTest_(a, op, b) {
  if (exIsError_(a) || exIsError_(b)) return false;
  let s = exText_(a).toLowerCase();
  const t = exText_(b).toLowerCase();
  if (op === "empty") return s.trim() === "";
  if (op === "!empty") return s.trim() !== "";
  if (op === "contains") return s.includes(t);
  if (op === "!contains") return !s.includes(t);
  if (op === "starts") return s.startsWith(t);
  if ((s === "") !== (t === "")) return op === "<>";
  if (/^\d{4}-\d\d-\d\d$/.test(t) && /^\d{4}-\d\d-\d\d[ t]/.test(s)) a = s = s.slice(0, 10);
  const x = exSerial_(a);
  const y = exSerial_(b);
  if ((x === null) !== (y === null) && /^[<>]=?$/.test(op)) return false; // 글자는 숫자보다 크지도 작지도 않다
  let c = s < t ? -1 : s > t ? 1 : 0;
  if (x !== null && y !== null) c = x.toPrecision(15) === y.toPrecision(15) ? 0 : x - y; // 0.1 + 0.2와 0.3은 같다
  if (op === "=") return c === 0;
  if (op === "<>") return c !== 0;
  if (op === ">") return c > 0;
  if (op === ">=") return c >= 0;
  if (op === "<") return c < 0;
  return c <= 0;
}

function exIsError_(v) {
  return typeof v === "string" && /^#(N\/A|REF!|VALUE!|DIV\/0!|NAME\?|NUM!|NULL!|ERROR!)$/.test(v);
}

/** "00123", "50%", "=…" 같은 글자가 숫자·날짜·수식으로 바뀌지 않게 보호한다. */
function exSafe_(v) {
  if (typeof v !== "string") return v;
  const month = /^(\d+ ?[년월시]|오전|오후)|\b(jan|feb|mar|apr|may|jun|jul|aug|sep|oct|nov|dec)/i;
  const auto = /^[=+@'#-]/.test(v) || /^(true|false)$/i.test(v) || exSerial_(v) !== null ||
    (/\d/.test(v) && (!/[a-z가-힣]/i.test(v) || month.test(v)));
  return auto ? "'" + v : v;
}

/** 제목이 있는 새 열을 채운다. 제목을 적고 나면 옆의 다른 표와 이어져 보일 수 있으므로, 범위는 부르기 전에 모두 정해 둔다. */
function exColumn_(whole, data, title, formula, format) {
  exTitle_(whole, title);
  exFormula_(data, formula, format);
}

/** 수식을 넣는다. 텍스트 형식인 칸에서는 수식이 계산되지 않고 글자로 남으므로 먼저 푼다. */
function exFormula_(rng, formula, format) {
  const shown = rng.getNumberFormats();
  if (shown.some((r) => r.includes("@"))) {
    rng.setNumberFormats(shown.map((r) => r.map((f) => (f === "@" ? "General" : f))));
  }
  rng.setFormula(formula);
  if (format) rng.setNumberFormat(format);
}

/** 범위 바로 위 칸에 제목을 적는다. 비어 있던 칸이면 새 열로 보고 왼쪽 열과 같은 모양으로 꾸민다. */
function exTitle_(rng, title) {
  const head = rng.offset(-1, 0, 1, 1);
  if (head.isBlank() && head.getColumn() > 1) {
    const col = rng.offset(-1, 0, rng.getNumRows() + 1, 1);
    col.offset(0, -1).copyTo(col, { formatOnly: true });
    col.setNumberFormat("General");
  }
  head.setValue(exSafe_(title));
}

/** cell이 조건에 맞는지 가리는 수식. exTest_처럼 글자로 저장된 숫자도 숫자로 견준다. isDay는 날짜가 든 열인가 */
function exRule_(cell, op, v, isDay) {
  const s = `"${v.replace(/"/g, '""')}"`;
  const x = isDay ? `TEXT(${cell},"yyyy-mm-dd")` : cell;
  const used = `=AND(${cell}<>"",`;
  if (op === "empty") return `=LEN(TRIM(${cell}))=0`;
  if (op === "!empty") return `=LEN(TRIM(${cell}))>0`;
  // SEARCH는 *, ?, ~를 다른 뜻으로 본다.
  if (op === "contains") return `${used}ISNUMBER(FIND(UPPER(${s}),UPPER(${x}))))`;
  if (op === "!contains") return `${used}ISERROR(FIND(UPPER(${s}),UPPER(${x}))))`;
  if (op === "starts") return `${used}LEFT(${x},LEN(${s}))=${s})`;
  const n = exSerial_(v);
  const day = (a) => (/^\d{4}-\d\d-\d\d$/.test(v) ? `INT(${a})` : a);
  if (op !== "=" && op !== "<>") return n === null ? "=FALSE" : `=AND(ISNUMBER(${cell}),${day(cell)}${op}${n})`;
  if (n === null) return `${used}${cell}&""${op}${s})`;
  return `${used}IFERROR(${day(`VALUE(${cell})`)}${op}${n},${op === "=" ? "FALSE" : "TRUE"}))`;
}

/** 조건부 서식을 넣는다. 같은 규칙이 있으면 지우고 다시 만든다. tests는 첫 행에서 견줄 칸, 비교, 값을 차례로 적은 배열이고, either면 하나만 맞아도 칠한다. */
function exHighlight_(rng, tests, either, color) {
  const ws = rng.getSheet();
  const parts = [];
  for (let i = 0; i < tests.length; i += 3) {
    const cells = ws.getRange(tests[i].replace("$", "")).offset(0, 0, rng.getNumRows(), 1).getValues().flat();
    parts.push(exRule_(tests[i], tests[i + 1], tests[i + 2], cells.find((v) => v !== "") instanceof Date).slice(1));
  }
  const formula = "=" + (parts.length > 1 ? `${either ? "OR" : "AND"}(${parts.join(",")})` : parts[0]);
  const rules = ws.getConditionalFormatRules().filter((rule) => {
    const cond = rule.getBooleanCondition();
    const on = rule.getRanges()[0];
    return !(cond && cond.getCriteriaValues()[0] === formula && on.getRow() === rng.getRow() && on.getColumn() === rng.getColumn());
  });
  rules.push(SpreadsheetApp.newConditionalFormatRule()
    .whenFormulaSatisfied(formula).setBackground(color).setRanges([rng]).build());
  ws.setConditionalFormatRules(rules);
}

/** 시트의 행과 열이 모자라면 늘린 뒤 그 범위를 돌려준다. */
function exRoom_(ws, row, col, rows, cols) {
  const down = row + rows - 1 - ws.getMaxRows();
  const right = col + cols - 1 - ws.getMaxColumns();
  if (down > 0) ws.insertRowsAfter(ws.getMaxRows(), down);
  if (right > 0) ws.insertColumnsAfter(ws.getMaxColumns(), right);
  return ws.getRange(row, col, rows, cols);
}

function exMessage_(title, text) {
  const ui = SpreadsheetApp.getUi();
  ui.alert(title, text, ui.ButtonSet.OK);
}
