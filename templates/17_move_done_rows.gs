// 완료된 행 옮기기 - EXMacro로 만든 매크로

/** 시트를 열면 매크로 메뉴를 만든다. */
function onOpen() {
  SpreadsheetApp.getUi().createMenu("완료된 행 옮기기")
    .addItem("완료된 행 옮기기", "완료된_행_옮기기")
    .addToUi();
}

/**
 * 상태(D열)이 '완료'인 행을 '완료' 시트 맨 아래로 옮기고 원본에서 지웁니다. 끝난 일을 따로 보관할 때 씁니다.
 */
function 완료된_행_옮기기() {
  const wb = SpreadsheetApp.getActiveSpreadsheet();
  let ws = exUse_(wb.getActiveSheet());
  let v_건수 = "";

  v_건수 = exMatchRows_(wb, exData_(ws, "*"), [4, "=", "완료"], false, "완료", true, true);
  exMessage_("완료된 행 옮기기", exText_(v_건수) + "건을 '완료' 시트로 옮겼습니다.");
}

// ---------- 도우미 함수 ----------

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

/** 표의 row행부터 n행을 넣거나(add) 지운다. 옆에 다른 표가 있는 행(side까지)에서는 이 표의 칸만 밀어, 옆 표를 그대로 둔다. */
function exShift_(tbl, side, row, n, add) {
  const ws = tbl.getSheet();
  if (row > side) {
    if (add) ws.insertRowsBefore(row, n);
    else ws.deleteRows(row, n);
    return;
  }
  const cells = ws.getRange(row, tbl.getColumn(), n, tbl.getNumColumns());
  if (add) cells.insertCells(SpreadsheetApp.Dimension.ROWS);
  else cells.deleteCells(SpreadsheetApp.Dimension.ROWS);
}

/** 표의 왼쪽과 오른쪽 열에 값이 있는 마지막 행. 없으면 0 */
function exBeside_(tbl) {
  const ws = tbl.getSheet();
  const [from, to] = [tbl.getColumn(), tbl.getColumn() + tbl.getNumColumns()];
  if (from === 1 && to > ws.getLastColumn()) return 0;
  const rows = ws.getDataRange().getValues();
  while (rows.length > 0 && rows[rows.length - 1].every((v, c) => v === "" || (c + 1 >= from && c + 1 < to))) rows.pop();
  return rows.length;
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

/** 행의 값들이 조건에 맞는가? rules는 열, 비교, 값을 차례로 적은 배열이고, either면 하나만 맞아도 된다. */
function exMeets_(row, rules, either) {
  for (let i = 0; i < rules.length; i += 3) {
    if (exTest_(row[rules[i] - 1], rules[i + 1], rules[i + 2]) === either) return either;
  }
  return !either;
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

/** dead(i)가 참인 행을 아래에서부터, 이어진 것끼리 묶어서 지운다. */
function exDeleteRows_(rng, dead) {
  const tbl = exTable_(rng);
  const [side, top] = [exBeside_(tbl), rng.getRow()];
  for (let i = rng.getNumRows() - 1; i >= 0; i--) {
    let n = 0;
    while (i - n >= 0 && dead(i - n) && (top + i - n > side) === (top + i > side)) n++;
    if (n > 0) exShift_(tbl, side, top + i - n + 1, n, false);
    if (n > 1) i -= n - 1;
  }
}

/** 첫 행을 제목으로 보고 조건(exMeets_)에 맞는 행을 name 시트로 복사한다. remove면 원본에서 지운다. 맞은 행 수를 돌려준다. */
function exMatchRows_(wb, src, rules, either, name, append, remove) {
  if (name.toLowerCase() === src.getSheet().getName().toLowerCase()) throw new Error(`보낼 시트가 원본과 같습니다: ${name}`);
  const tbl = exTable_(src);
  const data = src.getValues();
  const formats = src.getNumberFormats();
  const hit = (i) => i > 0 && exMeets_(data[i], rules, either) && data[i].some((v) => v !== "");
  const picked = data.filter((_, i) => hit(i));
  if (remove && name !== "") {
    const count = (row) => row.filter((v) => v !== "").length;
    const lost = tbl.getValues().findIndex((row, i) => i < data.length && hit(i) && count(row) > count(data[i]));
    if (lost > 0) throw new Error(`옮길 행(${src.getRow() + lost}행)의 다른 열에도 데이터가 있어, 이 범위만 옮기면 그 값이 사라집니다. 범위를 표 전체로 넓히세요.`);
  }
  if (name !== "") {
    const prev = wb.getActiveSheet();
    const dst = exAddSheet_(wb, name, append ? "keep" : "clear");
    const at = exNextRow_(dst, picked.length, exTitleRow_(dst, data[0].map((v) => exText_(v).trim())));
    if (at === 1) exPutRows_(dst, 1, [data[0]]);
    if (picked.length > 0) {
      exColumnMap_(dst, data).forEach((to, c) => {
        if (to === 0) return;
        const cells = exRoom_(dst, Math.max(at, 2), to, picked.length, 1);
        cells.setValues(picked.map((r) => [exSafe_(r[c])]));
        cells.setNumberFormat(formats[1][c]);
      });
    }
    dst.autoResizeColumns(1, dst.getLastColumn());
    prev.activate();
  }
  if (remove) {
    // 데이터 행이 하나도 안 남으면 아래의 합계 수식이 #REF!가 되므로 한 행은 비워서 남긴다.
    const n = data.length - 1;
    const keep = picked.length === n && tbl.getNumRows() > data.length;
    if (keep) src.offset(n, 0, 1).clearContent();
    exDeleteRows_(src, (i) => hit(i) && !(keep && i === n));
  }
  return picked.length;
}

/** 새 행 n개를 적을 첫 행. 맨 아래에 합계 줄이 있으면 그 위에 자리를 만들고 합계 수식도 새 행까지 더하게 한다. titleRow는 제목 행(없으면 0) */
function exNextRow_(ws, n, titleRow) {
  if (ws.getLastRow() === 0) return 1;
  const tbl = exTable_(ws.getRange(Math.max(titleRow, 1), 1));
  const last = tbl.getLastRow();
  const r = exDataRow_(tbl);
  if (r === last || r < tbl.getRow() || n === 0) return last + 1;
  const line = (row, k) => ws.getRange(row, tbl.getColumn(), k, tbl.getNumColumns());
  let t = r + 1;
  while (line(t, 1).isBlank()) t++;
  // 합계 수식이 더하는 빈 행이 있으면 거기부터 쓴다. 더하지 않는 빈 행은 그대로 둔다.
  const formulas = line(t, 1).getFormulas()[0].join(" ");
  const ends = [...formulas.matchAll(/[A-Z$](\d+)(?![\d:])/g)].map((m) => Number(m[1]));
  const spare = t > r + 1 && !ends.some((e) => e >= r && e < t - 1);
  if (spare) n -= t - 1 - r;
  if (n < 1) return r + 1;
  const at = spare || r <= Math.max(titleRow, 1) ? r + 1 : r;
  exShift_(tbl, exBeside_(tbl), at, n, true);
  if (at === t) { // 데이터 행이 없던 표
    line(at, n).clearFormat();
    return r + 1;
  }
  if (at === r) {
    // 마지막 데이터 행 앞에 넣고 그 행을 위로 옮기면 합계 수식의 범위가 함께 늘어난다.
    line(r + n, 1).copyTo(line(r, 1));
    line(r + n, 1).clearContent();
  }
  exWiden_(line(t + n, last - t + 1), at + n, at);
  return r + 1;
}

/** 범위의 첫 행에 행을 끼워 넣으면 그 범위를 더하는 수식이 새 행을 빼놓는다. rng의 수식에서 row행부터인 범위를 first행부터로 넓힌다. */
function exWiden_(rng, row, first) {
  const range = new RegExp(`(^|[^!A-Z$])([A-Z$]+)${row}(?=:)`, "g");
  const cell = new RegExp(`\\b((?:SUM|AVERAGE|COUNTA?|MAX|MIN)\\(|SUBTOTAL\\((?:10)?9,\\s*)([A-Z]+)${row}\\)`, "g"); // SUM(B5)처럼 한 칸만 적은 수식
  rng.getFormulas().forEach((line, i) => line.forEach((f, j) => {
    const wide = f.replace(range, (_, a, b) => a + b + first).replace(cell, (_, a, b) => `${a}${b}${first}:${b}${row})`);
    if (wide !== f) rng.getCell(i + 1, j + 1).setFormula(wide);
  }));
}

/**
 * data(첫 행은 제목)의 열마다 ws에서 제목이 같은 열의 번호를 찾는다. ws에 없는 제목은 맨 뒤에 새 열로 넣는다. ws에 제목 행이 없으면 첫 열부터 차례로 둔다.
 * 제목도 값도 없는 열은 0이다.
 */
function exColumnMap_(ws, data) {
  const names = data[0].map((v) => exText_(v).trim());
  const top = exTitleRow_(ws, names);
  if (top === 0) return names.map((_, c) => c + 1);
  let last = ws.getLastColumn();
  const row = ws.getRange(top, 1, 1, last).getValues()[0].map((v) => exText_(v).trim());
  const taken = new Set();
  return names.map((n, c) => {
    if (data.every((r) => r[c] === "")) return 0;
    const k = row.findIndex((t, i) => t === n && !taken.has(i));
    if (k >= 0) {
      taken.add(k);
      return k + 1;
    }
    last++;
    if (n !== "") exRoom_(ws, top, last, 1, 1).setValue(exSafe_(data[0][c]));
    return last;
  });
}

/** names와 같은 제목이 가장 많은 행을 앞 20행에서 찾는다. 그 행과 names 가운데 적은 쪽의 절반이 안 맞으면 0 */
function exTitleRow_(ws, names) {
  const titles = names.filter((n) => n !== "");
  const rows = Math.min(ws.getLastRow(), 20);
  if (titles.length === 0 || rows === 0) return 0;
  let most = 0;
  let top = 0;
  ws.getRange(1, 1, rows, ws.getLastColumn()).getValues().forEach((row, r) => {
    const cells = row.map((v) => exText_(v).trim()).filter((t) => t !== "");
    const n = cells.filter((t) => titles.includes(t)).length;
    if (n > most && n * 2 >= Math.min(cells.length, titles.length)) [most, top] = [n, r + 1];
  });
  return top;
}

/** 행들을 ws의 at행부터 적는다. 자리가 모자라면 늘린다. formats는 열마다의 표시 형식. */
function exPutRows_(ws, at, rows, formats) {
  if (rows.length === 0) return;
  const to = exRoom_(ws, at, 1, rows.length, rows[0].length);
  to.setValues(rows.map((r) => r.map(exSafe_)));
  if (formats) to.setNumberFormats(rows.map(() => formats));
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
