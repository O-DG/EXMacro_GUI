// 데이터 정리 - EXMacro로 만든 매크로

/** 시트를 열면 매크로 메뉴를 만든다. */
function onOpen() {
  SpreadsheetApp.getUi().createMenu("데이터 정리")
    .addItem("데이터 정리", "데이터_정리")
    .addToUi();
}

/**
 * 빈 행과 글자 앞뒤 공백을 없애고, 글자로 저장된 숫자와 날짜를 계산할 수 있게 바꿉니다.
 */
function 데이터_정리() {
  const wb = SpreadsheetApp.getActiveSpreadsheet();
  let ws = exUse_(wb.getActiveSheet());

  exDeleteEmptyRows_(exRange_(ws, "*"));
  exTextTransform_(exRange_(ws, "*"), "trim");
  exPut_(exRange_(ws, "D2:D"), exTextNumber_);
  exPut_(exRange_(ws, "C2:C"), exTextDate_);
  exReplace_(exRange_(ws, "B2:B"), "(주)", "㈜", false, false);
  exAutoFit_(exRange_(ws, "*"));
  exMessage_("데이터 정리", "데이터를 정리했습니다.");
}

// ---------- 도우미 함수 ----------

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

/** "00123", "50%", "=…" 같은 글자가 숫자·날짜·수식으로 바뀌지 않게 보호한다. */
function exSafe_(v) {
  if (typeof v !== "string") return v;
  const month = /^(\d+ ?[년월시]|오전|오후)|\b(jan|feb|mar|apr|may|jun|jul|aug|sep|oct|nov|dec)/i;
  const auto = /^[=+@'#-]/.test(v) || /^(true|false)$/i.test(v) || exSerial_(v) !== null ||
    (/\d/.test(v) && (!/[a-z가-힣]/i.test(v) || month.test(v)));
  return auto ? "'" + v : v;
}

/** 수식이 아닌 셀의 글자를 바꾼다. */
function exReplace_(rng, find, text, wholeCell, matchCase) {
  if (find === "") return;
  const re = new RegExp(find.replace(/[.*+?^${}()|[\]\\]/g, "\\$&"), matchCase ? "g" : "gi");
  const same = (s) => (matchCase ? s === find : s.toLowerCase() === find.toLowerCase());
  exPut_(rng, (v) => {
    if ((typeof v !== "string" && typeof v !== "number") || v === "") return null;
    const s = String(v);
    const t = wholeCell ? (same(s) ? text : s) : s.replace(re, () => text);
    return t === s ? null : [typeof v === "string" ? exSafe_(t) : t];
  });
}

/** 수식이 아닌 글자 셀만 다듬는다. */
function exTextTransform_(rng, op) {
  exPut_(rng, (v) => {
    if (typeof v !== "string") return null;
    const t = op === "trim" ? v.trim() : op === "upper" ? v.toUpperCase() : v.toLowerCase();
    return t === v ? null : [exSafe_(t)];
  });
}

/**
 * change가 칸의 값마다 돌려준 [새 값, 어울리는 표시 형식]을 적는다. null이면 그대로 둔다. 수식도 그대로 둔다.
 * 한 칸씩 적으면 오래 걸리므로 위아래로 이어진 칸은 한 번에 적는다.
 */
function exPut_(rng, change) {
  const formulas = rng.getFormulas();
  const formats = rng.getNumberFormats();
  const out = rng.getValues().map((row, r) => row.map((v, c) => (formulas[r][c] === "" ? change(v) : null)));
  // 셀의 표시 형식이 그 값에 어울리지 않으면 함께 바꾼다.
  const suits = (was, f) => (/^y/.test(f) ? /yy/i : /^h/.test(f) ? /h/i : /^(?!@|general|0\.#+$)./i).test(was);
  for (let c = 0; c < formulas[0].length; c++) {
    for (let r = 0; r < out.length; r++) {
      let n = 0;
      while (r + n < out.length && out[r + n][c]) n++;
      if (n === 0) continue;
      const run = out.slice(r, r + n).map((row) => row[c]);
      const to = rng.offset(r, c, n, 1);
      if (run[0].length > 1) to.setNumberFormats(run.map(([, f], k) => [suits(formats[r + k][c], f) ? formats[r + k][c] : f]));
      to.setValues(run.map(([v]) => [v]));
      r += n;
    }
  }
}

/** 1,200원, ₩1,200, (1,200), △1,200, 1,200-, 12%처럼 적은 글자의 [값, 표시 형식]. 숫자가 아니면 null */
function exTextNumber_(v) {
  if (typeof v !== "string") return null;
  let t = v.replace(/\u00a0/g, " ").replace(/^ +| +$/g, "");
  t = /^\(.*\)$/.test(t) ? "-" + t.slice(1, -1).replace(/^ +| +$/g, "") : t.replace(/^(.*\d)-$/, "-$1");
  // 통화 기호와 부호는 어느 쪽이 먼저 와도 된다.
  const m = t.replace(/(\d) *원$/, "$1").match(/^(?:([-△]) *[₩￦\\]?|[₩￦\\] *([-△])?)? *(.*)$/);
  const sign = m[1] || m[2] ? -1 : 1;
  if (/^\d+(\.\d+)?e[-+]\d+$/i.test(m[3])) return [sign * Number(m[3]), "General"];
  const n = m[3].match(/^(?:\+(?=[^%]{0,7}%?$))?(?!0+,)(\d{1,3}(?:,\d{3})+|\d*)(\.\d+)?(%?)$/);
  if (!n || !(n[1] || n[2]) || (!n[2] && n[1].replace(/,/g, "").replace(/^0+/, "").length > 15)) return null;
  const x = sign * Number(n[1].replace(/,/g, "") + (n[2] || "")) / (n[3] ? 100 : 1);
  const format = n[3] ? "0" : n[1].includes(",") ? "#,##0" : "";
  return [x, format ? format + (n[2] ? ".00" : "") + n[3] : "General"];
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

/** 모든 칸이 빈 행을 지운다. 통째로 빈 범위면 지울 행을 가릴 수 없으므로 그대로 둔다. */
function exDeleteEmptyRows_(rng) {
  if (exUsedRows_(rng) === 0) return;
  const values = rng.getValues();
  const formulas = rng.getFormulas();
  exDeleteRows_(rng, (i) => values[i].every((v) => v === "") && formulas[i].every((f) => f === ""));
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
