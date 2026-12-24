// 폴더의 파일 합치기 - EXMacro로 만든 매크로

/** 시트를 열면 매크로 메뉴를 만든다. */
function onOpen() {
  SpreadsheetApp.getUi().createMenu("폴더의 파일 합치기")
    .addItem("폴더의 파일 합치기", "폴더의_파일_합치기")
    .addToUi();
}

/**
 * 문서 옆 '합칠 파일' 폴더에 든 엑셀·CSV 파일을 '통합' 시트 하나로 모으고, 첫 열에 어느 파일에서 왔는지 적습니다.
 */
function 폴더의_파일_합치기() {
  const wb = SpreadsheetApp.getActiveSpreadsheet();
  let ws = exUse_(wb.getActiveSheet());
  let v_파일수 = "";
  let v_행수 = "";

  v_파일수 = exMergeFiles_(wb, "합칠 파일", "통합", true, false, true, 1);
  ws = exSheet_(wb, "통합");
  ws.activate();
  exRange_(ws, "*").setBorder(true, true, true, true, true, true);
  exAutoFit_(exRange_(ws, "*"));
  v_행수 = exStat_(exData_(ws, "A2:A"), "count");
  exMessage_("폴더의 파일 합치기", "파일 " + exText_(v_파일수) + "개에서 " + exFormat_(v_행수, "#,##0") + "행을 모았습니다.");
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

/** 숫자나 날짜를 정한 모양의 글자로 바꾼다. 다른 값은 그대로 둔다. (#,##0  000  0.0%  yyyy년 m월 d일  hh:mm  aaa는 요일) */
function exFormat_(v, f) {
  const n = exSerial_(v);
  const isDay = v instanceof Date || /^\d{4}-\d{2}-\d{2}/.test(v);
  if (n === null || isDay === /[0#]/.test(f)) return exText_(v);
  if (isDay) {
    const d = new Date(Math.round((n - 25569) * 86400000));
    const parts = { y: d.getUTCFullYear(), m: d.getUTCMonth() + 1, d: d.getUTCDate(), h: d.getUTCHours(), s: d.getUTCSeconds() };
    let prev = "";
    return f.replace(/y+|m+|d+|h+|s+|a+/g, (t) => {
      const value = t[0] === "m" && prev === "h" ? d.getUTCMinutes() : parts[t[0]];
      prev = t[0];
      if (prev === "a") return "일월화수목금토"[d.getUTCDay()] + (t.length === 4 ? "요일" : "");
      return prev === "y" ? String(value).slice(-t.length) : String(value).padStart(t.length, "0");
    });
  }
  const percent = f.endsWith("%");
  const [int, frac] = f.replace("%", "").split(".");
  const places = frac ? frac.length : 0;
  // 지수 표기로 자릿수를 옮겨 반올림해야 1.005 같은 값도 맞다.
  const moved = Math.round(Number(exText_(Math.abs(n)) + "e" + (places + (percent ? 2 : 0))));
  if (!Number.isSafeInteger(moved)) return exText_(v);
  const digits = String(moved).padStart(places + int.replace("#,##", "").length, "0");
  const cut = digits.length - places;
  const whole = int === "#,##0" ? digits.slice(0, cut).replace(/\B(?=(\d{3})+$)/g, ",") : digits.slice(0, cut);
  return (n < 0 && moved !== 0 ? "-" : "") + whole + (places ? "." + digits.slice(cut) : "") + (percent ? "%" : "");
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

function exAutoFit_(rng) {
  rng.getSheet().autoResizeColumns(rng.getColumn(), rng.getNumColumns());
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

/** 시트의 행과 열이 모자라면 늘린 뒤 그 범위를 돌려준다. */
function exRoom_(ws, row, col, rows, cols) {
  const down = row + rows - 1 - ws.getMaxRows();
  const right = col + cols - 1 - ws.getMaxColumns();
  if (down > 0) ws.insertRowsAfter(ws.getMaxRows(), down);
  if (right > 0) ws.insertColumnsAfter(ws.getMaxColumns(), right);
  return ws.getRange(row, col, rows, cols);
}

/** top행부터 마지막 셀까지. 거기에 아무것도 없으면 null. header면 앞의 빈 열은 빼고, names와 같은 제목이 다른 행에 있으면 그 행부터다. */
function exFrom_(ws, top, header, names) {
  if (header) top = exTitleRow_(ws, names) || top;
  if (ws.getLastRow() < top) return null;
  const rows = exDataRow_(exRange_(ws, "*")) - top + 1;
  if (rows < 1) return null;
  const cols = ws.getLastColumn();
  let c = 1;
  while (header && c < cols && ws.getRange(top, c, rows, 1).getValues().every((r) => r[0] === "")) c++;
  return ws.getRange(top, c, rows, cols - c + 1);
}

/**
 * src를 dst의 at행, left열부터 이어 붙이고 다음 빈 행을 돌려준다. header면 제목이 같은 열끼리 맞추고 처음 보는 제목은 새 열로 넣는다.
 * names에는 지금까지 적은 제목을 모은다.
 */
function exAppend_(dst, at, left, src, header, names) {
  let values = src.getValues();
  let formats = src.getNumberFormats();
  let map = values[0].map((_, c) => c);
  if (header) {
    const taken = new Set();
    map = values[0].map((v, c) => {
      const t = exText_(v).trim();
      // 같은 자리의 제목을 먼저 보고, 다르면 앞에서부터 찾는다. 같은 제목이 여러 번 나오면 차례로 짝짓는다.
      let k = names[c] === t && !taken.has(c) ? c : names.findIndex((n, i) => n === t && !taken.has(i));
      if (k < 0) {
        k = names.push(t) - 1;
        exRoom_(dst, 1, left + k, 1, 1).setValue(exSafe_(v)).setNumberFormat(formats[0][c]);
      }
      taken.add(k);
      return k;
    });
    at = Math.max(at, 2);
    values = values.slice(1);
    formats = formats.slice(1);
  }
  if (values.length === 0) return at;
  map.forEach((k, c) => {
    const to = exRoom_(dst, at, left + k, values.length, 1);
    to.setValues(values.map((r) => [exSafe_(r[c])]));
    to.setNumberFormats(formats.map((r) => [r[c]]));
  });
  return at + values.length;
}

/** 드라이브 폴더의 구글시트 파일을 이름 순서로 읽어 name 시트에 이어 붙이고 파일 수를 돌려준다. withName이면 첫 열에 파일 이름을 적는다. top행부터 읽는다. */
function exMergeFiles_(wb, folder, name, header, allSheets, withName, top) {
  const found = exFolder_(wb, folder).getFilesByType("application/vnd.google-apps.spreadsheet");
  const files = [];
  while (found.hasNext()) {
    const f = found.next();
    if (f.getId() !== wb.getId()) files.push(f);
  }
  if (files.length === 0) throw new Error("합칠 구글시트 파일이 없습니다. 엑셀 파일은 구글시트로 변환해서 넣으세요.");
  // 숫자는 크기로 견주어 2월이 10월보다 앞선다.
  const key = (f) => f.getName().toLowerCase().replace(/\d+/g, (d) => d.padStart(10, "0"));
  files.sort((a, b) => (key(a) < key(b) ? -1 : 1));
  const dst = exAddSheet_(wb, name, "clear");
  if (withName && header) dst.getRange(1, 1).setValue("파일");
  const names = [];
  let at = 1;
  files.forEach((f) => {
    const sheets = exSheets_(SpreadsheetApp.open(f)).filter((s) => !s.isSheetHidden());
    sheets.slice(0, allSheets ? sheets.length : 1).forEach((sh) => {
      const src = exFrom_(sh, top, header, names);
      if (!src) return;
      const first = header && at === 1 ? 2 : at;
      at = exAppend_(dst, at, withName ? 2 : 1, src, header, names);
      const label = f.getName() + (allSheets ? " / " + sh.getName() : "");
      if (withName && at > first) dst.getRange(first, 1, at - first, 1).setValue(exSafe_(label));
    });
  });
  return files.length;
}

/** 문서가 든 드라이브 폴더. name을 적으면 그 안의 폴더. */
function exFolder_(wb, name) {
  const parents = DriveApp.getFileById(wb.getId()).getParents();
  const base = parents.hasNext() ? parents.next() : DriveApp.getRootFolder();
  if (name.trim() === "") return base;
  const found = base.getFoldersByName(name.trim());
  if (!found.hasNext()) throw new Error(`이 문서와 같은 폴더에서 '${name}' 폴더를 찾을 수 없습니다.`);
  return found.next();
}

function exMessage_(title, text) {
  const ui = SpreadsheetApp.getUi();
  ui.alert(title, text, ui.ButtonSet.OK);
}
