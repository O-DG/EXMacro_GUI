// Apps Script 스프레드시트 API의 모의 구현. 생성 코드가 쓰는 부분만 다룬다.
import vm from "node:vm";
import { evaluate, follow, shift } from "./formulas.mjs";

const colNum = (s) => [...s.toUpperCase()].reduce((n, c) => n * 26 + c.charCodeAt(0) - 64, 0);
const colName = (n) => (n > 0 ? colName(Math.floor((n - 1) / 26)) + String.fromCharCode(65 + ((n - 1) % 26)) : "");
const isDate = (v) => Object.prototype.toString.call(v) === "[object Date]";
const pad = (n) => String(n).padStart(2, "0");
const stamp = (d) => (d.getHours() + d.getMinutes() + d.getSeconds() ? `${ymd(d)} ${pad(d.getHours())}:${pad(d.getMinutes())}` : ymd(d));
const ymd = (d) => `${d.getFullYear()}-${pad(d.getMonth() + 1)}-${pad(d.getDate())}`;

/** files: { 폴더 이름: [{ name, sheets }] } - 문서와 같은 드라이브 폴더에 있는 구글시트 파일 */
export function run(code, fn, sheets, files = {}) {
  const log = [];
  const made = {}; // 매크로가 만든 파일
  const ctx = vm.createContext({ console });
  const NDate = vm.runInContext("Date", ctx);
  // setValue로 넣은 글자는 시트가 입력값처럼 해석한다.
  const parse = (v) => {
    if (typeof v !== "string") return { v };
    if (v.startsWith("'")) return { v: v.slice(1) };
    if (v.startsWith("=")) return { v: "", f: v };
    if (/^-?[\d,]*\.?\d+$/.test(v)) return { v: Number(v.replace(/,/g, "")) };
    const m = v.match(/^(\d{4})-(\d{2})-(\d{2})$/);
    return m ? { v: new NDate(+m[1], m[2] - 1, +m[3]) } : { v };
  };

  class Sheet {
    constructor(book, name, id) {
      Object.assign(this, { book, name, id, cells: new Map(), charts: [], rules: [], filter: null, hidden: false, frozen: [0, 0], away: { rows: new Set(), cols: new Set() }, maxRows: 1000, maxCols: 26 });
    }
    at(r, c) { return this.cells.get(`${r},${c}`) || { v: "" }; }
    put(r, c, o) { this.cells.set(`${r},${c}`, { ...this.at(r, c), ...o }); }
    used() { return [...this.cells].filter(([, o]) => o.v !== "" || o.f).map(([k]) => k.split(",").map(Number)); }
    getLastRow() { return Math.max(0, ...this.used().map((k) => k[0])); }
    getLastColumn() { return Math.max(0, ...this.used().map((k) => k[1])); }
    getDataRange() { return this.getRange(1, 1, Math.max(1, this.getLastRow()), Math.max(1, this.getLastColumn())); }
    getMaxRows() { return this.maxRows; }
    getMaxColumns() { return this.maxCols; }
    insertRowsAfter(at, n) { this.maxRows += n; }
    insertColumnsAfter(at, n) { this.maxCols += n; }
    isSheetHidden() { return this.hidden; }
    showSheet() { this.hidden = false; return this; }
    hideSheet() {
      if (this.book.sheets.every((s) => s === this || s.hidden)) throw new Error("보이는 시트를 모두 숨길 수 없습니다");
      this.hidden = true;
      return this;
    }
    each(kind, at, n, f) { for (let i = at; i < at + n; i++) this.away[kind][f](i); }
    hideRows(at, n = 1) { this.each("rows", at, n, "add"); }
    showRows(at, n = 1) { this.each("rows", at, n, "delete"); }
    hideColumns(at, n = 1) { this.each("cols", at, n, "add"); }
    showColumns(at, n = 1) { this.each("cols", at, n, "delete"); }
    setFrozenRows(n) { this.frozen[0] = n; }
    setFrozenColumns(n) { this.frozen[1] = n; }
    getName() { return this.name; }
    getType() { return "GRID"; }
    setName(n) { this.name = n; return this; }
    getSheetId() { return this.id; }
    activate() { this.book.active = this; return this; }
    clear() { this.cells.clear(); return this; }
    getRange(a, b, c = 1, d = 1) {
      if (typeof a === "number") {
        if (a + c - 1 > this.maxRows || b + d - 1 > this.maxCols) throw new Error("범위가 시트 밖입니다");
        return new Range(this, a, b, c, d);
      }
      const whole = a.match(/^([A-Z]+):([A-Z]+)$/i);
      if (whole) a = `${whole[1]}1:${whole[2]}${this.getMaxRows()}`;
      const m = a.match(/^([A-Z]+)(\d+)(?::([A-Z]+)(\d+))?$/i);
      if (!m) throw new Error(`Range not found: ${a}`);
      const [r1, c1] = [+m[2], colNum(m[1])];
      return this.getRange(r1, c1, (m[4] ? +m[4] : r1) - r1 + 1, (m[3] ? colNum(m[3]) : c1) - c1 + 1);
    }
    shift(test, move, to = (r) => r) {
      const next = new Map();
      for (const [k, o] of this.cells) {
        const [r, c] = k.split(",").map(Number);
        if (test(r, c)) next.set(move(r, c).join(","), o.f ? { ...o, f: follow(o.f, to) } : o);
      }
      this.cells = next;
    }
    deleteRow(n) { this.deleteRows(n, 1); }
    deleteRows(n, k, c1 = 1, c2 = Infinity) {
      const here = (c) => c >= c1 && c <= c2;
      this.shift((r, c) => !here(c) || r < n || r >= n + k, (r, c) => [here(c) && r >= n ? r - k : r, c], (r, end, c, inRange) => {
        if (!here(c) || r < n) return r;
        if (r >= n + k) return r - k;
        return inRange ? (end ? n - 1 : n) : null;
      });
    }
    deleteColumns(n, k) { this.shift((r, c) => c < n || c >= n + k, (r, c) => [r, c >= n ? c - k : c]); }
    insertRowsBefore(n, k, c1 = 1, c2 = Infinity) {
      const here = (c) => c >= c1 && c <= c2;
      this.shift(() => true, (r, c) => [here(c) && r >= n ? r + k : r, c], (r, end, c) => (here(c) && r >= n ? r + k : r));
    }
    insertColumnsBefore(n, k) { this.shift(() => true, (r, c) => [r, c >= n ? c + k : c]); }
    autoResizeColumns() {}
    copyTo(book) {
      const s = book.insertSheet(`${this.name}의 사본`);
      for (const [k, o] of this.cells) s.cells.set(k, { ...o });
      return s;
    }
    getConditionalFormatRules() { return [...this.rules]; }
    setConditionalFormatRules(r) { this.rules = r; }
    getFilter() { return this.filter; }
    getCharts() { return [...this.charts]; }
    removeChart(c) { this.charts = this.charts.filter((x) => x !== c); }
    insertChart(c) { this.charts.push(c); }
    newChart() {
      const c = { opts: {} };
      const b = {
        setChartType: (t) => ((c.type = t), b), addRange: () => b, setNumHeaders: () => b,
        setPosition: (r, k) => ((c.r = r), (c.c = k), b), setOption: (k, v) => ((c.opts[k] = v), b),
        build: () => ({
          getContainerInfo: () => ({ getAnchorRow: () => c.r, getAnchorColumn: () => c.c }),
          getOptions: () => ({ get: (k) => c.opts[k] }),
        }),
      };
      return b;
    }
  }

  class Range {
    constructor(s, r, c, h, w) {
      if (![r, c, h, w].every((n) => Number.isInteger(n) && n >= 1)) throw new Error(`bad range ${[r, c, h, w]}`);
      Object.assign(this, { s, r, c, h, w });
    }
    grid(f) { return Array.from({ length: this.h }, (_, i) => Array.from({ length: this.w }, (_, j) => f(this.r + i, this.c + j))); }
    each(f) { this.grid(f); return this; }
    set(o) { return this.each((r, c) => this.s.put(r, c, o)); }
    value(r, c) {
      const o = this.s.at(r, c);
      const v = o.f ? this.compute(o.f, r, c) : o.v;
      // 표시 형식이 날짜인 칸의 숫자는 날짜로 읽힌다.
      if (typeof v !== "number" || !/[ymdh]/i.test((o.nf || "").replace(/"[^"]*"|\[[^\]]*\]/g, ""))) return v;
      const at = new Date(Math.round(v * 86400) * 1000 + Date.UTC(1899, 11, 30));
      return new NDate(at.getUTCFullYear(), at.getUTCMonth(), at.getUTCDate(), at.getUTCHours(), at.getUTCMinutes(), at.getUTCSeconds());
    }
    compute(f, r, c, whole = false) {
      const on = (name) => {
        const s = name === null ? this.s : this.s.book.sheets.find((x) => x.name === name);
        if (!s) throw new Error(`수식의 시트가 없습니다: ${name}`);
        return s;
      };
      const get = (n, y, x) => { const { v, f } = on(n).at(y, x); return v === "" && !f ? null : new Range(on(n), y, x, 1, 1).getValue(); };
      return evaluate(f, { r, c }, get, (n) => on(n).getLastRow(), (n, y, x) => on(n).at(y, x).f || "", whole);
    }
    getSheet() { return this.s; }
    getRow() { return this.r; }
    getColumn() { return this.c; }
    getLastRow() { return this.r + this.h - 1; }
    insertCells() { this.s.insertRowsBefore(this.r, this.h, this.c, this.c + this.w - 1); }
    getA1Notation() { return [[this.r, this.c], [this.r + this.h - 1, this.c + this.w - 1]].map(([r, c]) => colName(c) + r).filter((x, i, all) => i === 0 || x !== all[0]).join(":"); }
    deleteCells() { this.s.deleteRows(this.r, this.h, this.c, this.c + this.w - 1); }
    getNumRows() { return this.h; }
    getNumColumns() { return this.w; }
    getCell(i, j) { return new Range(this.s, this.r + i - 1, this.c + j - 1, 1, 1); }
    offset(dr, dc, h = this.h, w = this.w) { return new Range(this.s, this.r + dr, this.c + dc, h, w); }
    getValues() { return vm.runInContext("(g) => Array.from(g, (r) => Array.from(r))", ctx)(this.grid((r, c) => this.value(r, c))); }
    getValue() { return this.value(this.r, this.c); }
    getDisplayValues() { return this.getValues().map((r) => r.map((v) => (isDate(v) ? stamp(v) : String(v)))); }
    getFormulas() { return this.grid((r, c) => this.s.at(r, c).f || ""); }
    getFormula() { return this.getFormulas()[0][0]; }
    getNumberFormats() { return this.grid((r, c) => this.s.at(r, c).nf || "General"); }
    getNumberFormat() { return this.getNumberFormats()[0][0]; }
    setNumberFormats(f) { return this.each((r, c) => this.s.put(r, c, { nf: f[r - this.r][c - this.c] })); }
    setValue(v) { return this.set({ f: undefined, ...parse(v) }); }
    setValues(g) {
      if (g.length !== this.h || g.some((r) => r.length !== this.w)) throw new Error("setValues: 크기가 다릅니다");
      return this.each((r, c) => this.s.put(r, c, { f: undefined, ...parse(g[r - this.r][c - this.c]) }));
    }
    setFormula(f) {
      // 텍스트 형식인 칸에서는 수식이 글자로 남는다.
      return this.each((r, c) => {
        const own = shift(f, r - this.r, c - this.c);
        if (this.s.at(r, c).nf === "@") return this.s.put(r, c, { v: own, f: undefined });
        this.s.put(r, c, { f: own });
        // 결과가 여러 칸이면 빈칸으로 넘친다. 넘친 칸에는 값만 있고 수식은 없다.
        const all = this.compute(own, r, c, true);
        if (all?.cells) all.cells().forEach((row, i) => row.forEach((v, j) => { if (i + j > 0) this.s.put(r + i, c + j, { v: v ?? "" }); }));
      });
    }
    isBlank() { return this.grid((r, c) => this.s.at(r, c)).flat().every((o) => o.v === "" && !o.f); }
    clearContent() { return this.set({ v: "", f: undefined }); }
    clearFormat() { return this.set({ bold: false, bg: "", nf: "General" }); }
    clear() { return this.each((r, c) => this.s.cells.delete(`${r},${c}`)); }
    setFontWeight(w) { return this.set({ bold: w === "bold" }); }
    setBackground(bg) { return this.set({ bg }); }
    setDataValidation(list) { return this.set({ list }); }
    setNumberFormat(nf) { return this.set({ nf }); }
    copyTo(d, opt = {}) {
      return this.each((r, c) => {
        const o = this.s.at(r, c);
        const v = { v: this.value(r, c), f: undefined };
        const [dr, dc] = [d.r - this.r, d.c - this.c];
        const all = opt.contentsOnly ? v : opt.formatOnly ? { bold: o.bold, bg: o.bg, nf: o.nf } : { ...o, f: o.f && shift(o.f, dr, dc) };
        d.s.put(r + dr, c + dc, all);
      });
    }
    /** 행들을 고르거나 순서를 바꾼다. 옮겨 간 수식은 새 행을 가리킨다. */
    rows(pick) {
      const all = this.grid((r, c) => ({ ...this.s.at(r, c), key: this.value(r, c), from: r }));
      const list = pick(all);
      this.each((r, c) => this.s.cells.delete(`${r},${c}`));
      list.forEach((row, i) => row.forEach(({ key, from, ...o }, j) => {
        this.s.cells.set(`${this.r + i},${this.c + j}`, o.f ? { ...o, f: shift(o.f, this.r + i - from, 0) } : o);
      }));
    }
    sort(keys) {
      const key = (o) => (isDate(o.key) ? o.key.getTime() : o.key);
      this.rows((list) => [...keys].reverse().reduce((rows, { column, ascending }) => {
        const i = column - this.c;
        return rows.sort((a, b) => (key(a[i]) < key(b[i]) ? -1 : key(a[i]) > key(b[i]) ? 1 : 0) * (ascending ? 1 : -1));
      }, list));
    }
    removeDuplicates(cols) {
      const seen = new Set();
      this.rows((list) => list.filter((row) => {
        const k = JSON.stringify([...cols].map((c) => String(row[c - this.c].key).toLowerCase()));
        return seen.has(k) ? false : seen.add(k);
      }));
    }
    createFilter() {
      const on = new Map();
      this.s.filter = {
        remove: () => (this.s.filter = null), getRange: () => this,
        getColumnFilterCriteria: (c) => on.get(c) || null,
        setColumnFilterCriteria: (c, k) => on.set(c, k), removeColumnFilterCriteria: (c) => on.delete(c),
        hidden: () => [...on].flatMap(([c, k]) => {
          const cells = new Range(this.s, this.r + 1, c, this.h - 1, 1);
          const [values, shown] = [cells.getValues(), cells.getDisplayValues()];
          return values.flatMap(([v], i) => (k.shows(v, shown[i][0]) ? [] : [this.r + 1 + i]));
        }).filter((r, i, all) => all.indexOf(r) === i).sort((a, b) => a - b),
      };
      return this.s.filter;
    }
  }
  // 정의하지 않은 꾸미기 메서드
  for (const m of ["setFontStyle", "setFontSize", "setFontColor", "setHorizontalAlignment", "setBorder", "breakApart"]) {
    Range.prototype[m] = function () { return this; };
  }

  class Book {
    constructor(name, sheets) {
      Object.assign(this, { name, sheets: [], active: null, next: 1 });
      for (const s of sheets) {
        const sh = this.insertSheet(s.name);
        s.rows.forEach((row, r) => row.forEach((v, c) => {
          if (v === "") return;
          const [y, m, d] = v.d ? v.d.split("-").map(Number) : [];
          sh.put(r + 1, c + 1, v.d ? { v: new NDate(y, m - 1, d), nf: "yyyy-mm-dd" } : { v });
        }));
      }
      if (!this.sheets.length) this.insertSheet("Sheet1");
      this.active = this.sheets[0];
    }
    getActiveSheet() { return this.active; }
    getSheets() { return [...this.sheets]; }
    getId() { return this.name; }
    getSpreadsheetTimeZone() { return "Asia/Seoul"; }
    insertSheet(name) {
      if (this.sheets.some((s) => s.name === name)) throw new Error(`이미 있는 시트: ${name}`);
      const s = new Sheet(this, name, this.next++);
      this.sheets.push(s);
      return (this.active = s);
    }
    deleteSheet(s) {
      this.sheets = this.sheets.filter((x) => x !== s);
      if (this.active === s) this.active = this.sheets.at(-1);
    }
  }
  const wb = new Book("문서", sheets);
  const iterate = (list) => ({ hasNext: () => list.length > 0, next: () => list.shift() });
  const folder = (name) => ({
    getFilesByType: () => iterate((files[name] || []).map((f) => ({ getId: () => f.name, getName: () => f.name, book: new Book(f.name, f.sheets) }))),
    getFoldersByName: (n) => iterate(files[n] ? [folder(n)] : []),
    createFile: (f) => ((made[f.name] = f.text), log.push(`FILE ${f.name}`)),
  });

  const rule = () => {
    const x = {};
    const b = {
      whenFormulaSatisfied: (f) => ((x.f = f), b), setBackground: () => b, setRanges: (r) => ((x.r = r), b),
      build: () => ({ getBooleanCondition: () => ({ getCriteriaValues: () => [x.f] }), getRanges: () => x.r }),
    };
    return b;
  };
  // 필터 조건: 글자 조건은 글자만, 숫자 조건은 숫자와 날짜만 본다. 값 → 보일 것인가
  const lower = (v) => String(v).toLowerCase();
  const onText = (f, other = false) => (a) => (v) => (typeof v === "string" ? f(lower(v), lower(a)) : other);
  const serial = (d) => (Date.UTC(d.getFullYear(), d.getMonth(), d.getDate(), d.getHours(), d.getMinutes(), d.getSeconds()) - Date.UTC(1899, 11, 30)) / 864e5;
  const onNumber = (f, other = false) => (a, z) => (v) => { const n = isDate(v) ? serial(v) : v; return typeof n === "number" ? f(n, a, z) : other; };
  const known = {
    TextEqualTo: onText((v, a) => v === a), TextNotEqualTo: onText((v, a) => v !== a, true), TextContains: onText((v, a) => v.includes(a)),
    TextDoesNotContain: onText((v, a) => !v.includes(a), true), TextStartsWith: onText((v, a) => v.startsWith(a)),
    NumberEqualTo: onNumber((v, a) => Math.abs(v - a) < 1e-9), NumberNotEqualTo: onNumber((v, a) => Math.abs(v - a) >= 1e-9, true),
    NumberGreaterThan: onNumber((v, a) => v - a > 1e-9), NumberGreaterThanOrEqualTo: onNumber((v, a) => v - a > -1e-9),
    NumberLessThan: onNumber((v, a) => a - v > 1e-9), NumberLessThanOrEqualTo: onNumber((v, a) => a - v > -1e-9),
    NumberBetween: onNumber((v, a, z) => v >= a && v <= z), CellEmpty: () => (v) => v === "", CellNotEmpty: () => (v) => v !== "",
  };
  const criteria = () => {
    const x = {};
    const b = { build: () => x, setHiddenValues: (list) => ((x.shows = (v, text) => !list.includes(text)), b) };
    for (const [k, f] of Object.entries(known)) b[`when${k}`] = (...a) => ((x.shows = f(...a)), b);
    return b;
  };
  const validation = () => {
    const x = {};
    const b = {
      requireValueInList: (l) => ((x.list = l.join(",")), b),
      requireValueInRange: (r) => ((x.list = `=${r.s.name}!${r.getA1Notation().replace(/([A-Z]+)(\d+)/g, "$$$1$$$2")}`), b),
      setAllowInvalid: (ok) => ((x.strict = !ok), b), build: () => x,
    };
    return b;
  };
  const ui = {
    ButtonSet: { OK: 1, YES_NO: 2, OK_CANCEL: 3 }, Button: { OK: "ok", YES: "yes" },
    alert: (title, text, set) => (log.push(text.replace(/\n/g, "\\n")), set === 2 ? "yes" : "ok"),
    prompt: () => ({ getSelectedButton: () => "ok", getResponseText: () => "" }),
    createMenu: () => { const m = { addItem: (_, f) => (vm.runInContext(`typeof ${f}`, ctx) === "function" || log.push(`메뉴 오류 ${f}`), m), addToUi() {} }; return m; },
  };
  Object.assign(ctx, {
    SpreadsheetApp: {
      getActiveSpreadsheet: () => wb, getUi: () => ui, flush() {}, open: (f) => f.book,
      create: (name) => (made[name] = new Book(name, [])),
      newConditionalFormatRule: rule, newDataValidation: validation, newFilterCriteria: criteria, SheetType: { GRID: "GRID", OBJECT: "OBJECT" }, Dimension: { ROWS: "ROWS", COLUMNS: "COLUMNS" },
    },
    Charts: { ChartType: { COLUMN: 1, BAR: 2, LINE: 3, PIE: 4 } },
    Utilities: {
      formatDate: (d, tz, f) => f.replace("yyyy-MM-dd", ymd(d)).replace("HH:mm:ss", `${pad(d.getHours())}:${pad(d.getMinutes())}:${pad(d.getSeconds())}`)
        .replace("HH:mm", `${pad(d.getHours())}:${pad(d.getMinutes())}`),
      newBlob: (text, type, name) => ({ name, text }),
    },
    ScriptApp: { getOAuthToken: () => "t" },
    UrlFetchApp: { fetch: () => ({ getBlob: () => ({ setName: (name) => ({ name }) }) }) },
    DriveApp: { getFileById: () => ({ getParents: () => iterate([folder("")]), moveTo() {} }) },
  });
  vm.runInContext(code, ctx);
  vm.runInContext("onOpen()", ctx);
  const once = () => vm.runInContext(`${fn}()`, ctx);
  once();
  const formats = () => Object.fromEntries(wb.sheets.flatMap((s) => s.used().map(([r, c]) => [`${s.name}/${r},${c}`, s.at(r, c).nf || "General"])));
  // 배경색을 Excel이 쓰는 숫자로 적는다.
  const bgr = (bg) => (bg ? String(parseInt(bg.slice(5, 7) + bg.slice(3, 5) + bg.slice(1, 3), 16)) : "");
  const fills = () => Object.fromEntries(wb.sheets.flatMap((s) => s.used().map(([r, c]) => [`${s.name}/${r},${c}`, bgr(s.at(r, c).bg)])));
  // 필터로 숨은 행과, 조건부 서식이 칠한 칸
  const extra = () => Object.fromEntries(wb.sheets.flatMap((s) => {
    const painted = s.rules.flatMap((rule) => {
      const [on, f] = [rule.getRanges()[0], rule.getBooleanCondition().getCriteriaValues()[0]];
      return on.grid((r, c) => (on.compute(shift(f, r - on.r, c - on.c), r, c) === true ? [r, c] : null)).flat().filter(Boolean);
    });
    const cells = [...new Set(painted.sort((a, b) => a[0] - b[0] || a[1] - b[1]).map(([r, c]) => colName(c) + r))];
    const away = [s.hidden ? "시트" : "", ...[...s.away.rows].map((r) => `${r}행`), ...[...s.away.cols].map((c) => `${c}열`)].filter(Boolean).join(" ");
    const lists = s.used().filter(([r, c]) => s.at(r, c).list).sort((a, b) => a[0] - b[0] || a[1] - b[1]);
    const list = lists.map(([r, c]) => `${colName(c)}${r}${s.at(r, c).list.list}${s.at(r, c).list.strict ? "!" : ""}`).join(" ");
    const setup = [[`${s.name}/고정`, s.frozen.some((n) => n) ? s.frozen.join("/") : ""], [`${s.name}/숨김`, away], [`${s.name}/목록`, list]];
    return [...setup, [`${s.name}/숨은 행`, (s.filter ? s.filter.hidden() : []).join(" ")], [`${s.name}/칠한 칸`, cells.join(" ")]];
  }));
  return { once, wb, made, formats, fills, extra, dump: () => dump(wb, log), dumpBook: (b) => dump(b, []) };

  function dump(book, messages) {
    const out = { messages: [...messages], active: book.active.name, sheets: {} };
    for (const s of book.sheets) {
      const cells = {};
      for (const [r, c] of s.used()) {
        let v = new Range(s, r, c, 1, 1).getValue();
        // Excel은 시각만 있는 칸을 날짜가 아닌 숫자로 돌려준다.
        if (isDate(v) && v.getFullYear() === 1899) v = s.at(r, c).v;
        const t = isDate(v) ? `D:${ymd(v)}` : typeof v === "number" ? `N:${Math.round(v * 1e6) / 1e6}` : `S:${String(v).replace(/\n/g, "\\n")}`;
        cells[`${r},${c}`] = `${t}|${s.at(r, c).bold ? "b" : ""}`;
      }
      out.sheets[s.name] = { charts: s.charts.length, rules: s.rules.length, cells };
    }
    return out;
  }
}
