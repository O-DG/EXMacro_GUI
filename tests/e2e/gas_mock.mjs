// Apps Script 스프레드시트 API의 모의 구현. 생성 코드가 쓰는 부분만 다룬다.
import vm from "node:vm";
import { evaluate, shift } from "./formulas.mjs";

const colNum = (s) => [...s.toUpperCase()].reduce((n, c) => n * 26 + c.charCodeAt(0) - 64, 0);
const isDate = (v) => Object.prototype.toString.call(v) === "[object Date]";
const pad = (n) => String(n).padStart(2, "0");
const ymd = (d) => `${d.getFullYear()}-${pad(d.getMonth() + 1)}-${pad(d.getDate())}`;

export function run(code, fn, sheets) {
  const log = [];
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
    constructor(name, id) { Object.assign(this, { name, id, cells: new Map(), charts: [], rules: [], filter: null }); }
    at(r, c) { return this.cells.get(`${r},${c}`) || { v: "" }; }
    put(r, c, o) { this.cells.set(`${r},${c}`, { ...this.at(r, c), ...o }); }
    used() { return [...this.cells].filter(([, o]) => o.v !== "" || o.f).map(([k]) => k.split(",").map(Number)); }
    getLastRow() { return Math.max(0, ...this.used().map((k) => k[0])); }
    getLastColumn() { return Math.max(0, ...this.used().map((k) => k[1])); }
    getMaxRows() { return 1000; }
    getMaxColumns() { return 26; }
    getName() { return this.name; }
    setName(n) { this.name = n; return this; }
    getSheetId() { return this.id; }
    activate() { wb.active = this; return this; }
    clear() { this.cells.clear(); return this; }
    getRange(a, b, c = 1, d = 1) {
      if (typeof a === "number") return new Range(this, a, b, c, d);
      const whole = a.match(/^([A-Z]+):([A-Z]+)$/i);
      if (whole) a = `${whole[1]}1:${whole[2]}${this.getMaxRows()}`;
      const m = a.match(/^([A-Z]+)(\d+)(?::([A-Z]+)(\d+))?$/i);
      if (!m) throw new Error(`Range not found: ${a}`);
      const [r1, c1] = [+m[2], colNum(m[1])];
      return new Range(this, r1, c1, (m[4] ? +m[4] : r1) - r1 + 1, (m[3] ? colNum(m[3]) : c1) - c1 + 1);
    }
    shift(test, move) {
      const next = new Map();
      for (const [k, o] of this.cells) {
        const [r, c] = k.split(",").map(Number);
        if (test(r, c)) next.set(move(r, c).join(","), o);
      }
      this.cells = next;
    }
    deleteRow(n) { this.deleteRows(n, 1); }
    deleteRows(n, k) { this.shift((r) => r < n || r >= n + k, (r, c) => [r >= n ? r - k : r, c]); }
    deleteColumns(n, k) { this.shift((r, c) => c < n || c >= n + k, (r, c) => [r, c >= n ? c - k : c]); }
    insertRowsBefore(n, k) { this.shift(() => true, (r, c) => [r >= n ? r + k : r, c]); }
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
      if (!o.f) return o.v;
      const on = (name) => {
        const s = name === null ? this.s : wb.sheets.find((x) => x.name === name);
        if (!s) throw new Error(`수식의 시트가 없습니다: ${name}`);
        return s;
      };
      return evaluate(o.f, { r, c }, (n, y, x) => new Range(on(n), y, x, 1, 1).getValue(), (n) => on(n).getLastRow());
    }
    getSheet() { return this.s; }
    getRow() { return this.r; }
    getColumn() { return this.c; }
    getNumRows() { return this.h; }
    getNumColumns() { return this.w; }
    getCell(i, j) { return new Range(this.s, this.r + i - 1, this.c + j - 1, 1, 1); }
    offset(dr, dc, h = this.h, w = this.w) { return new Range(this.s, this.r + dr, this.c + dc, h, w); }
    getValues() { return vm.runInContext("(g) => Array.from(g, (r) => Array.from(r))", ctx)(this.grid((r, c) => this.value(r, c))); }
    getValue() { return this.value(this.r, this.c); }
    getFormulas() { return this.grid((r, c) => this.s.at(r, c).f || ""); }
    getNumberFormats() { return this.grid((r, c) => this.s.at(r, c).nf || "General"); }
    getNumberFormat() { return this.getNumberFormats()[0][0]; }
    setNumberFormats(f) { return this.each((r, c) => this.s.put(r, c, { nf: f[r - this.r][c - this.c] })); }
    setValue(v) { return this.set({ f: undefined, ...parse(v) }); }
    setValues(g) {
      if (g.length !== this.h || g.some((r) => r.length !== this.w)) throw new Error("setValues: 크기가 다릅니다");
      return this.each((r, c) => this.s.put(r, c, { f: undefined, ...parse(g[r - this.r][c - this.c]) }));
    }
    setFormula(f) {
      return this.each((r, c) => this.s.put(r, c, { f: shift(f, r - this.r, c - this.c) }));
    }
    clearContent() { return this.set({ v: "", f: undefined }); }
    clearFormat() { return this.set({ bold: false, bg: "", nf: "General" }); }
    clear() { return this.each((r, c) => this.s.cells.delete(`${r},${c}`)); }
    setFontWeight(w) { return this.set({ bold: w === "bold" }); }
    setBackground(bg) { return this.set({ bg }); }
    setNumberFormat(nf) { return this.set({ nf }); }
    copyTo(d, opt = {}) {
      return this.each((r, c) => {
        const o = this.s.at(r, c);
        const v = { v: this.value(r, c), f: undefined };
        const all = opt.contentsOnly ? v : opt.formatOnly ? { bold: o.bold, bg: o.bg, nf: o.nf } : { ...o };
        d.s.put(d.r + r - this.r, d.c + c - this.c, all);
      });
    }
    rows(list) {
      this.each((r, c) => this.s.cells.delete(`${r},${c}`));
      list.forEach((row, i) => row.forEach((o, j) => this.s.cells.set(`${this.r + i},${this.c + j}`, o)));
    }
    sort({ column, ascending }) {
      const key = (o) => (isDate(o.v) ? o.v.getTime() : o.v);
      const list = this.grid((r, c) => this.s.at(r, c));
      const i = column - this.c;
      list.sort((a, b) => (key(a[i]) < key(b[i]) ? -1 : key(a[i]) > key(b[i]) ? 1 : 0) * (ascending ? 1 : -1));
      this.rows(list);
    }
    removeDuplicates(cols) {
      const seen = new Set();
      this.rows(this.grid((r, c) => this.s.at(r, c)).filter((row) => {
        const k = JSON.stringify([...cols].map((c) => String(row[c - this.c].v).toLowerCase()));
        return seen.has(k) ? false : seen.add(k);
      }));
    }
    createFilter() {
      this.s.filter = { remove: () => (this.s.filter = null), setColumnFilterCriteria() {} };
      return this.s.filter;
    }
  }
  // 정의하지 않은 꾸미기 메서드
  for (const m of ["setFontStyle", "setFontSize", "setFontColor", "setHorizontalAlignment", "setBorder", "breakApart"]) {
    Range.prototype[m] = function () { return this; };
  }

  const wb = {
    sheets: [], active: null, next: 1,
    getActiveSheet: () => wb.active,
    getSheets: () => [...wb.sheets],
    getId: () => "ID",
    getSpreadsheetTimeZone: () => "Asia/Seoul",
    insertSheet(name) {
      if (wb.sheets.some((s) => s.name === name)) throw new Error(`이미 있는 시트: ${name}`);
      const s = new Sheet(name, wb.next++);
      wb.sheets.push(s);
      return (wb.active = s);
    },
    deleteSheet(s) { wb.sheets = wb.sheets.filter((x) => x !== s); if (wb.active === s) wb.active = wb.sheets.at(-1); },
  };
  for (const s of sheets) {
    const sh = wb.insertSheet(s.name);
    s.rows.forEach((row, r) => row.forEach((v, c) => {
      if (v === "") return;
      const [y, m, d] = v.d ? v.d.split("-").map(Number) : [];
      sh.put(r + 1, c + 1, v.d ? { v: new NDate(y, m - 1, d), nf: "yyyy-mm-dd" } : { v });
    }));
  }
  if (!wb.sheets.length) wb.insertSheet("Sheet1");
  wb.active = wb.sheets[0];

  const rule = () => {
    const x = {};
    const b = {
      whenFormulaSatisfied: (f) => ((x.f = f), b), setBackground: () => b, setRanges: (r) => ((x.r = r), b),
      build: () => ({ getBooleanCondition: () => ({ getCriteriaValues: () => [x.f] }), getRanges: () => x.r }),
    };
    return b;
  };
  const known = ["TextEqualTo", "TextNotEqualTo", "TextContains", "TextDoesNotContain", "TextStartsWith", "NumberEqualTo",
    "NumberNotEqualTo", "NumberGreaterThan", "NumberGreaterThanOrEqualTo", "NumberLessThan", "NumberLessThanOrEqualTo",
    "CellEmpty", "CellNotEmpty"];
  const criteria = () => { const b = { build: () => ({}) }; known.forEach((k) => (b[`when${k}`] = () => b)); return b; };
  const ui = {
    ButtonSet: { OK: 1, YES_NO: 2, OK_CANCEL: 3 }, Button: { OK: "ok", YES: "yes" },
    alert: (title, text, set) => (log.push(text.replace(/\n/g, "\\n")), set === 2 ? "yes" : "ok"),
    prompt: () => ({ getSelectedButton: () => "ok", getResponseText: () => "" }),
    createMenu: () => { const m = { addItem: (_, f) => (vm.runInContext(`typeof ${f}`, ctx) === "function" || log.push(`메뉴 오류 ${f}`), m), addToUi() {} }; return m; },
  };
  Object.assign(ctx, {
    SpreadsheetApp: {
      getActiveSpreadsheet: () => wb, getUi: () => ui, flush() {},
      newConditionalFormatRule: rule, newFilterCriteria: criteria,
    },
    Charts: { ChartType: { COLUMN: 1, BAR: 2, LINE: 3, PIE: 4 } },
    Utilities: {
      formatDate: (d, tz, f) => f.replace("yyyy-MM-dd", ymd(d)).replace("HH:mm:ss", `${pad(d.getHours())}:${pad(d.getMinutes())}:${pad(d.getSeconds())}`)
        .replace("HH:mm", `${pad(d.getHours())}:${pad(d.getMinutes())}`),
    },
    ScriptApp: { getOAuthToken: () => "t" },
    UrlFetchApp: { fetch: () => ({ getBlob: () => ({ setName: (n) => n }) }) },
    DriveApp: { createFile: (n) => log.push(`FILE ${n}`) },
  });
  vm.runInContext(code, ctx);
  vm.runInContext("onOpen()", ctx);
  const once = () => vm.runInContext(`${fn}()`, ctx);
  once();
  return { once, wb, dump: () => dump(wb, log) };

  function dump(book, messages) {
    const out = { messages: [...messages], active: book.active.name, sheets: {} };
    for (const s of book.sheets) {
      const cells = {};
      for (const [r, c] of s.used()) {
        const v = new Range(s, r, c, 1, 1).getValue();
        const t = isDate(v) ? `D:${ymd(v)}` : typeof v === "number" ? `N:${Math.round(v * 1e6) / 1e6}` : `S:${v}`;
        cells[`${r},${c}`] = `${t}|${s.at(r, c).bold ? "b" : ""}`;
      }
      out.sheets[s.name] = { charts: s.charts.length, rules: s.rules.length, cells };
    }
    return out;
  }
}
