//! Google Apps Script(JavaScript) 생성기

use super::*;

struct Gas;

pub fn lit(s: &str) -> String {
    serde_json::to_string(s).unwrap_or_else(|_| "\"\"".into())
}

impl Syntax for Gas {
    fn lit(&self, s: &str) -> String {
        lit(s)
    }
    fn concat(&self) -> &'static str {
        " + "
    }
    fn to_text(&self, e: &str) -> String {
        format!("exText_({e})")
    }
    fn row_text(&self, row: &str) -> String {
        format!("String({row})")
    }
    fn cell_in_row(&self, sheet: &str, row: &str, col: &str) -> String {
        format!("{sheet}.getRange(\"{col}\" + {row}).getValue()")
    }
    fn today_text(&self) -> String {
        "exText_(exToday_())".into()
    }
    fn now_text(&self) -> String {
        "exText_(new Date())".into()
    }
}

struct Gen {
    w: Writer,
    title: String,
}

/// `with_menu`가 거짓이면 `onOpen`을 만들지 않는다(기존 스크립트에 이미 있을 때).
pub fn generate(p: &Project, with_menu: bool) -> Generated {
    let ids = macro_idents(p);
    let mut body = String::new();
    if with_menu && !p.macros.is_empty() {
        body.push_str("\n/** 시트를 열면 매크로 메뉴를 만든다. */\nfunction onOpen() {\n");
        body.push_str(&format!("  SpreadsheetApp.getUi().createMenu({})\n", lit(&p.name)));
        for (m, id) in p.macros.iter().zip(&ids) {
            body.push_str(&format!("    .addItem({}, {})\n", lit(&m.name), lit(id)));
        }
        body.push_str("    .addToUi();\n}\n");
    }
    for (m, id) in p.macros.iter().zip(&ids) {
        body.push('\n');
        body.push_str(&gen_macro(m, id));
    }
    let mut code = format!("// {} - EXMacro로 만든 매크로\n", p.name.split_whitespace().collect::<Vec<_>>().join(" "));
    let helpers = used_helpers(&body, HELPERS);
    code.push_str(&body);
    if !helpers.is_empty() {
        code.push_str("\n// ---------- 도우미 함수 ----------\n");
        for h in helpers {
            code.push('\n');
            code.push_str(h.trim_start_matches('\n'));
        }
    }
    Generated { code, macros: p.macros.iter().map(|m| m.name.clone()).zip(ids).collect() }
}

fn gen_macro(m: &Macro, id: &str) -> String {
    let mut g = Gen { w: Writer::new("  "), title: m.name.clone() };
    g.w.indent = 1;
    let mut vars = vec![];
    declared_vars(&m.steps, &mut vars);
    vba::referenced_vars(&m.steps, &mut vars);
    let mut names: Vec<String> = vec![];
    for v in vars {
        let v = var_ident(&v);
        if !names.contains(&v) {
            names.push(v);
        }
    }
    g.steps(&m.steps, &Ctx { ws: "ws".into(), row: None });
    let mut out = String::new();
    if !m.description.trim().is_empty() {
        out.push_str("/**\n");
        for l in m.description.lines() {
            out.push_str(&format!(" * {}\n", l.replace("*/", "* /")));
        }
        out.push_str(" */\n");
    }
    out.push_str(&format!("function {id}() {{\n"));
    out.push_str("  const wb = SpreadsheetApp.getActiveSpreadsheet();\n  let ws = wb.getActiveSheet();\n");
    for n in names {
        out.push_str(&format!("  let {n} = \"\";\n"));
    }
    out.push('\n');
    out.push_str(&g.w.out);
    out.push_str("}\n");
    out
}

fn color(c: [u8; 3]) -> String {
    format!("\"#{:02x}{:02x}{:02x}\"", c[0], c[1], c[2])
}

fn abs_col(col: &str) -> u32 {
    addr::col_to_num(col.trim()).unwrap_or(1)
}

impl Gen {
    fn sheet(&self, s: &SheetRef, cx: &Ctx) -> String {
        match s {
            SheetRef::Current => cx.ws.clone(),
            SheetRef::Named(n) => format!("exSheet_(wb, {})", text_expr(&Gas, cx, n)),
        }
    }

    fn dest_sheet(&self, s: &SheetRef, cx: &Ctx) -> String {
        match s {
            SheetRef::Current => cx.ws.clone(),
            SheetRef::Named(n) => format!("exAddSheet_(wb, {}, \"keep\")", text_expr(&Gas, cx, n)),
        }
    }

    fn range_on(&self, sheet: &str, range: &str, cx: &Ctx) -> String {
        match normalize_range(range) {
            Some((a, r)) if r.is_open() => format!("exRange_({sheet}, \"{a}\")"),
            Some((a, _)) => format!("{sheet}.getRange(\"{a}\")"),
            None => format!("exRange_({sheet}, {})", text_expr(&Gas, cx, range)),
        }
    }

    fn range(&self, t: &Target, cx: &Ctx) -> String {
        self.range_on(&self.sheet(&t.sheet, cx), &t.range, cx)
    }

    fn value(&self, v: &Value, cx: &Ctx) -> String {
        match v {
            Value::Text(s) => text_expr(&Gas, cx, s),
            Value::Number(n) => match n.trim().parse::<f64>() {
                Ok(v) if v.is_finite() => format!("{v}"),
                _ => "0".into(),
            },
            Value::Cell(t) => format!("{}.getValue()", self.range(t, cx)),
            Value::RowCell(c) => match &cx.row {
                Some((s, r)) => Gas.cell_in_row(s, r, &c.trim().to_uppercase()),
                None => "\"\"".into(),
            },
            Value::Var(v) => var_ident(v),
            Value::RowNumber => cx.row.as_ref().map_or("0".into(), |r| r.1.clone()),
            Value::Today => "exToday_()".into(),
            Value::Now => "new Date()".into(),
        }
    }

    fn block(&mut self, steps: &[Step], cx: &Ctx) {
        self.w.indent += 1;
        self.steps(steps, cx);
        self.w.indent -= 1;
    }

    fn steps(&mut self, steps: &[Step], cx: &Ctx) {
        for s in steps.iter().filter(|s| s.enabled) {
            self.step(&s.action, cx);
        }
    }

    fn step(&mut self, a: &Action, cx: &Ctx) {
        let title = lit(&self.title);
        let text = |s: &str| text_expr(&Gas, cx, s);
        let line = match a {
            Action::SetValue { target, value } => {
                format!("{}.setValue({});", self.range(target, cx), self.value(value, cx))
            }
            Action::SetFormula { target, formula } => {
                format!("{}.setFormula({});", self.range(target, cx), text(formula))
            }
            Action::Clear { target, what } => {
                let m = match what {
                    ClearWhat::Contents => "clearContent",
                    ClearWhat::Formats => "clearFormat",
                    ClearWhat::All => "clear",
                };
                format!("{}.{m}();", self.range(target, cx))
            }
            Action::Copy { from, to, mode } => {
                let dst = self.range_on(&self.dest_sheet(&to.sheet, cx), &to.range, cx);
                let src = self.range(from, cx);
                match mode {
                    CopyMode::All => format!("{src}.copyTo({dst});"),
                    CopyMode::Values => format!("exCopyValues_({src}, {dst});"),
                    CopyMode::Formats => format!("{src}.copyTo({dst}, {{ formatOnly: true }});"),
                }
            }
            Action::Replace { target, find, with, whole_cell, match_case } => format!(
                "exReplace_({}, {}, {}, {whole_cell}, {match_case});",
                self.range(target, cx),
                text(find),
                text(with)
            ),
            Action::TextTransform { target, op } => {
                let k = match op {
                    TextOp::Trim => "trim",
                    TextOp::Upper => "upper",
                    TextOp::Lower => "lower",
                    TextOp::ToNumber => "number",
                };
                format!("exTextTransform_({}, \"{k}\");", self.range(target, cx))
            }
            Action::Format { target, format } => match format_calls(format) {
                c if c.is_empty() => return,
                c => format!("{}{};", self.range(target, cx), c),
            },
            Action::AutoFit { target } => format!("exAutoFit_({});", self.range(target, cx)),
            Action::Highlight { target, column, op, value, fill } => {
                let f = highlight_formula(target, column, *op);
                let f = if tt::is_plain(value) {
                    let plain = tt::with_placeholder(value).unwrap_or_default();
                    lit(&f.replace('\u{1}', &formula_literal(&plain)))
                } else {
                    let v = format!("exLiteral_({})", text(value));
                    f.split('\u{1}').map(lit).collect::<Vec<_>>().join(&format!(" + {v} + "))
                };
                format!("exHighlight_({}, {f}, {});", self.range(target, cx), color(*fill))
            }
            Action::Sort { target, column, ascending, header } => format!(
                "exSort_({}, {}, {ascending}, {header});",
                self.range(target, cx),
                abs_col(column)
            ),
            Action::RemoveDuplicates { target, columns, header } => {
                let cols: Vec<String> = columns.split(',').map(|c| abs_col(c).to_string()).collect();
                format!("exRemoveDuplicates_({}, [{}], {header});", self.range(target, cx), cols.join(", "))
            }
            Action::DeleteEmptyRows { target } => format!("exDeleteEmptyRows_({});", self.range(target, cx)),
            Action::Filter { target, column, op, value } => format!(
                "exFilter_({}, {}, \"{}\", {});",
                self.range(target, cx),
                abs_col(column),
                op.code(),
                text(value)
            ),
            Action::GroupSummary { source, key, value, func, header, dest } => {
                let d = self.range_on(&self.dest_sheet(&dest.sheet, cx), &dest.range, cx);
                format!(
                    "exGroupSummary_({}, {}, {}, \"{}\", {header}, {d});",
                    self.range(source, cx),
                    rel_col(source, key),
                    rel_col(source, value),
                    func.code()
                )
            }
            Action::Chart { source, kind, title, at } => {
                let k = match kind {
                    ChartKind::Column => "COLUMN",
                    ChartKind::Bar => "BAR",
                    ChartKind::Line => "LINE",
                    ChartKind::Pie => "PIE",
                };
                let sheet = self.sheet(&source.sheet, cx);
                format!(
                    "exChart_({}, {}, Charts.ChartType.{k}, {});",
                    self.range(source, cx),
                    self.range_on(&sheet, at, cx),
                    text(title)
                )
            }
            Action::AddSheet { name, if_exists } => {
                format!("exAddSheet_(wb, {}, \"{}\");", text(name), if_exists.code())
            }
            Action::CopySheet { from, name } => {
                format!("exCopySheet_(wb, {}, {});", self.sheet(from, cx), text(name))
            }
            Action::RenameSheet { sheet, name } => format!("{}.setName({});", self.sheet(sheet, cx), text(name)),
            Action::DeleteSheet { name } => format!("exDeleteSheet_(wb, {});", text(name)),
            Action::ActivateSheet { sheet } => {
                if let SheetRef::Named(_) = sheet {
                    let s = self.sheet(sheet, cx);
                    self.w.line(format!("{} = {s};", cx.ws));
                }
                format!("{}.activate();", cx.ws)
            }
            Action::MergeSheets { dest, header } => format!("exMergeSheets_(wb, {}, {header});", text(dest)),
            Action::SplitByColumn { source, column, prefix } => format!(
                "exSplitByColumn_(wb, {}, {}, {});",
                self.range(source, cx),
                rel_col(source, column),
                text(prefix)
            ),
            Action::RowsCols { sheet, op, axis, at, count } => {
                let m = match (op, axis) {
                    (InsDel::Insert, RowOrCol::Row) => "insertRowsBefore",
                    (InsDel::Insert, RowOrCol::Col) => "insertColumnsBefore",
                    (InsDel::Delete, RowOrCol::Row) => "deleteRows",
                    (InsDel::Delete, RowOrCol::Col) => "deleteColumns",
                };
                let at = match axis {
                    RowOrCol::Row => match at.trim().parse::<u32>() {
                        Ok(n) => n.to_string(),
                        Err(_) => format!("Number({})", text(at)),
                    },
                    RowOrCol::Col => abs_col(at).to_string(),
                };
                format!("{}.{m}({at}, {count});", self.sheet(sheet, cx))
            }
            Action::ForEachRow { sheet, start_row, key_column, bottom_up, body } => {
                let id = self.w.next_id();
                let (sh, r, last) = (format!("sh{id}"), format!("r{id}"), format!("last{id}"));
                let s = self.sheet(sheet, cx);
                self.w.line(format!("const {sh} = {s};"));
                self.w.line(format!("const {last} = exLastRow_({sh}, {});", abs_col(key_column)));
                if *bottom_up {
                    self.w.line(format!("for (let {r} = {last}; {r} >= {start_row}; {r}--) {{"));
                } else {
                    self.w.line(format!("for (let {r} = {start_row}; {r} <= {last}; {r}++) {{"));
                }
                self.block(body, &Ctx { ws: cx.ws.clone(), row: Some((sh, r)) });
                "}".into()
            }
            Action::ForEachSheet { exclude, body } => {
                let id = self.w.next_id();
                let (sh, ws) = (format!("sh{id}"), format!("ws{id}"));
                self.w.line(format!("for (const {sh} of wb.getSheets()) {{"));
                self.w.indent += 1;
                let names = vba::split_names(exclude);
                if !names.is_empty() {
                    let list: Vec<String> =
                        names.iter().map(|n| format!("({}).toLowerCase()", text_expr(&Gas, cx, n))).collect();
                    self.w.line(format!("if ([{}].includes({sh}.getName().toLowerCase())) continue;", list.join(", ")));
                }
                self.w.line(format!("let {ws} = {sh};"));
                self.steps(body, &Ctx { ws, row: None });
                self.w.indent -= 1;
                "}".into()
            }
            Action::Repeat { count, var, body } => {
                let id = self.w.next_id();
                let n = match count {
                    Value::Number(_) => self.value(count, cx),
                    _ => format!("Math.round(exNum_({}))", self.value(count, cx)),
                };
                self.w.line(format!("const n{id} = {n};"));
                self.w.line(format!("for (let i{id} = 1; i{id} <= n{id}; i{id}++) {{"));
                if !var.trim().is_empty() {
                    self.w.line(format!("  {} = i{id};", var_ident(var)));
                }
                self.block(body, cx);
                "}".into()
            }
            Action::If { cond, then, otherwise } => {
                let l = self.value(&cond.left, cx);
                let r = if cond.op.needs_right() { self.value(&cond.right, cx) } else { "\"\"".into() };
                self.w.line(format!("if (exTest_({l}, \"{}\", {r})) {{", cond.op.code()));
                self.block(then, cx);
                if !otherwise.is_empty() {
                    self.w.line("} else {");
                    self.block(otherwise, cx);
                }
                "}".into()
            }
            Action::Stop => "return;".into(),
            Action::SetVar { name, value } => format!("{} = {};", var_ident(name), self.value(value, cx)),
            Action::Calc { name, a, op, b } => {
                let (a, b) = (self.value(a, cx), self.value(b, cx));
                let n = var_ident(name);
                match op {
                    MathOp::Join => format!("{n} = exText_({a}) + exText_({b});"),
                    _ => {
                        let s = match op {
                            MathOp::Add => "+",
                            MathOp::Sub => "-",
                            MathOp::Mul => "*",
                            _ => "/",
                        };
                        format!("{n} = exCalc_({a}, \"{s}\", {b});")
                    }
                }
            }
            Action::RangeStat { name, func, target } => {
                format!("{} = exStat_({}, \"{}\");", var_ident(name), self.range(target, cx), func.code())
            }
            Action::Message { text: t } => format!("exMessage_({title}, {});", text(t)),
            Action::Ask { name, prompt, default } => {
                let id = self.w.next_id();
                self.w.line(format!("const ans{id} = exAsk_({title}, {}, {});", text(prompt), text(default)));
                self.w.line(format!("if (ans{id} === null) return;"));
                format!("{} = ans{id};", var_ident(name))
            }
            Action::Confirm { text: t } => format!("if (!exConfirm_({title}, {})) return;", text(t)),
            Action::ExportPdf { sheet, file_name } => {
                format!("exExportPdf_(wb, {}, {});", self.sheet(sheet, cx), text(file_name))
            }
            Action::Note { text } => {
                for l in text.lines() {
                    self.w.line(format!("// {l}"));
                }
                return;
            }
            Action::Custom { gas, .. } => {
                for l in gas.lines() {
                    self.w.line(l);
                }
                return;
            }
        };
        self.w.line(line);
    }
}

fn format_calls(f: &Format) -> String {
    let mut s = String::new();
    if let Some(b) = f.bold {
        s += if b { ".setFontWeight(\"bold\")" } else { ".setFontWeight(\"normal\")" };
    }
    if let Some(b) = f.italic {
        s += if b { ".setFontStyle(\"italic\")" } else { ".setFontStyle(\"normal\")" };
    }
    if let Some(n) = f.font_size {
        s += &format!(".setFontSize({n})");
    }
    if let Some(c) = f.font_color {
        s += &format!(".setFontColor({})", color(c));
    }
    if let Some(c) = f.fill {
        s += &format!(".setBackground({})", color(c));
    }
    s += match f.align {
        Align::Keep => "",
        Align::Left => ".setHorizontalAlignment(\"left\")",
        Align::Center => ".setHorizontalAlignment(\"center\")",
        Align::Right => ".setHorizontalAlignment(\"right\")",
    };
    if !f.number_format.is_empty() {
        s += &format!(".setNumberFormat({})", lit(&f.number_format));
    }
    if f.border {
        s += ".setBorder(true, true, true, true, true, true)";
    }
    s
}

pub(crate) const HELPERS: &[(&str, &str)] = &[
    (
        "exSheet_",
        r######"
/** 이름으로 시트를 찾는다. 없으면 알기 쉬운 오류를 낸다. */
function exSheet_(wb, name) {
  const sh = exFindSheet_(wb, name);
  if (!sh) throw new Error(`'${name}' 시트를 찾을 수 없습니다.`);
  return sh;
}
"######,
    ),
    (
        "exFindSheet_",
        r######"
function exFindSheet_(wb, name) {
  const key = String(name).toLowerCase();
  return wb.getSheets().find((s) => s.getName().toLowerCase() === key) || null;
}
"######,
    ),
    (
        "exAddSheet_",
        r######"
/** 시트를 추가한다. 이미 있으면 mode에 따라 그대로 쓰거나(keep) 비우거나(clear) 멈춘다(error). */
function exAddSheet_(wb, name, mode) {
  const sh = exFindSheet_(wb, name);
  if (!sh) return wb.insertSheet(name, wb.getSheets().length);
  if (mode === "clear") sh.clear();
  if (mode === "error") throw new Error(`'${name}' 시트가 이미 있습니다.`);
  return sh;
}
"######,
    ),
    (
        "exCopySheet_",
        r######"
function exCopySheet_(wb, src, name) {
  if (exFindSheet_(wb, name)) throw new Error(`'${name}' 시트가 이미 있습니다.`);
  src.copyTo(wb).setName(name).activate();
}
"######,
    ),
    (
        "exDeleteSheet_",
        r######"
function exDeleteSheet_(wb, name) {
  const sh = exFindSheet_(wb, name);
  if (sh) wb.deleteSheet(sh);
}
"######,
    ),
    (
        "exLastRow_",
        r######"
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
"######,
    ),
    (
        "exRange_",
        r######"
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
"######,
    ),
    (
        "exBody_",
        r######"
/** 제목 행을 뺀 나머지 범위. 데이터가 없으면 null. */
function exBody_(rng, header) {
  if (!header) return rng;
  const n = rng.getNumRows();
  return n < 2 ? null : rng.offset(1, 0, n - 1);
}
"######,
    ),
    (
        "exText_",
        r######"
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
"######,
    ),
    (
        "exToday_",
        r######"
function exToday_() {
  const d = new Date();
  d.setHours(0, 0, 0, 0);
  return d;
}
"######,
    ),
    (
        "exNum_",
        r######"
/** 계산에 쓸 숫자로 바꾼다. 빈 값은 0. */
function exNum_(v) {
  if (typeof v === "number") return v;
  const s = exText_(v).trim().replace(/,/g, "");
  if (s === "") return 0;
  const n = Number(s);
  if (isNaN(n)) throw new Error(`'${exText_(v)}'은(는) 숫자가 아닙니다.`);
  return n;
}
"######,
    ),
    (
        "exCalc_",
        r######"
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
"######,
    ),
    (
        "exSerial_",
        r######"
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
"######,
    ),
    (
        "exTest_",
        r######"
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
"######,
    ),
    (
        "exStat_",
        r######"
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
"######,
    ),
    (
        "exSafe_",
        r######"
/** "00123"이나 "=…" 같은 글자가 숫자·수식으로 바뀌지 않게 보호한다. */
function exSafe_(v) {
  if (typeof v !== "string" || v === "") return v;
  const auto = /^[=+@'-]/.test(v) || exSerial_(v) !== null || /^\d+[-\/.:]\d+/.test(v) || /^(true|false)$/i.test(v);
  return auto ? "'" + v : v;
}
"######,
    ),
    (
        "exCopyValues_",
        r######"
/** 값과 표시 형식만 복사한다. 표시 형식까지 옮겨야 날짜가 숫자로 보이지 않는다. */
function exCopyValues_(src, dst) {
  src.copyTo(dst, { contentsOnly: true });
  dst.offset(0, 0, src.getNumRows(), src.getNumColumns()).setNumberFormats(src.getNumberFormats());
}
"######,
    ),
    (
        "exReplace_",
        r######"
/** 수식이 아닌 셀의 글자를 바꾼다. */
function exReplace_(rng, find, text, wholeCell, matchCase) {
  if (find === "") return;
  const re = new RegExp(find.replace(/[.*+?^${}()|[\]\\]/g, "\\$&"), matchCase ? "g" : "gi");
  const same = (s) => (matchCase ? s === find : s.toLowerCase() === find.toLowerCase());
  const formulas = rng.getFormulas();
  rng.getValues().forEach((row, r) => row.forEach((v, c) => {
    if ((typeof v !== "string" && typeof v !== "number") || v === "" || formulas[r][c] !== "") return;
    const s = String(v);
    const t = wholeCell ? (same(s) ? text : s) : s.replace(re, () => text);
    if (t !== s) rng.getCell(r + 1, c + 1).setValue(typeof v === "string" ? exSafe_(t) : t);
  }));
}
"######,
    ),
    (
        "exTextTransform_",
        r######"
/** 수식이 아닌 글자 셀만 다듬는다. */
function exTextTransform_(rng, op) {
  const values = rng.getValues();
  const formulas = rng.getFormulas();
  values.forEach((row, r) => row.forEach((v, c) => {
    if (typeof v !== "string" || v === "" || formulas[r][c] !== "") return;
    const cell = () => rng.getCell(r + 1, c + 1);
    if (op === "number") {
      const s = v.trim().replace(/,/g, "");
      if (s !== "" && !isNaN(Number(s))) {
        if (cell().getNumberFormat() === "@") cell().setNumberFormat("General");
        cell().setValue(Number(s));
      }
      return;
    }
    const t = op === "trim" ? v.trim() : op === "upper" ? v.toUpperCase() : v.toLowerCase();
    if (t !== v) cell().setValue(exSafe_(t));
  }));
}
"######,
    ),
    (
        "exAutoFit_",
        r######"
function exAutoFit_(rng) {
  rng.getSheet().autoResizeColumns(rng.getColumn(), rng.getNumColumns());
}
"######,
    ),
    (
        "exLiteral_",
        r######"
/** 값을 수식 안에 넣을 수 있는 글자로 바꾼다. */
function exLiteral_(s) {
  const n = exSerial_(s);
  return n !== null ? String(n) : '"' + s.replace(/"/g, '""') + '"';
}
"######,
    ),
    (
        "exHighlight_",
        r######"
/** 조건부 서식을 넣는다. 같은 규칙이 있으면 지우고 다시 만든다. */
function exHighlight_(rng, formula, color) {
  const ws = rng.getSheet();
  const rules = ws.getConditionalFormatRules().filter((rule) => {
    const cond = rule.getBooleanCondition();
    const first = rule.getRanges()[0];
    return !(cond && cond.getCriteriaValues()[0] === formula &&
      first.getRow() === rng.getRow() && first.getColumn() === rng.getColumn());
  });
  rules.push(SpreadsheetApp.newConditionalFormatRule()
    .whenFormulaSatisfied(formula).setBackground(color).setRanges([rng]).build());
  ws.setConditionalFormatRules(rules);
}
"######,
    ),
    (
        "exSort_",
        r######"
function exSort_(rng, column, ascending, header) {
  const body = exBody_(rng, header);
  if (body) body.sort({ column: column, ascending: ascending });
}
"######,
    ),
    (
        "exRemoveDuplicates_",
        r######"
function exRemoveDuplicates_(rng, columns, header) {
  const body = exBody_(rng, header);
  if (body) body.removeDuplicates(columns);
}
"######,
    ),
    (
        "exDeleteEmptyRows_",
        r######"
function exDeleteEmptyRows_(rng) {
  const ws = rng.getSheet();
  const values = rng.getValues();
  const formulas = rng.getFormulas();
  for (let i = values.length - 1; i >= 0; i--) {
    if (values[i].every((v) => v === "") && formulas[i].every((f) => f === "")) ws.deleteRow(rng.getRow() + i);
  }
}
"######,
    ),
    (
        "exFilter_",
        r######"
function exFilter_(rng, column, op, value) {
  const old = rng.getSheet().getFilter();
  if (old) old.remove();
  const b = SpreadsheetApp.newFilterCriteria();
  const n = exSerial_(value);
  let c;
  if (op === "empty") c = b.whenCellEmpty();
  else if (op === "!empty") c = b.whenCellNotEmpty();
  else if (op === "contains") c = b.whenTextContains(value);
  else if (op === "!contains") c = b.whenTextDoesNotContain(value);
  else if (op === "starts") c = b.whenTextStartsWith(value);
  else if (op === "=") c = n === null ? b.whenTextEqualTo(value) : b.whenNumberEqualTo(n);
  else if (op === "<>") c = n === null ? b.whenTextNotEqualTo(value) : b.whenNumberNotEqualTo(n);
  else if (n === null) throw new Error("크기 비교 필터에는 숫자나 날짜가 필요합니다.");
  else if (op === ">") c = b.whenNumberGreaterThan(n);
  else if (op === ">=") c = b.whenNumberGreaterThanOrEqualTo(n);
  else if (op === "<") c = b.whenNumberLessThan(n);
  else c = b.whenNumberLessThanOrEqualTo(n);
  rng.createFilter().setColumnFilterCriteria(column, c.build());
}
"######,
    ),
    (
        "exGroupSummary_",
        r######"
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
"######,
    ),
    (
        "exChart_",
        r######"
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
"######,
    ),
    (
        "exMergeSheets_",
        r######"
/** 다른 모든 시트의 데이터를 한 시트에 이어 붙인다. header면 제목 행은 한 번만 넣는다. */
function exMergeSheets_(wb, name, header) {
  const dst = exAddSheet_(wb, name, "clear");
  let next = 1;
  wb.getSheets().forEach((sh) => {
    if (sh.getSheetId() === dst.getSheetId() || sh.getLastRow() === 0) return;
    const src = exBody_(exRange_(sh, "*"), header && next > 1);
    if (!src) return;
    const rows = src.getNumRows();
    const cols = src.getNumColumns();
    const lack = next + rows - 1 - dst.getMaxRows();
    if (lack > 0) dst.insertRowsAfter(dst.getMaxRows(), lack);
    if (cols > dst.getMaxColumns()) dst.insertColumnsAfter(dst.getMaxColumns(), cols - dst.getMaxColumns());
    const to = dst.getRange(next, 1, rows, cols);
    src.copyTo(to, { contentsOnly: true });
    to.setNumberFormats(src.getNumberFormats());
    next += rows;
  });
}
"######,
    ),
    (
        "exSplitByColumn_",
        r######"
/** 첫 행을 제목으로 보고, keyCol 값마다 시트를 만들어 행을 나눠 담는다. 같은 이름의 시트는 비우고 다시 채운다. */
function exSplitByColumn_(wb, src, keyCol, prefix) {
  const data = src.getValues();
  if (data.length < 2) return;
  const formats = src.getNumberFormats();
  const groups = new Map();
  for (let i = 1; i < data.length; i++) {
    const key = exText_(data[i][keyCol - 1]).trim();
    if (key === "") continue;
    const name = (prefix + key).replace(/[\\\/?*\[\]:']/g, "_").trim().slice(0, 31);
    if (name.toLowerCase() === src.getSheet().getName().toLowerCase()) {
      throw new Error(`나눌 시트 이름이 원본 시트와 같습니다: ${name}`);
    }
    const id = name.toLowerCase();
    if (!groups.has(id)) groups.set(id, { name: name, rows: [data[0].map(exSafe_)] });
    groups.get(id).rows.push(data[i].map(exSafe_));
  }
  const cols = data[0].length;
  groups.forEach((g) => {
    const dst = exAddSheet_(wb, g.name, "clear");
    const n = g.rows.length;
    if (n > dst.getMaxRows()) dst.insertRowsAfter(dst.getMaxRows(), n - dst.getMaxRows());
    if (cols > dst.getMaxColumns()) dst.insertColumnsAfter(dst.getMaxColumns(), cols - dst.getMaxColumns());
    dst.getRange(1, 1, n, cols).setValues(g.rows);
    dst.getRange(2, 1, n - 1, cols).setNumberFormats(Array(n - 1).fill(formats[1]));
    dst.autoResizeColumns(1, cols);
  });
  src.getSheet().activate();
}
"######,
    ),
    (
        "exMessage_",
        r######"
function exMessage_(title, text) {
  const ui = SpreadsheetApp.getUi();
  ui.alert(title, text, ui.ButtonSet.OK);
}
"######,
    ),
    (
        "exAsk_",
        r######"
/** 값을 입력받는다. 비워 두면 기본값, 취소하면 null. */
function exAsk_(title, prompt, def) {
  const ui = SpreadsheetApp.getUi();
  const res = ui.prompt(title, def === "" ? prompt : `${prompt}\n(비워 두면 ${def})`, ui.ButtonSet.OK_CANCEL);
  if (res.getSelectedButton() !== ui.Button.OK) return null;
  return res.getResponseText() === "" ? def : res.getResponseText();
}
"######,
    ),
    (
        "exConfirm_",
        r######"
function exConfirm_(title, text) {
  const ui = SpreadsheetApp.getUi();
  return ui.alert(title, text, ui.ButtonSet.YES_NO) === ui.Button.YES;
}
"######,
    ),
    (
        "exExportPdf_",
        r######"
/** 시트를 PDF로 만들어 내 드라이브에 저장한다. */
function exExportPdf_(wb, ws, fileName) {
  SpreadsheetApp.flush();
  const url = `https://docs.google.com/spreadsheets/d/${wb.getId()}/export?format=pdf&gid=${ws.getSheetId()}` +
    "&size=A4&portrait=true&fitw=true&gridlines=false";
  const res = UrlFetchApp.fetch(url, { headers: { Authorization: "Bearer " + ScriptApp.getOAuthToken() } });
  DriveApp.createFile(res.getBlob().setName(fileName.replace(/[\\\/:*?"<>|]/g, "_") + ".pdf"));
}
"######,
    ),
];

#[cfg(test)]
mod tests {
    use super::*;

    #[test]
    fn helper_table_names_match_code() {
        for (n, code) in HELPERS {
            assert!(code.contains(&format!("function {n}(")), "{n}");
        }
    }
}
