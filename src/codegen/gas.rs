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
    fn sheet_name(&self, sheet: &str) -> String {
        format!("{sheet}.getName()")
    }
    fn today(&self) -> String {
        "exToday_()".into()
    }
    fn now(&self) -> String {
        "new Date()".into()
    }
    fn format(&self, e: &str, f: &str) -> String {
        format!("exFormat_({e}, {})", lit(f))
    }
}

struct Gen {
    w: Writer,
    title: String,
    cell_vars: Vec<String>,
    /// 매크로를 모두 멈추는 문장
    cancel: &'static str,
    /// 다른 매크로가 부를 함수의 이름: (매크로 이름, 함수)
    calls: Vec<(String, String)>,
}

/// `with_menu`가 거짓이면 `onOpen`을 만들지 않는다(기존 스크립트에 이미 있을 때).
pub fn generate(p: &Project, with_menu: bool) -> Generated {
    let ids = macro_idents(p);
    let calls: Vec<(String, String)> = p.macros.iter().zip(&ids).map(|(m, id)| (m.name.trim().to_string(), format!("exGo_{id}_"))).collect();
    let mut body = String::new();
    if with_menu && !p.macros.is_empty() {
        body.push_str("\n/** 시트를 열면 매크로 메뉴를 만든다. */\nfunction onOpen() {\n");
        body.push_str(&format!("  SpreadsheetApp.getUi().createMenu({})\n", lit(&p.name)));
        for (m, id) in p.macros.iter().zip(&ids) {
            body.push_str(&format!("    .addItem({}, {})\n", lit(&m.name), lit(id)));
        }
        body.push_str("    .addToUi();\n");
        for (_, id) in p.macros.iter().zip(&ids).filter(|(m, _)| m.on_open) {
            body.push_str(&format!("  {id}();\n"));
        }
        body.push_str("}\n");
    }
    for (m, id) in p.macros.iter().zip(&ids) {
        body.push('\n');
        body.push_str(&gen_macro(m, id, &calls, false));
    }
    for i in called(p) {
        body.push('\n');
        body.push_str(&gen_macro(&p.macros[i], &calls[i].1, &calls, true));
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

/// `inner`면 다른 매크로가 부르는 함수로 만든다. 끝났을 때의 현재 시트를 돌려주고, 사용자가 취소하면 null을 돌려준다.
fn gen_macro(m: &Macro, id: &str, calls: &[(String, String)], inner: bool) -> String {
    let mut g = Gen {
        w: Writer::new("  "),
        title: m.name.clone(),
        cell_vars: cell_vars(&m.steps),
        cancel: if inner { "return null;" } else { "return;" },
        calls: calls.to_vec(),
    };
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
    if inner {
        out.push_str(&format!("/** '{}' 매크로를 다른 매크로에서 실행한다. */\n", m.name.split_whitespace().collect::<Vec<_>>().join(" ").replace("*/", "* /")));
    } else if !m.description.trim().is_empty() {
        out.push_str("/**\n");
        for l in m.description.lines() {
            out.push_str(&format!(" * {}\n", l.replace("*/", "* /")));
        }
        out.push_str(" */\n");
    }
    if inner {
        out.push_str(&format!("function {id}(wb, ws) {{\n"));
    } else {
        out.push_str(&format!("function {id}() {{\n  const wb = SpreadsheetApp.getActiveSpreadsheet();\n"));
    }
    // 현재 시트를 쓰지 않는 매크로는 차트 시트를 보고 있어도 실행할 수 있다.
    if !inner && mentions(&g.w.out, "ws") {
        out.push_str("  let ws = exUse_(wb.getActiveSheet());\n");
    }
    for n in names {
        out.push_str(&format!("  let {n} = \"\";\n"));
    }
    out.push('\n');
    out.push_str(&g.w.out);
    if inner {
        out.push_str("  return ws;\n");
    }
    out.push_str("}\n");
    out
}

fn color(c: [u8; 3]) -> String {
    format!("\"#{:02x}{:02x}{:02x}\"", c[0], c[1], c[2])
}

/// 열 번호들: `B, D:E` → `2, 4, 5`
fn abs_cols(cols: &str) -> String {
    addr::parse_cols(cols).unwrap_or_default().iter().map(u32::to_string).collect::<Vec<_>>().join(", ")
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
            Some((a, _)) => format!("exRange_({sheet}, \"{a}\")"),
            None => format!("exRange_({sheet}, {})", text_expr(&Gas, cx, range)),
        }
    }

    fn range(&self, t: &Target, cx: &Ctx) -> String {
        self.range_on(&self.sheet(&t.sheet, cx), &t.range, cx)
    }

    /// 데이터를 다루는 블록의 범위. 끝 행을 적지 않았으면 맨 아래의 합계 줄은 뺀다.
    fn data(&self, t: &Target, cx: &Ctx) -> String {
        let r = self.range(t, cx);
        let fixed = normalize_range(&t.range).is_some_and(|(_, r)| !r.is_open());
        if fixed { r } else { r.replacen("exRange_(", "exData_(", 1) }
    }

    /// 조건들의 배열: 열, 비교, 값을 차례로 적는다. 둘째 값은 하나만 맞아도 되는지다.
    fn rules(&self, a: &Action, cx: &Ctx, column: impl Fn(&str) -> String) -> (String, bool) {
        let Some((first, rest)) = a.rules() else { return ("[]".into(), false) };
        let one = |r: &Rule| [column(&r.column), format!("\"{}\"", r.op.code()), text_expr(&Gas, cx, &r.value)];
        let all: Vec<String> = std::iter::once(&first).chain(&rest.more).flat_map(one).collect();
        (format!("[{}]", all.join(", ")), rest.any)
    }

    /// 두 값을 견주는 식
    fn test(&self, c: &Condition, cx: &Ctx) -> String {
        let r = if c.op.needs_right() { self.value(&c.right, cx) } else { "\"\"".into() };
        format!("exTest_({}, \"{}\", {r})", self.value(&c.left, cx), c.op.code())
    }

    fn value(&self, v: &Value, cx: &Ctx) -> String {
        match v {
            Value::Text(s) => text_expr(&Gas, cx, s),
            Value::Number(n) => number(n).unwrap_or(0.0).to_string(),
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
                let v = self.value(value, cx);
                let v = if needs_safe(value, &self.cell_vars) { format!("exSafe_({v})") } else { v };
                format!("{}.setValue({v});", self.data(target, cx))
            }
            Action::SetFormula { target, formula, title, number_format } => {
                let by = |r: String| by_formula(r, "ex", target, formula);
                let end = |name: String, range: String| {
                    let on = if name.is_empty() { target.sheet.clone() } else { SheetRef::Named(name) };
                    format!("exEnd_({}, \"{range}\")", self.sheet(&on, cx))
                };
                let shown = if number_format.trim().is_empty() { String::new() } else { format!(", {}", lit(number_format.trim())) };
                // 반복 안의 `H{행}`도 행마다 채우는 수식이다.
                let one = crate::template_text::is_plain(&target.range) && normalize_range(&target.range).is_some_and(|(_, r)| r.is_single_cell());
                let (r, f) = (by(self.data(target, cx)), formula_expr(&Gas, cx, &crate::formula::for_sheets(formula, !one), end));
                if title.is_empty() {
                    format!("exFormula_({r}, {f}{shown});")
                } else {
                    format!("exColumn_({}, {r}, {}, {f}{shown});", by(self.range(target, cx)), text(title))
                }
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
                let r = self.range(target, cx);
                match op {
                    TextOp::Trim => format!("exTextTransform_({r}, \"trim\");"),
                    TextOp::Upper => format!("exTextTransform_({r}, \"upper\");"),
                    TextOp::Lower => format!("exTextTransform_({r}, \"lower\");"),
                    TextOp::ToNumber => format!("exPut_({r}, exTextNumber_);"),
                    TextOp::ToDate => format!("exPut_({r}, exTextDate_);"),
                }
            }
            Action::Format { target, format } => match format_calls(format) {
                c if c.is_empty() => return,
                c => format!("{}{};", self.range(target, cx), c),
            },
            Action::AutoFit { target } => format!("exAutoFit_({});", self.range(target, cx)),
            Action::Highlight { target, fill, .. } => {
                let (rules, any) = self.rules(a, cx, |c| format!("\"{}\"", highlight_cell(target, c)));
                format!("exHighlight_({}, {rules}, {any}, {});", self.data(target, cx), color(*fill))
            }
            Action::Sort { target, header, .. } => {
                let (cols, up): (Vec<String>, Vec<String>) = sort_keys(a).into_iter().map(|(c, up)| (one_col(&c).to_string(), up.to_string())).unzip();
                format!("exSort_({}, [{}], [{}], {header});", self.data(target, cx), cols.join(", "), up.join(", "))
            }
            Action::RemoveDuplicates { target, columns, header } => {
                format!("exRemoveDuplicates_({}, [{}], {header});", self.data(target, cx), abs_cols(columns))
            }
            Action::DeleteEmptyRows { target } => format!("exDeleteEmptyRows_({});", self.range(target, cx)),
            Action::FillBlanks { target, unmerge } => format!("exFillBlanks_({}, {unmerge});", self.data(target, cx)),
            Action::MatchRows { source, what, dest, append, count, .. } => {
                let to = if *what == RowsDo::Delete { lit("") } else { text(dest) };
                let (rules, any) = self.rules(a, cx, |c| rel_col(source, c).to_string());
                call(
                    count,
                    &format!(
                        "exMatchRows_(wb, {}, {rules}, {any}, {to}, {append}, {})",
                        self.data(source, cx),
                        *what != RowsDo::Copy
                    ),
                )
            }
            Action::Filter { target, .. } => {
                let (rules, any) = self.rules(a, cx, |c| one_col(c).to_string());
                format!("exFilter_({}, {rules}, {any});", self.range(target, cx))
            }
            Action::GroupSummary { source, key, value, func, header, dest, months, year, across, with_count } => {
                let d = self.range_on(&self.dest_sheet(&dest.sheet, cx), &dest.range, cx);
                let s = self.data(source, cx);
                let (keys, func) = (rel_cols(source, key), func.code());
                match (months.trim(), across.trim()) {
                    ("", "") => format!("exGroupSummary_({s}, [{keys}], [{}], \"{func}\", {header}, {d}, {with_count});", rel_cols(source, value)),
                    (day, by) => {
                        let (by, year) = if day.is_empty() { (by, "\"-\"".into()) } else { (day, text(year)) };
                        format!("exCrossSummary_({s}, [{keys}], {}, \"{func}\", {header}, {d}, {}, {year});", rel_col(source, value), rel_col(source, by))
                    }
                }
            }
            Action::Lookup { target, key, source, source_key, columns, dest, missing, keep, count } => call(
                count,
                &format!(
                    "exLookup_({}, {}, {}, {}, [{}], {}, {}, {keep})",
                    self.data(target, cx),
                    rel_col(target, key),
                    self.data(source, cx),
                    rel_col(source, source_key),
                    rel_cols(source, columns),
                    one_col(dest),
                    text(missing)
                ),
            ),
            Action::SplitText { target, by, dest, titles } => {
                let names: Vec<String> = split_names(titles).iter().map(|n| text(n)).collect();
                format!("exSplitText_({}, {}, {}, [{}]);", self.data(target, cx), text(&separator(by)), one_col(dest), names.join(", "))
            }
            Action::Dropdown { target, items, source, strict } => {
                let list = match split_names(items) {
                    l if l.is_empty() => self.data(source, cx),
                    l => format!("[{}]", l.iter().map(|n| text(n)).collect::<Vec<_>>().join(", ")),
                };
                format!("exDropdown_({}, {list}, {strict});", self.data(target, cx))
            }
            Action::TotalRow { target, columns, header } => {
                format!("exTotalRow_({}, [{}], {header});", self.data(target, cx), abs_cols(columns))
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
                    self.data(source, cx),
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
            Action::MergeSheets { dest, header, start_row, exclude } => {
                let skip: Vec<String> = split_names(exclude).iter().map(|n| text(n)).collect();
                format!("exMergeSheets_(wb, {}, {header}, {start_row}, [{}]);", text(dest), skip.join(", "))
            }
            Action::SplitByColumn { source, column, prefix } => format!(
                "exSplitByColumn_(wb, {}, {}, {});",
                self.data(source, cx),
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
                    RowOrCol::Col => one_col(at).to_string(),
                };
                format!("{}.{m}({at}, {count});", self.sheet(sheet, cx))
            }
            Action::Freeze { sheet, rows, cols } => format!("exFreeze_({}, {rows}, {cols});", self.sheet(sheet, cx)),
            Action::Hide { sheet, what, at, hide } => {
                let s = self.sheet(sheet, cx);
                let (a, b) = span(at).split_once(':').map(|(a, b)| (a.to_string(), b.to_string())).unwrap_or_default();
                let (word, n) = (if *hide { "hide" } else { "show" }, |a: u32, b: u32| b.abs_diff(a) + 1);
                match what {
                    HideWhat::Sheet => format!("{s}.{word}Sheet();"),
                    HideWhat::Row => {
                        let (a, b) = (a.parse().unwrap_or(1), b.parse().unwrap_or(1));
                        format!("{s}.{word}Rows({}, {});", a.min(b), n(a, b))
                    }
                    HideWhat::Col => format!("{s}.{word}Columns({}, {});", one_col(&a).min(one_col(&b)), n(one_col(&a), one_col(&b))),
                }
            }
            Action::PrintSetup { .. } => "// 구글시트에서는 매크로로 인쇄 설정을 바꿀 수 없다. 인쇄할 때 고르세요.".into(),
            Action::ForEachRow { sheet, start_row, key_column, bottom_up, body } => {
                let id = self.w.next_id();
                let (sh, r, last) = (format!("sh{id}"), format!("r{id}"), format!("last{id}"));
                let s = self.sheet(sheet, cx);
                self.w.line(format!("const {sh} = {s};"));
                self.w.line(format!("const {last} = exLastRow_({sh}, {}, {start_row});", one_col(key_column)));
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
                self.w.line(format!("for (const {sh} of exSheets_(wb)) {{"));
                self.w.indent += 1;
                let names = split_names(exclude);
                if !names.is_empty() {
                    let list: Vec<String> =
                        names.iter().map(|n| format!("({}).toLowerCase()", text_expr(&Gas, cx, n))).collect();
                    self.w.line(format!("if ([{}].includes({sh}.getName().toLowerCase())) continue;", list.join(", ")));
                }
                self.w.line(format!("let {ws} = exUse_({sh});"));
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
            Action::If { cond, rest, then, otherwise } => {
                let all: Vec<String> = std::iter::once(cond).chain(&rest.more).map(|c| self.test(c, cx)).collect();
                self.w.line(format!("if ({}) {{", all.join(if rest.any { " || " } else { " && " })));
                self.block(then, cx);
                if !otherwise.is_empty() {
                    self.w.line("} else {");
                    self.block(otherwise, cx);
                }
                "}".into()
            }
            Action::RunMacro { name } => {
                let Some((_, f)) = self.calls.iter().find(|c| c.0 == name.trim()) else { return };
                let on = format!("on{}", self.w.next_id());
                self.w.line(format!("const {on} = {f}(wb, {});", cx.ws));
                self.w.line(format!("if (!{on}) {}", self.cancel));
                format!("{} = {on};", cx.ws)
            }
            // 부른 매크로가 있으면 거기서 이어 간다.
            Action::Stop if self.cancel != "return;" => format!("return {};", cx.ws),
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
                format!("{} = exStat_({}, \"{}\");", var_ident(name), self.data(target, cx), func.code())
            }
            Action::Message { text: t } => format!("exMessage_({title}, {});", text(t)),
            Action::Ask { name, prompt, default } => {
                let id = self.w.next_id();
                self.w.line(format!("const ans{id} = exAsk_({title}, {}, {});", text(prompt), text(default)));
                self.w.line(format!("if (ans{id} === null) {}", self.cancel));
                format!("{} = ans{id};", var_ident(name))
            }
            Action::Confirm { text: t } => format!("if (!exConfirm_({title}, {})) {}", text(t), self.cancel),
            Action::MergeFiles { folder, dest, header, all_sheets, name_column, count, start_row } => call(
                count,
                &format!("exMergeFiles_(wb, {}, {}, {header}, {all_sheets}, {name_column}, {start_row})", text(folder), text(dest)),
            ),
            Action::SaveSheet { sheet, .. } | Action::ExportPdf { sheet, .. } => {
                let (name, ext) = a.made_file().unwrap_or_default();
                let (s, n) = (self.sheet(sheet, cx), text(name));
                match a {
                    Action::ExportPdf { landscape, .. } => format!("exExportPdf_(wb, {s}, {n}, {landscape});"),
                    _ => format!("exSaveSheet_(wb, {s}, {n}, \"{ext}\");"),
                }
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

/// 함수를 부르고, 결과를 담을 변수가 있으면 담는다.
fn call(var: &str, call: &str) -> String {
    match var.trim() {
        "" => format!("{call};"),
        v => format!("{} = {call};", var_ident(v)),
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
  return exUse_(sh);
}
"######,
    ),
    (
        "exSheets_",
        r######"
/** 셀이 있는 시트만 모은다. 차트 시트는 뺀다. */
function exSheets_(wb) {
  return wb.getSheets().filter((s) => s.getType() === SpreadsheetApp.SheetType.GRID);
}
"######,
    ),
    (
        "exUse_",
        r######"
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
"######,
    ),
    (
        "exFindSheet_",
        r######"
function exFindSheet_(wb, name) {
  const key = String(name).toLowerCase();
  return exSheets_(wb).find((s) => s.getName().toLowerCase() === key) || null;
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
  return exUse_(sh);
}
"######,
    ),
    (
        "exCopySheet_",
        r######"
function exCopySheet_(wb, src, name) {
  if (exFindSheet_(wb, name)) throw new Error(`'${name}' 시트가 이미 있습니다.`);
  src.copyTo(wb).setName(name).showSheet().activate(); // 숨긴 양식을 복사해도 새 시트는 보이게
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
"######,
    ),
    (
        "exRange_",
        r######"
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
"######,
    ),
    (
        "exData_",
        r######"
/** exRange_에서 맨 아래의 합계 줄을 뺀 범위. 합계 줄까지 데이터로 보면 합계가 두 배가 되고 정렬할 때 섞인다. 끝 행을 적은 범위는 그대로 쓴다. */
function exData_(ws, addr, by) {
  const rng = exRange_(ws, addr, by);
  if (/\d$/.test(addr)) return rng;
  return rng.offset(0, 0, Math.max(exDataRow_(exTable_(by ? ws.getRange(by) : rng)) - rng.getRow() + 1, 1));
}
"######,
    ),
    (
        "exEnd_",
        r######"
/** "A2:D"처럼 끝 행이 없는 범위의 마지막 데이터 행. 맨 아래의 합계 줄은 뺀다. */
function exEnd_(ws, addr) {
  return exData_(ws, addr).getLastRow();
}
"######,
    ),
    (
        "exDataRow_",
        r######"
/** 표의 마지막 데이터 행. 맨 아래의 합계 줄과 그 위의 빈 행은 뺀다. */
function exDataRow_(tbl) {
  let n = tbl.getNumRows();
  if (!exTotalName_(tbl.offset(n - 1, 0, 1).getValues()[0])) return tbl.getLastRow();
  const skip = (row) => row.every((v) => v === "") || exTotalName_(row);
  const rows = tbl.getValues();
  while (n > 0 && skip(rows[n - 1])) n--;
  return tbl.getRow() + n - 1;
}
"######,
    ),
    (
        "exTable_",
        r######"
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
"######,
    ),
    (
        "exApart_",
        r######"
/** 나란한 두 덩어리가 서로 다른 표인가? 둘 다 표이고, 합계 줄을 넣고 세든 빼고 세든 길이가 두 행 이상, 10% 넘게 달라야 한다. */
function exApart_(p, q) {
  return [true, false].every((totals) => {
    const [m, n] = [exTableRows_(p, totals), exTableRows_(q, totals)];
    return m > 0 && n > 0 && Math.abs(m - n) >= 2 && Math.abs(m - n) * 10 > Math.max(m, n);
  });
}
"######,
    ),
    (
        "exTableRows_",
        r######"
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
"######,
    ),
    (
        "exUsedRows_",
        r######"
/** 범위에서 값이나 수식이 있는 마지막 행까지의 행 수. 없으면 0 */
function exUsedRows_(rng) {
  const values = rng.getValues();
  const formulas = rng.getFormulas();
  let n = values.length;
  while (n > 0 && values[n - 1].every((v, c) => v === "" && formulas[n - 1][c] === "")) n--;
  return n;
}
"######,
    ),
    (
        "exShift_",
        r######"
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
"######,
    ),
    (
        "exBeside_",
        r######"
/** 표의 왼쪽과 오른쪽 열에 값이 있는 마지막 행. 없으면 0 */
function exBeside_(tbl) {
  const ws = tbl.getSheet();
  const [from, to] = [tbl.getColumn(), tbl.getColumn() + tbl.getNumColumns()];
  if (from === 1 && to > ws.getLastColumn()) return 0;
  const rows = ws.getDataRange().getValues();
  while (rows.length > 0 && rows[rows.length - 1].every((v, c) => v === "" || (c + 1 >= from && c + 1 < to))) rows.pop();
  return rows.length;
}
"######,
    ),
    (
        "exTotalName_",
        r######"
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
"######,
    ),
    (
        "exTotalWord_",
        r######"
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
  if (typeof v === "number") return String(Number(v.toPrecision(15))); // 0.1 + 0.2가 0.30000000000000004로 보이지 않게
  if (v === true) return "TRUE";
  if (v === false) return "FALSE";
  return v === null || v === undefined ? "" : String(v);
}
"######,
    ),
    (
        "exFormat_",
        r######"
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
"######,
    ),
    (
        "exTest_",
        r######"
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
"######,
    ),
    (
        "exMeets_",
        r######"
/** 행의 값들이 조건에 맞는가? rules는 열, 비교, 값을 차례로 적은 배열이고, either면 하나만 맞아도 된다. */
function exMeets_(row, rules, either) {
  for (let i = 0; i < rules.length; i += 3) {
    if (exTest_(row[rules[i] - 1], rules[i + 1], rules[i + 2]) === either) return either;
  }
  return !either;
}
"######,
    ),
    (
        "exIsError_",
        r######"
function exIsError_(v) {
  return typeof v === "string" && /^#(N\/A|REF!|VALUE!|DIV\/0!|NAME\?|NUM!|NULL!|ERROR!)$/.test(v);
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
/** "00123", "50%", "=…" 같은 글자가 숫자·날짜·수식으로 바뀌지 않게 보호한다. */
function exSafe_(v) {
  if (typeof v !== "string") return v;
  const month = /^(\d+ ?[년월시]|오전|오후)|\b(jan|feb|mar|apr|may|jun|jul|aug|sep|oct|nov|dec)/i;
  const auto = /^[=+@'#-]/.test(v) || /^(true|false)$/i.test(v) || exSerial_(v) !== null ||
    (/\d/.test(v) && (!/[a-z가-힣]/i.test(v) || month.test(v)));
  return auto ? "'" + v : v;
}
"######,
    ),
    (
        "exColumn_",
        r######"
/** 제목이 있는 새 열을 채운다. 제목을 적고 나면 옆의 다른 표와 이어져 보일 수 있으므로, 범위는 부르기 전에 모두 정해 둔다. */
function exColumn_(whole, data, title, formula, format) {
  exTitle_(whole, title);
  exFormula_(data, formula, format);
}
"######,
    ),
    (
        "exFormula_",
        r######"
/** 수식을 넣는다. 텍스트 형식인 칸에서는 수식이 계산되지 않고 글자로 남으므로 먼저 푼다. */
function exFormula_(rng, formula, format) {
  const shown = rng.getNumberFormats();
  if (shown.some((r) => r.includes("@"))) {
    rng.setNumberFormats(shown.map((r) => r.map((f) => (f === "@" ? "General" : f))));
  }
  rng.setFormula(formula);
  if (format) rng.setNumberFormat(format);
}
"######,
    ),
    (
        "exTitle_",
        r######"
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
  exPut_(rng, (v) => {
    if ((typeof v !== "string" && typeof v !== "number") || v === "") return null;
    const s = String(v);
    const t = wholeCell ? (same(s) ? text : s) : s.replace(re, () => text);
    return t === s ? null : [typeof v === "string" ? exSafe_(t) : t];
  });
}
"######,
    ),
    (
        "exTextTransform_",
        r######"
/** 수식이 아닌 글자 셀만 다듬는다. */
function exTextTransform_(rng, op) {
  exPut_(rng, (v) => {
    if (typeof v !== "string") return null;
    const t = op === "trim" ? v.trim() : op === "upper" ? v.toUpperCase() : v.toLowerCase();
    return t === v ? null : [exSafe_(t)];
  });
}
"######,
    ),
    (
        "exPut_",
        r######"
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
"######,
    ),
    (
        "exTextNumber_",
        r######"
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
"######,
    ),
    (
        "exTextDate_",
        r######"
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
        "exRule_",
        r######"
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
"######,
    ),
    (
        "exHighlight_",
        r######"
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
"######,
    ),
    (
        "exSort_",
        r######"
/** 열이 여러 개면 앞에 적은 열이 먼저다. up은 열마다 오름차순인지다. */
function exSort_(rng, columns, up, header) {
  const body = exBody_(rng, header);
  if (body) body.sort(columns.map((c, i) => ({ column: c, ascending: up[i] })));
}
"######,
    ),
    (
        "exRemoveDuplicates_",
        r######"
/** 중복된 행을 지운다. 아래에 합계 줄이 있으면 남은 빈 칸을 지워 바로 밑으로 당긴다. */
function exRemoveDuplicates_(rng, columns, header) {
  const body = exBody_(rng, header);
  if (!body) return;
  body.removeDuplicates(columns);
  const rows = body.getValues();
  const n = rows.length;
  while (rows.length > 1 && rows[rows.length - 1].every((v) => v === "")) rows.pop();
  const below = body.getRow() + n <= rng.getSheet().getLastRow() && !body.offset(n, 0, 1).isBlank();
  if (below && rows.length < n) body.offset(rows.length, 0, n - rows.length).deleteCells(SpreadsheetApp.Dimension.ROWS);
}
"######,
    ),
    (
        "exDeleteEmptyRows_",
        r######"
/** 모든 칸이 빈 행을 지운다. 통째로 빈 범위면 지울 행을 가릴 수 없으므로 그대로 둔다. */
function exDeleteEmptyRows_(rng) {
  if (exUsedRows_(rng) === 0) return;
  const values = rng.getValues();
  const formulas = rng.getFormulas();
  exDeleteRows_(rng, (i) => values[i].every((v) => v === "") && formulas[i].every((f) => f === ""));
}
"######,
    ),
    (
        "exDeleteRows_",
        r######"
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
"######,
    ),
    (
        "exFillBlanks_",
        r######"
/** 빈칸을 바로 위 값으로 채운다. unmerge면 병합된 셀을 먼저 푼다. 첫 행의 빈칸과 모든 칸이 빈 행은 그대로 둔다. */
function exFillBlanks_(rng, unmerge) {
  if (unmerge) rng.breakApart();
  const values = rng.getValues();
  const formulas = rng.getFormulas();
  const whole = exTable_(rng).getValues();
  const blank = (r, c) => formulas[r][c].trim() === "" && String(values[r][c]).trim() === "";
  const skip = values.map((_, r) => !whole[r] || whole[r].every((v) => v === ""));
  for (let c = 0; c < values[0].length; c++) {
    let above = -1;
    for (let r = 0; r < values.length; r++) {
      let n = 0; // r부터 이어진 빈칸의 수
      while (r + n < values.length && blank(r + n, c) && !skip[r + n]) n++;
      if (n > 0 && above >= 0) {
        const to = rng.offset(r, c, n, 1);
        to.setNumberFormat(rng.getCell(above + 1, c + 1).getNumberFormat());
        to.setValue(exSafe_(values[above][c]));
      }
      r += n;
      if (r < values.length && !blank(r, c)) above = r;
    }
  }
}
"######,
    ),
    (
        "exMatchRows_",
        r######"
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
"######,
    ),
    (
        "exNextRow_",
        r######"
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
"######,
    ),
    (
        "exWiden_",
        r######"
/** 범위의 첫 행에 행을 끼워 넣으면 그 범위를 더하는 수식이 새 행을 빼놓는다. rng의 수식에서 row행부터인 범위를 first행부터로 넓힌다. */
function exWiden_(rng, row, first) {
  const range = new RegExp(`(^|[^!A-Z$])([A-Z$]+)${row}(?=:)`, "g");
  const cell = new RegExp(`\\b((?:SUM|AVERAGE|COUNTA?|MAX|MIN)\\(|SUBTOTAL\\((?:10)?9,\\s*)([A-Z]+)${row}\\)`, "g"); // SUM(B5)처럼 한 칸만 적은 수식
  rng.getFormulas().forEach((line, i) => line.forEach((f, j) => {
    const wide = f.replace(range, (_, a, b) => a + b + first).replace(cell, (_, a, b) => `${a}${b}${first}:${b}${row})`);
    if (wide !== f) rng.getCell(i + 1, j + 1).setFormula(wide);
  }));
}
"######,
    ),
    (
        "exColumnMap_",
        r######"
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
"######,
    ),
    (
        "exTitleRow_",
        r######"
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
"######,
    ),
    (
        "exPutRows_",
        r######"
/** 행들을 ws의 at행부터 적는다. 자리가 모자라면 늘린다. formats는 열마다의 표시 형식. */
function exPutRows_(ws, at, rows, formats) {
  if (rows.length === 0) return;
  const to = exRoom_(ws, at, 1, rows.length, rows[0].length);
  to.setValues(rows.map((r) => r.map(exSafe_)));
  if (formats) to.setNumberFormats(rows.map(() => formats));
}
"######,
    ),
    (
        "exRoom_",
        r######"
/** 시트의 행과 열이 모자라면 늘린 뒤 그 범위를 돌려준다. */
function exRoom_(ws, row, col, rows, cols) {
  const down = row + rows - 1 - ws.getMaxRows();
  const right = col + cols - 1 - ws.getMaxColumns();
  if (down > 0) ws.insertRowsAfter(ws.getMaxRows(), down);
  if (right > 0) ws.insertColumnsAfter(ws.getMaxColumns(), right);
  return ws.getRange(row, col, rows, cols);
}
"######,
    ),
    (
        "exFilter_",
        r######"
/** 조건에 맞는 행만 보인다. rules는 열, 비교, 값을 차례로 적은 배열이다. 한 열에 건 조건이 여럿이면 하나로 모은다. either는 한 열에서만 쓸 수 있다. */
function exFilter_(rng, rules, either) {
  const old = rng.getSheet().getFilter();
  if (old) old.remove();
  const columns = new Map();
  for (let i = 0; i < rules.length; i += 3) {
    columns.set(rules[i], [...(columns.get(rules[i]) || []), 1, rules[i + 1], rules[i + 2]]);
  }
  if (either && columns.size > 1) {
    throw new Error("필터는 서로 다른 열의 조건을 '또는'으로 묶을 수 없습니다. '조건에 맞는 행 옮기기·지우기'로 다른 시트에 모으세요.");
  }
  const criteria = [...columns].map(([c, part]) => [c, exCriteria_(rng.offset(0, c - rng.getColumn(), rng.getNumRows(), 1), part, either)]);
  const filter = rng.createFilter();
  criteria.forEach(([c, one]) => filter.setColumnFilterCriteria(c, one));
}
"######,
    ),
    (
        "exCriteria_",
        r######"
/** 한 열에 거는 필터 조건. 필터 조건은 글자와 숫자를 따로 보므로, 그것으로 가릴 수 없는 칸이 있으면 숨길 값을 모두 적는다. */
function exCriteria_(cells, part, either) {
  const [, op, value] = part;
  const b = SpreadsheetApp.newFilterCriteria();
  const n = exSerial_(value);
  const day = /^\d{4}-\d\d-\d\d$/.test(value) ? 1 : 0; // 날짜만 적었으면 그날 하루를 말한다.
  const hidden = exHidden_(cells, part, either);
  let c;
  if (hidden) c = b.setHiddenValues(hidden);
  else if (op === "empty") c = b.whenCellEmpty();
  else if (op === "!empty") c = b.whenCellNotEmpty();
  else if (op === "contains") c = b.whenTextContains(value);
  else if (op === "!contains") c = b.whenTextDoesNotContain(value);
  else if (op === "starts") c = b.whenTextStartsWith(value);
  else if (op === "=" && n !== null) c = day ? b.whenNumberBetween(n, n + 0.999999) : b.whenNumberEqualTo(n);
  else if (op === "=") c = b.whenTextEqualTo(value);
  else if (op === "<>") c = n === null ? b.whenTextNotEqualTo(value) : b.whenNumberNotEqualTo(n);
  else if (n === null) throw new Error("크기 비교 필터에는 숫자나 날짜가 필요합니다.");
  else if (op === ">") c = day ? b.whenNumberGreaterThanOrEqualTo(n + 1) : b.whenNumberGreaterThan(n);
  else if (op === ">=") c = b.whenNumberGreaterThanOrEqualTo(n);
  else if (op === "<") c = b.whenNumberLessThan(n);
  else c = day ? b.whenNumberLessThan(n + 1) : b.whenNumberLessThanOrEqualTo(n);
  return c.build();
}
"######,
    ),
    (
        "exHidden_",
        r######"
/** 필터 조건으로 가릴 수 없는 칸이 있으면 조건에 맞지 않는 값들을 화면에 보이는 대로 돌려준다. 첫 칸은 제목이다. 조건이 여럿이면 늘 돌려준다. */
function exHidden_(rng, part, either) {
  const [, op, value] = part;
  const many = part.length > 3;
  const n = exSerial_(value);
  const num = n !== null && /^[<=>]/.test(op);
  const invert = op === "<>" || op === "!contains";
  const values = rng.getValues().flat();
  const hit = values.map((v, i) => i === 0 || (exIsError_(v) ? invert && !many : exMeets_([v], part, either)));
  const odd = many || values.some((v, i) => {
    if (op === "empty" || op === "!empty") return typeof v === "string" && v !== "" && v.trim() === "";
    if (i === 0 || hit[i] === invert) return false;
    return num ? typeof v === "string" || (invert && exSerial_(v) !== n) : typeof v !== "string";
  });
  if (!odd) return null;
  const shown = rng.getDisplayValues().flat();
  const keep = new Set(shown.filter((_, i) => i > 0 && hit[i]));
  return [...new Set(shown.filter((t, i) => i > 0 && !hit[i] && !keep.has(t)))];
}
"######,
    ),
    (
        "exGroupSummary_",
        r######"
/** keyCols 값별로 valCols를 집계해 dst부터 표로 적는다. withCount면 맨 뒤에 건수도 적는다. */
function exGroupSummary_(src, keyCols, valCols, func, header, dst, withCount) {
  const label = { sum: "합계", count: "개수", average: "평균", max: "최댓값", min: "최솟값" }[func];
  const data = src.getValues();
  const groups = new Map();
  data.slice(header ? 1 : 0).forEach((row) => {
    const key = exGroupKey_(row, keyCols);
    if (key === "") return;
    if (!groups.has(key)) groups.set(key, { names: exGroupNames_(row, keyCols), count: 0, nums: valCols.map(() => []) });
    const g = groups.get(key);
    g.count++;
    valCols.forEach((c, i) => {
      if (typeof row[c - 1] === "number") g.nums[i].push(row[c - 1]);
    });
  });
  const titles = valCols.map((c) => (header ? exText_(data[0][c - 1]) + " " : "") + label);
  const out = [[...exGroupNames_(header ? data[0] : null, keyCols), ...titles, ...(withCount ? ["건수"] : [])]];
  groups.forEach((g) => {
    const values = g.nums.map((nums) => {
      const sum = nums.reduce((a, b) => a + b, 0);
      return func === "sum" ? sum
        : func === "count" ? g.count
        : nums.length === 0 ? 0
        : func === "average" ? sum / nums.length
        : nums.reduce((a, b) => (func === "max" ? Math.max(a, b) : Math.min(a, b)));
    });
    out.push([...g.names, ...values, ...(withCount ? [g.count] : [])]);
  });
  exClearOld_(dst, out[0].length);
  exRoom_(dst.getSheet(), dst.getRow(), dst.getColumn(), out.length, out[0].length).setValues(out);
}
"######,
    ),
    (
        "exGroupKey_",
        r######"
/** 묶을 열들의 값을 이은 글자. 모두 비었으면 빈 글자 */
function exGroupKey_(row, keyCols) {
  const parts = keyCols.map((c) => exText_(row[c - 1]).trim());
  return parts.every((t) => t === "") ? "" : parts.join("\0");
}
"######,
    ),
    (
        "exGroupNames_",
        r######"
/** 행에서 묶을 열들의 값. row가 null이면 '항목'이라고 적는다. */
function exGroupNames_(row, keyCols) {
  const many = keyCols.length > 1;
  return keyCols.map((c, i) => {
    if (!row) return "항목" + (many ? i + 1 : "");
    return many && exText_(row[c - 1]).trim() === "" ? "(빈칸)" : exSafe_(row[c - 1]);
  });
}
"######,
    ),
    (
        "exClearOld_",
        r######"
/** 이전 집계 결과(첫 열에서 이어진 행)를 지운다. */
function exClearOld_(dst, wide) {
  const ws = dst.getSheet();
  const row = dst.getRow();
  if (ws.getLastRow() < row) return;
  const old = ws.getRange(row, dst.getColumn(), ws.getLastRow() - row + 1, 1).getValues();
  const n = [...old, [""]].findIndex((r) => r[0] === "");
  if (n > 0) exRoom_(ws, row, dst.getColumn(), n, wide).clearContent();
}
"######,
    ),
    (
        "exCrossSummary_",
        r######"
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
"######,
    ),
    (
        "exLookup_",
        r######"
/**
 * rng의 keyCol 값을 src의 srcKey열에서 찾아, cols 열들의 값을 시트의 dest열부터 적는다. 두 범위 모두 첫 행은 제목이고, 같은 값이 여럿이면 처음 것을 쓴다.
 * 찾지 못한 행에는 missing을 적는다. keep이면 있던 값을 둔다. 찾지 못한 행의 수를 돌려준다.
 */
function exLookup_(rng, keyCol, src, srcKey, cols, dest, missing, keep) {
  const n = rng.getNumRows() - 1;
  if (n < 1) return 0;
  const from = src.getValues();
  const keys = new Map();
  from.forEach((row, i) => {
    if (i > 0) exKeys_(row[srcKey - 1]).filter((k) => !keys.has(k)).forEach((k) => keys.set(k, i));
  });
  // 찾은 행의 순번. 찾을 값이 비었으면 -1, 못 찾았으면 0
  const hit = rng.offset(1, keyCol - 1, n, 1).getValues().map(([v]) => {
    const list = exKeys_(v);
    const k = list.find((t) => keys.has(t));
    return k !== undefined ? keys.get(k) : list.length === 0 && !exIsError_(v) ? -1 : 0;
  });
  const formats = src.getNumberFormats();
  cols.forEach((c, i) => {
    const body = exRoom_(rng.getSheet(), rng.getRow() + 1, dest + i, n, 1);
    if (body.offset(-1, 0, 1, 1).isBlank()) exTitle_(body, exText_(from[0][c - 1]));
    const f = formats.length > 1 ? formats[1][c - 1] : "General";
    const out = hit.map((h) => [h > 0 ? exSafe_(from[h][c - 1]) : h === 0 ? missing : ""]);
    if (!keep) {
      body.setNumberFormat(f).setValues(out);
      return;
    }
    // 찾은 행만 이어진 것끼리 적는다.
    for (let r = 0; r < n; r++) {
      let k = 0;
      while (r + k < n && hit[r + k] > 0) k++;
      if (k > 0) body.offset(r, 0, k, 1).setNumberFormat(f).setValues(out.slice(r, r + k));
      r += k;
    }
  });
  return hit.filter((h) => h === 0).length;
}
"######,
    ),
    (
        "exKeys_",
        r######"
/** 찾을 때 견줄 이름들: 글자 그대로와, 숫자나 날짜로 읽히면 그 값. 글자로 저장된 1200도 숫자 1200을 찾는다. */
function exKeys_(v) {
  const t = exText_(v).trim().toLowerCase();
  if (t === "" || exIsError_(v)) return [];
  const x = exSerial_(v);
  return x === null ? ["t" + t] : ["t" + t, "n" + x.toPrecision(15)];
}
"######,
    ),
    (
        "exSplitText_",
        r######"
/** rng(한 열)의 글자를 by에서 나눠 시트의 dest열부터 적는다. titles가 있으면 바로 위에 제목을 적고 그 수만큼만 나눈다. 남는 글자는 마지막 열에 모은다. */
function exSplitText_(rng, by, dest, titles) {
  const limit = titles.length;
  const parts = rng.offset(0, 0, rng.getNumRows(), 1).getValues().map(([v]) => {
    let t = exText_(v).replace(/\r\n?/g, "\n").trim();
    if (by === " ") t = t.replace(/ +/g, " ");
    if (t === "") return [];
    const all = t.split(by);
    return limit > 0 && all.length > limit ? [...all.slice(0, limit - 1), all.slice(limit - 1).join(by)] : all;
  });
  const wide = limit || Math.max(...parts.map((p) => p.length));
  if (wide === 0) return;
  if (wide > 100) throw new Error("100개가 넘는 열로 나뉩니다. 나눌 글자를 확인하세요.");
  const to = exRoom_(rng.getSheet(), rng.getRow(), dest, parts.length, wide);
  if (rng.getRow() > 1) titles.forEach((t, c) => exTitle_(to.offset(0, c, parts.length, 1), t));
  to.setNumberFormat("General").setValues(parts.map((p) => Array.from({ length: wide }, (_, c) => exPart_((p[c] || "").trim()))));
}
"######,
    ),
    (
        "exPart_",
        r######"
/** 나눈 글자를 숫자나 글자로 바꾼다. 0으로 시작하는 번호와 날짜는 글자로 둔다. */
function exPart_(t) {
  return t.length <= 15 && /^(0|[1-9]\d*)(\.\d+)?$/.test(t) ? Number(t) : exSafe_(t);
}
"######,
    ),
    (
        "exDropdown_",
        r######"
/** 칸을 눌러 고르는 목록을 만든다. list는 값의 배열이나 범위. strict면 목록에 없는 값은 막는다. */
function exDropdown_(rng, list, strict) {
  const rule = SpreadsheetApp.newDataValidation();
  if (Array.isArray(list)) rule.requireValueInList(list, true);
  else rule.requireValueInRange(list, true);
  rng.setDataValidation(rule.setAllowInvalid(!strict).build());
}
"######,
    ),
    (
        "exFreeze_",
        r######"
/** 위의 rows행과 왼쪽 cols열을 화면에 고정한다. 둘 다 0이면 푼다. */
function exFreeze_(ws, rows, cols) {
  ws.setFrozenRows(rows);
  ws.setFrozenColumns(cols);
}
"######,
    ),
    (
        "exDay_",
        r######"
/** 날짜, 날짜로 읽히는 글자, 20260105 같은 숫자의 [해, 달]. 날짜가 아니면 null */
function exDay_(v) {
  const x = v instanceof Date ? null : exTextDate_(v);
  if (x && !/^y/.test(x[1])) return null;
  const t = v instanceof Date ? exText_(v) : x ? new Date(Math.round((x[0] - 25569) * 86400000)).toISOString() : "";
  return t === "" ? null : [Number(t.slice(0, 4)), Number(t.slice(5, 7))];
}
"######,
    ),
    (
        "exTotalRow_",
        r######"
/** rng 아래에 cols열들의 합계 줄을 넣는다. 합계 줄이 이미 있으면 그 줄의 수식을 고친다. */
function exTotalRow_(rng, cols, header) {
  const ws = rng.getSheet();
  const first = rng.getRow() + (header ? 1 : 0);
  let last = rng.getLastRow();
  if (last < first) return; // 데이터가 없다.
  // 빈 행을 건너뛰며 이어진 합계 줄을 찾는다. 소계와 평균 줄은 그대로 둔다. '수입 계'와 '지출 계'처럼 이름이 붙은 줄만 여럿이면 새로 넣는다.
  let bottom = 0;
  let at = 0;
  const named = [];
  const below = exTable_(rng).getValues().slice(rng.getNumRows());
  for (let i = 0, row = last + 1; i < below.length; i++) {
    const name = exTotalName_(below[i]);
    if (name === "" && below[i].some((v) => v !== "")) break;
    if (name === "") continue;
    bottom = bottom || row + i - 1;
    last = row + i;
    if (!/^~?(합계|총계|총합계|계|총액|총금액|total|grandtotal)$/.test(name)) continue;
    if (name[0] === "~") named.push(last);
    else at = last;
  }
  if (at === 0 && named.length === 1) at = named[0];
  bottom = bottom || last;
  if (at === 0) {
    at = last + 1;
    const line = exRoom_(ws, at, rng.getColumn(), 1, rng.getNumColumns());
    if (!line.isBlank()) throw new Error(`${at}행에 다른 내용이 있어 합계 줄을 넣을 수 없습니다.`);
    line.offset(-1, 0).copyTo(line, { formatOnly: true });
    line.setFontWeight("bold").setBackground("#f2f2f2");
    line.getCell(1, 1).setValue("합계");
  }
  cols.forEach((c) => {
    const cell = ws.getRange(at, c);
    const shown = ws.getRange(rng.getLastRow(), c).getNumberFormat();
    const [a, b] = [first, bottom].map((r) => ws.getRange(r, c).getA1Notation());
    // 표 가운데의 부분합을 두 번 더하지 않는다.
    const func = (cell.getFormula().match(/^=SUBTOTAL\((10)?9,/i) || ["=SUM("])[0];
    exFormula_(cell, `${func}${a}:${b})`,
      /^general$/i.test(cell.getNumberFormat()) && !/^(general|@)$/i.test(shown) ? shown : "");
  });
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
/** skip에 적은 것을 뺀 다른 모든 시트에서 top행부터의 데이터를 한 시트에 이어 붙인다. header면 제목 행은 한 번만 넣는다. */
function exMergeSheets_(wb, name, header, top, skip) {
  const dst = exAddSheet_(wb, name, "clear");
  const others = skip.map((n) => n.toLowerCase());
  const names = [];
  let at = 1;
  exSheets_(wb).forEach((sh) => {
    if (sh.getSheetId() === dst.getSheetId() || others.includes(sh.getName().toLowerCase())) return;
    const src = exFrom_(exUse_(sh), top, header, names);
    if (src) at = exAppend_(dst, at, 1, src, header, names);
  });
}
"######,
    ),
    (
        "exFrom_",
        r######"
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
"######,
    ),
    (
        "exAppend_",
        r######"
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
"######,
    ),
    (
        "exMergeFiles_",
        r######"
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
"######,
    ),
    (
        "exFolder_",
        r######"
/** 문서가 든 드라이브 폴더. name을 적으면 그 안의 폴더. */
function exFolder_(wb, name) {
  const parents = DriveApp.getFileById(wb.getId()).getParents();
  const base = parents.hasNext() ? parents.next() : DriveApp.getRootFolder();
  if (name.trim() === "") return base;
  const found = base.getFoldersByName(name.trim());
  if (!found.hasNext()) throw new Error(`이 문서와 같은 폴더에서 '${name}' 폴더를 찾을 수 없습니다.`);
  return found.next();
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
  data.slice(1).forEach((row) => {
    const key = exText_(row[keyCol - 1]).trim();
    if (key === "") return;
    const name = (prefix + key).replace(/[\\\/?*\[\]:']/g, "_").trim().slice(0, 31);
    if (name.toLowerCase() === src.getSheet().getName().toLowerCase()) {
      throw new Error(`나눌 시트 이름이 원본 시트와 같습니다: ${name}`);
    }
    const id = name.toLowerCase();
    if (!groups.has(id)) groups.set(id, { name: name, rows: [] });
    groups.get(id).rows.push(row);
  });
  groups.forEach((g) => {
    const dst = exAddSheet_(wb, g.name, "clear");
    exPutRows_(dst, 1, [data[0]]);
    exPutRows_(dst, 2, g.rows, formats[1]);
    dst.autoResizeColumns(1, data[0].length);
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
/** 시트를 PDF로 만들어 문서와 같은 드라이브 폴더에 저장한다. */
function exExportPdf_(wb, ws, fileName, landscape) {
  SpreadsheetApp.flush();
  const url = `https://docs.google.com/spreadsheets/d/${wb.getId()}/export?format=pdf&gid=${ws.getSheetId()}` +
    `&size=A4&portrait=${!landscape}&fitw=true&gridlines=false`;
  const res = UrlFetchApp.fetch(url, { headers: { Authorization: "Bearer " + ScriptApp.getOAuthToken() } });
  exFolder_(wb, "").createFile(res.getBlob().setName(exFileName_(fileName) + ".pdf"));
}
"######,
    ),
    (
        "exSaveSheet_",
        r######"
/** 시트를 문서와 같은 드라이브 폴더에 새 파일로 저장한다. 원본과 연결되지 않게 수식은 값으로 바꾼다. */
function exSaveSheet_(wb, ws, fileName, ext) {
  const name = exFileName_(fileName);
  const folder = exFolder_(wb, "");
  const src = exRange_(ws, "*");
  if (ext === "csv") {
    const cell = (v) => (/[",\n]/.test(v) ? '"' + v.replace(/"/g, '""') + '"' : v);
    const csv = src.getDisplayValues().map((r) => r.map(cell).join(",")).join("\r\n");
    folder.createFile(Utilities.newBlob("\ufeff" + csv, "text/csv", name + ".csv"));
    return;
  }
  const book = SpreadsheetApp.create(name);
  const copy = ws.copyTo(book);
  copy.getRange(1, 1, src.getNumRows(), src.getNumColumns()).setValues(src.getValues().map((r) => r.map(exSafe_)));
  book.getSheets().filter((s) => s.getSheetId() !== copy.getSheetId()).forEach((s) => book.deleteSheet(s));
  copy.setName(ws.getName());
  DriveApp.getFileById(book.getId()).moveTo(folder);
}
"######,
    ),
    (
        "exFileName_",
        r######"
function exFileName_(name) {
  return name.replace(/[\\\/:*?"<>|]/g, "_").trim();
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
            // 구글의 실행 환경에서 되는지 확인하지 못한 새 문법은 쓰지 않는다.
            for new in [".at(", ".replaceAll(", ".findLast", ".toSorted(", ".toReversed(", "Object.groupBy", "Object.hasOwn", "||=", "&&=", "??="] {
                assert!(!code.contains(new), "{n}: {new}");
            }
        }
    }
}
