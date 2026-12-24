//! Excel VBA 생성기

use super::*;

struct Vba;

pub fn lit(s: &str) -> String {
    // VBA 한 줄 길이 제한(1023자)을 넘지 않도록 긴 글자는 나눈다.
    let mut pieces: Vec<String> = Vec::new();
    let s = s.replace("\r\n", "\n").replace('\r', "\n");
    for (i, seg) in s.split('\n').enumerate() {
        if i > 0 {
            pieces.push("vbLf".into());
        }
        let chars: Vec<char> = seg.chars().collect();
        for chunk in chars.chunks(200) {
            let t: String = chunk.iter().collect();
            pieces.push(format!("\"{}\"", t.replace('"', "\"\"")));
        }
    }
    if pieces.is_empty() {
        return "\"\"".into();
    }
    let mut out = String::new();
    let mut width = 0;
    for (i, p) in pieces.iter().enumerate() {
        if i > 0 {
            out.push_str(" & ");
            if width + p.len() > 600 {
                out.push_str("_\n        ");
                width = 0;
            }
        }
        width += p.len();
        out.push_str(p);
    }
    out
}

impl Syntax for Vba {
    fn lit(&self, s: &str) -> String {
        lit(s)
    }
    fn concat(&self) -> &'static str {
        " & "
    }
    fn to_text(&self, e: &str) -> String {
        format!("EX_Text({e})")
    }
    fn row_text(&self, row: &str) -> String {
        format!("CStr({row})")
    }
    fn cell_in_row(&self, sheet: &str, row: &str, col: &str) -> String {
        format!("{sheet}.Cells({row}, \"{col}\").Value")
    }
    fn sheet_name(&self, sheet: &str) -> String {
        format!("{sheet}.Name")
    }
    fn today(&self) -> String {
        "Date".into()
    }
    fn now(&self) -> String {
        "Now".into()
    }
    fn format(&self, e: &str, f: &str) -> String {
        format!("EX_Format({e}, {})", lit(f))
    }
}

/// 범위의 첫 열을 1로 하는 열 번호들: `B, D:E` → `2, 4, 5`
fn rel_cols(target: &Target, cols: &str) -> String {
    let list = crate::addr::parse_cols(cols).unwrap_or_default();
    let list: Vec<String> = list.into_iter().map(|c| rel_col(target, &crate::addr::num_to_col(c)).to_string()).collect();
    wrapped(&list, ", ")
}

struct Gen {
    w: Writer,
    /// Dim 목록: (이름, 형식)
    dims: Vec<(String, &'static str)>,
    title: String,
    /// 블록 위치를 남길 때 바깥 블록의 위치(예: `3 > `)
    trace: Option<String>,
    /// 사본에서 실행할 때 원본이 있던 폴더
    home: Option<String>,
    cell_vars: Vec<String>,
}

/// 사본에서 실행해 볼 때 쓰는 정보
#[derive(Default)]
pub struct Rehearsal {
    /// 원본이 있던 폴더(없으면 빈 문서)
    pub home: Option<String>,
}

fn is_full_path(s: &str) -> bool {
    let s = s.trim();
    s.starts_with("\\\\") || s.get(1..3) == Some(":\\")
}

pub fn generate(p: &Project, rehearsal: Option<&Rehearsal>) -> Generated {
    let ids = macro_idents(p);
    let mut body = String::new();
    for (m, id) in p.macros.iter().zip(&ids) {
        body.push('\n');
        body.push_str(&gen_macro(m, id, rehearsal));
    }
    let mut code = String::from("Option Explicit\n");
    code.push_str(&format!("' {} - EXMacro로 만든 매크로\n", one_line(&p.name)));
    let helpers = used_helpers(&body, HELPERS);
    code.push_str(&body);
    if !helpers.is_empty() {
        code.push_str("\n' ---------- 도우미 함수 ----------\n");
        for h in helpers {
            code.push('\n');
            code.push_str(h.trim_start_matches('\n'));
        }
    }
    Generated { code, macros: p.macros.iter().map(|m| m.name.clone()).zip(ids).collect() }
}

fn one_line(s: &str) -> String {
    s.split_whitespace().collect::<Vec<_>>().join(" ")
}

fn gen_macro(m: &Macro, id: &str, rehearsal: Option<&Rehearsal>) -> String {
    let mut g = Gen {
        w: Writer::new("    "),
        dims: vec![],
        title: m.name.clone(),
        trace: rehearsal.map(|_| String::new()),
        home: rehearsal.and_then(|r| r.home.clone()),
        cell_vars: cell_vars(&m.steps),
    };
    g.w.indent = 1;
    let cx = Ctx { ws: "ws".into(), row: None };
    g.steps(&m.steps, &cx);

    let mut out = String::new();
    for l in m.description.lines() {
        out.push_str(&vba_comment(l));
        out.push('\n');
    }
    out.push_str(&format!("Public Sub {id}()\n"));
    out.push_str("    Dim wb As Workbook, ws As Worksheet\n");
    let mut vars = vec![];
    declared_vars(&m.steps, &mut vars);
    referenced_vars(&m.steps, &mut vars);
    let mut seen: Vec<String> = vec![];
    for v in vars {
        let v = var_ident(&v);
        if !seen.contains(&v) {
            out.push_str(&format!("    Dim {v} As Variant\n"));
            seen.push(v);
        }
    }
    for (n, t) in &g.dims {
        out.push_str(&format!("    Dim {n} As {t}\n"));
    }
    out.push_str("\n    On Error GoTo EX_Fail\n");
    out.push_str("    Set wb = ActiveWorkbook\n");
    if mentions(&g.w.out, "ws") {
        out.push_str("    Set ws = EX_Use(wb.ActiveSheet, True)\n");
    } else if used_helpers(&g.w.out, HELPERS).iter().any(|h| h.contains("Function EX_Use(")) {
        // 현재 시트를 쓰지 않는 매크로는 차트 시트를 보고 있어도 실행할 수 있다.
        out.push_str("    EX_Use Nothing, True\n");
    }
    out.push_str("    Application.ScreenUpdating = False\n\n");
    out.push_str(&g.w.out);
    out.push_str("\nEX_Exit:\n    Application.DisplayAlerts = True\n");
    out.push_str("    Application.ScreenUpdating = True\n    Exit Sub\nEX_Fail:\n");
    out.push_str(&format!(
        "    MsgBox EX_Reason(wb, Err.Number, Err.Description), vbExclamation, {}\n",
        lit(&m.name)
    ));
    out.push_str("    Resume EX_Exit\nEnd Sub\n");
    out
}

/// 선언 없이 읽기만 한 변수도 `Option Explicit`에 걸리지 않게 모은다.
pub(super) fn referenced_vars(steps: &[Step], out: &mut Vec<String>) {
    let json = serde_json::to_value(steps).unwrap_or_default();
    fn walk(v: &serde_json::Value, out: &mut Vec<String>) {
        match v {
            serde_json::Value::Object(o) => {
                if o.get("type").and_then(|t| t.as_str()) == Some("var")
                    && let Some(n) = o.get("value").and_then(|n| n.as_str())
                {
                    out.push(n.to_string());
                }
                o.values().for_each(|v| walk(v, out));
            }
            serde_json::Value::Array(a) => a.iter().for_each(|v| walk(v, out)),
            serde_json::Value::String(s) if s.contains('{') => {
                for p in tt::parse(s).unwrap_or_default() {
                    if let Part::Token(Token::Var(n), _) = p {
                        out.push(n);
                    }
                }
            }
            _ => {}
        }
    }
    walk(&json, out);
}

fn rgb(c: [u8; 3]) -> String {
    format!("RGB({}, {}, {})", c[0], c[1], c[2])
}

fn bool_(b: bool) -> &'static str {
    if b { "True" } else { "False" }
}

impl Gen {
    fn dim(&mut self, prefix: &str, ty: &'static str) -> String {
        let n = format!("{prefix}{}", self.w.next_id());
        self.dims.push((n.clone(), ty));
        n
    }

    fn sheet(&self, s: &SheetRef, cx: &Ctx) -> String {
        match s {
            SheetRef::Current => cx.ws.clone(),
            SheetRef::Named(n) => format!("EX_Sheet(wb, {})", text_expr(&Vba, cx, n)),
        }
    }

    /// 결과를 쓸 시트: 없으면 만든다.
    fn dest_sheet(&self, s: &SheetRef, cx: &Ctx) -> String {
        match s {
            SheetRef::Current => cx.ws.clone(),
            SheetRef::Named(n) => format!("EX_AddSheet(wb, {}, \"keep\")", text_expr(&Vba, cx, n)),
        }
    }

    fn range_on(&self, sheet: &str, range: &str, cx: &Ctx) -> String {
        match normalize_range(range) {
            Some((a, r)) if r.is_open() => format!("EX_Range({sheet}, \"{a}\")"),
            Some((a, _)) => format!("{sheet}.Range(\"{a}\")"),
            None => format!("EX_Range({sheet}, {})", text_expr(&Vba, cx, range)),
        }
    }

    fn range(&self, t: &Target, cx: &Ctx) -> String {
        self.range_on(&self.sheet(&t.sheet, cx), &t.range, cx)
    }

    /// 데이터를 다루는 블록의 범위. 끝 행을 적지 않았으면 맨 아래의 합계 줄은 뺀다.
    fn data(&self, t: &Target, cx: &Ctx) -> String {
        self.range(t, cx).replacen("EX_Range(", "EX_Data(", 1)
    }

    fn value(&self, v: &Value, cx: &Ctx) -> String {
        match v {
            Value::Text(s) => text_expr(&Vba, cx, s),
            Value::Number(n) => num(n),
            Value::Cell(t) => format!("{}.Value", self.range(t, cx)),
            Value::RowCell(c) => match &cx.row {
                Some((s, r)) => format!("{s}.Cells({r}, \"{}\").Value", c.trim().to_uppercase()),
                None => "Empty".into(),
            },
            Value::Var(v) => var_ident(v),
            Value::RowNumber => cx.row.as_ref().map_or("0".into(), |r| r.1.clone()),
            Value::Today => "Date".into(),
            Value::Now => "Now".into(),
        }
    }

    fn number(&self, v: &Value, cx: &Ctx) -> String {
        match v {
            Value::Number(_) | Value::RowNumber | Value::Today | Value::Now => self.value(v, cx),
            _ => format!("EX_Num({})", self.value(v, cx)),
        }
    }

    /// 함수를 부르고, 결과를 담을 변수가 있으면 담는다.
    fn call(&mut self, var: &str, call: &str) {
        match var.trim() {
            "" => self.w.line(format!("Call {call}")),
            v => self.w.line(format!("{} = {call}", var_ident(v))),
        }
    }

    /// 읽을 파일이 든 폴더. 사본을 임시 폴더에서 실행할 때는 원본이 있던 폴더를 기준으로 한다.
    fn input_folder(&self, folder: &str, cx: &Ctx) -> String {
        let f = text_expr(&Vba, cx, folder);
        match &self.home {
            Some(home) if !is_full_path(folder) => match folder.trim() {
                "" => lit(home),
                _ => format!("{} & {f}", lit(&format!("{home}\\"))),
            },
            _ => f,
        }
    }

    fn block(&mut self, steps: &[Step], cx: &Ctx) {
        self.w.indent += 1;
        self.steps(steps, cx);
        self.w.indent -= 1;
    }

    fn steps(&mut self, steps: &[Step], cx: &Ctx) {
        let outer = self.trace.clone();
        for (i, s) in steps.iter().enumerate().filter(|(_, s)| s.enabled) {
            if let Some(o) = &outer {
                self.w.line(format!("EX_At = \"{o}{}\"", i + 1));
                self.trace = Some(format!("{o}{} > ", i + 1));
            }
            self.step(&s.action, cx);
        }
        self.trace = outer;
    }

    fn step(&mut self, a: &Action, cx: &Ctx) {
        let title = lit(&self.title);
        match a {
            Action::SetValue { target, value } => {
                let (r, v) = (self.data(target, cx), self.value(value, cx));
                let v = if needs_safe(value, &self.cell_vars) { format!("EX_Safe({v})") } else { v };
                self.w.line(format!("{r}.Value = {v}"));
            }
            Action::SetFormula { target, formula, title, number_format } => {
                let end = |name: String, range: String| {
                    let on = if name.is_empty() { target.sheet.clone() } else { SheetRef::Named(name) };
                    format!("EX_End({}, \"{range}\")", self.sheet(&on, cx))
                };
                let (r, f) = (self.data(target, cx), formula_expr(&Vba, cx, formula, end));
                let by = |r: String| by_formula(r, "EX_", target, formula);
                let shown = if number_format.trim().is_empty() { String::new() } else { format!(", {}", lit(number_format.trim())) };
                self.w.line(if title.is_empty() {
                    format!("EX_Formula {}, {f}{shown}", by(r))
                } else {
                    format!("EX_Column {}, {}, {}, {f}{shown}", by(self.range(target, cx)), by(r), text_expr(&Vba, cx, title))
                });
            }
            Action::Clear { target, what } => {
                let m = match what {
                    ClearWhat::Contents => "ClearContents",
                    ClearWhat::Formats => "ClearFormats",
                    ClearWhat::All => "Clear",
                };
                let r = self.range(target, cx);
                self.w.line(format!("{r}.{m}"));
            }
            Action::Copy { from, to, mode } => {
                let src = self.range(from, cx);
                let dst = self.range_on(&self.dest_sheet(&to.sheet, cx), &to.range, cx);
                match mode {
                    CopyMode::All => self.w.line(format!("{src}.Copy Destination:={dst}")),
                    CopyMode::Values => self.w.line(format!("EX_Values {src}, {dst}")),
                    CopyMode::Formats => self.w.line(format!("EX_Formats {src}, {dst}")),
                }
            }
            Action::Replace { target, find, with, whole_cell, match_case } => {
                let r = self.range(target, cx);
                let (f, t) = (text_expr(&Vba, cx, find), text_expr(&Vba, cx, with));
                self.w.line(format!("EX_Replace {r}, {f}, {t}, {}, {}", bool_(*whole_cell), bool_(*match_case)));
            }
            Action::TextTransform { target, op } => {
                let r = self.range(target, cx);
                self.w.line(match op {
                    TextOp::Trim => format!("EX_TextTransform {r}, \"trim\""),
                    TextOp::Upper => format!("EX_TextTransform {r}, \"upper\""),
                    TextOp::Lower => format!("EX_TextTransform {r}, \"lower\""),
                    TextOp::ToNumber => format!("EX_ToNumbers {r}"),
                    TextOp::ToDate => format!("EX_ToDates {r}"),
                });
            }
            Action::Format { target, format } => self.format(target, format, cx),
            Action::AutoFit { target } => {
                let r = self.range(target, cx);
                // 중간 행부터 끝까지면 그 위에 적힌 긴 글자(표 이름 따위)에 맞춰 넓어지지 않게 범위 안에서만 잰다.
                let below = crate::addr::parse_range(&target.range).is_some_and(|s| s.row1 > 1 && s.row2.is_none());
                self.w.line(format!("{r}.{}.AutoFit", if below { "Columns" } else { "EntireColumn" }));
            }
            Action::Highlight { target, column, op, value, fill } => {
                let r = self.data(target, cx);
                let (cell, v) = (highlight_cell(target, column), text_expr(&Vba, cx, value));
                self.w.line(format!("EX_Highlight {r}, \"{cell}\", \"{}\", {v}, {}", op.code(), rgb(*fill)));
            }
            Action::Sort { target, column, ascending, header } => {
                let r = self.data(target, cx);
                self.w.line(format!("EX_Sort {r}, Array({}), {}, {}", rel_cols(target, column), bool_(*ascending), bool_(*header)));
            }
            Action::RemoveDuplicates { target, columns, header } => {
                let r = self.data(target, cx);
                self.w.line(format!("EX_RemoveDuplicates {r}, Array({}), {}", rel_cols(target, columns), bool_(*header)));
            }
            Action::DeleteEmptyRows { target } => {
                let r = self.range(target, cx);
                self.w.line(format!("EX_DeleteEmptyRows {r}"));
            }
            Action::FillBlanks { target, unmerge } => {
                let r = self.data(target, cx);
                self.w.line(format!("EX_FillBlanks {r}, {}", bool_(*unmerge)));
            }
            Action::MatchRows { source, column, op, value, what, dest, append, count } => {
                let r = self.data(source, cx);
                let v = text_expr(&Vba, cx, value);
                let args = format!("{r}, {}, \"{}\", {v}", rel_col(source, column), op.code());
                let to = if *what == RowsDo::Delete { lit("") } else { text_expr(&Vba, cx, dest) };
                let flags = format!("{}, {}", bool_(*append), bool_(*what != RowsDo::Copy));
                self.call(count, &format!("EX_MatchRows(wb, {args}, {to}, {flags})"));
            }
            Action::Filter { target, column, op, value } => {
                let r = self.range(target, cx);
                let v = text_expr(&Vba, cx, value);
                self.w.line(format!("EX_Filter {r}, {}, \"{}\", {v}", rel_col(target, column), op.code()));
            }
            Action::GroupSummary { source, key, value, func, header, dest, months, year } => {
                let s = self.data(source, cx);
                let d = self.range_on(&self.dest_sheet(&dest.sheet, cx), &dest.range, cx);
                let args = format!("{}, {}, \"{}\", {}, {d}", rel_col(source, key), rel_col(source, value), func.code(), bool_(*header));
                self.w.line(match months.trim() {
                    "" => format!("EX_GroupSummary {s}, {args}"),
                    day => format!("EX_MonthSummary {s}, {args}, {}, {}", rel_col(source, day), text_expr(&Vba, cx, year)),
                });
            }
            Action::TotalRow { target, columns, header } => {
                let r = self.data(target, cx);
                self.w.line(format!("EX_TotalRow {r}, Array({}), {}", rel_cols(target, columns), bool_(*header)));
            }
            Action::Chart { source, kind, title, at } => {
                let k = match kind {
                    ChartKind::Column => "xlColumnClustered",
                    ChartKind::Bar => "xlBarClustered",
                    ChartKind::Line => "xlLineMarkers",
                    ChartKind::Pie => "xlPie",
                };
                let sheet = self.sheet(&source.sheet, cx);
                let (r, at) = (self.data(source, cx), self.range_on(&sheet, at, cx));
                let t = text_expr(&Vba, cx, title);
                self.w.line(format!("EX_Chart {r}, {at}, {k}, {t}"));
            }
            Action::AddSheet { name, if_exists } => {
                let n = text_expr(&Vba, cx, name);
                self.w.line(format!("Call EX_AddSheet(wb, {n}, \"{}\")", if_exists.code()));
            }
            Action::CopySheet { from, name } => {
                let (s, n) = (self.sheet(from, cx), text_expr(&Vba, cx, name));
                self.w.line(format!("EX_CopySheet wb, {s}, {n}"));
            }
            Action::RenameSheet { sheet, name } => {
                let (s, n) = (self.sheet(sheet, cx), text_expr(&Vba, cx, name));
                self.w.line(format!("{s}.Name = {n}"));
            }
            Action::DeleteSheet { name } => {
                let n = text_expr(&Vba, cx, name);
                self.w.line(format!("EX_DeleteSheet wb, {n}"));
            }
            Action::ActivateSheet { sheet } => {
                if let SheetRef::Named(_) = sheet {
                    let s = self.sheet(sheet, cx);
                    self.w.line(format!("Set {} = {s}", cx.ws));
                }
                self.w.line(format!("{}.Activate", cx.ws));
            }
            Action::MergeSheets { dest, header, start_row, exclude } => {
                let n = text_expr(&Vba, cx, dest);
                let skip: Vec<String> = split_names(exclude).iter().map(|n| text_expr(&Vba, cx, n)).collect();
                self.w.line(format!("EX_MergeSheets wb, {n}, {}, {start_row}, Array({})", bool_(*header), wrapped(&skip, ", ")));
            }
            Action::SplitByColumn { source, column, prefix } => {
                let (r, p) = (self.data(source, cx), text_expr(&Vba, cx, prefix));
                self.w.line(format!("EX_SplitByColumn wb, {r}, {}, {p}", rel_col(source, column)));
            }
            Action::RowsCols { sheet, op, axis, at, count } => {
                let s = self.sheet(sheet, cx);
                let m = if *op == InsDel::Insert { "Insert" } else { "Delete" };
                let line = match axis {
                    RowOrCol::Row => {
                        let at = match at.trim().parse::<u32>() {
                            Ok(n) => n.to_string(),
                            Err(_) => format!("CLng({})", text_expr(&Vba, cx, at)),
                        };
                        format!("{s}.Rows({at}).Resize({count}).{m}")
                    }
                    RowOrCol::Col => {
                        format!("{s}.Columns({}).Resize(, {count}).{m}", text_expr(&Vba, cx, &at.trim().to_uppercase()))
                    }
                };
                self.w.line(line);
            }
            Action::ForEachRow { sheet, start_row, key_column, bottom_up, body } => {
                let sh = self.dim("sh", "Worksheet");
                let r = self.dim("r", "Long");
                let last = self.dim("last", "Long");
                let s = self.sheet(sheet, cx);
                self.w.line(format!("Set {sh} = {s}"));
                self.w.line(format!("{last} = EX_LastRow({sh}, \"{}\", {start_row})", key_column.trim().to_uppercase()));
                if *bottom_up {
                    self.w.line(format!("For {r} = {last} To {start_row} Step -1"));
                } else {
                    self.w.line(format!("For {r} = {start_row} To {last}"));
                }
                self.block(body, &Ctx { ws: cx.ws.clone(), row: Some((sh, r.clone())) });
                self.w.line(format!("Next {r}"));
            }
            Action::ForEachSheet { exclude, body } => {
                let sh = self.dim("sh", "Worksheet");
                let ws = self.dim("ws", "Worksheet");
                self.w.line(format!("For Each {sh} In wb.Worksheets"));
                self.w.indent += 1;
                let names = split_names(exclude);
                if !names.is_empty() {
                    let conds: Vec<String> = names
                        .iter()
                        .map(|n| format!("StrComp({sh}.Name, {}, vbTextCompare) <> 0", text_expr(&Vba, cx, n)))
                        .collect();
                    self.w.line(format!("If {} Then", wrapped(&conds, " And ")));
                    self.w.indent += 1;
                }
                self.w.line(format!("Set {ws} = EX_Use({sh})"));
                self.steps(body, &Ctx { ws, row: None });
                if !names.is_empty() {
                    self.w.indent -= 1;
                    self.w.line("End If");
                }
                self.w.indent -= 1;
                self.w.line(format!("Next {sh}"));
            }
            Action::Repeat { count, var, body } => {
                let i = self.dim("i", "Long");
                let n = self.number(count, cx);
                self.w.line(format!("For {i} = 1 To {n}"));
                if !var.trim().is_empty() {
                    self.w.line(format!("    {} = {i}", var_ident(var)));
                }
                self.block(body, cx);
                self.w.line(format!("Next {i}"));
            }
            Action::If { cond, then, otherwise } => {
                let l = self.value(&cond.left, cx);
                let r = if cond.op.needs_right() { self.value(&cond.right, cx) } else { "\"\"".into() };
                self.w.line(format!("If EX_Test({l}, \"{}\", {r}) Then", cond.op.code()));
                self.block(then, cx);
                if !otherwise.is_empty() {
                    self.w.line("Else");
                    if let Some(t) = &mut self.trace {
                        t.push_str("otherwise ");
                    }
                    self.block(otherwise, cx);
                }
                self.w.line("End If");
            }
            Action::Stop => self.w.line("GoTo EX_Exit"),
            Action::SetVar { name, value } => {
                let v = self.value(value, cx);
                self.w.line(format!("{} = {v}", var_ident(name)));
            }
            Action::Calc { name, a, op, b } => {
                let e = if *op == MathOp::Join {
                    format!("EX_Text({}) & EX_Text({})", self.value(a, cx), self.value(b, cx))
                } else {
                    let s = match op {
                        MathOp::Add => "+",
                        MathOp::Sub => "-",
                        MathOp::Mul => "*",
                        _ => "/",
                    };
                    format!("{} {s} {}", self.number(a, cx), self.number(b, cx))
                };
                self.w.line(format!("{} = {e}", var_ident(name)));
            }
            Action::RangeStat { name, func, target } => {
                let r = self.data(target, cx);
                self.w.line(format!("{} = EX_Stat({r}, \"{}\")", var_ident(name), func.code()));
            }
            Action::Message { text } => {
                let t = text_expr(&Vba, cx, text);
                self.w.line(format!("MsgBox {t}, vbInformation, {title}"));
            }
            Action::Ask { name, prompt, default } => {
                let ans = self.dim("ans", "String");
                let (p, d) = (text_expr(&Vba, cx, prompt), text_expr(&Vba, cx, default));
                self.w.line(format!("{ans} = InputBox({p}, {title}, {d})"));
                self.w.line(format!("If StrPtr({ans}) = 0 Then GoTo EX_Exit"));
                self.w.line(format!("{} = {ans}", var_ident(name)));
            }
            Action::Confirm { text } => {
                let t = text_expr(&Vba, cx, text);
                self.w.line(format!("If MsgBox({t}, vbYesNo + vbQuestion, {title}) <> vbYes Then GoTo EX_Exit"));
            }
            Action::MergeFiles { folder, dest, header, all_sheets, name_column, count, start_row } => {
                let (f, d) = (self.input_folder(folder, cx), text_expr(&Vba, cx, dest));
                let flags = [header, all_sheets, name_column].map(|b| bool_(*b)).join(", ");
                self.call(count, &format!("EX_MergeFiles(wb, {f}, {d}, {flags}, {start_row})"));
            }
            Action::SaveSheet { sheet, .. } | Action::ExportPdf { sheet, .. } => {
                let (name, ext) = a.made_file().unwrap_or_default();
                let (s, n) = (self.sheet(sheet, cx), text_expr(&Vba, cx, name));
                self.w.line(match a {
                    Action::ExportPdf { landscape, .. } => format!("EX_ExportPdf wb, {s}, {n}, {}", bool_(*landscape)),
                    _ => format!("EX_SaveSheet wb, {s}, {n}, \"{ext}\""),
                });
            }
            Action::Note { text } => {
                for l in text.lines() {
                    self.w.line(vba_comment(l));
                }
            }
            Action::Custom { vba, .. } => {
                for l in vba.lines() {
                    self.w.line(l);
                }
            }
        }
    }

    fn format(&mut self, t: &Target, f: &Format, cx: &Ctx) {
        let mut lines = vec![];
        if let Some(b) = f.bold {
            lines.push(format!(".Font.Bold = {}", bool_(b)));
        }
        if let Some(b) = f.italic {
            lines.push(format!(".Font.Italic = {}", bool_(b)));
        }
        if let Some(s) = f.font_size {
            lines.push(format!(".Font.Size = {s}"));
        }
        if let Some(c) = f.font_color {
            lines.push(format!(".Font.Color = {}", rgb(c)));
        }
        if let Some(c) = f.fill {
            lines.push(format!(".Interior.Color = {}", rgb(c)));
        }
        match f.align {
            Align::Keep => {}
            Align::Left => lines.push(".HorizontalAlignment = xlLeft".into()),
            Align::Center => lines.push(".HorizontalAlignment = xlCenter".into()),
            Align::Right => lines.push(".HorizontalAlignment = xlRight".into()),
        }
        if !f.number_format.is_empty() {
            lines.push(format!(".NumberFormat = {}", lit(&f.number_format)));
        }
        if f.border {
            lines.push(".Borders.LineStyle = xlContinuous".into());
        }
        if lines.is_empty() {
            return;
        }
        let r = self.range(t, cx);
        self.w.line(format!("With {r}"));
        for l in lines {
            self.w.line(format!("    {l}"));
        }
        self.w.line("End With");
    }
}

fn num(s: &str) -> String {
    let t = s.trim().replace(',', "");
    // 큰 정수 리터럴은 VBA에서 자료형 표시가 필요하므로 CDbl로 감싼다.
    match number(&t) {
        Some(v) if v.abs() <= 30000.0 => t.trim_start_matches('+').to_string(),
        Some(_) => format!("CDbl(\"{t}\")"),
        None => "0".into(),
    }
}

/// `sep`로 잇되, 한 줄의 길이 제한을 넘기 전에 줄을 바꾼다. `sep`는 빈칸으로 끝나야 한다.
fn wrapped(items: &[String], sep: &str) -> String {
    let (mut out, mut width) = (String::new(), 0);
    for (i, x) in items.iter().enumerate() {
        if i > 0 {
            out += sep;
            if width > 600 {
                out += "_\n    ";
                width = 0;
            }
        }
        out += x;
        width += x.chars().count() + sep.len();
    }
    out
}

/// (이름, 코드). 본문에서 쓰인 것만 결과에 들어간다.
pub(crate) const HELPERS: &[(&str, &str)] = &[
    (
        "EX_Sheet",
        r######"
' 이름으로 시트를 찾는다. 없으면 알기 쉬운 오류를 낸다.
Private Function EX_Sheet(ByVal wb As Workbook, ByVal sheetName As String) As Worksheet
    Set EX_Sheet = EX_Use(EX_FindSheet(wb, sheetName))
    If EX_Sheet Is Nothing Then Err.Raise vbObjectError + 1, , "'" & sheetName & "' 시트를 찾을 수 없습니다."
End Function
"######,
    ),
    (
        "EX_Use",
        r######"
' 시트를 처음 쓸 때 필터로 숨은 행을 모두 보이게 한다. 숨은 행에는 값이 들어가지 않고 정렬·복사에서도 빠지기 때문이다.
' 매크로를 시작할 때는 isStart를 True로 한다. 매크로가 건 필터는 그대로 둔다.
Private Function EX_Use(ByVal sh As Object, Optional ByVal isStart As Boolean = False) As Worksheet
    Static used As String
    If isStart Then used = "/"
    If sh Is Nothing Then Exit Function
    If Not TypeOf sh Is Worksheet Then
        Err.Raise vbObjectError + 5, , "지금 열린 '" & sh.Name & "'은(는) 차트 시트입니다. 데이터가 있는 시트를 연 뒤 다시 실행하세요."
    End If
    Set EX_Use = sh
    If InStr(1, used, "/" & sh.Name & "/", vbTextCompare) = 0 Then
        used = used & sh.Name & "/"
        EX_ShowAll sh
    End If
End Function
"######,
    ),
    (
        "EX_ShowAll",
        r######"
' 필터 조건만 지운다. 필터 단추는 그대로 둔다.
Private Sub EX_ShowAll(ByVal ws As Worksheet)
    Dim lo As ListObject
    If Not EX_Filtered(ws) Then Exit Sub
    On Error GoTo Locked
    If ws.AutoFilterMode Then
        If ws.AutoFilter.FilterMode Then ws.AutoFilter.ShowAllData
    End If
    For Each lo In ws.ListObjects
        If lo.ShowAutoFilter Then
            If lo.AutoFilter.FilterMode Then lo.AutoFilter.ShowAllData
        End If
    Next lo
    If ws.FilterMode Then ws.ShowAllData
    Exit Sub
Locked:
    Err.Raise vbObjectError + 6, , "'" & ws.Name & "' 시트에 필터가 걸려 있는데 풀 수 없습니다. 필터를 직접 지운 뒤 다시 실행하세요."
End Sub
"######,
    ),
    (
        "EX_Filtered",
        r######"
' 필터로 숨은 행이 있는가?
Private Function EX_Filtered(ByVal ws As Worksheet) As Boolean
    Dim lo As ListObject
    EX_Filtered = ws.FilterMode
    For Each lo In ws.ListObjects
        If lo.ShowAutoFilter Then EX_Filtered = EX_Filtered Or lo.AutoFilter.FilterMode
    Next lo
End Function
"######,
    ),
    (
        "EX_Reason",
        r######"
' 실패한 까닭을 알기 쉽게 적는다. Excel의 오류는 시트 보호 때문일 때가 많아 보호된 시트도 알려 준다.
Private Function EX_Reason(ByVal wb As Workbook, ByVal errNumber As Long, ByVal errText As String) As String
    Dim sh As Object, names As String
    EX_Reason = "매크로를 끝내지 못했습니다." & vbLf & errText
    If errNumber <> 1004 Or wb Is Nothing Then Exit Function
    If InStr(errText, "병합") > 0 Then
        EX_Reason = EX_Reason & vbLf & "병합된 셀이 있습니다. '빈칸을 위 값으로 채우기' 블록으로 병합을 먼저 풀어 보세요."
    End If
    If InStr(errText, "배열의 일부") > 0 Then
        EX_Reason = EX_Reason & vbLf & "수식 하나로 여러 칸을 채운 표(=FILTER, =UNIQUE 등)는 정렬하거나 행을 지울 수 없습니다. 수식이 가져오는 원본을 바꾸거나, 다른 시트에 값만 복사해 쓰세요."
    End If
    For Each sh In wb.Sheets
        If sh.ProtectContents Then names = names & ", " & sh.Name
    Next sh
    If Len(names) > 0 Then
        EX_Reason = EX_Reason & vbLf & "보호된 시트: " & Mid$(names, 3) & vbLf & "[검토] 탭에서 시트 보호를 해제한 뒤 다시 실행해 보세요."
    End If
End Function
"######,
    ),
    (
        "EX_FindSheet",
        r######"
Private Function EX_FindSheet(ByVal wb As Workbook, ByVal sheetName As String) As Worksheet
    Dim sh As Worksheet
    For Each sh In wb.Worksheets
        If StrComp(sh.Name, sheetName, vbTextCompare) = 0 Then
            Set EX_FindSheet = sh
            Exit Function
        End If
    Next sh
End Function
"######,
    ),
    (
        "EX_AddSheet",
        r######"
' 시트를 추가한다. 이미 있으면 mode에 따라 그대로 쓰거나(keep) 비우거나(clear) 멈춘다(error).
Private Function EX_AddSheet(ByVal wb As Workbook, ByVal sheetName As String, ByVal mode As String) As Worksheet
    Dim sh As Worksheet
    Set sh = EX_FindSheet(wb, sheetName)
    If sh Is Nothing Then
        Set sh = wb.Worksheets.Add(After:=wb.Sheets(wb.Sheets.Count))
        sh.Name = sheetName
    ElseIf mode = "clear" Then
        sh.Cells.Clear
    ElseIf mode = "error" Then
        Err.Raise vbObjectError + 2, , "'" & sheetName & "' 시트가 이미 있습니다."
    End If
    Set EX_AddSheet = EX_Use(sh)
End Function
"######,
    ),
    (
        "EX_CopySheet",
        r######"
' 숨긴 양식 시트를 복사해도 새 시트는 보인다. (맨 뒤 시트가 숨겨져 있으면 복사본이 그 앞에 생기므로 순서로 찾지 않는다)
Private Sub EX_CopySheet(ByVal wb As Workbook, ByVal src As Worksheet, ByVal newName As String)
    Dim shown As Long
    If Not EX_FindSheet(wb, newName) Is Nothing Then
        Err.Raise vbObjectError + 2, , "'" & newName & "' 시트가 이미 있습니다."
    End If
    shown = src.Visible
    If shown <> xlSheetVisible Then src.Visible = xlSheetVisible
    src.Copy After:=wb.Sheets(wb.Sheets.Count)
    ActiveSheet.Name = newName
    If shown <> xlSheetVisible Then src.Visible = shown
End Sub
"######,
    ),
    (
        "EX_DeleteSheet",
        r######"
Private Sub EX_DeleteSheet(ByVal wb As Workbook, ByVal sheetName As String)
    Dim sh As Worksheet
    Set sh = EX_FindSheet(wb, sheetName)
    If sh Is Nothing Then Exit Sub
    Application.DisplayAlerts = False
    sh.Delete
    Application.DisplayAlerts = True
End Sub
"######,
    ),
    (
        "EX_LastUsed",
        r######"
' 데이터가 있는 마지막 행(byRow=True) 또는 열 번호. 빈 시트는 1.
Private Function EX_LastUsed(ByVal ws As Worksheet, ByVal byRow As Boolean) As Long
    EX_LastUsed = EX_Last(ws.Cells, byRow)
    If EX_LastUsed = 0 Then EX_LastUsed = 1
End Function
"######,
    ),
    (
        "EX_LastRow",
        r######"
' col열에서 top행부터 데이터가 있는 마지막 행. 맨 아래의 합계 줄은 뺀다. 없으면 0.
Private Function EX_LastRow(ByVal ws As Worksheet, ByVal col As String, ByVal top As Long) As Long
    Dim tbl As Range, key As Range
    Set tbl = EX_Table(ws.Cells(top, col))
    Set key = Intersect(tbl, ws.Columns(col))
    If Not key Is Nothing Then EX_LastRow = EX_Last(key, True)
    If EX_LastRow < top Then EX_LastRow = 0: Exit Function
    EX_LastRow = EX_DataRow(tbl.Resize(EX_LastRow - top + 1))
    Do While EX_LastRow >= top
        If Len(ws.Cells(EX_LastRow, col).Formula) > 0 Then Exit Do
        If Application.WorksheetFunction.CountBlank(ws.Cells(EX_LastRow, col)) = 0 Then Exit Do ' 수식의 결과가 흘러넘친 칸
        EX_LastRow = EX_LastRow - 1
    Loop
End Function
"######,
    ),
    (
        "EX_End",
        r######"
' "A2:D"처럼 끝 행이 없는 범위의 마지막 데이터 행. 맨 아래의 합계 줄은 뺀다.
Private Function EX_End(ByVal ws As Worksheet, ByVal addr As String) As Long
    With EX_Data(ws, addr)
        EX_End = .Row + .Rows.Count - 1
    End With
End Function
"######,
    ),
    (
        "EX_DataRow",
        r######"
' 표의 마지막 데이터 행. 맨 아래의 합계 줄과 그 위의 빈 행은 뺀다.
Private Function EX_DataRow(ByVal tbl As Range) As Long
    Dim i As Long
    i = tbl.Rows.Count
    EX_DataRow = tbl.Row + i - 1
    If Len(EX_TotalName(tbl.Rows(i))) = 0 Then Exit Function
    Do While i > 0
        If Len(EX_TotalName(tbl.Rows(i))) = 0 Then If Application.WorksheetFunction.CountA(tbl.Rows(i)) > 0 Then Exit Do
        i = i - 1
    Loop
    EX_DataRow = tbl.Row + i - 1
End Function
"######,
    ),
    (
        "EX_Table",
        r######"
' rng이 든 표를 rng의 첫 행부터 마지막 행까지 돌려준다. 시트에 표가 하나면 모든 열이고, 빈 열을 사이에 두고 길이가 다른 표가 나란히 있으면 rng의 열이 든 표만이다.
' rng의 열이 비었으면 왼쪽의 가까운 표를 따른다. 표가 아닌 덩어리(EX_TableRows)와 길이가 비슷한 덩어리(EX_Apart)는 빈 열로 나눠 꾸민 한 표로 본다.
Private Function EX_Table(ByVal rng As Range) As Range
    Dim all As Range, mine As Range, used() As Boolean, lo() As Long, hi() As Long
    Dim width As Long, n As Long, k As Long, c As Long, last As Long, a As Long, b As Long
    width = EX_LastUsed(rng.Worksheet, False)
    last = EX_LastUsed(rng.Worksheet, True)
    If last < rng.Row Then last = rng.Row
    Set all = rng.Worksheet.Cells(rng.Row, 1).Resize(last - rng.Row + 1, width)
    Set EX_Table = all
    ReDim used(0 To width): ReDim lo(1 To width): ReDim hi(1 To width)
    For c = 1 To width
        used(c) = Application.WorksheetFunction.CountA(all.Columns(c)) > 0
        ' 제목만 있고 비어 있는 열에서 끊기지 않게 바로 윗줄도 본다.
        If Not used(c) And rng.Row > 1 Then used(c) = Not IsEmpty(all.Cells(0, c).Value2)
    Next c
    a = rng.Column
    b = Application.WorksheetFunction.Min(width, a + rng.Columns.Count - 1)
    For c = a To b
        If used(c) Then k = c
    Next c
    For c = a To k ' rng에 든 열은 모두 한 표다.
        used(c) = True
    Next c
    k = 1
    For c = 1 To width
        If used(c) And Not used(c - 1) Then n = n + 1: lo(n) = c: If c <= a Then k = n
        If used(c) Then hi(n) = c
    Next c
    If n < 2 Then Exit Function
    Set mine = all.Columns(lo(k)).Resize(, hi(k) - lo(k) + 1)
    For a = k To 2 Step -1
        If EX_Apart(mine, all.Columns(lo(a - 1)).Resize(, hi(a - 1) - lo(a - 1) + 1)) Then Exit For
    Next a
    For b = k To n - 1
        If EX_Apart(mine, all.Columns(lo(b + 1)).Resize(, hi(b + 1) - lo(b + 1) + 1)) Then Exit For
    Next b
    If a = 1 And b = n Then Exit Function
    Set EX_Table = all.Columns(lo(a)).Resize(, hi(b) - lo(a) + 1)
    Set EX_Table = EX_Table.Resize(EX_Last(EX_Table, True) - rng.Row + 1)
End Function
"######,
    ),
    (
        "EX_Apart",
        r######"
' 나란한 두 덩어리가 서로 다른 표인가? 하나가 Ctrl+T로 만든 표이거나, 둘 다 표이고 합계 줄을 넣고 세든 빼고 세든 길이가 두 행 이상, 10% 넘게 달라야 한다.
Private Function EX_Apart(ByVal p As Range, ByVal q As Range) As Boolean
    Dim lo As ListObject, totals As Variant, m As Long, n As Long
    EX_Apart = True
    For Each lo In p.Worksheet.ListObjects
        If Not Intersect(lo.Range, Union(p.Rows(1), q.Rows(1))) Is Nothing Then Exit Function
    Next lo
    EX_Apart = False
    For Each totals In Array(True, False)
        m = EX_TableRows(p, totals)
        n = EX_TableRows(q, totals)
        If m = 0 Or n = 0 Or Abs(m - n) < 2 Or Abs(m - n) * 10 <= IIf(m > n, m, n) Then Exit Function
    Next totals
    EX_Apart = True
End Function
"######,
    ),
    (
        "EX_TableRows",
        r######"
' 이어진 열들이 표면 행 수, 아니면 0. 두 열 이상이고 절반이 넘는 행에 값이 있어야 표다. totals가 False면 맨 아래의 합계 줄은 빼고 센다.
Private Function EX_TableRows(ByVal part As Range, ByVal totals As Boolean) As Long
    Dim c As Range, first As Long, last As Long, most As Long
    If part.Columns.Count < 2 Then Exit Function
    last = EX_Last(part, True) - part.Row + 1
    If last < 1 Then Exit Function
    With Application.WorksheetFunction
        first = 1
        Do While .CountA(part.Rows(first)) = 0
            first = first + 1
        Loop
        For Each c In part.Columns
            most = .Max(most, .CountA(c))
        Next c
    End With
    If most * 2 <= last - first Then Exit Function
    If Not totals Then last = EX_DataRow(part.Resize(last)) - part.Row + 1
    EX_TableRows = last
End Function
"######,
    ),
    (
        "EX_Line",
        r######"
' row행부터 n행. whole이 아니면 이 표의 칸만이다. 옆에 있는 다른 표의 행을 함께 지우거나 밀지 않으려면 EX_Beside보다 아래에서만 행 전체를 쓴다.
Private Function EX_Line(ByVal tbl As Range, ByVal row As Long, ByVal n As Long, ByVal whole As Boolean) As Range
    Set EX_Line = tbl.Worksheet.Rows(row).Resize(n)
    If Not whole Then Set EX_Line = Intersect(EX_Line, tbl.EntireColumn)
End Function
"######,
    ),
    (
        "EX_Beside",
        r######"
' 표의 왼쪽과 오른쪽 열에 값이 있는 마지막 행. 없으면 0
Private Function EX_Beside(ByVal tbl As Range) As Long
    Dim ws As Worksheet, c As Long, last As Long, right As Long
    Set ws = tbl.Worksheet
    c = tbl.Column + tbl.Columns.Count
    last = EX_LastUsed(ws, False)
    If tbl.Column > 1 Then EX_Beside = EX_Last(ws.Range(ws.Columns(1), ws.Columns(tbl.Column - 1)), True)
    If last >= c Then right = EX_Last(ws.Range(ws.Columns(c), ws.Columns(last)), True)
    If right > EX_Beside Then EX_Beside = right
End Function
"######,
    ),
    (
        "EX_TotalName",
        r######"
' 표의 한 행이 합계 줄이면 그 종류(합계, 소계, 평균 따위)를 돌려준다. '7월 합계'처럼 앞에 다른 말이 붙었으면 '~합계'다.
' 첫 칸에 그런 이름이 있거나, 뒤의 칸에 '합계' 따위만 적혀 있고 숫자도 든 행이다. 표(Ctrl+T)의 요약 행은 이름과 상관없이 합계 줄이다.
Private Function EX_TotalName(ByVal line As Range) As String
    Dim lo As ListObject, data As Variant, c As Long, t As String, found As String, later As Boolean, isNumber As Boolean, filled As Boolean, gap As Boolean
    For Each lo In line.Worksheet.ListObjects
        If lo.ShowTotals Then If Not Intersect(lo.TotalsRowRange, line) Is Nothing Then EX_TotalName = "합계": Exit Function
    Next lo
    data = line.Resize(, line.Columns.Count + 1).Value2
    For c = 1 To UBound(data, 2)
        t = ""
        If VarType(data(1, c)) = vbDouble Then filled = later: isNumber = True: later = True
        If VarType(data(1, c)) = vbString Then t = Trim$(data(1, c))
        If Len(t) > 0 Then
            If Left$(found, 1) = "?" Then Exit Function ' '회의 요약'처럼 다른 글자도 있는 행은 합계 줄이 아니다.
            ' 숫자가 든 행에서 빈칸을 두고 떨어져 있는 '합계'는 표 옆에 따로 적은 것이다.
            If Len(found) = 0 And Not (filled And gap) Then found = EX_TotalWord(t, later)
            If Len(found) > 0 And Not later And Left$(found, 1) <> "?" Then EX_TotalName = found: Exit Function
            later = True
        End If
        gap = Len(t) = 0 And (VarType(data(1, c)) = vbEmpty Or VarType(data(1, c)) = vbString)
    Next c
    If isNumber Then EX_TotalName = Replace(found, "?", "~")
End Function
"######,
    ),
    (
        "EX_TotalWord",
        r######"
' 합계 줄의 이름이면 그 종류를 돌려준다. '합계(원)'은 '합계', '7월 합계'는 '~합계', 분명하지 않은 '수입 계'와 '부산 요약'은 '?계'와 '?소계'다.
' exact면 '합계'처럼 그 말만 적은 것만 본다.
Private Function EX_TotalWord(ByVal s As String, ByVal exact As Boolean) As String
    Dim t As String, word As Variant, tail As Variant
    If Len(s) > 60 Then Exit Function
    For Each word In Array(vbCr, vbLf, vbTab, ChrW(160), ChrW(12288))
        s = Replace(s, word, " ")
    Next word
    s = LCase$(Application.WorksheetFunction.Trim(Replace(Replace(s, ":", ""), ChrW(65306), "")))
    If Not exact And s Like "*(*)" Then s = RTrim$(Left$(s, InStrRev(s, "(") - 1))
    t = Replace(s, " ", "")
    If Len(t) = 0 Or Len(t) > 20 Then Exit Function
    If exact Then
        If InStr("/합계/총계/총합계/소계/계/누계/total/subtotal/grandtotal/", "/" & t & "/") > 0 Then EX_TotalWord = t
        Exit Function
    End If
    If " " & s Like "* [산수염불탄질규효요원비]소계" Then Exit Function ' 산소계, 염소계 따위는 물질의 이름이다.
    For Each word In Array("총합계", "합계", "총계", "소계", "누계", "평균", "grandtotal", "subtotal", "total", "average")
        For Each tail In Array("", "금액", "액")
            If t Like "*" & word & tail Then EX_TotalWord = IIf(t = word & tail, "", "~") & word: Exit Function
        Next tail
    Next word
    If InStr("/계/총액/총금액/최댓값/최솟값/최대값/최소값/", "/" & t & "/") > 0 Then EX_TotalWord = t: Exit Function
    ' '회 계'처럼 띄어 쓴 낱말은 합계가 아니다. '요약'은 Excel의 부분합이 적는다.
    If s Like "*[! ][! ] 계" Then EX_TotalWord = "?계"
    If s Like "*? 요약" Then EX_TotalWord = "?소계"
End Function
"######,
    ),
    (
        "EX_Last",
        r######"
' 범위에서 값이 있는 마지막 행 또는 열의 번호. 없으면 0.
Private Function EX_Last(ByVal rng As Range, ByVal byRow As Boolean) As Long
    Dim c As Range, kind As Variant, i As Long, n As Long
    ' 수식 하나의 결과가 흘러넘친 칸은 값으로만, 숨은 칸과 빈 글자를 낸 수식은 수식으로만 찾을 수 있다.
    For Each kind In Array(xlValues, xlFormulas)
        Set c = rng.Find(What:="*", After:=rng.Cells(1, 1), LookIn:=kind, LookAt:=xlPart, _
            SearchOrder:=IIf(byRow, xlByRows, xlByColumns), SearchDirection:=xlPrevious, MatchCase:=False)
        If Not c Is Nothing Then i = IIf(byRow, c.Row, c.Column)
        If i > EX_Last Then EX_Last = i
    Next kind
    If Not EX_Filtered(rng.Worksheet) Then Exit Function
    ' Find는 필터로 숨은 행을 건너뛰므로 그 뒤에 값이 더 있는지 끝에서부터 본다.
    With rng.Worksheet
        n = IIf(byRow, .UsedRange.Row + .UsedRange.Rows.Count, .UsedRange.Column + .UsedRange.Columns.Count) - 1
        For i = n To EX_Last + 1 Step -1
            If byRow Then Set c = Intersect(rng, .Rows(i)) Else Set c = Intersect(rng, .Columns(i))
            If Not c Is Nothing Then
                If Application.WorksheetFunction.CountA(c) > 0 Then EX_Last = i: Exit Function
            End If
        Next i
    End With
End Function
"######,
    ),
    (
        "EX_Range",
        r######"
' "*"는 전체 데이터, "A2:D"처럼 끝 행이 없으면 그 표의 마지막 행까지로 바꾼다. by를 적으면 그 칸이 든 표를 따른다.
Private Function EX_Range(ByVal ws As Worksheet, ByVal addr As String, Optional ByVal by As String) As Range
    If addr = "*" Then
        Set EX_Range = ws.Range(ws.Cells(1, 1), ws.Cells(EX_LastUsed(ws, True), EX_LastUsed(ws, False)))
    ElseIf addr Like "*:*" And Not addr Like "*#" Then
        Set EX_Range = ws.Range(addr & ws.Range(Split(addr, ":")(0)).Row)
        If Len(by) = 0 Then by = EX_Range.Address
        Set EX_Range = EX_Range.Resize(EX_Table(ws.Range(by)).Rows.Count)
    Else
        Set EX_Range = ws.Range(addr)
    End If
End Function
"######,
    ),
    (
        "EX_Data",
        r######"
' EX_Range에서 맨 아래의 합계 줄을 뺀 범위. 합계 줄까지 데이터로 보면 합계가 두 배가 되고 정렬할 때 섞인다. 끝 행을 적은 범위는 그대로 쓴다.
Private Function EX_Data(ByVal ws As Worksheet, ByVal addr As String, Optional ByVal by As String) As Range
    Dim n As Long
    Set EX_Data = EX_Range(ws, addr, by)
    If addr Like "*#" Then Exit Function
    If Len(by) = 0 Then by = EX_Data.Address
    n = EX_DataRow(EX_Table(ws.Range(by))) - EX_Data.Row + 1
    Set EX_Data = EX_Data.Resize(IIf(n < 1, 1, n))
End Function
"######,
    ),
    (
        "EX_Text",
        r######"
' 값을 글자로 바꾼다. 날짜는 yyyy-mm-dd 형식.
Private Function EX_Text(ByVal v As Variant) As String
    If IsError(v) Then
        EX_Text = "#오류"
    ElseIf VarType(v) = vbDate Then
        EX_Text = Format$(v, IIf(CDbl(v) = Int(CDbl(v)), "yyyy-mm-dd", "yyyy-mm-dd hh:nn"))
    ElseIf VarType(v) = vbBoolean Then
        EX_Text = IIf(v, "TRUE", "FALSE")
    Else
        EX_Text = CStr(v)
    End If
End Function
"######,
    ),
    (
        "EX_Format",
        r######"
' 숫자나 날짜를 정한 모양의 글자로 바꾼다. 다른 값은 그대로 둔다. (#,##0  000  0.0%  yyyy년 m월 d일  hh:mm  aaa는 요일)
Private Function EX_Format(ByVal v As Variant, ByVal f As String) As String
    Dim n As Double, d As Date, isDay As Boolean, i As Long, k As Long, ch As String, prev As String, t As String
    EX_Format = EX_Text(v)
    If IsEmpty(v) Then Exit Function
    If Not EX_Serial(v, n) Then Exit Function
    isDay = (VarType(v) = vbDate)
    If VarType(v) = vbString Then isDay = v Like "####-##-##*"
    If isDay = (f Like "*[0#]*") Then Exit Function
    If Not isDay Then
        t = Format$(n, f)
        If Not t Like "*[1-9]*" Then t = Replace(t, "-", "")
        EX_Format = t
        Exit Function
    End If
    d = CDate(n)
    EX_Format = ""
    i = 1
    Do While i <= Len(f)
        ch = Mid$(f, i, 1)
        k = 1
        Do While Mid$(f, i + k, 1) = ch
            k = k + 1
        Loop
        Select Case ch
            Case "y": t = Right$(CStr(Year(d)), k)
            Case "m": t = Format$(IIf(prev = "h", Minute(d), Month(d)), String$(k, "0"))
            Case "d": t = Format$(Day(d), String$(k, "0"))
            Case "h": t = Format$(Hour(d), String$(k, "0"))
            Case "s": t = Format$(Second(d), String$(k, "0"))
            Case "a": t = Mid$("일월화수목금토", Weekday(d), 1) & IIf(k = 4, "요일", "")
            Case Else: t = String$(k, ch)
        End Select
        If ch Like "[a-z]" Then prev = ch
        EX_Format = EX_Format & t
        i = i + k
    Loop
End Function
"######,
    ),
    (
        "EX_Num",
        r######"
' 계산에 쓸 숫자로 바꾼다. 빈 값은 0, 날짜는 그대로 둔다.
Private Function EX_Num(ByVal v As Variant) As Variant
    If IsError(v) Then Err.Raise vbObjectError + 3, , "오류 값이 든 셀은 계산할 수 없습니다."
    If VarType(v) = vbDate Then
        EX_Num = v
    ElseIf Len(Trim$(CStr(v))) = 0 Then
        EX_Num = 0#
    ElseIf IsNumeric(v) Then
        EX_Num = CDbl(v)
    Else
        Err.Raise vbObjectError + 3, , "'" & CStr(v) & "'은(는) 숫자가 아닙니다."
    End If
End Function
"######,
    ),
    (
        "EX_Serial",
        r######"
' 숫자나 날짜로 비교할 수 있으면 True와 함께 그 값을 돌려준다. 15자리가 넘는 번호는 끝자리를 잃으므로 글자로 본다.
Private Function EX_Serial(ByVal v As Variant, ByRef n As Double) As Boolean
    If VarType(v) = vbBoolean Then Exit Function
    If VarType(v) = vbString Then
        If IsNumeric(v) Then
            If Len(v) > 15 And Not v Like "*[!0-9]*" Then Exit Function
            n = CDbl(v): EX_Serial = True
        ElseIf v Like "####-##-##*" And IsDate(v) Then
            n = CDbl(CDate(v)): EX_Serial = True
        End If
    ElseIf IsNumeric(v) Or VarType(v) = vbDate Then
        n = CDbl(v): EX_Serial = True
    End If
End Function
"######,
    ),
    (
        "EX_Test",
        r######"
' 두 값을 비교한다. 양쪽이 숫자/날짜면 크기로, 아니면 대소문자 구분 없이 글자로 비교한다. b가 날짜뿐이면 a의 시각은 보지 않는다.
Private Function EX_Test(ByVal a As Variant, ByVal op As String, ByVal b As Variant) As Boolean
    Dim s As String, t As String, x As Double, y As Double, c As Long, m As Boolean, n As Boolean
    If IsError(a) Or IsError(b) Then Exit Function
    s = EX_Text(a): t = EX_Text(b)
    Select Case op
        Case "empty": EX_Test = (Len(Trim$(s)) = 0): Exit Function
        Case "!empty": EX_Test = (Len(Trim$(s)) > 0): Exit Function
        Case "contains": EX_Test = (InStr(1, s, t, vbTextCompare) > 0): Exit Function
        Case "!contains": EX_Test = (InStr(1, s, t, vbTextCompare) = 0): Exit Function
        Case "starts": EX_Test = (StrComp(Left$(s, Len(t)), t, vbTextCompare) = 0): Exit Function
    End Select
    If (Len(s) = 0) <> (Len(t) = 0) Then
        EX_Test = (op = "<>")
        Exit Function
    End If
    If Len(s) > 0 Then
        If t Like "####-##-##" And s Like "####-##-##[ T]*" Then s = Left$(s, 10): a = s
        m = EX_Serial(a, x): n = EX_Serial(b, y)
        If m And n Then
            If CStr(x) <> CStr(y) Then c = Sgn(x - y) ' 0.1 + 0.2와 0.3은 같다
        ElseIf m <> n And op Like "[<>]*" And op <> "<>" Then
            Exit Function ' 글자는 숫자보다 크지도 작지도 않다
        Else
            c = StrComp(s, t, vbTextCompare)
        End If
    End If
    Select Case op
        Case "=": EX_Test = (c = 0)
        Case "<>": EX_Test = (c <> 0)
        Case ">": EX_Test = (c > 0)
        Case ">=": EX_Test = (c >= 0)
        Case "<": EX_Test = (c < 0)
        Case "<=": EX_Test = (c <= 0)
    End Select
End Function
"######,
    ),
    (
        "EX_Stat",
        r######"
Private Function EX_Stat(ByVal rng As Range, ByVal func As String) As Double
    With Application.WorksheetFunction
        If func = "count" Then
            EX_Stat = .CountA(rng)
        ElseIf .Count(rng) > 0 Then
            Select Case func
                Case "sum": EX_Stat = .Sum(rng)
                Case "average": EX_Stat = .Average(rng)
                Case "max": EX_Stat = .Max(rng)
                Case "min": EX_Stat = .Min(rng)
            End Select
        End If
    End With
End Function
"######,
    ),
    (
        "EX_Safe",
        r######"
' "00123", "50%", "=…" 같은 글자가 숫자·날짜·수식으로 바뀌지 않게 보호한다.
Private Function EX_Safe(ByVal v As Variant) As Variant
    EX_Safe = v
    If VarType(v) <> vbString Then Exit Function
    ' 많은 칸에 쓰므로 가벼운 검사부터 한다.
    If Not v Like "[=+@'#-]*" Then
        If v Like "*#*" Then
            If v Like "*[A-Za-z가-힣]*" Then If Not IsNumeric(v) Then If Not IsDate(v) Then Exit Function
        ElseIf Len(v) < 4 Or Len(v) > 5 Then
            Exit Function
        ElseIf LCase$(v) <> "true" And LCase$(v) <> "false" Then
            Exit Function
        End If
    End If
    EX_Safe = "'" & v
End Function
"######,
    ),
    (
        "EX_Column",
        r######"
' 제목이 있는 새 열을 채운다. 제목을 적고 나면 옆의 다른 표와 이어져 보일 수 있으므로, 범위는 부르기 전에 모두 정해 둔다.
Private Sub EX_Column(ByVal whole As Range, ByVal data As Range, ByVal title As String, ByVal f As String, Optional ByVal numFormat As String)
    EX_Title whole, title
    EX_Formula data, f, numFormat
End Sub
"######,
    ),
    (
        "EX_Formula",
        r######"
' 수식을 넣는다. 텍스트 형식인 칸에서는 수식이 계산되지 않고 글자로 남으므로 먼저 푼다.
Private Sub EX_Formula(ByVal rng As Range, ByVal f As String, Optional ByVal numFormat As String)
    Dim o As Object, c As Range, was As String, over As Boolean
    EX_NotText rng
    On Error GoTo Refused
    rng.Formula = f
    On Error GoTo 0
    ' Microsoft 365에서 Formula로 넣은 =SUM(IF(A2:A9=…))이나 =UNIQUE(…)에는 @가 붙어 첫 값만 셈한다. 그런 수식은 칸에 직접 적은 것처럼 Formula2로 넣는다.
    Set o = rng
    On Error Resume Next ' Excel 2019까지는 Formula2가 없다.
    was = o.Cells(1, 1).Formula2
    If UBound(Split(was, "@")) > UBound(Split(f, "@")) Then
        o.Formula2 = f
        ' 여러 행에 채워 아래 칸에 막히면 @를 붙여 칸마다 값을 하나씩 둔다. 표(Ctrl+T) 안에서는 옆으로도 넘칠 수 없다.
        For Each c In rng.Cells
            If IsError(c.Value) Then over = (c.Value = CVErr(2045))
            If over Or rng.ListObject Is Nothing Then Exit For
        Next
        If over And (rng.Cells.Count > 1 Or Not rng.ListObject Is Nothing) Then rng.Formula = f
        ' 넘친 칸에도 표시 형식을 넣는다.
        Set c = Nothing
        Set c = o.Cells(1, 1).SpillingToRange
        If c Is Nothing Then
        ElseIf rng.Cells.Count = 1 Then
            Set rng = c
        Else
            Set rng = rng.Resize(, c.Columns.Count)
        End If
    End If
    On Error GoTo 0
    ' =A2처럼 칸 하나만 가리키는 수식은 그 칸의 텍스트 형식까지 따라간다.
    If numFormat <> "" Then rng.NumberFormat = numFormat Else EX_NotText rng
    Exit Sub
Refused:
    ' 보호된 시트처럼 까닭을 알려 주는 오류는 그대로 보인다.
    If InStr(Err.Description, "응용 프로그램 정의 오류") = 0 Then Err.Raise Err.Number, , Err.Description
    Err.Raise vbObjectError + 13, , "올바른 수식이 아닙니다: " & f & vbLf & "괄호와 따옴표의 짝, 쉼표, 시트 이름을 확인하세요."
End Sub
"######,
    ),
    (
        "EX_NotText",
        r######"
' 텍스트 형식인 칸만 일반 형식으로 바꾼다. 섞여 있으면 반씩 나눠 찾는다.
Private Sub EX_NotText(ByVal rng As Range)
    Dim half As Long
    If Not IsNull(rng.NumberFormat) Then
        If rng.NumberFormat = "@" Then rng.NumberFormat = "General"
    ElseIf rng.Columns.Count > 1 Then
        half = rng.Columns.Count \ 2
        EX_NotText rng.Resize(, half)
        EX_NotText rng.Offset(, half).Resize(, rng.Columns.Count - half)
    Else
        half = rng.Rows.Count \ 2
        EX_NotText rng.Resize(half)
        EX_NotText rng.Offset(half).Resize(rng.Rows.Count - half)
    End If
End Sub
"######,
    ),
    (
        "EX_Title",
        r######"
' 범위 바로 위 칸에 제목을 적는다. 비어 있던 칸이면 새 열로 보고 왼쪽 열과 같은 모양으로 꾸민다.
Private Sub EX_Title(ByVal rng As Range, ByVal title As String)
    Dim head As Range, side As Range
    Set head = rng.Cells(1, 1).Offset(-1)
    If IsEmpty(head.MergeArea.Cells(1, 1).Value) And head.Column > 1 Then
        Set side = rng.Worksheet.Range(head.Offset(, -1).MergeArea, rng.Columns(1).Offset(, -1))
        On Error Resume Next ' 병합한 칸이 걸려 있으면 꾸미지 않는다.
        side.AutoFill Destination:=side.Resize(, 2), Type:=xlFillFormats
        If Err.Number = 0 Then
            side.Offset(, 1).FormatConditions.Delete
            side.Offset(, 1).NumberFormat = "General"
        End If
        On Error GoTo 0
    End If
    head.MergeArea.Cells(1, 1).Value = EX_Safe(title)
End Sub
"######,
    ),
    (
        "EX_Values",
        r######"
' 값과 표시 형식을 옮긴다. 클립보드는 다른 프로그램과 함께 쓰는 곳이라 거치지 않는다(여러 파일을 다루면 Excel이 멈추기도 한다).
Private Sub EX_Values(ByVal src As Range, ByVal dst As Range)
    Dim data As Variant, r As Long, c As Long
    data = src.Resize(, src.Columns.Count + 1).Value2
    For c = 1 To src.Columns.Count
        For r = 1 To src.Rows.Count
            If VarType(data(r, c)) = vbString Then data(r, c) = EX_Safe(data(r, c))
        Next r
    Next c
    dst.Cells(1, 1).Resize(src.Rows.Count, src.Columns.Count).Value2 = data
    EX_NumberFormat src, dst.Cells(1, 1)
End Sub
"######,
    ),
    (
        "EX_NumberFormat",
        r######"
' 표시 형식을 옮긴다. 섞여 있으면 반씩 나눠, 같은 것끼리 한 번에 적는다.
Private Sub EX_NumberFormat(ByVal src As Range, ByVal dst As Range)
    Dim half As Long
    If Not IsNull(src.NumberFormat) Then
        dst.Resize(src.Rows.Count, src.Columns.Count).NumberFormat = src.NumberFormat
    ElseIf src.Columns.Count > 1 Then
        half = src.Columns.Count \ 2
        EX_NumberFormat src.Resize(, half), dst
        EX_NumberFormat src.Offset(, half).Resize(, src.Columns.Count - half), dst.Offset(, half)
    Else
        half = src.Rows.Count \ 2
        EX_NumberFormat src.Resize(half), dst
        EX_NumberFormat src.Offset(half).Resize(src.Rows.Count - half), dst.Offset(half)
    End If
End Sub
"######,
    ),
    (
        "EX_Formats",
        r######"
' 서식만 옮긴다. 임시 시트의 같은 자리에 통째로 복사한 뒤 서식만 채워 넣는다.
Private Sub EX_Formats(ByVal src As Range, ByVal dst As Range)
    Dim wb As Workbook, tmp As Worksheet, prev As Object, area As String
    Set wb = dst.Worksheet.Parent
    Set prev = wb.ActiveSheet
    area = dst.Cells(1, 1).Resize(src.Rows.Count, src.Columns.Count).Address
    Set tmp = wb.Worksheets.Add
    src.Copy Destination:=tmp.Range(area)
    wb.Worksheets(Array(tmp.Name, dst.Worksheet.Name)).FillAcrossSheets tmp.Range(area), xlFillWithFormats
    Application.DisplayAlerts = False
    tmp.Delete
    Application.DisplayAlerts = True
    prev.Activate
End Sub
"######,
    ),
    (
        "EX_Replace",
        r######"
' 수식이 아닌 셀의 글자를 바꾼다. (한글 Excel의 Range.Replace는 조사를 자동으로 고쳐서 쓰지 않는다)
Private Sub EX_Replace(ByVal rng As Range, ByVal findText As String, ByVal newText As String, _
        ByVal wholeCell As Boolean, ByVal matchCase As Boolean)
    Dim data As Variant, form() As String, r As Long, c As Long, s As String, t As String, mode As Long
    If Len(findText) = 0 Then Exit Sub
    mode = IIf(matchCase, vbBinaryCompare, vbTextCompare)
    data = rng.Resize(, rng.Columns.Count + 1).Value ' 한 칸이어도 배열이 된다.
    ReDim form(1 To rng.Rows.Count, 1 To rng.Columns.Count)
    For c = 1 To rng.Columns.Count
        For r = 1 To rng.Rows.Count
            If Not IsError(data(r, c)) And Not IsEmpty(data(r, c)) And VarType(data(r, c)) <> vbDate Then
                s = CStr(data(r, c))
                If wholeCell Then
                    t = IIf(StrComp(s, findText, mode) = 0, newText, s)
                Else
                    t = Replace(s, findText, newText, 1, -1, mode)
                End If
                If t <> s Then
                    form(r, c) = "="
                    If VarType(data(r, c)) = vbString Then data(r, c) = EX_Safe(t) Else data(r, c) = t
                End If
            End If
        Next r
    Next c
    EX_Put rng, data, form
End Sub
"######,
    ),
    (
        "EX_TextTransform",
        r######"
' 수식이 아닌 글자 셀만 다듬는다.
Private Sub EX_TextTransform(ByVal rng As Range, ByVal op As String)
    Dim data As Variant, form() As String, r As Long, c As Long, s As String, t As String
    data = rng.Resize(, rng.Columns.Count + 1).Value2
    ReDim form(1 To rng.Rows.Count, 1 To rng.Columns.Count)
    For c = 1 To rng.Columns.Count
        For r = 1 To rng.Rows.Count
            If VarType(data(r, c)) = vbString Then
                s = data(r, c)
                Select Case op
                    Case "trim": t = Trim$(Replace(s, ChrW(160), " "))
                    Case "upper": t = UCase$(s)
                    Case "lower": t = LCase$(s)
                End Select
                If t <> s Then form(r, c) = "=": data(r, c) = EX_Safe(t)
            End If
        Next r
    Next c
    EX_Put rng, data, form
End Sub
"######,
    ),
    (
        "EX_ToNumbers",
        r######"
' 글자로 저장된 숫자를 숫자로 바꾼다. 알아볼 수 없는 글자와 수식은 그대로 둔다.
Private Sub EX_ToNumbers(ByVal rng As Range)
    Dim data As Variant, form() As String, r As Long, c As Long, v As Variant
    data = rng.Resize(, rng.Columns.Count + 1).Value2
    ReDim form(1 To rng.Rows.Count, 1 To rng.Columns.Count)
    For c = 1 To rng.Columns.Count
        For r = 1 To rng.Rows.Count
            If VarType(data(r, c)) = vbString Then
                v = EX_TextNumber(data(r, c), form(r, c))
                If IsEmpty(v) Then form(r, c) = "" Else data(r, c) = v
            End If
        Next r
    Next c
    EX_Put rng, data, form
End Sub
"######,
    ),
    (
        "EX_ToDates",
        r######"
' 글자나 20260105 같은 숫자로 저장된 날짜를 날짜로 바꾼다. 알아볼 수 없는 글자와 수식은 그대로 둔다.
Private Sub EX_ToDates(ByVal rng As Range)
    Dim data As Variant, form() As String, r As Long, c As Long, v As Variant
    data = rng.Resize(, rng.Columns.Count + 1).Value2
    ReDim form(1 To rng.Rows.Count, 1 To rng.Columns.Count)
    For c = 1 To rng.Columns.Count
        For r = 1 To rng.Rows.Count
            v = data(r, c)
            If VarType(v) = vbDouble Then If v = Int(v) And v >= 19010101 And v <= 99991231 Then v = CStr(v)
            If VarType(v) = vbString Then
                v = EX_TextDate(v, form(r, c))
                If IsEmpty(v) Then form(r, c) = "" Else data(r, c) = v
            End If
        Next r
    Next c
    EX_Put rng, data, form
End Sub
"######,
    ),
    (
        "EX_Put",
        r######"
' 바뀐 칸만 적는다. form은 칸마다 빈 글자면 그대로 둘 칸, "="이면 값만 바꿀 칸, 아니면 그 값에 어울리는 표시 형식이다.
' 한 칸씩 적으면 오래 걸리므로 위아래로 이어진 칸은 한 번에 적는다. 수식은 그대로 둔다.
Private Sub EX_Put(ByVal rng As Range, ByRef data As Variant, ByRef form() As String)
    Dim out() As Variant, was As Variant, r As Long, c As Long, n As Long, k As Long, most As Long, lo As Long, hi As Long, i As Variant
    was = EX_Written(rng)
    most = IIf(EX_Filtered(rng.Worksheet), 1, rng.Rows.Count) ' 여러 칸에 한꺼번에 적으면 필터로 숨은 행이 빠진다.
    For c = 1 To rng.Columns.Count
        For r = 1 To rng.Rows.Count
            n = 0
            Do While r + n <= rng.Rows.Count And n < most
                If Len(form(r, c)) = 0 Or form(r + n, c) <> form(r, c) Then Exit Do
                If was(r + n, c) = vbNullChar Then Exit Do
                If Left$(was(r + n, c), 1) = "=" Then If rng.Cells(r + n, c).HasFormula Then Exit Do
                n = n + 1
            Loop
            If n > 0 Then
                ReDim out(1 To n, 1 To 1)
                lo = r: hi = r
                For k = r To r + n - 1
                    out(k - r + 1, 1) = data(k, c)
                    If data(k, c) < data(lo, c) Then lo = k
                    If data(k, c) > data(hi, c) Then hi = k
                Next k
                If form(r, c) <> "=" Then EX_Suit rng.Cells(r, c).Resize(n), form(r, c)
                rng.Cells(r, c).Resize(n).Value2 = out
                ' 열이 좁아 ####로 보이면 넓힌다. 가장 큰 값과 가장 작은 값이 보이면 나머지도 보인다.
                For Each i In Array(lo, hi)
                    With rng.Cells(i, c)
                        If form(r, c) <> "=" Then If .Text Like "[#]*" And Not .EntireColumn.Hidden Then .Columns.AutoFit
                    End With
                Next i
                r = r + n - 1
            End If
        Next r
    Next c
End Sub
"######,
    ),
    (
        "EX_Written",
        r######"
' 칸마다 적힌 값이나 수식의 배열. 한 칸이어도 배열이 되게 한 열을 더 읽는다.
' 수식 하나의 결과가 흘러넘친 칸은 적힌 것이 없어도 빈칸이 아니고 덮어쓰면 수식이 깨지므로 vbNullChar로 가린다.
Private Function EX_Written(ByVal rng As Range) As Variant
    Dim data As Variant, r As Long, c As Long
    data = rng.Resize(, rng.Columns.Count + 1).Formula
    If EX_Spill(rng) Then
        For c = 1 To rng.Columns.Count
            For r = 1 To rng.Rows.Count
                If Len(data(r, c)) = 0 Then If EX_Spill(rng.Cells(r, c)) Then data(r, c) = vbNullChar
            Next r
        Next c
    End If
    EX_Written = data
End Function
"######,
    ),
    (
        "EX_Spill",
        r######"
' 수식 하나의 결과가 여러 칸으로 흘러넘친 곳이 있는가? Excel 2019까지는 그런 수식도 HasSpill도 없어 오류를 넘긴다.
Private Function EX_Spill(ByVal rng As Range) As Boolean
    Dim o As Object
    Set o = rng
    On Error Resume Next
    EX_Spill = IIf(IsNull(o.HasSpill), True, o.HasSpill)
End Function
"######,
    ),
    (
        "EX_Suit",
        r######"
' 표시 형식이 적을 값에 어울리지 않으면 f로 바꾼다. 형식이 섞여 있으면 반씩 나눠 본다.
Private Sub EX_Suit(ByVal rng As Range, ByVal f As String)
    Dim was As String, half As Long
    If IsNull(rng.NumberFormat) Then
        half = rng.Rows.Count \ 2
        EX_Suit rng.Resize(half), f
        EX_Suit rng.Offset(half).Resize(rng.Rows.Count - half), f
        Exit Sub
    End If
    was = LCase$(rng.NumberFormat)
    If was = "@" Or was = "general" Or (f Like "y*" And Not was Like "*yy*") Or (f Like "h*" And Not was Like "*h*") Then rng.NumberFormat = f
End Sub
"######,
    ),
    (
        "EX_TextNumber",
        r######"
' 1,200원, ₩1,200, (1,200), △1,200, 1,200-, 12%처럼 적은 숫자의 값. f에는 표시 형식을 담는다. 숫자가 아니면 Empty
Private Function EX_TextNumber(ByVal t As String, ByRef f As String) As Variant
    Dim signs As Long, marks As Long
    t = Trim$(Replace(t, ChrW(160), " "))
    If t Like "(*)" Then
        t = "-" & Trim$(Mid$(t, 2, Len(t) - 2))
    ElseIf t Like "*#-" Then
        t = "-" & Left$(t, Len(t) - 1)
    End If
    If t Like "*원" Then If RTrim$(Left$(t, Len(t) - 1)) Like "*#" Then t = RTrim$(Left$(t, Len(t) - 1))
    ' 통화 기호와 부호는 어느 쪽이 먼저 와도 된다.
    Do While t Like "[-△\" & ChrW(8361) & ChrW(65510) & "]*"
        If t Like "[-△]*" Then signs = signs + 1 Else marks = marks + 1
        t = LTrim$(Mid$(t, 2))
    Loop
    If signs > 1 Or marks > 1 Then Exit Function
    Do While t Like "0#*"
        t = Mid$(t, 2)
    Loop
    EX_TextNumber = EX_CsvNumber(t, False, f)
    If signs = 1 And Not IsEmpty(EX_TextNumber) Then EX_TextNumber = -EX_TextNumber
End Function
"######,
    ),
    (
        "EX_TextDate",
        r######"
' 2026.1.5, 2026. 1. 5., 2026년 1월 5일, 26/1/5(월), 20260105처럼 적은 날짜의 값. 뒤에 시각이 있어도 된다. 날짜가 아니면 Empty
Private Function EX_TextDate(ByVal t As String, ByRef f As String) As Variant
    Dim s As String, part() As String, i As Long
    f = ""
    t = Trim$(Replace(t, ChrW(160), " "))
    If Len(t) > 40 Then Exit Function
    i = InStrRev(t, ".")
    If i > 0 Then ' 1초보다 작은 시각은 버린다.
        If Left$(t, i - 1) Like "*:##" And Mid$(t, i + 1) Like "#*" And Not Mid$(t, i + 1) Like "*[!0-9]*" Then t = Left$(t, i - 1)
    End If
    If Len(t) = 8 And Not t Like "*[!0-9]*" Then t = Left$(t, 4) & "-" & Mid$(t, 5, 2) & "-" & Right$(t, 2)
    s = t
    For i = 1 To 7
        s = Replace(Replace(s, Mid$("월화수목금토일", i, 1) & "요일", ""), "(" & Mid$("월화수목금토일", i, 1) & ")", "")
    Next i
    s = Replace(s, "()", "")
    For i = 1 To 7
        s = Replace(s, Mid$("년월일./-T", i, 1), " ")
    Next i
    part = Split(Application.WorksheetFunction.Trim(s), " ", 4)
    If UBound(part) >= 2 Then
        If Len(part(0)) = 2 Then part(0) = IIf(part(0) < "50", "20", "19") & part(0)
        t = part(0) & "-" & part(1) & "-" & part(2)
        If UBound(part) = 3 Then t = t & " " & part(3)
    End If
    EX_TextDate = EX_CsvDate(t, f)
    If f Like "y*" Then If EX_TextDate = Int(EX_TextDate) Then f = "yyyy-mm-dd"
End Function
"######,
    ),
    (
        "EX_Rule",
        r######"
' cell이 조건에 맞는지 가리는 수식. EX_Test처럼 글자로 저장된 숫자도 숫자로 견준다. isDay는 날짜가 든 열인가
Private Function EX_Rule(ByVal cell As String, ByVal op As String, ByVal v As String, ByVal isDay As Boolean) As String
    Dim s As String, x As String, n As Double, used As String
    s = """" & Replace(v, """", """""") & """"
    x = IIf(isDay, "TEXT(" & cell & ",""yyyy-mm-dd"")", cell)
    used = "=AND(" & cell & "<>"""","
    Select Case op
        Case "empty": EX_Rule = "=LEN(TRIM(" & cell & "))=0"
        Case "!empty": EX_Rule = "=LEN(TRIM(" & cell & "))>0"
        Case "contains": EX_Rule = used & "ISNUMBER(FIND(UPPER(" & s & "),UPPER(" & x & "))))" ' SEARCH는 *, ?, ~를 다른 뜻으로 본다.
        Case "!contains": EX_Rule = used & "ISERROR(FIND(UPPER(" & s & "),UPPER(" & x & "))))"
        Case "starts": EX_Rule = used & "LEFT(" & x & ",LEN(" & s & "))=" & s & ")"
        Case "=", "<>"
            If EX_Serial(v, n) Then
                x = "VALUE(" & cell & ")"
                If v Like "####-##-##" Then x = "INT(" & x & ")"
                EX_Rule = used & "IFERROR(" & x & op & Trim$(Str$(n)) & "," & IIf(op = "=", "FALSE", "TRUE") & "))"
            Else
                EX_Rule = used & cell & "&""""" & op & s & ")"
            End If
        Case Else
            EX_Rule = "=FALSE"
            If EX_Serial(v, n) Then EX_Rule = "=AND(ISNUMBER(" & cell & ")," & IIf(v Like "####-##-##", "INT(" & cell & ")", cell) & op & Trim$(Str$(n)) & ")"
    End Select
End Function
"######,
    ),
    (
        "EX_Highlight",
        r######"
' 조건부 서식을 넣는다. 같은 규칙이 있으면 지우고 다시 만든다. cell은 첫 행에서 견줄 칸이다.
Private Sub EX_Highlight(ByVal rng As Range, ByVal cell As String, ByVal op As String, ByVal v As String, ByVal fill As Long)
    Dim i As Long, prev As Object, formula As String, first As Range
    Set first = rng.Worksheet.Range(cell)
    If IsEmpty(first.Value) Then Set first = first.End(xlDown)
    formula = EX_Rule(cell, op, v, VarType(first.Value) = vbDate)
    Set prev = ActiveSheet
    ' 수식의 상대 위치가 활성 셀을 기준으로 해석되므로 첫 셀을 먼저 선택한다.
    rng.Worksheet.Activate
    rng.Cells(1, 1).Select
    For i = rng.FormatConditions.Count To 1 Step -1
        If rng.FormatConditions(i).Type = xlExpression Then
            If rng.FormatConditions(i).Formula1 = formula Then rng.FormatConditions(i).Delete
        End If
    Next i
    With rng.FormatConditions.Add(Type:=xlExpression, Formula1:=formula)
        .Interior.Color = fill
    End With
    prev.Activate
End Sub
"######,
    ),
    (
        "EX_DeleteEmptyRows",
        r######"
' 모든 칸이 빈 행을 지운다. 통째로 빈 범위면 지울 행을 가릴 수 없으므로 그대로 둔다.
Private Sub EX_DeleteEmptyRows(ByVal rng As Range)
    Dim data As Variant, dead() As Boolean, i As Long, c As Long
    If Application.WorksheetFunction.CountA(rng) = 0 Then Exit Sub
    data = EX_Written(rng)
    ReDim dead(1 To rng.Rows.Count)
    For i = 1 To rng.Rows.Count
        dead(i) = True
        For c = 1 To rng.Columns.Count
            If Len(data(i, c)) > 0 Then dead(i) = False: Exit For
        Next c
    Next i
    EX_DeleteRows rng, dead
End Sub
"######,
    ),
    (
        "EX_Removable",
        r######"
' 수식 하나로 여러 칸을 채운 표에서, 그 수식이 든 행을 지우면 표가 통째로 사라지고 나머지 행은 지워도 다시 채워진다. 그런 행이 있으면 멈춘다.
Private Sub EX_Removable(ByVal tbl As Range, ByRef dead() As Boolean)
    Dim was As Variant, i As Long, c As Long, own As Boolean, first As Boolean
    If Not EX_Spill(tbl) Then Exit Sub
    was = EX_Written(tbl)
    For i = 1 To UBound(dead)
        If dead(i) Then
            own = False
            first = False
            For c = 1 To tbl.Columns.Count
                If Len(was(i, c)) > 0 And was(i, c) <> vbNullChar Then own = True
                If Left$(was(i, c), 1) = "=" Then If EX_Spill(tbl.Cells(i, c)) Then first = True
            Next c
            If first Or Not own Then Err.Raise vbObjectError + 12, , tbl.Row + i - 1 & "행은 수식 하나로 여러 칸을 채운 곳(=FILTER, =UNIQUE 등)이라 지울 수 없습니다." & vbLf & _
                "수식이 가져오는 원본에서 지우거나, 다른 시트에 값만 복사해 쓰세요."
        End If
    Next i
End Sub
"######,
    ),
    (
        "EX_DeleteRows",
        r######"
' dead(i)가 True인 행을 아래에서부터 묶어서 지운다. 표(Ctrl+T)가 있으면 이어진 행만 한 번에 지울 수 있다. 행 전체를 지우는 것이 훨씬 빠르다.
Private Sub EX_DeleteRows(ByVal rng As Range, ByRef dead() As Boolean)
    Dim tbl As Range, line As Range, part As Range, more As Range, i As Long, limit As Long, side As Long
    EX_ShowAll rng.Worksheet
    Set tbl = EX_Table(rng)
    side = EX_Beside(tbl)
    limit = IIf(rng.Worksheet.ListObjects.Count > 0, 1, 100)
    For i = UBound(dead) To 1 Step -1
        If dead(i) Then
            Set line = EX_Line(tbl, rng.Row + i - 1, 1, rng.Row + i - 1 > side)
            Set more = line
            If Not part Is Nothing Then
                If part.Columns.Count = line.Columns.Count Then Set more = Union(part, line)
                If more.Areas.Count > limit Or part.Columns.Count <> line.Columns.Count Then
                    part.Delete Shift:=xlUp
                    Set more = line
                End If
            End If
            Set part = more
        End If
    Next i
    If Not part Is Nothing Then part.Delete Shift:=xlUp
End Sub
"######,
    ),
    (
        "EX_Sort",
        r######"
' 열이 여러 개면 앞에 적은 열이 먼저다. 숨은 행은 정렬에서 빠져 순서가 어긋나므로 먼저 모두 보이게 한다.
Private Sub EX_Sort(ByVal rng As Range, ByVal cols As Variant, ByVal ascending As Boolean, ByVal header As Boolean)
    Dim i As Long
    EX_ShowAll rng.Worksheet
    rng.EntireRow.Hidden = False
    For i = UBound(cols) To 0 Step -1
        rng.Sort Key1:=rng.Columns(cols(i)), Order1:=IIf(ascending, xlAscending, xlDescending), _
            Header:=IIf(header, xlYes, xlNo), Orientation:=xlTopToBottom
    Next i
End Sub
"######,
    ),
    (
        "EX_RemoveDuplicates",
        r######"
' 중복된 행을 지운다. 아래에 합계 줄이 있으면 남은 빈 칸을 지워 바로 밑으로 당긴다.
Private Sub EX_RemoveDuplicates(ByVal rng As Range, ByVal cols As Variant, ByVal header As Boolean)
    Dim n As Long, k As Long, whole As Boolean
    n = rng.Rows.Count
    If Not rng.ListObject Is Nothing Then
        With rng.ListObject.Range
            whole = rng.Row + n >= .Row + .Rows.Count - IIf(rng.ListObject.ShowTotals, 1, 0)
        End With
    End If
    rng.RemoveDuplicates Columns:=(cols), Header:=IIf(header, xlYes, xlNo)
    If whole Then Exit Sub ' 표(Ctrl+T)는 스스로 줄어든다.
    With Application.WorksheetFunction
        k = n
        Do While k > 1
            If .CountA(rng.Rows(k)) > 0 Then Exit Do
            k = k - 1
        Loop
        If k < n Then If .CountA(rng.Rows(n).Offset(1)) > 0 Then rng.Rows(k + 1).Resize(n - k).Delete Shift:=xlUp
    End With
End Sub
"######,
    ),
    (
        "EX_FillBlanks",
        r######"
' 빈칸을 바로 위 값으로 채운다. unmerge면 병합된 셀을 먼저 푼다. 첫 행의 빈칸과 모든 칸이 빈 행은 그대로 둔다.
Private Sub EX_FillBlanks(ByVal rng As Range, ByVal unmerge As Boolean)
    Dim tbl As Range, data As Variant, r As Long, c As Long, n As Long, above As Long
    Set tbl = EX_Table(rng)
    ' 표(Ctrl+T)에는 병합된 셀이 없고, 풀려고 하면 오류가 난다.
    If unmerge Then If IIf(IsNull(rng.MergeCells), True, rng.MergeCells) Then rng.UnMerge
    data = EX_Written(rng)
    For c = 1 To rng.Columns.Count
        above = 0
        For r = 1 To rng.Rows.Count
            ' r부터 이어진 빈칸의 수
            n = 0
            Do While r + n <= rng.Rows.Count
                If Len(Trim$(data(r + n, c))) > 0 Then Exit Do
                If Application.WorksheetFunction.CountA(tbl.Rows(r + n)) = 0 Then Exit Do
                n = n + 1
            Loop
            If n > 0 And above > 0 Then
                With rng.Cells(r, c).Resize(n)
                    .NumberFormat = rng.Cells(above, c).NumberFormat
                    .Value2 = EX_Safe(rng.Cells(above, c).Value2)
                End With
            End If
            r = r + n
            If r <= rng.Rows.Count Then If Len(Trim$(data(r, c))) > 0 Then above = r
        Next r
    Next c
End Sub
"######,
    ),
    (
        "EX_MatchRows",
        r######"
' 첫 행을 제목으로 보고 keyCol이 조건에 맞는 행을 sheetName 시트로 복사한다. remove면 원본에서 지운다. 맞은 행 수를 돌려준다.
Private Function EX_MatchRows(ByVal wb As Workbook, ByVal src As Range, ByVal keyCol As Long, ByVal op As String, _
        ByVal v As String, ByVal sheetName As String, ByVal append As Boolean, ByVal remove As Boolean) As Long
    Dim data As Variant, dead() As Boolean, hits As New Collection, tbl As Range, dst As Worksheet, prev As Object, i As Long, at As Long
    If StrComp(sheetName, src.Worksheet.Name, vbTextCompare) = 0 Then
        Err.Raise vbObjectError + 4, , "보낼 시트가 원본과 같습니다: " & sheetName
    End If
    Set tbl = EX_Table(src)
    data = src.Resize(, src.Columns.Count + 1).Value
    ReDim dead(1 To src.Rows.Count)
    For i = 2 To src.Rows.Count
        If EX_Test(data(i, keyCol), op, v) Then
            at = Application.WorksheetFunction.CountA(src.Rows(i))
            If at > 0 Then hits.Add i: dead(i) = True
            If at > 0 And remove And Len(sheetName) > 0 Then If Application.WorksheetFunction.CountA(tbl.Rows(i)) > at Then _
                Err.Raise vbObjectError + 11, , "옮길 행(" & src.Row + i - 1 & "행)의 다른 열에도 데이터가 있어, 이 범위만 옮기면 그 값이 사라집니다. 범위를 표 전체로 넓히세요."
        End If
    Next i
    EX_MatchRows = hits.Count
    If remove Then EX_Removable tbl, dead
    If Len(sheetName) > 0 Then
        Set prev = ActiveSheet
        Set dst = EX_AddSheet(wb, sheetName, IIf(append, "keep", "clear"))
        at = EX_NextRow(dst, hits.Count, EX_TitleRow(dst, EX_Titles(src)))
        If at = 1 Then EX_Values src.Rows(1), dst.Cells(1, 1): at = 2
        If hits.Count > 0 Then EX_PutRows src, hits, dst, at, EX_ColumnMap(src, dst)
        dst.Columns.AutoFit
        prev.Activate
    End If
    If Not remove Or hits.Count = 0 Then Exit Function
    i = src.Rows.Count
    If hits.Count = i - 1 Then
        ' 데이터 행이 하나도 안 남으면 아래의 합계 수식이 #REF!가 되므로 한 행은 비워서 남긴다.
        If tbl.Rows.Count > i Then src.Rows(i).ClearContents: dead(i) = False
    End If
    EX_DeleteRows src, dead
End Function
"######,
    ),
    (
        "EX_NextRow",
        r######"
' 새 행 n개를 적을 첫 행. 맨 아래에 합계 줄이 있으면 그 위에 자리를 만들고 합계 수식도 새 행까지 더하게 한다. titleRow는 제목 행(없으면 0)
Private Function EX_NextRow(ByVal ws As Worksheet, ByVal n As Long, ByVal titleRow As Long) As Long
    Dim tbl As Range, last As Long, r As Long, t As Long, at As Long, i As Long, spare As Boolean, whole As Boolean, c As Range, line As Range
    EX_NextRow = 1
    If EX_Last(ws.Cells, True) = 0 Then Exit Function
    Set tbl = EX_Table(ws.Cells(IIf(titleRow > 0, titleRow, 1), 1))
    last = tbl.Row + tbl.Rows.Count - 1
    r = EX_DataRow(tbl)
    EX_NextRow = last + 1
    If r = last Or r < tbl.Row Or n = 0 Then Exit Function
    EX_NextRow = r + 1
    t = r + 1
    Do While Application.WorksheetFunction.CountA(tbl.Rows(t - tbl.Row + 1)) = 0
        t = t + 1
    Loop
    Set line = tbl.Rows(t - tbl.Row + 1).Resize(last - t + 1)
    ' 합계 수식이 더하는 빈 행이 있으면 거기부터 쓴다. 더하지 않는 빈 행은 그대로 둔다.
    spare = t > r + 1
    For Each c In line.Rows(1).Cells
        For i = r To t - 2
            If c.HasFormula Then If c.Formula & " " Like "*[A-Z$]" & i & "[!0-9:]*" Then spare = False
        Next i
    Next c
    If spare Then n = n - (t - 1 - r)
    If n < 1 Then Exit Function
    at = r
    If spare Or r = 1 Or r <= titleRow Then at = r + 1
    whole = at > EX_Beside(tbl)
    EX_Line(tbl, at, n, whole).Insert Shift:=xlDown, CopyOrigin:=xlFormatFromRightOrBelow
    If at = t Then EX_Line(tbl, at, n, whole).ClearFormats: Exit Function ' 데이터 행이 없던 표
    If at = r Then
        ' 마지막 데이터 행 앞에 넣고 그 행을 위로 옮기면 합계 수식의 범위가 함께 늘어난다.
        EX_Line(tbl, r + n, 1, whole).Copy Destination:=EX_Line(tbl, r, 1, whole)
        EX_Line(tbl, r + n, 1, whole).ClearContents
    End If
    EX_Widen line, at + n, at
End Function
"######,
    ),
    (
        "EX_Widen",
        r######"
' 범위의 첫 행에 행을 끼워 넣으면 그 범위를 더하는 수식이 새 행을 빼놓는다. rng의 수식에서 row행부터인 범위를 first행부터로 넓힌다.
Private Sub EX_Widen(ByVal rng As Range, ByVal row As Long, ByVal first As Long)
    Dim c As Range, f As String, p As Long, q As Long, col As String, func As Variant
    For Each c In rng.Cells
        If c.HasFormula Then
            f = c.Formula
            p = InStr(f, row & ":")
            Do While p > 1
                q = p - 1
                Do While Mid$(f, q, 1) Like "[A-Z$]"
                    q = q - 1
                Loop
                ' 앞에 열 이름이 없으면 더 긴 숫자의 끝자리다. 다른 시트의 범위는 그대로 둔다.
                If q < p - 1 And Mid$(f, q, 1) <> "!" Then f = Left$(f, p - 1) & first & Mid$(f, p + Len(CStr(row)))
                p = InStr(p + 1, f, row & ":")
            Loop
            ' SUM(B5)처럼 한 칸만 적은 수식
            col = Split(c.Address(True, False), "$")(0)
            For Each func In Array("SUM(", "AVERAGE(", "COUNT(", "COUNTA(", "MAX(", "MIN(", "SUBTOTAL(9,", "SUBTOTAL(109,")
                f = Replace(f, func & col & row & ")", func & col & first & ":" & col & row & ")")
            Next func
            If f <> c.Formula Then c.Formula = f
        End If
    Next c
End Sub
"######,
    ),
    (
        "EX_Titles",
        r######"
' 첫 행의 제목들
Private Function EX_Titles(ByVal rng As Range) As Collection
    Dim c As Range
    Set EX_Titles = New Collection
    For Each c In rng.Rows(1).Cells
        EX_Titles.Add Trim$(EX_Text(c.Value))
    Next c
End Function
"######,
    ),
    (
        "EX_ColumnMap",
        r######"
' src의 열마다 dst에서 제목이 같은 열의 번호를 찾는다. dst에 없는 제목은 맨 뒤에 새 열로 넣는다. dst에 제목 행이 없으면 첫 열부터 차례로 둔다.
' 제목도 값도 없는 열은 0이다.
Private Function EX_ColumnMap(ByVal src As Range, ByVal dst As Worksheet) As Variant
    Dim map() As Long, taken() As Boolean, names As Collection, top As Long, last As Long, width As Long, c As Long, k As Long
    width = EX_LastUsed(dst, False)
    last = width
    ReDim map(1 To src.Columns.Count): ReDim taken(1 To width)
    Set names = EX_Titles(src)
    top = EX_TitleRow(dst, names)
    For c = 1 To src.Columns.Count
        If top = 0 Then
            map(c) = c
        ElseIf Application.WorksheetFunction.CountA(src.Columns(c)) > 0 Then
            For k = 1 To width
                If map(c) = 0 And Not taken(k) Then If Trim$(EX_Text(dst.Cells(top, k).Value)) = names(c) Then map(c) = k: taken(k) = True
            Next k
            If map(c) = 0 Then
                last = last + 1
                map(c) = last
                If Len(names(c)) > 0 Then EX_Values src.Cells(1, c), dst.Cells(top, last)
            End If
        End If
    Next c
    EX_ColumnMap = map
End Function
"######,
    ),
    (
        "EX_TitleRow",
        r######"
' names와 같은 제목이 가장 많은 행을 앞 20행에서 찾는다. 그 행과 names 가운데 적은 쪽의 절반이 안 맞으면 0
Private Function EX_TitleRow(ByVal ws As Worksheet, ByVal names As Collection) As Long
    Dim data As Variant, title As Variant, t As String, r As Long, c As Long, n As Long, most As Long, cells As Long, titles As Long, last As Long
    For Each title In names
        If Len(title) > 0 Then titles = titles + 1
    Next title
    If titles = 0 Then Exit Function
    last = EX_LastUsed(ws, False)
    data = ws.Cells(1, 1).Resize(20, last + 1).Value
    For r = 1 To 20
        n = 0: cells = 0
        For c = 1 To last
            t = Trim$(EX_Text(data(r, c)))
            If Len(t) > 0 Then
                cells = cells + 1
                For Each title In names
                    If title = t Then n = n + 1: Exit For
                Next title
            End If
        Next c
        If n > most And n * 2 >= IIf(cells < titles, cells, titles) Then most = n: EX_TitleRow = r
    Next r
End Function
"######,
    ),
    (
        "EX_PutRows",
        r######"
' src에서 고른 행을 dst의 at행부터 적는다. map은 src의 열마다 적을 열의 번호로, 없으면 첫 열부터 차례로 적는다.
Private Sub EX_PutRows(ByVal src As Range, ByVal picked As Collection, ByVal dst As Worksheet, ByVal at As Long, Optional ByVal map As Variant)
    Dim data As Variant, out() As Variant, f As Variant, idx As Variant, n As Long, c As Long, k As Long, r As Long
    If picked.Count = 0 Then Exit Sub
    data = src.Resize(, src.Columns.Count + 1).Value2
    ReDim out(1 To picked.Count, 1 To 1)
    For c = 1 To src.Columns.Count
        k = c
        If Not IsMissing(map) Then k = map(c)
        If k > 0 Then
            n = 0
            For Each idx In picked
                n = n + 1
                out(n, 1) = EX_Safe(data(idx, c))
            Next idx
            dst.Cells(at, k).Resize(n).Value2 = out
            ' 제목 아래의 표시 형식이 모두 같으면 한 번에, 섞여 있으면 행마다 옮긴다.
            f = src.Columns(c).Offset(1).Resize(src.Rows.Count - 1).NumberFormat
            If Not IsNull(f) Then dst.Cells(at, k).Resize(n).NumberFormat = f
            r = at
            For Each idx In picked
                If Not IsNull(f) Then Exit For
                dst.Cells(r, k).NumberFormat = src.Cells(idx, c).NumberFormat
                r = r + 1
            Next idx
        End If
    Next c
End Sub
"######,
    ),
    (
        "EX_Filter",
        r######"
' 조건에 맞는 행만 보인다. Excel의 필터 조건은 글자와 숫자를 따로 보므로, 그것으로 가릴 수 없는 칸이 있으면 보일 값을 모두 적는다.
Private Sub EX_Filter(ByVal rng As Range, ByVal field As Long, ByVal op As String, ByVal v As String)
    Dim esc As String, one As String, two As String, n As Double, day As Long, list As Variant
    EX_ShowAll rng.Worksheet
    If Not rng.ListObject Is Nothing Then
        ' 표(Ctrl+T)는 표의 필터를 쓴다.
        field = field + rng.Column - rng.ListObject.Range.Column
        Set rng = rng.ListObject.Range
    ElseIf rng.Worksheet.AutoFilterMode Then
        rng.Worksheet.AutoFilterMode = False
    End If
    list = EX_Shown(rng.Columns(field), op, v)
    If IsArray(list) Then
        rng.AutoFilter Field:=field, Criteria1:=list, Operator:=xlFilterValues
        Exit Sub
    End If
    esc = Replace(Replace(Replace(v, "~", "~~"), "*", "~*"), "?", "~?")
    If v Like "####-##-##" Then day = 1 ' 날짜만 적었으면 그날 하루를 말한다.
    Select Case op
        Case "contains": one = "=*" & esc & "*"
        Case "!contains": one = "<>*" & esc & "*"
        Case "starts": one = "=" & esc & "*"
        Case "empty": one = "="
        Case "!empty": one = "<>"
        Case Else
            If Not EX_Serial(v, n) Then
                one = op & IIf(v Like "*[*?]*", esc, v) ' *나 ?가 없으면 ~도 있는 그대로 적어야 한다.
            ElseIf op = "=" Then
                ' '='는 화면에 보이는 글자와 견주므로, 1,200으로 보이는 1200을 찾지 못한다.
                one = ">=" & Trim$(Str$(n)): two = IIf(day = 1, "<", "<=") & Trim$(Str$(n + day))
            ElseIf day = 1 And op = ">" Then
                one = ">=" & Trim$(Str$(n + 1))
            ElseIf day = 1 And op = "<=" Then
                one = "<" & Trim$(Str$(n + 1))
            Else
                one = op & Trim$(Str$(n))
            End If
    End Select
    If Len(two) = 0 Then
        rng.AutoFilter Field:=field, Criteria1:=one
    Else
        rng.AutoFilter Field:=field, Criteria1:=one, Operator:=xlAnd, Criteria2:=two
    End If
End Sub
"######,
    ),
    (
        "EX_Shown",
        r######"
' 필터 조건으로 가릴 수 없는 칸이 있으면 조건에 맞는 값들을 화면에 보이는 대로 돌려준다. 첫 칸은 제목이다.
' Excel은 '포함'에서 숫자와 날짜를, 숫자를 견줄 때는 글자로 저장된 숫자를, <>에서는 날짜 뒤의 시각을 보지 않는다.
Private Function EX_Shown(ByVal column As Range, ByVal op As String, ByVal v As String) As Variant
    Dim data As Variant, hit() As Boolean, seen As Object, n As Double, x As Double, i As Long, w As Double
    Dim num As Boolean, invert As Boolean, odd As Boolean, isText As Boolean
    num = EX_Serial(v, n) And op Like "[<=>]*"
    invert = (op = "<>" Or op = "!contains")
    data = column.Resize(column.Rows.Count + 1).Value
    ReDim hit(1 To column.Rows.Count)
    For i = 2 To column.Rows.Count
        If IsError(data(i, 1)) Then hit(i) = invert Else hit(i) = EX_Test(data(i, 1), op, v)
        If hit(i) <> invert And Not odd And Not IsError(data(i, 1)) Then
            isText = (VarType(data(i, 1)) = vbString)
            If num Then
                odd = isText
                If invert And Not isText Then x = CDbl(data(i, 1)): odd = (CStr(x) <> CStr(n))
            Else
                odd = Not isText And (op Like "*contains" Or op = "starts")
            End If
        End If
    Next i
    If Not odd Then Exit Function
    Set seen = CreateObject("Scripting.Dictionary")
    seen.CompareMode = vbTextCompare
    w = column.ColumnWidth
    column.ColumnWidth = 255 ' 좁으면 숫자가 ####로 보인다.
    For i = 2 To column.Rows.Count
        If hit(i) Then seen("=" & column.Cells(i, 1).Text) = 1
    Next i
    column.ColumnWidth = w
    If seen.Count = 0 Then seen("=" & Chr$(1)) = 1
    data = seen.Keys
    If seen.Count < 3 Then ' 한두 개면 *와 ?를 다른 뜻으로 읽는다.
        For i = 0 To UBound(data)
            If data(i) Like "*[*?]*" Then data(i) = Replace(Replace(Replace(data(i), "~", "~~"), "*", "~*"), "?", "~?")
        Next i
    End If
    EX_Shown = data
End Function
"######,
    ),
    (
        "EX_GroupSummary",
        r######"
' keyCol 값별로 valCol을 집계해 dst부터 두 열로 적는다.
Private Sub EX_GroupSummary(ByVal src As Range, ByVal keyCol As Long, ByVal valCol As Long, _
        ByVal func As String, ByVal header As Boolean, ByVal dst As Range)
    Dim keys As Object, data As Variant, out() As Variant, labelText As String
    Dim i As Long, k As String, n As Long, r As Long, v As Variant
    Dim total() As Double, cnt() As Long, nums() As Long, hi() As Double, lo() As Double
    Select Case func
        Case "sum": labelText = "합계"
        Case "count": labelText = "개수"
        Case "average": labelText = "평균"
        Case "max": labelText = "최댓값"
        Case "min": labelText = "최솟값"
    End Select
    Set keys = CreateObject("Scripting.Dictionary")
    n = src.Rows.Count
    ReDim total(1 To n): ReDim cnt(1 To n): ReDim nums(1 To n): ReDim hi(1 To n): ReDim lo(1 To n)
    ReDim out(0 To n, 1 To 2)
    data = src.Resize(n + 1).Value
    out(0, 1) = "항목"
    If header Then out(0, 1) = data(1, keyCol): labelText = EX_Text(data(1, valCol)) & " " & labelText
    out(0, 2) = labelText
    For i = IIf(header, 2, 1) To n
        k = Trim$(EX_Text(data(i, keyCol)))
        If Len(k) > 0 Then
            If Not keys.Exists(k) Then
                keys.Add k, keys.Count + 1
                out(keys.Count, 1) = EX_Safe(data(i, keyCol))
            End If
            r = keys(k)
            cnt(r) = cnt(r) + 1
            v = data(i, valCol)
            If Not IsError(v) Then
                If VarType(v) <> vbString And VarType(v) <> vbBoolean And Not IsEmpty(v) Then
                    v = CDbl(v)
                    If nums(r) = 0 Or v > hi(r) Then hi(r) = v
                    If nums(r) = 0 Or v < lo(r) Then lo(r) = v
                    nums(r) = nums(r) + 1
                    total(r) = total(r) + v
                End If
            End If
        End If
    Next i
    For r = 1 To keys.Count
        Select Case func
            Case "sum": out(r, 2) = total(r)
            Case "count": out(r, 2) = cnt(r)
            Case "average": If nums(r) > 0 Then out(r, 2) = total(r) / nums(r) Else out(r, 2) = 0
            Case "max": out(r, 2) = hi(r)
            Case "min": out(r, 2) = lo(r)
        End Select
    Next r
    ' 이전 집계 결과(이어진 행)를 지운다.
    Set dst = dst.Cells(1, 1)
    i = 0
    Do While Not IsEmpty(dst.Offset(i, 0).Value)
        i = i + 1
    Loop
    If i > 0 Then dst.Resize(i, 2).ClearContents
    dst.Resize(keys.Count + 1, 2).Value = out
End Sub
"######,
    ),
    (
        "EX_MonthSummary",
        r######"
' keyCol 값별, 달별로 valCol을 집계해 dst부터 표로 적는다. 1~12월 뒤와 맨 아래에 합계를 둔다. yearText가 비었으면 모든 해를 더한다.
Private Sub EX_MonthSummary(ByVal src As Range, ByVal keyCol As Long, ByVal valCol As Long, ByVal func As String, _
        ByVal header As Boolean, ByVal dst As Range, ByVal dateCol As Long, ByVal yearText As String)
    Dim keys As Object, data As Variant, out() As Variant, cnt() As Long, labelText As String, k As String, dated As Boolean
    Dim v As Variant, d As Variant, r As Variant, c As Variant, i As Long, n As Long, yr As Long
    yr = Val(Trim$(yearText))
    If yr = 0 And Len(Trim$(yearText)) > 0 Then Err.Raise vbObjectError + 7, , "집계할 해를 숫자로 적으세요: " & yearText
    If yr > 0 And yr < 100 Then yr = yr + 2000
    Select Case func
        Case "average": labelText = "평균"
        Case "max": labelText = "최댓값"
        Case "min": labelText = "최솟값"
        Case Else: labelText = "합계"
    End Select
    Set keys = CreateObject("Scripting.Dictionary")
    n = src.Rows.Count
    data = src.Resize(n + 1).Value
    ReDim out(0 To n + 1, 1 To 14): ReDim cnt(0 To n + 1, 1 To 14)
    For i = IIf(header, 2, 1) To n
        k = Trim$(EX_Text(data(i, keyCol)))
        d = EX_Day(data(i, dateCol))
        If Not IsEmpty(d) Then dated = True: If yr > 0 And Year(d) <> yr Then d = Empty
        If Len(k) > 0 And Not IsEmpty(d) Then
            If Not keys.Exists(k) Then
                keys.Add k, keys.Count + 1
                out(keys.Count, 1) = EX_Safe(data(i, keyCol))
            End If
            v = data(i, valCol)
            If func = "count" Then
                v = 1#
            ElseIf IsError(v) Or IsEmpty(v) Or VarType(v) = vbString Or VarType(v) = vbBoolean Then
                v = Empty
            End If
            If Not IsEmpty(v) Then
                For Each r In Array(keys(k), 0) ' 맨 아래 합계 줄은 0행에 모은다.
                    For Each c In Array(Month(d) + 1, 14)
                        cnt(r, c) = cnt(r, c) + 1
                        If func = "max" Or func = "min" Then
                            If cnt(r, c) = 1 Or (CDbl(v) > out(r, c)) = (func = "max") Then out(r, c) = CDbl(v)
                        Else
                            out(r, c) = out(r, c) + CDbl(v)
                        End If
                    Next c
                Next r
            End If
        End If
    Next i
    If Not dated Then Err.Raise vbObjectError + 7, , "월별로 나눌 열에 날짜가 없습니다. 날짜가 든 열을 고르세요."
    n = keys.Count + 1
    For i = 2 To 14
        For r = 0 To keys.Count
            If func = "average" And cnt(r, i) > 0 Then out(r, i) = out(r, i) / cnt(r, i)
        Next r
        out(n, i) = out(0, i)
        out(0, i) = IIf(i = 14, labelText, i - 1 & "월")
    Next i
    out(n, 1) = labelText
    If header Then out(0, 1) = EX_Safe(data(1, keyCol)) Else out(0, 1) = "항목"
    ' 이전 집계 결과(이어진 행)를 지운다.
    Set dst = dst.Cells(1, 1)
    i = 0
    Do While Not IsEmpty(dst.Offset(i, 0).Value)
        i = i + 1
    Loop
    If i > 0 Then dst.Resize(i, 14).ClearContents
    dst.Resize(n + 1, 14).Value = out
End Sub
"######,
    ),
    (
        "EX_Day",
        r######"
' 날짜, 날짜로 읽히는 글자, 20260105 같은 숫자를 날짜로 돌려준다. 날짜가 아니면 Empty
Private Function EX_Day(ByVal v As Variant) As Variant
    Dim f As String
    If VarType(v) = vbDate Then EX_Day = v: Exit Function
    If VarType(v) = vbDouble Then If v = Int(v) And v >= 19010101 And v <= 99991231 Then v = CStr(v)
    If VarType(v) <> vbString Then Exit Function
    v = EX_TextDate(v, f)
    If f Like "y*" Then EX_Day = CDate(v)
End Function
"######,
    ),
    (
        "EX_TotalRow",
        r######"
' rng 아래에 cols열들의 합계 줄을 넣는다. 합계 줄이 이미 있으면 그 줄의 수식을 고친다. 표(Ctrl+T)에는 표의 요약 행을 쓴다.
Private Sub EX_TotalRow(ByVal rng As Range, ByVal cols As Variant, ByVal header As Boolean)
    Dim tbl As Range, line As Range, c As Variant, t As String, f As String
    Dim first As Long, last As Long, bottom As Long, at As Long, r As Long, named As Long, n As Long
    first = rng.Row + IIf(header, 1, 0)
    last = rng.Row + rng.Rows.Count - 1
    If last < first Then Exit Sub ' 데이터가 없다.
    If Not rng.ListObject Is Nothing Then
        With rng.ListObject
            ' 표 안에 합계 줄을 직접 적어 두었으면 아래에서 그 줄을 고친다.
            If .ShowTotals Or Len(EX_TotalName(.Range.Rows(EX_Last(.Range, True) - .Range.Row + 1))) = 0 Then
                If Not .ShowTotals Then
                    .ShowTotals = True
                    .ListColumns(.ListColumns.Count).TotalsCalculation = xlTotalsCalculationNone
                    .TotalsRowRange.Cells(1, 1).Value = "합계"
                End If
                For Each c In cols
                    .ListColumns(rng.Column + c - .Range.Column).TotalsCalculation = xlTotalsCalculationSum
                Next c
                Exit Sub
            End If
        End With
    End If
    ' 빈 행을 건너뛰며 이어진 합계 줄을 찾는다. 소계와 평균 줄은 그대로 둔다. '수입 계'와 '지출 계'처럼 이름이 붙은 줄만 여럿이면 새로 넣는다.
    Set tbl = EX_Table(rng)
    For r = last + 1 To tbl.Row + tbl.Rows.Count - 1
        Set line = tbl.Rows(r - tbl.Row + 1)
        t = EX_TotalName(line)
        If Len(t) = 0 Then
            If Application.WorksheetFunction.CountA(line) > 0 Then Exit For
        Else
            If bottom = 0 Then bottom = r - 1
            last = r
            If InStr("/합계/총계/총합계/계/총액/총금액/total/grandtotal/", "/" & Replace(t, "~", "") & "/") > 0 Then
                If Left$(t, 1) = "~" Then named = r: n = n + 1 Else at = r
            End If
        End If
    Next r
    If at = 0 And n = 1 Then at = named
    If bottom = 0 Then bottom = last
    If at = 0 Then
        at = last + 1
        Set line = rng.Rows(1).Offset(at - rng.Row)
        If Application.WorksheetFunction.CountA(line) > 0 Then Err.Raise vbObjectError + 10, , at & "행에 다른 내용이 있어 합계 줄을 넣을 수 없습니다."
        On Error Resume Next ' 병합한 칸이 걸려 있으면 윗줄의 모양을 따르지 않는다.
        line.Offset(-1).AutoFill Destination:=line.Offset(-1).Resize(2), Type:=xlFillFormats
        line.FormatConditions.Delete
        On Error GoTo 0
        line.Font.Bold = True
        line.Interior.Color = RGB(242, 242, 242)
        line.Cells(1, 1).Value = "합계"
    End If
    For Each c In cols
        With rng.Cells(1, c).Offset(at - rng.Row)
            If .NumberFormat = "General" Then .NumberFormat = rng.Cells(rng.Rows.Count, c).NumberFormat
            t = Split(.Address(True, False), "$")(0)
            f = "=SUM("
            If .Formula Like "=SUBTOTAL(9,*" Or .Formula Like "=SUBTOTAL(109,*" Then f = Left$(.Formula, InStr(.Formula, ",")) ' 표 가운데의 부분합을 두 번 더하지 않는다.
            EX_Formula .Cells(1, 1), f & t & first & ":" & t & bottom & ")"
            If .Text Like "[#]*" Then .Columns.AutoFit
        End With
    Next c
End Sub
"######,
    ),
    (
        "EX_Chart",
        r######"
' 같은 자리에 이 매크로가 만든 차트가 있으면 새로 바꾼다.
Private Sub EX_Chart(ByVal src As Range, ByVal at As Range, ByVal kind As Long, ByVal titleText As String)
    Dim ws As Worksheet, co As ChartObject, i As Long, chartName As String
    Set ws = at.Worksheet
    chartName = "EX_" & at.Address(False, False)
    For i = ws.ChartObjects.Count To 1 Step -1
        If ws.ChartObjects(i).Name = chartName Then ws.ChartObjects(i).Delete
    Next i
    Set co = ws.ChartObjects.Add(at.Left, at.Top, 480, 288)
    co.Name = chartName
    co.Chart.ChartType = kind
    co.Chart.SetSourceData src
    ' 막대의 길이로 비교하므로 축이 0보다 큰 값에서 시작하면 차이가 부풀려 보인다.
    If kind = xlColumnClustered Or kind = xlBarClustered Then
        If co.Chart.HasAxis(xlValue) Then
            If co.Chart.Axes(xlValue).MinimumScale > 0 Then co.Chart.Axes(xlValue).MinimumScale = 0
        End If
    End If
    co.Chart.HasTitle = (Len(titleText) > 0)
    If Len(titleText) > 0 Then co.Chart.ChartTitle.Text = titleText
End Sub
"######,
    ),
    (
        "EX_MergeSheets",
        r######"
' skip에 적은 것을 뺀 다른 모든 시트에서 top행부터의 데이터를 한 시트에 이어 붙인다. header면 제목 행은 한 번만 넣는다.
Private Sub EX_MergeSheets(ByVal wb As Workbook, ByVal dstName As String, ByVal header As Boolean, ByVal top As Long, ByVal skip As Variant)
    Dim dst As Worksheet, sh As Worksheet, src As Range, names As New Collection, s As Variant, at As Long, wanted As Boolean
    Set dst = EX_AddSheet(wb, dstName, "clear")
    at = 1
    For Each sh In wb.Worksheets
        wanted = sh.Name <> dst.Name
        For Each s In skip
            If StrComp(sh.Name, s, vbTextCompare) = 0 Then wanted = False
        Next s
        If wanted Then
            EX_ShowAll sh
            Set src = EX_From(sh, top, header, names)
            If Not src Is Nothing Then at = EX_Append(dst.Cells(1, 1), at, src, header, names)
        End If
    Next sh
End Sub
"######,
    ),
    (
        "EX_From",
        r######"
' top행부터 마지막 셀까지. 거기에 아무것도 없으면 Nothing. header면 앞의 빈 열은 빼고, names와 같은 제목이 다른 행에 있으면 그 행부터다.
Private Function EX_From(ByVal ws As Worksheet, ByVal top As Long, ByVal header As Boolean, ByVal names As Collection) As Range
    Dim rng As Range, last As Long, at As Long
    If header Then at = EX_TitleRow(ws, names)
    If at > 0 Then top = at
    If EX_Last(ws.Cells, True) < top Then Exit Function
    last = EX_DataRow(EX_Range(ws, "*"))
    If last < top Then Exit Function
    Set rng = ws.Range(ws.Cells(top, 1), ws.Cells(last, EX_LastUsed(ws, False)))
    Do While header And rng.Columns.Count > 1
        If Application.WorksheetFunction.CountA(rng.Columns(1)) > 0 Then Exit Do
        Set rng = rng.Offset(0, 1).Resize(, rng.Columns.Count - 1)
    Loop
    Set EX_From = rng
End Function
"######,
    ),
    (
        "EX_Append",
        r######"
' src를 dst의 at번째 행부터 이어 붙이고 다음 빈 행을 돌려준다. header면 제목이 같은 열끼리 맞추고 처음 보는 제목은 새 열로 넣는다.
' names에는 지금까지 적은 제목을 모은다.
Private Function EX_Append(ByVal dst As Range, ByVal at As Long, ByVal src As Range, ByVal header As Boolean, ByVal names As Collection) As Long
    Dim map() As Long, taken() As Boolean, t As String, c As Long, k As Long, cols As Long, n As Long, moved As Boolean
    cols = src.Columns.Count
    n = src.Rows.Count
    If header Then
        n = n - 1
        ReDim map(1 To cols): ReDim taken(1 To names.Count + cols)
        For c = 1 To cols
            t = Trim$(EX_Text(src.Cells(1, c).Value))
            ' 같은 자리의 제목을 먼저 보고, 다르면 앞에서부터 찾는다. 같은 제목이 여러 번 나오면 차례로 짝짓는다.
            If c <= names.Count Then If names(c) = t And Not taken(c) Then map(c) = c
            For k = 1 To names.Count
                If map(c) > 0 Then Exit For
                If names(k) = t And Not taken(k) Then map(c) = k
            Next k
            If map(c) = 0 Then
                names.Add t
                map(c) = names.Count
                EX_Values src.Cells(1, c), dst.Offset(0, names.Count - 1)
            End If
            taken(map(c)) = True
            If map(c) <> c Then moved = True
        Next c
        If at = 1 Then at = 2
        If n > 0 Then Set src = src.Offset(1).Resize(n)
    End If
    EX_Append = at + n
    If n = 0 Then Exit Function
    If Not moved Then EX_Values src, dst.Offset(at - 1): Exit Function
    For c = 1 To cols
        EX_Values src.Columns(c), dst.Offset(at - 1, map(c) - 1)
    Next c
End Function
"######,
    ),
    (
        "EX_MergeFiles",
        r######"
' 폴더의 엑셀 파일(xlsx, xlsm, xlsb, xls, csv)을 차례로 읽어 dstName 시트에 이어 붙이고 파일 수를 돌려준다.
' folder를 비우면 문서와 같은 폴더, 이름만 적으면 그 안의 폴더다. withName이면 첫 열에 파일 이름을 적는다. top행부터 읽는다.
Private Function EX_MergeFiles(ByVal wb As Workbook, ByVal folder As String, ByVal dstName As String, _
        ByVal header As Boolean, ByVal allSheets As Boolean, ByVal withName As Boolean, ByVal top As Long) As Long
    Dim files As New Collection, names As New Collection, dst As Worksheet, book As Workbook, b As Workbook, sh As Worksheet, src As Range
    Dim f As Variant, base As String, label As String, failed As String, at As Long, first As Long, security As Long, mine As Boolean
    If Not (folder Like "?:\*" Or folder Like "\\*") Then
        base = EX_Folder(wb)
        If Len(base) = 0 Then Err.Raise vbObjectError + 8, , "문서를 먼저 저장하세요. 합칠 파일은 문서와 같은 폴더를 기준으로 찾습니다."
        folder = base & "\" & folder
    End If
    If Right$(folder, 1) <> "\" Then folder = folder & "\"
    If Len(Dir$(folder, vbDirectory)) = 0 Then Err.Raise vbObjectError + 8, , "폴더를 찾을 수 없습니다: " & folder
    f = Dir$(folder & "*.*")
    Do While Len(f) > 0
        If (LCase$(f) Like "*.xls" Or LCase$(f) Like "*.xls[xmb]" Or LCase$(f) Like "*.csv") And Left$(f, 2) <> "~$" Then
            ' 이 문서 자신은 뺀다. (매크로를 넣기 전의 .xlsx도 이름이 같다)
            If StrComp(EX_BaseName(f), EX_BaseName(wb.Name), vbTextCompare) <> 0 Then EX_AddSorted files, f
        End If
        f = Dir$()
    Loop
    If files.Count = 0 Then Err.Raise vbObjectError + 8, , "합칠 엑셀 파일이 없습니다: " & folder
    Set dst = EX_AddSheet(wb, dstName, "clear")
    If withName And header Then dst.Cells(1, 1).Value = "파일"
    at = 1
    security = Application.AutomationSecurity
    Application.AutomationSecurity = 3 ' 읽는 파일에 든 매크로는 실행하지 않는다.
    On Error GoTo Failure
    For Each f In files
        Set book = Nothing
        For Each b In Workbooks
            If StrComp(b.Name, f, vbTextCompare) = 0 Then Set book = b
        Next b
        If book Is Nothing Then
            If LCase$(f) Like "*.csv" Then
                Set book = EX_OpenCsv(folder & f)
            Else
                ' 암호를 주면 암호 창이 뜨는 대신 오류가 난다. 암호가 없는 파일에는 영향이 없다.
                Set book = Workbooks.Open(Filename:=folder & f, UpdateLinks:=0, ReadOnly:=True, Password:="-", AddToMru:=False)
            End If
            mine = True
        End If
        For Each sh In book.Worksheets
            If sh.Visible = xlSheetVisible Then
                EX_ShowAll sh
                Set src = EX_From(sh, top, header, names)
                If Not src Is Nothing Then
                    first = IIf(header And at = 1, 2, at)
                    at = EX_Append(dst.Cells(1, IIf(withName, 2, 1)), at, src, header, names)
                    label = EX_BaseName(f) & IIf(allSheets, " / " & sh.Name, "")
                    If withName And at > first Then dst.Cells(first, 1).Resize(at - first).Value = EX_Safe(label)
                End If
                If Not allSheets Then Exit For
            End If
        Next sh
        If mine Then book.Close SaveChanges:=False
        mine = False
        EX_MergeFiles = EX_MergeFiles + 1
    Next f
Finish:
    On Error Resume Next
    If mine Then book.Close SaveChanges:=False
    Application.AutomationSecurity = security
    wb.Activate
    On Error GoTo 0
    If Len(failed) > 0 Then Err.Raise vbObjectError + 9, , failed
    Exit Function
Failure:
    failed = "'" & f & "' 파일을 합치지 못했습니다. " & Err.Description
    Resume Finish
End Function
"######,
    ),
    (
        "EX_OpenCsv",
        r######"
' CSV를 읽어 시트 하나짜리 새 문서로 돌려준다.
' Excel로 바로 열면 한글이 깨지거나(UTF-8) 007이 7로, 1/2이 날짜로 바뀌어서 직접 읽는다.
Private Function EX_OpenCsv(ByVal path As String) As Workbook
    Dim s As String, sep As String, cell As String, f As String, shown As String, errText As String, data() As Variant
    Dim at As Long, r As Long, c As Long, rowCount As Long, colCount As Long, first As Long, pass As Long, code As Boolean, last As Boolean
    s = Replace(Replace(EX_ReadText(path), vbCrLf, vbLf), vbCr, vbLf)
    ' 첫 행에 쉼표가 없으면 탭이나 ;로 나눈 것으로 본다.
    f = Left$(s, InStr(s & vbLf, vbLf) - 1)
    sep = ","
    If InStr(f, ",") = 0 Then sep = IIf(InStr(f, vbTab) > 0, vbTab, IIf(InStr(f, ";") > 0, ";", ","))
    For pass = 1 To 2 ' 크기를 먼저 세고 채운다.
        at = 1: r = 1: c = 0
        Do While at <= Len(s)
            c = c + 1
            last = EX_CsvCell(s, at, sep, cell)
            If pass = 2 Then data(r, c) = cell
            If c > colCount Then colCount = c
            rowCount = r
            If last Then r = r + 1: c = 0
        Loop
        If pass = 1 And rowCount > 0 Then ReDim data(1 To rowCount, 1 To colCount)
    Next pass
    Set EX_OpenCsv = Workbooks.Add(xlWBATWorksheet)
    On Error GoTo Failure
    With EX_OpenCsv.Worksheets(1)
        .Name = EX_SheetName(EX_BaseName(Mid$(path, InStrRev(path, "\") + 1)))
        For c = 1 To colCount
            ' 같은 열에서 007은 글자, 123은 숫자가 되면 찾기와 정렬이 어긋난다.
            code = False
            For r = 1 To rowCount
                If EX_IsCode(data(r, c)) Then code = True: Exit For
            Next r
            first = 1
            shown = "General"
            For r = 1 To rowCount
                data(r, c) = EX_CsvValue(data(r, c), code, f)
                If f = "General" And shown = "#,##0" Then f = shown
                ' 표시 형식이 같은 칸은 한꺼번에 바꾼다. 글자와 빈칸은 형식을 가리지 않는다.
                If Len(f) > 0 And f <> shown Then
                    If shown <> "General" Then .Range(.Cells(first, c), .Cells(r - 1, c)).NumberFormat = shown
                    first = r
                    shown = f
                End If
            Next r
            If shown <> "General" Then .Range(.Cells(first, c), .Cells(rowCount, c)).NumberFormat = shown
        Next c
        If rowCount > 0 Then .Cells(1, 1).Resize(rowCount, colCount).Value2 = data
    End With
    Exit Function
Failure:
    errText = Err.Description
    On Error Resume Next
    EX_OpenCsv.Close SaveChanges:=False
    On Error GoTo 0
    Err.Raise vbObjectError + 9, , errText
End Function
"######,
    ),
    (
        "EX_ReadText",
        r######"
' 글자 파일을 읽는다. UTF-8이 아니면 한국어 Windows의 글자(CP949)로 본다.
Private Function EX_ReadText(ByVal path As String) As String
    Dim b() As Byte, n As Integer
    n = FreeFile
    Open path For Binary Access Read Shared As #n
    If LOF(n) > 0 Then
        ReDim b(LOF(n) - 1)
        Get #n, , b
    Else
        ReDim b(0)
        b(0) = 10
    End If
    Close #n
    If UBound(b) > 0 Then
        If b(0) = &HFF And b(1) = &HFE Then EX_ReadText = b: EX_ReadText = Mid$(EX_ReadText, 2): Exit Function
    End If
    If Not EX_Utf8(b, EX_ReadText) Then EX_ReadText = StrConv(b, vbUnicode, 1042)
End Function
"######,
    ),
    (
        "EX_Utf8",
        r######"
' UTF-8로 풀어 text에 담는다. UTF-8이 아니면 False
Private Function EX_Utf8(ByRef b() As Byte, ByRef text As String) As Boolean
    Dim out() As Byte, i As Long, n As Long, k As Long, code As Long, more As Long
    ReDim out(2 * UBound(b) + 1)
    If UBound(b) > 1 Then If b(0) = &HEF And b(1) = &HBB And b(2) = &HBF Then i = 3
    Do While i <= UBound(b)
        code = b(i)
        Select Case code
            Case Is < &H80: more = 0
            Case &HC2 To &HDF: more = 1: code = code And &H1F
            Case &HE0 To &HEF: more = 2: code = code And &HF
            Case &HF0 To &HF4: more = 3: code = code And 7
            Case Else: Exit Function
        End Select
        If i + more > UBound(b) Then Exit Function
        For k = i + 1 To i + more
            If (b(k) And &HC0) <> &H80 Then Exit Function
            code = code * 64 + (b(k) And &H3F)
        Next k
        i = i + more + 1
        If code > 65535 Then ' 그림 글자는 두 자리로 나눠 담는다.
            code = code - 65536
            out(n) = (code \ 1024) And 255
            out(n + 1) = 216 + code \ 262144
            n = n + 2
            code = 56320 + (code And 1023)
        End If
        out(n) = code And 255
        out(n + 1) = code \ 256
        n = n + 2
    Loop
    If n > 0 Then
        ReDim Preserve out(n - 1)
        text = out
    End If
    EX_Utf8 = True
End Function
"######,
    ),
    (
        "EX_CsvCell",
        r######"
' at 자리에서 한 칸을 읽고 at을 다음 칸으로 옮긴다. 행의 마지막 칸이면 True
Private Function EX_CsvCell(ByRef s As String, ByRef at As Long, ByVal sep As String, ByRef cell As String) As Boolean
    Dim c As String, first As Long, quoted As Boolean
    cell = ""
    first = at
    Do
        c = Mid$(s, at, 1)
        If Len(c) = 0 Or (Not quoted And (c = sep Or c = vbLf)) Then
            cell = cell & Mid$(s, first, at - first)
            at = at + 1
            EX_CsvCell = c <> sep
            Exit Function
        ElseIf c = """" And quoted Then
            cell = cell & Mid$(s, first, at - first)
            If Mid$(s, at + 1, 1) = """" Then
                cell = cell & """"
                at = at + 1
            Else
                quoted = False
            End If
            first = at + 1
        ElseIf c = """" And first = at And Len(cell) = 0 Then
            quoted = True
            first = at + 1
        End If
        at = at + 1
    Loop
End Function
"######,
    ),
    (
        "EX_IsCode",
        r######"
' 숫자로 바꾸면 다른 번호가 되는 글자인지: 0으로 시작하거나 Excel이 담지 못하는 16자리 이상
Private Function EX_IsCode(ByVal s As String) As Boolean
    s = Trim$(s)
    If Not s Like "*[!0-9]*" Then EX_IsCode = Len(s) > 15 Or s Like "0*[1-9]*"
End Function
"######,
    ),
    (
        "EX_CsvValue",
        r######"
' CSV 한 칸의 글자를 숫자, 날짜, 글자 가운데 알맞은 값으로 바꾼다. f에는 표시 형식을 담는다(글자면 비움).
' code면 숫자만 든 번호도 글자로 둔다.
Private Function EX_CsvValue(ByVal s As String, ByVal code As Boolean, ByRef f As String) As Variant
    Dim t As String
    f = ""
    If Len(s) = 0 Then Exit Function
    t = Trim$(s)
    If t Like "=""*""" Then ' ="007"은 숫자로 바뀌지 말라고 붙인 꼴이다.
        If InStr(3, t, """") = Len(t) Then EX_CsvValue = "'" & Mid$(t, 3, Len(t) - 3): Exit Function
    End If
    If LCase$(t) = "true" Or LCase$(t) = "false" Then EX_CsvValue = (LCase$(t) = "true"): Exit Function
    If t Like "[-+.0-9오]*" Then
        EX_CsvValue = EX_CsvNumber(t, code, f)
        If IsEmpty(EX_CsvValue) Then EX_CsvValue = EX_CsvDate(t, f)
    End If
    If IsEmpty(EX_CsvValue) Then EX_CsvValue = EX_Safe(s)
End Function
"######,
    ),
    (
        "EX_CsvNumber",
        r######"
' 1,200이나 -3.5, 12% 꼴이면 숫자로, 아니면 Empty
Private Function EX_CsvNumber(ByVal t As String, ByVal code As Boolean, ByRef f As String) As Variant
    Dim n As String, whole As String, plain As String, part() As String, percent As Boolean, decimals As Boolean
    percent = Right$(t, 1) = "%"
    n = IIf(percent, Left$(t, Len(t) + percent), t)
    If n Like "+*" And Len(n) <= 8 Then n = Mid$(n, 2) ' +82로 시작하는 전화번호는 숫자가 아니다.
    whole = IIf(n Like "-*", Mid$(n, 2), n)
    If LCase$(whole) Like "*e*" Then
        ' 부호가 없는 1E5는 제품 번호일 수 있다.
        part = Split(LCase$(whole), "e", 2)
        If percent Or Not part(1) Like "[+-]#*" Or Mid$(part(1), 2) Like "*[!0-9]*" Then Exit Function
        If Not part(0) Like "#*" Or Not part(0) Like "*#" Or part(0) Like "*[!0-9.]*" Or part(0) Like "*.*.*" Then Exit Function
        EX_CsvNumber = Val(n)
        f = "General"
        Exit Function
    End If
    part = Split(whole & " ", ".", 2)
    decimals = UBound(part) = 1
    If decimals Then If Not part(1) Like "#* " Or part(1) Like "*[!0-9]* " Then Exit Function
    whole = Trim$(part(0))
    plain = Replace(whole, ",", "")
    If plain Like "*[!0-9]*" Or plain Like "0?*" Then Exit Function
    If Len(plain) = 0 And (Len(whole) > 0 Or Not decimals) Then Exit Function
    If Len(plain) > 15 And Not decimals Then Exit Function
    If code And Not t Like "*[!0-9]*" Then Exit Function
    If plain <> whole Then If Format$(CDbl(plain), "#,##0") <> whole Then Exit Function
    EX_CsvNumber = Val(Replace(n, ",", "")) / IIf(percent, 100, 1)
    f = IIf(percent, "0", IIf(plain <> whole, "#,##0", "General"))
    If decimals And f <> "General" Then f = f & ".00"
    If percent Then f = f & "%"
End Function
"######,
    ),
    (
        "EX_CsvDate",
        r######"
' 2026-01-05, 2026/1/5 09:30, 2026-01-05 오후 3:20:11, 9:30 꼴이면 날짜 값으로, 아니면 Empty
Private Function EX_CsvDate(ByVal t As String, ByRef f As String) As Variant
    Dim part() As String, d As Double, sec As Double, h As Long, half As Long
    If t Like "####*" Then
        part = Split(Replace(Split(t, " ")(0), "/", "-"), "-")
        If UBound(part) <> 2 Then Exit Function
        If Len(part(0)) <> 4 Or Not (part(1) Like "#" Or part(1) Like "##") Or Not (part(2) Like "#" Or part(2) Like "##") Then Exit Function
        If part(0) < "1901" Then Exit Function
        d = DateSerial(part(0), part(1), part(2))
        If Month(d) <> Val(part(1)) Or Day(d) <> Val(part(2)) Then Exit Function
        f = "yyyy-mm-dd"
        t = Trim$(Mid$(t, Len(Split(t, " ")(0)) + 1))
        If Len(t) = 0 Then EX_CsvDate = d: Exit Function
        f = f & " "
    End If
    If t Like "오[전후] *" Then half = IIf(t Like "오후*", 2, 1): t = Mid$(t, 4)
    part = Split(t, ":")
    h = -1
    If UBound(part) = 1 Or UBound(part) = 2 Then If (part(0) Like "#" Or part(0) Like "##") And part(1) Like "[0-5]#" Then h = part(0)
    If h >= 0 And UBound(part) = 2 Then
        If Not (part(2) Like "[0-5]#" Or part(2) Like "[0-5]#.#*") Or part(2) Like "*.*[!0-9]*" Then h = -1 Else sec = Val(part(2))
    End If
    If half > 0 Then h = IIf(h >= 1 And h <= 12, h Mod 12 + (half - 1) * 12, -1)
    If h < 0 Or h > 23 Then f = "": Exit Function
    EX_CsvDate = d + (h * 3600# + part(1) * 60 + sec) / 86400
    f = f & IIf(Len(f) > 0 Or Len(part(0)) = 2, "hh", "h") & ":mm" & IIf(UBound(part) = 2, ":ss", "")
End Function
"######,
    ),
    (
        "EX_AddSorted",
        r######"
' 이름 순서에 맞는 자리에 넣는다. 숫자는 크기로 견주어 2월이 10월보다 앞선다.
Private Sub EX_AddSorted(ByVal list As Collection, ByVal item As String)
    Dim i As Long
    For i = 1 To list.Count
        If StrComp(EX_NameKey(item), EX_NameKey(list(i)), vbTextCompare) < 0 Then list.Add item, Before:=i: Exit Sub
    Next i
    list.Add item
End Sub
"######,
    ),
    (
        "EX_NameKey",
        r######"
' 숫자마다 앞에 0을 채워 열 자리로 맞춘 이름
Private Function EX_NameKey(ByVal s As String) As String
    Dim i As Long, digits As String
    For i = 1 To Len(s) + 1
        If Mid$(s, i, 1) Like "#" Then
            digits = digits & Mid$(s, i, 1)
        Else
            If Len(digits) > 0 Then EX_NameKey = EX_NameKey & String$(IIf(Len(digits) < 10, 10 - Len(digits), 0), "0") & digits
            EX_NameKey = EX_NameKey & Mid$(s, i, 1)
            digits = ""
        End If
    Next i
End Function
"######,
    ),
    (
        "EX_BaseName",
        r######"
' 확장자를 뺀 파일 이름
Private Function EX_BaseName(ByVal fileName As String) As String
    EX_BaseName = fileName
    If InStrRev(fileName, ".") > 1 Then EX_BaseName = Left$(fileName, InStrRev(fileName, ".") - 1)
End Function
"######,
    ),
    (
        "EX_Folder",
        r######"
' 문서가 든 폴더. OneDrive 문서는 인터넷 주소로 나오므로 이 컴퓨터에 동기화된 폴더를 찾는다. 모르면 빈 글자.
Private Function EX_Folder(ByVal wb As Workbook) As String
    Dim part() As String, root As Variant, path As String, found As String, i As Long, k As Long
    If Not LCase$(wb.Path) Like "http*" Then EX_Folder = wb.Path: Exit Function
    part = Split(Replace(wb.Path, "%20", " "), "/")
    On Error Resume Next
    For Each root In Array(Environ$("OneDriveConsumer"), Environ$("OneDriveCommercial"), Environ$("OneDrive"))
        ' 주소 앞부분(서버, 계정)의 길이는 서비스마다 다르므로 하나씩 줄이며 문서가 있는 곳을 찾는다.
        For i = 3 To UBound(part) + 1
            path = root
            For k = i To UBound(part)
                path = path & "\" & part(k)
            Next k
            found = ""
            If Len(root) > 0 Then found = Dir$(path & "\" & wb.Name)
            If Len(found) > 0 Then EX_Folder = path: Exit Function
        Next i
    Next root
End Function
"######,
    ),
    (
        "EX_SheetName",
        r######"
' 시트 이름에 쓸 수 없는 글자를 바꾸고 31자로 자른다.
Private Function EX_SheetName(ByVal s As String) As String
    Dim c As Variant
    For Each c In Array("\", "/", "?", "*", "[", "]", ":", "'")
        s = Replace(s, c, "_")
    Next c
    EX_SheetName = Left$(Trim$(s), 31)
End Function
"######,
    ),
    (
        "EX_SplitByColumn",
        r######"
' 첫 행을 제목으로 보고, keyCol 값마다 시트를 만들어 행을 나눠 담는다. 같은 이름의 시트는 비우고 다시 채운다.
Private Sub EX_SplitByColumn(ByVal wb As Workbook, ByVal src As Range, ByVal keyCol As Long, ByVal prefix As String)
    Dim groups As Object, names As Object, data As Variant, key As Variant, i As Long, sheetName As String, dst As Worksheet
    If src.Rows.Count < 2 Then Exit Sub
    Set groups = CreateObject("Scripting.Dictionary")
    Set names = CreateObject("Scripting.Dictionary")
    data = src.Resize(, src.Columns.Count + 1).Value
    For i = 2 To src.Rows.Count
        If Len(Trim$(EX_Text(data(i, keyCol)))) > 0 Then
            sheetName = EX_SheetName(prefix & Trim$(EX_Text(data(i, keyCol))))
            If StrComp(sheetName, src.Worksheet.Name, vbTextCompare) = 0 Then
                Err.Raise vbObjectError + 4, , "나눌 시트 이름이 원본 시트와 같습니다: " & sheetName
            End If
            If Not groups.Exists(LCase$(sheetName)) Then
                groups.Add LCase$(sheetName), New Collection
                names.Add LCase$(sheetName), sheetName
            End If
            groups(LCase$(sheetName)).Add i
        End If
    Next i
    For Each key In groups.Keys
        Set dst = EX_AddSheet(wb, names(key), "clear")
        EX_Values src.Rows(1), dst.Cells(1, 1)
        EX_PutRows src, groups(key), dst, 2
        dst.Columns.AutoFit
    Next key
    src.Worksheet.Activate
End Sub
"######,
    ),
    (
        "EX_ExportPdf",
        r######"
' 문서와 같은 폴더에 PDF로 저장한다. 열이 여러 쪽으로 나뉘지 않게 너비를 한 쪽에 맞추고, 저장한 뒤 쪽 설정을 되돌린다.
Private Sub EX_ExportPdf(ByVal wb As Workbook, ByVal ws As Worksheet, ByVal fileName As String, ByVal landscape As Boolean)
    Dim path As String, zoom As Variant, turn As Variant, shown As Long, errNumber As Long, errText As String
    path = EX_OutPath(wb, fileName, "pdf")
    shown = ws.Visible
    ' 프린터가 없으면 쪽 설정을 바꿀 수 없다. 그때는 지금 설정대로 저장한다.
    On Error Resume Next
    If shown <> xlSheetVisible Then ws.Visible = xlSheetVisible
    zoom = ws.PageSetup.Zoom
    turn = ws.PageSetup.Orientation
    If VarType(zoom) <> vbBoolean Then
        ws.PageSetup.Zoom = False
        ws.PageSetup.FitToPagesWide = 1
        ws.PageSetup.FitToPagesTall = False
    End If
    If landscape Then ws.PageSetup.Orientation = xlLandscape
    Err.Clear
    ws.ExportAsFixedFormat Type:=xlTypePDF, Filename:=path, OpenAfterPublish:=False
    errNumber = Err.Number
    errText = Err.Description
    If VarType(zoom) <> vbBoolean Then ws.PageSetup.Zoom = zoom
    If landscape Then ws.PageSetup.Orientation = turn
    If shown <> xlSheetVisible Then ws.Visible = shown
    On Error GoTo 0
    If errNumber <> 0 Then Err.Raise errNumber, , "PDF를 저장하지 못했습니다: " & path & vbLf & errText
End Sub
"######,
    ),
    (
        "EX_SaveSheet",
        r######"
' 시트를 문서와 같은 폴더에 새 파일로 저장한다. 같은 이름의 파일은 바꾼다. 원본과 연결되지 않게 수식은 값으로 바꾼다.
Private Sub EX_SaveSheet(ByVal wb As Workbook, ByVal ws As Worksheet, ByVal fileName As String, ByVal ext As String)
    Dim book As Workbook, path As String, shown As Long, errNumber As Long, errText As String, i As Long, macro As String
    path = EX_OutPath(wb, fileName, ext)
    shown = ws.Visible
    If shown <> xlSheetVisible Then ws.Visible = xlSheetVisible
    ws.Copy
    Set book = ActiveWorkbook
    If shown <> xlSheetVisible Then ws.Visible = shown
    On Error Resume Next
    Application.DisplayAlerts = False
    EX_ShowAll book.Worksheets(1)
    ' 새 파일에는 매크로가 없으므로 실행 단추는 뺀다.
    For i = book.Worksheets(1).Shapes.Count To 1 Step -1
        macro = ""
        macro = book.Worksheets(1).Shapes(i).OnAction
        If Len(macro) > 0 Then book.Worksheets(1).Shapes(i).Delete
    Next i
    Err.Clear
    With book.Worksheets(1).UsedRange
        If IIf(IsNull(.HasFormula), True, .HasFormula) Then EX_Values .Cells, .Cells
    End With
    If Err.Number = 0 Then book.SaveAs Filename:=path, FileFormat:=IIf(ext = "csv", 62, xlOpenXMLWorkbook)
    errNumber = Err.Number
    errText = Err.Description
    book.Close SaveChanges:=False
    Application.DisplayAlerts = True
    wb.Activate
    On Error GoTo 0
    If errNumber <> 0 Then Err.Raise errNumber, , "파일을 저장하지 못했습니다: " & path & vbLf & errText
End Sub
"######,
    ),
    (
        "EX_OutPath",
        r######"
' 만든 파일을 둘 경로: 문서와 같은 폴더. 저장한 적 없는 문서면 기본 문서 폴더. 이름에 쓸 수 없는 글자는 바꾼다.
Private Function EX_OutPath(ByVal wb As Workbook, ByVal fileName As String, ByVal ext As String) As String
    Dim folder As String, c As Variant
    folder = EX_Folder(wb)
    If Len(folder) = 0 Then folder = Application.DefaultFilePath
    For Each c In Array("\", "/", "?", "*", ":", "<", ">", "|", """")
        fileName = Replace(fileName, c, "_")
    Next c
    EX_OutPath = folder & Application.PathSeparator & Trim$(fileName) & "." & ext
End Function
"######,
    ),
];

#[cfg(test)]
mod tests {
    use super::*;

    #[test]
    fn string_literals() {
        assert_eq!(lit("a\"b\nc"), "\"a\"\"b\" & vbLf & \"c\"");
        assert_eq!(lit(""), "\"\"");
        let long = lit(&"가".repeat(3000));
        assert!(long.lines().all(|l| l.chars().count() < 1000));
    }

    #[test]
    fn helper_table_names_match_code() {
        for (n, code) in HELPERS {
            assert!(code.contains(&format!(" {n}(")), "{n}");
            assert!(code.lines().all(|l| l.chars().count() < 200));
        }
    }
}
