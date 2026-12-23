//! Excel VBA 생성기

use super::*;

struct Vba;

pub fn lit(s: &str) -> String {
    // VBA 한 줄 길이 제한(1023자)을 넘지 않도록 긴 글자는 나눈다.
    let mut pieces: Vec<String> = Vec::new();
    let s = s.replace("\r\n", "\n");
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
    fn today_text(&self) -> String {
        "Format$(Date, \"yyyy-mm-dd\")".into()
    }
    fn now_text(&self) -> String {
        "Format$(Now, \"yyyy-mm-dd hh:nn\")".into()
    }
}

struct Gen {
    w: Writer,
    /// Dim 목록: (이름, 형식)
    dims: Vec<(String, &'static str)>,
    title: String,
}

pub fn generate(p: &Project) -> Generated {
    let ids = macro_idents(p);
    let mut body = String::new();
    for (m, id) in p.macros.iter().zip(&ids) {
        body.push('\n');
        body.push_str(&gen_macro(m, id));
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

fn gen_macro(m: &Macro, id: &str) -> String {
    let mut g = Gen { w: Writer::new("    "), dims: vec![], title: m.name.clone() };
    g.w.indent = 1;
    let cx = Ctx { ws: "ws".into(), row: None };
    g.steps(&m.steps, &cx);

    let mut out = String::new();
    for l in m.description.lines() {
        out.push_str(&format!("' {l}\n"));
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
    out.push_str("    Set wb = ActiveWorkbook\n    Set ws = wb.ActiveSheet\n");
    out.push_str("    Application.ScreenUpdating = False\n\n");
    out.push_str(&g.w.out);
    out.push_str("\nEX_Exit:\n    Application.CutCopyMode = False\n    Application.DisplayAlerts = True\n");
    out.push_str("    Application.ScreenUpdating = True\n    Exit Sub\nEX_Fail:\n");
    out.push_str(&format!(
        "    MsgBox \"매크로를 끝내지 못했습니다.\" & vbLf & Err.Description, vbExclamation, {}\n",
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
                    if let Part::Var(n) = p {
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
        match a {
            Action::SetValue { target, value } => {
                let (r, v) = (self.range(target, cx), self.value(value, cx));
                self.w.line(format!("{r}.Value = {v}"));
            }
            Action::SetFormula { target, formula } => {
                let (r, f) = (self.range(target, cx), text_expr(&Vba, cx, formula));
                self.w.line(format!("{r}.Formula = {f}"));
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
                    _ => {
                        let kind = if *mode == CopyMode::Values { "xlPasteValuesAndNumberFormats" } else { "xlPasteFormats" };
                        self.w.line(format!("{src}.Copy"));
                        self.w.line(format!("{dst}.PasteSpecial Paste:={kind}"));
                        self.w.line("Application.CutCopyMode = False");
                    }
                }
            }
            Action::Replace { target, find, with, whole_cell, match_case } => {
                let r = self.range(target, cx);
                let (f, t) = (text_expr(&Vba, cx, find), text_expr(&Vba, cx, with));
                self.w.line(format!("EX_Replace {r}, {f}, {t}, {}, {}", bool_(*whole_cell), bool_(*match_case)));
            }
            Action::TextTransform { target, op } => {
                let k = match op {
                    TextOp::Trim => "trim",
                    TextOp::Upper => "upper",
                    TextOp::Lower => "lower",
                    TextOp::ToNumber => "number",
                };
                let r = self.range(target, cx);
                self.w.line(format!("EX_TextTransform {r}, \"{k}\""));
            }
            Action::Format { target, format } => self.format(target, format, cx),
            Action::AutoFit { target } => {
                let r = self.range(target, cx);
                self.w.line(format!("{r}.EntireColumn.AutoFit"));
            }
            Action::Highlight { target, column, op, value, fill } => {
                let r = self.range(target, cx);
                let f = highlight_formula(target, column, *op);
                let f = if tt::is_plain(value) {
                    let plain = tt::with_placeholder(value).unwrap_or_default();
                    lit(&f.replace('\u{1}', &formula_literal(&plain)))
                } else {
                    let v = format!("EX_Literal({})", text_expr(&Vba, cx, value));
                    f.split('\u{1}').map(lit).collect::<Vec<_>>().join(&format!(" & {v} & "))
                };
                self.w.line(format!("EX_Highlight {r}, {f}, {}", rgb(*fill)));
            }
            Action::Sort { target, column, ascending, header } => {
                let r = self.range(target, cx);
                let k = rel_col(target, column);
                self.w.line(format!("With {r}"));
                self.w.line(format!(
                    "    .Sort Key1:=.Columns({k}), Order1:={}, Header:={}, Orientation:=xlTopToBottom",
                    if *ascending { "xlAscending" } else { "xlDescending" },
                    yes_no(*header)
                ));
                self.w.line("End With");
            }
            Action::RemoveDuplicates { target, columns, header } => {
                let r = self.range(target, cx);
                let cols: Vec<String> = columns.split(',').map(|c| rel_col(target, c).to_string()).collect();
                let arg = if cols.len() == 1 { cols[0].clone() } else { format!("Array({})", cols.join(", ")) };
                self.w.line(format!("{r}.RemoveDuplicates Columns:={arg}, Header:={}", yes_no(*header)));
            }
            Action::DeleteEmptyRows { target } => {
                let r = self.range(target, cx);
                self.w.line(format!("EX_DeleteEmptyRows {r}"));
            }
            Action::Filter { target, column, op, value } => {
                let r = self.range(target, cx);
                let v = text_expr(&Vba, cx, value);
                self.w.line(format!("EX_Filter {r}, {}, \"{}\", {v}", rel_col(target, column), op.code()));
            }
            Action::GroupSummary { source, key, value, func, header, dest } => {
                let s = self.range(source, cx);
                let d = self.range_on(&self.dest_sheet(&dest.sheet, cx), &dest.range, cx);
                self.w.line(format!(
                    "EX_GroupSummary {s}, {}, {}, \"{}\", {}, {d}",
                    rel_col(source, key),
                    rel_col(source, value),
                    func.code(),
                    bool_(*header)
                ));
            }
            Action::Chart { source, kind, title, at } => {
                let k = match kind {
                    ChartKind::Column => "xlColumnClustered",
                    ChartKind::Bar => "xlBarClustered",
                    ChartKind::Line => "xlLineMarkers",
                    ChartKind::Pie => "xlPie",
                };
                let sheet = self.sheet(&source.sheet, cx);
                let (r, at) = (self.range(source, cx), self.range_on(&sheet, at, cx));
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
            Action::MergeSheets { dest, header } => {
                let n = text_expr(&Vba, cx, dest);
                self.w.line(format!("EX_MergeSheets wb, {n}, {}", bool_(*header)));
            }
            Action::SplitByColumn { source, column, prefix } => {
                let (r, p) = (self.range(source, cx), text_expr(&Vba, cx, prefix));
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
                self.w.line(format!("{last} = EX_LastRow({sh}, \"{}\")", key_column.trim().to_uppercase()));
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
                    self.w.line(format!("If {} Then", conds.join(" And ")));
                    self.w.indent += 1;
                }
                self.w.line(format!("Set {ws} = {sh}"));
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
                let r = self.range(target, cx);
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
            Action::ExportPdf { sheet, file_name } => {
                let (s, n) = (self.sheet(sheet, cx), text_expr(&Vba, cx, file_name));
                self.w.line(format!("EX_ExportPdf wb, {s}, {n}"));
            }
            Action::Note { text } => {
                for l in text.lines() {
                    self.w.line(format!("' {l}"));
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

fn yes_no(b: bool) -> &'static str {
    if b { "xlYes" } else { "xlNo" }
}

fn num(s: &str) -> String {
    let t = s.trim();
    // 큰 정수 리터럴은 VBA에서 자료형 표시가 필요하므로 CDbl로 감싼다.
    match t.parse::<f64>() {
        Ok(v) if v.is_finite() && v.abs() <= 30000.0 => t.trim_start_matches('+').to_string(),
        Ok(v) if v.is_finite() => format!("CDbl(\"{t}\")"),
        _ => "0".into(),
    }
}

pub(super) fn split_names(s: &str) -> Vec<String> {
    s.split(',').map(|n| n.trim().to_string()).filter(|n| !n.is_empty()).collect()
}

/// (이름, 코드). 본문에서 쓰인 것만 결과에 들어간다.
pub(crate) const HELPERS: &[(&str, &str)] = &[
    (
        "EX_Sheet",
        r######"
' 이름으로 시트를 찾는다. 없으면 알기 쉬운 오류를 낸다.
Private Function EX_Sheet(ByVal wb As Workbook, ByVal sheetName As String) As Worksheet
    Set EX_Sheet = EX_FindSheet(wb, sheetName)
    If EX_Sheet Is Nothing Then Err.Raise vbObjectError + 1, , "'" & sheetName & "' 시트를 찾을 수 없습니다."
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
    Set EX_AddSheet = sh
End Function
"######,
    ),
    (
        "EX_CopySheet",
        r######"
Private Sub EX_CopySheet(ByVal wb As Workbook, ByVal src As Worksheet, ByVal newName As String)
    If Not EX_FindSheet(wb, newName) Is Nothing Then
        Err.Raise vbObjectError + 2, , "'" & newName & "' 시트가 이미 있습니다."
    End If
    src.Copy After:=wb.Sheets(wb.Sheets.Count)
    wb.Sheets(wb.Sheets.Count).Name = newName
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
    Dim c As Range
    Set c = ws.Cells.Find(What:="*", After:=ws.Cells(1, 1), LookIn:=xlFormulas, LookAt:=xlPart, _
        SearchOrder:=IIf(byRow, xlByRows, xlByColumns), SearchDirection:=xlPrevious, MatchCase:=False)
    EX_LastUsed = 1
    If Not c Is Nothing Then EX_LastUsed = IIf(byRow, c.Row, c.Column)
End Function
"######,
    ),
    (
        "EX_LastRow",
        r######"
' 지정한 열에서 데이터가 있는 마지막 행. 없으면 0.
Private Function EX_LastRow(ByVal ws As Worksheet, ByVal col As String) As Long
    Dim c As Range
    Set c = ws.Columns(col).Find(What:="*", After:=ws.Cells(1, col), LookIn:=xlFormulas, LookAt:=xlPart, _
        SearchOrder:=xlByRows, SearchDirection:=xlPrevious, MatchCase:=False)
    If Not c Is Nothing Then EX_LastRow = c.Row
End Function
"######,
    ),
    (
        "EX_Range",
        r######"
' "*"는 전체 데이터, "A2:D"처럼 끝 행이 없으면 마지막 데이터 행까지로 바꾼다.
Private Function EX_Range(ByVal ws As Worksheet, ByVal addr As String) As Range
    Dim p() As String, lastRow As Long
    If addr = "*" Then
        Set EX_Range = ws.Range(ws.Cells(1, 1), ws.Cells(EX_LastUsed(ws, True), EX_LastUsed(ws, False)))
        Exit Function
    End If
    p = Split(addr, ":")
    If UBound(p) = 1 Then
        If Not p(1) Like "*[0-9]*" Then
            lastRow = EX_LastUsed(ws, True)
            If lastRow < ws.Range(p(0)).Row Then lastRow = ws.Range(p(0)).Row
            addr = addr & lastRow
        End If
    End If
    Set EX_Range = ws.Range(addr)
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
' 숫자나 날짜로 비교할 수 있으면 True와 함께 그 값을 돌려준다.
Private Function EX_Serial(ByVal v As Variant, ByRef n As Double) As Boolean
    If VarType(v) = vbBoolean Then Exit Function
    If VarType(v) = vbString Then
        If IsNumeric(v) Then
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
' 두 값을 비교한다. 양쪽이 숫자/날짜면 크기로, 아니면 대소문자 구분 없이 글자로 비교한다.
Private Function EX_Test(ByVal a As Variant, ByVal op As String, ByVal b As Variant) As Boolean
    Dim s As String, t As String, x As Double, y As Double, c As Long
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
    If EX_Serial(a, x) And EX_Serial(b, y) And Len(s) > 0 Then
        c = Sgn(x - y)
    Else
        c = StrComp(s, t, vbTextCompare)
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
' "00123"이나 "=…" 같은 글자가 숫자·수식으로 바뀌지 않게 보호한다.
Private Function EX_Safe(ByVal v As Variant) As Variant
    EX_Safe = v
    If VarType(v) = vbString Then
        If IsNumeric(v) Or IsDate(v) Or v Like "[=+@'-]*" Then EX_Safe = "'" & v
    End If
End Function
"######,
    ),
    (
        "EX_Replace",
        r######"
' 수식이 아닌 셀의 글자를 바꾼다. (한글 Excel의 Range.Replace는 조사를 자동으로 고쳐서 쓰지 않는다)
Private Sub EX_Replace(ByVal rng As Range, ByVal findText As String, ByVal newText As String, _
        ByVal wholeCell As Boolean, ByVal matchCase As Boolean)
    Dim c As Range, s As String, t As String, mode As Long
    If Len(findText) = 0 Then Exit Sub
    mode = IIf(matchCase, vbBinaryCompare, vbTextCompare)
    For Each c In rng.Cells
        If Not IsError(c.Value) And Not IsEmpty(c.Value) And VarType(c.Value) <> vbDate And Not c.HasFormula Then
            s = CStr(c.Value)
            If wholeCell Then
                t = IIf(StrComp(s, findText, mode) = 0, newText, s)
            Else
                t = Replace(s, findText, newText, 1, -1, mode)
            End If
            If t <> s Then
                If VarType(c.Value) = vbString Then c.Value = EX_Safe(t) Else c.Value = t
            End If
        End If
    Next c
End Sub
"######,
    ),
    (
        "EX_TextTransform",
        r######"
' 수식이 아닌 글자 셀만 다듬는다.
Private Sub EX_TextTransform(ByVal rng As Range, ByVal op As String)
    Dim c As Range, s As String, t As String
    For Each c In rng.Cells
        If VarType(c.Value) = vbString Then
            If Not c.HasFormula Then
                s = c.Value
                Select Case op
                    Case "trim": t = Trim$(Replace(s, ChrW(160), " "))
                    Case "upper": t = UCase$(s)
                    Case "lower": t = LCase$(s)
                    Case "number": t = Trim$(Replace(s, ChrW(160), " "))
                End Select
                If op = "number" Then
                    If Len(t) > 0 And IsNumeric(t) Then
                        If c.NumberFormat = "@" Then c.NumberFormat = "General"
                        c.Value = CDbl(t)
                    End If
                ElseIf t <> s Then
                    c.Value = EX_Safe(t)
                End If
            End If
        End If
    Next c
End Sub
"######,
    ),
    (
        "EX_Literal",
        r######"
' 값을 수식 안에 넣을 수 있는 글자로 바꾼다.
Private Function EX_Literal(ByVal s As String) As String
    If IsNumeric(s) Then
        EX_Literal = Trim$(Str$(CDbl(s)))
    ElseIf s Like "####-##-##" And IsDate(s) Then
        EX_Literal = CStr(CLng(CDate(s)))
    Else
        EX_Literal = """" & Replace(s, """", """""") & """"
    End If
End Function
"######,
    ),
    (
        "EX_Highlight",
        r######"
' 조건부 서식을 넣는다. 같은 규칙이 있으면 지우고 다시 만든다.
Private Sub EX_Highlight(ByVal rng As Range, ByVal formula As String, ByVal fill As Long)
    Dim i As Long, prev As Object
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
Private Sub EX_DeleteEmptyRows(ByVal rng As Range)
    Dim i As Long, dead As Range
    For i = rng.Rows.Count To 1 Step -1
        If Application.WorksheetFunction.CountA(rng.Rows(i)) = 0 Then
            If dead Is Nothing Then
                Set dead = rng.Rows(i).EntireRow
            Else
                Set dead = Union(dead, rng.Rows(i).EntireRow)
            End If
        End If
    Next i
    If Not dead Is Nothing Then dead.Delete
End Sub
"######,
    ),
    (
        "EX_Filter",
        r######"
Private Sub EX_Filter(ByVal rng As Range, ByVal field As Long, ByVal op As String, ByVal v As String)
    Dim esc As String
    If rng.Worksheet.AutoFilterMode Then rng.Worksheet.AutoFilterMode = False
    esc = Replace(Replace(Replace(v, "~", "~~"), "*", "~*"), "?", "~?")
    If v Like "####-##-##" And IsDate(v) And op Like "[<>]*" And op <> "<>" Then v = CStr(CLng(CDate(v)))
    Select Case op
        Case "contains": v = "=*" & esc & "*"
        Case "!contains": v = "<>*" & esc & "*"
        Case "starts": v = "=" & esc & "*"
        Case "empty": v = "="
        Case "!empty": v = "<>"
        Case "=", "<>": v = op & esc
        Case Else: v = op & v
    End Select
    rng.AutoFilter Field:=field, Criteria1:=v
End Sub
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
    co.Chart.HasTitle = (Len(titleText) > 0)
    If Len(titleText) > 0 Then co.Chart.ChartTitle.Text = titleText
End Sub
"######,
    ),
    (
        "EX_MergeSheets",
        r######"
' 다른 모든 시트의 데이터를 한 시트에 이어 붙인다. header면 제목 행은 한 번만 넣는다.
Private Sub EX_MergeSheets(ByVal wb As Workbook, ByVal dstName As String, ByVal header As Boolean)
    Dim dst As Worksheet, sh As Worksheet, src As Range, nextRow As Long
    Set dst = EX_AddSheet(wb, dstName, "clear")
    nextRow = 1
    For Each sh In wb.Worksheets
        If sh.Name <> dst.Name Then
            If Application.WorksheetFunction.CountA(sh.Cells) > 0 Then
                Set src = EX_Range(sh, "*")
                If header And nextRow > 1 Then
                    If src.Rows.Count > 1 Then
                        Set src = src.Offset(1).Resize(src.Rows.Count - 1)
                    Else
                        Set src = Nothing
                    End If
                End If
                If Not src Is Nothing Then
                    src.Copy
                    dst.Cells(nextRow, 1).PasteSpecial Paste:=xlPasteValuesAndNumberFormats
                    nextRow = nextRow + src.Rows.Count
                End If
            End If
        End If
    Next sh
    Application.CutCopyMode = False
End Sub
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
    Dim groups As Object, names As Object, data As Variant, out() As Variant, key As Variant, idx As Variant
    Dim i As Long, c As Long, n As Long, sheetName As String, dst As Worksheet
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
        ReDim out(0 To groups(key).Count, 1 To src.Columns.Count)
        For c = 1 To src.Columns.Count
            out(0, c) = EX_Safe(data(1, c))
        Next c
        n = 0
        For Each idx In groups(key)
            n = n + 1
            For c = 1 To src.Columns.Count
                out(n, c) = EX_Safe(data(idx, c))
            Next c
        Next idx
        Set dst = EX_AddSheet(wb, names(key), "clear")
        dst.Cells(1, 1).Resize(n + 1, src.Columns.Count).Value = out
        For c = 1 To src.Columns.Count
            dst.Cells(2, c).Resize(n).NumberFormat = src.Cells(2, c).NumberFormat
        Next c
        dst.Columns.AutoFit
    Next key
    src.Worksheet.Activate
End Sub
"######,
    ),
    (
        "EX_ExportPdf",
        r######"
' 문서와 같은 폴더에 저장한다. 저장한 적 없거나 온라인 문서면 기본 문서 폴더에 저장한다.
Private Sub EX_ExportPdf(ByVal wb As Workbook, ByVal ws As Worksheet, ByVal fileName As String)
    Dim folder As String, c As Variant
    folder = wb.Path
    If Len(folder) = 0 Or LCase$(Left$(folder, 4)) = "http" Then folder = Application.DefaultFilePath
    For Each c In Array("\", "/", "?", "*", ":", "<", ">", "|", """")
        fileName = Replace(fileName, c, "_")
    Next c
    ws.ExportAsFixedFormat Type:=xlTypePDF, Filename:=folder & Application.PathSeparator & fileName & ".pdf", _
        OpenAfterPublish:=False
End Sub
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
