//! 블록 → 코드 변환. 두 언어가 같은 결과를 내도록 판정·변환 규칙은 도우미 함수(`EX_`, `ex…_`)에 모은다.

pub mod gas;
pub mod highlight;
pub mod vba;

use crate::addr;
use crate::model::*;
use crate::template_text::{self as tt, Part, Token};

#[derive(Debug, Clone, Copy, PartialEq, Eq)]
pub enum Lang {
    Vba,
    Gas,
}

#[derive(Debug, Clone)]
pub struct Generated {
    pub code: String,
    /// (화면 이름, 코드에서의 함수 이름)
    pub macros: Vec<(String, String)>,
}

pub fn generate(p: &Project, lang: Lang) -> Generated {
    clean(match lang {
        Lang::Vba => vba::generate(p, None),
        Lang::Gas => gas::generate(p, true),
    })
}

fn clean(mut g: Generated) -> Generated {
    // 줄 바꿈으로 읽히는 글자가 남으면 메모나 글자 값의 뒷부분이 코드가 된다.
    g.code.retain(|c| matches!(c, '\n' | '\t') || !(c.is_control() || matches!(c, '\u{2028}' | '\u{2029}')));
    g
}

/// 사본에서 실행해 볼 때 쓰는 VBA. 실행 중인 블록의 위치(`3 > 1`)를 `EX_At`에 남겨 실패한 곳을 알 수 있다.
pub fn generate_rehearsal(p: &Project, r: &vba::Rehearsal) -> Generated {
    clean(vba::generate(p, Some(r)))
}

/// 한 줄짜리 VBA 주석. ` _`로 끝나면 다음 줄까지 주석이 되므로 막는다.
fn vba_comment(l: &str) -> String {
    let s = format!("' {}", l.trim_end());
    if s.ends_with(" _") { s + "." } else { s }
}

/// 이름을 두 언어에서 모두 쓸 수 있는 식별자로 바꾼다.
pub fn ident(name: &str) -> String {
    let mut s: String =
        name.trim().chars().map(|c| if c.is_alphanumeric() && c as u32 <= 0xFFFF { c } else { '_' }).collect();
    while s.contains("__") {
        s = s.replace("__", "_");
    }
    let s = s.trim_matches('_');
    s.chars().take(60).collect()
}

fn var_ident(name: &str) -> String {
    // VBA는 대소문자를 구분하지 않으므로 두 언어 모두 소문자로 맞춘다.
    format!("v_{}", ident(name).to_lowercase())
}

/// 매크로 이름마다 겹치지 않는 함수 이름을 정한다.
pub fn macro_idents(p: &Project) -> Vec<String> {
    let mut used: Vec<String> = Vec::new();
    for (i, m) in p.macros.iter().enumerate() {
        let mut id = ident(&m.name);
        if id.is_empty() {
            id = format!("매크로{}", i + 1);
        }
        if !id.starts_with(|c: char| c.is_alphabetic()) {
            id = format!("M_{id}");
        }
        // 셀 주소처럼 보이거나(예: ABC1) 예약어인 이름은 실행할 수 없다.
        let low = id.to_lowercase();
        if addr::parse_cell(&id).is_some()
            || RESERVED.contains(&low.as_str())
            || low.starts_with("ex")
            || low == "onopen"
            || low == "v"
        {
            id = format!("M_{id}");
        }
        let base = id.clone();
        let mut n = 2;
        while used.iter().any(|u| u.to_lowercase() == id.to_lowercase()) {
            id = format!("{base}_{n}");
            n += 1;
        }
        used.push(id);
    }
    used
}

const RESERVED: &[&str] = &[
    "and", "array", "as", "await", "boolean", "break", "byref", "byte", "byval", "call", "case", "catch", "cells",
    "class", "const", "continue", "currency", "date", "debug", "default", "delete", "dim", "do", "double", "each",
    "else", "elseif", "empty", "end", "enum", "erase", "error", "eval", "event", "exit", "export", "extends", "false",
    "filter", "finally", "for", "format", "function", "get", "global", "goto", "if", "implements", "import", "in",
    "input", "instanceof", "integer", "interface", "is", "len", "let", "like", "long", "loop", "me", "mid", "mod",
    "name", "new", "next", "not", "nothing", "now", "null", "object", "on", "open", "option", "optional", "or",
    "package", "print", "private", "property", "protected", "public", "put", "range", "redim", "rem", "replace",
    "resume", "return", "select", "set", "sheets", "single", "split", "static", "stop", "string", "sub", "super",
    "switch", "then", "this", "throw", "time", "to", "trim", "true", "try", "type", "typeof", "until", "var",
    "variant", "void", "wend", "while", "with", "xor", "yield",
];

impl CmpOp {
    pub fn code(self) -> &'static str {
        match self {
            CmpOp::Eq => "=",
            CmpOp::Ne => "<>",
            CmpOp::Gt => ">",
            CmpOp::Ge => ">=",
            CmpOp::Lt => "<",
            CmpOp::Le => "<=",
            CmpOp::Contains => "contains",
            CmpOp::NotContains => "!contains",
            CmpOp::StartsWith => "starts",
            CmpOp::Empty => "empty",
            CmpOp::NotEmpty => "!empty",
        }
    }
    pub fn is_ordering(self) -> bool {
        matches!(self, CmpOp::Gt | CmpOp::Ge | CmpOp::Lt | CmpOp::Le)
    }
}

impl AggFunc {
    pub fn code(self) -> &'static str {
        match self {
            AggFunc::Sum => "sum",
            AggFunc::Count => "count",
            AggFunc::Average => "average",
            AggFunc::Max => "max",
            AggFunc::Min => "min",
        }
    }
}

impl IfExists {
    pub fn code(self) -> &'static str {
        match self {
            IfExists::Keep => "keep",
            IfExists::Clear => "clear",
            IfExists::Error => "error",
        }
    }
}

/// 모음에서 그 이름을 가진 매크로
pub fn find_macro(p: &Project, name: &str) -> Option<usize> {
    let name = name.trim();
    p.macros.iter().position(|m| m.name.trim() == name).filter(|_| !name.is_empty())
}

/// '다른 매크로 실행'이 부르는 매크로들
fn called(p: &Project) -> Vec<usize> {
    let mut out = vec![];
    for m in &p.macros {
        crate::tree::walk(&m.steps, &mut |a| {
            if let Action::RunMacro { name } = a {
                out.extend(find_macro(p, name).filter(|i| !out.contains(i)));
            }
        });
    }
    out
}

/// 언어별 표현식 문법. 공통 순회 로직이 이 트레이트로 조각을 만든다.
/// 셀 값을 담은 변수. 사용자가 적거나 입력한 글자도 담는 변수는 뺀다.
fn cell_vars(steps: &[Step]) -> Vec<String> {
    fn walk(steps: &[Step], cell: &mut Vec<String>, typed: &mut Vec<String>) {
        for s in steps {
            match &s.action {
                Action::SetVar { name, value: Value::Cell(_) | Value::RowCell(_) } => cell.push(var_ident(name)),
                Action::SetVar { name, value: Value::Text(_) } | Action::Ask { name, .. } => typed.push(var_ident(name)),
                a => a.bodies().iter().for_each(|(_, b)| walk(b, cell, typed)),
            }
        }
    }
    let (mut cell, mut typed) = (vec![], vec![]);
    walk(steps, &mut cell, &mut typed);
    cell.retain(|v| !typed.contains(v));
    cell
}

/// 셀에서 읽은 "00123" 같은 글자는 다른 셀에 넣을 때 숫자로 바뀌지 않게 지켜야 한다.
/// 사용자가 적은 글자는 셀에 직접 입력한 것과 같게 둔다("5"는 숫자가 된다).
fn needs_safe(v: &Value, cell_vars: &[String]) -> bool {
    match v {
        Value::Cell(_) | Value::RowCell(_) => true,
        Value::Var(n) => cell_vars.contains(&var_ident(n)),
        _ => false,
    }
}

pub(crate) trait Syntax {
    fn lit(&self, s: &str) -> String;
    fn concat(&self) -> &'static str;
    fn to_text(&self, expr: &str) -> String;
    fn row_text(&self, row: &str) -> String;
    fn cell_in_row(&self, sheet: &str, row: &str, col: &str) -> String;
    fn sheet_name(&self, sheet: &str) -> String;
    fn today(&self) -> String;
    fn now(&self) -> String;
    /// 값을 정한 형식의 글자로 바꾼다.
    fn format(&self, expr: &str, format: &str) -> String;
}

/// 가장 안쪽 행 반복의 시트와 행 변수
#[derive(Clone, Default)]
pub(crate) struct Ctx {
    pub ws: String,
    pub row: Option<(String, String)>,
}

/// `{변수}`가 든 문구를 문자열 표현식으로 바꾼다.
pub(crate) fn text_expr(sx: &impl Syntax, cx: &Ctx, s: &str) -> String {
    let parts = tt::parse(s).unwrap_or_else(|_| vec![Part::Lit(s.to_string())]);
    if parts.is_empty() {
        return sx.lit("");
    }
    let row = cx.row.clone().unwrap_or_else(|| (cx.ws.clone(), "1".into()));
    parts
        .iter()
        .map(|p| match p {
            Part::Lit(l) => sx.lit(l),
            Part::Token(Token::Sheet, _) => sx.sheet_name(&cx.ws),
            Part::Token(Token::Row, f) if f.is_empty() => sx.row_text(&row.1),
            Part::Token(t, f) => {
                let value = match t {
                    Token::Var(v) => var_ident(v),
                    Token::RowCell(c) => sx.cell_in_row(&row.0, &row.1, c),
                    Token::Today => sx.today(),
                    Token::Now => sx.now(),
                    Token::Row | Token::Sheet => row.1.clone(),
                };
                if f.is_empty() { sx.to_text(&value) } else { sx.format(&value, f) }
            }
        })
        .collect::<Vec<_>>()
        .join(sx.concat())
}

/// 고정된 주소를 정리된 형태로 만든다. (`a1:d` → `A1:D`, `B:C` → `B1:C`)
pub(crate) fn normalize_range(s: &str) -> Option<(String, addr::RangeSpec)> {
    let r = addr::parse_range(s)?;
    let text = match (r.col2, r.row2) {
        (None, _) => "*".to_string(),
        (Some(c2), None) => format!("{}:{}", addr::cell_name(r.col1, r.row1), addr::num_to_col(c2)),
        (Some(c2), Some(r2)) if r.is_single_cell() => addr::cell_name(c2, r2),
        (Some(c2), Some(r2)) => format!("{}:{}", addr::cell_name(r.col1, r.row1), addr::cell_name(c2, r2)),
    };
    Some((text, r))
}

/// 범위의 첫 열을 1로 하는 상대 열 번호
pub(crate) fn rel_col(target: &Target, col: &str) -> i64 {
    let first = addr::parse_range(&target.range).map_or(1, |r| r.col1);
    one_col(col) as i64 - first as i64 + 1
}

/// 범위의 첫 열을 1로 하는 열 번호들: `B, D:E` → `2, 4, 5`
pub(crate) fn rel_cols(target: &Target, cols: &str) -> String {
    let list = addr::parse_cols(cols).unwrap_or_default();
    let list: Vec<String> = list.into_iter().map(|c| rel_col(target, &addr::num_to_col(c)).to_string()).collect();
    vba::wrapped(&list, ", ")
}

/// 열 하나의 번호. `C:C`도 된다.
pub(crate) fn one_col(col: &str) -> u32 {
    addr::parse_cols(col).and_then(|c| c.first().copied()).unwrap_or(1)
}

/// 수식의 문자열 표현식. `D2:D`처럼 끝 행이 없는 범위에는 마지막 데이터 행을 붙인다. `end`는 시트 이름과 범위를 받아 그 행의 표현식을 준다.
pub(crate) fn formula_expr(sx: &impl Syntax, cx: &Ctx, f: &str, end: impl Fn(String, String) -> String) -> String {
    let f = &crate::formula::quote(f, std::iter::empty());
    let one = |(text, open): (&str, Option<(String, String)>)| match open {
        Some((sheet, range)) => format!("{}{}{}", text_expr(sx, cx, &format!("{text}$")), sx.concat(), end(sheet, range)),
        None => text_expr(sx, cx, text),
    };
    let parts = split_open(f);
    let n = parts.len();
    parts.into_iter().filter(|p| n == 1 || !p.0.is_empty()).map(one).collect::<Vec<_>>().join(sx.concat())
}

/// 수식을 `D2:D`, `$D$2:$D`처럼 끝 행이 없는 범위의 뒤에서 나눈다. 둘째 값은 끝 행을 찾을 시트의 이름과 범위고, 이름이 비었으면 수식을 넣는 시트다.
pub(crate) fn split_open(f: &str) -> Vec<(&str, Option<(String, String)>)> {
    let (mut parts, mut start, mut text, mut name) = (vec![], 0, false, false);
    let mut before = ' ';
    for (i, c) in f.char_indices() {
        match c {
            '"' if !name => text = !text,
            '\'' if !text => name = !name,
            _ if text || name || i < start => {}
            _ if before.is_alphanumeric() || matches!(before, '_' | '.' | '$' | ':') => {}
            '$' | 'A'..='Z' | 'a'..='z' => {
                if let Some(end) = open_end(f, i) {
                    parts.push((&f[start..end], Some((sheet_before(&f[..i]), f[i..end].replace('$', "").to_uppercase()))));
                    start = end;
                }
            }
            _ => {}
        }
        before = c;
    }
    parts.push((&f[start..], None));
    parts
}

/// `i`에서 시작하는 `$D$2:$D` 꼴의 끝. 끝 행이 있거나 그런 범위가 아니면 None
fn open_end(f: &str, i: usize) -> Option<usize> {
    let b = f.as_bytes();
    let run = |i: usize, is: fn(&u8) -> bool| i + b.iter().skip(i).take_while(|c| is(c)).count();
    let dollar = |i: usize| i + usize::from(b.get(i) == Some(&b'$'));
    let column = |i: usize| {
        let end = run(dollar(i), u8::is_ascii_alphabetic);
        (1..4).contains(&(end - dollar(i))).then_some(end)
    };
    let row = dollar(column(i)?);
    let colon = run(row, u8::is_ascii_digit);
    if colon == row || b.get(colon) != Some(&b':') {
        return None;
    }
    let end = column(colon + 1)?;
    let more = f[end..].chars().next().is_some_and(|c| c.is_alphanumeric() || "$_({.!:".contains(c));
    (!more).then_some(end)
}

/// 수식에서 바로 뒤의 주소가 있는 시트: `=SUM('단가 표'!` → 단가 표
fn sheet_before(f: &str) -> String {
    let Some(f) = f.strip_suffix('!') else { return String::new() };
    if let Some(f) = f.strip_suffix('\'') {
        // 이름에 든 작은따옴표는 두 번 적는다.
        let mut at = f.len();
        while let Some(i) = f[..at].rfind('\'') {
            if !f[..i].ends_with('\'') {
                return f[i + 1..].replace("''", "'");
            }
            at = i - 1;
        }
        return String::new();
    }
    f[f.trim_end_matches(|c: char| c.is_alphanumeric() || matches!(c, '_' | '.')).len()..].into()
}

/// 수식이 계산하는 행: 같은 시트에서 `row`행을 가리키는 첫 주소
fn row_ref(f: &str, row: u32) -> Option<String> {
    let (mut text, mut name, mut before) = (false, false, ' ');
    for (i, c) in f.char_indices() {
        match c {
            '"' if !name => text = !text,
            '\'' if !text => name = !name,
            '$' | 'A'..='Z' | 'a'..='z' if !text && !name && !before.is_alphanumeric() && !"_.$:!".contains(before) => {
                let word = f[i..].chars().take_while(|c| c.is_alphanumeric() || "$_.(!".contains(*c));
                let word: String = word.filter(|c| *c != '$').collect();
                if let Some((col, _)) = addr::parse_cell(&word).filter(|(_, r)| *r == row) {
                    return Some(addr::cell_name(col, row));
                }
            }
            _ => {}
        }
        before = c;
    }
    None
}

/// 새로 채울 열은 비어 있어 어느 표의 열인지 모르므로, 수식이 계산하는 표를 따라가게 한다: `EX_Data(ws, "J2:J")` → `EX_Data(ws, "J2:J", "D2")`
pub(crate) fn by_formula(r: String, prefix: &str, target: &Target, formula: &str) -> String {
    let at = addr::parse_range(&target.range).filter(|a| a.is_open() && r.starts_with(prefix));
    let by = at.and_then(|a| row_ref(formula, a.row1).filter(|c| addr::parse_cell(c).is_some_and(|(c, _)| !a.contains_col(c))));
    by.map_or(r.clone(), |by| format!("{}, \"{by}\")", r.trim_end_matches(')')))
}

/// 정렬 기준들: (열, 오름차순인가). 앞에 적은 것이 먼저다.
fn sort_keys(a: &Action) -> Vec<(String, bool)> {
    let Action::Sort { column, ascending, then, .. } = a else { return vec![] };
    let cols = |c: &str, up: bool| addr::parse_cols(c).unwrap_or_default().into_iter().map(move |c| (addr::num_to_col(c), up)).collect::<Vec<_>>();
    let mut keys = cols(column, *ascending);
    keys.extend(then.iter().flat_map(|k| cols(&k.column, k.ascending)));
    keys
}

/// 글자를 나눌 자리. `\n`과 `\t`는 줄 바꿈과 탭이다.
fn separator(by: &str) -> String {
    by.replace("\\n", "\n").replace("\\t", "\t")
}

/// 행이나 열의 묶음: `5` → `5:5`, `c:e` → `C:E`
pub(crate) fn span(at: &str) -> String {
    let at = at.trim().to_uppercase().replace(' ', "");
    if at.contains(':') { at } else { format!("{at}:{at}") }
}

/// 조건부 강조가 첫 행에서 견줄 칸. 열을 적었으면 행 전체가 그 열을 본다.
pub(crate) fn highlight_cell(target: &Target, column: &str) -> String {
    let (c, r) = addr::parse_range(&target.range).map_or((1, 1), |r| (r.col1, r.row1));
    addr::col_to_num(column.trim()).map_or_else(|| addr::cell_name(c, r), |col| format!("${}{r}", addr::num_to_col(col)))
}

/// 코드에 그 이름이 통째로 나오는가?
pub(crate) fn mentions(code: &str, name: &str) -> bool {
    code.match_indices(name).any(|(i, _)| {
        !code[i + name.len()..].starts_with(|c: char| c.is_ascii_alphanumeric() || c == '_')
            && !code[..i].ends_with(|c: char| c.is_ascii_alphanumeric() || c == '_')
    })
}

/// 본문에서 쓰인 도우미만 골라 덧붙인다. 도우미끼리의 의존도 따라간다.
pub(crate) fn used_helpers(body: &str, all: &[(&'static str, &'static str)]) -> Vec<&'static str> {
    let mut on = vec![false; all.len()];
    loop {
        let mut changed = false;
        for i in 0..all.len() {
            if !on[i]
                && (mentions(body, all[i].0) || (0..all.len()).any(|j| on[j] && j != i && mentions(all[j].1, all[i].0)))
            {
                on[i] = true;
                changed = true;
            }
        }
        if !changed {
            break;
        }
    }
    all.iter().zip(on).filter(|(_, o)| *o).map(|((_, code), _)| *code).collect()
}

pub(crate) struct Writer {
    pub out: String,
    pub indent: usize,
    unit: &'static str,
    counter: u32,
}

impl Writer {
    pub fn new(unit: &'static str) -> Self {
        Writer { out: String::new(), indent: 0, unit, counter: 0 }
    }
    pub fn line(&mut self, s: impl AsRef<str>) {
        for l in s.as_ref().split('\n') {
            if !l.is_empty() {
                for _ in 0..self.indent {
                    self.out.push_str(self.unit);
                }
                self.out.push_str(l);
            }
            self.out.push('\n');
        }
    }
    pub fn next_id(&mut self) -> u32 {
        self.counter += 1;
        self.counter
    }
}

#[cfg(test)]
mod tests {
    use super::*;

    #[test]
    fn macros_call_each_other_and_start_by_themselves() {
        let one = |name: &str, steps: Vec<Action>| Macro { name: name.into(), steps: steps.into_iter().map(Step::from).collect(), ..Default::default() };
        let ask = || Action::Confirm { text: "할까요?".into() };
        let mut first = one("첫째", vec![Action::RunMacro { name: "둘째".into() }]);
        (first.on_open, first.shortcut) = (true, "K".into());
        let p = Project { macros: vec![first, one("둘째", vec![ask(), Action::Stop])], ..Default::default() };
        let g = generate(&p, Lang::Vba);
        assert!(g.code.contains("Private Function EX_Go_둘째(ByVal wb As Workbook, ByRef ws As Worksheet) As Boolean"), "{}", g.code);
        assert!(g.code.contains("If Not EX_Go_둘째(wb, ws) Then GoTo EX_Exit") && !g.code.contains("EX_Go_첫째"));
        // 부른 매크로에서 취소하면 함수만 끝내고, 스스로 실행한 매크로는 정리하고 끝낸다.
        assert!(g.code.contains("Then Exit Function") && g.code.contains("Then GoTo EX_Exit"));
        assert!(g.code.contains("Sub Auto_Open()"));
        // 단축키를 적는 줄은 편집기에 붙여 넣을 수 없으므로 화면의 코드에는 없다.
        let line = "Attribute 첫째.VB_ProcData.VB_Invoke_Func = \"K\\n14\"";
        assert!(!g.code.contains("Attribute") && vba::with_shortcuts(&p, &g).contains(line));
        let g = generate(&p, Lang::Gas).code;
        assert!(g.contains("function exGo_둘째_(wb, ws) {") && g.contains("return null;") && g.contains("return ws;"), "{g}");
        assert!(g.contains("    .addToUi();\n  첫째();\n}"), "{g}");
    }

    #[test]
    fn macro_names_are_runnable() {
        let mut p = Project::default();
        p.macros = ["ABC1", "Format", "2월 정산", "표 서식!", "표_서식", "", "EX_Range", "🎉"]
            .iter()
            .map(|n| Macro { name: n.to_string(), ..Default::default() })
            .collect();
        assert_eq!(
            macro_idents(&p),
            ["M_ABC1", "M_Format", "M_2월_정산", "표_서식", "표_서식_2", "매크로6", "M_EX_Range", "매크로8"]
        );
    }

    #[test]
    fn text_never_becomes_code() {
        let evil = "가\rKill 1\u{2028}Kill 2 _";
        let mut p = Project::default();
        p.name = evil.into();
        p.macros[0].description = evil.into();
        p.macros[0].steps = vec![
            Action::Note { text: evil.into() }.into(),
            Action::Note { text: "_".into() }.into(),
            Action::Message { text: evil.into() }.into(),
        ];
        for lang in [Lang::Vba, Lang::Gas] {
            let code = generate(&p, lang).code;
            assert!(!code.contains(['\r', '\u{2028}']) && !code.lines().any(|l| l.trim_start().starts_with("Kill")), "{code}");
        }
        assert!(!generate(&p, Lang::Vba).code.lines().any(|l| l.trim_start().starts_with('\'') && l.ends_with(" _")));
    }

    #[test]
    fn highlight_looks_at_the_right_cell() {
        let line = |range: &str, column: &str, value: &str, lang| {
            let mut p = Project::default();
            let (target, column, value) = (Target::on("명단", range), column.to_string(), value.to_string());
            p.macros[0].steps = vec![Action::Highlight { target, column, op: CmpOp::Ge, value, rest: More::default(), fill: [255, 0, 0] }.into()];
            let call = if lang == Lang::Vba { "EX_Highlight " } else { "exHighlight_(" };
            generate(&p, lang).code.lines().find(|l| l.trim_start().starts_with(call)).unwrap().to_string()
        };
        // 열을 적으면 행 전체가 그 열을 보고, 적지 않으면 칸마다 자기 값을 본다.
        assert!(line("A2:F", "c", "10", Lang::Vba).contains(", Array(\"$C2\", \">=\", \"10\"), False, RGB(255, 0, 0)"));
        assert!(line("C3:D", "", "a\"b", Lang::Vba).contains(", Array(\"C3\", \">=\", \"a\"\"b\"), False, RGB(255, 0, 0)"));
        assert!(line("A2:F", "c", "{기준}", Lang::Vba).contains("\"$C2\", \">=\", "));
        assert!(line("A2:F", "c", "10", Lang::Gas).contains(", [\"$C2\", \">=\", \"10\"], false, \"#ff0000\""));
    }

    #[test]
    fn finds_ranges_without_an_end() {
        let ends = |f: &str| {
            let parts = split_open(f);
            assert_eq!(parts.iter().map(|p| p.0).collect::<String>(), f);
            parts.into_iter().map(|(t, s)| format!("{t}{}", s.map_or("".into(), |(s, r)| format!("<{s} {r}>")))).collect::<String>()
        };
        for (f, want) in [
            ("=SUM(D2:D)", "=SUM(D2:D< D2:D>)"),
            ("=RANK(C2,$C$2:$C,0)", "=RANK(C2,$C$2:$C< C2:C>,0)"),
            ("=SUM(D2:D)/SUM('단가 표'!$B2:b)", "=SUM(D2:D< D2:D>)/SUM('단가 표'!$B2:b<단가 표 B2:B>)"),
            ("=SUM(단가표!B2:B)+SUM('그''s'!A1:A)", "=SUM(단가표!B2:B<단가표 B2:B>)+SUM('그''s'!A1:A<그's A1:A>)"),
            // 끝 행이 있거나, 열 전체이거나, 글자 안에 있으면 그대로 둔다.
            ("=SUM(D2:D10,D2:$D$9,D:D,$D:$D,D2:D{행})", "=SUM(D2:D10,D2:$D$9,D:D,$D:$D,D2:D{행})"),
            ("=\"D2:D\"&'D2:D'!A1&A1", "=\"D2:D\"&'D2:D'!A1&A1"),
            ("=D2", "=D2"),
            ("=가D2:D", "=가D2:D"),
        ] {
            assert_eq!(ends(f), want);
        }
    }

    #[test]
    fn new_columns_follow_the_table_of_the_formula() {
        let at = |range: &str, f: &str| by_formula(format!("EX_Data(ws, \"{range}\")"), "EX_", &Target::cur(range), f);
        for (range, f, want) in [
            ("J4:J", "=D4*E4", "EX_Data(ws, \"J4:J\", \"D4\")"),
            ("J4:J", "=IF(\"A4\"=\"\",'A4'!B4+단가표!C4,SUM($e$4:E4))", "EX_Data(ws, \"J4:J\", \"E4\")"),
            // 다른 행이나 다른 시트만 가리키면 따를 것이 없다.
            ("J4:J", "=LOG10(D3)+단가표!C4:D4+TODAY()", "EX_Data(ws, \"J4:J\")"),
            ("J4:J", "=J4+1", "EX_Data(ws, \"J4:J\")"),
        ] {
            assert_eq!(at(range, f), want, "{f}");
        }
        assert_eq!(by_formula("ws.Range(\"J4\")".into(), "EX_", &Target::cur("J4"), "=D4"), "ws.Range(\"J4\")");
    }
}
