//! 블록 → 코드 변환. 두 언어가 같은 결과를 내도록 판정·변환 규칙은 도우미 함수(`EX_`, `ex…_`)에 모은다.

pub mod gas;
pub mod highlight;
pub mod vba;

use crate::addr;
use crate::model::*;
use crate::template_text::{self as tt, Part};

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
    match lang {
        Lang::Vba => vba::generate(p),
        Lang::Gas => gas::generate(p, true),
    }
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

/// 언어별 표현식 문법. 공통 순회 로직이 이 트레이트로 조각을 만든다.
pub(crate) trait Syntax {
    fn lit(&self, s: &str) -> String;
    fn concat(&self) -> &'static str;
    fn to_text(&self, expr: &str) -> String;
    fn row_text(&self, row: &str) -> String;
    fn cell_in_row(&self, sheet: &str, row: &str, col: &str) -> String;
    fn today_text(&self) -> String;
    fn now_text(&self) -> String;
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
            Part::Var(v) => sx.to_text(&var_ident(v)),
            Part::Row => sx.row_text(&row.1),
            Part::RowCell(c) => sx.to_text(&sx.cell_in_row(&row.0, &row.1, c)),
            Part::Today => sx.today_text(),
            Part::Now => sx.now_text(),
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
    addr::col_to_num(col.trim()).unwrap_or(1) as i64 - first as i64 + 1
}

/// 비교 값을 수식 조각으로: 숫자와 날짜는 그대로, 나머지는 따옴표로 감싼다.
pub(crate) fn formula_literal(v: &str) -> String {
    let t = v.trim();
    if t.parse::<f64>().is_ok_and(f64::is_finite) {
        return t.to_string();
    }
    if let Ok(d) = chrono::NaiveDate::parse_from_str(t, "%Y-%m-%d") {
        return d.format("DATE(%Y,%-m,%-d)").to_string();
    }
    format!("\"{}\"", v.replace('"', "\"\""))
}

/// 조건부 강조 수식. 비교 값 자리는 `\u{1}`로 비워 둔다.
pub(crate) fn highlight_formula(target: &Target, column: &str, op: CmpOp) -> String {
    let (c, r) = addr::parse_range(&target.range).map_or((1, 1), |r| (r.col1, r.row1));
    let cell = match addr::col_to_num(column.trim()) {
        Some(col) => format!("${}{r}", addr::num_to_col(col)),
        None => addr::cell_name(c, r),
    };
    const V: &str = "\u{1}";
    match op {
        CmpOp::Eq => format!("=AND({cell}<>\"\",{cell}={V})"),
        CmpOp::Ne => format!("=AND({cell}<>\"\",{cell}<>{V})"),
        CmpOp::Gt | CmpOp::Ge | CmpOp::Lt | CmpOp::Le => format!("=AND(ISNUMBER({cell}),{cell}{}{V})", op.code()),
        CmpOp::Contains => format!("=ISNUMBER(SEARCH({V},{cell}))"),
        CmpOp::NotContains => format!("=AND({cell}<>\"\",ISERROR(SEARCH({V},{cell})))"),
        CmpOp::StartsWith => format!("=LEFT({cell},LEN({V}))={V}"),
        CmpOp::Empty => format!("=LEN(TRIM({cell}))=0"),
        CmpOp::NotEmpty => format!("=LEN(TRIM({cell}))>0"),
    }
}

/// 본문에서 쓰인 도우미만 골라 덧붙인다. 도우미끼리의 의존도 따라간다.
pub(crate) fn used_helpers(body: &str, all: &[(&'static str, &'static str)]) -> Vec<&'static str> {
    let mentions = |code: &str, name: &str| {
        code.match_indices(name).any(|(i, _)| {
            !code[i + name.len()..].starts_with(|c: char| c.is_ascii_alphanumeric() || c == '_')
                && !code[..i].ends_with(|c: char| c.is_ascii_alphanumeric() || c == '_')
        })
    };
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
    fn macro_names_are_runnable() {
        let mut p = Project::default();
        p.macros = ["ABC1", "Format", "2월 정산", "표 서식!", "표_서식", "", "EX_Range", "🎉"]
            .iter()
            .map(|n| Macro { name: n.to_string(), description: String::new(), steps: vec![] })
            .collect();
        assert_eq!(
            macro_idents(&p),
            ["M_ABC1", "M_Format", "M_2월_정산", "표_서식", "표_서식_2", "매크로6", "M_EX_Range", "매크로8"]
        );
    }

    #[test]
    fn literals_for_formulas() {
        assert_eq!(formula_literal("10"), "10");
        assert_eq!(formula_literal("2026-01-05"), "DATE(2026,1,5)");
        assert_eq!(formula_literal("a\"b"), "\"a\"\"b\"");
        assert_eq!(formula_literal("inf"), "\"inf\"");
    }
}
