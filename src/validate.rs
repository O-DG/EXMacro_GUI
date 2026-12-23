//! 실행하기 전에 잡을 수 있는 실수를 찾는다.

use crate::addr;
use crate::model::*;
use crate::template_text::{self as tt, Part};

#[derive(Debug, Clone, PartialEq, Eq)]
pub enum Level {
    Error,
    Warning,
}

/// 블록 위치: (순번, 하위 목록 번호) 쌍을 바깥에서 안쪽으로. 마지막 쌍의 하위 번호는 쓰지 않는다.
pub type Path = Vec<(usize, usize)>;

#[derive(Debug, Clone)]
pub struct Issue {
    pub level: Level,
    pub macro_index: usize,
    pub path: Path,
    pub text: String,
}

struct V<'a> {
    out: Vec<Issue>,
    mi: usize,
    path: Path,
    vars: Vec<String>,
    in_row: bool,
    /// 연결한 엑셀 파일의 시트 이름(없으면 검사하지 않음)
    sheets: Option<&'a [String]>,
    /// 이 매크로가 만드는 시트 이름
    made: Vec<String>,
}

pub fn check(p: &Project, sheets: Option<&[String]>) -> Vec<Issue> {
    let mut out = Vec::new();
    for (mi, m) in p.macros.iter().enumerate() {
        let mut v = V { out: vec![], mi, path: vec![], vars: vec![], in_row: false, sheets, made: vec![] };
        if m.name.trim().is_empty() {
            v.err("매크로 이름을 입력하세요");
        }
        if p.macros[..mi].iter().any(|o| o.name.trim() == m.name.trim()) {
            v.warn("같은 이름의 매크로가 있어 뒤에 번호가 붙습니다");
        }
        if m.steps.iter().all(|s| !s.enabled) {
            v.warn("실행할 블록이 없습니다");
        }
        v.steps(&m.steps, 0);
        out.append(&mut v.out);
    }
    out
}

pub fn has_errors(issues: &[Issue]) -> bool {
    issues.iter().any(|i| i.level == Level::Error)
}

fn parse_date(s: &str) -> bool {
    chrono::NaiveDate::parse_from_str(s.trim(), "%Y-%m-%d").is_ok()
}

impl V<'_> {
    fn push(&mut self, level: Level, text: String) {
        self.out.push(Issue { level, macro_index: self.mi, path: self.path.clone(), text });
    }
    fn err(&mut self, t: impl Into<String>) {
        self.push(Level::Error, t.into());
    }
    fn warn(&mut self, t: impl Into<String>) {
        self.push(Level::Warning, t.into());
    }

    fn steps(&mut self, steps: &[Step], slot: usize) {
        if let Some(l) = self.path.last_mut() {
            l.1 = slot;
        }
        for (i, s) in steps.iter().enumerate() {
            if s.enabled {
                self.path.push((i, 0));
                self.action(&s.action);
                self.path.pop();
            }
        }
    }

    fn text(&mut self, what: &str, s: &str) {
        match tt::parse(s) {
            Err(e) => self.err(format!("{what}: {e}")),
            Ok(parts) => {
                for p in parts {
                    match p {
                        Part::Var(v) => self.var(&v),
                        Part::Row | Part::RowCell(_) if !self.in_row => {
                            self.err(format!("{what}: {{행}}, {{열:…}}은 '각 행마다 반복' 안에서만 쓸 수 있습니다"))
                        }
                        _ => {}
                    }
                }
            }
        }
    }

    fn var(&mut self, name: &str) {
        let n = name.trim();
        if n.is_empty() {
            self.err("변수를 선택하세요");
        } else if !self.vars.iter().any(|v| v.eq_ignore_ascii_case(n)) {
            self.err(format!("변수 '{n}'에 값을 저장하는 블록이 앞에 없습니다"));
        }
    }

    fn define(&mut self, name: &str) {
        let n = name.trim();
        if n.is_empty() {
            return self.err("변수 이름을 입력하세요");
        }
        if crate::codegen::ident(n).is_empty() || n.contains(['{', '}', ':']) || ["행", "오늘", "지금"].contains(&n) {
            return self.err(format!("'{n}'은(는) 변수 이름으로 쓸 수 없습니다"));
        }
        self.vars.push(n.to_string());
    }

    fn sheet_name(&mut self, s: &str) {
        self.text("시트 이름", s);
        if s.trim().is_empty() {
            self.err("시트 이름을 입력하세요");
        } else if tt::is_plain(s) {
            if s.chars().count() > 31 {
                self.err("시트 이름은 31자까지 쓸 수 있습니다");
            }
            if s.contains(['\\', '/', '?', '*', '[', ']', ':']) {
                self.err("시트 이름에는 \\ / ? * [ ] : 를 쓸 수 없습니다");
            }
        }
    }

    fn makes(&mut self, s: &str) {
        self.sheet_name(s);
        self.made.push(s.to_lowercase());
    }

    fn sheet(&mut self, s: &SheetRef) {
        if let SheetRef::Named(n) = s {
            self.sheet_name(n);
            let known = self.sheets.is_none_or(|l| l.iter().any(|x| x.to_lowercase() == n.to_lowercase()));
            // 이름이 실행 중에 정해지는 시트는 미리 확인할 수 없다.
            if !known && tt::is_plain(n) && !self.made.contains(&n.to_lowercase()) {
                self.warn(format!("연결한 파일에 '{n}' 시트가 없습니다"));
            }
        }
    }

    fn range_text(&mut self, r: &str) {
        if r.trim().is_empty() {
            return self.err("범위를 입력하세요 (예: A1, A2:D, * 는 전체 데이터)");
        }
        self.text("범위", r);
        let ok = tt::with_placeholder(r).is_some_and(|s| addr::parse_range(&s).is_some());
        if !ok && tt::parse(r).is_ok() {
            self.err(format!("'{r}'은(는) 올바른 범위가 아닙니다 (예: A1, A1:D10, A2:D, *)"));
        }
    }

    fn target(&mut self, t: &Target) {
        self.sheet(&t.sheet);
        self.range_text(&t.range);
    }

    fn dest(&mut self, t: &Target) {
        if let SheetRef::Named(n) = &t.sheet {
            self.makes(n);
        }
        self.range_text(&t.range);
    }

    fn table(&mut self, t: &Target, cols: &str) {
        self.target(t);
        if !tt::is_plain(&t.range) {
            return self.err("이 블록의 범위에는 {변수}를 쓸 수 없습니다");
        }
        self.cols(&t.range, cols);
    }

    fn cols(&mut self, range: &str, cols: &str) {
        match addr::parse_cols(cols) {
            None => self.err(format!("열 이름 '{cols}'이(가) 올바르지 않습니다 (예: A 또는 A, C)")),
            Some(list) => {
                if let Some(r) = addr::parse_range(range) {
                    for c in list {
                        if !r.contains_col(c) {
                            self.err(format!("{}열은 범위 {range} 밖에 있습니다", addr::num_to_col(c)));
                        }
                    }
                }
            }
        }
    }

    fn value(&mut self, v: &Value) {
        match v {
            Value::Text(s) => self.text("값", s),
            Value::Number(n) => {
                if !n.trim().parse::<f64>().is_ok_and(f64::is_finite) {
                    self.err(format!("'{n}'은(는) 숫자가 아닙니다"));
                }
            }
            Value::Cell(t) => {
                self.target(t);
                let p = tt::with_placeholder(&t.range).unwrap_or_default();
                if addr::parse_range(&p).is_some_and(|r| !r.is_single_cell()) {
                    self.err("값을 읽을 때는 셀 하나만 지정하세요");
                }
            }
            Value::RowCell(c) => {
                if addr::col_to_num(c.trim()).is_none() {
                    self.err(format!("열 이름 '{c}'이(가) 올바르지 않습니다"));
                }
                self.need_row();
            }
            Value::RowNumber => self.need_row(),
            Value::Var(n) => self.var(n),
            Value::Today | Value::Now => {}
        }
    }

    fn need_row(&mut self) {
        if !self.in_row {
            self.err("'현재 행'은 '각 행마다 반복' 안에서만 쓸 수 있습니다");
        }
    }

    fn criterion(&mut self, op: CmpOp, value: &str) {
        if !op.needs_right() {
            return;
        }
        self.text("비교 값", value);
        if value.trim().is_empty() {
            self.err("비교할 값을 입력하세요");
        } else if op.is_ordering() && tt::is_plain(value) && value.trim().parse::<f64>().is_err() && !parse_date(value) {
            self.err("크기 비교에는 숫자나 날짜(예: 2026-01-31)를 입력하세요");
        }
    }

    fn body(&mut self, body: &[Step], slot: usize, name: &str) {
        if body.iter().all(|s| !s.enabled) {
            self.warn(format!("'{name}'에 블록이 없습니다"));
        }
        self.steps(body, slot);
    }

    fn action(&mut self, a: &Action) {
        match a {
            Action::SetValue { target, value } => {
                self.target(target);
                self.value(value);
            }
            Action::SetFormula { target, formula } => {
                self.target(target);
                self.text("수식", formula);
                if !formula.trim_start().starts_with('=') {
                    self.err("수식은 =로 시작해야 합니다");
                }
                let (o, c) = (formula.matches('(').count(), formula.matches(')').count());
                if o != c {
                    self.warn("수식의 괄호 짝이 맞지 않습니다");
                }
            }
            Action::Clear { target, .. }
            | Action::Format { target, .. }
            | Action::AutoFit { target }
            | Action::TextTransform { target, .. }
            | Action::DeleteEmptyRows { target } => {
                self.target(target);
                if let Action::Format { format, .. } = a
                    && *format == Format::default()
                {
                    self.warn("바꿀 서식을 하나 이상 고르세요");
                }
            }
            Action::Copy { from, to, .. } => {
                self.target(from);
                self.dest(to);
            }
            Action::Replace { target, find, with, .. } => {
                self.target(target);
                self.text("찾을 내용", find);
                self.text("바꿀 내용", with);
                if find.is_empty() {
                    self.err("찾을 내용을 입력하세요");
                }
            }
            Action::Highlight { target, column, op, value, .. } => {
                if column.trim().is_empty() {
                    self.target(target);
                    if !tt::is_plain(&target.range) {
                        self.err("이 블록의 범위에는 {변수}를 쓸 수 없습니다");
                    }
                } else {
                    self.target(target);
                    if addr::col_to_num(column.trim()).is_none() {
                        self.err(format!("열 이름 '{column}'이(가) 올바르지 않습니다"));
                    }
                }
                self.criterion(*op, value);
            }
            Action::Sort { target, column, .. } => self.table(target, column),
            Action::RemoveDuplicates { target, columns, .. } => self.table(target, columns),
            Action::Filter { target, column, op, value } => {
                self.table(target, column);
                self.criterion(*op, value);
            }
            Action::GroupSummary { source, key, value, dest, .. } => {
                self.table(source, key);
                self.cols(&source.range, value);
                self.dest(dest);
                if source.sheet == dest.sheet && addr::parse_range(&source.range).is_some_and(|s| {
                    addr::parse_cell(&dest.range).is_some_and(|(c, r)| s.contains_col(c) && r >= s.row1)
                }) {
                    self.err("결과 위치가 원본 데이터와 겹칩니다. 다른 시트나 빈 열을 지정하세요");
                }
            }
            Action::Chart { source, title, at, .. } => {
                self.target(source);
                self.text("차트 제목", title);
                if addr::parse_cell(at).is_none() {
                    self.err("차트를 놓을 셀을 하나 지정하세요 (예: D2)");
                }
            }
            Action::AddSheet { name, .. } => self.makes(name),
            Action::CopySheet { from, name } => {
                self.sheet(from);
                self.makes(name);
            }
            Action::RenameSheet { sheet, name } => {
                self.sheet(sheet);
                self.makes(name);
            }
            Action::DeleteSheet { name } => self.sheet_name(name),
            Action::ActivateSheet { sheet } => self.sheet(sheet),
            Action::MergeSheets { dest, .. } => self.makes(dest),
            Action::SplitByColumn { source, column, prefix } => {
                self.table(source, column);
                self.text("시트 이름 앞글자", prefix);
            }
            Action::RowsCols { sheet, axis, at, count, .. } => {
                self.sheet(sheet);
                self.text("위치", at);
                let ok = match axis {
                    RowOrCol::Row => {
                        !tt::is_plain(at) || at.trim().parse::<u32>().is_ok_and(|n| (1..=addr::MAX_ROW).contains(&n))
                    }
                    RowOrCol::Col => addr::col_to_num(at.trim()).is_some(),
                };
                if !ok {
                    self.err(format!("{} 위치가 올바르지 않습니다", axis.label()));
                }
                if *count == 0 {
                    self.err("개수는 1 이상이어야 합니다");
                }
            }
            Action::ForEachRow { sheet, start_row, key_column, bottom_up, body } => {
                self.sheet(sheet);
                if *start_row == 0 {
                    self.err("시작 행은 1 이상이어야 합니다");
                }
                if addr::col_to_num(key_column.trim()).is_none() {
                    self.err("기준 열이 올바르지 않습니다 (예: A)");
                }
                let deletes = body.iter().any(
                    |s| matches!(&s.action, Action::RowsCols { op: InsDel::Delete, axis: RowOrCol::Row, .. } if s.enabled)
                        || matches!(&s.action, Action::If { then, .. } if then.iter().any(|t| matches!(t.action, Action::RowsCols { op: InsDel::Delete, axis: RowOrCol::Row, .. }))),
                );
                if deletes && !bottom_up {
                    self.warn("반복 안에서 행을 지우면 다음 행을 건너뜁니다. '아래에서 위로'를 켜세요");
                }
                let was = std::mem::replace(&mut self.in_row, true);
                self.body(body, 0, "반복할 작업");
                self.in_row = was;
            }
            Action::ForEachSheet { exclude, body } => {
                self.text("제외할 시트", exclude);
                let was = std::mem::replace(&mut self.in_row, false);
                self.body(body, 0, "반복할 작업");
                self.in_row = was;
            }
            Action::Repeat { count, var, body } => {
                self.value(count);
                if !var.trim().is_empty() {
                    self.define(var);
                }
                self.body(body, 0, "반복할 작업");
            }
            Action::If { cond, then, otherwise } => {
                self.value(&cond.left);
                if cond.op.needs_right() {
                    self.value(&cond.right);
                }
                if otherwise.is_empty() {
                    self.body(then, 0, "맞으면");
                } else {
                    self.steps(then, 0);
                }
                self.steps(otherwise, 1);
            }
            Action::SetVar { name, value } => {
                self.value(value);
                self.define(name);
            }
            Action::Calc { name, a, b, .. } => {
                self.value(a);
                self.value(b);
                self.define(name);
            }
            Action::RangeStat { name, target, .. } => {
                self.target(target);
                self.define(name);
            }
            Action::Message { text } | Action::Confirm { text } => self.text("메시지", text),
            Action::Ask { name, prompt, default } => {
                self.text("질문", prompt);
                self.text("기본값", default);
                self.define(name);
            }
            Action::ExportPdf { sheet, file_name } => {
                self.sheet(sheet);
                self.text("파일 이름", file_name);
                if file_name.trim().is_empty() {
                    self.err("파일 이름을 입력하세요");
                }
            }
            Action::Custom { vba, gas } => {
                if vba.trim().is_empty() != gas.trim().is_empty() {
                    let missing = if vba.trim().is_empty() { "VBA" } else { "Apps Script" };
                    self.warn(format!("{missing} 코드가 비어 있어 그쪽에서는 아무 일도 하지 않습니다"));
                }
            }
            Action::Stop | Action::Note { .. } => {}
        }
    }
}

#[cfg(test)]
mod tests {
    use super::*;

    fn issues(a: Action) -> Vec<String> {
        let mut p = Project::default();
        p.macros[0].steps = vec![a.into()];
        check(&p, Some(&["Sheet1".into()])).into_iter().map(|i| i.text).collect()
    }

    #[test]
    fn finds_mistakes() {
        let t = Target::cur;
        assert!(issues(Action::SetValue { target: t("A0"), value: Value::text("") })[0].contains("올바른 범위"));
        assert!(issues(Action::SetValue { target: t("C{행}"), value: Value::text("") })[0].contains("각 행마다"));
        assert!(issues(Action::Message { text: "{없음}".into() })[0].contains("변수 '없음'"));
        assert!(issues(Action::Sort { target: t("B1:D9"), column: "A".into(), ascending: true, header: true })[0].contains("밖에"));
        assert!(issues(Action::ActivateSheet { sheet: SheetRef::named("x") })[0].contains("시트가 없습니다"));
        assert!(issues(Action::MergeSheets { dest: "a/b".into(), header: true })[0].contains("쓸 수 없습니다"));
        assert!(issues(Action::SetValue { target: t("A1"), value: Value::Today }).is_empty());
    }

    #[test]
    fn path_points_at_nested_step() {
        let mut p = Project::default();
        p.macros[0].steps = vec![
            Action::Stop.into(),
            Action::If {
                cond: Condition { left: Value::Today, op: CmpOp::Empty, right: Value::text("") },
                then: vec![Action::Stop.into()],
                otherwise: vec![Action::Stop.into(), Action::DeleteSheet { name: String::new() }.into()],
            }
            .into(),
        ];
        let e = check(&p, None);
        assert_eq!(e[0].path, vec![(1, 1), (1, 0)]);
    }
}
