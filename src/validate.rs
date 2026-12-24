//! 실행하기 전에 잡을 수 있는 실수를 찾는다.

use crate::addr;
use crate::formula;
use crate::fit::{Area, area, areas, compare, half_empty, title_row, typed_columns, values_of};
use crate::loose;
use crate::model::*;
use crate::preview::SheetPreview;
use crate::template_text::{self as tt, Part, Token};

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
    /// 한 번에 고칠 수 있으면 그 방법
    pub fix: Option<Fix>,
}

#[derive(Debug, Clone, PartialEq)]
pub struct Fix {
    /// 단추에 적을 말
    pub label: String,
    pub action: Action,
    /// 블록을 `action`으로 바꾸지 않고 그 앞에 넣는다.
    pub before: bool,
}

/// 매크로를 쓸 엑셀 파일
#[derive(Clone, Copy)]
pub struct Book<'a> {
    pub sheets: &'a [SheetPreview],
    /// 실행할 때 보고 있을 시트. 모르면 없다.
    pub shown: Option<usize>,
}

struct V<'a> {
    out: Vec<Issue>,
    mi: usize,
    path: Path,
    vars: Vec<String>,
    in_row: bool,
    /// 연결한 엑셀 파일(없으면 검사하지 않음)
    book: Option<Book<'a>>,
    /// 이 블록을 실행할 때 '현재 시트'인, 파일의 시트
    now: Option<usize>,
    /// 앞의 블록이 모양을 바꿔 더는 표와 견줄 수 없는 시트
    changed: Vec<usize>,
    /// 표 가운데의 합계 줄을 이미 알린 시트
    told: Vec<usize>,
    /// 앞의 블록이 숫자나 날짜로 바꾼 범위: (시트, 범위, 변환). 새 값으로 채웠으면 변환은 없다.
    turned: Vec<(usize, addr::RangeSpec, Option<TextOp>)>,
    /// 앞의 블록이 글자를 찾아 바꾼 시트
    replaced: Vec<usize>,
    /// 안쪽부터 바깥쪽으로, 행마다 반복하는 (시트, 시작 행)
    rows: Vec<(SheetRef, u32)>,
    /// 이 매크로가 만드는 시트 이름
    made: Vec<String>,
    /// '필터' 블록을 쓴 시트
    filtered: Vec<SheetRef>,
    /// 반복 블록 안
    looped: bool,
}

pub fn check(p: &Project, book: Option<Book>) -> Vec<Issue> {
    let mut out = Vec::new();
    for (mi, m) in p.macros.iter().enumerate() {
        let mut v = V {
            out: vec![],
            mi,
            path: vec![],
            vars: vec![],
            in_row: false,
            book,
            now: book.and_then(|b| b.shown.or((b.sheets.len() == 1).then_some(0))),
            changed: vec![],
            told: vec![],
            turned: vec![],
            replaced: vec![],
            rows: vec![],
            made: vec![],
            filtered: vec![],
            looped: false,
        };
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

/// 범위를 바꾼 블록. `header`면 '첫 행은 제목'도 켠다.
fn with_range(a: &Action, range: &str, header: bool) -> Action {
    let mut a = a.clone();
    match &mut a {
        Action::Sort { target: t, header: h, .. }
        | Action::RemoveDuplicates { target: t, header: h, .. }
        | Action::GroupSummary { source: t, header: h, .. }
        | Action::TotalRow { target: t, header: h, .. } => (t.range, *h) = (range.into(), *h || header),
        Action::MatchRows { source: t, .. }
        | Action::SplitByColumn { source: t, .. }
        | Action::Chart { source: t, .. }
        | Action::Filter { target: t, .. }
        | Action::RangeStat { target: t, .. } => t.range = range.into(),
        _ => {}
    }
    a
}

/// `H:I, K:M`
fn join(tables: &[Area]) -> String {
    tables.iter().map(Area::cols).collect::<Vec<_>>().join(", ")
}

/// 블록이 기준으로 삼는 첫 열(0부터)
fn key_of(a: &Action) -> Option<usize> {
    let (Action::Sort { column: c, .. }
    | Action::RemoveDuplicates { columns: c, .. }
    | Action::GroupSummary { key: c, .. }
    | Action::TotalRow { columns: c, .. }
    | Action::MatchRows { column: c, .. }
    | Action::SplitByColumn { column: c, .. }) = a
    else {
        return None;
    };
    addr::parse_cols(c)?.first().map(|c| *c as usize - 1)
}

/// 범위에 나란히 놓인 표가 둘 이상 들어 있으면, `key`열이 든 표만 담은 범위와 다른 표의 열들
fn one_table(s: &SheetPreview, range: &str, key: Option<usize>) -> Option<(String, String)> {
    let at = addr::parse_range(range)?;
    let (a, b) = (at.col1 as usize - 1, at.col2.map_or(usize::MAX, |c| c as usize - 1));
    let inside: Vec<Area> = areas(s).into_iter().filter(|t| t.first <= b && t.last >= a).collect();
    let mine = inside.iter().find(|t| key.is_some_and(|k| (t.first..=t.last).contains(&k))).or(inside.first())?.clone();
    let others: Vec<Area> = inside.into_iter().filter(|t| t.first > mine.last || t.last < mine.first).collect();
    let end = at.row2.map_or(String::new(), |r| r.to_string());
    let better = format!("{}{}:{}{end}", addr::num_to_col(mine.first as u32 + 1), at.row1.max(mine.head as u32), addr::num_to_col(mine.last as u32 + 1));
    (!others.is_empty()).then(|| (better, join(&others)))
}

/// 매크로가 숫자로 읽는 글자인가? 15자리가 넘는 번호는 글자로 본다.
fn as_number(s: &str) -> Option<f64> {
    let digits = s.trim().replace(',', "");
    number(s).filter(|_| digits.len() <= 15 || !digits.bytes().all(|b| b.is_ascii_digit()))
}

/// 매크로가 날짜로 읽는 글자인가? `2026-01-05`나 `2026-01-05 14:00`
fn is_date(s: &str) -> bool {
    let s = s.trim();
    let day = |d: &str| d.len() == 10 && chrono::NaiveDate::parse_from_str(d, "%Y-%m-%d").is_ok();
    s.split_once(' ').map_or(day(s), |(d, t)| day(d) && ["%H:%M", "%H:%M:%S"].iter().any(|f| chrono::NaiveTime::parse_from_str(t, f).is_ok()))
}

/// 사람이 적은 숫자나 날짜를 매크로가 읽는 모양으로 바꾼다: `2026.1.5` → `2026-01-05`, `1,200원` → `1200`
fn tidy(s: &str) -> Option<String> {
    let day = loose::date(s).filter(|_| !s.contains([':', '시'])).map(|d| d.to_string());
    day.or_else(|| loose::number(s).map(|n| n.to_string())).filter(|t| t != s.trim())
}

/// 매크로가 `cell`을 조건에 맞는 값으로 볼까? `EX_Test`와 같은 규칙이고 크기는 견주지 않는다.
fn meets(cell: &str, op: CmpOp, value: &str) -> bool {
    let (c, v) = (cell.to_lowercase(), value.to_lowercase());
    match op {
        CmpOp::Contains => c.contains(&v),
        CmpOp::StartsWith => c.starts_with(&v),
        _ => {
            // 날짜만 적으면 그날 하루를 말한다.
            let same_day = is_date(&v) && c.strip_prefix(&v).is_some_and(|t| t.starts_with(' '));
            let close = |(a, b): (f64, f64)| (a - b).abs() <= a.abs().max(b.abs()) * 1e-15;
            c == v || same_day || as_number(&c).zip(as_number(&v)).is_some_and(close)
        }
    }
}

/// 비교 값을 바꾼 블록
fn with_value(a: &Action, new: &str) -> Action {
    let (mut a, new) = (a.clone(), tt::literal(new));
    match &mut a {
        Action::Highlight { value, .. } | Action::Filter { value, .. } | Action::MatchRows { value, .. } => *value = new,
        Action::If { cond, .. } => cond.right = Value::Text(new),
        _ => {}
    }
    a
}

impl<'a> V<'a> {
    fn push(&mut self, level: Level, text: String) {
        self.out.push(Issue { level, macro_index: self.mi, path: self.path.clone(), text, fix: None });
    }
    fn err(&mut self, t: impl Into<String>) {
        self.push(Level::Error, t.into());
    }
    fn warn(&mut self, t: impl Into<String>) {
        self.push(Level::Warning, t.into());
    }
    /// 단추를 누르면 블록을 `action`으로 바꾼다.
    fn warn_fix(&mut self, t: impl Into<String>, label: impl Into<String>, action: Action, before: bool) {
        self.warn(t);
        self.fix(label, action, before);
    }
    /// 방금 알린 것을 고치는 단추를 붙인다.
    fn fix(&mut self, label: impl Into<String>, action: Action, before: bool) {
        if let Some(i) = self.out.last_mut() {
            i.fix = Some(Fix { label: label.into(), action, before });
        }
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
                        Part::Token(Token::Var(v), _) => self.var(&v),
                        Part::Token(Token::Row | Token::RowCell(_), _) if !self.in_row => {
                            self.err(format!("{what}: {{행}}, {{열:…}}은 '각 행마다 반복' 안에서만 쓸 수 있습니다"))
                        }
                        _ => {}
                    }
                }
            }
        }
    }

    fn start(&mut self, row: u32) {
        if !(1..=addr::MAX_ROW).contains(&row) {
            self.err("시작 행은 1 이상이어야 합니다");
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
        if crate::codegen::ident(n).is_empty() || n.contains(['{', '}', ':']) || ["행", "시트", "오늘", "지금"].contains(&n) {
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
            // 이름이 실행 중에 정해지는 시트는 미리 확인할 수 없다.
            if self.book.is_some() && self.find(s).is_none() && tt::is_plain(n) && !self.made.contains(&n.to_lowercase()) {
                self.warn(format!("연결한 파일에 '{n}' 시트가 없습니다"));
            }
        }
    }

    /// 연결한 파일에 있는 시트의 순번. 매크로가 만드는 시트는 내용을 모른다.
    fn find(&self, s: &SheetRef) -> Option<usize> {
        let SheetRef::Named(n) = s else { return self.now };
        let n = n.to_lowercase();
        let same = |x: &SheetPreview| tt::literal(&x.name).to_lowercase() == n;
        self.book.filter(|_| !self.made.contains(&n))?.sheets.iter().position(same)
    }

    /// 연결한 파일에서 이 블록이 다룰 시트. 앞의 블록이 모양을 바꾼 시트는 뺀다.
    fn sheet_of(&self, s: &SheetRef) -> Option<(usize, &'a SheetPreview)> {
        let i = self.find(s).filter(|i| !self.changed.contains(i))?;
        Some((i, self.book?.sheets.get(i)?))
    }

    /// 블록의 범위를 파일의 표와 견줘, 결과가 틀리거나 행이 어긋나게 될 점을 알린다.
    fn against_table(&mut self, a: &Action) {
        // 첫 행을 제목으로 보는가(따지지 않으면 None), 범위 밖의 열이 남으면 행이 어긋나는가
        let (t, title, whole) = match a {
            Action::Sort { target: t, header, .. } | Action::RemoveDuplicates { target: t, header, .. } => (t, Some(*header), true),
            Action::GroupSummary { source: t, header, .. } | Action::TotalRow { target: t, header, .. } => (t, Some(*header), false),
            Action::MatchRows { source: t, what, .. } => (t, Some(true), *what == RowsDo::Move),
            Action::SplitByColumn { source: t, .. } | Action::Chart { source: t, .. } | Action::Filter { target: t, .. } => (t, Some(true), false),
            Action::RangeStat { target: t, .. } => (t, None, false),
            Action::ForEachRow { sheet, start_row, .. } => {
                let head = self.sheet_of(sheet).and_then(|(_, s)| title_row(s)).filter(|h| *start_row as usize <= *h);
                if let Some(h) = head {
                    let mut new = a.clone();
                    if let Action::ForEachRow { start_row, .. } = &mut new {
                        *start_row = h as u32 + 1;
                    }
                    let text = format!("열 제목이 {h}행에 있어 제목도 데이터로 다룹니다. 시작 행을 {}행으로 바꾸세요", h + 1);
                    self.warn_fix(text, format!("{}행부터 시작하기", h + 1), new, false);
                }
                return;
            }
            Action::SetFormula { target: t, .. } | Action::SetValue { target: t, .. } => return self.fills_gap(t),
            Action::RowsCols { sheet, axis: RowOrCol::Row, op, at, .. } => {
                let tables = self.sheet_of(sheet).map(|(_, s)| areas(s)).unwrap_or_default();
                let above = at.trim().parse::<usize>().is_ok_and(|r| tables.iter().all(|t| r <= t.head));
                if let ([_, others @ ..], false) = (&tables[..], above)
                    && !others.is_empty()
                {
                    self.warn(match op {
                        InsDel::Insert => format!("행 전체에 넣으므로 나란히 있는 다른 표({}열)에도 빈 행이 생깁니다", join(others)),
                        InsDel::Delete => format!("행 전체를 지우므로 나란히 있는 다른 표({}열)의 행도 함께 지워집니다. 한 표의 행만 지우려면 '조건에 맞는 행 옮기기·지우기'를 쓰세요", join(others)),
                    });
                }
                return;
            }
            Action::MergeSheets { dest, exclude, .. } => {
                let skip = |n: &str| [exclude.split(',').map(str::trim).collect(), vec![dest.trim()]].concat().iter().any(|x| x.eq_ignore_ascii_case(n));
                let sheets = self.book.map_or(&[][..], |b| b.sheets).iter().enumerate();
                let two = sheets.filter(|(i, s)| !self.changed.contains(i) && !skip(&s.name)).find(|(_, s)| areas(s).len() > 1);
                if let Some((_, s)) = two {
                    self.warn(format!("'{}' 시트에는 표가 나란히 있습니다. 합칠 때는 모든 열을 모으므로 옆의 표도 함께 들어갑니다", s.name));
                }
                return;
            }
            Action::DeleteEmptyRows { target: t } => {
                let near = addr::parse_range(&t.range).map(|r| r.col1 as usize - 1);
                let row = self.sheet_of(&t.sheet).and_then(|(_, s)| Some((half_empty(s, &t.range)?, area(s, near)?.range)));
                if let Some((row, all)) = row {
                    let new = Action::DeleteEmptyRows { target: Target { sheet: t.sheet.clone(), range: all.clone() } };
                    let text = format!("{row}행처럼 이 범위의 칸만 비어 있고 다른 열에는 값이 있는 행도 통째로 지웁니다. 모든 칸이 빈 행만 지우려면 {all}처럼 적으세요");
                    self.warn_fix(text, format!("{all} 범위로 바꾸기"), new, false);
                }
                return;
            }
            _ => return,
        };
        let Some((i, s)) = self.sheet_of(&t.sheet) else { return };
        if !matches!(a, Action::Filter { .. } | Action::RangeStat { .. })
            && let Some((better, others)) = one_table(s, &t.range, key_of(a))
        {
            let text = format!("범위에 나란히 있는 다른 표({others}열)까지 들어 있어 한 표로 다룹니다. {better}처럼 표 하나만 적으세요");
            return self.warn_fix(text, format!("{better} 범위로 바꾸기"), with_range(a, &better, false), false);
        }
        let Some(c) = compare(s, &t.range) else { return };
        let head = c.head.unwrap_or(0);
        // 권하는 범위는 아래의 문제를 모두 고친 것이므로 가장 큰 문제 하나만 말한다.
        let better = c.better(title == Some(true) && (c.above || c.below), whole);
        // 필터는 합계 줄을 지우거나 세지 않고, 차트는 일부러 몇 행만 그릴 때가 많다.
        let counts = !matches!(a, Action::Filter { .. });
        let text = if whole && c.narrow {
            let what = match a {
                Action::Sort { .. } => "이 범위만 정렬하면 행이 어긋납니다",
                Action::RemoveDuplicates { .. } => "이 범위에서만 지우면 행이 어긋납니다",
                _ => "이 범위만 옮기면 그 값이 사라집니다",
            };
            Some(format!("범위 바로 옆의 열에도 데이터가 있어, {what}. 표 전체를 담으려면 {better}처럼 적으세요"))
        } else if title == Some(true) && c.above {
            Some(format!("열 제목은 {head}행에 있는데 범위가 그 위에서 시작해, 제목도 데이터로 다룹니다. {better}처럼 적으세요"))
        } else if title == Some(true) && c.below {
            Some(format!("범위의 첫 행을 제목으로 보고 빼는데, 열 제목은 {head}행에 있습니다. {better}처럼 적으세요"))
        } else if title == Some(false) && (c.above || c.titled) {
            let better = c.better(true, whole);
            let text = format!("{head}행의 열 제목도 데이터로 다룹니다. '첫 행은 제목'을 켜고 {better}처럼 적으세요");
            self.warn_fix(text, "첫 행을 제목으로 보기", with_range(a, &better, true), false);
            None
        } else if let Some((row, name)) = c.bottom.filter(|_| counts) {
            Some(format!("범위에 맨 아래의 '{name}' 줄({row}행)까지 들어 있어 데이터로 다룹니다. {better}처럼 적으면 그 줄을 뺍니다"))
        } else if c.short && counts && !matches!(a, Action::Chart { .. }) {
            Some(format!("범위의 끝 행 아래에도 데이터가 있습니다. {better}처럼 적으면 끝까지 다룹니다"))
        } else {
            None
        };
        if let Some(text) = text {
            self.warn_fix(text, format!("{better} 범위로 바꾸기"), with_range(a, &better, false), false);
        }
        // 조건에 맞는 행은 일부러 소계 줄을 고를 때도 있다. 같은 시트의 이야기는 한 번만 한다.
        let counts = counts && !matches!(a, Action::MatchRows { .. });
        if let Some((row, name)) = c.middle.filter(|_| counts && !self.told.contains(&i)) {
            self.told.push(i);
            self.warn(format!("'{}' 시트의 표 가운데({row}행)에 '{name}' 줄이 있습니다. 데이터로 다루므로 그런 줄을 지우고 쓰세요", s.name));
        }
    }

    /// 수식 하나의 결과가 여러 칸을 채운 곳은 정렬하거나 행을 지울 수 없고, 다른 값을 적으면 수식이 깨진다.
    fn on_spill(&mut self, a: &Action) {
        const COPY: &str = "'복사하기'(값만)로 다른 시트에 옮겨 쓰세요";
        let (Action::Sort { target: t, .. }
        | Action::RemoveDuplicates { target: t, .. }
        | Action::MatchRows { source: t, what: RowsDo::Move | RowsDo::Delete, .. }
        | Action::TotalRow { target: t, .. }
        | Action::Replace { target: t, .. }
        | Action::TextTransform { target: t, .. }
        | Action::FillBlanks { target: t, .. }
        | Action::SetValue { target: t, .. }
        | Action::SetFormula { target: t, .. }) = a
        else {
            return;
        };
        let Some((_, s)) = self.sheet_of(&t.sheet) else { return };
        let Some(mut at) = tt::with_placeholder(&t.range).and_then(|r| addr::parse_range(&r)) else { return };
        if !tt::is_plain(&t.range) {
            (at.row1, at.row2) = (self.rows.last().map_or(1, |r| r.1), None);
        }
        let hit = s.spills.iter().filter_map(|r| Some((r, addr::parse_range(r)?))).find(|(_, r)| r.overlaps(&at));
        let Some((r, spill)) = hit else { return };
        let last = at.col2.unwrap_or(s.total_cols as u32);
        let whole = spill.contains_col(at.col1) && spill.contains_col(last);
        let text = match a {
            Action::Sort { .. } => format!("수식 하나로 채운 칸({r})은 정렬할 수 없습니다. 수식이 가져오는 원본을 정렬하거나, {COPY}"),
            Action::RemoveDuplicates { .. } => format!("수식 하나로 채운 칸({r})에서는 중복된 행을 지울 수 없습니다. 수식이 가져오는 원본에서 지우거나, {COPY}"),
            Action::MatchRows { .. } if whole => format!("수식 하나로 채운 칸({r})에서는 행을 지울 수 없습니다. 수식이 가져오는 원본에서 지우거나, {COPY}"),
            Action::MatchRows { .. } => format!("{}행에 여러 칸({r})을 채우는 수식이 있어, 그 행을 지워야 하면 멈춥니다. 행마다 수식을 따로 넣으세요", spill.row1),
            Action::TotalRow { .. } => format!("수식 하나로 채운 칸({r})은 결과가 늘어나면 바로 아래의 합계 줄에 막혀 #분산! 오류가 됩니다. {COPY}"),
            Action::SetValue { .. } | Action::SetFormula { .. } => format!("수식 하나로 채운 칸({r})에 다른 값을 적으면 그 수식이 #분산! 오류가 됩니다. 다른 열에 적으세요"),
            _ if whole => format!("수식 하나로 채운 칸({r})은 바뀌지 않습니다. 수식이 가져오는 원본을 바꾸거나, {COPY}"),
            _ => return,
        };
        self.warn(text);
    }

    /// 나란히 있는 두 표 사이의 빈 열을 채우면 다음에 실행할 때 두 표를 한 표로 본다.
    fn fills_gap(&mut self, t: &Target) {
        let at = tt::with_placeholder(&t.range).and_then(|r| addr::parse_range(&r));
        let Some((at, (_, s))) = at.zip(self.sheet_of(&t.sheet)) else { return };
        let tables = areas(s);
        let (a, b) = (at.col1 as usize - 1, at.col2.unwrap_or(at.col1) as usize - 1);
        let left = tables.iter().find(|t| t.last + 1 == a);
        let right = tables.iter().find(|t| t.first == b + 1);
        if let (Some(left), Some(right)) = (left, right) {
            let free = tables.iter().map(|t| t.last).max().unwrap_or(b) as u32 + 3;
            let col = addr::num_to_col(at.col1);
            self.warn(format!(
                "{col}열을 채우면 {}열의 표와 {}열의 표가 붙어, 다음에 실행할 때 한 표로 봅니다. {}열처럼 떨어진 열에 적거나 두 표 사이에 빈 열을 더 넣으세요",
                left.cols(),
                right.cols(),
                addr::num_to_col(free)
            ));
        }
    }

    /// 글자로 저장된 숫자와 날짜는 더할 때 빠지고, 정렬하거나 크기를 견줄 때도 숫자와 따로 논다.
    fn typed_values(&mut self, a: &Action) {
        const NUMBER: &[TextOp] = &[TextOp::ToNumber];
        const BOTH: &[TextOp] = &[TextOp::ToNumber, TextOp::ToDate];
        let cols = |c: &str| addr::parse_cols(c);
        // (범위, 계산하는 열(없으면 범위의 모든 열), 숫자와 날짜 가운데 볼 것, 생기는 일)
        type Use<'b> = (&'b Target, Option<Vec<u32>>, &'static [TextOp], &'static str);
        let uses: Vec<Use> = match a {
            Action::RangeStat { target: t, func, .. } if *func != AggFunc::Count => {
                vec![(t, None, if matches!(func, AggFunc::Max | AggFunc::Min) { BOTH } else { NUMBER }, "계산에서 빠집니다")]
            }
            Action::GroupSummary { source: t, value, func, months, .. } => {
                let sum = (*func != AggFunc::Count).then(|| (t, cols(value), NUMBER, "계산에서 빠집니다"));
                let by = (!months.trim().is_empty()).then(|| (t, cols(months), &[TextOp::ToDate][..], "집계에서 빠집니다"));
                sum.into_iter().chain(by).collect()
            }
            Action::TotalRow { target: t, columns, .. } => vec![(t, cols(columns), NUMBER, "합계에서 빠집니다")],
            Action::Sort { target: t, column, .. } => vec![(t, cols(column), BOTH, "정렬 순서가 어긋납니다")],
            Action::Chart { source: t, .. } => vec![(t, None, NUMBER, "차트에 0으로 그려집니다")],
            Action::Highlight { target: t, column, op, .. } if op.is_ordering() => {
                vec![(t, cols(column).filter(|_| !column.trim().is_empty()), BOTH, "크기를 제대로 견주지 못합니다")]
            }
            Action::Filter { target: t, column, op, .. } | Action::MatchRows { source: t, column, op, .. } if op.is_ordering() => {
                vec![(t, cols(column), BOTH, "크기를 제대로 견주지 못합니다")]
            }
            _ => return,
        };
        for (t, cols, ops, what) in uses {
            let Some((i, s)) = self.sheet_of(&t.sheet) else { return };
            let Some(at) = addr::parse_range(&t.range) else { return };
            for c in typed_columns(s) {
                let used = at.contains_col(c.col) && cols.as_ref().is_none_or(|l| l.contains(&c.col)) && ops.contains(&c.op);
                let turned = self.turned.iter().any(|(k, r, op)| *k == i && r.contains_col(c.col) && op.is_none_or(|op| op == c.op));
                let fine = match a {
                    // 번호를 모두 글자로 저장했으면 그대로 정렬해도 된다.
                    Action::Sort { .. } => c.code && !c.mixed,
                    Action::MatchRows { .. } | Action::Filter { .. } => c.plain,
                    // 차트의 첫 열은 항목의 이름이다.
                    Action::Chart { .. } => c.col == at.col1,
                    _ => false,
                };
                if used && !turned && !fine {
                    let (kind, op) = if c.op == TextOp::ToDate { ("날짜가", "날짜로 변환") } else { ("숫자가", "숫자로 변환") };
                    let turn = Action::TextTransform { target: Target { sheet: t.sheet.clone(), range: c.range }, op: c.op };
                    let text = format!("{}에 글자로 저장된 {kind} 있어 {what}. 앞에서 '글자 다듬기'의 '{op}'을 하세요", c.name);
                    self.warn_fix(text, format!("앞에 '{op}' 넣기"), turn, true);
                }
            }
        }
    }

    /// 조건에 적은 값을 그 열(`col`이 비면 범위의 모든 열)에 있는 값과 견준다. 하나도 없으면 잘못 적은 것일 때가 많고,
    /// 앞뒤에 빈칸이 붙은 값은 눈에 띄지 않게 빠진다.
    fn against_values(&mut self, a: &Action, t: &Target, col: &str, op: CmpOp, value: &str) {
        let Some(value) = tt::with_placeholder(value).filter(|_| tt::is_plain(value) && !value.trim().is_empty()) else { return };
        if op.is_ordering() || matches!(op, CmpOp::NotContains) || loose::date(&value).is_some() && value.contains(':') {
            return;
        }
        let Some(((i, s), at)) = self.sheet_of(&t.sheet).zip(addr::parse_range(&t.range)) else { return };
        let cols = addr::col_to_num(col.trim()).map_or(at.col1..=at.col2.unwrap_or(at.col1), |c| c..=c);
        let turned: Vec<_> = self.turned.iter().filter(|(k, r, _)| *k == i && cols.clone().any(|c| r.contains_col(c))).collect();
        let same_text = |op: &Option<TextOp>| matches!(op, Some(TextOp::Trim | TextOp::Upper | TextOp::Lower));
        if self.replaced.contains(&i) || turned.iter().any(|(_, _, op)| !same_text(op)) {
            return;
        }
        let trimmed = turned.iter().any(|(_, _, op)| *op == Some(TextOp::Trim));
        let all: Vec<_> = cols.filter_map(|c| values_of(s, &t.range, c as usize - 1)).filter(|v| !v.list.is_empty()).collect();
        let cells = || all.iter().flat_map(|v| &v.list).map(|x| if trimmed { x.trim() } else { x.as_str() });
        let padded = |x: &&str| x.trim() != *x && meets(x.trim(), op, &value) && !meets(x, op, &value);
        if let Some(x) = cells().find(padded) {
            let place = all.iter().find(|v| v.list.iter().any(|y| y == x));
            let (name, range) = place.map_or((String::new(), t.range.clone()), |v| (v.name.clone(), v.range.clone()));
            self.warn(format!(
                "{name}에 '{x}'처럼 앞뒤에 빈칸이 붙은 값이 있어 '{}'과(와) 다르다고 봅니다. 앞에서 '글자 다듬기'의 '앞뒤 공백 제거'를 하세요",
                value.trim()
            ));
            // 반복 안에 넣으면 행마다 되풀이한다.
            if self.rows.is_empty() {
                let trim = Action::TextTransform { target: Target { sheet: t.sheet.clone(), range }, op: TextOp::Trim };
                self.fix("앞에 '앞뒤 공백 제거' 넣기", trim, true);
            }
            return;
        }
        if op == CmpOp::Ne || all.is_empty() || all.iter().any(|v| !v.all) || cells().any(|x| meets(x, op, &value)) {
            return;
        }
        let what = match op {
            CmpOp::Contains => format!("'{value}'을(를) 포함한 값이"),
            CmpOp::StartsWith => format!("'{value}'(으)로 시작하는 값이"),
            _ => format!("'{value}'인 값이"),
        };
        let have: Vec<&str> = cells().map(str::trim).collect();
        let squeeze = |x: &str| x.split_whitespace().collect::<String>().to_lowercase();
        let near = [Some(value.trim().to_string()), tidy(&value)].into_iter().flatten().find(|n| have.iter().any(|x| meets(x, op, n)));
        let near = near.or_else(|| have.iter().find(|x| squeeze(x) == squeeze(&value)).map(|x| x.to_string()));
        let clip = |x: &&str| if x.chars().count() > 20 { x.chars().take(20).chain(['…']).collect() } else { x.to_string() };
        let more = if have.len() > 5 { format!(" 등 {}가지", have.len()) } else { String::new() };
        let some = have.iter().take(5).map(clip).collect::<Vec<_>>().join(", ");
        let name = if all.len() == 1 { all[0].name.clone() } else { "범위".into() };
        self.warn(format!("{name}에 {what} 없어, 지금 파일에서는 맞는 행이 없습니다. 있는 값: {some}{more}"));
        if let Some(new) = near {
            self.fix(format!("비교 값을 '{new}'(으)로 바꾸기"), with_value(a, &new), false);
        }
    }

    /// 블록을 실행한 뒤의 '현재 시트'와, 행이나 열이 옮겨져 더는 견줄 수 없는 시트
    fn moves(&mut self, a: &Action) {
        let changed = match a {
            Action::ActivateSheet { sheet } => {
                self.now = self.find(sheet);
                return;
            }
            Action::TextTransform { target: t, .. } | Action::SetFormula { target: t, .. } | Action::SetValue { target: t, .. } => {
                let op = if let Action::TextTransform { op, .. } = a { Some(*op) } else { None };
                let at = tt::with_placeholder(&t.range).and_then(|r| addr::parse_range(&r));
                self.turned.extend(self.find(&t.sheet).zip(at).map(|(i, at)| (i, at, op)));
                return;
            }
            Action::AddSheet { .. } | Action::CopySheet { .. } => {
                self.now = None;
                return;
            }
            Action::Replace { target: t, .. } => return self.replaced.extend(self.find(&t.sheet)),
            Action::Custom { .. } => return self.changed.extend(0..self.book.map_or(0, |b| b.sheets.len())),
            Action::MatchRows { source: t, what: RowsDo::Move | RowsDo::Delete, .. }
            | Action::DeleteEmptyRows { target: t }
            | Action::Clear { target: t, .. }
            | Action::Copy { to: t, .. } => &t.sheet,
            Action::RowsCols { sheet, .. } => sheet,
            _ => return,
        };
        self.changed.extend(self.find(changed));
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

    /// `many`가 거짓이면 열을 하나만 받는다.
    fn table(&mut self, t: &Target, cols: &str, many: bool) {
        self.target(t);
        if !tt::is_plain(&t.range) {
            return self.err("이 블록의 범위에는 {변수}를 쓸 수 없습니다");
        }
        self.cols(&t.range, cols, many);
    }

    /// 필터로 숨은 행은 여러 칸에 쓰거나 복사·정렬할 때 빠진다.
    fn after_filter(&mut self, a: &Action) {
        let one_cell = |t: &Target| addr::parse_cell(&tt::with_placeholder(&t.range).unwrap_or_default()).is_some();
        let on = match a {
            Action::Filter { target, .. } => {
                self.filtered.push(target.sheet.clone());
                return;
            }
            Action::SaveSheet { sheet, .. } if self.filtered.contains(sheet) => {
                return self.warn(
                    "저장한 파일에는 필터로 숨긴 행도 모두 들어갑니다. 조건에 맞는 행만 저장하려면 \
                     '조건에 맞는 행 옮기기·지우기'로 다른 시트에 모은 뒤 그 시트를 저장하세요",
                );
            }
            // '현재 시트'가 다른 시트가 된다.
            Action::ActivateSheet { .. } => return self.filtered.retain(|s| *s != SheetRef::Current),
            Action::SetValue { target, .. } | Action::Format { target, .. } | Action::Clear { target, .. }
                if one_cell(target) =>
            {
                return;
            }
            Action::SetValue { target: t, .. }
            | Action::SetFormula { target: t, .. }
            | Action::Clear { target: t, .. }
            | Action::Copy { from: t, .. }
            | Action::Format { target: t, .. }
            | Action::Sort { target: t, .. }
            | Action::RemoveDuplicates { target: t, .. }
            | Action::DeleteEmptyRows { target: t }
            | Action::FillBlanks { target: t, .. }
            | Action::MatchRows { source: t, .. } => &t.sheet,
            _ => return,
        };
        if self.filtered.contains(on) {
            self.warn(
                "앞에서 건 필터 때문에 숨은 행이 빠지거나 필터가 풀릴 수 있습니다. '필터' 블록을 맨 뒤로 옮기세요. \
                 조건에 맞는 행만 옮기거나 지우려면 '조건에 맞는 행 옮기기·지우기'를 쓰세요",
            );
        }
    }

    /// 비워도 되는 변수 이름
    fn define_if_any(&mut self, name: &str) {
        if !name.trim().is_empty() {
            self.define(name);
        }
    }

    fn cols(&mut self, range: &str, cols: &str, many: bool) {
        match addr::parse_cols(cols) {
            None => self.err(format!(
                "열 이름 '{cols}'이(가) 올바르지 않습니다 (예: A{})",
                if many { " 또는 A, C" } else { "" }
            )),
            Some(list) if !many && list.len() > 1 => self.err("열은 하나만 적으세요 (예: A)"),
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
                if number(n).is_none() {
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

    /// 한국어 Excel은 General을 다른 글자와 섞어 쓰면 거부한다.
    fn number_format(&mut self, f: &str) {
        let f = f.trim().to_lowercase();
        if f.contains("general") && f != "general" {
            self.err("표시 형식에서 General은 혼자만 쓸 수 있습니다. 숫자 자리는 0이나 #,##0으로 적으세요 (예: 0\"시간\")");
        }
    }

    fn need_row(&mut self) {
        if !self.in_row {
            self.err("'현재 행'은 '각 행마다 반복' 안에서만 쓸 수 있습니다");
        }
    }

    /// `t`의 `col`열을 `value`와 견주는 블록 `a`의 조건
    fn criterion(&mut self, a: &Action, t: &Target, col: &str, op: CmpOp, value: &str) {
        if !op.needs_right() {
            return;
        }
        self.text("비교 값", value);
        if value.trim().is_empty() {
            self.err("비교할 값을 입력하세요");
        } else if op.is_ordering() && tt::is_plain(value) && as_number(value).is_none() && !is_date(value) {
            self.err("크기 비교에는 숫자나 날짜(예: 2026-01-31)를 입력하세요");
            if let Some(new) = tidy(value) {
                self.fix(format!("'{new}'(으)로 바꾸기"), with_value(a, &new), false);
            }
        } else {
            self.against_values(a, t, col, op, value);
        }
    }

    /// '만약'에서 현재 행의 열을 글자와 견줄 때는 반복하는 표의 값을 안다.
    fn condition(&mut self, a: &Action, c: &Condition) {
        let Value::Text(value) = &c.right else { return };
        if c.op.is_ordering() {
            if let Some(new) = tidy(value).filter(|_| as_number(value).is_none() && !is_date(value)) {
                self.warn(format!("'{value}'은(는) 숫자나 날짜가 아닌 글자라서 크기를 견주지 못합니다. {new}처럼 적으세요"));
                self.fix(format!("'{new}'(으)로 바꾸기"), with_value(a, &new), false);
            }
        } else if let (Value::RowCell(col), Some((sheet, row))) = (&c.left, self.rows.last().cloned())
            && c.op.needs_right()
        {
            let col = col.trim().to_uppercase();
            self.against_values(a, &Target { sheet, range: format!("{col}{row}:{col}") }, &col, c.op, value);
        }
    }

    fn body(&mut self, body: &[Step], slot: usize, name: &str) {
        if body.iter().all(|s| !s.enabled) {
            self.warn(format!("'{name}'에 블록이 없습니다"));
        }
        self.steps(body, slot);
    }

    /// 반복할 블록. `in_row`는 '각 행마다 반복'인지
    fn repeated(&mut self, body: &[Step], in_row: bool) {
        let was = (std::mem::replace(&mut self.in_row, in_row), std::mem::replace(&mut self.looped, true));
        self.body(body, 0, "반복할 작업");
        (self.in_row, self.looped) = was;
    }

    fn action(&mut self, a: &Action) {
        self.after_filter(a);
        self.against_table(a);
        self.on_spill(a);
        self.typed_values(a);
        self.moves(a);
        match a {
            Action::SetValue { target, value } => {
                self.target(target);
                self.value(value);
            }
            Action::SetFormula { target, formula, title, number_format } => {
                self.target(target);
                self.text("제목", title);
                self.number_format(number_format);
                let at = tt::with_placeholder(&target.range).and_then(|r| addr::parse_range(&r));
                if let Some(at) = at.filter(|_| !title.is_empty()) {
                    if at.row1 < 2 {
                        self.err("제목을 적을 칸이 없습니다. 제목은 범위 바로 위 칸에 적으므로, 범위를 2행부터 시작하거나 제목을 비우세요");
                    } else if at.col2.is_none_or(|c| c != at.col1) {
                        self.warn("제목은 첫 열에만 들어갑니다. 열마다 블록을 따로 두세요");
                    }
                }
                self.text("수식", formula);
                if !formula.trim_start().starts_with('=') {
                    self.err("수식은 =로 시작해야 합니다");
                } else if let Some(e) = tt::with_placeholder(formula).and_then(|f| formula::problem(&f)) {
                    self.err(e);
                }
                let sheets = self.book.map_or(&[][..], |b| b.sheets);
                let quoted = formula::quote(formula, sheets.iter().map(|s| s.name.as_str()));
                if quoted != formula::quote(formula, std::iter::empty()) {
                    self.err("빈칸이나 기호가 든 시트 이름은 작은따옴표로 감싸세요 (예: '단가 표'!A1)");
                    let mut new = a.clone();
                    if let Action::SetFormula { formula, .. } = &mut new {
                        *formula = quoted;
                    }
                    self.fix("시트 이름을 따옴표로 감싸기", new, false);
                }
                if let Some(at) = addr::parse_range(&target.range).filter(|r| r.row2 != Some(r.row1) && formula::is_list(formula)) {
                    self.warn("혼자서 여러 행을 채우는 수식입니다. 모든 행에 넣으면 같은 값만 되풀이되니 첫 칸에만 넣으세요");
                    let first = addr::cell_name(at.col1, at.row1);
                    let mut new = a.clone();
                    if let Action::SetFormula { target, .. } = &mut new {
                        target.range = first.clone();
                    }
                    self.fix(format!("{first}에만 넣기"), new, false);
                }
            }
            Action::Clear { target, .. }
            | Action::Format { target, .. }
            | Action::AutoFit { target }
            | Action::TextTransform { target, .. }
            | Action::FillBlanks { target, .. }
            | Action::DeleteEmptyRows { target } => {
                self.target(target);
                if let Action::Format { format, .. } = a
                    && *format == Format::default()
                {
                    self.warn("바꿀 서식을 하나 이상 고르세요");
                }
                if let Action::Format { format, .. } = a {
                    self.number_format(&format.number_format);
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
                self.criterion(a, target, column, *op, value);
            }
            Action::Sort { target, column, .. } => self.table(target, column, true),
            Action::RemoveDuplicates { target, columns, .. } => self.table(target, columns, true),
            Action::Filter { target, column, op, value } => {
                self.table(target, column, false);
                self.criterion(a, target, column, *op, value);
            }
            Action::MatchRows { source, column, op, value, what, dest, count, .. } => {
                self.table(source, column, false);
                self.criterion(a, source, column, *op, value);
                if *what != RowsDo::Delete {
                    self.makes(dest);
                    if source.sheet == SheetRef::Named(dest.clone()) {
                        self.err("보낼 시트가 원본과 같습니다");
                    }
                }
                self.define_if_any(count);
            }
            Action::GroupSummary { source, key, value, dest, months, year, .. } => {
                self.table(source, key, false);
                self.cols(&source.range, value, false);
                if !months.trim().is_empty() {
                    self.cols(&source.range, months, false);
                    self.text("집계할 해", year);
                    if tt::is_plain(year) && !year.trim().is_empty() && !year.trim().parse::<u32>().is_ok_and(|y| (1901..=9999).contains(&y)) {
                        self.err("집계할 해는 2026처럼 네 자리로 적으세요. 비우면 모든 해를 더합니다");
                    }
                }
                self.dest(dest);
                if source.sheet == dest.sheet && addr::parse_range(&source.range).is_some_and(|s| {
                    addr::parse_cell(&dest.range).is_some_and(|(c, r)| s.contains_col(c) && r >= s.row1)
                }) {
                    self.err("결과 위치가 원본 데이터와 겹칩니다. 다른 시트나 빈 열을 지정하세요");
                }
            }
            Action::TotalRow { target, columns, .. } => {
                self.table(target, columns, true);
                let first = addr::parse_range(&target.range).map(|r| r.col1);
                if addr::parse_cols(columns).is_some_and(|c| first.is_some_and(|f| c.contains(&f))) {
                    self.err("표의 첫 열은 '합계'라고 적을 자리입니다. 더할 열에서 빼세요");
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
            Action::MergeSheets { dest, start_row, exclude, .. } => {
                self.start(*start_row);
                self.text("제외할 시트", exclude);
                self.makes(dest);
            }
            Action::SplitByColumn { source, column, prefix } => {
                self.table(source, column, false);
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
                self.start(*start_row);
                if addr::col_to_num(key_column.trim()).is_none() {
                    self.err("기준 열이 올바르지 않습니다 (예: A)");
                }
                let deletes = body.iter().any(
                    |s| matches!(&s.action, Action::RowsCols { op: InsDel::Delete, axis: RowOrCol::Row, .. } if s.enabled)
                        || matches!(&s.action, Action::If { then, .. } if then.iter().any(|t| matches!(t.action, Action::RowsCols { op: InsDel::Delete, axis: RowOrCol::Row, .. }))),
                );
                if deletes && !bottom_up {
                    let mut up = a.clone();
                    if let Action::ForEachRow { bottom_up, .. } = &mut up {
                        *bottom_up = true;
                    }
                    self.warn_fix("반복 안에서 행을 지우면 다음 행을 건너뜁니다. '아래에서 위로'를 켜세요", "아래에서 위로 반복하기", up, false);
                }
                self.rows.push((sheet.clone(), *start_row));
                self.repeated(body, true);
                self.rows.pop();
            }
            Action::ForEachSheet { exclude, body } => {
                self.text("제외할 시트", exclude);
                let was = std::mem::take(&mut self.now);
                self.repeated(body, false);
                self.now = was;
            }
            Action::Repeat { count, var, body } => {
                self.value(count);
                self.define_if_any(var);
                self.repeated(body, self.in_row);
            }
            Action::If { cond, then, otherwise } => {
                self.value(&cond.left);
                if cond.op.needs_right() {
                    self.value(&cond.right);
                    self.condition(a, cond);
                }
                let was = self.now;
                if otherwise.is_empty() {
                    self.body(then, 0, "맞으면");
                } else {
                    self.steps(then, 0);
                }
                let then = std::mem::replace(&mut self.now, was);
                self.steps(otherwise, 1);
                self.now = self.now.filter(|_| self.now == then);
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
            Action::MergeFiles { folder, dest, count, start_row, .. } => {
                self.start(*start_row);
                self.text("폴더", folder);
                if folder.contains(['*', '?', '"', '<', '>', '|']) {
                    self.err("폴더 이름에는 * ? \" < > | 를 쓸 수 없습니다");
                }
                self.makes(dest);
                self.define_if_any(count);
            }
            Action::SaveSheet { sheet, .. } | Action::ExportPdf { sheet, .. } => {
                self.sheet(sheet);
                let name = a.made_file().unwrap_or_default().0;
                self.text("파일 이름", name);
                if name.trim().is_empty() {
                    self.err("파일 이름을 입력하세요");
                }
                let fixed = |p: &Part| matches!(p, Part::Lit(_) | Part::Token(Token::Today | Token::Now, _));
                if self.looped && tt::parse(name).is_ok_and(|p| p.iter().all(fixed)) {
                    self.warn("반복할 때마다 같은 이름의 파일을 덮어씁니다. 파일 이름에 {시트}나 {열:A}, {변수}를 넣으세요");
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
        let sheets = [SheetPreview { name: "Sheet1".into(), ..Default::default() }];
        check(&p, Some(Book { sheets: &sheets, shown: None })).into_iter().map(|i| i.text).collect()
    }

    #[test]
    fn finds_mistakes() {
        let t = Target::cur;
        assert!(issues(Action::SetValue { target: t("A0"), value: Value::text("") })[0].contains("올바른 범위"));
        assert!(issues(Action::SetValue { target: t("C{행}"), value: Value::text("") })[0].contains("각 행마다"));
        assert!(issues(Action::Message { text: "{없음}".into() })[0].contains("변수 '없음'"));
        assert!(issues(Action::Sort { target: t("B1:D9"), column: "A".into(), ascending: true, header: true })[0].contains("밖에"));
        assert!(issues(Action::ActivateSheet { sheet: SheetRef::named("x") })[0].contains("시트가 없습니다"));
        assert!(issues(Action::MergeSheets { dest: "a/b".into(), header: true, start_row: 1, exclude: String::new() })[0].contains("쓸 수 없습니다"));
        assert!(issues(Action::SetValue { target: t("A1"), value: Value::Today }).is_empty());
        assert!(issues(Action::Sort { target: t("*"), column: "A, C".into(), ascending: true, header: true }).is_empty());
        let two = Action::Filter { target: t("*"), column: "A, C".into(), op: CmpOp::NotEmpty, value: String::new() };
        assert!(issues(two)[0].contains("하나만"));
        assert!(issues(Action::SetVar { name: "시트".into(), value: Value::Today })[0].contains("쓸 수 없습니다"));
        let titled = |range: &str, title: &str, shown: &str| {
            issues(Action::SetFormula { target: t(range), formula: "=1".into(), title: title.into(), number_format: shown.into() })
        };
        assert!(titled("D2:D", "금액", "#,##0").is_empty() && titled("D1:D", "", "").is_empty() && titled("D2:E", "", "").is_empty());
        for (range, title, shown, part) in [
            ("D1:D", "금액", "", "적을 칸이 없습니다"),
            ("*", "금액", "", "적을 칸이 없습니다"),
            ("D2:E", "금액", "", "첫 열에만"),
            ("D2:D", "{없음}", "", "변수 '없음'"),
            ("D2:D", "", "General\"원\"", "General은 혼자만"),
        ] {
            assert!(titled(range, title, shown)[0].contains(part), "{range} {title}");
        }
    }

    #[test]
    fn warns_about_blocks_that_skip_filtered_rows() {
        let t = Target::cur;
        let filter = |sheet: &str| Action::Filter {
            target: if sheet.is_empty() { t("*") } else { Target::on(sheet, "*") },
            column: "A".into(),
            op: CmpOp::NotEmpty,
            value: String::new(),
        };
        let sort = || Action::Sort { target: t("*"), column: "A".into(), ascending: true, header: true };
        let count = |steps: Vec<Action>| {
            let mut p = Project::default();
            p.macros[0].steps = steps.into_iter().map(Step::from).collect();
            check(&p, None).iter().filter(|i| i.text.contains("필터")).count()
        };
        assert_eq!(count(vec![filter(""), sort()]), 1);
        assert_eq!(count(vec![sort(), filter("")]), 0);
        assert_eq!(count(vec![filter("다른"), sort()]), 0);
        assert_eq!(count(vec![filter(""), Action::ActivateSheet { sheet: SheetRef::named("다른") }, sort()]), 0);
        let cell = Action::SetValue { target: t("A1"), value: Value::Today };
        assert_eq!(count(vec![filter(""), cell]), 0);
        let save = || Action::SaveSheet { sheet: SheetRef::Current, file_name: "a".into(), kind: FileKind::Xlsx };
        assert_eq!(count(vec![filter(""), save()]), 1);
        assert_eq!(count(vec![save()]), 0);
    }

    #[test]
    fn warns_about_totals_counted_as_data() {
        let rows = |list: &[&[&str]]| -> Vec<Vec<String>> { list.iter().map(|r| r.iter().map(|t| t.to_string()).collect()).collect() };
        let sheet = |name: &str, list| SheetPreview { name: name.into(), rows: rows(list), ..Default::default() };
        let data: &[&[&str]] = &[&["지점", "금액"], &["서울", "1"], &["소계", "1"], &["부산", "2"], &["합계", "3"]];
        let sheets = [sheet("표 {1}", data), sheet("끝", &[&["지점", "금액"], &["서울", "1"], &["합계", "1"]])];
        let found = |steps: &[Action], shown: Option<usize>| {
            let mut p = Project::default();
            p.macros[0].steps = steps.iter().cloned().map(Step::from).collect();
            check(&p, Some(Book { sheets: &sheets, shown })).into_iter().map(|i| format!("{} {}", i.path[0].0, i.text)).collect::<Vec<_>>()
        };
        let sum = |t: Target| Action::RangeStat { name: "합".into(), func: AggFunc::Sum, target: t };
        let here = || sum(Target::cur("B2:B"));
        let (named, go) = (|r: &str| sum(Target::on("표 {{1}}", r)), |s: &str| Action::ActivateSheet { sheet: SheetRef::named(s) });
        let middle = |i: usize| vec![format!("{i} '표 {{1}}' 시트의 표 가운데(3행)에 '소계' 줄이 있습니다. 데이터로 다루므로 그런 줄을 지우고 쓰세요")];
        assert_eq!(found(&[here(), here(), named("*")], Some(0)), middle(0), "같은 시트의 이야기는 한 번만 한다");
        assert_eq!(found(&[here(), named("*")], None), middle(1), "어느 시트에서 실행할지 모른다");
        assert_eq!(found(&[here()], Some(1)), [""; 0]);
        assert_eq!(found(&[here(), go("표 {{1}}"), here()], Some(1)), middle(2));
        let closed = found(&[sum(Target::cur("B1:B3")), sum(Target::on("끝", "A2:B3"))], Some(1));
        assert!(closed.len() == 2 && closed[0].contains("'합계' 줄(3행)까지") && closed[0].contains("B1:B처럼") && closed[1].contains("A2:B처럼"), "{closed:?}");
        // 소계 줄을 지웠거나 매크로가 만든 시트면 알 수 없다.
        let rows_do = |what| Action::MatchRows {
            source: Target::cur("*"),
            column: "A".into(),
            op: CmpOp::Contains,
            value: "소계".into(),
            what,
            dest: "소계".into(),
            append: false,
            count: String::new(),
        };
        assert_eq!(found(&[rows_do(RowsDo::Delete), here()], Some(0)), [""; 0]);
        assert_eq!(found(&[rows_do(RowsDo::Copy), here()], Some(0)), middle(1));
        assert_eq!(found(&[Action::AddSheet { name: "새 시트".into(), if_exists: IfExists::Keep }, here()], Some(0)), [""; 0]);
        let maybe = |then: Vec<Step>, otherwise: Vec<Step>| Action::If { cond: Condition { left: Value::Today, op: CmpOp::NotEmpty, right: Value::Today }, then, otherwise };
        let (a, b) = (|| vec![go("표 {{1}}").into()], || vec![go("끝").into()]);
        assert_eq!(found(&[maybe(a(), a()), here()], Some(1)), middle(1));
        assert_eq!(found(&[maybe(a(), b()), here()], Some(1)), [""; 0]);
        let each = Action::ForEachSheet { exclude: String::new(), body: vec![here().into()] };
        assert_eq!(found(&[each, here()], Some(0)), middle(1));
    }

    #[test]
    fn warns_about_ranges_that_do_not_fit_the_table() {
        let rows = [&["주문 내역", "", "", ""][..], &[], &["이름", "금액", "상태", "메모"], &["가", "10", "완료", "ㄱ"], &["나", "20", "대기", "ㄴ"], &["다", "30", "완료", "ㄷ"]];
        let rows = rows.iter().map(|r| r.iter().map(|t| t.to_string()).collect()).collect();
        let sheets = [SheetPreview { name: "주문".into(), rows, ..Default::default() }];
        let found = |steps: &[Action]| {
            let mut p = Project::default();
            p.macros[0].steps = steps.iter().cloned().map(Step::from).collect();
            check(&p, Some(Book { sheets: &sheets, shown: Some(0) })).into_iter().map(|i| i.text).collect::<Vec<_>>()
        };
        let sort = |range: &str, header| Action::Sort { target: Target::cur(range), column: "B".into(), ascending: true, header };
        let only = |a: Action, part: &str, better: &str| {
            let all = found(&[a]);
            assert!(all.len() == 1 && all[0].contains(part) && all[0].contains(&format!("{better}처럼")), "{all:?}");
        };
        let ok = |a: Action| assert_eq!(found(&[a]), [""; 0]);
        only(sort("*", true), "열 제목은 3행에 있는데", "A3:D");
        only(sort("A4:D", true), "범위의 첫 행을 제목으로 보고 빼는데", "A3:D");
        only(sort("A3:D", false), "3행의 열 제목도 데이터로 다룹니다", "A3:D");
        only(sort("A3:B", true), "이 범위만 정렬하면 행이 어긋납니다", "A3:D");
        only(sort("B4:C5", false), "이 범위만 정렬하면", "A4:D");
        only(sort("A3:D5", true), "끝 행 아래에도 데이터가", "A3:D");
        ok(sort("A3:D", true));
        ok(sort("A4:D", false));
        ok(sort("A3:D6", true));

        let rows_do = |range: &str, what| Action::MatchRows {
            source: Target::cur(range),
            column: "C".into(),
            op: CmpOp::Eq,
            value: "완료".into(),
            what,
            dest: "보관".into(),
            append: false,
            count: String::new(),
        };
        only(rows_do("A3:C", RowsDo::Move), "그 값이 사라집니다", "A3:D");
        ok(rows_do("A3:C", RowsDo::Copy));
        ok(rows_do("A3:C", RowsDo::Delete));
        let sum = |range: &str| Action::RangeStat { name: "합".into(), func: AggFunc::Sum, target: Target::cur(range) };
        ok(sum("B4:B"));
        only(sum("B4:B5"), "끝 행 아래에도", "B4:B");
        // 몇 행만 그린 차트와, 표의 일부만 고른 통계는 일부러 한 것이다.
        let chart = |range: &str| Action::Chart { source: Target::cur(range), kind: ChartKind::Pie, title: String::new(), at: "F2".into() };
        ok(chart("A3:B5"));
        ok(sum("B5:B5"));

        let each = |start_row| Action::ForEachRow { sheet: SheetRef::Current, start_row, key_column: "A".into(), bottom_up: false, body: vec![Action::Stop.into()] };
        assert!(found(&[each(3)])[0].contains("시작 행을 4행으로"));
        ok(each(4));
        // 앞의 블록이 행이나 열을 옮겼으면 더는 견줄 수 없다.
        let insert = Action::RowsCols { sheet: SheetRef::Current, op: InsDel::Delete, axis: RowOrCol::Row, at: "1".into(), count: 2 };
        assert_eq!(found(&[insert, sort("*", true)]), [""; 0]);
        assert_eq!(found(&[Action::Custom { vba: "x".into(), gas: "x".into() }, sort("*", true)]), [""; 0]);
    }

    #[test]
    fn warns_about_numbers_stored_as_text() {
        let rows = [&["이름", "금액", "날짜", "번호"][..], &["가", "1,200원", "2026.1.5", "1201"], &["나", "900", "2026-02-05", "1202"], &["다", "3000", "2026-03-05", "1203"]];
        let rows: Vec<Vec<String>> = rows.iter().map(|r| r.iter().map(|t| t.to_string()).collect()).collect();
        let sheet = SheetPreview { name: "주문".into(), rows, total_cols: 4, typed: [(1, 1), (1, 2), (1, 3), (2, 3), (3, 3)].into(), ..Default::default() };
        let found = |steps: &[Action]| {
            let mut p = Project::default();
            p.macros[0].steps = steps.iter().cloned().map(Step::from).collect();
            check(&p, Some(Book { sheets: std::slice::from_ref(&sheet), shown: Some(0) }))
        };
        let t = || Target::cur("*");
        let stat = |func, range: &str| Action::RangeStat { name: "값".into(), func, target: Target::cur(range) };
        let sort = |c: &str| Action::Sort { target: t(), column: c.into(), ascending: true, header: true };
        let filter = |op, value: &str| Action::Filter { target: t(), column: "B".into(), op, value: value.into() };
        let group = |func, months: &str| Action::GroupSummary {
            source: t(),
            key: "A".into(),
            value: "B".into(),
            func,
            header: true,
            dest: Target::on("집계", "A1"),
            months: months.into(),
            year: String::new(),
        };
        let number = "금액(B열)에 글자로 저장된 숫자가 있어";
        let day = "날짜(C열)에 글자로 저장된 날짜가 있어";
        for (a, want) in [
            (stat(AggFunc::Sum, "B2:B"), vec![number]),
            (stat(AggFunc::Max, "C2:C"), vec![day]),
            (stat(AggFunc::Count, "B2:B"), vec![]),
            (group(AggFunc::Sum, "C"), vec![number, day]),
            (group(AggFunc::Count, ""), vec![]),
            (Action::TotalRow { target: t(), columns: "B".into(), header: true }, vec![number]),
            (sort("B"), vec![number]),
            (sort("C"), vec![day]),
            (sort("D"), vec![]), // 번호는 모두 글자로 저장되어 있어 차례가 맞다.
            (filter(CmpOp::Gt, "1000"), vec![number]),
            (filter(CmpOp::Eq, "900"), vec![]),
            (Action::Chart { source: Target::cur("A1:B"), kind: ChartKind::Pie, title: String::new(), at: "F2".into() }, vec![number]),
        ] {
            let got = found(std::slice::from_ref(&a));
            assert!(got.len() == want.len() && got.iter().zip(&want).all(|(g, w)| g.text.starts_with(w)), "{} {got:?}", a.summary());
            // 권하는 블록을 앞에 넣으면 지적이 사라진다.
            let mut fixed: Vec<Action> = got.into_iter().map(|i| i.fix.filter(|f| f.before).unwrap().action).collect();
            fixed.push(a);
            assert_eq!(found(&fixed).len(), 0, "{fixed:?}");
        }
        // 값을 새로 채운 열은 예전 값을 따지지 않는다.
        assert_eq!(found(&[Action::formula(Target::cur("B2:B"), "=1"), stat(AggFunc::Sum, "B2:B")]).len(), 0);
    }

    /// 표가 나란히 있는 시트에서 두 표를 섞거나, 옆 표의 행을 건드리는 블록을 알린다.
    /// 조건에 적은 값을 파일의 값과 견줘, 하나도 없거나 빈칸 때문에 빠지는 것을 알린다.
    #[test]
    fn checks_condition_values_against_the_file() {
        let rows = [
            ["상태", "금액", "납기"],
            ["완료", "1200", "2026-01-05"],
            ["진행 중", "300", "2026-01-06 14:00"],
            ["보류 ", "5.5", "2026-02-01"],
            ["합계", "1505.5", ""],
        ];
        let rows = rows.iter().map(|r| r.map(String::from).to_vec()).collect();
        let sheet = SheetPreview { name: "주문".into(), rows, total_cols: 3, ..Default::default() };
        let found = |steps: Vec<Action>, sheet: &SheetPreview| {
            let mut p = Project::default();
            p.macros[0].steps = steps.into_iter().map(Step::from).collect();
            check(&p, Some(Book { sheets: std::slice::from_ref(sheet), shown: Some(0) }))
        };
        let filter = |c: &str, op, value: &str| Action::Filter { target: Target::cur("*"), column: c.into(), op, value: value.into() };
        let highlight = |op, value: &str| Action::Highlight { target: Target::cur("A2:C"), column: String::new(), op, value: value.into(), fill: [0; 3] };
        let value = |a: &Action| match a {
            Action::Filter { value, .. } | Action::Highlight { value, .. } => value.clone(),
            a => a.summary(),
        };
        use CmpOp::*;
        // (블록, 지적의 앞부분, 고친 비교 값)
        for (a, want, new) in [
            (filter("A", Eq, "완료"), "", ""),
            (filter("A", Contains, "진행"), "", ""),
            (filter("A", Ne, "없는 값"), "", ""),
            (filter("A", Eq, "{이름}"), "변수 '이름'", ""),
            (filter("A", Eq, "진행중"), "상태(A열)에 '진행중'인 값이 없어, 지금 파일에서는 맞는 행이 없습니다. 있는 값: 완료, 진행 중, 보류", "진행 중"),
            (filter("A", Eq, "완료 "), "상태(A열)에 '완료 '인 값이 없어", "완료"),
            (filter("A", StartsWith, "취소"), "상태(A열)에 '취소'(으)로 시작하는 값이 없어", ""),
            (filter("A", Contains, "합계"), "상태(A열)에 '합계'을(를) 포함한 값이 없어", ""),
            (filter("B", Eq, "1,200"), "", ""),
            (filter("B", Eq, "1,200원"), "금액(B열)에 '1,200원'인 값이 없어", "1200"),
            (filter("B", Ge, "1,200"), "", ""),
            (filter("B", Ge, "1,200원"), "크기 비교에는", "1200"),
            (filter("C", Eq, "2026-01-06"), "", ""),
            (filter("C", Eq, "2026.1.6"), "납기(C열)에 '2026.1.6'인 값이 없어", "2026-01-06"),
            (filter("C", Le, "2026-1-31"), "크기 비교에는", "2026-01-31"),
            (filter("C", Le, "2026-01-31 18:00"), "", ""),
            (filter("C", Le, "월말"), "크기 비교에는", ""),
            // 열을 비운 강조는 범위의 모든 칸을 본다.
            (highlight(Eq, "300"), "", ""),
            (highlight(Eq, "400"), "범위에 '400'인 값이 없어, 지금 파일에서는 맞는 행이 없습니다. 있는 값: 완료, 진행 중, 보류, 1200, 300 등 9가지", ""),
        ] {
            let got = found(vec![a.clone()], &sheet);
            assert!(got.iter().all(|g| !want.is_empty() && g.text.starts_with(want)) && got.len() == usize::from(!want.is_empty()), "{} {got:?}", a.summary());
            let fix = got.first().and_then(|g| g.fix.clone());
            assert_eq!(fix.as_ref().map_or(String::new(), |f| value(&f.action)), new, "{}", a.summary());
            // 권하는 대로 고치면 지적이 사라진다.
            fix.into_iter().for_each(|f| assert_eq!(found(vec![f.action], &sheet).len(), 0, "{}", a.summary()));
        }
        // 눈에 띄지 않는 빈칸이 붙은 값은 다른 값이다. 그런 값을 빼놓거나 잘못 고르기 전에 공백을 떼게 한다.
        for op in [Eq, Ne] {
            let got = found(vec![filter("A", op, "보류")], &sheet);
            let fix = got[0].fix.clone().unwrap();
            assert!(got.len() == 1 && got[0].text.starts_with("상태(A열)에 '보류 '처럼 앞뒤에 빈칸이") && fix.before, "{got:?}");
            assert_eq!(fix.action, Action::TextTransform { target: Target::cur("A2:A"), op: TextOp::Trim });
            assert_eq!(found(vec![fix.action, filter("A", op, "보류")], &sheet).len(), 0);
        }
        // 앞의 블록이 바꾼 값은 모른다.
        let replace = Action::Replace { target: Target::cur("A2:A"), find: "진행 중".into(), with: "진행중".into(), whole_cell: true, match_case: false };
        assert_eq!(found(vec![replace, filter("A", Eq, "진행중")], &sheet).len(), 0);
        // 화면에 담지 못한 행의 값까지 본다. 그 값이 너무 많으면 말하지 않는다.
        let mut long = sheet.clone();
        long.more = vec![vec!["취소".into(), "합계".into()], (0..=crate::preview::MAX_VALUES).map(|i| i.to_string()).collect()];
        assert_eq!(found(vec![filter("A", StartsWith, "취소"), filter("B", Eq, "777")], &long).len(), 0);
        assert_eq!(found(vec![filter("A", Eq, "반품")], &long).len(), 1);

        // 반복하는 표의 열과 견주는 '만약'
        let when = |left, op, right: &str| Action::If { cond: Condition { left, op, right: Value::text(right) }, then: vec![Action::Stop.into()], otherwise: vec![] };
        let each = |a: Action| Action::ForEachRow { sheet: SheetRef::Current, start_row: 2, key_column: "A".into(), bottom_up: false, body: vec![a.into()] };
        let row = |c: &str| Value::RowCell(c.into());
        for (a, want, new) in [
            (when(row("a"), Eq, "완료"), "", ""),
            (when(row("a"), Eq, "진행중"), "상태(A열)에 '진행중'인 값이 없어", "진행 중"),
            (when(row("C"), Gt, "2026.1.5"), "'2026.1.5'은(는) 숫자나 날짜가 아닌 글자라서", "2026-01-05"),
            (when(row("A"), Gt, "나"), "", ""),
            (when(Value::Today, Ge, "2026/1/5"), "'2026/1/5'은(는) 숫자나 날짜가 아닌 글자라서", "2026-01-05"),
        ] {
            let got = found(vec![each(a.clone())], &sheet);
            assert!(got.iter().all(|g| !want.is_empty() && g.text.starts_with(want)) && got.len() == usize::from(!want.is_empty()), "{} {got:?}", a.summary());
            if let Some(fix) = got.first().and_then(|g| g.fix.clone()) {
                assert!(got[0].path == [(0, 0), (0, 0)] && matches!(&fix.action, Action::If { cond, .. } if cond.right == Value::text(new)), "{got:?}");
                assert_eq!(found(vec![each(fix.action)], &sheet).len(), 0);
            }
        }
        // 행마다 되풀이하는 자리에는 넣을 블록을 권하지 않는다.
        let got = found(vec![each(when(row("A"), Eq, "보류"))], &sheet);
        assert!(got.len() == 1 && got[0].fix.is_none(), "{got:?}");
    }

    #[test]
    fn warns_about_tables_side_by_side() {
        let line = |r: usize| {
            let main = [["주문 내역", "", ""], ["이름", "금액", "상태"], ["가", "20", "완료"], ["나", "10", "대기"], ["다", "30", "완료"], ["합계", "60", ""]].get(r).copied().unwrap_or([""; 3]);
            let side = if r == 0 { ["".to_string(), "".into()] } else if r == 1 { ["담당".into(), "목표".into()] } else { [format!("이름{r}"), format!("{r}0")] };
            main.iter().map(|t| t.to_string()).chain([String::new()]).chain(side).collect::<Vec<_>>()
        };
        let sheets = [SheetPreview { name: "주문".into(), rows: (0..12).map(line).collect(), total_cols: 6, ..Default::default() }];
        let found = |a: &Action| {
            let mut p = Project::default();
            p.macros[0].steps = vec![a.clone().into()];
            check(&p, Some(Book { sheets: &sheets, shown: Some(0) }))
        };
        let cur = Target::cur;
        let sort = |range: &str, column: &str| Action::Sort { target: cur(range), column: column.into(), ascending: true, header: true };
        let mut group = Action::palette().into_iter().find(|a| matches!(a, Action::GroupSummary { .. })).unwrap();
        if let Action::GroupSummary { source, key, value, .. } = &mut group {
            (*source, *key, *value) = (cur("*"), "A".into(), "B".into());
        }
        for (a, want) in [(sort("*", "B"), "A2:C"), (sort("A2:F", "F"), "E2:F"), (sort("A2:F9", "A"), "A2:C9"), (group, "A2:C")] {
            let got = found(&a);
            assert!(got.len() == 1 && got[0].text.contains("나란히 있는 다른 표") && got[0].text.contains(&format!("{want}처럼")), "{got:?}");
            let new = got[0].fix.clone().expect("고치는 방법").action;
            assert!(want == "A2:C9" || found(&new).is_empty(), "{} {:?}", new.summary(), found(&new));
        }
        let rows = |op, at: &str| Action::RowsCols { sheet: SheetRef::Current, op, axis: RowOrCol::Row, at: at.into(), count: 1 };
        let set = |range: &str| Action::formula(cur(range), "=B3*2");
        let merge = |exclude: &str| Action::MergeSheets { dest: "통합".into(), header: true, start_row: 2, exclude: exclude.into() };
        for (a, want) in [
            (rows(InsDel::Delete, "4"), "나란히 있는 다른 표(E:F열)의 행도 함께 지워집니다"),
            (rows(InsDel::Insert, "4"), "나란히 있는 다른 표(E:F열)에도 빈 행이"),
            (set("D3:D"), "D열을 채우면 A:C열의 표와 E:F열의 표가 붙어"),
            (set("D3"), "H열처럼 떨어진 열에"),
            (merge(""), "'주문' 시트에는 표가 나란히 있습니다"),
        ] {
            let got = found(&a);
            assert!(got.len() == 1 && got[0].text.contains(want), "{} {got:?}", a.summary());
        }
        for a in [sort("A2:C", "B"), sort("E2:F", "F"), rows(InsDel::Insert, "1"), set("H3:H"), set("B3:B"), merge("주문"), Action::DeleteEmptyRows { target: cur("A2:C") }] {
            assert_eq!(found(&a).iter().map(|i| i.text.as_str()).collect::<Vec<_>>(), [""; 0], "{}", a.summary());
        }
    }

    #[test]
    fn a_list_formula_belongs_in_one_cell() {
        let found = |range: &str, f: &str| {
            let mut p = Project::default();
            p.macros[0].steps = vec![Action::formula(Target::cur(range), f).into()];
            check(&p, None).into_iter().filter_map(|i| i.fix).map(|f| f.label).collect::<Vec<_>>()
        };
        assert_eq!(found("F2:F", "=UNIQUE($A$2:$A)"), ["F2에만 넣기"]);
        assert_eq!(found("F2:F9", "= sort(A2:A9)"), ["F2에만 넣기"]);
        for (range, f) in [("F2", "=UNIQUE(A2:A9)"), ("F2:F", "=TEXTSPLIT(A2,\"-\")"), ("F2:F", "=FILTER(표!B:B,표!A:A=A2)"), ("F2:F", "=COUNTA(UNIQUE($A$2:$A))")] {
            assert!(found(range, f).is_empty(), "{f}");
        }
    }

    #[test]
    fn warns_about_cells_filled_by_one_formula() {
        let line = |r: usize| if r == 0 { ["지점", "금액", "상태"].map(String::from) } else { [format!("지점{r}"), format!("{r}0"), "완료".into()] };
        let sheet = |spill: &str| SheetPreview {
            name: "주문".into(),
            rows: (0..9).map(|r| line(r).to_vec()).collect(),
            total_rows: 9,
            total_cols: 3,
            spills: vec![spill.into()],
            ..Default::default()
        };
        let found = |spill: &str, a: Action, looped: bool| {
            let mut p = Project::default();
            let (sheet_ref, body) = (SheetRef::Current, vec![a.clone().into()]);
            let each = Action::ForEachRow { sheet: sheet_ref, start_row: 2, key_column: "A".into(), bottom_up: false, body };
            p.macros[0].steps = vec![if looped { each } else { a }.into()];
            check(&p, Some(Book { sheets: &[sheet(spill)], shown: Some(0) })).into_iter().map(|i| i.text).collect::<Vec<_>>()
        };
        let cur = Target::cur;
        let rows = |what| Action::MatchRows {
            source: cur("A1:C"),
            column: "C".into(),
            op: CmpOp::Eq,
            value: "완료".into(),
            what,
            dest: "모음".into(),
            append: false,
            count: String::new(),
        };
        let sort = Action::Sort { target: cur("A1:C"), column: "B".into(), ascending: true, header: true };
        let trim = |r: &str| Action::TextTransform { target: cur(r), op: TextOp::Trim };
        let put = |r: &str| Action::SetValue { target: cur(r), value: Value::Text("확인".into()) };
        let total = Action::TotalRow { target: cur("A1:C"), columns: "B".into(), header: true };
        for (spill, a, looped, want) in [
            ("A2:C9", sort.clone(), false, "정렬할 수 없습니다"),
            ("A2:A9", sort.clone(), false, "정렬할 수 없습니다"),
            ("A2:C9", rows(RowsDo::Delete), false, "행을 지울 수 없습니다"),
            ("A2:C9", rows(RowsDo::Copy), false, ""),
            ("A2:A9", rows(RowsDo::Move), false, "2행에 여러 칸(A2:A9)을 채우는 수식이 있어"),
            ("A2:C9", trim("*"), false, "바뀌지 않습니다"),
            ("A2:A9", trim("*"), false, ""),
            ("A2:A9", trim("B2:B"), false, ""),
            ("A2:C9", total, false, "합계 줄에 막혀"),
            ("A2:C9", put("C5"), false, "#분산!"),
            ("A2:C9", put("D2:D"), false, ""),
            ("A2:C9", put("C{행}"), true, "#분산!"),
            ("A2:B9", put("C{행}"), true, ""),
            ("E2:F9", sort, false, ""),
        ] {
            let name = a.summary();
            let got = found(spill, a, looped);
            assert!(if want.is_empty() { got.is_empty() } else { got.len() == 1 && got[0].contains(want) }, "{spill} {name}: {got:?}");
        }
    }

    /// 단추 한 번으로 고친 블록에는 같은 지적이 남지 않는다.
    #[test]
    fn fixes_settle_the_warning() {
        let rows = [&["주문 내역", "", ""][..], &[], &["이름", "금액", "상태"], &["가", "10", "완료"], &["", "20", "대기"], &["다", "30", "완료"], &["합계", "60", ""]];
        let rows = rows.iter().map(|r| r.iter().map(|t| t.to_string()).collect()).collect();
        let sheets = [SheetPreview { name: "주문".into(), rows, total_cols: 3, ..Default::default() }];
        let found = |a: &Action| {
            let mut p = Project::default();
            p.macros[0].steps = vec![a.clone().into()];
            check(&p, Some(Book { sheets: &sheets, shown: Some(0) }))
        };
        let cur = Target::cur;
        let sort = |range: &str, header| Action::Sort { target: cur(range), column: "B".into(), ascending: true, header };
        let stop = || vec![Action::Stop.into()];
        for a in [
            sort("*", true),
            sort("A4:C", true),
            sort("A3:C", false),
            sort("A3:B", true),
            sort("A3:C7", true),
            sort("A3:C4", true),
            Action::RangeStat { name: "합".into(), func: AggFunc::Sum, target: cur("B4:B7") },
            Action::DeleteEmptyRows { target: cur("A4:A") },
            Action::ForEachRow { sheet: SheetRef::Current, start_row: 2, key_column: "A".into(), bottom_up: false, body: stop() },
        ] {
            let got = found(&a);
            assert_eq!(got.len(), 1, "{} {got:?}", a.summary());
            let new = got[0].fix.clone().filter(|f| !f.before).expect("고치는 방법").action;
            assert!(new != a && found(&new).is_empty(), "{} → {} {:?}", a.summary(), new.summary(), found(&new));
        }
        assert_eq!(found(&Action::DeleteEmptyRows { target: cur("A3:C") }).len(), 0, "2행은 모두 비어 있다");
    }

    #[test]
    fn file_names() {
        let pdf = |name: &str| Action::ExportPdf { sheet: SheetRef::Current, file_name: name.into(), landscape: false };
        assert_eq!(pdf("보고서.PDF").made_file(), Some(("보고서", "pdf")));
        assert_eq!(pdf("v1.2 보고서 ").made_file(), Some(("v1.2 보고서", "pdf")));
        assert!(issues(pdf(".pdf"))[0].contains("파일 이름을 입력"));
        let each = |name: &str| issues(Action::ForEachSheet { exclude: String::new(), body: vec![pdf(name).into()] });
        assert!(each("보고서_{오늘}")[0].contains("덮어씁니다"));
        assert!(each("{시트}.pdf").is_empty() && issues(pdf("보고서")).is_empty());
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
