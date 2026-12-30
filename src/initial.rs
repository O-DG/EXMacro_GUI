//! 새로 넣는 블록의 첫 설정을 연결한 파일의 표와, 표에서 고른 칸에 맞춘다.
//!
//! Excel에서 칸을 고르고 명령을 누르는 것과 같다. 고른 것이 없으면 열 제목과 값을 보고 짐작한다.

use crate::addr::{RangeSpec, cell_name, col_to_num, num_to_col, parse_range};
use crate::fit::{Area, Fit, Field, Kind, area, areas, is_total_row, near_table, sheet_name, stored_as_text, to_the_end, values_of};
use crate::model::*;
use crate::preview::SheetPreview;
use crate::template_text::literal;
use crate::templates::{DAYS, DONE, DUP_KEYS, GROUP_BY, MERGED, SPLIT_BY, STATUS, STOCK, SUM_OF};

/// 블록을 넣을 자리의 형편
pub struct Spot<'a> {
    /// 앞의 블록을 실행한 뒤의 시트들과 그때의 '현재 시트'
    pub sheets: &'a [SheetPreview],
    pub now: Option<usize>,
    /// 표에서 고른 칸: (시트, 범위)
    pub picked: Option<(usize, String)>,
    /// '각 행마다 반복' 안이면 반복하는 시트
    pub rows_of: Option<SheetRef>,
    /// 앞에 있는 블록들
    pub before: &'a [Step],
}

/// 블록이 다룰 표
struct Table {
    /// 이 표를 쓰기로 한 시트와, 거기서 옆의 다른 표를 지운 것
    sheet: SheetPreview,
    only: SheetPreview,
    area: Area,
    /// 시트에서 내용이 있는 마지막 열
    end: usize,
    /// 표에서 고른 열. 고르지 않았거나 표 전체를 골랐으면 없다.
    cols: Vec<usize>,
    /// 고른 데이터 칸 하나에 든 글자
    cell: String,
    /// 고른 범위. 데이터를 처음부터 끝까지 골랐으면 끝 행은 뺀다.
    picked: Option<RangeSpec>,
}

fn letter(c: usize) -> String {
    num_to_col(c as u32 + 1)
}

fn letters(cols: &[usize]) -> String {
    cols.iter().map(|&c| letter(c)).collect::<Vec<_>>().join(", ")
}

fn index(col: &str) -> Option<usize> {
    col_to_num(col).map(|c| c as usize - 1)
}

/// `A3:E`, `A3:E9`, `B5`
fn text(r: &RangeSpec) -> String {
    match (r.col2, r.row2) {
        _ if r.is_single_cell() => cell_name(r.col1, r.row1),
        (Some(c), Some(row)) => format!("{}:{}", cell_name(r.col1, r.row1), cell_name(c, row)),
        (c, _) => format!("{}:{}", cell_name(r.col1, r.row1), num_to_col(c.unwrap_or(r.col1))),
    }
}

impl Table {
    fn new(s: &SheetPreview, picked: Option<&str>) -> Option<Table> {
        let picked = picked.and_then(|p| parse_range(&to_the_end(s, p).unwrap_or_else(|| p.into())));
        let near = picked.map(|p| p.col1 as usize - 1);
        let area = area(s, near)?;
        let filled = |c: usize| s.rows.iter().any(|r| r.get(c).is_some_and(|t| !t.trim().is_empty()));
        let seen = s.rows.iter().map(Vec::len).max().unwrap_or(0);
        let end = if s.total_cols > seen { s.total_cols - 1 } else { (0..seen).rfind(|&c| filled(c))? };
        let (mut cols, mut cell) = (vec![], String::new());
        if let Some(p) = picked {
            cols = (area.first..=area.last).filter(|c| p.contains_col(*c as u32 + 1)).collect();
            if cols.len() > area.last - area.first {
                cols.clear();
            }
            if p.is_single_cell() && p.row1 as usize > area.head && !cols.is_empty() {
                cell = s.rows.get(p.row1 as usize - 1).and_then(|r| r.get(cols[0])).map_or("", |t| t.trim()).into();
            }
        }
        let sheet = SheetPreview { head: area.head, near: Some(area.first), ..s.clone() };
        let only = near_table(&sheet, None).into_owned();
        Some(Table { sheet, only, end, cols, cell, picked, area })
    }

    /// 데이터만: `A4:E`
    fn body(&self, first: usize, last: usize) -> String {
        format!("{}{}:{}", letter(first), self.area.head + 1, letter(last))
    }

    /// 고른 범위. 한 칸만 골랐으면 없다.
    fn block(&self) -> Option<String> {
        self.picked.filter(|p| !p.is_single_cell()).map(|p| text(&p))
    }

    fn fit(&self, fields: &'static [Field]) -> Fit {
        Fit::new(fields, vec![self.sheet.clone()], Some(0))
    }

    /// 짐작한 열이나 값
    fn guess<const N: usize>(&self, fields: &'static [Field; N]) -> [String; N] {
        let f = self.fit(fields);
        std::array::from_fn(|i| f.value(i).to_string())
    }

    fn is_number(&self, c: usize) -> bool {
        self.fit(&[]).number(None, &letter(c))
    }

    /// 행을 고를 만한 조건: 열과, 거기 든 값(있는 그대로의 글자)
    fn condition(&self) -> (String, CmpOp, String) {
        let [status, done] = self.guess(const { &[Field::new("", Kind::Group, STATUS), Field::new("", Kind::Value, DONE).of(0)] });
        let col = match self.cols.first() {
            Some(&c) => letter(c),
            None if !done.is_empty() => return (status, CmpOp::Eq, done),
            None => {
                let [group] = self.guess(const { &[Field::new("", Kind::Group, SPLIT_BY)] });
                if group.is_empty() { letter(self.area.first) } else { group }
            }
        };
        let data = self.only.rows.iter().skip(self.area.head).filter(|r| !is_total_row(r));
        let first = || data.filter_map(|r| r.get(index(&col)?)).map(|t| t.trim()).find(|t| !t.is_empty()).unwrap_or("").to_string();
        let value = if self.cell.is_empty() { first() } else { self.cell.clone() };
        (col, if value.is_empty() { CmpOp::Empty } else { CmpOp::Eq }, value)
    }

    /// 차트로 그릴 만한 열: 이름이 든 열과 바로 옆의 숫자 열. 고른 열이 있으면 그 열을 그린다.
    fn plotted(&self) -> (usize, usize) {
        let named = |c: usize| c > self.area.first && !self.is_number(c - 1);
        if let (Some(&a), Some(&b)) = (self.cols.first(), self.cols.last()) {
            return (if self.is_number(a) && named(a) { a - 1 } else { a }, b);
        }
        let [sum] = self.guess(const { &[Field::new("", Kind::Number, SUM_OF)] });
        let numbers = index(&sum).into_iter().chain(self.area.first..=self.area.last);
        numbers.into_iter().find(|&c| self.is_number(c) && named(c)).map_or((self.area.first, self.area.last), |c| (c - 1, c))
    }
}

/// 비어 있지 않으면 바꾼다.
fn put(to: &mut String, new: String) {
    if !new.is_empty() {
        *to = new;
    }
}

/// 두 표에서 같은 값이 가장 많이 든 두 열과, 그 값의 비율. `mine`은 이 표에서 살필 열이다.
fn shared(t: &Table, mine: &[usize], s: &SheetPreview, other: &Area) -> Option<(usize, usize, usize)> {
    let list = |s: &SheetPreview, range: &str, c: usize| -> Vec<String> {
        values_of(s, range, c).map(|v| v.list.iter().map(|x| x.trim().to_lowercase()).collect()).unwrap_or_default()
    };
    let title = |s: &SheetPreview, a: &Area, c: usize| s.rows.get(a.head - 1).and_then(|r| r.get(c)).map_or(String::new(), |t| t.trim().to_lowercase());
    let theirs: Vec<(usize, Vec<String>)> = (other.first..=other.last).map(|c| (c, list(s, &other.range, c))).collect();
    let mut best = None;
    for &a in mine {
        let own = list(&t.sheet, &t.area.range, a);
        for (b, l) in theirs.iter().filter(|(_, l)| !l.is_empty()) {
            let hit = own.iter().filter(|x| l.contains(x)).count();
            // 값이 되풀이되지 않는 열이 찾아볼 열이다. 수량과 단가처럼 우연히 겹치는 숫자는 제목까지 같아야 한다.
            let same = title(&t.sheet, &t.area, a) == title(s, other, *b);
            let rate = if own.is_empty() { 0 } else { hit * 100 / own.len() } + usize::from(same) * 50;
            let number = t.is_number(a) && !same;
            if hit > 0 && !number && rate >= 50 && best.is_none_or(|(_, _, r)| rate > r) {
                best = Some((a, *b, rate));
            }
        }
    }
    best
}

/// 글자를 나눌 만한 곳: 거의 모든 값에 든 글자와, 가장 흔한 조각 수
fn split_at(values: &[String]) -> Option<(&'static str, usize)> {
    let fine = |v: &&String| crate::model::number(v).is_none() && crate::loose::date(v).is_none();
    let list: Vec<&String> = values.iter().filter(fine).collect();
    [",", "/", "-", " "].into_iter().find_map(|by| {
        let mut counts: Vec<usize> = list.iter().map(|v| v.split(by).filter(|p| !p.trim().is_empty()).count()).filter(|n| *n > 1).collect();
        counts.sort_unstable();
        (counts.len() * 10 >= list.len() * 8).then(|| counts.get(counts.len() / 2).map(|n| (by, (*n).min(5))))?
    })
}

/// 앞의 블록 가운데 마지막 집계가 만드는 표의 자리
fn summary(before: &[Step]) -> Option<(&Target, RangeSpec)> {
    before.iter().rev().filter(|s| s.enabled).find_map(|s| match &s.action {
        Action::GroupSummary { dest, key, value, months, across, with_count: false, .. }
            if [months, across].iter().all(|c| c.trim().is_empty()) && !key.contains([',', ':']) && !value.contains([',', ':']) =>
        {
            Some((dest, parse_range(&dest.range)?))
        }
        _ => None,
    })
}

/// 앞의 블록 가운데 마지막으로 결과를 만드는 시트
fn made_sheet(before: &[Step]) -> Option<&str> {
    before.iter().rev().filter(|s| s.enabled).find_map(|s| match &s.action {
        Action::GroupSummary { dest: Target { sheet: SheetRef::Named(n), .. }, .. }
        | Action::MergeSheets { dest: n, .. }
        | Action::MergeFiles { dest: n, .. }
        | Action::MatchRows { dest: n, what: RowsDo::Copy | RowsDo::Move, .. } => Some(n.as_str()),
        _ => None,
    })
}

/// `a`를 `at`에 넣을 때의 첫 설정. 쓸 표가 없으면 그대로 돌려준다.
pub fn fitted(a: &Action, at: &Spot) -> Action {
    let mut a = a.clone();
    let find = |r: &SheetRef| match r {
        SheetRef::Current => at.now,
        SheetRef::Named(n) => at.sheets.iter().position(|s| literal(&s.name).to_lowercase() == n.trim().to_lowercase()),
    };
    match &mut a {
        Action::ActivateSheet { sheet } => {
            let made = made_sheet(at.before).map(SheetRef::named).filter(|m| find(m) != at.now);
            let other = (0..at.sheets.len()).find(|i| Some(*i) != at.now).or(at.now).and_then(|i| at.sheets.get(i));
            *sheet = made.or(other.map(|s| SheetRef::Named(literal(&s.name)))).unwrap_or(sheet.clone());
            return a;
        }
        Action::MergeSheets { start_row, exclude, .. } => {
            let f = Fit::new(const { &[Field::new("", Kind::Except, MERGED)] }, at.sheets.to_vec(), at.now);
            (*start_row, *exclude) = (f.merged(0).0 as u32, f.get(0));
            return a;
        }
        // 앞에서 만든 집계표가 있으면 그것을 그린다.
        Action::Chart { source, at: place, .. } if at.picked.is_none() => {
            if let Some((dest, p)) = summary(at.before) {
                *source = Target { sheet: dest.sheet.clone(), range: format!("{}:{}", cell_name(p.col1, p.row1), num_to_col(p.col1 + 1)) };
                *place = cell_name(p.col1 + 3, p.row1 + 1);
                return a;
            }
        }
        _ => {}
    }

    let row_sheet = at.rows_of.as_ref().and_then(find);
    let Some(i) = at.picked.as_ref().map(|p| p.0).or(row_sheet).or(at.now) else { return a };
    let Some(s) = at.sheets.get(i) else { return a };
    let Some(t) = Table::new(s, at.picked.as_ref().map(|p| p.1.as_str())) else { return a };
    let in_rows = row_sheet == Some(i);
    let sheet = match &at.rows_of {
        Some(r) if in_rows => r.clone(),
        _ if at.now == Some(i) => SheetRef::Current,
        _ => SheetRef::Named(literal(&s.name)),
    };
    let (first, last, head) = (t.area.first, t.area.last, t.area.head);
    let on = |range: String| Target { sheet: sheet.clone(), range };
    let table = || on(t.area.range.clone());
    let picked = || t.picked.as_ref().map(text);
    let one = || t.picked.filter(RangeSpec::is_single_cell).map(|p| on(text(&p)));
    let mine = || t.cols.first().map(|&c| letter(c));
    // 지금 행의 고른 열이나 행 전체
    let this_row = || {
        let (a, b) = t.cols.first().zip(t.cols.last()).map_or((first, last), |(a, b)| (*a, *b));
        on(if a == b { format!("{}{{행}}", letter(a)) } else { format!("{}{{행}}:{}{{행}}", letter(a), letter(b)) })
    };
    // 결과를 적을 열: 고른 열, 비어 있는 '상태'나 '비고' 열, 표 바로 다음 열
    let new = || {
        let [new] = t.guess(const { &[Field::new("", Kind::New, "상태, 결과, 비고")] });
        t.picked.map_or(new, |p| num_to_col(p.col1))
    };
    // 옆에 다른 표가 있으면 그 표와 붙지 않게 한 열을 띄운다.
    let right = t.end + if last == t.end { 1 } else { 2 };
    match &mut a {
        Action::SetValue { target, .. } if in_rows => *target = on(format!("{}{{행}}", new())),
        Action::SetValue { target, .. } => *target = on(picked().unwrap_or_else(|| cell_name(t.end as u32 + 2, head as u32))),
        Action::SetFormula { target, formula, .. } => {
            // 첫 데이터 칸만 골랐으면 끝까지 채운다.
            let given = t.picked.filter(|p| !in_rows && !(p.is_single_cell() && p.row1 as usize == head + 1));
            let col = given.map_or_else(new, |p| num_to_col(p.col1));
            let row = if in_rows { "{행}".into() } else { given.map_or(head as u32 + 1, |p| p.row1).to_string() };
            *target = on(match given {
                _ if in_rows => format!("{col}{{행}}"),
                Some(p) => text(&p),
                None => format!("{col}{row}:{col}"),
            });
            // 결과를 적을 열은 계산에 넣지 않는다. 모두 지우면 표가 그 열에서 나뉘어 보이므로 뜻 없는 글자를 채운다.
            let mut rest = t.only.clone();
            rest.rows.iter_mut().skip(head - 1).filter_map(|r| r.get_mut(index(&col)?)).for_each(|t| *t = "-".into());
            let two = const { &[Field::new("", Kind::Number, "수량, 개수, 갯수, Qty, Quantity"), Field::new("", Kind::Number, "단가, 가격, 금액, Price")] };
            let f = Fit::new(two, vec![rest], Some(0));
            let numbers: Vec<String> = [0, 1].iter().map(|&i| f.value(i)).filter(|c| !c.is_empty()).map(|c| format!("{c}{row}")).collect();
            *formula = if numbers.is_empty() { format!("={}{row}", letter(first)) } else { format!("={}", numbers.join("*")) };
        }
        Action::Clear { target, .. } | Action::Format { target, .. } if in_rows => *target = this_row(),
        Action::Clear { target, .. } => *target = on(picked().unwrap_or_else(|| t.body(first, last))),
        Action::Format { target, .. } => *target = on(picked().unwrap_or_else(|| format!("{}{head}:{}{head}", letter(first), letter(last)))),
        Action::Copy { from, to, .. } => {
            let to_col = letter(t.end + 2);
            if in_rows {
                (*from, *to) = (this_row(), on(format!("{to_col}{{행}}")));
            } else {
                *from = on(picked().unwrap_or(t.area.range.clone()));
                *to = on(format!("{to_col}{}", parse_range(&from.range).map_or(1, |p| p.row1)));
            }
        }
        // 한 칸만 골랐으면 Excel처럼 시트 전체에서 찾는다.
        Action::Replace { target, .. } => *target = on(t.block().unwrap_or("*".into())),
        Action::TextTransform { target, op } => {
            *target = on(t.block().or(t.cols.first().map(|&c| t.body(c, c))).unwrap_or("*".into()));
            if let Some((_, to)) = stored_as_text(s).into_iter().find(|(c, _)| Some(c) == mine().as_ref()) {
                *op = to;
            }
        }
        Action::AutoFit { target } => target.sheet = sheet,
        Action::Highlight { target, column, op, value, .. } => {
            // 여러 열을 고르면 셀마다 따로 견준다.
            let [number] = t.guess(const { &[Field::new("", Kind::Number, STOCK)] });
            *target = on(t.body(first, last));
            match t.cols[..] {
                [a, .., b] => (*target, *column) = (on(t.body(a, b)), String::new()),
                [c] if t.is_number(c) => *column = letter(c),
                [] if !number.is_empty() => *column = number,
                _ => {
                    let raw;
                    (*column, *op, raw) = t.condition();
                    *value = literal(&raw);
                }
            }
        }
        Action::Sort { target, column, ascending, .. } => {
            let [day] = t.guess(const { &[Field::new("", Kind::Date, DAYS).optional()] });
            *target = table();
            *column = if day.is_empty() { letter(first) } else { day };
            // 집계한 표는 큰 것부터 본다.
            if let Some((_, p)) = summary(at.before).filter(|(d, _)| find(&d.sheet) == Some(i)) {
                (*column, *ascending) = (num_to_col(p.col1 + 1), false);
            }
            put(column, letters(&t.cols));
        }
        Action::RemoveDuplicates { target, columns, .. } => {
            *target = table();
            [*columns] = t.guess(const { &[Field::new("", Kind::Same, DUP_KEYS)] });
            put(columns, letters(&t.cols));
        }
        // 제목 위의 빈 행까지 지우면 뒤에 오는 블록의 범위가 어긋난다.
        Action::DeleteEmptyRows { target } => *target = table(),
        Action::FillBlanks { target, .. } => {
            let [a, b] = t.guess(const { &[Field::new("", Kind::GapFirst, ""), Field::new("", Kind::GapLast, "")] });
            let guess = || format!("{a}{}:{b}", head + 1);
            *target = on(t.cols.first().zip(t.cols.last()).map_or_else(guess, |(&a, &b)| t.body(a, b)));
        }
        Action::MatchRows { source, column, op, value, dest, append, .. } => {
            let raw;
            (*column, *op, raw) = t.condition();
            (*source, *value) = (table(), literal(&raw));
            let name = sheet_name(&raw);
            if !name.is_empty() && name.to_lowercase() != s.name.to_lowercase() {
                *dest = literal(&name);
            }
            // 같은 이름의 시트가 있으면 지우고 새로 채우지 않는다.
            *append = find(&SheetRef::Named(dest.clone())).is_some();
        }
        Action::Filter { target, column, op, value, .. } => {
            let raw;
            (*column, *op, raw) = t.condition();
            (*target, *value) = (table(), literal(&raw));
        }
        Action::GroupSummary { source, key, value, func, .. } => {
            let [group, sum] = t.guess(const { &[Field::new("", Kind::Group, GROUP_BY), Field::new("", Kind::Number, SUM_OF)] });
            let (numbers, names): (Vec<usize>, Vec<usize>) = t.cols.iter().partition(|c| t.is_number(**c));
            *source = table();
            *key = names.first().map_or(if group.is_empty() { letter(first) } else { group }, |c| letter(*c));
            *value = numbers.first().map_or(sum, |c| letter(*c));
            // 더할 숫자가 없으면 줄 수를 센다.
            if value.is_empty() {
                (*value, *func) = (key.clone(), AggFunc::Count);
            }
        }
        Action::TotalRow { target, columns, .. } => {
            let [sums] = t.guess(const { &[Field::new("", Kind::Sums, "")] });
            // 첫 열은 '합계'라고 적을 자리다.
            let numbers: Vec<usize> = t.cols.iter().copied().filter(|&c| c > first && t.is_number(c)).collect();
            *target = table();
            *columns = if numbers.is_empty() { sums } else { letters(&numbers) };
            put(columns, if columns.is_empty() { letter(last) } else { String::new() });
        }
        Action::Chart { source, at: place, .. } => {
            let (a, b) = t.plotted();
            // 첫 행은 계열의 이름이다. 데이터만 골랐으면 제목 행부터 그린다.
            let end = t.picked.filter(|p| !p.is_single_cell()).and_then(|p| p.row2).filter(|r| *r as usize > head);
            *source = on(format!("{}{head}:{}{}", letter(a), letter(b), end.map_or(String::new(), |r| r.to_string())));
            *place = cell_name(t.end as u32 + 3, head as u32);
        }
        Action::SplitByColumn { source, column, .. } => {
            let [group] = t.guess(const { &[Field::new("", Kind::Group, SPLIT_BY)] });
            (*source, *column) = (table(), letter(first));
            put(column, mine().unwrap_or(group));
        }
        Action::Lookup { target, key, source, source_key, columns, dest, .. } => {
            *target = table();
            *dest = letter(right);
            let mine: Vec<usize> = if t.cols.is_empty() { (first..=last).collect() } else { t.cols.clone() };
            let others = at.sheets.iter().enumerate().flat_map(|(j, s)| areas(s).into_iter().map(move |a| (j, s, a)));
            let mut others: Vec<_> = others.filter(|(j, _, a)| *j != i || a.first != first).collect();
            others.sort_by_key(|(j, s, a)| (std::cmp::Reverse(shared(&t, &mine, s, a).map_or(0, |x| x.2)), *j));
            *key = letter(mine[0]);
            if let Some((j, s, a)) = others.first() {
                let at = shared(&t, &mine, s, a);
                let k = at.map_or(a.first, |x| x.1);
                put(key, at.map_or(String::new(), |x| letter(x.0)));
                // 이 표에 없는 첫 열을 가져온다.
                let has = |r: &SheetPreview, h: usize, c: usize| r.rows.get(h - 1).and_then(|r| r.get(c)).map_or(String::new(), |t| t.trim().to_lowercase());
                let own: Vec<String> = (first..=last).map(|c| has(&t.sheet, head, c)).collect();
                let rest = || (a.first..=a.last).filter(|c| *c != k);
                let get = rest().find(|c| !own.contains(&has(s, a.head, *c))).or(rest().next()).unwrap_or(k);
                let on = if *j == i { sheet.clone() } else { SheetRef::Named(literal(&s.name)) };
                (*source, *source_key, *columns) = (Target { sheet: on, range: a.range.clone() }, letter(k), letter(get));
            }
        }
        Action::SplitText { target, by, dest, titles } => {
            let values = |c: usize| values_of(&t.sheet, &t.area.range, c).map(|v| v.list).unwrap_or_default();
            let found = |c: &usize| split_at(&values(*c)).map(|x| (*c, x));
            let hit = t.cols.first().map_or_else(|| (first..=last).find_map(|c| found(&c)), found);
            let written = |c: &usize| values(*c).iter().any(|v| crate::model::number(v).is_none() && crate::loose::date(v).is_none());
            let c = hit.map(|h| h.0).or(t.cols.first().copied()).or((first..=last).find(written)).unwrap_or(first);
            let title = t.sheet.rows.get(head - 1).and_then(|r| r.get(c)).map_or("", |t| t.trim());
            let (at, n) = hit.map_or((" ", 2), |h| h.1);
            *by = at.into();
            *target = on(t.body(c, c));
            *dest = letter(right);
            let name = if title.is_empty() { "글자" } else { title };
            *titles = join_names(&(1..=n).map(|k| literal(&format!("{name}{k}"))).collect::<Vec<_>>());
        }
        Action::Dropdown { target, items, .. } => {
            let [status] = t.guess(const { &[Field::new("", Kind::Group, STATUS)] });
            let c = t.cols.first().copied().or(index(&status)).unwrap_or(last);
            *target = on(t.block().unwrap_or_else(|| t.body(c, c)));
            // 이미 쓰는 값이 몇 가지뿐이면 그 값들을 목록으로 만든다.
            let list = values_of(&t.sheet, &t.area.range, c).filter(|v| v.all).map(|v| v.list).unwrap_or_default();
            let names: Vec<String> = list.iter().map(|v| v.trim().to_string()).collect();
            if (2..=12).contains(&names.len()) && !names.iter().any(|n| n.contains(',')) && names.join(",").chars().count() <= 255 {
                *items = join_names(&names.iter().map(|n| literal(n)).collect::<Vec<_>>());
            }
        }
        Action::Freeze { sheet: to, rows, .. } => (*to, *rows) = (sheet, head as u32),
        Action::Hide { sheet: to, what, at: place, .. } => {
            *to = sheet;
            let two = |a: String, b: String| if a == b { a } else { format!("{a}:{b}") };
            (*what, *place) = match t.picked {
                Some(RangeSpec { row1, row2: Some(r2), .. }) if row1 as usize > head => (HideWhat::Row, two(row1.to_string(), r2.to_string())),
                Some(RangeSpec { col1, col2, .. }) => (HideWhat::Col, two(num_to_col(col1), num_to_col(col2.unwrap_or(col1)))),
                None => (HideWhat::Col, letter(last)),
            };
        }
        Action::PrintSetup { sheet: to, landscape, title_rows, .. } => {
            *to = sheet;
            *landscape = t.end - first > 7;
            *title_rows = format!("{head}:{head}");
        }
        Action::RowsCols { sheet: to, axis, at: place, count, .. } => {
            *to = sheet;
            match t.picked {
                _ if in_rows => *place = "{행}".into(),
                Some(RangeSpec { col1, col2: Some(c2), row2: None, .. }) => (*axis, *place, *count) = (RowOrCol::Col, num_to_col(col1), c2 - col1 + 1),
                Some(RangeSpec { row1, row2: Some(r2), .. }) => (*place, *count) = (row1.to_string(), r2 - row1 + 1),
                _ => *place = (head + 1).to_string(),
            }
        }
        Action::ForEachRow { sheet: of, start_row, key_column, .. } => {
            *key_column = mine().unwrap_or_else(|| t.fit(&[]).fullest(None));
            (*of, *start_row) = (sheet, head as u32 + 1);
        }
        Action::If { cond, .. } if in_rows => {
            let (col, op, raw) = t.condition();
            (cond.left, cond.op, cond.right) = (Value::RowCell(col), op, Value::Text(literal(&raw)));
        }
        Action::If { cond, .. } => {
            if let Some(c) = one() {
                (cond.left, cond.right) = (Value::Cell(c), Value::Text(literal(&t.cell)));
            }
        }
        Action::SetVar { value, .. } if in_rows => *value = Value::RowCell(mine().unwrap_or_else(|| letter(first))),
        Action::SetVar { value, .. } => {
            if let Some(c) = one() {
                *value = Value::Cell(c);
            }
        }
        Action::RangeStat { name, func, target } => {
            let [sum] = t.guess(const { &[Field::new("", Kind::Number, SUM_OF)] });
            let col = t.cols.first().copied().or(index(&sum)).unwrap_or(first);
            *target = on(t.block().unwrap_or_else(|| t.body(col, col)));
            if !t.is_number(col) {
                (*name, *func) = ("개수".into(), AggFunc::Count);
            }
        }
        _ => {}
    }
    a
}

#[cfg(test)]
mod tests {
    use super::*;
    use crate::fit::{after_steps, sample_sheets};
    use crate::validate::{self, Book};

    fn sheet(name: &str, rows: &[&str]) -> SheetPreview {
        let rows: Vec<Vec<String>> = rows.iter().map(|r| r.split('|').map(|t| t.trim().to_string()).collect()).collect();
        let total_cols = rows.iter().map(Vec::len).max().unwrap_or(0);
        SheetPreview { name: name.into(), total_rows: rows.len(), total_cols, rows, ..Default::default() }
    }

    /// 제목이 3행에 있고, 맨 아래에 합계 줄이, 옆에 다른 표가 있는 시트와 그냥 시트
    fn book() -> Vec<SheetPreview> {
        vec![
            sheet(
                "주문",
                &[
                    "2026년 주문",
                    "",
                    "지점 | 날짜 | 품목 | 수량 | 단가 | 상태 | | 담당 | 목표",
                    "서울 | 2026-01-05 | 노트북 | 2 | 1200 | 완료 | | 김하늘 | 10",
                    "부산 | 2026-01-06 | 마우스 | 5 | 300 | 대기",
                    "서울 | 2026-01-07 | 키보드 | 1 | 500 | 완료",
                    "합계 | | | 8 | 2000",
                ],
            ),
            sheet("명단", &["이름 | 이메일 | 부서", "김하늘 | a@x.kr | 영업", "이바다 | b@x.kr | 총무", "박나무 | c@x.kr | 영업"]),
        ]
    }

    fn made(name: &str, sheets: &[SheetPreview], now: usize, picked: Option<&str>, before: &[Step], rows_of: Option<SheetRef>) -> String {
        let a = Action::palette().into_iter().find(|a| a.title() == name).unwrap();
        let (sheets, now) = after_steps(sheets.to_vec(), Some(now), before);
        let picked = picked.map(|p| (0, p.to_string()));
        fitted(&a, &Spot { sheets: &sheets, now, picked, rows_of, before }).summary()
    }

    #[test]
    fn new_blocks_fit_the_table() {
        let b = book();
        let check = |name: &str, want: [&str; 4]| {
            let got = [(0, None), (0, Some("D5")), (0, Some("D4:D")), (1, None)].map(|(now, picked)| made(name, &b, now, picked, &[], None));
            assert_eq!(got.each_ref().map(String::as_str), want, "{name}: 고르지 않음, 칸 하나, 열, 다른 시트");
        };
        check("값 넣기", ["J3 ← \"\"", "D5 ← \"\"", "D4:D ← \"\"", "D1 ← \"\""]);
        // 새 열은 옆의 표와 붙지 않게 모든 표의 오른쪽에 둔다.
        check("수식 넣기", ["K4:K ← =D4*E4", "D5 ← =E5", "D4:D ← =E4", "D2:D ← =A2"]);
        check("복사하기", ["A3:F → K3 (전부)", "D5 → K5 (전부)", "D4:D → K4 (전부)", "전체 데이터 → E1 (전부)"]);
        check("서식 지정", ["A3:F3: 굵게", "D5: 굵게", "D4:D: 굵게", "A1:C1: 굵게"]);
        check("글자 다듬기", ["전체 데이터: 앞뒤 공백 제거", "D4:D: 앞뒤 공백 제거", "D4:D: 앞뒤 공백 제거", "전체 데이터: 앞뒤 공백 제거"]);
        let low = "A4:F에서 D열이(가) \"10\" 보다 작음";
        check("조건부 강조", [low, low, low, "A2:C에서 C열이(가) \"영업\" 같음"]);
        let by = "A3:F을(를) D열 오름차순";
        check("정렬", ["A3:F을(를) B열 오름차순", by, by, "전체 데이터을(를) A열 오름차순"]);
        check("중복 행 제거", ["A3:F에서 A, B, C, D, E, F열이 같은 행", "A3:F에서 D열이 같은 행", "A3:F에서 D열이 같은 행", "전체 데이터에서 B열이 같은 행"]);
        check("빈 행 삭제", ["A3:F", "A3:F", "A3:F", "전체 데이터"]);
        check(
            "조건에 맞는 행 옮기기·지우기",
            [
                "A3:F에서 F열이 \"완료\" 같음 → \"완료\" 시트에 복사",
                "A3:F에서 D열이 \"5\" 같음 → \"5\" 시트에 복사",
                "A3:F에서 D열이 \"2\" 같음 → \"2\" 시트에 복사",
                "전체 데이터에서 C열이 \"영업\" 같음 → \"영업\" 시트에 복사",
            ],
        );
        let sum = "A3:F의 C열별 D열 합계 → 집계!A1";
        check("항목별 집계", [sum, sum, sum, "전체 데이터의 C열별 C열 개수 → 집계!A1"]);
        let total = "A3:F 아래에 D열 합계";
        check("합계 줄 넣기", [total, total, total, "전체 데이터 아래에 C열 합계"]);
        let people = "H3:I의 H열을 명단!전체 데이터에서 찾아 B열 → J열";
        assert_eq!(made("다른 표에서 값 찾아 넣기", &b, 0, Some("H4"), &[], None), people);
        check("드롭다운 목록 만들기", ["F4:F에서 완료, 대기 가운데 고르기", "D4:D에서 2, 5, 1 가운데 고르기", "D4:D에서 2, 5, 1 가운데 고르기", "C2:C에서 영업, 총무 가운데 고르기"]);
        check("틀 고정", ["현재 시트의 위 3행", "현재 시트의 위 3행", "현재 시트의 위 3행", "현재 시트의 위 1행"]);
        let plot = "C3:D → K3에 세로 막대 차트";
        check("차트 만들기", [plot, plot, plot, "A1:C → E1에 세로 막대 차트"]);
        check("시트로 이동", ["'명단' 시트", "'명단' 시트", "'명단' 시트", "'주문' 시트"]);
        check("행·열 삽입/삭제", ["현재 시트 4행부터 1개 삽입", "현재 시트 5행부터 1개 삽입", "현재 시트 D열부터 1개 삽입", "현재 시트 2행부터 1개 삽입"]);
        let rows = |c: &str, r: u32| format!("현재 시트 {r}행부터 {c}열의 마지막 데이터까지");
        check("각 행마다 반복", [&rows("A", 4), &rows("D", 4), &rows("D", 4), &rows("A", 2)]);
        check("만약 ~라면", ["A1 셀이(가) \"\" 같음", "D5 셀이(가) \"5\" 같음", "A1 셀이(가) \"\" 같음", "A1 셀이(가) \"\" 같음"]);
        check("범위 통계 구하기", ["합계 = D4:D의 합계", "합계 = D4:D의 합계", "합계 = D4:D의 합계", "개수 = A2:A의 개수"]);

        let one = |name: &str, picked: &str| made(name, &b, 0, Some(picked), &[], None);
        assert_eq!(one("정렬", "I4"), "H3:I을(를) I열 오름차순", "옆에 있는 다른 표");
        assert_eq!(one("정렬", "A1:F9"), "A3:F을(를) B열 오름차순", "표 전체를 고르면 열을 고른 것이 아니다");
        assert_eq!(one("항목별 집계", "A4:D"), "A3:F의 A열별 D열 합계 → 집계!A1", "여러 열을 고르면 이름과 숫자로 나눈다");
        assert_eq!(one("조건부 강조", "D4:E"), "D4:E에서 각 셀이(가) \"10\" 보다 작음");
        assert_eq!(one("수식 넣기", "G4"), "G4:G ← =D4*E4", "첫 데이터 칸을 고르면 끝까지 채운다");
        assert_eq!(one("행·열 삽입/삭제", "A5:I6"), "현재 시트 5행부터 2개 삽입");
        assert_eq!(one("숨기기·보이기", "C3:D"), "현재 시트 C:D열 숨기기");
        assert_eq!(one("숨기기·보이기", "A5:I6"), "현재 시트 5:6행 숨기기");
        assert_eq!(one("드롭다운 목록 만들기", "C4:C"), "C4:C에서 노트북, 마우스, 키보드 가운데 고르기");
        // 고른 칸은 다른 시트의 것이다.
        let far = fitted(&Action::formula(Target::cur("A1"), "=1"), &Spot { sheets: &b, now: Some(1), picked: Some((0, "D4:D".into())), rows_of: None, before: &[] });
        assert_eq!(far.summary(), "주문!D4:D ← =E4");
    }

    #[test]
    fn new_blocks_follow_the_ones_before() {
        let b = book();
        let after = |name: &str, before: &[Action]| {
            let before: Vec<Step> = before.iter().cloned().map(Step::from).collect();
            made(name, &b, 0, None, &before, None)
        };
        let group = fitted(
            &Action::palette().into_iter().find(|a| a.title() == "항목별 집계").unwrap(),
            &Spot { sheets: &b, now: Some(0), picked: None, rows_of: None, before: &[] },
        );
        assert_eq!(after("차트 만들기", std::slice::from_ref(&group)), "집계!A1:B → D2에 세로 막대 차트");
        assert_eq!(after("시트로 이동", std::slice::from_ref(&group)), "'집계' 시트");
        let go = [group, Action::ActivateSheet { sheet: SheetRef::named("집계") }];
        assert_eq!(after("정렬", &go), "전체 데이터을(를) B열 내림차순");
        assert_eq!(after("서식 지정", &go), "A1:B1: 굵게");
        assert_eq!(after("시트로 이동", &go), "'주문' 시트");
        // 모은 시트에서도 열을 짐작한다.
        let merge = [Action::MergeSheets { dest: "통합".into(), header: true, start_row: 3, exclude: String::new() }, Action::ActivateSheet { sheet: SheetRef::named("통합") }];
        assert_eq!(after("정렬", &merge), "A1:F을(를) B열 오름차순");

        // 행마다 되풀이하는 블록 안에서는 지금 행을 다룬다.
        let row = |name: &str, picked: Option<&str>| made(name, &b, 0, picked, &[], Some(SheetRef::Current));
        assert_eq!(row("값 넣기", None), "K{행} ← \"\"");
        assert_eq!(row("수식 넣기", Some("D5")), "D{행} ← =E{행}");
        assert_eq!(row("서식 지정", None), "A{행}:F{행}: 굵게");
        assert_eq!(row("만약 ~라면", None), "현재 행의 F열이(가) \"완료\" 같음");
        assert_eq!(row("행·열 삽입/삭제", None), "현재 시트 {행}행부터 1개 삽입");
    }

    /// 어느 칸을 고르고 어떤 블록을 넣어도, 사용자가 채울 것 말고는 지적이 없다.
    #[test]
    fn new_blocks_start_without_warnings() {
        let mut all = vec![book()];
        all.extend(crate::templates::all_templates().iter().map(|t| sample_sheets(&(t.sample)())));
        for (sheets, i) in all.iter().flat_map(|s| (0..s.len()).map(move |i| (s, i))) {
            let cols = (1..=sheets[i].total_cols as u32).map(|c| (num_to_col(c), c));
            let picks = cols.flat_map(|(l, c)| [cell_name(c, 1), cell_name(c, 4), format!("{l}2:{l}"), format!("{l}1:{l}99")]);
            for (p, a) in std::iter::once(None).chain(picks.map(Some)).flat_map(|p| Action::palette().into_iter().map(move |a| (p.clone(), a))) {
                let new = fitted(&a, &Spot { sheets, now: Some(i), picked: p.clone().map(|p| (i, p)), rows_of: None, before: &[] });
                let mut project = Project::default();
                project.macros[0].steps = vec![new.clone().into()];
                // 글자로 저장된 숫자와 앞뒤에 붙은 빈칸은 블록이 아니라 파일의 문제이고, 단추로 고칠 수 있다.
                let to_fill = ["실행할 매크로를 고르세요", "블록이 없습니다", "시트 이름을 입력하세요", "찾을 내용을 입력하세요", "글자로 저장된", "앞뒤에 빈칸이 붙은"];
                // 표가 나란히 있는 시트에서 행을 넣거나, 시트를 합치거나, 표 사이의 열을 고르면 피할 수 없다.
                let beside = match new {
                    Action::RowsCols { .. } => "행 전체에 넣으므로",
                    Action::MergeSheets { .. } => "표가 나란히 있습니다",
                    _ if p.is_some() => "표가 붙어",
                    _ => "없음",
                };
                // 열이 하나뿐인 표에는 합계를 적을 자리가 없다.
                let single = matches!(new, Action::TotalRow { .. }) && area(&sheets[i], None).is_some_and(|t| t.first == t.last);
                // 찾아볼 표는 사용자가 정한다.
                let lookup = |t: &str| matches!(new, Action::Lookup { .. }) && ["시트가 없습니다", "하나도 없습니다"].iter().any(|x| t.contains(x));
                for x in validate::check(&project, Some(Book { sheets, shown: Some(i) })) {
                    assert!(single || lookup(&x.text) || to_fill.iter().chain([&beside]).any(|t| x.text.contains(t)), "{} {p:?} {}: {}", sheets[i].name, new.summary(), x.text);
                }
            }
        }
    }

    #[test]
    fn without_a_table_nothing_changes() {
        let empty = [sheet("빈 시트", &[""])];
        for a in Action::palette().into_iter().filter(|a| !matches!(a, Action::ActivateSheet { .. } | Action::MergeSheets { .. })) {
            assert_eq!(fitted(&a, &Spot { sheets: &empty, now: Some(0), picked: None, rows_of: None, before: &[] }), a);
            assert_eq!(fitted(&a, &Spot { sheets: &[], now: None, picked: None, rows_of: None, before: &[] }), a);
        }
    }
}
