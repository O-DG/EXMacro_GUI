//! 템플릿을 사용자의 파일에 맞춘다.
//!
//! 템플릿마다 파일에 따라 달라지는 시트와 열을 `Field`로 적어 두고, 열 제목과 그 아래 값을 보고 짐작한다.
//! 연습용 샘플에 맞춘 것이 템플릿의 기본 모습이다.

use crate::addr::{RangeSpec, cell_name, col_to_num, num_to_col, parse_cols, parse_range};
use crate::loose::{self, number};
use crate::model::{Action, IfExists, RowsDo, SheetRef, Step, Target, TextOp, Value, join_names, split_names};
use crate::preview::{MAX_COLS, MAX_ROWS, MAX_VALUES, SheetPreview};
use crate::sample::{Cell, SampleSheet};
use crate::template_text::literal;
use crate::tree;
use crate::validate::Book;
use std::borrow::Cow;
use std::cmp::Reverse;
use std::collections::HashSet;
use std::sync::Arc;

#[derive(Debug, Clone, Copy, PartialEq)]
pub enum Kind {
    /// 시트. 이름으로 찾지 못하면 보고 있는 시트
    Sheet,
    /// 시트. 이름으로 찾지 못하면 이름의 숫자가 가장 큰(가장 최근 달의) 시트
    Latest,
    /// 시트. 이름으로 찾지 못하면 다른 항목이 고르지 않은 것 가운데 가장 최근 것이나, 보고 있지 않은 시트
    OtherSheet,
    /// 합치지 않을 시트 모두. 찾을 말의 첫째는 결과 시트라 목록에 넣지 않는다.
    Except,
    /// 행마다 다른 번호나 코드가 든 열
    Key,
    /// 바로 앞 항목의 열과 제목이 같은 열
    Twin,
    /// 같은 값이 되풀이되어 묶거나 나눌 수 있는 열
    Group,
    /// 이름처럼 글자가 든 열
    Name,
    Number,
    Date,
    /// 무엇이 들어도 되는 열. 숫자가 든 열을 먼저 본다.
    Any,
    /// 제목이 맞고 값이 대체로 다른 열. 없으면 모든 열
    Same,
    /// 숫자가 든 열 모두
    Numbers,
    /// 세로로 더할 만한 숫자 열 모두. 단가나 비율, 점수는 빼고, 첫 열은 '합계'라고 적을 자리라 고를 수 없다.
    Sums,
    /// 날짜가 든 열 모두
    Dates,
    /// 천 단위 쉼표가 어울리는 열 모두
    Amounts,
    /// 앞에서 고른 열을 뺀 나머지 모두
    Rest,
    /// 보고 있는 시트로 가져올 만한 열
    Fetch,
    /// 결과를 적을 열
    New,
    /// 빈칸이 있는 첫 열과, 거기서 이어지는 마지막 열
    GapFirst,
    GapLast,
    /// `of`번째 항목의 열에 든 값
    Value,
    /// 직접 적는 글자. `of`가 있으면 그 항목에서 고른 값(시트 이름으로 쓸 수 있게 다듬은 것), 없으면 찾을 말이 처음 값이다.
    Text,
    /// 찾을 말 가운데 하나. `*`를 붙인 것이 처음 값이고, `전화번호|휴대폰`처럼 적으면 `of`번째 항목의 제목에 든 말로 고른다.
    Choice,
    /// 1부터 세는 수. 찾을 말이 처음 값이다.
    Count,
    /// `of`번째 항목의 열에서 글자를 나누는 기호
    Separator,
}

#[derive(Debug, Clone, Copy)]
pub struct Field {
    pub label: &'static str,
    pub kind: Kind,
    /// 찾을 제목, 시트 이름, 값. 앞에 적은 것을 먼저 찾는다. (`Rest`에서는 뺄 제목, `Except`에서는 뺄 이름)
    words: &'static str,
    /// 열이면 시트를 고르는 항목의 번호. 없으면 보고 있는 시트
    of: Option<usize>,
    /// 비워 두면 관련된 블록을 넣지 않는다.
    pub optional: bool,
    /// 고른 열부터 여러 열에 결과를 적는다.
    wide: bool,
}

impl Field {
    pub const fn new(label: &'static str, kind: Kind, words: &'static str) -> Self {
        Field { label, kind, words, of: None, optional: false, wide: false }
    }
    pub const fn of(mut self, i: usize) -> Self {
        self.of = Some(i);
        self
    }
    pub const fn optional(mut self) -> Self {
        self.optional = true;
        self
    }
    pub const fn wide(mut self) -> Self {
        self.wide = true;
        self
    }
    pub fn is_sheet(&self) -> bool {
        matches!(self.kind, Kind::Sheet | Kind::Latest | Kind::OtherSheet)
    }
    /// 여러 개를 고르는가?
    pub fn is_many(&self) -> bool {
        matches!(self.kind, Kind::Same | Kind::Numbers | Kind::Sums | Kind::Dates | Kind::Amounts | Kind::Rest | Kind::Fetch | Kind::Except)
    }
    pub fn is_column(&self) -> bool {
        !self.is_sheet() && !matches!(self.kind, Kind::Value | Kind::Text | Kind::Except | Kind::Choice | Kind::Count | Kind::Separator)
    }
    /// 직접 적을 수 있는가?
    pub fn is_typed(&self) -> bool {
        matches!(self.kind, Kind::Value | Kind::Text | Kind::Separator)
    }
}

/// 글자를 나눌 때 쓰는 기호. 흔히 쓰는 것부터
const SEPARATORS: [&str; 9] = ["/", ",", "-", "_", "|", ">", "(", ":", "공백"];

/// 화면에 `공백`이라고 적은 기호
pub fn separator(s: &str) -> &str {
    if s.trim() == "공백" { " " } else { s }
}

/// 숫자여도 더하거나 쉼표를 넣지 않는 열의 제목
const CODES: &str = "번호, 코드, 사번, 학번, 품번, 순번, 연도, 년도, 아이디, ID, 전화, 휴대폰, 연락처, 우편, 계좌, No, Code, Year, Phone";
/// 숫자여도 더하지 않는 열의 제목
const UNSUMMED: &str = "단가, 가격, 판매가, 정가, ~율, ~률, 점수, 평점, 평균, 나이, 연령, 순위, 등수, Price, Rate, Score, Age, Average, Rank";

/// 띄어쓰기, 대소문자, 쌍점을 가리지 않고 견준다.
fn plain(s: &str) -> String {
    s.chars().filter(|c| !c.is_whitespace() && !matches!(c, ':' | '：')).flat_map(char::to_lowercase).collect()
}

/// `name`에 맞는 말: (차례, 꼭 같은가). `ID` 같은 짧은 영어와 `계` 같은 한 글자는 낱말이 같아야 한다.
/// `~일`이라고 적은 말은 `주문일`처럼 낱말의 끝에 있어도 맞다.
fn hits(name: &str, words: &str) -> Vec<(usize, bool)> {
    let (n, lower) = (plain(name), name.to_lowercase());
    let parts: Vec<&str> = lower.split(|c: char| !c.is_alphanumeric()).collect();
    // 이메일이나 파일은 날짜가 아니다.
    let day = |p: &str| !["메일", "파일", "과일", "요일", "타일"].iter().any(|x| p.ends_with(x));
    let hit = |(i, w): (usize, &str)| {
        let w = plain(w);
        let (tail, w) = w.strip_prefix('~').map_or((false, w.as_str()), |w| (true, w));
        let short = w.chars().count() == 1 || w.is_ascii() && w.len() < 4;
        let inside = if tail {
            parts.iter().chain([&n.as_str()]).any(|p| p.ends_with(w) && (w != "일" || day(p)))
        } else if short {
            parts.contains(&w)
        } else {
            n.contains(w)
        };
        (!w.is_empty() && (n == w || inside)).then_some((i, n == w))
    };
    words.split(',').enumerate().filter_map(hit).collect()
}

/// 제목이나 값이 찾는 말과 얼마나 맞는지. 앞에 적은 말이 먼저다. 0이면 맞지 않는다.
fn score(name: &str, words: &str) -> usize {
    hits(name, words).into_iter().map(|(i, same)| 2 * (100 - i) + usize::from(same)).max().unwrap_or(0)
}

/// 열에 든 값이 찾는 말과 얼마나 맞는지. '미완료'는 '완료'가 아니다.
fn value_score(v: &str, words: &str) -> usize {
    if plain(v).starts_with(['미', '불']) { 0 } else { score(v, words) }
}

/// 시트 이름이 찾는 말과 얼마나 맞는지. 꼭 같은 것이 먼저다. 0이면 맞지 않는다.
fn sheet_score(name: &str, words: &str) -> usize {
    hits(name, words).into_iter().map(|(i, same)| if same { 200 - i } else { 100 - i }).max().unwrap_or(0)
}

/// 이름에 든 숫자들: `2026년 3월` → 2026, 3. 클수록 최근이다. `Sheet1`의 숫자는 뜻이 없다.
fn numbers_in(name: &str) -> Vec<u64> {
    if plain(name).starts_with("sheet") || plain(name).starts_with("시트") {
        return vec![];
    }
    name.split(|c: char| !c.is_ascii_digit()).filter_map(|d| d.parse().ok()).collect()
}

/// 합계 줄의 첫 칸으로 볼 수 있는 글자면 (같은 줄을 찾을 조건, 이름만으로 확실한가): `서울 소계` → `*소계`, `계` → `계`, `수입 계` → `* 계`
fn total_word(cell: &str) -> Option<(String, bool)> {
    let seen = |c: &char| !c.is_whitespace() && !matches!(c, ':' | '：');
    let s = cell.replace([':', '：'], "").split_whitespace().collect::<Vec<_>>().join(" ").to_lowercase();
    let s_end = if s.ends_with(')') { s.rfind('(').unwrap_or(s.len()) } else { s.len() };
    let (body, unit) = (s[..s_end].trim_end(), s[s_end..].chars().filter(seen).count()); // 단위 `(원)`은 떼고 본다.
    let t: String = body.chars().filter(seen).collect();
    if t.is_empty() || t.chars().count() > 20 {
        return None;
    }
    // 산소계, 염소계 따위는 물질의 이름이다.
    if body.rsplit(' ').next().and_then(|w| w.strip_suffix("소계")).is_some_and(|w| w.chars().count() == 1 && "산수염불탄질규효요원비".contains(w)) {
        return None;
    }
    // 뒤의 n글자를 원래 칸에 적힌 모양 그대로 잘라 낸다.
    let tail = |n: usize| {
        let (at, _) = cell.char_indices().rev().filter(|(_, c)| seen(c)).nth(n + unit - 1)?;
        Some(cell[at..].trim_end().to_string())
    };
    let ends = |w: &&str| ["", "금액", "액"].iter().find(|x| t.strip_suffix(**x).is_some_and(|b| b.ends_with(*w))).map(|x| w.chars().count() + x.chars().count());
    if let Some(n) = ["총합계", "합계", "총계", "소계", "누계", "평균", "total", "average"].iter().find_map(ends) {
        return Some((format!("*{}", tail(n)?), true));
    }
    if matches!(t.as_str(), "계" | "총액" | "총금액" | "최댓값" | "최솟값" | "최대값" | "최소값") {
        return Some((cell.trim().into(), true));
    }
    // '회 계'처럼 띄어 쓴 낱말은 합계가 아니다. '요약'은 Excel의 부분합이 적는다.
    let word = |w: &str, min: usize| body.strip_suffix(w).is_some_and(|b| b.chars().rev().take(2).filter(|c| *c != ' ').count() >= min);
    let n = if word(" 계", 2) { 1 } else if word(" 요약", 1) { 2 } else { return None };
    Some((format!("* {}", tail(n)?), false))
}

/// 합계 줄이면 그 이름이 있는 칸과 같은 줄을 찾을 조건. 매크로도 실행할 때 같은 방법으로 가린다(`EX_TotalName`, `exTotalName_`).
/// 첫 칸이 합계나 평균이거나, 뒤의 칸에 '합계' 따위만 있고 숫자도 든 행이다. 제목 행의 '합계'는 합계 줄이 아니다.
fn total_at(row: &[String]) -> Option<(usize, String)> {
    let mut cells = row.iter().enumerate().filter(|(_, t)| !t.trim().is_empty());
    let (first, name) = cells.next()?;
    if let Some((w, sure)) = total_word(name) {
        // '회의 요약'처럼 다른 글자도 있는 행은 합계 줄이 아니다.
        let only_numbers = || cells.clone().next().is_some() && cells.clone().all(|(_, t)| number(t).is_some());
        return (sure || only_numbers()).then_some((first, w));
    }
    let only = |t: &String| matches!(plain(t).as_str(), "합계" | "총계" | "총합계" | "소계" | "계" | "누계" | "total" | "subtotal" | "grandtotal");
    // 숫자가 든 행에서 빈칸을 두고 떨어져 있는 '합계'는 표 옆에 따로 적은 것이다.
    let beside = |i: usize| i > 0 && row[i - 1].trim().is_empty() && row[first + 1..i].iter().any(|t| number(t).is_some());
    let at = (first + 1..row.len()).find(|&i| only(&row[i]) && !beside(i))?;
    row.iter().any(|t| number(t).is_some()).then(|| (at, row[at].trim().into()))
}

/// 맨 아래에 있으면 매크로가 데이터로 세지 않는 행인가?
pub fn is_total_row(row: &[String]) -> bool {
    total_at(row).is_some()
}

/// 열 제목이 있는 행(1부터). 숫자가 섞여 있어 제목인지 데이터인지 분명하지 않으면 없다.
pub fn title_row(s: &SheetPreview) -> Option<usize> {
    let head = guess_head(s);
    (s.rows.len() > head && (s.head > 0 || !has_number(&s.rows[head - 1]))).then_some(head)
}

fn has_number(row: &[String]) -> bool {
    row.iter().any(|t| number(t).is_some() || loose::date(t).is_some())
}

/// 블록의 범위를 시트의 표와 견준 것. 행 번호는 1부터 센다.
#[derive(Debug, PartialEq)]
pub struct Compared {
    /// 열 제목이 있는 행. 분명하지 않으면 없다.
    pub head: Option<usize>,
    /// 첫 행이 제목 행보다 위에 있거나, 제목 행이거나, 제목 바로 아래의 데이터다.
    pub above: bool,
    pub titled: bool,
    pub below: bool,
    /// 표 가운데의 소계 따위: (행 번호, 이름)
    pub middle: Option<(usize, String)>,
    /// 끝 행까지 적은 범위에 들어간 맨 아래의 합계 줄. 끝 행을 적지 않으면 매크로가 뺀다.
    pub bottom: Option<(usize, String)>,
    /// 끝 행 바로 아래에도 데이터가 이어진다.
    pub short: bool,
    /// 바로 옆 열에도 데이터가 이어진다.
    pub narrow: bool,
    row1: usize,
    /// 표에 맞춘 끝 행. 적지 않아도 되면 없다.
    end: Option<usize>,
    /// 범위의 첫 열과 마지막 열, 옆으로 이어진 열까지 넓힌 것
    cols: [(usize, usize); 2],
}

impl Compared {
    /// 고쳐 적은 범위. `title`이면 제목 행에서 시작하고, `wide`면 옆으로 이어진 열까지 담는다.
    pub fn better(&self, title: bool, wide: bool) -> String {
        let (c1, c2) = self.cols[usize::from(wide)];
        let top = self.head.filter(|_| title).unwrap_or(self.row1);
        format!("{}{top}:{}{}", letter(c1), letter(c2), self.end.map_or(String::new(), |r| r.to_string()))
    }
}

pub fn compare(s: &SheetPreview, range: &str) -> Option<Compared> {
    let at = parse_range(range).filter(|r| r.row2 != Some(r.row1))?; // 한 행만 고른 것은 표가 아니다.
    let s = &*table_at(s, &at);
    let head = guess_head(s);
    let cell = |r: usize, c: usize| s.rows.get(r).and_then(|r| r.get(c)).map_or("", |t| t.trim());
    let (top, end) = (at.row1 as usize - 1, at.row2.map_or(s.rows.len(), |r| (r as usize).min(s.rows.len())));
    let (first, width) = (top.max(head), s.rows.iter().map(Vec::len).max().unwrap_or(0));
    let has = |c: usize| (first..end).any(|r| !cell(r, c).is_empty());
    let used = |c: &usize| has(*c) || !cell(head - 1, *c).is_empty();
    let right = |c: usize| (c + 1..width).take_while(used).last().unwrap_or(c);
    let (c1, c2) = match at.col2 {
        Some(c) => (at.col1 as usize - 1, c as usize - 1),
        None => (0..width).find(|&c| has(c)).map(|c| (c, right(c)))?,
    };
    // 빈 열을 두고 떨어져 있는 옆 칸의 합계 줄은 상관없다. 범위의 첫 행도 합계 줄이 아니다.
    let empty = |c: usize| (top..end).all(|r| cell(r, c).is_empty());
    let near = |c: usize| if c < c1 { !(c + 1..c1).any(empty) } else { !(c2 + 1..c).any(empty) };
    let label = |r: usize| total_at(&s.rows[r]).filter(|(c, _)| r > top && near(*c)).map(|(c, _)| cell(r, c).split_whitespace());
    let rows = (first..end).filter(|&r| filled(&s.rows[r]) > 0);
    let rows: Vec<(usize, Option<String>)> = rows.map(|r| (r, label(r).map(|w| w.collect::<Vec<_>>().join(" ")))).collect();
    let last = rows.iter().rposition(|(_, t)| t.is_none())?;
    let named = |(r, t): &(usize, Option<String>)| t.clone().map(|t| (r + 1, t));

    let data = |r: usize| total_at(&s.rows[r]).is_none();
    let more = |r: usize| (c1..=c2).any(|c| !cell(r, c).is_empty()) && data(r);
    let mut stop = rows[last].0;
    let short = at.row2.is_some() && top <= head && stop + 1 == end && more(end);
    while short && more(stop + 1) {
        stop += 1;
    }
    let other = stop + 1 < s.rows.len() && (s.total_rows > s.rows.len() || (stop + 1..s.rows.len()).any(|r| filled(&s.rows[r]) > 0 && data(r)));
    let title = title_row(s);
    Some(Compared {
        head: title,
        above: title.is_some() && top + 1 < head && end >= head,
        titled: title.is_some() && top + 1 == head && rows.iter().any(|(r, _)| has_number(&s.rows[*r])),
        below: title.is_some() && top == head && has_number(&s.rows[top]),
        middle: rows[..last].iter().find_map(named),
        bottom: rows.get(last + 1).filter(|_| at.row2.is_some()).and_then(named),
        short,
        narrow: at.col2.is_some() && (c1 > 0 && has(c1 - 1) || has(c2 + 1)),
        row1: top + 1,
        end: (at.row2.is_some() && other).then_some(stop + 1),
        cols: [(c1, c2), ((0..c1).rev().take_while(used).last().unwrap_or(c1), right(c2))],
    })
}

/// 표를 처음부터 끝까지 고른 범위면, 다음에 행이 늘어도 되게 끝 행을 뺀 범위
pub fn to_the_end(s: &SheetPreview, range: &str) -> Option<String> {
    let at = parse_range(range)?;
    let s = &*table_at(s, &at);
    let head = guess_head(s);
    let last = (head..s.rows.len()).rev().find(|&r| filled(&s.rows[r]) > 0 && total_at(&s.rows[r]).is_none())? + 1;
    let (row2, col2) = (at.row2?, at.col2?);
    let whole = at.row1 as usize <= head + 1 && row2 as usize >= last && row2 > at.row1;
    whole.then(|| format!("{}:{}", cell_name(at.col1, at.row1), num_to_col(col2)))
}

/// 시트에 있는 표 하나의 자리
#[derive(Debug, Clone, PartialEq)]
pub struct Area {
    /// 열 제목이 있는 행(1부터)
    pub head: usize,
    /// 첫 열과 마지막 열(0부터)
    pub first: usize,
    pub last: usize,
    /// 표 전체의 범위. 시트에 이 표뿐이고 A1에서 시작하면 `*`, 아니면 `A3:E`
    pub range: String,
}

impl Area {
    /// `H:I`
    pub fn cols(&self) -> String {
        format!("{}:{}", letter(self.first), letter(self.last))
    }
}

/// 빈 열로 나뉜 열 덩어리들: (첫 열, 마지막 열). `own`에 든 열은 모두 한 덩어리다. `top`은 볼 첫 행(1부터)
fn parts(s: &SheetPreview, top: usize, own: Option<(usize, usize)>) -> Vec<(usize, usize)> {
    let width = s.rows.iter().map(Vec::len).max().unwrap_or(0);
    // 제목만 있고 비어 있는 열에서 끊기지 않게 바로 윗줄도 본다.
    let rows = s.rows.iter().skip(top.saturating_sub(2));
    let has = |c: usize| s.note(c).below > 0 || rows.clone().any(|r| r.get(c).is_some_and(|t| !t.trim().is_empty()));
    let mut used: Vec<usize> = (0..width).filter(|c| has(*c)).collect();
    if let Some((a, b)) = own
        && let Some(end) = used.iter().rfind(|c| (a..=b).contains(*c)).copied()
    {
        used.retain(|c| !(a..=end).contains(c));
        used.extend(a..=end);
        used.sort();
    }
    used.chunk_by(|a, b| a + 1 == *b).map(|run| (run[0], run[run.len() - 1])).collect()
}

/// 이어진 열들이 표면 행 수와, 맨 아래의 합계 줄을 뺀 행 수. 두 열 이상이고 절반이 넘는 행에 값이 있어야 표다.
fn table_rows(s: &SheetPreview, top: usize, (a, b): (usize, usize)) -> Option<[usize; 2]> {
    let line = |r: usize| slice(&s.rows[r], a, b);
    let rows: Vec<usize> = (top - 1..s.rows.len()).filter(|&r| filled(line(r)) > 0).collect();
    let below = (a..=b).map(|c| s.note(c)).filter(|n| n.below > 0).map(|n| n.last).max();
    let last = below.or(rows.last().map(|r| r + 1))?;
    let first = rows.first().map_or(last, |r| r + 1);
    let count = |c: usize| rows.iter().filter(|r| s.rows[**r].get(c).is_some_and(|t| !t.trim().is_empty())).count() + s.note(c).below;
    if a == b || (a..=b).map(count).max()? * 2 <= last - first {
        return None;
    }
    // 화면에 담지 못한 행이 합계 줄인지는 알 수 없다.
    let end = if last > s.rows.len() { last } else { rows.iter().rfind(|r| total_at(line(**r)).is_none())? + 1 };
    Some([last, end].map(|r| r + 1 - top))
}

/// 나란한 두 덩어리가 서로 다른 표인가? 둘 다 표이고, 합계 줄을 넣고 세든 빼고 세든 길이가 두 행 이상, 10% 넘게 달라야 한다.
/// 표 하나를 빈 열로 나눠 꾸민 것이면 마지막 행의 몇 칸이 비었거나 합계 줄의 이름이 왼쪽에만 있을 수 있다.
fn apart(p: Option<[usize; 2]>, q: Option<[usize; 2]>) -> bool {
    p.zip(q).is_some_and(|(p, q)| std::iter::zip(p, q).all(|(m, n)| m.abs_diff(n) >= 2 && m.abs_diff(n) * 10 > m.max(n)))
}

/// `top`행에 Ctrl+T로 만든 표가 걸쳐 있는 덩어리인가? 그런 표는 빈 열을 건너 이어지지 않는다.
fn listed(s: &SheetPreview, top: usize, (a, b): (usize, usize)) -> bool {
    let over = |t: &RangeSpec| (t.row1..=t.row2.unwrap_or(t.row1)).contains(&(top as u32)) && t.col1 as usize <= b + 1 && t.col2.unwrap_or(t.col1) as usize > a;
    s.lists.iter().any(over)
}

/// 빈 열을 사이에 두고 나란히 놓인 표 가운데 `own`이 든 표(그 열이 비었으면 왼쪽의 가까운 표, 없으면 본표로 보이는 것)의 첫 열과 마지막 열.
/// 시트에 표가 하나뿐이면 없다. 표가 아닌 덩어리와 길이가 비슷한 덩어리는 빈 열로 나눠 꾸민 한 표로 본다.
/// 매크로도 실행할 때 같은 방법으로 가린다(`EX_Table`, `exTable_`).
fn split(s: &SheetPreview, top: usize, own: Option<(usize, usize)>) -> Option<(usize, usize)> {
    let parts = parts(s, top, own);
    if parts.len() < 2 {
        return None;
    }
    let sizes: Vec<_> = parts.iter().map(|p| table_rows(s, top, *p)).collect();
    let listed: Vec<bool> = parts.iter().map(|p| listed(s, top, *p)).collect();
    let joined = |k: usize| {
        let one = |i: &usize| !(listed[k] || listed[*i] || apart(sizes[k], sizes[*i]));
        let a = (0..k).rev().take_while(one).last().unwrap_or(k);
        (a, (k + 1..parts.len()).take_while(one).last().unwrap_or(k))
    };
    // 맨 왼쪽 표가 본표일 때가 많다. 목표나 코드를 적은 옆 표는 길어도 열이 적고, 월별 집계는 열이 많아도 짧다.
    let score = |(a, b): (usize, usize)| {
        let cols = || parts[a..=b].iter().flat_map(|p| p.0..=p.1);
        let cells: usize = parts[a..=b].iter().map(|p| s.rows.iter().skip(top - 1).map(|r| filled(slice(r, p.0, p.1))).sum::<usize>()).sum();
        let (n, cells) = (cols().count() as f64, (cells + cols().map(|c| s.note(c).below).sum::<usize>()) as f64);
        n * (1.0 + cells / n).log2() * if a == 0 { 2.0 } else { 1.0 }
    };
    let (a, b) = match own {
        Some((a, _)) => joined(parts.iter().rposition(|p| p.0 <= a).unwrap_or(0)),
        None => {
            let tables = (0..parts.len()).filter(|k| sizes[*k].is_some() || listed[*k]).map(joined);
            tables.max_by(|x, y| score(*x).total_cmp(&score(*y)).then(y.0.cmp(&x.0)))?
        }
    };
    (a > 0 || b + 1 < parts.len()).then(|| (parts[a].0, parts[b].1))
}

/// 다른 표를 지우고 표 하나만 남긴 시트
fn only(s: &SheetPreview, (a, b): (usize, usize)) -> SheetPreview {
    let mut t = s.clone();
    let shown = t.rows.iter().map(Vec::len).max().unwrap_or(0);
    for r in &mut t.rows {
        r.truncate(b + 1);
        r.iter_mut().take(a).for_each(String::clear);
    }
    t.typed.retain(|(_, c)| (a..=b).contains(c));
    t.notes.iter_mut().enumerate().filter(|(c, _)| !(a..=b).contains(c)).for_each(|(_, n)| *n = Default::default());
    let below = t.notes.iter().map(|n| n.last).max().unwrap_or(0);
    if below == 0 {
        t.rows.truncate(t.rows.iter().rposition(|r| filled(r) > 0).map_or(0, |r| r + 1));
    }
    t.total_rows = below.max(t.rows.len());
    // 화면의 끝까지 이어진 표는 화면에 담지 못한 열까지 이어진다고 본다.
    if b + 1 < shown {
        t.total_cols = b + 1;
    }
    t
}

/// `own`이 든 표만 남긴 시트. 표가 하나뿐이면 시트 그대로다.
fn table_of(s: &SheetPreview, top: usize, own: Option<(usize, usize)>) -> Cow<'_, SheetPreview> {
    split(s, top, own).map_or(Cow::Borrowed(s), |cols| Cow::Owned(only(s, cols)))
}

/// 범위가 든 표만 남긴 시트
fn table_at<'a>(s: &'a SheetPreview, at: &RangeSpec) -> Cow<'a, SheetPreview> {
    table_of(s, at.row1 as usize, Some((at.col1 as usize - 1, at.col2.map_or(usize::MAX, |c| c as usize - 1))))
}

/// 매크로가 `range`에서 다룰 표의 범위와 마지막 데이터 행. 매크로가 앱과 똑같이 가리는지 견줄 때 쓴다.
#[doc(hidden)]
pub fn table_range(s: &SheetPreview, range: &str) -> Option<(String, usize)> {
    let at = parse_range(range)?;
    let top = at.row1 as usize;
    let own = (at.col1 as usize - 1, at.col2.map_or(usize::MAX, |c| c as usize - 1));
    let width = s.rows.iter().filter_map(|r| r.iter().rposition(|t| !t.trim().is_empty())).max().unwrap_or(0);
    let (a, b) = split(s, top, Some(own)).unwrap_or((0, width));
    let line = |r: usize| slice(&s.rows[r], a, b);
    let rows: Vec<usize> = (top - 1..s.rows.len()).filter(|&r| filled(line(r)) > 0).collect();
    let last = rows.last().map_or(top, |r| r + 1);
    let data = if rows.is_empty() { top } else { rows.iter().rfind(|r| total_at(line(**r)).is_none()).map_or(top - 1, |r| r + 1) };
    Some((format!("{}:{}", cell_name(a as u32 + 1, top as u32), cell_name(b as u32 + 1, last as u32)), data))
}

/// `near`열이 든 표만 남긴 시트. 없으면 사용자가 고른 표나 본표로 보이는 것
pub fn near_table(s: &SheetPreview, near: Option<usize>) -> Cow<'_, SheetPreview> {
    table_of(s, guess_head(s), near.or(s.near).map(|c| (c, c)))
}

/// `near`열이 든 표의 자리. 그 열이 비었으면 왼쪽의 표, `near`가 없으면 사용자가 고른 표나 본표로 보이는 것
pub fn area(s: &SheetPreview, near: Option<usize>) -> Option<Area> {
    let t = near_table(s, near);
    let head = guess_head(&t);
    let width = t.rows.iter().map(Vec::len).max().unwrap_or(0);
    let used = |c: &usize| t.note(*c).below > 0 || t.rows.iter().skip(head - 1).any(|r| r.get(*c).is_some_and(|t| !t.trim().is_empty()));
    let (first, mut last) = ((0..width).find(used)?, (0..width).rfind(used)?);
    if last + 1 == width && t.total_cols > width {
        last = t.total_cols - 1;
    }
    let whole = matches!(t, Cow::Borrowed(_)) && head == 1 && first == 0;
    let range = if whole { "*".into() } else { format!("{}{head}:{}", letter(first), letter(last)) };
    Some(Area { head, first, last, range })
}

/// 시트에 나란히 놓인 표들. 하나뿐이면 하나다.
pub fn areas(s: &SheetPreview) -> Vec<Area> {
    let top = guess_head(s);
    let mut list: Vec<Area> = vec![];
    for (a, _) in parts(s, top, None).into_iter().filter(|p| listed(s, top, *p) || table_rows(s, top, *p).is_some()) {
        list.extend(area(s, Some(a)).filter(|t| !list.contains(t)));
    }
    if list.is_empty() { area(s, None).into_iter().collect() } else { list }
}

/// 시트 이름으로 쓸 수 있게 못 쓰는 글자를 빼고 줄인다.
pub(crate) fn sheet_name(s: &str) -> String {
    let s: String = s.chars().filter(|c| !"\\/?*[]:'\n".contains(*c)).collect();
    s.trim().chars().take(31).collect::<String>().trim_end().into()
}

fn letter(col: usize) -> String {
    num_to_col(col as u32 + 1)
}

/// 열 문자 → 0부터 세는 번호
fn index(col: &str) -> Option<usize> {
    col_to_num(col.trim()).map(|c| c as usize - 1)
}

fn letters(cols: impl IntoIterator<Item = usize>) -> String {
    cols.into_iter().map(letter).collect::<Vec<_>>().join(", ")
}

fn filled(row: &[String]) -> usize {
    row.iter().filter(|t| !t.trim().is_empty()).count()
}

/// 행에서 a열부터 b열까지
fn slice(row: &[String], a: usize, b: usize) -> &[String] {
    &row[a.min(row.len())..b.saturating_add(1).min(row.len())]
}

/// 열 제목이 있는 행(1부터). 위에 표 이름 따위가 있으면 칸이 고르게 찬 첫 행이다.
fn guess_head(s: &SheetPreview) -> usize {
    if s.head > 0 {
        return s.head;
    }
    let most = s.rows.iter().take(50).map(|r| filled(r)).max().unwrap_or(0);
    let is_head = |r: &Vec<String>| filled(r) * 10 >= most * 6 && (filled(r) > 1 || most == 1);
    s.rows.iter().position(is_head).unwrap_or(0) + 1
}

/// 제목 아래에 숫자나 날짜가 글자로 저장된 열: (열 문자, 바꿀 때 쓸 것)
pub fn stored_as_text(s: &SheetPreview) -> Vec<(String, TextOp)> {
    let mut cols: Vec<(usize, TextOp)> = vec![];
    for &(r, c) in s.typed.iter().filter(|(r, _)| *r >= guess_head(s)) {
        let op = if loose::date(&s.rows[r][c]).is_some() { TextOp::ToDate } else { TextOp::ToNumber };
        if !cols.contains(&(c, op)) {
            cols.push((c, op));
        }
    }
    for (c, n) in s.notes.iter().enumerate().filter(|(_, n)| n.dates_below || n.numbers_below) {
        let op = if n.dates_below { TextOp::ToDate } else { TextOp::ToNumber };
        if !cols.contains(&(c, op)) {
            cols.push((c, op));
        }
    }
    cols.sort_by_key(|(c, op)| (*c, *op == TextOp::ToDate));
    cols.into_iter().map(|(c, op)| (letter(c), op)).collect()
}

/// 숫자나 날짜가 든 열인데 그 가운데 글자로 저장된 값이 있는 열
#[derive(Debug, PartialEq)]
pub struct Typed {
    pub col: u32,
    /// `금액(D열)`
    pub name: String,
    pub op: TextOp,
    /// 제대로 저장된 값과 섞여 있다.
    pub mixed: bool,
    /// 번호나 코드로 보이는 열. 글자로 저장한 것이 맞을 수 있다.
    pub code: bool,
    /// `1,200`처럼 매크로가 글자째로도 숫자나 날짜로 읽는 값뿐이다.
    pub plain: bool,
    /// 제목을 뺀 데이터: `D4:D`
    pub range: String,
}

pub fn typed_columns(s: &SheetPreview) -> Vec<Typed> {
    if s.typed.is_empty() && s.notes.iter().all(|n| !n.numbers_below && !n.dates_below) {
        return vec![];
    }
    areas(s).iter().flat_map(|a| typed_in(&near_table(s, Some(a.first)))).collect()
}

fn typed_in(s: &SheetPreview) -> Vec<Typed> {
    let all = stored_as_text(s);
    let v = View::new(s, false, None);
    let one = |(col, op): (String, TextOp)| {
        let c = index(&col)?;
        let look = v.cols.get(c)?;
        if if op == TextOp::ToDate { !look.day } else { !look.number || look.day } {
            return None;
        }
        let typed: Vec<&str> = v.data.iter().filter(|r| s.typed.contains(&(**r, c))).map(|&r| s.rows[r][c].trim()).collect();
        let title = s.rows[v.head - 1].get(c).map_or("", |t| t.trim());
        let reads = |t: &&str| t.replace(',', "").parse::<f64>().is_ok() || chrono::NaiveDate::parse_from_str(t, "%Y-%m-%d").is_ok();
        Some(Typed {
            col: c as u32 + 1,
            name: named(title, &col),
            op,
            mixed: typed.len() < look.filled,
            code: score(title, CODES) > 0,
            plain: !typed.is_empty() && typed.iter().all(reads),
            range: format!("{col}{}:{col}", v.head + 1),
        })
    };
    all.into_iter().filter_map(one).collect()
}

/// `상태(C열)`
fn named(title: &str, col: &str) -> String {
    if title.is_empty() { format!("{col}열") } else { format!("{}({col}열)", title.replace('\n', " ")) }
}

/// 열에 든 서로 다른 값
#[derive(Debug, Clone, PartialEq)]
pub struct Values {
    /// `상태(C열)`
    pub name: String,
    /// 제목 아래의 범위: `C2:C`
    pub range: String,
    /// 나온 차례대로. 앞뒤의 빈칸은 떼지 않는다.
    pub list: Vec<String>,
    /// 화면에 담지 못한 행에 값이 너무 많아 다 담지 못했으면 거짓이다.
    pub all: bool,
}

/// `range`에 든 `col`열(0부터)의 데이터. 제목과 맨 아래의 합계 줄은 뺀다.
pub fn values_of(s: &SheetPreview, range: &str, col: usize) -> Option<Values> {
    let at = parse_range(range)?;
    let table = table_at(s, &at);
    let v = View::new(&table, false, None);
    let rows = at.row1 as usize - 1..at.row2.map_or(usize::MAX, |r| r as usize);
    // 표 가운데의 소계 줄은 데이터다.
    let end = if table.notes.iter().any(|n| n.below > 0) { table.rows.len() } else { v.data.last().map_or(0, |r| r + 1) };
    let shown = (v.head..end).filter(|r| rows.contains(r)).filter_map(|r| table.rows[r].get(col));
    let more = s.more.get(col).filter(|_| rows.end > MAX_ROWS);
    let mut seen = HashSet::new();
    let list = shown.chain(more.into_iter().flatten()).filter(|t| !t.trim().is_empty() && seen.insert(t.as_str())).cloned().collect();
    let title = table.rows.get(v.head - 1).and_then(|r| r.get(col)).map_or("", |t| t.trim());
    let range = format!("{}{}:{0}", letter(col), v.head + 1);
    Some(Values { name: named(title, &letter(col)), range, list, all: more.is_none_or(|l| l.len() <= MAX_VALUES) })
}

/// 범위에 든 칸은 비었는데 다른 열에는 값이 있는 첫 행(1부터)
pub fn half_empty(s: &SheetPreview, range: &str) -> Option<usize> {
    let at = parse_range(range)?;
    let s = &*table_at(s, &at);
    let (a, b) = (at.col1 as usize - 1, at.col2? as usize);
    let rows = s.rows.iter().enumerate().take(at.row2.map_or(usize::MAX, |r| r as usize)).skip(at.row1 as usize - 1);
    let blank = |r: &[String]| r.iter().skip(a).take(b - a).all(|t| t.trim().is_empty());
    rows.into_iter().find(|(_, r)| filled(r) > 0 && blank(r)).map(|(r, _)| r + 1)
}

/// 열만 고를 수 있는 빈 시트. 연결한 파일이 없을 때 쓴다.
pub fn blank_sheet() -> SheetPreview {
    SheetPreview { name: "Sheet1".into(), rows: vec![vec![]], total_rows: 1, total_cols: 26, ..Default::default() }
}

/// 블록들을 실행한 뒤의 시트들과 그때 보고 있을 시트. 채울 제목과 값을 미리 넣어 본다.
/// 계산을 이어서 넣을 때 앞에서 만든 열을 고를 수 있고, 같은 열에 겹쳐 쓰지 않는다.
pub fn after_steps(mut sheets: Vec<SheetPreview>, mut shown: Option<usize>, steps: &[Step]) -> (Vec<SheetPreview>, Option<usize>) {
    let find = |sheets: &[SheetPreview], n: &str| sheets.iter().position(|s| plain(&literal(&s.name)) == plain(n));
    tree::walk(steps, &mut |a| match a {
        Action::GroupSummary { .. } | Action::MergeSheets { .. } | Action::MatchRows { append: false, what: RowsDo::Copy | RowsDo::Move, .. } => {
            let on = |r: &SheetRef| if let SheetRef::Named(n) = r { find(&sheets, n) } else { Some(shown.unwrap_or(0)) };
            let Some((to, cells)) = made_table(&sheets, &on, a) else { return };
            let i = on(&to.sheet).unwrap_or(sheets.len());
            let empty = |name: String| SheetPreview { name, total_cols: 0, ..blank_sheet() };
            if i == sheets.len() {
                sheets.push(empty(if let SheetRef::Named(n) = &to.sheet { n.clone() } else { String::new() }));
            } else if !matches!(a, Action::GroupSummary { .. }) {
                sheets[i] = empty(std::mem::take(&mut sheets[i].name));
            }
            let (top, left) = parse_range(&to.range).map_or((0, 0), |p| (p.row1 as usize - 1, p.col1 as usize - 1));
            let s = &mut sheets[i];
            for (r, row) in cells.into_iter().enumerate().take(MAX_ROWS.saturating_sub(top)) {
                s.rows.resize(s.rows.len().max(top + r + 1), vec![]);
                let line = &mut s.rows[top + r];
                line.resize(line.len().max(left + row.len()), String::new());
                line.splice(left..left + row.len(), row);
            }
            s.total_rows = s.total_rows.max(s.rows.len());
            s.total_cols = s.total_cols.max(s.rows.iter().map(Vec::len).max().unwrap_or(0));
        }
        Action::ActivateSheet { sheet: SheetRef::Named(n) } | Action::AddSheet { name: n, .. } => {
            let i = find(&sheets, n).unwrap_or(sheets.len());
            let new = SheetPreview { name: n.clone(), ..blank_sheet() };
            if i == sheets.len() {
                sheets.push(new);
            } else if matches!(a, Action::AddSheet { if_exists: IfExists::Clear, .. }) {
                sheets[i] = new;
            }
            // 시트를 만들거나 복사해도 '현재 시트'는 그대로다.
            if matches!(a, Action::ActivateSheet { .. }) {
                shown = Some(i);
            }
        }
        Action::CopySheet { from, name } => {
            let from = if let SheetRef::Named(n) = from { find(&sheets, n) } else { Some(shown.unwrap_or(0)) };
            sheets.push(SheetPreview { name: name.clone(), ..from.and_then(|i| sheets.get(i)).cloned().unwrap_or_else(blank_sheet) });
        }
        Action::Lookup { target, source, columns, dest, .. } => {
            let on = |r: &SheetRef| if let SheetRef::Named(n) = r { find(&sheets, n) } else { Some(shown.unwrap_or(0)) };
            let (Some(i), Some(at), Some(to)) = (on(&target.sheet), parse_range(&target.range), index(dest)) else { return };
            let from = on(&source.sheet).and_then(|i| sheets.get(i)).zip(parse_range(&source.range));
            let cols = parse_cols(columns).unwrap_or_default().into_iter().map(|c| c as usize - 1);
            let cell = |r: usize, c: usize| from.and_then(|(s, _)| s.rows.get(r)?.get(c)).cloned().unwrap_or_default();
            let top = from.map_or(0, |(_, at)| at.row1 as usize - 1);
            let new: Vec<[String; 2]> = cols.map(|c| [cell(top, c), cell(top + 1, c)]).collect();
            if let Some(s) = sheets.get_mut(i) {
                fill_columns(s, at.row1 as usize, to, &new, true);
            }
        }
        Action::SplitText { target, dest, titles, .. } => {
            let i = if let SheetRef::Named(n) = &target.sheet { find(&sheets, n) } else { Some(shown.unwrap_or(0)) };
            let Some(((s, at), to)) = i.and_then(|i| sheets.get_mut(i)).zip(parse_range(&target.range)).zip(index(dest)) else { return };
            let new: Vec<[String; 2]> = split_names(titles).into_iter().map(|t| [t, "글자".into()]).collect();
            fill_columns(s, at.row1 as usize - 1, to, &new, false);
        }
        Action::SetValue { target, .. } | Action::SetFormula { target, .. } | Action::TextTransform { target, .. } => {
            let i = if let SheetRef::Named(n) = &target.sheet { find(&sheets, n) } else { Some(shown.unwrap_or(0)) };
            if let Some((s, at)) = i.and_then(|i| sheets.get_mut(i)).zip(parse_range(&target.range)) {
                apply_cells(s, a, at);
            }
        }
        _ => {}
    });
    (sheets, shown)
}

/// 블록이 다른 곳에 새로 만드는 표: (놓을 곳, 내용). 계산한 값은 1로 적어 숫자라는 것만 알린다.
fn made_table(sheets: &[SheetPreview], on: &dyn Fn(&SheetRef) -> Option<usize>, a: &Action) -> Option<(Target, Vec<Vec<String>>)> {
    let part = |s: &SheetPreview, top: usize, left: usize| -> Vec<Vec<String>> {
        s.rows.iter().skip(top).map(|r| r.iter().skip(left).cloned().collect()).collect()
    };
    match a {
        Action::GroupSummary { source, key, value, func, header, dest, months, across, with_count, .. } => {
            let (s, at) = (sheets.get(on(&source.sheet)?)?, parse_range(&source.range)?);
            let s = &*table_at(s, &at);
            let list = |c: &str| Some(parse_cols(c)?.into_iter().map(|c| c as usize - 1).collect::<Vec<_>>());
            let (keys, values, top) = (list(key)?, list(value)?, at.row1 as usize - 1);
            let text = |r: usize, c: usize| s.rows.get(r).and_then(|r| r.get(c)).map_or("", |t| t.trim());
            let name = |c: usize| if *header { text(top, c) } else { "" };
            let data = || (top + usize::from(*header)..s.rows.len()).filter(|r| total_at(&s.rows[*r]).is_none());
            let mut titles: Vec<String> = keys.iter().map(|&k| if name(k).is_empty() { "항목".to_string() } else { name(k).into() }).collect();
            if !months.trim().is_empty() {
                titles.extend((1..=12).map(|m| format!("{m}월")));
                titles.push(func.label().into());
            } else if let Some(c) = index(across.trim()) {
                let mut parts: Vec<String> = vec![];
                for t in data().map(|r| text(r, c)).filter(|t| !t.is_empty()) {
                    if !parts.iter().any(|p| p == t) {
                        parts.push(t.into());
                    }
                }
                parts.sort_by_key(|p| natural(p));
                titles.extend(parts);
                titles.push(func.label().into());
            } else {
                titles.extend(values.iter().map(|&v| format!("{} {}", name(v), func.label()).trim().to_string()));
                titles.extend(with_count.then(|| "건수".to_string()));
            }
            let mut seen = HashSet::new();
            let names = data().map(|r| keys.iter().map(|&k| text(r, k).to_string()).collect::<Vec<_>>());
            let lines: Vec<Vec<String>> = names
                .filter(|n| n.iter().any(|t| !t.is_empty()) && seen.insert(n.clone()))
                .map(|mut n| {
                    n.resize(titles.len(), "1".into());
                    n
                })
                .collect();
            Some((dest.clone(), std::iter::once(titles.clone()).chain(lines).collect()))
        }
        Action::MatchRows { source, dest, .. } => {
            let (s, at) = (sheets.get(on(&source.sheet)?)?, parse_range(&source.range)?);
            Some((Target::on(dest, "A1"), part(&table_at(s, &at), at.row1 as usize - 1, at.col1 as usize - 1)))
        }
        Action::MergeSheets { dest, start_row, exclude, .. } => {
            let skip = split_names(exclude);
            let wanted = |s: &&SheetPreview| plain(&s.name) != plain(dest) && !skip.contains(&literal(&s.name)) && s.rows.iter().any(|r| filled(r) > 0);
            Some((Target::on(dest, "A1"), part(sheets.iter().find(wanted)?, (*start_row).max(1) as usize - 1, 0)))
        }
        _ => None,
    }
}

/// 숫자는 크기로 견주는 순서: 2월이 10월보다 앞선다.
fn natural(s: &str) -> Vec<(u64, String)> {
    let mut out = vec![(0u64, String::new())];
    for c in s.to_lowercase().chars() {
        let Some(last) = out.last_mut() else { break };
        match c.to_digit(10) {
            Some(d) if last.1.is_empty() => last.0 = last.0.saturating_mul(10).saturating_add(d.into()),
            Some(d) => out.push((d.into(), String::new())),
            None => last.1.push(c),
        }
    }
    out
}

/// `to`열부터 [제목, 값]들을 채운다. `head`는 제목 행이고, `keep`이면 있던 제목을 둔다.
fn fill_columns(s: &mut SheetPreview, head: usize, to: usize, new: &[[String; 2]], keep: bool) {
    let end = s.rows.len();
    for (r, (c, [title, value])) in (head.max(1) - 1..end).flat_map(|r| new.iter().enumerate().map(move |x| (r, x))) {
        let row = &mut s.rows[r];
        row.resize(row.len().max(to + c + 1), String::new());
        let cell = &mut row[to + c];
        if r >= head {
            *cell = value.clone();
        } else if !keep || cell.trim().is_empty() {
            *cell = title.clone();
        }
        s.typed.remove(&(r, to + c));
    }
    s.total_cols = s.total_cols.max(s.rows.iter().map(Vec::len).max().unwrap_or(0));
}

/// 값을 넣거나 바꾸는 블록 하나를 미리 보기에 적용한다.
fn apply_cells(s: &mut SheetPreview, a: &Action, at: RangeSpec) {
    let (top, left) = (at.row1 as usize - 1, at.col1 as usize - 1);
    // 새로 채우는 열은 첫 칸만 있어도 빈 열이 아니다.
    if !matches!(a, Action::TextTransform { .. }) && s.rows.len() <= top && top < MAX_ROWS {
        s.rows.resize(top + 1, vec![]);
    }
    let rows = top..s.rows.len().min(at.row2.map_or(MAX_ROWS, |r| r as usize));
    for (r, c) in rows.flat_map(|r| (left..at.col2.map_or(left + 1, |c| (c as usize).min(left + 20))).map(move |c| (r, c))) {
        let row = &mut s.rows[r];
        if let Action::TextTransform { op, .. } = a {
            let Some(cell) = row.get_mut(c) else { continue };
            match op {
                TextOp::ToNumber if number(cell).is_none() => continue,
                TextOp::ToDate => match loose::date(cell) {
                    Some(d) => *cell = d.to_string(),
                    None => continue,
                },
                _ => {}
            }
            s.typed.remove(&(r, c));
        } else {
            row.resize(row.len().max(c + 1), String::new());
            row[c] = if let Action::SetValue { value: Value::Text(t), .. } = a { t.clone() } else { "1".into() };
            s.typed.remove(&(r, c));
        }
    }
    if let Action::SetFormula { title, .. } = a
        && !title.is_empty()
        && let Some(row) = top.checked_sub(1).and_then(|r| s.rows.get_mut(r))
    {
        row.resize(row.len().max(left + 1), String::new());
        row[left] = title.clone();
    }
    s.total_cols = s.total_cols.max(s.rows.iter().map(Vec::len).max().unwrap_or(0));
}

/// 연습용 샘플을 연결한 파일처럼 보이게 한다.
pub fn sample_sheets(sheets: &[SampleSheet]) -> Vec<SheetPreview> {
    let text = |c: &Cell| match c {
        Cell::T(t) | Cell::D(t) => t.to_string(),
        Cell::N(n) => n.to_string(),
        Cell::E | Cell::M => String::new(),
    };
    let one = |s: &SampleSheet| {
        let rows: Vec<Vec<String>> = s.rows.iter().map(|r| r.iter().map(text).collect()).collect();
        let cols = rows.iter().map(Vec::len).max().unwrap_or(0);
        let mut sheet = SheetPreview { name: s.name.into(), total_rows: rows.len(), total_cols: cols, rows, ..Default::default() };
        for (r, c, v) in s.rows.iter().enumerate().flat_map(|(r, row)| row.iter().enumerate().map(move |(c, v)| (r, c, v))) {
            if let Cell::T(t) = v {
                sheet.see(r, c, t, true);
                if loose::is_typed(t) {
                    sheet.typed.insert((r, c));
                }
            }
        }
        sheet
    };
    sheets.iter().map(one).collect()
}

/// 제목 아래의 값을 한 번 훑어 둔 것. 시트가 많은 파일에서도 짐작이 느려지지 않게 한다.
#[derive(Debug)]
struct View {
    /// 열 제목이 있는 행
    head: usize,
    /// 제목이나 값이 든 열의 수
    width: usize,
    /// 표 다음의 첫 빈 열. 빈 시트면 없다.
    next: Option<usize>,
    /// 제목 아래의 데이터 행. 빈 행과 합계 줄은 뺀다.
    data: Vec<usize>,
    cols: Vec<Look>,
    /// 견주기 좋게 다듬은 제목
    titles: Vec<String>,
    /// 옆에 다른 표가 있으면, 쓸 표만 남긴 시트
    only: Option<SheetPreview>,
    /// 다른 표가 있는 열
    others: Vec<usize>,
    /// 나란히 놓인 표들과, 사용자가 고른 표의 열
    areas: Vec<Area>,
    near: Option<usize>,
}

/// 열 하나에 든 값
#[derive(Debug, Clone, Copy, Default)]
struct Look {
    filled: usize,
    distinct: usize,
    /// 대부분 숫자인가, 1000이 넘는 것이 있는가, 대부분 날짜인가
    number: bool,
    big: bool,
    day: bool,
}

impl View {
    /// `whole`이면 옆에 다른 표가 있어도 시트 전체를 본다. `near`는 쓸 표의 열이다.
    fn new(sheet: &SheetPreview, whole: bool, near: Option<usize>) -> Self {
        let near = near.or(sheet.near);
        let only = match near_table(sheet, near) {
            Cow::Owned(t) if !whole => Some(t),
            _ => None,
        };
        let s = only.as_ref().unwrap_or(sheet);
        let head = guess_head(s);
        let has = |s: &SheetPreview, c: usize| s.note(c).below > 0 || s.rows.iter().any(|r| r.get(c).is_some_and(|t| !t.trim().is_empty()));
        let shown = sheet.rows.iter().map(Vec::len).max().unwrap_or(0);
        let others: Vec<usize> = (0..shown).filter(|&c| only.is_some() && has(sheet, c) && !has(s, c)).collect();
        let used = |r: &Vec<String>| r.iter().rposition(|t| !t.trim().is_empty()).map_or(0, |i| i + 1);
        // 앞부분만 읽었으므로 화면에 담지 못한 열은 전체 수를 따른다.
        let cut = s.rows.first().is_some_and(|r| r.len() < s.total_cols);
        let seen = s.rows.iter().skip(head - 1).map(used).max().unwrap_or(0);
        let width = if cut { s.total_cols } else { seen };
        let next = (seen > 0).then_some(if seen < MAX_COLS { seen } else { width });
        let is_data = |r: &usize| filled(&s.rows[*r]) > 0 && total_at(&s.rows[*r]).is_none();
        let data: Vec<usize> = (head..s.rows.len()).filter(is_data).collect();
        let look = |c: usize| {
            let (mut seen, mut l) = (HashSet::new(), Look::default());
            let (mut numbers, mut days) = (0, 0);
            for t in data.iter().filter_map(|&r| s.rows[r].get(c)).map(|t| t.trim()).filter(|t| !t.is_empty()) {
                l.filled += 1;
                seen.insert(t);
                let n = number(t);
                numbers += usize::from(n.is_some());
                l.big |= n.is_some_and(|n| n.abs() >= 1000.0);
                days += usize::from(loose::date(t).is_some());
            }
            let most = |n: usize| l.filled > 0 && n * 10 >= l.filled * 8;
            Look { distinct: seen.len(), number: most(numbers), day: most(days), ..l }
        };
        let cols = s.rows.iter().map(Vec::len).max().unwrap_or(0);
        let titles = s.rows.get(head - 1).map(|r| r.iter().map(|t| plain(t)).collect()).unwrap_or_default();
        let mut v = View { head, width, next, cols: (0..cols).map(look).collect(), data, titles, only, others, near, areas: if whole { vec![] } else { areas(sheet) } };
        if v.next.is_some() && !v.others.is_empty() {
            v.next = Some(v.free(1));
        }
        v
    }

    /// 표 오른쪽에 있는 다른 표의 첫 열
    fn wall(&self) -> Option<usize> {
        self.others.iter().copied().find(|&c| c >= self.width)
    }

    /// 표 다음의 `n`번째 빈 열. 옆 표와 붙어 한 표가 되지 않게 빈 열을 하나 남기고, 자리가 모자라면 모든 표의 오른쪽에 둔다.
    fn free(&self, n: usize) -> usize {
        let room = self.wall().map_or(usize::MAX, |w| w.saturating_sub(self.width + 1));
        if n <= room { self.width + n - 1 } else { self.others[self.others.len() - 1] + 1 + n - room }
    }
}

/// 시트를 합치는가? 합칠 때는 옆의 표까지 모든 열을 모은다.
fn merges(fields: &[Field]) -> bool {
    fields.iter().any(|f| f.kind == Kind::Except)
}

/// 시트를 가리키는 `of`는 시트를 고르는 항목의 번호다. 없으면 보고 있는 시트를 뜻한다.
#[derive(Debug, Clone)]
pub struct Fit {
    fields: &'static [Field],
    sheets: Arc<Vec<SheetPreview>>,
    views: Vec<Arc<View>>,
    /// 보고 있는 시트
    shown: usize,
    /// 사용자가 보려고 고른 시트
    chosen: Option<usize>,
    /// 항목마다 고른 값: 시트 이름, 열 문자(`E, F`), 글자
    values: Vec<String>,
}

/// 고르기
impl Fit {
    /// `shown`은 사용자가 보려고 고른 시트. 고르지 않았으면 제목이 가장 잘 맞는 시트에서 작업한다.
    pub fn new(fields: &'static [Field], sheets: Vec<SheetPreview>, shown: Option<usize>) -> Self {
        let views = sheets.iter().map(|s| Arc::new(View::new(s, merges(fields), None))).collect();
        let start = shown.unwrap_or(0).min(sheets.len().saturating_sub(1));
        let mut f = Fit { fields, shown: start, chosen: shown, sheets: Arc::new(sheets), views, values: vec![String::new(); fields.len()] };
        f.redo(&[], |_, _| true);
        if !f.on_shown() {
            return f.settle();
        }
        // 고른 시트라도 쓸 표가 없거나, 다른 항목이 찾는 표(상품표 등)면 다른 시트에서 작업한다.
        let all = (0..f.sheets.len()).map(|k| {
            let mut g = f.clone();
            if k != start {
                g.show(k);
            }
            g.settle()
        });
        let rank = |g: &Fit| {
            let sound = || (0..fields.len()).all(|i| g.misfits(i).is_empty());
            let (sound, titles) = if shown.is_none() { (sound(), g.matched()) } else { (true, 0) };
            (g.workable(), !g.other_wants(g.shown), sound, titles, g.shown == start, Reverse(g.shown))
        };
        all.max_by_key(rank).unwrap_or(f)
    }

    /// 표가 나란히 있는 시트에서는, 사용자가 고르지 않았으면 제목과 값이 항목에 가장 잘 맞는 표를 쓴다.
    fn settle(mut self) -> Self {
        for s in self.tables() {
            if self.sheets[s].head > 0 || self.sheets[s].near.is_some() || self.views[s].areas.len() < 2 {
                continue;
            }
            let rank = |g: &Fit| (g.missing().is_empty(), (0..g.fields.len()).all(|i| g.misfits(i).is_empty()), g.matched());
            let tries = self.views[s].areas.iter().filter(|a| a.first != self.first(s)).map(|a| {
                let mut g = self.clone();
                g.set_near(s, a.first);
                g
            });
            // 견주어 같으면 본표로 보이는 것을 쓴다.
            if let Some(best) = tries.max_by_key(rank).filter(|g| rank(g) > rank(&self)) {
                self = best;
            }
        }
        self
    }

    /// 제목을 보고 고른 항목의 수
    fn matched(&self) -> usize {
        let by_title = |(i, f): &(usize, &Field)| f.is_column() && self.cols(*i).iter().any(|c| self.named(f.of, c, f.words));
        self.fields.iter().enumerate().filter(by_title).count()
    }

    /// 제목 아래에 내용이 있는 표가 든 시트인가?
    fn has_table(&self, s: usize) -> bool {
        s < self.sheets.len() && self.table_in(s).rows.len() > self.views[s].head && self.width(s) > 1
    }

    /// 보고 있는 시트에 표가 있고, 골라야 할 것을 모두 짐작했는가?
    fn workable(&self) -> bool {
        self.has_table(self.shown) && self.missing().is_empty()
    }

    /// 보고 있지 않은 시트를 찾는 항목에 이름이 가장 잘 맞는 시트인가?
    fn other_wants(&self, sheet: usize) -> bool {
        self.fields.iter().filter(|f| f.kind == Kind::OtherSheet).any(|f| {
            let rank = |k: &usize| (sheet_score(&self.sheets[*k].name, f.words), Reverse(*k));
            (0..self.sheets.len()).max_by_key(rank).is_some_and(|k| k == sheet && rank(&k).0 > 0)
        })
    }

    /// `stale`인 항목과, `set`이나 다시 짐작한 항목에 딸린 항목을 새로 짐작한다.
    fn redo(&mut self, set: &[usize], stale: impl Fn(&Self, usize) -> bool) {
        let mut changed = set.to_vec();
        for k in 0..self.fields.len() {
            let twin = self.fields[k].kind == Kind::Twin && changed.contains(&(k - 1));
            let follows = twin || self.fields[k].of.is_some_and(|o| changed.contains(&o));
            if !set.contains(&k) && (follows || stale(self, k)) {
                self.values[k] = self.guess(k);
                changed.push(k);
            }
        }
    }

    pub fn fields(&self) -> &'static [Field] {
        self.fields
    }

    pub fn value(&self, i: usize) -> &str {
        &self.values[i]
    }

    /// 값을 바꾸고, 그 시트나 열에 딸린 항목은 다시 짐작한다. 다른 항목이 고른 시트를 고르면 서로 바꾼다.
    pub fn set(&mut self, i: usize, value: String) {
        let old = std::mem::replace(&mut self.values[i], value);
        let clash = |&k: &usize| k != i && self.fields[i].is_sheet() && self.fields[k].is_sheet() && self.values[k] == self.values[i];
        let other = (0..self.fields.len()).find(clash);
        if let Some(k) = other {
            self.values[k] = old;
        }
        self.redo(&Vec::from_iter([i].into_iter().chain(other)), |_, _| false);
    }

    /// 여러 개를 고르는 항목에서 고른 것들
    pub fn picked(&self, i: usize) -> Vec<String> {
        if self.fields[i].is_column() { self.cols(i) } else { split_names(&self.values[i]) }
    }

    /// 여러 개를 고르는 항목에서 `v`를 넣거나 뺀 값
    pub fn toggled(&self, i: usize, v: &str) -> String {
        let on = self.picked(i);
        let keep = |c: &String| on.contains(c) != (c == v);
        join_names(&self.choices(i).into_iter().map(|(c, _)| c).filter(keep).collect::<Vec<_>>())
    }

    /// 글로 적은 값을 다듬는다. 고를 수 없는 것이면 None
    pub fn accept(&self, i: usize, v: &str) -> Option<String> {
        let (f, v) = (&self.fields[i], v.trim());
        if v.is_empty() || f.is_typed() {
            return Some(v.into());
        }
        if f.kind == Kind::Count {
            return v.parse::<u32>().ok().filter(|n| (1..1000).contains(n)).map(|n| n.to_string());
        }
        let list: Vec<String> = match f.kind {
            _ if f.is_column() => parse_cols(v)?.into_iter().map(num_to_col).collect(),
            Kind::Except => split_names(v),
            _ => vec![v.into()],
        };
        let choices = self.choices(i);
        let known = list.iter().all(|x| choices.iter().any(|(c, _)| c == x));
        (known && (f.is_many() || list.len() == 1)).then(|| if f.is_sheet() { v.into() } else { join_names(&list) })
    }

    pub fn sheet_names(&self) -> Vec<String> {
        self.sheets.iter().map(|s| s.name.clone()).collect()
    }

    pub fn shown(&self) -> usize {
        self.shown
    }

    /// 보고 있는 시트를 바꾼다.
    pub fn show(&mut self, sheet: usize) {
        self.shown = sheet;
        self.redo(&[], |_, _| true);
    }

    /// 보고 있는 시트에서 작동하는가?
    pub fn on_shown(&self) -> bool {
        self.fields.iter().any(|f| f.is_column() && f.of.is_none())
    }

    /// 제목 행이 쓰이는 시트의 번호
    pub fn tables(&self) -> Vec<usize> {
        let mut list = vec![];
        for (i, f) in self.fields.iter().enumerate() {
            let s = match f.kind {
                Kind::Except => self.merging(i).first().copied(),
                _ if f.is_column() => self.on(f.of),
                _ => None,
            };
            list.extend(s.filter(|s| !list.contains(s)));
        }
        list
    }

    pub fn head(&self, sheet: usize) -> usize {
        self.views[sheet].head
    }

    /// 시트에서 열 제목이 있는 행을 바꾼다.
    pub fn set_head(&mut self, sheet: usize, row: usize) {
        Arc::make_mut(&mut self.sheets)[sheet].head = row.max(1);
        self.look_again(sheet, self.views[sheet].near);
    }

    /// 나란히 놓인 표 가운데 `col`열이 든 표를 쓴다. 제목 행은 표마다 다를 수 있어 다시 짐작한다.
    pub fn set_near(&mut self, sheet: usize, col: usize) {
        if self.sheets[sheet].head > 0 {
            Arc::make_mut(&mut self.sheets)[sheet].head = 0;
        }
        self.look_again(sheet, Some(col));
    }

    /// 사용자가 고른 표의 열
    pub fn near(&self, sheet: usize) -> Option<usize> {
        self.views[sheet].near
    }

    fn look_again(&mut self, sheet: usize, near: Option<usize>) {
        self.views[sheet] = Arc::new(View::new(&self.sheets[sheet], merges(self.fields), near));
        self.redo(&[], |f, k| f.fields[k].is_column() && f.on(f.fields[k].of) == Some(sheet));
    }

    /// `col`열이 지금 쓰는 표에 들어 있지 않으면, 그 열이 든 표로 바꾼다. 그런 표가 없으면 거짓
    pub fn go_near(&mut self, sheet: usize, col: usize) -> bool {
        let known = self.views[sheet].areas.iter().any(|a| (a.first..=a.last).contains(&col));
        if known && self.views[sheet].others.contains(&col) {
            self.set_near(sheet, col);
        }
        known
    }

    /// 시트에 나란히 놓인 표들: (첫 열, `A~F열: 지점, 날짜, 품목…`), 그리고 그 가운데 쓰는 것의 번호
    pub fn areas(&self, sheet: usize) -> (Vec<(usize, String)>, usize) {
        let all = &self.views[sheet].areas;
        let one = |a: &Area| {
            let row = self.sheets[sheet].rows.get(a.head - 1).map_or(&[][..], |r| slice(r, a.first, a.last));
            let names: Vec<String> = row.iter().filter(|t| !t.trim().is_empty()).map(|t| t.trim().replace('\n', " ")).collect();
            let more = if names.len() > 4 { "…" } else { "" };
            (a.first, format!("{}~{}열: {}{more}", letter(a.first), letter(a.last), names[..names.len().min(4)].join(", ")))
        };
        (all.iter().map(one).collect(), all.iter().position(|a| a.first == self.first(sheet)).unwrap_or(0))
    }

    /// 고를 수 있는 것: (값, 화면에 보일 글자)
    pub fn choices(&self, i: usize) -> Vec<(String, String)> {
        let f = &self.fields[i];
        if f.is_sheet() || f.kind == Kind::Except {
            let names = self.sheets.iter().map(|s| &s.name).filter(|n| f.is_sheet() || plain(n) != self.merged_into(i));
            return names.map(|n| (n.clone(), n.clone())).collect();
        }
        if f.kind == Kind::Value {
            let at = f.of.and_then(|o| Some((self.on(self.fields[o].of)?, index(&self.values[o])?)));
            let list = at.map(|(s, c)| self.distinct(s, c)).unwrap_or_default();
            return list.into_iter().take(50).map(|v| (v.to_string(), v.to_string())).collect();
        }
        let same = |v: &str| (v.to_string(), v.to_string());
        if f.kind == Kind::Choice {
            return f.words.split(',').map(|w| same(w.split('|').next().unwrap_or(w).trim().trim_start_matches('*'))).collect();
        }
        if f.kind == Kind::Separator {
            return SEPARATORS.iter().map(|w| same(w)).collect();
        }
        let Some(s) = self.on(f.of).filter(|_| f.is_column()) else { return vec![] };
        let one = |c: usize| (letter(c), format!("{}  {}", letter(c), self.title_at(s, c)).trim_end().to_string());
        let from = self.first(s) + usize::from(f.kind == Kind::Sums);
        let mut list: Vec<_> = (from..self.width(s)).map(one).collect();
        if f.kind == Kind::New
            && let Some(n) = self.empty(i, s).map(letter)
        {
            list.retain(|(c, _)| *c != n);
            list.insert(0, (n.clone(), format!("{n}  (빈 열)")));
        }
        if f.optional && !f.is_many() {
            list.insert(0, (String::new(), "(쓰지 않음)".into()));
        }
        list
    }

    /// `i`번째 항목의 결과를 적을 빈 열. 여러 열에 적는데 오른쪽에 다른 표가 있으면 모든 표의 오른쪽이다.
    fn empty(&self, i: usize, s: usize) -> Option<usize> {
        let v = &self.views[s];
        let beyond = v.wall().and(v.others.last()).filter(|_| self.fields[i].wide);
        beyond.map_or(v.next, |c| Some(c + 2))
    }

    /// 아직 고르지 않은 항목
    pub fn missing(&self) -> Vec<&'static str> {
        self.fields.iter().zip(&self.values).filter(|(f, v)| !f.optional && v.trim().is_empty()).map(|(f, _)| f.label).collect()
    }

    /// 보고 있는 시트에서 이미 값이 있는데 수식으로 덮어쓸 열
    pub fn overwrites(&self, steps: &[Step]) -> Vec<String> {
        let mut list = vec![];
        for a in steps.iter().map(|s| &s.action) {
            if let Action::SetFormula { target, .. } = a
                && target.sheet == SheetRef::Current
                && let Some(at) = parse_range(&target.range).filter(|_| self.on(None).is_some())
            {
                let cols = at.col1 as usize - 1..at.col2.unwrap_or(at.col1) as usize;
                let taken = |c: &usize| !self.is_blank(self.shown, *c) || self.views[self.shown].others.contains(c);
                list.extend(cols.filter(taken).map(|c| self.column_name(None, &letter(c))));
            }
        }
        list
    }

    /// 매크로가 지우고 새로 채우는 시트 가운데 이미 파일에 있는 것
    pub fn refills(&self, steps: &[Step]) -> Vec<String> {
        let mut names: Vec<String> = vec![];
        tree::walk(steps, &mut |a| match a {
            Action::AddSheet { name, if_exists: IfExists::Clear }
            | Action::MergeSheets { dest: name, .. }
            | Action::MergeFiles { dest: name, .. } => names.push(name.clone()),
            Action::MatchRows { dest, append: false, what: RowsDo::Copy | RowsDo::Move, .. } => names.push(dest.clone()),
            Action::SplitByColumn { source, column, prefix } => {
                let s = match &source.sheet {
                    SheetRef::Current => Some(self.shown),
                    SheetRef::Named(n) => self.sheets.iter().position(|s| literal(&s.name) == *n),
                };
                let values = s.zip(index(column)).map(|(s, c)| self.distinct(s, c)).unwrap_or_default();
                names.extend(values.iter().map(|v| format!("{prefix}{v}")));
            }
            _ => {}
        });
        let made = |s: &&SheetPreview| names.iter().any(|n| plain(n) == plain(&s.name));
        self.sheets.iter().filter(made).map(|s| s.name.clone()).collect()
    }
}

/// 짐작하기
impl Fit {
    fn on(&self, of: Option<usize>) -> Option<usize> {
        match of {
            None => (self.shown < self.sheets.len()).then_some(self.shown),
            Some(i) => self.sheets.iter().position(|s| s.name == self.values[i]),
        }
    }

    /// 시트에서 쓰는 표
    fn table_in(&self, s: usize) -> &SheetPreview {
        self.views[s].only.as_ref().unwrap_or(&self.sheets[s])
    }

    fn title_at(&self, s: usize, col: usize) -> &str {
        self.table_in(s).rows.get(self.views[s].head - 1).and_then(|r| r.get(col)).map_or("", |t| t.trim())
    }

    /// 띄어쓰기와 대소문자를 가리지 않고 견줄 제목
    fn plain_title(&self, s: usize, col: usize) -> &str {
        self.views[s].titles.get(col).map_or("", |t| t)
    }

    /// 데이터 행의 비어 있지 않은 칸
    fn cells(&self, s: usize, col: usize) -> impl Iterator<Item = &str> + Clone {
        let rows = self.views[s].data.iter().map(move |&r| &self.table_in(s).rows[r]);
        rows.filter_map(move |r| r.get(col)).map(|t| t.trim()).filter(|t| !t.is_empty())
    }

    fn look(&self, s: usize, col: usize) -> Look {
        self.views[s].cols.get(col).copied().unwrap_or_default()
    }

    /// 제목 아래가 비어 있는가? 화면에 담지 못한 행까지 본다.
    fn is_blank(&self, s: usize, col: usize) -> bool {
        self.look(s, col).filled == 0 && self.table_in(s).note(col).below == 0
    }

    fn is_number(&self, s: usize, col: usize) -> bool {
        self.look(s, col).number
    }

    fn is_day(&self, s: usize, col: usize) -> bool {
        self.look(s, col).day
    }

    /// 숫자나 날짜가 글자로 저장된 칸이 있는가? 20260105처럼 숫자로 적은 날짜도 바꿔야 할 값이다.
    fn is_typed(&self, s: usize, col: usize, op: TextOp) -> bool {
        let sheet = self.table_in(s);
        let cell = |r: usize| sheet.rows[r].get(col).map_or("", |t| t.trim());
        let n = sheet.note(col);
        let below = if op == TextOp::ToDate { n.dates_below || n.packed_below } else { n.numbers_below };
        below || (self.views[s].head..sheet.rows.len()).any(|r| match op {
            TextOp::ToDate => loose::packed_date(cell(r)) || sheet.typed.contains(&(r, col)) && loose::date(cell(r)).is_some(),
            _ => sheet.typed.contains(&(r, col)) && number(cell(r)).is_some(),
        })
    }

    fn is_amount(&self, s: usize, col: usize) -> bool {
        let l = self.look(s, col);
        l.big && l.number && !l.day && score(self.title_at(s, col), CODES) == 0
    }

    fn distinct(&self, s: usize, col: usize) -> Vec<&str> {
        let mut seen = HashSet::new();
        self.cells(s, col).filter(|t| seen.insert(*t)).collect()
    }

    /// 제목이나 값이 든 열의 수
    fn width(&self, s: usize) -> usize {
        self.views[s].width
    }

    /// 제목이나 값이 든 첫 열
    fn first(&self, s: usize) -> usize {
        (0..self.width(s)).find(|&c| !self.title_at(s, c).is_empty() || !self.is_blank(s, c)).unwrap_or(0)
    }

    fn guess(&self, i: usize) -> String {
        let f = &self.fields[i];
        match f.kind {
            Kind::Sheet | Kind::Latest | Kind::OtherSheet => self.guess_sheet(i),
            Kind::Except => self.guess_except(i),
            Kind::Value => {
                let list = self.choices(i).into_iter().map(|(v, _)| v);
                list.rev().max_by_key(|v| value_score(v, f.words)).filter(|v| value_score(v, f.words) > 0).unwrap_or_default()
            }
            Kind::Text => {
                let name = sheet_name(f.of.map_or("", |o| &self.values[o]));
                if name.is_empty() { f.words.into() } else { name }
            }
            Kind::Count => f.words.into(),
            Kind::Choice => {
                let title = f.of.map_or("", |o| self.title_in(self.fields[o].of, &self.values[o]));
                let named = |w: &&str| w.split('|').any(|a| !hits(title, a.trim().trim_start_matches('*')).is_empty());
                let words = || f.words.split(',').map(str::trim);
                let word = words().find(named).or_else(|| words().find(|w| w.starts_with('*'))).or_else(|| words().next());
                word.and_then(|w| w.split('|').next()).unwrap_or("").trim_start_matches('*').into()
            }
            Kind::Separator => self.guess_separator(i).into(),
            _ => self.on(f.of).map(|s| self.guess_columns(i, s)).unwrap_or_default(),
        }
    }

    /// 대부분의 칸에 든 기호. 괄호나 쌍점보다 빗금과 쉼표를 먼저 본다.
    fn guess_separator(&self, i: usize) -> &'static str {
        let at = self.fields[i].of.and_then(|o| Some((self.on(self.fields[o].of)?, index(&self.values[o])?)));
        let most = |sep: &&&str| {
            at.is_some_and(|(s, c)| {
                let all = self.cells(s, c);
                let n = all.clone().count();
                n > 0 && all.filter(|t| t.contains(separator(sep))).count() * 10 >= n * 7
            })
        };
        SEPARATORS.iter().find(most).unwrap_or(&"/")
    }

    fn guess_sheet(&self, i: usize) -> String {
        let f = &self.fields[i];
        let other = f.kind == Kind::OtherSheet;
        let taken = |n: &str| self.fields[..i].iter().zip(&self.values).any(|(f, v)| f.is_sheet() && v == n);
        let free = (0..self.sheets.len()).filter(|&k| !taken(&self.sheets[k].name) && !(other && k == self.shown && self.on_shown()));
        // 이 시트를 고르면 딸린 항목을 (모두, 값에 맞게) 짐작할 수 있는가?
        let suits = |k: usize| {
            let mut g = self.clone();
            g.values[i] = self.sheets[k].name.clone();
            let (mut complete, mut sound) = (true, true);
            for j in (i + 1..self.fields.len()).filter(|&j| self.fields[j].of == Some(i)) {
                g.values[j] = g.guess(j);
                complete &= self.fields[j].optional || !g.values[j].is_empty();
                sound &= g.misfits(j).is_empty();
            }
            (complete, sound)
        };
        let best = free.max_by_key(|&k| {
            let name = &self.sheets[k].name;
            let recent = if f.kind == Kind::Sheet { vec![] } else { numbers_in(name) };
            // 원본으로는 보려고 고른 시트를 먼저 쓴다. 다른 항목이 찾는 시트(양식 등)는 뺀다.
            let chosen = f.kind == Kind::Sheet && self.chosen == Some(k) && !self.other_wants(k);
            let (complete, sound) = suits(k);
            (complete, chosen, sound, sheet_score(name, f.words), self.has_table(k), recent, (k == self.shown) != other, Reverse(k))
        });
        best.map(|k| self.sheets[k].name.clone()).unwrap_or_default()
    }

    /// 합친 결과를 담을 시트의 이름
    fn merged_into(&self, i: usize) -> String {
        plain(self.fields[i].words.split(',').next().unwrap_or(""))
    }

    /// `i`번째 항목에서 빼지 않은, 합칠 시트들
    fn merging(&self, i: usize) -> Vec<usize> {
        let (skip, dest) = (split_names(&self.values[i]), self.merged_into(i));
        let wanted = |&s: &usize| self.width(s) > 0 && plain(&self.sheets[s].name) != dest && !skip.contains(&self.sheets[s].name);
        (0..self.sheets.len()).filter(wanted).collect()
    }

    /// 두 시트의 제목이 절반 넘게 같은가?
    fn alike(&self, a: usize, b: usize) -> bool {
        let titles = |s: usize| (0..self.width(s)).map(|c| self.title_at(s, c)).filter(|t| !t.is_empty()).collect::<Vec<_>>();
        let (a, b) = (titles(a), titles(b));
        let n = a.iter().filter(|t| b.contains(t)).count();
        n > 0 && n * 2 >= a.len().min(b.len())
    }

    /// 제목이 비슷한 시트가 가장 많은 묶음만 남기고 나머지와, 이미 모아 놓은 시트를 뺀다.
    fn guess_except(&self, i: usize) -> String {
        let dest = self.merged_into(i);
        let all: Vec<usize> = (0..self.sheets.len()).filter(|&s| self.width(s) > 0 && plain(&self.sheets[s].name) != dest).collect();
        let made = |s: usize| sheet_score(&self.sheets[s].name, self.fields[i].words) > 0;
        let group = |&s: &usize| all.iter().copied().filter(|&k| self.alike(s, k)).collect::<Vec<_>>();
        let largest = all.iter().rev().filter(|s| !made(**s)).map(group).max_by_key(Vec::len);
        let Some(keep) = largest.filter(|g| g.len() > 1) else { return String::new() };
        let skip = all.iter().filter(|s| made(**s) || !keep.contains(s)).map(|&s| self.sheets[s].name.clone());
        join_names(&skip.collect::<Vec<_>>())
    }

    fn guess_columns(&self, i: usize, s: usize) -> String {
        let f = &self.fields[i];
        let cols = self.width(s);
        // 앞의 항목에서 고른 열은 다시 고르지 않는다.
        let before = self.fields[..i].iter().zip(&self.values).filter(|(g, _)| g.is_column() && self.on(g.of) == Some(s));
        let taken: Vec<u32> = before.flat_map(|(_, v)| parse_cols(v).unwrap_or_default()).collect();
        let free = || (0..cols).filter(|&c| !taken.contains(&(c as u32 + 1)));
        let title = |c: usize| self.title_at(s, c);
        let hit = |c: usize| score(title(c), f.words);
        let code = |c: usize| score(title(c), CODES) > 0;
        // 뒤의 항목이 찾는 제목이면 값만 보고 가져오지 않는다.
        let later = |c: usize| self.fields[i + 1..].iter().any(|g| g.is_column() && !g.is_many() && g.of == f.of && score(title(c), g.words) > 0);
        let gap = |c: usize| !self.is_blank(s, c) && self.look(s, c).filled < self.views[s].data.len();
        let first_gap = || (0..cols).find(|&c| gap(c));
        let any = || (cols > 0).then(|| self.first(s));
        let found = match f.kind {
            Kind::Same => {
                let differs = |c: usize| self.look(s, c).distinct * 2 >= self.look(s, c).filled;
                let one = (0..cols).filter(|&c| hit(c) > 0 && !self.is_blank(s, c) && differs(c)).max_by_key(|&c| (hit(c), Reverse(c)));
                return one.map_or_else(|| letters(self.first(s)..cols), letter);
            }
            Kind::Numbers => return letters((0..cols).filter(|&c| self.is_number(s, c) && !self.is_day(s, c) && !code(c))),
            Kind::Sums => {
                let sums = |c: &usize| self.is_number(s, *c) && !self.is_day(s, *c) && !code(*c) && score(title(*c), UNSUMMED) == 0;
                return letters((self.first(s) + 1..cols).filter(sums));
            }
            Kind::Dates => return letters((0..cols).filter(|&c| self.is_day(s, c))),
            Kind::Amounts => return letters((0..cols).filter(|&c| self.is_amount(s, c))),
            Kind::Rest => {
                let skip = |c: usize| hits(title(c), f.words).iter().any(|(_, same)| *same);
                return letters(free().filter(|&c| !title(c).is_empty() && !self.is_blank(s, c) && !skip(c)).take(30));
            }
            Kind::Fetch => {
                // 내 표에 제목만 있고 빈 열이 있으면 그 열을 채우고, 없으면 내 표에 없는 것을 가져온다.
                let have = |c: usize, blank: bool| {
                    let same = |m: usize| self.plain_title(self.shown, m) == self.plain_title(s, c) && self.is_blank(self.shown, m) == blank;
                    (0..self.width(self.shown)).any(same)
                };
                let named = || free().filter(|&c| !title(c).is_empty() && !self.is_blank(s, c));
                let wanted = letters(named().filter(|&c| have(c, true)));
                return if wanted.is_empty() { letters(named().filter(|&c| !have(c, false)).take(5)) } else { wanted };
            }
            Kind::GapFirst => first_gap().or_else(any),
            Kind::GapLast => first_gap().and_then(|a| (a..cols).take_while(|&c| gap(c)).last()).or_else(any),
            Kind::New => {
                let blank = free().filter(|&c| hit(c) > 0 && self.is_blank(s, c));
                blank.max_by_key(|&c| (hit(c), Reverse(c))).or(self.empty(i, s))
            }
            _ => {
                let fits = |c: usize| match f.kind {
                    Kind::Number => self.is_number(s, c),
                    Kind::Date => self.is_day(s, c),
                    _ => true,
                };
                let best = |ok: &dyn Fn(usize) -> bool| free().filter(|&c| hit(c) > 0 && ok(c)).max_by_key(|&c| (hit(c), Reverse(c)));
                let text = |c: &usize| !self.is_blank(s, *c) && !self.is_number(s, *c) && !self.is_day(s, *c);
                let count = |c: usize| (self.look(s, c).distinct, self.look(s, c).filled);
                // 이 열의 값을 고르는 항목
                let value = self.fields.iter().find(|g| g.kind == Kind::Value && g.of == Some(i));
                let open = || free().filter(|&c| !later(c));
                let rest = || match f.kind {
                    _ if f.optional => None,
                    Kind::Number | Kind::Any => {
                        let numbers = || open().filter(|&c| self.is_number(s, c) && !self.is_day(s, c) && !code(c));
                        let found = numbers().find(|&c| score(title(c), UNSUMMED) == 0).or(numbers().next());
                        found.or_else(|| open().filter(|_| f.kind == Kind::Any).find(|&c| !self.is_blank(s, c)))
                    }
                    Kind::Date => open().find(|&c| self.is_day(s, c)),
                    Kind::Group if value.is_some() => {
                        let words = value.map_or("", |g| g.words);
                        open().find(|&c| self.distinct(s, c).iter().any(|v| value_score(v, words) > 0))
                    }
                    Kind::Key | Kind::Twin => open().find(|&c| count(c).1 > 1 && count(c).0 == count(c).1),
                    Kind::Group => {
                        let repeats = open().filter(|c| text(c) && count(*c).0 < count(*c).1);
                        repeats.min_by_key(|&c| count(c).0).or_else(|| open().find(text))
                    }
                    _ => open().find(text),
                };
                let twin = (f.kind == Kind::Twin).then(|| self.same(self.fields[i - 1].of, &self.values[i - 1], f.of)).flatten();
                // 두 표를 잇는 열이면 양쪽에 같은 제목이 있는 것부터 본다.
                let pair = self.fields.get(i + 1).filter(|g| g.kind == Kind::Twin);
                let joins = |c: &usize| {
                    let both = pair.is_some_and(|g| self.same(f.of, &letter(*c), g.of).is_some());
                    both && !self.is_blank(s, *c) && !self.is_day(s, *c) && (hit(*c) > 0 || text(c))
                };
                let twin = twin.or_else(|| free().filter(joins).max_by_key(|&c| (hit(c), Reverse(c))).map(letter));
                // 제목은 맞는데 값이 다른 열(금액 열에 글자만 있는 등)은 마지막에 본다.
                let by_title = || best(&fits).or_else(|| best(&|c| self.is_blank(s, c))).or_else(rest).or_else(|| best(&|_| true));
                twin.and_then(|c| index(&c)).or_else(by_title)
            }
        };
        found.map(letter).unwrap_or_default()
    }
}

/// 고른 대로 블록에 적을 글자
impl Fit {
    /// 고른 값
    pub fn get(&self, i: usize) -> String {
        literal(&self.values[i])
    }

    /// 고른 열들
    pub fn cols(&self, i: usize) -> Vec<String> {
        parse_cols(&self.values[i]).unwrap_or_default().into_iter().map(num_to_col).collect()
    }

    /// 수식에 넣을 시트 이름(`'매출'!`)
    pub fn prefix(&self, i: usize) -> String {
        format!("'{}'!", self.get(i).replace('\'', "''"))
    }

    /// 열 제목이 있는 행
    pub fn top(&self, of: Option<usize>) -> usize {
        self.on(of).map_or(1, |s| self.views[s].head)
    }

    /// 표 전체: `*`. 1행 A열에서 시작하지 않으면 `B3:F`
    pub fn table(&self, of: Option<usize>) -> String {
        match self.on(of) {
            Some(s) if self.width(s) > 0 && (self.views[s].head > 1 || self.first(s) > 0 || self.views[s].only.is_some()) => {
                format!("{}{}:{}", letter(self.first(s)), self.views[s].head, self.after(of, 0))
            }
            _ => "*".into(),
        }
    }

    /// 제목 칸들: `A1:F1`
    pub fn titles(&self, of: Option<usize>) -> String {
        let first = letter(self.on(of).map_or(0, |s| self.first(s)));
        let top = self.top(of);
        format!("{first}{top}:{}{top}", self.after(of, 0))
    }

    /// `last`열까지의 데이터: `A2:F`. 그 사이에 다른 표가 있으면 이 표까지만이다.
    pub fn rows(&self, of: Option<usize>, last: &str) -> String {
        let wall = self.on(of).and_then(|s| self.views[s].wall());
        let last = if index(last) > wall && wall.is_some() { self.after(of, 0) } else { last.into() };
        format!("{}{}:{last}", letter(self.on(of).map_or(0, |s| self.first(s))), self.top(of) + 1)
    }

    /// 열 하나의 데이터: `D2:D`
    pub fn body(&self, of: Option<usize>, col: &str) -> String {
        format!("{col}{}:{col}", self.top(of) + 1)
    }

    /// 이어진 열끼리 묶은 데이터: `E2:F`
    pub fn bodies(&self, of: Option<usize>, cols: &[String]) -> Vec<String> {
        let mut nums: Vec<u32> = cols.iter().filter_map(|c| col_to_num(c)).collect();
        nums.sort();
        let one = |run: &[u32]| format!("{}{}:{}", num_to_col(run[0]), self.top(of) + 1, num_to_col(run[run.len() - 1]));
        nums.chunk_by(|a, b| a + 1 == *b).map(one).collect()
    }

    /// 데이터가 가장 많이 든 첫 열. 마지막 행을 찾을 때 쓴다.
    pub fn fullest(&self, of: Option<usize>) -> String {
        let best = self.on(of).and_then(|s| (0..self.width(s)).max_by_key(|&c| (self.look(s, c).filled, Reverse(c))));
        letter(best.unwrap_or(0))
    }

    /// 데이터와 결과 열 다음의 `n`번째 열. 0이면 마지막 열. 옆에 다른 표가 있으면 그 표를 피한다.
    pub fn after(&self, of: Option<usize>, n: usize) -> String {
        let new = self.fields.iter().zip(&self.values).filter(|(f, _)| f.kind == Kind::New && f.of == of);
        let new = new.filter_map(|(_, v)| index(v)).map(|c| c + 1);
        let Some(s) = self.on(of) else { return letter((new.max().unwrap_or(0) + n).max(1) - 1) };
        let (view, width) = (&self.views[s], self.width(s));
        let wall = view.wall().unwrap_or(usize::MAX);
        let end = new.clone().filter(|c| *c <= wall).max().unwrap_or(0).max(width);
        if n == 0 || view.wall().is_none() {
            return letter((end + n).max(1) - 1);
        }
        // 모든 표의 오른쪽에 둔 결과 열이 있으면 그 다음이다.
        let beyond = new.filter(|c| *c > wall).max().map(|c| c + n - 1);
        letter(beyond.unwrap_or_else(|| view.free(end - width + n)))
    }

    /// `i`번째 항목의 열을 `sep`로 나누면 나오는 조각의 수: 2~6
    pub fn pieces(&self, i: usize, sep: &str) -> usize {
        let at = self.on(self.fields[i].of).zip(index(&self.values[i]));
        let count = |(s, c)| self.cells(s, c).map(|t: &str| t.split(sep).filter(|p| !p.trim().is_empty()).count()).max().unwrap_or(0);
        at.map_or(2, count).clamp(2, 6)
    }

    /// 보고 있는 시트의 표 가운데에 있는 소계 줄: (이름이 적힌 열, `*소계`처럼 그 줄을 찾을 조건)들. 맨 아래의 합계 줄은 매크로가 실행할 때 뺀다.
    pub fn subtotals(&self) -> Vec<(String, String)> {
        let (mut names, mut last) = (vec![], vec![]);
        let rows = if self.shown < self.sheets.len() { &self.table_in(self.shown).rows[..] } else { &[] };
        for r in rows.iter().skip(self.views.get(self.shown).map_or(0, |v| v.head)).filter(|r| filled(r) > 0) {
            match total_at(r).map(|(c, w)| (letter(c), w)) {
                Some(n) if !names.contains(&n) && !last.contains(&n) => last.push(n),
                Some(_) => {}
                None => names.append(&mut last),
            }
        }
        names
    }

    /// `of` 시트의 `col`열에 COUNTIF나 MATCH가 있는 그대로 찾지 못하는 글자가 있는가?
    pub fn odd(&self, of: Option<usize>, col: &str) -> bool {
        self.on(of).zip(index(col)).is_some_and(|(s, c)| self.table_in(s).note(c).odd)
    }

    /// 보고 있는 시트의 다른 제목과 겹치지 않는 제목. 겹치면 뒤에 번호를 붙인다.
    pub fn new_title(&self, name: &str) -> String {
        let used = |n: &str| self.views.get(self.shown).is_some_and(|v| v.titles.contains(&plain(n)));
        let numbered = (2..).map(|k| format!("{name} {k}"));
        std::iter::once(name.to_string()).chain(numbered).find(|n| !used(n)).unwrap_or_default()
    }

    /// 날짜가 든 열인가?
    pub fn day(&self, i: usize) -> bool {
        self.on(self.fields[i].of).zip(index(&self.values[i])).is_some_and(|(s, c)| self.is_day(s, c))
    }

    /// `i`번째 항목에서 고른 열 가운데 든 값이 맞지 않는 열
    fn misfits(&self, i: usize) -> Vec<String> {
        let f = &self.fields[i];
        let Some(s) = self.on(f.of) else { return vec![] };
        let odd = |c: usize| match f.kind {
            Kind::Number | Kind::Numbers | Kind::Sums => !self.is_number(s, c),
            Kind::Date | Kind::Dates => !self.is_day(s, c),
            _ => false,
        };
        self.cols(i).into_iter().filter(|c| index(c).is_some_and(|c| !self.is_blank(s, c) && odd(c))).collect()
    }

    /// 만든 매크로를 검사할 때 견줄 파일
    pub fn book(&self) -> Book<'_> {
        Book { sheets: &self.sheets, shown: Some(self.shown) }
    }

    /// 고른 열의 값이 항목과 맞지 않아 보이거나, 제목이 다른 시트를 합치게 되면 알릴 말
    pub fn doubts(&self) -> Vec<String> {
        let mut list = vec![];
        for s in self.tables() {
            let others = &self.views[s].others;
            if !others.is_empty() {
                let run = |r: &[usize]| if r.len() > 1 { format!("{}:{}", letter(r[0]), letter(r[r.len() - 1])) } else { letter(r[0]) };
                let cols = others.chunk_by(|a, b| a + 1 == *b).map(run).collect::<Vec<_>>().join(", ");
                list.push(format!("'{}' 시트의 {cols}열은 옆에 있는 다른 표로 보고 뺐습니다.", self.sheets[s].name));
            }
        }
        for (i, f) in self.fields.iter().enumerate() {
            if f.kind == Kind::Except {
                let all = self.merging(i);
                let other: Vec<&str> = all.iter().filter(|s| !self.alike(all[0], **s)).map(|s| self.sheets[*s].name.as_str()).collect();
                if !other.is_empty() {
                    list.push(format!("'{}' 시트와 열 제목이 거의 다른 시트가 있습니다: {}. 열이 따로 놓이므로 함께 모을 시트가 맞는지 확인하세요.", self.sheets[all[0]].name, other.join(", ")));
                }
            }
            let what = if matches!(f.kind, Kind::Date | Kind::Dates) { "날짜" } else { "숫자" };
            list.extend(self.misfits(i).into_iter().map(|c| format!("{}에는 {what}가 아닌 값이 많습니다. 맞는 열인지 확인하세요.", self.column_name(f.of, &c))));
        }
        list
    }

    /// `col` 바로 다음 열. 값이 있거나 옆 표와 닿으면 다른 빈 열
    pub fn next_to(&self, of: Option<usize>, col: &str) -> String {
        let free = |s: usize, c: &usize| self.is_blank(s, *c) && ![*c, c + 1].iter().any(|c| self.views[s].others.contains(c));
        let next = index(col).map(|c| c + 1);
        next.filter(|c| self.on(of).is_none_or(|s| free(s, c))).map_or_else(|| self.after(of, 1), letter)
    }

    /// 제목이 `name`이고 아직 비어 있는 열
    pub fn blank(&self, of: Option<usize>, name: &str) -> Option<String> {
        let s = self.on(of)?;
        (0..self.width(s)).find(|&c| self.is_blank(s, c) && self.plain_title(s, c) == plain(name)).map(letter)
    }

    /// 제목이 찾는 말과 맞고 아직 비어 있는 열
    pub fn blank_named(&self, of: Option<usize>, words: &str) -> Option<String> {
        let s = self.on(of)?;
        let hit = |&c: &usize| score(self.title_at(s, c), words);
        (0..self.width(s)).filter(|c| self.is_blank(s, *c) && hit(c) > 0).max_by_key(|c| (hit(c), Reverse(*c))).map(letter)
    }

    fn title_in(&self, of: Option<usize>, col: &str) -> &str {
        self.on(of).zip(index(col)).map_or("", |(s, c)| self.title_at(s, c))
    }

    /// 열의 제목. 없으면 `C열`
    pub fn title(&self, of: Option<usize>, col: &str) -> String {
        match self.title_in(of, col) {
            "" => format!("{}열", col.trim()),
            t => literal(&t.replace('\n', " ")),
        }
    }

    pub fn has_title(&self, of: Option<usize>, col: &str) -> bool {
        !self.title_in(of, col).is_empty()
    }

    /// 이름을 지을 때 쓰는, `i`번째 항목에서 고른 열의 짧은 제목. 시트 이름에 못 쓰는 글자는 뺀다.
    pub fn short(&self, i: usize) -> String {
        let t = sheet_name(self.title_in(self.fields[i].of, &self.values[i])).replace(['{', '}'], "");
        if (1..=10).contains(&t.chars().count()) { t } else { format!("{}열", self.values[i]) }
    }

    /// 천 단위 쉼표가 어울리는 열인가?
    pub fn amount(&self, of: Option<usize>, col: &str) -> bool {
        self.on(of).zip(index(col)).is_some_and(|(s, c)| self.is_amount(s, c))
    }

    /// 숫자가 든 열인가?
    pub fn number(&self, of: Option<usize>, col: &str) -> bool {
        self.on(of).zip(index(col)).is_some_and(|(s, c)| self.is_number(s, c) && !self.is_day(s, c))
    }

    /// 제목이 찾는 말과 맞는가?
    pub fn named(&self, of: Option<usize>, col: &str, words: &str) -> bool {
        score(self.title_in(of, col), words) > 0
    }

    /// `of` 시트의 `col`열과 제목이 같은 `to` 시트의 열
    pub fn same(&self, of: Option<usize>, col: &str, to: Option<usize>) -> Option<String> {
        let (want, s) = (self.plain_title(self.on(of)?, index(col)?), self.on(to)?);
        (0..self.width(s)).find(|&c| !want.is_empty() && self.plain_title(s, c) == want).map(letter)
    }

    /// `i`번째 항목에서 뺀 것 말고 모든 시트를 제목에 맞춰 합친 표: (첫 시트의 제목 행, 마지막 열, 가장 많이 찬 열)
    pub fn merged(&self, i: usize) -> (usize, String, String) {
        let sheets = self.merging(i);
        let mut cols: Vec<(&str, usize)> = vec![];
        for &s in &sheets {
            let mut taken = HashSet::new();
            for c in self.first(s)..self.width(s) {
                let t = self.title_at(s, c);
                let k = (0..cols.len()).find(|k| cols[*k].0 == t && !taken.contains(k)).unwrap_or(cols.len());
                if k == cols.len() {
                    cols.push((t, 0));
                }
                taken.insert(k);
                cols[k].1 += self.look(s, c).filled;
            }
        }
        let fullest = (0..cols.len()).max_by_key(|&k| (cols[k].1, Reverse(k))).unwrap_or(0);
        (sheets.first().map_or(1, |&s| self.views[s].head), letter(cols.len().max(1) - 1), letter(fullest))
    }

    /// 열에 든 가장 늦은 해
    pub fn last_year(&self, i: usize) -> Option<String> {
        let (s, c) = (self.on(self.fields[i].of)?, index(&self.values[i])?);
        self.cells(s, c).filter_map(loose::date).map(|d| d.format("%Y").to_string()).max()
    }

    /// 고른 숫자 열과 날짜 열 가운데 글자로 저장된 값이 있는 것: (시트를 고르는 항목, 바꿀 것, 열)
    fn typed_columns(&self) -> Vec<(Option<usize>, TextOp, Vec<String>)> {
        let mut list: Vec<(Option<usize>, TextOp, Vec<String>)> = vec![];
        for (i, f) in self.fields.iter().enumerate() {
            let ops: &[TextOp] = match f.kind {
                Kind::Number | Kind::Amounts | Kind::Sums => &[TextOp::ToNumber],
                // 비워 둘 수 있으면 템플릿이 스스로 바꾼다.
                Kind::Numbers if !f.optional => &[TextOp::ToNumber],
                Kind::Date => &[TextOp::ToDate],
                Kind::Any => &[TextOp::ToNumber, TextOp::ToDate],
                _ => continue,
            };
            let Some(s) = self.on(f.of) else { continue };
            for (c, &op) in self.cols(i).iter().flat_map(|c| ops.iter().map(move |op| (c, op))) {
                // 무엇이든 되는 열은 든 값에 맞는 것으로만 바꾼다. 20260105 같은 숫자를 날짜로 바꾸면 안 된다.
                let suits = |c| f.kind != Kind::Any || self.is_day(s, c) == (op == TextOp::ToDate);
                if !index(c).is_some_and(|c| suits(c) && self.is_typed(s, c, op)) {
                    continue;
                }
                match list.iter_mut().find(|(of, o, _)| *of == f.of && *o == op) {
                    Some((_, _, cols)) if cols.contains(c) => {}
                    Some((_, _, cols)) => cols.push(c.clone()),
                    None => list.push((f.of, op, vec![c.clone()])),
                }
            }
        }
        list
    }

    /// 글자로 저장된 숫자와 날짜를 먼저 바꾸는 블록들. 그대로 두면 합계가 0이 되거나 정렬이 어긋난다.
    pub fn conversions(&self) -> Vec<Action> {
        let one = |(of, op, cols): (Option<usize>, TextOp, Vec<String>)| {
            let on = move |r: String| of.map_or_else(|| Target::cur(&r), |o| Target::on(&self.get(o), &r));
            self.bodies(of, &cols).into_iter().map(move |r| Action::TextTransform { target: on(r), op })
        };
        self.typed_columns().into_iter().flat_map(one).collect()
    }

    /// `conversions`가 바꾸는 열: `일자(A열) → 날짜`
    pub fn converted(&self) -> Vec<String> {
        let to = |op| if op == TextOp::ToDate { "날짜" } else { "숫자" };
        let all = self.typed_columns();
        all.iter().flat_map(|(of, op, cols)| cols.iter().map(|c| format!("{} → {}", self.column_name(*of, c), to(*op)))).collect()
    }

    /// 시트 가운데 `i`번째 항목의 열에 든 값과 이름이 같은 것을 뺀 나머지
    pub fn other_than_values(&self, i: usize) -> Vec<String> {
        let at = self.on(self.fields[i].of).zip(index(&self.values[i]));
        let made: Vec<String> = at.map(|(s, c)| self.distinct(s, c).iter().map(|v| plain(v)).collect()).unwrap_or_default();
        self.sheets.iter().filter(|s| !made.contains(&plain(&s.name))).map(|s| literal(&s.name)).collect()
    }

    /// 시트의 제목들: (열, 제목, 숫자가 든 열인가)
    pub fn headers(&self, of: usize) -> Vec<(String, String, bool)> {
        let Some(s) = self.on(Some(of)) else { return vec![] };
        let one = |c: usize| (letter(c), self.title_at(s, c).to_string(), self.is_number(s, c));
        (0..self.width(s)).map(one).filter(|(_, t, _)| !t.is_empty()).collect()
    }

    /// 양식에서 `label` 글자가 적힌 칸을 찾아 값을 적을 칸을 돌려준다: 오른쪽, 오른쪽도 이름표면 아래
    pub fn beside(&self, form: usize, label: &str, labels: &[String]) -> Option<String> {
        let (rows, want) = (&self.sheets[self.on(Some(form))?].rows, plain(label));
        let at = |r: usize, c: usize| rows.get(r).and_then(|x| x.get(c)).map_or(String::new(), |t| plain(t));
        let mut all = (0..rows.len()).flat_map(|r| (0..rows[r].len()).map(move |c| (r, c)));
        let (r, c) = all.find(|&(r, c)| !want.is_empty() && at(r, c) == want)?;
        let next_is_label = labels.iter().any(|l| !l.is_empty() && at(r, c + 1) == plain(l));
        let (r, c) = if next_is_label { (r + 1, c) } else { (r, c + 1) };
        Some(cell_name(c as u32 + 1, r as u32 + 1))
    }

    /// 양식 맨 위의 큰 제목: (셀, 글자). 한 줄에 혼자 있어야 한다.
    pub fn heading(&self, form: usize) -> Option<(String, String)> {
        let rows = &self.sheets[self.on(Some(form))?].rows;
        let r = rows.iter().position(|r| filled(r) > 0).filter(|&r| filled(&rows[r]) == 1)?;
        let c = rows[r].iter().position(|t| !t.trim().is_empty())?;
        Some((cell_name(c as u32 + 1, r as u32 + 1), literal(rows[r][c].trim())))
    }

    /// 양식의 표에 남아 있는 내용: 열 제목 아래부터 빈 줄이나 합계 앞까지. 그 아래가 비어 있으면 16줄까지 넉넉히 잡는다.
    pub fn leftover(&self, form: usize) -> Option<String> {
        let s = self.on(Some(form))?;
        let (rows, head) = (&self.table_in(s).rows, self.views[s].head);
        let used = |r: &&Vec<String>| filled(r) > 0 && total_at(r).is_none();
        let n = rows.iter().skip(head).take_while(used).count();
        if n == 0 || filled(rows.get(head - 1)?) < 2 {
            return None;
        }
        let more = rows.iter().skip(head + n).any(|r| filled(r) > 0) || self.table_in(s).total_rows > rows.len();
        let last = if more { head + n } else { head + n.max(16) };
        Some(format!("{}{}:{}{last}", letter(self.first(s)), head + 1, letter(self.width(s) - 1)))
    }

    /// `품목(C열)`
    fn column_name(&self, of: Option<usize>, col: &str) -> String {
        match self.title_in(of, col) {
            "" => format!("{col}열"),
            t => format!("{}({col}열)", t.replace('\n', " ")),
        }
    }

    /// 설명에 적을 이름: `품목(C열)`, `'매출'`
    fn name(&self, i: usize) -> String {
        let f = &self.fields[i];
        if matches!(f.kind, Kind::Choice | Kind::Count) {
            return self.values[i].clone();
        }
        if f.kind == Kind::Text && self.values[i].is_empty() {
            return "빈칸".into();
        }
        if !f.is_column() {
            let names = if f.is_many() { self.picked(i) } else { vec![self.values[i].clone()] };
            return if names.is_empty() { "(없음)".into() } else { names.iter().map(|n| format!("'{n}'")).collect::<Vec<_>>().join(", ") };
        }
        let all: Vec<String> = self.cols(i).iter().map(|c| self.column_name(f.of, c)).collect();
        if all.is_empty() { "(고르지 않음)".into() } else { all.join(", ") }
    }

    /// `{0}`을 첫 항목의 이름으로 바꾼 설명
    pub fn describe(&self, text: &str) -> String {
        (0..self.fields.len()).fold(text.to_string(), |t, i| t.replace(&format!("{{{i}}}"), &self.name(i)))
    }
}

#[cfg(test)]
mod tests {
    use super::*;

    fn sheet(name: &str, rows: &[&[&str]]) -> SheetPreview {
        let rows: Vec<Vec<String>> = rows.iter().map(|r| r.iter().map(|t| t.to_string()).collect()).collect();
        let total_cols = rows.iter().map(Vec::len).max().unwrap_or(0);
        SheetPreview { name: name.into(), total_rows: rows.len(), total_cols, rows, ..Default::default() }
    }

    const FIELDS: &[Field] = &[
        Field::new("시트", Kind::Sheet, "매출, 판매"),
        Field::new("묶을 열", Kind::Group, "품목, 지점").of(0),
        Field::new("더할 열", Kind::Number, "수량, 금액").of(0),
        Field::new("날짜", Kind::Date, "날짜").of(0),
        Field::new("값", Kind::Value, "서울, 가").of(1),
        Field::new("결과", Kind::New, "비고").of(0),
    ];

    #[test]
    fn guesses_by_title_then_by_values() {
        let sales = sheet(
            "2026 판매 내역",
            &[
                &["주문일", "코드", "금액구분", "금액(원)", "지점 명", "비고"],
                &["2026-01-05", "001", "현금", "1,200", "서울", ""],
                &["2026-01-06", "002", "카드", "300", "부산", ""],
                &["2026-01-07", "003", "카드", "50", "서울", ""],
            ],
        );
        let plain_sheet = sheet(
            "Sheet2",
            &[
                &["a", "b", "c", "d"],
                &["9", "가", "x1", "2026-02-01 09:30"],
                &["8", "나", "x2", "2026-02-02 10:00"],
                &["7", "가", "x3", "2026-02-03 11:00"],
            ],
        );
        let mut f = Fit::new(FIELDS, vec![sheet("안내", &[&["설명"]]), plain_sheet, sales], Some(0));
        assert_eq!(f.values, ["2026 판매 내역", "E", "D", "A", "서울", "F"], "제목이 맞아도 글자가 든 열은 더하지 않는다");
        assert_eq!((f.title(Some(0), "E").as_str(), f.after(Some(0), 0).as_str(), f.after(Some(0), 1).as_str()), ("지점 명", "F", "G"));
        assert_eq!(f.describe("{0}의 {1}별 {2} 합계"), "'2026 판매 내역'의 지점 명(E열)별 금액(원)(D열) 합계");
        // 시트를 바꾸면 딸린 항목을 다시 짐작한다. 제목으로 모르면 값을 본다.
        f.set(0, "Sheet2".into());
        assert_eq!(f.values, ["Sheet2", "B", "A", "D", "가", "E"]);
        assert_eq!(f.last_year(3).as_deref(), Some("2026"));
        assert!(f.missing().is_empty());
        // 없는 시트에서는 짐작하지 않는다.
        f.set(0, "없음".into());
        assert_eq!(f.values[1..], ["", "", "", "", ""]);
        assert_eq!(f.missing().len(), 5);
    }

    #[test]
    fn finds_the_title_row() {
        let rows: &[&[&str]] = &[
            &["", "2026년 매출 현황", "", ""],
            &[],
            &["", "날짜", "지점", "금액"],
            &["", "2026-01-01", "서울", "1000"],
            &["", "2026-01-02", "부산", "2000"],
        ];
        const F: &[Field] = &[Field::new("열", Kind::Group, "지점"), Field::new("금액", Kind::Amounts, "")];
        let mut f = Fit::new(F, vec![sheet("가", rows)], Some(0));
        assert_eq!((f.top(None), f.value(0), f.value(1)), (3, "C", "D"));
        assert_eq!((f.table(None), f.titles(None), f.rows(None, "D")), ("B3:D".into(), "B3:D3".into(), "B4:D".into()));
        assert_eq!(f.bodies(None, &f.cols(1)), ["D4:D"]);
        // 잘못 짐작했으면 고칠 수 있다.
        f.set_head(0, 4);
        assert_eq!((f.title(None, "C").as_str(), f.table(None).as_str()), ("서울", "B4:D"));

        let head = |rows: &[&[&str]]| guess_head(&sheet("", rows));
        assert_eq!(head(&[]), 1);
        assert_eq!(head(&[&["이름"], &["김하늘"]]), 1, "열이 하나인 표");
        assert_eq!(head(&[&["회원 명단"], &["이름", "전화"], &["김하늘", "010"]]), 2);
        assert_eq!(head(&[&["날짜", "품목", "", "금액"], &["1", "2", "3", "4"]]), 1, "제목이 빠진 열이 있어도 된다");
        assert_eq!(head(&[&["작성자", "김하늘"], &["가", "나", "다", "라"], &["1", "2", "3", "4"]]), 2);
    }

    #[test]
    fn finds_cells_in_a_form() {
        const F: &[Field] = &[Field::new("양식", Kind::Sheet, "양식")];
        let form = |rows| Fit::new(F, vec![sheet("양식", rows)], Some(0));
        let f = form(&[&["명세서"], &["이 름 :", "", "부서", ""], &["사번", "직급"], &["", ""]]);
        let labels: Vec<String> = ["이름", "부서", "사번", "직급"].map(String::from).into();
        let at = |l: &str| f.beside(0, l, &labels);
        assert_eq!(at("이름").as_deref(), Some("B2"));
        assert_eq!(at("부서").as_deref(), Some("D2"));
        assert_eq!(at("사번").as_deref(), Some("A4"), "오른쪽도 이름표면 아래 칸");
        assert_eq!(at("없음"), None);
        assert_eq!(f.heading(0), Some(("A1".into(), "명세서".into())));

        let table: [&[&str]; 4] = [&["업무 보고서"], &["날짜", "업무", "비고"], &["1일", "회의", ""], &["2일", "출장", ""]];
        assert_eq!(form(&table).leftover(0).as_deref(), Some("A3:C18"), "아래가 비어 있으면 넉넉히");
        let with_total: Vec<&[&str]> = table.into_iter().chain([&["합계", "", "2"] as &[&str]]).collect();
        assert_eq!(form(&with_total).leftover(0).as_deref(), Some("A3:C4"), "합계는 남긴다");
        assert_eq!(form(&table[..2]).leftover(0), None);
    }

    #[test]
    fn merges_only_sheets_that_look_alike() {
        const F: &[Field] = &[Field::new("뺄 시트", Kind::Except, "통합, 합계").optional()];
        let month = |name: &str| sheet(name, &[&["2026년"], &["날짜", "담당", "매출"], &["1", "", "5"], &["2", "가", "6"]]);
        let wide = sheet("3월", &[&["", "담당", "날짜", "비고", "매출"], &["", "나", "3", "", "7"]]);
        let guide = sheet("안내, 설명", &[&["읽어 주세요"], &["…"]]);
        let sheets = vec![guide.clone(), month("1월"), sheet("빈 시트", &[]), month("2월"), wide, month("월 합계"), month("통합")];
        let mut f = Fit::new(F, sheets, Some(0));
        assert_eq!((f.value(0), f.doubts()), ("\"안내, 설명\", 월 합계", vec![]));
        assert_eq!(f.merged(0), (2, "D".into(), "A".into()), "첫 시트의 제목 행, 제목 넷, 빈칸이 가장 적은 날짜 열");
        assert_eq!((f.tables(), f.choices(0).iter().any(|(v, _)| v == "통합")), (vec![1], false));
        f.set(0, f.toggled(0, "1월"));
        assert_eq!((f.picked(0), f.merged(0).0), (vec!["안내, 설명".to_string(), "1월".into(), "월 합계".into()], 2));
        f.set(0, f.toggled(0, "안내, 설명"));
        assert_eq!(f.value(0), "1월, 월 합계");
        assert_eq!((f.accept(0, "2월,\"안내, 설명\"").as_deref(), f.accept(0, "4월")), (Some("2월, \"안내, 설명\""), None));
        // 비슷한 시트가 없으면 아무것도 빼지 않고 알린다.
        let f = Fit::new(F, vec![month("1월"), guide], Some(0));
        let doubts = f.doubts();
        assert!(f.value(0).is_empty() && doubts.len() == 1 && doubts[0].starts_with("'1월' 시트와 열 제목이 거의 다른 시트가 있습니다: 안내, 설명."), "{doubts:?}");
    }

    #[test]
    fn leaves_out_total_rows() {
        let at = |r: &[&str]| total_at(&r.iter().map(|t| t.to_string()).collect::<Vec<_>>());
        for (r, want) in [
            (&["", "합 계:", ""] as &[&str], (1, "*합 계:")),
            (&["총계"], (0, "*총계")),
            (&["Grand Total", "3"], (0, "*Total")),
            (&["전체 평균", ""], (0, "*평균")),
            (&["", "", "계", "1,200"], (2, "계")),
            (&["서울", "", "합계", "", "100"], (2, "합계")),
            (&["2026", "7", "합계", "100"], (2, "합계")),
            (&["7월 합계", "3"], (0, "*합계")),
            (&["합계 (원)", "3"], (0, "*합계 (원)")),
            (&["서울\n소  계", "3"], (0, "*소  계")),
            (&["합계금액", "3"], (0, "*합계금액")),
            (&["수입  계", "3"], (0, "* 계")),
            (&["부산 요약", "3"], (0, "* 요약")),
            (&["수입 계 (원)", "", "1,200"], (0, "* 계 (원)")),
            (&["부산소계", "3"], (0, "*소계")),
        ] {
            assert_eq!(at(r), Some((want.0, want.1.to_string())), "{r:?}");
        }
        for r in [&["", ""] as &[&str], &["지점", "수량", "합계"], &["영업", "평균", "3"], &["가", "소계 제외"], &["회 계", "3"], &["통계", "3"], &["총계정원장", "3"], &["합계표", "3"], &["가", "7월 합계", "3"], &["(합계)", "3"], &["산소계 (액상)", "3"], &["회의 요약", "김하늘", "3"], &["수입 계"], &["노트북", "2", "6", "", "합계", "500"], &["홍길동", "100", "", "합계", "500"]] {
            assert_eq!(at(r), None, "{r:?}");
        }

        const F: &[Field] = &[
            Field::new("묶을 열", Kind::Group, "지점"),
            Field::new("더할 열", Kind::Sums, ""),
            Field::new("같은 열", Kind::Same, "번호"),
            Field::new("빈칸이 있는 열", Kind::GapFirst, ""),
        ];
        let rows: &[&[&str]] = &[
            &["지점", "번호", "단가", "수량", "메모"],
            &["서울", "101", "10", "3", "가"],
            &["서울", "102", "10", "4", "나"],
            &["부산", "103", "20", "5", "다"],
            &[],
            &["합계", "", "", "12", ""],
        ];
        let f = Fit::new(F, vec![sheet("가", rows)], Some(0));
        assert_eq!(f.values, ["A", "D", "B", "A"], "단가와 번호는 더하지 않고, 합계 줄의 빈칸(B열)은 빈칸으로 보지 않는다");
        assert_eq!(f.subtotals(), vec![]);
        let mut more = rows.to_vec();
        more.insert(3, &["소계", "", "", "7", ""]);
        let f = Fit::new(F, vec![sheet("가", &more)], Some(0));
        assert_eq!(f.subtotals(), [("A".to_string(), "*소계".to_string())]);
    }

    #[test]
    fn compares_ranges_with_the_table() {
        let rows: &[&[&str]] = &[
            &["7월 합계", "", "", "", ""],
            &["지점", "수량", "", "이름", "점수"],
            &["서울", "3", "", "가", "5"],
            &["서울  소계", "3", "", "나", "7"],
            &["부산", "4", "", "다", "8"],
            &[],
            &["합계", "7", "", "라", "9"],
            &["", "", "", "마", "1"],
        ];
        let look = |rows: &[&[&str]], range: &str| compare(&sheet("가", rows), range);
        let middle = |range: &str| look(rows, range).and_then(|c| c.middle);
        for range in ["*", "A2:B", "B3:B", "A2:B7", "B3:B5"] {
            assert_eq!(middle(range), Some((4, "서울 소계".into())), "{range}: 제목과 맨 아래의 합계는 아니다");
        }
        assert_eq!(middle("B5:B"), Some((7, "합계".into())), "옆 표가 더 길면 매크로도 합계를 데이터로 센다");
        for range in ["D2:E", "A2:B3"] {
            assert_eq!(middle(range), None, "{range}: 빈 열 건너 옆 표의 합계 줄");
        }
        for range in ["B7", "A{행}:B", "A1:A1", "A9:B", ""] {
            assert_eq!(look(rows, range), None, "{range}");
        }

        // 끝 행까지 적으면 맨 아래의 합계도 데이터가 된다.
        let one: &[&[&str]] = &[&["지점", "수량"], &["서울", "3"], &["부산", "4"], &[], &["합계", "7"]];
        let fixed = |rows: &[&[&str]], range: &str| {
            let c = look(rows, range).unwrap();
            (c.bottom.as_ref().map(|b| b.0), c.short, c.better(false, false))
        };
        assert_eq!(fixed(one, "A1:B5"), (Some(5), false, "A1:B".into()));
        assert_eq!(fixed(one, "B2:B9"), (Some(5), false, "B2:B".into()));
        assert_eq!(fixed(one, "A1:B"), (None, false, "A1:B".into()));
        assert_eq!(fixed(one, "A1:B2"), (None, true, "A1:B".into()), "아래의 데이터가 빠진다");
        assert_eq!(fixed(one, "A3:B4"), (None, false, "A3:B".into()));
        assert_eq!(look(one, "A2:B2"), None);
        // 아래에 다른 표가 이어지면 끝 행을 적어야 한다.
        let two = [one, &[&[], &["담당", "수량"], &["김하늘", "2"]]].concat();
        assert_eq!(fixed(&two, "A1:B5"), (Some(5), false, "A1:B3".into()));
        assert_eq!(fixed(&two, "A1:B2"), (None, true, "A1:B3".into()));
        // 표 전체를 고르면 끝 행을 뺀 범위를 권한다.
        for (range, want) in [("A1:B5", Some("A1:B")), ("A1:B3", Some("A1:B")), ("B2:B4", Some("B2:B")), ("A1:B2", None), ("A3:B5", None), ("B3", None), ("A1:B", None)] {
            assert_eq!(to_the_end(&sheet("가", one), range).as_deref(), want, "{range}");
        }
    }

    #[test]
    fn finds_ranges_that_miss_titles_or_columns() {
        let rows: &[&[&str]] = &[
            &["주문 내역"],
            &[],
            &["", "이름", "금액", "메모", "", "합계"],
            &["", "가", "10", "ㄱ", "", "30"],
            &["", "나", "20", "ㄴ", "", ""],
        ];
        let mut s = sheet("가", rows);
        let look = |s: &SheetPreview, range: &str| {
            let c = compare(s, range).unwrap();
            ([c.above, c.titled, c.below, c.narrow], c.better(true, true))
        };
        let (all, no) = ("B3:D".to_string(), false);
        assert_eq!(look(&s, "*"), ([true, no, no, no], all.clone()), "빈 열 건너의 합계는 표가 아니다");
        assert_eq!(look(&s, "B3:D"), ([no, true, no, no], all.clone()));
        assert_eq!(look(&s, "B4:C5"), ([no, no, true, true], all.clone()));
        assert_eq!(look(&s, "C1:D"), ([true, no, no, true], all));
        assert_eq!(compare(&s, "B4:C").unwrap().better(false, false), "B4:C");
        // 제목 행에 숫자가 있으면 데이터일 수도 있어 말하지 않는다. 사용자가 정한 제목 행은 그대로 믿는다.
        s.rows[2][2] = "2026".into();
        assert_eq!((look(&s, "B4:D").0, title_row(&s)), ([no; 4], None));
        s.head = 3;
        assert_eq!((look(&s, "B4:D").0, title_row(&s)), ([no, no, true, no], Some(3)));
        assert_eq!(title_row(&sheet("가", &[&["이름", "금액"]])), None, "데이터가 없다");
    }

    #[test]
    fn removes_duplicates_carefully() {
        const F: &[Field] = &[Field::new("열", Kind::Same, "이메일, 전화")];
        let guess = |rows: &[&[&str]]| Fit::new(F, vec![sheet("가", rows)], Some(0)).value(0).to_string();
        assert_eq!(guess(&[&["이름", "이메일"], &["가", "a@"], &["나", "b@"], &["가", "a@"]]), "B");
        assert_eq!(guess(&[&["이름", "이메일"], &["가", "a@"], &["나", "a@"], &["다", "a@"]]), "A, B", "같은 값이 되풀이되는 열로는 지우지 않는다");
        assert_eq!(guess(&[&["", "주문일", "담당"], &["", "1", "가"], &["", "2", "가"]]), "B, C");
    }

    #[test]
    fn picks_the_right_sheets() {
        const F: &[Field] = &[
            Field::new("찾을 표", Kind::OtherSheet, "상품, 단가"),
            Field::new("내 코드", Kind::Key, "품번"),
            Field::new("찾을 코드", Kind::Twin, "품번").of(0),
        ];
        let goods = sheet("단가표", &[&["품번", "단가"], &["1", "10"], &["2", "20"]]);
        let orders = sheet("주문", &[&["날짜", "품번"], &["2026-01-01", "1"], &["2026-01-02", "2"]]);
        let guide = sheet("안내", &[&["설명"]]);
        // 찾을 표나 안내를 보고 있어도 주문 시트에서 작업한다.
        for shown in 0..3 {
            let f = Fit::new(F, vec![goods.clone(), guide.clone(), orders.clone()], Some(shown));
            assert_eq!((f.shown(), f.values.join(" ").as_str()), (2, "단가표 B A"), "{shown:?}");
        }
        let mut f = Fit::new(F, vec![goods.clone(), guide.clone(), orders.clone()], Some(0));
        f.show(0);
        assert_eq!(f.value(0), "주문", "보고 있는 시트와 겹치지 않는다");
        assert_eq!(Fit::new(F, vec![goods.clone()], Some(0)).missing(), ["찾을 표", "찾을 코드"]);

        // 두 시트를 견줄 때 다른 쪽이 고른 시트를 고르면 서로 바꾼다.
        const TWO: &[Field] = &[
            Field::new("이번", Kind::Sheet, "이번"),
            Field::new("지난", Kind::OtherSheet, "지난"),
            Field::new("열", Kind::Key, "").of(1),
        ];
        let mut f = Fit::new(TWO, vec![goods, orders], Some(0));
        assert_eq!(f.values[..2], ["단가표", "주문"]);
        f.set(0, "주문".into());
        assert_eq!((f.value(0), f.value(1), f.title(Some(1), f.value(2)).as_str()), ("주문", "단가표", "품번"));
    }

    #[test]
    fn works_on_the_sheet_the_user_is_looking_at() {
        const F: &[Field] = &[
            Field::new("원본", Kind::Sheet, "매출, 내역"),
            Field::new("날짜", Kind::Date, "날짜, ~일").of(0),
            Field::new("양식", Kind::OtherSheet, "양식"),
        ];
        let sales = |name| sheet(name, &[&["주문일", "금액"], &["2026-01-01", "10"], &["2026-01-02", "20"]]);
        let sheets = vec![sales("1월 매출"), sales("2월"), sales("신청 양식"), sheet("거래처 내역", &[&["상호", "이메일"], &["가", "a@b"], &["나", "c@d"]])];
        let fit = |shown| Fit::new(F, sheets.clone(), shown).values[..2].join(" ");
        assert_eq!(fit(Some(1)), "2월 A", "이름이 더 맞는 시트가 있어도 보고 있는 시트에서 한다");
        assert_eq!(fit(Some(2)), "1월 매출 A", "다른 항목이 찾는 시트는 원본이 아니다");
        assert_eq!(fit(Some(3)), "1월 매출 A", "이메일은 날짜가 아니다");
        assert_eq!(fit(None), "1월 매출 A");
    }

    /// 빈 열을 두고 나란히 놓인 표: A:D에 데이터 4행과 합계, F:G에 데이터 `n`행
    fn two_tables(n: usize) -> SheetPreview {
        let main: &[&[&str]] = &[&["지점", "품목", "수량", "단가"], &["서울", "가", "3", "10"], &["부산", "나", "4", "20"], &["서울", "다", "5", "30"], &["대전", "라", "6", "40"], &["합계", "", "18", ""]];
        let side = |r: usize| if r == 0 { ["담당".to_string(), "목표".into()] } else if r <= n { [format!("이름{r}"), format!("{r}0")] } else { ["".into(), "".into()] };
        let mut s = sheet("주문", main);
        s.rows.resize(s.rows.len().max(n + 1), vec![String::new(); 4]);
        for (r, row) in s.rows.iter_mut().enumerate() {
            row.push(String::new());
            row.extend(side(r));
        }
        (s.total_rows, s.total_cols) = (s.rows.len(), 7);
        s
    }

    #[test]
    fn tells_tables_side_by_side_apart() {
        let ranges = |s: &SheetPreview| areas(s).into_iter().map(|a| a.range).collect::<Vec<_>>();
        for (n, want) in [(9, &["A1:D", "F1:G"][..]), (1, &["A1:D", "F1:G"]), (4, &["*"]), (3, &["*"]), (5, &["*"]), (6, &["*"]), (7, &["A1:D", "F1:G"])] {
            assert_eq!(ranges(&two_tables(n)), want, "옆 표의 데이터 {n}행: 길이가 비슷하면 빈 열로 나눠 꾸민 한 표로 본다");
        }
        // 한 열짜리 메모와, 절반도 채우지 않은 열들은 표가 아니다.
        let mut memo = two_tables(9);
        memo.rows.iter_mut().for_each(|r| r.truncate(6));
        let mut sparse = two_tables(0);
        sparse.rows[4][5] = "확인".into();
        assert_eq!([ranges(&memo), ranges(&sparse)], [vec!["*"], vec!["*"]]);
        // 고른 열이 든 표를 따르고, 빈 열이면 왼쪽의 표를 따른다. 여러 표에 걸친 범위는 한 표다.
        let s = two_tables(9);
        for (range, want) in [("A1:D", "A1:D6"), ("C2:C", "A2:D6"), ("E2:E", "A2:D6"), ("G2:G", "F2:G10"), ("K1:K", "F1:G10"), ("*", "A1:G10"), ("D1:F", "A1:G10")] {
            assert_eq!(table_range(&s, range).unwrap().0, want, "{range}");
        }
        assert_eq!((table_range(&s, "C2:C").unwrap().1, table_range(&s, "*").unwrap().1), (5, 10), "합계 줄은 제 표의 맨 아래에 있을 때만 뺀다");
        // Ctrl+T로 만든 표는 길이가 같아도 빈 열을 건너 이어지지 않는다.
        let mut listed = two_tables(4);
        listed.lists = vec![parse_range("A1:D6").unwrap()];
        assert_eq!(ranges(&listed), ["A1:D", "F1:G"]);
        // 화면에 담지 못한 행까지 본다.
        let mut long = two_tables(6);
        for c in [5, 6] {
            (0..300).for_each(|r| long.see(MAX_ROWS + r, c, "1", false));
        }
        long.total_rows = MAX_ROWS + 300;
        assert_eq!(ranges(&long), ["A1:D", "F1:G"]);
    }

    #[test]
    fn works_on_one_of_the_tables() {
        const F: &[Field] = &[Field::new("묶을 열", Kind::Group, "지점, 담당"), Field::new("더할 열", Kind::Number, "수량, 목표"), Field::new("결과", Kind::New, "비고")];
        let mut f = Fit::new(F, vec![two_tables(9)], Some(0));
        let look = |f: &Fit| (f.values.join(" "), f.table(None), f.rows(None, &f.after(None, 0)), f.after(None, 1));
        let main = ("A C I".to_string(), "A1:D".to_string(), "A2:D".to_string(), "J".to_string());
        assert_eq!(look(&f), main, "새 열은 옆 표와 붙지 않게 모든 표의 오른쪽에 둔다");
        assert_eq!(f.doubts(), ["'주문' 시트의 F:G열은 옆에 있는 다른 표로 보고 뺐습니다."]);
        assert_eq!(f.choices(1).iter().map(|c| c.0.as_str()).collect::<Vec<_>>(), ["A", "B", "C", "D"]);
        let (list, now) = f.areas(0);
        assert_eq!((list, now), (vec![(0, "A~D열: 지점, 품목, 수량, 단가".to_string()), (5, "F~G열: 담당, 목표".into())], 0));
        f.go_near(0, 4);
        assert_eq!(look(&f), main, "빈 열은 표를 바꾸지 않는다");
        f.go_near(0, 6);
        let side = ("F G H".to_string(), "F1:H".to_string(), "F2:H".to_string(), "I".to_string());
        assert_eq!((look(&f), f.areas(0).1), (side, 1));
        f.set_near(0, 0);
        assert_eq!(look(&f), main);
        // 고르지 않으면 제목이 항목에 맞는 표를 쓰고, 고른 표는 바꾸지 않는다.
        const T: &[Field] = &[Field::new("이름 열", Kind::Group, "담당"), Field::new("목표 열", Kind::Number, "목표")];
        for shown in [None, Some(0)] {
            assert_eq!(Fit::new(T, vec![two_tables(9)], shown).values.join(" "), "F G");
        }
        let picked = SheetPreview { near: Some(1), ..two_tables(9) };
        assert_eq!(Fit::new(T, vec![picked], Some(0)).values.join(" "), "A C");
        // 오른쪽의 월별 집계는 칸이 많아도 짧다.
        let mut months = two_tables(0);
        for (r, row) in months.rows.iter_mut().enumerate() {
            row.truncate(5);
            row.extend((0..9).map(|c| if r < 3 { format!("{}", r * 10 + c) } else { String::new() }));
        }
        assert_eq!(area(&months, None).unwrap().range, "A1:D");
        // 사이가 넓으면 바로 옆에 적어도 붙지 않는다.
        let mut wide = two_tables(9);
        wide.rows.iter_mut().for_each(|r| r.insert(4, String::new()));
        wide.total_cols = 8;
        let f = Fit::new(F, vec![wide], Some(0));
        assert_eq!((f.value(2), f.after(None, 1)), ("E", "J".to_string()));
        // 시트를 합칠 때는 모든 열을 모은다.
        const M: &[Field] = &[Field::new("뺄 시트", Kind::Except, "통합").optional()];
        let f = Fit::new(M, vec![two_tables(9)], Some(0));
        assert_eq!((f.merged(0).1.as_str(), f.areas(0).0.len(), f.doubts().len()), ("G", 0, 0));
    }

    #[test]
    fn matches_words_in_titles() {
        let hit = |name: &str, words: &str| !hits(name, words).is_empty();
        for (name, words) in [("주문일", "~일"), ("입고 예정일 (변경)", "~일"), ("할인율(%)", "~율"), ("새 명단", "새"), ("2월거래", "~거래"), ("ID", "id"), ("주문 일자", "일자")] {
            assert!(hit(name, words), "{name}");
        }
        for (name, words) in [("이메일", "~일"), ("첨부파일", "~일"), ("일련번호", "~일"), ("주문일", "일"), ("거래처", "~거래"), ("계좌", "계"), ("성별", "성"), ("Paid", "id")] {
            assert!(!hit(name, words), "{name}");
        }
    }

    #[test]
    fn fetches_only_what_is_missing() {
        const F: &[Field] =
            &[Field::new("표", Kind::OtherSheet, "상품"), Field::new("코드", Kind::Key, "코드").of(0), Field::new("찾을 열", Kind::Fetch, "").of(0)];
        let goods = sheet("상품", &[&["코드", "이름", "단가", "규격"], &["1", "가", "10", "S"], &["2", "나", "20", "M"]]);
        let fetch = |mine: &[&[&str]]| Fit::new(F, vec![sheet("주문", mine), goods.clone()], Some(0)).value(2).to_string();
        assert_eq!(fetch(&[&["코드", "수량"], &["1", "5"]]), "B, C, D");
        assert_eq!(fetch(&[&["코드", "수량", "단가"], &["1", "5", ""]]), "C", "제목만 있는 빈 열을 채운다");
        assert_eq!(fetch(&[&["코드", "이름"], &["1", "가"]]), "C, D", "이미 있는 것은 가져오지 않는다");
    }
}
