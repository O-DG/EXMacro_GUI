//! 엑셀 수식을 낱말로 나눠, 틀린 곳을 찾고 파일이나 코드에 적을 모양으로 고친다.

use crate::{addr, template_text};

#[derive(Debug, Clone, Copy, PartialEq)]
enum Kind {
    /// `"글자"`
    Text,
    /// `'시트 이름'`
    Quoted,
    /// `[열]`, `[파일.xlsx]`
    Bracket,
    Space,
    /// 이름, 주소, 숫자
    Name,
    /// 앞뒤의 값을 잇는 기호
    Op,
    /// 괄호, 쉼표, `:`, `!`, `%`처럼 그 밖의 기호
    Mark,
}

type Tok<'a> = (Kind, &'a str);

/// 시트나 함수의 이름, 주소에 쓰는 글자인가?
fn in_name(c: char) -> bool {
    c.is_alphanumeric() || matches!(c, '_' | '.' | '$' | '\\' | '?')
}

/// `quote`로 여닫는 글자의 끝. 안에서는 `quote`를 두 번 적는다.
fn closing(s: &str, quote: char) -> Option<usize> {
    let mut from = 1;
    loop {
        let end = from + s[from..].find(quote)? + 1;
        if !s[end..].starts_with(quote) {
            return Some(end);
        }
        from = end + 1;
    }
}

/// `[…]`의 끝. 겹칠 수 있고, 작은따옴표 뒤의 글자는 이름의 일부다.
fn bracket(s: &str) -> Option<usize> {
    let (mut depth, mut skip) = (0, false);
    for (i, c) in s.char_indices() {
        match c {
            _ if skip => skip = false,
            '\'' => skip = true,
            '[' => depth += 1,
            ']' => {
                depth -= 1;
                if depth == 0 {
                    return Some(i + 1);
                }
            }
            _ => {}
        }
    }
    None
}

fn split(f: &str) -> Result<Vec<Tok<'_>>, String> {
    let mut out: Vec<Tok> = vec![];
    let mut rest = f;
    while let Some(c) = rest.chars().next() {
        let run = |is: fn(char) -> bool| rest.find(|c| !is(c)).unwrap_or(rest.len());
        let (kind, n) = match c {
            '"' => (Kind::Text, closing(rest, '"').ok_or("수식의 큰따옴표(\")가 닫히지 않았습니다")?),
            '\'' => (Kind::Quoted, closing(rest, '\'').ok_or("수식의 작은따옴표(')가 닫히지 않았습니다")?),
            '[' => (Kind::Bracket, bracket(rest).ok_or("수식의 대괄호([)가 닫히지 않았습니다")?),
            c if c.is_whitespace() => (Kind::Space, run(char::is_whitespace)),
            c if in_name(c) => (Kind::Name, run(in_name)),
            '<' if rest.starts_with("<>") || rest.starts_with("<=") => (Kind::Op, 2),
            '>' if rest.starts_with(">=") => (Kind::Op, 2),
            '+' | '-' | '*' | '/' | '^' | '&' | '=' | '<' | '>' => (Kind::Op, 1),
            c => (Kind::Mark, c.len_utf8()),
        };
        out.push((kind, &rest[..n]));
        rest = &rest[n..];
    }
    Ok(out)
}

/// 넣거나 열 때 Excel이 반드시 거부하는 까닭. 없으면 None
pub fn problem(f: &str) -> Option<String> {
    let toks = match split(f.trim()) {
        Ok(t) => t,
        Err(e) => return Some(e),
    };
    let toks: Vec<Tok> = toks.into_iter().filter(|t| t.0 != Kind::Space).collect();
    if toks.len() < 2 {
        return Some("= 뒤에 수식을 적으세요".into());
    }
    let mut open: Vec<&str> = vec![];
    for (i, &(kind, s)) in toks.iter().enumerate() {
        let next = toks.get(i + 1).map_or("", |t| t.1);
        match (kind, s) {
            (Kind::Mark, "(" | "{") => open.push(s),
            (Kind::Mark, ")" | "}") if open.pop() != Some(if s == ")" { "(" } else { "{" }) => {
                return Some("수식의 괄호 짝이 맞지 않습니다".into());
            }
            (Kind::Mark, ";") if open.last() != Some(&"{") => {
                return Some("수식의 값은 쌍반점(;)이 아니라 쉼표(,)로 나누세요".into());
            }
            (Kind::Mark, ",") if open.is_empty() => {
                return Some("쉼표는 함수의 괄호 안에서만 쓸 수 있습니다. 숫자 1,200은 1200으로 적으세요".into());
            }
            (Kind::Op, _) if matches!(next, "" | ")" | "," | ";" | "}") => {
                return Some(format!("수식의 '{s}' 뒤에 값이 없습니다"));
            }
            (Kind::Quoted, _) if next != "!" => {
                return Some(format!("글자는 작은따옴표(')가 아니라 큰따옴표(\")로 감싸세요: {s}"));
            }
            _ => {}
        }
    }
    (!open.is_empty()).then(|| "수식의 괄호 짝이 맞지 않습니다".into())
}

/// 따옴표로 감싸지 않으면 다른 뜻이 되는 시트 이름인가? `1월`, `A1`, `매출 현황`
fn needs_quotes(name: &str) -> bool {
    let up = name.to_uppercase();
    let r1c1 = up.strip_prefix('R').is_some_and(|r| r.trim_start_matches(|c: char| c.is_ascii_digit()).trim_start_matches('C').bytes().all(|b| b.is_ascii_digit()));
    name.starts_with(|c: char| c.is_ascii_digit() || c == '.')
        || !name.chars().all(|c| c.is_alphanumeric() || matches!(c, '_' | '.'))
        || addr::parse_cell(name).is_some()
        || r1c1
        || matches!(up.as_str(), "C" | "TRUE" | "FALSE")
}

/// 따옴표가 필요한 시트 이름을 감싼다: `=SUM(1월!A1)` → `=SUM('1월'!A1)`. `{변수}`로 적은 이름도 감싼다.
/// `sheets`에는 빈칸이나 괄호가 들어 있어 수식만 보고는 어디부터 이름인지 모르는 이름을 적는다.
pub fn quote<'a>(f: &str, sheets: impl Iterator<Item = &'a str>) -> String {
    let odd: Vec<&str> = sheets.filter(|n| !n.chars().all(in_name)).collect();
    let mut out = String::with_capacity(f.len() + 8);
    // 이름일 수도 있는 글자들이 시작한 곳
    let mut start = None;
    let mut rest = f;
    while let Some(c) = rest.chars().next() {
        let closed = match c {
            '"' | '\'' => closing(rest, c),
            '[' => bracket(rest),
            _ => None,
        };
        if let Some(n) = closed {
            out.push_str(&rest[..n]);
            (rest, start) = (&rest[n..], None);
            continue;
        }
        let known = odd.iter().filter(|n| start.is_none() && rest.strip_prefix(**n).is_some_and(|r| r.starts_with('!'))).max_by_key(|n| n.len());
        if let Some(name) = known {
            out.push_str(&format!("'{}'", name.replace('\'', "''")));
            rest = &rest[name.len()..];
            continue;
        }
        let n = match c {
            '{' => rest.find('}').map_or(1, |i| i + 1),
            _ => c.len_utf8(),
        };
        if in_name(c) || n > 1 && c == '{' {
            start = start.or(Some(out.len()));
        } else {
            if let Some(at) = start.filter(|at| c == '!' && !out[..*at].ends_with(['#', '!', ']']) && !out[..*at].ends_with("#DIV/")) {
                // 1월:3월!A1은 두 이름을 함께 감싼다.
                let head = &out[..at];
                let first = head.strip_suffix(':').map(|h| h.rfind(|c| !in_name(c)).map_or(0, |i| i + h[i..].chars().next().map_or(1, char::len_utf8)));
                let at = first.filter(|i| *i + 1 < head.len() && addr::parse_cell(&head[*i..head.len() - 1]).is_none()).unwrap_or(at);
                if at < head.len() || needs_quotes(&out[at..]) {
                    out.insert(at, '\'');
                    out.push('\'');
                }
            }
            start = None;
        }
        out.push_str(&rest[..n]);
        rest = &rest[n..];
    }
    out
}

/// `{0,"F";60,"D"}` 같은 배열 상수의 안쪽인가? 변수 이름이라면 이런 모양일 수 없다.
pub fn is_array_constant(inside: &str) -> bool {
    let (mut items, mut text) = (vec![String::new()], false);
    for c in inside.chars() {
        text ^= c == '"';
        if matches!(c, ',' | ';') && !text { items.push(String::new()) } else { items.last_mut().unwrap().push(c) }
    }
    let value = |s: &str| s.parse::<f64>().is_ok() || s.len() > 1 && s.starts_with('"') && s.ends_with('"') || matches!(s.to_uppercase().as_str(), "TRUE" | "FALSE" | "#N/A");
    items.iter().all(|i| value(i.trim())) && (items.len() > 1 || inside.contains('"'))
}

/// 값 하나를 받는 함수. 여러 칸을 주면 칸마다 셈한 배열이 된다.
const ONE_BY_ONE: &str = " ABS CEILING CHAR CLEAN CODE DATE DATEVALUE DAY EXACT EXP FIND FLOOR HOUR IF IFERROR IFNA INT ISBLANK ISERR ISERROR ISNA ISNUMBER ISTEXT \
LEFT LEN LN LOG LOG10 LOWER MID MINUTE MOD MONTH MROUND NOT PROPER REPLACE REPT RIGHT ROUND ROUNDDOWN ROUNDUP SEARCH SECOND SIGN SQRT SUBSTITUTE TEXT TIMEVALUE TRIM TRUNC \
UPPER VALUE WEEKDAY YEAR ";

/// 배열을 받아 값 하나로 모으는 함수
const GATHERS: &str = " AND AVERAGE CONCAT CONCATENATE CORREL COUNT COUNTA HLOOKUP INDEX JOIN LARGE LOOKUP MATCH MAX MEDIAN MIN MODE MODE.SNGL OR PERCENTILE PRODUCT \
QUARTILE ROWS SMALL STDEV STDEV.P STDEV.S SUM SUMPRODUCT SUMSQ TEXTJOIN VAR VAR.P VAR.S VLOOKUP XLOOKUP XMATCH ";

/// 인수를 스스로 배열로 셈하는 함수
const NATIVE: &str = " ARRAYFORMULA BYCOL BYROW FILTER MAKEARRAY MAP QUERY REDUCE SCAN SORT SORTBY SORTN SUMPRODUCT UNIQUE ";

/// 행마다 적을 까닭이 없는, 목록을 만드는 함수
const LISTS: [&str; 3] = ["UNIQUE", "SORT", "SORTBY"];

fn is(list: &str, name: &str) -> bool {
    !name.is_empty() && list.contains(&format!(" {name} "))
}

/// `n`번째(0부터) 인수에서 값 하나를 받는 함수인가? 여러 칸을 주면 칸마다 값을 하나씩 낸다: `COUNTIF(A2:A9,A2:A9)`
fn takes_one(name: &str, n: usize) -> bool {
    match name {
        "AVERAGEIF" | "COUNTIF" | "SUMIF" => n == 1,
        "COUNTIFS" => n % 2 == 1,
        "AVERAGEIFS" | "MAXIFS" | "MINIFS" | "SUMIFS" => n > 1 && n.is_multiple_of(2),
        "HLOOKUP" | "LOOKUP" | "MATCH" | "VLOOKUP" | "XLOOKUP" | "XMATCH" => n == 0,
        _ => is(ONE_BY_ONE, name),
    }
}

/// 수식에서 `A2:A9="서울"`처럼 칸마다 셈해 배열을 만드는 곳
#[derive(Debug, Clone, Copy, Default, PartialEq)]
struct Arrays {
    /// 배열로 셈하지 않으면 값이 달라지는 곳이 있다.
    needed: bool,
    /// 하나로 모으지 않아 결과가 아래 칸으로 넘치는 곳이 있다. `B2:D2*2`처럼 옆으로만 넘치는 것은 아니다.
    down: bool,
}

/// 수식의 배열과 `LET`, `LAMBDA`가 정한 이름들(대문자로)
fn scan<'a>(toks: &[Tok<'a>]) -> (Arrays, Vec<String>) {
    let solid: Vec<Tok> = toks.iter().copied().filter(|t| t.0 != Kind::Space).collect();
    let at = |k: usize| solid.get(k).copied().unwrap_or((Kind::Space, ""));
    let (mut arrays, mut names) = (Arrays::default(), vec![]);
    // 부른 함수, 지금까지의 인수(이름 하나면 그 이름), 지금 인수에 든 낱말의 수
    let mut calls: Vec<(String, Vec<&str>, usize)> = vec![];
    for k in 1..solid.len() {
        let (kind, s) = at(k);
        match (kind, s) {
            (Kind::Mark, "(") => {
                let name = if at(k - 1).0 == Kind::Name { at(k - 1).1.to_uppercase() } else { String::new() };
                calls.push((name.trim_start_matches("_XLFN.").into(), vec![], 0));
                continue;
            }
            (Kind::Mark, "," | ")") => {
                if let Some((name, args, n)) = calls.last_mut() {
                    let one = *n == 1 && at(k - 1).0 == Kind::Name;
                    args.push(if one { at(k - 1).1 } else { "" });
                    *n = 0;
                    if s == ")" {
                        let step = match name.as_str() {
                            "LET" => 2,
                            "LAMBDA" => 1,
                            _ => usize::MAX,
                        };
                        if step < 3 {
                            names.extend(args[..args.len() - 1].iter().step_by(step).map(|a| a.to_uppercase()));
                        }
                        calls.pop();
                        if let Some(c) = calls.last_mut() {
                            c.2 += 2;
                        }
                    }
                }
                continue;
            }
            // 여러 칸(A2:A9, A:A)이나 배열 상수를 셈하거나 값 하나를 받는 함수에 넣는다.
            (Kind::Mark, ":" | "{") if s == "{" || at(k + 1).0 == Kind::Name => {
                let first = match s {
                    "{" => k - 1,
                    _ if k > 2 && at(k - 2).1 == "!" => k.saturating_sub(4),
                    _ => k.saturating_sub(2),
                };
                let last = if s == "{" { (k..solid.len()).find(|i| at(*i).1 == "}").unwrap_or(k) } else { k + 1 };
                let (before, after) = (at(first), at(last + 1));
                let alone = |t: Tok| matches!(t, (Kind::Mark, "(" | "," | ")"));
                let single = calls.last().is_some_and(|c| takes_one(&c.0, c.1.len()));
                let made = first > 0 && before.0 == Kind::Op || after.0 == Kind::Op || single && alone(before) && alone(after) || first == 0 && after.1.is_empty();
                if made && !calls.iter().any(|c| is(NATIVE, &c.0)) {
                    let row = |t: Tok<'a>| t.1.trim_start_matches(|c: char| !c.is_ascii_digit());
                    let flat = if s == "{" { (k..last).all(|i| at(i).1 != ";") } else { !row(at(k - 1)).is_empty() && row(at(k - 1)) == row(at(k + 1)) };
                    arrays.needed = true;
                    arrays.down |= !flat && !calls.iter().any(|c| is(GATHERS, &c.0) && !takes_one(&c.0, c.1.len()));
                }
            }
            _ => {}
        }
        if let Some(c) = calls.last_mut() {
            c.2 += 1;
        }
    }
    names.retain(|n| !n.is_empty());
    // `LET(x,A2:A9,SUM(x*2))`의 x도 여러 칸이다. 아래로 넘치는지는 알 수 없다.
    if !arrays.needed && !names.is_empty() && solid.iter().any(|t| t.1 == ":") {
        arrays = Arrays { needed: true, down: true };
    }
    names.retain(|n| !n.starts_with("_XLPM."));
    (arrays, names)
}

/// 파일에 적을 수식과, 배열로 셈하는 수식으로 적어야 칸에 직접 적은 것과 같은 값이 나오는지. 틀린 수식은 까닭을 돌려준다.
///
/// 틀린 수식이 하나라도 있으면 Excel이 파일을 열지 못한다. 파일에는 `LET`과 `LAMBDA`가 정한 이름 앞에 `_xlpm.`이 있어야 하고,
/// 흘러넘친 칸 전체를 뜻하는 `F2#`은 `ANCHORARRAY(F2)`로 적는다.
pub fn for_file(f: &str) -> Result<(String, bool), String> {
    if let Some(p) = problem(f) {
        return Err(p);
    }
    let toks = split(f)?;
    if toks.contains(&(Kind::Mark, "@")) {
        return Err("새 파일의 수식에는 @를 쓸 수 없습니다. 빼고 적으세요".into());
    }
    let (arrays, names) = scan(&toks);
    let mut out: Vec<String> = vec![];
    for (i, (kind, s)) in toks.iter().enumerate() {
        let new = match (kind, *s) {
            (Kind::Name, _) if names.contains(&s.to_uppercase()) => format!("_xlpm.{s}"),
            (Kind::Mark, "#") if i > 0 && toks[i - 1].0 == Kind::Name => {
                let from = if i > 2 && toks[i - 2].1 == "!" { i - 3 } else { i - 1 };
                out[from].insert_str(0, "ANCHORARRAY(");
                ")".into()
            }
            _ => s.to_string(),
        };
        out.push(new);
    }
    Ok((out.concat(), arrays.needed || !names.is_empty()))
}

/// 파일에 적힌 수식을 칸에 보이는 모양으로 바꾼다: `=_xlfn.UNIQUE(A2:A9)` → `=UNIQUE(A2:A9)`
pub fn shown(f: &str) -> String {
    let Ok(toks) = split(f) else { return f.into() };
    let mut out = String::with_capacity(f.len());
    // 바로 뒤의 괄호 대신 적을 것과, 열린 괄호마다 닫을 때 적을 것
    let (mut swap, mut ends) = (None, vec![]);
    for (kind, s) in toks {
        match (kind, s) {
            (Kind::Name, _) => {
                let name = ["_xlfn.", "_xlws.", "_xlpm.", "_xludf."].iter().fold(s, |s, p| s.strip_prefix(p).unwrap_or(s));
                match name {
                    "ANCHORARRAY" if name != s => swap = Some(("", "#")),
                    "SINGLE" if name != s => swap = Some(("@", "")),
                    _ => out.push_str(name),
                }
            }
            (Kind::Mark, "(") => {
                let (a, b) = swap.take().unwrap_or(("(", ")"));
                out.push_str(a);
                ends.push(b);
            }
            (Kind::Mark, ")") => out.push_str(ends.pop().unwrap_or(")")),
            _ => out.push_str(s),
        }
    }
    out
}

/// 구글시트에 적을 수식. Excel과 달리 배열은 `ARRAYFORMULA`로 감싸야 셈한다: `=SUM(IF(A2:A9="서울",B2:B9))`
///
/// 여러 행에 채울 때(`many`)는 아래로 넘칠 자리가 없으므로, 그런 수식은 감싸지 않아 자기 행의 값만 쓰게 한다.
pub fn for_sheets(f: &str, many: bool) -> String {
    let plain = template_text::with_placeholder(f).unwrap_or_else(|| f.into());
    let arrays = split(&plain).map(|t| scan(&t).0).unwrap_or_default();
    match f.trim_start().strip_prefix('=') {
        Some(body) if arrays.needed && !(many && arrays.down) => format!("=ARRAYFORMULA({})", body.trim()),
        _ => f.to_string(),
    }
}

/// 수식 하나로 여러 행의 목록을 만드는가? `=UNIQUE(A2:A9)`
pub fn is_list(f: &str) -> bool {
    let toks: Vec<Tok> = split(f).unwrap_or_default().into_iter().filter(|t| t.0 != Kind::Space).collect();
    matches!(toks.as_slice(), [(_, "="), (Kind::Name, name), (_, "("), ..] if LISTS.contains(&name.to_uppercase().as_str()))
}

#[cfg(test)]
mod tests {
    use super::*;

    #[test]
    fn finds_what_excel_refuses() {
        for ok in [
            "=SUM(A1:A2)", "=IF(A1>1,\"큼 (\",\"작음\")", "='매출 (현황)'!A1", "=A1&\"'\"", "=SUM(A1,,A2)", "=-A1%", "=A2#", "=IFERROR(A1,#N/A)", "=A1<>\"\"", "=표1[[#이 행],[금액]]*2",
            "=VLOOKUP(A1,{0,\"F\";60,\"D\"},2)", "=1.5E+3", "=\"그는 \"\"네\"\"\"", "=SUM('1월:3월'!A1)", "=[자료.xlsx]표!A1", "=#REF!+1", "=표1[이름'[a']]",
        ] {
            assert_eq!(problem(ok), None, "{ok}");
        }
        for (bad, why) in [
            ("=SUM(A1:A2", "괄호"), ("=SUM(A1:A2))", "괄호"), ("=SUM(A1;A2)", "쉼표(,)로"), ("=1,200+3", "1200으로"), ("=A1*", "'*' 뒤에"), ("=SUM(A1+)", "'+' 뒤에"),
            ("=\"가", "큰따옴표"), ("=IF(A1='가',1,2)", "큰따옴표(\")로 감싸세요: '가'"), ("=", "적으세요"), ("='매출!A1", "작은따옴표"), ("=표1[금액", "대괄호"), ("=A1<>\"", "큰따옴표"),
        ] {
            assert!(problem(bad).is_some_and(|p| p.contains(why)), "{bad} {:?}", problem(bad));
        }
    }

    #[test]
    fn quotes_sheet_names() {
        let sheets = ["매출 현황", "가-나", "주문(최종)", "서울", "it's 것"];
        for (f, want) in [
            ("=SUM(1월!A1:A2)", "=SUM('1월'!A1:A2)"),
            ("=SUM(1월:3월!A1)", "=SUM('1월:3월'!A1)"),
            ("=SUM(서울!A1:A2)*서울!$B$1", "=SUM(서울!A1:A2)*서울!$B$1"),
            ("=SUM(매출 현황!A1:A2)+가-나!B1", "=SUM('매출 현황'!A1:A2)+'가-나'!B1"),
            ("=주문(최종)!A1&\"1월!\"", "='주문(최종)'!A1&\"1월!\""),
            ("='1월'!A1+'매출 현황'!A1", "='1월'!A1+'매출 현황'!A1"),
            ("={지점}!B2+{연도}년!B2", "='{지점}'!B2+'{연도}년'!B2"),
            ("=A1!B2+TRUE!A1+R1!A1", "='A1'!B2+'TRUE'!A1+'R1'!A1"),
            ("=IFERROR(A1,#REF!)+#DIV/0!", "=IFERROR(A1,#REF!)+#DIV/0!"),
            ("=it's 것!A1", "='it''s 것'!A1"),
            ("=[자료.xlsx]1월!A1", "=[자료.xlsx]1월!A1"),
            ("=D{행}*E{행}", "=D{행}*E{행}"),
            ("=A1:서울!B2", "=A1:서울!B2"),
        ] {
            assert_eq!(quote(f, sheets.into_iter()), want, "{f}");
        }
    }

    #[test]
    fn prepares_formulas_for_a_file() {
        for (f, want, array) in [
            ("=SUM(A2:A9)", "=SUM(A2:A9)", false),
            ("=B2*C2", "=B2*C2", false),
            ("=SUM(IF(A2:A9=\"서울\",B2:B9))", "=SUM(IF(A2:A9=\"서울\",B2:B9))", true),
            ("=SUM(--(표!A2:A9>1))", "=SUM(--(표!A2:A9>1))", true),
            ("=SUM(LEN(A2:A9))", "=SUM(LEN(A2:A9))", true),
            ("=MAX(ROUND('1월'!A2:A9, 0))", "=MAX(ROUND('1월'!A2:A9, 0))", true),
            ("=A2:A9", "=A2:A9", true),
            ("=표!A2:A9", "=표!A2:A9", true),
            ("=B2:B9*2", "=B2:B9*2", true),
            ("=IFERROR(VLOOKUP(A2,표!A:C,2,0),\"\")", "=IFERROR(VLOOKUP(A2,표!A:C,2,0),\"\")", false),
            ("=IF(COUNTIF(A2:A9,A2)>1,\"중복\",\"\")", "=IF(COUNTIF(A2:A9,A2)>1,\"중복\",\"\")", false),
            ("=LET(x,B2:B7,합,SUM(x),합/2)", "=LET(_xlpm.x,B2:B7,_xlpm.합,SUM(_xlpm.x),_xlpm.합/2)", true),
            ("=BYROW(B2:C7,LAMBDA(r,SUM(r)&\"r\"))", "=BYROW(B2:C7,LAMBDA(_xlpm.r,SUM(_xlpm.r)&\"r\"))", true),
            ("=LET(f,LAMBDA(a,b,a+b),f(1,2))", "=LET(_xlpm.f,LAMBDA(_xlpm.a,_xlpm.b,_xlpm.a+_xlpm.b),_xlpm.f(1,2))", true),
            ("=LET(_xlpm.x,1,_xlpm.x)", "=LET(_xlpm.x,1,_xlpm.x)", false),
            ("=SUMPRODUCT((A2:A9=A2)*B2:B9)", "=SUMPRODUCT((A2:A9=A2)*B2:B9)", false),
            ("=COUNTA(F2#)+SUM(표!$G$2#)", "=COUNTA(ANCHORARRAY(F2))+SUM(ANCHORARRAY(표!$G$2))", false),
        ] {
            assert_eq!(for_file(f), Ok((want.to_string(), array)), "{f}");
        }
        assert!(for_file("=SUM(A1").is_err());
        assert!(for_file("=@A2:A9").is_err_and(|e| e.contains('@')));
    }

    #[test]
    fn shows_formulas_as_typed() {
        for (f, want) in [
            ("=_xlfn._xlws.SORT(_xlfn.UNIQUE(A2:A9))", "=SORT(UNIQUE(A2:A9))"),
            ("=_xlfn.LET(_xlpm.x,B2,_xlpm.x*2)", "=LET(x,B2,x*2)"),
            ("=COUNTA(_xlfn.ANCHORARRAY(F2))*(1+2)", "=COUNTA(F2#)*(1+2)"),
            ("=_xlfn.SINGLE(INDEX(A2:A9,B1))", "=@INDEX(A2:A9,B1)"),
            ("=IF(A1=\"_xlfn.\",SINGLE(1),'_xlfn.'!A1)", "=IF(A1=\"_xlfn.\",SINGLE(1),'_xlfn.'!A1)"),
            ("=SUM(A1:A2)", "=SUM(A1:A2)"),
        ] {
            assert_eq!(shown(f), want, "{f}");
        }
    }

    #[test]
    fn wraps_array_formulas_for_google_sheets() {
        for (f, one, many) in [
            ("=SUM(IF(A2:A9=\"서울\",B2:B9))", true, true),
            ("=TEXTJOIN(\",\",TRUE,IF($A$2:$A=A2,$B$2:$B,\"\"))", true, true),
            ("=MAX(LEN(표!A2:A9))", true, true),
            ("=SUM(SUMIF(A2:A9,{\"서울\",\"대전\"},B2:B9))", true, true),
            ("=VLOOKUP(B2,{0,\"F\";60,\"D\"},2)", false, false),
            ("=SUM(1/COUNTIF(A2:A9,A2:A9))", true, true),
            ("=COUNTIFS(A2:A9,D2:D4,B2:B9,\">1\")", true, false),
            ("=SUMIFS(C2:C9,A2:A9,D2,B2:B9,E2)", false, false),
            ("=SUM(SUMIFS(C2:C9,A2:A9,D2:D4))", true, true),
            ("=VLOOKUP(A2:A9,표!A:C,2,0)", true, false),
            ("=SUM(XLOOKUP(A2:A9&\"\",표!A:A,표!B:B))", true, true),
            ("=INDEX(B2:B9,MATCH(1,(A2:A9=D2)*(C2:C9>1),0))", true, true),
            ("=LOOKUP(2,1/(A2:A9=D2),B2:B9)", true, true),
            ("=LET(x,A2:A9,SUM(x*2))", true, false),
            ("=LET(x,B2,x*2)", false, false),
            ("={1,2,3}*B2", true, true),
            ("={1;2;3}*B2", true, false),
            ("=$B2:$D2*2", true, true),
            ("=SUM(IF(B{행}:D{행}>{기준},B{행}:D{행}))", true, true),
            ("=B{행}+{더할 값}", false, false),
            ("=B2:B9*C2:C9", true, false),
            ("=B:B*C:C", true, false),
            ("=A2:A9", true, false),
            ("=SUM(A2:A9)*2", false, false),
            ("=SUMPRODUCT(--(A2:A9=A2),B2:B9)", false, false),
            ("=SORT(FILTER(A2:B9,B2:B9>4),2,FALSE)", false, false),
            ("=ARRAYFORMULA(SUM(IF(A2:A9>1,1)))", false, false),
            ("=IF(COUNTIF($A$2:$A,A2)>1,\"중복\",\"\")", false, false),
            ("=B{행}*C{행}", false, false),
            ("=IFERROR(VLOOKUP(A2,표!A:C,2,0),0)", false, false),
        ] {
            let want = |wrap: bool| if wrap { format!("=ARRAYFORMULA({})", &f[1..]) } else { f.to_string() };
            assert_eq!((for_sheets(f, false), for_sheets(f, true)), (want(one), want(many)), "{f}");
        }
    }

    #[test]
    fn tells_array_constants_from_variables() {
        for yes in ["0,\"F\";60,\"D\"", "1,2,3", "-1; 2.5", "\"가\"", "TRUE,FALSE", "\"a,b\",1"] {
            assert!(is_array_constant(yes), "{yes}");
        }
        for no in ["합계", "1차합계", "1", "", "열:B", "합계:#,##0", "가,나", "1,나"] {
            assert!(!is_array_constant(no), "{no}");
        }
    }
}
