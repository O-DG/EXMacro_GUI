//! 문구 안의 `{변수}` 치환 문법.
//!
//! `{이름}` 변수, `{행}` 현재 행 번호, `{열:B}` 현재 행의 B열 값, `{시트}` 현재 시트 이름, `{오늘}`, `{지금}`.
//! 뒤에 형식을 붙일 수 있다: `{합계:#,##0}`, `{행:000}`, `{열:B:0.0%}`, `{오늘:yyyy년 m월 d일}`.
//! 중괄호 글자는 `{{`, `}}`로 쓴다. 수식의 배열 상수 `{0,"F";60,"D"}`는 변수일 수 없으므로 그대로 둔다.

#[derive(Debug, Clone, PartialEq, Eq)]
pub enum Token {
    Var(String),
    Row,
    RowCell(String),
    Sheet,
    Today,
    Now,
}

#[derive(Debug, Clone, PartialEq, Eq)]
pub enum Part {
    Lit(String),
    /// 치환할 값과 형식(비우면 있는 그대로)
    Token(Token, String),
}

#[derive(Debug, Clone, Copy, PartialEq, Eq)]
pub enum FormatKind {
    Number,
    Date,
}

/// 두 언어가 같은 결과를 내도록 만든 형식만 받는다.
///
/// 숫자: `#,##0` 또는 `000` 뒤에 소수 자리(`.00`)와 `%`. 날짜: `yyyy yy m mm d dd h hh s ss aaa(월) aaaa(월요일)`과 다른 글자.
pub fn format_kind(f: &str) -> Option<FormatKind> {
    let zeros = |s: &str| !s.is_empty() && s.bytes().all(|b| b == b'0');
    let body = f.strip_suffix('%').unwrap_or(f);
    let (int, frac) = body.split_once('.').map_or((body, None), |(a, b)| (a, Some(b)));
    if (int == "#,##0" || zeros(int)) && frac.is_none_or(zeros) {
        return Some(FormatKind::Number);
    }
    let chars: Vec<char> = f.chars().collect();
    let mut found = false;
    for run in chars.chunk_by(|a, b| a == b) {
        let ok = match run[0] {
            'y' => matches!(run.len(), 2 | 4),
            'm' | 'd' | 'h' | 's' => run.len() <= 2,
            'a' => matches!(run.len(), 3 | 4),
            c => !(c.is_ascii_alphanumeric() || matches!(c, '#' | '"' | '\\')),
        };
        if !ok {
            return None;
        }
        found |= run[0].is_ascii_lowercase();
    }
    found.then_some(FormatKind::Date)
}

fn token(name: &str) -> Result<Part, String> {
    let (head, rest) = name.split_once(':').unwrap_or((name, ""));
    let (token, format) = match head.trim() {
        "" => return Err("{} 안에 변수 이름이 없습니다".into()),
        "행" => (Token::Row, rest),
        "오늘" => (Token::Today, rest),
        "지금" => (Token::Now, rest),
        "시트" => (Token::Sheet, rest),
        "열" if name.contains(':') => {
            let (col, format) = rest.split_once(':').unwrap_or((rest, ""));
            let col = col.trim().to_uppercase();
            if crate::addr::col_to_num(&col).is_none() {
                return Err(format!("'{{{name}}}'의 열 이름이 올바르지 않습니다"));
            }
            (Token::RowCell(col), format)
        }
        v => (Token::Var(v.to_string()), rest),
    };
    let mut format = format.trim().to_string();
    if format_kind(&format).is_none() {
        format = format.to_lowercase(); // YYYY-MM-DD
    }
    let fits = match format_kind(&format) {
        None => format.is_empty() && !name.trim_end().ends_with(':'),
        Some(FormatKind::Number) => !matches!(token, Token::Today | Token::Now | Token::Sheet),
        Some(FormatKind::Date) => !matches!(token, Token::Row | Token::Sheet),
    };
    if !fits {
        return Err(format!("'{{{name}}}'의 형식을 쓸 수 없습니다 (예: {{합계:#,##0}}, {{행:000}}, {{오늘:yyyy년 m월 d일}})"));
    }
    Ok(Part::Token(token, format))
}

/// 닫히지 않은 중괄호 등은 `Err`로 이유를 돌려준다.
pub fn parse(s: &str) -> Result<Vec<Part>, String> {
    let mut parts = Vec::new();
    let mut lit = String::new();
    let mut it = s.chars().peekable();
    while let Some(c) = it.next() {
        match c {
            '{' if it.peek() == Some(&'{') => {
                it.next();
                lit.push('{');
            }
            '}' if it.peek() == Some(&'}') => {
                it.next();
                lit.push('}');
            }
            '{' => {
                let mut name = String::new();
                loop {
                    match it.next() {
                        Some('}') => break,
                        Some(c) => name.push(c),
                        None => return Err(format!("'{{{name}'의 중괄호가 닫히지 않았습니다")),
                    }
                }
                if crate::formula::is_array_constant(&name) {
                    lit.push_str(&format!("{{{name}}}"));
                    continue;
                }
                if !lit.is_empty() {
                    parts.push(Part::Lit(std::mem::take(&mut lit)));
                }
                parts.push(token(name.trim())?);
            }
            c => lit.push(c),
        }
    }
    if !lit.is_empty() {
        parts.push(Part::Lit(lit));
    }
    Ok(parts)
}

/// 중괄호를 그대로 보이게 하려면 두 번 적는다.
pub fn literal(s: &str) -> String {
    s.replace('{', "{{").replace('}', "}}")
}

pub fn is_plain(s: &str) -> bool {
    matches!(parse(s).as_deref(), Ok([]) | Ok([Part::Lit(_)]))
}

/// 치환 자리를 숫자 1로 바꾼 문자열. 주소 형식을 미리 검사할 때 쓴다.
pub fn with_placeholder(s: &str) -> Option<String> {
    Some(
        parse(s)
            .ok()?
            .into_iter()
            .map(|p| match p {
                Part::Lit(l) => l,
                _ => "1".into(),
            })
            .collect(),
    )
}

#[cfg(test)]
mod tests {
    use super::*;

    #[test]
    fn parses_tokens() {
        let t = |t| Part::Token(t, String::new());
        assert_eq!(
            parse("{{x}} 총 {건수}건 {행} {열: b}{시트}").unwrap(),
            vec![
                Part::Lit("{x} 총 ".into()),
                t(Token::Var("건수".into())),
                Part::Lit("건 ".into()),
                t(Token::Row),
                Part::Lit(" ".into()),
                t(Token::RowCell("B".into())),
                t(Token::Sheet),
            ]
        );
        assert!(parse("{abc").is_err());
        assert!(parse("{}").is_err());
        assert!(parse("{열:가}").is_err());
        assert_eq!(with_placeholder("C{행}").unwrap(), "C1");
    }

    #[test]
    fn parses_formats() {
        let one = |s: &str| parse(s).map(|mut v| v.remove(0));
        assert_eq!(one("{합계:#,##0}").unwrap(), Part::Token(Token::Var("합계".into()), "#,##0".into()));
        assert_eq!(one("{열:b:0.0%}").unwrap(), Part::Token(Token::RowCell("B".into()), "0.0%".into()));
        assert_eq!(one("{행:000}").unwrap(), Part::Token(Token::Row, "000".into()));
        assert_eq!(one("{지금:hh:mm}").unwrap(), Part::Token(Token::Now, "hh:mm".into()));
        assert_eq!(one("{오늘:YYYY년 M월}").unwrap(), Part::Token(Token::Today, "yyyy년 m월".into()));
        for bad in ["{합계:abc}", "{합계:}", "{합계:0,0}", "{오늘:000}", "{행:yyyy}", "{시트:000}", "{오늘:yyy}", "{합계:#,##0원}", "{오늘:m월 1일}"] {
            assert!(parse(bad).is_err(), "{bad}");
        }
    }
}
