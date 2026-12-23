//! 문구 안의 `{변수}` 치환 문법.
//!
//! `{이름}` 변수, `{행}` 현재 행 번호, `{열:B}` 현재 행의 B열 값, `{오늘}`, `{지금}`.
//! 중괄호 글자는 `{{`, `}}`로 쓴다.

#[derive(Debug, Clone, PartialEq, Eq)]
pub enum Part {
    Lit(String),
    Var(String),
    Row,
    RowCell(String),
    Today,
    Now,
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
                if !lit.is_empty() {
                    parts.push(Part::Lit(std::mem::take(&mut lit)));
                }
                let name = name.trim();
                parts.push(match name {
                    "" => return Err("{} 안에 변수 이름이 없습니다".into()),
                    "행" => Part::Row,
                    "오늘" => Part::Today,
                    "지금" => Part::Now,
                    _ => match name.strip_prefix("열:") {
                        Some(col) => {
                            let col = col.trim().to_uppercase();
                            if crate::addr::col_to_num(&col).is_none() {
                                return Err(format!("'{{{name}}}'의 열 이름이 올바르지 않습니다"));
                            }
                            Part::RowCell(col)
                        }
                        None => Part::Var(name.to_string()),
                    },
                });
            }
            c => lit.push(c),
        }
    }
    if !lit.is_empty() {
        parts.push(Part::Lit(lit));
    }
    Ok(parts)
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
        assert_eq!(
            parse("{{x}} 총 {건수}건 {행} {열: b}").unwrap(),
            vec![
                Part::Lit("{x} 총 ".into()),
                Part::Var("건수".into()),
                Part::Lit("건 ".into()),
                Part::Row,
                Part::Lit(" ".into()),
                Part::RowCell("B".into()),
            ]
        );
        assert!(parse("{abc").is_err());
        assert!(parse("{}").is_err());
        assert!(parse("{열:가}").is_err());
        assert_eq!(with_placeholder("C{행}").unwrap(), "C1");
    }
}
