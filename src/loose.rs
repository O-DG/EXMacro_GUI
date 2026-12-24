//! 사람이 글자로 적어 둔 숫자와 날짜를 읽는다.
//! '글자 다듬기' 블록의 변환(`EX_TextNumber`, `EX_TextDate`, `exTextNumber_`, `exTextDate_`)과 규칙이 같아야 한다.

use crate::csv;
use chrono::{Datelike, Duration, NaiveDate};

fn clean(t: &str) -> String {
    t.replace('\u{a0}', " ").trim_matches(' ').into()
}

/// `1,200원`, `₩1,200`, `(1,200)`, `△1,200`, `1,200-`, `12%`.
/// 변환 블록과 달리 007은 번호로 보아 숫자가 아니라고 한다.
pub fn number(t: &str) -> Option<f64> {
    if !t.contains(|c: char| c.is_ascii_digit()) {
        return None;
    }
    let mut t = clean(t);
    if let Some(x) = t.strip_prefix('(').and_then(|x| x.strip_suffix(')')) {
        t = format!("-{}", x.trim_matches(' '));
    } else if let Some(x) = t.strip_suffix('-').filter(|x| x.ends_with(|c: char| c.is_ascii_digit())) {
        t = format!("-{x}");
    }
    let won = t.strip_suffix('원').map(|x| x.trim_end_matches(' ')).filter(|x| x.ends_with(|c: char| c.is_ascii_digit()));
    let mut t = won.unwrap_or(&t);
    // 통화 기호와 부호는 어느 쪽이 먼저 와도 된다.
    let (mut signs, mut marks) = (0, 0);
    while let Some(c) = t.chars().next().filter(|c| "-△\\₩￦".contains(*c)) {
        *(if "-△".contains(c) { &mut signs } else { &mut marks }) += 1;
        t = t[c.len_utf8()..].trim_start_matches(' ');
    }
    let v = csv::number(t, false).filter(|_| signs < 2 && marks < 2)?.0;
    Some(if signs == 1 { -v } else { v })
}

/// `2026.1.5`, `2026. 1. 5.`, `2026년 1월 5일`, `26/1/5(월)`, `20260105`, `2026-01-05T09:30:00.000`.
pub fn date(t: &str) -> Option<NaiveDate> {
    let digits = |s: &str| !s.is_empty() && s.bytes().all(|b| b.is_ascii_digit());
    let mut t = clean(t);
    // 대부분의 글자와 숫자는 여기서 걸러 낸다.
    if !t.starts_with(|c: char| c.is_ascii_digit()) || t.chars().count() > 40 || t.len() != 8 && digits(&t) {
        return None;
    }
    if let Some((a, b)) = t.rsplit_once('.')
        && digits(b)
        && a.len() > 2
        && a.is_char_boundary(a.len() - 3)
        && a[a.len() - 3..].strip_prefix(':').is_some_and(digits)
    {
        t = a.into(); // 1초보다 작은 시각
    }
    if t.len() == 8 && digits(&t) {
        t = format!("{}-{}-{}", &t[..4], &t[4..6], &t[6..]);
    }
    if t.contains(['요', '(']) {
        for d in "월화수목금토일".chars() {
            t = t.replace(&format!("{d}요일"), "").replace(&format!("({d})"), "");
        }
        t = t.replace("()", "");
    }
    let part: Vec<&str> = t.split(|c| "년월일./-T ".contains(c)).filter(|p| !p.is_empty()).collect();
    let [y, m, d, clock @ ..] = &part[..] else { return None };
    let century = if y.len() != 2 { "" } else if *y < "50" { "20" } else { "19" };
    let (serial, _) = csv::date(format!("{century}{y}-{m}-{d} {}", clock.join(" ")).trim_end())?;
    Some(NaiveDate::from_ymd_opt(1899, 12, 30)? + Duration::days(serial as i64)).filter(|d| d.year() > 1900)
}

/// 글자로 저장되어 있으면 계산과 정렬이 어긋나는 값인가?
pub fn is_typed(t: &str) -> bool {
    number(t).is_some() || date(t).is_some()
}

/// COUNTIF나 MATCH가 있는 그대로 찾지 못하는 글자인가? *, ?, ~와 맨 앞의 <, >, =은 다른 뜻으로 읽고, 15자리가 넘는 번호는 끝자리를 가리지 못한다.
pub fn is_odd(t: &str) -> bool {
    t.contains(['*', '?', '~']) || t.starts_with(['<', '>', '=']) || t.len() > 15 && t.bytes().all(|b| b.is_ascii_digit())
}

/// 날짜를 `20260105`처럼 숫자로 저장했는가?
pub fn packed_date(t: &str) -> bool {
    t.len() == 8 && t.bytes().all(|b| b.is_ascii_digit()) && date(t).is_some()
}

#[cfg(test)]
mod tests {
    use super::*;

    #[test]
    fn reads_numbers() {
        let ok = [
            ("1200", 1200.0),
            (" 1,200원 ", 1200.0),
            ("1,200 원", 1200.0),
            ("₩1,200", 1200.0),
            ("\\ 1,200,000", 1200000.0),
            ("-₩1,200", -1200.0),
            ("₩-1,200", -1200.0),
            ("(1,200)", -1200.0),
            ("(1,200원)", -1200.0),
            ("△1,200", -1200.0),
            ("△ 1,200.5", -1200.5),
            ("1,200.00-", -1200.0),
            ("12%", 0.12),
            ("-3.5%", -0.035),
            (".5", 0.5),
            ("1.2E+05", 120000.0),
        ];
        for (t, v) in ok {
            assert_eq!(number(t), Some(v), "{t}");
        }
        for t in ["", "-", "원", "()", "007", "1,2", "12,34", "▲500", "1234567890123456", "010-1234-5678", "1E5", "A-1", "(-5)", "₩₩5", "1200-원", "3개", "2026-01-05"] {
            assert_eq!(number(t), None, "{t}");
        }
    }

    #[test]
    fn reads_dates() {
        let ok = [
            "2026-01-05", "2026/1/5", "2026.1.5", "2026.01.05.", "2026. 1. 5.", "2026년 1월 5일", "2026년1월5일(월)", "26/1/5", "26.01.05 (월)",
            "20260105", "2026-01-05 월요일", "2026. 1. 5. (월요일) 오후 2:30", "2026-01-05 09:30", "2026-01-05T09:30:15", "2026-01-05 00:00:00.000",
        ];
        for t in ok {
            assert_eq!(date(t).map(|d| d.to_string()).as_deref(), Some("2026-01-05"), "{t}");
        }
        assert_eq!(date("98.3.1").unwrap().to_string(), "1998-03-01");
        for t in ["", "1월 5일", "2026-01", "2026.13.1", "2026-02-30", "1/5", "01/05/2026", "9:30", "2026-01-05 25:00", "2026-01-05T09:30:00Z", "010-1234-5678", "12345678", "단종 예정"] {
            assert_eq!(date(t), None, "{t}");
        }
        assert!(packed_date("20260105") && !packed_date("20261305") && !packed_date("2026.1.5"));
    }
}
