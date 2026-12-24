//! CSV를 읽어 엑셀 내용으로 바꾼다.
//!
//! Excel로 바로 열면 한글이 깨지거나(BOM 없는 UTF-8) 007이 7로, 1/2이 날짜로 바뀌어서 직접 읽는다.
//! 값을 가리는 규칙은 매크로의 `EX_CsvValue`와 같다.

use anyhow::{Context, Result};
use chrono::{Datelike, NaiveDate};
use rust_xlsxwriter::{Format, Workbook};
use std::collections::HashMap;
use std::path::Path;

fn decode(b: &[u8]) -> String {
    match encoding_rs::Encoding::for_bom(b) {
        Some((e, n)) => e.decode_without_bom_handling(&b[n..]).0.into_owned(),
        // 예전 한국어 Excel은 CP949로 저장한다.
        None => std::str::from_utf8(b).map_or_else(|_| encoding_rs::EUC_KR.decode(b).0.into_owned(), Into::into),
    }
}

/// 글자를 행과 칸으로 나눈다. 첫 행에 쉼표가 없으면 탭이나 `;`로 나눈 것으로 본다.
fn split(text: &str) -> Vec<Vec<String>> {
    let text = text.replace("\r\n", "\n").replace('\r', "\n");
    let first = text.lines().next().unwrap_or_default();
    let sep = [',', '\t', ';'].into_iter().find(|&c| first.contains(c)).unwrap_or(',');
    let (mut rows, mut row, mut cell, mut quoted) = (vec![], vec![], String::new(), false);
    let mut it = text.chars().peekable();
    while let Some(c) = it.next() {
        match c {
            '"' if quoted && it.peek() == Some(&'"') => cell.extend(it.next()),
            '"' if quoted || cell.is_empty() => quoted = !quoted,
            c if c == sep && !quoted => row.push(std::mem::take(&mut cell)),
            '\n' if !quoted => {
                row.push(std::mem::take(&mut cell));
                rows.push(std::mem::take(&mut row));
            }
            c => cell.push(c),
        }
    }
    if !cell.is_empty() || !row.is_empty() {
        row.push(cell);
        rows.push(row);
    }
    rows
}

pub fn read(path: &Path) -> Result<Vec<Vec<String>>> {
    Ok(split(&decode(&std::fs::read(path).context("CSV 파일을 읽을 수 없습니다")?)))
}

/// 시트 이름은 Excel처럼 파일 이름에서 딴다.
pub fn sheet_name(path: &Path) -> String {
    let stem = path.file_stem().unwrap_or_default().to_string_lossy();
    let name: String = stem.chars().map(|c| if "\\/?*[]:'".contains(c) { '_' } else { c }).take(31).collect();
    if name.trim().is_empty() { "Sheet1".into() } else { name.trim().into() }
}

/// `="007"`은 숫자로 바뀌지 말라고 웹 시스템이 붙이는 꼴이다.
fn kept(cell: &str) -> Option<&str> {
    cell.trim_matches(' ').strip_prefix("=\"")?.strip_suffix('"').filter(|t| !t.contains('"'))
}

/// 화면에 보일 글자
pub fn shown(cell: &str) -> &str {
    kept(cell).unwrap_or(cell)
}

/// 적용하면 글자로 남는 칸인가?
pub fn is_text(cell: &str) -> bool {
    matches!(value(cell, false), Value::Text(_))
}

/// 숫자나 날짜로 읽히지만 적용하면 글자로 남는 칸인가?
pub fn stays_text(cell: &str) -> bool {
    matches!(value(cell, false), Value::Text(t) if crate::loose::is_typed(t))
}

#[derive(Debug, PartialEq)]
enum Value<'a> {
    Text(&'a str),
    /// 값과 표시 형식
    Number(f64, &'static str),
    Bool(bool),
}

fn digits(s: &str) -> bool {
    !s.is_empty() && s.bytes().all(|b| b.is_ascii_digit())
}

/// 숫자로 바꾸면 다른 번호가 되는 글자: 0으로 시작하거나 Excel이 담지 못하는 16자리 이상
fn is_code(cell: &str) -> bool {
    let t = cell.trim_matches(' ');
    digits(t) && (t.len() > 15 || t.starts_with('0') && !t.trim_start_matches('0').is_empty())
}

pub(crate) fn number(t: &str, code: bool) -> Option<(f64, &'static str)> {
    let (n, percent) = t.strip_suffix('%').map_or((t, false), |n| (n, true));
    // +82로 시작하는 전화번호는 숫자가 아니다.
    let n = n.strip_prefix('+').filter(|_| n.len() <= 8).unwrap_or(n);
    let body = n.strip_prefix('-').unwrap_or(n);
    if let Some((a, b)) = body.split_once(['e', 'E']) {
        // 부호가 없는 1E5는 제품 번호일 수 있다.
        let ok = !percent && b.starts_with(['+', '-']) && digits(&b[1..]) && a.split('.').all(digits) && a.matches('.').count() < 2;
        return ok.then(|| n.parse().ok()).flatten().map(|v| (v, "General"));
    }
    let (whole, part) = body.split_once('.').map_or((body, None), |(w, p)| (w, Some(p)));
    let plain = whole.replace(',', "");
    let grouped = plain.len() < whole.len();
    let groups = || whole.split(',').enumerate().all(|(i, g)| if i == 0 { (1..4).contains(&g.len()) } else { g.len() == 3 });
    if part.is_some_and(|p| !digits(p)) || !(digits(&plain) || whole.is_empty() && part.is_some()) || grouped && !groups() {
        return None;
    }
    if plain.len() > 1 && plain.starts_with('0') || part.is_none() && plain.len() > 15 || code && digits(t) {
        return None;
    }
    let v: f64 = n.replace(',', "").parse().ok()?;
    Some(match (percent, grouped, part.is_some()) {
        (true, _, false) => (v / 100.0, "0%"),
        (true, _, true) => (v / 100.0, "0.00%"),
        (_, true, false) => (v, "#,##0"),
        (_, true, true) => (v, "#,##0.00"),
        _ => (v, "General"),
    })
}

/// `2026-01-05`, `2026/1/5 09:30`, `2026-01-05 오후 3:20:11`, `9:30`
pub(crate) fn date(t: &str) -> Option<(f64, &'static str)> {
    let short = |s: &str| digits(s) && s.len() < 3;
    let (mut day, mut clock) = (None, t);
    if t.len() > 4 && t.is_char_boundary(4) && digits(&t[..4]) {
        let (d, rest) = t.split_once(' ').unwrap_or((t, ""));
        let d = d.replace('/', "-");
        let [y, m, d] = d.split('-').collect::<Vec<_>>().try_into().ok()?;
        if y.len() != 4 || !short(m) || !short(d) {
            return None;
        }
        // 1900년은 Excel이 윤년으로 잘못 세는 해라 다루지 않는다.
        let d = NaiveDate::from_ymd_opt(y.parse().ok()?, m.parse().ok()?, d.parse().ok()?).filter(|d| d.year() > 1900)?;
        day = Some((d - NaiveDate::from_ymd_opt(1899, 12, 30)?).num_days() as f64);
        clock = rest.trim_matches(' ');
        if clock.is_empty() {
            return Some((day?, "yyyy-mm-dd"));
        }
    }
    let half = [("오전 ", 0), ("오후 ", 12)].into_iter().find_map(|(p, add)| Some((clock.strip_prefix(p)?, add)));
    let (clock, add) = half.map_or((clock, None), |(c, add)| (c, Some(add)));
    let part: Vec<&str> = clock.split(':').collect();
    let (&[h, m] | &[h, m, _]) = &part[..] else { return None };
    let s = part.get(2).copied();
    let (sec, tail) = s.unwrap_or("0").split_once('.').unwrap_or((s.unwrap_or("0"), "0"));
    if !short(h) || m.len() != 2 || !digits(m) || !short(sec) || s.is_some() && sec.len() != 2 || !digits(tail) {
        return None;
    }
    let hour: u32 = h.parse().ok()?;
    let hour = match add {
        Some(add) if (1..13).contains(&hour) => hour % 12 + add,
        None if hour < 24 => hour,
        _ => return None,
    };
    let (minute, second): (u32, f64) = (m.parse().ok()?, format!("{sec}.{tail}").parse().ok()?);
    if minute > 59 || second >= 60.0 {
        return None;
    }
    let v = day.unwrap_or(0.0) + (f64::from(hour * 3600 + minute * 60) + second) / 86400.0;
    Some((v, match (day.is_some(), s.is_some(), h.len()) {
        (true, false, _) => "yyyy-mm-dd hh:mm",
        (true, true, _) => "yyyy-mm-dd hh:mm:ss",
        (_, false, 1) => "h:mm",
        (_, true, 1) => "h:mm:ss",
        (_, false, _) => "hh:mm",
        (_, true, _) => "hh:mm:ss",
    }))
}

/// `code`면 숫자만 든 번호도 글자로 둔다.
fn value(cell: &str, code: bool) -> Value<'_> {
    let t = cell.trim_matches(' ');
    if let Some(t) = kept(cell) {
        return Value::Text(t);
    }
    if t.eq_ignore_ascii_case("true") || t.eq_ignore_ascii_case("false") {
        return Value::Bool(t.len() == 4);
    }
    number(t, code).or_else(|| date(t)).map_or(Value::Text(cell), |(v, f)| Value::Number(v, f))
}

/// CSV를 시트 하나짜리 .xlsx 내용으로 바꾼다.
pub fn to_xlsx(path: &Path) -> Result<Vec<u8>> {
    let rows = read(path)?;
    // 같은 열에서 007은 글자, 123은 숫자가 되면 찾기와 정렬이 어긋난다.
    let mut codes = vec![false; rows.iter().map(Vec::len).max().unwrap_or(0)];
    for (c, cell) in rows.iter().flat_map(|r| r.iter().enumerate()) {
        codes[c] |= is_code(cell);
    }
    let mut formats: HashMap<&str, Format> = HashMap::new();
    let mut wb = Workbook::new();
    let ws = wb.add_worksheet();
    ws.set_name(sheet_name(path))?;
    for (r, row) in rows.iter().enumerate() {
        for (c, cell) in row.iter().enumerate().filter(|(_, t)| !t.is_empty()) {
            let (r, at) = (u32::try_from(r)?, u16::try_from(c).context("열이 너무 많습니다")?);
            match value(cell, codes[c]) {
                Value::Text(t) => ws.write_string(r, at, t),
                Value::Bool(b) => ws.write_boolean(r, at, b),
                Value::Number(v, "General") => ws.write_number(r, at, v),
                Value::Number(v, f) => {
                    let f = formats.entry(f).or_insert_with(|| Format::new().set_num_format(f));
                    ws.write_number_with_format(r, at, v, f)
                }
            }
            .with_context(|| format!("CSV의 {} 칸을 엑셀에 담을 수 없습니다", crate::addr::cell_name(c as u32 + 1, r + 1)))?;
        }
    }
    ws.autofit();
    wb.save_to_buffer().context("엑셀 파일을 만들 수 없습니다")
}

#[cfg(test)]
mod tests {
    use super::*;

    #[test]
    fn splits_like_excel() {
        let rows = split("이름,메모\r\n홍길동,\"서울, \"\"강남\"\"\r\n2층\"\r\n,끝");
        assert_eq!(rows, [vec!["이름", "메모"], vec!["홍길동", "서울, \"강남\"\n2층"], vec!["", "끝"]]);
        assert_eq!(split("가\t나\n1,5\t2\n"), [["가", "나"], ["1,5", "2"]]);
        assert_eq!(split("가;나\n1;2"), [["가", "나"], ["1", "2"]]);
        assert_eq!(split("가\n\n나\n"), [["가"], [""], ["나"]]);
        assert_eq!(split(""), Vec::<Vec<String>>::new());
        let (utf8, utf16) = ("\u{feff}가,나", "가,나".encode_utf16().flat_map(u16::to_le_bytes));
        for b in [utf8.as_bytes().to_vec(), "가,나".into(), encoding_rs::EUC_KR.encode("가,나").0.into(), [0xff, 0xfe].into_iter().chain(utf16).collect()] {
            assert_eq!(split(&decode(&b)), [["가", "나"]]);
        }
        assert_eq!(sheet_name(Path::new("C:/a/매출[1월].csv")), "매출_1월_");
        assert_eq!(sheet_name(Path::new(&format!("{}.csv", "가".repeat(40)))).chars().count(), 31);
    }

    #[test]
    fn keeps_what_the_file_says() {
        let n = |v, f| Value::Number(v, f);
        for (s, want) in [
            ("0", n(0.0, "General")),
            ("-3.5", n(-3.5, "General")),
            (" 12 ", n(12.0, "General")),
            (".5", n(0.5, "General")),
            ("+5", n(5.0, "General")),
            ("0.30000000000000004", n(0.30000000000000004, "General")),
            ("1.5E+3", n(1500.0, "General")),
            ("1,200", n(1200.0, "#,##0")),
            ("-1,234,567.8", n(-1234567.8, "#,##0.00")),
            ("12%", n(0.12, "0%")),
            ("1.5%", n(0.015, "0.00%")),
            ("2026-01-05", n(46027.0, "yyyy-mm-dd")),
            ("2026/1/5", n(46027.0, "yyyy-mm-dd")),
            ("2026-01-05 12:00", n(46027.5, "yyyy-mm-dd hh:mm")),
            ("2026-01-05 18:00:00.000", n(46027.75, "yyyy-mm-dd hh:mm:ss")),
            ("2026-01-05 오후 6:00:00", n(46027.75, "yyyy-mm-dd hh:mm:ss")),
            ("2026-01-05 오전 12:00", n(46027.0, "yyyy-mm-dd hh:mm")),
            ("6:00", n(0.25, "h:mm")),
            ("06:00:00", n(0.25, "hh:mm:ss")),
            ("TRUE", Value::Bool(true)),
            ("false", Value::Bool(false)),
            ("=\"007\"", Value::Text("007")),
        ] {
            assert_eq!(value(s, false), want, "{s}");
        }
        for s in [
            "007", "00", "1234567890123456", "1E5", "1/2", "3-1", "12-34", "010-1234-5678", "+821012345678", "1,2,3", "12,34", "1.2.3", "5.",
            "-", "%", ",", "2026-02-30", "2026-1", "2026-01-05-3", "2026-01-05T09:30", "2026-01-05 25:00", "2026-01-05 오후 13:00", "24:00",
            "9:5", "1:2:3:4", "=1+1", " 가 ", "1200원", "1900-01-01", "가나다라마-1-1", "--5", "1 2",
        ] {
            assert_eq!(value(s, false), Value::Text(s), "{s}");
        }
        // 번호가 든 열에서는 숫자만 든 칸도 글자로 둔다.
        assert_eq!(value("123", true), Value::Text("123"));
        assert_eq!(value("1.5", true), n(1.5, "General"));
        assert!(is_code("007") && is_code("1234567890123456") && !is_code("0") && !is_code("00") && !is_code("0.5") && !is_code("100"));
    }

    #[test]
    fn converts_without_excel() {
        let dir = crate::run::TempDir::new().unwrap();
        let f = dir.0.join("회원.csv");
        std::fs::write(&f, "코드,이름,금액\n007,가,\"1,200\"\n123,나,=1+1\n").unwrap();
        let x = dir.0.join("회원.xlsx");
        std::fs::write(&x, to_xlsx(&f).unwrap()).unwrap();
        let p = crate::preview::load(&x).unwrap();
        assert_eq!(p.sheets[0].name, "회원");
        assert_eq!(p.sheets[0].rows, [["코드", "이름", "금액"], ["007", "가", "1200"], ["123", "나", "=1+1"]]);
        assert!(p.sheets[0].formulas.is_empty());
        std::fs::write(&f, "").unwrap();
        assert!(to_xlsx(&f).is_ok());
    }
}
