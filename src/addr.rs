//! A1 표기 주소 해석.
//!
//! 지원 형태: `A1`, `A1:D10`, `A:D`(1행~마지막 행), `A2:D`(2행~마지막 행), `*`(A1~마지막 셀).

pub const MAX_COL: u32 = 16384;
pub const MAX_ROW: u32 = 1_048_576;

#[derive(Debug, Clone, Copy, PartialEq, Eq)]
pub struct RangeSpec {
    pub col1: u32,
    pub row1: u32,
    /// `None`이면 데이터의 마지막 열까지
    pub col2: Option<u32>,
    /// `None`이면 데이터의 마지막 행까지
    pub row2: Option<u32>,
}

impl RangeSpec {
    /// 실행 시점에 마지막 행/열을 찾아야 하는 범위인가?
    pub fn is_open(&self) -> bool {
        self.col2.is_none() || self.row2.is_none()
    }
    pub fn is_single_cell(&self) -> bool {
        self.col2 == Some(self.col1) && self.row2 == Some(self.row1)
    }
    pub fn contains_col(&self, col: u32) -> bool {
        col >= self.col1 && self.col2.is_none_or(|c| col <= c)
    }
    /// 겹치는 칸이 있는가?
    pub fn overlaps(&self, o: &RangeSpec) -> bool {
        let end = |x: Option<u32>| x.unwrap_or(u32::MAX);
        self.col1 <= end(o.col2) && o.col1 <= end(self.col2) && self.row1 <= end(o.row2) && o.row1 <= end(self.row2)
    }
}

pub fn col_to_num(s: &str) -> Option<u32> {
    if s.is_empty() || s.len() > 3 {
        return None;
    }
    let mut n = 0u32;
    for b in s.bytes() {
        if !b.is_ascii_alphabetic() {
            return None;
        }
        n = n * 26 + (b.to_ascii_uppercase() - b'A' + 1) as u32;
    }
    (n <= MAX_COL).then_some(n)
}

pub fn num_to_col(mut n: u32) -> String {
    let mut out = Vec::new();
    while n > 0 {
        n -= 1;
        out.push(b'A' + (n % 26) as u8);
        n /= 26;
    }
    out.reverse();
    String::from_utf8(out).unwrap_or_default()
}

pub fn cell_name(col: u32, row: u32) -> String {
    format!("{}{}", num_to_col(col), row)
}

/// `B12` → (2, Some(12)), `B` → (2, None)
fn split_cell(s: &str) -> Option<(u32, Option<u32>)> {
    let pos = s.find(|c: char| !c.is_ascii_alphabetic()).unwrap_or(s.len());
    let col = col_to_num(&s[..pos])?;
    let rest = &s[pos..];
    if rest.is_empty() {
        return Some((col, None));
    }
    if !rest.bytes().all(|b| b.is_ascii_digit()) {
        return None;
    }
    let row: u32 = rest.parse().ok()?;
    (1..=MAX_ROW).contains(&row).then_some((col, Some(row)))
}

pub fn parse_range(input: &str) -> Option<RangeSpec> {
    let s: String = input.chars().filter(|c| !c.is_whitespace() && *c != '$').collect();
    if s == "*" {
        return Some(RangeSpec { col1: 1, row1: 1, col2: None, row2: None });
    }
    match s.split_once(':') {
        None => match split_cell(&s)? {
            (c, Some(r)) => Some(RangeSpec { col1: c, row1: r, col2: Some(c), row2: Some(r) }),
            _ => None,
        },
        Some((a, b)) => {
            let (c1, r1) = split_cell(a)?;
            let (c2, r2) = split_cell(b)?;
            let (col1, col2) = (c1.min(c2), c1.max(c2));
            let (row1, row2) = match (r1, r2) {
                (Some(x), Some(y)) => (x.min(y), Some(x.max(y))),
                (Some(x), None) => (x, None),
                (None, None) => (1, None),
                (None, Some(_)) => return None,
            };
            Some(RangeSpec { col1, row1, col2: Some(col2), row2 })
        }
    }
}

pub fn parse_cell(input: &str) -> Option<(u32, u32)> {
    let r = parse_range(input)?;
    r.is_single_cell().then_some((r.col1, r.row1))
}

/// `"A, C:E"` → [1, 3, 4, 5]. 잘못 적은 넓은 범위는 받지 않는다.
pub fn parse_cols(input: &str) -> Option<Vec<u32>> {
    let one = |s: &str| {
        let (a, b) = s.split_once(':').unwrap_or((s, s));
        let (a, b) = (col_to_num(a.trim())?, col_to_num(b.trim())?);
        (a.abs_diff(b) < 1000).then(|| (a.min(b)..=a.max(b)).collect())
    };
    input.split(',').map(one).collect::<Option<Vec<Vec<u32>>>>().map(|v| v.concat())
}

#[cfg(test)]
mod tests {
    use super::*;

    #[test]
    fn columns_round_trip() {
        for n in 1..=MAX_COL {
            assert_eq!(col_to_num(&num_to_col(n)), Some(n));
        }
        assert_eq!(num_to_col(28), "AB");
        assert_eq!(col_to_num("XFE"), None);
    }

    #[test]
    fn ranges() {
        assert!(parse_range("$B$2").unwrap().is_single_cell());
        let r = parse_range("d10:a1").unwrap();
        assert_eq!((r.col1, r.row1, r.col2, r.row2), (1, 1, Some(4), Some(10)));
        let r = parse_range("A2:D").unwrap();
        assert_eq!((r.row1, r.row2), (2, None));
        assert!(parse_range("A:C").unwrap().is_open());
        assert_eq!(parse_range("*").unwrap().col2, None);
        for bad in ["", "1A", "A", "A0", "A:B3", "가1", "A1:B2:C3", "A1048577"] {
            assert!(parse_range(bad).is_none(), "{bad}");
        }
    }
}
