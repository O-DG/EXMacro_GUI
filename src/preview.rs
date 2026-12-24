//! 대상 엑셀 파일의 시트와 앞부분 데이터를 읽어 화면에 보여 준다.

use crate::addr::{RangeSpec, parse_range};
use crate::{csv, formula, loose, xlsx};
use anyhow::{Context, Result};
use calamine::{Data, Range, Reader, Sheets, open_workbook_auto};
use std::collections::{HashMap, HashSet};
use std::path::{Path, PathBuf};

/// 화면에 보여 줄 만큼만 담는다.
pub const MAX_ROWS: usize = 200;
pub const MAX_COLS: usize = 40;
/// 고를 수 있게 보여 줄 값의 수
pub const MAX_VALUES: usize = 50;

#[derive(Debug, Clone, Default)]
pub struct SheetPreview {
    pub name: String,
    /// A1부터 시작하는 표시용 글자
    pub rows: Vec<Vec<String>>,
    pub total_rows: usize,
    pub total_cols: usize,
    /// 사용자가 정한 제목 행(1부터). 0이면 짐작한다.
    pub head: usize,
    /// 표가 나란히 있는 시트에서 사용자가 고른 표의 열(0부터). 없으면 본표로 보이는 것을 쓴다.
    pub near: Option<usize>,
    /// 앞부분에 든 수식: (셀, 수식). 흘러넘쳐 채운 자리는 첫 칸만 적는다.
    pub formulas: Vec<(String, String)>,
    /// 오류 값이 든 셀(#REF! 등) 전체: (셀, 오류)
    pub errors: Vec<(String, String)>,
    /// 앞부분에서, 숫자나 날짜로 읽히지만 글자로 저장된 칸: (행, 열) 0부터
    pub typed: HashSet<(usize, usize)>,
    /// 화면에 담지 못한 행까지 보고 적어 둔 열마다의 성질
    pub notes: Vec<Note>,
    /// 화면에 담지 못한 행에 든 서로 다른 값. 열마다 `MAX_VALUES`개보다 많으면 거기까지만 담는다.
    pub more: Vec<Vec<String>>,
    /// Ctrl+T로 만든 표의 자리
    pub lists: Vec<RangeSpec>,
    /// 수식 하나의 결과가 흘러넘쳐 채운 자리(`A2:F41`)
    pub spills: Vec<String>,
}

/// 열 하나를 끝까지 보고 안 것. `below`가 붙은 것은 화면에 담지 못한 행의 이야기다.
#[derive(Debug, Clone, Copy, Default, PartialEq)]
pub struct Note {
    /// 내용이 있는 칸의 수와, 그 가운데 마지막 행(1부터)
    pub below: usize,
    pub last: usize,
    /// 숫자나 날짜가 글자로 저장되어 있다.
    pub numbers_below: bool,
    pub dates_below: bool,
    /// 날짜가 20260105 같은 숫자로 저장되어 있다. 금액일 수도 있다.
    pub packed_below: bool,
    /// 찾기 함수가 있는 그대로 찾지 못하는 글자가 있다. 모든 행에서 본다.
    pub odd: bool,
}

impl SheetPreview {
    pub fn note(&self, col: usize) -> Note {
        self.notes.get(col).copied().unwrap_or_default()
    }

    /// 칸 하나에서 안 것을 적는다. `stored`면 글자로 저장된 칸이다.
    pub(crate) fn see(&mut self, row: usize, col: usize, t: &str, stored: bool) {
        if self.notes.len() <= col {
            self.notes.resize(col + 1, Note::default());
            self.more.resize(col + 1, vec![]);
        }
        let n = &mut self.notes[col];
        n.odd |= stored && loose::is_odd(t);
        if row >= MAX_ROWS {
            if !t.trim().is_empty() {
                (n.below, n.last) = (n.below + 1, n.last.max(row + 1));
                let values = &mut self.more[col];
                if values.len() <= MAX_VALUES && !values.iter().any(|v| v == t) {
                    values.push(t.into());
                }
            }
            n.numbers_below |= stored && !n.numbers_below && loose::number(t).is_some();
            n.dates_below |= stored && !n.dates_below && loose::date(t).is_some();
            n.packed_below |= !stored && loose::packed_date(t);
        }
    }
}

#[derive(Debug, Clone, Default)]
pub struct Preview {
    pub path: PathBuf,
    pub sheets: Vec<SheetPreview>,
}

impl Preview {
    pub fn sheet_names(&self) -> impl Iterator<Item = &str> {
        self.sheets.iter().map(|s| s.name.as_str())
    }
}

fn show(d: &Data) -> String {
    match d {
        Data::Empty => String::new(),
        Data::DateTime(t) => t.as_datetime().map_or_else(
            || t.to_string(),
            |t| {
                let f = if t.time() == chrono::NaiveTime::MIN { "%Y-%m-%d" } else { "%Y-%m-%d %H:%M" };
                t.format(f).to_string()
            },
        ),
        d => d.to_string(),
    }
}

/// 시트 하나에서 실행 뒤에 달라진 칸
#[derive(Debug, Clone, Default)]
pub struct Changes {
    pub count: usize,
    /// 화면에 보이는 칸 가운데 달라진 것: (열, 행)
    pub shown: HashSet<(u32, u32)>,
}

/// 실행 전과 뒤의 파일을 읽고, 뒤 파일의 시트마다 달라진 칸을 찾는다.
pub fn compare(before: &Path, after: &Path) -> Result<(Preview, Preview, Vec<Changes>)> {
    let mut old = HashMap::new();
    let b = read(before, |name, rng| {
        old.insert(name.to_string(), rng);
    })?;
    let mut changes = vec![];
    let a = read(after, |name, new| {
        let old = old.remove(name).unwrap_or_default();
        let (rows, cols) = [&old, &new].iter().filter_map(|r| r.end()).fold((0, 0), |m, e| (m.0.max(e.0 + 1), m.1.max(e.1 + 1)));
        let mut c = Changes::default();
        for at in (0..rows).flat_map(|r| (0..cols).map(move |c| (r, c))) {
            let value = |r: &Range<Data>| r.get_value(at).cloned().unwrap_or_default();
            if value(&old) != value(&new) {
                c.count += 1;
                if (at.0 as usize) < MAX_ROWS && (at.1 as usize) < MAX_COLS {
                    c.shown.insert((at.1 + 1, at.0 + 1));
                }
            }
        }
        changes.push(c);
    })?;
    Ok((b, a, changes))
}

/// 적용할 때와 같은 이름의 시트 하나로 보여 준다.
fn load_csv(path: &Path) -> Result<Preview> {
    let rows = csv::read(path)?;
    let (total_rows, total_cols) = (rows.len(), rows.iter().map(Vec::len).max().unwrap_or(0));
    let cells = rows.iter().take(MAX_ROWS).enumerate().flat_map(|(r, row)| row.iter().take(MAX_COLS).enumerate().map(move |(c, t)| (r, c, t)));
    let typed = cells.filter(|(_, _, t)| csv::stays_text(t)).map(|(r, c, _)| (r, c)).collect();
    let show = |r: &Vec<String>| r.iter().take(MAX_COLS).map(|c| csv::shown(c).to_string()).collect();
    let shown = rows.iter().take(MAX_ROWS).map(show).collect();
    let mut sheet = SheetPreview { name: csv::sheet_name(path), rows: shown, total_rows, total_cols, typed, ..Default::default() };
    for (r, row) in rows.iter().enumerate() {
        for (c, t) in row.iter().enumerate().take(MAX_COLS) {
            sheet.see(r, c, csv::shown(t), csv::is_text(t));
        }
    }
    Ok(Preview { path: path.to_path_buf(), sheets: vec![sheet] })
}

pub fn load(path: &Path) -> Result<Preview> {
    if path.extension().is_some_and(|e| e.eq_ignore_ascii_case("csv")) {
        return load_csv(path);
    }
    read(path, |_, _| {})
}

fn read(path: &Path, mut each: impl FnMut(&str, Range<Data>)) -> Result<Preview> {
    let mut wb: Sheets<_> = open_workbook_auto(path).context("엑셀 파일을 읽을 수 없습니다")?;
    let mut places = std::fs::File::open(path).map(|f| xlsx::places(std::io::BufReader::new(f))).unwrap_or_default();
    let mut sheets = Vec::new();
    for name in wb.sheet_names().to_vec() {
        let Ok(rng) = wb.worksheet_range(&name) else { continue };
        let (total_rows, total_cols) = rng.end().map_or((0, 0), |(r, c)| (r as usize + 1, c as usize + 1));
        let mut typed = HashSet::new();
        let mut one = |r: usize, c: usize| {
            let v = rng.get_value((r as u32, c as u32));
            if matches!(v, Some(Data::String(t)) if loose::is_typed(t)) {
                typed.insert((r, c));
            }
            v.map(show).unwrap_or_default()
        };
        let rows = (0..total_rows.min(MAX_ROWS)).map(|r| (0..total_cols.min(MAX_COLS)).map(|c| one(r, c)).collect()).collect();
        let cell = |r: usize, c: usize| crate::addr::cell_name(c as u32 + 1, r as u32 + 1);
        let (r0, c0) = rng.start().map_or((0, 0), |(r, c)| (r as usize, c as usize));
        let errors = rng
            .used_cells()
            .filter(|(_, _, v)| matches!(v, Data::Error(_)))
            .map(|(r, c, v)| (cell(r0 + r, c0 + c), v.to_string()))
            .collect();
        let xlsx::Places { tables, spills } = places.remove(&name).unwrap_or_default();
        let filled: Vec<RangeSpec> = spills.iter().filter_map(|r| parse_range(r)).collect();
        // 넘친 칸마다 첫 칸의 수식이 되풀이되어 읽힌다.
        let spilled = |r: usize, c: usize| {
            let (row1, col1) = (r as u32 + 1, c as u32 + 1);
            let at = RangeSpec { col1, row1, col2: Some(col1), row2: Some(row1) };
            filled.iter().any(|s| (s.row1, s.col1) != (row1, col1) && s.overlaps(&at))
        };
        let formulas = wb.worksheet_formula(&name).map_or_else(
            |_| vec![],
            |f| {
                let (r0, c0) = f.start().map_or((0, 0), |(r, c)| (r as usize, c as usize));
                f.used_cells()
                    .filter(|(r, c, v)| r0 + r < MAX_ROWS && !v.is_empty() && !spilled(r0 + r, c0 + c))
                    .map(|(r, c, v)| (cell(r0 + r, c0 + c), formula::shown(&format!("={}", v.trim_start_matches('=')))))
                    .collect()
            },
        );
        let lists = tables.iter().filter_map(|r| parse_range(r)).collect();
        let mut sheet = SheetPreview { name, rows, total_rows, total_cols, formulas, errors, typed, lists, spills, ..Default::default() };
        for (r, c, v) in rng.used_cells().filter(|(_, c, _)| c0 + c < MAX_COLS) {
            match v {
                Data::String(t) => sheet.see(r0 + r, c0 + c, t, true),
                v if r0 + r >= MAX_ROWS => sheet.see(r0 + r, c0 + c, &show(v), false),
                _ => {}
            }
        }
        each(&sheet.name, rng);
        sheets.push(sheet);
    }
    Ok(Preview { path: path.to_path_buf(), sheets })
}

#[cfg(test)]
mod tests {
    use super::*;

    #[test]
    fn reads_formulas_as_typed_and_once_per_spill() {
        let mut wb = rust_xlsxwriter::Workbook::new();
        let ws = wb.add_worksheet();
        for r in 0..4 {
            ws.write_number(r, 0, f64::from(r)).unwrap();
            ws.write_number(r, 2, f64::from(r)).unwrap();
        }
        ws.write_dynamic_array_formula(0, 2, 3, 2, "=SORT(A1:A4)").unwrap();
        ws.write_formula(0, 4, "=SUM(C1:C4)").unwrap();
        ws.write_formula(1, 4, "=MAXIFS(A1:A4,A1:A4,\">1\")").unwrap();
        let dir = crate::run::TempDir::new().unwrap();
        let f = dir.0.join("수식.xlsx");
        wb.save(&f).unwrap();
        let p = load(&f).unwrap();
        let want = [("C1", "=SORT(A1:A4)"), ("E1", "=SUM(C1:C4)"), ("E2", "=MAXIFS(A1:A4,A1:A4,\">1\")")];
        assert_eq!(p.sheets[0].formulas, want.map(|(c, f)| (c.to_string(), f.to_string())));
        assert_eq!(p.sheets[0].spills, ["C1:C4"]);
    }

    #[test]
    fn loads_csv() {
        let dir = crate::run::TempDir::new().unwrap();
        let f = dir.0.join("매출.csv");
        for bytes in ["지점,금액\n=\"서울\",100\n".as_bytes().to_vec(), encoding_rs::EUC_KR.encode("지점,금액\n서울,100\n").0.into_owned()] {
            std::fs::write(&f, bytes).unwrap();
            let p = load(&f).unwrap();
            assert_eq!((p.sheets[0].name.as_str(), p.sheets[0].total_rows, p.sheets[0].total_cols), ("매출", 2, 2));
            assert_eq!(p.sheets[0].rows[1], ["서울", "100"]);
        }
    }

    #[test]
    fn marks_numbers_and_dates_stored_as_text() {
        use crate::sample::{Cell::*, SampleSheet, build};
        let dir = crate::run::TempDir::new().unwrap();
        let (x, c) = (dir.0.join("a.xlsx"), dir.0.join("a.csv"));
        let rows = vec![vec![T("일자"), T("금액"), T("번호")], vec![T("2026.1.5"), T("1,200원"), T("007")], vec![D("2026-01-06"), N(5.0), T("A-1")]];
        std::fs::write(&x, build(&[SampleSheet { name: "표", rows }]).unwrap()).unwrap();
        // CSV의 2026-01-06과 1,200은 적용할 때 진짜 값이 된다.
        std::fs::write(&c, "일자,금액,번호\n2026.1.5,\"1,200원\",007\n2026-01-06,\"1,200\",=\"12\"\n").unwrap();
        for (f, more) in [(&x, vec![]), (&c, vec![(2, 2)])] {
            let typed = &load(f).unwrap().sheets[0].typed;
            assert_eq!(*typed, HashSet::from_iter([(1, 0), (1, 1)].into_iter().chain(more)), "{}", f.display());
        }
    }

    #[test]
    fn looks_below_the_shown_rows() {
        use crate::sample::{Cell::*, SampleSheet, build};
        let dir = crate::run::TempDir::new().unwrap();
        let (x, c) = (dir.0.join("a.xlsx"), dir.0.join("a.csv"));
        let mut rows = vec![vec![T("품명"), T("금액"), T("일자"), T("비고")]];
        rows.extend((1..MAX_ROWS).map(|_| vec![T("볼트"), N(1.0), D("2026-01-05")]));
        rows.push(vec![T("M8*20"), T("1,200원"), T("2026.1.6"), T("늦은 메모")]);
        std::fs::write(&x, build(&[SampleSheet { name: "표", rows }]).unwrap()).unwrap();
        let line = format!("품명,금액,일자,비고\n{}M8*20,\"1,200원\",2026.1.6,늦은 메모\n", "볼트,1,2026-01-05,\n".repeat(MAX_ROWS - 1));
        std::fs::write(&c, line).unwrap();
        for f in [x, c] {
            let s = load(&f).unwrap().sheets.remove(0);
            let below = Note { below: 1, last: MAX_ROWS + 1, ..Default::default() };
            let want = [Note { odd: true, ..below }, Note { numbers_below: true, ..below }, Note { dates_below: true, ..below }, below];
            assert_eq!(s.notes, want, "{}", f.display());
            assert!(s.typed.is_empty() && s.rows.len() == MAX_ROWS && s.note(9) == Note::default());
            assert_eq!(s.more, [["M8*20"], ["1,200원"], ["2026.1.6"], ["늦은 메모"]], "{}", f.display());
        }
    }

    #[test]
    fn finds_changed_cells() {
        use crate::sample::{Cell::*, SampleSheet, build};
        let dir = crate::run::TempDir::new().unwrap();
        let write = |name: &str, sheets: &[SampleSheet]| {
            let f = dir.0.join(name);
            std::fs::write(&f, build(sheets).unwrap()).unwrap();
            f
        };
        let a = write("a.xlsx", &[SampleSheet { name: "표", rows: vec![vec![T("이름"), T("수")], vec![T("가"), N(1.0)], vec![T("나"), N(2.0)]] }]);
        let b = write("b.xlsx", &[
            SampleSheet { name: "표", rows: vec![vec![T("이름"), T("수")], vec![T("나"), N(2.0)]] },
            SampleSheet { name: "새 시트", rows: vec![vec![E, T("합계")]] },
        ]);
        let (before, after, c) = compare(&a, &b).unwrap();
        assert_eq!((before.sheets.len(), after.sheets.len()), (1, 2));
        assert_eq!((c[0].count, c[1].count), (4, 1));
        assert!(c[0].shown.contains(&(1, 2)) && c[0].shown.contains(&(2, 3)) && !c[0].shown.contains(&(1, 1)));
        assert!(c[1].shown.contains(&(2, 1)));
    }
}
