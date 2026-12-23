//! 대상 엑셀 파일의 시트와 앞부분 데이터를 읽어 화면에 보여 준다.

use anyhow::{Context, Result};
use calamine::{Data, Reader, Sheets, open_workbook_auto};
use std::path::{Path, PathBuf};

const MAX_ROWS: usize = 200;
const MAX_COLS: usize = 40;

#[derive(Debug, Clone, Default)]
pub struct SheetPreview {
    pub name: String,
    /// A1부터 시작하는 표시용 글자
    pub rows: Vec<Vec<String>>,
    pub total_rows: usize,
    pub total_cols: usize,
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

pub fn load(path: &Path) -> Result<Preview> {
    let mut wb: Sheets<_> = open_workbook_auto(path).context("엑셀 파일을 읽을 수 없습니다")?;
    let mut sheets = Vec::new();
    for name in wb.sheet_names().to_vec() {
        let Ok(rng) = wb.worksheet_range(&name) else { continue };
        let (total_rows, total_cols) = rng.end().map_or((0, 0), |(r, c)| (r as usize + 1, c as usize + 1));
        let rows = (0..total_rows.min(MAX_ROWS))
            .map(|r| {
                (0..total_cols.min(MAX_COLS))
                    .map(|c| rng.get_value((r as u32, c as u32)).map(show).unwrap_or_default())
                    .collect()
            })
            .collect();
        sheets.push(SheetPreview { name, rows, total_rows, total_cols });
    }
    Ok(Preview { path: path.to_path_buf(), sheets })
}
