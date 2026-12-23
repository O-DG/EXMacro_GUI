//! 템플릿을 바로 시험해 볼 샘플 통합 문서 만들기

use anyhow::Result;
use rust_xlsxwriter::{ExcelDateTime, Format, Workbook};

#[derive(Debug, Clone, Copy, PartialEq)]
pub enum Cell {
    T(&'static str),
    N(f64),
    /// yyyy-mm-dd
    D(&'static str),
    E,
    /// 바로 위 칸과 병합
    M,
}

#[derive(Debug, Clone)]
pub struct SampleSheet {
    pub name: &'static str,
    pub rows: Vec<Vec<Cell>>,
}

/// 시트가 없으면 빈 시트 하나를 가진 문서를 만든다.
pub fn build(sheets: &[SampleSheet]) -> Result<Vec<u8>> {
    let mut wb = Workbook::new();
    let date = Format::new().set_num_format("yyyy-mm-dd");
    for s in sheets {
        let ws = wb.add_worksheet();
        ws.set_name(s.name)?;
        for (r, row) in s.rows.iter().enumerate() {
            for (c, v) in row.iter().enumerate() {
                let (r, c) = (r as u32, c as u16);
                match v {
                    Cell::T(t) => ws.write_string(r, c, *t)?,
                    Cell::N(n) => ws.write_number(r, c, *n)?,
                    // 기본 너비에서는 날짜가 ####로 보인다.
                    Cell::D(d) => ws
                        .set_column_width(c, 11)?
                        .write_datetime_with_format(r, c, ExcelDateTime::parse_from_str(d)?, &date)?,
                    Cell::E | Cell::M => ws,
                };
            }
        }
        for (r, row) in s.rows.iter().enumerate() {
            for (c, v) in row.iter().enumerate() {
                let merged = s.rows[r + 1..].iter().take_while(|x| x.get(c) == Some(&Cell::M)).count();
                if let (Cell::T(t), true) = (v, merged > 0) {
                    ws.merge_range(r as u32, c as u16, (r + merged) as u32, c as u16, t, &Format::new())?;
                }
            }
        }
    }
    if sheets.is_empty() {
        wb.add_worksheet();
    }
    Ok(wb.save_to_buffer()?)
}
