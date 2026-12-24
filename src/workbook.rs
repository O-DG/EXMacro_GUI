//! 표 데이터(JSON)로 새 엑셀 파일을 만든다(MCP용).

use crate::formula;
use anyhow::{Context, Result, anyhow, bail};
use rust_xlsxwriter::{ExcelDateTime, Format, Formula, Workbook, Worksheet};
use serde_json::Value as Json;

/// `[{ "name": "시트", "rows": [[…], …] }]`을 .xlsx 내용으로 바꾼다.
pub fn build(sheets: &Json) -> Result<Vec<u8>> {
    let list = sheets.as_array().filter(|l| !l.is_empty()).context("sheets에 시트를 하나 이상 넣으세요")?;
    let mut wb = Workbook::new();
    let names: Vec<&str> = list.iter().filter_map(|s| s["name"].as_str()).collect();
    let formats = [Format::new().set_num_format("yyyy-mm-dd"), Format::new().set_num_format("yyyy-mm-dd hh:mm")];
    for (i, s) in list.iter().enumerate() {
        let name = s["name"].as_str().with_context(|| format!("sheets[{i}].name이 필요합니다"))?;
        let ws = wb.add_worksheet();
        ws.set_name(name).with_context(|| {
            format!("시트 이름 '{name}'을(를) 쓸 수 없습니다(31자까지, \\ / ? * [ ] : 제외, 겹치지 않게)")
        })?;
        let empty = vec![];
        let rows = match &s["rows"] {
            Json::Null => &empty,
            r => r.as_array().with_context(|| format!("sheets[{i}].rows는 행의 배열이어야 합니다"))?,
        };
        for (r, row) in rows.iter().enumerate() {
            let row = row.as_array().with_context(|| format!("sheets[{i}].rows[{r}]는 칸의 배열이어야 합니다"))?;
            for (c, v) in row.iter().enumerate() {
                write(ws, r as u32, u16::try_from(c)?, v, &formats, &names)
                    .with_context(|| format!("'{name}' 시트의 {} 셀", crate::addr::cell_name(c as u32 + 1, r as u32 + 1)))?;
            }
        }
        ws.autofit();
    }
    wb.save_to_buffer().context("엑셀 파일을 만들 수 없습니다")
}

fn write(ws: &mut Worksheet, r: u32, c: u16, v: &Json, [date, time]: &[Format; 2], sheets: &[&str]) -> Result<()> {
    match v {
        Json::Null => {}
        Json::Bool(b) => {
            ws.write_boolean(r, c, *b)?;
        }
        Json::Number(n) => {
            ws.write_number(r, c, n.as_f64().context("숫자가 너무 큽니다")?)?;
        }
        // Excel에서 열면 계산된다. 그 전에 읽은 값이 결과로 보이지 않게 표시해 둔다.
        Json::String(s) if s.starts_with('=') && s.len() > 1 => {
            let (f, array) = formula::for_file(&formula::quote(s, sheets.iter().copied())).map_err(|e| anyhow!("{e}: {s}"))?;
            let f = Formula::new(f).set_result("(계산 전)");
            if array { ws.write_dynamic_formula(r, c, f)? } else { ws.write_formula(r, c, f)? };
        }
        Json::String(s) => {
            let day = chrono::NaiveDate::parse_from_str(s, "%Y-%m-%d").is_ok() && s.len() == 10;
            let at = chrono::NaiveDateTime::parse_from_str(s, "%Y-%m-%d %H:%M").is_ok() && s.len() == 16;
            if day || at {
                let f = if day { date } else { time };
                ws.write_datetime_with_format(r, c, ExcelDateTime::parse_from_str(s)?, f)?;
            } else if !s.is_empty() {
                ws.write_string(r, c, s)?;
            }
        }
        Json::Object(o) if o.len() == 1 && o.contains_key("text") => {
            ws.write_string(r, c, o["text"].as_str().context("text는 글자여야 합니다")?)?;
        }
        _ => bail!("칸에는 숫자, 글자, true/false, null, {{\"text\": \"…\"}}만 넣을 수 있습니다: {v}"),
    }
    Ok(())
}

#[cfg(test)]
mod tests {
    use super::*;
    use serde_json::json;

    #[test]
    fn values_keep_their_types() {
        let b = build(&json!([
            { "name": "가", "rows": [["코드", "날짜", "값"], ["00123", "2026-01-31", 1.5], [{ "text": "=1" }, "2026-01-31 09:30", "=C2*2"], [null, true, ""]] },
            { "name": "나" }
        ]))
        .unwrap();
        let f = std::env::temp_dir().join(format!("exmacro-wb-{}.xlsx", std::process::id()));
        std::fs::write(&f, b).unwrap();
        let p = crate::preview::load(&f).unwrap();
        std::fs::remove_file(&f).unwrap();
        assert_eq!(p.sheets[0].rows[1], ["00123", "2026-01-31", "1.5"]);
        assert_eq!(p.sheets[0].rows[2], ["=1", "2026-01-31 09:30", "(계산 전)"]);
        assert_eq!(p.sheets[0].rows[3], ["", "true", ""]);
        assert_eq!(p.sheets[0].formulas, [("C3".to_string(), "=C2*2".to_string())]);
        assert_eq!(p.sheets[1].total_rows, 0);
        for bad in [json!([]), json!([{ "rows": [] }]), json!([{ "name": "a/b" }]), json!([{ "name": "a", "rows": [[{ "x": 1 }]] }])] {
            assert!(build(&bad).is_err(), "{bad}");
        }
        let e = build(&json!([{ "name": "가", "rows": [[1, "=SUM(A1;A2)"]] }])).unwrap_err();
        assert_eq!(format!("{e:#}"), "'가' 시트의 B1 셀: 수식의 값은 쌍반점(;)이 아니라 쉼표(,)로 나누세요: =SUM(A1;A2)");
    }
}
