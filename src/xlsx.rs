//! xlsx/xlsm 파일에 VBA 모듈을 넣는다. Excel이 없어도 되고 보안 설정도 바꾸지 않는다.

use crate::vba::project::{DocKind, VbaProject};
use anyhow::{Context, Result, bail};
use quick_xml::{Reader, events::Event};
use std::collections::{BTreeMap, HashSet};
use std::io::{Cursor, Read, Seek, Write};
use zip::{ZipArchive, ZipWriter, write::SimpleFileOptions};

const VBA_REL: &str = "http://schemas.microsoft.com/office/2006/relationships/vbaProject";
const VBA_TYPE: &str = "application/vnd.ms-office.vbaProject";

#[derive(Debug, Default)]
pub struct InjectReport {
    pub had_vba: bool,
    pub replaced_module: bool,
    pub signature_removed: bool,
}

pub struct Injected {
    pub bytes: Vec<u8>,
    pub report: InjectReport,
    /// 파일에 실제로 들어간 코드의 글자 집합(함수 이름 변환에 필요)
    pub codepage: u16,
}

fn read_part<R: Read + Seek>(z: &mut ZipArchive<R>, name: &str) -> Result<Vec<u8>> {
    let mut f = z.by_name(name).with_context(|| format!("엑셀 파일 안에 {name}이(가) 없습니다"))?;
    let mut v = Vec::new();
    f.read_to_end(&mut v)?;
    if v.starts_with(&[0xEF, 0xBB, 0xBF]) {
        v.drain(..3);
    }
    Ok(v)
}

fn local(name: &str) -> &str {
    name.rsplit(':').next().unwrap_or(name)
}

/// 루트 바로 아래의 요소 하나: 시작 태그의 바이트 위치와 속성
struct Child {
    name: String,
    /// 시작 태그 `<`의 위치
    start: usize,
    attrs: BTreeMap<String, String>,
    /// 접두사까지 포함한 태그 이름의 길이
    raw_name_len: usize,
}

struct Head {
    /// 루트 시작 태그가 끝난 위치
    body: usize,
    prefix: String,
    children: Vec<Child>,
}

/// 루트의 자식 요소를 앞에서부터 읽는다. `stop`이 참을 돌려주면 멈춘다(큰 시트를 끝까지 읽지 않기 위해).
fn scan(xml: &[u8], stop: impl Fn(&Child) -> bool) -> Result<Head> {
    let mut rd = Reader::from_str(std::str::from_utf8(xml).context("UTF-8이 아닌 XML입니다")?);
    let mut depth = 0usize;
    let mut head = Head { body: 0, prefix: String::new(), children: vec![] };
    loop {
        let at = rd.buffer_position() as usize;
        let ev = rd.read_event().context("엑셀 파일의 XML을 읽을 수 없습니다")?;
        let (e, open) = match &ev {
            Event::Start(e) => (e, true),
            Event::Empty(e) => (e, false),
            Event::End(_) => {
                depth = depth.saturating_sub(1);
                continue;
            }
            Event::Eof => return Ok(head),
            _ => continue,
        };
        let raw = e.name().0.to_string();
        if depth == 0 {
            head.body = rd.buffer_position() as usize;
            head.prefix = raw.rfind(':').map_or(String::new(), |p| raw[..=p].to_string());
        } else if depth == 1 {
            // 이벤트 시작 위치가 태그의 '<'다.
            let c = Child {
                name: local(&raw).to_string(),
                start: at,
                attrs: attrs_of(e),
                raw_name_len: raw.len(),
            };
            let done = stop(&c);
            head.children.push(c);
            if done {
                return Ok(head);
            }
        }
        if open {
            depth += 1;
        }
    }
}

fn splice(xml: &mut Vec<u8>, at: usize, s: &str) {
    xml.splice(at..at, s.bytes());
}

/// `parent_name` 요소에 codeName이 없으면 넣는다. 이미 있으면 그 값을 돌려준다.
fn ensure_code_name(xml: &mut Vec<u8>, tag: &str, before: &[&str], want: &str) -> Result<String> {
    let head = scan(xml, |c| c.name == tag || !before.contains(&c.name.as_str()))?;
    if let Some(c) = head.children.iter().find(|c| c.name == tag) {
        if let Some(n) = c.attrs.get("codeName").filter(|n| !n.is_empty()) {
            return Ok(n.clone());
        }
        splice(xml, c.start + 1 + c.raw_name_len, &format!(" codeName=\"{want}\""));
    } else {
        let at = head.children.iter().find(|c| !before.contains(&c.name.as_str())).map_or(head.body, |c| c.start);
        splice(xml, at, &format!("<{}{tag} codeName=\"{want}\"/>", head.prefix));
    }
    Ok(want.to_string())
}

/// rels 파일의 Target을 zip 안의 경로로 바꾼다.
fn resolve(base_dir: &str, target: &str) -> String {
    if let Some(t) = target.strip_prefix('/') {
        return t.to_string();
    }
    let mut parts: Vec<&str> = base_dir.split('/').filter(|s| !s.is_empty()).collect();
    for s in target.split('/') {
        match s {
            ".." => {
                parts.pop();
            }
            "." | "" => {}
            s => parts.push(s),
        }
    }
    parts.join("/")
}

fn children_of(xml: &[u8], stop_never: bool) -> Result<Head> {
    scan(xml, |_| !stop_never)
}

/// `tag` 요소들의 속성. `<sheets>` 안쪽의 시트처럼 루트의 자식이 아닌 것과 루트를 읽을 때 쓴다.
fn attributes(xml: &[u8], tag: &str) -> Result<Vec<BTreeMap<String, String>>> {
    let mut rd = Reader::from_str(std::str::from_utf8(xml).context("UTF-8이 아닌 XML입니다")?);
    let mut out = vec![];
    loop {
        match rd.read_event()? {
            Event::Start(e) | Event::Empty(e) if local(e.name().0) == tag => out.push(attrs_of(&e)),
            Event::Eof => return Ok(out),
            _ => {}
        }
    }
}

fn attrs_of(e: &quick_xml::events::BytesStart) -> BTreeMap<String, String> {
    let mut attrs = BTreeMap::new();
    for a in e.attributes().with_checks(false).flatten() {
        let v = a.value.into_owned();
        let v = quick_xml::escape::unescape(&v).map(|c| c.into_owned()).unwrap_or(v);
        attrs.insert(a.key.0.to_string(), v);
    }
    attrs
}

/// 통합 문서의 시트 목록: (이름, rId)
fn sheet_rids(workbook: &[u8]) -> Result<Vec<(String, String)>> {
    let one = |a: BTreeMap<String, String>| {
        let id = a.iter().find(|(k, _)| local(k) == "id" && k.contains(':'))?.1.clone();
        Some((a.get("name").cloned().unwrap_or_default(), id))
    };
    Ok(attributes(workbook, "sheet")?.into_iter().filter_map(one).collect())
}

/// 시트에서 따로 다뤄야 하는 자리(`A3:F9`)
#[derive(Debug, Default, PartialEq)]
pub struct Places {
    /// Ctrl+T로 만든 표
    pub tables: Vec<String>,
    /// 수식 하나의 결과가 흘러넘쳐 채운 칸들(=FILTER, =UNIQUE 등)
    pub spills: Vec<String>,
}

/// 여러 칸을 채우는 수식의 자리: `<f t="array" ref="A2:F41">`
fn spills(sheet: &[u8]) -> Vec<String> {
    let xml = std::str::from_utf8(sheet).unwrap_or_default();
    let one = |f: &str| {
        let head = &f[..f.find('>')?];
        let range = head.split_once(" ref=\"")?.1.split_once('"')?.0;
        (head.contains("t=\"array\"") && range.contains(':')).then(|| range.to_string())
    };
    xml.split("<f").skip(1).filter_map(one).collect()
}

/// 시트마다의 `Places`. 그런 자리가 없거나 읽을 수 없는 형식이면 비어 있다.
pub fn places(file: impl Read + Seek) -> BTreeMap<String, Places> {
    let read = || -> Option<BTreeMap<String, Places>> {
        let mut z = ZipArchive::new(file).ok()?;
        // 흘러넘치는 수식이 있는 파일에는 metadata.xml이 있다. 큰 시트를 한 번 더 읽는 것은 그때만 한다.
        let dynamic = z.file_names().flatten().any(|n| n.ends_with("/metadata.xml"));
        // 관계 파일이 가리키는 것들: (rId, 종류, zip 안의 경로)
        let mut rels = |part: &str| -> Vec<(String, String, String)> {
            let (dir, name) = part.rsplit_once('/').map_or(("", part), |(d, n)| (d, n));
            let path = resolve(dir, &format!("_rels/{name}.rels"));
            let head = read_part(&mut z, &path).and_then(|x| children_of(&x, true));
            let one = |c: &Child| Some((c.attrs.get("Id")?.clone(), c.attrs.get("Type")?.clone(), resolve(dir, c.attrs.get("Target")?)));
            head.map(|h| h.children.iter().filter_map(one).collect()).unwrap_or_default()
        };
        let book = rels("").into_iter().find(|r| r.1.ends_with("/officeDocument"))?.2;
        let sheets: BTreeMap<String, String> = rels(&book).into_iter().map(|(id, _, path)| (id, path)).collect();
        let parts: BTreeMap<String, Vec<String>> = sheets
            .iter()
            .map(|(id, path)| (id.clone(), rels(path).into_iter().filter(|r| r.1.ends_with("/table")).map(|r| r.2).collect()))
            .collect();
        let mut found = BTreeMap::new();
        for (name, id) in sheet_rids(&read_part(&mut z, &book).ok()?).ok()? {
            let mut p = Places::default();
            for part in parts.get(&id).into_iter().flatten() {
                let root = read_part(&mut z, part).and_then(|x| attributes(&x, "table")).unwrap_or_default();
                p.tables.extend(root.first().and_then(|a| a.get("ref")).cloned());
            }
            if let Some(path) = sheets.get(&id).filter(|_| dynamic) {
                p.spills = read_part(&mut z, path).map(|x| spills(&x)).unwrap_or_default();
            }
            if p != Places::default() {
                found.insert(name, p);
            }
        }
        Some(found)
    };
    read().unwrap_or_default()
}

pub fn inject(input: &[u8], module: &str, code: &str) -> Result<Injected> {
    if input.starts_with(&[0xD0, 0xCF, 0x11, 0xE0]) {
        bail!("암호가 걸렸거나 옛 형식(.xls)인 파일입니다. Excel에서 암호를 풀고 .xlsx로 저장한 뒤 다시 시도하세요.");
    }
    let mut z = ZipArchive::new(Cursor::new(input)).context("올바른 엑셀 파일(.xlsx/.xlsm)이 아닙니다")?;

    // 통합 문서 본체 찾기
    let root_rels = read_part(&mut z, "_rels/.rels")?;
    let wb_path = children_of(&root_rels, true)?
        .children
        .iter()
        .find(|c| c.attrs.get("Type").is_some_and(|t| t.ends_with("/officeDocument")))
        .and_then(|c| c.attrs.get("Target"))
        .map(|t| resolve("", t))
        .context("엑셀 통합 문서를 찾을 수 없습니다")?;
    if !wb_path.ends_with(".xml") {
        bail!("이 형식(.xlsb)은 바로 고칠 수 없습니다. .xlsx로 저장한 뒤 다시 시도하세요.");
    }
    let (wb_dir, wb_file) = wb_path.rsplit_once('/').unwrap_or(("", &wb_path));
    let (wb_dir, wb_file) = (wb_dir.to_string(), wb_file.to_string());
    let prefix = if wb_dir.is_empty() { String::new() } else { format!("{wb_dir}/") };
    let rels_path = format!("{prefix}_rels/{wb_file}.rels");
    let mut rels = read_part(&mut z, &rels_path)?;
    let mut workbook = read_part(&mut z, &wb_path)?;
    let mut types = read_part(&mut z, "[Content_Types].xml")?;

    let rel_head = children_of(&rels, true)?;
    let rel_map: BTreeMap<String, (String, String)> = rel_head
        .children
        .iter()
        .filter_map(|c| {
            Some((c.attrs.get("Id")?.clone(), (c.attrs.get("Type")?.clone(), resolve(&wb_dir, c.attrs.get("Target")?))))
        })
        .collect();
    let vba_path = rel_map.values().find(|(t, _)| t.ends_with("/vbaProject")).map(|(_, p)| p.clone());

    let mut changed: BTreeMap<String, Vec<u8>> = BTreeMap::new();
    let mut removed: HashSet<String> = HashSet::new();
    let mut report = InjectReport { had_vba: vba_path.is_some(), ..Default::default() };

    let mut project = match &vba_path {
        Some(p) => {
            let proj = VbaProject::read(&read_part(&mut z, p)?)?;
            if proj.is_protected() {
                bail!("이 파일의 VBA 프로젝트에 암호가 걸려 있습니다. Excel에서 보호를 해제한 뒤 다시 시도하세요.");
            }
            // 내용이 바뀌면 기존 서명은 무효이므로 함께 지운다.
            let (dir, file) = p.rsplit_once('/').unwrap_or(("", p));
            let sig_rels = format!("{dir}/_rels/{file}.rels");
            if let Ok(x) = read_part(&mut z, &sig_rels) {
                for c in children_of(&x, true)?.children {
                    if let Some(t) = c.attrs.get("Target") {
                        removed.insert(resolve(dir, t));
                    }
                }
                removed.insert(sig_rels);
                report.signature_removed = true;
            }
            proj
        }
        None => {
            let mut docs = Vec::new();
            let name =
                ensure_code_name(&mut workbook, "workbookPr", &["fileVersion", "fileSharing"], "ThisWorkbook")?;
            let mut used: HashSet<String> = HashSet::from([name.to_lowercase(), module.to_lowercase()]);
            docs.push((name, DocKind::Workbook));
            let mut n = 0;
            for (_, rid) in sheet_rids(&workbook)? {
                let Some((ty, path)) = rel_map.get(&rid) else { continue };
                let kind = if ty.ends_with("/worksheet") {
                    DocKind::Worksheet
                } else if ty.ends_with("/chartsheet") {
                    DocKind::Chartsheet
                } else {
                    continue;
                };
                let want = loop {
                    n += 1;
                    let s = format!("{}{n}", if kind == DocKind::Worksheet { "Sheet" } else { "Chart" });
                    if !used.contains(&s.to_lowercase()) {
                        break s;
                    }
                };
                let mut xml = read_part(&mut z, path)?;
                let name = ensure_code_name(&mut xml, "sheetPr", &[], &want)?;
                changed.insert(path.clone(), xml);
                if used.insert(name.to_lowercase()) {
                    docs.push((name, kind));
                }
            }
            VbaProject::create(&docs, 949)
        }
    };

    report.replaced_module = project.set_module(module, code)?;
    let codepage = project.codepage;
    let bin = project.write()?;
    let bin_path = vba_path.clone().unwrap_or_else(|| format!("{prefix}vbaProject.bin"));

    if vba_path.is_none() {
        let mut n = 1;
        while rel_map.contains_key(&format!("rIdEx{n}")) {
            n += 1;
        }
        splice(
            &mut rels,
            rel_head.body,
            &format!("<{}Relationship Id=\"rIdEx{n}\" Type=\"{VBA_REL}\" Target=\"vbaProject.bin\"/>", rel_head.prefix),
        );
    }

    // 콘텐츠 형식: 통합 문서를 매크로 사용 형식으로, vbaProject.bin 등록, 지운 서명 제거
    let mut text = String::from_utf8(std::mem::take(&mut types)).context("콘텐츠 형식 XML이 UTF-8이 아닙니다")?;
    text = text
        .replace(
            "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml",
            "application/vnd.ms-excel.sheet.macroEnabled.main+xml",
        )
        .replace(
            "application/vnd.openxmlformats-officedocument.spreadsheetml.template.main+xml",
            "application/vnd.ms-excel.sheet.macroEnabled.main+xml",
        );
    let mut types = text.into_bytes();
    let th = children_of(&types, true)?;
    for c in th.children.iter().rev() {
        let part = c.attrs.get("PartName").map(|p| p.trim_start_matches('/').to_string());
        if part.is_some_and(|p| removed.contains(&p)) {
            let end = types[c.start..].iter().position(|b| *b == b'>').map(|p| c.start + p + 1).unwrap_or(c.start);
            types.drain(c.start..end);
        }
    }
    let registered = th.children.iter().any(|c| {
        c.attrs.get("PartName").is_some_and(|p| p.trim_start_matches('/') == bin_path)
            || (c.attrs.get("Extension").is_some_and(|e| e.eq_ignore_ascii_case("bin"))
                && c.attrs.get("ContentType").is_some_and(|t| t == VBA_TYPE))
    });
    if !registered {
        // 스키마 순서상 Default가 앞에 와야 하는 뷰어를 위해 맨 뒤에 넣는다.
        let end = types.windows(2).rposition(|w| w == b"</").context("콘텐츠 형식 XML이 손상되었습니다")?;
        splice(
            &mut types,
            end,
            &format!("<{}Override PartName=\"/{bin_path}\" ContentType=\"{VBA_TYPE}\"/>", th.prefix),
        );
    }

    changed.insert("[Content_Types].xml".into(), types);
    changed.insert(rels_path, rels);
    changed.insert(wb_path, workbook);
    changed.insert(bin_path, bin);

    let mut out = ZipWriter::new(Cursor::new(Vec::with_capacity(input.len() + 32 * 1024)));
    let opt = SimpleFileOptions::default().compression_method(zip::CompressionMethod::Deflated);
    for i in 0..z.len() {
        let f = z.by_index_raw(i)?;
        let name = f.name()?.into_owned();
        if removed.contains(&name) {
            continue;
        }
        match changed.remove(&name) {
            Some(data) => {
                drop(f);
                out.start_file(name, opt)?;
                out.write_all(&data)?;
            }
            None => out.raw_copy_file(f)?,
        }
    }
    for (name, data) in changed {
        out.start_file(name, opt)?;
        out.write_all(&data)?;
    }
    Ok(Injected { bytes: out.finish()?.into_inner(), report, codepage })
}

/// 파일에 든 모듈의 소스를 읽는다(적용 결과 확인용).
pub fn read_module(input: &[u8], module: &str) -> Result<Option<String>> {
    let mut z = ZipArchive::new(Cursor::new(input))?;
    let Some(name) = z.file_names().flatten().find(|n| n.ends_with("vbaProject.bin")).map(|n| n.into_owned()) else {
        return Ok(None);
    };
    Ok(VbaProject::read(&read_part(&mut z, &name)?)?.module_source(module))
}

#[cfg(test)]
mod tests {
    use super::*;

    #[test]
    fn finds_the_tables_and_spills_of_each_sheet() {
        let mut wb = rust_xlsxwriter::Workbook::new();
        let ws = wb.add_worksheet().set_name("주문 & <내역>").unwrap();
        ws.add_table(2, 0, 5, 2, &rust_xlsxwriter::Table::new()).unwrap();
        ws.add_table(2, 4, 5, 5, &rust_xlsxwriter::Table::new()).unwrap();
        let ws = wb.add_worksheet().set_name("거름").unwrap();
        ws.write_dynamic_array_formula(1, 0, 4, 2, "=FILTER('주문 & <내역>'!A4:C6,'주문 & <내역>'!A4:A6<>\"\")").unwrap();
        ws.write_array_formula(1, 5, 1, 5, "=SUM(A2:A5*B2:B5)").unwrap();
        wb.add_worksheet();
        let bytes = wb.save_to_buffer().unwrap();
        let of = |tables: &[&str], spills: &[&str]| {
            let own = |l: &[&str]| l.iter().map(|r| r.to_string()).collect();
            Places { tables: own(tables), spills: own(spills) }
        };
        let want = [("주문 & <내역>".to_string(), of(&["A3:C6", "E3:F6"], &[])), ("거름".to_string(), of(&[], &["A2:C5"]))];
        assert_eq!(places(Cursor::new(&bytes)), BTreeMap::from(want));
        assert_eq!(places(Cursor::new(b"PK")), BTreeMap::new());
    }

    #[test]
    fn code_name_is_inserted_in_order() {
        let mut x = br#"<?xml version="1.0"?><x:workbook xmlns:x="a"><x:fileVersion a="1"/><x:sheets/></x:workbook>"#.to_vec();
        ensure_code_name(&mut x, "workbookPr", &["fileVersion", "fileSharing"], "ThisWorkbook").unwrap();
        let s = String::from_utf8(x).unwrap();
        assert!(s.contains(r#"<x:fileVersion a="1"/><x:workbookPr codeName="ThisWorkbook"/><x:sheets/>"#), "{s}");

        let mut x = br#"<worksheet xmlns="a"><sheetPr filterMode="1"><tabColor/></sheetPr><sheetData/></worksheet>"#.to_vec();
        assert_eq!(ensure_code_name(&mut x, "sheetPr", &[], "Sheet3").unwrap(), "Sheet3");
        assert_eq!(ensure_code_name(&mut x, "sheetPr", &[], "Other").unwrap(), "Sheet3");
        assert!(String::from_utf8(x).unwrap().contains(r#"<sheetPr codeName="Sheet3" filterMode="1">"#));

        let mut x = br#"<worksheet xmlns="a"><dimension/><sheetData/></worksheet>"#.to_vec();
        ensure_code_name(&mut x, "sheetPr", &[], "Sheet1").unwrap();
        assert!(String::from_utf8(x).unwrap().contains(r#"a"><sheetPr codeName="Sheet1"/><dimension/>"#));
    }

    #[test]
    fn resolves_targets() {
        assert_eq!(resolve("xl", "worksheets/sheet1.xml"), "xl/worksheets/sheet1.xml");
        assert_eq!(resolve("xl", "/xl/workbook.xml"), "xl/workbook.xml");
        assert_eq!(resolve("xl/a", "../b.xml"), "xl/b.xml");
    }
}
