//! 만든 매크로를 엑셀 파일에 적용한다.

use crate::codegen::{self, Lang};
use crate::model::Project;
use crate::store::{MODULE_NAME, write_atomic};
use crate::templates::Template;
use crate::vba::text;
use crate::{sample, xlsx};
use anyhow::{Context, Result, bail};
use std::path::{Path, PathBuf};

#[derive(Debug)]
pub struct Applied {
    pub output: PathBuf,
    pub backup: Option<PathBuf>,
    pub notes: Vec<String>,
    /// (화면 이름, 파일 안에서의 실제 Sub 이름)
    pub macros: Vec<(String, String)>,
    /// 시트에 실행 단추가 있다.
    pub button: bool,
}

impl Applied {
    /// 사용자에게 알려 줄 실행 방법
    pub fn how_to_run(&self) -> &'static str {
        if self.button { "시트의 ▶ 단추나 Alt+F8로" } else { "Alt+F8로" }
    }
}

fn ext(p: &Path) -> String {
    p.extension().map(|e| e.to_string_lossy().to_lowercase()).unwrap_or_default()
}

/// 기본 저장 위치: .xlsm은 그 파일, 나머지는 같은 이름의 .xlsm
pub fn default_output(source: &Path) -> PathBuf {
    if ext(source) == "xlsm" { source.to_path_buf() } else { source.with_extension("xlsm") }
}

/// 웹에서 받은 파일이라는 표시. 원본에 매크로가 있었다면 이 보호 표시를 유지한다.
#[cfg(windows)]
fn copy_zone(from: &Path, to: &Path) -> bool {
    let ads = |p: &Path| PathBuf::from(format!("{}:Zone.Identifier", p.display()));
    std::fs::read(ads(from)).is_ok_and(|z| std::fs::write(ads(to), z).is_ok())
}
#[cfg(not(windows))]
fn copy_zone(_: &Path, _: &Path) -> bool {
    false
}

pub fn apply_to_excel(p: &Project, source: &Path, output: &Path) -> Result<Applied> {
    if ext(output) != "xlsm" {
        bail!("매크로가 든 파일은 .xlsm으로 저장해야 합니다");
    }
    let mut notes = Vec::new();
    let input = read_source(source, &mut notes)?;
    write_injected(p, &input, output, notes, Some(source))
}

/// 매크로를 넣을 수 있는 형식으로 원본을 읽는다. 원본은 바꾸지 않는다.
pub fn read_source(source: &Path, notes: &mut Vec<String>) -> Result<Vec<u8>> {
    Ok(match ext(source).as_str() {
        "xlsx" | "xlsm" | "xltx" | "xltm" => {
            std::fs::read(source).with_context(|| format!("{}을(를) 읽을 수 없습니다", source.display()))?
        }
        "csv" => {
            notes.push("CSV를 엑셀 형식으로 바꿨습니다. 007처럼 0으로 시작하는 번호는 글자로 두었습니다.".into());
            crate::csv::to_xlsx(source)?
        }
        "xls" | "xlsb" => {
            // 차선책: 직접 고칠 수 없는 형식은 설치된 Excel로 .xlsm으로 바꾼 뒤 적용한다.
            notes.push("Excel로 .xlsm 형식으로 바꾼 뒤 적용했습니다.".into());
            let dir = crate::run::TempDir::new()?;
            let tmp = dir.0.join("변환.xlsm");
            let r = crate::excel::convert_to_xlsm(source, &tmp).and_then(|_| Ok(std::fs::read(&tmp)?));
            r.context("이 형식은 Excel이 설치되어 있어야 적용할 수 있습니다. .xlsx로 저장한 뒤 다시 시도하세요")?
        }
        e => bail!("지원하지 않는 형식입니다: .{e}"),
    })
}

/// 덮어쓸 파일이 있으면 옆에 백업을 남긴다.
pub fn back_up(output: &Path) -> Result<Option<PathBuf>> {
    if !output.exists() {
        return Ok(None);
    }
    let stamp = chrono::Local::now().format("%Y%m%d-%H%M%S");
    let stem = output.file_stem().unwrap_or_default().to_string_lossy();
    let b = output.with_file_name(format!("{stem}.bak-{stamp}.{}", ext(output)));
    std::fs::copy(output, &b).context("백업 파일을 만들 수 없습니다")?;
    Ok(Some(b))
}

/// 빈 통합 문서(또는 샘플 데이터)에 매크로를 넣어 새 파일로 만든다.
pub fn new_workbook(p: &Project, sheets: &[sample::SampleSheet], output: &Path) -> Result<Applied> {
    write_injected(p, &sample::build(sheets)?, output, vec![], None)
}

/// 템플릿을 연습해 볼 문서와, 그 옆에 필요한 파일을 만든다. 이미 있는 연습용 파일은 바꾸지 않는다.
pub fn new_sample(t: &Template, output: &Path) -> Result<Applied> {
    for (name, sheets) in t.sample_files() {
        let f = output.with_file_name(format!("{name}.xlsx"));
        if !f.exists() {
            std::fs::create_dir_all(f.parent().unwrap_or(output)).context("폴더를 만들 수 없습니다")?;
            write_atomic(&f, &sample::build(&sheets)?)?;
        }
    }
    new_workbook(&t.to_project(), &(t.sample)(), output)
}

/// 시트에 매크로를 실행하는 단추를 넣는다. 못 넣어도 매크로는 이미 들어 있으므로 까닭만 적어 둔다.
/// `sheet`를 비우면 파일을 열었을 때 보이는 시트에 넣는다.
pub fn add_buttons(a: &mut Applied, sheet: &str) {
    let placed = try_buttons(a, sheet);
    a.button = placed.is_ok();
    let note = match placed {
        Ok(place) if place.is_empty() => "실행 단추는 앞서 넣은 것을 그대로 두었습니다.".to_string(),
        Ok(place) => format!("{place} 자리에 실행 단추를 넣었습니다. 단추는 끌어서 옮길 수 있습니다."),
        Err(e) => format!("실행 단추는 넣지 못했습니다: {e:#}"),
    };
    a.notes.push(note);
}

fn try_buttons(a: &Applied, sheet: &str) -> Result<String> {
    // Excel이 저장하면 웹에서 받았다는 표시가 사라져 보호가 풀린다.
    if has_zone(&a.output) {
        bail!("웹에서 받은 파일입니다. 파일 속성에서 '차단 해제'한 뒤 다시 적용하세요");
    }
    let dir = crate::run::TempDir::new()?;
    let tmp = dir.0.join(a.output.file_name().context("파일 이름이 없습니다")?);
    std::fs::copy(&a.output, &tmp)?;
    let place = crate::excel::add_buttons(&tmp, sheet, &a.macros, std::time::Duration::from_secs(120).into())?;
    write_atomic(&a.output, &std::fs::read(&tmp)?)?;
    Ok(place)
}

fn write_injected(
    p: &Project,
    input: &[u8],
    output: &Path,
    mut notes: Vec<String>,
    zone_source: Option<&Path>,
) -> Result<Applied> {
    let gen_ = codegen::generate(p, Lang::Vba);
    let inj = xlsx::inject(input, MODULE_NAME, &codegen::vba::with_shortcuts(p, &gen_))?;
    // 쓴 내용이 다시 읽히는지 확인한 뒤에만 파일을 바꾼다.
    xlsx::read_module(&inj.bytes, MODULE_NAME)?.context("매크로를 넣은 결과를 확인하지 못했습니다")?;

    if inj.report.replaced_module {
        notes.push("이전에 넣은 EXMacro 모듈을 새 코드로 바꿨습니다.".into());
    } else if inj.report.had_vba {
        notes.push("기존 VBA 코드는 그대로 두고 EXMacro 모듈을 추가했습니다.".into());
    }
    if inj.report.signature_removed {
        notes.push("코드가 바뀌어 기존 디지털 서명을 제거했습니다.".into());
    }
    let had_zone = inj.report.had_vba && zone_source.is_some_and(has_zone);
    let backup = back_up(output)?;
    // 원본과 결과가 같은 파일일 수 있으므로 표시는 백업에서 가져온다.
    if let Err(e) = write_atomic(output, &inj.bytes) {
        if let Some(b) = &backup {
            let _ = std::fs::remove_file(b);
        }
        return Err(e);
    }
    if had_zone {
        let from = if zone_source == Some(output) { backup.as_deref() } else { zone_source };
        if from.is_some_and(|f| copy_zone(f, output)) {
            notes.push(
                "웹에서 받은 매크로 파일이라 Excel이 실행을 막을 수 있습니다. 믿을 수 있는 파일이면 속성에서 '차단 해제'하세요."
                    .into(),
            );
        }
    }
    let enc = text::encoding_for(inj.codepage);
    let macros = gen_.macros.into_iter().map(|(n, id)| (n, text::safe_ident(&id, enc))).collect();
    Ok(Applied { output: output.to_path_buf(), backup, notes, macros, button: false })
}

/// 웹에서 받은 파일이라는 표시(Mark of the Web)가 있는가?
pub fn has_zone(p: &Path) -> bool {
    cfg!(windows) && std::fs::metadata(format!("{}:Zone.Identifier", p.display())).is_ok()
}

#[cfg(test)]
mod tests {
    use super::*;
    use crate::templates::all_templates;

    #[test]
    #[ignore = "Excel을 띄운다"]
    fn buttons_survive_reapplying() {
        let dir = crate::run::TempDir::new().unwrap();
        let f = dir.0.join("단추 시험.xlsm");
        let all = all_templates();
        let mut a = new_sample(&all[1], &f).unwrap();
        add_buttons(&mut a, "");
        assert!(a.button && a.notes.last().unwrap().contains("시트의"), "{:?}", a.notes);
        // 같은 매크로를 다시 넣으면 단추가 늘지 않는다.
        let mut b = apply_to_excel(&all[1].to_project(), &f, &f).unwrap();
        add_buttons(&mut b, "");
        assert!(b.notes.last().unwrap().contains("그대로"), "{:?}", b.notes);
        // 다른 매크로로 바꾸면 새 단추만 남는다.
        let mut p = all[0].to_project();
        p.macros.push(all[2].to_macro());
        let mut c = apply_to_excel(&p, &f, &f).unwrap();
        add_buttons(&mut c, "회원");
        assert!(c.notes.last().unwrap().contains("'회원' 시트의"), "{:?}", c.notes);
        if let Some(keep) = std::env::var_os("EXMACRO_KEEP") {
            std::fs::copy(&f, PathBuf::from(keep).join("buttons.xlsm")).unwrap();
        }
        add_buttons(&mut c, "없는 시트");
        assert!(!c.button && c.notes.last().unwrap().contains("'없는 시트' 시트를 찾을 수 없습니다"), "{:?}", c.notes);
    }
}
