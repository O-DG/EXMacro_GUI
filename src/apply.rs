//! 만든 매크로를 엑셀 파일에 적용한다.

use crate::codegen::{self, Lang};
use crate::model::Project;
use crate::store::{MODULE_NAME, write_atomic};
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
    let input = match ext(source).as_str() {
        "xlsx" | "xlsm" | "xltx" | "xltm" => {
            std::fs::read(source).with_context(|| format!("{}을(를) 읽을 수 없습니다", source.display()))?
        }
        "xls" | "xlsb" | "csv" => {
            // 차선책: 직접 고칠 수 없는 형식은 설치된 Excel로 .xlsm으로 바꾼 뒤 적용한다.
            notes.push("Excel로 .xlsm 형식으로 바꾼 뒤 적용했습니다.".into());
            let tmp = std::env::temp_dir().join(format!("exmacro-{}.xlsm", std::process::id()));
            let r = crate::excel::convert_to_xlsm(source, &tmp).and_then(|_| Ok(std::fs::read(&tmp)?));
            let _ = std::fs::remove_file(&tmp);
            r.context("이 형식은 Excel이 설치되어 있어야 적용할 수 있습니다. .xlsx로 저장한 뒤 다시 시도하세요")?
        }
        e => bail!("지원하지 않는 형식입니다: .{e}"),
    };
    let zone_source = Some(source);
    write_injected(p, &input, output, notes, zone_source)
}

/// 빈 통합 문서(또는 샘플 데이터)에 매크로를 넣어 새 파일로 만든다.
pub fn new_workbook(p: &Project, sheets: &[sample::SampleSheet], output: &Path) -> Result<Applied> {
    write_injected(p, &sample::build(sheets)?, output, vec![], None)
}

fn write_injected(
    p: &Project,
    input: &[u8],
    output: &Path,
    mut notes: Vec<String>,
    zone_source: Option<&Path>,
) -> Result<Applied> {
    let gen_ = codegen::generate(p, Lang::Vba);
    let inj = xlsx::inject(input, MODULE_NAME, &gen_.code)?;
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
    let backup = if output.exists() {
        let stamp = chrono::Local::now().format("%Y%m%d-%H%M%S");
        let stem = output.file_stem().unwrap_or_default().to_string_lossy().into_owned();
        let b = output.with_file_name(format!("{stem}.bak-{stamp}.xlsm"));
        std::fs::copy(output, &b).context("백업 파일을 만들 수 없습니다")?;
        Some(b)
    } else {
        None
    };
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
    Ok(Applied { output: output.to_path_buf(), backup, notes, macros })
}

/// 웹에서 받은 파일이라는 표시(Mark of the Web)가 있는가?
pub fn has_zone(p: &Path) -> bool {
    cfg!(windows) && std::fs::metadata(format!("{}:Zone.Identifier", p.display())).is_ok()
}
