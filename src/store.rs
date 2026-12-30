//! 매크로 모음 저장·열기와 코드 파일 내보내기

use crate::codegen::{self, Lang};
use crate::model::{FORMAT_VERSION, Project, Step};
use crate::vba::text;
use anyhow::{Context, Result, bail};
use std::path::Path;

/// 엑셀에 들어가는 모듈 이름이자 Apps Script 파일 이름
pub const MODULE_NAME: &str = "EXMacro";

/// 같은 폴더의 임시 파일에 쓴 뒤 바꿔치기해서, 도중에 실패해도 원본이 남게 한다.
pub fn write_atomic(path: &Path, data: &[u8]) -> Result<()> {
    let name = path.file_name().context("파일 이름이 없습니다")?.to_string_lossy();
    let tmp = path.with_file_name(format!(".{name}.{}.tmp", std::process::id()));
    std::fs::write(&tmp, data).with_context(|| format!("{}에 쓸 수 없습니다", path.display()))?;
    if let Err(e) = std::fs::rename(&tmp, path) {
        let _ = std::fs::remove_file(&tmp);
        return Err(e).with_context(|| {
            format!("{}을(를) 바꿀 수 없습니다. Excel 등 다른 프로그램에서 열려 있다면 닫아 주세요.", path.display())
        });
    }
    Ok(())
}

pub fn to_json(p: &Project) -> Result<String> {
    Ok(serde_json::to_string_pretty(p)?)
}

pub fn from_json(s: &str) -> Result<Project> {
    let p: Project = serde_json::from_str(s.trim_start_matches('\u{feff}'))
        .context("EXMacro 파일 형식이 올바르지 않습니다")?;
    if p.version > FORMAT_VERSION {
        bail!("더 새로운 버전의 EXMacro로 저장한 파일입니다");
    }
    Ok(p)
}

/// 클립보드에 넣을 블록
#[derive(serde::Serialize, serde::Deserialize)]
struct Clip {
    exmacro_blocks: Vec<Step>,
}

pub fn blocks_to_text(steps: Vec<Step>) -> String {
    serde_json::to_string_pretty(&Clip { exmacro_blocks: steps }).unwrap_or_default()
}

pub fn blocks_from_text(s: &str) -> Option<Vec<Step>> {
    Some(serde_json::from_str::<Clip>(s).ok()?.exmacro_blocks)
}

pub fn save(p: &Project, path: &Path) -> Result<()> {
    write_atomic(path, to_json(p)?.as_bytes())
}

pub fn load(path: &Path) -> Result<Project> {
    from_json(&std::fs::read_to_string(path).with_context(|| format!("{}을(를) 읽을 수 없습니다", path.display()))?)
}

/// VBA 편집기의 "파일 가져오기"용 .bas (한글 Windows 코드 페이지)
pub fn bas_bytes(p: &Project) -> Vec<u8> {
    let enc = text::encoding_for(949);
    let code = codegen::vba::with_shortcuts(p, &codegen::generate(p, Lang::Vba));
    let src = format!("Attribute VB_Name = \"{MODULE_NAME}\"\n{}", text::make_safe(&code, enc));
    text::encode(&src.replace('\n', "\r\n"), enc)
}

/// 확장자에 맞춰 코드를 내보낸다: .bas는 VBA, .gs/.js는 Apps Script
pub fn export_code(p: &Project, path: &Path) -> Result<()> {
    let ext = path.extension().map(|e| e.to_string_lossy().to_lowercase()).unwrap_or_default();
    match ext.as_str() {
        "bas" => write_atomic(path, &bas_bytes(p)),
        "gs" | "js" => write_atomic(path, codegen::generate(p, Lang::Gas).code.as_bytes()),
        _ => bail!("내보낼 수 있는 형식은 .bas, .gs, .js입니다"),
    }
}
