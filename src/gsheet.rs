//! 구글시트에 스크립트를 올린다. 로그인과 업로드는 Google의 공식 CLI인 clasp에 맡긴다.
//! clasp을 쓸 수 없으면 코드를 복사하고 시트를 여는 수동 방법을 쓴다(GUI 쪽).

use crate::codegen::gas;
use crate::model::Project;
use crate::store::MODULE_NAME;
use anyhow::{Context, Result, bail};
use std::path::{Path, PathBuf};
use std::process::{Command, Stdio};

pub const API_SETTINGS_URL: &str = "https://script.google.com/home/usersettings";

fn valid_id(s: &str) -> bool {
    s.len() >= 20 && s.bytes().all(|b| b.is_ascii_alphanumeric() || b == b'-' || b == b'_')
}

/// 시트 주소나 ID에서 문서 ID를 꺼낸다.
pub fn sheet_id(url: &str) -> Option<String> {
    let u = url.trim();
    let id = match u.split_once("/spreadsheets/d/") {
        Some((_, rest)) => rest.split(['/', '?', '#']).next()?,
        None => u,
    };
    valid_id(id).then(|| id.to_string())
}

/// 스크립트 편집기 주소나 ID에서 스크립트 ID를 꺼낸다.
pub fn script_id(url: &str) -> Option<String> {
    let u = url.trim();
    let id = match u.split_once("/projects/") {
        Some((_, rest)) => rest.split(['/', '?', '#']).next()?,
        None => u,
    };
    valid_id(id).then(|| id.to_string())
}

pub fn sheet_url(id: &str) -> String {
    format!("https://docs.google.com/spreadsheets/d/{id}/edit")
}

#[derive(Debug, Clone)]
pub struct Clasp {
    pub program: PathBuf,
    pub args: Vec<String>,
    /// 처음 쓸 때 npx가 clasp을 내려받아야 하는가?
    pub via_npx: bool,
}

fn find_on_path(names: &[&str]) -> Option<PathBuf> {
    let path = std::env::var_os("PATH")?;
    std::env::split_paths(&path).flat_map(|d| names.iter().map(move |n| d.join(n))).find(|p| p.is_file())
}

impl Clasp {
    pub fn find() -> Option<Self> {
        let (clasp, npx): (&[&str], &[&str]) =
            if cfg!(windows) { (&["clasp.cmd", "clasp.exe"], &["npx.cmd", "npx.exe"]) } else { (&["clasp"], &["npx"]) };
        if let Some(program) = find_on_path(clasp) {
            return Some(Clasp { program, args: vec![], via_npx: false });
        }
        find_on_path(npx).map(|program| Clasp {
            program,
            args: vec!["--yes".into(), "@google/clasp@3".into()],
            via_npx: true,
        })
    }

    fn run(&self, dir: &Path, args: &[&str]) -> Result<String> {
        let mut c = Command::new(&self.program);
        c.args(&self.args).args(args).current_dir(dir).stdin(Stdio::null());
        #[cfg(windows)]
        {
            use std::os::windows::process::CommandExt;
            c.creation_flags(0x0800_0000); // CREATE_NO_WINDOW
        }
        let out = c.output().context("clasp을 실행할 수 없습니다")?;
        let text = format!("{}{}", String::from_utf8_lossy(&out.stdout), String::from_utf8_lossy(&out.stderr));
        if !out.status.success() {
            bail!("{}", explain(&text));
        }
        Ok(text)
    }

    pub fn logged_in(&self) -> Result<bool> {
        let out = self.run(&std::env::temp_dir(), &["show-authorized-user", "--json"])?;
        let json = out.find('{').and_then(|a| out.rfind('}').map(|b| &out[a..=b])).unwrap_or("{}");
        let v: serde_json::Value = serde_json::from_str(json).unwrap_or_default();
        Ok(v["loggedIn"].as_bool().unwrap_or(false))
    }

    /// 브라우저에서 Google 로그인을 마칠 때까지 기다린다.
    pub fn login(&self) -> Result<()> {
        self.run(&std::env::temp_dir(), &["login"]).map(drop)
    }
}

fn explain(out: &str) -> String {
    let low = out.to_lowercase();
    if low.contains("usersettings") || low.contains("apps script api") {
        return format!("Google 계정에서 Apps Script API가 꺼져 있습니다. {API_SETTINGS_URL} 에서 켠 뒤 다시 시도하세요.");
    }
    if low.contains("not logged in") || low.contains("no credentials") || low.contains("invalid_grant") {
        return "Google 로그인이 필요합니다. '로그인'을 먼저 눌러 주세요.".into();
    }
    if low.contains("not found") || low.contains("permission") {
        return format!("시트나 스크립트를 찾을 수 없거나 편집 권한이 없습니다.\n{}", out.trim());
    }
    format!("clasp 오류: {}", out.trim())
}

#[derive(Debug)]
pub struct Pushed {
    pub script_id: String,
    pub created: bool,
    pub notes: Vec<String>,
}

struct TempDir(PathBuf);
impl TempDir {
    fn new() -> Result<Self> {
        let stamp = chrono::Local::now().timestamp_nanos_opt().unwrap_or_default();
        let p = std::env::temp_dir().join(format!("exmacro-clasp-{}-{stamp}", std::process::id()));
        std::fs::create_dir(&p)?;
        Ok(TempDir(p))
    }
}
impl Drop for TempDir {
    fn drop(&mut self) {
        let _ = std::fs::remove_dir_all(&self.0);
    }
}

/// 시트에 연결된 스크립트에 EXMacro 파일을 올린다.
///
/// 스크립트 ID를 알면 먼저 내려받아 다른 파일을 그대로 둔 채 EXMacro 파일만 바꾸고, 모르면 시트에 새 스크립트를 만든다.
pub fn push(clasp: &Clasp, p: &Project) -> Result<Pushed> {
    let sheet = sheet_id(&p.google.sheet_url).context("구글시트 주소가 올바르지 않습니다")?;
    let dir = TempDir::new()?;
    let d = &dir.0;
    let created = p.google.script_id.trim().is_empty();
    if created {
        clasp.run(d, &["create-script", "--title", "EXMacro", "--parentId", &sheet])?;
    } else {
        let id = script_id(&p.google.script_id).context("스크립트 ID가 올바르지 않습니다")?;
        clasp.run(d, &["clone-script", &id])?;
    }
    let cfg: serde_json::Value = serde_json::from_str(
        &std::fs::read_to_string(d.join(".clasp.json")).context("clasp이 스크립트를 준비하지 못했습니다")?,
    )?;
    let id = cfg["scriptId"].as_str().context("스크립트 ID를 확인하지 못했습니다")?.to_string();
    let root = cfg["rootDir"].as_str().filter(|r| !r.is_empty()).map_or(d.clone(), |r| d.join(r));

    let mut notes = Vec::new();
    let mut has_menu = false;
    for e in std::fs::read_dir(&root)?.flatten() {
        let path = e.path();
        let is_code = path.extension().is_some_and(|x| x == "js" || x == "gs");
        if is_code && path.file_stem().is_some_and(|s| s != MODULE_NAME) {
            let src = std::fs::read_to_string(&path).unwrap_or_default();
            has_menu |= src.contains("function onOpen");
        }
    }
    if has_menu {
        notes.push("기존 스크립트에 onOpen이 있어 매크로 메뉴는 만들지 않았습니다. 확장 프로그램 > 매크로 또는 Apps Script에서 실행하세요.".into());
    }
    if created && chrono::Local::now().offset().local_minus_utc() == 9 * 3600 {
        let path = root.join("appsscript.json");
        if let Some(mut m) = std::fs::read_to_string(&path).ok().and_then(|s| serde_json::from_str::<serde_json::Value>(&s).ok()) {
            m["timeZone"] = "Asia/Seoul".into();
            std::fs::write(&path, serde_json::to_string_pretty(&m)?)?;
        }
    }
    let _ = std::fs::remove_file(root.join(format!("{MODULE_NAME}.gs")));
    std::fs::write(root.join(format!("{MODULE_NAME}.js")), gas::generate(p, !has_menu).code)?;
    clasp.run(d, &["push", "--force"])?;
    Ok(Pushed { script_id: id, created, notes })
}

#[cfg(test)]
mod tests {
    use super::*;

    #[test]
    fn ids_from_urls() {
        let id = "1AbCdEfGhIjKlMnOpQrStUvWxYz0123456789_-abcde";
        assert_eq!(sheet_id(&format!("https://docs.google.com/spreadsheets/d/{id}/edit#gid=0")).unwrap(), id);
        assert_eq!(sheet_id(id).unwrap(), id);
        assert!(sheet_id("https://example.com/").is_none());
        assert!(sheet_id("https://docs.google.com/spreadsheets/d/a&b/edit").is_none());
        assert_eq!(script_id(&format!("https://script.google.com/u/0/home/projects/{id}/edit")).unwrap(), id);
    }
}
