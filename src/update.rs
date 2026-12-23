//! 자동 업데이트: GitHub 릴리스의 `latest.json`을 읽어 새 버전을 찾고, 내려받아 검사한 뒤 바꾼다.
//!
//! 실행 중인 exe는 지울 수 없지만 이름은 바꿀 수 있다. 그래서 옛 파일을 `이름.old-….exe`로 옮기고
//! 새 파일을 그 자리에 둔다. MCP 서버로 떠 있는 옛 버전도 그대로 동작한다.

use anyhow::{Context, Result, bail};
use serde::Deserialize;
use sha2::{Digest, Sha256};
use std::io::{Read, Write};
use std::path::{Path, PathBuf};
use std::process::Command;
use std::sync::atomic::{AtomicBool, AtomicU64, Ordering::Relaxed};
use std::time::Duration;

pub const VERSION: &str = env!("CARGO_PKG_VERSION");

/// 릴리스 주소. 다른 저장소에서 배포하거나 시험할 때는 빌드할 때 `EXMACRO_UPDATE_URL`로 바꾼다.
const BASE: &str = match option_env!("EXMACRO_UPDATE_URL") {
    Some(u) => u,
    None => concat!(env!("CARGO_PKG_REPOSITORY"), "/releases"),
};

/// 다시 켜진 앱에 업데이트가 끝났음을 알리는 인자
pub const UPDATED_ARG: &str = "--updated";

#[derive(Debug, Clone, PartialEq, Deserialize)]
pub struct Asset {
    pub name: String,
    pub size: u64,
    pub sha256: String,
}

#[derive(Debug, Clone, PartialEq, Deserialize)]
pub struct Release {
    pub version: String,
    #[serde(default)]
    pub notes: Vec<String>,
    pub setup: Asset,
    pub portable: Asset,
}

/// 이 앱이 놓인 방식
#[derive(Debug, Clone, Copy, PartialEq)]
pub enum Kind {
    /// 설치 프로그램으로 설치함
    Installed,
    /// 단일 실행 파일
    Portable,
    /// Claude 확장 안에 있거나 Windows가 아니어서 스스로 바꾸지 않는다.
    Managed,
}

#[derive(Default)]
pub struct Progress {
    pub done: AtomicU64,
    pub cancel: AtomicBool,
}

pub fn page_url() -> String {
    format!("{BASE}/latest")
}

fn version(s: &str) -> Option<[u32; 3]> {
    let v: Vec<u32> = s.split('.').map(|p| p.parse().ok()).collect::<Option<_>>()?;
    v.try_into().ok()
}

fn parse(json: &str, current: &str) -> Result<Option<Release>> {
    let r: Release = serde_json::from_str(json).context("새 버전 정보를 읽을 수 없습니다")?;
    let new = version(&r.version).context("새 버전 번호가 올바르지 않습니다")?;
    for a in [&r.setup, &r.portable] {
        // 이름은 주소와 파일 경로에 그대로 쓰인다.
        let plain = a.name.bytes().all(|b| b.is_ascii_alphanumeric() || b"-_.".contains(&b));
        if !plain || !a.name.ends_with(".exe") || a.name.starts_with('.') || a.sha256.len() != 64 {
            bail!("새 버전의 파일 정보가 올바르지 않습니다");
        }
    }
    Ok((Some(new) > version(current)).then_some(r))
}

/// https로 시작한 요청은 다른 곳으로 옮겨져도 https만 쓴다.
fn agent(https: bool, limit: Duration) -> ureq::Agent {
    use ureq::tls::{RootCerts, TlsConfig, TlsProvider};
    ureq::Agent::config_builder()
        .https_only(https)
        .user_agent("EXMacro")
        .timeout_connect(Some(Duration::from_secs(10)))
        .timeout_global(Some(limit))
        .tls_config(TlsConfig::builder().provider(TlsProvider::NativeTls).root_certs(RootCerts::PlatformVerifier).build())
        .build()
        .into()
}

fn get(url: &str, limit: Duration) -> Result<ureq::Body> {
    match agent(url.starts_with("https://"), limit).get(url).call() {
        Ok(r) => Ok(r.into_body()),
        Err(ureq::Error::StatusCode(404)) => bail!("공개된 배포 파일을 찾을 수 없습니다"),
        Err(e) => Err(e).context("서버에 연결할 수 없습니다. 인터넷 연결을 확인하세요"),
    }
}

/// 지금보다 새 버전이 있으면 돌려준다.
pub fn check() -> Result<Option<Release>> {
    check_at(BASE)
}

fn check_at(base: &str) -> Result<Option<Release>> {
    let mut body = get(&format!("{base}/latest/download/latest.json"), Duration::from_secs(20))?;
    parse(&body.with_config().limit(256 * 1024).read_to_string().context("새 버전 정보를 받지 못했습니다")?, VERSION)
}

pub fn kind() -> Kind {
    std::env::current_exe().map_or(Kind::Managed, |p| kind_of(&p))
}

fn kind_of(exe: &Path) -> Kind {
    let Some(dir) = exe.parent() else { return Kind::Managed };
    let extension = dir.file_name().is_some_and(|n| n == "server") && dir.with_file_name("manifest.json").is_file();
    if !cfg!(windows) || extension {
        Kind::Managed
    } else if dir.join("unins000.exe").is_file() {
        Kind::Installed
    } else {
        Kind::Portable
    }
}

pub fn asset(r: &Release, kind: Kind) -> &Asset {
    if kind == Kind::Installed { &r.setup } else { &r.portable }
}

fn temp_dir() -> Option<PathBuf> {
    Some(dirs::cache_dir()?.join("EXMacro").join("update"))
}

/// 내려받아 크기와 SHA-256이 맞는지 확인한다.
pub fn download(r: &Release, kind: Kind, p: &Progress) -> Result<PathBuf> {
    let dir = temp_dir().context("임시 폴더를 찾을 수 없습니다")?.join(std::process::id().to_string());
    download_to(BASE, r, kind, p, &dir)
}

fn download_to(base: &str, r: &Release, kind: Kind, p: &Progress, dir: &Path) -> Result<PathBuf> {
    let a = asset(r, kind);
    let body = get(&format!("{base}/download/v{}/{}", r.version, a.name), Duration::from_secs(1800))?;
    std::fs::create_dir_all(dir).context("임시 폴더를 만들 수 없습니다")?;
    let path = dir.join(&a.name);
    let r = save(body.into_reader(), &path, a, p);
    if r.is_err() {
        let _ = std::fs::remove_file(&path);
        let _ = std::fs::remove_dir(dir);
    }
    r.map(|()| path)
}

fn save(mut from: impl Read, path: &Path, a: &Asset, p: &Progress) -> Result<()> {
    let mut file = std::fs::File::create(path).context("내려받은 파일을 저장할 수 없습니다")?;
    let (mut hash, mut buf, mut done) = (Sha256::new(), vec![0; 64 * 1024], 0);
    loop {
        if p.cancel.load(Relaxed) {
            bail!("내려받기를 취소했습니다");
        }
        let n = from.read(&mut buf).context("내려받는 중에 연결이 끊어졌습니다")?;
        if n == 0 {
            break;
        }
        done += n as u64;
        if done > a.size {
            break;
        }
        hash.update(&buf[..n]);
        file.write_all(&buf[..n]).context("내려받은 파일을 저장할 수 없습니다")?;
        p.done.store(done, Relaxed);
    }
    let hex: String = hash.finalize().iter().map(|b| format!("{b:02x}")).collect();
    if done != a.size || !hex.eq_ignore_ascii_case(&a.sha256) {
        bail!("내려받은 파일이 원본과 달라 설치하지 않았습니다. 잠시 뒤 다시 시도하세요");
    }
    Ok(())
}

/// 업데이트를 시작한다. 성공하면 앱은 바로 끝내야 하고, 새 버전이 `open`을 열며 다시 켜진다.
pub fn install(file: &Path, kind: Kind, open: Option<&Path>) -> Result<()> {
    match kind {
        Kind::Installed => {
            let mut c = Command::new(file);
            c.args(["/SILENT", "/NORESTART", "/relaunch=1"]);
            if let Some(p) = open {
                c.arg(format!("/open={}", p.display()));
            }
            c.spawn().context("설치 프로그램을 실행할 수 없습니다")?;
        }
        Kind::Portable => {
            let exe = std::env::current_exe()?;
            replace(&exe, file)?;
            Command::new(&exe).arg(UPDATED_ARG).args(open).spawn().context("새 버전을 실행할 수 없습니다. 앱을 다시 켜 주세요")?;
        }
        Kind::Managed => bail!("이 앱은 스스로 업데이트할 수 없습니다"),
    }
    Ok(())
}

fn sibling(exe: &Path, tag: &str) -> PathBuf {
    let stem = exe.file_stem().unwrap_or_default().to_string_lossy();
    exe.with_file_name(format!("{stem}.{tag}-{}.exe", uuid::Uuid::new_v4().simple()))
}

/// 실행 중인 `exe`를 `new`의 내용으로 바꾼다. 실패하면 원래대로 둔다.
fn replace(exe: &Path, new: &Path) -> Result<()> {
    let (next, old) = (sibling(exe, "new"), sibling(exe, "old"));
    let denied = || format!("{}을(를) 바꿀 수 없습니다. 쓸 수 있는 폴더로 옮긴 뒤 다시 시도하세요", exe.display());
    let copied = std::fs::copy(new, &next).and_then(|_| std::fs::rename(exe, &old));
    if let Err(e) = copied {
        let _ = std::fs::remove_file(&next);
        return Err(e).with_context(denied);
    }
    if let Err(e) = std::fs::rename(&next, exe) {
        let _ = std::fs::rename(&old, exe);
        let _ = std::fs::remove_file(&next);
        return Err(e).with_context(denied);
    }
    Ok(())
}

/// 지난 업데이트가 남긴 옛 실행 파일과 내려받은 파일을 지운다. 아직 쓰는 파일은 다음에 지운다.
pub fn clean_up(after_update: bool) {
    let Ok(exe) = std::env::current_exe() else { return };
    std::thread::spawn(move || {
        // 방금 업데이트했다면 옛 앱과 설치 프로그램이 끝날 때까지 잠시 기다린다.
        for _ in 0..if after_update { 15 } else { 1 } {
            // 다른 창이 내려받는 중일 수 있으니, 평소에는 하루 지난 것만 지운다.
            let stale = |d: &PathBuf| {
                let age = d.metadata().and_then(|m| m.modified()).ok().and_then(|t| t.elapsed().ok());
                after_update || age.is_some_and(|a| a > Duration::from_secs(24 * 3600))
            };
            let temp = temp_dir().filter(stale);
            let clean = remove_old(&exe) & temp.is_none_or(|d| !d.exists() || std::fs::remove_dir_all(d).is_ok());
            if clean {
                break;
            }
            std::thread::sleep(Duration::from_secs(1));
        }
    });
}

/// 남은 파일이 없으면 `true`
fn remove_old(exe: &Path) -> bool {
    let (Some(dir), Some(stem)) = (exe.parent(), exe.file_stem()) else { return true };
    let stem = stem.to_string_lossy();
    let mut clean = true;
    for f in std::fs::read_dir(dir).into_iter().flatten().flatten() {
        let name = f.file_name().to_string_lossy().into_owned();
        let old = ["old", "new"].iter().any(|t| {
            name.strip_prefix(&format!("{stem}.{t}-"))
                .and_then(|r| r.strip_suffix(".exe"))
                .is_some_and(|id| id.len() == 32 && id.bytes().all(|b| b.is_ascii_hexdigit()))
        });
        if old {
            clean &= std::fs::remove_file(f.path()).is_ok();
        }
    }
    clean
}

#[cfg(test)]
mod tests {
    use super::*;
    use std::net::TcpListener;

    fn dir(name: &str) -> PathBuf {
        let d = std::env::temp_dir().join(format!("exmacro-update-{name}-{}", std::process::id()));
        std::fs::create_dir_all(&d).unwrap();
        d
    }

    fn sha(b: &[u8]) -> String {
        Sha256::digest(b).iter().map(|b| format!("{b:02x}")).collect()
    }

    fn manifest(v: &str, name: &str, body: &[u8]) -> String {
        let a = serde_json::json!({ "name": name, "size": body.len(), "sha256": sha(body) });
        serde_json::json!({ "version": v, "notes": ["새 기능"], "setup": a, "portable": a }).to_string()
    }

    /// 요청 경로에 맞는 내용을 돌려주는 작은 서버
    fn serve(files: Vec<(&'static str, Vec<u8>)>) -> String {
        let l = TcpListener::bind("127.0.0.1:0").unwrap();
        let base = format!("http://{}", l.local_addr().unwrap());
        std::thread::spawn(move || {
            for mut s in l.incoming().flatten() {
                let mut req = vec![];
                let mut b = [0; 1024];
                while !req.windows(4).any(|w| w == b"\r\n\r\n") {
                    match s.read(&mut b) {
                        Ok(n) if n > 0 => req.extend(&b[..n]),
                        _ => break,
                    }
                }
                let req = String::from_utf8_lossy(&req).into_owned();
                let path = req.split(' ').nth(1).unwrap_or("");
                let hit = files.iter().find(|(p, _)| *p == path);
                let (code, body) = hit.map_or(("404 Not Found", &b""[..]), |(_, b)| ("200 OK", b));
                let head = format!("HTTP/1.1 {code}\r\nContent-Length: {}\r\nConnection: close\r\n\r\n", body.len());
                let _ = s.write_all(head.as_bytes()).and_then(|_| s.write_all(body));
            }
        });
        base
    }

    #[test]
    fn only_newer_and_well_formed_releases_count() {
        let m = |v: &str| manifest(v, "a.exe", b"x");
        for (new, cur, want) in [("0.3.0", "0.2.9", true), ("0.10.0", "0.9.9", true), ("1.0.0", "1.0.0", false), ("0.2.0", "0.3.0", false)] {
            assert_eq!(parse(&m(new), cur).unwrap().is_some(), want, "{cur} → {new}");
        }
        assert!(parse(&m("1.0"), "0.1.0").is_err());
        assert!(parse(&m("../1.0.0"), "0.1.0").is_err());
        for bad in ["../a.exe", "a b.exe", "C:a.exe", "a.msi", ".exe"] {
            assert!(parse(&manifest("9.0.0", bad, b"x"), "0.1.0").is_err(), "{bad}");
        }
        assert!(version(VERSION).is_some());
        assert!(BASE.starts_with("https://github.com/") || option_env!("EXMACRO_UPDATE_URL").is_some());
    }

    #[test]
    fn downloads_and_rejects_altered_files() {
        let d = dir("get");
        let body: Vec<u8> = (0..200_000u32).map(|i| i as u8).collect();
        let mut altered = body.clone();
        altered[100] ^= 1;
        let base = serve(vec![
            ("/latest/download/latest.json", manifest("99.0.0", "a.exe", &body).into_bytes()),
            ("/download/v99.0.0/a.exe", body.clone()),
            ("/download/v99.0.0/altered.exe", altered),
            ("/download/v99.0.0/short.exe", body[..1000].to_vec()),
            ("/download/v99.0.0/long.exe", [&body[..], b"more"].concat()),
        ]);
        let r = check_at(&base).unwrap().unwrap();
        let p = Progress::default();
        let f = download_to(&base, &r, Kind::Portable, &p, &d).unwrap();
        assert_eq!(std::fs::read(&f).unwrap(), body);
        assert_eq!(p.done.load(Relaxed), body.len() as u64);
        for name in ["altered.exe", "short.exe", "long.exe", "missing.exe"] {
            let mut r = r.clone();
            r.portable.name = name.into();
            assert!(download_to(&base, &r, Kind::Portable, &Progress::default(), &d).is_err(), "{name}");
            assert!(!d.join(name).exists(), "{name}");
        }
        std::fs::remove_file(f).unwrap();
        let p = Progress { cancel: true.into(), ..Default::default() };
        assert!(download_to(&base, &r, Kind::Portable, &p, &d).unwrap_err().to_string().contains("취소"));
        assert!(!d.exists(), "빈 폴더를 남기지 않는다");
        assert!(check_at(&format!("{base}/none")).unwrap_err().to_string().contains("찾을 수 없습니다"));
    }

    #[test]
    fn replaces_and_cleans_only_its_own_files() {
        let d = dir("swap");
        let (exe, new) = (d.join("EXMacro-1.0.exe"), d.join("download.bin"));
        std::fs::write(&exe, "옛").unwrap();
        std::fs::write(&new, "새").unwrap();
        for other in ["EXMacro-1.0.old-메모.exe", "EXMacro-1.0.older.exe", "다른.exe"] {
            std::fs::write(d.join(other), "").unwrap();
        }
        replace(&exe, &new).unwrap();
        assert_eq!(std::fs::read_to_string(&exe).unwrap(), "새");
        assert_eq!(std::fs::read_dir(&d).unwrap().count(), 6);
        assert!(remove_old(&exe));
        assert_eq!(std::fs::read_dir(&d).unwrap().count(), 5);
        // 새 파일이 없으면 원래 파일을 건드리지 않는다.
        assert!(replace(&exe, &d.join("없음")).is_err());
        assert_eq!(std::fs::read_to_string(&exe).unwrap(), "새");
        assert_eq!(std::fs::read_dir(&d).unwrap().count(), 5);
        std::fs::remove_dir_all(d).unwrap();
    }

    #[test]
    #[cfg(windows)]
    fn knows_how_it_was_installed() {
        let d = dir("kind");
        let exe = d.join("exmacro.exe");
        assert_eq!(kind_of(&exe), Kind::Portable);
        std::fs::write(d.join("unins000.exe"), "").unwrap();
        assert_eq!(kind_of(&exe), Kind::Installed);
        std::fs::create_dir_all(d.join("server")).unwrap();
        std::fs::write(d.join("manifest.json"), "").unwrap();
        assert_eq!(kind_of(&d.join("server").join("exmacro.exe")), Kind::Managed);
        std::fs::remove_dir_all(d).unwrap();
    }
}
