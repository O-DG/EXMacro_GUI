//! 화면 없이 실제 Excel에서 매크로를 실행해 결과 파일을 만든다('시험 실행'과 MCP에서 쓴다).
//!
//! 원본은 건드리지 않고 임시 폴더의 사본에서 실행한다. 대화상자는 떠 있으면 멈추므로 기록으로 대신한다.

use crate::codegen::{self, Lang, vba::Rehearsal};
use crate::model::{Action, Project, Step};
use crate::store::{MODULE_NAME, write_atomic};
use crate::vba::text;
use crate::{apply, excel, sample, tree, validate, xlsx};
use anyhow::{Context, Result, bail};
use std::collections::BTreeMap;
use std::path::{Path, PathBuf};
use std::sync::Arc;
use std::sync::atomic::AtomicBool;
use std::time::Duration;

/// 같은 모듈 안에서 VBA의 MsgBox/InputBox를 가린다.
const UNATTENDED: &str = r#"
Private Function MsgBox(ByVal Prompt As Variant, Optional ByVal Buttons As Long = 0, Optional ByVal Title As Variant) As Long
    Dim kind As String
    kind = "message"
    MsgBox = vbOK
    If (Buttons And 7) = vbYesNo Then
        kind = "confirm"
        MsgBox = vbYes
    ElseIf (Buttons And 112) = vbExclamation Then
        kind = "error"
        Prompt = Prompt & Chr$(31) & EX_At
    End If
    EX_LogText = EX_LogText & kind & Chr$(31) & CStr(Prompt) & Chr$(30)
End Function

Private Function InputBox(ByVal Prompt As Variant, Optional ByVal Title As Variant, Optional ByVal Default As String) As String
    EX_LogText = EX_LogText & "ask" & Chr$(31) & CStr(Prompt) & " -> " & Default & Chr$(30)
    InputBox = Default & ""
End Function

Public Function EX_TakeLog() As String
    EX_TakeLog = EX_LogText
    EX_LogText = ""
End Function
"#;

#[derive(Clone)]
pub struct Options {
    /// 비우면 빈 통합 문서에서 시작한다.
    pub source: Option<PathBuf>,
    /// .xlsx(결과만) 또는 .xlsm(결과와 매크로)
    pub output: PathBuf,
    /// 실행할 매크로의 순번. 적힌 차례대로 실행한다.
    pub macros: Vec<usize>,
    /// 매크로마다 실행 전에 열어 둘 시트
    pub start_sheet: Option<String>,
    /// '값 물어보기'에 넣을 값: 변수 이름 → 값
    pub inputs: BTreeMap<String, String>,
    pub overwrite: bool,
    pub timeout: Duration,
    /// 직접 작성한 코드도 실행한다. 사용자가 직접 누를 때만 켠다.
    pub allow_custom: bool,
    /// 참이 되면 Excel을 끝내고 멈춘다.
    pub cancel: Option<Arc<AtomicBool>>,
    /// 실행하기 직전의 문서를 남길 곳(.xlsm)
    pub before: Option<PathBuf>,
}

/// 매크로가 도중에 실패했다.
#[derive(Debug, Clone)]
pub struct Failed {
    pub macro_index: usize,
    pub macro_name: String,
    /// 실패한 블록: `3`, `2 > 1`, `2 > otherwise 1`. 첫 블록에 이르기 전이면 비어 있다.
    pub at: String,
    pub text: String,
}

impl Failed {
    /// 실패한 블록의 위치. 검사 결과와 같은 모양이라 화면에서 그 블록을 찾을 수 있다.
    pub fn path(&self) -> Option<validate::Path> {
        let parts = self.at.split(" > ").map(|p| {
            let (slot, n) = p.strip_prefix("otherwise ").map_or((0, p), |n| (1, n));
            Some((slot, n.parse::<usize>().ok()?.checked_sub(1)?))
        });
        let parts = parts.collect::<Option<Vec<_>>>()?;
        // 하위 목록 번호는 안쪽 블록에 적혀 있지만 경로에서는 바깥 블록 쪽에 둔다.
        Some(parts.iter().enumerate().map(|(i, p)| (p.1, parts.get(i + 1).map_or(0, |n| n.0))).collect())
    }
}

impl std::fmt::Display for Failed {
    fn fmt(&self, f: &mut std::fmt::Formatter) -> std::fmt::Result {
        write!(f, "'{}'", self.macro_name)?;
        if !self.at.is_empty() {
            write!(f, "의 {}번 블록", self.at)?;
        }
        write!(f, "에서 실패: {}", self.text)
    }
}
impl std::error::Error for Failed {}

/// 실행 중에 보였을 대화상자
#[derive(Debug, Clone, PartialEq)]
pub struct Event {
    pub macro_name: String,
    /// message, confirm(예로 답함), ask, error
    pub kind: String,
    pub text: String,
}

#[derive(Debug)]
pub struct Ran {
    pub output: PathBuf,
    pub backup: Option<PathBuf>,
    /// 매크로가 만든 다른 파일(PDF, 새 엑셀 파일, CSV)
    pub files: Vec<PathBuf>,
    pub events: Vec<Event>,
    pub notes: Vec<String>,
}

/// 직접 작성한 코드는 무엇이든 할 수 있으므로 사용자가 보고 실행할 때만 허락한다.
fn check_custom(p: &Project, macros: &[usize]) -> Result<()> {
    for i in tree::reach(&p.macros, macros) {
        let mut bad = false;
        tree::walk(&p.macros[i].steps, &mut |a| {
            bad |= matches!(a, Action::Custom { vba, .. } if !vba.trim().is_empty());
        });
        if bad {
            bail!(
                "'{}'에 직접 작성한 코드(custom) 블록이 있어 대신 실행하지 않습니다. 다른 블록으로 바꾸거나, \
                 apply_to_excel로 파일에 넣고 사용자가 내용을 확인한 뒤 Excel에서 실행하게 하세요",
                p.macros[i].name
            );
        }
    }
    Ok(())
}

/// '값 물어보기'의 기본값을 받은 값으로 바꾼다.
fn answer(steps: &mut [Step], inputs: &BTreeMap<String, String>, used: &mut Vec<String>, missing: &mut Vec<String>) {
    for s in steps.iter_mut().filter(|s| s.enabled) {
        if let Action::Ask { name, prompt, default } = &mut s.action {
            if let Some(v) = inputs.get(name.trim()) {
                *default = v.replace('{', "{{").replace('}', "}}");
                used.push(name.trim().to_string());
            } else if default.is_empty() {
                missing.push(format!("{} ({prompt})", name.trim()));
            }
        }
        for slot in 0..2 {
            if let Some(b) = s.action.body_mut(slot) {
                answer(b, inputs, used, missing);
            }
        }
    }
}

/// 버려질 때 지워지는 임시 폴더
pub struct TempDir(pub PathBuf);
impl TempDir {
    pub fn new() -> Result<Self> {
        const NAME: &str = "exmacro-run-";
        let base = std::env::temp_dir();
        // 결과를 Excel로 열어 두어 지우지 못했던 폴더를 하루 뒤에 치운다.
        for f in std::fs::read_dir(&base).into_iter().flatten().flatten() {
            let old = f.metadata().and_then(|m| m.modified()).is_ok_and(|t| t.elapsed().is_ok_and(|e| e.as_secs() > 86400));
            if old && f.file_name().to_string_lossy().starts_with(NAME) {
                let _ = std::fs::remove_dir_all(f.path());
            }
        }
        let d = base.join(format!("{NAME}{}", uuid::Uuid::new_v4().simple()));
        std::fs::create_dir(&d).context("임시 폴더를 만들 수 없습니다")?;
        Ok(TempDir(d))
    }
}
impl Drop for TempDir {
    fn drop(&mut self) {
        let _ = std::fs::remove_dir_all(&self.0);
    }
}

fn ext(p: &Path) -> String {
    p.extension().map(|e| e.to_string_lossy().to_lowercase()).unwrap_or_default()
}

/// `i`번째 매크로를 실행하는 데 필요한 것만 남긴다. 다른 매크로에 고칠 것이 남아 있어도 실행할 수 있다. 순번은 그대로다.
pub fn only(p: &Project, i: usize) -> Project {
    let keep = tree::reach(&p.macros, &[i]);
    let mut p = p.clone();
    p.macros.iter_mut().enumerate().filter(|(k, _)| !keep.contains(k)).for_each(|(_, m)| m.steps.clear());
    p
}

/// 매크로를 실행하고 모두 성공했을 때만 결과 파일을 만든다.
pub fn run(p: &Project, o: &Options) -> Result<Ran> {
    let with_macros = match ext(&o.output).as_str() {
        "xlsx" => false,
        "xlsm" => true,
        _ => bail!("output의 확장자는 .xlsx(결과만) 또는 .xlsm(결과와 매크로)이어야 합니다"),
    };
    if o.output.exists() && !o.overwrite {
        bail!("이미 있는 파일입니다: {}. 바꾸려면 overwrite를 true로 하세요", o.output.display());
    }
    let folder = o.output.parent().filter(|d| d.is_dir()).context("output의 폴더가 없습니다")?;
    if !o.allow_custom {
        check_custom(p, &o.macros)?;
    }

    let mut unattended = p.clone();
    let (mut used, mut missing) = (vec![], vec![]);
    for i in tree::reach(&p.macros, &o.macros) {
        answer(&mut unattended.macros[i].steps, &o.inputs, &mut used, &mut missing);
    }
    if !missing.is_empty() {
        bail!("inputs에 넣을 값이 필요합니다: {}", missing.join(", "));
    }
    if let Some(k) = o.inputs.keys().find(|k| !used.contains(k)) {
        bail!("inputs의 '{k}'을(를) 묻는 블록이 없습니다");
    }

    let mut notes = vec![];
    let input = match &o.source {
        Some(s) => apply::read_source(s, &mut notes)?,
        None => sample::build(&[])?,
    };
    // 사본은 임시 폴더에서 열지만, 읽을 파일은 원본이 있던 폴더에서 찾는다.
    let home = o.source.as_deref().and_then(|s| std::path::absolute(s).ok()).and_then(|s| Some(s.parent()?.display().to_string()));
    let g = codegen::generate_rehearsal(&unattended, &Rehearsal { home });
    let code = g.code.replacen("Option Explicit\n", "Option Explicit\nPrivate EX_LogText As String, EX_At As String\n", 1) + UNATTENDED;
    let inj = xlsx::inject(&input, MODULE_NAME, &code)?;
    if inj.report.had_vba && o.source.as_deref().is_some_and(apply::has_zone) {
        bail!("웹에서 받은 매크로 파일이라 실행하지 않습니다. 사용자가 파일 속성에서 '차단 해제'한 뒤 다시 시도하세요");
    }
    if inj.report.had_vba && !inj.report.replaced_module && !with_macros {
        notes.push("원본에 있던 VBA 코드는 .xlsx 결과에 들어가지 않습니다.".into());
    }
    let enc = text::encoding_for(inj.codepage);
    let subs: Vec<String> = o.macros.iter().map(|&i| text::safe_ident(&g.macros[i].1, enc)).collect();

    // 매크로가 만드는 파일은 문서와 같은 폴더에 생기므로 문서만 든 폴더에서 실행한다.
    let work = TempDir::new()?;
    let (made, saved) = (work.0.join("out"), TempDir::new()?);
    std::fs::create_dir(&made)?;
    let stem = o.source.as_ref().unwrap_or(&o.output).file_stem().unwrap_or_default().to_string_lossy().into_owned();
    let (file, result) = (made.join(format!("{stem}.xlsm")), saved.0.join(format!("{stem}.{}", ext(&o.output))));
    std::fs::write(&file, &inj.bytes)?;

    let mut events: Vec<Event> = vec![];
    let limit = excel::Limit { timeout: o.timeout, cancel: o.cancel.clone() };
    let job = excel::Hidden {
        file: &file,
        subs: &subs,
        sheet: o.start_sheet.as_deref(),
        take_log: "EX_TakeLog",
        before: o.before.as_deref(),
        result: &result,
    };
    excel::run_hidden(job, limit, |i, log| {
        for e in log.split('\u{1e}').filter(|e| !e.is_empty()) {
            let (kind, text) = e.split_once('\u{1f}').unwrap_or(("message", e));
            if kind == "error" {
                let (text, at) = text.split_once('\u{1f}').unwrap_or((text, ""));
                let text = text.trim_start_matches("매크로를 끝내지 못했습니다.").trim().replace('\n', " ");
                let macro_index = o.macros[i];
                let macro_name = p.macros[macro_index].name.clone();
                return Err(Failed { macro_index, macro_name, at: at.into(), text }.into());
            }
            events.push(Event { macro_name: p.macros[o.macros[i]].name.clone(), kind: kind.into(), text: text.into() });
        }
        Ok(())
    })?;

    let mut bytes = std::fs::read(&result).context("Excel이 저장한 결과를 읽을 수 없습니다")?;
    if with_macros {
        // 실행용 코드를 사용자가 쓸 원래 코드로 바꿔 둔다.
        let code = codegen::vba::with_shortcuts(p, &codegen::generate(p, Lang::Vba));
        bytes = xlsx::inject(&bytes, MODULE_NAME, &code)?.bytes;
    }
    let mut extra = vec![];
    for f in std::fs::read_dir(&made)? {
        let f = f?.path();
        let hidden = f.file_name().is_some_and(|n| n.to_string_lossy().starts_with("~$"));
        if matches!(ext(&f).as_str(), "pdf" | "xlsx" | "csv") && !hidden {
            let to = folder.join(f.file_name().unwrap_or_default());
            if to == o.output {
                bail!("매크로가 만드는 파일과 결과 파일의 이름이 같습니다: {}. output의 이름을 바꾸세요", to.display());
            }
            if to.exists() && !o.overwrite {
                bail!("매크로가 만드는 파일이 이미 있습니다: {}. 바꾸려면 overwrite를 true로 하세요", to.display());
            }
            extra.push((f, to));
        }
    }
    extra.sort();
    let backup = apply::back_up(&o.output)?;
    if let Err(e) = write_atomic(&o.output, &bytes) {
        if let Some(b) = &backup {
            let _ = std::fs::remove_file(b);
        }
        return Err(e);
    }
    let mut files = vec![];
    for (from, to) in extra {
        write_atomic(&to, &std::fs::read(from)?)?;
        files.push(to);
    }
    Ok(Ran { output: o.output.clone(), backup, files, events, notes })
}

#[cfg(test)]
mod tests {
    use super::*;
    use crate::model::{SheetRef, Target, Value};

    fn project(steps: Vec<Action>) -> Project {
        let mut p = Project::default();
        p.macros[0].steps = steps.into_iter().map(Step::from).collect();
        p
    }

    fn go(p: &Project, dir: &Path, cancel: Option<Arc<AtomicBool>>) -> Result<Ran> {
        run(p, &Options {
            source: None,
            output: dir.join("결과.xlsx"),
            macros: vec![0],
            start_sheet: None,
            inputs: BTreeMap::new(),
            overwrite: true,
            timeout: Duration::from_secs(60),
            allow_custom: true,
            cancel,
            before: None,
        })
    }

    #[test]
    fn failure_points_to_the_block() {
        let path = |at: &str| Failed { macro_index: 0, macro_name: String::new(), at: at.into(), text: String::new() }.path();
        assert_eq!(path("3"), Some(vec![(2, 0)]));
        assert_eq!(path("2 > 1"), Some(vec![(1, 0), (0, 0)]));
        assert_eq!(path("2 > otherwise 4 > 1"), Some(vec![(1, 1), (3, 0), (0, 0)]));
        assert_eq!(path(""), None);
    }

    #[test]
    #[ignore = "Excel을 띄운다"]
    fn stops_instead_of_hanging() {
        let dir = TempDir::new().unwrap();
        let custom = |vba: &str| Action::Custom { vba: vba.into(), gas: String::new() };
        let put = || Action::SetValue { target: Target::cur("A1"), value: Value::num("1") };
        let ok = go(&project(vec![custom("ws.Range(\"B1\").Value = 2"), put()]), &dir.0, None).unwrap();
        assert!(ok.output.is_file());

        // 잘못된 코드는 Excel이 오류 창을 띄우고 기다린다.
        let t = std::time::Instant::now();
        let e = go(&project(vec![custom("ws.Range(\"A1\".Value = ")]), &dir.0, None).unwrap_err().to_string();
        assert!(e.contains("직접 작성한 코드에 오류가 있습니다") && t.elapsed().as_secs() < 40, "{e} {:?}", t.elapsed());

        let steps = vec![put(), Action::ActivateSheet { sheet: SheetRef::named("없음") }];
        let e = go(&project(steps), &dir.0, None).unwrap_err();
        let f = e.downcast_ref::<Failed>().unwrap();
        assert_eq!((f.macro_index, f.at.as_str()), (0, "2"), "{f}");

        let cancel = Arc::new(AtomicBool::new(false));
        let late = cancel.clone();
        std::thread::spawn(move || {
            std::thread::sleep(Duration::from_secs(4));
            late.store(true, std::sync::atomic::Ordering::Relaxed);
        });
        let e = go(&project(vec![custom("Do\nLoop")]), &dir.0, Some(cancel)).unwrap_err().to_string();
        assert!(e.contains("취소"), "{e}");
    }
}
