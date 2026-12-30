//! 고른 여러 파일에 같은 매크로를 실행하고 결과를 새 폴더에 모은다. 원본은 바꾸지 않는다.

use crate::model::{Action, Project};
use crate::run::{self, Options, Ran};
use crate::tree;
use anyhow::{Context, Result, bail};
use std::collections::HashSet;
use std::path::{Path, PathBuf};
use std::sync::atomic::{AtomicUsize, Ordering::Relaxed};

/// 함께 띄우는 Excel의 수. 하나마다 메모리를 수백 MB 쓴다.
const WORKERS: usize = 3;

#[derive(Debug)]
pub enum State {
    Waiting,
    Running,
    Done(Box<Ran>),
    Failed(String),
    /// 사용자가 멈춰 실행하지 않았다.
    Skipped,
}

/// 결과를 저장할 자리: 매크로가 다른 파일도 만들면 파일마다 폴더를 나눈다. 이름이 같은 파일은 번호를 붙인다.
fn places(p: &Project, macros: &[usize], files: &[PathBuf], folder: &Path) -> Vec<PathBuf> {
    let mut makes = false;
    for i in tree::reach(&p.macros, macros) {
        tree::walk(&p.macros[i].steps, &mut |a| makes |= matches!(a, Action::SaveSheet { .. } | Action::ExportPdf { .. }));
    }
    let mut used = HashSet::new();
    let mut place = |f: &PathBuf| {
        let stem = f.file_stem().unwrap_or_default().to_string_lossy().into_owned();
        let mut names = std::iter::once(stem.clone()).chain((2..).map(|n| format!("{stem} ({n})")));
        let name = names.find(|n| used.insert(n.to_lowercase())).unwrap_or(stem);
        // 매크로가 만드는 파일의 이름과 겹치지 않게 '결과'를 붙인다.
        if makes { folder.join(&name).join(format!("{name} 결과.xlsx")) } else { folder.join(format!("{name}.xlsx")) }
    };
    files.iter().map(&mut place).collect()
}

/// `o`의 `source`와 `output`은 파일마다 바꿔 쓴다. 한 파일이 실패해도 나머지는 계속한다.
/// `folder`는 없으면 만든다. 형편이 바뀔 때마다 `seen`에 알린다(여러 스레드에서 부른다).
pub fn run(p: &Project, o: &Options, files: &[PathBuf], folder: &Path, seen: &(dyn Fn(usize, State) + Sync)) -> Result<()> {
    if files.is_empty() {
        bail!("실행할 파일을 고르세요");
    }
    let same = |a: &Path, b: &Path| std::fs::canonicalize(a).ok().is_some_and(|a| std::fs::canonicalize(b).is_ok_and(|b| a == b));
    if files.iter().filter_map(|f| f.parent()).any(|d| same(d, folder)) {
        bail!("원본과 섞이지 않게, 원본이 있는 폴더가 아닌 다른 폴더를 고르세요");
    }
    std::fs::create_dir_all(folder).with_context(|| format!("폴더를 만들 수 없습니다: {}", folder.display()))?;
    let places = places(p, &o.macros, files, folder);
    let next = AtomicUsize::new(0);
    let one = |i: usize| -> Result<Ran> {
        let output = places[i].clone();
        if let Some(d) = output.parent() {
            std::fs::create_dir_all(d)?;
        }
        run::run(p, &Options { source: Some(files[i].clone()), output, before: None, ..o.clone() })
    };
    let stopped = || o.cancel.as_ref().is_some_and(|c| c.load(Relaxed));
    std::thread::scope(|s| {
        for _ in 0..WORKERS.min(files.len()) {
            s.spawn(|| {
                loop {
                    let i = next.fetch_add(1, Relaxed);
                    if i >= files.len() {
                        break;
                    }
                    if stopped() {
                        seen(i, State::Skipped);
                        continue;
                    }
                    seen(i, State::Running);
                    let done = one(i);
                    seen(i, match done {
                        Ok(r) => State::Done(Box::new(r)),
                        Err(_) if stopped() => State::Skipped,
                        Err(e) => State::Failed(format!("{e:#}")),
                    });
                }
            });
        }
    });
    Ok(())
}

#[cfg(test)]
mod tests {
    use super::*;
    use crate::model::{Macro, SheetRef, Step};

    #[test]
    fn results_do_not_overwrite_each_other() {
        let files = ["C:/가/1월.xlsx", "C:/나/1월.XLSX", "C:/나/2월.csv"].map(PathBuf::from);
        let out = |steps: Vec<Action>| {
            let one = Macro { name: "가".into(), steps: vec![Action::RunMacro { name: "나".into() }.into()], ..Default::default() };
            let two = Macro { name: "나".into(), steps: steps.into_iter().map(Step::from).collect(), ..Default::default() };
            let p = Project { macros: vec![one, two], ..Default::default() };
            let list = places(&p, &[0], &files, Path::new("D"));
            list.iter().map(|f| f.display().to_string().replace('\\', "/")).collect::<Vec<_>>()
        };
        assert_eq!(out(vec![]), ["D/1월.xlsx", "D/1월 (2).xlsx", "D/2월.xlsx"]);
        let pdf = Action::ExportPdf { sheet: SheetRef::Current, file_name: "보고서".into(), landscape: false };
        assert_eq!(out(vec![pdf]), ["D/1월/1월 결과.xlsx", "D/1월 (2)/1월 (2) 결과.xlsx", "D/2월/2월 결과.xlsx"]);
    }

    /// 실제 Excel을 세 개 함께 띄워 실행한다. 한 파일이 실패해도 나머지는 끝나고 원본은 그대로다.
    #[test]
    #[ignore = "Excel을 띄운다"]
    fn every_file_gets_its_own_result() {
        use crate::model::{Target, Value};
        use crate::sample::{Cell, SampleSheet, build};
        use std::sync::Mutex;
        let dir = run::TempDir::new().unwrap();
        let files: Vec<PathBuf> = (1..=5).map(|k| dir.0.join(format!("{k}월.xlsx"))).collect();
        for (k, f) in files.iter().enumerate() {
            let name = if k == 3 { "다른 시트" } else { "자료" };
            std::fs::write(f, build(&[SampleSheet { name, rows: vec![vec![Cell::N(k as f64)]] }]).unwrap()).unwrap();
        }
        let before: Vec<Vec<u8>> = files.iter().map(|f| std::fs::read(f).unwrap()).collect();
        let mut p = Project::default();
        let put = Action::SetFormula { target: Target::on("자료", "B1"), formula: "=A1*10".into(), title: String::new(), number_format: String::new() };
        p.macros[0].steps = vec![put.into(), Action::Message { text: "{시트} 끝".into() }.into(), Action::SetVar { name: "가".into(), value: Value::Today }.into()];
        let o = Options {
            source: None,
            output: PathBuf::new(),
            macros: vec![0],
            start_sheet: None,
            inputs: Default::default(),
            overwrite: false,
            timeout: std::time::Duration::from_secs(90),
            allow_custom: false,
            cancel: None,
            before: None,
        };
        let states = Mutex::new((0..5).map(|_| State::Waiting).collect::<Vec<_>>());
        let to = dir.0.join("결과");
        super::run(&p, &o, &files, &to, &|i, s| states.lock().unwrap()[i] = s).unwrap();
        for (k, s) in states.into_inner().unwrap().into_iter().enumerate() {
            match s {
                State::Done(r) if k != 3 => {
                    assert_eq!((r.output.clone(), r.events[0].text.as_str()), (to.join(format!("{}월.xlsx", k + 1)), "자료 끝"));
                    assert_eq!(crate::preview::load(&r.output).unwrap().sheets[0].rows[0], [k.to_string(), (k * 10).to_string()]);
                }
                State::Failed(e) if k == 3 => assert!(e.contains("'자료' 시트"), "{e}"),
                s => panic!("{k}: {s:?}"),
            }
        }
        assert_eq!(files.iter().map(|f| std::fs::read(f).unwrap()).collect::<Vec<_>>(), before);
        assert!(super::run(&p, &o, &files, &dir.0, &|_, _| {}).unwrap_err().to_string().contains("다른 폴더"));
    }
}
