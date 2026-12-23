//! 구글시트 업로드 흐름을 clasp 대역으로 확인한다. Node.js가 없으면 건너뛴다.

use exmacro::gsheet::{Clasp, push};
use exmacro::templates::all_templates;
use std::path::Path;

#[test]
fn push_creates_updates_and_keeps_other_files() {
    if std::process::Command::new("node").arg("--version").output().is_err() {
        eprintln!("Node.js가 없어 건너뜀");
        return;
    }
    let remote = std::env::temp_dir().join(format!("exmacro-fake-{}", std::process::id()));
    std::fs::create_dir_all(&remote).unwrap();
    // 이 테스트 파일에는 테스트가 하나뿐이라 환경 변수를 바꿔도 안전하다.
    unsafe { std::env::set_var("FAKE_CLASP_REMOTE", &remote) };
    let script = Path::new(env!("CARGO_MANIFEST_DIR")).join("tests/e2e/fake_clasp.mjs");
    let clasp = Clasp { program: "node".into(), args: vec![script.display().to_string()], via_npx: false };
    assert!(clasp.logged_in().unwrap());

    let mut p = all_templates()[0].to_project();
    assert!(push(&clasp, &p).is_err());
    p.google.sheet_url = "https://docs.google.com/spreadsheets/d/1AbCdEfGhIjKlMnOpQrStUvWx/edit#gid=0".into();
    let first = push(&clasp, &p).unwrap();
    assert!(first.created && first.notes.is_empty());
    let dir = remote.join(&first.script_id);
    let code = || std::fs::read_to_string(dir.join("EXMacro.js")).unwrap();
    assert!(code().contains("function onOpen"));

    // 사용자가 만든 파일은 남고, onOpen이 겹치지 않아야 한다.
    std::fs::write(dir.join("mine.js"), "function onOpen() {}").unwrap();
    p.google.script_id = first.script_id.clone();
    p.macros = vec![all_templates()[1].to_macro()];
    let second = push(&clasp, &p).unwrap();
    assert!(!second.created && second.notes.len() == 1);
    assert!(dir.join("mine.js").exists());
    assert!(!code().contains("function onOpen") && code().contains("중복_행_제거"));

    p.google.script_id = "does_not_exist_0123456789".into();
    assert!(push(&clasp, &p).unwrap_err().to_string().contains("찾을 수 없거나"));
    p.google.script_id = first.script_id;
    unsafe { std::env::set_var("FAKE_CLASP_API_OFF", "1") };
    assert!(push(&clasp, &p).unwrap_err().to_string().contains("Apps Script API가 꺼져"));
    std::fs::remove_dir_all(&remote).unwrap();
}
