//! 자동화용 명령줄 도구

use anyhow::{Context, Result, bail};
use exmacro::{apply, excel, store, templates};
use std::path::{Path, PathBuf};

const HELP: &str = "\
exmacro-cli templates                              기본 템플릿 목록
exmacro-cli export-templates <폴더>                 템플릿을 .exmacro/.bas/.gs/.xlsm으로 내보내기
exmacro-cli export <매크로.exmacro> <결과.bas|.gs>    코드 내보내기
exmacro-cli apply <매크로.exmacro> <엑셀파일> [결과.xlsm]  엑셀 파일에 적용
exmacro-cli run <파일.xlsm> <함수이름>                 Excel로 열어 실행
exmacro-cli mcp                                    MCP 서버로 실행(표준 입출력)";

fn main() -> Result<()> {
    let args: Vec<String> = std::env::args().skip(1).collect();
    let a: Vec<&str> = args.iter().map(String::as_str).collect();
    match a.as_slice() {
        ["templates"] => {
            for t in templates::all_templates() {
                println!("{}\t{}\t{}", t.id, t.name, t.summary);
            }
        }
        ["export-templates", dir] => {
            let dir = Path::new(dir);
            std::fs::create_dir_all(dir)?;
            for t in templates::all_templates() {
                let p = t.to_project();
                let f = |e: &str| dir.join(format!("{}.{e}", t.id));
                store::save(&p, &f("exmacro"))?;
                store::export_code(&p, &f("bas"))?;
                store::export_code(&p, &f("gs"))?;
                let out = f("xlsm");
                if out.exists() {
                    std::fs::remove_file(&out)?;
                }
                let done = apply::new_workbook(&p, &(t.sample)(), &out)?;
                println!("{}\t{}", t.id, done.macros[0].1);
            }
        }
        ["export", src, dst] => store::export_code(&store::load(Path::new(src))?, Path::new(dst))?,
        ["apply", src, xl, rest @ ..] => {
            let xl = PathBuf::from(xl);
            let out = rest.first().map_or_else(|| apply::default_output(&xl), PathBuf::from);
            let p = store::load(Path::new(src))?;
            let issues = exmacro::validate::check(&p, None);
            for i in &issues {
                eprintln!("{:?}: {}", i.level, i.text);
            }
            if exmacro::validate::has_errors(&issues) {
                bail!("오류를 고친 뒤 다시 시도하세요");
            }
            let r = apply::apply_to_excel(&p, &xl, &out)?;
            println!("저장: {}", r.output.display());
            if let Some(b) = r.backup {
                println!("백업: {}", b.display());
            }
            r.notes.iter().for_each(|n| println!("{n}"));
            r.macros.iter().for_each(|(n, id)| println!("매크로: {n} ({id})"));
        }
        ["run", file, name] => excel::open_and_run(Path::new(file), name).context("실행하지 못했습니다")?,
        ["mcp"] => exmacro::mcp::run()?,
        _ => println!("{HELP}"),
    }
    Ok(())
}
