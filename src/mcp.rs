//! MCP(Model Context Protocol) 서버. 표준 입출력으로 한 줄에 JSON-RPC 메시지 하나를 주고받는다.
//!
//! 요청마다 `_meta`로 버전을 알리는 현행 규격과 `initialize`로 시작하는 이전 규격을 모두 받는다.
//! 매크로 실행과 구글 계정에 올리는 일은 사용자가 직접 하도록 도구로 내놓지 않는다.

use crate::codegen::{self, Lang};
use crate::model::*;
use crate::validate::{self, Level};
use crate::{apply, preview, store, templates};
use anyhow::{Context, Result, bail};
use serde::Serialize;
use serde_json::{Map, Value as Json, json};
use std::io::{BufRead, Write};
use std::path::{Path, PathBuf};

/// `_meta`로 버전을 알리는 규격
const MODERN: &[&str] = &["2026-07-28"];
/// `initialize`로 시작하는 규격(최신순)
const LEGACY: &[&str] = &["2025-11-25", "2025-06-18", "2025-03-26", "2024-11-05"];
const META_VERSION: &str = "io.modelcontextprotocol/protocolVersion";

const INSTRUCTIONS: &str = "\
EXMacro는 블록으로 만든 매크로를 Excel VBA와 구글시트 Apps Script로 바꾸고 엑셀 파일에 넣는 도구입니다.
순서: 1) 대상 파일이 있으면 inspect_workbook으로 시트와 열을 확인 2) list_templates/get_template 또는 \
get_block_reference로 블록 형식 확인 3) project JSON 작성 4) validate_macro로 검사 5) apply_to_excel, \
save_project 또는 generate_code. 매크로 실행은 사용자가 Excel에서 직접 합니다. 파일 경로는 절대 경로로 적습니다.";

/// 표준 입력이 닫힐 때까지 요청을 처리한다.
pub fn serve(input: impl BufRead, mut output: impl Write) -> std::io::Result<()> {
    for line in input.split(b'\n') {
        let line = line?;
        let line = line.strip_prefix(b"\xef\xbb\xbf").unwrap_or(&line).trim_ascii();
        if line.is_empty() {
            continue;
        }
        let reply = match serde_json::from_slice::<Json>(line) {
            Ok(m) => handle(&m),
            Err(e) => Some(error(None, -32700, &format!("JSON을 읽을 수 없습니다: {e}"))),
        };
        if let Some(r) = reply {
            output.write_all(r.to_string().as_bytes())?;
            output.write_all(b"\n")?;
            output.flush()?;
        }
    }
    Ok(())
}

fn error(id: Option<&Json>, code: i32, message: &str) -> Json {
    let mut e = json!({ "jsonrpc": "2.0", "error": { "code": code, "message": message } });
    if let Some(id) = id {
        e["id"] = id.clone();
    }
    e
}

fn server_info() -> Json {
    json!({ "name": "exmacro", "title": "EXMacro", "version": env!("CARGO_PKG_VERSION") })
}

/// 요청 하나를 처리한다. 알림에는 답하지 않는다.
pub fn handle(m: &Json) -> Option<Json> {
    let id = m.get("id").filter(|i| i.is_string() || i.is_number());
    let Some(method) = m.get("method").and_then(Json::as_str) else {
        // 응답 메시지는 무시하고, 그 밖의 것은 잘못된 요청이다.
        let is_reply = m.get("result").is_some() || m.get("error").is_some();
        return (!is_reply).then(|| error(id, -32600, "올바른 JSON-RPC 요청이 아닙니다"));
    };
    m.get("id")?;
    if id.is_none() {
        return Some(error(None, -32600, "id는 글자나 숫자여야 합니다"));
    }
    let empty = json!({});
    let params = m.get("params").unwrap_or(&empty);
    let version = params["_meta"][META_VERSION].as_str();
    if let Some(v) = version.filter(|v| !MODERN.contains(v)) {
        let mut e = error(id, -32022, "Unsupported protocol version");
        e["error"]["data"] = json!({ "supported": MODERN, "requested": v });
        return Some(e);
    }
    let cache = |mut r: Json| {
        r["ttlMs"] = json!(3_600_000);
        r["cacheScope"] = json!("public");
        r
    };
    let mut result = match method {
        "initialize" => {
            let want = params["protocolVersion"].as_str().unwrap_or_default();
            let v = LEGACY.iter().find(|v| **v == want).unwrap_or(&LEGACY[0]);
            json!({
                "protocolVersion": v,
                "capabilities": { "tools": {} },
                "serverInfo": server_info(),
                "instructions": INSTRUCTIONS,
            })
        }
        "server/discover" => cache(json!({
            "supportedVersions": MODERN,
            "capabilities": { "tools": {} },
            "instructions": INSTRUCTIONS,
        })),
        "ping" => json!({}),
        "tools/list" => {
            let list = json!({ "tools": tools() });
            if version.is_some() { cache(list) } else { list }
        }
        "tools/call" => {
            let name = params["name"].as_str().unwrap_or_default();
            if !tools().iter().any(|t| t["name"] == name) {
                return Some(error(id, -32602, &format!("없는 도구입니다: {name}")));
            }
            let none = Map::new();
            let args = params["arguments"].as_object().unwrap_or(&none);
            // 도구 하나의 문제로 서버가 멈추지 않게 한다.
            let r = std::panic::catch_unwind(std::panic::AssertUnwindSafe(|| call(name, args)))
                .unwrap_or_else(|_| Err(anyhow::anyhow!("내부 오류로 처리하지 못했습니다")));
            let (text, failed) = match r {
                Ok(v) => (v.as_str().map_or_else(|| v.to_string(), str::to_string), false),
                Err(e) => (format!("{e:#}"), true),
            };
            json!({ "content": [{ "type": "text", "text": text }], "isError": failed })
        }
        _ => return Some(error(id, -32601, &format!("지원하지 않는 요청입니다: {method}"))),
    };
    if version.is_some() || method == "server/discover" {
        result["resultType"] = json!("complete");
        result["_meta"] = json!({ "io.modelcontextprotocol/serverInfo": server_info() });
    }
    Some(json!({ "jsonrpc": "2.0", "id": id, "result": result }))
}

fn tools() -> Vec<Json> {
    let with_project = |extra: Json, required: &[&str]| {
        let mut props = json!({
            "project": {
                "type": "object",
                "description": "매크로 모음. 블록 형식은 get_block_reference, 완성된 예는 get_template으로 확인",
                "properties": {
                    "name": { "type": "string", "description": "모음 이름(구글시트에서는 메뉴 이름)" },
                    "macros": {
                        "type": "array",
                        "items": {
                            "type": "object",
                            "properties": {
                                "name": { "type": "string" },
                                "description": { "type": "string" },
                                "steps": { "type": "array", "items": { "type": "object" }, "description": "차례로 실행할 블록" }
                            },
                            "required": ["name", "steps"]
                        }
                    }
                },
                "required": ["name", "macros"]
            },
            "project_path": { "type": "string", "description": "project 대신 쓸 .exmacro 파일의 절대 경로" }
        });
        for (k, v) in extra.as_object().into_iter().flatten() {
            props[k] = v.clone();
        }
        json!({ "type": "object", "properties": props, "required": required })
    };
    let path = |d: &str| json!({ "type": "string", "description": d });
    let tool = |name: &str, title: &str, desc: &str, schema: Json, read_only: bool| {
        json!({
            "name": name, "title": title, "description": desc, "inputSchema": schema,
            "annotations": { "title": title, "readOnlyHint": read_only, "destructiveHint": false, "openWorldHint": false }
        })
    };
    let nothing = json!({ "type": "object", "additionalProperties": false });
    let overwrite = json!({ "type": "boolean", "description": "이미 있는 파일을 바꿀지 여부(기본 false)" });
    let mut list = vec![
        tool("list_templates", "템플릿 목록", "바로 쓸 수 있는 기본 매크로의 id, 이름, 설명을 돌려준다.", nothing.clone(), true),
        tool(
            "get_template",
            "템플릿 가져오기",
            "기본 매크로 하나를 고쳐 쓸 수 있는 project JSON으로 돌려준다.",
            json!({ "type": "object", "properties": { "id": { "type": "string", "description": "list_templates의 id" } }, "required": ["id"] }),
            true,
        ),
        tool("get_block_reference", "블록 설명서", "쓸 수 있는 모든 블록의 JSON 예시, 선택값, 범위와 {변수} 문법을 돌려준다. project를 직접 작성하기 전에 읽는다.", nothing, true),
        tool(
            "inspect_workbook",
            "엑셀 파일 살펴보기",
            "엑셀 파일(.xlsx/.xlsm/.xls/.xlsb)의 시트 이름, 크기, 앞부분 데이터를 읽는다. 파일은 바꾸지 않는다.",
            json!({
                "type": "object",
                "properties": {
                    "path": path("엑셀 파일의 절대 경로"),
                    "max_rows": { "type": "integer", "minimum": 1, "maximum": 200, "description": "시트마다 읽을 행 수(기본 10)" }
                },
                "required": ["path"]
            }),
            true,
        ),
        tool(
            "validate_macro",
            "매크로 검사",
            "실행하기 전에 잘못된 범위, 없는 시트, 정의하지 않은 변수 등을 찾는다.",
            with_project(json!({ "workbook": path("시트 이름까지 확인할 엑셀 파일의 절대 경로(선택)") }), &[]),
            true,
        ),
        tool(
            "generate_code",
            "코드 만들기",
            "매크로를 VBA 또는 구글시트 Apps Script 코드로 바꿔 돌려준다.",
            with_project(json!({ "language": { "type": "string", "enum": ["vba", "apps_script"] } }), &["language"]),
            true,
        ),
        tool(
            "save_project",
            "파일로 저장",
            "확장자에 따라 저장한다: .exmacro(EXMacro 앱에서 편집), .bas(VBA), .gs/.js(Apps Script).",
            with_project(json!({ "path": path("저장할 파일의 절대 경로"), "overwrite": overwrite.clone() }), &["path"]),
            false,
        ),
        tool(
            "apply_to_excel",
            "엑셀에 적용",
            "매크로를 엑셀 파일에 넣어 .xlsm으로 저장한다. .xlsx 원본은 바꾸지 않고, 있던 .xlsm을 바꿀 때는 백업을 남긴다. 매크로를 실행하지는 않는다.",
            with_project(
                json!({
                    "source": path("매크로를 넣을 엑셀 파일의 절대 경로. 비우면 새 파일을 만든다"),
                    "output": path("저장할 .xlsm의 절대 경로. 비우면 source와 같은 이름의 .xlsm"),
                    "overwrite": overwrite
                }),
                &[],
            ),
            false,
        ),
    ];
    if editor().is_some() {
        list.push(tool(
            "open_in_editor",
            "EXMacro 앱에서 열기",
            "사용자가 눈으로 확인하고 고칠 수 있게 .exmacro 또는 엑셀 파일을 EXMacro 앱으로 연다.",
            json!({ "type": "object", "properties": { "path": path("파일의 절대 경로") }, "required": ["path"] }),
            false,
        ));
    }
    list
}

/// 화면이 있는 앱의 위치
fn editor() -> Option<PathBuf> {
    let p = std::env::current_exe().ok()?.with_file_name(if cfg!(windows) { "exmacro.exe" } else { "exmacro" });
    p.is_file().then_some(p)
}

type Args = Map<String, Json>;

fn text<'a>(a: &'a Args, key: &str) -> Option<&'a str> {
    a.get(key).and_then(Json::as_str).filter(|s| !s.trim().is_empty())
}

fn file(a: &Args, key: &str) -> Result<Option<PathBuf>> {
    let Some(s) = text(a, key) else { return Ok(None) };
    let p = PathBuf::from(s.trim());
    if !p.is_absolute() {
        bail!("{key}는 절대 경로여야 합니다: {s}");
    }
    Ok(Some(p))
}

fn need_file(a: &Args, key: &str) -> Result<PathBuf> {
    file(a, key)?.with_context(|| format!("{key}가 필요합니다"))
}

fn ext(p: &Path) -> String {
    p.extension().map(|e| e.to_string_lossy().to_lowercase()).unwrap_or_default()
}

fn project(a: &Args) -> Result<Project> {
    if let Some(p) = file(a, "project_path")? {
        if a.contains_key("project") {
            bail!("project와 project_path 가운데 하나만 적으세요");
        }
        return store::load(&p);
    }
    let raw = a.get("project").context("project 또는 project_path가 필요합니다")?;
    // 객체를 글자로 감싸 보내는 클라이언트도 받는다.
    let mut v = match raw.as_str() {
        Some(s) => serde_json::from_str(s).context("project가 올바른 JSON이 아닙니다")?,
        None => raw.clone(),
    };
    let o = v.as_object_mut().context("project는 객체여야 합니다")?;
    o.entry("version").or_insert(json!(FORMAT_VERSION));
    if let Some(ms) = o.get("macros").and_then(Json::as_array) {
        for (i, m) in ms.iter().enumerate() {
            check_steps(&m["steps"], &format!("macros[{i}].steps"))?;
        }
    }
    let p = store::from_json(&v.to_string())?;
    if p.macros.is_empty() {
        bail!("macros가 비어 있습니다");
    }
    Ok(p)
}

/// 형식이 틀린 블록의 위치를 알려 준다. 안쪽 블록부터 확인한다.
fn check_steps(steps: &Json, at: &str) -> Result<()> {
    let list = steps.as_array().with_context(|| format!("{at}는 블록 배열이어야 합니다"))?;
    for (i, s) in list.iter().enumerate() {
        let here = format!("{at}[{i}]");
        for k in ["body", "then", "otherwise"] {
            if s.get(k).is_some_and(Json::is_array) {
                check_steps(&s[k], &format!("{here}.{k}"))?;
            }
        }
        if let Err(e) = serde_json::from_value::<Step>(s.clone()) {
            let a = s["action"].as_str().unwrap_or("?");
            let sample = Action::palette().into_iter().filter_map(|p| serde_json::to_value(p).ok()).find(|p| p["action"] == a);
            match sample {
                Some(x) => bail!("{here} ({a}) 블록의 형식이 올바르지 않습니다: {e}. 올바른 예: {x}"),
                None => bail!("{here}: 없는 블록입니다: {a}. get_block_reference에서 쓸 수 있는 블록을 확인하세요"),
            }
        }
    }
    Ok(())
}

fn issues(p: &Project, sheets: Option<&[String]>) -> (Vec<Json>, bool) {
    let all = validate::check(p, sheets);
    let list = all
        .iter()
        .map(|i| {
            json!({
                "level": if i.level == Level::Error { "error" } else { "warning" },
                "macro": p.macros[i.macro_index].name,
                "block": block_path(&i.path),
                "message": i.text,
            })
        })
        .collect();
    (list, validate::has_errors(&all))
}

/// 사람이 읽는 블록 위치. 예: `3 > 1`은 세 번째 블록 안의 첫 번째 블록
fn block_path(path: &[(usize, usize)]) -> String {
    let part = |k: usize| {
        let otherwise = k > 0 && path[k - 1].1 == 1;
        format!("{}{}", if otherwise { "otherwise " } else { "" }, path[k].0 + 1)
    };
    (0..path.len()).map(part).collect::<Vec<_>>().join(" > ")
}

/// 오류가 있으면 멈추고, 없으면 경고 목록을 돌려준다.
fn checked(p: &Project, sheets: Option<&[String]>) -> Result<Vec<Json>> {
    let (list, bad) = issues(p, sheets);
    if bad {
        bail!("매크로에 오류가 있어 멈췄습니다: {}", Json::from(list));
    }
    Ok(list)
}

fn sheet_names(p: &Path) -> Result<Vec<String>> {
    Ok(preview::load(p)?.sheet_names().map(str::to_string).collect())
}

fn call(name: &str, a: &Args) -> Result<Json> {
    let overwrite = a.get("overwrite").and_then(Json::as_bool).unwrap_or(false);
    Ok(match name {
        "list_templates" => templates::all_templates()
            .iter()
            .map(|t| json!({ "id": t.id, "name": t.name, "summary": t.summary }))
            .collect(),
        "get_template" => {
            let id = text(a, "id").context("id가 필요합니다")?;
            let all = templates::all_templates();
            let t = all.iter().find(|t| t.id == id || t.name == id).with_context(|| {
                format!("없는 템플릿입니다: {id}. 있는 것: {}", all.iter().map(|t| t.id).collect::<Vec<_>>().join(", "))
            })?;
            serde_json::to_value(t.to_project())?
        }
        "get_block_reference" => reference(),
        "inspect_workbook" => {
            let p = preview::load(&need_file(a, "path")?)?;
            let max = a.get("max_rows").and_then(Json::as_u64).unwrap_or(10).clamp(1, 200) as usize;
            p.sheets
                .iter()
                .map(|s| {
                    let rows = &s.rows[..s.rows.len().min(max)];
                    let width = rows.iter().map(Vec::len).max().unwrap_or(0) as u32;
                    json!({
                        "sheet": s.name, "total_rows": s.total_rows, "total_columns": s.total_cols,
                        "columns": (1..=width).map(crate::addr::num_to_col).collect::<Vec<_>>(),
                        "rows_from_1": rows,
                    })
                })
                .collect()
        }
        "validate_macro" => {
            let names = file(a, "workbook")?.map(|w| sheet_names(&w)).transpose()?;
            let (list, bad) = issues(&project(a)?, names.as_deref());
            json!({ "ok": !bad, "issues": list })
        }
        "generate_code" => {
            let lang = match text(a, "language") {
                Some("vba") => Lang::Vba,
                Some("apps_script") => Lang::Gas,
                _ => bail!("language는 vba 또는 apps_script여야 합니다"),
            };
            let p = project(a)?;
            checked(&p, None)?;
            Json::from(codegen::generate(&p, lang).code)
        }
        "save_project" => {
            let (p, out) = (project(a)?, need_file(a, "path")?);
            if out.exists() && !overwrite {
                bail!("이미 있는 파일입니다: {}. 바꾸려면 overwrite를 true로 하세요", out.display());
            }
            match ext(&out).as_str() {
                "exmacro" => store::save(&p, &out)?,
                "bas" | "gs" | "js" => {
                    checked(&p, None)?;
                    store::export_code(&p, &out)?;
                }
                _ => bail!("확장자는 .exmacro, .bas, .gs, .js 가운데 하나여야 합니다"),
            }
            json!({ "saved": out.display().to_string() })
        }
        "apply_to_excel" => {
            let (p, source) = (project(a)?, file(a, "source")?);
            let out = match (file(a, "output")?, &source) {
                (Some(o), _) => o,
                (None, Some(s)) => apply::default_output(s),
                (None, None) => bail!("source나 output 가운데 하나는 필요합니다"),
            };
            if ext(&out) != "xlsm" {
                bail!("output의 확장자는 .xlsm이어야 합니다");
            }
            // 원본에 매크로만 넣는 것이 아니라 다른 파일을 덮어쓰는 경우에는 허락을 받는다.
            if out.exists() && source.as_ref() != Some(&out) && !overwrite {
                bail!(
                    "이미 있는 파일입니다: {0}. 그 파일에 매크로만 넣으려면 source를 {0}(으)로, 내용까지 바꾸려면 overwrite를 true로 하세요",
                    out.display()
                );
            }
            // 읽을 수 없는 형식(CSV 등)은 시트 이름 확인만 건너뛴다.
            let names = source.as_deref().and_then(|s| sheet_names(s).ok());
            let warnings = checked(&p, names.as_deref())?;
            let r = match &source {
                Some(s) => apply::apply_to_excel(&p, s, &out)?,
                None => apply::new_workbook(&p, &[], &out)?,
            };
            json!({
                "output": r.output.display().to_string(),
                "backup": r.backup.map(|b| b.display().to_string()),
                "macros": r.macros.iter().map(|(n, id)| json!({ "name": n, "vba_name": id })).collect::<Vec<_>>(),
                "notes": r.notes,
                "warnings": warnings,
                "next": "Excel에서 파일을 열어 '콘텐츠 사용'을 누르고 Alt+F8에서 실행하도록 사용자에게 안내하세요.",
            })
        }
        "open_in_editor" => {
            let p = need_file(a, "path")?;
            if !["exmacro", "xlsx", "xlsm", "xls", "xlsb", "csv"].contains(&ext(&p).as_str()) || !p.is_file() {
                bail!("열 수 있는 .exmacro 또는 엑셀 파일이 아닙니다: {}", p.display());
            }
            use std::process::{Command, Stdio};
            Command::new(editor().context("EXMacro 앱을 찾을 수 없습니다")?)
                .arg(&p)
                .stdin(Stdio::null())
                .stdout(Stdio::null())
                .stderr(Stdio::null())
                .spawn()
                .context("EXMacro 앱을 열 수 없습니다")?;
            json!({ "opened": p.display().to_string() })
        }
        _ => bail!("없는 도구입니다: {name}"),
    })
}

fn reference() -> Json {
    fn names<T: Serialize>(all: &[T]) -> Json {
        json!(all)
    }
    let blocks: Vec<Json> = Action::palette()
        .into_iter()
        .map(|x| json!({ "title": x.title(), "category": x.category().label(), "example": x }))
        .collect();
    let value = |v: Value, d: &str| json!({ "json": v, "meaning": d });
    json!({
        "project": { "name": "모음 이름", "macros": [{ "name": "매크로 이름", "description": "설명", "steps": ["블록…"] }] },
        "ranges": {
            "A1": "셀 하나", "A1:D10": "고정 범위", "A2:D": "2행부터 마지막 데이터 행까지", "*": "A1부터 전체 데이터",
            "D{행}": "for_each_row 안에서 현재 행의 D열"
        },
        "text_tokens": {
            "{변수이름}": "변수 값", "{오늘}": "yyyy-mm-dd", "{지금}": "현재 시각",
            "{행}": "for_each_row 안의 현재 행 번호", "{열:B}": "for_each_row 안의 현재 행 B열 값"
        },
        "sheet": [SheetRef::Current, SheetRef::named("시트 이름")],
        "value": [
            value(Value::text("글자 {변수}"), "글자"), value(Value::num("10"), "숫자(글자로 적음)"),
            value(Value::Cell(Target::cur("A1")), "셀 값"), value(Value::RowCell("B".into()), "for_each_row 안의 현재 행 B열"),
            value(Value::var("이름"), "변수"), value(Value::RowNumber, "현재 행 번호"),
            value(Value::Today, "오늘 날짜"), value(Value::Now, "현재 시각")
        ],
        "choices": {
            "op (비교: if, highlight, filter)": names(CmpOp::ALL), "op (calc)": names(MathOp::ALL),
            "op (text_transform)": names(TextOp::ALL), "op (rows_cols)": names(InsDel::ALL), "axis": names(RowOrCol::ALL),
            "func": names(AggFunc::ALL), "what (clear)": names(ClearWhat::ALL), "mode (copy)": names(CopyMode::ALL),
            "kind (chart)": names(ChartKind::ALL), "align (format)": names(Align::ALL), "if_exists": names(IfExists::ALL)
        },
        "notes": [
            "color는 [빨강, 초록, 파랑] 0~255이고 null이면 바꾸지 않는다.",
            "어느 블록이든 \"enabled\": false를 넣으면 실행에서 뺀다.",
            "for_each_row 안에서 행을 지울 때는 bottom_up을 true로 한다.",
            "custom 블록은 두 언어의 코드를 직접 적는다. 다른 블록으로 할 수 없을 때만 쓰고, 내용을 사용자에게 알린다."
        ],
        "blocks": blocks
    })
}

/// 표준 입출력으로 MCP 서버를 실행한다.
pub fn run() -> std::io::Result<()> {
    #[cfg(windows)]
    no_inherit();
    serve(std::io::stdin().lock(), std::io::stdout().lock())
}

/// 편집기를 띄운 뒤 서버가 끝나도 통로가 열린 채 남지 않도록, 표준 입출력을 물려주지 않는다.
#[cfg(windows)]
fn no_inherit() {
    use std::os::windows::io::AsRawHandle;
    use windows::Win32::Foundation::{HANDLE, HANDLE_FLAG_INHERIT, HANDLE_FLAGS, SetHandleInformation};
    for h in [std::io::stdin().as_raw_handle(), std::io::stdout().as_raw_handle(), std::io::stderr().as_raw_handle()] {
        if !h.is_null() {
            let _ = unsafe { SetHandleInformation(HANDLE(h), HANDLE_FLAG_INHERIT.0, HANDLE_FLAGS(0)) };
        }
    }
}

#[cfg(test)]
mod tests {
    use super::*;

    fn modern(method: &str, mut params: Json) -> Json {
        params["_meta"] = json!({ META_VERSION: "2026-07-28", "io.modelcontextprotocol/clientCapabilities": {} });
        handle(&json!({ "jsonrpc": "2.0", "id": 1, "method": method, "params": params })).unwrap()
    }

    /// (결과 글자, 실패 여부)
    fn tool(name: &str, args: Json) -> (String, bool) {
        let r = modern("tools/call", json!({ "name": name, "arguments": args }));
        (r["result"]["content"][0]["text"].as_str().unwrap().into(), r["result"]["isError"].as_bool().unwrap())
    }

    #[test]
    fn both_protocol_eras() {
        let init = |v: &str| {
            let p = json!({ "protocolVersion": v, "capabilities": {}, "clientInfo": {} });
            handle(&json!({ "jsonrpc": "2.0", "id": "a", "method": "initialize", "params": p })).unwrap()
        };
        assert_eq!(init("2025-06-18")["result"]["protocolVersion"], "2025-06-18");
        assert_eq!(init("1999-01-01")["result"]["protocolVersion"], LEGACY[0]);
        assert_eq!(init("2025-06-18")["id"], "a");

        let d = modern("server/discover", json!({}));
        assert_eq!(d["result"]["supportedVersions"], json!(MODERN));
        assert_eq!(d["result"]["resultType"], "complete");
        let bad = json!({ "jsonrpc": "2.0", "id": 2, "method": "tools/list", "params": { "_meta": { META_VERSION: "1900-01-01" } } });
        assert_eq!(handle(&bad).unwrap()["error"]["code"], -32022);
    }

    #[test]
    fn stream_survives_bad_input() {
        let input = "\u{feff}{깨짐\n\n{\"jsonrpc\":\"2.0\",\"method\":\"notifications/initialized\"}\n{\"jsonrpc\":\"2.0\",\"id\":null,\"method\":\"ping\"}\r\n{\"jsonrpc\":\"2.0\",\"id\":7,\"method\":\"nope\"}\n{\"jsonrpc\":\"2.0\",\"id\":8,\"method\":\"ping\"}";
        let mut out = vec![];
        serve(input.as_bytes(), &mut out).unwrap();
        let v: Vec<Json> = String::from_utf8(out).unwrap().lines().map(|l| serde_json::from_str(l).unwrap()).collect();
        assert_eq!(v.iter().map(|x| x["error"]["code"].as_i64()).collect::<Vec<_>>(), [Some(-32700), Some(-32600), Some(-32601), None]);
        assert_eq!(v[3], json!({ "jsonrpc": "2.0", "id": 8, "result": {} }));
    }

    /// 설명서에 실린 모든 예시는 그대로 쓸 수 있어야 한다.
    #[test]
    fn reference_examples_parse() {
        let r = reference();
        let steps: Vec<_> = r["blocks"].as_array().unwrap().iter().map(|b| b["example"].clone()).collect();
        assert_eq!(steps.len(), Action::palette().len());
        check_steps(&json!(steps), "steps").unwrap();
    }

    #[test]
    fn errors_point_to_the_block() {
        let p = |step: Json| json!({ "project": { "name": "가", "macros": [{ "name": "나", "steps": [{ "action": "for_each_sheet", "exclude": "", "body": [step] }] }] } });
        let (t, bad) = tool("validate_macro", p(json!({ "action": "auto_fit" })));
        assert!(bad && t.contains("macros[0].steps[0].body[0]") && t.contains("올바른 예"), "{t}");
        let (t, bad) = tool("validate_macro", p(json!({ "action": "format_disk" })));
        assert!(bad && t.contains("없는 블록"), "{t}");
        // 시트를 생략하면 현재 시트로 본다.
        let (t, bad) = tool("validate_macro", p(json!({ "action": "auto_fit", "target": { "range": "*" } })));
        assert!(!bad && t.contains("\"ok\":true"), "{t}");
        assert_eq!(modern("tools/call", json!({ "name": "run_macro" }))["error"]["code"], -32602);
    }

    #[test]
    fn template_to_workbook_without_losing_files() {
        let dir = std::env::temp_dir().join(format!("exmacro-mcp-{}", std::process::id()));
        std::fs::create_dir_all(&dir).unwrap();
        let f = |n: &str| dir.join(n).display().to_string();
        let (t, _) = tool("get_template", json!({ "id": "06_low_stock" }));
        let p: Json = serde_json::from_str(&t).unwrap();

        let (code, bad) = tool("generate_code", json!({ "project": p, "language": "apps_script" }));
        assert!(!bad && code.contains("function onOpen"));
        let save = |over: bool| tool("save_project", json!({ "project": p, "path": f("재고.exmacro"), "overwrite": over })).1;
        assert_eq!([save(false), save(false), save(true)], [false, true, false]);

        let make = json!({ "project_path": f("재고.exmacro"), "output": f("재고.xlsm") });
        let (t, bad) = tool("apply_to_excel", make.clone());
        assert!(!bad && t.contains("재고_부족_알림"), "{t}");
        assert!(tool("apply_to_excel", make).1, "허락 없이 덮어쓰면 안 된다");
        let (t, bad) = tool("apply_to_excel", json!({ "project_path": f("재고.exmacro"), "source": f("재고.xlsm") }));
        assert!(!bad && t.contains(".bak-"), "{t}");
        let (t, bad) = tool("inspect_workbook", json!({ "path": f("재고.xlsm") }));
        assert!(!bad && t.contains("\"sheet\""), "{t}");

        assert!(tool("save_project", json!({ "project": p, "path": "상대.exmacro" })).1);
        assert!(tool("save_project", json!({ "project": p, "path": f("a.bat") })).1);
        std::fs::remove_dir_all(dir).unwrap();
    }
}
