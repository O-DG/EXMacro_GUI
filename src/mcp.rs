//! MCP(Model Context Protocol) 서버. 표준 입출력으로 한 줄에 JSON-RPC 메시지 하나를 주고받는다.
//!
//! 요청마다 `_meta`로 버전을 알리는 현행 규격과 `initialize`로 시작하는 이전 규격을 모두 받는다.
//! 실행은 블록으로 만든 매크로를 사본에서만 하고(`run`), 구글 계정에 올리는 일은 사용자가 직접 하도록 내놓지 않는다.

use crate::batch::{self, State};
use crate::codegen::{self, Lang};
use crate::model::*;
use crate::preview::Preview;
use crate::validate::{self, Book, Level};
use crate::{addr, apply, excel, fit, preview, recipes, run as runner, store, templates, tree, workbook};
use anyhow::{Context, Result, bail};
use base64::{Engine, prelude::BASE64_STANDARD as STANDARD};
use serde::Serialize;
use serde_json::{Map, Value as Json, json};
use std::io::{BufRead, Write};
use std::path::{Path, PathBuf};
use std::sync::{Mutex, PoisonError};

/// `_meta`로 버전을 알리는 규격
const MODERN: &[&str] = &["2026-07-28"];
/// `initialize`로 시작하는 규격(최신순)
const LEGACY: &[&str] = &["2025-11-25", "2025-06-18", "2025-03-26", "2024-11-05"];
const META_VERSION: &str = "io.modelcontextprotocol/protocolVersion";

const INSTRUCTIONS: &str = "\
EXMacro는 블록으로 만든 매크로를 Excel VBA와 구글시트 Apps Script로 바꾸고, 실제 Excel에서 실행해 결과 파일을 만드는 도구입니다.
순서: 1) 대상 파일이 있으면 inspect_workbook으로 시트와 열을 확인하고, 없으면 create_workbook으로 데이터가 든 파일을 만듦 \
2) list_templates에 비슷한 것이 있으면 get_template에 path를 함께 적어 그 파일에 맞춘 project를 받고, 없으면 get_block_reference로 블록 형식 확인 3) project JSON 작성 4) run_in_excel로 실행하고 \
돌려받은 메시지, 값, errors를 확인해 틀린 곳이 있으면 블록을 고쳐 다시 실행 5) 꾸미거나 차트를 넣었으면 view_workbook으로 모양을 보고 고침 6) 사용자에게 결과 파일의 위치와 확인한 값을 알림. \
같은 일을 여러 파일에 하려면 한 파일로 확인한 뒤 run_on_files, 매크로만 넣어 달라고 하면 apply_to_excel, 코드만 필요하면 generate_code나 save_project를 씁니다. \
원본 파일은 바꾸지 말고 output을 따로 적습니다. 파일 경로는 절대 경로로 적습니다.";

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
            let all = tools();
            let Some(tool) = all.iter().find(|t| t["name"] == name) else {
                return Some(error(id, -32602, &format!("없는 도구입니다: {name}")));
            };
            let none = Map::new();
            let args = params["arguments"].as_object().unwrap_or(&none);
            // 도구 하나의 문제로 서버가 멈추지 않게 한다.
            let mut images = vec![];
            let r = known(tool, args).and_then(|()| {
                std::panic::catch_unwind(std::panic::AssertUnwindSafe(|| call(name, args, &mut images)))
                    .unwrap_or_else(|_| Err(anyhow::anyhow!("내부 오류로 처리하지 못했습니다")))
            });
            let (text, failed) = match r {
                Ok(v) => (v.as_str().map_or_else(|| v.to_string(), str::to_string), false),
                Err(e) => (format!("{e:#}"), true),
            };
            let mut content = vec![json!({ "type": "text", "text": text })];
            for (sheet, png) in images {
                content.push(json!({ "type": "text", "text": format!("시트: {sheet}") }));
                content.push(json!({ "type": "image", "mimeType": "image/png", "data": STANDARD.encode(png) }));
            }
            json!({ "content": content, "isError": failed })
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
        tool("list_templates", "템플릿 목록", "바로 쓸 수 있는 기본 매크로의 id, 이름, 설명을 돌려준다. calculation이 있는 것은 수식으로 새 열 하나를 채우는 계산으로, get_template으로 받은 steps를 다른 매크로에 이어 붙여 쓴다.", nothing.clone(), true),
        tool(
            "get_template",
            "템플릿 가져오기",
            "기본 매크로 하나를 고쳐 쓸 수 있는 project JSON으로 돌려준다. path를 적으면 그 파일의 시트와 열에 맞춘 project와, 저절로 고른 시트와 열(fields), 열 제목으로 본 행(title_rows), 고르지 못한 항목(missing)을 돌려준다. 한 시트에 표가 나란히 있으면 쓸 표와 나머지 표(side_by_side)도 알려 준다. 틀린 것이 있으면 choices, title_rows, table_columns를 적어 다시 부른다.",
            json!({
                "type": "object",
                "properties": {
                    "id": { "type": "string", "description": "list_templates의 id" },
                    "path": path("맞출 엑셀 파일의 절대 경로(선택). 바꾸지 않는다"),
                    "sheet": { "type": "string", "description": "매크로를 실행할 때 보고 있을 시트. 비우면 짐작한다" },
                    "choices": { "type": "object", "additionalProperties": { "type": "string" }, "description": "직접 고를 것: {\"항목 이름(fields의 label)\": \"값\"}. 열은 \"C\"나 \"B, D\"처럼, 여러 시트는 쉼표로 나눠 적는다" },
                    "title_rows": { "type": "object", "additionalProperties": { "type": "integer" }, "description": "열 제목이 있는 행이 다르면: {\"시트 이름\": 3}" },
                    "table_columns": { "type": "object", "additionalProperties": { "type": "string" }, "description": "표가 나란히 있는 시트에서 다른 표를 쓰려면 그 표의 열 하나: {\"시트 이름\": \"H\"}" }
                },
                "required": ["id"]
            }),
            true,
        ),
        tool("get_block_reference", "블록 설명서", "쓸 수 있는 모든 블록의 JSON 예시, 선택값, 범위와 {변수} 문법을 돌려준다. project를 직접 작성하기 전에 읽는다.", nothing, true),
        tool(
            "inspect_workbook",
            "엑셀 파일 살펴보기",
            "엑셀 파일(.xlsx/.xlsm/.xls/.xlsb)의 시트 이름, 크기, 앞부분 데이터와 수식, 오류 값이 든 셀을 읽는다. stored_as_text는 숫자나 날짜가 글자로 저장된 열로, 합계나 정렬 전에 그 op의 text_transform 블록으로 바꿔야 한다. side_by_side는 한 시트에 나란히 있는 서로 다른 표의 범위(첫 행이 열 제목)로, * 대신 이 범위를 쓴다. spilled는 수식 하나(=FILTER, =UNIQUE 등)의 결과가 채운 범위로, 정렬하거나 행을 지울 수 없으므로 copy(mode는 values)로 다른 시트에 값만 옮겨 쓴다. 파일은 바꾸지 않는다.",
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
            "create_workbook",
            "엑셀 파일 만들기",
            "표 데이터로 새 .xlsx 파일을 만든다. 서식, 차트, 집계는 이 파일을 source로 run_in_excel에서 더한다.",
            json!({
                "type": "object",
                "properties": {
                    "path": path("만들 .xlsx 파일의 절대 경로"),
                    "sheets": {
                        "type": "array",
                        "minItems": 1,
                        "items": {
                            "type": "object",
                            "properties": {
                                "name": { "type": "string" },
                                "rows": {
                                    "type": "array",
                                    "items": { "type": "array" },
                                    "description": "A1부터 넣을 행. 숫자는 숫자로, 날짜는 \"2026-01-31\"로, 수식은 \"=B2*C2\"로 적는다. 그대로 글자로 넣으려면 {\"text\": \"=…\"}. 빈칸은 null"
                                }
                            },
                            "required": ["name", "rows"]
                        }
                    },
                    "overwrite": overwrite.clone()
                },
                "required": ["path", "sheets"]
            }),
            false,
        ),
        tool(
            "run_in_excel",
            "Excel에서 실행",
            "매크로를 보이지 않는 실제 Excel에서 source의 사본에 실행하고 결과를 output으로 저장한다. 매크로가 보인 메시지와 결과 시트의 값, 수식 오류를 돌려주므로 맞게 됐는지 확인할 수 있다. 실패하면 파일을 만들지 않는다. 매크로가 만든 다른 파일(PDF, 새 엑셀 파일, CSV)은 output과 같은 폴더에 둔다. 폴더의 파일을 합치는 블록은 source가 있는 폴더를 기준으로 찾는다. Excel이 설치된 Windows에서만 된다.",
            with_project(
                json!({
                    "source": path("실행할 엑셀 파일의 절대 경로. 비우면 빈 파일에서 시작한다. 바뀌지 않는다"),
                    "output": path("결과를 저장할 절대 경로. .xlsx는 결과만, .xlsm은 결과와 매크로를 담는다"),
                    "macros": { "type": "array", "items": { "type": "string" }, "description": "실행할 매크로 이름을 차례대로. 비우면 전부 적힌 차례로 실행한다. 다른 매크로가 run_macro로 부르는 것은 따로 실행하지 않는다" },
                    "start_sheet": { "type": "string", "description": "실행할 때 '현재 시트'가 될 시트. 비우면 파일을 저장할 때 열려 있던 시트" },
                    "inputs": { "type": "object", "additionalProperties": { "type": "string" }, "description": "ask 블록에 넣을 값: {\"변수 이름\": \"값\"}. confirm 블록에는 '예'로 답한다" },
                    "max_rows": { "type": "integer", "minimum": 1, "maximum": 200, "description": "돌려받을 시트별 행 수(기본 20)" },
                    "timeout_seconds": { "type": "integer", "minimum": 10, "maximum": 600, "description": "기본 120" },
                    "overwrite": { "type": "boolean", "description": "이미 있는 output을 바꿀지 여부(기본 false). 바꿀 때는 백업을 남긴다" }
                }),
                &["output"],
            ),
            false,
        ),
        tool(
            "view_workbook",
            "결과 모양 보기",
            "실제 Excel로 시트를 그려 그림으로 돌려준다. 차트, 색, 열 너비, 잘린 글자처럼 값만으로 알 수 없는 것을 확인할 때 쓴다. 매크로는 실행하지 않고 파일도 바꾸지 않는다. Excel이 설치된 Windows에서만 된다.",
            json!({
                "type": "object",
                "properties": {
                    "path": path("엑셀 파일의 절대 경로"),
                    "sheets": { "type": "array", "items": { "type": "string" }, "description": "그릴 시트 이름. 비우면 앞에서부터 5개" }
                },
                "required": ["path"]
            }),
            true,
        ),
        tool(
            "run_on_files",
            "여러 파일에 실행",
            "같은 매크로를 여러 엑셀 파일의 사본에 각각 실행하고 결과를 output_folder에 원본과 같은 이름의 .xlsx로 모은다. 원본은 바꾸지 않고, 한 파일이 실패해도 나머지는 계속한다. 파일마다의 결과 경로, 메시지, 오류를 돌려준다. 먼저 한 파일을 run_in_excel로 확인한 뒤에 쓴다. Excel이 설치된 Windows에서만 된다.",
            with_project(
                json!({
                    "sources": { "type": "array", "items": { "type": "string" }, "minItems": 1, "maxItems": 100, "description": "실행할 엑셀 파일들의 절대 경로" },
                    "output_folder": path("결과를 모을 폴더의 절대 경로. 없으면 만든다. 원본이 있는 폴더는 쓸 수 없고, 이미 있는 파일은 바꾸지 않는다"),
                    "macros": { "type": "array", "items": { "type": "string" }, "description": "실행할 매크로 이름을 차례대로. 비우면 전부" },
                    "start_sheet": { "type": "string", "description": "실행할 때 '현재 시트'가 될 시트. 비우면 파일을 저장할 때 열려 있던 시트" },
                    "inputs": { "type": "object", "additionalProperties": { "type": "string" }, "description": "ask 블록에 넣을 값: {\"변수 이름\": \"값\"}" },
                    "timeout_seconds": { "type": "integer", "minimum": 10, "maximum": 600, "description": "파일마다 기다릴 시간. 기본 120" }
                }),
                &["sources", "output_folder"],
            ),
            false,
        ),
        tool(
            "validate_macro",
            "매크로 검사",
            "실행하기 전에 잘못된 범위, 없는 시트, 정의하지 않은 변수, 그 열에 없는 조건 값, 데이터로 세게 되는 합계 줄, 함께 바뀌는 옆 표 등을 찾는다. 고칠 방법이 분명하면 fix에 바꿔 넣을 블록(replace_with)이나 앞에 넣을 블록(insert_before)을 준다.",
            with_project(
                json!({
                    "workbook": path("시트까지 확인할 엑셀 파일의 절대 경로(선택)"),
                    "start_sheet": { "type": "string", "description": "실행할 때 '현재 시트'가 될 시트(선택)" },
                }),
                &[],
            ),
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
                    "button_sheet": { "type": "string", "description": "매크로를 실행하는 ▶ 단추도 넣을 시트의 이름. 적지 않으면 단추를 넣지 않는다. Excel이 있어야 한다" },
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

/// 이름을 틀린 인자를 못 본 체하면, 요청한 일을 하지 않고도 잘된 것처럼 답하게 된다.
fn known(tool: &Json, a: &Args) -> Result<()> {
    let Some(props) = tool["inputSchema"]["properties"].as_object() else { return Ok(()) };
    if let Some(k) = a.keys().find(|k| !props.contains_key(*k)) {
        let all: Vec<&str> = props.keys().map(String::as_str).collect();
        bail!("없는 인자입니다: {k}. 쓸 수 있는 인자: {}", all.join(", "));
    }
    Ok(())
}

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
        let wrong = match serde_json::from_value::<Step>(s.clone()) {
            Ok(step) => match unread(s, &serde_json::to_value(&step)?) {
                Some(k) => format!("블록에 없는 항목입니다: {k}"),
                None => continue,
            },
            Err(e) => format!("블록의 형식이 올바르지 않습니다: {e}"),
        };
        let a = s["action"].as_str().unwrap_or("?");
        let sample = Action::palette().into_iter().filter_map(|p| serde_json::to_value(p).ok()).find(|p| p["action"] == a);
        match sample {
            Some(x) => bail!("{here} ({a}) {wrong}. 올바른 예: {x}"),
            None => bail!("{here}: 없는 블록입니다: {a}. get_block_reference에서 쓸 수 있는 블록을 확인하세요"),
        }
    }
    Ok(())
}

/// 적었지만 읽지 않은 항목. 비워 둔 것은 문제 삼지 않는다.
fn unread(given: &Json, read: &Json) -> Option<String> {
    let (Json::Object(given), Json::Object(read)) = (given, read) else { return None };
    given.iter().find_map(|(k, v)| match read.get(k) {
        Some(r) => unread(v, r).map(|inner| format!("{k}.{inner}")),
        None => (k != "enabled" && !v.is_null() && v != "").then(|| k.clone()),
    })
}

fn issues(p: &Project, book: Option<Book>) -> (Vec<Json>, bool) {
    let all = validate::check(p, book);
    let list = all
        .iter()
        .map(|i| {
            let mut v = json!({
                "level": if i.level == Level::Error { "error" } else { "warning" },
                "macro": p.macros[i.macro_index].name,
                "block": block_path(&i.path),
                "message": i.text,
            });
            if let Some(f) = &i.fix {
                v["fix"] = json!({ (if f.before { "insert_before" } else { "replace_with" }): f.action });
            }
            v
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
fn checked(p: &Project, book: Option<Book>) -> Result<Vec<Json>> {
    let (list, bad) = issues(p, book);
    if bad {
        bail!("매크로에 오류가 있어 멈췄습니다: {}", Json::from(list));
    }
    Ok(list)
}

/// 검사할 때 견줄 파일. `start_sheet`가 있으면 그 시트에서 실행한다고 본다.
fn book<'a>(p: &'a Preview, a: &Args) -> Book<'a> {
    let start = text(a, "start_sheet").map(|n| n.trim().to_lowercase());
    Book { sheets: &p.sheets, shown: p.sheets.iter().position(|s| Some(s.name.to_lowercase()) == start) }
}

/// `images`에는 (시트 이름, PNG)를 담는다.
fn call(name: &str, a: &Args, images: &mut Vec<(String, Vec<u8>)>) -> Result<Json> {
    let overwrite = a.get("overwrite").and_then(Json::as_bool).unwrap_or(false);
    Ok(match name {
        "list_templates" => {
            let list = templates::all_templates();
            let whole = list.iter().map(|t| json!({ "id": t.id, "name": t.name, "summary": t.summary() }));
            whole.chain(recipes::all_recipes().iter().map(|t| json!({ "id": t.id, "name": t.name, "calculation": true }))).collect()
        }
        "get_template" => {
            let id = text(a, "id").context("id가 필요합니다")?;
            let mut all = templates::all_templates();
            all.extend(recipes::all_recipes());
            let t = all.iter().find(|t| t.id == id || t.name == id).with_context(|| {
                format!("없는 템플릿입니다: {id}. 있는 것: {}", all.iter().map(|t| t.id).collect::<Vec<_>>().join(", "))
            })?;
            match file(a, "path")? {
                Some(p) => fit_template(t, &p, a)?,
                None => serde_json::to_value(t.to_project())?,
            }
        }
        "get_block_reference" => reference(),
        "inspect_workbook" => {
            contents(&need_file(a, "path")?, a, 10)?
        }
        "create_workbook" => {
            let out = need_file(a, "path")?;
            if ext(&out) != "xlsx" {
                bail!("path의 확장자는 .xlsx여야 합니다");
            }
            if out.exists() && !overwrite {
                bail!("이미 있는 파일입니다: {}. 바꾸려면 overwrite를 true로 하세요", out.display());
            }
            let bytes = workbook::build(a.get("sheets").unwrap_or(&Json::Null))?;
            let backup = apply::back_up(&out)?;
            store::write_atomic(&out, &bytes)?;
            json!({ "saved": out.display().to_string(), "backup": backup.map(|b| b.display().to_string()) })
        }
        "run_in_excel" => run_in_excel(a, overwrite)?,
        "run_on_files" => run_on_files(a)?,
        "view_workbook" => {
            let p = need_file(a, "path")?;
            if !["xlsx", "xlsm", "xls", "xlsb"].contains(&ext(&p).as_str()) || !p.is_file() {
                bail!("볼 수 있는 엑셀 파일이 아닙니다: {}", p.display());
            }
            let list = a.get("sheets").and_then(Json::as_array).into_iter().flatten();
            let only: Vec<String> = list.filter_map(Json::as_str).map(str::to_string).collect();
            *images = excel::draw_sheets(&p, &only, 5, std::time::Duration::from_secs(120).into())?;
            json!({ "drawn": images.iter().map(|(n, _)| n).collect::<Vec<_>>(), "note": "시트마다 첫 쪽을 너비에 맞춰 그렸습니다. 숨긴 시트와 빈 시트는 뺐습니다." })
        }
        "validate_macro" => {
            let file = file(a, "workbook")?.map(|w| preview::load(&w)).transpose()?;
            let (list, bad) = issues(&project(a)?, file.as_ref().map(|p| book(p, a)));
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
            // 읽을 수 없는 형식은 시트 확인만 건너뛴다.
            let file = source.as_deref().and_then(|s| preview::load(s).ok());
            let warnings = checked(&p, file.as_ref().map(|p| book(p, a)))?;
            let mut r = match &source {
                Some(s) => apply::apply_to_excel(&p, s, &out)?,
                None => apply::new_workbook(&p, &[], &out)?,
            };
            if let Some(sheet) = text(a, "button_sheet") {
                apply::add_buttons(&mut r, sheet);
            }
            let how = r.how_to_run();
            json!({
                "output": r.output.display().to_string(),
                "backup": r.backup.as_ref().map(|b| b.display().to_string()),
                "macros": r.macros.iter().map(|(n, id)| json!({ "name": n, "vba_name": id })).collect::<Vec<_>>(),
                "notes": r.notes,
                "warnings": warnings,
                "next": format!("Excel에서 파일을 열어 '콘텐츠 사용'을 누르고 {how} 실행하도록 사용자에게 안내하세요."),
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

/// 템플릿을 파일에 맞춘 project와, 고른 시트와 열
fn fit_template(t: &templates::Template, path: &Path, a: &Args) -> Result<Json> {
    let sheets = preview::load(path)?.sheets;
    let names: Vec<String> = sheets.iter().map(|s| s.name.clone()).collect();
    let find = |n: &str| {
        names.iter().position(|x| x == n).with_context(|| format!("없는 시트입니다: {n}. 있는 것: {}", names.join(", ")))
    };
    let shown = text(a, "sheet").map(find).transpose()?;
    let mut f = t.fit(sheets, shown);
    if let Some(s) = shown.filter(|s| *s != f.shown()) {
        f.show(s);
    }
    for (sheet, col) in a.get("table_columns").and_then(Json::as_object).into_iter().flatten() {
        let (s, c) = (find(sheet)?, col.as_str().and_then(|c| addr::col_to_num(c.trim())));
        if !c.is_some_and(|c| f.go_near(s, c as usize - 1)) {
            let list: Vec<String> = f.areas(s).0.into_iter().map(|(_, text)| text).collect();
            bail!("'{sheet}' 시트의 {col}열에는 고를 표가 없습니다. 있는 것: {}", list.join(" / "));
        }
    }
    for (sheet, row) in a.get("title_rows").and_then(Json::as_object).into_iter().flatten() {
        let n = row.as_u64().filter(|n| (1..=preview::MAX_ROWS as u64).contains(n));
        f.set_head(find(sheet)?, n.with_context(|| format!("title_rows의 행 번호가 올바르지 않습니다: {row}"))? as usize);
    }
    let none = Map::new();
    let choices = a.get("choices").and_then(Json::as_object).unwrap_or(&none);
    if let Some(k) = choices.keys().find(|k| t.fields.iter().all(|x| x.label != k.as_str())) {
        bail!("없는 항목입니다: {k}. 있는 것: {}", t.fields.iter().map(|x| x.label).collect::<Vec<_>>().join(", "));
    }
    // 하나를 바꾸면 딸린 항목을 다시 짐작하므로 차례대로 넣는다.
    for (i, x) in t.fields.iter().enumerate() {
        let Some(v) = choices.get(x.label) else { continue };
        let v = v.as_str().and_then(|v| f.accept(i, v)).with_context(|| {
            let list: Vec<String> = f.choices(i).into_iter().map(|(_, label)| label).collect();
            format!("'{}'에 쓸 수 없는 값입니다: {v}. 고를 수 있는 것: {}", x.label, list.join(" / "))
        })?;
        f.set(i, v);
    }

    let mut p = t.to_project();
    p.macros = vec![t.fitted(&f)];
    p.name = p.macros[0].name.clone();
    let fields: Vec<Json> = (0..t.fields.len())
        .map(|i| {
            let mut o = json!({ "label": t.fields[i].label, "value": f.value(i), "means": f.describe(&format!("{{{i}}}")) });
            if f.missing().contains(&t.fields[i].label) {
                o["options"] = f.choices(i).into_iter().map(|(_, label)| label).collect();
            }
            o
        })
        .collect();
    let title_rows: Map<String, Json> = f.tables().into_iter().map(|s| (names[s].clone(), json!(f.head(s)))).collect();
    let mut r = json!({
        "project": p, "fields": fields, "title_rows": title_rows, "missing": f.missing(),
        "clears": f.refills(&p.macros[0].steps), "issues": issues(&p, Some(f.book())).0,
        "next": "fields와 title_rows가 파일과 맞는지 확인하세요. clears는 실행하면 내용을 지우고 새로 채우는 시트, converts는 글자로 저장되어 먼저 바꾸는 열입니다.",
    });
    for (key, list) in [("converts", f.converted()), ("doubts", f.doubts())] {
        if !list.is_empty() {
            r[key] = json!(list);
        }
    }
    let side = f.tables().into_iter().filter_map(|s| {
        let (all, now) = f.areas(s);
        let mut list: Vec<String> = all.into_iter().map(|(_, text)| text).collect();
        (list.len() > 1).then(|| (names[s].clone(), json!({ "using": list.remove(now), "others": list })))
    });
    let side: Map<String, Json> = side.collect();
    if !side.is_empty() {
        r["side_by_side"] = json!(side);
    }
    if f.on_shown() {
        r["start_sheet"] = json!(names[f.shown()]);
    }
    if !t.hint.is_empty() {
        r["hint"] = json!(t.hint);
    }
    Ok(r)
}

/// 시트마다 크기, 앞부분 값, 수식, 오류 셀
fn contents(p: &Path, a: &Args, default_rows: u64) -> Result<Json> {
    let p = preview::load(p)?;
    let max = a.get("max_rows").and_then(Json::as_u64).unwrap_or(default_rows).clamp(1, 200) as usize;
    let pairs = |l: &[(String, String)], n: usize| -> Map<String, Json> {
        l.iter().take(n).map(|(c, t)| (c.clone(), json!(t))).collect()
    };
    Ok(p.sheets
        .iter()
        .map(|s| {
            let rows = &s.rows[..s.rows.len().min(max)];
            let width = rows.iter().map(Vec::len).max().unwrap_or(0) as u32;
            let mut v = json!({
                "sheet": s.name, "total_rows": s.total_rows, "total_columns": s.total_cols,
                "columns": (1..=width).map(addr::num_to_col).collect::<Vec<_>>(),
                "rows_from_1": rows,
            });
            if !s.formulas.is_empty() {
                v["formulas"] = pairs(&s.formulas, 20).into();
            }
            let typed = fit::stored_as_text(s);
            if !typed.is_empty() {
                v["stored_as_text"] = typed.iter().map(|(c, op)| json!({ "column": c, "op": op })).collect();
            }
            let tables = fit::areas(s);
            if tables.len() > 1 {
                v["side_by_side"] = tables.iter().map(|t| json!(t.range)).collect();
            }
            if !s.spills.is_empty() {
                v["spilled"] = json!(s.spills);
            }
            if !s.errors.is_empty() {
                v["error_count"] = json!(s.errors.len());
                v["errors"] = pairs(&s.errors, 20).into();
            }
            v
        })
        .collect())
}

/// 여러 파일에 실행한다. 한 파일이 실패해도 나머지는 계속하고, 파일마다의 결과를 돌려준다.
fn run_on_files(a: &Args) -> Result<Json> {
    let p = project(a)?;
    let sources = a.get("sources").and_then(Json::as_array).context("sources가 필요합니다")?;
    let files = sources
        .iter()
        .map(|s| {
            let f = PathBuf::from(s.as_str().context("sources에는 파일의 절대 경로를 적으세요")?);
            if !f.is_absolute() {
                bail!("절대 경로여야 합니다: {}", f.display());
            }
            if !f.is_file() {
                bail!("파일이 없습니다: {}", f.display());
            }
            Ok(f)
        })
        .collect::<Result<Vec<_>>>()?;
    let folder = need_file(a, "output_folder")?;
    let first = files.first().and_then(|s| preview::load(s).ok());
    let warnings = checked(&p, first.as_ref().map(|p| book(p, a)))?;
    let o = run_options(&p, a)?;
    let states: Vec<Mutex<State>> = files.iter().map(|_| Mutex::new(State::Waiting)).collect();
    batch::run(&p, &o, &files, &folder, &|i, s| *states[i].lock().unwrap_or_else(PoisonError::into_inner) = s)?;
    let one = |(f, s): (&PathBuf, Mutex<State>)| {
        let source = f.display().to_string();
        match s.into_inner().unwrap_or_else(PoisonError::into_inner) {
            State::Done(r) => json!({
                "source": source,
                "output": r.output.display().to_string(),
                "other_files": r.files.iter().map(|f| f.display().to_string()).collect::<Vec<_>>(),
                "messages": messages(&r),
                "notes": r.notes,
            }),
            State::Failed(e) => json!({ "source": source, "error": e }),
            _ => json!({ "source": source, "error": "실행하지 않았습니다" }),
        }
    };
    let list: Vec<Json> = files.iter().zip(states).map(one).collect();
    let failed = list.iter().filter(|r| r.get("error").is_some()).count();
    Ok(json!({ "done": list.len() - failed, "failed": failed, "warnings": warnings, "results": list }))
}

/// 실행 중에 보였을 창
fn messages(r: &runner::Ran) -> Vec<Json> {
    r.events.iter().map(|e| json!({ "macro": e.macro_name, "kind": e.kind, "text": e.text })).collect()
}

/// 두 실행 도구가 함께 쓰는 인자. `source`와 `output`은 부르는 쪽에서 채운다.
fn run_options(p: &Project, a: &Args) -> Result<runner::Options> {
    let macros = match a.get("macros").and_then(Json::as_array).filter(|l| !l.is_empty()) {
        // 다른 매크로가 부르는 매크로는 거기서 실행한다.
        None => {
            let all: Vec<usize> = (0..p.macros.len()).collect();
            let called = |i: usize| all.iter().any(|&k| k != i && tree::reach(&p.macros, &[k]).contains(&i));
            all.iter().copied().filter(|&i| !called(i)).collect()
        }
        Some(l) => l
            .iter()
            .map(|n| {
                p.macros.iter().position(|m| Some(m.name.trim()) == n.as_str().map(str::trim)).with_context(|| {
                    format!("없는 매크로입니다: {n}. 있는 것: {}", p.macros.iter().map(|m| m.name.as_str()).collect::<Vec<_>>().join(", "))
                })
            })
            .collect::<Result<Vec<_>>>()?,
    };
    let text_of = |v: &Json| v.as_str().map_or_else(|| v.to_string(), str::to_string);
    let inputs = a.get("inputs").and_then(Json::as_object).into_iter().flatten();
    Ok(runner::Options {
        output: PathBuf::new(),
        source: None,
        macros,
        start_sheet: text(a, "start_sheet").map(str::to_string),
        inputs: inputs.map(|(k, v)| (k.trim().to_string(), text_of(v))).collect(),
        overwrite: false,
        timeout: std::time::Duration::from_secs(
            a.get("timeout_seconds").and_then(Json::as_u64).unwrap_or(120).clamp(10, 600),
        ),
        allow_custom: false,
        cancel: None,
        before: None,
    })
}

fn run_in_excel(a: &Args, overwrite: bool) -> Result<Json> {
    let (p, source) = (project(a)?, file(a, "source")?);
    let file = source.as_deref().and_then(|s| preview::load(s).ok());
    let warnings = checked(&p, file.as_ref().map(|p| book(p, a)))?;
    let o = runner::Options { output: need_file(a, "output")?, source, overwrite, ..run_options(&p, a)? };
    let r = runner::run(&p, &o)?;
    Ok(json!({
        "output": r.output.display().to_string(),
        "backup": r.backup.as_ref().map(|b| b.display().to_string()),
        "other_files": r.files.iter().map(|f| f.display().to_string()).collect::<Vec<_>>(),
        "messages": messages(&r),
        "notes": r.notes,
        "warnings": warnings,
        "sheets": contents(&r.output, a, 20)?,
    }))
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
        "project": { "name": "모음 이름", "macros": [{ "name": "매크로 이름", "description": "설명", "steps": ["블록…"], "on_open": false, "shortcut": "" }] },
        "ranges": {
            "A1": "셀 하나", "A1:D10": "고정 범위", "A2:D": "2행부터 그 표의 마지막 데이터 행까지", "*": "A1부터 시트 전체의 데이터",
            "D{행}": "for_each_row 안에서 현재 행의 D열"
        },
        "text_tokens": {
            "{변수이름}": "변수 값", "{오늘}": "yyyy-mm-dd", "{지금}": "현재 시각", "{시트}": "현재 시트 이름",
            "{행}": "for_each_row 안의 현재 행 번호", "{열:B}": "for_each_row 안의 현재 행 B열 값",
            "{합계:#,##0}": "숫자 형식: #,##0  #,##0.00  000  0.0%",
            "{오늘:yyyy년 m월 d일}": "날짜 형식: yyyy yy mm m dd d hh:mm ss aaa(월) aaaa(월요일)",
            "{열:C:#,##0}": "열 값에도 형식을 붙일 수 있다"
        },
        "sheet": [SheetRef::Current, SheetRef::named("시트 이름")],
        "value": [
            value(Value::text("글자 {변수}"), "글자"), value(Value::num("10"), "숫자(글자로 적음)"),
            value(Value::Cell(Target::cur("A1")), "셀 값"), value(Value::RowCell("B".into()), "for_each_row 안의 현재 행 B열"),
            value(Value::var("이름"), "변수"), value(Value::RowNumber, "현재 행 번호"),
            value(Value::Today, "오늘 날짜"), value(Value::Now, "현재 시각")
        ],
        "choices": {
            "op (비교: if, highlight, filter, match_rows)": names(CmpOp::ALL), "op (calc)": names(MathOp::ALL),
            "op (text_transform)": names(TextOp::ALL), "op (rows_cols)": names(InsDel::ALL), "axis": names(RowOrCol::ALL),
            "func": names(AggFunc::ALL), "what (clear)": names(ClearWhat::ALL), "mode (copy)": names(CopyMode::ALL),
            "kind (chart)": names(ChartKind::ALL), "align (format)": names(Align::ALL), "if_exists": names(IfExists::ALL),
            "what (hide)": names(HideWhat::ALL), "what (match_rows)": names(RowsDo::ALL), "kind (save_sheet)": names(FileKind::ALL)
        },
        "notes": [
            "set_formula의 title은 범위 바로 위 칸에 적을 열 제목이다. 새 열이면 왼쪽 열과 같은 모양으로 꾸민다. title과 number_format은 필요 없으면 비운다. 표에 열을 더할 때는 열마다 set_formula를 하나씩 쓴다.",
            "매크로의 on_open이 true면 문서를 열 때 자동으로 실행한다. shortcut은 Excel 단축키로 쓸 영문자 하나다. K는 Ctrl+Shift+K, k는 Ctrl+K이고 Excel이 쓰는 단축키를 가리지 않게 대문자를 권한다.",
            "조건을 여럿 걸려면 filter, highlight, match_rows, if에 more를 넣는다. more는 {column, op, value}(if는 {left, op, right})의 배열이고, any가 false면 모두 맞아야, true면 하나만 맞아도 된다. 첫 조건은 블록에 그대로 적는다. filter에서 any를 true로 하려면 열이 모두 같아야 한다.",
            "sort의 then에는 다음 기준을 [{\"column\": \"C\", \"ascending\": false}]처럼 적는다. 기준마다 순서를 다르게 할 수 있다.",
            "lookup은 VLOOKUP처럼 source 표의 source_key 열에서 target 표의 key 열과 같은 값을 찾아, source의 columns 열들을 target 시트의 dest 열부터 값으로 적는다. 두 범위 모두 첫 행은 제목이다. 숫자와 글자로 적힌 같은 번호도 찾는다. 못 찾은 행에는 missing을 적고, keep이 true면 있던 값을 둔다. count는 못 찾은 행의 수를 담을 변수다.",
            "split_text는 한 열의 글자를 by에서 나눠 dest 열부터 적는다. 줄 바꿈은 \\n, 탭은 \\t로 적는다. titles에 제목을 쉼표로 나눠 적으면 그 수만큼만 나누고 남는 글자는 마지막 열에 모은다.",
            "dropdown은 items에 고를 값을 쉼표로 나눠 적거나, items를 비우고 source에 값이 있는 한 열을 적는다.",
            "hide의 at은 행이면 5 또는 5:9, 열이면 C 또는 C:E다. 시트를 숨길 때는 비운다. freeze의 rows와 cols가 모두 0이면 고정을 푼다. print_setup은 Excel에서만 된다.",
            "run_macro는 같은 모음의 다른 매크로를 실행한다. 그 매크로에서 시트로 이동했으면 현재 시트도 바뀐다. 변수는 서로 나누지 않는다.",
            "add_sheet와 copy_sheet는 현재 시트를 바꾸지 않는다. 새 시트에서 이어서 작업하려면 activate_sheet를 넣는다.",
            "color는 [빨강, 초록, 파랑] 0~255이고 null이면 바꾸지 않는다.",
            "어느 블록이든 \"enabled\": false를 넣으면 실행에서 뺀다.",
            "조건(if, highlight, filter, match_rows)은 네 블록에서 뜻이 같다. 표시 형식이 아니라 값으로 견준다. 숫자로 읽히는 글자는 숫자로 보고, 2026-01-05처럼 날짜만 적으면 그날 하루 전체다. 영문 대소문자는 가리지 않고, 앞뒤 빈칸은 다른 글자로 보므로 필요하면 text_transform의 trim을 먼저 넣는다.",
            "text_transform의 to_number는 1,200원, ₩1,200, (1,200), △1,200, 12%를, to_date는 2026.1.5, 2026년 1월 5일, 26/1/5(월), 20260105를 진짜 값으로 바꾸고, 알아볼 수 없는 글자는 그대로 둔다.",
            "sort의 column과 remove_duplicates, total_row의 columns에는 \"A, C:E\"처럼 여러 열을 적을 수 있다. sort는 앞에 적은 열이 먼저다.",
            "맨 아래의 합계 줄(첫 칸이 '합계', '7월 합계', '소계', '평균' 같은 행)은 데이터로 보지 않는다. *나 A2:D처럼 끝 행이 없는 범위로 세고 정렬하고 묶고 수식을 채울 때 저절로 빠지므로, 합계 줄을 지우거나 끝 행을 구하지 않아도 된다. 끝 행을 적은 범위는 그대로 쓴다.",
            "빈 열을 사이에 두고 길이가 다른 표가 나란히 있으면 서로 다른 표로 본다. A2:D처럼 한 표의 열만 적으면 그 표의 마지막 행까지만 쓰고, 행을 지우거나 옮겨도 옆 표는 그대로다. *는 옆 표까지 함께 잡으므로 이런 시트에서는 쓰지 않는다.",
            "세로 합계는 total_row로 넣는다. 합계 줄이 이미 있으면 그 줄을 다시 계산한다.",
            "group_summary의 months에 날짜 열을 적으면 1~12월로 나누고 맨 아래와 오른쪽에 합계를 붙인다(14열). year는 집계할 해이고, 비우면 모든 해를 더한다. 월별로 나누지 않으면 둘 다 비운다.",
            "group_summary의 key와 value에는 \"B, C\"처럼 여러 열을 적을 수 있다. across에 열을 적으면 그 열의 값마다 가로로 나눈 교차표를 만든다. 이때와 월별일 때는 value를 한 열만 적는다. with_count가 true면 맨 뒤에 건수를 붙인다(가로로 나누지 않을 때만).",
            "set_formula의 수식 안에서도 $D$2:$D처럼 끝 행이 없는 범위를 쓸 수 있다. 실행할 때 마지막 데이터 행을 채운다.",
            "set_formula의 수식은 칸에 직접 적을 때와 똑같이 적는다. 배열로 셈하는 SUM(IF(…))도 그대로 적으며, 구글시트 코드에는 ARRAYFORMULA가 저절로 붙는다. FILTER, UNIQUE, SORT처럼 결과가 여러 칸으로 넘치는 수식은 target을 F2처럼 한 칸으로 하고 아래와 오른쪽을 비워 둔다. TEXTSPLIT이나 여러 열을 돌려주는 XLOOKUP처럼 옆으로만 넘치는 수식은 F2:F처럼 여러 행에 채워도 된다. 넘쳐 채운 칸은 정렬하거나 고칠 수 없으므로, 표를 정렬할 때는 원본을 정렬하거나 수식에 SORT를 쓴다.",
            "조건에 맞는 행을 다른 시트로 보내거나 지울 때는 filter나 for_each_row 대신 match_rows를 쓴다. 첫 행은 제목으로 본다. append면 받는 시트에서 제목이 같은 열에 넣는다. filter는 화면에 보일 행만 고르므로 맨 뒤에 둔다.",
            "merge_files의 folder는 문서가 있는 폴더 안의 폴더 이름이다. 비우면 문서와 같은 폴더, Excel에서는 전체 경로도 된다. merge_sheets와 merge_files는 제목이 같은 열끼리 맞춘다. 표 위에 다른 글이 있으면 start_row에 첫 시트의 열 제목이 있는 행을 적는다. 나머지는 같은 제목이 있는 행을 찾는다. merge_sheets와 for_each_sheet의 exclude에는 뺄 시트 이름을 쉼표로 나눠 적는다.",
            "match_rows와 merge_files의 count는 행 수와 파일 수를 담을 변수 이름이다. 필요 없으면 비운다.",
            "sort, remove_duplicates, filter, match_rows, group_summary, split_by_column, highlight의 범위와 chart의 at에는 {변수}를 쓸 수 없다. 행 수가 달라지는 표는 *나 A2:D로 적는다.",
            "auto_fit은 열 전체의 가장 긴 글자에 맞춘다. 긴 제목은 표를 맞춘 뒤에 넣으면 첫 열이 넓어지지 않는다.",
            "format의 number_format 예: #,##0  0.0%  yyyy-mm-dd  0\"시간\". 비워 두면 바꾸지 않는다.",
            "for_each_row 안에서 행을 지울 때는 bottom_up을 true로 한다.",
            "custom 블록은 두 언어의 코드를 직접 적는다. 다른 블록으로 할 수 없을 때만 쓰고, 내용을 사용자에게 알린다. run_in_excel은 custom 블록이 든 매크로를 실행하지 않는다."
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
        // 이름을 틀린 항목과 인자를 못 본 체하지 않는다.
        let sort = |more: Json| {
            let mut s = json!({ "action": "sort", "target": { "sheet": { "at": "current" }, "range": "A1:C" }, "column": "B", "ascending": true, "header": true, "enabled": true });
            s.as_object_mut().unwrap().extend(more.as_object().unwrap().clone());
            tool("validate_macro", p(s))
        };
        assert!(!sort(json!({ "note": "", "enabled": false })).1);
        for (more, name) in [(json!({ "header_row": 3 }), "header_row"), (json!({ "target": { "range": "A1:C", "rows": "2:9" } }), "target.rows")] {
            let (t, bad) = sort(more);
            assert!(bad && t.contains(&format!("(sort) 블록에 없는 항목입니다: {name}. 올바른 예")), "{t}");
        }
        let mut wrong = p(json!({ "action": "stop" }));
        wrong["path"] = json!("C:\\가.xlsx");
        let (t, bad) = tool("validate_macro", wrong);
        assert!(bad && t.contains("없는 인자입니다: path") && t.contains("workbook"), "{t}");
        assert!(!tool("list_templates", json!({ "random_string": "x" })).1);
        // 시트를 생략하면 현재 시트로 본다.
        let (t, bad) = tool("validate_macro", p(json!({ "action": "auto_fit", "target": { "range": "*" } })));
        assert!(!bad && t.contains("\"ok\":true"), "{t}");
        assert_eq!(modern("tools/call", json!({ "name": "run_macro" }))["error"]["code"], -32602);
        let format = |f: &str| tool("validate_macro", p(json!({ "action": "format", "target": { "range": "A1" }, "format": { "number_format": f } }))).0;
        assert!(format("General\"시간\"").contains("\"ok\":false") && format("General").contains("\"ok\":true"));
    }

    /// Excel을 띄우기 전에 막아야 하는 것들
    #[test]
    fn refuses_to_run_before_starting_excel() {
        let out = std::env::temp_dir().join("exmacro-안 만들어짐.xlsx");
        let go = |steps: Json, output: &str| {
            let (t, bad) = tool("run_in_excel", json!({ "output": output, "project": { "name": "가", "macros": [{ "name": "나", "steps": steps }] } }));
            assert!(bad, "{t}");
            t
        };
        let o = out.to_str().unwrap();
        let custom = json!([{ "action": "repeat", "count": { "type": "number", "value": "1" }, "var": "", "body": [{ "action": "custom", "vba": "Beep", "gas": "" }] }]);
        assert!(go(custom, o).contains("custom"));
        assert!(go(json!([{ "action": "ask", "name": "값", "prompt": "얼마?", "default": "" }]), o).contains("값 (얼마?)"));
        assert!(go(json!([{ "action": "stop" }]), &o.replace(".xlsx", ".pdf")).contains("확장자"));
        assert!(!out.exists());
    }

    /// 표가 나란히 있으면 어느 표를 쓰는지 알리고, 다른 표로 바꿀 수 있다.
    #[test]
    fn template_fits_one_of_the_tables_side_by_side() {
        let dir = std::env::temp_dir().join(format!("exmacro-mcp-side-{}", std::process::id()));
        std::fs::create_dir_all(&dir).unwrap();
        let path = dir.join("주문.xlsx").display().to_string();
        let mut rows = vec![json!(["지점", "수량", "금액", "", "담당", "금액"])];
        rows.extend((1..=3).map(|k| json!([format!("지점{k}"), k, k * 100, "", format!("담당{k}"), k * 10])));
        rows.extend((4..=9).map(|k| json!(["", "", "", "", format!("담당{k}"), k * 10])));
        let (t, bad) = tool("create_workbook", json!({ "path": path, "sheets": [{ "name": "주문", "rows": rows }] }));
        assert!(!bad, "{t}");
        let go = |name: &str, args: Json| -> Json {
            let (t, bad) = tool(name, args);
            assert!(!bad, "{t}");
            serde_json::from_str(&t).unwrap()
        };
        assert_eq!(go("inspect_workbook", json!({ "path": path }))[0]["side_by_side"], json!(["A1:C", "E1:F"]));
        let get = |more: Json| {
            let mut a = json!({ "id": "r_rank", "path": path });
            a.as_object_mut().unwrap().extend(more.as_object().unwrap().clone());
            a
        };
        let (left, right) = ("A~C열: 지점, 수량, 금액", "E~F열: 담당, 금액");
        let r = go("get_template", get(json!({})));
        assert_eq!(r["side_by_side"], json!({ "주문": { "using": left, "others": [right] } }));
        let r = go("get_template", get(json!({ "table_columns": { "주문": "f" } })));
        assert_eq!(r["side_by_side"], json!({ "주문": { "using": right, "others": [left] } }));
        assert_eq!(r["project"]["macros"][0]["steps"][0]["target"]["range"], "G2:G");
        let (t, bad) = tool("get_template", get(json!({ "table_columns": { "주문": "K" } })));
        assert!(bad && t.contains(left) && t.contains(right), "{t}");

        // 옆 표까지 잡는 범위는 고친 블록과 함께 알려 주고, 그 블록을 그대로 쓸 수 있다.
        let check = |step: Json| go("validate_macro", json!({ "workbook": path, "start_sheet": "주문", "project": { "name": "가", "macros": [{ "name": "나", "steps": [step] }] } }));
        let r = check(json!({ "action": "sort", "target": { "range": "*" }, "column": "B", "ascending": true, "header": true }));
        let fixed = &r["issues"][0]["fix"]["replace_with"];
        assert_eq!(fixed["target"]["range"], "A1:C", "{r}");
        assert_eq!(check(fixed.clone())["issues"], json!([]));
        std::fs::remove_dir_all(dir).unwrap();
    }

    #[test]
    fn template_fits_a_workbook() {
        let dir = std::env::temp_dir().join(format!("exmacro-mcp-fit-{}", std::process::id()));
        std::fs::create_dir_all(&dir).unwrap();
        let path = dir.join("주문.xlsx").display().to_string();
        let rows = json!([
            ["2026년 주문"], [],
            ["주문일", "담당자", "품번", "금액", "상태"],
            ["2026-03-02", "김하늘", "P100", 1000, "보냄"],
            ["2026-03-03", "이바다", "P200", 2500, "대기"],
            ["2026-03-04", "김하늘", "P300", 3000, "보냄"]
        ]);
        let (t, bad) = tool("create_workbook", json!({ "path": path, "sheets": [{ "name": "안내", "rows": [["설명"]] }, { "name": "주문", "rows": rows }] }));
        assert!(!bad, "{t}");
        let get = |extra: Json| {
            let mut a = json!({ "id": "17_move_done_rows", "path": path, "sheet": "주문" });
            a.as_object_mut().unwrap().extend(extra.as_object().unwrap().clone());
            tool("get_template", a)
        };
        let ok = |extra: Json| {
            let (t, bad) = get(extra);
            assert!(!bad, "{t}");
            serde_json::from_str::<Json>(&t).unwrap()
        };
        // 값을 짐작할 수 없으면 고를 수 있는 것을 알려 준다.
        let r = ok(json!({}));
        assert_eq!((&r["title_rows"], &r["start_sheet"]), (&json!({ "주문": 3 }), &json!("주문")));
        assert_eq!(r["fields"][0], json!({ "label": "상태 열", "value": "E", "means": "상태(E열)" }));
        assert_eq!((&r["missing"][0], &r["fields"][1]["options"]), (&json!("옮길 행의 값"), &json!(["보냄", "대기"])));
        let r = ok(json!({ "choices": { "옮길 행의 값": "보냄" } }));
        assert_eq!((&r["missing"], &r["issues"]), (&json!([]), &json!([])));
        let step = &r["project"]["macros"][0]["steps"][0];
        assert_eq!((&step["source"]["range"], &step["column"], &step["value"], &step["dest"]), (&json!("A3:E"), &json!("E"), &json!("보냄"), &json!("보냄")));
        // 돌려받은 그대로 다시 쓸 수 있다.
        assert!(tool("validate_macro", json!({ "project": r["project"], "workbook": path })).0.contains("\"ok\":true"));

        // 직접 만든 블록이 합계 줄까지 세면 알린다. 어느 시트에서 실행할지 알아야 한다.
        let totals = dir.join("합계.xlsx").display().to_string();
        let rows = json!([["지점", "금액"], ["서울", 1], ["부산", 2], ["합계", 3]]);
        let (t, bad) = tool("create_workbook", json!({ "path": totals, "sheets": [{ "name": "안내", "rows": [["설명"]] }, { "name": "매출", "rows": rows }] }));
        assert!(!bad, "{t}");
        let warned = |start: Json| {
            let sum = json!({ "action": "range_stat", "name": "합", "func": "sum", "target": { "sheet": { "at": "current" }, "range": "B2:B4" } });
            let project = json!({ "name": "가", "macros": [{ "name": "나", "steps": [sum] }] });
            tool("validate_macro", json!({ "project": project, "workbook": totals, "start_sheet": start })).0.contains("B2:B처럼")
        };
        assert_eq!((warned(json!("매출")), warned(json!("안내")), warned(json!(null))), (true, false, false));

        // 계산도 파일에 맞춰 받는다. 맞지 않아 보이는 열은 알려 준다.
        let r = ok(json!({ "id": "r_tax" }));
        let step = &r["project"]["macros"][0]["steps"][0];
        assert_eq!((&step["target"]["range"], &step["title"], &r["doubts"]), (&json!("F4:F"), &json!("부가세"), &json!(null)));
        assert!(step["formula"].as_str().unwrap().contains("ROUNDDOWN(D4*0.1,0)"), "{step}");
        let r = ok(json!({ "id": "r_tax", "choices": { "공급가액 열": "B" } }));
        assert_eq!(r["doubts"], json!(["담당자(B열)에는 숫자가 아닌 값이 많습니다. 맞는 열인지 확인하세요."]));

        let r = ok(json!({ "choices": { "상태 열": "b" }, "title_rows": { "주문": 4 } }));
        assert_eq!((&r["fields"][0]["value"], &r["title_rows"]["주문"]), (&json!("B"), &json!(4)));
        for (extra, want) in [
            (json!({ "choices": { "상태": "E" } }), "없는 항목입니다: 상태. 있는 것: 상태 열"),
            (json!({ "choices": { "상태 열": "Z" } }), "고를 수 있는 것: A  주문일 / B  담당자"),
            (json!({ "sheet": "없음" }), "있는 것: 안내, 주문"),
            (json!({ "title_rows": { "주문": 0 } }), "행 번호"),
        ] {
            let (t, bad) = get(extra);
            assert!(bad && t.contains(want), "{t}");
        }
        std::fs::remove_dir_all(dir).unwrap();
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
