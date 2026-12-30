// AI 앱이 하는 것처럼 MCP로 엑셀 파일을 만들고, 실제 Excel에서 매크로를 실행해 결과를 확인한다.
// Excel이 설치된 Windows가 필요하다. 사용: node tests/e2e/mcp_excel.mjs <exmacro.exe> [결과 폴더] [이름 일부]
import { execFileSync, execSync } from "node:child_process";
import assert from "node:assert";
import fs from "node:fs";
import os from "node:os";
import path from "node:path";
import { each } from "./server.mjs";

const exe = path.resolve(process.argv[2]);
const dir = process.argv[3] ? path.resolve(process.argv[3]) : fs.mkdtempSync(path.join(os.tmpdir(), "exmacro-mcp-"));
fs.rmSync(dir, { recursive: true, force: true });
fs.mkdirSync(dir, { recursive: true });
const templates = path.resolve(import.meta.dirname, "../../templates");
const excels = () => [...execSync('tasklist /fi "imagename eq EXCEL.EXE" /fo csv /nh').toString().matchAll(/"EXCEL.EXE","(\d+)"/gi)].map((m) => m[1]);
const before = excels();

const f = (n) => path.join(dir, n);
const cur = (range) => ({ range });
const on = (name, range) => ({ sheet: { at: "named", name }, range });
const one = (steps, name = "작업") => ({ name: "시험", macros: [{ name, steps }] });

/** 엑셀 파일(zip) 안의 글자 파일 하나 */
const inside = (file, part) => execFileSync("C:/Windows/System32/tar.exe", ["-xOf", file, part]).toString();

const cases = {
  async "빈 파일에서 매출 보고서까지"(s) {
    const src = f("매출.xlsx");
    const rows = [["날짜", "지점", "수량", "단가"], ["2026-01-05", "서울", 3, 1000], ["2026-01-06", "부산", 2, 2500], ["2026-01-07", "서울", 1, 4000]];
    await s.ok("create_workbook", { path: src, sheets: [{ name: "매출", rows }] });
    await s.fails("create_workbook", { path: src, sheets: [{ name: "매출", rows }] }, "overwrite");
    const project = one([
      { action: "ask", name: "제목", prompt: "보고서 제목", default: "" },
      { action: "confirm", text: "만들까요?" },
      { action: "set_value", target: cur("E1"), value: { type: "text", value: "금액" } },
      { action: "set_formula", target: cur("E2:E"), formula: "=C2*D2" },
      { action: "group_summary", source: cur("*"), key: "B", value: "E", func: "sum", header: true, dest: on("집계", "A1") },
      { action: "chart", source: on("집계", "A1:B3"), kind: "column", title: "{제목}", at: "D2" },
      { action: "export_pdf", sheet: { at: "named", name: "집계" }, file_name: "집계표" },
      { action: "message", text: "{제목}을(를) \"만들었습니다\".\n끝" },
    ]);
    await s.fails("run_in_excel", { project, source: src, output: f("보고서.xlsx") }, "제목 (보고서 제목)");
    const r = await s.ok("run_in_excel", { project, source: src, output: f("보고서.xlsx"), inputs: { 제목: "1월 {매출}" } });
    assert.deepEqual(r.messages.map((m) => [m.kind, m.text]), [
      ["ask", "보고서 제목 -> 1월 {매출}"], ["confirm", "만들까요?"], ["message", '1월 {매출}을(를) "만들었습니다".\n끝'],
    ]);
    const [sales, sum] = r.sheets;
    assert.deepEqual(sales.rows_from_1[1], ["2026-01-05", "서울", "3", "1000", "3000"]);
    assert.equal(sales.formulas.E2, "=C2*D2");
    assert.deepEqual(sum.rows_from_1.slice(1).sort(), [["부산", "5000"], ["서울", "7000"]]);
    assert(fs.statSync(f("집계표.pdf")).size > 1000 && r.other_files[0] === f("집계표.pdf"));
    assert.equal((await s.ok("inspect_workbook", { path: src }))[0].total_columns, 4, "원본이 바뀌면 안 된다");
    const view = await s.call("view_workbook", { path: f("보고서.xlsx") });
    const png = view.content.filter((c) => c.type === "image").map((c) => Buffer.from(c.data, "base64"));
    assert(png.length === 2 && png.every((b) => b.subarray(1, 4).toString() === "PNG" && b.length > 3000), view.text);
    await s.fails("view_workbook", { path: src, sheets: ["없음"] }, "'없음' 시트를");
  },
  async "결과에 매크로를 함께 담기"(s) {
    const project = { name: "시험", macros: [
      { name: "하나", steps: [{ action: "set_value", target: cur("A1"), value: { type: "number", value: "1" } }] },
      { name: "둘", steps: [{ action: "calc", name: "값", a: { type: "cell", value: cur("A1") }, op: "add", b: { type: "number", value: "1" } }, { action: "set_value", target: cur("A1"), value: { type: "var", value: "값" } }, { action: "message", text: "{값}" }] },
    ] };
    const out = f("둘 다 실행.xlsm");
    let r = await s.ok("run_in_excel", { project, output: out });
    assert.equal(r.sheets[0].rows_from_1[0][0], "2");
    r = await s.ok("run_in_excel", { project, source: out, output: out, macros: ["둘"], overwrite: true });
    assert.equal(r.sheets[0].rows_from_1[0][0], "3");
    assert(r.backup && fs.existsSync(r.backup));
    const zip = fs.readFileSync(out);
    assert(!zip.includes("EX_TakeLog"));
    // 결과에 든 매크로도 다시 실행할 수 있어야 한다.
    r = await s.ok("run_in_excel", { project, source: out, output: f("한 번 더.xlsx"), macros: ["둘"] });
    assert.equal(r.messages[0].text, "4");
  },
  async "실패하면 파일을 남기지 않기"(s) {
    const out = f("실패.xlsx");
    const go = (steps, part, more = {}) => s.fails("run_in_excel", { project: one(steps), output: out, ...more }, part);
    await go([{ action: "clear", target: on("없음", "A1"), what: "all" }], "'없음' 시트를 찾을 수 없습니다");
    // 인수가 너무 많은 것은 Excel만 안다. 괄호가 틀린 것은 실행하기 전에 안다.
    const wrong = (formula) => ({ action: "if", cond: { left: { type: "today" }, op: "empty", right: { type: "text", value: "" } }, then: [], otherwise: [{ action: "stop", enabled: false }, { action: "set_formula", target: cur("A1"), formula }] });
    await go([{ action: "note", text: "" }, wrong("=IF(1,2,3,4)")], "2 > otherwise 2번 블록에서 실패: 올바른 수식이 아닙니다: =IF(1,2,3,4)");
    await go([{ action: "note", text: "" }, wrong("=SUM((")], "수식의 괄호 짝이 맞지 않습니다");
    await go([{ action: "custom", vba: "Kill \"x\"", gas: "" }], "custom");
    await go([{ action: "if", cond: { left: { type: "today" }, op: "not_empty", right: { type: "text", value: "" } }, then: [{ action: "custom", vba: "Beep", gas: "" }], otherwise: [] }], "custom");
    await go([{ action: "stop" }], "없는 매크로", { macros: ["다른 것"] });
    await go([{ action: "stop" }], "시트를 찾을 수 없습니다", { start_sheet: "다른 시트" });
    await go([{ action: "stop" }], "묻는 블록이 없습니다", { inputs: { 가: "1" } });
    assert(!fs.existsSync(out));
  },
  async "여러 칸으로 넘치는 수식"(s) {
    const [src, out] = [f("넘침.xlsx"), f("넘침 결과.xlsx")];
    const made = ["=UNIQUE(B2:B4)", "=COUNTA(D2#)", "=LET(x,A2:A4,MAX(LEN(x)))", '=SUM(IF(B2:B4="P1",1,0))'];
    const rows = [["코드", "품번", "", "품번", "개수", "길이", "P1"], ["가-1-서울", "P2", null, ...made], ["나-2", "P1"], ["다", "P1"]];
    await s.ok("create_workbook", { path: src, sheets: [{ name: "식", rows }] });
    const put = (range, formula) => ({ action: "set_formula", target: cur(range), formula });
    // 옆으로 넘치는 수식은 행마다 채워도 된다. 결과는 칸에 보이는 수식 그대로 읽힌다.
    const project = one([put("I2:I", '=TEXTSPLIT(A2,"-")'), put("M2", "=SORT(D2#)"), put("N2", '=SUM(1/COUNTIF(B2:B4,B2:B4))')]);
    const r = (await s.ok("run_in_excel", { source: src, output: out, project })).sheets[0];
    assert.deepEqual(r.rows_from_1.slice(1), [
      ["가-1-서울", "P2", "", "P2", "2", "6", "2", "", "가", "1", "서울", "", "P1", "2"],
      ["나-2", "P1", "", "P1", "", "", "", "", "나", "2", "", "", "P2", ""],
      ["다", "P1", "", "", "", "", "", "", "다", "", "", "", "", ""],
    ]);
    assert.deepEqual(Object.keys(r.formulas).sort(), ["D2", "E2", "F2", "G2", "I2", "I3", "I4", "M2", "N2"]);
    assert.deepEqual([r.formulas.E2, r.formulas.F2, r.formulas.M2], [made[1], made[2], "=SORT(D2#)"]);
    assert.deepEqual([...r.spilled].sort(), ["D2:D3", "I2:K2", "I3:J3", "M2:M3"]);
    // 넘쳐 채운 표를 정렬하는 일은 실행하기 전에 알린다.
    const sort = one([{ action: "sort", target: cur("D1:D"), column: "D", ascending: true, header: true }]);
    assert.match(JSON.stringify(await s.ok("validate_macro", { project: sort, workbook: out })), /정렬할 수 없습니다/);
    await s.fails("create_workbook", { path: f("틀림.xlsx"), sheets: [{ name: "식", rows: [["=SUM(A1;A2)"]] }] }, "'식' 시트의 A1 셀: 수식의 값은 쌍반점(;)이 아니라 쉼표(,)로 나누세요");
  },
  async "끝나지 않는 매크로 멈추기"(s) {
    const steps = [{ action: "repeat", count: { type: "number", value: "2000000000" }, var: "", body: [{ action: "set_value", target: cur("A1"), value: { type: "now" } }] }];
    await s.fails("run_in_excel", { project: one(steps), output: f("무한.xlsx"), timeout_seconds: 10 }, "10초 안에");
    await s.ok("run_in_excel", { project: one([{ action: "stop" }]), output: f("그다음.xlsx") });
  },
  async "글자가 코드로 바뀌지 않기"(s) {
    const evil = "메모\rws.Range(\"A1\").Value = \"뚫림\"";
    const r = await s.ok("run_in_excel", { output: f("주입.xlsx"), project: { name: evil, macros: [{ name: "가", description: evil + " _", steps: [
      { action: "note", text: evil + "\r\n끝 _\n _" },
      { action: "set_value", target: cur("B1"), value: { type: "text", value: "가\"\rws.Range(\"A2\").Value = \"뚫림\"" } },
      { action: "set_value", target: cur("B2"), value: { type: "text", value: "정상" } },
    ] }] } });
    assert.deepEqual(r.sheets[0].rows_from_1.map((x) => x[0]), ["", ""]);
    assert.equal(r.sheets[0].rows_from_1[1][1], "정상");
  },
  async "조건에 맞는 행 옮기기와 지우기"(s) {
    const src = f("주문.xlsx");
    const rows = [["번호", "날짜", "상태", "금액"], [{ text: "007" }, "2026-01-05", "완료", 1000], [{ text: "008" }, "2026-01-06", "대기", 2500], [], [{ text: "009" }, "2026-01-07", "완료", 4000], ["=1+9", "2026-01-08", "취소", 10]];
    await s.ok("create_workbook", { path: src, sheets: [{ name: "주문", rows }, { name: "보관", rows: [["번호", "날짜", "상태", "금액"], [{ text: "001" }, "2025-12-01", "완료", 1]] }] });
    const match = (what, value, more = {}) => ({ action: "match_rows", source: on("주문", "*"), column: "C", op: "eq", value, what, dest: "", append: false, count: "", ...more });
    const r = await s.ok("run_in_excel", { source: src, output: f("주문 결과.xlsx"), project: one([
      match("copy", "완료", { dest: "완료만", count: "복사" }),
      match("move", "완료", { dest: "보관", append: true, count: "이동" }),
      match("delete", "취소", { count: "삭제" }),
      match("copy", "없는 상태", { dest: "빈 결과", count: "없음" }),
      { action: "message", text: "{복사} {이동} {삭제} {없음} / {시트}" },
    ]) });
    const sheet = (n) => r.sheets.find((x) => x.sheet === n).rows_from_1;
    assert.equal(r.messages[0].text, "2 2 1 0 / 주문");
    assert.deepEqual(sheet("완료만"), [["번호", "날짜", "상태", "금액"], ["007", "2026-01-05", "완료", "1000"], ["009", "2026-01-07", "완료", "4000"]]);
    assert.deepEqual(sheet("보관").map((x) => x[0]), ["번호", "001", "007", "009"]);
    assert.deepEqual(sheet("주문").map((x) => x[0]), ["번호", "008"]);
    assert.deepEqual(sheet("빈 결과"), [["번호", "날짜", "상태", "금액"]]);
    await s.fails("run_in_excel", { source: src, output: f("같은 시트.xlsx"), project: one([match("copy", "완료", { source: cur("*"), dest: "주문" })]) }, "보낼 시트가 원본과 같습니다");
    // 표의 일부 열만 옮기면 나머지 열의 값이 사라지므로 멈춘다. 미리 검사할 때도 알린다.
    const part = one([match("move", "완료", { source: cur("A1:C"), dest: "보관" })]);
    await s.fails("run_in_excel", { source: src, output: f("일부.xlsx"), project: part }, "옮길 행(2행)의 다른 열에도 데이터가 있어");
    const seen = await s.ok("validate_macro", { project: part, workbook: src, start_sheet: "주문" });
    assert(seen.ok && seen.issues[0].message.includes("그 값이 사라집니다"), JSON.stringify(seen));
  },
  async "나란히 있는 표"(s) {
    // 옆 표가 더 길면, 한 표의 열만 적은 범위는 그 표의 마지막 행에서 끝나고 옆 표는 그대로다.
    const main = [["지점", "날짜", "수량", "상태"], ["서울", "2026-01-07", 2, "완료"], ["부산", "2026-01-06", 5, "대기"], ["서울", "2026-01-05", 1, "완료"], ["합계", "", "=SUM(C2:C4)", ""]];
    const side = [["담당", "목표"], ...Array.from({ length: 9 }, (_, k) => [`담당${k + 1}`, k + 1])];
    const src = f("나란히.xlsx");
    const rows = side.map((r, k) => [...(main[k] ?? ["", "", "", ""]), "", ...r]);
    await s.ok("create_workbook", { path: src, sheets: [{ name: "주문", rows }] });
    const move = { action: "match_rows", source: cur("A1:D"), column: "D", op: "eq", value: "완료", what: "move", dest: "완료", append: false, count: "옮김" };
    const run = (source, out, steps) => s.ok("run_in_excel", { source, output: f(out), project: one(steps) });
    const right = (r) => r.sheets[0].rows_from_1.map((x) => x.slice(5));
    let r = await run(src, "나란히 결과.xlsx", [
      { action: "sort", target: cur("A1:D"), column: "B", ascending: true, header: true },
      { action: "set_formula", target: cur("H2:H"), formula: "=G2*2", title: "두 배", number_format: "" },
      { action: "range_stat", name: "합", func: "sum", target: cur("C2:C") },
      move,
      { action: "message", text: "{합} {옮김}" },
    ]);
    assert.equal(r.messages[0].text, "8 2");
    assert.deepEqual(r.sheets[0].rows_from_1.map((x) => x.slice(0, 4).join("|")).filter((x) => x !== "|||"), ["지점|날짜|수량|상태", "부산|2026-01-06|5|대기", "합계||5|"]);
    assert.deepEqual(right(r), [["담당", "목표", "두 배"], ...side.slice(1).map(([a, b]) => [a, `${b}`, `${b * 2}`])]);
    assert.deepEqual(r.sheets[1].rows_from_1.map((x) => x.join("|")), ["지점|날짜|수량|상태", "서울|2026-01-05|1|완료", "서울|2026-01-07|2|완료"]);

    // 길이가 같으면 빈 열로 나눠 꾸민 한 표로 보지만, Ctrl+T로 만든 표는 서로 다른 표다.
    const same = f("나란히 같은 길이.xlsx"), lists = f("나란히 Ctrl+T.xlsx");
    await s.ok("create_workbook", { path: same, sheets: [{ name: "주문", rows: rows.slice(0, 4) }] });
    execFileSync("pwsh", ["-NoProfile", "-Command", `$ErrorActionPreference = 'Stop'; $xl = New-Object -ComObject Excel.Application
      try { $wb = $xl.Workbooks.Open('${same}'); $ws = $wb.Worksheets.Item(1)
        foreach ($a in 'A1:D4', 'F1:G4') { [void]$ws.ListObjects.Add(1, $ws.Range($a), $null, 1) }
        $wb.SaveAs('${lists}', 51); $wb.Close($false) } finally { $xl.Quit() }`]);
    await s.fails("run_in_excel", { source: same, output: f("같은 길이 결과.xlsx"), project: one([move]) }, "범위를 표 전체로 넓히세요");
    r = await run(lists, "Ctrl+T 결과.xlsx", [move]);
    assert.deepEqual(r.sheets[0].rows_from_1[1].slice(0, 4), ["부산", "2026-01-06", "5", "대기"]);
    assert.deepEqual(right(r), side.slice(0, 4).map((x) => x.map(String)));
    assert.deepEqual((await s.ok("inspect_workbook", { path: lists }))[0].side_by_side, ["A1:D", "F1:G"]);
  },
  async "폴더의 파일 합치기와 새 파일로 저장"(s) {
    const book = (name, sheets) => s.ok("create_workbook", { path: path.join(dir, "합치기", name), sheets });
    fs.mkdirSync(f("합치기/지점"), { recursive: true });
    await book("본사.xlsx", [{ name: "표지", rows: [["본사"]] }]);
    await book("지점/1 서울.xlsx", [{ name: "1월", rows: [["날짜", "품목", "금액"], ["2026-01-05", "펜", 1000], ["2026-01-06", { text: "00123" }, 2000]] }, { name: "2월", rows: [["날짜", "품목", "금액"], ["2026-02-05", "자", 5]] }]);
    await book("지점/2 부산.xlsx", [{ name: "자료", rows: [["금액", "비고", "날짜", "품목"], [3000, "급함", "2026-01-07", "공책"]] }]);
    await book("지점/3 빈 파일.xlsx", [{ name: "자료", rows: [] }]);
    fs.writeFileSync(f("합치기/지점/4 제주.csv"), "\ufeff날짜,품목,금액\r\n2026-01-08,\"가위, 큰 것\",70\r\n");
    fs.writeFileSync(f("합치기/지점/~$1 서울.xlsx"), "잠금 파일");
    fs.writeFileSync(f("합치기/지점/메모.txt"), "x");
    const merge = (more) => ({ action: "merge_files", folder: "지점", dest: "통합", header: true, all_sheets: false, name_column: true, count: "파일수", ...more });
    const go = (steps, out) => s.call("run_in_excel", { source: f("합치기/본사.xlsx"), output: f(`합치기/${out}`), project: one(steps) });
    let r = await go([
      merge(),
      { action: "save_sheet", sheet: { at: "named", name: "통합" }, file_name: "모음_{파일수}", kind: "xlsx" },
      { action: "save_sheet", sheet: { at: "named", name: "통합" }, file_name: "모음", kind: "csv" },
      { action: "export_pdf", sheet: { at: "named", name: "통합" }, file_name: "모음", landscape: true },
      { action: "message", text: "{파일수}개" },
    ], "결과/합침.xlsx".replace("결과/", ""));
    assert(!r.bad, r.text);
    const want = [
      ["파일", "날짜", "품목", "금액", "비고"],
      ["1 서울", "2026-01-05", "펜", "1000", ""], ["1 서울", "2026-01-06", "00123", "2000", ""],
      ["2 부산", "2026-01-07", "공책", "3000", "급함"], ["4 제주", "2026-01-08", "가위, 큰 것", "70", ""],
    ];
    assert.equal(r.json.messages[0].text, "4개");
    assert.deepEqual(r.json.sheets.find((x) => x.sheet === "통합").rows_from_1, want);
    assert.deepEqual(r.json.other_files.map((x) => path.basename(x)).sort(), ["모음.csv", "모음.pdf", "모음_4.xlsx"]);
    assert.deepEqual((await s.ok("inspect_workbook", { path: f("합치기/모음_4.xlsx") })).map((x) => [x.sheet, x.rows_from_1]), [["통합", want]]);
    const csv = fs.readFileSync(f("합치기/모음.csv"), "utf8");
    assert(csv.startsWith("\ufeff파일,날짜,품목") && csv.includes('"가위, 큰 것"'), csv);

    r = await go([merge({ all_sheets: true, name_column: true, count: "" })], "모든 시트.xlsx");
    assert.deepEqual(r.json.sheets[1].rows_from_1.map((x) => x[0]), ["파일", "1 서울 / 1월", "1 서울 / 1월", "1 서울 / 2월", "2 부산 / 자료", "4 제주 / 4 제주"]);
    r = await go([merge({ header: false, name_column: false })], "제목 없이.xlsx");
    assert.deepEqual(r.json.sheets[1].rows_from_1.map((x) => x.slice(0, 3)), [["날짜", "품목", "금액"], ["2026-01-05", "펜", "1000"], ["2026-01-06", "00123", "2000"], ["금액", "비고", "날짜"], ["3000", "급함", "2026-01-07"], ["날짜", "품목", "금액"], ["2026-01-08", "가위, 큰 것", "70"]]);
    // 폴더를 비우면 문서와 같은 폴더에서 찾고, 문서 자신은 뺀다.
    r = await go([merge({ folder: "" })], "합치기 자신.xlsx");
    assert(!r.bad, r.text);
    assert.deepEqual([...new Set(r.json.sheets[1].rows_from_1.slice(1).map((x) => x[0]))].filter((x) => x.includes("본사")), []);
    for (const [folder, part] of [["없는 폴더", "폴더를 찾을 수 없습니다"], [f("합치기/지점/없음"), "폴더를 찾을 수 없습니다"]]) {
      r = await go([merge({ folder })], "실패.xlsx");
      assert(r.bad && r.text.includes(part), r.text);
    }
    fs.writeFileSync(f("합치기/지점/5 깨짐.xlsx"), "엑셀이 아님");
    r = await go([merge()], "실패.xlsx");
    assert(r.bad && r.text.includes("'5 깨짐.xlsx' 파일을 합치지 못했습니다"), r.text);
  },
  // 한국어 Excel을 한국어로 부르면 VBA가 "General"을 쓰지 못한다. 단추로 실행할 때처럼 돌아야 한다.
  async "글자 나누기와 일반 표시 형식"(s) {
    const src = f("나누기.xlsx");
    await s.ok("create_workbook", { path: src, sheets: [{ name: "주소", rows: [["주소"], ["서울-12"], ["부산-7-가"], ["대구"]] }] });
    const r = await s.ok("run_in_excel", { source: src, output: f("나누기 결과.xlsx"), project: one([{ action: "split_text", target: cur("A2:A"), by: "-", dest: "B", titles: "시, 번호" }]) });
    assert.deepEqual(r.sheets[0].rows_from_1, [["주소", "시", "번호"], ["서울-12", "서울", "12"], ["부산-7-가", "부산", "7-가"], ["대구", "대구", ""]]);
  },
  async "여러 파일에 실행"(s) {
    const src = ["서울", "부산", "대구"].map((n) => f(`여러/${n}.xlsx`));
    fs.mkdirSync(f("여러"), { recursive: true });
    for (const [i, p] of src.entries()) await s.ok("create_workbook", { path: p, sheets: [{ name: i === 2 ? "다름" : "매출", rows: [["달", "금액"], ["1월", i + 1], ["2월", 10]] }] });
    const total = { action: "range_stat", name: "합", func: "sum", target: { sheet: { at: "named", name: "매출" }, range: "B2:B" } };
    // 부르는 매크로만 실행하고, 불리는 매크로가 묻는 값도 inputs로 받는다.
    const project = { name: "시험", macros: [
      { name: "처음", steps: [{ action: "run_macro", name: "합계" }] },
      { name: "합계", steps: [{ action: "ask", name: "머리", prompt: "머리말", default: "" }, total, { action: "message", text: "{머리} {합}" }] },
    ] };
    const args = { project, sources: src, output_folder: f("여러/결과"), inputs: { 머리: "합계" } };
    await s.fails("run_on_files", { ...args, inputs: {}, output_folder: f("여러") }, "다른 폴더");
    const r = await s.ok("run_on_files", args);
    assert.deepEqual([r.done, r.failed], [2, 1]);
    assert.deepEqual(r.results.map((x) => x.messages?.filter((m) => m.kind === "message").map((m) => m.text)), [["합계 11"], ["합계 12"], undefined]);
    assert(r.results[2].error.includes("매출"), r.results[2].error);
    assert.deepEqual(fs.readdirSync(f("여러/결과")).sort(), ["부산.xlsx", "서울.xlsx"]);
    const again = await s.ok("run_on_files", args);
    assert(again.failed === 3 && again.results[0].error.includes("이미 있는 파일"), JSON.stringify(again.results));
  },
  async "빈칸 채우기와 여러 열 정렬"(s) {
    const src = f("빈칸.xlsx");
    const rows = [["지역", "코드", "날짜", "값"], ["영남", { text: "007" }, "2026-01-05", 3], [null, null, null, 1], [null, { text: "=가" }, "2026-01-01", 2], ["수도권", null, null, 9], ["수도권", { text: "010" }, "2026-03-01", 4]];
    await s.ok("create_workbook", { path: src, sheets: [{ name: "가", rows }] });
    const r = await s.ok("run_in_excel", { source: src, output: f("빈칸 결과.xlsx"), project: one([
      { action: "fill_blanks", target: cur("A2:C"), unmerge: true },
      { action: "sort", target: cur("*"), column: "A, D", ascending: true, header: true },
      { action: "range_stat", name: "합계", func: "sum", target: cur("D2:D") },
      { action: "calc", name: "평균", a: { type: "var", value: "합계" }, op: "mul", b: { type: "number", value: "1000.5" } },
      { action: "message", text: "{합계:000}|{평균:#,##0}|{평균:#,##0.00}|{합계:0.0%}|{오늘:yyyy}|{없는것:0}".replace("|{없는것:0}", "") },
    ]) });
    assert.deepEqual(r.sheets[0].rows_from_1.slice(1), [
      ["수도권", "010", "2026-03-01", "4"], ["수도권", "=가", "2026-01-01", "9"],
      ["영남", "007", "2026-01-05", "1"], ["영남", "=가", "2026-01-01", "2"], ["영남", "007", "2026-01-05", "3"],
    ]);
    assert.equal(r.messages[0].text, `019|19,010|19,009.50|1900.0%|${new Date().getFullYear()}`);
  },
  async "CSV를 깨뜨리지 않고 읽기"(s) {
    const text = '코드,이름,날짜,금액,비율,메모\r\n007,가나,2026-01-05,"1,200",12%,"쉼표, ""따옴표"""\r\n123,다라😀,2026/3/1 오후 3:20:11,-3.5,1.5%,1/2\r\n="010",마바,9:30,500,TRUE,1E5\r\n,"두\r\n줄",2026-02-30,"1,2,3",5.,=1+1\r\n';
    fs.mkdirSync(f("CSV"));
    fs.writeFileSync(f("CSV/1 표.csv"), text);
    fs.writeFileSync(f("CSV/2 옛 글자.csv"), Buffer.from([0xc0, 0xcc, 0xb8, 0xa7, 0x0d, 0x0a, 0xb0, 0xa1])); // CP949로 적은 "이름", "가"
    // 파일에 적용할 때와 매크로가 합칠 때의 값이 같아야 한다.
    const project = one([
      { action: "merge_files", folder: "CSV", dest: "통합", header: true, all_sheets: false, name_column: false, count: "" },
      { action: "set_value", target: on("통합", "H1"), value: { type: "text", value: "끝" } },
    ]);
    const source = f("CSV 표.csv");
    fs.writeFileSync(source, text);
    const [a, b] = (await s.ok("run_in_excel", { project, source, output: f("CSV 결과.xlsx") })).sheets.map((x) => x.rows_from_1.map((r) => r.slice(0, 6)));
    assert.deepEqual(a.slice(0, 3), [
      ["코드", "이름", "날짜", "금액", "비율", "메모"],
      ["007", "가나", "2026-01-05", "1200", "0.12", '쉼표, "따옴표"'],
      ["123", "다라😀", "2026-03-01 15:20", "-3.5", "0.015", "1/2"],
    ]);
    assert.deepEqual([a[3][0], a[3][3], a[3][4], a[3][5]], ["010", "500", "true", "1E5"]);
    assert.deepEqual(a[4], ["", "두\n줄", "2026-02-30", "1,2,3", "5.", "=1+1"]);
    assert.deepEqual(b, [...a, ["", "가", "", "", "", ""]]);
  },
  async "실행 단추"(s) {
    const src = f("단추.xlsx");
    await s.ok("create_workbook", { path: src, sheets: [{ name: "표지", rows: [["제목"]] }, { name: "판매", rows: [["품목", "수량"], ["펜", 3], ["자", 5]] }] });
    const project = one([
      { action: "chart", source: on("판매", "A1:B3"), kind: "column", title: "수량", at: "E5" },
      { action: "save_sheet", sheet: { at: "named", name: "판매" }, file_name: "판매만.xlsx", kind: "xlsx" },
    ], "차트와 저장");
    const r = await s.ok("apply_to_excel", { project, source: src, button_sheet: "판매" });
    assert(r.notes.some((n) => n.startsWith("'판매' 시트의 C1 자리에 실행 단추")), JSON.stringify(r.notes));
    assert(inside(r.output, "xl/drawings/drawing1.xml").includes('macro="[0]!차트와_저장"'));
    // 매크로가 없는 새 파일과 .xlsx 결과에는 단추를 남기지 않는다. 차트는 남는다.
    await s.ok("run_in_excel", { project, source: r.output, output: f("단추 결과.xlsx") });
    for (const made of ["판매만.xlsx", "단추 결과.xlsx"]) {
      const drawing = inside(f(made), "xl/drawings/drawing1.xml");
      assert(!drawing.includes("EXMacro ") && drawing.includes("graphicFrame"), `${made}: ${drawing}`);
    }
    const miss = await s.ok("apply_to_excel", { project, source: src, output: f("단추 없음.xlsm"), button_sheet: "없음" });
    assert(miss.notes.some((n) => n.includes("'없음' 시트를 찾을 수 없습니다")), JSON.stringify(miss.notes));
  },
  async "템플릿을 파일에 맞춰 실행"(s) {
    const src = f("지출 원본.xlsx");
    const row = (d, kind, shop, n) => [d, kind, shop, n];
    await s.ok("create_workbook", {
      path: src,
      sheets: [
        { name: "안내", rows: [["분기마다 총무팀이 모읍니다."]] },
        { name: "1월", rows: [["1월 지출"], [], ["일자", "계정과목", "거래처", "금액"], row("2026-01-03", "소모품비", "문구나라", 12000), row("2026-01-20", "여비", "코레일", 50000)] },
        // 위에 표 이름이 없고 열 순서가 다르다.
        { name: "2월", rows: [["금액", "일자", "계정과목", "거래처"], [8000, "2026-02-04", "소모품비", "문구나라"]] },
      ],
    });
    const merge = await s.ok("get_template", { id: "04_merge_sheets", path: src });
    assert.deepEqual([merge.fields[0].value, merge.title_rows, merge.missing, merge.issues], ["안내", { "1월": 3 }, [], []]);
    const all = f("지출 통합.xlsx");
    const r = await s.ok("run_in_excel", { source: src, output: all, project: merge.project });
    const rows = r.sheets.find((x) => x.sheet === "통합").rows_from_1;
    assert.deepEqual(rows, [["일자", "계정과목", "거래처", "금액"], ["2026-01-03", "소모품비", "문구나라", "12000"], ["2026-01-20", "여비", "코레일", "50000"], ["2026-02-04", "소모품비", "문구나라", "8000"]]);
    assert(r.messages[0].text.startsWith("3행을"), r.messages[0].text);

    // 결과 파일을 이어서 집계한다. 고른 것을 바꿀 수도 있다.
    const args = { id: "07_group_report", path: all, sheet: "통합" };
    assert.equal((await s.ok("get_template", args)).project.name, "계정과목별 집계와 차트");
    const group = await s.ok("get_template", { ...args, choices: { "묶을 열": "C" } });
    assert.equal(group.start_sheet, "통합");
    const g = await s.ok("run_in_excel", { source: all, output: f("지출 집계.xlsx"), project: group.project, start_sheet: group.start_sheet });
    assert.deepEqual(g.sheets.find((x) => x.sheet === "집계").rows_from_1, [["거래처", "금액 합계"], ["코레일", "50000"], ["문구나라", "20000"]]);
    await s.fails("get_template", { ...args, choices: { "묶을 열": "Z" } }, "고를 수 있는 것: A  일자");
  },
  async "수식 오류 알려 주기"(s) {
    const src = f("오류.xlsx");
    await s.ok("create_workbook", { path: src, sheets: [{ name: "가", rows: [["a"], [1], ["=A2+1"]] }, { name: "나", rows: [] }] });
    const r = await s.ok("run_in_excel", { source: src, output: f("오류 결과.xlsx"), start_sheet: "나", project: one([{ action: "set_formula", target: cur("B3"), formula: "=1/0" }]) });
    assert.equal(r.sheets[0].rows_from_1[2][0], "2");
    assert.deepEqual(r.sheets[1].errors, { B3: "#DIV/0!" });
    assert.equal(r.sheets[1].error_count, 1);
  },
};
// 기본 템플릿은 들어 있는 샘플 데이터로 모두 실행해 본다.
const ids = fs.readdirSync(templates).filter((n) => n.endsWith(".xlsm")).map((n) => n.slice(0, -5));
const inputs = {};
for (const id of ids) {
  cases[`템플릿 ${id}`] = async (s) => {
    const project = await s.ok("get_template", { id });
    const args = { project, source: path.join(templates, `${id}.xlsm`), output: f(`${id}.xlsx`), inputs: inputs[id] };
    const r = await s.ok("run_in_excel", args);
    assert(r.sheets.every((x) => !x.error_count), JSON.stringify(r.sheets.map((x) => x.errors)));
    assert.equal(r.messages.filter((m) => m.kind === "error").length, 0);
  };
}
assert(ids.length >= 18);

let failed = 0;
await each(exe, 6, Object.entries(cases).filter(([n]) => n.includes(process.argv[4] || "")), async (s, [name, test]) => {
  const t = Date.now();
  try {
    await test(s);
    console.log(`통과 ${name} (${((Date.now() - t) / 1000).toFixed(1)}초)`);
  } catch (e) {
    failed++;
    console.log(`실패 ${name}: ${e.message}`);
  }
});
const left = excels().filter((p) => !before.includes(p));
if (left.length) failed++, console.log(`끝나지 않은 Excel: ${left}`);
if (!process.argv[3]) fs.rmSync(dir, { recursive: true });
console.log(failed ? `${failed}개 실패` : "모두 통과");
process.exit(failed ? 1 : 0);
