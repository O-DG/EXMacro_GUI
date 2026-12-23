//! 종단 테스트 재료를 만든다: 템플릿별 .xlsm(대화상자 대역 모듈 포함), .gs, 샘플 데이터 JSON.
//! 사용: cargo run --example e2e_kit -- <폴더>   (tests/e2e/run.ps1이 호출한다)

use exmacro::codegen::{self, Lang};
use exmacro::model::*;
use exmacro::sample::{self, Cell, SampleSheet};
use exmacro::{store, templates, xlsx};
use serde_json::json;

/// MsgBox/InputBox를 가로채 자동으로 답하고, 결과 문서를 글자로 내보낸다.
const TEST_MODULE: &str = r#"Option Explicit
Private logText As String

Public Function MsgBox(ByVal Prompt As Variant, Optional ByVal Buttons As Long = 0, Optional ByVal Title As Variant) As Long
    logText = logText & "MSG" & vbTab & Replace(CStr(Prompt), vbLf, "\n") & vbLf
    MsgBox = IIf((Buttons And 7) = vbYesNo, vbYes, vbOK)
End Function

Public Function InputBox(ByVal Prompt As Variant, Optional ByVal Title As Variant, Optional ByVal Default As Variant) As String
    InputBox = CStr(Default)
End Function

Public Function EXTestDump() As String
    Dim ws As Worksheet, c As Range, s As String, t As String, v As Variant
    s = logText
    For Each ws In ActiveWorkbook.Worksheets
        s = s & "SHEET" & vbTab & ws.Name & vbTab & ws.ChartObjects.Count & vbTab & ws.Cells.FormatConditions.Count & vbLf
        For Each c In ws.UsedRange.Cells
            v = c.Value
            If Not IsEmpty(v) Then
                Select Case VarType(v)
                    Case vbDate: t = "D" & vbTab & Format$(v, "yyyy-mm-dd")
                    Case vbString: t = "S" & vbTab & v
                    Case vbError: t = "E" & vbTab & c.Text
                    Case Else: t = "N" & vbTab & Trim$(Str$(Round(CDbl(v), 6)))
                End Select
                s = s & "CELL" & vbTab & c.Row & vbTab & c.Column & vbTab & t & vbTab & IIf(c.Font.Bold, "b", "") & vbTab & _
                    IIf(c.Interior.ColorIndex = xlNone, "", c.Interior.Color) & vbLf
            End If
        Next c
    Next ws
    s = s & "ACTIVE" & vbTab & ActiveSheet.Name & vbLf
    EXTestDump = s
End Function
"#;

/// 템플릿이 쓰지 않는 블록과 까다로운 값까지 다루는 추가 매크로
fn extra() -> (Vec<Step>, Vec<SampleSheet>) {
    use Cell::*;
    let t = Target::cur;
    let s = |v: Vec<Action>| v.into_iter().map(Step::from).collect::<Vec<_>>();
    let steps = s(vec![
        Action::SetVar { name: "합".into(), value: Value::num("0") },
        Action::ForEachRow {
            sheet: SheetRef::Current,
            start_row: 2,
            key_column: "A".into(),
            bottom_up: true,
            body: s(vec![Action::If {
                cond: Condition { left: Value::RowCell("A".into()), op: CmpOp::StartsWith, right: Value::text("삭제") },
                then: s(vec![Action::RowsCols {
                    sheet: SheetRef::Current,
                    op: InsDel::Delete,
                    axis: RowOrCol::Row,
                    at: "{행}".into(),
                    count: 1,
                }]),
                otherwise: s(vec![Action::Calc {
                    name: "합".into(),
                    a: Value::var("합"),
                    op: MathOp::Add,
                    b: Value::RowCell("C".into()),
                }]),
            }]),
        },
        Action::SetValue { target: t("E1"), value: Value::var("합") },
        Action::Repeat {
            count: Value::num("3"),
            var: "번호".into(),
            body: s(vec![Action::SetValue { target: t("G{번호}"), value: Value::text("{번호}번 \"따옴표\" {{x}} 🎉") }]),
        },
        Action::If {
            cond: Condition { left: Value::Cell(t("B2")), op: CmpOp::Lt, right: Value::text("2026-02-01") },
            then: s(vec![Action::Calc {
                name: "다음날".into(),
                a: Value::Cell(t("B2")),
                op: MathOp::Add,
                b: Value::num("1"),
            }]),
            otherwise: s(vec![Action::SetVar { name: "다음날".into(), value: Value::text("틀림") }]),
        },
        Action::SetValue { target: t("E2"), value: Value::text("다음날은 {다음날}") },
        Action::Copy { from: t("A1:C3"), to: Target::on("복사본", "B2"), mode: CopyMode::Values },
        Action::Copy { from: t("A1:C3"), to: Target::on("복사본", "B8"), mode: CopyMode::All },
        Action::ForEachSheet {
            exclude: "복사본".into(),
            body: s(vec![Action::SetValue { target: t("J1"), value: Value::text("표시") }]),
        },
        Action::RenameSheet { sheet: SheetRef::named("둘째"), name: "이름바뀜".into() },
        Action::AddSheet { name: "임시".into(), if_exists: IfExists::Keep },
        Action::DeleteSheet { name: "임시".into() },
        Action::RowsCols { sheet: SheetRef::named("이름바뀜"), op: InsDel::Insert, axis: RowOrCol::Col, at: "A".into(), count: 2 },
        Action::Replace { target: t("A2:A3"), find: "*".into(), with: "별".into(), whole_cell: false, match_case: true },
        Action::GroupSummary {
            source: t("A1:C"),
            key: "A".into(),
            value: "C".into(),
            func: AggFunc::Average,
            header: true,
            dest: t("L1"),
        },
        Action::Highlight { target: t("A2:C"), column: String::new(), op: CmpOp::Contains, value: "{번호}".into(), fill: [1, 2, 3] },
        Action::Filter { target: t("A1:C"), column: "C".into(), op: CmpOp::Ge, value: "20".into() },
        Action::Stop,
        Action::Message { text: "여기까지 오면 안 됨".into() },
    ]);
    let sheets = vec![
        SampleSheet {
            name: "첫째",
            rows: vec![
                vec![T("이름"), T("날짜"), T("값")],
                vec![T("가*나"), D("2026-01-31"), N(10.0)],
                vec![T("00123"), D("2026-02-10"), N(20.5)],
                vec![T("삭제1"), D("2026-02-11"), N(100.0)],
                vec![T("삭제2"), D("2026-02-12"), N(200.0)],
                vec![T("가나"), D("2026-02-13"), N(30.0)],
                vec![T("00123"), D("2026-02-14"), N(39.5)],
            ],
        },
        SampleSheet { name: "둘째", rows: vec![vec![T("x")]] },
    ];
    (steps, sheets)
}

fn main() -> anyhow::Result<()> {
    let dir = std::path::PathBuf::from(std::env::args().nth(1).expect("결과 폴더"));
    std::fs::create_dir_all(&dir)?;
    let mut list = vec![];
    let mut cases: Vec<(String, Project, Vec<SampleSheet>)> =
        templates::all_templates().iter().map(|t| (t.id.to_string(), t.to_project(), (t.sample)())).collect();
    let (steps, sheets) = extra();
    let mut p = Project::default();
    p.macros[0].steps = steps;
    cases.push(("x1_extra".into(), p, sheets));
    // 모든 블록이 최소한 컴파일되는지 확인하는 용도(실행하지는 않는다).
    let mut all = Project::default();
    all.macros[0].name = "빈 매크로".into();
    all.macros.push(Macro { name: "모든 블록".into(), description: String::new(), steps: Action::palette().into_iter().map(Step::from).collect() });
    cases.push(("x2_compile_all".into(), all, vec![]));

    // 꺼 둔 블록(PDF로 저장)을 켠 경우
    let batch = templates::all_templates().into_iter().find(|t| t.id == "15_form_batch").expect("15번 템플릿");
    let mut p = batch.to_project();
    for s in &mut p.macros[0].steps {
        if let Action::ForEachRow { body, .. } = &mut s.action {
            body.iter_mut().for_each(|b| b.enabled = true);
        }
    }
    cases.push(("x3_form_batch_pdf".into(), p, (batch.sample)()));

    for (id, p, sheets) in cases {
        let g = codegen::generate(&p, Lang::Vba);
        let base = sample::build(&sheets)?;
        // 기존 VBA가 있는 파일에 덧붙이는 경로도 함께 확인하도록 두 번에 나눠 넣는다.
        let with_test = xlsx::inject(&base, "EXTest", TEST_MODULE)?.bytes;
        let done = xlsx::inject(&with_test, store::MODULE_NAME, &g.code)?;
        assert!(done.report.had_vba && !done.report.replaced_module);
        std::fs::write(dir.join(format!("{id}.xlsm")), done.bytes)?;
        store::export_code(&p, &dir.join(format!("{id}.gs")))?;
        let rows: Vec<_> = sheets
            .iter()
            .map(|s| {
                let rows: Vec<Vec<_>> = s
                    .rows
                    .iter()
                    .map(|r| {
                        r.iter()
                            .map(|c| match c {
                                Cell::T(t) => json!(t),
                                Cell::N(n) => json!(n),
                                Cell::D(d) => json!({ "d": d }),
                                Cell::E | Cell::M => json!(""),
                            })
                            .collect()
                    })
                    .collect();
                json!({ "name": s.name, "rows": rows })
            })
            .collect();
        list.push(json!({ "id": id, "macro": g.macros[0].1, "sheets": rows }));
    }
    std::fs::write(dir.join("cases.json"), serde_json::to_string(&list)?)?;
    Ok(())
}
