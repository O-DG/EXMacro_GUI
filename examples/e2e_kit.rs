//! 종단 테스트 재료를 만든다: 템플릿별 .xlsm(대화상자 대역 모듈 포함), .gs, 샘플 데이터 JSON.
//! 사용: cargo run --example e2e_kit -- <폴더>   (tests/e2e/run.ps1이 호출한다)

use chrono::Datelike;
use exmacro::addr::parse_range;
use exmacro::codegen::{self, Lang};
use exmacro::fit::{after_steps, is_total_row, sample_sheets, table_range};
use exmacro::model::*;
use exmacro::sample::{self, Cell, SampleSheet};
use exmacro::{loose, store, templates, xlsx};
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
    Dim ws As Worksheet, c As Range, s As String, t As String, v As Variant, last As String
    s = logText
    last = ActiveSheet.Name
    For Each ws In ActiveWorkbook.Worksheets
        s = s & "SHEET" & vbTab & ws.Name & vbTab & ws.ChartObjects.Count & vbTab & ws.Cells.FormatConditions.Count & vbLf & EXTestLook(ws)
        For Each c In ws.UsedRange.Cells
            v = c.Value
            If Not IsEmpty(v) Then
                Select Case VarType(v)
                    Case vbDate: t = "D" & vbTab & Format$(v, "yyyy-mm-dd")
                    Case vbString: t = "S" & vbTab & Replace(v, vbLf, "\n")
                    Case vbError: t = "E" & vbTab & c.Text
                    Case Else: t = "N" & vbTab & Trim$(Str$(Round(CDbl(v), 6)))
                End Select
                s = s & "CELL" & vbTab & c.Row & vbTab & c.Column & vbTab & t & vbTab & IIf(c.Font.Bold, "b", "") & vbTab & _
                    IIf(c.Interior.ColorIndex = xlNone, "", c.Interior.Color) & vbTab & c.NumberFormat & vbTab & IIf(c.Text Like "[#]*", " (좁음)", "") & vbLf
            End If
        Next c
    Next ws
    s = s & "ACTIVE" & vbTab & last & vbLf
    EXTestDump = s
End Function

' 숨은 행, 조건부 서식이 칠한 칸, 첫 차트의 수식
Private Function EXTestLook(ByVal ws As Worksheet) As String
    Dim c As Range, rowsText As String, cellsText As String, chartText As String
    If ws.FilterMode Then
        For Each c In ws.UsedRange.Columns(1).Cells
            If c.EntireRow.Hidden Then rowsText = rowsText & " " & c.Row
        Next c
    End If
    If ws.Cells.FormatConditions.Count > 0 Then
        For Each c In ws.UsedRange.Cells
            If c.DisplayFormat.Interior.Color <> c.Interior.Color Then cellsText = cellsText & " " & c.Address(False, False)
        Next c
    End If
    If ws.ChartObjects.Count > 0 Then chartText = ws.ChartObjects(1).Chart.SeriesCollection(1).Formula
    EXTestLook = "SHOWN" & vbTab & ws.Name & vbTab & Trim$(rowsText) & vbTab & Trim$(cellsText) & vbTab & chartText & vbTab & EXTestSetup(ws) & vbLf
End Function

' 고정한 행과 열, 숨긴 행·열·시트, 드롭다운 목록
Private Function EXTestSetup(ByVal ws As Worksheet) As String
    Dim c As Range, frozen As String, hidden As String, list As String
    If ws.Visible = xlSheetVisible Then
        ws.Activate
        If ActiveWindow.FreezePanes Then frozen = ActiveWindow.SplitRow & "/" & ActiveWindow.SplitColumn
    Else
        hidden = " 시트"
    End If
    If Not ws.FilterMode Then
        For Each c In ws.UsedRange.Columns(1).Cells
            If c.EntireRow.Hidden Then hidden = hidden & " " & c.Row & "행"
        Next c
    End If
    For Each c In ws.UsedRange.Rows(1).Cells
        If c.EntireColumn.Hidden Then hidden = hidden & " " & c.Column & "열"
    Next c
    For Each c In ws.UsedRange.Cells
        On Error Resume Next
        frozen = frozen & ""
        If c.Validation.Type = xlValidateList Then If Err.Number = 0 Then list = list & " " & c.Address(False, False) & c.Validation.Formula1 & IIf(c.Validation.ShowError, "!", "")
        On Error GoTo 0
    Next c
    EXTestSetup = frozen & vbTab & Trim$(hidden) & vbTab & Trim$(list)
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
                rest: More::default(),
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
            rest: More::default(),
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
            months: String::new(),
            year: String::new(),
            across: String::new(),
            with_count: false,
        },
        Action::Highlight { target: t("A2:C"), column: String::new(), op: CmpOp::Contains, value: "{번호}".into(), rest: More::default(), fill: [1, 2, 3] },
        Action::Filter { target: t("A1:C"), column: "C".into(), op: CmpOp::Ge, value: "20".into(), rest: More::default() },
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

/// 행 옮기기, 빈칸 채우기, 여러 열 정렬, 문구 형식
fn rows() -> (Vec<Step>, Vec<SampleSheet>) {
    use Cell::*;
    let t = Target::cur;
    let source = || Target::on("주문", "*");
    let hits = |op, value: &str, what, dest: &str, append, count: &str| Action::MatchRows {
        source: source(),
        column: "C".into(),
        op,
        value: value.into(),
        rest: More::default(),
        what,
        dest: dest.into(),
        append,
        count: count.into(),
    };
    let steps = vec![
        Action::FillBlanks { target: t("A2:B"), unmerge: true },
        Action::Sort { target: t("*"), column: "A, D".into(), ascending: false, then: vec![], header: true },
        hits(CmpOp::Eq, "완료", RowsDo::Copy, "완료만", false, "복사"),
        hits(CmpOp::Eq, "완료", RowsDo::Move, "보관", true, "이동"),
        hits(CmpOp::Eq, "대기", RowsDo::Move, "보관", true, "더"),
        hits(CmpOp::Eq, "보류", RowsDo::Copy, "다른 모양", true, ""),
        hits(CmpOp::Eq, "보류", RowsDo::Copy, "다른 모양", true, ""),
        hits(CmpOp::StartsWith, "취", RowsDo::Delete, "", false, "삭제"),
        hits(CmpOp::Eq, "없음", RowsDo::Copy, "빈 결과", false, ""),
        Action::SetVar { name: "번호".into(), value: Value::Cell(Target::on("보관", "B2")) },
        Action::SetValue { target: t("G1"), value: Value::var("번호") },
        Action::SetValue { target: t("G2"), value: Value::Cell(Target::on("보관", "B3")) },
        Action::SetValue { target: t("G3"), value: Value::text("5") },
        Action::Copy { from: Target::on("보관", "A1:D5"), to: Target::on("값만", "B2"), mode: CopyMode::Values },
        Action::Copy { from: Target::on("보관", "A1:D2"), to: Target::on("값만", "B9"), mode: CopyMode::Formats },
        Action::RangeStat { name: "합계".into(), func: AggFunc::Sum, target: Target::on("보관", "D2:D") },
        Action::Calc { name: "반".into(), a: Value::var("합계"), op: MathOp::Div, b: Value::num("-3") },
        Action::SetVar { name: "날짜".into(), value: Value::text("2026-03-05") },
        Action::Message { text: "{복사} {이동} {더} {삭제} / {시트}".into() },
        Action::Message {
            text: "{합계:#,##0}|{합계:#,##0.00}|{반:#,##0}|{반:0.0}|{반:0.00%}|{이동:000}|{날짜:yyyy년 m월 d일 (aaa) aaaa}|{날짜:yy.mm.dd}|{번호:#,##0}|{번호}".into(),
        },
        Action::Message { text: "{반:0}|{삭제:0.0%}|{복사:0.00}|{시트:#,##0}|{날짜}|{날짜:m/d}".replace("{시트:#,##0}|", "") },
    ];
    let row = |a, b, c, d| vec![a, b, T(c), N(d)];
    let sheets = vec![
        SampleSheet {
            name: "주문",
            rows: vec![
                vec![T("지점"), T("번호"), T("상태"), T("금액")],
                row(T("서울"), T("007"), "완료", 1000.5),
                row(E, E, "대기", 20000.0),
                vec![],
                row(E, T("50%"), "완료", 3000000.0),
                row(T("부산"), T("TRUE"), "취소", 7.0),
                row(E, T("=가"), "완료", 0.1),
                row(T("서울"), T("2026-01-31"), "보류", 0.2),
            ],
        },
        SampleSheet { name: "보관", rows: vec![vec![T("지점"), T("번호"), T("상태"), T("금액")]] },
        SampleSheet { name: "값만", rows: vec![vec![T("x")]] },
        SampleSheet {
            name: "다른 모양",
            rows: vec![
                vec![T("보관한 주문"), T("번호")],
                vec![],
                vec![E, T("금액"), T("메모"), T("지점"), T("상태")],
                vec![E, N(1.0), T("지난 것"), T("대구"), T("보류")],
            ],
        },
    ];
    (steps.into_iter().map(Step::from).collect(), sheets)
}

/// 다른 파일을 읽고 쓰는 블록. 두 번째 값은 문서 옆에 둘 파일이다.
fn files() -> (Vec<Step>, Vec<(&'static str, Vec<SampleSheet>)>) {
    use Cell::*;
    let merge = |dest: &str, header, all_sheets, name_column, count: &str| Action::MergeFiles {
        folder: "지점".into(),
        dest: dest.into(),
        header,
        all_sheets,
        name_column,
        count: count.into(),
        start_row: 1,
    };
    let sheet = || SheetRef::named("모음");
    let steps = vec![
        merge("모음", true, false, true, "파일수"),
        merge("시트마다", true, true, true, ""),
        merge("그대로", false, false, false, ""),
        Action::ActivateSheet { sheet: sheet() },
        Action::FillBlanks { target: Target::cur("C2:E"), unmerge: false },
        Action::SaveSheet { sheet: sheet(), file_name: "모음".into(), kind: FileKind::Xlsx },
        Action::SaveSheet { sheet: sheet(), file_name: "모음".into(), kind: FileKind::Csv },
        Action::ExportPdf { sheet: sheet(), file_name: "모음".into(), landscape: true },
        Action::MergeSheets { dest: "시트 합침".into(), header: true, start_row: 1, exclude: "둘째 행부터".into() },
        // 제목 없이 두 번째 행부터
        Action::MergeSheets { dest: "둘째 행부터".into(), header: false, start_row: 2, exclude: "시트 합침, 모음".into() },
        Action::Message { text: "{파일수}개".into() },
    ];
    let files = vec![
        (
            "지점/1 서울",
            vec![
                SampleSheet {
                    name: "1월",
                    rows: vec![
                        vec![T("날짜"), T("품목"), T("금액")],
                        vec![D("2026-01-05"), T("펜, \"빨강\""), N(1000.0)],
                        vec![D("2026-01-06"), T("00123"), N(2000.5)],
                    ],
                },
                SampleSheet { name: "2월", rows: vec![vec![T("날짜"), T("금액"), T("날짜")], vec![D("2026-02-01"), N(1.0), T("같은 제목")]] },
                SampleSheet { name: "빈 시트", rows: vec![] },
            ],
        ),
        (
            "지점/2 부산",
            vec![SampleSheet {
                name: "자료",
                rows: vec![vec![T("금액"), T("비고"), E, T("날짜")], vec![N(3000.0), T("급함"), T("제목 없음"), D("2026-01-07")]],
            }],
        ),
        ("지점/10 다름", vec![SampleSheet { name: "자료", rows: vec![vec![T("가"), T("나")], vec![N(1.0), N(2.0)]] }]),
    ];
    (steps.into_iter().map(Step::from).collect(), files)
}

/// 글자로 저장된 숫자와 날짜 바꾸기. 바뀔 값을 옆 칸에 적어 두고 견주어, 다르면 '다름'이라고 적는다.
fn typed() -> (Vec<Step>, Vec<SampleSheet>) {
    use Cell::*;
    let numbers = [
        "1200", " 1,200원 ", "1,200 원", "₩1,200", "\\ 1,200,000", "-₩1,200", "₩-1,200", "(1,200)", "( 1,200원 )", "△1,200", "△ 1,200.5", "1,200.00-", "12%", "-3.5%", ".5", "+5",
        "1.2E+05", "0", "-", "원", "()", "1,2", "12,34", "▲500", "1234567890123456", "010-1234-5678", "1E5", "A-1", "(-5)", "₩₩5", "1200-원", "3개", "0,123", "1.5.2",
    ];
    let dates = [
        "2026-01-05", "2026/1/5", "2026.1.5", "2026.01.05.", "2026. 1. 5.", "2026년 1월 5일", "2026년1월5일(월)", "26/1/5", "26.01.05 (월)", "98.3.1", "20260105", "99991231",
        "2026-01-05 월요일", "2026-01-05 00:00:00.000", "1월 5일", "2026-01", "2026.13.1", "2026-02-30", "1/5", "01/05/2026", "2026-01-05 25:00", "2026-01-05T09:30:00Z", "010-1234-5678",
        "12345678", "단종 예정", "오전 9:30 - 10:00",
    ];
    // 시각까지 있는 것: (글자, 날짜 값)
    let times = [
        ("2026. 1. 5. (월요일) 오후 2:30", 46027.0 + 870.0 / 1440.0), ("2026-01-05 09:30", 46027.0 + 570.0 / 1440.0), ("2026-01-05T09:30:15.120", 46027.0 + 34215.0 / 86400.0),
        ("2026.1.5 오전 12:05", 46027.0 + 5.0 / 1440.0), ("9:30", 570.0 / 1440.0), ("오후 12:00", 0.5),
    ];
    let leak = |s: String| -> &'static str { Box::leak(s.into_boxed_str()) };
    let left = numbers.iter().map(|t| [T(t), loose::number(t).map_or(T(t), N)]).chain([[T("007"), N(7.0)]]);
    let day = |t: &'static str| [T(t), loose::date(t).map_or(T(t), |d| D(leak(d.to_string())))];
    let mut right = dates.into_iter().map(day).chain(times.map(|(t, v)| [T(t), N(v)])).chain([[N(20260105.0), D("2026-01-05")], [D("2026-01-05"), D("2026-01-05")], [N(1200.0), N(1200.0)]]);
    let mut rows = vec![vec![T("숫자"), T("바뀔 값"), T("확인"), T("날짜"), T("바뀔 날짜"), T("확인")]];
    rows.extend(left.map(|[a, b]| {
        let [d, e] = right.next().unwrap_or([E, E]);
        vec![a, b, E, d, e]
    }));
    assert!(right.next().is_none(), "날짜가 숫자보다 많다");
    let t = Target::cur;
    let to = |range: &str, op| Action::TextTransform { target: t(range), op };
    let check = |range: &str, f: &str| Action::formula(t(range), f);
    let steps = vec![
        check("H1", "=\"1,\"&\"200\""),
        to("A2:A", TextOp::ToNumber),
        to("D2:D", TextOp::ToDate),
        to("H1", TextOp::ToNumber),
        check("C2:C", "=IF(A2=B2,\"\",\"다름\")"),
        check("F2:F", "=IF(D2=E2,\"\",\"다름\")"),
    ];
    (steps.into_iter().map(Step::from).collect(), vec![SampleSheet { name: "글자", rows }])
}

/// 계산을 이어 넣은 매크로와, 결과가 적힐 칸마다 손으로 구한 답: `자료/2,11` → `N:37500`
fn recipes(sheet: &'static str) -> (Vec<Step>, Vec<SampleSheet>, serde_json::Value) {
    use Cell::*;
    let today = chrono::Local::now().date_naive();
    let day = |s: &str| s.parse::<chrono::NaiveDate>().unwrap();
    let until = |s: &str| N((day(s) - today).num_days() as f64);
    let years = |s: &str| N(today.years_since(day(s)).unwrap() as f64);
    let months = |s: &str| {
        let d = day(s);
        let n = (today.year() - d.year()) * 12 + today.month() as i32 - d.month() as i32;
        n - i32::from(today.day() < d.day())
    };
    let leak = |s: String| -> &'static str { Box::leak(s.into_boxed_str()) };
    // (계산, 고른 것, 열마다 위에서부터의 답)
    type Case = (&'static str, &'static [(usize, &'static str)], Vec<Vec<Cell>>);
    let (rows, top, cases): (Vec<Vec<Cell>>, usize, Vec<Case>) = match sheet {
        "자료" => {
            let hired = ["2018-03-02", "2020-11-16", "2024-02-29", "2026-01-05", "2016-07-01"];
            // 다섯 사람의 답 사이에 빈 줄이 있고 끝에 합계 줄이 있다.
            let people = |v: [Cell; 5]| -> Vec<Cell> {
                let mut v = v.to_vec();
                v.insert(3, E);
                v.push(E);
                v
            };
            let some = |v: [&'static str; 5]| people(v.map(|t| if t.is_empty() { E } else { T(t) }));
            let nums = |v: [f64; 5]| people(v.map(N));
            let days = |v: [&'static str; 5]| people(v.map(D));
            let work = |f: &dyn Fn(i32) -> Cell| people(hired.map(|d| f(months(d))));
            let list = vec![
                ("r_number", [].as_slice(), vec![nums([1.0, 2.0, 3.0, 4.0, 5.0])]),
                ("r_times", &[], vec![nums([37500.0, 16650.0, 99995.0, 8400.0, 3000.0])]),
                ("r_sum", &[(0, "H, I")], vec![nums([1660.0, 1350.0, 860.0, 955.0, 1890.0])]),
                ("r_sum", &[(0, "F, H, J")], vec![nums([955.0, 723.0, 921.0, 512.5, 1077.0])]),
                ("r_minus", &[(0, "H"), (1, "I")], vec![nums([60.0, -70.0, 860.0, -45.0, 90.0])]),
                ("r_ratio", &[(0, "H"), (1, "I")], vec![people([N(1.075), N(640.0 / 710.0), E, N(0.91), N(1.1)])]),
                ("r_growth", &[(0, "I"), (1, "H")], vec![people([N(0.075), N(-70.0 / 710.0), E, N(-0.09), N(0.1)])]),
                ("r_tax", &[(0, "G")], vec![nums([1250.0, 333.0, 9999.0, 70.0, 150.0]), nums([13750.0, 3663.0, 109994.0, 770.0, 1650.0])]),
                ("r_if", &[], vec![some(["합격", "합격", "합격", "불합격", "합격"])]),
                ("r_if", &[(0, "H"), (1, "초과"), (2, "860"), (3, "\"{A}\" 등급"), (4, "")], vec![some(["", "", "", "", "\"{A}\" 등급"])]),
                ("r_if", &[(0, "H"), (1, "이하"), (2, "640원"), (3, "낮음"), (4, "보통")], vec![some(["보통", "낮음", "보통", "낮음", "보통"])]),
                ("r_if", &[(0, "H"), (1, "미만"), (2, "640"), (3, "낮음"), (4, "보통")], vec![some(["보통", "보통", "보통", "낮음", "보통"])]),
                ("r_if", &[(0, "A"), (1, "같음"), (2, "김하늘"), (3, "본인"), (4, "")], vec![some(["본인", "", "", "", "본인"])]),
                ("r_if", &[(0, "A"), (1, "같지 않음"), (2, "김하늘"), (3, "남"), (4, "")], vec![some(["", "남", "남", "남", ""])]),
                ("r_if", &[(0, "E"), (1, "포함"), (2, "구/"), (3, "동 있음"), (4, "")], vec![some(["동 있음", "", "동 있음", "", ""])]),
                ("r_if", &[(0, "D"), (1, "포함"), (2, "-02-"), (3, "2월"), (4, "")], vec![some(["", "", "2월", "", ""])]),
                ("r_if", &[(0, "D"), (1, "이상"), (2, "2020.11.16"), (3, "신규"), (4, "기존")], vec![some(["기존", "신규", "신규", "신규", "기존"])]),
                ("r_grade", &[], vec![some(["A", "C", "D", "F", "B"])]),
                ("r_grade", &[(1, "60, 80"), (2, "하, 중, 상")], vec![some(["상", "중", "중", "하", "상"])]),
                ("r_rank", &[(0, "H")], vec![nums([2.0, 4.0, 2.0, 5.0, 1.0])]),
                ("r_rank", &[(0, "H"), (1, "가장 작은 값")], vec![nums([3.0, 2.0, 3.0, 1.0, 5.0])]),
                ("r_running", &[(0, "H")], vec![nums([860.0, 1500.0, 2360.0, 2815.0, 3805.0])]),
                ("r_round", &[(0, "G")], vec![nums([12500.0, 3330.0, 99990.0, 700.0, 1500.0])]),
                ("r_round", &[(0, "G"), (1, "반올림"), (2, "100원")], vec![nums([12500.0, 3300.0, 100000.0, 700.0, 1500.0])]),
                ("r_round", &[(0, "G"), (1, "올림"), (2, "1000원")], vec![nums([13000.0, 4000.0, 100000.0, 1000.0, 2000.0])]),
                ("r_round", &[(0, "J"), (1, "반올림"), (2, "1원")], vec![nums([92.0, 78.0, 60.0, 46.0, 85.0])]),
                ("r_split", &[], vec![some(["서울", "부산", "대전", "서울", "광주"]), some(["강남구", "해운대구", "유성구", "", "북구"]), some(["역삼동", "", "봉명동", "", ""])]),
                ("r_split", &[(0, "D"), (1, "-")], vec![some(["2018", "2020", "2024", "2026", "2016"]), some(["03", "11", "02", "01", "07"]), some(["02", "16", "29", "05", "01"])]),
                ("r_join", &[(0, "A"), (1, "D"), (2, " / ")], vec![some(["김하늘 / 2018-03-02", "이바다 / 2020-11-16", "박산 / 2024-02-29", "남궁들판 / 2026-01-05", "김하늘 / 2016-07-01"])]),
                ("r_cut", &[(0, "C")], vec![some(["010-", "02-3", "0109", "031-", "010-"])]),
                ("r_cut", &[(0, "C"), (1, "뒤에서")], vec![some(["5678", "6789", "5432", "3333", "6666"])]),
                ("r_hyphen", &[], vec![some(["010-1234-5678", "02-345-6789", "010-9876-5432", "031-222-3333", "010-5555-6666"])]),
                ("r_hyphen", &[(0, "B")], vec![some(["900101-1234567", "851205-2345678", "010203-3456789", "000229-4567890", "950715-2345678"])]),
                ("r_mask", &[], vec![some(["900101-1******", "8512052******", "010203-3******", "000229-4******", "950715-2******"])]),
                ("r_mask", &[(0, "C")], vec![some(["010-****-5678", "02-****-6789", "010****5432", "031-****-3333", "010-****-6666"])]),
                ("r_mask", &[(0, "A")], vec![some(["김*늘", "이*다", "박*", "남**판", "김*늘"])]),
                ("r_resident", &[], vec![people(["1990-01-01", "1985-12-05", "2001-02-03", "2000-02-29", "1995-07-15"].map(years))]),
                ("r_resident", &[(1, "생년월일")], vec![days(["1990-01-01", "1985-12-05", "2001-02-03", "2000-02-29", "1995-07-15"])]),
                ("r_resident", &[(1, "성별")], vec![some(["남", "여", "남", "여", "여"])]),
                ("r_repeat", &[(0, "A")], vec![some(["중복", "", "", "", "중복"])]),
                ("r_day_part", &[], vec![some(["2018-03", "2020-11", "2024-02", "2026-01", "2016-07"])]),
                ("r_day_part", &[(1, "연도")], vec![nums([2018.0, 2020.0, 2024.0, 2026.0, 2016.0])]),
                ("r_day_part", &[(1, "월")], vec![nums([3.0, 11.0, 2.0, 1.0, 7.0])]),
                ("r_day_part", &[(1, "일")], vec![nums([2.0, 16.0, 29.0, 5.0, 1.0])]),
                ("r_day_part", &[(1, "분기")], vec![some(["1분기", "4분기", "1분기", "1분기", "3분기"])]),
                ("r_day_part", &[(1, "요일")], vec![some(["금", "월", "목", "월", "금"])]),
                ("r_age", &[], vec![work(&|m| N((m / 12) as f64))]),
                ("r_age", &[(1, "년과 개월")], vec![work(&|m| T(leak(format!("{}년 {}개월", m / 12, m % 12))))]),
                ("r_age", &[(1, "개월")], vec![work(&|m| N(m as f64))]),
                ("r_age", &[(1, "일")], vec![people(hired.map(|d| N((today - day(d)).num_days() as f64)))]),
                ("r_left", &[], vec![people(hired.map(until))]),
                ("r_later", &[], vec![days(["2018-04-01", "2020-12-16", "2024-03-30", "2026-02-04", "2016-07-31"])]),
                ("r_later", &[(1, "13"), (2, "개월")], vec![days(["2019-04-02", "2021-12-16", "2025-03-29", "2027-02-05", "2017-08-01"])]),
                ("r_later", &[(1, "1"), (2, "년")], vec![days(["2019-03-02", "2021-11-16", "2025-02-28", "2027-01-05", "2017-07-01"])]),
            ];
            let all = exmacro::recipes::all_recipes();
            ((all[0].sample)().remove(0).rows, 1, list)
        }
        "주문" => {
            let all = exmacro::recipes::all_recipes();
            let t = all.iter().find(|t| t.id == "r_between").expect("r_between");
            let list = vec![
                ("r_between", [].as_slice(), vec![vec![N(6.0), N(394.0), E]]),
                ("r_between", &[(2, "개월")], vec![vec![N(0.0), N(12.0), E]]),
                ("r_between", &[(2, "년")], vec![vec![N(0.0), N(1.0), E]]),
                ("r_between", &[(2, "근무일(토·일 제외)")], vec![vec![N(5.0), N(282.0), E]]),
            ];
            ((t.sample)().remove(0).rows, 1, list)
        }
        // 금액이 커도 ####로 보이지 않아야 한다.
        "큰 수" => {
            let rows = vec![vec![T("수량"), T("단가"), T("계약일")], vec![N(1200.0), N(1250000.0), D("2026-01-05")], vec![N(3.0), N(99999999.0), D("2026-12-31")]];
            let list = vec![
                ("r_times", [].as_slice(), vec![vec![N(1.5e9), N(299999997.0)]]),
                ("r_tax", &[(0, "D")], vec![vec![N(1.5e8), N(29999999.0)], vec![N(1.65e9), N(329999996.0)]]),
                ("r_running", &[(0, "D")], vec![vec![N(1.5e9), N(1799999997.0)]]),
                ("r_later", &[], vec![vec![D("2026-02-04"), D("2027-01-30")]]),
            ];
            (rows, 1, list)
        }
        // 제목이 4행에 있고, 위에 숫자가 있고, 소계가 있고, 숫자와 날짜가 글자로 저장되어 있다.
        _ => {
            let row = |v: [Cell; 9]| [vec![E], v.to_vec()].concat();
            let rows = vec![
                row([T("2026년 2분기"), E, E, N(99999.0), D("2030-01-01"), E, E, E, E]),
                vec![],
                vec![],
                row([T("품목"), T("규격"), T("카드번호"), T("금액"), T("납기"), T("이메일"), T("위치"), T("연락처"), T("주민번호")]),
                row([T("볼트"), T("10*20"), T("1234567890123456"), N(1500.0), T("2026.12.30"), T("hong@naver.com"), T("서울(강남)"), N(1012345678.0), N(102033456789.0)]),
                row([T("너트"), T("100*20"), T("1234567890123457"), T("2,000"), T("2026.12.24"), T("a@b.kr"), T("부산"), T("0212345678"), T("900101-1")]),
                row([T("철물 소계"), E, E, N(3500.0), E, E, E, E, E]),
                row([T("판재"), T("5*5"), T("1234567890123456"), N(700.0), T("2026.12.1"), T("없음"), T("대구 (수성)"), T("1588-1234"), T("모름")]),
                row([T("합판"), T("5*50"), T("1234-5678-9012-3456"), T("1,200원"), T("2026년 12월 25일"), E, E, T("0505 1234 5678"), E]),
                row([T("목재소계"), E, E, N(1900.0), E, E, E, E, E]),
                row([T("합계"), E, E, N(5400.0), E, E, E, T("내선 123"), E]),
            ];
            let some = |v: [&'static str; 4]| -> Vec<Cell> {
                let [a, b, c, d] = v.map(|t| if t.is_empty() { E } else { T(t) });
                vec![a, b, E, c, d, E, E]
            };
            let nums = |[a, b, c, d]: [f64; 4]| vec![N(a), N(b), E, N(c), N(d), E, E];
            let list = vec![
                ("r_number", [].as_slice(), vec![nums([1.0, 2.0, 3.0, 4.0])]),
                ("r_running", &[(0, "E")], vec![nums([1500.0, 3500.0, 4200.0, 5400.0])]),
                ("r_rank", &[(0, "E")], vec![nums([2.0, 1.0, 4.0, 3.0])]),
                ("r_rank", &[(0, "E"), (1, "가장 작은 값")], vec![nums([3.0, 4.0, 1.0, 2.0])]),
                ("r_repeat", &[(0, "C")], vec![some(["", "", "", ""])]),
                ("r_repeat", &[(0, "D")], vec![some(["중복", "", "중복", ""])]),
                ("r_if", &[(0, "F"), (1, "이하"), (2, "2026-12-24"), (3, "지남"), (4, "남음")], vec![some(["남음", "지남", "지남", "남음"])]),
                ("r_if", &[(0, "C"), (1, "포함"), (2, "0*2"), (3, "예"), (4, "")], vec![some(["예", "예", "", ""])]),
                ("r_left", &[], vec![vec![until("2026-12-30"), until("2026-12-24"), E, until("2026-12-01"), until("2026-12-25"), E, E]]),
                ("r_split", &[(0, "H"), (1, "(")], vec![some(["서울", "부산", "대구", ""]), some(["강남", "", "수성", ""])]),
                ("r_mask", &[(0, "G")], vec![some(["ho***@naver.com", "a***@b.kr", "없음***", ""])]),
                ("r_mask", &[(0, "D")], vec![some(["1234********3456", "1234********3457", "1234********3456", "1234***********3456"])]),
                ("r_hyphen", &[], vec![some(["010-1234-5678", "02-1234-5678", "1588-1234", "0505-1234-5678"])]),
                ("r_resident", &[(1, "생년월일")], vec![vec![D("2001-02-03"), D("1990-01-01"), E, E, E, E, E]]),
                ("r_resident", &[(1, "성별")], vec![some(["남", "남", "", ""])]),
                ("r_join", &[(0, "B"), (1, "H"), (2, "")], vec![some(["볼트서울(강남)", "너트부산", "판재대구 (수성)", "합판"])]),
            ];
            (rows, 4, list)
        }
    };
    let sheets = vec![SampleSheet { name: sheet, rows }];
    let (mut steps, mut want) = (vec![], serde_json::Map::new());
    for (id, set, answers) in cases {
        let t = exmacro::recipes::all_recipes().into_iter().find(|t| t.id == id).expect("계산");
        let (now, shown) = after_steps(sample_sheets(&sheets), Some(0), &steps);
        let mut f = t.fit(now, shown);
        assert_eq!(f.head(0), top, "{id}");
        for (i, v) in set {
            let ok = f.accept(*i, v).unwrap_or_else(|| panic!("{id}: {v}"));
            f.set(*i, if f.fields()[*i].is_typed() { v.to_string() } else { ok });
        }
        assert!(f.missing().is_empty(), "{id}: {:?}", f.missing());
        let m = t.fitted(&f);
        assert!(f.overwrites(&m.steps).is_empty(), "{id}");
        let of = |s: &Step| if let Action::SetFormula { target, .. } = &s.action { parse_range(&target.range) } else { None };
        let cols: Vec<u32> = m.steps.iter().filter_map(of).flat_map(|r| r.col1..=r.col2.unwrap_or(r.col1)).collect();
        assert_eq!(cols.len(), answers.len(), "{id}");
        for (c, list) in cols.iter().zip(&answers) {
            for (k, v) in list.iter().enumerate() {
                let v = match v {
                    N(n) => format!("N:{}", (n * 1e6).round() / 1e6),
                    T(t) => format!("S:{t}"),
                    D(d) => format!("D:{d}"),
                    _ => "S:".into(),
                };
                want.insert(format!("{sheet}/{},{c}", top + 1 + k), json!({ "id": format!("{id} {set:?}"), "v": v }));
            }
        }
        steps.extend(m.steps);
    }
    (steps, sheets, want.into())
}

/// 수식으로 새 열 만들기. 표는 꾸며져 있고 그 옆은 모두 텍스트 형식이다. 뒤의 값은 손으로 구한 답이다.
fn columns() -> (Vec<Step>, Vec<SampleSheet>, serde_json::Value) {
    use Cell::*;
    let t = Target::cur;
    let look = |range: &str, format: Format| Action::Format { target: t(range), format };
    let fill = |c| Format { fill: Some(c), ..Default::default() };
    let shown = |f: &str| Format { number_format: f.into(), ..Default::default() };
    let column = |range: &str, title: &str, f: &str, shown: &str| Action::SetFormula {
        target: t(range),
        formula: f.into(),
        title: title.into(),
        number_format: shown.into(),
    };
    let steps = vec![
        look("A2:C2", Format { bold: Some(true), border: true, ..fill([31, 78, 121]) }),
        look("A3:C", Format { border: true, ..fill([221, 235, 247]) }),
        look("A4:C4", fill([255, 255, 0])),
        look("A3:A", shown("@")),
        look("C3:C", shown("yyyy-mm-dd")),
        look("D1:K9", shown("@")),
        // 왼쪽 열의 색 막대는 새 열로 번지지 않아야 한다.
        Action::Highlight { target: t("C3:C"), column: String::new(), op: CmpOp::Gt, value: "2026-02-01".into(), rest: More::default(), fill: [1, 2, 3] },
        column("D3:D", "코드 사본", "=A3", ""),
        column("E3:E", "두 배", "=B3*2", "#,##0"),
        column("F3:F", "다음 날", "=C3+1", "yyyy-mm-dd"),
        // 이미 있는 제목은 고치되 모양은 그대로 둔다.
        look("E2:E3", fill([255, 0, 0])),
        column("E3:E", "세 배", "=B3*3", ""),
        // 두 번 실행해도 수식이 글자로 남지 않는다.
        column("D3:D", "", "=A3", ""),
        // 날짜처럼 보이는 제목은 글자로 남고, 변수도 쓸 수 있다.
        Action::SetVar { name: "달".into(), value: Value::text("2026-07") },
        column("G3:G", "{달}", "=E3-B3", "0.0"),
        look("I4:I5", shown("0.00")),
        column("H3:I", "", "=$B3+1", ""),
        column("K1", "", "=\"끝\"&A3", ""),
    ];
    let row = |a, b, c| vec![T(a), N(b), D(c)];
    let rows = vec![
        vec![T("표 이름")],
        vec![T("코드"), T("수량"), T("날짜")],
        row("007", 1500.0, "2026-01-31"),
        row("008", 2.0, "2026-02-28"),
        row("009", 0.5, "2026-12-31"),
    ];
    let want = [
        ("2,4", "S:코드 사본"), ("3,4", "S:007"), ("5,4", "S:009"), ("2,5", "S:세 배"), ("3,5", "N:4500"), ("5,5", "N:1.5"),
        ("2,6", "S:다음 날"), ("3,6", "D:2026-02-01"), ("5,6", "D:2027-01-01"), ("2,7", "S:2026-07"), ("3,7", "N:3000"), ("5,7", "N:1"),
        ("3,8", "N:1501"), ("4,9", "N:3"), ("1,11", "S:끝007"),
    ];
    let want = want.map(|(at, v)| (format!("자료/{at}"), json!({ "id": "새 열", "v": v }))).into_iter().collect::<serde_json::Map<_, _>>();
    (steps.into_iter().map(Step::from).collect(), vec![SampleSheet { name: "자료", rows }], want.into())
}

/// 칸에 직접 적었을 때와 같은 값이 나와야 하는 수식: 배열로 셈하는 것, 여러 칸으로 넘치는 것, 배열 상수, 따옴표가 필요한 시트 이름
fn formulas() -> (Vec<Step>, Vec<SampleSheet>, serde_json::Value) {
    use Cell::*;
    let put = |range: &str, f: &str| Step::from(Action::formula(Target::cur(range), f));
    let mut steps = vec![Action::SetVar { name: "대상".into(), value: Value::text("1월") }.into()];
    let one = [
        ("=SUM(IF(A2:A7=\"서울\",B2:B7))", "15"),
        ("=SUM((A2:A7=\"부산시\")*B2:B7)", "12"),
        ("=MAX(LEN(A2:A7))", "3"),
        ("=TEXTJOIN(\",\",TRUE,IF(B2:B7>4,A2:A7,\"\"))", "서울,서울,부산시"),
        ("=VLOOKUP(65,{0,\"F\";60,\"D\";70,\"C\"},2)", "D"),
        ("=SUM(1월!B2:B7)", "28"),
        ("=SUM({대상}!B2:B7)", "28"),
        ("=SUM(SUMIF(A2:A7,{\"서울\",\"대전\"},B2:B7))", "16"),
        ("=SUMPRODUCT((A2:A7=\"서울\")*B2:B7)", "15"),
        ("=SUM(B2:B7)-MAX(B2:B7)", "19"),
        ("=SUM(1/COUNTIF(A2:A7,A2:A7))", "3"),
        ("=SUM(VLOOKUP(A2:A7,A2:C7,2,FALSE))", "22"),
    ];
    steps.extend(one.iter().enumerate().map(|(i, (f, _))| put(&format!("E{}", i + 1), f)));
    steps.extend([
        put("F2:F", "=SUM(IF($A$2:$A=A2,$B$2:$B))"),
        put("G2:G", "=B2:B7*C2:C7"),
        put("H2:H", "=B:B*C:C"),
        put("I2", "=UNIQUE(A2:A7)"),
        put("J2", "=FILTER(A2:B7,B2:B7>4)"),
        put("L2", "=B2:B7*2"),
        // 옆으로 넘치는 수식은 행마다 넘친다.
        put("O2:O", "=B2:C2*2"),
        Action::ForEachRow {
            sheet: SheetRef::Current,
            start_row: 2,
            key_column: "A".into(),
            bottom_up: false,
            body: vec![put("M{행}", "=MAX(IF($A$2:$A$7=A{행},$B$2:$B$7))"), put("R{행}", "=SUM(IF(B{행}:C{행}>5,B{행}:C{행}))")],
        }
        .into(),
    ]);
    let rows = [("서울", 5.0, 10.0), ("부산시", 3.0, 20.0), ("서울", 8.0, 30.0), ("대전", 1.0, 40.0), ("부산시", 9.0, 50.0), ("서울", 2.0, 60.0)];
    let rows = std::iter::once(vec![T("지점"), T("수량"), T("단가")]).chain(rows.iter().map(|(a, b, c)| vec![T(a), N(*b), N(*c)])).collect();
    let filled = [
        "15|50|50|서울|서울|5|10|8|-|10|20|-|10",
        "12|60|60|부산시|서울|8|6|9|-|6|40|-|20",
        "15|240|240|대전|부산시|9|16|8|-|16|60|-|38",
        "1|40|40|-|-|-|2|1|-|2|80|-|40",
        "12|450|450|-|-|-|18|9|-|18|100|-|59",
        "15|120|120|-|-|-|4|8|-|4|120|-|60",
    ];
    let want = answers(&[("1월", 1, 5, &one.map(|(_, v)| v)), ("1월", 2, 6, &filled)]);
    (steps, vec![SampleSheet { name: "1월", rows }], want)
}

/// 답을 `시트/행,열`마다 적는다. 여러 줄은 첫 칸부터 오른쪽으로 적고, `-`는 비어 있어야 하는 칸이다.
fn answers(list: &[(&str, u32, u32, &[&str])]) -> serde_json::Value {
    let mut want = serde_json::Map::new();
    for (sheet, r, c, rows) in list {
        for (i, line) in rows.iter().enumerate() {
            for (j, v) in line.split('|').map(str::trim).enumerate() {
                let v = match v {
                    "-" => "S:".into(),
                    v if v.starts_with('\'') => format!("S:{}", &v[1..]),
                    v if v.parse::<f64>().is_ok() => format!("N:{v}"),
                    v if v.parse::<chrono::NaiveDate>().is_ok() => format!("D:{v}"),
                    v => format!("S:{v}"),
                };
                want.insert(format!("{sheet}/{},{}", r + i as u32, c + j as u32), json!({ "id": "합계 줄", "v": v }));
            }
        }
    }
    want.into()
}

/// 여러 조건, 여러 기준, 여러 열로 묶기, 교차표와 0.5.0에서 더한 블록들. 둘째 매크로는 첫 매크로가 부른다. 뒤의 값은 손으로 구한 답이다.
fn combined() -> (Vec<Macro>, Vec<SampleSheet>, serde_json::Value) {
    use Cell::*;
    let on = Target::on;
    let rule = |c: &str, op, v: &str| Rule { column: c.into(), op, value: v.into() };
    let more = |any, more: Vec<Rule>| More { more, any };
    let pick = |dest: &str, column: &str, op, value: &str, rest| Action::MatchRows {
        source: on("주문", "*"),
        column: column.into(),
        op,
        value: value.into(),
        rest,
        what: RowsDo::Copy,
        dest: dest.into(),
        append: false,
        count: String::new(),
    };
    let group = |dest: &str, key: &str, value: &str, func, across: &str, with_count| Action::GroupSummary {
        source: on("주문", "*"),
        key: key.into(),
        value: value.into(),
        func,
        header: true,
        dest: on(dest, "A1"),
        months: String::new(),
        year: String::new(),
        across: across.into(),
        with_count,
    };
    let look = |sheet: &str, key: &str, source: Target, columns: &str, dest: &str, missing: &str, keep, count: &str| Action::Lookup {
        target: on(sheet, "*"),
        key: key.into(),
        source,
        source_key: "A".into(),
        columns: columns.into(),
        dest: dest.into(),
        missing: missing.into(),
        keep,
        count: count.into(),
    };
    let split = |range: &str, by: &str, dest: &str, titles: &str| Action::SplitText { target: on("글자", range), by: by.into(), dest: dest.into(), titles: titles.into() };
    let cell = |c: &str, op, v: &str| Condition { left: Value::RowCell(c.into()), op, right: Value::text(v) };
    let mark = |any: bool, col: &str| Action::If {
        cond: cell("D", CmpOp::Eq, "완료"),
        rest: More { more: vec![cell("C", CmpOp::Eq, "이")], any },
        then: vec![Action::SetValue { target: Target::cur(&format!("{col}{{행}}")), value: Value::text("예") }.into()],
        otherwise: vec![],
    };
    let copy = |name: &str| Action::CopySheet { from: SheetRef::named("주문"), name: name.into() };
    let filter = |column: &str, op, value: &str, rest| Action::Filter { target: Target::cur("*"), column: column.into(), op, value: value.into(), rest };
    let note = |at: &str, v: Value| Action::SetValue { target: on("기록", at), value: v };
    let go = |name: &str| Action::ActivateSheet { sheet: SheetRef::named(name) };
    let steps = vec![
        pick("둘 다", "D", CmpOp::Eq, "완료", more(false, vec![rule("E", CmpOp::Ge, "100")])),
        pick("하나", "B", CmpOp::Eq, "부산", more(true, vec![rule("E", CmpOp::Ge, "400")])),
        pick("셋", "B", CmpOp::Eq, "대구", more(true, vec![rule("C", CmpOp::Empty, ""), rule("D", CmpOp::Eq, "대기")])),
        group("집계", "B, C", "E, A", AggFunc::Sum, "", true),
        group("평균", "B", "E, A", AggFunc::Average, "", false),
        // 같은 자리에 더 좁은 표를 다시 만들면 앞의 것이 남지 않아야 한다.
        group("교차", "C", "E", AggFunc::Sum, "A", false),
        group("교차", "B", "E", AggFunc::Sum, "D", false),
        group("건수", "B", "E", AggFunc::Count, "H", false),
        group("최대", "D, B", "E", AggFunc::Max, "C", false),
        copy("정렬"),
        go("정렬"),
        Action::Sort { target: Target::cur("*"), column: "B".into(), ascending: true, then: vec![SortKey { column: "E".into(), ascending: false }], header: true },
        copy("거름"),
        go("거름"),
        filter("D", CmpOp::Eq, "완료", more(false, vec![rule("E", CmpOp::Ge, "100"), rule("E", CmpOp::Lt, "500")])),
        copy("거름2"),
        go("거름2"),
        filter("B", CmpOp::Eq, "서울", more(true, vec![rule("B", CmpOp::StartsWith, "대")])),
        copy("강조"),
        go("강조"),
        Action::Highlight { target: Target::cur("A2:C"), column: "D".into(), op: CmpOp::Eq, value: "완료".into(), rest: more(false, vec![rule("E", CmpOp::Ge, "300")]), fill: [255, 0, 0] },
        Action::Highlight { target: Target::cur("F2:F"), column: String::new(), op: CmpOp::Lt, value: "2026-02-01".into(), rest: more(true, vec![rule("F", CmpOp::Ge, "2026-03-03")]), fill: [0, 255, 0] },
        copy("만약"),
        go("만약"),
        Action::ForEachRow { sheet: SheetRef::Current, start_row: 2, key_column: "A".into(), bottom_up: false, body: vec![mark(false, "J").into(), mark(true, "K").into()] },
        copy("찾기"),
        look("찾기", "B", on("지점표", "*"), "B, C", "I", "없음", false, "빠짐"),
        note("A1", Value::var("빠짐")),
        look("키", "A", on("키 표", "*"), "B", "B", "", true, "빠짐"),
        note("A2", Value::var("빠짐")),
        look("키", "A", on("키 표", "*"), "B", "D", "", false, ""),
        split("A2:A", " ", "D", "시도, 시군구, 나머지"),
        split("B2:B", "-", "G", ""),
        split("C2:C", "\\n", "J", "앞, 뒤"),
        Action::Dropdown { target: on("주문", "D2:D"), items: "대기, 진행, 완료".into(), source: Target::cur(""), strict: true },
        Action::Dropdown { target: on("찾기", "B2:B"), items: String::new(), source: on("지점표", "A2:A"), strict: false },
        Action::Freeze { sheet: SheetRef::named("주문"), rows: 1, cols: 2 },
        Action::Freeze { sheet: SheetRef::named("집계"), rows: 3, cols: 0 },
        Action::Freeze { sheet: SheetRef::named("집계"), rows: 0, cols: 0 },
        Action::Hide { sheet: SheetRef::named("지점표"), what: HideWhat::Col, at: "c:D".into(), hide: true },
        Action::Hide { sheet: SheetRef::named("지점표"), what: HideWhat::Col, at: "D".into(), hide: false },
        Action::Hide { sheet: SheetRef::named("글자"), what: HideWhat::Row, at: "3:4".into(), hide: true },
        Action::Hide { sheet: SheetRef::named("키 표"), what: HideWhat::Sheet, at: String::new(), hide: true },
        Action::PrintSetup { sheet: SheetRef::named("주문"), landscape: true, fit_width: true, title_rows: "1:1".into(), page_numbers: true },
        Action::RunMacro { name: "둘째 매크로".into() },
        Action::SetValue { target: Target::cur("A2"), value: Value::text("이어서") },
    ];
    let inner = vec![
        Action::ActivateSheet { sheet: SheetRef::named("기록 2") },
        Action::SetValue { target: Target::cur("A1"), value: Value::text("불렸다") },
        Action::Stop,
        Action::SetValue { target: Target::cur("A1"), value: Value::text("멈추지 않았다") },
    ];
    let order = |n: f64, b, c, d, e: f64, f, h: f64| {
        let some = |t: &'static str| if t.is_empty() { E } else { T(t) };
        vec![N(n), T(b), some(c), T(d), N(e), D(f), T("글"), if h == 0.0 { E } else { N(h) }]
    };
    let sheets = vec![
        SampleSheet {
            name: "주문",
            rows: vec![
                vec![T("번호"), T("지점"), T("담당"), T("상태"), T("금액"), T("날짜"), T("메모"), T("등급")],
                order(1.0, "서울", "김", "완료", 100.0, "2026-01-05", 10.0),
                order(2.0, "부산", "이", "대기", 200.0, "2026-02-06", 2.0),
                order(3.0, "서울", "이", "완료", 300.0, "2026-02-07", 10.0),
                order(4.0, "대구", "김", "완료", 50.0, "2026-03-01", 0.0),
                order(5.0, "서울", "김", "대기", 400.0, "2026-03-02", 2.0),
                order(6.0, "부산", "이", "완료", 500.0, "2026-03-03", 2.0),
                order(7.0, "서울", "", "완료", 70.0, "2026-03-04", 10.0),
                vec![T("합계"), E, E, E, N(1620.0)],
            ],
        },
        SampleSheet {
            name: "지점표",
            rows: vec![
                vec![T("지점"), T("지역"), T("개점일"), T("층")],
                vec![T("서울"), T("수도권"), D("2020-01-02"), N(1.0)],
                vec![T("부산"), T("영남"), D("2021-03-04"), N(2.0)],
                vec![T("부산"), T("틀림"), D("1999-01-01"), N(3.0)],
            ],
        },
        SampleSheet {
            name: "키",
            rows: vec![
                vec![T("찾을 값"), T("있던 제목")],
                vec![N(1200.0), T("옛값")],
                vec![T(" 1200 "), T("옛값")],
                vec![T("ABC"), T("옛값")],
                vec![T("00123"), T("옛값")],
                vec![T("없는 값"), T("옛값")],
                vec![E, T("옛값")],
                vec![D("2026-01-05"), T("옛값")],
            ],
        },
        SampleSheet {
            name: "키 표",
            rows: vec![
                vec![T("코드"), T("이름")],
                vec![T("1200"), T("가")],
                vec![T("Abc"), T("나")],
                vec![N(123.0), T("다")],
                vec![T("00123"), T("007")],
                vec![T("2026-01-05"), N(5.0)],
                vec![E, T("빈칸의 것")],
            ],
        },
        SampleSheet {
            name: "글자",
            rows: vec![
                vec![T("주소"), T("전화"), T("두 줄")],
                vec![T("서울  중구 세종대로 110"), T("010-1234-5678"), T("가\n나")],
                vec![T("부산 해운대구"), T("A-7"), T("다")],
                vec![E, T("1.5-=1+1"), E],
                vec![T("세종"), T("끝"), T("라\n마\n바")],
            ],
        },
        SampleSheet { name: "기록", rows: vec![] },
        SampleSheet { name: "기록 2", rows: vec![] },
    ];
    let ids = |sheet, c, l: &'static [&'static str]| (sheet, 2, c, l);
    let want = answers(&[
        ids("둘 다", 1, &["1", "3", "6", "-"]),
        ids("하나", 1, &["2", "5", "6", "-"]),
        ids("셋", 1, &["2", "4", "5", "7", "-"]),
        (
            "집계",
            1,
            1,
            &["지점|담당|금액 합계|번호 합계|건수", "서울|김|500|6|2", "부산|이|700|8|2", "서울|이|300|3|1", "대구|김|50|4|1", "서울|(빈칸)|70|7|1", "-|-|-|-|-"],
        ),
        ("평균", 1, 1, &["지점|금액 평균|번호 평균|-", "서울|217.5|4", "부산|350|4", "대구|50|4", "-|-|-"]),
        (
            "교차",
            1,
            1,
            &["지점|대기|완료|합계|-|-|-|-|-", "서울|400|470|870|-|-|-|-|-", "부산|200|500|700|-|-|-|-|-", "대구|-|50|50|-|-|-|-|-", "합계|600|1020|1620|-|-|-|-|-", "-|-|-|-|-|-"],
        ),
        ("건수", 1, 1, &["지점|(빈칸)|'2|'10|합계", "서울|-|1|3|4", "부산|-|2|-|2", "대구|1|-|-|1", "합계|1|3|3|7"]),
        (
            "최대",
            1,
            1,
            &["상태|지점|(빈칸)|김|이|최댓값", "완료|서울|70|100|300|300", "대기|부산|-|-|200|200", "완료|대구|-|50|-|50", "대기|서울|-|400|-|400", "완료|부산|-|-|500|500", "최댓값|-|70|400|500|500"],
        ),
        ids("정렬", 1, &["4", "6", "2", "5", "3", "1", "7", "합계"]),
        ids("만약", 10, &["-", "-", "예", "-", "-", "예", "-", "-"]),
        ids("만약", 11, &["예", "예", "예", "예", "-", "예", "예", "-"]),
        (
            "찾기",
            1,
            9,
            &["지역|개점일", "수도권|2020-01-02", "영남|2021-03-04", "수도권|2020-01-02", "없음|없음", "수도권|2020-01-02", "영남|2021-03-04", "수도권|2020-01-02", "-|-"],
        ),
        ("키", 1, 2, &["있던 제목", "가", "가", "나", "'007", "옛값", "옛값", "5"]),
        ("키", 1, 4, &["이름", "가", "가", "나", "'007", "-", "-", "5"]),
        ("기록", 1, 1, &["1", "1"]),
        ("글자", 1, 4, &["시도|시군구|나머지", "서울|중구|세종대로 110", "부산|해운대구|-", "-|-|-", "세종|-|-"]),
        ("글자", 1, 7, &["-|-|-", "'010|1234|5678", "A|7|-", "1.5|=1+1|-", "끝|-|-"]),
        ("글자", 1, 10, &["앞|뒤", "가|나", "다|-", "-|-", "라|마\\n바"]),
        ("기록 2", 1, 1, &["불렸다", "이어서"]),
    ]);
    let mut want = want.as_object().cloned().unwrap_or_default();
    let list = |cells: &str, end: &str| cells.split(' ').map(|c| format!("{c}{end}")).collect::<Vec<_>>().join(" ");
    for (at, v) in [
        ("거름/숨은 행", "3 5 6 7 8 9".to_string()),
        ("거름2/숨은 행", "3 7 9".into()),
        ("강조/칠한 칸", "F2 A4 B4 C4 A7 B7 C7 F7 F8".into()),
        ("주문/고정", "1/2".into()),
        ("집계/고정", String::new()),
        ("지점표/숨김", "3열".into()),
        ("글자/숨김", "3행 4행".into()),
        ("키 표/숨김", "시트".into()),
        ("주문/목록", list("D2 D3 D4 D5 D6 D7 D8", "대기,진행,완료!")),
        ("찾기/목록", list("B2 B3 B4 B5 B6 B7 B8", "=지점표!$A$2:$A$4")),
    ] {
        want.insert(at.into(), json!({ "id": "보이는 것", "v": v }));
    }
    let one = |name: &str, steps: Vec<Action>| Macro { name: name.into(), steps: steps.into_iter().map(Step::from).collect(), ..Default::default() };
    (vec![one("첫 매크로", steps), one("둘째 매크로", inner)], sheets, want.into())
}

/// (첫 칸, 둘째 칸, 합계 줄의 종류). `-`는 합계 줄이 아니다. `fit.rs`의 규칙과 같아야 한다.
const TOTAL_NAMES: &[(&str, &str, &str)] = &[
    ("합계", "", "합계"),
    (" 합  계 : ", "", "합계"),
    ("합\n계", "3", "합계"),
    ("합\u{a0}계：", "3", "합계"),
    ("합계(원)", "3", "합계"),
    ("합계 (단위: 원)", "3", "합계"),
    ("합계금액", "3", "합계"),
    ("합계액", "3", "합계"),
    ("합\u{3000}계", "3", "합계"),
    ("7월 합계", "3", "~합계"),
    ("총 합계", "3", "총합계"),
    ("2026년 총계", "3", "~총계"),
    ("서울 소계", "3", "~소계"),
    ("부산소계", "3", "~소계"),
    ("소계(1~3월)", "3", "소계"),
    ("누계", "3", "누계"),
    ("전체 평균", "3", "~평균"),
    ("Grand Total", "3", "grandtotal"),
    ("Seoul Total", "", "~total"),
    ("Subtotal", "3", "subtotal"),
    ("AVERAGE", "3", "average"),
    ("계", "3", "계"),
    ("수입 계", "3", "~계"),
    ("1반  계 (명)", "3", "~계"),
    ("부산 요약", "3", "~소계"),
    ("총액", "3", "총액"),
    ("최댓값", "3", "최댓값"),
    ("", "합계", "합계"),
    ("가", "합계", "-"),
    ("수입 계", "", "-"),
    ("회의 요약", "김하늘", "-"),
    ("산소계", "3", "-"),
    ("표백제 염소계 (액상)", "3", "-"),
    ("회계", "3", "-"),
    ("회 계", "3", "-"),
    ("기계", "3", "-"),
    ("통계", "3", "-"),
    ("총계정원장", "3", "-"),
    ("합계표", "3", "-"),
    ("소계 제외", "3", "-"),
    ("(합계)", "3", "-"),
    ("요약", "3", "-"),
    ("금액", "3", "-"),
    ("평균대", "3", "-"),
    ("totally", "3", "-"),
    ("스물한 글자가 넘는 긴 설명은 합계 줄의 이름이 아니다 합계", "3", "-"),
    ("", "가", "-"),
];

/// 맨 아래에 합계 줄이 있는 표, 합계 줄 넣기, 월별 집계. 뒤의 값은 손으로 구한 답이다.
fn totals() -> (Vec<Step>, Vec<SampleSheet>, serde_json::Value) {
    use Cell::*;
    let on = Target::on;
    let s = |v: Vec<Action>| v.into_iter().map(Step::from).collect::<Vec<_>>();
    let stat = |name: &str, func, sheet: &str, range: &str| Action::RangeStat { name: name.into(), func, target: on(sheet, range) };
    let total = |sheet: &str, range: &str, columns: &str| Action::TotalRow { target: on(sheet, range), columns: columns.into(), header: true };
    let answer = |at: &str, var: &str| Action::SetValue { target: on("답", at), value: Value::var(var) };
    let send = |sheet: &str, column: &str, op, value: &str, what, dest: &str| Action::MatchRows {
        source: on(sheet, "*"),
        column: column.into(),
        op,
        value: value.into(),
        rest: More::default(),
        what,
        dest: dest.into(),
        append: true,
        count: String::new(),
    };
    let sum = |at: &str, f: &str| Action::SetFormula { target: at.split_once('!').map(|(s, r)| on(s, r)).expect("시트!칸"), formula: f.into(), title: String::new(), number_format: String::new() };
    let months = |at: &str, func, year: &str| Action::GroupSummary {
        source: on("지출", "*"),
        key: "B".into(),
        value: "C".into(),
        func,
        header: true,
        dest: on("월별", at),
        months: "A".into(),
        year: year.into(),
        across: String::new(),
        with_count: false,
    };
    let look = |sheet: &str, range: &str, format| Action::Format { target: on(sheet, range), format };
    let custom = |vba: &str| Action::Custom { vba: vba.into(), gas: String::new() };
    let steps = vec![
        // 합계 줄은 세지 않는다. 끝 행을 적은 범위는 그대로 쓴다.
        stat("합", AggFunc::Sum, "판매", "C2:C"),
        stat("수", AggFunc::Count, "판매", "D2:D"),
        stat("평균", AggFunc::Average, "판매", "D2:D"),
        stat("끝까지", AggFunc::Sum, "판매", "D2:D7"),
        answer("A1", "합"),
        answer("A2", "수"),
        answer("A3", "평균"),
        answer("A4", "끝까지"),
        Action::GroupSummary {
            source: on("판매", "*"),
            key: "A".into(),
            value: "D".into(),
            func: AggFunc::Sum,
            header: true,
            dest: on("집계", "A1"),
            months: String::new(),
            year: String::new(),
            across: String::new(),
            with_count: false,
        },
        Action::FillBlanks { target: on("판매", "B2:B"), unmerge: false },
        Action::RemoveDuplicates { target: on("판매", "A1:E"), columns: "A:B, E".into(), header: true },
        Action::Sort { target: on("판매", "*"), column: "D".into(), ascending: true, then: vec![], header: true },
        Action::SetFormula { target: on("판매", "F2:F"), formula: "=D2/C2".into(), title: "단가".into(), number_format: "#,##0".into() },
        Action::SetVar { name: "행수".into(), value: Value::num("0") },
        Action::ForEachRow {
            sheet: SheetRef::named("판매"),
            start_row: 2,
            key_column: "A".into(),
            bottom_up: false,
            body: s(vec![Action::Calc { name: "행수".into(), a: Value::var("행수"), op: MathOp::Add, b: Value::num("1") }]),
        },
        answer("A5", "행수"),
        Action::SplitByColumn { source: on("판매", "*"), column: "A".into(), prefix: "지점_".into() },
        total("판매", "A1:F", "C, D"),
        Action::Copy { from: on("판매", "A1:F7"), to: on("정리한 판매", "A1"), mode: CopyMode::Values },
        // 데이터가 한 줄뿐인 표에 덧붙여도 합계에 새 행이 들어간다.
        total("보관", "A1:C", "B:C"),
        send("판매", "A", CmpOp::Eq, "서울", RowsDo::Copy, "보관"),
        send("판매", "A", CmpOp::Eq, "부산", RowsDo::Copy, "보관"),
        // 행을 모두 옮겨도 합계 수식이 깨지지 않는다.
        send("판매", "A", CmpOp::NotEmpty, "", RowsDo::Move, "옮긴 것"),
        // 빈 양식: 합계가 더하는 빈 행부터 채우고, 모자라면 늘린다.
        sum("양식!B6", "=SUM(B2:B5)"),
        send("보낼 것", "B", CmpOp::Le, "2", RowsDo::Copy, "양식"),
        send("보낼 것", "B", CmpOp::Ge, "1", RowsDo::Copy, "양식"),
        // 합계 앞의 빈 줄을 더하지 않는 표: 빈 줄은 그대로 두고 그 위에 넣는다.
        sum("사이!B5", "=SUM(B2:B3)"),
        send("보낼 것", "B", CmpOp::Le, "2", RowsDo::Copy, "사이"),
        sum("하나!B3", "=SUM(B2)"),
        sum("하나!C3", "=SUM(A2:B2)"),
        send("보낼 것", "B", CmpOp::Le, "2", RowsDo::Copy, "하나"),
        look("빈 표", "A1:B1", Format { bold: Some(true), fill: Some([1, 2, 3]), ..Default::default() }),
        send("보낼 것", "B", CmpOp::Le, "2", RowsDo::Copy, "빈 표"),
        total("빈 표", "A1:B", "B"),
        // 있던 합계 줄은 고치고 평균 줄은 그대로 둔다.
        total("가계부", "B3:D", "C:D"),
        // '수입 계'와 '지출 계'만 있으면 건드리지 않고 새로 넣는다. 다시 실행하면 그 줄을 고친다.
        total("두 계", "A1:B", "B"),
        total("두 계", "A1:B", "B"),
        // 엑셀의 부분합으로 만든 표: 부분합을 두 번 더하지 않는다.
        sum("부분합!B4", "=SUBTOTAL(9,B2:B3)"),
        sum("부분합!B6", "=SUBTOTAL(9,B5:B5)"),
        sum("부분합!B7", "=SUBTOTAL(9,B2:B4)"),
        total("부분합", "A1:B", "B"),
        // 데이터가 한 줄뿐이고 합계가 SUBTOTAL인 표
        sum("하나 더!B3", "=SUBTOTAL(9,B2)"),
        sum("하나 더!C3", "=SUBTOTAL(109,C2)"),
        send("보낼 것", "B", CmpOp::Le, "2", RowsDo::Copy, "하나 더"),
        // 새로 넣은 합계 줄은 윗줄과 모양이 같다. 다시 실행해도 한 줄이다.
        look("새 표", "A1:C1", Format { bold: Some(true), fill: Some([221, 235, 247]), ..Default::default() }),
        look("새 표", "B2:C", Format { number_format: "#,##0.0".into(), border: true, ..Default::default() }),
        total("새 표", "A1:D", "B, C"),
        total("새 표", "A1:D", "B, C"),
        Action::RemoveDuplicates { target: on("새 표", "A1:D"), columns: "A, B".into(), header: true },
        Action::Highlight { target: on("새 표", "B2:B"), column: String::new(), op: CmpOp::Ge, value: "20".into(), rest: More::default(), fill: [255, 0, 0] },
        Action::Chart { source: on("새 표", "A1:B"), kind: ChartKind::Column, title: "값".into(), at: "F2".into() },
        Action::MergeSheets {
            dest: "모음".into(),
            header: true,
            start_row: 1,
            exclude: "판매, 집계, 정리한 판매, 지점_서울, 지점_부산, 지점_대전, 보관, 옮긴 것, 보낼 것, 양식, 사이, 하나, 빈 표, 가계부, 두 계, 부분합, 하나 더, 새 표, 표, 합계도 표, 이름표, 답, 지출, 월별".into(),
        },
        months("A1", AggFunc::Count, ""),
        months("A1", AggFunc::Sum, "2026"),
        months("A8", AggFunc::Count, ""),
        months("A15", AggFunc::Average, "26"),
        months("A22", AggFunc::Max, "2026"),
        months("A29", AggFunc::Min, "2026"),
        // 표(Ctrl+T). 견줄 수 있게 끝에서 범위로 되돌린다.
        Action::ActivateSheet { sheet: SheetRef::named("표") },
        custom("ActiveSheet.ListObjects.Add 1, ActiveSheet.Range(\"A1:C4\"), , 1"),
        total("표", "A1:C", "B, C"),
        total("표", "A1:C", "B, C"),
        stat("표합", AggFunc::Sum, "표", "B2:B"),
        answer("A6", "표합"),
        Action::Sort { target: on("표", "*"), column: "B".into(), ascending: false, then: vec![], header: true },
        send("보낼 것", "B", CmpOp::Le, "2", RowsDo::Copy, "표"),
        custom("With ActiveSheet.ListObjects(1)\n.TableStyle = \"\"\n.Unlist\nEnd With"),
        look("표", "A7:C7", Format { bold: Some(true), fill: Some([242, 242, 242]), ..Default::default() }),
        // 합계 줄까지 표(Ctrl+T)에 넣은 파일
        Action::ActivateSheet { sheet: SheetRef::named("합계도 표") },
        custom("ActiveSheet.ListObjects.Add 1, ActiveSheet.Range(\"A1:C6\"), , 1"),
        Action::RemoveDuplicates { target: on("합계도 표", "*"), columns: "A, B".into(), header: true },
        Action::Sort { target: on("합계도 표", "*"), column: "B".into(), ascending: false, then: vec![], header: true },
        send("보낼 것", "B", CmpOp::Le, "2", RowsDo::Copy, "합계도 표"),
        total("합계도 표", "*", "B, C"),
        custom("With ActiveSheet.ListObjects(1)\n.TableStyle = \"\"\n.Unlist\nEnd With"),
        // 합계 줄로 보는 이름
        Action::Custom {
            vba: "Dim r As Long\nWith Worksheets(\"이름표\")\nFor r = 1 To EX_LastUsed(Worksheets(\"이름표\"), True)\n.Cells(r, 3).Value = EX_TotalName(.Cells(r, 1).Resize(1, 2))\nIf Len(.Cells(r, 3).Value) = 0 Then .Cells(r, 3).Value = \"-\"\nNext r\nEnd With".into(),
            gas: "const names = wb.getSheets().find((s) => s.getName() === \"이름표\");\nnames.getRange(1, 1, names.getLastRow(), 2).getValues().forEach((r, i) => names.getRange(i + 1, 3).setValue(exTotalName_(r) || \"-\"));".into(),
        },
    ];
    let pair = |a, b| vec![T(a), N(b)];
    let sheet = |name, rows| SampleSheet { name, rows };
    let sheets = vec![
        sheet(
            "판매",
            vec![
                vec![T("지역"), T("품목"), T("수량"), T("금액"), T("날짜")],
                vec![T("서울"), T("볼트"), N(3.0), N(300.0), D("2026-01-05")],
                vec![T("부산"), T("너트"), N(5.0), N(500.0), D("2026-01-20")],
                vec![T("서울"), T("볼트"), N(3.0), N(300.0), D("2026-01-05")],
                vec![T("대전"), E, N(2.0), N(200.0), D("2026-03-01")],
                vec![],
                vec![T("합계"), E, N(13.0), N(1300.0)],
            ],
        ),
        sheet("집계", vec![]),
        sheet("정리한 판매", vec![]),
        sheet("보관", vec![vec![T("지역"), T("금액"), T("수량")], vec![T("인천"), N(100.0), N(1.0)], vec![T("합 계"), N(1.0), N(1.0)]]),
        sheet("보낼 것", vec![vec![T("이름"), T("값")], pair("가", 1.0), pair("나", 2.0), pair("다", 3.0), pair("라", 4.0)]),
        sheet("양식", vec![vec![T("이름"), T("값")], vec![], vec![], vec![], vec![], vec![T("합계")]]),
        sheet("사이", vec![vec![T("이름"), T("값")], pair("처음", 10.0), pair("둘째", 20.0), vec![], vec![T("총 합계:")]]),
        sheet("하나", vec![vec![T("이름"), T("값")], pair("처음", 10.0), vec![T("Total")]]),
        sheet("빈 표", vec![vec![T("이름"), T("값")], pair("계", 7.0)]),
        sheet("하나 더", vec![vec![T("이름"), T("값"), T("금액")], vec![T("처음"), N(10.0), N(5.0)], vec![T("7월 합계")]]),
        sheet(
            "가계부",
            vec![
                vec![E, T("가계부")],
                vec![],
                vec![E, T("항목"), T("수입"), T("지출")],
                vec![E, T("월급"), N(3000.0)],
                vec![E, T("장보기"), E, N(120.0)],
                vec![],
                vec![E, T("합계"), N(1.0), N(2.0)],
                vec![E, T("평균"), N(7.0), N(7.0)],
            ],
        ),
        sheet("두 계", vec![vec![T("이름"), T("값")], pair("월급", 100.0), pair("이자", 20.0), pair("장보기", 50.0), pair("수입 계", 120.0), pair("지출 계", 50.0)]),
        sheet("부분합", vec![vec![T("지점"), T("값")], pair("부산", 10.0), pair("부산", 20.0), vec![T("부산 요약")], pair("서울", 5.0), vec![T("서울 요약")], vec![T("총합계")]]),
        sheet(
            "새 표",
            vec![
                vec![T("이름"), T("1월"), T("2월"), T("메모")],
                vec![T("가"), N(10.0), N(1.5), T("합계")],
                vec![T("나"), N(20.0)],
                vec![T("나"), N(20.0)],
                vec![T("다"), N(30.0), N(2.5)],
            ],
        ),
        sheet("표", vec![vec![T("이름"), T("값"), T("금액")], vec![T("가"), N(1.0), N(10.0)], vec![T("나"), N(2.0), N(20.0)], vec![T("다"), N(3.0), N(30.0)]]),
        sheet(
            "합계도 표",
            vec![
                vec![T("이름"), T("값"), T("금액")],
                vec![T("가"), N(10.0), N(1.0)],
                vec![T("가"), N(10.0), N(1.0)],
                vec![T("나"), N(20.0), N(2.0)],
                vec![T("다"), N(30.0), N(3.0)],
                vec![T("7월 합계"), N(1.0), N(1.0)],
            ],
        ),
        sheet("이름표", TOTAL_NAMES.iter().map(|(a, b, _)| vec![T(a), T(b)]).map(|r| if r[1] == T("3") { vec![r[0], N(3.0)] } else { r }).collect()),
        sheet("1월", vec![vec![T("이름"), T("값")], pair("가", 1.0), pair("나", 2.0), pair("합계", 3.0)]),
        sheet("2월", vec![vec![T("이름"), T("값")], pair("다", 4.0), vec![], vec![E, T("총계"), N(4.0)]]),
        sheet("답", vec![]),
        sheet(
            "지출",
            vec![
                vec![T("날짜"), T("분류"), T("금액")],
                vec![D("2026-01-05"), T("식비"), N(1000.0)],
                vec![T("2026.1.20"), T("식비"), N(500.0)],
                vec![N(20260310.0), T("교통"), N(300.0)],
                vec![T("2026년 3월 5일"), T("식비"), N(200.0)],
                vec![D("2025-12-31"), T("식비"), N(9999.0)],
                vec![E, T("식비"), N(50.0)],
                vec![D("2026-03-07"), E, N(70.0)],
                vec![D("2026-03-08"), T(" 교통"), T("없음")],
                vec![D("2026-12-25"), T("선물*"), N(10.0)],
                vec![T("합계"), E, N(12129.0)],
            ],
        ),
        sheet("월별", vec![]),
    ];
    let mut want = answers(&[
        ("답", 1, 1, &["13", "4", "325", "2600", "3", "6"]),
        ("집계", 1, 1, &["지역 | 금액 합계", "서울 | 600", "부산 | 500", "대전 | 200", "- | -"]),
        // 빈칸은 위 값으로 채우고, 중복 한 줄을 지우고, 금액 순으로 놓은 뒤
        (
            "정리한 판매",
            1,
            1,
            &[
                "지역 | 품목 | 수량 | 금액 | 날짜 | 단가",
                "대전 | 볼트 | 2 | 200 | 2026-03-01 | 100",
                "서울 | 볼트 | 3 | 300 | 2026-01-05 | 100",
                "부산 | 너트 | 5 | 500 | 2026-01-20 | 100",
                "- | - | - | - | - | -",
                "- | - | - | - | - | -",
                "합계 | - | 10 | 1000 | - | -",
            ],
        ),
        ("지점_대전", 1, 1, &["지역 | 품목 | 수량", "대전 | 볼트 | 2", "- | - | -"]),
        ("지점_합계", 1, 1, &["-"]),
        ("판매", 1, 1, &["지역 | 품목 | 수량 | 금액", "- | - | - | -", "- | - | - | -", "- | - | - | -", "합계 | - | 0 | 0", "-"]),
        ("옮긴 것", 1, 1, &["지역 | 품목 | 수량", "대전 | 볼트 | 2", "서울 | 볼트 | 3", "부산 | 너트 | 5", "- | - | -"]),
        ("양식", 1, 1, &["이름 | 값", "가 | 1", "나 | 2", "가 | 1", "나 | 2", "다 | 3", "라 | 4", "합계 | 13", "- | -"]),
        ("사이", 1, 1, &["이름 | 값", "처음 | 10", "둘째 | 20", "가 | 1", "나 | 2", "- | -", "총 합계: | 33"]),
        ("하나", 1, 1, &["이름 | 값 | -", "처음 | 10 | -", "가 | 1 | -", "나 | 2 | -", "Total | 13 | 13"]),
        ("하나 더", 1, 1, &["이름 | 값 | 금액", "처음 | 10 | 5", "가 | 1 | -", "나 | 2 | -", "7월 합계 | 13 | 5"]),
        ("빈 표", 1, 1, &["이름 | 값", "가 | 1", "나 | 2", "계 | 3"]),
        ("가계부", 3, 2, &["항목 | 수입 | 지출", "월급 | 3000 | -", "장보기 | - | 120", "- | - | -", "합계 | 3000 | 120", "평균 | 7 | 7", "- | - | -"]),
        ("두 계", 1, 1, &["이름 | 값", "월급 | 100", "이자 | 20", "장보기 | 50", "수입 계 | 120", "지출 계 | 50", "합계 | 170", "- | -"]),
        ("부분합", 1, 1, &["지점 | 값", "부산 | 10", "부산 | 20", "부산 요약 | 30", "서울 | 5", "서울 요약 | 5", "총합계 | 35", "- | -"]),
        ("새 표", 1, 1, &["이름 | 1월 | 2월 | 메모", "가 | 10 | 1.5 | 합계", "나 | 20 | - | -", "다 | 30 | 2.5 | -", "합계 | 60 | 4 | -", "- | - | - | -"]),
        ("모음", 1, 1, &["이름 | 값", "가 | 1", "나 | 2", "다 | 4", "- | -"]),
        ("합계도 표", 1, 1, &["이름 | 값 | 금액", "다 | 30 | 3", "나 | 20 | 2", "가 | 10 | 1", "가 | 1 | -", "나 | 2 | -", "7월 합계 | 63 | 6", "- | - | -"]),
        ("표", 1, 1, &["이름 | 값 | 금액", "다 | 3 | 30", "나 | 2 | 20", "가 | 1 | 10", "가 | 1 | -", "나 | 2 | -", "합계 | 9 | 60", "- | - | -"]),
        // 1월, 3월, 12월만 값이 있다. 답은 날짜 없는 줄과 분류 없는 줄을 뺀 것이다.
        (
            "월별",
            1,
            1,
            &[
                "분류 | 1월 | 2월 | 3월 | 4월 | 5월 | 6월 | 7월 | 8월 | 9월 | 10월 | 11월 | 12월 | 합계",
                "식비 | 1500 | - | 200 | - | - | - | - | - | - | - | - | - | 1700",
                "교통 | - | - | 300 | - | - | - | - | - | - | - | - | - | 300",
                "선물* | - | - | - | - | - | - | - | - | - | - | - | 10 | 10",
                "합계 | 1500 | - | 500 | - | - | - | - | - | - | - | - | 10 | 2010",
                "- | -",
            ],
        ),
        ("월별", 9, 1, &["식비 | 2 | - | 1", "교통 | - | - | 2", "선물* | - | - | -", "합계 | 2 | - | 3"]),
        ("월별", 9, 13, &["1 | 4", "- | 2", "1 | 1", "2 | 7"]),
        ("월별", 15, 14, &["평균", "566.666667", "300", "10", "402"]),
        ("월별", 16, 1, &["식비 | 750 | - | 200", "교통 | - | - | 300", "선물* | - | - | -", "평균 | 750 | - | 250"]),
        ("월별", 22, 14, &["최댓값", "1000", "300", "10", "1000"]),
        ("월별", 26, 1, &["최댓값 | 1000 | - | 300"]),
        ("월별", 29, 14, &["최솟값", "200", "300", "10", "10"]),
        ("월별", 33, 1, &["최솟값 | 500 | - | 200"]),
    ]);
    // 합계 줄은 칠하지 않고 차트에도 넣지 않는다.
    want["새 표/칠한 칸"] = json!({ "id": "조건에 맞으면 색칠", "v": "B3 B4" });
    for (i, (name, second, kind)) in TOTAL_NAMES.iter().enumerate() {
        assert_eq!(is_total_row(&[name.to_string(), second.to_string()]), *kind != "-", "{name:?}");
        want[format!("이름표/{},3", i + 1)] = json!({ "id": format!("합계 줄 이름 {name:?}"), "v": format!("S:{kind}") });
    }
    want["새 표/차트"] = json!({ "id": "차트", "v": "=SERIES('새 표'!$B$1,'새 표'!$A$2:$A$4,'새 표'!$B$2:$B$4,1)" });
    (s(steps), sheets, want)
}

/// *, ?, ~, <, =처럼 찾기 함수가 다른 뜻으로 읽는 글자가 든 이름
fn odd_names() -> (Vec<Step>, Vec<SampleSheet>, serde_json::Value) {
    use Cell::*;
    let names = ["M8*20", "M8x20", "10~20kg", "문의?", "문의1", "<신규>", "=가", ">5", "M8*20", "8", "10~~20kg"];
    let filters = [
        ("같음 별표", CmpOp::Eq, "M8*20", "3 4 5 6 7 8 9 11 12"),
        ("다름 별표", CmpOp::Ne, "M8*20", "2 10"),
        ("같음 물결", CmpOp::Eq, "10~20kg", "2 3 5 6 7 8 9 10 11 12"),
        ("다름 물음", CmpOp::Ne, "문의?", "5"),
        ("포함 물음", CmpOp::Contains, "?", "2 3 4 6 7 8 9 10 11 12"),
        ("포함 물결", CmpOp::Contains, "~2", "2 3 5 6 7 8 9 10 11"),
        ("시작 꺾쇠", CmpOp::StartsWith, "<", "2 3 4 5 6 8 9 10 11 12"),
        ("같음 꺾쇠", CmpOp::Eq, "<신규>", "2 3 4 5 6 8 9 10 11 12"),
        ("같음 등호", CmpOp::Eq, "=가", "2 3 4 5 6 7 9 10 11 12"),
        ("같음 부등호", CmpOp::Eq, ">5", "2 3 4 5 6 7 8 10 11 12"),
        ("시작 숫자", CmpOp::StartsWith, "8", "2 3 4 5 6 7 8 9 10 12"),
    ];
    let mut steps = vec![];
    let mut want = serde_json::Map::new();
    for (name, op, value, hidden) in filters {
        steps.push(Action::CopySheet { from: SheetRef::named("이름"), name: name.into() });
        steps.push(Action::Filter { target: Target::on(name, "*"), column: "A".into(), op, value: value.into(), rest: More::default() });
        want.insert(format!("{name}/숨은 행"), json!({ "id": format!("{op:?} {value}"), "v": hidden }));
    }
    for (name, op, value, painted) in [
        ("칠 별표", CmpOp::Contains, "*", "A2 A10"),
        ("칠 물결", CmpOp::Eq, "10~20kg", "A4"),
        ("칠 숫자", CmpOp::StartsWith, "8", "A11"),
        ("칠 물음", CmpOp::NotContains, "?", "A2 A3 A4 A6 A7 A8 A9 A10 A11 A12"),
    ] {
        steps.push(Action::CopySheet { from: SheetRef::named("이름"), name: name.into() });
        steps.push(Action::Highlight { target: Target::on(name, "A2:A"), column: String::new(), op, value: value.into(), rest: More::default(), fill: [255, 0, 0] });
        want.insert(format!("{name}/칠한 칸"), json!({ "id": format!("{op:?} {value}"), "v": painted }));
    }
    let rows = std::iter::once(vec![T("품명"), T("수량")]).chain(names.iter().enumerate().map(|(i, n)| vec![T(n), N(f64::from(1 << i))]));
    (steps.into_iter().map(Step::from).collect(), vec![SampleSheet { name: "이름", rows: rows.collect() }], want.into())
}

/// 기호가 든 코드로 다른 표에서 값을 찾고(11번) 두 명단을 대조한다(12번).
fn odd_codes() -> Vec<(&'static str, &'static str, Vec<SampleSheet>, serde_json::Value)> {
    use Cell::*;
    let order = |a, b, n| vec![T(a), T(b), N(n)];
    let item = |a, b, n| vec![T(a), T(b), N(n)];
    let person = |a, b, c| vec![T(a), T(b), T(c)];
    let sheet = |name, rows| SampleSheet { name, rows };
    vec![
        (
            "xe_lookup",
            "11_vlookup",
            vec![
                sheet(
                    "주문",
                    vec![
                        person("주문번호", "상품코드", "수량"),
                        order("A-001", "M8*20", 2.0),
                        order("A-002", "10~20", 10.0),
                        order("A-003", " 문의? ", 1.0),
                        order("A-004", "M8*21", 4.0),
                        order("A-005", "2001", 3.0),
                        vec![T("합계"), E, N(20.0)],
                    ],
                ),
                sheet(
                    "상품표",
                    vec![
                        person("상품코드", "상품명", "단가"),
                        item("M8x20", "다른 볼트", 1.0),
                        item("M8*20", "볼트", 100.0),
                        item("10~20", "자루", 200.0),
                        item("문의1", "다른 문의", 2.0),
                        item("문의?", "문의품", 300.0),
                        item("M8x21", "다른 볼트", 3.0),
                        vec![N(2001.0), T("마우스"), N(400.0)],
                    ],
                ),
            ],
            answers(&[(
                "주문",
                2,
                4,
                &["볼트 | 100 | 200", "자루 | 200 | 2000", "문의품 | 300 | 300", "없음 | 없음 | 0", "마우스 | 400 | 1200", "- | - | -"],
            )]),
        ),
        (
            "xf_changes",
            "12_compare_lists",
            vec![
                sheet(
                    "이번달",
                    vec![
                        person("사번", "이름", "부서"),
                        person("E*1", "김하늘", "영업"),
                        person("E~2", "박구름", "기획"),
                        person("E?3", "최노을", "개발"),
                        person("E*5", "정새벽", "영업"),
                        vec![T("계"), T("4명")],
                    ],
                ),
                sheet(
                    "지난달",
                    vec![
                        person("사번", "이름", "부서"),
                        person("Ex1", "다른 사람", "인사"),
                        person("E*1", "김하늘", "영업"),
                        person("E~2", "박구름", "영업"),
                        person("E?3", "최노을", "개발"),
                        person("Ex5", "다른 사람", "인사"),
                        vec![T("계"), T("5명")],
                    ],
                ),
            ],
            answers(&[
                ("이번달", 1, 4, &["결과", "유지", "변경", "유지", "신규", "-"]),
                ("지난달", 1, 4, &["결과", "빠짐", "유지", "유지", "유지", "빠짐", "-"]),
            ]),
        ),
    ]
}

/// 같은 내용을 다른 모양으로 담은 파일: 위에 표 이름이 있고, 첫 열이 비어 있고, 열 순서가 반대고, 시트 이름이 다르고, 안내 시트가 있다.
fn moved(sheets: &[SampleSheet]) -> Vec<SampleSheet> {
    let one = |s: &SampleSheet| {
        let name = match s.name {
            "지출" => "2026 지출 내역",
            "매출" => "매출(원본)",
            "상품표" => "상품 목록",
            "명단" => "직원 목록",
            "양식" => "보고서 양식",
            "이번달" => "7월",
            "지난달" => "6월",
            n => n,
        };
        let form = s.name == "양식";
        let mut rows = match name {
            "양식" | "보고서 양식" => vec![vec![]],
            // 합칠 시트마다 표가 시작하는 행이 다르다.
            "2월" => vec![],
            _ => vec![vec![Cell::E, Cell::T("2026년도 부서 전체를 모두 모은 아주 긴 표 이름")], vec![]],
        };
        let width = s.rows.iter().map(Vec::len).max().unwrap_or(0);
        rows.extend(s.rows.iter().map(|r| {
            let mut r = r.clone();
            if !form {
                r.resize(width, Cell::E);
                r.reverse();
            }
            r.insert(0, Cell::E);
            r
        }));
        SampleSheet { name, rows }
    };
    let guide = SampleSheet { name: "안내", rows: vec![vec![Cell::T("이 파일을 쓰는 방법")], vec![Cell::T("지점마다 적어 주세요.")]] };
    sheets.iter().map(one).chain([guide]).collect()
}

/// 같은 조건이면 '만약', '조건에 맞는 행', '필터', '강조'가 모두 같은 행을 고르는지 본다. 견주는 일은 compare.mjs가 한다.
fn conditions() -> (Vec<Step>, Vec<SampleSheet>) {
    use Cell::*;
    // (값, 표시 형식, 수식)
    let numbers: Vec<(Cell, &str, &str)> = vec![
        (N(1200.0), "", ""),
        (N(1200.0), "#,##0\"원\"", ""),
        (N(1200.5), "#,##0", ""),
        (T("1200"), "", ""),
        (T("1,200"), "", ""),
        (T("007"), "", ""),
        (N(7.0), "0\"번\"", ""),
        (E, "", ""),
        (T("  "), "", ""),
        (T("완료"), "", ""),
        (T("미정"), "", ""),
        (N(0.0), "", ""),
        (T("0"), "", ""),
        (E, "", "=0.1+0.2"),
        (N(-5.0), "#,##0", ""),
        (T("M1200A"), "", ""),
        (T("M8*20"), "", ""),
        (T("M8x20"), "", ""),
        (T("1234567890123456781"), "", ""),
        (T("1234567890123456782"), "", ""),
    ];
    let dates: Vec<(Cell, &str, &str)> = vec![
        (D("2026-01-05"), "", ""),
        (D("2026-01-05"), "m/d", ""),
        (E, "yyyy-mm-dd hh:mm", "=DATE(2026,1,5)+14/24"),
        (E, "yyyy-mm-dd", "=DATE(2026,1,5)+0.99"),
        (T("2026-01-05"), "", ""),
        (T("2026-01-05 09:30:15"), "", ""),
        (D("2026-01-06"), "", ""),
        (D("2025-12-31"), "yyyy\"년\" m\"월\"", ""),
        (E, "", ""),
        (T("미정"), "", ""),
    ];
    let of_numbers = [
        (CmpOp::Eq, "1200"),
        (CmpOp::Ne, "1200"),
        (CmpOp::Gt, "1000"),
        (CmpOp::Ge, "1200"),
        (CmpOp::Lt, "7"),
        (CmpOp::Le, "1200"),
        (CmpOp::Eq, "007"),
        (CmpOp::Eq, "0"),
        (CmpOp::Ne, "0"),
        (CmpOp::Eq, "0.3"),
        (CmpOp::Gt, "0.3"),
        (CmpOp::Eq, "완료"),
        (CmpOp::Ne, "완료"),
        (CmpOp::Contains, "12"),
        (CmpOp::NotContains, "0"),
        (CmpOp::StartsWith, "12"),
        (CmpOp::Contains, "8*2"),
        (CmpOp::Empty, ""),
        (CmpOp::NotEmpty, ""),
        (CmpOp::Eq, "1234567890123456781"),
        (CmpOp::Eq, "없는 값"),
        (CmpOp::Ne, "{찾을 값}"),
        (CmpOp::Contains, "{찾을 값}"),
    ];
    let of_dates = [
        (CmpOp::Eq, "2026-01-05"),
        (CmpOp::Ne, "2026-01-05"),
        (CmpOp::Gt, "2026-01-05"),
        (CmpOp::Ge, "2026-01-05"),
        (CmpOp::Lt, "2026-01-05"),
        (CmpOp::Le, "2026-01-05"),
        (CmpOp::Eq, "2026-01-05 14:00"),
        (CmpOp::Gt, "2026-01-05 14:00"),
        (CmpOp::StartsWith, "2026-01"),
        (CmpOp::Contains, "-12-"),
        (CmpOp::NotContains, "2026"),
        (CmpOp::Empty, ""),
    ];
    let mut steps: Vec<Action> = vec![Action::SetVar { name: "찾을 값".into(), value: Value::text("M8*20") }];
    let mut sheets = vec![SampleSheet { name: "결과", rows: vec![] }];
    let mut k = 0;
    for (sheet, cells, asks) in [("숫자", numbers, &of_numbers[..]), ("날짜", dates, &of_dates)] {
        for (i, (_, format, formula)) in cells.iter().enumerate() {
            let at = Target::on(sheet, &format!("B{}", i + 2));
            if !formula.is_empty() {
                steps.push(Action::SetFormula { target: at.clone(), formula: formula.to_string(), title: String::new(), number_format: String::new() });
            }
            if !format.is_empty() {
                steps.push(Action::Format { target: at, format: Format { number_format: format.to_string(), ..Default::default() } });
            }
        }
        let names: Vec<String> = (1..=asks.len()).map(|i| format!("조건{}", k + i)).collect();
        steps.extend(names.iter().map(|n| Action::SetVar { name: n.clone(), value: Value::text("행") }));
        let tests = std::iter::zip(asks, &names).map(|((op, v), n)| Action::If {
            cond: Condition { left: Value::RowCell("B".into()), op: *op, right: Value::text(v) },
            rest: More::default(),
            then: vec![Action::SetVar { name: n.clone(), value: Value::text(&format!("{{{n}}} {{행}}")) }.into()],
            otherwise: vec![],
        });
        let body = tests.map(Step::from).collect();
        steps.push(Action::ForEachRow { sheet: SheetRef::named(sheet), start_row: 2, key_column: "A".into(), bottom_up: false, body });
        for ((op, v), name) in std::iter::zip(asks, &names) {
            k += 1;
            let value = v.to_string();
            let (filtered, painted) = (format!("필터{k}"), format!("강조{k}"));
            steps.push(Action::SetValue { target: Target::on("결과", &format!("C{k}")), value: Value::text(&format!("{{{name}}}")) });
            steps.push(Action::CopySheet { from: SheetRef::named(sheet), name: filtered.clone() });
            steps.push(Action::Filter { target: Target::on(&filtered, "A1:B"), column: "B".into(), op: *op, value: value.clone(), rest: More::default() });
            steps.push(Action::CopySheet { from: SheetRef::named(sheet), name: painted.clone() });
            steps.push(Action::Highlight { target: Target::on(&painted, "B2:B"), column: String::new(), op: *op, value: value.clone(), rest: More::default(), fill: [255, 0, 0] });
            steps.push(Action::MatchRows {
                source: Target::on(sheet, "A1:B"),
                column: "B".into(),
                op: *op,
                value,
                rest: More::default(),
                what: RowsDo::Copy,
                dest: format!("행{k}"),
                append: false,
                count: String::new(),
            });
            sheets[0].rows.push(vec![T(format!("{} {v}", op.code()).leak()), T(sheet)]);
        }
        let rows = cells.into_iter().enumerate().map(|(i, c)| vec![N(i as f64 + 2.0), c.0]);
        sheets.push(SampleSheet { name: sheet, rows: std::iter::once(vec![T("행"), T("값")]).chain(rows).collect() });
    }
    (steps.into_iter().map(Step::from).collect(), sheets)
}

/// 빈 열을 사이에 두고 여러 덩어리가 나란히 놓인 시트들. 어느 열이 한 표인지 두 언어의 매크로와 앱이 똑같이 가리는지 본다.
fn neighbours() -> (Vec<Step>, Vec<SampleSheet>, serde_json::Value) {
    // 언제나 같은 시트가 나온다.
    let mut seed = 20260101u64;
    let mut roll = |n: usize| {
        seed = seed.wrapping_mul(6364136223846793005).wrapping_add(1442695040888963407);
        (seed >> 33) as usize % n
    };
    let mut sheets = vec![SampleSheet { name: "결과", rows: vec![] }];
    let mut checks: Vec<(usize, String)> = vec![];
    for k in 0..60 {
        let top = roll(4);
        let mut rows: Vec<Vec<Cell>> = vec![vec![]; 60];
        let mut put = |r: usize, c: usize, v: Cell| {
            let row = &mut rows[r];
            row.resize(row.len().max(c + 1), Cell::E);
            row[c] = v;
        };
        if top > 1 {
            put(0, 0, Cell::T("표 이름"));
        }
        let mut col = roll(2);
        let mut ranges = vec![];
        let start = col;
        for _ in 0..1 + roll(4) {
            let width = [1, 2, 2, 3, 4][roll(5)];
            let n = [roll(6), roll(12), 8 + roll(5), 20 + roll(20)][roll(4)];
            let (fill, begin) = ([100, 100, 90, 60, 35][roll(5)], top + [0, 0, 0, 1, 2][roll(5)]);
            for c in col..col + width {
                put(begin, c, Cell::T("제목"));
                for r in 1..=n {
                    if roll(100) < fill {
                        put(begin + r, c, if c == col { Cell::T("값") } else { Cell::N(r as f64) });
                    }
                }
            }
            // 맨 아래: 합계 줄, 한 줄 띄운 합계 줄, 이름 없이 숫자만
            let (name, end) = match roll(5) {
                0 => (true, n + 1),
                1 => (true, n + 2),
                2 => (false, n + 1),
                _ => (false, 0),
            };
            if name {
                put(begin + end, col, Cell::T("합계"));
            }
            if end > 0 && width > 1 {
                put(begin + end, col + width - 1, Cell::N(100.0));
            }
            ranges.extend([(col, col + width - 1), (col + width, col + width)]);
            col += width + 1 + roll(4) / 3;
        }
        ranges.push((start, col - 1));
        let letter = |c: usize| exmacro::addr::num_to_col(c as u32 + 1);
        checks.extend(ranges.into_iter().map(|(a, b)| (k + 1, format!("{}{}:{}{}", letter(a), top + 1, letter(b), top + 1))));
        while rows.last().is_some_and(Vec::is_empty) {
            rows.pop();
        }
        sheets.push(SampleSheet { name: format!("나란히{k}").leak(), rows });
    }
    let seen = sample_sheets(&sheets);
    let mut want = serde_json::Map::new();
    for (i, (k, range)) in checks.into_iter().enumerate() {
        let (table, last) = table_range(&seen[k], &range).expect("범위");
        let (a, b) = table.split_once(':').expect("범위");
        let table = if a == b { a } else { &table };
        want.insert(format!("결과/{},3", i + 1), json!({ "id": format!("{} {range}", sheets[k].name), "v": format!("S:{table} {last}") }));
        let line = vec![Cell::T(sheets[k].name), Cell::T(range.leak())];
        sheets[0].rows.push(line);
    }
    let vba = "Dim r As Range\nFor Each r In Worksheets(\"결과\").UsedRange.Rows\n    With EX_Table(Worksheets(r.Cells(1, 1).Value).Range(r.Cells(1, 2).Value))\n        r.Cells(1, 3).Value = .Cells.Address(False, False) & \" \" & EX_DataRow(.Cells)\n    End With\nNext r";
    let gas = "const book = SpreadsheetApp.getActiveSpreadsheet();\nconst list = exSheet_(book, \"결과\");\nlist.getRange(1, 1, list.getLastRow(), 2).getValues().forEach(([name, range], i) => {\n  const t = exTable_(exSheet_(book, name).getRange(range));\n  list.getRange(i + 1, 3).setValue(t.getA1Notation() + \" \" + exDataRow_(t));\n});";
    (vec![Action::Custom { vba: vba.into(), gas: gas.into() }.into()], sheets, want.into())
}

/// 시트마다 빈 열 하나를 두고 옆에 다른 표를 놓는다. 첫 시트의 것은 본표보다 길고, 다른 시트의 것은 짧다.
fn beside(mut sheets: Vec<SampleSheet>) -> Vec<SampleSheet> {
    for (i, s) in sheets.iter_mut().enumerate() {
        let (rows, width) = (s.rows.len(), s.rows.iter().map(Vec::len).max().unwrap_or(0));
        let far = rows / 5 + 3;
        let n = if i == 0 || rows < far + 3 { rows + far } else { rows - far };
        s.rows.resize(rows.max(n), vec![]);
        for (r, row) in s.rows.iter_mut().enumerate().take(n) {
            row.resize(width + 1, Cell::E);
            row.extend(match r {
                0 => [Cell::T("옆 이름"), Cell::T("옆 값")],
                r if r + 1 == n => [Cell::T("합계"), Cell::N(7777.0)],
                r => [Cell::T(format!("옆{r}").leak()), Cell::N(r as f64)],
            });
        }
    }
    sheets
}

/// 표마다 맨 아래에 합계 줄을 붙인다. 뒤에서부터 숫자 열 하나에만 값이 있다.
fn with_totals(mut sheets: Vec<SampleSheet>) -> Vec<SampleSheet> {
    for s in &mut sheets {
        let mut line = vec![Cell::E; s.rows[0].len()];
        if let Some(c) = (1..line.len()).rev().find(|&c| s.rows.iter().any(|r| matches!(r.get(c), Some(Cell::N(_))))) {
            line[c] = Cell::N(987654.0);
        }
        line[0] = Cell::T("합계");
        s.rows.push(line);
    }
    sheets
}

/// 모의 환경에 넣을 데이터
fn plain(sheets: &[SampleSheet]) -> serde_json::Value {
    let cell = |c: &Cell| match c {
        Cell::T(t) => json!(t),
        Cell::N(n) => json!(n),
        Cell::D(d) => json!({ "d": d }),
        Cell::E | Cell::M => json!(""),
    };
    sheets
        .iter()
        .map(|s| {
            let rows: Vec<Vec<_>> = s.rows.iter().map(|r| r.iter().map(cell).collect()).collect();
            json!({ "name": s.name, "rows": rows })
        })
        .collect()
}

fn main() -> anyhow::Result<()> {
    let dir = std::path::PathBuf::from(std::env::args().nth(1).expect("결과 폴더"));
    std::fs::create_dir_all(&dir)?;
    let mut list = vec![];
    let mut books = vec![];
    let mut cases: Vec<(String, Project, Vec<SampleSheet>)> = vec![];
    for t in templates::all_templates() {
        books.extend(t.sample_files());
        cases.push((t.id.to_string(), t.to_project(), (t.sample)()));
        if t.id != "16_merge_files" {
            let sheets = moved(&(t.sample)());
            let fit = t.fit(sample_sheets(&sheets), None);
            assert!(fit.missing().is_empty(), "{}: {:?}", t.id, fit.missing());
            let p = Project { macros: vec![t.fitted(&fit)], ..Default::default() };
            cases.push((format!("m{}", t.id), p, sheets));
        }
        // 양식을 쓰거나 파일만 만드는 템플릿은 빼고, 표마다 합계 줄을 붙여도 결과가 같아야 한다.
        if !["09", "10", "15", "16"].contains(&&t.id[..2]) {
            let sheets = with_totals((t.sample)());
            let fit = t.fit(sample_sheets(&sheets), None);
            assert!(fit.missing().is_empty(), "합계 줄이 있는 {}: {:?}", t.id, fit.missing());
            cases.push((format!("t{}", t.id), Project { macros: vec![t.fitted(&fit)], ..Default::default() }, sheets));
        }
        // 그 옆에 길이가 다른 표가 하나 더 있어도 같아야 한다. 시트를 합치는 템플릿은 모든 열을 모은다.
        if !["04", "09", "10", "15", "16"].contains(&&t.id[..2]) {
            let sheets = beside(with_totals((t.sample)()));
            let fit = t.fit(sample_sheets(&sheets), None);
            assert!(fit.missing().is_empty(), "옆에 다른 표가 있는 {}: {:?}", t.id, fit.missing());
            cases.push((format!("s{}", t.id), Project { macros: vec![t.fitted(&fit)], ..Default::default() }, sheets));
        }
    }
    let (steps, sheets) = extra();
    let mut p = Project::default();
    p.macros[0].steps = steps;
    cases.push(("x1_extra".into(), p, sheets));
    // 모든 블록이 최소한 컴파일되는지 확인하는 용도(실행하지는 않는다).
    let mut all = Project::default();
    all.macros[0].name = "빈 매크로".into();
    all.macros.push(Macro { name: "모든 블록".into(), description: String::new(), steps: Action::palette().into_iter().map(Step::from).collect(), ..Default::default() });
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

    let (steps, sheets) = rows();
    let mut p = Project::default();
    p.macros[0].steps = steps;
    cases.push(("x4_rows".into(), p, sheets));

    let (steps, sheets) = typed();
    let mut p = Project::default();
    p.macros[0].steps = steps;
    cases.push(("x6_typed".into(), p, sheets));

    let (steps, sheets) = conditions();
    let mut p = Project::default();
    p.macros[0].steps = steps;
    cases.push(("xi_conditions".into(), p, sheets));

    let mut answers = std::collections::HashMap::new();
    let with_answers = [("x7_recipes", "자료"), ("x8_recipes_dates", "주문"), ("x9_recipes_subtotals", "둘째"), ("xa_recipes_big", "큰 수")];
    let more = [("xb_columns", columns()), ("xc_totals", totals()), ("xd_names", odd_names()), ("xh_tables", neighbours()), ("xj_formulas", formulas())];
    for (id, (steps, sheets, want)) in with_answers.map(|(id, sheet)| (id, recipes(sheet))).into_iter().chain(more) {
        let mut p = Project::default();
        p.macros[0].steps = steps;
        cases.push((id.into(), p, sheets));
        answers.insert(id.to_string(), want);
    }
    let (macros, sheets, want) = combined();
    cases.push(("xk_combined".into(), Project { macros, ..Default::default() }, sheets));
    answers.insert("xk_combined".to_string(), want);
    for (id, template, sheets, want) in odd_codes() {
        let t = templates::all_templates().into_iter().find(|t| t.id == template).expect("템플릿");
        let fit = t.fit(sample_sheets(&sheets), None);
        assert!(fit.missing().is_empty(), "{id}: {:?}", fit.missing());
        cases.push((id.into(), Project { macros: vec![t.fitted(&fit)], ..Default::default() }, sheets));
        answers.insert(id.to_string(), want);
    }

    let (steps, more) = files();
    books.extend(more);
    let mut p = Project::default();
    p.macros[0].steps = steps;
    cases.push(("x5_files".into(), p, vec![SampleSheet { name: "표지", rows: vec![vec![Cell::T("본사")]] }]));
    // 문서 옆의 파일은 모의 환경에서도 폴더별로 찾을 수 있게 넘긴다.
    let mut drive = serde_json::Map::new();
    for (path, sheets) in &books {
        let (folder, name) = path.split_once('/').expect("폴더/이름");
        std::fs::create_dir_all(dir.join(folder))?;
        std::fs::write(dir.join(format!("{path}.xlsx")), sample::build(sheets)?)?;
        let list = drive.entry(folder).or_insert(json!([])).as_array_mut().expect("목록");
        list.push(json!({ "name": name, "sheets": plain(sheets) }));
    }

    for (id, p, sheets) in cases {
        let g = codegen::generate(&p, Lang::Vba);
        let base = sample::build(&sheets)?;
        // 기존 VBA가 있는 파일에 덧붙이는 경로도 함께 확인하도록 두 번에 나눠 넣는다.
        let with_test = xlsx::inject(&base, "EXTest", TEST_MODULE)?.bytes;
        let done = xlsx::inject(&with_test, store::MODULE_NAME, &g.code)?;
        assert!(done.report.had_vba && !done.report.replaced_module);
        std::fs::write(dir.join(format!("{id}.xlsm")), done.bytes)?;
        store::export_code(&p, &dir.join(format!("{id}.gs")))?;
        store::export_code(&p, &dir.join(format!("{id}.bas")))?; // 컴파일 오류가 났을 때 찾아보기 위한 것
        list.push(json!({ "id": id, "macro": g.macros[0].1, "sheets": plain(&sheets), "files": drive, "want": answers.remove(&id) }));
    }
    std::fs::write(dir.join("cases.json"), serde_json::to_string(&list)?)?;
    Ok(())
}
