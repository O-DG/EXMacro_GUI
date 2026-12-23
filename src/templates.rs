//! 바로 쓸 수 있는 기본 매크로와 시험용 샘플 데이터

use crate::model::*;
use crate::sample::{Cell, SampleSheet};

pub struct Template {
    pub id: &'static str,
    pub name: &'static str,
    pub summary: &'static str,
    /// 쓰기 전에 고쳐야 할 부분
    pub hint: &'static str,
    pub steps: fn() -> Vec<Step>,
    pub sample: fn() -> Vec<SampleSheet>,
}

impl Template {
    pub fn to_macro(&self) -> Macro {
        Macro { name: self.name.into(), description: self.summary.into(), steps: (self.steps)() }
    }
    pub fn to_project(&self) -> Project {
        Project { name: self.name.into(), macros: vec![self.to_macro()], ..Default::default() }
    }
}

const NAVY: [u8; 3] = [31, 78, 121];
const WHITE: [u8; 3] = [255, 255, 255];
const PEACH: [u8; 3] = [255, 214, 190];
const MINT: [u8; 3] = [198, 239, 206];
const YELLOW: [u8; 3] = [255, 235, 156];

fn all() -> Target {
    Target::cur("*")
}

fn msg(s: &str) -> Action {
    Action::Message { text: s.into() }
}

fn header_style(range: &str) -> Action {
    Action::Format {
        target: Target::cur(range),
        format: Format {
            bold: Some(true),
            font_color: Some(WHITE),
            fill: Some(NAVY),
            align: Align::Center,
            ..Default::default()
        },
    }
}

fn steps(v: Vec<Action>) -> Vec<Step> {
    v.into_iter().map(Step::from).collect()
}

fn formula(target: Target, f: &str) -> Action {
    Action::SetFormula { target, formula: f.into() }
}

fn put(target: Target, s: &str) -> Action {
    Action::SetValue { target, value: Value::text(s) }
}

fn var(name: &str, value: Value) -> Action {
    Action::SetVar { name: name.into(), value }
}

/// 변수에 1을 더한다.
fn count_up(name: &str) -> Action {
    Action::Calc { name: name.into(), a: Value::var(name), op: MathOp::Add, b: Value::num("1") }
}

fn when(left: Value, op: CmpOp, right: &str, then: Vec<Action>, otherwise: Vec<Action>) -> Action {
    Action::If { cond: Condition { left, op, right: Value::text(right) }, then: steps(then), otherwise: steps(otherwise) }
}

fn cell(col: &str) -> Value {
    Value::RowCell(col.into())
}

fn each_row(sheet: SheetRef, key: &str, body: Vec<Action>) -> Action {
    Action::ForEachRow { sheet, start_row: 2, key_column: key.into(), bottom_up: false, body: steps(body) }
}

fn mark(target: Target, column: &str, value: &str, fill: [u8; 3]) -> Action {
    Action::Highlight { target, column: column.into(), op: CmpOp::Eq, value: value.into(), fill }
}

fn number(range: &str) -> Action {
    Action::Format { target: Target::cur(range), format: Format { number_format: "#,##0".into(), ..Default::default() } }
}

use Cell::{D, E, M, N, T};

fn sales() -> Vec<Vec<Cell>> {
    vec![
        vec![T("날짜"), T("지점"), T("품목"), T("수량"), T("단가")],
        vec![D("2026-01-05"), T("서울"), T("노트북"), N(3.0), N(1250000.0)],
        vec![D("2026-01-07"), T("부산"), T("모니터"), N(5.0), N(280000.0)],
        vec![D("2026-01-12"), T("서울"), T("키보드"), N(12.0), N(45000.0)],
        vec![D("2026-01-15"), T("대전"), T("노트북"), N(1.0), N(1250000.0)],
        vec![D("2026-01-21"), T("부산"), T("마우스"), N(20.0), N(25000.0)],
        vec![D("2026-01-28"), T("서울"), T("모니터"), N(4.0), N(280000.0)],
    ]
}

pub fn all_templates() -> Vec<Template> {
    vec![
        Template {
            id: "01_table_style",
            name: "표 서식 꾸미기",
            summary: "첫 행을 제목으로 강조하고 테두리와 열 너비를 맞춥니다.",
            hint: "제목 행의 열 범위(A1:E1)를 표에 맞게 바꾸세요.",
            steps: || {
                steps(vec![
                    Action::Format {
                        target: all(),
                        format: Format { font_size: Some(11), border: true, ..Default::default() },
                    },
                    header_style("A1:E1"),
                    Action::Format {
                        target: Target::cur("D2:E"),
                        format: Format { number_format: "#,##0".into(), align: Align::Right, ..Default::default() },
                    },
                    Action::AutoFit { target: all() },
                ])
            },
            sample: || vec![SampleSheet { name: "판매", rows: sales() }],
        },
        Template {
            id: "02_remove_duplicates",
            name: "중복 행 제거",
            summary: "이메일(B열)이 같은 행을 하나만 남기고, 몇 건을 지웠는지 알려 줍니다.",
            hint: "중복을 판단할 열(B)을 고르세요. 여러 열은 A, B처럼 적습니다.",
            steps: || {
                steps(vec![
                    Action::RangeStat { name: "이전".into(), func: AggFunc::Count, target: Target::cur("B2:B") },
                    Action::RemoveDuplicates { target: all(), columns: "B".into(), header: true },
                    Action::RangeStat { name: "이후".into(), func: AggFunc::Count, target: Target::cur("B2:B") },
                    Action::Calc {
                        name: "삭제".into(),
                        a: Value::var("이전"),
                        op: MathOp::Sub,
                        b: Value::var("이후"),
                    },
                    msg("중복 {삭제}건을 지웠습니다. 남은 데이터는 {이후}건입니다."),
                ])
            },
            sample: || {
                vec![SampleSheet {
                    name: "회원",
                    rows: vec![
                        vec![T("이름"), T("이메일"), T("등급")],
                        vec![T("김하늘"), T("sky@example.com"), T("일반")],
                        vec![T("이바다"), T("sea@example.com"), T("우수")],
                        vec![T("김하늘"), T("sky@example.com"), T("일반")],
                        vec![T("박구름"), T("cloud@example.com"), T("일반")],
                        vec![T("이바다"), T("sea@example.com"), T("우수")],
                    ],
                }]
            },
        },
        Template {
            id: "03_clean_data",
            name: "데이터 정리",
            summary: "빈 행을 지우고, 글자 앞뒤 공백을 없애고, 글자로 저장된 숫자를 숫자로 바꿉니다.",
            hint: "숫자로 바꿀 열(C2:C)과 바꿀 단어를 고치세요.",
            steps: || {
                steps(vec![
                    Action::DeleteEmptyRows { target: all() },
                    Action::TextTransform { target: all(), op: TextOp::Trim },
                    Action::TextTransform { target: Target::cur("C2:C"), op: TextOp::ToNumber },
                    Action::Replace {
                        target: Target::cur("B2:B"),
                        find: "(주)".into(),
                        with: "㈜".into(),
                        whole_cell: false,
                        match_case: false,
                    },
                    Action::AutoFit { target: all() },
                    msg("데이터를 정리했습니다."),
                ])
            },
            sample: || {
                vec![SampleSheet {
                    name: "거래처",
                    rows: vec![
                        vec![T("코드"), T("거래처"), T("금액")],
                        vec![T(" 00123 "), T("(주)한빛"), T("1,200")],
                        vec![E, E, E],
                        vec![T("00456"), T("  (주)새벽 "), T(" 3500 ")],
                        vec![E, E, E],
                        vec![T("00789"), T("노을상사"), N(900.0)],
                    ],
                }]
            },
        },
        Template {
            id: "04_merge_sheets",
            name: "시트 합치기",
            summary: "모든 시트의 데이터를 '통합' 시트 하나에 모읍니다. 제목 행은 한 번만 넣습니다.",
            hint: "시트마다 열 순서가 같아야 합니다. '통합' 시트의 기존 내용은 지워집니다.",
            steps: || {
                steps(vec![
                    Action::MergeSheets { dest: "통합".into(), header: true },
                    Action::ActivateSheet { sheet: SheetRef::named("통합") },
                    header_style("A1:C1"),
                    Action::AutoFit { target: all() },
                    Action::RangeStat { name: "건수".into(), func: AggFunc::Count, target: Target::cur("A2:A") },
                    msg("{건수}행을 '통합' 시트에 모았습니다."),
                ])
            },
            sample: || {
                let m = |name, a: [(&'static str, &'static str, f64); 2]| SampleSheet {
                    name,
                    rows: std::iter::once(vec![T("날짜"), T("담당"), T("매출")])
                        .chain(a.map(|(d, w, n)| vec![D(d), T(w), N(n)]))
                        .collect(),
                };
                vec![
                    m("1월", [("2026-01-10", "김하늘", 120000.0), ("2026-01-22", "이바다", 98000.0)]),
                    m("2월", [("2026-02-03", "박구름", 143000.0), ("2026-02-17", "김하늘", 87000.0)]),
                    m("3월", [("2026-03-09", "이바다", 110000.0), ("2026-03-30", "박구름", 125000.0)]),
                ]
            },
        },
        Template {
            id: "05_split_sheets",
            name: "지점별 시트 나누기",
            summary: "지점(B열) 값마다 시트를 만들어 해당하는 행을 나눠 담습니다.",
            hint: "나누는 기준 열(B)을 고르세요. 다시 실행하면 '지점_' 시트를 새로 채웁니다.",
            steps: || {
                steps(vec![
                    Action::Confirm { text: "B열 값별로 시트를 나눕니다. 계속할까요?".into() },
                    Action::SplitByColumn { source: all(), column: "B".into(), prefix: "지점_".into() },
                    msg("시트를 나눴습니다."),
                ])
            },
            sample: || vec![SampleSheet { name: "판매", rows: sales() }],
        },
        Template {
            id: "06_low_stock",
            name: "재고 부족 알림",
            summary: "재고(B열)가 안전재고(C열)보다 적은 행에 표시하고 건수를 알려 줍니다.",
            hint: "비교할 두 열(B, C)과 결과를 적을 열(D)을 고르세요.",
            steps: || {
                steps(vec![
                    Action::SetVar { name: "부족".into(), value: Value::num("0") },
                    Action::Clear { target: Target::cur("D2:D"), what: ClearWhat::All },
                    Action::ForEachRow {
                        sheet: SheetRef::Current,
                        start_row: 2,
                        key_column: "A".into(),
                        bottom_up: false,
                        body: steps(vec![Action::If {
                            cond: Condition {
                                left: Value::RowCell("B".into()),
                                op: CmpOp::Lt,
                                right: Value::RowCell("C".into()),
                            },
                            then: steps(vec![
                                Action::SetValue { target: Target::cur("D{행}"), value: Value::text("발주 필요") },
                                Action::Format {
                                    target: Target::cur("D{행}"),
                                    format: Format { bold: Some(true), fill: Some(PEACH), ..Default::default() },
                                },
                                Action::Calc {
                                    name: "부족".into(),
                                    a: Value::var("부족"),
                                    op: MathOp::Add,
                                    b: Value::num("1"),
                                },
                            ]),
                            otherwise: steps(vec![Action::SetValue {
                                target: Target::cur("D{행}"),
                                value: Value::text("정상"),
                            }]),
                        }]),
                    },
                    msg("재고가 부족한 품목은 {부족}개입니다."),
                ])
            },
            sample: || {
                let r = |n, a, b| vec![T(n), N(a), N(b)];
                vec![SampleSheet {
                    name: "재고",
                    rows: vec![
                        vec![T("품목"), T("재고"), T("안전재고"), T("상태")],
                        r("A4 용지", 12.0, 30.0),
                        r("토너", 8.0, 5.0),
                        r("볼펜", 100.0, 50.0),
                        r("클립", 3.0, 20.0),
                    ],
                }]
            },
        },
        Template {
            id: "07_group_report",
            name: "품목별 집계와 차트",
            summary: "품목(C열)별 수량(D열) 합계를 '집계' 시트에 만들고 많은 순으로 정렬해 차트를 그립니다.",
            hint: "묶을 열(C)과 더할 열(D)을 고르세요.",
            steps: || {
                steps(vec![
                    Action::GroupSummary {
                        source: all(),
                        key: "C".into(),
                        value: "D".into(),
                        func: AggFunc::Sum,
                        header: true,
                        dest: Target::on("집계", "A1"),
                    },
                    Action::ActivateSheet { sheet: SheetRef::named("집계") },
                    Action::Sort { target: Target::cur("A1:B"), column: "B".into(), ascending: false, header: true },
                    header_style("A1:B1"),
                    Action::AutoFit { target: Target::cur("A1:B") },
                    Action::Chart {
                        source: Target::cur("A1:B"),
                        kind: ChartKind::Column,
                        title: "품목별 수량".into(),
                        at: "D2".into(),
                    },
                ])
            },
            sample: || vec![SampleSheet { name: "판매", rows: sales() }],
        },
        Template {
            id: "08_amount_total",
            name: "금액 계산과 합계",
            summary: "수량×단가 수식을 F열에 채우고 총합계를 H열에 적은 뒤, 큰 금액을 강조합니다.",
            hint: "수식(=D2*E2)과 강조 기준(1000000)을 고치세요.",
            steps: || {
                steps(vec![
                    Action::SetValue { target: Target::cur("F1"), value: Value::text("금액") },
                    Action::SetFormula { target: Target::cur("F2:F"), formula: "=D2*E2".into() },
                    Action::Format {
                        target: Target::cur("F2:F"),
                        format: Format { number_format: "#,##0".into(), ..Default::default() },
                    },
                    Action::RangeStat { name: "총액".into(), func: AggFunc::Sum, target: Target::cur("F2:F") },
                    Action::SetValue { target: Target::cur("H1"), value: Value::text("총합계") },
                    Action::SetValue { target: Target::cur("H2"), value: Value::var("총액") },
                    Action::Format {
                        target: Target::cur("H1:H2"),
                        format: Format { bold: Some(true), number_format: "#,##0".into(), ..Default::default() },
                    },
                    Action::Highlight {
                        target: Target::cur("A2:F"),
                        column: "F".into(),
                        op: CmpOp::Ge,
                        value: "1000000".into(),
                        fill: PEACH,
                    },
                    Action::AutoFit { target: all() },
                ])
            },
            sample: || vec![SampleSheet { name: "판매", rows: sales() }],
        },
        Template {
            id: "09_monthly_sheet",
            name: "월별 시트 만들기",
            summary: "'양식' 시트를 복사해 입력한 달의 새 시트를 만들고, 제목과 작성일을 채웁니다.",
            hint: "양식 시트 이름과 비울 입력칸(A5:C20)을 고치세요.",
            steps: || {
                steps(vec![
                    Action::Ask {
                        name: "월".into(),
                        prompt: "어느 달의 시트를 만들까요? (예: 2026-02)".into(),
                        default: "2026-02".into(),
                    },
                    Action::CopySheet { from: SheetRef::named("양식"), name: "{월}".into() },
                    Action::ActivateSheet { sheet: SheetRef::named("{월}") },
                    Action::SetValue { target: Target::cur("A1"), value: Value::text("업무 보고서 ({월})") },
                    Action::SetValue { target: Target::cur("B2"), value: Value::Today },
                    Action::Format {
                        target: Target::cur("B2"),
                        format: Format { number_format: "yyyy-mm-dd".into(), ..Default::default() },
                    },
                    Action::Clear { target: Target::cur("A5:C20"), what: ClearWhat::Contents },
                    msg("'{월}' 시트를 만들었습니다."),
                ])
            },
            sample: || {
                vec![SampleSheet {
                    name: "양식",
                    rows: vec![
                        vec![T("업무 보고서")],
                        vec![T("작성일"), E],
                        vec![],
                        vec![T("날짜"), T("업무"), T("비고")],
                        vec![D("2026-01-02"), T("예시 업무"), T("지워질 내용")],
                    ],
                }]
            },
        },
        Template {
            id: "10_pdf_export",
            name: "PDF로 저장",
            summary: "현재 시트를 날짜순으로 정렬한 뒤 오늘 날짜를 붙인 PDF로 저장합니다.",
            hint: "파일 이름을 고치세요. Excel은 문서와 같은 폴더, 구글시트는 내 드라이브에 저장합니다.",
            steps: || {
                steps(vec![
                    Action::Sort { target: all(), column: "A".into(), ascending: true, header: true },
                    Action::AutoFit { target: all() },
                    Action::ExportPdf { sheet: SheetRef::Current, file_name: "판매보고서_{오늘}".into() },
                    msg("PDF를 저장했습니다: 판매보고서_{오늘}.pdf"),
                ])
            },
            sample: || {
                let mut rows = sales();
                rows[1..].reverse();
                vec![SampleSheet { name: "판매", rows }]
            },
        },
        Template {
            id: "11_vlookup",
            name: "다른 표에서 값 찾아 채우기",
            summary: "상품코드(B열)로 '상품표' 시트에서 상품명과 단가를 찾아 채우고 금액을 계산합니다. VLOOKUP을 몰라도 됩니다.",
            hint: "찾을 표의 시트 이름('상품표')과 코드 열(B)을 고치세요. 찾을 표는 코드가 첫 열에 있어야 합니다.",
            steps: || {
                // 코드가 한쪽은 글자, 한쪽은 숫자이거나 공백이 섞여 있어도 찾는다.
                let find = |n: u32| {
                    format!(
                        "=IFERROR(VLOOKUP(TRIM($B2),'상품표'!$A:$C,{n},FALSE),IFERROR(VLOOKUP(VALUE($B2),'상품표'!$A:$C,{n},FALSE),\"없음\"))"
                    )
                };
                steps(vec![
                    put(Target::cur("D1"), "상품명"),
                    put(Target::cur("E1"), "단가"),
                    put(Target::cur("F1"), "금액"),
                    formula(Target::cur("D2:D"), &find(2)),
                    formula(Target::cur("E2:E"), &find(3)),
                    formula(Target::cur("F2:F"), "=IFERROR(C2*E2,0)"),
                    number("E2:F"),
                    mark(Target::cur("A2:F"), "D", "없음", PEACH),
                    header_style("A1:F1"),
                    Action::AutoFit { target: all() },
                    var("없음", Value::num("0")),
                    each_row(SheetRef::Current, "B", vec![when(cell("D"), CmpOp::Eq, "없음", vec![count_up("없음")], vec![])]),
                    msg("값을 채웠습니다. '상품표'에 없는 코드는 {없음}건입니다."),
                ])
            },
            sample: || {
                vec![
                    SampleSheet {
                        name: "주문",
                        rows: vec![
                            vec![T("주문번호"), T("상품코드"), T("수량")],
                            vec![T("A-001"), T("P100"), N(2.0)],
                            vec![T("A-002"), T("2001"), N(10.0)],
                            vec![T("A-003"), T(" P300 "), N(1.0)],
                            vec![T("A-004"), T("P999"), N(4.0)],
                            vec![T("A-005"), T("P100"), N(3.0)],
                        ],
                    },
                    SampleSheet {
                        name: "상품표",
                        rows: vec![
                            vec![T("상품코드"), T("상품명"), T("단가")],
                            vec![T("P100"), T("노트북"), N(1250000.0)],
                            vec![N(2001.0), T("마우스"), N(25000.0)],
                            vec![T("P300"), T("모니터"), N(280000.0)],
                        ],
                    },
                ]
            },
        },
        Template {
            id: "12_compare_lists",
            name: "두 명단 대조",
            summary: "'지난달'과 '이번달' 시트를 사번(A열)으로 비교해 신규, 변경, 빠진 사람을 찾아 색으로 표시합니다.",
            hint: "시트 이름(지난달, 이번달)과 달라졌는지 볼 열(C)을 고치세요. D열에 결과를 적으므로 비워 두세요.",
            steps: || {
                let (new, old) = (|r| Target::on("이번달", r), |r| Target::on("지난달", r));
                steps(vec![
                    put(new("D1"), "결과"),
                    put(old("D1"), "결과"),
                    formula(
                        new("D2:D"),
                        "=IF($A2=\"\",\"\",IF(COUNTIF('지난달'!$A:$A,$A2)=0,\"신규\",IFERROR(IF(VLOOKUP($A2,'지난달'!$A:$C,3,FALSE)<>$C2,\"변경\",\"유지\"),\"확인 필요\")))",
                    ),
                    formula(old("D2:D"), "=IF($A2=\"\",\"\",IF(COUNTIF('이번달'!$A:$A,$A2)=0,\"빠짐\",\"유지\"))"),
                    mark(new("A2:D"), "D", "신규", MINT),
                    mark(new("A2:D"), "D", "변경", YELLOW),
                    mark(old("A2:D"), "D", "빠짐", PEACH),
                    var("신규", Value::num("0")),
                    var("변경", Value::num("0")),
                    var("빠짐", Value::num("0")),
                    each_row(
                        SheetRef::named("이번달"),
                        "A",
                        vec![
                            when(cell("D"), CmpOp::Eq, "신규", vec![count_up("신규")], vec![]),
                            when(cell("D"), CmpOp::Eq, "변경", vec![count_up("변경")], vec![]),
                        ],
                    ),
                    each_row(
                        SheetRef::named("지난달"),
                        "A",
                        vec![when(cell("D"), CmpOp::Eq, "빠짐", vec![count_up("빠짐")], vec![])],
                    ),
                    Action::ActivateSheet { sheet: SheetRef::named("이번달") },
                    msg("신규 {신규}명, 변경 {변경}명, 빠짐 {빠짐}명입니다. 빠진 사람은 '지난달' 시트에 표시했습니다."),
                ])
            },
            sample: || {
                let sheet = |name, a: [(&'static str, &'static str, &'static str); 4]| SampleSheet {
                    name,
                    rows: std::iter::once(vec![T("사번"), T("이름"), T("부서")])
                        .chain(a.map(|(id, n, d)| vec![T(id), T(n), T(d)]))
                        .collect(),
                };
                vec![
                    sheet("이번달", [("E001", "김하늘", "영업"), ("E003", "박구름", "기획"), ("E004", "최노을", "개발"), ("E005", "정새벽", "영업")]),
                    sheet("지난달", [("E001", "김하늘", "영업"), ("E002", "이바다", "인사"), ("E003", "박구름", "영업"), ("E004", "최노을", "개발")]),
                ]
            },
        },
        Template {
            id: "13_fill_blanks",
            name: "병합 풀고 빈칸 채우기",
            summary: "A, B열의 병합을 풀고 빈칸을 바로 위 값으로 채워, 정렬·필터·집계를 할 수 있는 표로 바꿉니다.",
            hint: "빈칸이 없는 기준 열(C)을 고르세요. 다른 열을 채우려면 첫 블록의 코드에서 A:B도 바꾸세요. 원본이 바뀌므로 먼저 저장해 두세요.",
            steps: || {
                let fill = |col: &str, name: &str| {
                    when(
                        cell(col),
                        CmpOp::Empty,
                        "",
                        vec![
                            Action::SetValue { target: Target::cur(&format!("{col}{{행}}")), value: Value::var(name) },
                            count_up("채움"),
                        ],
                        vec![var(name, cell(col))],
                    )
                };
                steps(vec![
                    Action::Custom {
                        vba: "ws.Range(\"A:B\").UnMerge".into(),
                        gas: "ws.getRange(\"A:B\").breakApart();".into(),
                    },
                    var("위A", Value::text("")),
                    var("위B", Value::text("")),
                    var("채움", Value::num("0")),
                    each_row(SheetRef::Current, "C", vec![fill("A", "위A"), fill("B", "위B")]),
                    msg("빈칸 {채움}개를 채웠습니다."),
                ])
            },
            sample: || {
                vec![SampleSheet {
                    name: "실적",
                    rows: vec![
                        vec![T("지역"), T("지점"), T("품목"), T("매출")],
                        vec![T("수도권"), T("서울"), T("노트북"), N(3750000.0)],
                        vec![M, M, T("모니터"), N(1120000.0)],
                        vec![M, T("인천"), T("노트북"), N(2500000.0)],
                        vec![T("영남"), T("부산"), T("마우스"), N(500000.0)],
                        vec![M, M, T("키보드"), N(540000.0)],
                        vec![E, T("대구"), T("모니터"), N(840000.0)],
                    ],
                }]
            },
        },
        Template {
            id: "14_monthly_crosstab",
            name: "월별 집계표 만들기",
            summary: "'지출' 시트를 부서(B열)별, 1~12월로 나눠 더한 표를 '월별집계' 시트에 만듭니다. 피벗 테이블을 몰라도 됩니다.",
            hint: "원본 시트 이름(지출)과 날짜(A), 묶을 열(B), 금액(D) 열을 고치세요. '월별집계' 시트의 기존 내용은 지워집니다.",
            steps: || {
                steps(vec![
                    Action::Ask { name: "연도".into(), prompt: "어느 해를 집계할까요? (예: 2026)".into(), default: "2026".into() },
                    Action::AddSheet { name: "월별집계".into(), if_exists: IfExists::Clear },
                    Action::GroupSummary {
                        source: Target::on("지출", "*"),
                        key: "B".into(),
                        value: "D".into(),
                        func: AggFunc::Sum,
                        header: true,
                        dest: Target::on("월별집계", "A1"),
                    },
                    Action::ActivateSheet { sheet: SheetRef::named("월별집계") },
                    formula(Target::cur("B1:M1"), "=COLUMN()-1&\"월\""),
                    put(Target::cur("N1"), "합계"),
                    formula(
                        Target::cur("B2:M"),
                        "=SUMIFS('지출'!$D:$D,'지출'!$B:$B,$A2,'지출'!$A:$A,\">=\"&DATE({연도},COLUMN()-1,1),'지출'!$A:$A,\"<\"&DATE({연도},COLUMN(),1))",
                    ),
                    formula(Target::cur("N2:N"), "=SUM(B2:M2)"),
                    Action::RangeStat { name: "끝행".into(), func: AggFunc::Count, target: Target::cur("A1:A") },
                    Action::Calc { name: "합계행".into(), a: Value::var("끝행"), op: MathOp::Add, b: Value::num("1") },
                    put(Target::cur("A{합계행}"), "합계"),
                    formula(Target::cur("B{합계행}:N{합계행}"), "=SUM(B$2:B{끝행})"),
                    Action::Format {
                        target: all(),
                        format: Format { border: true, ..Default::default() },
                    },
                    number("B2:N"),
                    header_style("A1:N1"),
                    Action::Format {
                        target: Target::cur("A{합계행}:N{합계행}"),
                        format: Format { bold: Some(true), fill: Some(YELLOW), ..Default::default() },
                    },
                    Action::AutoFit { target: all() },
                    msg("{연도}년 월별 집계표를 만들었습니다."),
                ])
            },
            sample: || {
                let r = |d, b, i, n| vec![D(d), T(b), T(i), N(n)];
                vec![SampleSheet {
                    name: "지출",
                    rows: vec![
                        vec![T("날짜"), T("부서"), T("항목"), T("금액")],
                        r("2025-12-30", "영업", "교통비", 99000.0),
                        r("2026-01-01", "영업", "교통비", 45000.0),
                        r("2026-01-31", "개발", "도서", 32000.0),
                        r("2026-02-14", "영업", "접대비", 120000.0),
                        r("2026-02-20", "인사", "교육비", 300000.0),
                        r("2026-02-28", "영업", "교통비", 38000.0),
                        r("2026-06-10", "개발", "장비", 890000.0),
                        r("2026-12-31", "인사", "행사", 450000.0),
                    ],
                }]
            },
        },
        Template {
            id: "15_form_batch",
            name: "명단으로 명세서 여러 장 만들기",
            summary: "'명단'의 사람마다 '양식' 시트를 복사해 사번, 이름, 금액을 채운 급여 명세서를 한 장씩 만듭니다.",
            hint: "채울 칸(B3~B9)을 양식에 맞게 고치세요. 사람마다 PDF로도 저장하려면 꺼 둔 'PDF로 저장' 블록을 켜세요.",
            steps: || {
                let sheet = "{열:A}_{열:B}";
                let fill = |at: &str, col: &str| Action::SetValue { target: Target::on(sheet, at), value: cell(col) };
                let mut body = steps(vec![
                    Action::DeleteSheet { name: sheet.into() },
                    Action::CopySheet { from: SheetRef::named("양식"), name: sheet.into() },
                    fill("B3", "A"),
                    fill("B4", "B"),
                    fill("B5", "C"),
                    fill("B7", "D"),
                    fill("B8", "E"),
                    fill("B9", "F"),
                    formula(Target::on(sheet, "B10"), "=B7+B8-B9"),
                    Action::Format {
                        target: Target::on(sheet, "B7:B10"),
                        format: Format { number_format: "#,##0".into(), ..Default::default() },
                    },
                    count_up("장수"),
                ]);
                body.push(Step {
                    enabled: false,
                    action: Action::ExportPdf { sheet: SheetRef::named(sheet), file_name: "급여명세서_{열:A}_{열:B}".into() },
                });
                steps(vec![
                    Action::Confirm { text: "명단의 사람마다 명세서 시트를 만듭니다. 전에 만든 같은 이름의 시트는 새로 바뀝니다. 계속할까요?".into() },
                    var("장수", Value::num("0")),
                    Action::ForEachRow {
                        sheet: SheetRef::named("명단"),
                        start_row: 2,
                        key_column: "A".into(),
                        bottom_up: false,
                        body,
                    },
                    Action::ActivateSheet { sheet: SheetRef::named("명단") },
                    msg("명세서 {장수}장을 만들었습니다."),
                ])
            },
            sample: || {
                let r = |id, n, d, a, b, c| vec![T(id), T(n), T(d), N(a), N(b), N(c)];
                vec![
                    SampleSheet {
                        name: "명단",
                        rows: vec![
                            vec![T("사번"), T("이름"), T("부서"), T("기본급"), T("수당"), T("공제")],
                            r("E001", "김하늘", "영업", 3200000.0, 250000.0, 310000.0),
                            r("E002", "이바다", "인사", 3000000.0, 100000.0, 280000.0),
                            r("E003", "김하늘", "개발", 3500000.0, 400000.0, 360000.0),
                        ],
                    },
                    SampleSheet {
                        name: "양식",
                        rows: vec![
                            vec![T("급여 명세서")],
                            vec![],
                            vec![T("사번"), E],
                            vec![T("이름"), E],
                            vec![T("부서"), E],
                            vec![],
                            vec![T("기본급"), E],
                            vec![T("수당"), E],
                            vec![T("공제"), E],
                            vec![T("실지급액"), E],
                        ],
                    },
                ]
            },
        },
    ]
}

#[cfg(test)]
mod tests {
    use super::*;
    use crate::{store, validate};

    #[test]
    fn valid_templates_that_round_trip() {
        let all = all_templates();
        assert_eq!(all.len(), 15);
        for t in all {
            let p = t.to_project();
            let names: Vec<String> = (t.sample)().iter().map(|s| s.name.to_string()).collect();
            let issues = validate::check(&p, Some(&names));
            assert!(issues.is_empty(), "{}: {issues:?}", t.id);
            assert_eq!(store::from_json(&store::to_json(&p).unwrap()).unwrap(), p);
        }
    }

    #[test]
    fn palette_covers_and_round_trips() {
        let steps: Vec<Step> = Action::palette().into_iter().map(Step::from).collect();
        let s = serde_json::to_string(&steps).unwrap();
        assert_eq!(serde_json::from_str::<Vec<Step>>(&s).unwrap(), steps);
        assert!(steps.iter().all(|s| !s.action.title().is_empty()));
    }
}
