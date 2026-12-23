//! 바로 쓸 수 있는 기본 매크로 10가지와 시험용 샘플 데이터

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

use Cell::{D, E, N, T};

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
    ]
}

#[cfg(test)]
mod tests {
    use super::*;
    use crate::{store, validate};

    #[test]
    fn ten_valid_templates_that_round_trip() {
        let all = all_templates();
        assert_eq!(all.len(), 10);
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
