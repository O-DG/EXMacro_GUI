//! 바로 쓸 수 있는 기본 매크로와 시험용 샘플 데이터

use crate::addr::{cell_name, col_to_num, parse_cell};
use crate::fit::{Field, Fit, Kind, sample_sheets};
use crate::model::*;
use crate::preview::SheetPreview;
use crate::sample::Cell::{self, D, E, M, N, T};
use crate::sample::SampleSheet;

#[derive(Clone, Copy)]
pub struct Template {
    pub id: &'static str,
    pub name: &'static str,
    /// 설명. `{0}`은 첫 항목에서 고른 시트나 열의 이름으로 바뀐다.
    pub(crate) about: &'static str,
    /// 이름과 설명에는 없지만 찾을 때 쓰는 말
    pub keywords: &'static str,
    /// 파일에 맞춘 뒤에도 알아 둘 것
    pub hint: &'static str,
    /// 파일에 따라 달라지는 시트와 열
    pub fields: &'static [Field],
    pub(crate) steps: fn(&Fit) -> Vec<Step>,
    pub sample: fn() -> Vec<SampleSheet>,
}

impl Template {
    /// `shown`은 사용자가 보려고 고른 시트
    pub fn fit(&self, sheets: Vec<SheetPreview>, shown: Option<usize>) -> Fit {
        Fit::new(self.fields, sheets, shown)
    }

    pub(crate) fn fit_sample(&self) -> Fit {
        self.fit(sample_sheets(&(self.sample)()), Some(0))
    }

    /// 파일에 맞춘 매크로. `지점별 …` 같은 이름은 고른 열의 제목으로 바꾼다.
    pub fn fitted(&self, f: &Fit) -> Macro {
        let renamed = self.name.split_once("별 ").and_then(|(by, rest)| {
            let sample = self.fit_sample();
            let i = (0..self.fields.len()).find(|&i| self.fields[i].is_column() && sample.short(i) == by)?;
            Some(format!("{}별 {rest}", f.short(i)))
        });
        let mut steps = (self.steps)(f);
        // 글자로 저장된 숫자와 날짜는 다루기 전에 바꾼다. 묻는 블록에서 그만두면 파일이 그대로여야 한다.
        let asks = steps.iter().take_while(|s| matches!(s.action, Action::Ask { .. } | Action::Confirm { .. })).count();
        steps.splice(asks..asks, f.conversions().into_iter().map(Step::from));
        Macro { name: renamed.unwrap_or(self.name.into()), description: f.describe(self.about), steps, ..Default::default() }
    }

    /// 연습용 샘플에 맞춘 매크로
    pub fn to_macro(&self) -> Macro {
        self.fitted(&self.fit_sample())
    }

    pub fn to_project(&self) -> Project {
        Project { name: self.name.into(), macros: vec![self.to_macro()], ..Default::default() }
    }

    pub fn summary(&self) -> String {
        self.fit_sample().describe(self.about)
    }

    /// 샘플 문서 옆에 함께 두어야 하는 엑셀 파일: (`폴더/이름`, 내용)
    pub fn sample_files(&self) -> Vec<(&'static str, Vec<SampleSheet>)> {
        if self.id != "16_merge_files" {
            return vec![];
        }
        let title = || vec![T("날짜"), T("품목"), T("수량"), T("금액")];
        let r = |d, i, q, a| vec![D(d), T(i), N(q), N(a)];
        let book = |rows| vec![SampleSheet { name: "매출", rows }];
        vec![
            ("합칠 파일/1월", book(vec![title(), r("2026-01-08", "노트북", 2.0, 2500000.0), r("2026-01-21", "마우스", 15.0, 375000.0)])),
            ("합칠 파일/2월", book(vec![title(), r("2026-02-03", "모니터", 4.0, 1120000.0)])),
            // 열 순서가 다르고 열이 하나 더 있다.
            (
                "합칠 파일/10월",
                book(vec![
                    vec![T("날짜"), T("금액"), T("품목"), T("수량"), T("비고")],
                    vec![D("2026-10-15"), N(540000.0), T("키보드"), N(12.0), T("단체 주문")],
                ]),
            ),
        ]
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

pub(crate) fn steps(v: Vec<Action>) -> Vec<Step> {
    v.into_iter().map(Step::from).collect()
}

/// 열 하나를 수식으로 채운다. 제목이나 표시 형식이 비었으면 있던 대로 둔다.
pub(crate) fn column(target: Target, title: &str, f: &str, number_format: &str) -> Action {
    Action::SetFormula { target, formula: f.into(), title: title.into(), number_format: number_format.into() }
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
    Action::If { cond: Condition { left, op, right: Value::text(right) }, rest: More::default(), then: steps(then), otherwise: steps(otherwise) }
}

fn cell(col: &str) -> Value {
    Value::RowCell(col.into())
}

fn each_row(sheet: SheetRef, start_row: usize, key: &str, body: Vec<Action>) -> Action {
    Action::ForEachRow { sheet, start_row: start_row as u32, key_column: key.into(), bottom_up: false, body: steps(body) }
}

/// MATCH가 *, ?, ~를 다른 뜻으로 읽지 않게 겹쳐 적은 글자
fn exact(x: &str) -> String {
    format!("SUBSTITUTE(SUBSTITUTE(SUBSTITUTE({x},\"~\",\"~~\"),\"*\",\"~*\"),\"?\",\"~?\")")
}

fn mark(target: Target, column: &str, value: &str, fill: [u8; 3]) -> Action {
    Action::Highlight { target, column: column.into(), op: CmpOp::Eq, value: value.into(), rest: More::default(), fill }
}

fn number(target: Target) -> Action {
    Action::Format { target, format: Format { number_format: "#,##0".into(), ..Default::default() } }
}

fn stat(name: &str, func: AggFunc, target: Target) -> Action {
    Action::RangeStat { name: name.into(), func, target }
}

fn minus(name: &str, a: &str, b: &str) -> Action {
    Action::Calc { name: name.into(), a: Value::var(a), op: MathOp::Sub, b: Value::var(b) }
}

/// 새로 만든 열의 제목을 바로 왼쪽 제목들과 같은 모양으로 꾸민다. `n`은 새 열의 수
fn same_look(sheet: SheetRef, row: usize, first_new: &str, n: usize) -> Action {
    let new = col_to_num(first_new).unwrap_or(1);
    let from = new.saturating_sub(n as u32).max(1);
    let cell = |c: u32| cell_name(c, row as u32);
    let from = if new - from > 1 { format!("{}:{}", cell(from), cell(new - 1)) } else { cell(from) };
    let on = |range: String| Target { sheet: sheet.clone(), range };
    Action::Copy { from: on(from), to: on(cell(new)), mode: CopyMode::Formats }
}

/// 아래로 이어진 칸끼리 묶는다: B7, B8, B9 → `B7:B9`
fn runs(cells: &[String]) -> Vec<String> {
    let at: Vec<(u32, u32)> = cells.iter().filter_map(|c| parse_cell(c)).collect();
    let one = |run: &[(u32, u32)]| match run {
        [(c, r)] => cell_name(*c, *r),
        _ => format!("{}:{}", cell_name(run[0].0, run[0].1), cell_name(run[0].0, run[run.len() - 1].1)),
    };
    at.chunk_by(|a, b| a.0 == b.0 && a.1 + 1 == b.1).map(one).collect()
}

/// 파일 이름에 넣을 수 있게 다듬는다.
fn file_word(s: &str) -> String {
    let t: String = s.chars().filter(|c| !c.is_whitespace() && !r#"\/:*?"<>|"#.contains(*c)).take(20).collect();
    if t.is_empty() { "명세서".into() } else { t }
}

/// 글자에 든 달과 그 표시 형식: `2026년 3월 실적` → (`2026년 3월`, `yyyy년 m월`)
fn month_in(s: &str) -> Option<(String, String)> {
    let c: Vec<char> = s.chars().collect();
    let digits = |end: usize| c[..end].iter().rev().take_while(|x| x.is_ascii_digit()).count();
    let form = |letter: &str, start: usize, n: usize| letter.repeat(if letter == "m" && c[start] != '0' { 1 } else { n });
    let text = |from: usize, to: usize| c[from..to].iter().collect::<String>();
    for end in 1..=c.len() {
        let n = digits(end);
        if n == 0 || c.get(end).is_some_and(char::is_ascii_digit) {
            continue;
        }
        let month = end - n;
        let ok = n <= 2 && (1..=12).contains(&text(month, end).parse().unwrap_or(0));
        // `3월`, `2026년 3월`
        if ok && c.get(end) == Some(&'월') {
            let gap = c[..month].iter().rev().take_while(|x| **x == ' ').count();
            let year = month - gap;
            let y = if year > 0 && c[year - 1] == '년' { digits(year - 1) } else { 0 };
            let (from, before) = match y {
                2 | 4 => (year - 1 - y, format!("{}년{}", "y".repeat(y), " ".repeat(gap))),
                _ => (month, String::new()),
            };
            return Some((text(from, end + 1), format!("{before}{}월", form("m", month, n))));
        }
        // `2026-03`, `2026.3`
        if ok && month > 4 && matches!(c[month - 1], '-' | '.') && digits(month - 1) == 4 {
            let from = month - 5;
            return Some((text(from, end), format!("yyyy{}{}", c[month - 1], if n == 2 { "mm" } else { "m" })));
        }
    }
    None
}

pub(crate) const SPLIT_BY: &str =
    "지점, 매장, 부서, 소속, 팀, 담당, 지역, 계정, 거래처, 업체, 고객, 구분, 분류, 품목, Branch, Store, Department, Team, Region, Customer, Category";
pub(crate) const DAYS: &str = "날짜, 일자, 일시, 거래일, ~일, Date";

/// 사람을 가리는 열. 순번일 수 있는 번호는 이름보다 뒤에 본다.
const PEOPLE: &str = "사번, 사원번호, 직원번호, 회원번호, 고객번호, 학번, 아이디, ID, 이메일, 메일, Email, 이름, 성명, Name, 코드, 번호, 전화";
pub(crate) const DUP_KEYS: &str = "이메일, 메일, 전화, 휴대폰, 연락처, 사번, 사원번호, 회원번호, 주민번호, 사업자, 아이디, ID, Email, Phone";
pub(crate) const GROUP_BY: &str =
    "품목, 제품, 상품, 품명, 계정, 분류, 구분, 지점, 매장, 부서, 담당, 거래처, Product, Item, Category, Region";
pub(crate) const SUM_OF: &str =
    "금액, 가액, 매출, 매입, 판매액, 비용, 지출, 수량, 합계, Amount, Sales, Total, Qty, Quantity";
pub(crate) const STOCK: &str = "재고, 현재고, 잔량, 잔고, 수량, Stock, Qty, Quantity";
pub(crate) const STATUS: &str = "상태, 진행, 처리, 완료, 결과, 구분, Status";
pub(crate) const DONE: &str = "완료, 종료, 마감, 끝, 끝남, 처리, Done, Complete, Closed";
/// 이미 모아 놓은 시트. 첫째는 모은 결과를 담을 시트다.
pub(crate) const MERGED: &str = "통합, 합계, 집계, 요약, 총괄, 누계, 전체, 종합, 취합";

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
            about: "제목 행을 강조하고 테두리와 열 너비를 맞춥니다.",
            keywords: "서식, 색, 테두리, 꾸미기",
            hint: "",
            fields: const { &[Field::new("쉼표를 넣을 금액 열", Kind::Amounts, "").optional()] },
            steps: |f| {
                let table = Target::cur(&f.table(None));
                let base = Format { font_size: Some(11), border: true, ..Default::default() };
                let mut v = vec![Action::Format { target: table.clone(), format: base }, header_style(&f.titles(None))];
                v.extend(f.bodies(None, &f.cols(0)).iter().map(|r| number(Target::cur(r))));
                v.push(Action::AutoFit { target: table });
                steps(v)
            },
            sample: || vec![SampleSheet { name: "판매", rows: sales() }],
        },
        Template {
            id: "02_remove_duplicates",
            name: "중복 행 제거",
            about: "{0}이 같은 행을 하나만 남기고, 몇 건을 지웠는지 알려 줍니다.",
            keywords: "중복값, 겹치는, 유일",
            hint: "원본이 바뀌므로 먼저 저장해 두세요. 여러 열을 고르면 그 열이 모두 같은 행만 지웁니다.",
            fields: const {
                &[Field::new("중복을 찾을 열", Kind::Same, DUP_KEYS)]
            },
            steps: |f| {
                let count = |name| stat(name, AggFunc::Count, Target::cur(&f.body(None, &f.fullest(None))));
                steps(vec![
                    count("이전"),
                    Action::RemoveDuplicates { target: Target::cur(&f.table(None)), columns: f.get(0), header: true },
                    count("이후"),
                    minus("삭제", "이전", "이후"),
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
            about: "빈 행과 글자 앞뒤 공백을 없애고, 글자로 저장된 숫자와 날짜를 계산할 수 있게 바꿉니다.",
            keywords: "공백, 빈 줄, 숫자로 바꾸기, 날짜로 바꾸기, 텍스트 날짜, 청소",
            hint: "원본이 바뀌므로 먼저 저장해 두세요. 바꿀 단어는 '찾아 바꾸기' 블록에서 고칩니다.",
            fields: const {
                &[
                    Field::new("숫자로 바꿀 열", Kind::Numbers, "").optional(),
                    Field::new("날짜로 바꿀 열", Kind::Dates, "").optional(),
                    Field::new("(주)를 ㈜로 바꿀 열", Kind::Name, "거래처, 회사, 업체, 상호, 고객사, 기관").optional(),
                ]
            },
            steps: |f| {
                let table = Target::cur(&f.table(None));
                let mut v = vec![
                    Action::DeleteEmptyRows { target: table.clone() },
                    Action::TextTransform { target: table.clone(), op: TextOp::Trim },
                ];
                for (i, op) in [(0, TextOp::ToNumber), (1, TextOp::ToDate)] {
                    v.extend(f.bodies(None, &f.cols(i)).iter().map(|r| Action::TextTransform { target: Target::cur(r), op }));
                }
                v.extend(f.cols(2).iter().map(|c| Action::Replace {
                    target: Target::cur(&f.body(None, c)),
                    find: "(주)".into(),
                    with: "㈜".into(),
                    whole_cell: false,
                    match_case: false,
                }));
                v.extend([Action::AutoFit { target: table }, msg("데이터를 정리했습니다.")]);
                steps(v)
            },
            sample: || {
                vec![SampleSheet {
                    name: "거래처",
                    rows: vec![
                        vec![T("코드"), T("거래처"), T("거래일"), T("금액")],
                        vec![T(" 00123 "), T("(주)한빛"), T("2026.1.5"), T("1,200")],
                        vec![E, E, E, E],
                        vec![T("00456"), T("  (주)새벽 "), T("2026년 1월 12일"), T(" 3500원 ")],
                        vec![E, E, E, E],
                        vec![T("00789"), T("노을상사"), D("2026-01-20"), N(900.0)],
                    ],
                }]
            },
        },
        Template {
            id: "04_merge_sheets",
            name: "시트 합치기",
            about: "모든 시트의 데이터를 '통합' 시트 하나에 모읍니다. 제목 행은 한 번만 넣습니다.",
            keywords: "통합, 취합, 병합, 모으기",
            hint: "제목이 같은 열끼리 모읍니다. '통합' 시트의 기존 내용은 지워집니다.",
            fields: const { &[Field::new("뺄 시트", Kind::Except, MERGED).optional()] },
            steps: |f| {
                let (top, last, key) = f.merged(0);
                steps(vec![
                    Action::MergeSheets { dest: "통합".into(), header: true, start_row: top as u32, exclude: f.get(0) },
                    Action::ActivateSheet { sheet: SheetRef::named("통합") },
                    header_style(&format!("A1:{last}1")),
                    Action::AutoFit { target: all() },
                    stat("건수", AggFunc::Count, Target::cur(&format!("{key}2:{key}"))),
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
            about: "{0} 값마다 시트를 만들어 해당하는 행을 나눠 담습니다.",
            keywords: "분리, 분할, 부서별, 담당자별",
            hint: "다시 실행하면 나눈 시트를 새로 채웁니다.",
            fields: const { &[Field::new("나눌 기준 열", Kind::Group, SPLIT_BY)] },
            steps: |f| {
                let name = f.short(0);
                steps(vec![
                    Action::Confirm { text: format!("{name}별로 시트를 나눕니다. 계속할까요?") },
                    Action::SplitByColumn { source: Target::cur(&f.table(None)), column: f.get(0), prefix: format!("{name}_") },
                    msg("시트를 나눴습니다."),
                ])
            },
            sample: || vec![SampleSheet { name: "판매", rows: sales() }],
        },
        Template {
            id: "06_low_stock",
            name: "재고 부족 알림",
            about: "{1} 값이 {0}보다 적은 행에 표시하고 건수를 알려 줍니다.",
            keywords: "조건, 색칠, 경고, 안전재고",
            hint: "결과를 적는 열의 기존 내용은 지워집니다.",
            fields: const {
                &[
                    Field::new("기준 열 (안전재고)", Kind::Number, "안전재고, 안전, 최소, 적정, 기준, Min, Safety"),
                    Field::new("비교할 열 (재고)", Kind::Number, STOCK),
                    Field::new("결과를 적을 열", Kind::New, "상태, 결과, 비고"),
                ]
            },
            steps: |f| {
                let (min, now, out, top) = (f.get(0), f.get(1), f.get(2), f.top(None));
                let here = || Target::cur(&format!("{out}{{행}}"));
                let mut v = vec![var("부족", Value::num("0")), Action::Clear { target: Target::cur(&f.body(None, &out)), what: ClearWhat::All }];
                if !f.has_title(None, &out) {
                    v.extend([put(Target::cur(&format!("{out}{top}")), "상태"), same_look(SheetRef::Current, top, &out, 1)]);
                }
                let low = Condition { left: cell(&now), op: CmpOp::Lt, right: cell(&min) };
                let alert = Format { bold: Some(true), fill: Some(PEACH), ..Default::default() };
                let body = Action::If {
                    cond: low,
                    rest: More::default(),
                    then: steps(vec![put(here(), "발주 필요"), Action::Format { target: here(), format: alert }, count_up("부족")]),
                    otherwise: steps(vec![put(here(), "정상")]),
                };
                v.extend([
                    each_row(SheetRef::Current, top + 1, &f.fullest(None), vec![body]),
                    msg("재고가 부족한 품목은 {부족}개입니다."),
                ]);
                steps(v)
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
            about: "{0}별 {1} 합계를 '집계' 시트에 만들고 많은 순으로 정렬해 차트를 그립니다.",
            keywords: "피벗, 합계, 그래프, SUMIF, 통계",
            hint: "'집계' 시트의 A, B열에 새로 적습니다.",
            fields: const {
                &[
                    Field::new("묶을 열", Kind::Group, GROUP_BY),
                    Field::new("더할 열", Kind::Number, SUM_OF),
                ]
            },
            steps: |f| {
                let (key, value) = (f.get(0), f.get(1));
                steps(vec![
                    Action::GroupSummary {
                        source: Target::cur(&f.table(None)),
                        key: key.clone(),
                        value: value.clone(),
                        func: AggFunc::Sum,
                        header: true,
                        dest: Target::on("집계", "A1"),
                        months: String::new(),
                        year: String::new(),
                        across: String::new(),
                        with_count: false,
                    },
                    Action::ActivateSheet { sheet: SheetRef::named("집계") },
                    Action::Sort { target: Target::cur("A1:B"), column: "B".into(), ascending: false, then: vec![], header: true },
                    header_style("A1:B1"),
                    Action::AutoFit { target: Target::cur("A1:B") },
                    Action::Chart {
                        source: Target::cur("A1:B"),
                        kind: ChartKind::Column,
                        title: format!("{}별 {}", f.title(None, &key), f.title(None, &value)),
                        at: "D2".into(),
                    },
                ])
            },
            sample: || vec![SampleSheet { name: "판매", rows: sales() }],
        },
        Template {
            id: "08_amount_total",
            name: "금액 계산과 합계",
            about: "{0}과 {1}을 곱해 {2}에 채우고 총합계를 적은 뒤, 큰 금액을 강조합니다.",
            keywords: "수식, 곱하기, 더하기, SUM, 총액",
            hint: "강조할 기준(1000000)은 '조건에 맞는 행 강조' 블록에서 고칩니다.",
            fields: const {
                &[
                    Field::new("수량 열", Kind::Number, "수량, 개수, 갯수, 판매량, Qty, Quantity"),
                    Field::new("단가 열", Kind::Number, "단가, 가격, 판매가, 정가, 금액, Price"),
                    Field::new("금액을 적을 열", Kind::New, "금액, 가액, 합계, 총액, Amount, Total"),
                ]
            },
            steps: |f| {
                let (out, top) = (f.get(2), f.top(None));
                let (first, total) = (top + 1, f.after(None, 2));
                let amounts = || Target::cur(&f.body(None, &out));
                let title = if f.has_title(None, &out) { "" } else { "금액" };
                let total_look = Format { bold: Some(true), number_format: "#,##0".into(), ..Default::default() };
                steps(vec![
                    column(amounts(), title, &format!("={}{first}*{}{first}", f.get(0), f.get(1)), "#,##0"),
                    stat("총액", AggFunc::Sum, amounts()),
                    put(Target::cur(&format!("{total}{top}")), "총합계"),
                    Action::SetValue { target: Target::cur(&format!("{total}{first}")), value: Value::var("총액") },
                    Action::Format { target: Target::cur(&format!("{total}{top}:{total}{first}")), format: total_look },
                    Action::Highlight {
                        target: Target::cur(&f.rows(None, &f.after(None, 0))),
                        column: out.clone(),
                        op: CmpOp::Ge,
                        value: "1000000".into(),
                        rest: More::default(),
                        fill: PEACH,
                    },
                    Action::AutoFit { target: if top > 1 { Target::cur(&f.table(None).replace(&f.after(None, 0), &total)) } else { all() } },
                ])
            },
            sample: || vec![SampleSheet { name: "판매", rows: sales() }],
        },
        Template {
            id: "09_monthly_sheet",
            name: "월별 시트 만들기",
            about: "{0} 시트를 복사해 입력한 달의 새 시트를 만들고, 제목과 작성일을 채웁니다.",
            keywords: "양식 복사, 달마다, 이번 달",
            hint: "새 시트에서 비울 칸은 '지우기' 블록에서 고칩니다.",
            fields: const { &[Field::new("양식 시트", Kind::Latest, "양식, 서식, 템플릿, ~폼")] },
            steps: |f| {
                // 양식이 `3월`이면 새 시트도 `4월`처럼 짓는다.
                let name = month_in(f.value(0)).map_or("yyyy-mm".into(), |(_, form)| form);
                let example = name.replace("yyyy", "2026").replace("yy", "26").replace("mm", "02").replace('m', "2");
                let mut v = vec![
                    Action::Ask {
                        name: "월".into(),
                        prompt: format!("어느 달의 시트를 만들까요? (예: {example})"),
                        default: format!("{{오늘:{name}}}"),
                    },
                    Action::CopySheet { from: SheetRef::Named(f.get(0)), name: "{월}".into() },
                    Action::ActivateSheet { sheet: SheetRef::named("{월}") },
                ];
                if let Some((at, title)) = f.heading(0) {
                    // 제목에 달이 있으면 새 달로 바꾸고, 없으면 뒤에 붙인다.
                    let new = match month_in(&title) {
                        Some((old, form)) if form.contains('y') && !name.contains('y') => title.replacen(&old, "{오늘:yyyy년} {월}", 1),
                        Some((old, _)) => title.replacen(&old, "{월}", 1),
                        None => format!("{title} ({{월}})"),
                    };
                    v.push(put(Target::cur(&at), &new));
                }
                if let Some(at) = ["작성일", "작성일자", "작성 날짜", "기준일"].iter().find_map(|l| f.beside(0, l, &[])) {
                    let day = Format { number_format: "yyyy-mm-dd".into(), ..Default::default() };
                    v.extend([
                        Action::SetValue { target: Target::cur(&at), value: Value::Today },
                        Action::Format { target: Target::cur(&at), format: day },
                    ]);
                }
                if let Some(range) = f.leftover(0) {
                    v.push(Action::Clear { target: Target::cur(&range), what: ClearWhat::Contents });
                }
                v.push(msg("'{월}' 시트를 만들었습니다."));
                steps(v)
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
            about: "현재 시트를 날짜순으로 정렬한 뒤 오늘 날짜를 붙인 PDF로 저장합니다.",
            keywords: "인쇄, 출력, 프린트, 보고서",
            hint: "Excel은 문서와 같은 폴더, 구글시트는 내 드라이브에 저장합니다.",
            fields: const { &[Field::new("정렬할 날짜 열", Kind::Date, DAYS).optional()] },
            steps: |f| {
                let table = Target::cur(&f.table(None));
                let mut v = vec![];
                if !f.get(0).is_empty() {
                    v.push(Action::Sort { target: table.clone(), column: f.get(0), ascending: true, then: vec![], header: true });
                }
                v.extend([
                    Action::AutoFit { target: table },
                    Action::ExportPdf { sheet: SheetRef::Current, file_name: "{시트}_{오늘}".into(), landscape: false },
                    msg("PDF를 저장했습니다: {시트}_{오늘}.pdf"),
                ]);
                steps(v)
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
            about: "{1}로 {0} 시트에서 {3}을 찾아 채웁니다. 수량이 있으면 금액도 계산합니다. VLOOKUP을 몰라도 됩니다.",
            keywords: "VLOOKUP, XLOOKUP, INDEX, MATCH, 참조, 매칭",
            hint: "찾을 표에 없는 코드는 '없음'으로 적고 색을 칠합니다.",
            fields: const {
                let code = "상품코드, 품목코드, 제품코드, 코드, 품번, 상품번호, 제품번호, 사번, 번호, SKU, Code, ID";
                &[
                    Field::new("찾을 표가 있는 시트", Kind::OtherSheet, "상품표, 상품, 단가표, 단가, 품목, 코드, 기준, 목록"),
                    Field::new("내 표의 코드 열", Kind::Key, code),
                    Field::new("찾을 표의 코드 열", Kind::Twin, code).of(0),
                    Field::new("가져올 열", Kind::Fetch, "").of(0),
                    Field::new("수량 열 (금액 계산)", Kind::Number, "수량, 개수, 갯수, Qty, Quantity").optional(),
                ]
            },
            steps: |f| {
                let (table, key, code, qty) = (f.prefix(0), f.get(1), f.get(2), f.get(4));
                let (first, here) = (f.top(None) + 1, |r: &str| Target::cur(r));
                let mut made = 0;
                // 제목만 있고 빈 열이 있으면 그 열에, 없으면 맨 뒤에 새 열을 만들어 적는다: (열, 새로 적을 제목)
                let mut place = |title: &str| match f.blank(None, title) {
                    Some(col) => (col, String::new()),
                    None => {
                        made += 1;
                        (f.after(None, made), title.to_string())
                    }
                };
                // 코드가 한쪽은 글자, 한쪽은 숫자이거나 공백이 섞여 있어도 찾는다.
                let text = format!("TRIM(${key}{first})");
                let text = if f.odd(None, &key) || f.odd(Some(0), &code) { exact(&text) } else { text };
                let find = |col: &str| {
                    let by = |what: &str| format!("INDEX({table}${col}:${col},MATCH({what},{table}${code}:${code},0))");
                    format!("=IF(${key}{first}=\"\",\"\",IFERROR({},IFERROR({},\"없음\")))", by(&text), by(&format!("VALUE(${key}{first})")))
                };
                let columns: Vec<_> = f.cols(3).into_iter().map(|c| (place(&f.title(Some(0), &c)), c)).collect();
                let commas = |c: &str| if f.amount(Some(0), c) { "#,##0" } else { "" };
                let mut v: Vec<Action> = columns
                    .iter()
                    .map(|((to, title), c)| column(here(&f.body(None, to)), title, &find(c), commas(c)))
                    .collect();
                let price = columns.iter().find(|(_, c)| f.named(Some(0), c, "단가, 가격, 판매가") && f.number(Some(0), c));
                if let Some(((price, _), c)) = price.filter(|_| !qty.is_empty()) {
                    let blank = f.blank_named(None, "금액, 가액, 총액, Amount").filter(|c| !columns.iter().any(|((to, _), _)| to == c));
                    let (to, title) = blank.map_or_else(|| place("금액"), |c| (c, String::new()));
                    v.push(column(here(&f.body(None, &to)), &title, &format!("=IFERROR({qty}{first}*{price}{first},0)"), commas(c)));
                }
                if let Some(((to, _), _)) = columns.first() {
                    v.extend([
                        mark(here(&f.rows(None, &f.after(None, made))), to, "없음", PEACH),
                        var("없음", Value::num("0")),
                        each_row(SheetRef::Current, first, &key, vec![when(cell(to), CmpOp::Eq, "없음", vec![count_up("없음")], vec![])]),
                        msg("값을 채웠습니다. 찾을 표에 없는 코드는 {없음}건입니다."),
                    ]);
                }
                steps(v)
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
            about: "{0} 시트와 {1} 시트를 {2}로 대조해 신규, 변경, 빠진 사람을 찾아 색으로 표시합니다.",
            keywords: "비교, 차이, 누락, 신규",
            hint: "두 시트의 '결과' 열에 적습니다.",
            fields: const {
                &[
                    Field::new("새 명단 시트", Kind::Latest, "이번달, 이번, 당월, 신규, 새, 새명단, 새목록, 현재, 최신"),
                    Field::new("이전 명단 시트", Kind::OtherSheet, "지난달, 지난, 전월, 이전, 기존, 작년"),
                    Field::new("같은 사람인지 볼 열", Kind::Key, PEOPLE).of(0),
                    Field::new("달라졌는지 볼 열", Kind::Rest, "결과").of(0).optional(),
                ]
            },
            steps: |f| {
                let (now, before) = (Some(0), Some(1));
                let (key, old_key) = (f.get(2), f.same(now, &f.get(2), before).unwrap_or(f.get(2)));
                let place = |of| f.blank(of, "결과").unwrap_or_else(|| f.after(of, 1));
                let (out, old_out) = (place(now), place(before));
                let (r, old_r) = (f.top(now) + 1, f.top(before) + 1);
                let on = |of: Option<usize>, range: &str| Target::on(&f.get(of.unwrap_or(0)), range);
                let (new, old) = (f.prefix(0), f.prefix(1));
                // COUNTIF와 MATCH가 다른 뜻으로 읽는 글자가 있으면 겹쳐 적는다.
                let odd = f.odd(now, &key) || f.odd(before, &old_key);
                let what = |cell: String| if odd { format!("IF(ISNUMBER({cell}),{cell},{})", exact(&cell)) } else { cell };
                let absent = |cell: String, table: String| match odd {
                    true => format!("ISNA(MATCH({},{table},0))", what(cell)),
                    false => format!("COUNTIF({table},{cell})=0"),
                };
                // 지난 명단에 제목이 같은 열이 있을 때만 견준다. 앞뒤 공백만 다른 것은 같게 본다.
                let differs = |c: &String| {
                    let from = if f.has_title(now, c) { f.same(now, c, before)? } else { c.clone() };
                    let found = format!("INDEX({old}${from}:${from},MATCH({},{old}${old_key}:${old_key},0))", what(format!("${key}{r}")));
                    Some(format!("TRIM({found})<>TRIM(${c}{r})"))
                };
                let tests: Vec<String> = f.cols(3).iter().filter_map(differs).collect();
                let kept = match tests.len() {
                    0 => "\"유지\"".to_string(),
                    _ => format!("IFERROR(IF(OR({}),\"변경\",\"유지\"),\"확인 필요\")", tests.join(",")),
                };
                let title = |of, col: &str| if f.has_title(of, col) { "" } else { "결과" };
                let missing = absent(format!("${key}{r}"), format!("{old}${old_key}:${old_key}"));
                let gone = absent(format!("${old_key}{old_r}"), format!("{new}${key}:${key}"));
                let mut v = vec![
                    column(on(now, &f.body(now, &out)), title(now, &out), &format!("=IF(${key}{r}=\"\",\"\",IF({missing},\"신규\",{kept}))"), ""),
                    column(
                        on(before, &f.body(before, &old_out)),
                        title(before, &old_out),
                        &format!("=IF(${old_key}{old_r}=\"\",\"\",IF({gone},\"빠짐\",\"유지\"))"),
                        "",
                    ),
                ];
                let area = |of, col: &str| on(of, &f.rows(of, &if col_to_num(col) > col_to_num(&f.after(of, 0)) { col.to_string() } else { f.after(of, 0) }));
                v.extend([
                    mark(area(now, &out), &out, "신규", MINT),
                    mark(area(now, &out), &out, "변경", YELLOW),
                    mark(area(before, &old_out), &old_out, "빠짐", PEACH),
                    var("신규", Value::num("0")),
                    var("변경", Value::num("0")),
                    var("빠짐", Value::num("0")),
                ]);
                let count = |col: &str, word: &str| when(cell(col), CmpOp::Eq, word, vec![count_up(word)], vec![]);
                v.extend([
                    each_row(SheetRef::Named(f.get(0)), r, &key, vec![count(&out, "신규"), count(&out, "변경")]),
                    each_row(SheetRef::Named(f.get(1)), old_r, &old_key, vec![count(&old_out, "빠짐")]),
                    Action::ActivateSheet { sheet: SheetRef::Named(f.get(0)) },
                    msg(&format!("신규 {{신규}}명, 변경 {{변경}}명, 빠짐 {{빠짐}}명입니다. 빠진 사람은 '{}' 시트에 표시했습니다.", f.get(1))),
                ]);
                steps(v)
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
            about: "{0}부터 {1}까지 병합을 풀고 빈칸을 바로 위 값으로 채워, 정렬·필터·집계를 할 수 있는 표로 바꿉니다.",
            keywords: "병합 해제, 셀 병합, 빈 셀",
            hint: "원본이 바뀌므로 먼저 저장해 두세요.",
            fields: const { &[Field::new("채울 첫 열", Kind::GapFirst, ""), Field::new("채울 마지막 열", Kind::GapLast, "")] },
            steps: |f| {
                let area = Target::cur(&format!("{}{}:{}", f.get(0), f.top(None) + 1, f.get(1)));
                steps(vec![
                    stat("원래", AggFunc::Count, area.clone()),
                    Action::FillBlanks { target: area.clone(), unmerge: true },
                    stat("지금칸", AggFunc::Count, area),
                    minus("채움", "지금칸", "원래"),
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
            about: "{0} 시트를 {2}별, 1~12월로 나눠 더한 표를 '월별집계' 시트에 만듭니다. 피벗 테이블을 몰라도 됩니다.",
            keywords: "피벗, 교차표, 합계, SUMIFS",
            hint: "'월별집계' 시트의 기존 내용은 지워집니다.",
            fields: const {
                &[
                    Field::new("원본 시트", Kind::Sheet, "지출, 매출, 비용, 판매, 실적, 주문, 내역, ~거래, 전표, 장부, 원본, 데이터"),
                    Field::new("날짜 열", Kind::Date, DAYS).of(0),
                    Field::new("묶을 열", Kind::Group, "부서, 소속, 지점, 매장, 계정, 항목, 분류, 구분, 품목, 담당, 거래처, Department, Category, Region").of(0),
                    Field::new("금액 열", Kind::Number, "금액, 가액, 매출, 비용, 지출, 합계, 수량, Amount, Sales, Total, Qty").of(0),
                ]
            },
            steps: |f| {
                steps(vec![
                    Action::Ask {
                        name: "연도".into(),
                        prompt: "어느 해를 집계할까요? (예: 2026)".into(),
                        default: f.last_year(1).unwrap_or("{오늘:yyyy}".into()),
                    },
                    Action::AddSheet { name: "월별집계".into(), if_exists: IfExists::Clear },
                    Action::GroupSummary {
                        source: Target::on(&f.get(0), &f.table(Some(0))),
                        key: f.get(2),
                        value: f.get(3),
                        func: AggFunc::Sum,
                        header: true,
                        dest: Target::on("월별집계", "A1"),
                        months: f.get(1),
                        year: "{연도}".into(),
                        across: String::new(),
                        with_count: false,
                    },
                    Action::ActivateSheet { sheet: SheetRef::named("월별집계") },
                    // 합계 줄은 세지 않으므로 제목까지 센 수가 마지막 데이터 행이다.
                    stat("끝행", AggFunc::Count, Target::cur("A1:A")),
                    Action::Calc { name: "합계행".into(), a: Value::var("끝행"), op: MathOp::Add, b: Value::num("1") },
                    Action::Format { target: all(), format: Format { border: true, ..Default::default() } },
                    number(Target::cur("B2:N")),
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
            about: "{0}의 줄마다 {1} 시트를 복사해, 제목과 같은 글자 옆 칸을 채운 명세서를 한 장씩 만듭니다.",
            keywords: "급여, 견적서, 양식, 일괄, 메일 머지",
            hint: "한 장씩 PDF로도 저장하려면 꺼 둔 'PDF로 저장' 블록을 켜세요.",
            fields: const {
                &[
                    Field::new("명단 시트", Kind::Sheet, "명단, 목록, 리스트, 직원, 사원, 대상"),
                    Field::new("양식 시트", Kind::OtherSheet, "양식, 서식, 명세서, ~폼, 템플릿"),
                    Field::new("번호 열", Kind::Key, "사번, 번호, 코드, 아이디, ID").of(0).optional(),
                    Field::new("이름 열", Kind::Name, "이름, 성명, 거래처, 상호, 업체, 고객, 회사, Name").of(0),
                ]
            },
            steps: |f| {
                // 이름만으로는 겹칠 수 있어 번호를 함께 적는다.
                let id = if f.get(2).is_empty() { "{행}".to_string() } else { format!("{{열:{}}}", f.get(2)) };
                let who = format!("{id}_{{열:{}}}", f.get(3));
                let on = |range: &str| Target::on(&who, range);
                let headers = f.headers(0);
                let labels: Vec<String> = headers.iter().map(|(_, title, _)| title.clone()).collect();
                let mut body = steps(vec![
                    Action::DeleteSheet { name: who.clone() },
                    Action::CopySheet { from: SheetRef::Named(f.get(1)), name: who.clone() },
                ]);
                let mut amounts = vec![];
                for (col, title, is_number) in &headers {
                    if let Some(at) = f.beside(1, title, &labels) {
                        body.push(Action::SetValue { target: on(&at), value: cell(col) }.into());
                        amounts.extend(is_number.then_some(at));
                    }
                }
                let at = |label: &str| f.beside(1, label, &labels);
                if let (Some(sum), Some(base), Some(plus), Some(cut)) = (at("실지급액"), at("기본급"), at("수당"), at("공제")) {
                    body.push(Action::formula(on(&sum), format!("={base}+{plus}-{cut}")).into());
                    amounts.push(sum);
                }
                body.extend(runs(&amounts).iter().map(|r| Step::from(number(on(r)))));
                body.push(count_up("장수").into());
                let title = f.heading(1).map_or("명세서".into(), |(_, t)| file_word(&t));
                body.push(Step {
                    enabled: false,
                    action: Action::ExportPdf { sheet: SheetRef::Named(who.clone()), file_name: format!("{title}_{who}"), landscape: false },
                });
                let list = SheetRef::Named(f.get(0));
                steps(vec![
                    Action::Confirm {
                        text: format!("'{}'의 줄마다 시트를 만듭니다. 전에 만든 같은 이름의 시트는 새로 바뀝니다. 계속할까요?", f.get(0)),
                    },
                    var("장수", Value::num("0")),
                ])
                .into_iter()
                .chain([
                    Step::from(Action::ForEachRow {
                        sheet: list.clone(),
                        start_row: f.top(Some(0)) as u32 + 1,
                        key_column: f.fullest(Some(0)),
                        bottom_up: false,
                        body,
                    }),
                    Action::ActivateSheet { sheet: list }.into(),
                    msg("{장수}장을 만들었습니다.").into(),
                ])
                .collect()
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
        Template {
            id: "16_merge_files",
            name: "폴더의 파일 합치기",
            about: "문서 옆 '합칠 파일' 폴더에 든 엑셀·CSV 파일을 '통합' 시트 하나로 모으고, 첫 열에 어느 파일에서 왔는지 적습니다.",
            keywords: "취합, 통합, 병합, 여러 파일",
            hint: "문서가 있는 곳에 '합칠 파일' 폴더를 만들고 파일을 넣으세요. 폴더 이름은 첫 블록에서 바꿀 수 있습니다.",
            fields: &[],
            steps: |_| {
                steps(vec![
                    Action::MergeFiles {
                        folder: "합칠 파일".into(),
                        dest: "통합".into(),
                        header: true,
                        all_sheets: false,
                        name_column: true,
                        count: "파일수".into(),
                        start_row: 1,
                    },
                    Action::ActivateSheet { sheet: SheetRef::named("통합") },
                    Action::Format { target: all(), format: Format { border: true, ..Default::default() } },
                    Action::AutoFit { target: all() },
                    stat("행수", AggFunc::Count, Target::cur("A2:A")),
                    msg("파일 {파일수}개에서 {행수:#,##0}행을 모았습니다."),
                ])
            },
            sample: || {
                vec![SampleSheet {
                    name: "안내",
                    rows: vec![
                        vec![T("이 문서와 같은 곳에 있는 '합칠 파일' 폴더의 파일을 '통합' 시트에 모읍니다.")],
                        vec![T("다음 달 파일을 폴더에 넣고 매크로를 다시 실행하면 새로 모읍니다.")],
                    ],
                }]
            },
        },
        Template {
            id: "17_move_done_rows",
            name: "완료된 행 옮기기",
            about: "{0}이 {1}인 행을 {2} 시트 맨 아래로 옮기고 원본에서 지웁니다. 끝난 일을 따로 보관할 때 씁니다.",
            keywords: "이동, 보관, 처리 완료, 골라내기",
            hint: "원본이 바뀌므로 먼저 저장해 두세요. '할 일'을 복사로 바꾸면 원본이 그대로 남습니다.",
            fields: const {
                &[
                    Field::new("상태 열", Kind::Group, STATUS),
                    Field::new("옮길 행의 값", Kind::Value, DONE).of(0),
                    Field::new("옮겨 갈 시트", Kind::Text, "완료").of(1),
                ]
            },
            steps: |f| {
                steps(vec![
                    Action::MatchRows {
                        source: Target::cur(&f.table(None)),
                        column: f.get(0),
                        op: CmpOp::Eq,
                        value: f.get(1),
                        rest: More::default(),
                        what: RowsDo::Move,
                        dest: f.get(2),
                        append: true,
                        count: "건수".into(),
                    },
                    msg(&format!("{{건수}}건을 '{}' 시트로 옮겼습니다.", f.get(2))),
                ])
            },
            sample: || {
                let r = |d, w, p, s| vec![D(d), T(w), T(p), T(s)];
                let title = || vec![T("접수일"), T("내용"), T("담당"), T("상태")];
                vec![
                    SampleSheet {
                        name: "업무",
                        rows: vec![
                            title(),
                            r("2026-03-02", "견적서 발송", "김하늘", "완료"),
                            r("2026-03-03", "계약서 검토", "이바다", "진행"),
                            r("2026-03-04", "재고 확인", "박나무", "완료"),
                            r("2026-03-05", "홈페이지 수정", "김하늘", "대기"),
                        ],
                    },
                    SampleSheet { name: "완료", rows: vec![title(), r("2026-02-27", "거래처 방문", "박나무", "완료")] },
                ]
            },
        },
        Template {
            id: "18_split_to_files",
            name: "지점별 파일로 나눠 저장",
            about: "{0} 시트를 {1}별로 나눠 값마다 엑셀 파일로 저장합니다. 거래처나 담당자에게 자기 것만 보낼 때 씁니다.",
            keywords: "분리, 분할, 부서별, 내보내기",
            hint: "나중에 다른 시트를 더 만들면 '각 시트마다 반복'의 제외할 시트에 적으세요.",
            fields: const {
                &[
                    Field::new("원본 시트", Kind::Sheet, "매출, 판매, 실적, 주문, 내역, ~거래, 전표, 장부, 원본, 데이터"),
                    Field::new("나눌 기준 열", Kind::Group, SPLIT_BY).of(0),
                ]
            },
            steps: |f| {
                steps(vec![
                    var("개수", Value::num("0")),
                    Action::SplitByColumn { source: Target::on(&f.get(0), &f.table(Some(0))), column: f.get(1), prefix: "".into() },
                    Action::ForEachSheet {
                        exclude: f.other_than_values(1).join(", "),
                        body: steps(vec![
                            Action::SaveSheet {
                                sheet: SheetRef::Current,
                                file_name: "{시트}_{오늘:yyyymmdd}".into(),
                                kind: FileKind::Xlsx,
                            },
                            count_up("개수"),
                        ]),
                    },
                    msg("파일 {개수}개를 저장했습니다. 이 문서와 같은 폴더를 확인하세요."),
                ])
            },
            sample: || {
                let r = |d, b, i, a| vec![D(d), T(b), T(i), N(a)];
                vec![SampleSheet {
                    name: "매출",
                    rows: vec![
                        vec![T("날짜"), T("지점"), T("품목"), T("금액")],
                        r("2026-01-05", "서울", "노트북", 2500000.0),
                        r("2026-01-06", "부산", "모니터", 560000.0),
                        r("2026-01-07", "서울", "마우스", 75000.0),
                        r("2026-01-08", "대구", "키보드", 90000.0),
                    ],
                }]
            },
        },
    ]
}

#[cfg(test)]
mod tests {
    use super::*;
    use crate::codegen::{Lang, generate};
    use crate::{store, validate};

    fn preview(name: &str, rows: &[&[&str]]) -> SheetPreview {
        let rows: Vec<Vec<String>> = rows.iter().map(|r| r.iter().map(|t| t.to_string()).collect()).collect();
        let total_cols = rows.iter().map(Vec::len).max().unwrap_or(0);
        SheetPreview { name: name.into(), total_rows: rows.len(), total_cols, rows, ..Default::default() }
    }

    /// 글자로 저장된 숫자와 날짜는 다루기 전에 바꾼다. 묻는 블록보다는 뒤다.
    #[test]
    fn typed_values_are_converted_first() {
        let costs = SampleSheet {
            name: "지출 내역",
            rows: vec![
                vec![T("일자"), T("계정과목"), T("금액"), T("부가세"), T("비고")],
                vec![T("2026.1.5"), T("소모품비"), T("1,200원"), N(120.0), E],
                vec![D("2026-02-05"), T("여비"), N(3000.0), N(300.0), E],
                vec![T("20260305"), T("소모품비"), T("(5,000)"), N(500.0), T("취소")],
            ],
        };
        let made = |id: &str, sheets: &[SampleSheet]| {
            let t = all_templates().into_iter().find(|t| t.id.starts_with(id)).unwrap();
            let f = t.fit(crate::fit::sample_sheets(sheets), None);
            (t.fitted(&f).steps, f.converted())
        };
        let step = |sheet: Option<&str>, range: &str, op| {
            let target = sheet.map_or_else(|| Target::cur(range), |s| Target::on(s, range));
            Step::from(Action::TextTransform { target, op })
        };
        let (steps, notes) = made("14", std::slice::from_ref(&costs));
        assert!(matches!(&steps[0].action, Action::Ask { default, .. } if default == "2026"));
        assert_eq!(steps[1..3], [step(Some("지출 내역"), "A2:A", TextOp::ToDate), step(Some("지출 내역"), "C2:C", TextOp::ToNumber)]);
        assert_eq!(notes, ["일자(A열) → 날짜", "금액(C열) → 숫자"]);
        // 진짜 숫자만 든 열은 그대로 둔다.
        let (steps, _) = made("07", std::slice::from_ref(&costs));
        assert_eq!(steps[0], step(None, "C2:C", TextOp::ToNumber));
        assert_eq!(steps.iter().filter(|s| matches!(s.action, Action::TextTransform { .. })).count(), 1);
        let clean = SampleSheet { name: "지출", rows: vec![costs.rows[0].clone(), costs.rows[2].clone()] };
        assert!(made("14", &[clean]).1.is_empty());
        // 숫자로 저장된 20260105도 날짜로 바꾼다.
        let packed = SampleSheet { name: "판매", rows: vec![vec![T("판매일"), T("품목")], vec![N(20260105.0), T("펜")], vec![N(20260106.0), T("종이")]] };
        assert_eq!(made("10", &[packed]).1, ["판매일(A열) → 날짜"]);
    }

    #[test]
    fn finds_the_month_in_a_title() {
        let m = |s: &str| month_in(s).map(|(a, b)| format!("{a} → {b}")).unwrap_or_default();
        assert_eq!(m("3월"), "3월 → m월");
        assert_eq!(m("03월 실적"), "03월 → mm월");
        assert_eq!(m("영업팀 2026년 12월 실적"), "2026년 12월 → yyyy년 m월");
        assert_eq!(m("26년3월"), "26년3월 → yy년m월");
        assert_eq!(m("매출 2026-03"), "2026-03 → yyyy-mm");
        assert_eq!(m("2026.3 보고"), "2026.3 → yyyy.m");
        for none in ["", "양식", "13월", "월간 보고", "2026년", "제3회 월례 회의", "1234-567"] {
            assert_eq!(m(none), "", "{none}");
        }
    }

    /// 사무실에서 흔히 쓰는 모양의 파일에서 고르는 시트와 열
    #[test]
    fn guesses_in_everyday_files() {
        let grid = |name: &str, text: &str| {
            let rows: Vec<Vec<&str>> = text.lines().map(|l| l.trim().split('|').collect()).collect();
            preview(name, &rows.iter().map(Vec::as_slice).collect::<Vec<_>>())
        };
        let staff = vec![grid(
            "Sheet1",
            "직원 명부 (2026.03 기준)
            No|사번|성명|소속|직위|입사일|휴대전화|이메일
            1|2018001|김하늘|영업1팀|대리|2018-03-01|010-1234-0001|a@example.com
            2|2019002|이바다|영업2팀|과장|2019-03-02|010-1234-0002|b@example.com
            3|2020003|박산|영업1팀|사원|2020-03-03|010-1234-0003|c@example.com",
        )];
        let stock = vec![grid("재고현황", "제품코드|품명|현재고|적정재고|비고\nA-01|볼트|120|200|\nA-02|너트|500|200|\nA-03|와셔|80|100|단종 예정")];
        let costs = vec![grid(
            "지출 내역",
            "2026년 1분기 지출 내역
            부서: 총무팀

            일자|계정과목|적요|거래처|금액|결제수단
            2026-01-03|소모품비|펜|(주)문구나라|12000|계좌이체
            2026-02-04|여비교통비|기차|코레일|24000|법인카드
            2026-03-05|소모품비|종이|(주)문구나라|36000|계좌이체
            합계||||72000|",
        )];
        let lists = vec![
            grid("안내", "두 달의 명단을 견주세요."),
            grid("2026년 2월", "번호|이름|부서\n1|김하늘|영업\n2|이바다|총무"),
            grid("2026년 3월", "번호|이름|부서\n1|김하늘|영업\n2|박산|총무"),
        ];
        let sales = vec![
            grid("상품마스터", "상품코드|상품명|분류|판매가\nS-1|텀블러|주방|15000\nS-2|담요|침구|32000"),
            grid("판매", "판매일자|매장명|상품코드|수량|판매가|판매금액\n2026-01-03|강남점|S-1|2||\n2026-01-04|부산점|S-2|1||\n2026-01-05|강남점|S-1|5||"),
        ];
        let month = |m: &str| grid(m, &format!("{m} 실적\n\n담당자|거래처|매출액\n김하늘|가나상사|1000000\n이바다|다라물산|2000000"));
        let months = vec![month("10월"), month("11월"), month("9월"), grid("합계", "담당자|매출액\n김하늘|3000000"), grid("거래처 목록", "코드|상호\n1|가나상사")];
        let quote = vec![
            grid("견적서", "견 적 서\n\n업체명||담당자|\n품목||수량|\n단가||공급가액|"),
            grid("발송 목록", "업체명|담당자|품목|수량|단가|공급가액\n가나상사|김하늘|볼트|100|50|5000\n다라물산|이바다|너트|200|30|6000"),
        ];
        let export = vec![grid(
            "Export",
            "Order Date|Order ID|Product|Region|Qty|Unit Price|Status|Note
            2026-01-03|70001|Desk|East|2|150000|Done|
            2026-01-04|70002|Chair|West|4|45000|Open|paid
            2026-01-05|70003|Desk|East|1|150000|Done|",
        )];
        let want: &[(&str, &Vec<SheetPreview>, &str)] = &[
            ("01", &staff, ""),
            ("02", &staff, "H"),
            ("05", &staff, "D"),
            ("10", &staff, "F"),
            ("01", &costs, "E"),
            ("02", &costs, "A, B, C, D, E, F"),
            ("03", &costs, "E / A / D"),
            ("05", &costs, "B"),
            ("07", &costs, "B / E"),
            ("14", &costs, "지출 내역 / A / B / E"),
            ("17", &costs, " /  / 완료"),
            ("18", &costs, "지출 내역 / B"),
            ("06", &stock, "D / C / F"),
            ("04", &lists, "안내"),
            ("12", &lists, "2026년 3월 / 2026년 2월 / B / A, C"),
            ("07", &sales, "C / D"),
            ("08", &sales, "D / E / F"),
            ("11", &sales, "상품마스터 / C / A / D / D"),
            ("04", &months, "합계, 거래처 목록"),
            ("09", &months, "11월"),
            ("15", &quote, "발송 목록 / 견적서 /  / A"),
            ("02", &export, "B"),
            ("05", &export, "D"),
            ("07", &export, "C / E"),
            ("08", &export, "E / F / I"),
            ("14", &export, "Export / A / D / E"),
            ("17", &export, "G / Done / Done"),
        ];
        for (id, sheets, values) in want {
            let t = all_templates().into_iter().find(|t| t.id.starts_with(id)).unwrap();
            let f = t.fit(sheets.to_vec(), None);
            let got: Vec<&str> = (0..t.fields.len()).map(|i| f.value(i)).collect();
            assert_eq!(got.join(" / "), *values, "{id} {}", sheets[0].name);
        }
        // 제목 행과 이름, 달도 파일을 따른다.
        let all = all_templates();
        let made = |n: usize, sheets: &Vec<SheetPreview>| all[n - 1].fitted(&all[n - 1].fit(sheets.clone(), None));
        assert_eq!(made(7, &costs).name, "계정과목별 집계와 차트");
        let text = |m: &Macro| serde_json::to_string(m).unwrap();
        let sheet = text(&made(9, &months));
        assert!(sheet.contains("{오늘:m월}") && sheet.contains("(예: 2월)") && sheet.contains("\"{월} 실적\"") && sheet.contains("A4:C19"), "{sheet}");
        let merge = text(&made(4, &months));
        assert!(merge.contains("\"start_row\":3") && merge.contains("합계, 거래처 목록") && merge.contains("A1:C1"), "{merge}");
        assert!(text(&made(11, &sales)).contains("=IFERROR(D2*E2,0)"));
    }

    /// 어떤 파일에 맞추고 무엇을 골라도, 골라야 할 것을 다 골랐으면 오류 없는 매크로가 된다.
    #[test]
    fn templates_fit_any_file() {
        let mut files: Vec<Vec<SheetPreview>> = all_templates().iter().map(|t| sample_sheets(&(t.sample)())).collect();
        files.extend([
            vec![],
            vec![preview("Sheet1", &[])],
            vec![preview("Sheet1", &[&["이름"]])],
            vec![preview("a'b {가}", &[&["", "", ""], &["", "제목 {이름}", "금액 'x'"], &["", "가 {1}", "1000"], &["", "가 {1}", "2000"]])],
            vec![preview("Sheet1", &[&["이름", "이름", ""], &["가", "나", "3"], &["", "", ""], &["다", "", "5"]]), preview("Sheet2", &[])],
        ]);
        let mut n = 0;
        for t in all_templates().into_iter().chain(crate::recipes::all_recipes()) {
            let doubts = t.fit_sample().doubts();
            assert!(doubts.is_empty(), "{}: {doubts:?}", t.id);
            for sheets in &files {
                let names: Vec<String> = sheets.iter().map(|s| s.name.clone()).collect();
                let project = |f: &Fit| Project { macros: vec![t.fitted(f)], ..t.to_project() };
                let mut check = |f: &Fit| {
                    let p = project(f);
                    if f.missing().is_empty() {
                        let issues = validate::check(&p, Some(f.book()));
                        let values: Vec<&str> = (0..t.fields.len()).map(|i| f.value(i)).collect();
                        assert!(!validate::has_errors(&issues), "{} {names:?} {values:?}: {issues:?}", t.id);
                        n += 1;
                    }
                };
                for shown in 0..sheets.len().max(1) {
                    let f = t.fit(sheets.clone(), Some(shown));
                    check(&f);
                    for lang in [Lang::Vba, Lang::Gas] {
                        assert!(generate(&project(&f), lang).code.len() > 100);
                    }
                    for i in 0..t.fields.len() {
                        for (v, _) in f.choices(i).into_iter().take(8) {
                            let mut g = f.clone();
                            g.set(i, v);
                            check(&g);
                        }
                    }
                    for s in f.tables() {
                        for row in [1, 2, 9] {
                            let mut g = f.clone();
                            g.set_head(s, row);
                            check(&g);
                        }
                    }
                }
            }
        }
        assert!(n > 1000, "{n}");
    }

    #[test]
    fn valid_templates_that_round_trip() {
        let all = all_templates();
        assert_eq!(all.len(), 18);
        for t in all {
            let p = t.to_project();
            let issues = validate::check(&p, Some(t.fit_sample().book()));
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
