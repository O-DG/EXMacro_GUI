//! 자주 쓰는 계산. 열만 고르면 수식을 만들어 새 열에 채우는 블록 묶음이다.
//!
//! 수식은 Excel과 구글시트에 모두 있는 함수만 쓴다. 고른 칸이 비었거나 소계 줄이면 결과도 비워 둔다. 맨 아래의 합계 줄은 매크로가 알아서 뺀다.

use crate::addr::{col_to_num, num_to_col};
use crate::fit::{Field, Fit, Kind, separator};
use crate::loose;
use crate::model::*;
use crate::sample::Cell::{D, E, N, T};
use crate::sample::SampleSheet;
use crate::template_text::literal;
use crate::templates::{DAYS, Template, column, steps};

const PEOPLE: &str = "이름, 성명, 담당자, 고객, 거래처, 업체, 상호, 품명, 상품명, 제품명, 품목, 제목, 내용, 항목, Name";
const VALUES: &str = "점수, 매출, 실적, 금액, 이번, 수량, Score, Sales, Amount";

/// 목록에서 나누어 보일 묶음과 그 안의 계산
pub const GROUPS: [(&str, &[&str]); 3] = [
    ("숫자", &["r_times", "r_total", "r_sum", "r_minus", "r_ratio", "r_growth", "r_tax", "r_round", "r_running", "r_rank", "r_grade"]),
    ("글자와 표시", &["r_number", "r_if", "r_repeat", "r_split", "r_join", "r_cut", "r_hyphen", "r_mask", "r_resident"]),
    ("날짜", &["r_day_part", "r_between", "r_later", "r_left", "r_age"]),
];

/// 수식 안에 넣는 글자. `s`는 `Fit::get`처럼 중괄호를 이미 겹쳐 적은 것이다.
fn quoted(s: &str) -> String {
    format!("\"{}\"", s.replace('"', "\"\""))
}

/// 첫 데이터 행의 칸: `D2`
fn cell(f: &Fit, i: usize) -> String {
    format!("{}{}", f.get(i), f.top(None) + 1)
}

/// 글자로 다룰 칸. 날짜는 보이는 모양대로 바꾼다.
fn text(f: &Fit, i: usize) -> String {
    if f.day(i) { format!("TEXT({},\"yyyy-mm-dd\")", cell(f, i)) } else { cell(f, i) }
}

/// 첫 데이터 행부터 지금 행까지: `$D$2:$D2`
fn so_far(f: &Fit, col: &str) -> String {
    let top = f.top(None) + 1;
    format!("${col}${top}:${col}{top}")
}

/// 첫 데이터 행부터 마지막 데이터 행까지: `$D$2:$D`
fn whole(f: &Fit, col: &str) -> String {
    format!("${col}${}:${col}", f.top(None) + 1)
}

/// `cells`가 비었거나 표 가운데의 소계 줄이면 비워 두는 수식
fn unless_blank(f: &Fit, cells: &[&str], body: &str) -> String {
    let top = f.top(None) + 1;
    let mut blank: Vec<String> = cells.iter().map(|c| format!("{c}=\"\"")).collect();
    // `*소계`는 끝 글자를 견준다.
    let is = |(c, w): &(String, String)| match w.strip_prefix('*') {
        Some(w) => format!("RIGHT(${c}{top},{})={}", w.chars().count(), quoted(&literal(w))),
        None => format!("${c}{top}={}", quoted(&literal(w))),
    };
    blank.extend(f.subtotals().iter().map(is));
    match blank.len() {
        0 => format!("={body}"),
        1 => format!("=IF({},\"\",{body})", blank[0]),
        _ => format!("=IF(OR({}),\"\",{body})", blank.join(",")),
    }
}

/// 표 가운데의 소계를 빼고 세거나 더하는 조건: `,$A$2:$A2,"<>*소계"`. 소계가 없으면 `None`
fn but_totals(f: &Fit) -> Option<String> {
    let names = f.subtotals();
    let one = |(c, name): &(String, String)| format!(",{},{}", so_far(f, c), quoted(&literal(&format!("<>{name}"))));
    (!names.is_empty()).then(|| names.iter().map(one).collect())
}

/// `col`열에 제목과 수식을 넣는다. 제목이 이미 있으면 그대로 둔다.
fn fill(f: &Fit, col: &str, title: &str, body: &str, number_format: &str) -> Vec<Step> {
    let title = if f.has_title(None, col) { String::new() } else { f.new_title(title) };
    steps(vec![column(Target::cur(&f.body(None, col)), &title, body, number_format)])
}

/// 두 열(`{a}`, `{b}`)로 계산해 세 번째 항목의 열에 넣는다.
fn pair(f: &Fit, title: &str, body: &str, number_format: &str) -> Vec<Step> {
    let (a, b) = (cell(f, 0), cell(f, 1));
    let body = body.replace("{a}", &a).replace("{b}", &b);
    fill(f, &f.get(2), title, &unless_blank(f, &[&a, &b], &body), number_format)
}

/// 견줄 값: 숫자와 날짜는 그대로, 나머지는 글자로 적는다.
fn constant(s: &str) -> String {
    let t = s.trim();
    if let Some(n) = loose::number(t).filter(|_| !t.contains(['(', '△'])) {
        return n.to_string();
    }
    loose::date(t).map_or_else(|| quoted(t), |d| d.format("DATE(%Y,%-m,%-d)").to_string())
}

fn list(s: &str) -> Vec<String> {
    s.split(',').map(|x| x.trim().to_string()).filter(|x| !x.is_empty()).collect()
}

/// 모든 계산을 해 볼 수 있는 자료. 끝에 합계 줄이 있다.
fn sample() -> Vec<SampleSheet> {
    let row = |[name, id, phone, day, addr]: [&'static str; 5], [qty, price, now, last, score]: [f64; 5]| {
        vec![T(name), T(id), T(phone), D(day), T(addr), N(qty), N(price), N(now), N(last), N(score)]
    };
    vec![SampleSheet {
        name: "자료",
        rows: vec![
            ["이름", "주민등록번호", "전화번호", "입사일", "주소", "수량", "단가", "이번 달 매출", "지난달 매출", "점수"].map(T).to_vec(),
            row(["김하늘", "900101-1234567", "010-1234-5678", "2018-03-02", "서울/강남구/역삼동"], [3.0, 12500.0, 860.0, 800.0, 92.0]),
            row(["이바다", "8512052345678", "02-345-6789", "2020-11-16", "부산/해운대구"], [5.0, 3330.0, 640.0, 710.0, 78.0]),
            row(["박산", "010203-3456789", "01098765432", "2024-02-29", "대전/유성구/봉명동"], [1.0, 99995.0, 860.0, 0.0, 60.0]),
            vec![E; 10],
            row(["남궁들판", "000229-4567890", "031-222-3333", "2026-01-05", "서울"], [12.0, 700.0, 455.0, 500.0, 45.5]),
            row(["김하늘", "950715-2345678", "010-5555-6666", "2016-07-01", "광주/북구"], [2.0, 1500.0, 990.0, 900.0, 85.0]),
            vec![T("합계"), E, E, E, E, N(23.0), E, N(3805.0), N(2910.0), E],
        ],
    }]
}

/// 날짜가 둘인 자료
fn orders() -> Vec<SampleSheet> {
    let row = |id, from, to| vec![T(id), D(from), to];
    vec![SampleSheet {
        name: "주문",
        rows: vec![
            vec![T("주문번호"), T("주문일"), T("완료일")],
            row("A-101", "2026-12-18", D("2026-12-24")),
            row("A-102", "2025-11-30", D("2026-12-29")),
            row("A-103", "2026-12-20", E),
        ],
    }]
}

pub fn all_recipes() -> Vec<Template> {
    let base = Template { id: "", name: "", about: "", keywords: "", hint: "", fields: &[], steps: |_| vec![], sample };
    vec![
        Template {
            id: "r_number",
            name: "순번 매기기",
            about: "{0}이 적힌 행마다 1, 2, 3… 번호를 {1}에 매깁니다.",
            keywords: "번호, 연번, 일련번호, 넘버링, No, ROW, COUNTA",
            fields: const { &[Field::new("기준 열", Kind::Name, PEOPLE), Field::new("번호를 적을 열", Kind::New, "순번, 번호, 연번, No")] },
            steps: |f| {
                let range = so_far(f, &f.get(0));
                let count = but_totals(f).map_or(format!("COUNTA({range})"), |but| format!("COUNTIFS({range},\"<>\"{but})"));
                fill(f, &f.get(1), "순번", &unless_blank(f, &[&cell(f, 0)], &count), "0")
            },
            ..base
        },
        Template {
            id: "r_times",
            name: "두 열 곱하기",
            about: "{0}과 {1}을 곱해 {2}에 적습니다. 수량 × 단가처럼 씁니다.",
            keywords: "곱셈, 금액, 수량, 단가",
            fields: const {
                &[
                    Field::new("곱할 첫 열", Kind::Number, "수량, 개수, 시간, 인원, Qty, Quantity"),
                    Field::new("곱할 둘째 열", Kind::Number, "단가, 가격, 판매가, 시급, Price, Rate"),
                    Field::new("결과를 적을 열", Kind::New, "금액, 판매금액, 공급가액, Amount"),
                ]
            },
            steps: |f| pair(f, "금액", "{a}*{b}", "#,##0"),
            ..base
        },
        Template {
            id: "r_sum",
            name: "여러 열 더하기",
            about: "행마다 {0}을 더해 {1}에 적습니다.",
            keywords: "합계, 덧셈, 가로 합계, SUM, 총점",
            fields: const { &[Field::new("더할 열", Kind::Numbers, ""), Field::new("결과를 적을 열", Kind::New, "합계, 총계, 총점, 계, Total")] },
            steps: |f| {
                let top = f.top(None) + 1;
                // `E2:F` → `E2:F2`, `E2:E` → `E2`
                let run = |r: &String| match r.split_once(':') {
                    Some((a, b)) if *a == format!("{b}{top}") => a.to_string(),
                    _ => format!("{r}{top}"),
                };
                let all = f.bodies(None, &f.cols(0)).iter().map(run).collect::<Vec<_>>().join(",");
                fill(f, &f.get(1), "합계", &format!("=IF(COUNT({all})=0,\"\",SUM({all}))"), "#,##0.##")
            },
            ..base
        },
        Template {
            id: "r_total",
            name: "맨 아래에 합계 줄 넣기",
            about: "{0}을 더한 합계를 표 맨 아래에 적습니다. 합계 줄이 이미 있으면 그 줄을 다시 계산합니다.",
            keywords: "총합계, 총계, 세로 합계, 자동 합계, SUM, 마지막 행",
            fields: const { &[Field::new("더할 열", Kind::Sums, "")] },
            steps: |f| steps(vec![Action::TotalRow { target: Target::cur(&f.table(None)), columns: f.get(0), header: true }]),
            ..base
        },
        Template {
            id: "r_minus",
            name: "두 열 빼기",
            about: "{0}에서 {1}을 빼 {2}에 적습니다. 예산 − 실적, 입고 − 출고처럼 씁니다.",
            keywords: "차이, 잔액, 잔여, 뺄셈, 차액",
            fields: const {
                &[
                    Field::new("처음 값", Kind::Number, "예산, 목표, 입고, 입금, 현재고, 이번, 수입, 계획"),
                    Field::new("뺄 값", Kind::Number, "실적, 출고, 출금, 적정, 지난, 지출, 사용, 집행"),
                    Field::new("결과를 적을 열", Kind::New, "차이, 잔액, 잔여, 차액, 남은"),
                ]
            },
            steps: |f| pair(f, "차이", "{a}-{b}", "#,##0"),
            ..base
        },
        Template {
            id: "r_ratio",
            name: "비율·달성률 구하기",
            about: "{0}을 {1}으로 나눈 비율(%)을 {2}에 적습니다.",
            keywords: "나누기, 퍼센트, %, 진행률, 진척률, 구성비",
            fields: const {
                &[
                    Field::new("나눌 값 (실적)", Kind::Number, "실적, 이번, 완료, 사용, 집행, 매출, 지출"),
                    Field::new("기준 값 (목표)", Kind::Number, "목표, 지난, 전체, 예산, 계획, 합계"),
                    Field::new("결과를 적을 열", Kind::New, "달성률, 비율, 진행률, 집행률"),
                ]
            },
            steps: |f| pair(f, "비율", "IFERROR({a}/{b},\"\")", "0.0%"),
            ..base
        },
        Template {
            id: "r_growth",
            name: "증감률 구하기",
            about: "{0}에서 {1}으로 얼마나 늘거나 줄었는지(%)를 {2}에 적습니다.",
            keywords: "성장률, 전월 대비, 전년 대비, 증가율, 감소, 퍼센트",
            fields: const {
                &[
                    Field::new("지난 값", Kind::Number, "지난, 전월, 전년, 작년, 이전, 전기, 직전"),
                    Field::new("이번 값", Kind::Number, "이번, 당월, 금월, 올해, 금년, 당기, 현재"),
                    Field::new("결과를 적을 열", Kind::New, "증감률, 성장률, 전월 대비, 전년 대비"),
                ]
            },
            // 지난 값이 적자(음수)여도 늘었으면 +가 되게 한다.
            steps: |f| pair(f, "증감률", "IFERROR(({b}-{a})/ABS({a}),\"\")", "0.0%"),
            ..base
        },
        Template {
            id: "r_tax",
            name: "부가세와 합계금액 구하기",
            about: "{0}의 10%를 {1}에, 둘을 더한 합계금액을 그다음 열에 적습니다. 부가세의 원 미만은 버립니다.",
            keywords: "VAT, 세금, 세액, 공급가액, 공급대가, 10%",
            fields: const {
                &[Field::new("공급가액 열", Kind::Number, "공급가액, 금액, 판매금액, 매출, 가액"), Field::new("부가세를 적을 열", Kind::New, "부가세, 세액, 부가가치세, VAT").wide()]
            },
            steps: |f| {
                let (a, tax) = (cell(f, 0), cell(f, 1));
                let total = f.blank_named(None, "합계금액, 총액, 합계, 청구").filter(|c| *c != f.get(1));
                let total = total.unwrap_or_else(|| f.next_to(None, &f.get(1)));
                let mut v = fill(f, &f.get(1), "부가세", &unless_blank(f, &[&a], &format!("ROUNDDOWN({a}*0.1,0)")), "#,##0");
                v.extend(fill(f, &total, "합계금액", &unless_blank(f, &[&a], &format!("{a}+{tax}")), "#,##0"));
                v
            },
            ..base
        },
        Template {
            id: "r_if",
            name: "조건에 따라 글자 넣기",
            about: "{0}이 조건({2} {1})에 맞으면 {3}, 아니면 {4} 글자를 {5}에 적습니다.",
            keywords: "IF, 만약, 판정, 합격, 불합격, 구분, 표시",
            fields: const {
                &[
                    Field::new("견줄 열", Kind::Any, "점수, 이번, 금액, 실적, 재고, 수량, 상태"),
                    Field::new("조건", Kind::Choice, "이상, 초과, 이하, 미만, 같음, 같지 않음, 포함"),
                    Field::new("기준 값", Kind::Text, "60"),
                    Field::new("맞으면 적을 글자", Kind::Text, "합격"),
                    Field::new("아니면 적을 글자", Kind::Text, "불합격").optional(),
                    Field::new("결과를 적을 열", Kind::New, "판정, 결과, 구분, 등급, 비고"),
                ]
            },
            steps: |f| {
                let (a, v) = (cell(f, 0), constant(&f.get(2)));
                let test = match f.value(1) {
                    "초과" => format!("{a}>{v}"),
                    "이하" => format!("{a}<={v}"),
                    "미만" => format!("{a}<{v}"),
                    "같음" => format!("{a}={v}"),
                    "같지 않음" => format!("{a}<>{v}"),
                    "포함" => {
                        // Excel의 SEARCH는 *와 ?를 '아무 글자'로 본다.
                        let find = if f.value(2).contains(['*', '?', '~']) { "FIND" } else { "SEARCH" };
                        format!("ISNUMBER({find}({},{}))", quoted(f.get(2).trim()), text(f, 0))
                    }
                    _ => format!("{a}>={v}"),
                };
                let body = format!("IF({test},{},{})", quoted(&f.get(3)), quoted(&f.get(4)));
                fill(f, &f.get(5), "판정", &unless_blank(f, &[&a], &body), "")
            },
            ..base
        },
        Template {
            id: "r_grade",
            name: "등급 매기기",
            about: "{0}이 어느 기준({1}) 이상인지 보고 등급({2})을 {3}에 적습니다.",
            keywords: "학점, 평가, 구간, 수우미양가, ABC, 여러 조건, IFS",
            fields: const {
                &[
                    Field::new("견줄 열", Kind::Number, VALUES),
                    Field::new("기준 값 (쉼표로 나눠서)", Kind::Text, "90, 80, 70, 60"),
                    Field::new("등급 이름 (하나 더 많게)", Kind::Text, "A, B, C, D, F"),
                    Field::new("결과를 적을 열", Kind::New, "등급, 학점, 평가, 구분"),
                ]
            },
            steps: |f| {
                let a = cell(f, 0);
                let (mut limits, mut names) = (list(&f.get(1)), list(&f.get(2)));
                // 작은 값부터 적었으면 뒤집는다.
                let n = |s: &String| loose::number(s).unwrap_or(0.0);
                if limits.first().map(n) < limits.last().map(n) {
                    limits.reverse();
                    names.reverse();
                }
                let rest = names.get(limits.len()).map_or("\"\"".into(), |s| quoted(s));
                let body = limits.iter().enumerate().rev().fold(rest, |rest, (i, v)| {
                    format!("IF({a}>={},{},{rest})", constant(v), quoted(names.get(i).map_or("", String::as_str)))
                });
                fill(f, &f.get(3), "등급", &unless_blank(f, &[&a], &body), "")
            },
            ..base
        },
        Template {
            id: "r_rank",
            name: "순위 매기기",
            about: "{0}의 순위를 {2}에 적습니다. 1위는 {1}이고, 값이 같으면 순위도 같습니다.",
            keywords: "등수, 석차, RANK, 랭킹",
            fields: const {
                &[
                    Field::new("순위를 매길 열", Kind::Number, VALUES),
                    Field::new("1위", Kind::Choice, "가장 큰 값, 가장 작은 값"),
                    Field::new("결과를 적을 열", Kind::New, "순위, 등수, 석차"),
                ]
            },
            steps: |f| {
                let (a, all) = (cell(f, 0), whole(f, &f.get(0)));
                let up = f.value(1) == "가장 작은 값";
                let mut body = format!("RANK({a},{all},{})", u8::from(up));
                // 소계까지 세면 순위가 밀린다.
                for (t, name) in &f.subtotals() {
                    body += &format!("-COUNTIFS({},{},{all},\"{}\"&{a})", whole(f, t), quoted(&literal(name)), if up { "<" } else { ">" });
                }
                fill(f, &f.get(2), "순위", &unless_blank(f, &[&a], &body), "0")
            },
            ..base
        },
        Template {
            id: "r_running",
            name: "누적 합계 구하기",
            about: "{0}을 위에서부터 차례로 더한 누계를 {1}에 적습니다.",
            keywords: "누계, 누적, 잔액",
            fields: const { &[Field::new("더할 열", Kind::Number, "금액, 매출, 실적, 이번, 수량, Amount, Sales"), Field::new("결과를 적을 열", Kind::New, "누계, 누적, 누적 합계")] },
            steps: |f| {
                let range = so_far(f, &f.get(0));
                let sum = but_totals(f).map_or(format!("SUM({range})"), |but| format!("SUMIFS({range}{but})"));
                fill(f, &f.get(1), "누계", &unless_blank(f, &[&cell(f, 0)], &sum), "#,##0")
            },
            ..base
        },
        Template {
            id: "r_round",
            name: "절사·반올림",
            about: "{0}을 {1}해 {2}까지 남긴 값을 {3}에 적습니다.",
            keywords: "버림, 올림, 원 단위, 십원, 소수점, ROUND, 단수",
            fields: const {
                &[
                    Field::new("맞출 열", Kind::Number, "금액, 단가, 매출, 급여, 가격, 비율"),
                    Field::new("방법", Kind::Choice, "버림, 반올림, 올림"),
                    Field::new("남길 자리", Kind::Choice, "1원, *10원, 100원, 1000원, 소수 첫째 자리, 소수 둘째 자리"),
                    Field::new("결과를 적을 열", Kind::New, "절사, 반올림, 절사금액"),
                ]
            },
            steps: |f| {
                let name = match f.value(1) {
                    "반올림" => "ROUND",
                    "올림" => "ROUNDUP",
                    _ => "ROUNDDOWN",
                };
                let (digits, format) = match f.value(2) {
                    "1원" => (0, "#,##0"),
                    "100원" => (-2, "#,##0"),
                    "1000원" => (-3, "#,##0"),
                    "소수 첫째 자리" => (1, "#,##0.0"),
                    "소수 둘째 자리" => (2, "#,##0.00"),
                    _ => (-1, "#,##0"),
                };
                let a = cell(f, 0);
                fill(f, &f.get(3), &format!("{} {}", f.short(0), f.value(1)), &unless_blank(f, &[&a], &format!("{name}({a},{digits})")), format)
            },
            ..base
        },
        Template {
            id: "r_split",
            name: "글자 나누기",
            about: "{0}의 글자를 {1} 기호에서 나누어 {2}부터 차례로 적습니다.",
            keywords: "텍스트 나누기, 분리, 쪼개기, 주소, 구분 기호, SPLIT",
            fields: const {
                &[
                    Field::new("나눌 열", Kind::Name, "주소, 분류, 카테고리, 규격, 내용, Address"),
                    Field::new("나눌 기호", Kind::Separator, "").of(0),
                    Field::new("결과를 적을 첫 열", Kind::New, "").wide(),
                ]
            },
            steps: |f| {
                let sep = separator(f.value(1));
                // `서울(강남)`을 여는 괄호에서 나누면 닫는 괄호도 지운다.
                let a = if sep.trim() == "(" { format!("SUBSTITUTE({},\")\",\"\")", text(f, 0)) } else { text(f, 0) };
                // 기호마다 빈칸 200개를 넣고 200자씩 잘라 낸다.
                let piece = |k: usize| {
                    let body = format!("TRIM(MID(SUBSTITUTE(TRIM({a}),{},REPT(\" \",200)),{},200))", quoted(&literal(sep)), k * 200 + 1);
                    fill(f, &next_col(&f.get(2), k), &format!("{} {}", f.short(0), k + 1), &unless_blank(f, &[&cell(f, 0)], &body), "")
                };
                (0..f.pieces(0, sep)).flat_map(piece).collect()
            },
            ..base
        },
        Template {
            id: "r_join",
            name: "두 열의 글자 합치기",
            about: "{0}과 {1}을 이어 붙여 {3}에 적습니다.",
            keywords: "이어 붙이기, 연결, 결합, CONCATENATE, 병합",
            fields: const {
                &[
                    Field::new("앞에 올 열", Kind::Name, "시도, 부서, 소속, 이름, 성명, 성"),
                    Field::new("뒤에 올 열", Kind::Name, "시군구, 직급, 직위, 주소, 이름, 상세"),
                    Field::new("사이에 넣을 글자", Kind::Text, "공백").optional(),
                    Field::new("결과를 적을 열", Kind::New, "합친 글자, 전체"),
                ]
            },
            steps: |f| {
                let (a, b) = (cell(f, 0), cell(f, 1));
                // 날짜는 빈칸이면 TEXT가 1900년을 적으므로 빈칸인지 먼저 본다.
                let part = |i: usize, c: &str| if f.day(i) { format!("IF({c}=\"\",\"\",{})", text(f, i)) } else { c.to_string() };
                let sep = quoted(&literal(separator(f.value(2))));
                // 한쪽이 비면 사이에 넣을 글자도 넣지 않는다.
                let body = format!("{}&IF(OR({a}=\"\",{b}=\"\"),\"\",{sep})&{}", part(0, &a), part(1, &b));
                fill(f, &f.get(3), "합친 글자", &unless_blank(f, &[], &body), "")
            },
            ..base
        },
        Template {
            id: "r_cut",
            name: "앞뒤 몇 글자만 뽑기",
            about: "{0}의 글자를 {1} {2}글자만 뽑아 {3}에 적습니다.",
            keywords: "자르기, 앞자리, 뒷자리, LEFT, RIGHT, 추출",
            fields: const {
                &[
                    Field::new("뽑을 열", Kind::Name, "코드, 번호, 전화, 계좌, Code"),
                    Field::new("어디서", Kind::Choice, "앞에서, 뒤에서"),
                    Field::new("글자 수", Kind::Count, "4"),
                    Field::new("결과를 적을 열", Kind::New, ""),
                ]
            },
            steps: |f| {
                let n = f.value(2);
                let (name, side) = if f.value(1) == "뒤에서" { ("RIGHT", "뒤") } else { ("LEFT", "앞") };
                let body = unless_blank(f, &[&cell(f, 0)], &format!("{name}({},{n})", text(f, 0)));
                fill(f, &f.get(3), &format!("{} {side} {n}글자", f.short(0)), &body, "")
            },
            ..base
        },
        Template {
            id: "r_hyphen",
            name: "번호에 하이픈(-) 넣기",
            about: "{0}을 {1} 모양으로 맞춰 {2}에 적습니다. 01012345678 → 010-1234-5678",
            keywords: "전화번호 형식, 휴대폰, 사업자등록번호, 주민등록번호, 대시, 자릿수, 0 사라짐",
            fields: const {
                &[
                    Field::new("번호가 든 열", Kind::Name, "전화, 휴대폰, 핸드폰, 연락처, 사업자, 주민, Phone, Tel"),
                    Field::new("모양", Kind::Choice, "*전화번호|전화|휴대폰|핸드폰|연락처, 사업자등록번호|사업자, 주민등록번호|주민").of(0),
                    Field::new("결과를 적을 열", Kind::New, ""),
                ]
            },
            steps: |f| {
                let a = cell(f, 0);
                // 숫자로 바꿨다가 자릿수에 맞춰 적으면 사라진 맨 앞의 0도 돌아온다.
                let n = format!("SUBSTITUTE(SUBSTITUTE({a},\"-\",\"\"),\" \",\"\")*1");
                let format = match f.value(1) {
                    "사업자등록번호" => "\"000-00-00000\"".into(),
                    "주민등록번호" => "\"000000-0000000\"".into(),
                    // 0505-123-4567, 010, 02(서울), 031, 1588 차례로 가린다.
                    _ => format!(
                        "IF({n}>=10^10,\"0000-0000-0000\",IF({n}>=10^9,\"000-0000-0000\",IF(AND({n}>=2*10^8,{n}<3*10^8),\"00-0000-0000\",IF({n}>=10^8,\"000-000-0000\",IF({n}>=2*10^7,\"00-000-0000\",\"0000-0000\")))))"
                    ),
                };
                // 숫자가 아닌 글자가 섞여 있으면 그대로 둔다.
                let body = unless_blank(f, &[&a], &format!("IFERROR(TEXT({n},{format}),{a})"));
                fill(f, &f.get(2), &format!("{} (하이픈)", f.short(0)), &body, "")
            },
            ..base
        },
        Template {
            id: "r_mask",
            name: "개인정보 가리기",
            about: "{0}의 일부를 *로 가려 {2}에 적습니다.",
            keywords: "마스킹, 별표, 주민번호, 전화번호, 이름, 비공개, 숨기기",
            hint: "원래 열은 그대로 남습니다. 파일을 보내기 전에 원래 열을 지우고, 가린 열은 값만 복사해 두세요.",
            fields: const {
                &[
                    Field::new("가릴 열", Kind::Name, "주민, 전화, 휴대폰, 연락처, 계좌, 카드, 이메일, 성명, 이름"),
                    Field::new("내용", Kind::Choice, "주민등록번호|주민, 전화번호|전화|휴대폰|핸드폰|연락처, 이름|성명|성함, 이메일|메일|Email, *계좌·카드번호|계좌|카드").of(0),
                    Field::new("결과를 적을 열", Kind::New, ""),
                ]
            },
            steps: |f| {
                let a = cell(f, 0);
                let body = match f.value(1) {
                    "주민등록번호" => format!("LEFT({a},LEN({a})-6)&\"******\""),
                    // 하이픈이 없으면 앞 세 자리와 뒤 네 자리를 남긴다.
                    "전화번호" => format!("IF(ISNUMBER(FIND(\"-\",{a})),LEFT({a},FIND(\"-\",{a}))&\"****\"&RIGHT({a},5),LEFT({a},3)&\"****\"&RIGHT({a},4))"),
                    "이름" => format!("LEFT({a},1)&REPT(\"*\",MAX(LEN({a})-2,1))&IF(LEN({a})>2,RIGHT({a},1),\"\")"),
                    "이메일" => format!("IFERROR(LEFT({a},MIN(2,FIND(\"@\",{a})-1))&\"***\"&MID({a},FIND(\"@\",{a}),99),LEFT({a},2)&\"***\")"),
                    _ => format!("LEFT({a},4)&REPT(\"*\",MAX(LEN({a})-8,4))&RIGHT({a},4)"),
                };
                fill(f, &f.get(2), &format!("{} (가림)", f.short(0)), &unless_blank(f, &[&a], &body), "")
            },
            ..base
        },
        Template {
            id: "r_resident",
            name: "주민번호로 나이·성별 구하기",
            about: "{0}에서 구한 {1}: {2}에 적습니다.",
            keywords: "주민등록번호, 생년월일, 만 나이, 성별, 남녀, 생일",
            fields: const {
                &[
                    Field::new("주민등록번호 열", Kind::Name, "주민, 생년월일, 등록번호"),
                    Field::new("구할 것", Kind::Choice, "만 나이, 생년월일, 성별"),
                    Field::new("결과를 적을 열", Kind::New, "나이, 생년월일, 성별, 연령"),
                ]
            },
            steps: |f| {
                let a = cell(f, 0);
                // 숫자로 저장되어 앞의 0이 사라진 것은 13자리로 되돌린다.
                let id = format!("IF(ISNUMBER({a}),TEXT({a},\"0000000000000\"),SUBSTITUTE({a},\"-\",\"\"))");
                let part = |at: u8, n: u8| format!("MID({id},{at},{n})");
                let century = format!("IF(ISNUMBER(FIND({},\"3478\")),2000,1900)", part(7, 1));
                let birth = format!("DATE({}+{century},{},{})", part(1, 2), part(3, 2), part(5, 2));
                let (body, format) = match f.value(1) {
                    "생년월일" => (birth, "yyyy-mm-dd"),
                    "성별" => (format!("IF(LEN({id})<7,\"\",IF(MOD({},2)=1,\"남\",\"여\"))", part(7, 1)), ""),
                    _ => (format!("DATEDIF({birth},TODAY(),\"Y\")"), "0"),
                };
                let (col, title, body) = (f.get(2), f.value(1), unless_blank(f, &[&a], &format!("IFERROR({body},\"\")")));
                fill(f, &col, title, &body, format)
            },
            ..base
        },
        Template {
            id: "r_repeat",
            name: "중복 표시하기",
            about: "{0}의 값이 두 번 이상 나오면 {1}에 '중복'이라고 적습니다. 지우지 않습니다.",
            keywords: "겹치는, 두 번, COUNTIF, 확인, 검사",
            fields: const {
                &[Field::new("살펴볼 열", Kind::Name, "이메일, 전화, 휴대폰, 주민, 사번, 코드, 번호, 이름, 성명, 거래처"), Field::new("결과를 적을 열", Kind::New, "중복, 확인")]
            },
            steps: |f| {
                let (a, all) = (cell(f, 0), whole(f, &f.get(0)));
                // COUNTIF가 잘못 세는 글자가 있으면 한 칸씩 견준다. 행이 많으면 COUNTIF가 빠르다.
                let count = if f.odd(None, &f.get(0)) { format!("SUMPRODUCT(--({all}={a}))") } else { format!("COUNTIF({all},{a})") };
                let body = format!("IF({count}>1,\"중복\",\"\")");
                fill(f, &f.get(1), "중복", &unless_blank(f, &[&a], &body), "")
            },
            ..base
        },
        Template {
            id: "r_day_part",
            name: "날짜에서 연월·요일 뽑기",
            about: "{0}의 {1}만 뽑아 {2}에 적습니다. 월별이나 요일별로 묶을 때 씁니다.",
            keywords: "년, 월, 분기, 요일, 주말, YEAR, MONTH, WEEKDAY",
            fields: const {
                &[Field::new("날짜 열", Kind::Date, DAYS), Field::new("뽑을 것", Kind::Choice, "연월, 연도, 월, 일, 분기, 요일"), Field::new("결과를 적을 열", Kind::New, "연월, 월, 분기, 요일")]
            },
            steps: |f| {
                let a = cell(f, 0);
                let (body, number) = match f.value(1) {
                    "연도" => (format!("YEAR({a})"), true),
                    "월" => (format!("MONTH({a})"), true),
                    "일" => (format!("DAY({a})"), true),
                    "분기" => (format!("ROUNDUP(MONTH({a})/3,0)&\"분기\""), false),
                    "요일" => (format!("CHOOSE(WEEKDAY({a}),\"일\",\"월\",\"화\",\"수\",\"목\",\"금\",\"토\")"), false),
                    _ => (format!("TEXT({a},\"yyyy-mm\")"), false),
                };
                let (col, title, body) = (f.get(2), f.value(1), unless_blank(f, &[&a], &body));
                fill(f, &col, title, &body, if number { "0" } else { "" })
            },
            ..base
        },
        Template {
            id: "r_between",
            name: "두 날짜 사이 구하기",
            about: "{0}부터 {1}까지 걸린 기간({2})을 {3}에 적습니다.",
            keywords: "소요일, 경과, 기간, 일수, 근무일, 영업일, 주말 제외, NETWORKDAYS, DATEDIF",
            fields: const {
                &[
                    Field::new("시작 날짜 열", Kind::Date, "시작, 입고, 주문, 접수, 입사, 계약, 등록, 출발, 날짜, 일자"),
                    Field::new("끝 날짜 열", Kind::Date, "종료, 완료, 출고, 배송, 납품, 처리, 퇴사, 만기, 도착"),
                    Field::new("단위", Kind::Choice, "일, 개월, 년, 근무일(토·일 제외)"),
                    Field::new("결과를 적을 열", Kind::New, "소요, 기간, 일수, 걸린"),
                ]
            },
            steps: |f| {
                let (a, b, unit) = (cell(f, 0), cell(f, 1), f.value(2));
                let body = match unit {
                    "개월" => format!("IFERROR(DATEDIF({a},{b},\"M\"),\"\")"),
                    "년" => format!("IFERROR(DATEDIF({a},{b},\"Y\"),\"\")"),
                    "일" => format!("INT({b})-INT({a})"),
                    _ => format!("NETWORKDAYS({a},{b})"),
                };
                let title = if unit == "일" { "걸린 날" } else { unit.split('(').next().unwrap_or(unit) };
                fill(f, &f.get(3), title, &unless_blank(f, &[&a, &b], &body), "0")
            },
            sample: orders,
            ..base
        },
        Template {
            id: "r_age",
            name: "나이·근속연수 구하기",
            about: "{0}부터 오늘까지 지난 기간({1})을 {2}에 적습니다. 파일을 열 때마다 오늘 날짜로 다시 계산합니다.",
            keywords: "만 나이, 근속, 경력, 개월 수, 지난 날수, DATEDIF",
            fields: const {
                &[
                    Field::new("시작 날짜 열", Kind::Date, "생년월일, 생일, 입사, 시작, 가입, 개설, 계약, 날짜, 일자"),
                    Field::new("단위", Kind::Choice, "년, 년과 개월, 개월, 일"),
                    Field::new("결과를 적을 열", Kind::New, "나이, 근속, 경력, 기간"),
                ]
            },
            steps: |f| {
                let a = cell(f, 0);
                let part = |unit: &str| format!("DATEDIF({a},TODAY(),\"{unit}\")");
                let body = match f.value(1) {
                    "년과 개월" => format!("{}&\"년 \"&{}&\"개월\"", part("Y"), part("YM")),
                    "개월" => part("M"),
                    "일" => part("D"),
                    _ => part("Y"),
                };
                let title = match () {
                    _ if f.named(None, &f.get(0), "생년, 생일") => "나이",
                    _ if f.named(None, &f.get(0), "입사") => "근속 기간",
                    _ => "지난 기간",
                };
                // 아직 오지 않은 날짜면 비워 둔다.
                fill(f, &f.get(2), title, &unless_blank(f, &[&a], &format!("IFERROR({body},\"\")")), "0")
            },
            ..base
        },
        Template {
            id: "r_left",
            name: "남은 날짜(D-day) 구하기",
            about: "오늘부터 {0}까지 며칠 남았는지를 {1}에 적습니다. 파일을 열 때마다 다시 계산합니다.",
            keywords: "디데이, 마감, 납기, 기한, 만기, TODAY",
            fields: const {
                &[Field::new("마감 날짜 열", Kind::Date, "마감, 납기, 기한, 만기, 종료, 예정, 완료일, 날짜, 일자"), Field::new("결과를 적을 열", Kind::New, "남은 날, 남은 일수, D-day")]
            },
            steps: |f| {
                let a = cell(f, 0);
                fill(f, &f.get(1), "남은 날", &unless_blank(f, &[&a], &format!("INT({a})-TODAY()")), "\"D-\"0;0\"일 지남\";\"오늘\"")
            },
            ..base
        },
        Template {
            id: "r_later",
            name: "며칠·몇 달 뒤 날짜 구하기",
            about: "{0}에서 {1}{2} 뒤의 날짜를 {3}에 적습니다. 만기일이나 다음 점검일에 씁니다.",
            keywords: "만기일, 만료일, 더하기, 개월 뒤, 예정일, EDATE",
            fields: const {
                &[
                    Field::new("기준 날짜 열", Kind::Date, "계약, 시작, 입사, 구입, 발행, 날짜, 일자"),
                    Field::new("얼마나 뒤", Kind::Count, "30"),
                    Field::new("단위", Kind::Choice, "일, 개월, 년"),
                    Field::new("결과를 적을 열", Kind::New, "만기, 만료, 예정, 마감, 다음"),
                ]
            },
            steps: |f| {
                let (a, n, unit) = (cell(f, 0), f.value(1), f.value(2));
                let body = match unit {
                    "개월" => format!("EDATE({a},{n})"),
                    "년" => format!("EDATE({a},{n}*12)"),
                    _ => format!("{a}+{n}"),
                };
                fill(f, &f.get(3), &format!("{n}{unit} 뒤"), &unless_blank(f, &[&a], &body), "yyyy-mm-dd")
            },
            ..base
        },
    ]
}

/// `col`에서 `n`칸 오른쪽 열
fn next_col(col: &str, n: usize) -> String {
    num_to_col(col_to_num(col).unwrap_or(1) + n as u32)
}

#[cfg(test)]
mod tests {
    use super::*;
    use crate::codegen::{Lang, generate};
    use crate::fit::{after_steps, blank_sheet, sample_sheets};
    use crate::preview::SheetPreview;
    use crate::{store, validate};

    fn made(id: &str, sheet: &SheetPreview, set: &[(usize, &str)]) -> (Vec<Step>, String) {
        let t = all_recipes().into_iter().find(|t| t.id == id).unwrap();
        let mut f = t.fit(vec![sheet.clone()], Some(0));
        for (i, v) in set {
            let v = f.accept(*i, v).unwrap_or_else(|| panic!("{id}: {v}"));
            f.set(*i, v);
        }
        assert_eq!(f.missing(), [""; 0], "{id}");
        let m = t.fitted(&f);
        (m.steps, m.description)
    }

    fn after(s: SheetPreview, steps: &[Step]) -> SheetPreview {
        after_steps(vec![s], Some(0), steps).0.remove(0)
    }

    fn formulas(steps: &[Step]) -> Vec<String> {
        let one = |s: &Step| match &s.action {
            Action::SetFormula { target, formula, .. } => Some(format!("{} {formula}", target.range)),
            _ => None,
        };
        steps.iter().filter_map(one).collect()
    }

    #[test]
    fn recipes_work_on_their_sample() {
        for t in all_recipes() {
            let p = t.to_project();
            let issues = validate::check(&p, Some(t.fit_sample().book()));
            assert!(issues.is_empty(), "{}: {issues:?}", t.id);
            assert_eq!(store::from_json(&store::to_json(&p).unwrap()).unwrap(), p);
            for lang in [Lang::Vba, Lang::Gas] {
                assert!(generate(&p, lang).code.len() > 100);
            }
            let about = t.summary();
            assert!(!about.contains(['{', '}']) && !about.contains("고르지 않음"), "{}: {about}", t.id);
            assert_eq!(GROUPS.iter().filter(|(_, ids)| ids.contains(&t.id)).count(), 1, "{}", t.id);
            assert!(!t.to_macro().steps.is_empty() && t.fit_sample().overwrites(&t.to_macro().steps).is_empty(), "{}", t.id);
        }
    }

    #[test]
    fn formulas_follow_the_chosen_columns() {
        let mut s = sample_sheets(&sample()).remove(0);
        let f = |id, set: &[(usize, &str)]| formulas(&made(id, &sample_sheets(&sample())[0], set).0);
        assert_eq!(f("r_times", &[]), ["K2:K =IF(OR(F2=\"\",G2=\"\"),\"\",F2*G2)"]);
        assert_eq!(f("r_if", &[(0, "h"), (1, "미만"), (2, "1,000원"), (3, "부족 {!}"), (4, "")]), ["K2:K =IF(H2=\"\",\"\",IF(H2<1000,\"부족 {{!}}\",\"\"))"]);
        assert_eq!(f("r_rank", &[]), ["K2:K =IF(J2=\"\",\"\",RANK(J2,$J$2:$J,0))"]);
        // 표 가운데에 소계가 있으면 비우고 세지 않는다.
        let mut sub = sample_sheets(&sample()).remove(0);
        let line = |name: &str| [vec![name.to_string()], vec![String::new(); 8], vec!["300".to_string()]].concat();
        sub.rows.insert(3, line("소계"));
        assert_eq!(formulas(&made("r_rank", &sub, &[]).0), ["K2:K =IF(OR(J2=\"\",RIGHT($A2,2)=\"소계\"),\"\",RANK(J2,$J$2:$J,0)-COUNTIFS($A$2:$A,\"*소계\",$J$2:$J,\">\"&J2))"]);
        // COUNTIF가 잘못 세는 글자가 어디에든 있으면 하나씩 견준다.
        assert_eq!(f("r_repeat", &[(0, "A")]), ["K2:K =IF(A2=\"\",\"\",IF(COUNTIF($A$2:$A,A2)>1,\"중복\",\"\"))"]);
        let mut odd = sample_sheets(&sample()).remove(0);
        odd.see(5000, 0, "10~20kg", true);
        assert_eq!(formulas(&made("r_repeat", &odd, &[(0, "A")]).0), ["K2:K =IF(A2=\"\",\"\",IF(SUMPRODUCT(--($A$2:$A=A2))>1,\"중복\",\"\"))"]);
        // 단가와 첫 열은 더하지 않는다.
        let total = made("r_total", &sample_sheets(&sample())[0], &[]);
        assert!(matches!(&total.0[0].action, Action::TotalRow { columns, header: true, .. } if columns == "F, H, I"), "{}", total.1);
        assert!(f("r_if", &[(0, "D"), (1, "이상"), (2, "2024.1.1")])[0].contains("IF(D2>=DATE(2024,1,1),"));
        assert!(f("r_if", &[(0, "E"), (1, "포함"), (2, "서\"울")])[0].contains("ISNUMBER(SEARCH(\"서\"\"울\",E2))"));
        assert_eq!(f("r_sum", &[(0, "F, H, I")]), ["K2:K =IF(COUNT(F2,H2:I2)=0,\"\",SUM(F2,H2:I2))"]);
        // 기호와 조각 수는 값을 보고 정한다.
        assert_eq!(f("r_split", &[]).iter().map(|s| s.split(' ').next().unwrap()).collect::<Vec<_>>(), ["K2:K", "L2:L", "M2:M"]);
        // 내용은 고른 열의 제목을 따른다.
        for (col, part) in [("A", "REPT(\"*\",MAX(LEN(A2)-2,1))"), ("B", "LEN(B2)-6"), ("C", "FIND(\"-\",C2)")] {
            assert!(f("r_mask", &[(0, col)])[0].contains(part), "{col}");
        }

        // 앞에서 만든 열을 이어서 쓰고, 그 열에 겹쳐 쓰지 않는다.
        let first = made("r_times", &s, &[]).0;
        let again = made("r_times", &after(s.clone(), &first), &[]).0;
        assert!(matches!(&again[0].action, Action::SetFormula { target, title, .. } if target.range == "L2:L" && title == "금액 2"));
        s = after(s, &first);
        let (tax, about) = made("r_tax", &s, &[]);
        assert_eq!(about, "금액(K열)의 10%를 L열에, 둘을 더한 합계금액을 그다음 열에 적습니다. 부가세의 원 미만은 버립니다.");
        assert_eq!(formulas(&tax).iter().map(|f| f.split(' ').next().unwrap()).collect::<Vec<_>>(), ["L2:L", "M2:M"]);
        // 다른 시트로 옮겨 간 뒤에 넣은 것은 세지 않는다.
        let away = [vec![Action::ActivateSheet { sheet: SheetRef::named("집계") }.into()], tax].concat();
        let (all, shown) = after_steps(vec![s.clone()], Some(0), &away);
        assert_eq!((all[0].total_cols, all[1].name.as_str(), shown), (s.total_cols, "집계", Some(1)));
    }

    #[test]
    fn columns_can_be_chosen_without_a_file() {
        let t = all_recipes().into_iter().find(|t| t.id == "r_times").unwrap();
        let f = t.fit(vec![blank_sheet()], None);
        assert_eq!((f.missing().len(), f.choices(0).len()), (3, 26));
        let (steps, about) = made("r_times", &blank_sheet(), &[(0, "C"), (1, "D"), (2, "E")]);
        assert_eq!(about, "C열과 D열을 곱해 E열에 적습니다. 수량 × 단가처럼 씁니다.");
        assert_eq!(formulas(&steps), ["E2:E =IF(OR(C2=\"\",D2=\"\"),\"\",C2*D2)"]);
        // 다음 계산은 만든 열의 옆 칸에 넣는다.
        let f = t.fit(vec![after(blank_sheet(), &steps)], None);
        assert_eq!(f.value(2), "F");
        for bad in [(0, "가"), (2, "1")] {
            assert_eq!(f.accept(bad.0, bad.1), None);
        }
    }
}
