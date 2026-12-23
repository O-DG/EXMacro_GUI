//! 매크로 모음(프로젝트) → 매크로 → 블록 데이터 모델. `.exmacro` 파일은 이 구조의 JSON이다.

use serde::{Deserialize, Serialize};

pub const FORMAT_VERSION: u32 = 1;

#[derive(Debug, Clone, PartialEq, Serialize, Deserialize)]
pub struct Project {
    pub version: u32,
    pub name: String,
    pub macros: Vec<Macro>,
    #[serde(default)]
    pub google: GoogleLink,
}

/// 구글시트 연결 정보. 한 번 만든 스크립트를 다시 쓰기 위해 저장한다.
#[derive(Debug, Clone, Default, PartialEq, Serialize, Deserialize)]
pub struct GoogleLink {
    #[serde(default)]
    pub sheet_url: String,
    #[serde(default)]
    pub script_id: String,
}

#[derive(Debug, Clone, PartialEq, Serialize, Deserialize)]
pub struct Macro {
    pub name: String,
    #[serde(default)]
    pub description: String,
    pub steps: Vec<Step>,
}

#[derive(Debug, Clone, PartialEq, Serialize, Deserialize)]
pub struct Step {
    #[serde(default = "yes", skip_serializing_if = "is_true")]
    pub enabled: bool,
    #[serde(flatten)]
    pub action: Action,
}

fn yes() -> bool {
    true
}
fn is_true(b: &bool) -> bool {
    *b
}

impl From<Action> for Step {
    fn from(action: Action) -> Self {
        Step { enabled: true, action }
    }
}

#[derive(Debug, Clone, Default, PartialEq, Serialize, Deserialize)]
#[serde(tag = "at", content = "name", rename_all = "snake_case")]
pub enum SheetRef {
    #[default]
    Current,
    Named(String),
}

impl SheetRef {
    pub fn named(s: &str) -> Self {
        SheetRef::Named(s.into())
    }
}

#[derive(Debug, Clone, Default, PartialEq, Serialize, Deserialize)]
pub struct Target {
    #[serde(default)]
    pub sheet: SheetRef,
    pub range: String,
}

impl Target {
    pub fn cur(range: &str) -> Self {
        Target { sheet: SheetRef::Current, range: range.into() }
    }
    pub fn on(sheet: &str, range: &str) -> Self {
        Target { sheet: SheetRef::named(sheet), range: range.into() }
    }
}

#[derive(Debug, Clone, PartialEq, Serialize, Deserialize)]
#[serde(tag = "type", content = "value", rename_all = "snake_case")]
pub enum Value {
    /// `{변수}` 치환을 지원하는 글자
    Text(String),
    /// 숫자(입력 그대로 보관하고 검사는 따로 한다)
    Number(String),
    Cell(Target),
    /// 행 반복 중 현재 행의 열
    RowCell(String),
    Var(String),
    RowNumber,
    Today,
    Now,
}

impl Value {
    pub fn text(s: &str) -> Self {
        Value::Text(s.into())
    }
    pub fn num(s: &str) -> Self {
        Value::Number(s.into())
    }
    pub fn var(s: &str) -> Self {
        Value::Var(s.into())
    }
}

/// 선택 목록용 열거형: 직렬화 이름, 화면 이름, 전체 목록을 한 번에 정의한다.
macro_rules! choices {
    ($(#[$m:meta])* $name:ident { $($var:ident = $label:literal),+ $(,)? }) => {
        $(#[$m])*
        #[derive(Debug, Clone, Copy, PartialEq, Eq, Serialize, Deserialize)]
        #[serde(rename_all = "snake_case")]
        pub enum $name { $($var),+ }
        impl $name {
            pub const ALL: &'static [$name] = &[$($name::$var),+];
            pub fn label(self) -> &'static str {
                match self { $($name::$var => $label),+ }
            }
        }
    };
}

choices!(ClearWhat { Contents = "내용만", Formats = "서식만", All = "내용과 서식" });
choices!(CopyMode { All = "전부", Values = "값만", Formats = "서식만" });
choices!(CmpOp {
    Eq = "같음", Ne = "같지 않음", Gt = "보다 큼", Ge = "크거나 같음", Lt = "보다 작음", Le = "작거나 같음",
    Contains = "포함", NotContains = "포함하지 않음", StartsWith = "로 시작", Empty = "비어 있음", NotEmpty = "비어 있지 않음",
});
choices!(MathOp { Add = "더하기 (+)", Sub = "빼기 (−)", Mul = "곱하기 (×)", Div = "나누기 (÷)", Join = "글자 이어 붙이기" });
choices!(AggFunc { Sum = "합계", Count = "개수", Average = "평균", Max = "최댓값", Min = "최솟값" });
choices!(TextOp { Trim = "앞뒤 공백 제거", Upper = "대문자로", Lower = "소문자로", ToNumber = "숫자로 변환" });
choices!(Align { Keep = "그대로", Left = "왼쪽", Center = "가운데", Right = "오른쪽" });
choices!(RowOrCol { Row = "행", Col = "열" });
choices!(InsDel { Insert = "삽입", Delete = "삭제" });
choices!(IfExists { Keep = "그대로 사용", Clear = "내용을 비우고 사용", Error = "오류로 중단" });
choices!(ChartKind { Column = "세로 막대", Bar = "가로 막대", Line = "꺾은선", Pie = "원형" });

impl CmpOp {
    pub fn needs_right(self) -> bool {
        !matches!(self, CmpOp::Empty | CmpOp::NotEmpty)
    }
}

#[derive(Debug, Clone, PartialEq, Serialize, Deserialize)]
pub struct Condition {
    pub left: Value,
    pub op: CmpOp,
    pub right: Value,
}

#[derive(Debug, Clone, PartialEq, Serialize, Deserialize)]
#[serde(default)]
pub struct Format {
    pub bold: Option<bool>,
    pub italic: Option<bool>,
    pub font_size: Option<u32>,
    pub font_color: Option<[u8; 3]>,
    pub fill: Option<[u8; 3]>,
    pub align: Align,
    pub number_format: String,
    pub border: bool,
}

impl Default for Format {
    fn default() -> Self {
        Format {
            bold: None,
            italic: None,
            font_size: None,
            font_color: None,
            fill: None,
            align: Align::Keep,
            number_format: String::new(),
            border: false,
        }
    }
}

#[derive(Debug, Clone, PartialEq, Serialize, Deserialize)]
#[serde(tag = "action", rename_all = "snake_case")]
pub enum Action {
    // 셀
    SetValue { target: Target, value: Value },
    SetFormula { target: Target, formula: String },
    Clear { target: Target, what: ClearWhat },
    Copy { from: Target, to: Target, mode: CopyMode },
    Replace { target: Target, find: String, with: String, whole_cell: bool, match_case: bool },
    TextTransform { target: Target, op: TextOp },
    // 서식
    Format { target: Target, format: Format },
    AutoFit { target: Target },
    Highlight { target: Target, column: String, op: CmpOp, value: String, fill: [u8; 3] },
    // 데이터
    Sort { target: Target, column: String, ascending: bool, header: bool },
    RemoveDuplicates { target: Target, columns: String, header: bool },
    DeleteEmptyRows { target: Target },
    Filter { target: Target, column: String, op: CmpOp, value: String },
    GroupSummary { source: Target, key: String, value: String, func: AggFunc, header: bool, dest: Target },
    Chart { source: Target, kind: ChartKind, title: String, at: String },
    // 시트
    AddSheet { name: String, if_exists: IfExists },
    CopySheet { from: SheetRef, name: String },
    RenameSheet { sheet: SheetRef, name: String },
    DeleteSheet { name: String },
    ActivateSheet { sheet: SheetRef },
    MergeSheets { dest: String, header: bool },
    SplitByColumn { source: Target, column: String, prefix: String },
    RowsCols { sheet: SheetRef, op: InsDel, axis: RowOrCol, at: String, count: u32 },
    // 흐름
    ForEachRow { sheet: SheetRef, start_row: u32, key_column: String, bottom_up: bool, body: Vec<Step> },
    ForEachSheet { exclude: String, body: Vec<Step> },
    Repeat { count: Value, var: String, body: Vec<Step> },
    If { cond: Condition, then: Vec<Step>, otherwise: Vec<Step> },
    Stop,
    // 변수
    SetVar { name: String, value: Value },
    Calc { name: String, a: Value, op: MathOp, b: Value },
    RangeStat { name: String, func: AggFunc, target: Target },
    // 대화
    Message { text: String },
    Ask { name: String, prompt: String, default: String },
    Confirm { text: String },
    // 기타
    ExportPdf { sheet: SheetRef, file_name: String },
    Note { text: String },
    Custom { vba: String, gas: String },
}

#[derive(Debug, Clone, Copy, PartialEq, Eq)]
pub enum Category {
    Cell,
    Style,
    Data,
    Sheet,
    Flow,
    Var,
    Dialog,
    Etc,
}

impl Category {
    pub const ALL: &'static [Category] = &[
        Category::Cell,
        Category::Style,
        Category::Data,
        Category::Sheet,
        Category::Flow,
        Category::Var,
        Category::Dialog,
        Category::Etc,
    ];
    pub fn label(self) -> &'static str {
        match self {
            Category::Cell => "셀 값",
            Category::Style => "서식",
            Category::Data => "데이터 정리",
            Category::Sheet => "시트와 행·열",
            Category::Flow => "반복과 조건",
            Category::Var => "변수와 계산",
            Category::Dialog => "메시지와 입력",
            Category::Etc => "내보내기·기타",
        }
    }
}

impl Action {
    /// 팔레트에 보일 블록의 기본값 목록
    pub fn palette() -> Vec<Action> {
        use Action::*;
        let t = Target::cur;
        let empty = String::new;
        vec![
            SetValue { target: t("A1"), value: Value::text("") },
            SetFormula { target: t("D2:D"), formula: "=B2*C2".into() },
            Clear { target: t("A2:D"), what: ClearWhat::Contents },
            Copy { from: t("A1:D10"), to: t("F1"), mode: CopyMode::All },
            Replace { target: t("*"), find: empty(), with: empty(), whole_cell: false, match_case: false },
            TextTransform { target: t("*"), op: TextOp::Trim },
            Format { target: t("A1:D1"), format: self::Format { bold: Some(true), ..Default::default() } },
            AutoFit { target: t("*") },
            Highlight { target: t("A2:D"), column: "D".into(), op: CmpOp::Lt, value: "10".into(), fill: [255, 224, 178] },
            Sort { target: t("*"), column: "A".into(), ascending: true, header: true },
            RemoveDuplicates { target: t("*"), columns: "A".into(), header: true },
            DeleteEmptyRows { target: t("*") },
            Filter { target: t("*"), column: "A".into(), op: CmpOp::NotEmpty, value: empty() },
            GroupSummary {
                source: t("*"),
                key: "A".into(),
                value: "B".into(),
                func: AggFunc::Sum,
                header: true,
                dest: Target::on("집계", "A1"),
            },
            Chart { source: t("A1:B10"), kind: ChartKind::Column, title: empty(), at: "D2".into() },
            AddSheet { name: "새 시트".into(), if_exists: IfExists::Keep },
            CopySheet { from: SheetRef::Current, name: "사본".into() },
            RenameSheet { sheet: SheetRef::Current, name: "새 이름".into() },
            DeleteSheet { name: empty() },
            ActivateSheet { sheet: SheetRef::named("Sheet1") },
            MergeSheets { dest: "통합".into(), header: true },
            SplitByColumn { source: t("*"), column: "A".into(), prefix: "분리_".into() },
            RowsCols { sheet: SheetRef::Current, op: InsDel::Insert, axis: RowOrCol::Row, at: "2".into(), count: 1 },
            ForEachRow { sheet: SheetRef::Current, start_row: 2, key_column: "A".into(), bottom_up: false, body: vec![] },
            ForEachSheet { exclude: empty(), body: vec![] },
            Repeat { count: Value::num("10"), var: "번호".into(), body: vec![] },
            If {
                cond: Condition { left: Value::Cell(t("A1")), op: CmpOp::Eq, right: Value::text("") },
                then: vec![],
                otherwise: vec![],
            },
            Stop,
            SetVar { name: "값".into(), value: Value::num("0") },
            Calc { name: "결과".into(), a: Value::num("0"), op: MathOp::Add, b: Value::num("0") },
            RangeStat { name: "합계".into(), func: AggFunc::Sum, target: t("B2:B") },
            Message { text: "작업이 끝났습니다.".into() },
            Ask { name: "입력값".into(), prompt: "값을 입력하세요.".into(), default: empty() },
            Confirm { text: "계속할까요?".into() },
            ExportPdf { sheet: SheetRef::Current, file_name: "보고서_{오늘}".into() },
            Note { text: empty() },
            Custom { vba: empty(), gas: empty() },
        ]
    }

    pub fn title(&self) -> &'static str {
        use Action::*;
        match self {
            SetValue { .. } => "값 넣기",
            SetFormula { .. } => "수식 넣기",
            Clear { .. } => "지우기",
            Copy { .. } => "복사하기",
            Replace { .. } => "찾아 바꾸기",
            TextTransform { .. } => "글자 다듬기",
            Format { .. } => "서식 지정",
            AutoFit { .. } => "열 너비 자동 맞춤",
            Highlight { .. } => "조건부 강조",
            Sort { .. } => "정렬",
            RemoveDuplicates { .. } => "중복 행 제거",
            DeleteEmptyRows { .. } => "빈 행 삭제",
            Filter { .. } => "필터",
            GroupSummary { .. } => "항목별 집계",
            Chart { .. } => "차트 만들기",
            AddSheet { .. } => "시트 추가",
            CopySheet { .. } => "시트 복사",
            RenameSheet { .. } => "시트 이름 변경",
            DeleteSheet { .. } => "시트 삭제",
            ActivateSheet { .. } => "시트로 이동",
            MergeSheets { .. } => "모든 시트 합치기",
            SplitByColumn { .. } => "열 값별로 시트 나누기",
            RowsCols { .. } => "행·열 삽입/삭제",
            ForEachRow { .. } => "각 행마다 반복",
            ForEachSheet { .. } => "각 시트마다 반복",
            Repeat { .. } => "횟수만큼 반복",
            If { .. } => "만약 ~라면",
            Stop => "매크로 끝내기",
            SetVar { .. } => "변수에 저장",
            Calc { .. } => "계산하기",
            RangeStat { .. } => "범위 통계 구하기",
            Message { .. } => "메시지 보이기",
            Ask { .. } => "값 물어보기",
            Confirm { .. } => "계속할지 묻기",
            ExportPdf { .. } => "PDF로 저장",
            Note { .. } => "메모",
            Custom { .. } => "직접 작성한 코드",
        }
    }

    pub fn category(&self) -> Category {
        use Action::*;
        match self {
            SetValue { .. } | SetFormula { .. } | Clear { .. } | Copy { .. } | Replace { .. } | TextTransform { .. } => {
                Category::Cell
            }
            Format { .. } | AutoFit { .. } | Highlight { .. } => Category::Style,
            Sort { .. } | RemoveDuplicates { .. } | DeleteEmptyRows { .. } | Filter { .. } | GroupSummary { .. }
            | Chart { .. } => Category::Data,
            AddSheet { .. } | CopySheet { .. } | RenameSheet { .. } | DeleteSheet { .. } | ActivateSheet { .. }
            | MergeSheets { .. } | SplitByColumn { .. } | RowsCols { .. } => Category::Sheet,
            ForEachRow { .. } | ForEachSheet { .. } | Repeat { .. } | If { .. } | Stop => Category::Flow,
            SetVar { .. } | Calc { .. } | RangeStat { .. } => Category::Var,
            Message { .. } | Ask { .. } | Confirm { .. } => Category::Dialog,
            ExportPdf { .. } | Note { .. } | Custom { .. } => Category::Etc,
        }
    }

    /// 하위 블록 목록: (이름, 목록)
    pub fn bodies(&self) -> Vec<(&'static str, &Vec<Step>)> {
        match self {
            Action::ForEachRow { body, .. } | Action::ForEachSheet { body, .. } | Action::Repeat { body, .. } => {
                vec![("반복할 작업", body)]
            }
            Action::If { then, otherwise, .. } => vec![("맞으면", then), ("아니면", otherwise)],
            _ => vec![],
        }
    }

    pub fn body_mut(&mut self, slot: usize) -> Option<&mut Vec<Step>> {
        match (self, slot) {
            (
                Action::ForEachRow { body, .. } | Action::ForEachSheet { body, .. } | Action::Repeat { body, .. },
                0,
            ) => Some(body),
            (Action::If { then, .. }, 0) => Some(then),
            (Action::If { otherwise, .. }, 1) => Some(otherwise),
            _ => None,
        }
    }

    /// 한 줄로 읽히는 설명
    pub fn summary(&self) -> String {
        use Action::*;
        let q = |s: &str| if s.is_empty() { "(빈 값)".to_string() } else { format!("\"{s}\"") };
        match self {
            SetValue { target, value } => format!("{} ← {}", target.label(), value.label()),
            SetFormula { target, formula } => format!("{} ← {}", target.label(), formula),
            Clear { target, what } => format!("{}의 {} 지우기", target.label(), what.label()),
            Copy { from, to, mode } => format!("{} → {} ({})", from.label(), to.label(), mode.label()),
            Replace { target, find, with, .. } => format!("{}에서 {}을(를) {}(으)로", target.label(), q(find), q(with)),
            TextTransform { target, op } => format!("{}: {}", target.label(), op.label()),
            Format { target, format } => format!("{}: {}", target.label(), format.label()),
            AutoFit { target } => target.label(),
            Highlight { target, column, op, value, .. } => {
                let col = if column.is_empty() { "각 셀".into() } else { format!("{column}열") };
                format!("{}에서 {}이(가) {}", target.label(), col, op.phrase(value))
            }
            Sort { target, column, ascending, .. } => {
                format!("{}을(를) {column}열 {}", target.label(), if *ascending { "오름차순" } else { "내림차순" })
            }
            RemoveDuplicates { target, columns, .. } => format!("{}에서 {columns}열이 같은 행", target.label()),
            DeleteEmptyRows { target } => target.label(),
            Filter { target, column, op, value } => {
                format!("{}에서 {column}열이 {}", target.label(), op.phrase(value))
            }
            GroupSummary { source, key, value, func, dest, .. } => {
                format!("{}의 {key}열별 {value}열 {} → {}", source.label(), func.label(), dest.label())
            }
            Chart { source, kind, at, .. } => format!("{} → {at}에 {} 차트", source.label(), kind.label()),
            AddSheet { name, if_exists } => format!("{} (이미 있으면 {})", q(name), if_exists.label()),
            CopySheet { from, name } => format!("{} → {}", from.label(), q(name)),
            RenameSheet { sheet, name } => format!("{} → {}", sheet.label(), q(name)),
            DeleteSheet { name } => q(name),
            ActivateSheet { sheet } => sheet.label(),
            MergeSheets { dest, .. } => format!("모든 시트 → {}", q(dest)),
            SplitByColumn { source, column, prefix } => {
                format!("{}을(를) {column}열 값별로 \"{prefix}…\" 시트에", source.label())
            }
            RowsCols { sheet, op, axis, at, count } => {
                format!("{} {at}{}부터 {count}개 {}", sheet.label(), axis.label(), op.label())
            }
            ForEachRow { sheet, start_row, key_column, bottom_up, .. } => format!(
                "{} {start_row}행부터 {key_column}열의 마지막 데이터까지{}",
                sheet.label(),
                if *bottom_up { " (아래에서 위로)" } else { "" }
            ),
            ForEachSheet { exclude, .. } if exclude.trim().is_empty() => "모든 시트".into(),
            ForEachSheet { exclude, .. } => format!("{exclude} 제외"),
            Repeat { count, var, .. } => format!("{}번 (순번 변수: {var})", count.label()),
            If { cond, .. } => {
                let right = if cond.op.needs_right() { cond.right.label() } else { String::new() };
                format!("{}이(가) {right} {}", cond.left.label(), cond.op.label())
            }
            Stop => "여기서 바로 종료".into(),
            SetVar { name, value } => format!("{name} = {}", value.label()),
            Calc { name, a, op, b } => format!("{name} = {} {} {}", a.label(), op.sign(), b.label()),
            RangeStat { name, func, target } => format!("{name} = {}의 {}", target.label(), func.label()),
            Message { text } | Confirm { text } => q(text),
            Ask { name, prompt, .. } => format!("{name} ← {}", q(prompt)),
            ExportPdf { sheet, file_name } => format!("{} → {file_name}.pdf", sheet.label()),
            Note { text } => text.clone(),
            Custom { vba, gas } => {
                format!("VBA {}줄 / Apps Script {}줄", vba.lines().count(), gas.lines().count())
            }
        }
    }
}

impl CmpOp {
    fn phrase(self, value: &str) -> String {
        if self.needs_right() { format!("\"{value}\" {}", self.label()) } else { self.label().into() }
    }
}

impl MathOp {
    pub fn sign(self) -> &'static str {
        match self {
            MathOp::Add => "+",
            MathOp::Sub => "−",
            MathOp::Mul => "×",
            MathOp::Div => "÷",
            MathOp::Join => "&",
        }
    }
}

impl SheetRef {
    pub fn label(&self) -> String {
        match self {
            SheetRef::Current => "현재 시트".into(),
            SheetRef::Named(n) => format!("'{n}' 시트"),
        }
    }
}

impl Target {
    pub fn label(&self) -> String {
        let r = if self.range.trim() == "*" { "전체 데이터" } else { &self.range };
        match &self.sheet {
            SheetRef::Current => r.to_string(),
            SheetRef::Named(n) => format!("{n}!{r}"),
        }
    }
}

impl Value {
    pub fn label(&self) -> String {
        match self {
            Value::Text(s) => format!("\"{s}\""),
            Value::Number(s) => s.clone(),
            Value::Cell(t) => format!("{} 셀", t.label()),
            Value::RowCell(c) => format!("현재 행의 {c}열"),
            Value::Var(v) => format!("변수 {v}"),
            Value::RowNumber => "현재 행 번호".into(),
            Value::Today => "오늘 날짜".into(),
            Value::Now => "현재 시각".into(),
        }
    }
}

impl Format {
    pub fn label(&self) -> String {
        let mut v = Vec::new();
        if let Some(b) = self.bold {
            v.push(if b { "굵게".into() } else { "굵게 해제".to_string() });
        }
        if let Some(b) = self.italic {
            v.push(if b { "기울임".into() } else { "기울임 해제".to_string() });
        }
        if let Some(s) = self.font_size {
            v.push(format!("{s}pt"));
        }
        if self.font_color.is_some() {
            v.push("글자색".into());
        }
        if self.fill.is_some() {
            v.push("배경색".into());
        }
        if self.align != Align::Keep {
            v.push(format!("{} 맞춤", self.align.label()));
        }
        if !self.number_format.is_empty() {
            v.push(format!("표시 형식 {}", self.number_format));
        }
        if self.border {
            v.push("테두리".into());
        }
        if v.is_empty() { "(선택한 서식 없음)".into() } else { v.join(", ") }
    }
}

impl Default for Project {
    fn default() -> Self {
        Project {
            version: FORMAT_VERSION,
            name: "새 매크로 모음".into(),
            macros: vec![Macro { name: "매크로1".into(), description: String::new(), steps: vec![] }],
            google: GoogleLink::default(),
        }
    }
}

/// 사용한 변수 이름을 처음 나온 순서로 모은다.
pub fn declared_vars(steps: &[Step], out: &mut Vec<String>) {
    for s in steps {
        let name = match &s.action {
            Action::SetVar { name, .. }
            | Action::Calc { name, .. }
            | Action::RangeStat { name, .. }
            | Action::Ask { name, .. } => Some(name),
            Action::Repeat { var, .. } => Some(var),
            _ => None,
        };
        if let Some(n) = name {
            let n = n.trim();
            if !n.is_empty() && !out.iter().any(|o| o == n) {
                out.push(n.to_string());
            }
        }
        for (_, b) in s.action.bodies() {
            declared_vars(b, out);
        }
    }
}
