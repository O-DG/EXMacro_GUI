//! 선택한 블록의 설정 화면

use eframe::egui::containers::menu::{MenuButton, MenuConfig};
use eframe::egui::{self, ComboBox, DragValue, PopupCloseBehavior, RichText, TextEdit, Ui};
use super::widgets::{check, labeled, long_list, pick_from, radio, soft};
use exmacro::addr;
use exmacro::fit;
use exmacro::model::*;
use exmacro::preview::{MAX_VALUES, Preview, SheetPreview};
use exmacro::template_text::literal;

const HAND: egui::CursorIcon = egui::CursorIcon::PointingHand;

/// 입력을 돕는 주변 정보
pub struct Env<'a> {
    pub vars: &'a [String],
    /// 연결한 파일과, 그 가운데 화면에 보이는 시트의 번호
    pub preview: Option<&'a Preview>,
    pub shown: usize,
    /// 미리보기에서 끌어 고른 범위
    pub picked: Option<&'a str>,
    /// '각 행마다 반복' 안이면 반복하는 범위
    pub row: Option<Target>,
}

/// (열 문자, 제목)
type Headers = Vec<(String, String)>;

impl Env<'_> {
    fn sheets(&self) -> Vec<&str> {
        self.preview.iter().flat_map(|p| p.sheet_names()).collect()
    }

    fn sheet(&self, s: &SheetRef) -> Option<&SheetPreview> {
        self.preview.and_then(|p| match s {
            SheetRef::Current => p.sheets.get(self.shown),
            SheetRef::Named(n) => p.sheets.iter().find(|s| s.name.to_lowercase() == n.trim().to_lowercase()),
        })
    }

    /// 범위에 든 열과 그 제목. `titled`면 범위의 첫 행이, 아니면 바로 윗행이 제목이다.
    fn headers(&self, t: &Target, titled: bool) -> Headers {
        let all = addr::RangeSpec { col1: 1, row1: 1, col2: None, row2: None };
        let span = addr::parse_range(&t.range).unwrap_or(all);
        let title = if titled { span.row1 } else { span.row1.saturating_sub(1).max(1) };
        let row = self.sheet(&t.sheet).and_then(|s| s.rows.get(title as usize - 1)).into_iter().flatten();
        (1..).zip(row).filter(|(c, _)| span.contains_col(*c)).map(|(c, h)| (addr::num_to_col(c), h.clone())).collect()
    }

    /// 범위의 `col`열(비면 모든 열)에 든 서로 다른 값
    fn values(&self, t: &Target, col: &str) -> Vec<String> {
        let Some((s, at)) = self.sheet(&t.sheet).zip(addr::parse_range(&t.range)) else { return vec![] };
        let cols = addr::col_to_num(col.trim()).map_or(at.col1..=at.col2.unwrap_or(s.total_cols as u32), |c| c..=c);
        let mut list: Vec<String> = vec![];
        for v in cols.filter_map(|c| fit::values_of(s, &t.range, c as usize - 1)).flat_map(|v| v.list) {
            let v = v.trim().to_string();
            if list.len() < MAX_VALUES && !list.contains(&v) {
                list.push(v);
            }
        }
        list
    }
}

fn row(ui: &mut Ui, label: &str, add: impl FnOnce(&mut Ui)) {
    labeled(ui, 84.0, label, add);
}

fn text(ui: &mut Ui, s: &mut String, hint: &str) -> egui::Id {
    ui.add(TextEdit::singleline(s).hint_text(hint.to_string()).desired_width(f32::INFINITY)).id
}

fn choice<T: Copy + PartialEq + std::fmt::Debug>(ui: &mut Ui, id: &str, v: &mut T, all: &[T], label: fn(T) -> &'static str) {
    let combo = ComboBox::from_id_salt(id).selected_text(label(*v)).width(ui.available_width().min(220.0)).show_ui(ui, |ui| {
        for &o in all {
            ui.selectable_value(v, o, label(o));
        }
    });
    combo.response.on_hover_cursor(HAND);
}

/// `{변수}`를 골라 입력칸(`field`)의 커서 자리에 넣는 단추
fn insert_token(ui: &mut Ui, s: &mut String, field: egui::Id, env: &Env) {
    let mut token = None;
    ui.menu_button("+ 변수", |ui| {
        let mut add = |ui: &mut Ui, label: &str, t: String| {
            if ui.button(label).clicked() {
                token = Some(t);
                ui.close();
            }
        };
        let row = env.row.as_ref().map(|t| {
            let l = env.headers(t, true);
            if l.is_empty() { vec![("A".into(), String::new())] } else { l }
        });
        // `format`은 토큰에 붙일 표시 형식
        let mut values = |ui: &mut Ui, format: &str| {
            long_list(ui, |ui| {
                for v in env.vars {
                    add(ui, v, format!("{{{v}{format}}}"));
                }
                for (c, h) in row.iter().flatten() {
                    add(ui, &format!("현재 행의 {c}열 {h}"), format!("{{열:{c}{format}}}"));
                }
            });
        };
        if !env.vars.is_empty() || row.is_some() {
            values(ui, "");
            ui.menu_button("숫자에 쉼표 넣기", |ui| values(ui, ":#,##0"));
            ui.separator();
        }
        if row.is_some() {
            add(ui, "현재 행 번호", "{행}".into());
        }
        ui.menu_button("오늘 날짜", |ui| {
            let now = chrono::Local::now();
            for (f, t) in [
                ("%Y-%m-%d", "{오늘}"),
                ("%Y년 %-m월 %-d일", "{오늘:yyyy년 m월 d일}"),
                ("%Y년 %-m월", "{오늘:yyyy년 m월}"),
                ("%-m월", "{오늘:m월}"),
                ("%Y%m%d", "{오늘:yyyymmdd}"),
            ] {
                add(ui, &now.format(f).to_string(), t.into());
            }
        });
        add(ui, "현재 시각", "{지금:hh:mm}".into());
        add(ui, "현재 시트 이름", "{시트}".into());
    });
    if let Some(t) = token {
        let state = TextEdit::load_state(ui.ctx(), field);
        let at = state.and_then(|s| Some(s.cursor.char_range()?.primary.index.0));
        let at = at.and_then(|n| s.char_indices().nth(n)).map_or(s.len(), |(i, _)| i);
        s.insert_str(at, &t);
    }
}

fn token_text(ui: &mut Ui, label: &str, s: &mut String, env: &Env, multi: bool) {
    row(ui, label, |ui| {
        let field = if multi {
            ui.add(TextEdit::multiline(s).desired_rows(2).desired_width(f32::INFINITY)).id
        } else {
            text(ui, s, "")
        };
        insert_token(ui, s, field, env);
    });
}

/// `t`의 `col`열과 견줄 값. 그 열에 있는 값에서 고를 수도 있다.
fn compared_text(ui: &mut Ui, s: &mut String, env: &Env, t: &Target, col: &str) {
    let field = text(ui, s, "");
    ui.horizontal(|ui| {
        if env.sheet(&t.sheet).is_some()
            && let Some(v) = pick_from(ui, "values", "있는 값에서 선택", || env.values(t, col).into_iter().map(|v| (literal(&v), v)).collect())
        {
            *s = v;
        }
        insert_token(ui, s, field, env);
    });
}

fn sheet_combo(ui: &mut Ui, id: &str, s: &mut String, env: &Env) {
    let sheets = env.sheets();
    ui.horizontal(|ui| {
        let w = if sheets.is_empty() { ui.available_width() } else { ui.available_width() - 60.0 };
        ui.add(TextEdit::singleline(s).hint_text("시트 이름").desired_width(w));
        if !sheets.is_empty()
            && let Some(n) = pick_from(ui, id, "선택", || sheets.iter().map(|n| (literal(n), n.to_string())).collect())
        {
            *s = n;
        }
    });
}

/// 쉼표로 나눠 적는, 뺄 시트들
fn except(ui: &mut Ui, exclude: &mut String, env: &Env) {
    row(ui, "제외할 시트", |ui| {
        let sheets = env.sheets();
        ui.horizontal(|ui| {
            let w = if sheets.is_empty() { ui.available_width() } else { ui.available_width() - 60.0 };
            ui.add(TextEdit::singleline(exclude).hint_text("예: 안내, 설정").desired_width(w));
            if sheets.is_empty() {
                return;
            }
            let stay = MenuConfig::new().close_behavior(PopupCloseBehavior::CloseOnClickOutside);
            MenuButton::new("선택").config(stay).ui(ui, |ui| {
                long_list(ui, |ui| {
                    let mut names = split_names(exclude);
                    for n in sheets.iter().map(|n| literal(n)) {
                        if check(ui, &mut names.contains(&n), &n).changed() {
                            if names.contains(&n) { names.retain(|x| *x != n) } else { names.push(n) }
                            *exclude = join_names(&names);
                        }
                    }
                });
            });
        });
    });
}

fn sheet_ref(ui: &mut Ui, id: &str, label: &str, s: &mut SheetRef, env: &Env) {
    row(ui, label, |ui| {
        let mut named = matches!(s, SheetRef::Named(_));
        ui.horizontal(|ui| {
            radio(ui, &mut named, false, "현재 시트");
            radio(ui, &mut named, true, "이름으로 지정");
        });
        match (named, &*s) {
            (true, SheetRef::Current) => *s = SheetRef::named(&literal(env.sheets().first().unwrap_or(&""))),
            (false, SheetRef::Named(_)) => *s = SheetRef::Current,
            _ => {}
        }
        if let SheetRef::Named(n) = s {
            sheet_combo(ui, id, n, env);
        }
    });
}

fn range(ui: &mut Ui, label: &str, t: &mut Target, env: &Env) {
    row(ui, label, |ui| {
        let r = &mut t.range;
        text(ui, r, "예: A1, A2:D, * (전체)");
        ui.horizontal_wrapped(|ui| {
            // 표 위에 표 이름 따위가 있거나 옆에 다른 표가 있으면 표만 담는다.
            let near = addr::parse_range(r).map(|a| a.col1 as usize - 1);
            let table = env.sheet(&t.sheet).and_then(|s| fit::area(s, near)).map(|a| a.range).filter(|a| a != "*");
            let hint = table.as_ref().map_or("A1부터 마지막 데이터까지 (*)".into(), |a| format!("제목 행부터 표의 끝까지 ({a})"));
            if ui.button("전체 데이터").on_hover_text(hint).clicked() {
                *r = table.unwrap_or("*".into());
            }
            // B2:D10 → B2:D : 데이터가 늘어도 끝까지 처리한다.
            if let Some(s) = addr::parse_range(r).filter(|s| s.row2.is_some_and(|e| e > s.row1))
                && ui.button("끝 행까지").on_hover_text("데이터가 늘어나도 마지막 행까지 처리합니다").clicked()
                && let Some(c2) = s.col2
            {
                *r = format!("{}:{}", addr::cell_name(s.col1, s.row1), addr::num_to_col(c2));
            }
            if let Some(p) = env.picked {
                let shown = env.preview.and_then(|b| b.sheets.get(env.shown));
                if let Some(all) = shown.and_then(|s| fit::to_the_end(s, p))
                    && ui
                        .add(soft(&format!("선택한 열 {all}")))
                        .on_hover_text("다음에 행이 늘어나도 마지막 행까지 처리하고, 맨 아래의 합계 줄은 뺍니다")
                        .clicked()
                {
                    *r = all;
                }
                if ui.button(format!("선택 영역 {p}")).on_hover_text("아래 표에서 고른 범위를 그대로 넣습니다").clicked() {
                    *r = p.to_string();
                }
            }
            if env.row.is_some() && ui.button("현재 행").on_hover_text("반복 중인 행의 셀").clicked() {
                *r = "A{행}".into();
            }
        });
        // 범위가 나란히 놓인 표 가운데 하나에만 들어 있으면 나머지는 그대로 둔다고 알린다.
        let tables = env.sheet(&t.sheet).map(fit::areas).filter(|l| l.len() > 1).unwrap_or_default();
        if let Some(at) = addr::parse_range(r) {
            let mine = |a: &&fit::Area| a.first < at.col2.unwrap_or(u32::MAX) as usize && a.last + 1 >= at.col1 as usize;
            let others: Vec<String> = tables.iter().filter(|a| !mine(a)).map(fit::Area::cols).collect();
            if tables.len() == others.len() + 1 {
                ui.weak(format!("나란히 있는 {}열은 다른 표로 보고 건드리지 않습니다.", others.join(", ")));
            }
        }
    });
}

fn target(ui: &mut Ui, id: &str, label: &str, t: &mut Target, env: &Env) {
    sheet_ref(ui, id, if label == "범위" { "시트" } else { label }, &mut t.sheet, env);
    range(ui, "범위", t, env);
}

/// `many`면 `A, C`처럼 여러 열을 적을 수 있다.
fn column(ui: &mut Ui, id: &str, label: &str, c: &mut String, headers: &Headers, many: bool) {
    row(ui, label, |ui| {
        ui.horizontal(|ui| {
            ui.add(TextEdit::singleline(c).hint_text(if many { "A, C" } else { "A" }).desired_width(70.0));
            if headers.is_empty() {
                return;
            }
            if let Some(l) = pick_from(ui, id, "열 선택", || headers.iter().map(|(l, h)| (l, format!("{l}  {h}"))).collect()) {
                *c = if many && !c.trim().is_empty() && addr::parse_cols(c).is_some() { format!("{c}, {l}") } else { l.clone() };
            }
            let title = |l: &str| headers.iter().find(|(x, _)| x.eq_ignore_ascii_case(l.trim())).map(|(_, h)| h.as_str());
            let cols = addr::parse_cols(c).unwrap_or_default();
            let titles: Vec<&str> = cols.into_iter().filter_map(|c| title(&addr::num_to_col(c))).collect();
            ui.add(egui::Label::new(RichText::new(titles.join(", ")).weak()).truncate());
        });
    });
}

/// 합칠 표가 시작하는 행
fn table_top(ui: &mut Ui, start_row: &mut u32) {
    row(ui, "시작 행", |ui| {
        ui.add(DragValue::new(start_row).range(1..=addr::MAX_ROW))
            .on_hover_text("표 위에 표 이름이나 작성일이 있으면, 열 제목이 있는 행을 적습니다");
    });
}

/// 결과를 담을 변수. 비워도 된다.
fn count_var(ui: &mut Ui, label: &str, n: &mut String) {
    row(ui, label, |ui| {
        text(ui, n, "담지 않음");
    });
    ui.weak("변수 이름을 적으면 뒤의 블록에서 쓸 수 있습니다.");
}

const VALUE_KINDS: [&str; 8] =
    ["글자", "숫자", "셀 값", "변수", "오늘 날짜", "현재 시각", "현재 행의 열", "현재 행 번호"];

/// `like`는 이 값과 견줄, 반복하는 표의 열이다.
fn value(ui: &mut Ui, id: &str, label: &str, v: &mut Value, env: &Env, like: Option<&str>) {
    let cur = match v {
        Value::Text(_) => 0,
        Value::Number(_) => 1,
        Value::Cell(_) => 2,
        Value::Var(_) => 3,
        Value::Today => 4,
        Value::Now => 5,
        Value::RowCell(_) => 6,
        Value::RowNumber => 7,
    };
    row(ui, label, |ui| {
        let mut k = cur;
        let combo = ComboBox::from_id_salt((id, "kind")).selected_text(VALUE_KINDS[k]).show_ui(ui, |ui| {
            for (i, n) in VALUE_KINDS.iter().enumerate() {
                if i < 6 || env.row.is_some() {
                    ui.selectable_value(&mut k, i, *n);
                }
            }
        });
        combo.response.on_hover_cursor(HAND);
        if k != cur {
            // 글자와 숫자는 입력해 둔 내용을 이어서 쓴다.
            let old = match v {
                Value::Text(s) | Value::Number(s) => s.clone(),
                _ => String::new(),
            };
            *v = match k {
                0 => Value::Text(old),
                1 => Value::Number(if number(&old).is_some() { old } else { "0".into() }),
                2 => Value::Cell(Target::cur(env.picked.unwrap_or("A1"))),
                3 => Value::Var(env.vars.first().cloned().unwrap_or_default()),
                4 => Value::Today,
                5 => Value::Now,
                6 => Value::RowCell("A".into()),
                _ => Value::RowNumber,
            };
        }
        match v {
            Value::Text(s) => match (like, &env.row) {
                (Some(col), Some(t)) => compared_text(ui, s, env, t, col),
                _ => {
                    let field = text(ui, s, "내용");
                    insert_token(ui, s, field, env);
                }
            },
            Value::Number(s) => {
                text(ui, s, "0");
            }
            Value::Var(n) => var_pick(ui, id, n, env),
            _ => {}
        }
    });
    match v {
        Value::Cell(t) => target(ui, id, "시트", t, env),
        Value::RowCell(c) => {
            let headers = env.row.as_ref().map(|t| env.headers(t, true)).unwrap_or_default();
            column(ui, id, "열", c, &headers, false)
        }
        _ => {}
    }
}

fn var_pick(ui: &mut Ui, id: &str, n: &mut String, env: &Env) {
    if env.vars.is_empty() {
        ui.weak("앞에서 '변수에 저장' 블록을 먼저 넣으세요.");
        return;
    }
    let combo = ComboBox::from_id_salt((id, "var")).selected_text(n.as_str()).show_ui(ui, |ui| {
        for o in env.vars {
            ui.selectable_value(n, o.clone(), o);
        }
    });
    combo.response.on_hover_cursor(HAND);
}

fn var_name(ui: &mut Ui, n: &mut String) {
    row(ui, "변수 이름", |ui| {
        text(ui, n, "예: 합계");
    });
}

/// `t`의 `col`열에 거는 조건
fn compare(ui: &mut Ui, op: &mut CmpOp, v: &mut String, env: &Env, t: &Target, col: &str) {
    row(ui, "조건", |ui| choice(ui, "op", op, CmpOp::ALL, CmpOp::label));
    if op.needs_right() {
        row(ui, "비교 값", |ui| compared_text(ui, v, env, t, col));
    }
}

fn tri(ui: &mut Ui, label: &str, v: &mut Option<bool>) {
    let name = |v: Option<bool>| match v {
        None => "그대로",
        Some(true) => "켜기",
        Some(false) => "끄기",
    };
    row(ui, label, |ui| {
        ui.horizontal(|ui| {
            for o in [None, Some(true), Some(false)] {
                ui.selectable_value(v, o, name(o));
            }
        });
    });
}

fn opt_color(ui: &mut Ui, label: &str, c: &mut Option<[u8; 3]>, default: [u8; 3]) {
    row(ui, label, |ui| {
        ui.horizontal(|ui| {
            let mut on = c.is_some();
            check(ui, &mut on, "");
            match (on, c.is_some()) {
                (true, false) => *c = Some(default),
                (false, true) => *c = None,
                _ => {}
            }
            if let Some(c) = c {
                ui.color_edit_button_srgb(c).on_hover_cursor(HAND);
            }
        });
    });
}

fn format(ui: &mut Ui, f: &mut Format) {
    tri(ui, "굵게", &mut f.bold);
    tri(ui, "기울임", &mut f.italic);
    row(ui, "글자 크기", |ui| {
        ui.horizontal(|ui| {
            let mut on = f.font_size.is_some();
            check(ui, &mut on, "");
            match (on, f.font_size) {
                (true, None) => f.font_size = Some(11),
                (false, Some(_)) => f.font_size = None,
                _ => {}
            }
            if let Some(s) = &mut f.font_size {
                ui.add(DragValue::new(s).range(6..=72).suffix(" pt"));
            }
        });
    });
    opt_color(ui, "글자색", &mut f.font_color, [0, 0, 0]);
    opt_color(ui, "배경색", &mut f.fill, [255, 242, 204]);
    row(ui, "맞춤", |ui| choice(ui, "align", &mut f.align, Align::ALL, Align::label));
    number_format(ui, &mut f.number_format, &[("1,234", "#,##0"), ("0.0%", "0.0%"), ("날짜", "yyyy-mm-dd"), ("글자", "@")]);
    row(ui, "테두리", |ui| {
        check(ui, &mut f.border, "모든 칸에 얇은 선");
    });
}

fn number_format(ui: &mut Ui, f: &mut String, common: &[(&str, &str)]) {
    row(ui, "표시 형식", |ui| {
        text(ui, f, "바꾸지 않음");
        ui.horizontal_wrapped(|ui| {
            for (n, v) in common {
                if ui.button(*n).clicked() {
                    *f = v.to_string();
                }
            }
        });
    });
}

fn header_check(ui: &mut Ui, h: &mut bool) {
    row(ui, "", |ui| {
        check(ui, h, "첫 행은 제목");
    });
}

const FILE_PLACE: &str = "Excel: 문서와 같은 폴더 / 구글시트: 문서와 같은 드라이브 폴더. 같은 이름의 파일은 바뀝니다.";

pub fn edit(ui: &mut Ui, a: &mut Action, env: &Env) {
    match a {
        Action::SetValue { target: t, value: v } => {
            target(ui, "t", "범위", t, env);
            value(ui, "v", "넣을 값", v, env, None);
        }
        Action::SetFormula { target: t, formula, title, number_format: shown } => {
            target(ui, "t", "범위", t, env);
            token_text(ui, "수식", formula, env, false);
            ui.weak("여러 행에 넣으면 첫 행 기준 수식이 행마다 자동으로 바뀝니다. 자주 쓰는 계산은 왼쪽 '계산'에서 열만 골라 넣을 수 있습니다.");
            token_text(ui, "제목", title, env, false);
            ui.weak("범위 바로 위 칸에 적습니다. 새 열이면 왼쪽 열과 같은 모양으로 꾸밉니다. 필요 없으면 비워 두세요.");
            number_format(ui, shown, &[("1,234", "#,##0"), ("0.0%", "0.0%"), ("날짜", "yyyy-mm-dd")]);
        }
        Action::Clear { target: t, what } => {
            target(ui, "t", "범위", t, env);
            row(ui, "지울 것", |ui| choice(ui, "what", what, ClearWhat::ALL, ClearWhat::label));
        }
        Action::Copy { from, to, mode } => {
            ui.label(super::theme::bold("원본"));
            target(ui, "from", "범위", from, env);
            ui.label(super::theme::bold("붙여 넣을 곳 (왼쪽 위 셀)"));
            target(ui, "to", "범위", to, env);
            row(ui, "방식", |ui| choice(ui, "mode", mode, CopyMode::ALL, CopyMode::label));
        }
        Action::Replace { target: t, find, with, whole_cell, match_case } => {
            target(ui, "t", "범위", t, env);
            token_text(ui, "찾을 내용", find, env, false);
            token_text(ui, "바꿀 내용", with, env, false);
            row(ui, "", |ui| {
                check(ui, whole_cell, "셀 전체가 같을 때만");
                check(ui, match_case, "대소문자 구분");
            });
        }
        Action::TextTransform { target: t, op } => {
            target(ui, "t", "범위", t, env);
            row(ui, "작업", |ui| choice(ui, "op", op, TextOp::ALL, TextOp::label));
            match op {
                TextOp::ToNumber => {
                    ui.weak("1,200원, ₩1,200, (1,200), △1,200, 12%처럼 글자로 적힌 숫자를 바꿉니다. 알아볼 수 없는 글자는 그대로 둡니다.");
                }
                TextOp::ToDate => {
                    ui.weak("2026.1.5, 2026년 1월 5일, 26/1/5(월), 20260105처럼 적힌 날짜를 바꿉니다. 알아볼 수 없는 글자는 그대로 둡니다.");
                }
                _ => {}
            }
        }
        Action::Format { target: t, format: f } => {
            target(ui, "t", "범위", t, env);
            format(ui, f);
        }
        Action::AutoFit { target: t } | Action::DeleteEmptyRows { target: t } => {
            target(ui, "t", "범위", t, env)
        }
        Action::Highlight { target: t, column: c, op, value: v, fill } => {
            target(ui, "t", "범위", t, env);
            column(ui, "c", "검사할 열", c, &env.headers(t, false), false);
            ui.weak("열을 정하면 행 전체를, 비우면 셀마다 따로 강조합니다.");
            compare(ui, op, v, env, t, c);
            row(ui, "강조 색", |ui| {
                ui.color_edit_button_srgb(fill).on_hover_cursor(HAND);
            });
        }
        Action::Sort { target: t, column: c, ascending, header } => {
            target(ui, "t", "범위", t, env);
            column(ui, "c", "기준 열", c, &env.headers(t, *header), true);
            row(ui, "순서", |ui| {
                ui.horizontal(|ui| {
                    radio(ui, ascending, true, "오름차순");
                    radio(ui, ascending, false, "내림차순");
                });
            });
            header_check(ui, header);
        }
        Action::RemoveDuplicates { target: t, columns, header } => {
            target(ui, "t", "범위", t, env);
            column(ui, "c", "비교할 열", columns, &env.headers(t, *header), true);
            header_check(ui, header);
        }
        Action::Filter { target: t, column: c, op, value: v } => {
            target(ui, "t", "범위", t, env);
            column(ui, "c", "기준 열", c, &env.headers(t, true), false);
            compare(ui, op, v, env, t, c);
            ui.weak("화면에 보일 행만 고릅니다. 행을 옮기거나 지우려면 '조건에 맞는 행 옮기기·지우기'를 쓰세요.");
        }
        Action::FillBlanks { target: t, unmerge } => {
            target(ui, "t", "범위", t, env);
            row(ui, "", |ui| {
                check(ui, unmerge, "병합된 셀을 먼저 풀기");
            });
            ui.weak("빈칸마다 바로 위 칸의 값을 넣습니다. 범위의 첫 행은 그대로 둡니다.");
        }
        Action::MatchRows { source, column: c, op, value: v, what, dest, append, count } => {
            target(ui, "t", "범위", source, env);
            column(ui, "c", "기준 열", c, &env.headers(source, true), false);
            compare(ui, op, v, env, source, c);
            row(ui, "할 일", |ui| {
                ui.horizontal(|ui| {
                    for &o in RowsDo::ALL {
                        radio(ui, what, o, o.label());
                    }
                });
            });
            if *what != RowsDo::Delete {
                row(ui, "보낼 시트", |ui| sheet_combo(ui, "d", dest, env));
                row(ui, "", |ui| {
                    check(ui, append, "있던 내용 아래에 이어 붙이기");
                });
            }
            count_var(ui, "행 수 변수", count);
            ui.weak("범위의 첫 행은 제목으로 봅니다. 보낼 시트가 없으면 새로 만듭니다.");
        }
        Action::GroupSummary { source, key, value: v, func, header, dest, months, year } => {
            target(ui, "t", "범위", source, env);
            let headers = env.headers(source, *header);
            column(ui, "k", "묶을 열", key, &headers, false);
            column(ui, "v", "계산할 열", v, &headers, false);
            row(ui, "계산", |ui| choice(ui, "func", func, AggFunc::ALL, AggFunc::label));
            header_check(ui, header);
            column(ui, "m", "날짜 열", months, &headers, false);
            if months.trim().is_empty() {
                ui.weak("날짜 열을 고르면 1~12월로 나눈 표를 만듭니다. 비우면 나누지 않습니다.");
            } else {
                token_text(ui, "집계할 해", year, env, false);
                ui.weak("예: 2026. 비우면 모든 해를 더합니다.");
            }
            ui.label(super::theme::bold("결과를 적을 곳"));
            target(ui, "d", "범위", dest, env);
        }
        Action::TotalRow { target: t, columns, header } => {
            target(ui, "t", "범위", t, env);
            let headers = env.headers(t, *header);
            column(ui, "c", "더할 열", columns, &headers, true);
            header_check(ui, header);
            ui.weak("데이터 바로 아래에 '합계' 줄을 넣습니다. 합계 줄이 이미 있으면 그 줄을 고칩니다.");
        }
        Action::Chart { source, kind, title, at } => {
            target(ui, "t", "범위", source, env);
            row(ui, "종류", |ui| choice(ui, "kind", kind, ChartKind::ALL, ChartKind::label));
            token_text(ui, "제목", title, env, false);
            row(ui, "놓을 셀", |ui| {
                text(ui, at, "D2");
            });
        }
        Action::AddSheet { name, if_exists } => {
            token_text(ui, "시트 이름", name, env, false);
            row(ui, "이미 있으면", |ui| choice(ui, "ex", if_exists, IfExists::ALL, IfExists::label));
        }
        Action::CopySheet { from, name } => {
            sheet_ref(ui, "s", "원본", from, env);
            token_text(ui, "새 이름", name, env, false);
        }
        Action::RenameSheet { sheet, name } => {
            sheet_ref(ui, "s", "시트", sheet, env);
            token_text(ui, "새 이름", name, env, false);
        }
        Action::DeleteSheet { name } => {
            row(ui, "시트", |ui| sheet_combo(ui, "s", name, env));
            ui.weak("확인 없이 지웁니다. 필요하면 앞에 '계속할지 묻기'를 넣으세요.");
        }
        Action::ActivateSheet { sheet } => {
            sheet_ref(ui, "s", "시트", sheet, env);
            ui.weak("이 뒤의 '현재 시트'는 여기서 고른 시트가 됩니다.");
        }
        Action::MergeSheets { dest, header, start_row, exclude } => {
            token_text(ui, "모을 시트", dest, env, false);
            except(ui, exclude, env);
            header_check(ui, header);
            table_top(ui, start_row);
            ui.weak("제목이 같은 열끼리 맞춰 붙입니다. 모을 시트의 기존 내용은 지워집니다.");
        }
        Action::SplitByColumn { source, column: c, prefix } => {
            target(ui, "t", "범위", source, env);
            column(ui, "c", "기준 열", c, &env.headers(source, true), false);
            token_text(ui, "이름 앞글자", prefix, env, false);
            ui.weak("같은 이름의 시트가 있으면 비우고 다시 채웁니다.");
        }
        Action::RowsCols { sheet, op, axis, at, count } => {
            sheet_ref(ui, "s", "시트", sheet, env);
            row(ui, "작업", |ui| {
                ui.horizontal(|ui| {
                    for &o in InsDel::ALL {
                        radio(ui, op, o, o.label());
                    }
                    ui.separator();
                    for &o in RowOrCol::ALL {
                        if radio(ui, axis, o, o.label()).changed() {
                            *at = if o == RowOrCol::Row { "2".into() } else { "B".into() };
                        }
                    }
                });
            });
            row(ui, "위치", |ui| {
                text(ui, at, if *axis == RowOrCol::Row { "행 번호" } else { "열 문자" });
                if env.row.is_some() && *axis == RowOrCol::Row && ui.button("현재 행").clicked() {
                    *at = "{행}".into();
                }
            });
            row(ui, "개수", |ui| {
                ui.add(DragValue::new(count).range(1..=1000));
            });
        }
        Action::ForEachRow { sheet, start_row, key_column, bottom_up, .. } => {
            sheet_ref(ui, "s", "시트", sheet, env);
            row(ui, "시작 행", |ui| {
                ui.add(DragValue::new(start_row).range(1..=addr::MAX_ROW));
            });
            let table = Target { sheet: sheet.clone(), range: format!("A{start_row}:XFD") };
            column(ui, "k", "기준 열", key_column, &env.headers(&table, false), false);
            ui.weak("기준 열에서 데이터가 있는 마지막 행까지 반복합니다. 맨 아래의 합계 줄은 뺍니다.");
            row(ui, "", |ui| {
                check(ui, bottom_up, "아래에서 위로 (행을 지울 때 필요)");
            });
        }
        Action::ForEachSheet { exclude, .. } => {
            except(ui, exclude, env);
            ui.weak("안쪽 블록의 '현재 시트'가 차례로 바뀝니다.");
        }
        Action::Repeat { count, var, .. } => {
            value(ui, "n", "횟수", count, env, None);
            row(ui, "순번 변수", |ui| {
                text(ui, var, "예: 번호");
            });
        }
        Action::If { cond, .. } => {
            value(ui, "l", "왼쪽 값", &mut cond.left, env, None);
            row(ui, "비교", |ui| choice(ui, "op", &mut cond.op, CmpOp::ALL, CmpOp::label));
            if cond.op.needs_right() {
                let like = if let Value::RowCell(c) = &cond.left { Some(c.as_str()) } else { None };
                value(ui, "r", "오른쪽 값", &mut cond.right, env, like);
            }
        }
        Action::Stop => {
            ui.weak("여기까지 오면 매크로를 끝냅니다.");
        }
        Action::SetVar { name, value: v } => {
            var_name(ui, name);
            value(ui, "v", "저장할 값", v, env, None);
        }
        Action::Calc { name, a, op, b } => {
            var_name(ui, name);
            value(ui, "a", "왼쪽", a, env, None);
            row(ui, "계산", |ui| choice(ui, "op", op, MathOp::ALL, MathOp::label));
            value(ui, "b", "오른쪽", b, env, None);
        }
        Action::RangeStat { name, func, target: t } => {
            var_name(ui, name);
            row(ui, "계산", |ui| choice(ui, "func", func, AggFunc::ALL, AggFunc::label));
            target(ui, "t", "범위", t, env);
        }
        Action::Message { text: t } | Action::Confirm { text: t } => token_text(ui, "내용", t, env, true),
        Action::Ask { name, prompt, default } => {
            token_text(ui, "질문", prompt, env, true);
            token_text(ui, "기본값", default, env, false);
            var_name(ui, name);
            ui.weak("입력한 값이 이 변수에 저장됩니다. 취소하면 매크로를 끝냅니다.");
        }
        Action::MergeFiles { folder, dest, header, all_sheets, name_column, count, start_row } => {
            row(ui, "폴더", |ui| {
                text(ui, folder, "문서와 같은 폴더");
                if ui.button("폴더 고르기").clicked()
                    && let Some(d) = rfd::FileDialog::new().pick_folder()
                {
                    let home = env.preview.and_then(|p| p.path.parent());
                    *folder = match home.and_then(|h| d.strip_prefix(h).ok()) {
                        Some(inside) => inside.display().to_string(),
                        None => d.display().to_string(),
                    };
                }
            });
            ui.weak("문서가 있는 폴더 안의 폴더 이름을 적거나 비워 두세요. 구글시트에서는 드라이브 폴더의 구글시트 파일을 합칩니다.");
            token_text(ui, "모을 시트", dest, env, false);
            header_check(ui, header);
            table_top(ui, start_row);
            row(ui, "", |ui| {
                check(ui, all_sheets, "보이는 시트 모두 (끄면 첫 시트만)");
                check(ui, name_column, "첫 열에 파일 이름 적기");
            });
            count_var(ui, "파일 수 변수", count);
            ui.weak("제목이 같은 열끼리 맞춰 붙입니다. 모을 시트의 기존 내용은 지워집니다.");
        }
        Action::SaveSheet { sheet, file_name, kind } => {
            sheet_ref(ui, "s", "시트", sheet, env);
            token_text(ui, "파일 이름", file_name, env, false);
            row(ui, "형식", |ui| choice(ui, "kind", kind, FileKind::ALL, FileKind::label));
            ui.weak("수식은 계산된 값으로 저장합니다.");
            ui.weak(FILE_PLACE);
        }
        Action::ExportPdf { sheet, file_name, landscape } => {
            sheet_ref(ui, "s", "시트", sheet, env);
            token_text(ui, "파일 이름", file_name, env, false);
            row(ui, "", |ui| {
                check(ui, landscape, "가로 방향");
            });
            ui.weak("너비를 한 쪽에 맞춥니다.");
            ui.weak(FILE_PLACE);
        }
        Action::Note { text: t } => {
            ui.add(TextEdit::multiline(t).desired_rows(3).desired_width(f32::INFINITY));
            ui.weak("코드에 주석으로 들어갑니다.");
        }
        Action::Custom { vba, gas } => {
            for (n, s) in [("VBA", vba), ("Apps Script", gas)] {
                ui.label(super::theme::bold(n));
                ui.add(TextEdit::multiline(s).code_editor().desired_rows(5).desired_width(f32::INFINITY));
            }
            ui.weak("wb는 문서, ws는 현재 시트입니다.");
        }
    }
}
