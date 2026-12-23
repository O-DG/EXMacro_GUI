//! 선택한 블록의 설정 화면

use eframe::egui::{self, ComboBox, DragValue, RichText, TextEdit, Ui};
use super::widgets::{check, radio};
use exmacro::addr;
use exmacro::model::*;

const HAND: egui::CursorIcon = egui::CursorIcon::PointingHand;

/// 입력을 돕는 주변 정보
pub struct Env<'a> {
    pub vars: &'a [String],
    pub sheets: &'a [String],
    /// 미리보기 첫 행: (열 문자, 제목)
    pub headers: &'a [(String, String)],
    /// 미리보기에서 끌어 고른 범위
    pub picked: Option<&'a str>,
}

fn row(ui: &mut Ui, label: &str, add: impl FnOnce(&mut Ui)) {
    ui.horizontal(|ui| {
        let left = egui::Layout::left_to_right(egui::Align::Center);
        ui.allocate_ui_with_layout(egui::vec2(84.0, ui.spacing().interact_size.y), left, |ui| {
            ui.set_min_width(84.0);
            ui.add(egui::Label::new(RichText::new(label).weak()).truncate());
        });
        ui.vertical(add);
    });
}

fn text(ui: &mut Ui, s: &mut String, hint: &str) {
    ui.add(TextEdit::singleline(s).hint_text(hint.to_string()).desired_width(f32::INFINITY));
}

fn choice<T: Copy + PartialEq + std::fmt::Debug>(ui: &mut Ui, id: &str, v: &mut T, all: &[T], label: fn(T) -> &'static str) {
    let combo = ComboBox::from_id_salt(id).selected_text(label(*v)).width(ui.available_width().min(220.0)).show_ui(ui, |ui| {
        for &o in all {
            ui.selectable_value(v, o, label(o));
        }
    });
    combo.response.on_hover_cursor(HAND);
}

/// `{변수}`를 골라 넣는 단추
fn insert_token(ui: &mut Ui, s: &mut String, env: &Env, in_row: bool) {
    ui.menu_button("+ 변수", |ui| {
        let mut add = |ui: &mut Ui, label: String, token: String| {
            if ui.button(label).clicked() {
                s.push_str(&token);
                ui.close();
            }
        };
        for v in env.vars {
            add(ui, v.clone(), format!("{{{v}}}"));
        }
        if !env.vars.is_empty() {
            ui.separator();
        }
        add(ui, "오늘 날짜".into(), "{오늘}".into());
        add(ui, "현재 시각".into(), "{지금}".into());
        if in_row {
            add(ui, "현재 행 번호".into(), "{행}".into());
            for (c, h) in env.headers.iter().take(12) {
                add(ui, format!("현재 행의 {c}열 {h}"), format!("{{열:{c}}}"));
            }
            if env.headers.is_empty() {
                add(ui, "현재 행의 A열".into(), "{열:A}".into());
            }
        }
    });
}

fn token_text(ui: &mut Ui, label: &str, s: &mut String, env: &Env, in_row: bool, multi: bool) {
    row(ui, label, |ui| {
        if multi {
            ui.add(TextEdit::multiline(s).desired_rows(2).desired_width(f32::INFINITY));
        } else {
            text(ui, s, "");
        }
        insert_token(ui, s, env, in_row);
    });
}

fn sheet_combo(ui: &mut Ui, id: &str, s: &mut String, env: &Env) {
    ui.horizontal(|ui| {
        let w = if env.sheets.is_empty() { ui.available_width() } else { ui.available_width() - 60.0 };
        ui.add(TextEdit::singleline(s).hint_text("시트 이름").desired_width(w));
        if !env.sheets.is_empty() {
            ui.push_id(id, |ui| {
                ui.menu_button("선택", |ui| {
                    for n in env.sheets {
                        if ui.button(n).clicked() {
                            *s = n.clone();
                            ui.close();
                        }
                    }
                });
            });
        }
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
            (true, SheetRef::Current) => *s = SheetRef::Named(env.sheets.first().cloned().unwrap_or_default()),
            (false, SheetRef::Named(_)) => *s = SheetRef::Current,
            _ => {}
        }
        if let SheetRef::Named(n) = s {
            sheet_combo(ui, id, n, env);
        }
    });
}

fn range(ui: &mut Ui, label: &str, r: &mut String, env: &Env, in_row: bool) {
    row(ui, label, |ui| {
        text(ui, r, "예: A1, A2:D, * (전체)");
        ui.horizontal_wrapped(|ui| {
            if ui.button("전체 데이터").on_hover_text("A1부터 마지막 데이터까지 (*)").clicked() {
                *r = "*".into();
            }
            // B2:D10 → B2:D : 데이터가 늘어도 끝까지 처리한다.
            if let Some(s) = addr::parse_range(r).filter(|s| s.row2.is_some_and(|e| e > s.row1))
                && ui.button("끝 행까지").on_hover_text("데이터가 늘어나도 마지막 행까지 처리합니다").clicked()
                && let Some(c2) = s.col2
            {
                *r = format!("{}:{}", addr::cell_name(s.col1, s.row1), addr::num_to_col(c2));
            }
            if let Some(p) = env.picked
                && ui.button(format!("선택 영역 {p}")).on_hover_text("아래 표에서 고른 범위를 넣습니다").clicked()
            {
                *r = p.to_string();
            }
            if in_row && ui.button("현재 행").on_hover_text("반복 중인 행의 셀").clicked() {
                *r = "A{행}".into();
            }
        });
    });
}

fn target(ui: &mut Ui, id: &str, label: &str, t: &mut Target, env: &Env, in_row: bool) {
    sheet_ref(ui, id, if label == "범위" { "시트" } else { label }, &mut t.sheet, env);
    range(ui, "범위", &mut t.range, env, in_row);
}

fn column(ui: &mut Ui, id: &str, label: &str, c: &mut String, env: &Env, many: bool) {
    row(ui, label, |ui| {
        ui.horizontal(|ui| {
            ui.add(TextEdit::singleline(c).hint_text(if many { "A, C" } else { "A" }).desired_width(70.0));
            if !env.headers.is_empty() {
                ui.push_id(id, |ui| {
                    ui.menu_button("열 선택", |ui| {
                        for (l, h) in env.headers {
                            if ui.button(format!("{l}  {h}")).clicked() {
                                if many && !c.trim().is_empty() && addr::parse_cols(c).is_some() {
                                    *c = format!("{c}, {l}");
                                } else {
                                    *c = l.clone();
                                }
                                ui.close();
                            }
                        }
                    });
                });
                if let Some((_, h)) = env.headers.iter().find(|(l, _)| l.eq_ignore_ascii_case(c.trim())) {
                    ui.weak(h);
                }
            }
        });
    });
}

const VALUE_KINDS: [&str; 8] =
    ["글자", "숫자", "셀 값", "변수", "오늘 날짜", "현재 시각", "현재 행의 열", "현재 행 번호"];

fn value(ui: &mut Ui, id: &str, label: &str, v: &mut Value, env: &Env, in_row: bool) {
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
                if i < 6 || in_row {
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
                1 => Value::Number(if old.trim().parse::<f64>().is_ok() { old } else { "0".into() }),
                2 => Value::Cell(Target::cur(env.picked.unwrap_or("A1"))),
                3 => Value::Var(env.vars.first().cloned().unwrap_or_default()),
                4 => Value::Today,
                5 => Value::Now,
                6 => Value::RowCell("A".into()),
                _ => Value::RowNumber,
            };
        }
        match v {
            Value::Text(s) => {
                text(ui, s, "내용");
                insert_token(ui, s, env, in_row);
            }
            Value::Number(s) => text(ui, s, "0"),
            Value::Var(n) => var_pick(ui, id, n, env),
            _ => {}
        }
    });
    match v {
        Value::Cell(t) => target(ui, id, "시트", t, env, in_row),
        Value::RowCell(c) => column(ui, id, "열", c, env, false),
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
    row(ui, "변수 이름", |ui| text(ui, n, "예: 합계"));
}

fn compare(ui: &mut Ui, op: &mut CmpOp, v: &mut String, env: &Env, in_row: bool) {
    row(ui, "조건", |ui| choice(ui, "op", op, CmpOp::ALL, CmpOp::label));
    if op.needs_right() {
        token_text(ui, "비교 값", v, env, in_row, false);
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
    row(ui, "표시 형식", |ui| {
        text(ui, &mut f.number_format, "바꾸지 않음");
        ui.horizontal_wrapped(|ui| {
            for (n, v) in [("1,234", "#,##0"), ("0.0%", "0.0%"), ("날짜", "yyyy-mm-dd"), ("글자", "@")] {
                if ui.button(n).clicked() {
                    f.number_format = v.into();
                }
            }
        });
    });
    row(ui, "테두리", |ui| {
        check(ui, &mut f.border, "모든 칸에 얇은 선");
    });
}

fn header_check(ui: &mut Ui, h: &mut bool) {
    row(ui, "", |ui| {
        check(ui, h, "첫 행은 제목");
    });
}

pub fn edit(ui: &mut Ui, a: &mut Action, env: &Env, in_row: bool) {
    match a {
        Action::SetValue { target: t, value: v } => {
            target(ui, "t", "범위", t, env, in_row);
            value(ui, "v", "넣을 값", v, env, in_row);
        }
        Action::SetFormula { target: t, formula } => {
            target(ui, "t", "범위", t, env, in_row);
            token_text(ui, "수식", formula, env, in_row, false);
            ui.weak("여러 행에 넣으면 첫 행 기준 수식이 행마다 자동으로 바뀝니다.");
        }
        Action::Clear { target: t, what } => {
            target(ui, "t", "범위", t, env, in_row);
            row(ui, "지울 것", |ui| choice(ui, "what", what, ClearWhat::ALL, ClearWhat::label));
        }
        Action::Copy { from, to, mode } => {
            ui.label(super::theme::bold("원본"));
            target(ui, "from", "범위", from, env, in_row);
            ui.label(super::theme::bold("붙여 넣을 곳 (왼쪽 위 셀)"));
            target(ui, "to", "범위", to, env, in_row);
            row(ui, "방식", |ui| choice(ui, "mode", mode, CopyMode::ALL, CopyMode::label));
        }
        Action::Replace { target: t, find, with, whole_cell, match_case } => {
            target(ui, "t", "범위", t, env, in_row);
            token_text(ui, "찾을 내용", find, env, in_row, false);
            token_text(ui, "바꿀 내용", with, env, in_row, false);
            row(ui, "", |ui| {
                check(ui, whole_cell, "셀 전체가 같을 때만");
                check(ui, match_case, "대소문자 구분");
            });
        }
        Action::TextTransform { target: t, op } => {
            target(ui, "t", "범위", t, env, in_row);
            row(ui, "작업", |ui| choice(ui, "op", op, TextOp::ALL, TextOp::label));
        }
        Action::Format { target: t, format: f } => {
            target(ui, "t", "범위", t, env, in_row);
            format(ui, f);
        }
        Action::AutoFit { target: t } | Action::DeleteEmptyRows { target: t } => {
            target(ui, "t", "범위", t, env, in_row)
        }
        Action::Highlight { target: t, column: c, op, value: v, fill } => {
            target(ui, "t", "범위", t, env, in_row);
            column(ui, "c", "검사할 열", c, env, false);
            ui.weak("열을 정하면 행 전체를, 비우면 셀마다 따로 강조합니다.");
            compare(ui, op, v, env, in_row);
            row(ui, "강조 색", |ui| {
                ui.color_edit_button_srgb(fill).on_hover_cursor(HAND);
            });
        }
        Action::Sort { target: t, column: c, ascending, header } => {
            target(ui, "t", "범위", t, env, in_row);
            column(ui, "c", "기준 열", c, env, false);
            row(ui, "순서", |ui| {
                ui.horizontal(|ui| {
                    radio(ui, ascending, true, "오름차순");
                    radio(ui, ascending, false, "내림차순");
                });
            });
            header_check(ui, header);
        }
        Action::RemoveDuplicates { target: t, columns, header } => {
            target(ui, "t", "범위", t, env, in_row);
            column(ui, "c", "비교할 열", columns, env, true);
            header_check(ui, header);
        }
        Action::Filter { target: t, column: c, op, value: v } => {
            target(ui, "t", "범위", t, env, in_row);
            column(ui, "c", "기준 열", c, env, false);
            compare(ui, op, v, env, in_row);
        }
        Action::GroupSummary { source, key, value: v, func, header, dest } => {
            target(ui, "t", "범위", source, env, in_row);
            column(ui, "k", "묶을 열", key, env, false);
            column(ui, "v", "계산할 열", v, env, false);
            row(ui, "계산", |ui| choice(ui, "func", func, AggFunc::ALL, AggFunc::label));
            header_check(ui, header);
            ui.label(super::theme::bold("결과를 적을 곳"));
            target(ui, "d", "범위", dest, env, in_row);
        }
        Action::Chart { source, kind, title, at } => {
            target(ui, "t", "범위", source, env, in_row);
            row(ui, "종류", |ui| choice(ui, "kind", kind, ChartKind::ALL, ChartKind::label));
            token_text(ui, "제목", title, env, in_row, false);
            row(ui, "놓을 셀", |ui| text(ui, at, "D2"));
        }
        Action::AddSheet { name, if_exists } => {
            token_text(ui, "시트 이름", name, env, in_row, false);
            row(ui, "이미 있으면", |ui| choice(ui, "ex", if_exists, IfExists::ALL, IfExists::label));
        }
        Action::CopySheet { from, name } => {
            sheet_ref(ui, "s", "원본", from, env);
            token_text(ui, "새 이름", name, env, in_row, false);
        }
        Action::RenameSheet { sheet, name } => {
            sheet_ref(ui, "s", "시트", sheet, env);
            token_text(ui, "새 이름", name, env, in_row, false);
        }
        Action::DeleteSheet { name } => {
            row(ui, "시트", |ui| sheet_combo(ui, "s", name, env));
            ui.weak("확인 없이 지웁니다. 필요하면 앞에 '계속할지 묻기'를 넣으세요.");
        }
        Action::ActivateSheet { sheet } => {
            sheet_ref(ui, "s", "시트", sheet, env);
            ui.weak("이 뒤의 '현재 시트'는 여기서 고른 시트가 됩니다.");
        }
        Action::MergeSheets { dest, header } => {
            token_text(ui, "모을 시트", dest, env, in_row, false);
            header_check(ui, header);
            ui.weak("모을 시트의 기존 내용은 지워집니다.");
        }
        Action::SplitByColumn { source, column: c, prefix } => {
            target(ui, "t", "범위", source, env, in_row);
            column(ui, "c", "기준 열", c, env, false);
            token_text(ui, "이름 앞글자", prefix, env, in_row, false);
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
                if in_row && *axis == RowOrCol::Row && ui.button("현재 행").clicked() {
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
            column(ui, "k", "기준 열", key_column, env, false);
            ui.weak("기준 열에서 데이터가 있는 마지막 행까지 반복합니다.");
            row(ui, "", |ui| {
                check(ui, bottom_up, "아래에서 위로 (행을 지울 때 필요)");
            });
        }
        Action::ForEachSheet { exclude, .. } => {
            row(ui, "제외할 시트", |ui| text(ui, exclude, "예: 통합, 설정"));
            ui.weak("안쪽 블록의 '현재 시트'가 차례로 바뀝니다.");
        }
        Action::Repeat { count, var, .. } => {
            value(ui, "n", "횟수", count, env, in_row);
            row(ui, "순번 변수", |ui| text(ui, var, "예: 번호"));
        }
        Action::If { cond, .. } => {
            value(ui, "l", "왼쪽 값", &mut cond.left, env, in_row);
            row(ui, "비교", |ui| choice(ui, "op", &mut cond.op, CmpOp::ALL, CmpOp::label));
            if cond.op.needs_right() {
                value(ui, "r", "오른쪽 값", &mut cond.right, env, in_row);
            }
        }
        Action::Stop => {
            ui.weak("여기까지 오면 매크로를 끝냅니다.");
        }
        Action::SetVar { name, value: v } => {
            var_name(ui, name);
            value(ui, "v", "저장할 값", v, env, in_row);
        }
        Action::Calc { name, a, op, b } => {
            var_name(ui, name);
            value(ui, "a", "왼쪽", a, env, in_row);
            row(ui, "계산", |ui| choice(ui, "op", op, MathOp::ALL, MathOp::label));
            value(ui, "b", "오른쪽", b, env, in_row);
        }
        Action::RangeStat { name, func, target: t } => {
            var_name(ui, name);
            row(ui, "계산", |ui| choice(ui, "func", func, AggFunc::ALL, AggFunc::label));
            target(ui, "t", "범위", t, env, in_row);
        }
        Action::Message { text: t } | Action::Confirm { text: t } => token_text(ui, "내용", t, env, in_row, true),
        Action::Ask { name, prompt, default } => {
            token_text(ui, "질문", prompt, env, in_row, true);
            token_text(ui, "기본값", default, env, in_row, false);
            var_name(ui, name);
            ui.weak("입력한 값이 이 변수에 저장됩니다. 취소하면 매크로를 끝냅니다.");
        }
        Action::ExportPdf { sheet, file_name } => {
            sheet_ref(ui, "s", "시트", sheet, env);
            token_text(ui, "파일 이름", file_name, env, in_row, false);
            ui.weak("Excel: 문서와 같은 폴더 / 구글시트: 내 드라이브");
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
