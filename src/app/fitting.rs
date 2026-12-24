//! 템플릿과 계산을 연결한 엑셀 파일에 맞추는 대화상자

use super::dialogs::Dialog;
use super::theme::palette;
use super::widgets::{check, labeled, notice, pick_from, primary, soft};
use super::{App, Toast, grid};
use eframe::egui::{self, ComboBox, DragValue, PopupCloseBehavior, ScrollArea, TextEdit, Ui};
use exmacro::addr::parse_range;
use exmacro::fit::{Fit, Kind, after_steps, blank_sheet};
use exmacro::model::{Macro, Project};
use exmacro::preview::MAX_ROWS;
use exmacro::templates::Template;
use exmacro::tree;
use exmacro::validate::{self, Level};

pub struct FitDialog {
    template: Template,
    fit: Fit,
    to: Place,
}

/// 맞춘 블록을 넣을 곳
#[derive(Clone, Copy, PartialEq)]
enum Place {
    /// 새 매크로
    New,
    /// 지금 매크로를 통째로 바꾼다.
    Current,
    /// 지금 매크로의 커서 자리. 몇 번째 계산인지 함께 적는다.
    Cursor(usize),
}

/// 파일을 다 읽으면 이어서 할 일
#[derive(Clone, Copy)]
pub enum Next {
    /// 지금 매크로를 파일에 맞춘다.
    Fit,
    /// 이 번호의 계산을 넣는다.
    Recipe(usize),
}

const HAND: egui::CursorIcon = egui::CursorIcon::PointingHand;
const WIDTH: f32 = 330.0;

fn line(ui: &mut Ui, label: &str, add: impl FnOnce(&mut Ui)) {
    labeled(ui, 172.0, label, add);
}

/// `i`번째 항목을 고르는 칸. 바꾸면 새 값을 돌려준다.
fn pick(ui: &mut Ui, fit: &Fit, i: usize) -> Option<String> {
    let (field, now, choices) = (&fit.fields()[i], fit.value(i), fit.choices(i));
    let mut new = None;
    if field.kind == Kind::Count {
        let mut n: u32 = now.parse().unwrap_or(1);
        let changed = ui.add(DragValue::new(&mut n).range(1..=999)).changed();
        return changed.then(|| n.to_string());
    }
    if field.is_typed() {
        let mut s = now.to_string();
        ui.horizontal(|ui| {
            let menu = if choices.is_empty() { 0.0 } else { 62.0 };
            if ui.add(TextEdit::singleline(&mut s).desired_width(WIDTH - menu)).changed() {
                new = Some(s);
            }
            if !choices.is_empty()
                && let Some(v) = pick_from(ui, i, "선택", || choices)
            {
                new = Some(v);
            }
        });
        return new;
    }
    let combo = ComboBox::from_id_salt(("fit", i)).width(WIDTH).truncate();
    let combo = if field.is_many() {
        let on = fit.picked(i);
        let text: Vec<&str> = choices.iter().filter(|(v, _)| on.contains(v)).map(|(_, label)| label.as_str()).collect();
        let text = if text.is_empty() { "(없음)".into() } else { text.join(", ") };
        combo.selected_text(text).close_behavior(PopupCloseBehavior::CloseOnClickOutside).show_ui(ui, |ui| {
            for (v, label) in &choices {
                if check(ui, &mut on.contains(v), label).changed() {
                    new = Some(fit.toggled(i, v));
                }
            }
        })
    } else {
        let text = choices.iter().find(|(v, _)| v == now).map_or("(골라 주세요)", |(_, l)| l);
        combo.selected_text(text).show_ui(ui, |ui| {
            for (v, label) in &choices {
                if ui.selectable_label(v == now, label).clicked() {
                    new = Some(v.clone());
                }
            }
        })
    };
    combo.response.on_hover_cursor(HAND);
    new.filter(|v| v != now)
}

impl App {
    /// 템플릿을 매크로로 넣는다. 파일이 연결되어 있고 고를 것이 있으면 먼저 확인받는다.
    pub fn use_template(&mut self, i: usize) {
        let t = self.templates[i];
        match &self.preview {
            Some(p) if !t.fields.is_empty() => {
                let fit = self.near_pick(t.fit(p.sheets.clone(), self.shown_by_user()));
                self.open_fit(t, fit, Place::New);
            }
            Some(p) => {
                let m = t.fitted(&t.fit(p.sheets.clone(), self.shown_by_user()));
                self.put_macro(m, false, t.hint);
            }
            None => self.put_macro(self.defaults[i].clone(), false, t.hint),
        }
    }

    /// 표가 나란히 있으면 고른 칸이 든 표에 맞춘다.
    fn near_pick(&self, mut fit: Fit) -> Fit {
        if let Some((p, _)) = self.pick.map(grid::pick_text).and_then(|t| parse_range(&t)).zip(self.shown_by_user()) {
            fit.go_near(self.sheet, p.col1 as usize - 1);
        }
        fit
    }

    /// 사용자가 보려고 고른 시트. 파일을 연 채로 두었으면 없다.
    fn shown_by_user(&self) -> Option<usize> {
        self.sheet_chosen.then_some(self.sheet)
    }

    /// 계산을 커서 자리에 넣는다. 앞의 블록이 만든 열도 고를 수 있다.
    pub fn use_recipe(&mut self, i: usize) {
        let sheets = self.preview.as_ref().map_or_else(|| vec![blank_sheet()], |p| p.sheets.clone());
        self.cursor = tree::outside_rows(self.steps(), &self.cursor);
        let (sheets, shown) = after_steps(sheets, self.shown_by_user(), &tree::before(self.steps(), &self.cursor));
        let t = self.recipes[i].0;
        self.open_fit(t, self.near_pick(t.fit(sheets, shown)), Place::Cursor(i));
    }

    fn open_fit(&mut self, template: Template, fit: Fit, to: Place) {
        self.dialog = Some(Dialog::Fit(Box::new(FitDialog { template, fit, to })));
    }

    /// 넣은 뒤 파일에 맞추지 않은 템플릿이면 그 번호
    pub fn unfitted(&self) -> Option<usize> {
        let steps = self.steps();
        if self.fitted.as_ref().is_some_and(|f| f == steps) {
            return None;
        }
        (0..self.templates.len()).find(|&i| !self.templates[i].fields.is_empty() && self.defaults[i].steps == *steps)
    }

    /// 지금 매크로를 연결한 파일에 맞춘다. 연결한 파일이 없으면 먼저 고르게 한다.
    pub fn fit_current(&mut self) {
        match (self.unfitted(), &self.preview) {
            (Some(i), Some(p)) => {
                let t = self.templates[i];
                let fit = self.near_pick(t.fit(p.sheets.clone(), self.shown_by_user()));
                self.open_fit(t, fit, Place::Current);
            }
            (Some(_), None) => self.connect_then(Next::Fit),
            _ => {}
        }
    }

    /// 엑셀 파일을 고르게 하고, 다 읽으면 `next`를 한다.
    fn connect_then(&mut self, next: Next) {
        if let Some(p) = super::pick_excel() {
            self.fit_next = Some(next);
            self.connect(p);
        }
    }

    /// 계산 블록들을 커서 자리에 넣는다. 아직 손대지 않은 빈 매크로면 이름도 계산의 이름으로 바꾼다.
    fn put_recipe(&mut self, m: Macro) {
        self.commit();
        let Some(now) = self.project.macros.get_mut(self.current) else { return };
        if now.steps.is_empty() && now.name.strip_prefix("매크로").is_some_and(|n| n.parse::<u32>().is_ok()) {
            now.name = m.name;
        }
        self.insert_all(m.steps);
    }

    fn put_macro(&mut self, m: Macro, replace: bool, hint: &str) {
        self.commit();
        // 아직 손대지 않은 빈 매크로가 있으면 그 자리를 쓴다.
        let empty = self.project.macros.len() == 1 && self.steps().is_empty();
        if empty && self.project.name == Project::default().name {
            self.project.name = m.name.clone();
        }
        let at = if replace { self.current } else if empty { 0 } else { self.project.macros.len() };
        match self.project.macros.get_mut(at) {
            Some(old) => *old = m,
            None => self.project.macros.push(m),
        }
        self.go_macro(at);
        self.commit();
        if !hint.is_empty() {
            self.toast(Toast::Info, hint);
        }
    }

    pub fn fit_dialog(&mut self, ui: &mut Ui, d: &mut FitDialog) -> bool {
        let mut keep = true;
        let t = d.template;
        if let Place::Cursor(i) = d.to {
            ui.heading(t.name);
            ui.label("고른 열을 계산하는 수식을 넣습니다.");
            if self.preview.is_none() {
                ui.horizontal(|ui| {
                    ui.weak("파일을 연결하면 열 제목을 보고 저절로 골라 줍니다.");
                    if ui.add_enabled(self.busy.is_none(), soft("엑셀 파일 연결…")).clicked() {
                        self.connect_then(Next::Recipe(i));
                        keep = false;
                    }
                });
            }
        } else {
            ui.heading("내 파일에 맞추기");
            ui.label(format!("'{}' 템플릿이 쓸 시트와 열입니다. 저절로 고른 것이 맞는지 확인하세요.", t.name));
        }
        ui.add_space(6.0);

        let names = d.fit.sheet_names();
        // 작은 창에서도 아래의 안내와 단추가 보이게 남겨 둔다.
        let room = (ui.ctx().content_rect().height() - 330.0).max(120.0);
        ScrollArea::vertical().max_height(room).show(ui, |ui| {
            if names.len() > 1 && d.fit.on_shown() {
                line(ui, "작업할 시트", |ui| {
                    let mut shown = d.fit.shown();
                    let combo = ComboBox::from_id_salt("fit-sheet").width(WIDTH).truncate().selected_text(&names[shown]).show_ui(ui, |ui| {
                        for (k, n) in names.iter().enumerate() {
                            ui.selectable_value(&mut shown, k, n);
                        }
                    });
                    combo.response.on_hover_cursor(HAND).on_hover_text("매크로는 실행할 때 보고 있는 시트에서 작동합니다");
                    if shown != d.fit.shown() {
                        d.fit.show(shown);
                    }
                });
            }
            let tables = d.fit.tables();
            for &s in &tables {
                let (areas, now) = d.fit.areas(s);
                if areas.len() < 2 {
                    continue;
                }
                let label = if tables.len() > 1 { format!("'{}'의 표", names[s]) } else { "쓸 표".into() };
                line(ui, &label, |ui| {
                    let mut near = now;
                    let combo = ComboBox::from_id_salt(("fit-table", s)).width(WIDTH).truncate().selected_text(&areas[now].1).show_ui(ui, |ui| {
                        for (k, (_, text)) in areas.iter().enumerate() {
                            ui.selectable_value(&mut near, k, text);
                        }
                    });
                    combo.response.on_hover_cursor(HAND).on_hover_text("이 시트에는 표가 나란히 있습니다. 고르지 않은 표는 건드리지 않습니다");
                    if near != now {
                        d.fit.set_near(s, areas[near].0);
                    }
                });
            }
            for (i, f) in t.fields.iter().enumerate() {
                line(ui, f.label, |ui| {
                    if let Some(v) = pick(ui, &d.fit, i) {
                        d.fit.set(i, v);
                    }
                });
            }
            for &s in &d.fit.tables() {
                let label = if tables.len() > 1 { format!("'{}'의 제목 행", names[s]) } else { "열 제목이 있는 행".into() };
                line(ui, &label, |ui| {
                    let mut top = d.fit.head(s);
                    let r = ui.add(DragValue::new(&mut top).range(1..=MAX_ROWS));
                    if r.on_hover_text("표 위에 다른 글이 있으면 열 제목이 적힌 행의 번호로 바꾸세요").changed() {
                        d.fit.set_head(s, top);
                    }
                });
            }
        });

        let m = t.fitted(&d.fit);
        let missing = d.fit.missing();
        ui.add_space(6.0);
        if missing.is_empty() {
            ui.weak(&m.description);
        }
        let fixes = d.fit.converted();
        if !fixes.is_empty() {
            ui.weak(format!("글자로 저장된 값이 있어 먼저 바꿉니다: {}", fixes.join(", ")));
        }
        let (mut errors, mut warns) = (vec![], vec![]);
        if !missing.is_empty() {
            errors.push(format!("골라야 할 항목: {}", missing.join(", ")));
        } else {
            let p = Project { macros: vec![m.clone()], ..Default::default() };
            for i in validate::check(&p, Some(d.fit.book())) {
                if i.level == Level::Error { &mut errors } else { &mut warns }.push(i.text);
            }
        }
        warns.extend(d.fit.doubts());
        for e in errors.iter().take(3) {
            notice(ui, palette(ui).error, e);
        }
        for t in &warns {
            notice(ui, palette(ui).warn, t);
        }
        let old = d.fit.refills(&m.steps);
        if !old.is_empty() {
            let old: Vec<String> = old.iter().map(|n| format!("'{n}'")).collect();
            notice(ui, palette(ui).warn, &format!("이미 있는 {} 시트는 실행하면 내용을 지우고 새로 채웁니다.", old.join(", ")));
        }
        if let (Place::Cursor(_), old @ [_, ..]) = (d.to, d.fit.overwrites(&m.steps).as_slice()) {
            notice(ui, palette(ui).warn, &format!("값이 있는 열입니다. 실행하면 수식으로 바뀝니다: {}", old.join(", ")));
        }

        ui.add_space(8.0);
        ui.horizontal(|ui| {
            let ready = errors.is_empty();
            // 다른 칸에 초점이 있을 때의 Enter는 그 칸의 것이다.
            let enter = ui.memory(|m| m.focused().is_none()) && ui.input(|i| i.key_pressed(egui::Key::Enter));
            if ui.add_enabled(ready, primary(if d.to == Place::Current { "맞추기" } else { "추가" })).clicked() || (ready && enter) {
                // 앞의 블록이 만들 시트는 아직 파일에 없다.
                if let Some(p) = self.preview.as_mut().filter(|p| d.fit.shown() < p.sheets.len()) {
                    // 고쳐 준 제목 행과 고른 표는 다음에도 쓴다.
                    for (k, (s, seen)) in p.sheets.iter_mut().zip(d.fit.book().sheets).enumerate() {
                        if seen.head > 0 || d.fit.near(k).is_some() {
                            (s.head, s.near) = (seen.head, d.fit.near(k));
                        }
                    }
                    (self.sheet, self.sheet_chosen) = (d.fit.shown(), true);
                    (self.pick, self.computed_for) = (None, None);
                }
                if let Place::Cursor(_) = d.to {
                    self.put_recipe(m);
                } else {
                    self.fitted = Some(m.steps.clone());
                    self.put_macro(m, d.to == Place::Current, t.hint);
                }
                keep = false;
            }
            let plain = egui::Button::new("맞추지 않고 추가");
            if d.to == Place::New && ui.add(plain).on_hover_text("연습용 데이터에 맞춰진 그대로 넣습니다").clicked() {
                self.put_macro(t.to_macro(), false, t.hint);
                keep = false;
            }
            if ui.button("취소").clicked() {
                keep = false;
            }
        });
        keep
    }
}
