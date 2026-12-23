//! 가운데의 블록 목록: 선택, 끌어 놓기, 순서 바꾸기

use super::theme;
use eframe::egui::{self, Color32, DragAndDrop, Frame, Margin, RichText, Sense, Stroke, Ui, UiBuilder};
use exmacro::model::Step;
use exmacro::tree::Loc;
use exmacro::validate::{Issue, Level};

/// 끌고 있는 것
#[derive(Clone)]
pub enum DragItem {
    Move(Loc),
    /// 팔레트의 몇 번째 블록
    New(usize),
}

pub enum Op {
    Select(Loc),
    Cursor(Loc),
    Remove(Loc),
    Duplicate(Loc),
    Nudge(Loc, bool),
    Toggle(Loc),
    Drop(DragItem, Loc),
}

pub struct Blocks<'a> {
    pub selected: Option<&'a Loc>,
    pub cursor: &'a Loc,
    /// 현재 매크로의 검사 결과
    pub issues: &'a [Issue],
    pub ops: Vec<Op>,
}

impl Blocks<'_> {
    pub fn list(&mut self, ui: &mut Ui, steps: &[Step], base: &Loc) {
        for (i, s) in steps.iter().enumerate() {
            self.step(ui, s, &base.at(i));
        }
        let end = base.at(steps.len());
        let here = *self.cursor == end;
        let label = if here { "▼ 여기에 추가됩니다" } else { "+ 여기에 추가" };
        let color = if here { theme::ACCENT } else { ui.visuals().weak_text_color() };
        let r = ui.add(egui::Button::new(RichText::new(label).small().color(color)).frame(false));
        if r.clicked() {
            self.ops.push(Op::Cursor(end.clone()));
        }
        let rect = egui::Rect::from_min_size(r.rect.min, egui::vec2(ui.available_width(), r.rect.height()));
        self.drop_target(ui, rect, |_| end.clone());
    }

    /// 끌어 온 블록이 위에 있으면 삽입 위치를 그리고, 놓으면 기록한다.
    fn drop_target(&mut self, ui: &Ui, rect: egui::Rect, place: impl Fn(bool) -> Loc) {
        if !DragAndDrop::has_payload_of_type::<DragItem>(ui.ctx()) {
            return;
        }
        let Some(p) = ui.ctx().pointer_interact_pos() else { return };
        if !rect.contains(p) || !ui.clip_rect().contains(p) {
            return;
        }
        let lower = p.y > rect.center().y;
        let y = if lower { rect.bottom() + 2.0 } else { rect.top() - 2.0 };
        ui.painter().hline(rect.x_range(), y, Stroke::new(3.0, theme::ACCENT));
        if ui.input(|i| i.pointer.any_released())
            && let Some(item) = DragAndDrop::take_payload::<DragItem>(ui.ctx())
        {
            self.ops.push(Op::Drop((*item).clone(), place(lower)));
        }
    }

    fn step(&mut self, ui: &mut Ui, s: &Step, loc: &Loc) {
        let dark = ui.visuals().dark_mode;
        let selected = self.selected == Some(loc);
        let mut color = theme::category(s.action.category(), dark);
        if !s.enabled {
            color = ui.visuals().weak_text_color();
        }
        let level = self
            .issues
            .iter()
            .filter(|i| Loc::from_path(&i.path).as_ref() == Some(loc))
            .map(|i| &i.level)
            .max_by_key(|l| matches!(l, Level::Error));
        let border = match level {
            Some(Level::Error) => ui.visuals().error_fg_color,
            _ if selected => color,
            _ => ui.visuals().widgets.noninteractive.bg_stroke.color,
        };
        let has_bodies = !s.action.bodies().is_empty();

        let row = ui.scope_builder(UiBuilder::new().id_salt(loc).sense(Sense::click_and_drag()), |ui| {
            ui.style_mut().interaction.selectable_labels = false;
            let fill = if selected { color.gamma_multiply(0.16) } else { ui.visuals().extreme_bg_color };
            let f = Frame::new()
                .fill(fill)
                .stroke(Stroke::new(if selected { 1.5 } else { 1.0 }, border))
                .corner_radius(6)
                .inner_margin(Margin { left: 14, right: 8, top: 6, bottom: 6 })
                .show(ui, |ui| {
                    ui.horizontal(|ui| {
                        let mut title = RichText::new(s.action.title()).strong().color(color);
                        if !s.enabled {
                            title = title.strikethrough();
                        }
                        ui.label(title);
                        let w = (ui.available_width() - if selected { 190.0 } else { 24.0 }).max(40.0);
                        ui.allocate_ui(egui::vec2(w, 20.0), |ui| {
                            let sum = s.action.summary().replace('\n', " ");
                            ui.add(egui::Label::new(sum.clone()).truncate()).on_hover_text(sum);
                        });
                        ui.with_layout(egui::Layout::right_to_left(egui::Align::Center), |ui| {
                            if selected {
                                self.buttons(ui, s, loc);
                            } else if let Some(l) = level {
                                let c = match l {
                                    Level::Error => ui.visuals().error_fg_color,
                                    Level::Warning => ui.visuals().warn_fg_color,
                                };
                                ui.colored_label(c, RichText::new("!").strong());
                            }
                        });
                    });
                });
            // 분류 색 띠
            let mut bar = f.response.rect;
            bar.set_width(5.0);
            ui.painter().rect_filled(bar, 3, color);
        });
        let r = row.response;
        r.widget_info(|| {
            let label = format!("{}: {}", s.action.title(), s.action.summary());
            egui::WidgetInfo::selected(egui::Role::Button, true, selected, label)
        });
        if r.clicked() {
            self.ops.push(Op::Select(loc.clone()));
        }
        r.dnd_set_drag_payload(DragItem::Move(loc.clone()));
        if r.dragged() {
            ui.ctx().set_cursor_icon(egui::CursorIcon::Grabbing);
        }
        self.drop_target(ui, r.rect, |lower| match (lower, has_bodies) {
            (true, true) => loc.child(0, 0),
            (true, false) => loc.next(),
            (false, _) => loc.clone(),
        });
        if level.is_some() {
            for i in self.issues.iter().filter(|i| Loc::from_path(&i.path).as_ref() == Some(loc)) {
                let c = match i.level {
                    Level::Error => ui.visuals().error_fg_color,
                    Level::Warning => ui.visuals().warn_fg_color,
                };
                ui.horizontal(|ui| {
                    ui.add_space(14.0);
                    ui.label(RichText::new(&i.text).small().color(c));
                });
            }
        }

        let bodies = s.action.bodies();
        let two = bodies.len() > 1;
        for (slot, (name, body)) in bodies.into_iter().enumerate() {
            ui.push_id((loc, slot), |ui| {
                Frame::new().inner_margin(Margin { left: 22, right: 0, top: 0, bottom: 2 }).show(ui, |ui| {
                    let top = ui.cursor().top();
                    if two {
                        ui.label(RichText::new(name).small().color(color));
                    }
                    self.list(ui, body, &loc.child(slot, 0));
                    let x = ui.min_rect().left() - 12.0;
                    let line: Color32 = color.gamma_multiply(0.45);
                    ui.painter().vline(x, top..=ui.min_rect().bottom(), Stroke::new(2.0, line));
                });
            });
        }
    }

    fn buttons(&mut self, ui: &mut Ui, s: &Step, loc: &Loc) {
        ui.spacing_mut().item_spacing.x = 3.0;
        let b = |t: &str| egui::Button::new(RichText::new(t).size(13.0)).small();
        if ui.add(b("삭제")).on_hover_text("Delete").clicked() {
            self.ops.push(Op::Remove(loc.clone()));
        }
        if ui.add(b("복제")).on_hover_text("Ctrl+D").clicked() {
            self.ops.push(Op::Duplicate(loc.clone()));
        }
        if ui.add(b("▼")).on_hover_text("아래로 (Alt+↓)").clicked() {
            self.ops.push(Op::Nudge(loc.clone(), false));
        }
        if ui.add(b("▲")).on_hover_text("위로 (Alt+↑)").clicked() {
            self.ops.push(Op::Nudge(loc.clone(), true));
        }
        let t = if s.enabled { "끄기" } else { "켜기" };
        if ui.add(b(t)).on_hover_text("지우지 않고 실행에서만 뺍니다").clicked() {
            self.ops.push(Op::Toggle(loc.clone()));
        }
    }
}
