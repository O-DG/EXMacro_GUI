//! 가운데의 블록 목록: 선택, 끌어 놓기, 순서 바꾸기

use super::theme::{bold, palette};
use super::widgets::{self, Icon, Tile};
use eframe::egui::{self, CursorIcon, DragAndDrop, Frame, Margin, RichText, Sense, Stroke, Ui, UiBuilder};
use exmacro::model::Step;
use exmacro::tree::Loc;
use exmacro::validate::{Fix, Issue, Level};

/// 끌고 있는 것
#[derive(Clone)]
pub enum DragItem {
    Move(Loc),
    /// 팔레트의 몇 번째 블록
    New(usize),
    /// 몇 번째 계산
    Recipe(usize),
}

pub enum Op {
    Select(Loc),
    Cursor(Loc),
    Remove(Loc),
    Duplicate(Loc),
    Copy(Loc),
    Cut(Loc),
    /// 이 자리에 붙여 넣기
    Paste(Loc),
    Nudge(Loc, bool),
    Toggle(Loc),
    /// 지적받은 점을 한 번에 고친다.
    Fix(Loc, Fix),
    Drop(DragItem, Loc),
}

pub struct Blocks<'a> {
    pub selected: Option<&'a Loc>,
    pub cursor: &'a Loc,
    /// 현재 매크로의 검사 결과
    pub issues: &'a [Issue],
    /// 화면 밖에 있으면 보이는 곳까지 밀어 올 블록
    pub reveal: Option<&'a Loc>,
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
        let p = palette(ui);
        let (rect, r) = ui.allocate_exact_size(egui::vec2(ui.available_width(), 28.0), Sense::click());
        ui.painter().rect_filled(rect, 8, widgets::feedback(ui, &r, egui::Color32::TRANSPARENT));
        let color = if here || r.hovered() { p.accent } else { p.weak };
        let font = egui::TextStyle::Small.resolve(ui.style());
        ui.painter().text(rect.left_center() + egui::vec2(10.0, 0.0), egui::Align2::LEFT_CENTER, label, font, color);
        r.widget_info(|| egui::WidgetInfo::labeled(egui::Role::Button, true, label));
        if r.on_hover_cursor(CursorIcon::PointingHand).clicked() {
            self.ops.push(Op::Cursor(end.clone()));
        }
        self.drop_target(ui, rect, |_| end.clone());
    }

    /// 끌어 온 블록이 위에 있으면 삽입 위치를 그리고, 놓으면 기록한다.
    pub fn drop_target(&mut self, ui: &Ui, rect: egui::Rect, place: impl Fn(bool) -> Loc) {
        if !DragAndDrop::has_payload_of_type::<DragItem>(ui.ctx()) {
            return;
        }
        let Some(p) = ui.ctx().pointer_interact_pos() else { return };
        if !rect.contains(p) || !ui.clip_rect().contains(p) {
            return;
        }
        let lower = p.y > rect.center().y;
        let y = if lower { rect.bottom() + 2.0 } else { rect.top() - 2.0 };
        let accent = palette(ui).accent;
        ui.painter().hline(rect.x_range(), y, Stroke::new(3.0, accent));
        ui.painter().circle_filled(egui::pos2(rect.left(), y), 5.0, accent);
        if ui.input(|i| i.pointer.any_released())
            && let Some(item) = DragAndDrop::take_payload::<DragItem>(ui.ctx())
        {
            self.ops.push(Op::Drop((*item).clone(), place(lower)));
        }
    }

    fn step(&mut self, ui: &mut Ui, s: &Step, loc: &Loc) {
        let p = palette(ui);
        let selected = self.selected == Some(loc);
        let level = self
            .issues
            .iter()
            .filter(|i| Loc::from_path(&i.path).as_ref() == Some(loc))
            .map(|i| &i.level)
            .max_by_key(|l| matches!(l, Level::Error));
        let border = match level {
            Some(Level::Error) => p.error,
            _ if selected => p.accent,
            _ => p.border,
        };
        let has_bodies = !s.action.bodies().is_empty();

        let row = ui.scope_builder(UiBuilder::new().id_salt(loc).sense(Sense::click_and_drag()), |ui| {
            ui.style_mut().interaction.selectable_labels = false;
            let me = ui.response();
            if me.dragged() {
                ui.set_opacity(0.45);
            }
            // 안쪽 단추 위에 있어도 이 블록을 가리키는 것으로 본다.
            let hovered = me.contains_pointer() && !DragAndDrop::has_any_payload(ui.ctx());
            let border = if hovered && border == p.border { p.accent.gamma_multiply(0.6) } else { border };
            let fill = widgets::feedback(ui, &me, if selected { p.accent_soft } else { p.surface });
            let fill = if selected && !me.is_pointer_button_down_on() { p.accent_soft } else { fill };
            let room = if selected { 112.0 } else { 34.0 };
            Frame::new()
                .fill(fill)
                .stroke(Stroke::new(if selected { 1.5 } else { 1.0 }, border))
                .corner_radius(10)
                .inner_margin(Margin::symmetric(10, 8))
                .show(ui, |ui| {
                    ui.horizontal(|ui| {
                        let kind = match (s.enabled, selected) {
                            (false, _) => Tile::Muted,
                            (_, true) => Tile::Filled,
                            _ => Tile::Soft,
                        };
                        widgets::tile(ui, Icon::Kind(s.action.category()), 26.0, kind);
                        let mut title = bold(s.action.title()).color(p.text);
                        if !s.enabled {
                            title = title.strikethrough().color(p.weak);
                        }
                        ui.label(title);
                        let w = (ui.available_width() - room).max(40.0);
                        ui.allocate_ui(egui::vec2(w, 20.0), |ui| {
                            let sum = s.action.summary().replace('\n', " ");
                            ui.add(egui::Label::new(RichText::new(&sum).color(p.weak)).truncate()).on_hover_text(sum);
                        });
                        ui.with_layout(egui::Layout::right_to_left(egui::Align::Center), |ui| {
                            if selected || hovered {
                                self.buttons(ui, s, loc, selected);
                            } else if let Some(l) = level {
                                let c = match l {
                                    Level::Error => ui.visuals().error_fg_color,
                                    Level::Warning => ui.visuals().warn_fg_color,
                                };
                                ui.colored_label(c, bold("!"));
                            }
                        });
                    });
                });
        });
        let r = row.response.on_hover_cursor(CursorIcon::PointingHand);
        if self.reveal == Some(loc) {
            r.scroll_to_me(Some(egui::Align::Center));
        }
        r.widget_info(|| {
            let label = format!("{}: {}", s.action.title(), s.action.summary());
            egui::WidgetInfo::selected(egui::Role::Button, true, selected, label)
        });
        if r.clicked() {
            self.ops.push(Op::Select(loc.clone()));
        }
        r.context_menu(|ui| {
            if self.menu(ui, s, loc) {
                ui.close();
            }
        });
        r.dnd_set_drag_payload(DragItem::Move(loc.clone()));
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
                Frame::new().inner_margin(Margin { left: 14, ..Default::default() }).show(ui, |ui| {
                    ui.label(RichText::new(&i.text).small().color(c));
                    if let Some(f) = &i.fix {
                        ui.spacing_mut().interact_size.y = 24.0;
                        ui.spacing_mut().button_padding = egui::vec2(9.0, 2.0);
                        if ui.add(widgets::soft(&f.label)).clicked() {
                            self.ops.push(Op::Fix(loc.clone(), f.clone()));
                        }
                    }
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
                        ui.label(bold(name).small().color(p.accent));
                    }
                    self.list(ui, body, &loc.child(slot, 0));
                    let x = ui.min_rect().left() - 12.0;
                    ui.painter().vline(x, top..=ui.min_rect().bottom(), Stroke::new(2.0, p.accent.gamma_multiply(0.35)));
                });
            });
        }
    }

    /// 오른쪽 클릭 메뉴. 무엇을 골랐으면 `true`
    fn menu(&mut self, ui: &mut Ui, s: &Step, loc: &Loc) -> bool {
        let n = self.ops.len();
        ui.set_min_width(170.0);
        let mut item = |ui: &mut Ui, name: &str, key: &str, op: Op| {
            if ui.add(egui::Button::new(name).shortcut_text(key).frame_when_inactive(false)).clicked() {
                self.ops.push(op);
            }
        };
        item(ui, "내용 고치기", "", Op::Select(loc.clone()));
        item(ui, "이 위에 추가", "", Op::Cursor(loc.clone()));
        item(ui, "이 아래에 추가", "", Op::Cursor(loc.next()));
        ui.separator();
        item(ui, "위로 옮기기", "Alt+↑", Op::Nudge(loc.clone(), true));
        item(ui, "아래로 옮기기", "Alt+↓", Op::Nudge(loc.clone(), false));
        ui.separator();
        item(ui, "복사", "Ctrl+C", Op::Copy(loc.clone()));
        item(ui, "잘라내기", "Ctrl+X", Op::Cut(loc.clone()));
        item(ui, "아래에 붙여넣기", "Ctrl+V", Op::Paste(loc.next()));
        item(ui, "블록 복제", "Ctrl+D", Op::Duplicate(loc.clone()));
        ui.separator();
        item(ui, if s.enabled { "실행에서 빼기" } else { "다시 실행하기" }, "", Op::Toggle(loc.clone()));
        item(ui, "블록 삭제", "Delete", Op::Remove(loc.clone()));
        self.ops.len() > n
    }

    /// 블록 오른쪽의 단추. 커서 밑에 갑자기 나타나므로 지우기 같은 동작은 메뉴 안에만 둔다.
    fn buttons(&mut self, ui: &mut Ui, s: &Step, loc: &Loc, selected: bool) {
        ui.spacing_mut().item_spacing.x = 2.0;
        let more = widgets::icon_button(ui, Icon::More, 26.0, "블록 메뉴", "오른쪽 클릭", true);
        if more.clicked() && !selected {
            // 고르지 않으면 커서가 메뉴로 옮겨 가는 순간 이 단추와 메뉴가 함께 사라진다.
            self.ops.push(Op::Select(loc.clone()));
        }
        egui::Popup::menu(&more).show(|ui| {
            if self.menu(ui, s, loc) {
                ui.close();
            }
        });
        if !selected {
            return;
        }
        let b = |t: &str| widgets::ghost(RichText::new(t).size(13.0)).small();
        if ui.add(b("▼")).on_hover_text("아래로 (Alt+↓)").clicked() {
            self.ops.push(Op::Nudge(loc.clone(), false));
        }
        if ui.add(b("▲")).on_hover_text("위로 (Alt+↑)").clicked() {
            self.ops.push(Op::Nudge(loc.clone(), true));
        }
    }
}
