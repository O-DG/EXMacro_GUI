//! 화면 전체에서 함께 쓰는 위젯과 아이콘

use super::theme::{ON_ACCENT, bold, palette};
use eframe::egui::{
    self, Button, Color32, CornerRadius, CursorIcon, DragAndDrop, Frame, Margin, Painter, Pos2, Rect, Response, RichText, Role, ScrollArea, Sense,
    Stroke, StrokeKind, Ui, Widget, WidgetInfo, WidgetText, pos2, vec2,
};
use exmacro::model::Category;

#[derive(Clone, Copy, PartialEq)]
pub enum Icon {
    Kind(Category),
    /// 계산
    Sum,
    Logo,
    Sun,
    Moon,
    Undo,
    Redo,
    More,
    Download,
}

/// 글꼴에 없는 기호가 네모로 보이지 않도록 아이콘은 직접 그린다.
pub fn paint_icon(p: &Painter, rect: Rect, icon: Icon, color: Color32) {
    let s = rect.width() / 16.0;
    let at = |x: f32, y: f32| -> Pos2 { rect.min + vec2(x, y) * s };
    let st = Stroke::new(1.5 * s, color);
    let line = |a: (f32, f32), b: (f32, f32)| {
        p.line_segment([at(a.0, a.1), at(b.0, b.1)], st);
    };
    let path = |pts: &[(f32, f32)]| {
        p.line(pts.iter().map(|&(x, y)| at(x, y)).collect(), st);
    };
    let boxed = |x0: f32, y0: f32, x1: f32, y1: f32, r: f32| {
        p.rect_stroke(Rect::from_min_max(at(x0, y0), at(x1, y1)), r * s, st, StrokeKind::Middle);
    };
    let fill = |x0: f32, y0: f32, x1: f32, y1: f32| {
        p.rect_filled(Rect::from_min_max(at(x0, y0), at(x1, y1)), 1.2 * s, color);
    };
    match icon {
        Icon::Kind(Category::Cell) => {
            boxed(2.0, 3.0, 14.0, 13.0, 1.5);
            line((2.0, 8.0), (14.0, 8.0));
            line((7.0, 3.0), (7.0, 13.0));
        }
        Icon::Kind(Category::Style) => {
            path(&[(3.0, 13.0), (8.0, 3.0), (13.0, 13.0)]);
            line((5.0, 9.5), (11.0, 9.5));
        }
        Icon::Kind(Category::Data) => {
            fill(2.5, 9.0, 5.0, 13.5);
            fill(6.8, 5.5, 9.3, 13.5);
            fill(11.0, 2.5, 13.5, 13.5);
        }
        Icon::Kind(Category::Sheet) => {
            boxed(5.0, 2.5, 13.5, 10.5, 1.5);
            path(&[(2.5, 5.5), (2.5, 13.5), (10.5, 13.5)]);
        }
        Icon::Kind(Category::Flow) => {
            path(&[(12.0, 11.5), (4.5, 11.5), (2.8, 10.0), (2.8, 6.0), (4.5, 4.5), (13.0, 4.5)]);
            path(&[(10.5, 2.0), (13.0, 4.5), (10.5, 7.0)]);
        }
        Icon::Kind(Category::Var) => {
            path(&[(5.5, 2.5), (3.5, 4.0), (3.5, 6.5), (2.0, 8.0), (3.5, 9.5), (3.5, 12.0), (5.5, 13.5)]);
            path(&[(10.5, 2.5), (12.5, 4.0), (12.5, 6.5), (14.0, 8.0), (12.5, 9.5), (12.5, 12.0), (10.5, 13.5)]);
        }
        Icon::Kind(Category::Dialog) => {
            path(&[(5.0, 11.0), (2.5, 11.0), (2.5, 3.0), (13.5, 3.0), (13.5, 11.0), (8.0, 11.0), (5.0, 13.8), (5.0, 11.0)]);
        }
        Icon::Kind(Category::File) => {
            path(&[(2.5, 13.0), (2.5, 3.5), (6.5, 3.5), (8.0, 5.5), (13.5, 5.5), (13.5, 13.0), (2.5, 13.0)]);
        }
        Icon::Kind(Category::Etc) => {
            line((3.0, 4.0), (13.0, 4.0));
            line((3.0, 8.0), (13.0, 8.0));
            line((3.0, 12.0), (9.0, 12.0));
        }
        Icon::Sum => {
            path(&[(12.5, 5.0), (12.5, 3.0), (3.8, 3.0), (8.8, 8.0), (3.8, 13.0), (12.5, 13.0), (12.5, 11.0)]);
        }
        Icon::Logo => {
            fill(3.0, 3.0, 13.0, 5.6);
            fill(5.4, 6.8, 13.0, 9.4);
            fill(3.0, 10.6, 10.6, 13.2);
        }
        Icon::Undo => {
            path(&[(3.0, 5.5), (10.0, 5.5), (12.4, 6.6), (13.2, 9.0), (12.4, 11.4), (10.0, 12.5), (6.0, 12.5)]);
            path(&[(5.8, 2.7), (3.0, 5.5), (5.8, 8.3)]);
        }
        Icon::Redo => {
            path(&[(13.0, 5.5), (6.0, 5.5), (3.6, 6.6), (2.8, 9.0), (3.6, 11.4), (6.0, 12.5), (10.0, 12.5)]);
            path(&[(10.2, 2.7), (13.0, 5.5), (10.2, 8.3)]);
        }
        Icon::More => {
            for x in [3.0, 8.0, 13.0] {
                p.circle_filled(at(x, 8.0), 1.5 * s, color);
            }
        }
        Icon::Sun => {
            p.circle_stroke(at(8.0, 8.0), 3.0 * s, st);
            for i in 0..8 {
                let d = egui::Vec2::angled(i as f32 * std::f32::consts::TAU / 8.0);
                let c = at(8.0, 8.0);
                p.line_segment([c + d * 5.2 * s, c + d * 7.0 * s], st);
            }
        }
        Icon::Download => {
            line((8.0, 2.5), (8.0, 10.0));
            path(&[(4.5, 6.8), (8.0, 10.3), (11.5, 6.8)]);
            line((3.0, 13.5), (13.0, 13.5));
        }
        Icon::Moon => {
            // 바깥 원호와 안쪽 원호를 이어 초승달을 만든다.
            let arc = |c: (f32, f32), r: f32, a: f32, b: f32| {
                (0..=14).map(move |i| {
                    let t = (a + (b - a) * i as f32 / 14.0).to_radians();
                    (c.0 + r * t.cos(), c.1 + r * t.sin())
                })
            };
            let pts: Vec<_> = arc((8.0, 8.0), 5.6, -60.0, -330.0).chain(arc((11.0, 5.4), 5.6, 88.0, 210.0)).collect();
            path(&pts);
        }
    }
}

#[derive(Clone, Copy, PartialEq)]
pub enum Tile {
    /// 옅은 딥그린 바탕
    Soft,
    /// 채운 딥그린 바탕(로고, 선택한 블록)
    Filled,
    /// 꺼 둔 블록
    Muted,
}

/// 둥근 바탕 위의 아이콘
pub fn tile(ui: &mut Ui, icon: Icon, size: f32, kind: Tile) {
    let (rect, _) = ui.allocate_exact_size(vec2(size, size), Sense::hover());
    paint_tile(ui, rect, icon, kind);
}

fn paint_tile(ui: &Ui, rect: Rect, icon: Icon, kind: Tile) {
    let (p, size) = (palette(ui), rect.width());
    let (bg, fg) = match kind {
        Tile::Filled => (p.accent_fill, ON_ACCENT),
        Tile::Muted => (p.sunken, p.weak),
        Tile::Soft => (p.accent_soft, p.accent),
    };
    ui.painter().rect_filled(rect, size * 0.28, bg);
    paint_icon(ui.painter(), rect.shrink(size * 0.22), icon, fg);
}

/// 딥그린 단추. 누를 수 있는 상태마다 바탕이 조금씩 달라진다.
pub struct Accent<'a> {
    text: &'a str,
    filled: bool,
}

/// 가장 중요한 동작에 쓰는 채운 단추
pub fn primary(text: &str) -> Accent<'_> {
    Accent { text, filled: true }
}

/// 두 번째로 중요한 동작: 딥그린 글자와 옅은 바탕
pub fn soft(text: &str) -> Accent<'_> {
    Accent { text, filled: false }
}

impl Widget for Accent<'_> {
    fn ui(self, ui: &mut Ui) -> Response {
        let p = palette(ui);
        let (fill, fg) = if self.filled { (p.accent_fill, ON_ACCENT) } else { (p.accent_soft, p.accent) };
        let text = bold(self.text).color(fg);
        // 줄을 바꾸는 배치에서 자리가 모자라면 글자를 꺾지 않고 다음 줄로 간다.
        let galley = WidgetText::from(text.clone()).into_galley(ui, Some(egui::TextWrapMode::Extend), f32::INFINITY, egui::TextStyle::Button);
        if ui.layout().main_wrap() && galley.size().x + 2.0 * ui.spacing().button_padding.x > ui.available_size_before_wrap().x {
            ui.end_row();
        }
        ui.scope(|ui| {
            let w = &mut ui.visuals_mut().widgets;
            for (s, mix, line) in [
                (&mut w.inactive, 0.0, Color32::TRANSPARENT),
                (&mut w.hovered, 0.10, Color32::TRANSPARENT),
                (&mut w.active, 0.18, p.text),
            ] {
                s.weak_bg_fill = fill.lerp_to_gamma(p.text, mix);
                s.bg_stroke = Stroke::new(1.0, line);
            }
            ui.add(Button::new(text))
        })
        .inner
    }
}

/// 가리킴·누름에 맞춘 바탕색. 색이 부드럽게 이어진다.
pub fn feedback(ui: &Ui, r: &Response, idle: Color32) -> Color32 {
    let p = palette(ui);
    if r.is_pointer_button_down_on() {
        return p.press;
    }
    let on = r.contains_pointer() && !DragAndDrop::has_any_payload(ui.ctx()) || r.has_focus();
    let t = ui.ctx().animate_bool_with_time(r.id.with("hover"), on, 0.10);
    let idle = if idle == Color32::TRANSPARENT { p.hover.gamma_multiply(0.0) } else { idle };
    idle.lerp_to_gamma(p.hover, t)
}

/// 표시와 글자를 한 줄로 묶어, 글자를 눌러도 바뀌게 한다.
fn mark(ui: &mut Ui, on: bool, role: Role, label: &str) -> Response {
    let p = palette(ui);
    let text = WidgetText::from(label).into_galley(ui, None, ui.available_width() - 30.0, egui::TextStyle::Body);
    let gap = if label.is_empty() { 0.0 } else { 8.0 };
    let size = vec2(18.0 + gap + text.size().x + 4.0, text.size().y.max(26.0));
    let (rect, r) = ui.allocate_exact_size(size, Sense::click());
    let hot = r.hovered() || r.has_focus();
    let down = r.is_pointer_button_down_on();
    let c = pos2(rect.left() + 10.0, rect.center().y);
    let edge = if hot || on { p.accent } else { p.weak };
    let fill = match (on, down, hot) {
        (true, ..) => p.accent_fill,
        (_, true, _) => p.press,
        (_, _, true) => p.hover,
        _ => p.surface,
    };
    let painter = ui.painter();
    if hot {
        painter.circle_filled(c, 13.0, p.accent.gamma_multiply(0.12));
    }
    if role == Role::RadioButton {
        painter.circle(c, 8.0, fill, Stroke::new(1.2, edge));
        if on {
            painter.circle_filled(c, 3.2, ON_ACCENT);
        }
    } else {
        let b = Rect::from_center_size(c, vec2(16.0, 16.0));
        painter.rect(b, 4, fill, Stroke::new(1.2, edge), StrokeKind::Middle);
        if on {
            let pts = [(-3.8, 0.2), (-1.2, 2.9), (3.9, -2.8)].map(|(x, y)| c + vec2(x, y));
            painter.line(pts.to_vec(), Stroke::new(1.8, ON_ACCENT));
        }
    }
    painter.galley(pos2(rect.left() + 20.0 + gap, rect.center().y - text.size().y / 2.0), text, p.text);
    r.widget_info(|| WidgetInfo::selected(role, true, on, label));
    r.on_hover_cursor(CursorIcon::PointingHand)
}

/// 메뉴에 넣는 긴 목록. egui의 메뉴는 창보다 길면 아래가 잘리므로 목록 안에서 스크롤한다.
pub fn long_list<R>(ui: &mut Ui, add: impl FnOnce(&mut Ui) -> R) -> R {
    ui.style_mut().wrap_mode = Some(egui::TextWrapMode::Extend);
    ScrollArea::vertical().max_height(300.0).show(ui, add).inner
}

/// 메뉴에 넣을 만큼만 보인다.
fn clipped(s: &str) -> String {
    let line = s.replace(['\n', '\r'], " ");
    if line.chars().count() > 40 { line.chars().take(40).chain(['…']).collect() } else { line }
}

/// `(값, 보일 글자)` 가운데 하나를 고르는 단추. 목록은 펼칠 때 만든다.
pub fn pick_from<T>(ui: &mut Ui, id: impl egui::AsIdSalt, button: &str, items: impl FnOnce() -> Vec<(T, String)>) -> Option<T> {
    let mut new = None;
    ui.push_id(id, |ui| {
        ui.menu_button(button, |ui| {
            long_list(ui, |ui| {
                for (v, label) in items() {
                    if ui.button(clipped(&label)).clicked() {
                        new = Some(v);
                        ui.close();
                    }
                }
            });
        });
    });
    new
}

/// 여럿 가운데 하나를 고르는 표시
pub fn radio<T: PartialEq>(ui: &mut Ui, value: &mut T, this: T, label: &str) -> Response {
    let mut r = mark(ui, *value == this, Role::RadioButton, label);
    if r.clicked() && *value != this {
        *value = this;
        r.mark_changed();
    }
    r
}

pub fn check(ui: &mut Ui, value: &mut bool, label: &str) -> Response {
    let mut r = mark(ui, *value, Role::CheckBox, label);
    if r.clicked() {
        *value = !*value;
        r.mark_changed();
    }
    r
}

/// 끌고 있는 블록을 마우스 옆에 보여 준다.
pub fn drag_ghost(ctx: &egui::Context, icon: Icon, title: &str) {
    let Some(at) = ctx.pointer_interact_pos() else { return };
    ctx.set_cursor_icon(CursorIcon::Grabbing);
    egui::Area::new(egui::Id::unique("drag_ghost"))
        .order(egui::Order::Tooltip)
        .interactable(false)
        .fixed_pos(at + vec2(14.0, 10.0))
        .show(ctx, |ui| {
            let p = palette(ui);
            Frame::popup(ui.style()).stroke(Stroke::new(1.5, p.accent)).inner_margin(Margin::symmetric(10, 7)).show(ui, |ui| {
                ui.horizontal(|ui| {
                    tile(ui, icon, 24.0, Tile::Soft);
                    ui.add(egui::Label::new(bold(title)).extend());
                });
            });
        });
}

/// 아이콘만 있는 단추. 이름은 화면 읽기 프로그램과 도움말에 쓴다.
pub fn icon_button(ui: &mut Ui, icon: Icon, size: f32, name: &str, hint: &str, enabled: bool) -> Response {
    let sense = if enabled { Sense::click() } else { Sense::hover() };
    let (rect, r) = ui.allocate_exact_size(vec2(size, size), sense);
    let p = palette(ui);
    if enabled {
        ui.painter().rect_filled(rect, 8, feedback(ui, &r, Color32::TRANSPARENT));
    }
    let c = if enabled { p.text } else { p.weak.gamma_multiply(0.5) };
    paint_icon(ui.painter(), rect.shrink(size * 0.23), icon, c);
    r.widget_info(|| WidgetInfo::labeled(Role::Button, enabled, name));
    let r = if enabled { r.on_hover_cursor(CursorIcon::PointingHand) } else { r };
    r.on_hover_text(format!("{name} ({hint})"))
}

/// 왼쪽 목록의 블록 한 줄
pub fn block_item(ui: &mut Ui, icon: Icon, title: &str, hint: &str) -> Response {
    let (rect, r) = ui.allocate_exact_size(vec2(ui.available_width(), 34.0), Sense::click_and_drag());
    let p = palette(ui);
    ui.painter().rect_filled(rect, 8, feedback(ui, &r, Color32::TRANSPARENT));
    let t = Rect::from_center_size(pos2(rect.left() + 17.0, rect.center().y), vec2(24.0, 24.0));
    paint_tile(ui, t, icon, Tile::Soft);
    let font = egui::TextStyle::Body.resolve(ui.style());
    ui.painter().text(pos2(rect.left() + 38.0, rect.center().y), egui::Align2::LEFT_CENTER, title, font, p.text);
    r.widget_info(|| WidgetInfo::labeled(Role::Button, true, title));
    r.on_hover_cursor(CursorIcon::PointingHand).on_hover_text(hint)
}

/// 평소에는 글자만 보이는 단추
pub fn ghost<'a>(text: impl Into<RichText>) -> Button<'a> {
    Button::new(text.into()).frame_when_inactive(false)
}

pub fn card(ui: &Ui) -> Frame {
    let p = palette(ui);
    Frame::new().fill(p.surface).stroke(Stroke::new(1.0, p.border)).corner_radius(10).inner_margin(12)
}

/// 둘 이상 가운데 하나를 고르는 이어진 단추
pub fn segmented<T: PartialEq + Copy>(ui: &mut Ui, value: &mut T, items: &[(T, &str)], width: f32) {
    let p = palette(ui);
    Frame::new().fill(p.sunken).corner_radius(9).inner_margin(3).show(ui, |ui| {
        ui.spacing_mut().item_spacing.x = 2.0;
        ui.horizontal(|ui| {
            let w = (width - 6.0 - 2.0 * (items.len() as f32 - 1.0)) / items.len() as f32;
            for &(v, label) in items {
                let on = *value == v;
                let text = if on { bold(label).color(p.accent) } else { RichText::new(label).color(p.weak) };
                let mut b = Button::new(text).min_size(vec2(w, 26.0)).corner_radius(7).selected(on);
                b = if on { b.fill(p.surface).stroke(Stroke::new(1.0, p.border)) } else { b.frame_when_inactive(false) };
                if ui.add(b).clicked() {
                    *value = v;
                }
            }
        });
    });
}

/// 화이트/블랙 테마 전환 단추. 누르면 `true`
pub fn theme_toggle(ui: &mut Ui, dark: bool) -> Response {
    let p = palette(ui);
    let (rect, r) = ui.allocate_exact_size(vec2(58.0, 30.0), Sense::click());
    let t = ui.ctx().animate_bool(r.id, dark);
    let line = if r.hovered() || r.has_focus() { p.accent } else { p.border };
    let round = CornerRadius::same(15);
    ui.painter().rect(rect, round, p.sunken, Stroke::new(1.0, line), StrokeKind::Inside);
    let x = egui::lerp(rect.left() + 15.0..=rect.right() - 15.0, t);
    ui.painter().circle_filled(pos2(x, rect.center().y), 11.5, p.accent_fill);
    for (icon, cx, on) in [(Icon::Sun, rect.left() + 15.0, !dark), (Icon::Moon, rect.right() - 15.0, dark)] {
        let c = if on { ON_ACCENT } else { p.weak };
        paint_icon(ui.painter(), Rect::from_center_size(pos2(cx, rect.center().y), vec2(14.0, 14.0)), icon, c);
    }
    r.widget_info(|| WidgetInfo::selected(Role::Switch, true, dark, "블랙 테마"));
    r.on_hover_cursor(CursorIcon::PointingHand)
        .on_hover_text(if dark { "화이트 테마로 바꾸기" } else { "블랙 테마로 바꾸기" })
}

/// 왼쪽에 이름을, 오른쪽에 입력칸을 둔다.
pub fn labeled(ui: &mut Ui, width: f32, label: &str, add: impl FnOnce(&mut Ui)) {
    ui.horizontal(|ui| {
        let left = egui::Layout::left_to_right(egui::Align::Center);
        ui.allocate_ui_with_layout(egui::vec2(width, ui.spacing().interact_size.y), left, |ui| {
            ui.set_min_width(width);
            ui.add(egui::Label::new(RichText::new(label).weak()).truncate());
        });
        ui.vertical(add);
    });
}

/// 색으로 뜻을 전하는 한 줄 안내
pub fn notice(ui: &mut Ui, color: Color32, text: &str) {
    Frame::new()
        .fill(color.gamma_multiply(0.10))
        .corner_radius(8)
        .inner_margin(Margin::symmetric(10, 7))
        .show(ui, |ui| {
            ui.set_width(ui.available_width());
            ui.colored_label(color, text);
        });
}
