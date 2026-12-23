//! 연결한 엑셀 파일의 표 미리보기. 끌어서 범위를 고른다.

use super::theme::{bold, palette};
use eframe::egui::{self, RichText, Sense, Ui};
use egui_extras::{Column, TableBuilder};
use exmacro::addr::{cell_name, num_to_col};
use exmacro::preview::SheetPreview;

const HAND: egui::CursorIcon = egui::CursorIcon::PointingHand;

/// 고른 범위: (열1, 행1, 열2, 행2). 열 제목을 누르면 행2가 0이다(끝까지).
pub type Pick = (u32, u32, u32, u32);

pub fn pick_text(p: Pick) -> String {
    let (c1, c2) = (p.0.min(p.2), p.0.max(p.2));
    if p.3 == 0 {
        return format!("{}:{}", cell_name(c1, p.1), num_to_col(c2));
    }
    let (r1, r2) = (p.1.min(p.3), p.1.max(p.3));
    if (c1, r1) == (c2, r2) {
        cell_name(c1, r1)
    } else {
        format!("{}:{}", cell_name(c1, r1), cell_name(c2, r2))
    }
}

pub fn show(ui: &mut Ui, s: &SheetPreview, pick: &mut Option<Pick>) {
    let cols = s.rows.iter().map(Vec::len).max().unwrap_or(0).max(6);
    let rows = s.rows.len().max(6);
    let inside = |c: u32, r: u32| {
        pick.is_some_and(|p| {
            (p.0.min(p.2)..=p.0.max(p.2)).contains(&c)
                && r >= if p.3 == 0 { p.1 } else { p.1.min(p.3) }
                && (p.3 == 0 || r <= p.1.max(p.3))
        })
    };
    let sel = palette(ui).accent.gamma_multiply(0.22);
    let mut next = *pick;
    egui::ScrollArea::horizontal().show(ui, |ui| {
        TableBuilder::new(ui)
            .striped(true)
            .sense(Sense::click_and_drag())
            .column(Column::exact(40.0))
            .columns(Column::initial(96.0).at_least(40.0).clip(true).resizable(true), cols)
            .header(24.0, |mut h| {
                h.col(|_| {});
                for c in 1..=cols as u32 {
                    let (_, r) = h.col(|ui| {
                        ui.style_mut().interaction.selectable_labels = false;
                        ui.label(bold(num_to_col(c)).weak());
                    });
                    if r.on_hover_cursor(HAND).on_hover_text("누르면 2행부터 끝까지 고릅니다").clicked() {
                        next = Some((c, 2, c, 0));
                    }
                }
            })
            .body(|body| {
                body.rows(24.0, rows, |mut row| {
                    let r = row.index() as u32 + 1;
                    let (_, head) = row.col(|ui| {
                        ui.style_mut().interaction.selectable_labels = false;
                        ui.weak(r.to_string());
                    });
                    if head.on_hover_cursor(HAND).on_hover_text("누르면 이 행을 고릅니다").clicked() {
                        next = Some((1, r, s.total_cols.max(1) as u32, r));
                    }
                    for c in 1..=cols as u32 {
                        let (_, resp) = row.col(|ui| {
                            ui.style_mut().interaction.selectable_labels = false;
                            if inside(c, r) {
                                ui.painter().rect_filled(ui.max_rect(), 0, sel);
                            }
                            let v = s.rows.get(r as usize - 1).and_then(|x| x.get(c as usize - 1));
                            if let Some(v) = v.filter(|v| !v.is_empty()) {
                                let t = if r == 1 { bold(v) } else { RichText::new(v) };
                                ui.add(egui::Label::new(t).truncate());
                            }
                        });
                        let resp = resp.on_hover_cursor(egui::CursorIcon::Cell);
                        if resp.drag_started() || resp.clicked() {
                            next = Some((c, r, c, r));
                        } else if resp.contains_pointer()
                            && resp.ctx.input(|i| i.pointer.primary_down() && i.pointer.is_decidedly_dragging())
                            && let Some(p) = &mut next
                            && p.3 != 0
                        {
                            (p.2, p.3) = (c, r);
                        }
                    }
                });
            });
    });
    *pick = next;
}
