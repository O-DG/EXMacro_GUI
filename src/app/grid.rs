//! 연결한 엑셀 파일의 표 미리보기. 끌어서 범위를 고른다.

use super::theme::{bold, palette};
use eframe::egui::{self, RichText, Sense, Ui};
use egui_extras::{Column, TableBuilder};
use exmacro::addr::{cell_name, num_to_col};
use exmacro::fit;
use exmacro::loose;
use exmacro::preview::{MAX_ROWS, SheetPreview};
use std::collections::HashSet;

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

/// `marks`: 옅은 초록으로 표시할 칸(열, 행)
pub fn show(ui: &mut Ui, s: &SheetPreview, pick: &mut Option<Pick>, marks: &HashSet<(u32, u32)>) {
    if s.total_rows > MAX_ROWS {
        ui.weak(format!("{}행 가운데 앞 {MAX_ROWS}행만 보입니다.", s.total_rows));
    }
    // 열마다 그 열이 든 표의 제목 행. 빈 열은 왼쪽의 표를 따른다.
    let tables = fit::areas(s);
    let titles = |c: u32| tables.iter().rev().find(|a| a.first < c as usize).or(tables.first()).map_or(1, |a| a.head as u32);
    let cols = s.rows.iter().map(Vec::len).max().unwrap_or(0).max(6);
    let rows = s.rows.len().max(6);
    let inside = |c: u32, r: u32| {
        pick.is_some_and(|p| {
            (p.0.min(p.2)..=p.0.max(p.2)).contains(&c)
                && r >= if p.3 == 0 { p.1 } else { p.1.min(p.3) }
                && (p.3 == 0 || r <= p.1.max(p.3))
        })
    };
    let (sel, mark, corner) = (palette(ui).accent.gamma_multiply(0.22), palette(ui).accent_soft, palette(ui).accent);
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
                    if r.on_hover_cursor(HAND).on_hover_text(format!("누르면 {}행부터 끝까지 고릅니다", titles(c) + 1)).clicked() {
                        next = Some((c, titles(c) + 1, c, 0));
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
                        let at = (r as usize - 1, c as usize - 1);
                        let (value, typed) = (s.rows.get(at.0).and_then(|x| x.get(at.1)), s.typed.contains(&at));
                        let (_, resp) = row.col(|ui| {
                            ui.style_mut().interaction.selectable_labels = false;
                            if marks.contains(&(c, r)) {
                                ui.painter().rect_filled(ui.max_rect(), 0, mark);
                            }
                            if inside(c, r) {
                                ui.painter().rect_filled(ui.max_rect(), 0, sel);
                            }
                            if let Some(v) = value.filter(|v| !v.is_empty()) {
                                let t = if r == titles(c) { bold(v) } else { RichText::new(v) };
                                ui.add(egui::Label::new(t).truncate());
                            }
                            if typed {
                                // Excel처럼 왼쪽 위에 작은 세모를 그린다. 글자를 가리지 않게 조금 비켜 둔다.
                                let at = ui.max_rect().left_top() - egui::vec2(3.0, 0.0);
                                let points = vec![at, at + egui::vec2(6.0, 0.0), at + egui::vec2(0.0, 6.0)];
                                ui.painter().add(egui::Shape::convex_polygon(points, corner, egui::Stroke::NONE));
                            }
                        });
                        let mut resp = resp.on_hover_cursor(egui::CursorIcon::Cell);
                        if typed {
                            let (what, to) = if value.is_some_and(|v| loose::date(v).is_some()) { ("날짜", "날짜로") } else { ("숫자", "숫자로") };
                            resp = resp.on_hover_text(format!(
                                "글자로 저장된 {what}입니다. '글자 다듬기' 블록의 '{to} 변환'으로 바꾸면 계산과 정렬이 맞습니다."
                            ));
                        }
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
