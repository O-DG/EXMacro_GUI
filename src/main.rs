#![cfg_attr(not(debug_assertions), windows_subsystem = "windows")]

mod app;

use eframe::egui;

fn main() -> eframe::Result {
    // 인자: .exmacro 파일은 열고, 엑셀 파일은 연결한다.
    let files: Vec<_> = std::env::args_os().skip(1).map(std::path::PathBuf::from).collect();
    let options = eframe::NativeOptions {
        viewport: egui::ViewportBuilder::default()
            .with_title("EXMacro")
            .with_inner_size([1360.0, 860.0])
            .with_min_inner_size([980.0, 600.0])
            .with_drag_and_drop(true),
        ..Default::default()
    };
    eframe::run_native("EXMacro", options, Box::new(|cc| Ok(Box::new(app::App::new(&cc.egui_ctx, &files)))))
}
