#![cfg_attr(not(debug_assertions), windows_subsystem = "windows")]

mod app;

use eframe::egui;
use exmacro::update;

fn main() -> std::process::ExitCode {
    // 실행 파일 하나로 AI 앱과도 연결할 수 있게 한다.
    if std::env::args_os().nth(1).is_some_and(|a| a == "--mcp") {
        return if exmacro::mcp::run().is_ok() { 0 } else { 1 }.into();
    }
    // 인자: .exmacro 파일은 열고, 엑셀 파일은 연결한다.
    let (flags, files): (Vec<_>, Vec<_>) = std::env::args_os().skip(1).partition(|a| a == update::UPDATED_ARG);
    let files: Vec<_> = files.into_iter().map(std::path::PathBuf::from).collect();
    let updated = !flags.is_empty();
    update::clean_up(updated);
    let options = eframe::NativeOptions {
        viewport: egui::ViewportBuilder::default()
            .with_title("EXMacro")
            .with_icon(app::theme::app_icon())
            .with_inner_size([1360.0, 860.0])
            .with_min_inner_size([1040.0, 600.0])
            .with_drag_and_drop(true),
        ..Default::default()
    };
    let start = |cc: &eframe::CreationContext| {
        let mut app = app::App::new(&cc.egui_ctx, &files, app::theme::Settings::load());
        if updated {
            app.toast(app::Toast::Info, format!("{} 버전으로 업데이트했습니다.", update::VERSION));
        }
        app.check_updates(false);
        app
    };
    let r = eframe::run_native("EXMacro", options, Box::new(|cc| Ok(Box::new(start(cc)))));
    if let Err(e) = r {
        // 창이 없는 프로그램이라 알려 주지 않으면 아무 일도 없는 것처럼 보인다.
        rfd::MessageDialog::new()
            .set_level(rfd::MessageLevel::Error)
            .set_title("EXMacro")
            .set_description(format!("화면을 열 수 없습니다. 그래픽 드라이버를 업데이트한 뒤 다시 시도하세요.\n\n{e}"))
            .show();
        return 1.into();
    }
    0.into()
}
