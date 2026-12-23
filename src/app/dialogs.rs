//! 적용·연동 대화상자

use super::theme::{bold, palette};
use super::widgets::{card, check, notice, primary, radio};
use super::{App, Job, Msg, Toast};
use eframe::egui::{self, RichText, TextEdit, Ui};
use exmacro::apply::Applied;
use exmacro::codegen::{Lang, generate};
use exmacro::{apply, excel, gsheet, update};
use std::path::PathBuf;
use std::sync::Arc;
use std::sync::atomic::Ordering::Relaxed;

pub struct ExcelDialog {
    pub new_file: bool,
    pub source: Option<PathBuf>,
    pub output: Option<PathBuf>,
    pub done: Option<Applied>,
    pub error: Option<String>,
}

#[derive(Default)]
pub struct GoogleDialog {
    pub clasp: Option<gsheet::Clasp>,
    /// `None`이면 확인 중
    pub logged_in: Option<Result<bool, String>>,
    pub done: Option<gsheet::Pushed>,
    pub error: Option<String>,
}

pub struct UpdateDialog {
    pub state: UpdateState,
    pub progress: Arc<update::Progress>,
}

pub enum UpdateState {
    Checking,
    Latest,
    Available,
    Failed(String),
}

pub enum Dialog {
    Excel(ExcelDialog),
    Google(GoogleDialog),
    /// 저장하지 않은 내용을 버려도 되는지 묻는다.
    Discard(Pending),
    Help,
    /// Claude 같은 AI 앱에서 EXMacro를 쓰는 방법
    Mcp,
    Update(UpdateDialog),
}

#[derive(Clone)]
pub enum Pending {
    New,
    Open(Option<PathBuf>),
    Close,
    /// 내려받은 새 버전으로 바꾸고 다시 켠다.
    Update(PathBuf),
}

fn path_label(ui: &mut Ui, p: &Option<PathBuf>) {
    match p {
        Some(p) => {
            // 긴 경로가 잘려도 파일 이름은 보이게 이름을 먼저 적는다.
            ui.label(bold(p.file_name().unwrap_or_default().to_string_lossy()));
            let dir = p.parent().unwrap_or(p).display().to_string();
            ui.add(egui::Label::new(RichText::new(&dir).small().weak()).truncate()).on_hover_text(dir);
        }
        None => {
            ui.weak("(고르지 않음)");
        }
    }
}

/// AI 앱의 설정 파일에 넣을 내용
fn mcp_config(exe: &str) -> String {
    let v = serde_json::json!({ "mcpServers": { "exmacro": { "command": exe, "args": ["--mcp"] } } });
    serde_json::to_string_pretty(&v).unwrap_or_default()
}

impl App {
    pub fn show_dialog(&mut self, ctx: &egui::Context) {
        let Some(mut d) = self.dialog.take() else { return };
        let mut keep = true;
        let frame = egui::Frame::window(&ctx.global_style()).inner_margin(24);
        let m = egui::Modal::new(egui::Id::unique("dialog")).frame(frame).show(ctx, |ui| {
            ui.set_width(540.0);
            match &mut d {
                Dialog::Excel(x) => keep = self.excel_dialog(ui, x),
                Dialog::Google(g) => keep = self.google_dialog(ui, g),
                Dialog::Discard(p) => {
                    ui.heading("저장하지 않은 내용이 있습니다");
                    ui.label("저장하지 않으면 바꾼 내용이 사라집니다.");
                    ui.add_space(8.0);
                    ui.horizontal(|ui| {
                        let p = p.clone();
                        if ui.add(primary("저장하고 계속")).clicked() && self.save(false) {
                            keep = false;
                            self.proceed(ui.ctx(), p.clone());
                        }
                        if ui.button("저장하지 않고 계속").clicked() {
                            keep = false;
                            self.saved = self.project.clone();
                            self.proceed(ui.ctx(), p);
                        }
                        if ui.button("취소").clicked() {
                            keep = false;
                        }
                    });
                }
                Dialog::Mcp => keep = self.mcp_dialog(ui),
                Dialog::Update(u) => keep = self.update_dialog(ui, u),
                Dialog::Help => {
                    ui.heading("빠른 사용법");
                    for t in [
                        "1. 왼쪽 '템플릿'에서 비슷한 매크로를 고르거나 '블록'을 눌러 차례로 쌓습니다.",
                        "2. '엑셀 파일 연결'로 대상 파일을 열면 시트와 열 이름을 골라 넣을 수 있습니다.",
                        "3. 블록을 누르면 오른쪽에서 내용을 고칩니다. 끌어서 순서를 바꿀 수 있습니다.",
                        "4. '엑셀에 적용' 또는 '구글시트에 적용'을 누릅니다.",
                    ] {
                        ui.label(t);
                    }
                    ui.add_space(6.0);
                    ui.label(bold("범위 쓰는 법"));
                    ui.label("A1 셀 하나 · A1:D10 고정 범위 · A2:D 2행부터 마지막 데이터까지 · * 전체 데이터");
                    ui.label(bold("글자 안에 값 넣기"));
                    ui.label("{변수이름} · {오늘} · {지금} · 반복 안에서는 {행}, {열:B}");
                    ui.label(bold("단축키"));
                    ui.label("Ctrl+S 저장 · Ctrl+Z 되돌리기 · Ctrl+Y 다시 하기 · Delete 삭제 · Ctrl+D 복제 · Alt+↑↓ 이동");
                    ui.add_space(8.0);
                    if ui.button("닫기").clicked() {
                        keep = false;
                    }
                }
            }
        });
        if m.should_close() && self.busy.is_none() {
            keep = false;
        }
        // 대화상자 안에서 다른 대화상자를 열었으면 그것을 유지한다.
        if keep && self.dialog.is_none() {
            self.dialog = Some(d);
        }
    }

    fn problems(&self, ui: &mut Ui) -> bool {
        let n = self.issues.iter().filter(|i| i.level == exmacro::validate::Level::Error).count();
        if n > 0 {
            notice(
                ui,
                palette(ui).error,
                &format!("고쳐야 할 오류가 {n}개 있습니다. 닫고 빨간색 블록을 확인하세요."),
            );
        }
        n > 0
    }

    pub fn open_excel_dialog(&mut self) {
        let source = self.preview.as_ref().map(|p| p.path.clone());
        self.dialog = Some(Dialog::Excel(ExcelDialog {
            new_file: false,
            output: source.as_deref().map(apply::default_output),
            source,
            done: None,
            error: None,
        }));
    }

    fn excel_dialog(&mut self, ui: &mut Ui, x: &mut ExcelDialog) -> bool {
        let mut keep = true;
        ui.heading("엑셀에 적용");
        ui.add_space(4.0);
        if let Some(done) = &x.done {
            notice(ui, palette(ui).accent, "적용했습니다.");
            path_label(ui, &Some(done.output.clone()));
            for n in &done.notes {
                ui.label(format!("• {n}"));
            }
            if let Some(b) = &done.backup {
                ui.label(format!("• 이전 파일 백업: {}", b.file_name().unwrap_or_default().to_string_lossy()));
            }
            ui.add_space(6.0);
            ui.label("Excel에서 노란색 '콘텐츠 사용'을 누른 뒤 Alt+F8에서 실행하거나, 아래에서 바로 실행하세요.");
            ui.add_space(6.0);
            for (name, id) in &done.macros {
                ui.horizontal(|ui| {
                    let ready = self.busy.is_none() && excel::is_installed();
                    if ui.add_enabled(ready, egui::Button::new("▶ 열고 실행")).clicked() {
                        let (path, id) = (done.output.clone(), id.clone());
                        self.start("Excel에서 실행하는 중…", move || {
                            Msg::Ran(excel::open_and_run(&path, &id).map_err(|e| format!("{e:#}")))
                        });
                    }
                    ui.label(name);
                });
            }
            ui.add_space(8.0);
            ui.horizontal(|ui| {
                if ui.button("파일 열기").clicked()
                    && let Err(e) = open::that_detached(&done.output)
                {
                    self.toast(Toast::Error, format!("파일을 열 수 없습니다: {e}"));
                }
                if ui.button("닫기").clicked() {
                    keep = false;
                }
            });
            return keep;
        }

        let bad = self.problems(ui);
        radio(ui, &mut x.new_file, false, "기존 엑셀 파일에 넣기");
        radio(ui, &mut x.new_file, true, "매크로가 든 새 엑셀 파일 만들기");
        ui.add_space(4.0);
        if !x.new_file {
            ui.horizontal(|ui| {
                if ui.button("엑셀 파일 고르기…").clicked()
                    && let Some(p) = super::pick_excel()
                {
                    x.output = Some(apply::default_output(&p));
                    x.source = Some(p);
                }
                path_label(ui, &x.source);
            });
        }
        ui.horizontal(|ui| {
            if ui.button("저장할 위치…").clicked() {
                let mut f = rfd::FileDialog::new().add_filter("매크로 사용 통합 문서", &["xlsm"]);
                if let Some(o) = &x.output {
                    f = f.set_file_name(o.file_name().unwrap_or_default().to_string_lossy());
                    if let Some(d) = o.parent() {
                        f = f.set_directory(d);
                    }
                } else {
                    f = f.set_file_name(format!("{}.xlsm", self.project.name));
                }
                if let Some(p) = f.save_file() {
                    x.output = Some(p.with_extension("xlsm"));
                }
            }
            path_label(ui, &x.output);
        });
        // 이미 만들어 둔 .xlsm이 있으면 원본 .xlsx로 덮어써서 작업 내용을 잃지 않게 한다.
        let mut use_existing = false;
        if let (false, Some(s), Some(o)) = (x.new_file, &x.source, &x.output)
            && s != o
            && o.exists()
        {
            notice(
                ui,
                palette(ui).warn,
                "저장할 파일이 이미 있습니다. 그대로 적용하면 원본 파일의 내용으로 바뀝니다(이전 파일은 백업).",
            );
            use_existing = ui.button("이미 있는 .xlsm에 매크로만 넣기").clicked();
        }
        if use_existing {
            x.source = x.output.clone();
        }
        ui.weak("매크로가 든 파일은 .xlsm으로 저장됩니다. .xlsx 원본은 바꾸지 않고, 덮어쓸 때는 백업을 남깁니다.");
        if let Some(e) = &x.error {
            notice(ui, palette(ui).error, e);
        }
        ui.add_space(8.0);
        ui.horizontal(|ui| {
            let ready = !bad && self.busy.is_none() && x.output.is_some() && (x.new_file || x.source.is_some());
            if ui.add_enabled(ready, primary("적용")).clicked()
                && let Some(out) = x.output.clone()
            {
                x.error = None;
                let p = self.project.clone();
                let src = if x.new_file { None } else { x.source.clone() };
                self.start("엑셀 파일에 넣는 중…", move || {
                    Msg::Applied(
                        match src {
                            Some(s) => apply::apply_to_excel(&p, &s, &out),
                            None => apply::new_workbook(&p, &[], &out),
                        }
                        .map_err(|e| format!("{e:#}")),
                    )
                });
            }
            if ui.button("취소").clicked() {
                keep = false;
            }
            self.busy_label(ui);
        });
        keep
    }

    pub fn open_google_dialog(&mut self) {
        let clasp = gsheet::Clasp::find();
        let mut g = GoogleDialog { clasp: clasp.clone(), ..Default::default() };
        // npx는 처음에 프로그램을 내려받으므로 사용자가 단추를 누를 때까지 실행하지 않는다.
        if let Some(c) = clasp.filter(|c| !c.via_npx) {
            self.start("로그인 상태를 확인하는 중…", move || Msg::Login(c.logged_in().map_err(|e| format!("{e:#}"))));
        } else {
            g.logged_in = Some(Ok(false));
        }
        self.dialog = Some(Dialog::Google(g));
    }

    fn google_dialog(&mut self, ui: &mut Ui, g: &mut GoogleDialog) -> bool {
        let mut keep = true;
        ui.heading("구글시트에 적용");
        ui.add_space(4.0);
        let bad = self.problems(ui);
        ui.label("구글시트 주소");
        let before = gsheet::sheet_id(&self.project.google.sheet_url);
        ui.add(
            TextEdit::singleline(&mut self.project.google.sheet_url)
                .hint_text("https://docs.google.com/spreadsheets/d/…")
                .desired_width(f32::INFINITY),
        );
        let id = gsheet::sheet_id(&self.project.google.sheet_url);
        if before.is_some() && id != before {
            // 다른 시트의 스크립트를 덮어쓰지 않게 연결을 끊는다.
            self.project.google.script_id.clear();
        }
        if id.is_none() && !self.project.google.sheet_url.trim().is_empty() {
            notice(ui, palette(ui).warn, "구글시트 주소가 아닙니다.");
        }

        ui.add_space(6.0);
        card(ui).show(ui, |ui| {
            ui.set_width(ui.available_width());
            ui.label(bold("방법 1. 자동 적용 (Google clasp 사용)"));
            match &g.clasp {
                None => {
                    ui.label("Node.js가 없어 자동 적용을 쓸 수 없습니다. 설치하거나 방법 2를 쓰세요.");
                    ui.hyperlink_to("Node.js 내려받기", "https://nodejs.org/");
                }
                Some(c) => {
                    ui.label("처음 한 번만 Google 로그인과 Apps Script API 사용 설정이 필요합니다.");
                    if c.via_npx {
                        ui.weak("'로그인'을 누르면 Google의 clasp을 npm에서 내려받아 실행합니다.");
                    }
                    if let Some(Err(e)) = &g.logged_in {
                        notice(ui, palette(ui).error, e);
                    }
                    let logged = matches!(g.logged_in, Some(Ok(true)));
                    ui.horizontal(|ui| {
                        let idle = self.busy.is_none();
                        if logged {
                            ui.colored_label(palette(ui).accent, "로그인됨");
                        } else if ui.add_enabled(idle, egui::Button::new("로그인")).clicked() {
                            let c = c.clone();
                            self.start("브라우저에서 Google 로그인을 마쳐 주세요…", move || {
                                let r = c.logged_in().and_then(|ok| if ok { Ok(true) } else { c.login().map(|_| true) });
                                Msg::Login(r.map_err(|e| format!("{e:#}")))
                            });
                        }
                        ui.hyperlink_to("API 사용 설정", gsheet::API_SETTINGS_URL);
                        if ui.add_enabled(idle && logged && !bad && id.is_some(), primary("자동 적용")).clicked() {
                            g.error = None;
                            g.done = None;
                            let (c, p) = (c.clone(), self.project.clone());
                            self.start("구글시트에 올리는 중…", move || {
                                Msg::Pushed(gsheet::push(&c, &p).map_err(|e| format!("{e:#}")))
                            });
                        }
                        self.busy_label(ui);
                    });
                    let more = ui.collapsing("이미 있는 스크립트에 넣기", |ui| {
                        ui.label("시트에서 확장 프로그램 > Apps Script를 연 주소나 스크립트 ID를 넣으면, 다른 파일은 그대로 두고 EXMacro 파일만 바꿉니다. 비우면 새 스크립트를 만듭니다.");
                        ui.add(
                            TextEdit::singleline(&mut self.project.google.script_id)
                                .hint_text("스크립트 ID 또는 주소")
                                .desired_width(f32::INFINITY),
                        );
                    });
                    more.header_response.on_hover_cursor(egui::CursorIcon::PointingHand);
                }
            }
            if let Some(e) = &g.error {
                notice(ui, palette(ui).error, e);
            }
            if let Some(d) = &g.done {
                notice(ui, palette(ui).accent, "적용했습니다. 시트를 새로 고치면 위쪽에 매크로 메뉴가 생깁니다.");
                for n in &d.notes {
                    ui.label(format!("• {n}"));
                }
                if let Some(id) = &id
                    && ui.button("시트 열기").clicked()
                {
                    let _ = open::that_detached(gsheet::sheet_url(id));
                }
            }
        });
        ui.add_space(6.0);
        card(ui).show(ui, |ui| {
            ui.set_width(ui.available_width());
            ui.label(bold("방법 2. 직접 붙여 넣기 (설치 필요 없음)"));
            ui.label("1. 아래 단추를 누르면 코드가 복사되고 시트가 열립니다.");
            ui.label("2. 시트에서 확장 프로그램 > Apps Script를 엽니다.");
            ui.label("3. 내용을 지우고 Ctrl+V로 붙여 넣은 뒤 저장(Ctrl+S)하고 시트를 새로 고칩니다.");
            if ui.add_enabled(!bad, egui::Button::new("코드 복사하고 시트 열기")).clicked() {
                ui.ctx().copy_text(generate(&self.project, Lang::Gas).code);
                let url = id.as_deref().map_or("https://sheets.new".to_string(), gsheet::sheet_url);
                match open::that_detached(url) {
                    Ok(()) => self.toast(Toast::Info, "Apps Script 코드를 복사했습니다."),
                    Err(e) => self.toast(Toast::Error, format!("브라우저를 열 수 없습니다: {e}")),
                }
            }
        });
        ui.add_space(6.0);
        if ui.add_enabled(self.busy.is_none(), egui::Button::new("닫기")).clicked() {
            keep = false;
        }
        keep
    }

    fn mcp_dialog(&mut self, ui: &mut Ui) -> bool {
        ui.heading("AI 연결 (MCP)");
        ui.label("Claude 같은 AI 앱에 EXMacro를 연결하면, 말로 부탁해서 매크로를 만들고 엑셀 파일에 넣을 수 있습니다.");
        ui.weak("매크로 실행과 구글시트 올리기는 AI가 하지 않습니다. 결과를 확인한 뒤 직접 하세요.");
        let exe = std::env::current_exe().unwrap_or_default().display().to_string();
        let json = mcp_config(&exe);
        let command = format!("claude mcp add --scope user exmacro -- \"{exe}\" --mcp");
        for (title, how, text) in [
            ("Claude 데스크톱 등 설정 파일을 쓰는 앱", "앱의 MCP 설정 파일에 넣고 앱을 다시 시작하세요.", &json),
            ("Claude Code", "터미널에서 실행하세요.", &command),
        ] {
            card(ui).show(ui, |ui| {
                ui.set_width(ui.available_width());
                ui.horizontal(|ui| {
                    ui.label(bold(title));
                    ui.with_layout(egui::Layout::right_to_left(egui::Align::Center), |ui| {
                        if ui.button("복사").clicked() {
                            ui.ctx().copy_text(text.clone());
                            self.toast(Toast::Info, "복사했습니다.");
                        }
                    });
                });
                ui.weak(how);
                ui.label(RichText::new(text).monospace().size(12.0));
            });
        }
        !ui.button("닫기").clicked()
    }

    fn update_dialog(&mut self, ui: &mut Ui, u: &mut UpdateDialog) -> bool {
        ui.heading("업데이트");
        ui.weak(format!("지금 쓰는 버전: {}", update::VERSION));
        ui.add_space(4.0);
        let kind = update::kind();
        let busy = self.busy.is_some();
        match (&u.state, &self.release) {
            (UpdateState::Checking, _) => {
                ui.horizontal(|ui| {
                    ui.spinner();
                    ui.label("새 버전을 확인하는 중…");
                });
            }
            (UpdateState::Latest, _) => notice(ui, palette(ui).accent, "가장 새로운 버전입니다."),
            (UpdateState::Failed(e), _) => notice(ui, palette(ui).error, e),
            (UpdateState::Available, Some(r)) => {
                card(ui).show(ui, |ui| {
                    ui.set_width(ui.available_width());
                    ui.label(bold(format!("새 버전 {}", r.version)));
                    egui::ScrollArea::vertical().max_height(200.0).show(ui, |ui| {
                        for n in &r.notes {
                            ui.label(format!("• {n}"));
                        }
                    });
                });
                let size = update::asset(r, kind).size.max(1);
                if busy {
                    let part = u.progress.done.load(Relaxed) as f32 / size as f32;
                    ui.add(egui::ProgressBar::new(part).text(format!("내려받는 중 {:.0}%", part * 100.0)));
                } else if kind == update::Kind::Managed {
                    ui.label("이 앱은 스스로 업데이트할 수 없습니다. 내려받기 페이지에서 새 파일을 받아 설치하세요.");
                } else {
                    ui.weak(format!("{:.0}MB를 내려받은 뒤 앱이 다시 켜집니다.", size as f64 / 1e6));
                }
            }
            (UpdateState::Available, None) => {}
        }
        ui.add_space(8.0);
        let mut keep = true;
        ui.horizontal(|ui| {
            match (&u.state, &self.release) {
                (UpdateState::Available, Some(r)) if kind != update::Kind::Managed && !busy => {
                    if ui.add(primary("지금 업데이트")).clicked() {
                        u.progress = Arc::default();
                        let (r, p) = (r.clone(), u.progress.clone());
                        self.start("새 버전을 내려받는 중…", move || {
                            Msg::Downloaded(update::download(&r, kind, &p).map_err(|e| format!("{e:#}")))
                        });
                    }
                }
                (UpdateState::Failed(_), _) if ui.add(primary("다시 시도")).clicked() => {
                    self.check_updates(true);
                    keep = false;
                }
                _ => {}
            }
            if matches!(u.state, UpdateState::Available | UpdateState::Failed(_)) && ui.button("내려받기 페이지").clicked() {
                let _ = open::that_detached(update::page_url());
            }
            if busy {
                if ui.button("취소").clicked() {
                    u.progress.cancel.store(true, Relaxed);
                }
            } else if ui.button("닫기").clicked() {
                keep = false;
            }
        });
        ui.add_space(4.0);
        let mut auto = !self.settings.skip_update_check;
        if check(ui, &mut auto, "앱을 켤 때 새 버전 확인").clicked() {
            self.settings.skip_update_check = !auto;
            if let Err(e) = self.settings.save() {
                self.toast(Toast::Error, format!("설정을 저장하지 못했습니다: {e}"));
            }
        }
        keep
    }

    fn busy_label(&self, ui: &mut Ui) {
        if let Some(Job { label, .. }) = &self.busy {
            ui.spinner();
            ui.weak(*label);
        }
    }
}
