//! EXMacro 화면

mod blocks;
mod dialogs;
mod grid;
mod props;
pub mod theme;
#[cfg(test)]
mod ui_tests;
mod widgets;

use blocks::{Blocks, DragItem, Op};
use dialogs::{Dialog, Pending, UpdateDialog, UpdateState};
use eframe::egui::{self, Align, CentralPanel, Key, Layout, Modifiers, Panel, RichText, ScrollArea, TextEdit, Ui};
use exmacro::codegen::{self, Lang, highlight};
use exmacro::model::*;
use exmacro::preview::{self, Preview};
use exmacro::templates::{self, Template};
use exmacro::tree::{self, Loc};
use exmacro::validate::{self, Issue, Level};
use exmacro::{addr, apply, gsheet, store, update};
use std::path::{Path, PathBuf};
use std::sync::mpsc::{Receiver, channel};
use std::time::{Duration, Instant};
use theme::{Settings, bold, palette};
use widgets::{Icon, Tile};

#[derive(Clone, Copy, PartialEq)]
pub enum Toast {
    Info,
    Error,
}

/// 백그라운드 작업의 결과
pub enum Msg {
    Applied(Result<apply::Applied, String>),
    Ran(Result<(), String>),
    Login(Result<bool, String>),
    Pushed(Result<gsheet::Pushed, String>),
    Preview(Result<Preview, String>),
    /// 새 버전을 내려받은 위치
    Downloaded(Result<PathBuf, String>),
}

pub struct Job {
    label: &'static str,
    rx: Receiver<Msg>,
}

#[derive(Clone, Copy, PartialEq)]
enum LeftTab {
    Templates,
    Blocks,
}

pub struct App {
    project: Project,
    path: Option<PathBuf>,
    saved: Project,
    current: usize,
    selected: Option<Loc>,
    /// 새 블록이 들어갈 자리
    cursor: Loc,
    undo: Vec<Project>,
    redo: Vec<Project>,
    /// 마지막으로 되돌리기 기록에 반영한 상태
    stable: Project,
    changed_at: Option<Instant>,
    lang: Lang,
    left: LeftTab,
    search: String,
    preview: Option<Preview>,
    sheet: usize,
    pick: Option<grid::Pick>,
    issues: Vec<Issue>,
    code: [String; 2],
    computed_for: Option<(Project, Option<PathBuf>)>,
    toasts: Vec<(Toast, String, Instant)>,
    dialog: Option<Dialog>,
    busy: Option<Job>,
    templates: Vec<Template>,
    palette: Vec<Action>,
    settings: Settings,
    /// 새 버전 확인. 시작할 때 다른 작업을 막지 않도록 `busy`와 따로 둔다.
    checking: Option<Receiver<Result<Option<update::Release>, String>>>,
    release: Option<update::Release>,
}

pub fn pick_excel() -> Option<PathBuf> {
    rfd::FileDialog::new().add_filter("엑셀 파일", &["xlsx", "xlsm", "xls", "xlsb", "csv"]).pick_file()
}

/// 블록이 '각 행마다 반복' 안에 있는가?
fn in_row(steps: &[Step], loc: &Loc) -> bool {
    let mut row = false;
    for d in 0..loc.parents.len() {
        let outer = Loc { parents: loc.parents[..d].to_vec(), index: loc.parents[d].0 };
        match tree::get(steps, &outer).map(|s| &s.action) {
            Some(Action::ForEachRow { .. }) => row = true,
            Some(Action::ForEachSheet { .. }) => row = false,
            _ => {}
        }
    }
    row
}

impl App {
    pub fn new(ctx: &egui::Context, files: &[PathBuf], settings: Settings) -> Self {
        theme::setup(ctx);
        // 고른 적이 없으면 Windows의 앱 모드를 따른다.
        if let Some(dark) = settings.dark {
            theme::apply(ctx, dark);
        }
        let project = Project::default();
        let mut app = App {
            path: None,
            saved: project.clone(),
            stable: project.clone(),
            project,
            current: 0,
            selected: None,
            cursor: Loc::default(),
            undo: vec![],
            redo: vec![],
            changed_at: None,
            lang: Lang::Vba,
            left: LeftTab::Templates,
            search: String::new(),
            preview: None,
            sheet: 0,
            pick: None,
            issues: vec![],
            code: [String::new(), String::new()],
            computed_for: None,
            toasts: vec![],
            dialog: None,
            busy: None,
            templates: templates::all_templates(),
            palette: Action::palette(),
            settings,
            checking: None,
            release: None,
        };
        for f in files {
            app.accept_file(ctx, f.clone());
        }
        app
    }

    pub fn toast(&mut self, t: Toast, s: impl Into<String>) {
        self.toasts.push((t, s.into(), Instant::now()));
    }

    fn start(&mut self, label: &'static str, job: impl FnOnce() -> Msg + Send + 'static) {
        if self.busy.is_some() {
            return self.toast(Toast::Info, "다른 작업이 끝난 뒤 다시 시도하세요.");
        }
        let (tx, rx) = channel();
        std::thread::spawn(move || {
            let _ = tx.send(job());
        });
        self.busy = Some(Job { label, rx });
    }

    /// `ask`: 사용자가 직접 확인을 눌렀다. 저절로 확인할 때는 새 버전이 있을 때만 알린다.
    pub fn check_updates(&mut self, ask: bool) {
        if ask {
            self.dialog = Some(Dialog::Update(UpdateDialog { state: UpdateState::Checking, progress: Default::default() }));
        } else if self.settings.skip_update_check {
            return;
        }
        if self.checking.is_none() {
            let (tx, rx) = channel();
            std::thread::spawn(move || {
                let _ = tx.send(update::check().map_err(|e| format!("{e:#}")));
            });
            self.checking = Some(rx);
        }
    }

    fn poll_updates(&mut self, ctx: &egui::Context) {
        let Some(rx) = &self.checking else { return };
        let r = match rx.try_recv() {
            Ok(r) => r,
            Err(std::sync::mpsc::TryRecvError::Empty) => return ctx.request_repaint_after(Duration::from_millis(200)),
            Err(_) => Err("새 버전을 확인하지 못했습니다".into()),
        };
        self.checking = None;
        let state = match r {
            Ok(Some(new)) => {
                self.release = Some(new);
                UpdateState::Available
            }
            Ok(None) => UpdateState::Latest,
            Err(e) => UpdateState::Failed(e),
        };
        if let Some(Dialog::Update(d)) = &mut self.dialog {
            d.state = state;
        }
    }

    fn poll(&mut self, ctx: &egui::Context) {
        self.poll_updates(ctx);
        let Some(job) = &self.busy else { return };
        let msg = match job.rx.try_recv() {
            Ok(m) => m,
            Err(std::sync::mpsc::TryRecvError::Empty) => return ctx.request_repaint_after(Duration::from_millis(100)),
            Err(_) => {
                self.busy = None;
                return self.toast(Toast::Error, "작업이 예기치 않게 중단되었습니다.");
            }
        };
        self.busy = None;
        match msg {
            Msg::Preview(Ok(p)) => {
                self.sheet = 0;
                self.pick = None;
                self.preview = Some(p);
            }
            Msg::Preview(Err(e)) | Msg::Ran(Err(e)) => self.toast(Toast::Error, e),
            Msg::Ran(Ok(())) => self.toast(Toast::Info, "매크로 실행이 끝났습니다. Excel 창을 확인하세요."),
            Msg::Downloaded(Ok(p)) => {
                self.dialog = None;
                self.request(ctx, Pending::Update(p));
            }
            Msg::Downloaded(Err(e)) => match &mut self.dialog {
                Some(Dialog::Update(d)) => d.state = UpdateState::Failed(e),
                _ => self.toast(Toast::Error, e),
            },
            Msg::Applied(r) => match (&mut self.dialog, r) {
                (Some(Dialog::Excel(x)), Ok(a)) => x.done = Some(a),
                (Some(Dialog::Excel(x)), Err(e)) => x.error = Some(e),
                (_, Ok(a)) => self.toast(Toast::Info, format!("적용했습니다: {}", a.output.display())),
                (_, Err(e)) => self.toast(Toast::Error, e),
            },
            Msg::Login(r) => {
                if let Some(Dialog::Google(g)) = &mut self.dialog {
                    g.logged_in = Some(r);
                }
            }
            Msg::Pushed(r) => {
                if let Ok(p) = &r {
                    self.project.google.script_id = p.script_id.clone();
                }
                match (&mut self.dialog, r) {
                    (Some(Dialog::Google(g)), Ok(p)) => g.done = Some(p),
                    (Some(Dialog::Google(g)), Err(e)) => g.error = Some(e),
                    (_, Ok(_)) => self.toast(Toast::Info, "구글시트에 적용했습니다."),
                    (_, Err(e)) => self.toast(Toast::Error, e),
                }
            }
        }
    }

    fn dirty(&self) -> bool {
        self.project != self.saved
    }

    fn reset(&mut self, p: Project, path: Option<PathBuf>) {
        self.saved = p.clone();
        self.stable = p.clone();
        self.project = p;
        self.path = path;
        self.undo.clear();
        self.redo.clear();
        self.go_macro(0);
    }

    fn go_macro(&mut self, i: usize) {
        self.current = i.min(self.project.macros.len().saturating_sub(1));
        self.selected = None;
        self.cursor = Loc::top(self.steps().len());
    }

    fn steps(&self) -> &[Step] {
        self.project.macros.get(self.current).map_or(&[], |m| &m.steps)
    }

    fn open_path(&mut self, p: &Path) {
        match store::load(p) {
            Ok(mut pr) => {
                if pr.macros.is_empty() {
                    pr.macros = Project::default().macros;
                }
                self.reset(pr, Some(p.to_path_buf()));
            }
            Err(e) => self.toast(Toast::Error, format!("{e:#}")),
        }
    }

    /// 저장했으면 `true`
    fn save(&mut self, choose: bool) -> bool {
        let path = match (&self.path, choose) {
            (Some(p), false) => p.clone(),
            _ => {
                let f = rfd::FileDialog::new()
                    .add_filter("EXMacro 매크로", &["exmacro"])
                    .set_file_name(format!("{}.exmacro", self.project.name));
                match f.save_file() {
                    Some(p) => p,
                    None => return false,
                }
            }
        };
        match store::save(&self.project, &path) {
            Ok(()) => {
                self.saved = self.project.clone();
                self.toast(Toast::Info, format!("저장했습니다: {}", path.display()));
                self.path = Some(path);
                true
            }
            Err(e) => {
                self.toast(Toast::Error, format!("{e:#}"));
                false
            }
        }
    }

    fn request(&mut self, ctx: &egui::Context, p: Pending) {
        if self.dirty() {
            self.dialog = Some(Dialog::Discard(p));
        } else {
            self.proceed(ctx, p);
        }
    }

    fn proceed(&mut self, ctx: &egui::Context, p: Pending) {
        match p {
            Pending::New => self.reset(Project::default(), None),
            Pending::Open(Some(p)) => self.open_path(&p),
            Pending::Open(None) => {
                if let Some(p) = rfd::FileDialog::new().add_filter("EXMacro 매크로", &["exmacro", "json"]).pick_file() {
                    self.open_path(&p);
                }
            }
            Pending::Close => ctx.send_viewport_cmd(egui::ViewportCommand::Close),
            Pending::Update(file) => match update::install(&file, update::kind(), self.path.as_deref()) {
                Ok(()) => ctx.send_viewport_cmd(egui::ViewportCommand::Close),
                Err(e) => {
                    // 앱이 계속 켜져 있으니, 버리기로 했던 내용도 다시 '저장 안 됨'으로 본다.
                    self.saved.macros.clear();
                    self.toast(Toast::Error, format!("{e:#}"));
                }
            },
        }
    }

    /// 끌어다 놓거나 실행 인자로 받은 파일
    fn accept_file(&mut self, ctx: &egui::Context, p: PathBuf) {
        if p.extension().is_some_and(|e| e.eq_ignore_ascii_case("exmacro")) {
            self.request(ctx, Pending::Open(Some(p)));
        } else {
            self.connect(p);
        }
    }

    fn connect(&mut self, p: PathBuf) {
        self.start("엑셀 파일을 읽는 중…", move || Msg::Preview(preview::load(&p).map_err(|e| format!("{e:#}"))));
    }

    fn insert(&mut self, step: Step, at: Loc) {
        self.commit();
        if let Some(m) = self.project.macros.get_mut(self.current)
            && let Some(l) = tree::insert(&mut m.steps, &at, step)
        {
            self.cursor = tree::cursor_after(&m.steps, &l);
            self.selected = Some(l);
        }
        self.commit();
    }

    fn step_undo(&mut self, back: bool) {
        self.commit();
        let (from, to) = if back { (&mut self.undo, &mut self.redo) } else { (&mut self.redo, &mut self.undo) };
        if let Some(p) = from.pop() {
            to.push(std::mem::replace(&mut self.project, p));
            self.stable = self.project.clone();
            self.changed_at = None;
            self.current = self.current.min(self.project.macros.len().saturating_sub(1));
            // 사라진 블록을 가리키지 않게 한다.
            if self.selected.as_ref().is_some_and(|l| tree::get(self.steps(), l).is_none()) {
                self.selected = None;
            }
            self.cursor = Loc::top(self.steps().len());
        }
    }

    /// 지금까지의 변경을 되돌리기 한 단계로 묶는다.
    fn commit(&mut self) {
        if self.project != self.stable {
            self.undo.push(std::mem::replace(&mut self.stable, self.project.clone()));
            if self.undo.len() > 200 {
                self.undo.remove(0);
            }
            self.redo.clear();
        }
        self.changed_at = None;
    }

    /// 블록 조작은 하나하나가 되돌리기 한 단계가 된다.
    fn apply_op(&mut self, op: Op) {
        self.commit();
        self.edit(op);
        self.commit();
    }

    fn edit(&mut self, op: Op) {
        let Some(m) = self.project.macros.get_mut(self.current) else { return };
        let s = &mut m.steps;
        match op {
            Op::Select(l) => {
                self.cursor = l.next();
                self.selected = Some(l);
            }
            Op::Cursor(l) => {
                self.cursor = l;
                self.selected = None;
            }
            Op::Remove(l) => {
                tree::remove(s, &l);
                self.selected = None;
                self.cursor = l;
            }
            Op::Duplicate(l) => {
                if let Some(n) = tree::duplicate(s, &l) {
                    self.cursor = n.next();
                    self.selected = Some(n);
                }
            }
            Op::Nudge(l, up) => {
                if let Some(n) = tree::nudge(s, &l, up) {
                    self.cursor = n.next();
                    self.selected = Some(n);
                }
            }
            Op::Toggle(l) => {
                if let Some(x) = tree::get_mut(s, &l) {
                    x.enabled = !x.enabled;
                }
            }
            Op::Drop(DragItem::Move(from), to) => {
                if let Some(n) = tree::move_to(s, &from, &to) {
                    self.cursor = n.next();
                    self.selected = Some(n);
                }
            }
            Op::Drop(DragItem::New(i), to) => {
                let a = self.palette[i].clone();
                self.insert(a.into(), to);
            }
        }
    }

    fn shortcuts(&mut self, ctx: &egui::Context) {
        if self.dialog.is_some() {
            return;
        }
        let hit = |m: Modifiers, k: Key| ctx.input_mut(|i| i.consume_key(m, k));
        if hit(Modifiers::CTRL | Modifiers::SHIFT, Key::S) {
            self.save(true);
        }
        if hit(Modifiers::CTRL, Key::S) {
            self.save(false);
        }
        if hit(Modifiers::CTRL, Key::O) {
            self.request(ctx, Pending::Open(None));
        }
        if hit(Modifiers::CTRL, Key::N) {
            self.request(ctx, Pending::New);
        }
        if ctx.egui_wants_keyboard_input() {
            return;
        }
        if hit(Modifiers::CTRL | Modifiers::SHIFT, Key::Z) || hit(Modifiers::CTRL, Key::Y) {
            self.step_undo(false);
        }
        if hit(Modifiers::CTRL, Key::Z) {
            self.step_undo(true);
        }
        if let Some(l) = self.selected.clone() {
            if hit(Modifiers::NONE, Key::Delete) {
                self.apply_op(Op::Remove(l));
            } else if hit(Modifiers::CTRL, Key::D) {
                self.apply_op(Op::Duplicate(l));
            } else if hit(Modifiers::ALT, Key::ArrowUp) {
                self.apply_op(Op::Nudge(l, true));
            } else if hit(Modifiers::ALT, Key::ArrowDown) {
                self.apply_op(Op::Nudge(l, false));
            }
        }
    }

    /// 내용이 바뀌었을 때만 검사와 코드 생성을 다시 한다.
    fn recompute(&mut self) {
        let key = (self.project.clone(), self.preview.as_ref().map(|p| p.path.clone()));
        if self.computed_for.as_ref() == Some(&key) {
            return;
        }
        let names: Option<Vec<String>> =
            self.preview.as_ref().map(|p| p.sheet_names().map(str::to_string).collect());
        self.issues = validate::check(&self.project, names.as_deref());
        self.code = [Lang::Vba, Lang::Gas].map(|l| codegen::generate(&self.project, l).code);
        self.computed_for = Some(key);
    }

    fn top_bar(&mut self, ui: &mut Ui) {
        ui.horizontal(|ui| {
            widgets::tile(ui, Icon::Logo, 28.0, Tile::Filled);
            ui.label(bold("EXMacro").size(17.0));
            ui.add_space(8.0);
            if ui.add(widgets::ghost("새로 만들기")).on_hover_text("Ctrl+N").clicked() {
                self.request(ui.ctx(), Pending::New);
            }
            if ui.add(widgets::ghost("열기")).on_hover_text("Ctrl+O").clicked() {
                self.request(ui.ctx(), Pending::Open(None));
            }
            if ui.add(widgets::ghost("저장")).on_hover_text("Ctrl+S · 다른 이름으로 저장 Ctrl+Shift+S").clicked() {
                self.save(false);
            }
            egui::containers::menu::MenuButton::from_button(widgets::ghost("내보내기")).ui(ui, |ui| {
                for (label, ext) in [("VBA 모듈 (.bas)", "bas"), ("Apps Script (.gs)", "gs"), ("Apps Script (.js)", "js")] {
                    if ui.button(label).clicked() {
                        ui.close();
                        self.export(ext);
                    }
                }
            });
            let can_undo = !self.undo.is_empty() || self.project != self.stable;
            if widgets::icon_button(ui, Icon::Undo, 30.0, "되돌리기", "Ctrl+Z", can_undo).clicked() {
                self.step_undo(true);
            }
            if widgets::icon_button(ui, Icon::Redo, 30.0, "다시 하기", "Ctrl+Y", !self.redo.is_empty()).clicked() {
                self.step_undo(false);
            }
            if ui.button("엑셀 파일 연결").on_hover_text("시트와 열 이름을 읽어 와 골라 넣을 수 있게 합니다").clicked()
                && let Some(p) = pick_excel()
            {
                self.connect(p);
            }
            ui.with_layout(Layout::right_to_left(Align::Center), |ui| {
                let dark = ui.visuals().dark_mode;
                if widgets::theme_toggle(ui, dark).clicked() {
                    theme::apply(ui.ctx(), !dark);
                    self.settings.dark = Some(!dark);
                    if let Err(e) = self.settings.save() {
                        self.toast(Toast::Error, format!("테마 설정을 저장하지 못했습니다: {e}"));
                    }
                }
                egui::containers::menu::MenuButton::from_button(widgets::ghost("?")).ui(ui, |ui| {
                    if ui.button("사용법").clicked() {
                        self.dialog = Some(Dialog::Help);
                        ui.close();
                    }
                    if ui.button("AI 연결 (MCP)").clicked() {
                        self.dialog = Some(Dialog::Mcp);
                        ui.close();
                    }
                    if ui.button("업데이트 확인").clicked() {
                        self.check_updates(true);
                        ui.close();
                    }
                });
                if let Some(r) = &self.release {
                    let b = widgets::icon_button(ui, Icon::Download, 30.0, "업데이트", &format!("새 버전 {}", r.version), true);
                    ui.painter().circle_filled(b.rect.right_top() + egui::vec2(-5.0, 5.0), 4.0, palette(ui).accent);
                    if b.clicked() {
                        self.dialog = Some(Dialog::Update(UpdateDialog { state: UpdateState::Available, progress: Default::default() }));
                    }
                }
                if ui.add(widgets::primary("엑셀에 적용")).clicked() {
                    self.open_excel_dialog();
                }
                if ui.add(widgets::soft("구글시트에 적용")).clicked() {
                    self.open_google_dialog();
                }
                if let Some(j) = &self.busy {
                    ui.spinner();
                    ui.add(egui::Label::new(RichText::new(j.label).weak()).truncate());
                }
            });
        });
    }

    fn export(&mut self, ext: &str) {
        if validate::has_errors(&self.issues) {
            return self.toast(Toast::Error, "빨간색 블록의 오류를 고친 뒤 내보내세요.");
        }
        let f = rfd::FileDialog::new().add_filter(ext, &[ext]).set_file_name(format!("{}.{ext}", self.project.name));
        if let Some(p) = f.save_file() {
            let p = p.with_extension(ext);
            match store::export_code(&self.project, &p) {
                Ok(()) => self.toast(Toast::Info, format!("내보냈습니다: {}", p.display())),
                Err(e) => self.toast(Toast::Error, format!("{e:#}")),
            }
        }
    }

    fn left_panel(&mut self, ui: &mut Ui) {
        let w = ui.available_width();
        widgets::segmented(ui, &mut self.left, &[(LeftTab::Templates, "템플릿"), (LeftTab::Blocks, "블록")], w);
        ui.add(TextEdit::singleline(&mut self.search).hint_text("검색").desired_width(f32::INFINITY));
        let q = self.search.trim().to_lowercase();
        let hit = |s: &str| q.is_empty() || s.to_lowercase().contains(&q);
        ScrollArea::vertical().auto_shrink(false).show(ui, |ui| match self.left {
            LeftTab::Templates => {
                let mut add = None;
                for (i, t) in self.templates.iter().enumerate().filter(|(_, t)| hit(t.name) || hit(t.summary)) {
                    let card = egui::UiBuilder::new().id_salt(t.id).sense(egui::Sense::click());
                    let card = ui.scope_builder(card, |ui| {
                        ui.style_mut().interaction.selectable_labels = false;
                        let me = ui.response();
                        let p = palette(ui);
                        let line = if me.contains_pointer() { p.accent.gamma_multiply(0.6) } else { p.border };
                        let fill = widgets::feedback(ui, &me, p.surface);
                        widgets::card(ui).fill(fill).stroke(egui::Stroke::new(1.0, line)).show(ui, |ui| {
                            ui.set_width(ui.available_width());
                            ui.spacing_mut().item_spacing.y = 5.0;
                            ui.label(bold(t.name));
                            ui.label(RichText::new(t.summary).small().weak());
                            ui.add_space(2.0);
                            ui.horizontal(|ui| {
                                ui.spacing_mut().interact_size.y = 26.0;
                                ui.spacing_mut().button_padding = egui::vec2(9.0, 3.0);
                                if ui.add(widgets::soft("매크로로 추가")).clicked() {
                                    add = Some(i);
                                }
                                if ui.add(widgets::ghost(RichText::new("샘플 파일").weak())).on_hover_text("연습용 데이터와 매크로가 든 엑셀 파일을 만듭니다").clicked() {
                                    add = Some(i + 1000);
                                }
                            });
                        });
                    });
                    let r = card.response.on_hover_cursor(egui::CursorIcon::PointingHand);
                    // 두 번 눌러도 한 번만 추가한다.
                    if r.clicked() && !r.double_clicked() {
                        add = Some(i);
                    }
                }
                match add {
                    Some(i) if i >= 1000 => self.make_sample(i - 1000),
                    Some(i) => self.add_template(i),
                    None => {}
                }
            }
            LeftTab::Blocks => {
                ui.label(RichText::new("누르면 추가되고, 끌어다 놓을 수도 있습니다.").small().weak());
                let mut add = None;
                for &c in Category::ALL {
                    let list: Vec<usize> = (0..self.palette.len())
                        .filter(|&i| self.palette[i].category() == c && (hit(self.palette[i].title()) || hit(c.label())))
                        .collect();
                    if list.is_empty() {
                        continue;
                    }
                    ui.add_space(8.0);
                    ui.label(bold(c.label()).small().weak());
                    ui.spacing_mut().item_spacing.y = 1.0;
                    for i in list {
                        let r = widgets::block_item(ui, c, self.palette[i].title());
                        r.dnd_set_drag_payload(DragItem::New(i));
                        if r.clicked() {
                            add = Some(i);
                        }
                    }
                }
                if let Some(i) = add {
                    let (a, at) = (self.palette[i].clone(), self.cursor.clone());
                    self.insert(a.into(), at);
                }
            }
        });
    }

    fn add_template(&mut self, i: usize) {
        self.commit();
        let t = &self.templates[i];
        let (m, hint) = (t.to_macro(), t.hint);
        // 아직 손대지 않은 빈 매크로가 있으면 그 자리를 쓴다.
        let empty = self.project.macros.len() == 1 && self.steps().is_empty();
        if empty {
            if self.project.name == Project::default().name {
                self.project.name = m.name.clone();
            }
            self.project.macros[0] = m;
            self.go_macro(0);
        } else {
            self.project.macros.push(m);
            self.go_macro(self.project.macros.len() - 1);
        }
        self.commit();
        self.toast(Toast::Info, hint);
    }

    fn make_sample(&mut self, i: usize) {
        let t = &self.templates[i];
        let f = rfd::FileDialog::new().add_filter("매크로 사용 통합 문서", &["xlsm"]).set_file_name(format!("{} 샘플.xlsm", t.name));
        let Some(p) = f.save_file() else { return };
        let p = p.with_extension("xlsm");
        match apply::new_workbook(&t.to_project(), &(t.sample)(), &p) {
            Ok(_) => {
                self.toast(Toast::Info, format!("샘플을 만들었습니다: {}", p.display()));
                self.connect(p);
            }
            Err(e) => self.toast(Toast::Error, format!("{e:#}")),
        }
    }

    fn center(&mut self, ui: &mut Ui) {
        widgets::card(ui).show(ui, |ui| {
            ui.set_width(ui.available_width());
            self.macro_header(ui);
        });
        ui.add_space(2.0);
        self.block_list(ui);
    }

    fn macro_header(&mut self, ui: &mut Ui) {
        ui.horizontal_wrapped(|ui| {
            ui.weak("모음");
            ui.add(TextEdit::singleline(&mut self.project.name).desired_width(170.0))
                .on_hover_text("매크로 모음 이름. 구글시트에서는 메뉴 이름이 됩니다.");
            if self.dirty() {
                ui.add(egui::Label::new(RichText::new("● 저장 안 됨").weak()).extend());
            }
            ui.separator();
            let mut go = None;
            for (i, m) in self.project.macros.iter().enumerate() {
                let bad = self.issues.iter().any(|x| x.macro_index == i && x.level == Level::Error);
                let p = palette(ui);
                let name = if m.name.trim().is_empty() { "(이름 없음)" } else { &m.name };
                let t = if i == self.current { bold(name).color(p.accent) } else { RichText::new(name) };
                let t = if bad { t.color(p.error) } else { t };
                if ui.selectable_label(i == self.current, t).clicked() {
                    go = Some(i);
                }
            }
            if let Some(i) = go {
                self.go_macro(i);
            }
            if ui.add(widgets::ghost(RichText::new("+ 매크로").weak())).clicked() {
                self.commit();
                let name = format!("매크로{}", self.project.macros.len() + 1);
                self.project.macros.push(Macro { name, description: String::new(), steps: vec![] });
                self.go_macro(self.project.macros.len() - 1);
            }
        });

        let many = self.project.macros.len() > 1;
        let mut remove = false;
        if let Some(m) = self.project.macros.get_mut(self.current) {
            ui.horizontal(|ui| {
                ui.weak("이름");
                // 창이 좁아도 설명 칸이 남게 한다.
                let name = (ui.available_width() * 0.4).min(200.0);
                ui.add(TextEdit::singleline(&mut m.name).desired_width(name));
                ui.weak("설명");
                let w = ui.available_width() - if many { 90.0 } else { 0.0 };
                ui.add(TextEdit::singleline(&mut m.description).desired_width(w));
                if many && ui.button("매크로 삭제").clicked() {
                    remove = true;
                }
            });
        }
        if remove {
            self.commit();
            self.project.macros.remove(self.current);
            self.commit();
            self.go_macro(self.current.saturating_sub(1));
            self.toast(Toast::Info, "매크로를 지웠습니다. '되돌리기'로 되살릴 수 있습니다.");
        }
        for i in self.issues.iter().filter(|i| i.macro_index == self.current && i.path.is_empty()) {
            if i.level == Level::Error {
                ui.colored_label(ui.visuals().error_fg_color, &i.text);
            }
        }
    }

    fn block_list(&mut self, ui: &mut Ui) {
        let steps = self.steps().to_vec();
        let issues: Vec<Issue> = self.issues.iter().filter(|i| i.macro_index == self.current).cloned().collect();
        let mut b = Blocks { selected: self.selected.as_ref(), cursor: &self.cursor, issues: &issues, ops: vec![] };
        ScrollArea::vertical().auto_shrink(false).show(ui, |ui| {
            if steps.is_empty() {
                ui.add_space(48.0);
                ui.vertical_centered(|ui| {
                    widgets::tile(ui, Icon::Logo, 52.0, Tile::Filled);
                    ui.add_space(6.0);
                    ui.heading("어떤 일을 자동으로 할까요?");
                    ui.weak("왼쪽 '템플릿'에서 비슷한 매크로를 고르거나, '블록'을 눌러 차례로 쌓으세요.");
                });
                ui.add_space(10.0);
            }
            b.list(ui, &steps, &Loc::default());
            // 목록 아래 빈 곳: 누르면 선택을 풀고, 끌어 온 블록은 맨 뒤에 놓는다.
            let size = egui::vec2(ui.available_width(), ui.available_height().max(24.0));
            let (rect, r) = ui.allocate_exact_size(size, egui::Sense::click());
            let end = Loc::top(steps.len());
            if r.clicked() {
                b.ops.push(Op::Cursor(end.clone()));
            }
            b.drop_target(ui, rect, |_| end.clone());
            // 끄는 동안 위아래 끝에 가까이 가면 목록을 민다.
            let area = ui.clip_rect();
            if egui::DragAndDrop::has_payload_of_type::<DragItem>(ui.ctx())
                && let Some(p) = ui.ctx().pointer_interact_pos().filter(|p| area.contains(*p))
            {
                let edge = 36.0;
                let push = (area.top() + edge - p.y).max(0.0) - (p.y - area.bottom() + edge).max(0.0);
                if push != 0.0 {
                    ui.scroll_with_delta_animation(egui::vec2(0.0, push * 0.3), egui::style::ScrollAnimation::none());
                    ui.ctx().request_repaint();
                }
            }
        });
        for op in std::mem::take(&mut b.ops) {
            self.apply_op(op);
        }
    }

    fn data_panel(&mut self, ui: &mut Ui) {
        let Some(p) = &self.preview else { return };
        let mut close = false;
        ui.horizontal(|ui| {
            ui.label(bold(p.path.file_name().unwrap_or_default().to_string_lossy()));
            if let Some(s) = p.sheets.get(self.sheet) {
                ui.weak(format!("{}행 × {}열", s.total_rows, s.total_cols));
            }
            close = ui.add(widgets::ghost(RichText::new("연결 끊기").weak())).clicked();
            let t = match self.pick {
                Some(x) => bold(format!("선택: {}", grid::pick_text(x))).color(palette(ui).accent),
                None => RichText::new("끌어서 범위를 고르면 오른쪽 설정에 넣을 수 있습니다").weak(),
            };
            ui.add(egui::Label::new(t).truncate());
        });
        ScrollArea::horizontal().id_salt("tabs").show(ui, |ui| {
            ui.horizontal(|ui| {
                for (i, s) in p.sheets.iter().enumerate() {
                    if ui.selectable_label(i == self.sheet, &s.name).clicked() {
                        self.sheet = i;
                        self.pick = None;
                    }
                }
            });
        });
        if let Some(s) = p.sheets.get(self.sheet) {
            grid::show(ui, s, &mut self.pick);
        }
        if close {
            self.preview = None;
            self.pick = None;
        }
    }

    fn properties(&mut self, ui: &mut Ui) {
        let Some(loc) = self.selected.clone() else {
            ui.heading("블록 설정");
            ui.weak("블록을 누르면 여기에서 내용을 고칠 수 있습니다.");
            let p = palette(ui);
            let n = self.issues.iter().filter(|i| i.level == Level::Error).count();
            if n > 0 {
                widgets::notice(ui, p.error, &format!("고쳐야 할 오류 {n}개"));
            } else if !self.steps().is_empty() {
                widgets::notice(ui, p.accent, "오류가 없습니다. 바로 적용할 수 있습니다.");
            }
            return;
        };
        let sheets: Vec<String> =
            self.preview.as_ref().map(|p| p.sheet_names().map(str::to_string).collect()).unwrap_or_default();
        let headers: Vec<(String, String)> = self
            .preview
            .as_ref()
            .and_then(|p| p.sheets.get(self.sheet)?.rows.first())
            .map(|r| r.iter().enumerate().map(|(i, h)| (addr::num_to_col(i as u32 + 1), h.clone())).collect())
            .unwrap_or_default();
        let picked = self.pick.map(grid::pick_text);
        let row = in_row(self.steps(), &loc);
        let mut vars = vec![];
        declared_vars(self.steps(), &mut vars);
        let env = props::Env { vars: &vars, sheets: &sheets, headers: &headers, picked: picked.as_deref() };
        let current = self.current;
        let Some(step) = self.project.macros.get_mut(current).and_then(|m| tree::get_mut(&mut m.steps, &loc)) else {
            self.selected = None;
            return;
        };
        ui.horizontal(|ui| {
            widgets::tile(ui, Icon::Kind(step.action.category()), 32.0, Tile::Soft);
            ui.heading(step.action.title());
        });
        ui.add_space(4.0);
        ScrollArea::vertical().id_salt("props").auto_shrink(false).show(ui, |ui| {
            // 블록마다 입력칸 상태(커서 등)가 섞이지 않게 한다.
            ui.push_id((current, &loc), |ui| props::edit(ui, &mut step.action, &env, row));
        });
    }

    fn code_panel(&mut self, ui: &mut Ui) {
        ui.horizontal(|ui| {
            widgets::segmented(ui, &mut self.lang, &[(Lang::Vba, "Excel VBA"), (Lang::Gas, "Apps Script")], 220.0);
            ui.with_layout(Layout::right_to_left(Align::Center), |ui| {
                if ui.button("코드 복사").clicked() {
                    ui.ctx().copy_text(self.code[(self.lang == Lang::Gas) as usize].clone());
                    self.toast(Toast::Info, "코드를 복사했습니다.");
                }
            });
        });
        let code = &self.code[(self.lang == Lang::Gas) as usize];
        let dark = ui.visuals().dark_mode;
        let font = egui::TextStyle::Monospace.resolve(ui.style());
        let mut job = egui::text::LayoutJob::default();
        for (t, s) in highlight::tokenize(code, self.lang) {
            job.append(s, 0.0, egui::TextFormat::simple(font.clone(), theme::token(t, dark)));
        }
        job.wrap.max_width = f32::INFINITY;
        egui::Frame::new().fill(palette(ui).sunken).corner_radius(10).inner_margin(12).show(ui, |ui| {
            ScrollArea::both().id_salt("code").auto_shrink(false).show(ui, |ui| {
                ui.add(egui::Label::new(job).extend().selectable(true));
            });
        });
    }

    fn show_toasts(&mut self, ctx: &egui::Context) {
        self.toasts.retain(|(k, _, t)| t.elapsed() < Duration::from_secs(if *k == Toast::Error { 12 } else { 6 }));
        if self.toasts.is_empty() {
            return;
        }
        ctx.request_repaint_after(Duration::from_millis(500));
        let mut close = None;
        egui::Area::new(egui::Id::unique("toasts"))
            .order(egui::Order::Tooltip)
            .anchor(egui::Align2::CENTER_BOTTOM, [0.0, -16.0])
            .show(ctx, |ui| {
                for (i, (k, s, _)) in self.toasts.iter().enumerate() {
                    let p = palette(ui);
                    let c = if *k == Toast::Error { p.error } else { p.accent };
                    egui::Frame::popup(ui.style()).stroke(egui::Stroke::new(1.0, c)).inner_margin(12).show(ui, |ui| {
                        ui.set_max_width(560.0);
                        let t = RichText::new(s).color(if *k == Toast::Error { c } else { p.text });
                        if ui.add(egui::Label::new(t).sense(egui::Sense::click())).clicked() {
                            close = Some(i);
                        }
                    });
                }
            });
        if let Some(i) = close {
            self.toasts.remove(i);
        }
    }
}

impl eframe::App for App {
    fn ui(&mut self, ui: &mut Ui, _: &mut eframe::Frame) {
        self.frame(ui);
    }
}

impl App {
    fn frame(&mut self, ui: &mut Ui) {
        let ctx = ui.ctx().clone();
        self.poll(&ctx);
        if ctx.input(|i| i.viewport().close_requested()) && self.dirty() {
            ctx.send_viewport_cmd(egui::ViewportCommand::CancelClose);
            self.dialog = Some(Dialog::Discard(Pending::Close));
        }
        // 창에 끌어다 놓은 파일
        let dropped = ctx.input(|i| i.raw.dropped_files.first().map(|f| f.path().to_path_buf()));
        if let Some(p) = dropped.filter(|p| p.is_file()) {
            self.accept_file(&ctx, p);
        }
        self.shortcuts(&ctx);
        self.recompute();

        let p = palette(ui);
        let pad = |x, y| egui::Frame::new().fill(p.surface).inner_margin(egui::Margin::symmetric(x, y));
        Panel::top("top").frame(pad(14, 9)).show(ui, |ui| self.top_bar(ui));
        Panel::left("left").frame(pad(12, 12)).default_size(264.0).size_range(200.0..=360.0).show(ui, |ui| self.left_panel(ui));
        Panel::right("right").frame(pad(0, 0)).default_size(430.0).size_range(320.0..=760.0).show(ui, |ui| {
            Panel::bottom("code_panel")
                .frame(pad(14, 12))
                .resizable(true)
                .default_size(330.0)
                .min_size(110.0)
                .show(ui, |ui| self.code_panel(ui));
            CentralPanel::no_frame().frame(pad(14, 14)).show(ui, |ui| self.properties(ui));
        });
        if self.preview.is_some() {
            Panel::bottom("data")
                .frame(pad(14, 10))
                .resizable(true)
                .default_size(230.0)
                .min_size(110.0)
                .show(ui, |ui| self.data_panel(ui));
        }
        CentralPanel::default().frame(pad(14, 14).fill(p.bg)).show(ui, |ui| self.center(ui));

        if let Some(d) = egui::DragAndDrop::payload::<DragItem>(&ctx) {
            let a = match &*d {
                DragItem::New(i) => self.palette.get(*i),
                DragItem::Move(l) => tree::get(self.steps(), l).map(|s| &s.action),
            };
            if let Some(a) = a {
                widgets::drag_ghost(&ctx, a.category(), a.title());
            }
        }
        self.show_dialog(&ctx);
        self.show_toasts(&ctx);

        // 글자를 입력하거나 끄는 동안의 변경은 한 번의 되돌리기로 묶는다.
        if self.project != self.stable {
            let now = Instant::now();
            let at = *self.changed_at.get_or_insert(now);
            if at.elapsed() > Duration::from_millis(700) && !ctx.input(|i| i.pointer.any_down()) {
                self.commit();
            } else {
                ctx.request_repaint_after(Duration::from_millis(300));
            }
        }
        let title = match &self.path {
            Some(p) => format!("{} - EXMacro", p.file_name().unwrap_or_default().to_string_lossy()),
            None => "EXMacro".into(),
        };
        if ctx.input(|i| i.viewport().title.as_deref() != Some(&title)) {
            ctx.send_viewport_cmd(egui::ViewportCommand::Title(title));
        }
    }
}
