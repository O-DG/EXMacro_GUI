//! EXMacro 화면

mod batch;
mod blocks;
mod dialogs;
mod fitting;
mod grid;
mod props;
pub mod theme;
mod trial;
#[cfg(test)]
mod ui_tests;
mod widgets;

use blocks::{Blocks, DragItem, Op};
use dialogs::{Dialog, Pending, UpdateDialog, UpdateState};
use eframe::egui::{self, Align, CentralPanel, Key, Layout, Modifiers, Panel, RichText, ScrollArea, TextEdit, Ui};
use exmacro::codegen::{self, Lang, highlight};
use exmacro::fit::after_steps;
use exmacro::initial::{self, Spot};
use exmacro::model::*;
use exmacro::preview::{self, Preview};
use exmacro::templates::{self, Template};
use exmacro::tree::{self, Loc};
use exmacro::validate::{self, Issue, Level};
use exmacro::{apply, excel, gsheet, recipes, store, update};
use std::path::{Path, PathBuf};
use std::sync::Arc;
use std::sync::atomic::AtomicBool;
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
    /// 만든 샘플 파일
    Sample(Result<PathBuf, String>),
    /// 새 버전을 내려받은 위치
    Downloaded(Result<PathBuf, String>),
    /// 시험 실행: 실행한 블록들과 결과
    Tried(Vec<Step>, anyhow::Result<Box<trial::Trial>>),
    /// 여러 파일에 실행하기를 끝냈다.
    Batch(Result<(), String>),
    /// 시험 결과의 시트 그림: 그린 파일과 (시트 이름, 그림)
    Drawn(PathBuf, Result<Vec<(String, egui::ColorImage)>, String>),
}

pub struct Job {
    label: &'static str,
    rx: Receiver<Msg>,
}

#[derive(Clone, Copy, PartialEq)]
enum LeftTab {
    Templates,
    Recipes,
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
    /// 화면에 보이는 시트와, 사용자가 그것을 직접 골랐는지
    sheet: usize,
    sheet_chosen: bool,
    pick: Option<grid::Pick>,
    issues: Vec<Issue>,
    code: [String; 2],
    computed_for: Option<(Project, Option<PathBuf>, usize)>,
    /// 이름을 고치는 매크로와, '다른 매크로 실행' 블록들이 지금 부르는 이름
    naming: Option<(usize, String)>,
    toasts: Vec<(Toast, String, Instant)>,
    dialog: Option<Dialog>,
    busy: Option<Job>,
    templates: Vec<Template>,
    /// 템플릿마다 연습용 데이터에 맞춘 매크로
    defaults: Vec<Macro>,
    /// 마지막으로 파일에 맞춰 넣은 블록
    fitted: Option<Vec<Step>>,
    /// 자주 쓰는 계산과 예로 든 설명
    recipes: Vec<(Template, String)>,
    fit_next: Option<fitting::Next>,
    palette: Vec<Action>,
    settings: Settings,
    /// 새 버전 확인. 시작할 때 다른 작업을 막지 않도록 `busy`와 따로 둔다.
    checking: Option<Receiver<Result<Option<update::Release>, String>>>,
    release: Option<update::Release>,
    trial: Option<Box<trial::Trial>>,
    trial_cancel: Arc<AtomicBool>,
    /// 시험 실행이 멈춘 블록. 매크로를 고치면 지운다.
    failed: Option<Issue>,
    /// 다음 화면에서 보이는 곳까지 밀어 올 블록
    reveal: Option<Loc>,
}

const EXCEL_FILES: &[&str] = &["xlsx", "xlsm", "xls", "xlsb", "csv"];

pub fn pick_excel() -> Option<PathBuf> {
    rfd::FileDialog::new().add_filter("엑셀 파일", EXCEL_FILES).pick_file()
}

/// 찾는 말이 모두 들어 있는가? 띄어쓰기는 따지지 않는다. `q`는 소문자로 받는다.
fn matches(q: &str, texts: &[&str]) -> bool {
    let all = texts.join(",").to_lowercase().replace(' ', "");
    all.contains(&q.replace(' ', "")) || q.split_whitespace().all(|w| all.contains(w))
}

/// 블록이 '각 행마다 반복' 안에 있으면 제목 행부터의 반복 범위
fn row_range(steps: &[Step], loc: &Loc) -> Option<Target> {
    let mut row = None;
    for d in 0..loc.parents.len() {
        let outer = Loc { parents: loc.parents[..d].to_vec(), index: loc.parents[d].0 };
        match tree::get(steps, &outer).map(|s| &s.action) {
            Some(Action::ForEachRow { sheet, start_row, .. }) => {
                let title = start_row.saturating_sub(1).max(1);
                row = Some(Target { sheet: sheet.clone(), range: format!("A{title}:XFD") });
            }
            Some(Action::ForEachSheet { .. }) => row = None,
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
            sheet_chosen: false,
            pick: None,
            issues: vec![],
            code: [String::new(), String::new()],
            computed_for: None,
            naming: None,
            toasts: vec![],
            dialog: None,
            busy: None,
            defaults: templates::all_templates().iter().map(Template::to_macro).collect(),
            fitted: None,
            recipes: recipes::all_recipes().into_iter().map(|t| (t, t.summary())).collect(),
            fit_next: None,
            templates: templates::all_templates(),
            palette: Action::palette(),
            settings,
            checking: None,
            release: None,
            trial: None,
            trial_cancel: Arc::default(),
            failed: None,
            reveal: None,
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
                (self.sheet, self.sheet_chosen) = (0, false);
                self.pick = None;
                self.preview = Some(p);
                self.computed_for = None; // 같은 파일을 다시 연결해도 내용이 달라졌을 수 있다.
                self.trial = None;
                match self.fit_next.take() {
                    Some(fitting::Next::Fit) => self.fit_current(),
                    Some(fitting::Next::Recipe(i)) => self.use_recipe(i),
                    None => {}
                }
            }
            Msg::Tried(steps, r) => self.tried(steps, r),
            Msg::Batch(r) => self.batch_done(r),
            Msg::Drawn(of, r) => self.drawn(ctx, &of, r),
            Msg::Preview(Err(e)) | Msg::Ran(Err(e)) | Msg::Sample(Err(e)) => {
                self.fit_next = None;
                self.toast(Toast::Error, e);
            }
            Msg::Sample(Ok(p)) => {
                self.toast(Toast::Info, format!("샘플을 만들었습니다: {}", p.display()));
                self.connect(p);
            }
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
        self.trial = None;
        self.go_macro(0);
    }

    fn go_macro(&mut self, i: usize) {
        self.current = i.min(self.project.macros.len().saturating_sub(1));
        self.selected = None;
        self.cursor = Loc::top(self.steps().len());
    }

    /// 블록 하나를 골라 보이게 한다.
    fn go_to(&mut self, macro_index: usize, loc: Loc) {
        if macro_index != self.current {
            self.go_macro(macro_index);
        }
        self.cursor = loc.next();
        self.selected = Some(loc.clone());
        self.reveal = Some(loc);
    }

    fn count(&self, level: Level) -> usize {
        self.issues.iter().filter(|i| i.level == level).count()
    }

    /// 고치거나(오류) 확인할(경고) 첫 블록으로 간다. 지금 매크로의 것을 먼저 본다.
    fn go_to_issue(&mut self, level: Level) {
        let all = || self.issues.iter().filter(|i| i.level == level);
        let first = all().find(|i| i.macro_index == self.current).or_else(|| all().next());
        let Some((i, loc)) = first.map(|i| (i.macro_index, Loc::from_path(&i.path))) else { return };
        match loc {
            Some(loc) => self.go_to(i, loc),
            None => self.go_macro(i),
        }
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

    /// 클립보드의 블록을 커서 자리에 넣는다.
    fn paste(&mut self, text: &str) {
        let Some(steps) = store::blocks_from_text(text).filter(|s| !s.is_empty()) else {
            return self.toast(Toast::Info, "붙여 넣을 블록이 없습니다. 블록을 고르고 Ctrl+C로 먼저 복사하세요.");
        };
        self.insert_all(steps);
    }

    fn insert_all(&mut self, steps: Vec<Step>) {
        self.commit();
        let Some(m) = self.project.macros.get_mut(self.current) else { return };
        for s in steps {
            if let Some(l) = tree::insert(&mut m.steps, &self.cursor, s) {
                self.cursor = l.next();
                self.reveal = Some(l.clone());
                self.selected = Some(l);
            }
        }
        self.commit();
    }

    /// 다른 매크로와 겹치지 않는 이름
    fn free_name(&self, base: &str) -> String {
        let used = |n: &String| self.project.macros.iter().any(|m| m.name.trim() == n);
        (1..).map(|i| format!("{base}{i}")).find(|n| !used(n)).unwrap_or_default()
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
    fn apply_op(&mut self, ctx: &egui::Context, op: Op) {
        self.commit();
        self.edit(ctx, op);
        self.commit();
    }

    fn edit(&mut self, ctx: &egui::Context, op: Op) {
        if let Op::Drop(DragItem::New(i), to) = op {
            return self.insert(self.new_block(i, &to).into(), to);
        }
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
            Op::Copy(l) => {
                if let Some(x) = tree::get(s, &l) {
                    ctx.copy_text(store::blocks_to_text(vec![x.clone()]));
                    self.toast(Toast::Info, "블록을 복사했습니다. 넣을 자리를 누르고 Ctrl+V로 붙여 넣으세요.");
                }
            }
            Op::Cut(l) => {
                self.edit(ctx, Op::Copy(l.clone()));
                self.edit(ctx, Op::Remove(l));
            }
            Op::Paste(l) => {
                // 클립보드의 내용은 다음 화면에서 붙여넣기 이벤트로 들어온다.
                self.cursor = l;
                self.selected = None;
                ctx.send_viewport_cmd(egui::ViewportCommand::RequestPaste);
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
            Op::Fix(l, f) => {
                if f.before {
                    if let Some(n) = tree::insert(s, &l, f.action.into()) {
                        self.cursor = n.next().next();
                        self.selected = Some(n.next());
                    }
                } else if let Some(x) = tree::get_mut(s, &l) {
                    x.action = f.action;
                }
            }
            Op::Drop(DragItem::Move(from), to) => {
                if let Some(n) = tree::move_to(s, &from, &to) {
                    self.cursor = n.next();
                    self.selected = Some(n);
                }
            }
            Op::Drop(DragItem::New(_), _) => {}
            Op::Drop(DragItem::Recipe(i), to) => {
                self.cursor = to;
                self.use_recipe(i);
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
        if hit(Modifiers::NONE, Key::F5) {
            self.try_macro();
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
        // 코드 화면 등에서 글자를 골라 두었으면 Ctrl+C는 그 글자를 복사한다.
        let text = ctx.plugin::<egui::text_selection::LabelSelectionState>().lock().has_selection();
        for e in ctx.input(|i| i.events.clone()) {
            match (e, self.selected.clone()) {
                (egui::Event::Copy, Some(l)) if !text => self.apply_op(ctx, Op::Copy(l)),
                (egui::Event::Cut, Some(l)) if !text => self.apply_op(ctx, Op::Cut(l)),
                (egui::Event::Paste(t), _) => self.paste(&t),
                _ => {}
            }
        }
        if let Some(l) = self.selected.clone() {
            if hit(Modifiers::NONE, Key::Delete) {
                self.apply_op(ctx, Op::Remove(l));
            } else if hit(Modifiers::CTRL, Key::D) {
                self.apply_op(ctx, Op::Duplicate(l));
            } else if hit(Modifiers::ALT, Key::ArrowUp) {
                self.apply_op(ctx, Op::Nudge(l, true));
            } else if hit(Modifiers::ALT, Key::ArrowDown) {
                self.apply_op(ctx, Op::Nudge(l, false));
            }
        }
    }

    /// 내용이 바뀌었을 때만 검사와 코드 생성을 다시 한다.
    fn recompute(&mut self) {
        let key = (self.project.clone(), self.preview.as_ref().map(|p| p.path.clone()), self.sheet);
        if self.computed_for.as_ref() == Some(&key) {
            return;
        }
        let book = self.preview.as_ref().map(|p| validate::Book { sheets: &p.sheets, shown: Some(self.sheet) });
        self.issues = validate::check(&self.project, book);
        self.code = [Lang::Vba, Lang::Gas].map(|l| codegen::generate(&self.project, l).code);
        self.failed = None;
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
        widgets::segmented(ui, &mut self.left, &[(LeftTab::Templates, "템플릿"), (LeftTab::Recipes, "계산"), (LeftTab::Blocks, "블록")], w);
        ui.add(TextEdit::singleline(&mut self.search).hint_text("검색").desired_width(f32::INFINITY));
        let q = self.search.trim().to_lowercase();
        let (mut template, mut sample, mut recipe, mut block) = (None, None, None, None);
        ScrollArea::vertical().auto_shrink(false).show(ui, |ui| {
            // 찾을 때는 모든 목록을 함께 보여 준다. 고른 탭의 것이 먼저다.
            let rest = [LeftTab::Templates, LeftTab::Recipes, LeftTab::Blocks].into_iter().filter(|t| *t != self.left);
            let mut found = false;
            for tab in std::iter::once(self.left).chain(rest).take(if q.is_empty() { 1 } else { 3 }) {
                found |= match tab {
                    LeftTab::Templates => self.template_cards(ui, &q, &mut template, &mut sample),
                    LeftTab::Recipes => self.recipe_items(ui, &q, &mut recipe),
                    LeftTab::Blocks => self.block_items(ui, &q, &mut block),
                };
            }
            if !found {
                ui.weak("찾는 것이 없습니다. 다른 말로 찾아보세요.");
            }
        });
        if let Some(i) = template {
            self.use_template(i);
        }
        if let Some(i) = sample {
            self.make_sample(i);
        }
        if let Some(i) = recipe {
            self.use_recipe(i);
        }
        if let Some(i) = block {
            let at = self.cursor.clone();
            self.insert(self.new_block(i, &at).into(), at);
        }
    }

    /// 팔레트의 블록. 파일을 연결했으면 그 표와 고른 칸에 맞춘다.
    fn new_block(&self, i: usize, at: &Loc) -> Action {
        let a = &self.palette[i];
        let Some(p) = &self.preview else { return a.clone() };
        let before = tree::before(self.steps(), at);
        let (sheets, now) = after_steps(p.sheets.clone(), Some(self.sheet), &before);
        let picked = self.pick.map(|p| (self.sheet, grid::pick_text(p)));
        let rows_of = row_range(self.steps(), at).map(|t| t.sheet);
        initial::fitted(a, &Spot { sheets: &sheets, now, picked, rows_of, before: &before })
    }

    /// 보여 준 것이 있으면 `true`
    fn template_cards(&self, ui: &mut Ui, q: &str, add: &mut Option<usize>, sample: &mut Option<usize>) -> bool {
        let list: Vec<(usize, &Template)> =
            self.templates.iter().enumerate().filter(|(i, t)| matches(q, &[t.name, &self.defaults[*i].description, t.keywords])).collect();
        if !q.is_empty() && !list.is_empty() {
            ui.add_space(4.0);
            ui.label(bold("템플릿").small().weak());
        }
        for &(i, t) in &list {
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
                    ui.label(RichText::new(&self.defaults[i].description).small().weak());
                    ui.add_space(2.0);
                    ui.horizontal(|ui| {
                        ui.spacing_mut().interact_size.y = 26.0;
                        ui.spacing_mut().button_padding = egui::vec2(9.0, 3.0);
                        if ui.add(widgets::soft("매크로로 추가")).clicked() {
                            *add = Some(i);
                        }
                        let b = ui.add(widgets::ghost(RichText::new("샘플 파일").weak()));
                        if b.on_hover_text("연습용 데이터와 매크로가 든 엑셀 파일을 만듭니다").clicked() {
                            *sample = Some(i);
                        }
                    });
                });
            });
            let r = card.response.on_hover_cursor(egui::CursorIcon::PointingHand);
            // 두 번 눌러도 한 번만 추가한다.
            if r.clicked() && !r.double_clicked() {
                *add = Some(i);
            }
        }
        !list.is_empty()
    }

    fn recipe_items(&self, ui: &mut Ui, q: &str, add: &mut Option<usize>) -> bool {
        if q.is_empty() {
            ui.label(RichText::new("열만 고르면 수식을 만들어 채웁니다.").small().weak());
        }
        let mut found = false;
        for (label, ids) in recipes::GROUPS {
            let hit = |(t, about): &(Template, String)| ids.contains(&t.id) && matches(q, &[t.name, about, t.keywords, "계산", label]);
            let list: Vec<usize> = (0..self.recipes.len()).filter(|&i| hit(&self.recipes[i])).collect();
            if list.is_empty() {
                continue;
            }
            found = true;
            ui.add_space(8.0);
            ui.label(bold(if q.is_empty() { label.to_string() } else { format!("계산 · {label}") }).small().weak());
            let gap = std::mem::replace(&mut ui.spacing_mut().item_spacing.y, 1.0);
            for i in list {
                let (t, about) = &self.recipes[i];
                let r = widgets::block_item(ui, Icon::Sum, t.name, &format!("예: {about}"));
                r.dnd_set_drag_payload(DragItem::Recipe(i));
                if r.clicked() {
                    *add = Some(i);
                }
            }
            ui.spacing_mut().item_spacing.y = gap;
        }
        found
    }

    fn block_items(&self, ui: &mut Ui, q: &str, add: &mut Option<usize>) -> bool {
        if q.is_empty() {
            let hint = if self.preview.is_some() {
                "아래 표에서 열이나 칸을 먼저 고르고 누르면 거기에 맞춰 들어갑니다."
            } else {
                "누르면 추가되고, 끌어다 놓을 수도 있습니다."
            };
            ui.label(RichText::new(hint).small().weak());
        }
        let mut found = false;
        for &c in Category::ALL {
            let hit = |a: &Action| a.category() == c && matches(q, &[a.title(), c.label(), a.keywords()]);
            let list: Vec<usize> = (0..self.palette.len()).filter(|&i| hit(&self.palette[i])).collect();
            if list.is_empty() {
                continue;
            }
            found = true;
            ui.add_space(8.0);
            ui.label(bold(c.label()).small().weak());
            let gap = std::mem::replace(&mut ui.spacing_mut().item_spacing.y, 1.0);
            for i in list {
                let r = widgets::block_item(ui, Icon::Kind(c), self.palette[i].title(), "누르면 추가, 끌면 원하는 자리에 놓기");
                r.dnd_set_drag_payload(DragItem::New(i));
                if r.clicked() {
                    *add = Some(i);
                }
            }
            ui.spacing_mut().item_spacing.y = gap;
        }
        found
    }

    fn make_sample(&mut self, i: usize) {
        let (t, button) = (self.templates[i], !self.settings.skip_button && excel::is_installed());
        let f = rfd::FileDialog::new().add_filter("매크로 사용 통합 문서", &["xlsm"]).set_file_name(format!("{} 샘플.xlsm", t.name));
        let Some(p) = f.save_file() else { return };
        let p = p.with_extension("xlsm");
        self.start("샘플 파일을 만드는 중…", move || {
            let made = apply::new_sample(&t, &p).map(|mut a| {
                if button {
                    apply::add_buttons(&mut a, "");
                }
                a.output
            });
            Msg::Sample(made.map_err(|e| format!("{e:#}")))
        });
    }

    fn center(&mut self, ui: &mut Ui) {
        widgets::card(ui).show(ui, |ui| {
            ui.set_width(ui.available_width());
            self.macro_header(ui);
        });
        ui.add_space(2.0);
        self.block_list(ui);
    }

    /// 매크로의 이름을 고치면 그 매크로를 부르는 블록도 따라 고친다. `old`는 이번 화면을 그리기 전의 이름이다.
    fn follow_name(&mut self, old: String) {
        let Some(new) = self.project.macros.get(self.current).map(|m| m.name.trim().to_string()) else { return };
        if new == old.trim() {
            return;
        }
        let from = match self.naming.take() {
            Some((i, n)) if i == self.current => n,
            _ => old.trim().to_string(),
        };
        let taken = |n: &str| self.project.macros.iter().enumerate().any(|(i, m)| i != self.current && m.name.trim() == n);
        // 지웠다 다시 쓰는 중이거나 다른 매크로와 이름이 같은 동안은 기다린다.
        if new.is_empty() || from.is_empty() || taken(&new) || taken(&from) {
            self.naming = Some((self.current, from));
            return;
        }
        for m in &mut self.project.macros {
            tree::walk_mut(&mut m.steps, &mut |a| {
                if let Action::RunMacro { name } = a
                    && name.trim() == from
                {
                    *name = new.clone();
                }
            });
        }
        self.naming = Some((self.current, new));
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
                let name = self.free_name("매크로");
                self.project.macros.push(Macro { name, ..Default::default() });
                self.go_macro(self.project.macros.len() - 1);
            }
        });

        let many = self.project.macros.len() > 1;
        let (mut remove, mut copy, mut run, mut batch) = (false, false, false, false);
        let old = self.project.macros.get(self.current).map(|m| m.name.clone()).unwrap_or_default();
        if let Some(m) = self.project.macros.get_mut(self.current) {
            // 창이 좁으면 설명을 아랫줄로 내린다.
            let narrow = ui.available_width() < 480.0;
            let buttons = 146.0;
            ui.horizontal(|ui| {
                ui.weak("이름");
                let room = ui.available_width();
                let name = if narrow { room - buttons } else { (room * 0.4).min(200.0) };
                ui.add(TextEdit::singleline(&mut m.name).desired_width(name));
                if !narrow {
                    ui.weak("설명");
                    let w = ui.available_width() - buttons;
                    ui.add(TextEdit::singleline(&mut m.description).desired_width(w));
                }
                run = ui.add(widgets::soft("▶ 시험 실행")).on_hover_text("사본에서 실행해 결과를 미리 봅니다 (F5)").clicked();
                let more = widgets::icon_button(ui, Icon::More, 28.0, "매크로 메뉴", "자동 실행, 단축키, 여러 파일에 실행, 복제, 삭제", true);
                let stay = egui::PopupCloseBehavior::CloseOnClickOutside;
                egui::Popup::menu(&more).close_behavior(stay).show(|ui| {
                    widgets::check(ui, &mut m.on_open, "문서를 열 때 자동 실행");
                    ui.horizontal(|ui| {
                        ui.label("단축키");
                        if let Some(k) = widgets::pick_from(ui, "key", &shortcut_name(m), shortcuts) {
                            m.shortcut = k;
                        }
                    });
                    ui.separator();
                    batch = ui.button("여러 파일에 실행…").clicked();
                    copy = ui.button("매크로 복제").clicked();
                    remove = ui.add_enabled(many, egui::Button::new("매크로 삭제")).clicked();
                    if copy || remove || batch {
                        ui.close();
                    }
                });
            });
            if narrow {
                ui.horizontal(|ui| {
                    ui.weak("설명");
                    ui.add(TextEdit::singleline(&mut m.description).desired_width(f32::INFINITY));
                });
            }
        }
        if let Some(m) = self.project.macros.get(self.current) {
            let mut set = vec![];
            if m.on_open {
                set.push("문서를 열 때 자동 실행".to_string());
            }
            if m.key().is_some() {
                set.push(format!("단축키 {} (Excel)", shortcut_name(m)));
            }
            if !set.is_empty() {
                ui.label(RichText::new(set.join(" · ")).small().weak());
            }
        }
        self.follow_name(old);
        if copy {
            self.commit();
            let mut m = self.project.macros[self.current].clone();
            m.name = self.free_name(&format!("{} 사본", m.name.trim()));
            m.shortcut.clear();
            self.project.macros.insert(self.current + 1, m);
            self.commit();
            self.trial = None;
            self.go_macro(self.current + 1);
        }
        if run {
            self.open_trial_dialog();
        }
        if batch {
            self.open_batch_dialog();
        }
        if remove {
            self.commit();
            self.project.macros.remove(self.current);
            self.commit();
            self.go_macro(self.current.saturating_sub(1));
            self.trial = None;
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
        let issues = self.issues.iter().chain(&self.failed).filter(|i| i.macro_index == self.current);
        let issues: Vec<Issue> = issues.cloned().collect();
        let reveal = self.reveal.take();
        let mut b = Blocks {
            selected: self.selected.as_ref(),
            cursor: &self.cursor,
            issues: &issues,
            reveal: reveal.as_ref(),
            ops: vec![],
        };
        ScrollArea::vertical().auto_shrink(false).show(ui, |ui| {
            if steps.is_empty() {
                ui.add_space(48.0);
                ui.vertical_centered(|ui| {
                    widgets::tile(ui, Icon::Logo, 52.0, Tile::Filled);
                    ui.add_space(6.0);
                    ui.heading("어떤 일을 자동으로 할까요?");
                    ui.weak("왼쪽 '템플릿'에서 비슷한 매크로를 고르거나, '계산'과 '블록'을 눌러 차례로 쌓으세요.");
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
            self.apply_op(ui.ctx(), op);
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
                None => RichText::new("끌어서 고른 범위를 설정에 넣을 수 있습니다").weak(),
            };
            ui.add(egui::Label::new(t).truncate());
        });
        ScrollArea::horizontal().id_salt("tabs").show(ui, |ui| {
            ui.horizontal(|ui| {
                for (i, s) in p.sheets.iter().enumerate() {
                    if ui.selectable_label(i == self.sheet, &s.name).clicked() {
                        (self.sheet, self.sheet_chosen) = (i, true);
                        self.pick = None;
                    }
                }
            });
        });
        if let Some(s) = p.sheets.get(self.sheet) {
            grid::show(ui, s, &mut self.pick, &Default::default());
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
            if self.unfitted().is_some() {
                let how = if self.preview.is_some() { "내 파일에 맞추기" } else { "내 엑셀 파일에 맞추기…" };
                widgets::notice(ui, p.warn, "연습용 데이터에 맞춰진 템플릿입니다. 쓸 파일의 시트와 열로 바꿔 주세요.");
                if ui.add_enabled(self.busy.is_none(), widgets::primary(how)).clicked() {
                    self.fit_current();
                }
                ui.add_space(4.0);
            }
            let (errors, warnings) = (self.count(Level::Error), self.count(Level::Warning));
            if errors > 0 {
                widgets::notice(ui, p.error, &format!("고쳐야 할 오류 {errors}개"));
                if ui.button("오류가 있는 블록 보기").clicked() {
                    self.go_to_issue(Level::Error);
                }
            } else if !self.steps().is_empty() {
                if warnings > 0 {
                    widgets::notice(ui, p.warn, &format!("확인할 점 {warnings}개"));
                    if ui.button("확인할 블록 보기").clicked() {
                        self.go_to_issue(Level::Warning);
                    }
                    ui.add_space(4.0);
                }
                widgets::notice(ui, p.accent, "오류가 없습니다. '시험 실행'(F5)으로 결과를 먼저 볼 수 있습니다.");
            }
            return;
        };
        let picked = self.pick.map(grid::pick_text);
        let row = row_range(self.steps(), &loc);
        let mut vars = vec![];
        declared_vars(self.steps(), &mut vars);
        let current = self.current;
        let macros: Vec<String> =
            self.project.macros.iter().enumerate().filter(|(i, m)| *i != current && !m.name.trim().is_empty()).map(|(_, m)| m.name.clone()).collect();
        let env = props::Env { vars: &vars, preview: self.preview.as_ref(), shown: self.sheet, picked: picked.as_deref(), row, macros: &macros };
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
            ui.push_id((current, &loc), |ui| props::edit(ui, &mut step.action, &env));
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
        if self.trial.is_some() {
            Panel::bottom("trial")
                .frame(pad(14, 10))
                .resizable(true)
                .default_size(330.0)
                .min_size(150.0)
                .show(ui, |ui| self.trial_panel(ui));
        } else if self.preview.is_some() {
            Panel::bottom("data")
                .frame(pad(14, 10))
                .resizable(true)
                .default_size(230.0)
                .min_size(110.0)
                .show(ui, |ui| self.data_panel(ui));
        }
        CentralPanel::default().frame(pad(14, 14).fill(p.bg)).show(ui, |ui| self.center(ui));

        if let Some(d) = egui::DragAndDrop::payload::<DragItem>(&ctx) {
            let of = |a: &Action| (Icon::Kind(a.category()), a.title());
            let shown = match &*d {
                DragItem::New(i) => self.palette.get(*i).map(of),
                DragItem::Recipe(i) => self.recipes.get(*i).map(|(t, _)| (Icon::Sum, t.name)),
                DragItem::Move(l) => tree::get(self.steps(), l).map(|s| of(&s.action)),
            };
            if let Some((icon, title)) = shown {
                widgets::drag_ghost(&ctx, icon, title);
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

fn shortcut_name(m: &Macro) -> String {
    match m.key() {
        Some(k) if k.is_uppercase() => format!("Ctrl+Shift+{k}"),
        Some(k) => format!("Ctrl+{}", k.to_uppercase()),
        None => "없음".into(),
    }
}

/// 고를 수 있는 단축키. Ctrl+글자는 Excel이 이미 쓰는 것이 많아 Ctrl+Shift+글자만 보여 준다.
fn shortcuts() -> Vec<(String, String)> {
    std::iter::once((String::new(), "없음".into())).chain(('A'..='Z').map(|k| (k.to_string(), format!("Ctrl+Shift+{k}")))).collect()
}
