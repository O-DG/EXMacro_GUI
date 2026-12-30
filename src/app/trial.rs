//! 시험 실행: 원본은 그대로 두고 사본에서 실행한 결과를 보여 준다.

use super::dialogs::Dialog;
use super::theme::{bold, palette};
use super::widgets::{self, ghost, notice, primary, radio, soft};
use super::{App, Msg, Toast, grid};
use anyhow::{Context, Result, bail, ensure};
use eframe::egui::{self, Align, Color32, ColorImage, ComboBox, Layout, RichText, ScrollArea, TextEdit, TextureHandle, Ui};
use exmacro::model::{Action, Project, Step};
use exmacro::preview::{self, Changes, Preview};
use exmacro::run::{self, Failed, Options, Ran, TempDir};
use exmacro::templates::all_templates;
use exmacro::tree::{self, Loc};
use exmacro::validate::{Issue, Level};
use exmacro::{apply, excel, store};
use std::collections::{BTreeMap, HashSet};
use std::path::{Path, PathBuf};
use std::sync::Arc;
use std::sync::atomic::{AtomicBool, Ordering::Relaxed};
use std::time::Duration;

const RUNNING: &str = "사본에서 실행하는 중…";
const DRAWING: &str = "시트 모양을 그리는 중…";

/// 무엇에서 실행할지
#[derive(Clone, PartialEq, Debug)]
pub enum Data {
    /// 연결한 엑셀 파일
    File(PathBuf),
    /// 템플릿에 든 연습용 데이터(템플릿 id)
    Sample(&'static str),
    Blank,
}

/// '값 물어보기'에 넣을 값
#[derive(Clone, Debug)]
pub struct Input {
    pub name: String,
    prompt: String,
    default: String,
    pub value: String,
}

#[derive(Clone, Debug)]
pub struct Request {
    pub macro_index: usize,
    pub data: Data,
    pub start_sheet: Option<String>,
    pub inputs: Vec<Input>,
}

pub struct TrialDialog {
    pub request: Request,
    sample: Option<&'static str>,
    custom: bool,
    error: Option<String>,
}

#[derive(Clone, Copy, PartialEq, Debug)]
pub enum View {
    After,
    Before,
    /// 색과 테두리까지 그린 그림
    Picture,
}

/// 끝난 시험 실행
pub struct Trial {
    /// 결과가 든 폴더. 결과를 닫으면 지운다.
    _dir: TempDir,
    pub request: Request,
    /// 실행한 매크로
    name: String,
    pub ran: Ran,
    before: Preview,
    after: Preview,
    /// 결과 시트마다 달라진 칸
    pub changes: Vec<Changes>,
    pub view: View,
    pub sheet: String,
    /// (시트 이름, 첫 쪽)
    pub pictures: Option<Vec<(String, TextureHandle)>>,
}

/// 고친 값만. 고치지 않은 기본값은 {오늘}처럼 실행할 때 정해지는 값을 담고 있을 수 있어 그대로 둔다.
pub fn typed(list: &[Input]) -> BTreeMap<String, String> {
    list.iter().filter(|i| i.value != i.default || i.default.is_empty()).map(|i| (i.name.clone(), i.value.clone())).collect()
}

/// 실행 중에 물어볼 값을 적는 칸들
pub fn input_fields(ui: &mut Ui, list: &mut [Input]) {
    if list.is_empty() {
        return;
    }
    ui.add_space(6.0);
    ui.label(bold("실행 중에 물어볼 값"));
    for i in list {
        let label = ui.label(if i.prompt.is_empty() { &i.name } else { &i.prompt });
        ui.add(TextEdit::singleline(&mut i.value).desired_width(f32::INFINITY)).labelled_by(label.id);
    }
}

pub const CUSTOM: &str = "직접 작성한 코드가 들어 있습니다. 코드는 사본이 아닌 다른 파일도 바꿀 수 있으니 내용을 아는 것만 실행하세요.";

/// 사본에서 실행한다. 시간이 걸리므로 화면과 다른 스레드에서 부른다.
pub fn execute(p: &Project, request: Request, cancel: Arc<AtomicBool>) -> Result<Trial> {
    let dir = TempDir::new()?;
    let name = p.macros.get(request.macro_index).context("매크로가 없습니다")?.name.clone();
    let source = match &request.data {
        Data::File(f) => Some(f.clone()),
        Data::Sample(id) => {
            let f = dir.0.join("연습용 데이터.xlsm");
            apply::new_sample(all_templates().iter().find(|t| t.id == *id).context("연습용 데이터가 없습니다")?, &f)?;
            Some(f)
        }
        Data::Blank => None,
    };
    let stem = source.as_ref().and_then(|s| s.file_stem()).map_or("새 문서".into(), |s| s.to_string_lossy().into_owned());
    let (out, before) = (dir.0.join("결과"), dir.0.join("실행 전.xlsm"));
    std::fs::create_dir(&out)?;
    let options = Options {
        inputs: typed(&request.inputs),
        source,
        // Excel은 이름이 같은 파일 둘을 함께 열지 못하므로, 앞서 열어 둔 결과와 이름이 겹치지 않게 한다.
        output: out.join(format!("{stem} 결과 {}.xlsx", chrono::Local::now().format("%H%M%S"))),
        macros: vec![request.macro_index],
        start_sheet: request.start_sheet.clone(),
        overwrite: false,
        timeout: Duration::from_secs(1800),
        allow_custom: true,
        cancel: Some(cancel),
        before: Some(before.clone()),
    };
    let ran = run::run(&run::only(p, request.macro_index), &options)?;
    Trial::new(dir, name, request, ran, &before)
}

/// 여백을 뺀 그림
fn decode(png: &[u8]) -> Result<ColorImage> {
    let mut d = png::Decoder::new(std::io::Cursor::new(png));
    d.set_transformations(png::Transformations::normalize_to_color8() | png::Transformations::ALPHA);
    let mut r = d.read_info()?;
    let mut buf = vec![0; r.output_buffer_size().context("그림이 너무 큽니다")?];
    let info = r.next_frame(&mut buf)?;
    ensure!(info.color_type == png::ColorType::Rgba, "그림을 읽을 수 없습니다");
    let (w, h) = (info.width as usize, info.height as usize);
    let all = ColorImage::from_rgba_unmultiplied([w, h], &buf[..info.buffer_size()]);
    let drawn = (0..w * h).filter(|&i| all.pixels()[i] != Color32::WHITE);
    let (mut left, mut top, mut right, mut bottom) = (w, h, 0, 0);
    for (x, y) in drawn.map(|i| (i % w, i / w)) {
        (left, top, right, bottom) = (left.min(x), top.min(y), right.max(x), bottom.max(y));
    }
    if left > right {
        return Ok(all);
    }
    let (x, y) = (left.saturating_sub(12), top.saturating_sub(12));
    let (x2, y2) = ((right + 13).min(w), (bottom + 13).min(h));
    let pixels = (y..y2).flat_map(|r| &all.pixels()[r * w + x..r * w + x2]).copied().collect();
    Ok(ColorImage::new([x2 - x, y2 - y], pixels))
}

fn draw(file: &Path) -> Result<Vec<(String, ColorImage)>> {
    let list = excel::draw_sheets(file, &[], 12, Duration::from_secs(180).into())?;
    list.into_iter().map(|(n, png)| Ok((n, decode(&png)?))).collect()
}

impl Trial {
    pub fn new(dir: TempDir, name: String, request: Request, ran: Ran, before: &Path) -> Result<Self> {
        let (before, after, changes) = preview::compare(before, &ran.output)?;
        // 달라진 것이 있는 첫 시트를 먼저 보여 준다. 값이 그대로면 서식이 보이게 그림부터 보여 준다.
        let first = changes.iter().position(|c| c.count > 0);
        let view = if first.is_none() && ran.files.is_empty() { View::Picture } else { View::After };
        let sheet = after.sheets.get(first.unwrap_or(0)).map(|s| s.name.clone()).unwrap_or_default();
        Ok(Trial { _dir: dir, request, name, ran, before, after, changes, view, sheet, pictures: None })
    }

    /// 저장할 때 권하는 이름: 시각을 뺀 결과 이름
    pub fn file_name(&self) -> String {
        let stem = self.ran.output.file_stem().unwrap_or_default().to_string_lossy();
        format!("{}.xlsx", stem.rsplit_once(' ').map_or(&*stem, |(n, _)| n))
    }

    /// 결과와 매크로가 만든 파일을 고른 자리에 저장한다.
    pub fn save(&self, to: &Path) -> Result<()> {
        let beside = |f: &PathBuf| to.with_file_name(f.file_name().unwrap_or_default());
        if let Some(f) = self.ran.files.iter().map(beside).find(|f| f.exists() || f == to) {
            bail!("매크로가 만든 파일과 이름이 같은 파일이 이미 있습니다: {}. 다른 폴더를 고르세요", f.display());
        }
        for f in &self.ran.files {
            store::write_atomic(&beside(f), &std::fs::read(f)?)?;
        }
        store::write_atomic(to, &std::fs::read(&self.ran.output)?)
    }

    /// 무엇을 어디에서 실행했는지
    fn origin(&self) -> String {
        let on = match &self.request.data {
            Data::File(f) => format!("{}의 사본 (원본은 그대로)", f.file_name().unwrap_or_default().to_string_lossy()),
            Data::Sample(_) => "연습용 데이터".into(),
            Data::Blank => "빈 파일".into(),
        };
        format!("{} · {on}", self.name)
    }

    /// 실행 중에 보였을 창과 그 밖에 알릴 것: (종류, 내용)
    fn log(&self) -> Vec<(&'static str, String)> {
        let kind = |k: &str| match k {
            "confirm" => "확인 창 (예로 답함)",
            "ask" => "입력 창",
            _ => "메시지",
        };
        let mut list: Vec<_> = self.ran.events.iter().map(|e| (kind(&e.kind), e.text.replace('\n', " "))).collect();
        let gone = self.before.sheet_names().filter(|n| !self.after.sheet_names().any(|a| a == *n));
        let gone = gone.collect::<Vec<_>>().join(", ");
        if !gone.is_empty() {
            list.push(("없어진 시트", gone));
        }
        list.extend(self.ran.notes.iter().map(|n| ("알림", n.clone())));
        if list.is_empty() && self.ran.files.is_empty() && self.changes.iter().all(|c| c.count == 0) {
            list.push(("알림", "값이 달라진 칸은 없습니다. 색이나 테두리는 '모양'에서 확인하세요.".into()));
        }
        list
    }

    fn tabs(&self) -> Vec<(String, String)> {
        let plain = |n: &str| (n.to_string(), n.to_string());
        match self.view {
            View::After => {
                let label = |n: &str, c: &Changes| if c.count > 0 { format!("{n} · {}칸 바뀜", c.count) } else { n.to_string() };
                self.after.sheet_names().zip(&self.changes).map(|(n, c)| (n.to_string(), label(n, c))).collect()
            }
            View::Before => self.before.sheet_names().map(plain).collect(),
            View::Picture => self.pictures.iter().flatten().map(|(n, _)| plain(n)).collect(),
        }
    }
}

/// 결과 화면에서 누른 것
enum Act {
    Close,
    Again,
    Cancel,
    Save,
    Open(PathBuf),
}

impl App {
    /// 이 매크로가 실행하는 모든 블록. 다른 매크로를 부르면 그 블록도 본다.
    fn walk_run<'a>(&'a self, f: &mut impl FnMut(&'a Action)) {
        tree::reach(&self.project.macros, &[self.current]).into_iter().for_each(|i| tree::walk(&self.project.macros[i].steps, f));
    }

    pub fn has_custom(&self) -> bool {
        let mut custom = false;
        self.walk_run(&mut |a| custom |= matches!(a, Action::Custom { vba, .. } if !vba.trim().is_empty()));
        custom
    }

    /// '값 물어보기' 블록이 물을 것. 앞서 넣은 값이 있으면 그대로 채운다.
    pub fn trial_inputs(&self, old: &[Input]) -> Vec<Input> {
        let mut list: Vec<Input> = vec![];
        self.walk_run(&mut |a| {
            let Action::Ask { name, prompt, default } = a else { return };
            let name = name.trim().to_string();
            if !list.iter().any(|i| i.name == name) {
                let typed = old.iter().find(|o| o.name == name && o.value != o.default);
                let value = typed.map_or(default, |o| &o.value).clone();
                list.push(Input { name, prompt: prompt.trim().into(), default: default.clone(), value });
            }
        });
        list
    }

    /// 이 매크로를 마지막으로 시험한 조건
    fn last_request(&self) -> Option<Request> {
        self.trial.as_ref().map(|t| t.request.clone()).filter(|r| r.macro_index == self.current)
    }

    pub fn broken(&self) -> bool {
        let run = tree::reach(&self.project.macros, &[self.current]);
        self.issues.iter().any(|i| run.contains(&i.macro_index) && i.level == Level::Error)
    }

    /// `F5`: 결과가 열려 있으면 같은 조건으로 다시 실행하고, 아니면 무엇에서 실행할지 묻는다.
    pub fn try_macro(&mut self) {
        let Some(mut r) = self.last_request() else { return self.open_trial_dialog() };
        let now = self.trial_inputs(&r.inputs);
        let same = now.iter().map(|i| &i.name).eq(r.inputs.iter().map(|i| &i.name));
        r.inputs = now;
        if same && !self.broken() { self.run_trial(r) } else { self.open_trial_dialog() }
    }

    pub fn open_trial_dialog(&mut self) {
        let last = self.last_request();
        let file = self.preview.as_ref().map(|p| Data::File(p.path.clone()));
        // 다른 파일에 맞춘 매크로는 설명이 달라진다. 그런 매크로는 연습용 데이터에서 돌지 않는다.
        let sample = self.project.macros.get(self.current).and_then(|m| {
            let at = self.defaults.iter().position(|d| d.description == m.description.trim());
            at.map(|i| self.templates[i].id)
        });
        let data = match last.as_ref().map(|r| r.data.clone()) {
            Some(d) if !matches!(d, Data::File(_)) || Some(&d) == file.as_ref() => d,
            _ => file.unwrap_or(sample.map_or(Data::Blank, Data::Sample)),
        };
        let custom = self.has_custom();
        let inputs = self.trial_inputs(last.as_ref().map_or(&[], |r| &r.inputs));
        let request = Request { macro_index: self.current, data, start_sheet: last.and_then(|r| r.start_sheet), inputs };
        self.dialog = Some(Dialog::Trial(TrialDialog { request, sample, custom, error: None }));
    }

    pub fn trial_dialog(&mut self, ui: &mut Ui, d: &mut TrialDialog) -> bool {
        let mut keep = true;
        ui.heading("시험 실행");
        ui.label("원본은 바꾸지 않습니다. 사본에서 실행한 결과를 보여 드립니다.");
        ui.add_space(4.0);
        let (busy, broken) = (self.busy.is_some(), self.broken());
        if !excel::is_installed() {
            let t = "Excel이 설치된 Windows에서만 쓸 수 있습니다. 구글시트는 문서의 사본을 만들어 적용해 보세요.";
            notice(ui, palette(ui).warn, t);
        }
        if broken {
            notice(ui, palette(ui).error, "이 매크로에 고쳐야 할 오류가 있습니다.");
            if ui.button("오류가 있는 블록 보기").clicked() {
                self.go_to_issue(Level::Error);
                keep = false;
            }
        }
        let r = &mut d.request;
        let file = self.preview.as_ref().map(|p| p.path.clone());
        if let (Some(f), Data::File(old)) = (&file, &r.data)
            && f != old
        {
            r.data = Data::File(f.clone());
        }
        if let Some(f) = &file {
            let name = f.file_name().unwrap_or_default().to_string_lossy();
            radio(ui, &mut r.data, Data::File(f.clone()), &format!("연결한 파일: {name}"));
        }
        if let (Data::File(_), Some(p)) = (&r.data, &self.preview)
            && p.sheets.len() > 1
        {
            let names: Vec<&str> = p.sheet_names().collect();
            let now = r.start_sheet.clone().filter(|s| names.contains(&s.as_str()));
            let mut now = now.unwrap_or_else(|| names[self.sheet.min(names.len() - 1)].to_string());
            ui.horizontal(|ui| {
                ui.add_space(28.0);
                ui.weak("현재 시트");
                let combo = ComboBox::from_id_salt("trial-sheet").selected_text(&now).show_ui(ui, |ui| {
                    for n in names {
                        ui.selectable_value(&mut now, n.to_string(), n);
                    }
                });
                combo.response.on_hover_cursor(egui::CursorIcon::PointingHand);
            });
            r.start_sheet = Some(now);
        }
        if let Some(id) = d.sample {
            radio(ui, &mut r.data, Data::Sample(id), "템플릿의 연습용 데이터");
        }
        radio(ui, &mut r.data, Data::Blank, "빈 파일");
        let label = if file.is_some() { "다른 엑셀 파일 고르기…" } else { "내 엑셀 파일 고르기…" };
        if ui.add_enabled(!busy, egui::Button::new(label)).clicked()
            && let Some(p) = super::pick_excel()
        {
            r.data = Data::File(p.clone());
            self.connect(p);
        }

        input_fields(ui, &mut r.inputs);
        if d.custom {
            notice(ui, palette(ui).warn, CUSTOM);
        }
        if let Some(e) = &d.error {
            notice(ui, palette(ui).error, e);
        }
        ui.add_space(8.0);
        ui.horizontal(|ui| {
            let running = self.trial_running();
            let ready = !busy && !broken && excel::is_installed();
            // 다른 단추에 초점이 있을 때의 Enter는 그 단추의 것이다.
            let enter = ui.memory(|m| m.focused().is_none()) && ui.input(|i| i.key_pressed(egui::Key::Enter));
            if ui.add_enabled(ready, primary("실행")).clicked() || (ready && enter) {
                d.error = None;
                self.run_trial(r.clone());
            }
            if ui.add_enabled(!running || !self.trial_cancel.load(Relaxed), egui::Button::new("취소")).clicked() {
                // 실행 중이면 Excel이 끝날 때까지 창을 두고 기다린다.
                self.trial_cancel.store(running, Relaxed);
                keep = running;
            }
            self.busy_label(ui);
            if !busy && !broken && excel::is_installed() && ui.button("여러 파일에 실행…").on_hover_text("고른 파일마다 실행해 결과를 새 폴더에 모읍니다").clicked() {
                self.open_batch_dialog();
                keep = false;
            }
        });
        keep
    }

    fn trial_running(&self) -> bool {
        self.busy.as_ref().is_some_and(|j| j.label == RUNNING)
    }

    fn run_trial(&mut self, mut r: Request) {
        if !matches!(r.data, Data::File(_)) {
            r.start_sheet = None;
        }
        if self.busy.is_none() {
            self.failed = None;
            self.trial_cancel = Arc::default();
        }
        let (p, steps, cancel) = (self.project.clone(), self.steps().to_vec(), self.trial_cancel.clone());
        self.start(RUNNING, move || Msg::Tried(steps, execute(&p, r, cancel).map(Box::new)));
    }

    /// 시험 실행이 끝났다. `steps`는 실행을 시작할 때의 블록들
    pub fn tried(&mut self, steps: Vec<Step>, r: Result<Box<Trial>>) {
        let e = match r {
            Ok(t) => {
                if matches!(self.dialog, Some(Dialog::Trial(_))) {
                    self.dialog = None;
                }
                self.pick = None;
                self.trial = Some(t);
                return;
            }
            Err(e) => e,
        };
        let text = format!("{e:#}");
        // 실패한 블록을 골라 그 자리에 까닭을 보여 준다.
        if let Some(f) = e.downcast_ref::<Failed>()
            && let Some(path) = f.path()
            && let Some(loc) = Loc::from_path(&path).filter(|_| steps == self.steps())
        {
            self.dialog = None;
            self.failed = Some(Issue {
                fix: None,
                level: Level::Error,
                macro_index: self.current,
                path,
                text: format!("시험 실행이 여기에서 멈췄습니다: {}", f.text),
            });
            self.go_to(self.current, loc);
            return;
        }
        let cancelled = self.trial_cancel.load(Relaxed);
        match &mut self.dialog {
            Some(Dialog::Trial(d)) => d.error = (!cancelled).then_some(text),
            _ => self.toast(if cancelled { Toast::Info } else { Toast::Error }, text),
        }
    }

    /// 그림이 준비됐다. `of`는 그린 결과 파일
    pub fn drawn(&mut self, ctx: &egui::Context, of: &Path, r: Result<Vec<(String, ColorImage)>, String>) {
        let Some(t) = self.trial.as_mut().filter(|t| t.ran.output == of) else { return };
        match r {
            Ok(list) => {
                let load = |(n, i): (String, ColorImage)| (n.clone(), ctx.load_texture(n, i, egui::TextureOptions::LINEAR));
                t.pictures = Some(list.into_iter().map(load).collect());
            }
            Err(e) => {
                t.view = View::After;
                self.toast(Toast::Error, e);
            }
        }
    }

    pub fn trial_panel(&mut self, ui: &mut Ui) {
        let (busy, running) = (self.busy.is_some(), self.trial_running());
        let Some(t) = &mut self.trial else { return };
        let mut act = None;
        // 내용이 짧아도 정해 둔 높이를 지킨다.
        ui.set_min_height(ui.available_height());
        let narrow = ui.available_width() < 560.0;
        let buttons = |ui: &mut Ui, act: &mut Option<Act>| {
            if running {
                if ui.button("취소").clicked() {
                    *act = Some(Act::Cancel);
                }
            } else if ui.add_enabled(!busy, egui::Button::new("다시 실행")).on_hover_text("같은 조건으로 (F5)").clicked() {
                *act = Some(Act::Again);
            }
            if ui.button("Excel에서 열기").on_hover_text("결과를 읽기 전용으로 엽니다").clicked() {
                *act = Some(Act::Open(t.ran.output.clone()));
            }
            if ui.add(soft("결과 저장…")).on_hover_text("매크로 없이 결과만 엑셀 파일로 저장합니다").clicked() {
                *act = Some(Act::Save);
            }
        };
        ui.horizontal(|ui| {
            ui.label(bold("시험 결과"));
            ui.with_layout(Layout::right_to_left(Align::Center), |ui| {
                if ui.add(ghost(RichText::new("닫기").weak())).clicked() {
                    act = Some(Act::Close);
                }
                if !narrow {
                    buttons(ui, &mut act);
                }
                ui.with_layout(Layout::left_to_right(Align::Center), |ui| {
                    ui.add(egui::Label::new(RichText::new(t.origin()).weak()).truncate());
                });
            });
        });
        if narrow {
            ui.horizontal(|ui| buttons(ui, &mut act));
        }
        let log = t.log();
        if !log.is_empty() || !t.ran.files.is_empty() {
            ScrollArea::vertical().id_salt("trial-log").max_height(66.0).show(ui, |ui| {
                ui.spacing_mut().item_spacing.y = 3.0;
                for (kind, text) in log {
                    ui.horizontal_wrapped(|ui| {
                        ui.label(RichText::new(kind).small().weak());
                        ui.label(text);
                    });
                }
                if !t.ran.files.is_empty() {
                    ui.horizontal_wrapped(|ui| {
                        ui.label(RichText::new("만든 파일").small().weak());
                        for f in &t.ran.files {
                            if ui.link(f.file_name().unwrap_or_default().to_string_lossy()).clicked() {
                                act = Some(Act::Open(f.clone()));
                            }
                        }
                    });
                }
            });
        }
        ui.horizontal(|ui| {
            let views = [(View::After, "결과"), (View::Before, "실행 전"), (View::Picture, "모양")];
            widgets::segmented(ui, &mut t.view, &views, if narrow { 170.0 } else { 220.0 });
            ScrollArea::horizontal().id_salt("trial-tabs").show(ui, |ui| {
                ui.horizontal(|ui| {
                    let tabs = t.tabs();
                    if !tabs.iter().any(|(n, _)| *n == t.sheet)
                        && let Some((n, _)) = tabs.first()
                    {
                        t.sheet = n.clone();
                    }
                    for (n, label) in tabs {
                        if ui.selectable_label(n == t.sheet, label).clicked() {
                            t.sheet = n;
                            self.pick = None;
                        }
                    }
                });
            });
        });
        let mut draw_now = false;
        if t.view == View::Picture {
            match t.pictures.as_ref().map(|p| p.iter().find(|(n, _)| *n == t.sheet)) {
                Some(Some((_, h))) => {
                    ScrollArea::vertical().id_salt(("trial-picture", &t.sheet)).auto_shrink(false).show(ui, |ui| {
                        let size = h.resolution_vec2();
                        let scale = (ui.available_width() / size.x).min(1.0);
                        ui.image((h.id(), size * scale));
                    });
                }
                Some(None) => {
                    ui.weak("그릴 것이 없습니다. 빈 시트이거나 숨긴 시트입니다.");
                }
                None => {
                    draw_now = !busy;
                    ui.horizontal(|ui| {
                        ui.spinner();
                        ui.weak(DRAWING);
                    });
                }
            }
        } else {
            let shown = if t.view == View::Before { &t.before } else { &t.after };
            let none = HashSet::new();
            let marks = t.after.sheet_names().position(|n| n == t.sheet).map_or(&none, |i| &t.changes[i].shown);
            if let Some(s) = shown.sheets.iter().find(|s| s.name == t.sheet) {
                ui.push_id(("trial", t.view == View::Before, &t.sheet), |ui| grid::show(ui, s, &mut self.pick, marks));
            }
        }
        if draw_now {
            let f = t.ran.output.clone();
            self.start(DRAWING, move || {
                let r = draw(&f).map_err(|e| format!("시트 모양을 그리지 못했습니다: {e:#}"));
                Msg::Drawn(f, r)
            });
        }
        match act {
            Some(Act::Close) => {
                self.trial = None;
                self.pick = None;
            }
            Some(Act::Again) => self.try_macro(),
            Some(Act::Cancel) => self.trial_cancel.store(true, Relaxed),
            Some(Act::Save) => self.save_trial(),
            Some(Act::Open(f)) => self.open_result(&f),
            None => {}
        }
    }

    fn open_result(&mut self, f: &Path) {
        // 결과를 닫으면 지워지는 파일이라, 여기에 이어서 작업하지 않도록 읽기 전용으로 연다.
        let lock = std::fs::metadata(f).and_then(|m| {
            let mut p = m.permissions();
            p.set_readonly(true);
            std::fs::set_permissions(f, p)
        });
        if let Err(e) = lock.and_then(|_| open::that_detached(f)) {
            self.toast(Toast::Error, format!("파일을 열 수 없습니다: {e}"));
        }
    }

    fn save_trial(&mut self) {
        let Some(t) = &self.trial else { return };
        let mut f = rfd::FileDialog::new().add_filter("엑셀 파일", &["xlsx"]).set_file_name(t.file_name());
        if let Data::File(p) = &t.request.data
            && let Some(d) = p.parent()
        {
            f = f.set_directory(d);
        }
        let Some(p) = f.save_file().map(|p| p.with_extension("xlsx")) else { return };
        match t.save(&p) {
            Ok(()) => self.toast(Toast::Info, format!("저장했습니다: {}", p.display())),
            Err(e) => self.toast(Toast::Error, format!("{e:#}")),
        }
    }
}
