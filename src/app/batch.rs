//! 여러 파일에 같은 매크로를 한꺼번에 실행하는 창

use super::dialogs::Dialog;
use super::theme::{bold, palette};
use super::trial::{CUSTOM, Input, input_fields, typed};
use super::widgets::{notice, primary, soft};
use super::{App, Msg};
use eframe::egui::{self, RichText, TextEdit, Ui};
use exmacro::batch::{self, State};
use exmacro::{excel, run};
use std::path::PathBuf;
use std::sync::atomic::Ordering::Relaxed;
use std::sync::{Arc, Mutex, PoisonError};
use std::time::Duration;

const RUNNING: &str = "파일마다 실행하는 중…";

pub struct BatchDialog {
    macro_index: usize,
    pub files: Vec<PathBuf>,
    /// 결과를 모을 폴더. 고르지 않으면 첫 파일 옆에 새로 만든다.
    pub folder: Option<PathBuf>,
    start_sheet: String,
    pub inputs: Vec<Input>,
    /// 실행을 시작했으면 파일마다의 형편
    pub states: Option<Arc<Mutex<Vec<State>>>>,
    stamp: String,
    pub error: Option<String>,
}

impl BatchDialog {
    pub fn to(&self) -> Option<PathBuf> {
        self.folder.clone().or_else(|| Some(self.files.first()?.parent()?.join(format!("결과 {}", self.stamp))))
    }

    fn add(&mut self, files: Vec<PathBuf>) {
        for f in files {
            if !self.files.contains(&f) {
                self.files.push(f);
            }
        }
    }
}

impl App {
    pub fn open_batch_dialog(&mut self) {
        self.dialog = Some(Dialog::Batch(BatchDialog {
            macro_index: self.current,
            files: vec![],
            folder: None,
            start_sheet: String::new(),
            inputs: self.trial_inputs(&[]),
            states: None,
            stamp: chrono::Local::now().format("%m%d-%H%M%S").to_string(),
            error: None,
        }));
    }

    pub fn batch_dialog(&mut self, ui: &mut Ui, d: &mut BatchDialog) -> bool {
        let mut keep = true;
        let running = self.busy.as_ref().is_some_and(|j| j.label == RUNNING);
        let started = d.states.is_some();
        let name = self.project.macros.get(d.macro_index).map_or("", |m| m.name.trim());
        ui.heading("여러 파일에 실행");
        ui.label(format!("'{name}' 매크로를 파일마다 실행해 결과를 새 폴더에 모읍니다. 원본은 바꾸지 않습니다."));
        ui.add_space(4.0);
        if !excel::is_installed() {
            notice(ui, palette(ui).warn, "Excel이 설치된 Windows에서만 쓸 수 있습니다.");
        }
        if !started && self.broken() {
            notice(ui, palette(ui).error, "이 매크로에 고쳐야 할 오류가 있습니다. 창을 닫고 빨간색 블록을 먼저 고치세요.");
        }
        if !started && ui.button(if d.files.is_empty() { "파일 고르기…" } else { "파일 더하기…" }).clicked() {
            let pick = rfd::FileDialog::new().add_filter("엑셀 파일", super::EXCEL_FILES).pick_files();
            d.add(pick.unwrap_or_default());
        }
        if !d.files.is_empty() {
            self.batch_files(ui, d);
        }
        if !started {
            batch_options(ui, d);
            if self.has_custom() {
                notice(ui, palette(ui).warn, CUSTOM);
            }
        }
        if let Some(e) = &d.error {
            notice(ui, palette(ui).error, e);
        }
        ui.add_space(8.0);
        ui.horizontal(|ui| {
            if started && !running {
                if let Some(f) = d.to()
                    && ui.add(primary("결과 폴더 열기")).clicked()
                    && let Err(e) = open::that_detached(f)
                {
                    d.error = Some(format!("폴더를 열지 못했습니다: {e}"));
                }
                keep = !ui.button("닫기").clicked();
                return;
            }
            let ready = self.busy.is_none() && !d.files.is_empty() && !self.broken() && excel::is_installed();
            if ui.add_enabled(ready, primary("실행")).clicked() {
                self.run_batch(d);
            }
            if ui.add_enabled(!running || !self.trial_cancel.load(Relaxed), egui::Button::new(if running { "멈추기" } else { "취소" })).clicked() {
                self.trial_cancel.store(running, Relaxed);
                keep = running;
            }
            self.busy_label(ui);
        });
        keep
    }

    /// 고른 파일들과, 실행을 시작했으면 파일마다의 결과
    fn batch_files(&self, ui: &mut Ui, d: &mut BatchDialog) {
        let states = d.states.clone();
        let states = states.as_ref().map(|s| s.lock().unwrap_or_else(PoisonError::into_inner));
        if let Some(s) = &states {
            let count = |f: fn(&State) -> bool| s.iter().filter(|x| f(x)).count();
            let (done, failed) = (count(|x| matches!(x, State::Done(_))), count(|x| matches!(x, State::Failed(_))));
            let mut text = format!("{}개 가운데 {done}개 끝남", s.len());
            if failed > 0 {
                text += &format!(", {failed}개 실패");
            }
            ui.label(bold(text));
        } else {
            ui.label(bold(format!("{}개 파일", d.files.len())));
        }
        let mut gone = None;
        egui::ScrollArea::vertical().id_salt("batch").max_height(240.0).show(ui, |ui| {
            for (i, f) in d.files.iter().enumerate() {
                let p = palette(ui);
                ui.horizontal(|ui| {
                    if states.is_none() && ui.button("빼기").clicked() {
                        gone = Some(i);
                    }
                    let (text, color) = match states.as_ref().and_then(|s| s.get(i)) {
                        None => ("", p.weak),
                        Some(State::Waiting) => ("기다림", p.weak),
                        Some(State::Running) => ("실행 중", p.accent),
                        Some(State::Done(_)) => ("끝남", p.accent),
                        Some(State::Failed(_)) => ("실패", p.error),
                        Some(State::Skipped) => ("멈춤", p.warn),
                    };
                    if !text.is_empty() {
                        ui.colored_label(color, text);
                    }
                    let name = f.file_name().unwrap_or_default().to_string_lossy().into_owned();
                    ui.add(egui::Label::new(name).truncate()).on_hover_text(f.display().to_string());
                });
                match states.as_ref().and_then(|s| s.get(i)) {
                    Some(State::Failed(e)) => {
                        ui.label(RichText::new(e).small().color(p.error));
                    }
                    Some(State::Done(r)) => {
                        let said = r.events.iter().filter(|e| e.kind == "message").map(|e| e.text.replace('\n', " "));
                        for t in said.chain(r.notes.iter().cloned()) {
                            ui.label(RichText::new(t).small().weak());
                        }
                    }
                    _ => {}
                }
            }
        });
        if let Some(i) = gone {
            d.files.remove(i);
        }
    }

    fn run_batch(&mut self, d: &mut BatchDialog) {
        let Some(folder) = d.to() else { return };
        self.trial_cancel = Arc::default();
        let states = Arc::new(Mutex::new(d.files.iter().map(|_| State::Waiting).collect::<Vec<_>>()));
        d.states = Some(states.clone());
        d.error = None;
        let sheet = d.start_sheet.trim();
        let options = run::Options {
            source: None,
            output: PathBuf::new(),
            macros: vec![d.macro_index],
            start_sheet: (!sheet.is_empty()).then(|| sheet.to_string()),
            inputs: typed(&d.inputs),
            overwrite: false,
            timeout: Duration::from_secs(1800),
            allow_custom: true,
            cancel: Some(self.trial_cancel.clone()),
            before: None,
        };
        let (p, files) = (run::only(&self.project, d.macro_index), d.files.clone());
        self.start(RUNNING, move || {
            let seen = |i: usize, s: State| {
                if let Some(at) = states.lock().unwrap_or_else(PoisonError::into_inner).get_mut(i) {
                    *at = s;
                }
            };
            Msg::Batch(batch::run(&p, &options, &files, &folder, &seen).map_err(|e| format!("{e:#}")))
        });
    }

    /// 여러 파일에 실행하기가 끝났다. 시작도 못 했으면 까닭을 보이고 다시 고르게 한다.
    pub fn batch_done(&mut self, r: Result<(), String>) {
        if let (Some(Dialog::Batch(d)), Err(e)) = (&mut self.dialog, r) {
            (d.states, d.error) = (None, Some(e));
        }
    }
}

fn batch_options(ui: &mut Ui, d: &mut BatchDialog) {
    if let Some(to) = d.to() {
        ui.add_space(6.0);
        ui.label(bold("결과를 모을 폴더"));
        ui.horizontal(|ui| {
            if ui.add(soft("바꾸기")).clicked()
                && let Some(f) = rfd::FileDialog::new().pick_folder()
            {
                d.folder = Some(f);
            }
            let text = to.display().to_string();
            ui.add(egui::Label::new(&text).truncate()).on_hover_text(&text);
        });
    }
    ui.add_space(6.0);
    let label = ui.label(bold("실행할 때의 '현재 시트'"));
    let hint = "비우면 파일마다 마지막으로 저장할 때 열려 있던 시트";
    ui.add(TextEdit::singleline(&mut d.start_sheet).hint_text(hint).desired_width(f32::INFINITY)).labelled_by(label.id);
    input_fields(ui, &mut d.inputs);
}
