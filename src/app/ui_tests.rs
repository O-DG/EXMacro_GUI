//! 창 없이 화면을 돌려 마우스·키보드 조작을 확인한다.

use super::*;
use egui::{Event, PointerButton, Pos2, RawInput, Rect, pos2, vec2};

struct Harness {
    ctx: egui::Context,
    app: App,
    time: f64,
    /// (접근성 이름, 화면 위치)
    nodes: Vec<(String, Rect)>,
}

impl Harness {
    fn new() -> Self {
        let ctx = egui::Context::default();
        ctx.enable_accesskit();
        let app = App::new(&ctx, &[]);
        let mut h = Harness { ctx, app, time: 0.0, nodes: vec![] };
        h.frames(3);
        h
    }

    fn frame(&mut self, events: Vec<Event>) {
        self.time += 0.05;
        let input = RawInput {
            screen_rect: Some(Rect::from_min_size(Pos2::ZERO, vec2(1360.0, 1700.0))),
            time: Some(self.time),
            focused: true,
            events,
            ..Default::default()
        };
        let app = &mut self.app;
        let mut out = self.ctx.run_ui(input, |ui| app.frame(ui));
        out.textures_delta.clear(); // 그리지 않으므로 버린다.
        if let Some(u) = out.platform_output.accesskit_update.take() {
            self.nodes = u
                .nodes
                .iter()
                .filter_map(|(_, n)| {
                    let b = n.bounds()?;
                    let r = Rect::from_min_max(pos2(b.x0 as f32, b.y0 as f32), pos2(b.x1 as f32, b.y1 as f32));
                    Some((n.label().or(n.value())?.to_string(), r))
                })
                .collect();
            self.nodes.sort_by(|a, b| a.1.top().total_cmp(&b.1.top()));
        }
    }

    fn frames(&mut self, n: usize) {
        (0..n).for_each(|_| self.frame(vec![]));
    }

    fn find(&self, label: &str) -> Pos2 {
        let exact = self.nodes.iter().find(|(l, _)| l == label);
        let hit = exact.or_else(|| self.nodes.iter().find(|(l, _)| l.starts_with(label)));
        hit.unwrap_or_else(|| panic!("'{label}' 없음: {:?}", self.nodes.iter().map(|n| &n.0).collect::<Vec<_>>())).1.center()
    }

    fn button(&mut self, pos: Pos2, pressed: bool) {
        let e = Event::PointerButton { pos, button: PointerButton::Primary, pressed, modifiers: Modifiers::NONE };
        self.frame(vec![Event::PointerMoved(pos), e]);
    }

    fn click(&mut self, label: &str) {
        let p = self.find(label);
        self.frame(vec![Event::PointerMoved(p)]);
        self.button(p, true);
        self.button(p, false);
        self.frames(2);
    }

    fn drag(&mut self, from: Pos2, to: Pos2) {
        self.frame(vec![Event::PointerMoved(from)]);
        self.button(from, true);
        for i in 1..=5 {
            self.frame(vec![Event::PointerMoved(from + (to - from) * (i as f32 / 5.0))]);
        }
        self.button(to, false);
        self.frames(2);
    }

    fn key(&mut self, key: Key, modifiers: Modifiers) {
        self.frame(vec![Event::Key { key, physical_key: None, pressed: true, repeat: false, modifiers }]);
        self.frames(2);
    }

    fn titles(&self) -> Vec<&'static str> {
        self.app.steps().iter().map(|s| s.action.title()).collect()
    }
}

#[test]
fn build_macro_with_mouse_and_keyboard() {
    let mut h = Harness::new();
    h.click("블록");
    h.click("값 넣기");
    h.click("지우기");
    h.click("각 행마다 반복");
    assert_eq!(h.titles(), ["값 넣기", "지우기", "각 행마다 반복"]);
    // 묶음 블록을 넣으면 다음 블록은 그 안으로 들어간다.
    h.click("수식 넣기");
    assert_eq!(h.app.steps()[2].action.bodies()[0].1.len(), 1);

    // 두 번째 블록을 첫 번째 위로 끌어 옮긴다.
    let (from, to) = (h.find("지우기: "), h.find("값 넣기: ") - vec2(0.0, 12.0));
    h.drag(from, to);
    assert_eq!(h.titles(), ["지우기", "값 넣기", "각 행마다 반복"]);

    // 팔레트에서 반복 블록 안으로 끌어 놓는다.
    let (from, to) = (h.find("찾아 바꾸기"), h.find("수식 넣기: ") + vec2(0.0, 12.0));
    h.drag(from, to);
    assert_eq!(h.app.steps()[2].action.bodies()[0].1[1].action.title(), "찾아 바꾸기");

    // 선택·삭제·되돌리기
    h.click("값 넣기: ");
    h.key(Key::Delete, Modifiers::NONE);
    assert_eq!(h.titles(), ["지우기", "각 행마다 반복"]);
    h.key(Key::Z, Modifiers::CTRL);
    assert_eq!(h.titles(), ["지우기", "값 넣기", "각 행마다 반복"]);
    h.key(Key::Y, Modifiers::CTRL);
    assert_eq!(h.titles(), ["지우기", "각 행마다 반복"]);
}

#[test]
fn every_block_and_dialog_renders() {
    let mut h = Harness::new();
    h.app.project.macros[0].steps = Action::palette().into_iter().map(Step::from).collect();
    for i in 0..h.app.steps().len() {
        h.app.selected = Some(Loc::top(i));
        h.frames(2);
        assert!(h.app.selected.is_some());
    }
    for (open, text) in [
        (App::open_excel_dialog as fn(&mut App), "엑셀에 적용"),
        (|a: &mut App| a.dialog = Some(Dialog::Help), "빠른 사용법"),
        (|a: &mut App| a.dialog = Some(Dialog::Google(Default::default())), "구글시트 주소"),
        (|a: &mut App| a.dialog = Some(Dialog::Discard(Pending::New)), "저장하지 않은 내용이"),
    ] {
        open(&mut h.app);
        h.frames(3);
        h.find(text);
        h.app.dialog = None;
    }
}

#[test]
fn pick_range_from_preview() {
    let mut h = Harness::new();
    let t = &h.app.templates[5];
    let path = std::env::temp_dir().join(format!("exmacro-ui-{}.xlsm", std::process::id()));
    apply::new_workbook(&t.to_project(), &(t.sample)(), &path).unwrap();
    h.app.preview = Some(preview::load(&path).unwrap());
    std::fs::remove_file(&path).unwrap();
    h.app.project.macros[0].steps = vec![Action::palette()[2].clone().into()];
    h.app.selected = Some(Loc::top(0));
    h.frames(3);
    let (from, to) = (h.find("12"), h.find("20"));
    h.drag(from, to);
    assert_eq!(h.app.pick.map(grid::pick_text).as_deref(), Some("B2:C5"));
    h.click("선택 영역 B2:C5");
    assert!(h.app.code[0].contains("ws.Range(\"B2:C5\").ClearContents"), "{}", h.app.code[0]);
    h.click("끝 행까지");
    assert!(h.app.code[0].contains("EX_Range(ws, \"B2:C\")"));
}

#[test]
fn template_replaces_blank_macro_then_appends() {
    let mut h = Harness::new();
    h.click("매크로로 추가");
    assert_eq!(h.app.project.macros.len(), 1);
    assert_eq!(h.app.project.name, "표 서식 꾸미기");
    assert!(!validate::has_errors(&h.app.issues));
    h.click("매크로로 추가");
    assert_eq!(h.app.project.macros.len(), 2);
}
