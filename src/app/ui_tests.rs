//! 창 없이 화면을 돌려 마우스·키보드 조작을 확인한다.

use super::*;
use egui::{Event, PointerButton, Pos2, RawInput, Rect, pos2, vec2};

struct Harness {
    ctx: egui::Context,
    app: App,
    time: f64,
    size: egui::Vec2,
    /// (접근성 이름, 화면 위치)
    nodes: Vec<(String, Rect)>,
    cursor: egui::CursorIcon,
    /// 그림으로 남길 때만 채운다.
    font: Option<([usize; 2], Vec<egui::Color32>)>,
    shapes: Vec<egui::epaint::ClippedShape>,
}

impl Harness {
    fn new() -> Self {
        let ctx = egui::Context::default();
        ctx.enable_accesskit();
        let app = App::new(&ctx, &[], Settings::default());
        let mut h = Harness { ctx, app, time: 0.0, size: vec2(1360.0, 1700.0), nodes: vec![], cursor: Default::default(), font: None, shapes: vec![] };
        h.frames(3);
        h
    }

    fn frame(&mut self, events: Vec<Event>) {
        self.time += 0.05;
        let input = RawInput {
            screen_rect: Some(Rect::from_min_size(Pos2::ZERO, self.size)),
            time: Some(self.time),
            focused: true,
            events,
            ..Default::default()
        };
        let app = &mut self.app;
        let mut out = self.ctx.run_ui(input, |ui| app.frame(ui));
        self.cursor = out.platform_output.cursor_icon;
        for d in out.textures_delta.set.values().flatten() {
            let egui::ImageData::Color(img) = &d.image;
            let [w, h] = img.resolution();
            match (d.pos, &mut self.font) {
                (Some([x, y]), Some((size, px))) => {
                    for (i, row) in img.pixels().chunks(w).enumerate() {
                        let at = (y + i) * size[0] + x;
                        px[at..at + w].copy_from_slice(row);
                    }
                }
                _ => self.font = Some(([w, h], img.pixels().to_vec())),
            }
        }
        self.shapes = std::mem::take(&mut out.shapes);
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

    /// 지금 화면을 BMP로 그린다(글꼴 텍스처와 삼각형만 다루는 단순한 그리기).
    fn save_bmp(&mut self, path: &std::path::Path) {
        let (w, h) = (self.size.x as usize, self.size.y as usize);
        let (size, font) = self.font.as_ref().unwrap();
        let mut buf = vec![[0f32; 3]; w * h];
        for p in self.ctx.tessellate(self.shapes.clone(), 1.0) {
            let egui::epaint::Primitive::Mesh(m) = p.primitive else { continue };
            for t in m.indices.chunks(3) {
                let v = [0, 1, 2].map(|i| m.vertices[t[i] as usize]);
                let edge = |a: Pos2, b: Pos2, c: Pos2| (b.x - a.x) * (c.y - a.y) - (b.y - a.y) * (c.x - a.x);
                let area = edge(v[0].pos, v[1].pos, v[2].pos);
                if area == 0.0 {
                    continue;
                }
                let b = Rect::from_points(&v.map(|v| v.pos)).intersect(p.clip_rect);
                for y in b.top().max(0.0) as usize..(b.bottom().ceil().max(0.0) as usize).min(h) {
                    for x in b.left().max(0.0) as usize..(b.right().ceil().max(0.0) as usize).min(w) {
                        let q = pos2(x as f32 + 0.5, y as f32 + 0.5);
                        let k = [edge(v[1].pos, v[2].pos, q), edge(v[2].pos, v[0].pos, q), edge(v[0].pos, v[1].pos, q)].map(|e| e / area);
                        if !p.clip_rect.contains(q) || k.iter().any(|k| *k < 0.0) {
                            continue;
                        }
                        let mix = |f: fn(&egui::epaint::Vertex) -> f32| (0..3).map(|i| f(&v[i]) * k[i]).sum::<f32>();
                        let u = (mix(|v| v.uv.x) * size[0] as f32) as usize;
                        let t = (mix(|v| v.uv.y) * size[1] as f32) as usize;
                        let tex = font[t.min(size[1] - 1) * size[0] + u.min(size[0] - 1)];
                        let c = [mix(|v| v.color.r().into()), mix(|v| v.color.g().into()), mix(|v| v.color.b().into())];
                        let a = mix(|v| v.color.a().into()) * tex.a() as f32 / 65025.0;
                        let tex = [tex.r(), tex.g(), tex.b()];
                        for i in 0..3 {
                            let px = &mut buf[y * w + x][i];
                            *px = c[i] * tex[i] as f32 / 255.0 + *px * (1.0 - a);
                        }
                    }
                }
            }
        }
        let mut out = b"BM".to_vec();
        for v in [(54 + w * h * 4) as u32, 0, 54, 40, w as u32, h as u32, 1 | 32 << 16, 0, 0, 0, 0, 0, 0] {
            out.extend(v.to_le_bytes());
        }
        for row in buf.chunks(w).rev() {
            out.extend(row.iter().flat_map(|p| [p[2] as u8, p[1] as u8, p[0] as u8, 255]));
        }
        std::fs::write(path, out).unwrap();
    }

    fn frames(&mut self, n: usize) {
        (0..n).for_each(|_| self.frame(vec![]));
    }

    fn find(&self, label: &str) -> Pos2 {
        self.rect(label).center()
    }

    fn rect(&self, label: &str) -> Rect {
        let exact = self.nodes.iter().find(|(l, _)| l == label);
        let hit = exact.or_else(|| self.nodes.iter().find(|(l, _)| l.starts_with(label)));
        hit.unwrap_or_else(|| panic!("'{label}' 없음: {:?}", self.nodes.iter().map(|n| &n.0).collect::<Vec<_>>())).1
    }

    fn button(&mut self, pos: Pos2, pressed: bool) {
        let e = Event::PointerButton { pos, button: PointerButton::Primary, pressed, modifiers: Modifiers::NONE };
        self.frame(vec![Event::PointerMoved(pos), e]);
    }

    fn hover(&mut self, p: Pos2) -> egui::CursorIcon {
        self.frame(vec![Event::PointerMoved(p)]);
        self.frames(4);
        self.cursor
    }

    fn right_click(&mut self, label: &str) {
        let pos = self.find(label);
        self.hover(pos);
        for pressed in [true, false] {
            let e = Event::PointerButton { pos, button: PointerButton::Secondary, pressed, modifiers: Modifiers::NONE };
            self.frame(vec![e]);
        }
        self.frames(3);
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
    for dark in [false, true] {
        render_all(dark);
    }
}

#[test]
fn toggle_switches_theme_and_back() {
    let mut h = Harness::new();
    theme::apply(&h.ctx, false);
    h.frames(2);
    for dark in [true, false, true] {
        h.click("블랙 테마");
        let v = h.ctx.global_style().visuals.clone();
        assert_eq!(v.dark_mode, dark);
        assert_eq!(v.panel_fill, theme::of(dark).surface);
        assert_eq!(h.app.settings.dark, Some(dark));
    }
    // 테마를 바꿔도 작업 내용과 되돌리기 기록은 그대로다.
    assert!(!h.app.dirty() && h.app.undo.is_empty());
}

/// 가장 작은 창에서도 도구 모음의 단추가 겹치거나 잘리지 않는다.
#[test]
fn top_bar_fits_minimum_window() {
    let mut h = Harness::new();
    h.size = vec2(1040.0, 600.0);
    h.app.release = Some(new_release());
    h.frames(4);
    let names = ["새로 만들기", "열기", "저장", "내보내기", "되돌리기", "다시 하기", "엑셀 파일 연결", "구글시트에 적용", "엑셀에 적용", "업데이트", "?", "블랙 테마"];
    let rects = names.map(|n| h.rect(n));
    for (i, w) in rects.windows(2).enumerate() {
        assert!(w[0].right() <= w[1].left(), "{} / {}: {:?} {:?}", names[i], names[i + 1], w[0], w[1]);
    }
    assert!(rects[11].right() <= 1040.0);
}

fn render_all(dark: bool) {
    let mut h = Harness::new();
    theme::apply(&h.ctx, dark);
    h.app.project.macros[0].steps = Action::palette().into_iter().map(Step::from).collect();
    for i in 0..h.app.steps().len() {
        h.app.selected = Some(Loc::top(i));
        h.frames(2);
        assert!(h.app.selected.is_some());
    }
    for (open, text) in [
        (App::open_excel_dialog as fn(&mut App), "엑셀에 적용"),
        (|a: &mut App| a.dialog = Some(Dialog::Help), "빠른 사용법"),
        (|a: &mut App| a.dialog = Some(Dialog::Mcp), "AI 연결 (MCP)"),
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

/// 누를 수 있는 것 위에서는 손 모양, 글자 입력칸과 표에서는 그에 맞는 커서가 보인다.
#[test]
fn cursor_shows_what_is_clickable() {
    use egui::CursorIcon::{Cell, Default, PointingHand, Text};
    let mut h = Harness::new();
    let t = &h.app.templates[6];
    let path = std::env::temp_dir().join(format!("exmacro-cursor-{}.xlsm", std::process::id()));
    apply::new_workbook(&t.to_project(), &(t.sample)(), &path).unwrap();
    h.app.preview = Some(preview::load(&path).unwrap());
    std::fs::remove_file(&path).unwrap();
    h.app.add_template(6);
    h.app.selected = Some(Loc::top(0));
    h.frames(3);
    for name in [
        "새로 만들기", "내보내기", "되돌리기", "엑셀에 적용", "?", "블랙 테마", "블록", "매크로로 추가",
        "중복 행 제거", "정렬: ", "▼ 여기에 추가됩니다", "현재 시트", "첫 행은 제목", "합계", "코드 복사",
    ] {
        let p = h.find(name);
        assert_eq!(h.hover(p), PointingHand, "{name}");
    }
    let p = h.find("노트북");
    assert_eq!(h.hover(p), Cell);
    // 검색칸은 비어 있어 이름이 없으므로 탭 아래 위치로 찾는다.
    let p = h.find("템플릿") + vec2(0.0, 40.0);
    assert_eq!(h.hover(p), Text);
    // 누를 수 없는 것에는 손 모양을 보이지 않는다.
    let p = h.find("다시 하기");
    assert_eq!(h.hover(p), Default);
}

#[test]
fn right_click_menu_edits_blocks() {
    let mut h = Harness::new();
    h.click("블록");
    h.click("값 넣기");
    h.click("지우기");
    h.right_click("값 넣기: ");
    h.click("아래로 옮기기");
    assert_eq!(h.titles(), ["지우기", "값 넣기"]);
    h.right_click("지우기: ");
    h.click("실행에서 빼기");
    assert!(!h.app.steps()[0].enabled);
    h.right_click("지우기: ");
    h.click("이 위에 추가");
    h.click("정렬");
    assert_eq!(h.titles(), ["정렬", "지우기", "값 넣기"]);
    h.right_click("지우기: ");
    h.click("블록 삭제");
    assert_eq!(h.titles(), ["정렬", "값 넣기"]);
}

/// 고르지 않은 블록도 가리키면 단추가 나오고, 단추로 옮겨 가도 사라지지 않는다.
#[test]
fn hover_reveals_block_buttons() {
    let mut h = Harness::new();
    h.app.add_template(0);
    h.app.toasts.clear();
    h.frames(3);
    assert!(!h.nodes.iter().any(|(n, _)| n == "블록 메뉴"));
    let n = h.app.steps().len();
    let title = format!("{}: ", h.titles()[0]);
    let p = h.find(&title);
    h.hover(p);
    h.click("블록 메뉴");
    h.click("블록 복제");
    assert_eq!(h.app.steps().len(), n + 1);
}

#[test]
fn fast_clicks_only_select() {
    // 좁은 창에서 블록의 어디를 빠르게 여러 번 눌러도 지우거나 끄지 않는다.
    let mut h = Harness::new();
    h.size = vec2(1040.0, 700.0);
    h.app.add_template(0);
    h.app.toasts.clear();
    h.frames(3);
    let before = h.app.project.clone();
    let r = h.rect(&format!("{}: ", h.titles()[0]));
    for x in (0..10).map(|i| r.left() + r.width() * (i as f32 + 0.5) / 10.0) {
        let sorted = |p: &Project| {
            let mut s: Vec<_> = p.macros[0].steps.iter().map(|s| format!("{s:?}")).collect();
            s.sort();
            s
        };
        for _ in 0..2 {
            h.button(pos2(x, r.center().y), true);
            h.button(pos2(x, r.center().y), false);
        }
        h.key(Key::Escape, Modifiers::NONE);
        assert_eq!(sorted(&h.app.project), sorted(&before), "x={x}");
    }
}

#[test]
fn drop_on_blank_area_appends() {
    let mut h = Harness::new();
    h.click("블록");
    h.click("값 넣기");
    h.click("지우기");
    let blank = h.find("▼ 여기에 추가됩니다") + vec2(0.0, 300.0);
    let from = h.find("값 넣기: ");
    h.drag(from, blank);
    assert_eq!(h.titles(), ["지우기", "값 넣기"]);
    let from = h.find("정렬");
    h.drag(from, blank);
    assert_eq!(h.titles(), ["지우기", "값 넣기", "정렬"]);
    // 끄는 도중 Esc를 누르면 아무것도 바뀌지 않는다.
    let from = h.find("필터");
    h.button(from, true);
    h.frame(vec![Event::PointerMoved(from + vec2(40.0, 0.0))]);
    h.frame(vec![Event::PointerMoved(blank)]);
    h.key(Key::Escape, Modifiers::NONE);
    h.button(blank, false);
    assert_eq!(h.titles().len(), 3);
}

#[test]
fn template_card_click_adds_once() {
    let mut h = Harness::new();
    let p = h.rect("중복 행 제거").center();
    for _ in 0..2 {
        h.button(p, true);
        h.button(p, false);
    }
    h.frames(2);
    assert_eq!(h.app.project.macros.len(), 1);
    assert_eq!(h.app.project.name, "중복 행 제거");
}

fn new_release() -> update::Release {
    let asset = |name: &str| update::Asset { name: name.into(), size: 14_000_000, sha256: "0".repeat(64) };
    update::Release {
        version: "9.9.9".into(),
        notes: vec!["새 버전이 나오면 알려 줍니다.".into(), "새 템플릿을 더했습니다.".into()],
        setup: asset("setup.exe"),
        portable: asset("app.exe"),
    }
}

#[test]
fn update_check_is_quiet_unless_asked() {
    let mut h = Harness::new();
    let check = |h: &mut Harness, r| {
        let (tx, rx) = channel();
        h.app.checking = Some(rx);
        tx.send(r).unwrap();
        h.frames(3);
    };
    // 저절로 확인할 때는 인터넷이 끊겼거나 새 버전이 없으면 아무것도 보이지 않는다.
    for r in [Err("연결 실패".to_string()), Ok(None)] {
        check(&mut h, r);
        assert!(h.app.dialog.is_none() && h.app.toasts.is_empty());
        assert!(!h.nodes.iter().any(|(l, _)| l == "업데이트"));
    }
    check(&mut h, Ok(Some(new_release())));
    assert!(h.app.dialog.is_none());
    h.click("업데이트");
    h.find("새 버전 9.9.9");
    h.find("지금 업데이트");
    h.click("앱을 켤 때 새 버전 확인");
    assert!(h.app.settings.skip_update_check);
    h.app.check_updates(false);
    assert!(h.app.checking.is_none(), "끄면 저절로 확인하지 않는다");
    h.click("닫기");
    assert!(h.app.dialog.is_none());
    // 직접 확인하면 결과를 알려 준다.
    h.app.dialog = Some(Dialog::Update(UpdateDialog { state: UpdateState::Checking, progress: Default::default() }));
    check(&mut h, Err("연결 실패".into()));
    h.find("연결 실패");
    h.find("다시 시도");
}

#[test]
fn update_asks_before_dropping_unsaved_work() {
    let mut h = Harness::new();
    h.app.add_template(0);
    let (tx, rx) = channel();
    h.app.busy = Some(Job { label: "", rx });
    h.app.dialog = Some(Dialog::Update(UpdateDialog { state: UpdateState::Available, progress: Default::default() }));
    h.app.release = Some(new_release());
    h.frames(2);
    h.find("취소");
    tx.send(Msg::Downloaded(Ok(PathBuf::from("없는-파일.exe")))).unwrap();
    h.frames(3);
    assert!(matches!(h.app.dialog, Some(Dialog::Discard(Pending::Update(_)))));
    // 설치를 시작하지 못하면 앱과 작업은 그대로 남고, 닫을 때 다시 묻는다.
    h.click("저장하지 않고 계속");
    assert!(h.app.dirty() && !h.app.steps().is_empty());
    assert!(h.app.toasts.iter().any(|(t, _, _)| *t == Toast::Error));
}

/// 마우스를 쓰는 모습을 그림으로 남긴다: `EXMACRO_SHOTS=<폴더> cargo test --bin exmacro shots -- --ignored`
#[test]
#[ignore = "그림을 눈으로 볼 때만 쓴다"]
fn shots() {
    let dir = PathBuf::from(std::env::var_os("EXMACRO_SHOTS").expect("EXMACRO_SHOTS 폴더가 필요합니다"));
    for (name, dark) in [("light", false), ("dark", true)] {
        let mut h = Harness::new();
        h.size = vec2(1040.0, 640.0);
        theme::apply(&h.ctx, dark);
        h.app.add_template(6);
        h.app.toasts.clear();
        h.frames(4);
        let p = h.find("정렬: ");
        h.hover(p);
        h.save_bmp(&dir.join(format!("{name}-hover.bmp")));
        h.right_click("정렬: ");
        let p = h.find("블록 복제");
        h.hover(p);
        h.save_bmp(&dir.join(format!("{name}-menu.bmp")));
        h.key(Key::Escape, Modifiers::NONE);
        h.click("블록");
        let (from, to) = (h.find("찾아 바꾸기"), h.find("정렬: ") + vec2(0.0, 12.0));
        h.button(from, true);
        h.frame(vec![Event::PointerMoved(from + vec2(30.0, 0.0))]);
        h.frame(vec![Event::PointerMoved(to)]);
        h.frames(2);
        h.save_bmp(&dir.join(format!("{name}-drag.bmp")));
        h.button(to, false);
        h.app.release = Some(new_release());
        h.app.dialog = Some(Dialog::Update(UpdateDialog { state: UpdateState::Available, progress: Default::default() }));
        h.frames(4);
        h.save_bmp(&dir.join(format!("{name}-update.bmp")));
    }
}
