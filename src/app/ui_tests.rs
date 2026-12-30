//! 창 없이 화면을 돌려 마우스·키보드 조작을 확인한다.

use super::*;
use egui::{Event, PointerButton, Pos2, RawInput, Rect, pos2, vec2};
use std::collections::HashMap;

struct Harness {
    ctx: egui::Context,
    app: App,
    time: f64,
    size: egui::Vec2,
    /// (접근성 이름, 화면 위치)
    nodes: Vec<(String, Rect)>,
    cursor: egui::CursorIcon,
    /// 마지막으로 복사한 글자
    copied: Option<String>,
    /// 글꼴과 그림의 (크기, 색)
    textures: HashMap<egui::TextureId, ([usize; 2], Vec<egui::Color32>)>,
    shapes: Vec<egui::epaint::ClippedShape>,
}

impl Harness {
    fn new() -> Self {
        let ctx = egui::Context::default();
        ctx.enable_accesskit();
        let app = App::new(&ctx, &[], Settings::default());
        let mut h = Harness { ctx, app, time: 0.0, size: vec2(1360.0, 1700.0), nodes: vec![], cursor: Default::default(), copied: None, textures: HashMap::new(), shapes: vec![] };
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
        for c in &out.platform_output.commands {
            if let egui::OutputCommand::CopyText(t) = c {
                self.copied = Some(t.clone());
            }
        }
        for (id, d) in out.textures_delta.set.iter().flat_map(|(id, all)| all.iter().map(move |d| (*id, d))) {
            let egui::ImageData::Color(img) = &d.image;
            let [w, h] = img.resolution();
            match (d.pos, self.textures.get_mut(&id)) {
                (Some([x, y]), Some((size, px))) => {
                    for (i, row) in img.pixels().chunks(w).enumerate() {
                        let at = (y + i) * size[0] + x;
                        px[at..at + w].copy_from_slice(row);
                    }
                }
                _ => {
                    self.textures.insert(id, ([w, h], img.pixels().to_vec()));
                }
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

    /// 지금 화면을 BMP로 그린다(텍스처와 삼각형만 다루는 단순한 그리기).
    fn save_bmp(&mut self, path: &std::path::Path) {
        let (w, h) = (self.size.x as usize, self.size.y as usize);
        let mut buf = vec![[0f32; 3]; w * h];
        for p in self.ctx.tessellate(self.shapes.clone(), 1.0) {
            let egui::epaint::Primitive::Mesh(m) = p.primitive else { continue };
            let (size, font) = &self.textures[&m.texture_id];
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

    /// 같은 이름이 여럿이면 가장 아래에 있는 것을 누른다.
    fn click_last(&mut self, label: &str) {
        let p = self.nodes.iter().rfind(|(n, _)| n == label).unwrap().1.center();
        self.click_at(p);
    }

    /// 같은 이름이 여럿이면 가장 오른쪽(설정 화면)에 있는 것을 누른다.
    fn click_right(&mut self, label: &str) {
        let same = self.nodes.iter().filter(|(n, _)| n == label);
        let p = same.max_by(|a, b| a.1.left().total_cmp(&b.1.left())).unwrap().1.center();
        self.click_at(p);
    }

    fn click_at(&mut self, p: Pos2) {
        self.hover(p);
        self.button(p, true);
        self.button(p, false);
        self.frames(2);
    }

    /// `label` 위에서 아래로 굴린다.
    fn wheel_over(&mut self, label: &str, points: f32) {
        self.hover(self.find(label));
        let (delta, modifiers) = (vec2(0.0, -points), Modifiers::NONE);
        let (unit, phase, source) = (egui::MouseWheelUnit::Point, egui::TouchPhase::Move, egui::MouseWheelSource::Wheel);
        self.frame(vec![Event::MouseWheel { unit, delta, phase, source, modifiers }]);
        self.frames(20);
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

/// 가장 작은 창에서도 매크로와 블록의 단추가 오른쪽 설정 화면에 가려지지 않는다.
#[test]
fn center_fits_minimum_window() {
    let mut h = Harness::new();
    h.size = vec2(1040.0, 600.0);
    h.app.use_template(17);
    h.app.use_template(6);
    h.app.toasts.clear();
    h.frames(4);
    h.click("정렬: ");
    let edge = h.rect("기준 열").left();
    for n in ["▶ 시험 실행", "매크로 메뉴", "블록 메뉴"] {
        let r = h.rect(n);
        assert!(r.right() < edge && r.width() > 10.0, "{n}: {r:?} {edge}");
    }
}

/// 가장 작은 창에서도 대화상자의 제목과 닫는 단추가 보이고, 내용이 길면 스크롤된다.
#[test]
fn dialogs_fit_minimum_window() {
    let mut h = Harness::new();
    h.size = vec2(1040.0, 600.0);
    h.app.use_template(6);
    h.app.project.google.sheet_url = "https://example.com".into();
    let mut r = new_release();
    r.notes = (0..40).map(|i| format!("{i}번째로 바뀐 점은 창의 너비보다 훨씬 길어서 두 줄로 나뉘어 보일 만큼 자세하게 적은 설명입니다")).collect();
    h.app.release = Some(r);
    for (open, title, close) in [
        (App::open_excel_dialog as fn(&mut App), "엑셀에 적용", "취소"),
        (|a: &mut App| a.dialog = Some(Dialog::Help), "빠른 사용법", "닫기"),
        (|a: &mut App| a.dialog = Some(Dialog::Mcp), "AI 연결 (MCP)", "닫기"),
        (|a: &mut App| a.dialog = Some(Dialog::Google(Default::default())), "구글시트에 적용", "닫기"),
        (|a: &mut App| a.dialog = Some(Dialog::Discard(Pending::New)), "저장하지 않은 내용이 있습니다", "취소"),
        (|a: &mut App| a.dialog = Some(Dialog::Update(UpdateDialog { state: UpdateState::Available, progress: Default::default() })), "업데이트", "닫기"),
        (App::open_trial_dialog, "시험 실행", "취소"),
    ] {
        h.app.dialog = None;
        h.frames(2);
        open(&mut h.app);
        h.frames(4);
        let seen = |n: &str| h.nodes.iter().filter(|(l, _)| l == n).map(|(_, r)| *r).collect::<Vec<_>>();
        let middle = |r: &Rect| (r.center().x - 520.0).abs() < 290.0 && r.width() > 10.0;
        for n in [title, close] {
            let at: Vec<Rect> = seen(n).into_iter().filter(middle).collect();
            assert!(at.iter().any(|r| r.top() >= 12.0 && r.bottom() <= 588.0), "{title}의 '{n}': {at:?}");
        }
    }
    // 작은 대화상자 뒤에 연 것도 창이 넉넉하면 스크롤 없이 다 보인다.
    h.size = vec2(1360.0, 860.0);
    for d in [Dialog::Discard(Pending::New), Dialog::Help] {
        h.app.dialog = Some(d);
        h.frames(4);
    }
    let last = h.rect("블록: Ctrl+C 복사");
    assert!(last.bottom() < h.rect("닫기").top(), "{last:?}");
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
        (App::open_trial_dialog, "원본은 바꾸지 않습니다."),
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
    let offers = |h: &Harness| h.nodes.iter().any(|(l, _)| l.starts_with("선택한 열 "));
    assert!(offers(&h), "표의 마지막 행까지 골랐다");
    h.app.pick = Some((2, 2, 3, 4));
    h.frames(2);
    assert!(!offers(&h), "표의 일부만 골랐다");
}

/// 합계 줄까지 끌어서 고르면 끝 행을 뺀 범위를 권하고, 그대로 넣으면 알린다.
#[test]
fn picking_a_whole_table_offers_an_open_range() {
    let mut h = Harness::new();
    let mut p = my_file();
    p.sheets[1].rows.push(["합계", "", "", "6", ""].map(String::from).to_vec());
    p.sheets[1].total_rows += 1;
    h.app.preview = Some(p);
    (h.app.sheet, h.app.sheet_chosen) = (1, true);
    h.app.project.macros[0].steps = vec![Action::RangeStat { name: "합".into(), func: AggFunc::Sum, target: Target::cur("A1:A2") }.into()];
    h.app.selected = Some(Loc::top(0));
    h.app.pick = Some((4, 4, 4, 7));
    h.frames(3);
    h.click("선택 영역 D4:D7");
    let warn = "범위에 맨 아래의 '합계' 줄(7행)까지 들어 있어 데이터로 다룹니다. D4:D처럼 적으면 그 줄을 뺍니다";
    h.find(warn);
    // 블록이 많아 경고가 보이지 않아도, 적용하기 전에 알 수 있다.
    h.app.selected = None;
    h.frames(2);
    h.find("확인할 점 1개");
    h.click("확인할 블록 보기");
    assert_eq!(h.app.selected, Some(Loc::top(0)));
    h.app.open_excel_dialog();
    h.frames(4);
    h.find("확인할 점이 1개 있습니다. 그대로 적용할 수도 있습니다.");
    h.click_last("확인할 블록 보기");
    assert!(h.app.dialog.is_none());
    h.click("선택한 열 D4:D");
    h.frames(2);
    assert!(h.app.code[0].contains("EX_Data(ws, \"D4:D\")") && h.app.issues.is_empty(), "{:?}", h.app.issues);
    // 가운데에 소계가 있는 다른 시트를 보면 그 시트로 다시 검사한다.
    h.app.preview.as_mut().unwrap().sheets[0].rows.insert(2, ["소계", "", "1250000"].map(String::from).to_vec());
    h.app.sheet = 0;
    h.app.project.macros[0].steps = vec![Action::Sort { target: Target::cur("*"), column: "C".into(), ascending: true, then: vec![], header: true }.into()];
    h.frames(2);
    assert!(h.app.issues.len() == 1 && h.app.issues[0].text.starts_with("'단가표 2026' 시트의 표 가운데(3행)에 '소계' 줄이"), "{:?}", h.app.issues);
    // 제목이 3행에 있는 시트에서 *를 쓰면 표 위의 글까지 섞인다. '전체 데이터'는 표만 고른다.
    h.app.sheet = 1;
    h.app.selected = Some(Loc::top(0));
    h.frames(2);
    assert!(h.app.issues.len() == 1 && h.app.issues[0].text.contains("열 제목은 3행에 있는데") && h.app.issues[0].text.contains("A3:E처럼"), "{:?}", h.app.issues);
    h.click("전체 데이터");
    assert!(matches!(&h.app.steps()[0].action, Action::Sort { target, .. } if target.range == "A3:E") && h.app.issues.is_empty(), "{:?}", h.app.issues);
}

/// Excel처럼 칸을 고르고 블록을 누르면 그 열과 표에 맞춰 들어간다.
#[test]
fn new_blocks_follow_the_picked_cells() {
    let mut h = Harness::new();
    h.app.preview = Some(my_file());
    (h.app.sheet, h.app.sheet_chosen) = (1, true);
    h.click("블록");
    let summary = |h: &Harness| h.app.steps().last().map(|s| s.action.summary()).unwrap();
    h.click("정렬");
    assert_eq!(summary(&h), "A3:E을(를) A열 오름차순", "고르지 않으면 날짜 열을 짐작한다");
    // 열 문자를 누르면 제목 아래부터 고른다.
    h.click("D");
    assert_eq!(h.app.pick.map(grid::pick_text).as_deref(), Some("D4:D"));
    h.app.search = "통계".into();
    h.frames(2);
    h.click("범위 통계 구하기");
    h.app.search.clear();
    h.frames(2);
    assert_eq!(summary(&h), "합계 = D4:D의 합계");
    h.click("보류");
    h.click("조건에 맞는 행 옮기기·지우기");
    assert_eq!(summary(&h), "A3:E에서 E열이 \"보류\" 같음 → \"보류\" 시트에 복사");
    // 끌어다 놓아도 같다.
    let (from, to) = (h.find("필터"), h.find("정렬: ") - vec2(0.0, 12.0));
    h.drag(from, to);
    assert_eq!(h.app.steps()[0].action.summary(), "A3:E에서 E열이 \"보류\" 같음");
    assert!(!validate::has_errors(&h.app.issues), "{:?}", h.app.issues);
    // 앞의 블록이 시트를 옮겼으면, 고른 칸이 있는 시트의 이름을 적는다.
    h.app.project.macros[0].steps = vec![Action::ActivateSheet { sheet: SheetRef::named("단가표 2026") }.into()];
    h.app.cursor = Loc::top(1);
    h.frames(2);
    h.click("서식 지정");
    assert_eq!(summary(&h), "주문 내역!E5: 굵게");
}

/// 지적받은 점은 블록 아래의 단추로 바로 고친다.
#[test]
fn warnings_are_fixed_with_one_click() {
    let mut h = Harness::new();
    h.app.preview = Some(typed_file());
    (h.app.sheet, h.app.sheet_chosen) = (1, true);
    h.app.project.macros[0].steps = vec![Action::Sort { target: Target::cur("*"), column: "A".into(), ascending: true, then: vec![], header: true }.into()];
    h.frames(3);
    assert_eq!(h.app.issues.len(), 2, "{:?}", h.app.issues);
    h.click("A3:E 범위로 바꾸기");
    h.click("앞에 '날짜로 변환' 넣기");
    assert!(h.app.issues.is_empty(), "{:?}", h.app.issues);
    let steps: Vec<String> = h.app.steps().iter().map(|s| s.action.summary()).collect();
    assert_eq!(steps, ["A4:A: 날짜로 변환", "A3:E을(를) A열 오름차순"]);
    assert_eq!(h.app.selected, Some(Loc::top(1)), "고치던 블록이 그대로 골라져 있다");
    // 단추 하나가 되돌리기 한 단계다.
    h.key(Key::Z, Modifiers::CTRL);
    assert_eq!(h.titles(), ["정렬"]);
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

/// 위에 표 이름이 있고 열 이름과 순서가 샘플과 다른 파일
fn my_file() -> Preview {
    let sheet = |name: &str, rows: &[&[&str]]| {
        let rows: Vec<Vec<String>> = rows.iter().map(|r| r.iter().map(|t| t.to_string()).collect()).collect();
        let total_cols = rows.iter().map(Vec::len).max().unwrap_or(0);
        preview::SheetPreview { name: name.into(), total_rows: rows.len(), total_cols, rows, ..Default::default() }
    };
    let orders = sheet(
        "주문 내역",
        &[
            &["2026년 주문 내역", "", "", "", ""],
            &["", "", "", "", ""],
            &["주문일", "담당자", "품번", "주문 수량", "처리 상황"],
            &["2026-03-02", "김하늘", "P100", "3", "완료"],
            &["2026-03-03", "이바다", "P200", "1", "보류"],
            &["2026-03-04", "김하늘", "P300", "2", "완료"],
        ],
    );
    let goods = sheet("단가표 2026", &[&["품번", "제품명", "단가"], &["P100", "노트북", "1250000"], &["P200", "마우스", "25000"]]);
    let empty = sheet("집계", &[&["이전 내용"]]);
    Preview { path: PathBuf::from("C:/업무/주문.xlsx"), sheets: vec![goods, orders, empty] }
}

#[test]
fn template_is_fitted_to_the_connected_file() {
    let mut h = Harness::new();
    h.app.preview = Some(my_file());
    (h.app.sheet, h.app.sheet_chosen) = (1, true);
    h.frames(2);
    let at = |h: &Harness, id: &str| h.app.templates.iter().position(|t| t.id == id).unwrap();

    // 고른 열이 맞는지 보여 주고, 다른 열로 바꿀 수 있다.
    let split = at(&h, "05_split_sheets");
    h.app.use_template(split);
    h.frames(3);
    h.find("열 제목이 있는 행");
    h.click("B  담당자");
    h.click("C  품번");
    h.click("추가");
    assert!(h.app.dialog.is_none());
    let m = &h.app.project.macros[0];
    assert_eq!((m.name.as_str(), h.app.project.macros.len(), h.app.sheet), ("품번별 시트 나누기", 1, 1));
    assert!(m.steps.iter().any(|s| matches!(&s.action, Action::SplitByColumn { source, column, prefix }
        if source.range == "A3:E" && column == "C" && prefix == "품번_")));
    assert!(!validate::has_errors(&h.app.issues), "{:?}", h.app.issues);
    assert_eq!(h.app.unfitted(), None);

    // 시트 둘을 쓰는 템플릿: 제목 행이 서로 다르다.
    let lookup = at(&h, "11_vlookup");
    h.app.use_template(lookup);
    h.frames(3);
    h.find("'주문 내역'의 제목 행");
    h.find("'단가표 2026'의 제목 행");
    // 여러 열을 고르는 칸은 누를 때마다 닫히지 않는다.
    h.click("B  제품명, C  단가");
    h.click_last("B  제품명");
    h.click_last("C  단가");
    h.click_last("C  단가");
    h.key(Key::Escape, Modifiers::NONE);
    h.click("추가");
    let code = &h.app.code[0];
    assert_eq!(h.app.project.macros.len(), 2);
    assert!(code.contains("INDEX('단가표 2026'!$C:$C,MATCH(TRIM($C4),'단가표 2026'!$A:$A,0))"), "{code}");
    assert!(!code.contains("'단가표 2026'!$B:$B") && code.contains("=IFERROR(D4*F4,0)"), "{code}");

    // 이미 있는 시트를 지우고 새로 채우는 매크로는 미리 알린다.
    let cross = at(&h, "14_monthly_crosstab");
    h.app.preview.as_mut().unwrap().sheets[2].name = "월별집계".into();
    h.app.use_template(cross);
    h.frames(3);
    h.find("이미 있는 '월별집계' 시트는 실행하면 내용을 지우고 새로 채웁니다.");
    h.click("맞추지 않고 추가");
    assert!(h.app.unfitted().is_some() && h.app.issues.iter().any(|i| i.text.contains("지출")));
}

/// 열이 40개이고 상태가 45가지인 표
fn wide_file() -> Preview {
    let cell = |r: usize, c: usize| match (r, c) {
        (0, 2) => "상태".to_string(),
        (0, _) => format!("항목{c}"),
        (_, 2) => format!("상태{:02}{{x}}", (r - 1) % 45),
        _ => (r * c).to_string(),
    };
    let rows: Vec<Vec<String>> = (0..=90).map(|r| (1..=40).map(|c| cell(r, c)).collect()).collect();
    let sheet = preview::SheetPreview { name: "주문".into(), total_rows: rows.len(), total_cols: 40, rows, ..Default::default() };
    Preview { path: PathBuf::from("C:/업무/주문.xlsx"), sheets: vec![sheet] }
}

/// 열이나 값이 많아도 목록이 창 밖으로 잘리지 않고, 굴려서 끝까지 고를 수 있다.
#[test]
fn long_menus_scroll() {
    let mut h = Harness::new();
    h.size = vec2(1360.0, 760.0);
    h.app.preview = Some(wide_file());
    let action = Action::Filter { target: Target::cur("*"), column: "A".into(), op: CmpOp::Eq, value: "1".into(), rest: More::default() };
    h.app.project.macros[0].steps = vec![action.into()];
    h.app.selected = Some(Loc::top(0));
    h.frames(3);
    let filter = |h: &Harness| match &h.app.steps()[0].action {
        Action::Filter { column, value, .. } => (column.clone(), value.clone()),
        a => panic!("{a:?}"),
    };
    h.click("열 선택");
    h.wheel_over("A  항목1", 3000.0);
    assert!(h.rect("AN  항목40").bottom() < 760.0);
    h.click("AN  항목40");
    assert_eq!(filter(&h).0, "AN");
    h.click("열 선택");
    h.wheel_over("AN  항목40", -3000.0);
    h.click("B  상태");
    h.click("있는 값에서 선택");
    h.wheel_over("상태00{x}", 3000.0);
    h.click("상태44{x}");
    // 중괄호가 든 값은 변수로 읽지 않게 넣는다.
    assert_eq!(filter(&h), ("B".into(), "상태44{{x}}".into()));
    assert!(h.app.issues.is_empty(), "{:?}", h.app.issues);
}

/// `my_file`의 주문 표 옆에, 빈 열을 두고 더 긴 목표 표가 있는 파일
fn two_table_file() -> Preview {
    let mut p = my_file();
    let s = &mut p.sheets[1];
    s.rows.resize(12, vec![String::new(); 5]);
    for (r, row) in s.rows.iter_mut().enumerate() {
        row.push(String::new());
        row.extend(match r {
            0 | 1 => [String::new(), String::new()],
            2 => ["지점".into(), "목표액".into()],
            _ => [["서울", "부산"][r % 2].into(), format!("{r}00")],
        });
    }
    (s.total_rows, s.total_cols) = (12, 8);
    p
}

/// 표가 나란히 있으면 어느 표를 쓸지 고르고, 쓰지 않는 표는 건드리지 않는다고 알린다.
#[test]
fn one_of_the_tables_side_by_side_is_used() {
    let mut h = Harness::new();
    h.size.x = 1900.0; // 표의 오른쪽 열까지 보이게
    h.app.preview = Some(two_table_file());
    (h.app.sheet, h.app.sheet_chosen) = (1, true);
    h.click("블록");
    h.click("정렬");
    let summary = |h: &Harness| h.app.steps().last().map(|s| s.action.summary()).unwrap();
    assert_eq!(summary(&h), "A3:E을(를) A열 오름차순");
    h.find("나란히 있는 G:H열은 다른 표로 보고 건드리지 않습니다.");
    // 고른 칸이 든 표에 맞춘다.
    h.click("300");
    h.click_last("정렬");
    assert_eq!(summary(&h), "G3:H을(를) H열 오름차순");
    // 두 표를 함께 담은 범위는 알리고, 단추로 고친다.
    h.app.project.macros[0].steps = vec![Action::Sort { target: Target::cur("A3:H"), column: "A".into(), ascending: true, then: vec![], header: true }.into()];
    h.frames(3);
    h.click("A3:E 범위로 바꾸기");
    assert_eq!((summary(&h).as_str(), h.app.issues.len()), ("A3:E을(를) A열 오름차순", 0));

    h.app.pick = None;
    let split = h.app.templates.iter().position(|t| t.id == "05_split_sheets").unwrap();
    h.app.use_template(split);
    h.frames(3);
    h.find("쓸 표");
    h.find("'주문 내역' 시트의 G:H열은 옆에 있는 다른 표로 보고 뺐습니다.");
    const PICK: &str = "이 시트에는 표가 나란히 있습니다. 고르지 않은 표는 건드리지 않습니다";
    h.click(PICK);
    h.find("A~E열: 주문일, 담당자, 품번, 주문 수량…");
    h.click("G~H열: 지점, 목표액");
    h.find("'주문 내역' 시트의 A:E열은 옆에 있는 다른 표로 보고 뺐습니다.");
    h.find("G  지점");
    h.click("추가");
    let source = |h: &Harness| h.app.steps().iter().find_map(|s| if let Action::SplitByColumn { source, .. } = &s.action { Some(source.range.clone()) } else { None });
    assert_eq!(source(&h).as_deref(), Some("G3:H"));
    // 고른 표를 기억한다.
    h.app.use_template(split);
    h.frames(3);
    h.find("G  지점");
    h.click("취소");
    // 표에서 칸을 골라 두었으면 그 칸이 든 표를 쓴다.
    h.click("이바다");
    h.app.use_template(split);
    h.frames(3);
    h.find("B  담당자");
}

/// `my_file`의 날짜가 글자로 저장된 파일
fn typed_file() -> Preview {
    let mut p = my_file();
    let s = &mut p.sheets[1];
    for (r, day) in [(3, "2026.3.2"), (4, "2026.3.3"), (5, "2026.3.4")] {
        s.rows[r][0] = day.into();
        s.typed.insert((r, 0));
    }
    p
}

/// 글자로 저장된 날짜는 표에 표시하고, 템플릿이 먼저 바꾼다고 알린다.
#[test]
fn values_stored_as_text_are_pointed_out() {
    let mut h = Harness::new();
    h.app.preview = Some(typed_file());
    (h.app.sheet, h.app.sheet_chosen) = (1, true);
    h.frames(3);
    let p = h.find("2026.3.3");
    h.hover(p);
    h.frames(60);
    h.find("글자로 저장된 날짜입니다. '글자 다듬기' 블록의 '날짜로 변환'으로 바꾸면 계산과 정렬이 맞습니다.");
    let i = h.app.templates.iter().position(|t| t.id == "14_monthly_crosstab").unwrap();
    h.app.use_template(i);
    h.frames(3);
    h.find("글자로 저장된 값이 있어 먼저 바꿉니다: 주문일(A열) → 날짜");
    h.click("추가");
    assert!(matches!(&h.app.steps()[1].action, Action::TextTransform { target, op: TextOp::ToDate } if target.range == "A4:A"));
    assert!(h.app.code[0].contains("EX_ToDates EX_Range(EX_Sheet(wb, \"주문 내역\"), \"A4:A\")"), "{}", h.app.code[0]);
}

/// 수식을 몰라도 열만 골라 계산을 넣고, 앞의 계산이 만든 열을 이어서 쓴다.
#[test]
fn calculations_are_added_to_the_current_macro() {
    let mut h = Harness::new();
    h.app.preview = Some(my_file());
    (h.app.sheet, h.app.sheet_chosen) = (1, true);
    h.click("계산");
    h.click("두 열 곱하기");
    h.find("고른 열을 계산하는 수식을 넣습니다.");
    h.find("골라야 할 항목: 곱할 둘째 열");
    h.click("(골라 주세요)");
    h.click_last("D  주문 수량");
    h.click("추가");
    let formulas = |h: &Harness| -> Vec<String> {
        let one = |s: &Step| if let Action::SetFormula { target, .. } = &s.action { Some(target.range.clone()) } else { None };
        h.app.steps().iter().filter_map(one).collect()
    };
    assert_eq!((h.app.project.macros[0].name.as_str(), h.app.sheet), ("두 열 곱하기", 1));
    assert_eq!((h.titles().as_slice(), formulas(&h)), (["수식 넣기"].as_slice(), vec!["F4:F".to_string()]));

    // 이어서 넣으면 새로 만든 '금액' 열을 고르고 그 옆 열에 넣는다.
    h.click("누적 합계 구하기");
    h.find("F  금액");
    h.find("G  (빈 열)");
    h.click("추가");
    assert_eq!((h.app.project.macros[0].name.as_str(), h.app.project.macros.len()), ("두 열 곱하기", 1));
    assert_eq!(formulas(&h), ["F4:F", "G4:G"]);
    assert!(!validate::has_errors(&h.app.issues), "{:?}", h.app.issues);
    // 한 번에 되돌린다.
    h.key(Key::Z, Modifiers::CTRL);
    assert_eq!(formulas(&h), ["F4:F"]);

    // 이미 값이 있는 열을 고르면 알린다.
    h.click("순번 매기기");
    h.click("G  (빈 열)");
    h.click("C  품번");
    h.find("값이 있는 열입니다. 실행하면 수식으로 바뀝니다: 품번(C열)");
    h.click("취소");
    assert_eq!(formulas(&h), ["F4:F"]);
}

/// 파일이 없어도 열을 글자로 골라 넣고, 행마다 되풀이하는 블록 안에는 넣지 않는다.
#[test]
fn calculations_work_without_a_file() {
    let mut h = Harness::new();
    h.click("블록");
    h.click("각 행마다 반복");
    h.click("값 넣기");
    h.click("계산");
    let (from, to) = (h.find("날짜에서 연월·요일 뽑기"), h.find("값 넣기: ") + vec2(0.0, 12.0));
    h.drag(from, to);
    h.find("파일을 연결하면 열 제목을 보고 저절로 골라 줍니다.");
    h.find("골라야 할 항목: 날짜 열, 결과를 적을 열");
    h.click("(골라 주세요)");
    h.click("C");
    h.click("(골라 주세요)");
    h.click("D");
    h.click("연월");
    h.click("요일");
    h.click("추가");
    assert_eq!(h.titles(), ["각 행마다 반복", "수식 넣기"]);
    assert_eq!(h.app.project.macros[0].name, "매크로1", "이미 쓰던 매크로의 이름은 그대로 둔다");
    assert!(h.app.code[0].contains("CHOOSE(WEEKDAY(C2),"), "{}", h.app.code[0]);

    // 찾을 때는 템플릿, 계산, 블록을 함께 보여 준다.
    h.app.search = "부가세".into();
    h.frames(3);
    h.find("계산 · 숫자");
    h.find("부가세와 합계금액 구하기");
}

/// 합치지 않을 시트는 목록에서 여러 개를 골라 넣고 뺀다.
#[test]
fn sheets_to_leave_out_are_picked_from_a_list() {
    let mut h = Harness::new();
    h.app.preview = Some(my_file());
    h.app.project.macros[0].steps = vec![Action::MergeSheets { dest: "통합".into(), header: true, start_row: 1, exclude: String::new() }.into()];
    h.app.selected = Some(Loc::top(0));
    h.frames(3);
    let exclude = |h: &Harness| match &h.app.steps()[0].action {
        Action::MergeSheets { exclude, .. } => exclude.clone(),
        _ => unreachable!(),
    };
    h.click("선택");
    h.click_right("집계");
    h.click_right("단가표 2026");
    assert_eq!(exclude(&h), "집계, 단가표 2026");
    h.click_right("집계");
    assert_eq!(exclude(&h), "단가표 2026");

    // 템플릿으로 넣으면 모양이 다른 시트를 미리 빼 둔다.
    h.key(Key::Escape, Modifiers::NONE);
    let mut p = my_file();
    p.sheets.insert(0, p.sheets[1].clone());
    p.sheets[0].name = "1월".into();
    h.app.preview = Some(p);
    let i = h.app.templates.iter().position(|t| t.id == "04_merge_sheets").unwrap();
    h.app.use_template(i);
    h.frames(3);
    h.find("단가표 2026, 집계");
    h.find("열 제목이 있는 행");
    h.click("추가");
    assert_eq!(exclude(&h), "단가표 2026, 집계");
    assert!(h.app.code[0].contains("EX_MergeSheets wb, \"통합\", True, 3, Array(\"단가표 2026\", \"집계\")"), "{}", h.app.code[0]);
}

/// 템플릿을 두 번 눌러도 대화상자가 바로 닫히지 않고, Esc로는 닫힌다.
#[test]
fn double_click_keeps_the_fit_dialog() {
    let mut h = Harness::new();
    h.app.preview = Some(my_file());
    h.frames(2);
    let p = h.find("매크로로 추가");
    for _ in 0..2 {
        h.button(p, true);
        h.button(p, false);
    }
    h.frames(3);
    assert!(matches!(h.app.dialog, Some(Dialog::Fit(_))));
    h.key(Key::Escape, Modifiers::NONE);
    h.frames(2);
    assert!(h.app.dialog.is_none() && h.app.steps().is_empty());
}

#[test]
fn fitting_asks_for_what_it_cannot_guess() {
    let mut h = Harness::new();
    let mut p = my_file();
    p.sheets[1].rows[3..].iter_mut().for_each(|r| r[4] = "보냄".into());
    h.app.preview = Some(p);
    (h.app.sheet, h.app.sheet_chosen) = (1, true);
    let i = h.app.templates.iter().position(|t| t.id == "17_move_done_rows").unwrap();
    h.app.use_template(i);
    h.frames(3);
    h.find("골라야 할 항목: 옮길 행의 값");
    h.click("추가");
    assert!(h.app.dialog.is_some(), "고르기 전에는 넣지 않는다");
    h.click("선택");
    h.click("보냄");
    h.click("추가");
    assert!(h.app.dialog.is_none());
    assert!(matches!(&h.app.steps()[0].action, Action::MatchRows { column, value, dest, .. } if column == "E" && value == "보냄" && dest == "보냄"));
}

#[test]
fn connecting_a_file_offers_to_fit() {
    let mut h = Harness::new();
    h.app.use_template(6);
    h.frames(2);
    h.find("내 엑셀 파일에 맞추기…");
    // 파일 고르는 창 대신 직접 연결한다.
    let t = h.app.templates[7];
    let path = std::env::temp_dir().join(format!("exmacro-ui-fit-{}.xlsm", std::process::id()));
    apply::new_workbook(&t.to_project(), &(t.sample)(), &path).unwrap();
    h.app.fit_next = Some(fitting::Next::Fit);
    h.app.connect(path.clone());
    while h.app.busy.is_some() {
        std::thread::sleep(Duration::from_millis(20));
        h.frames(1);
    }
    std::fs::remove_file(&path).unwrap();
    h.frames(3);
    h.click("C  품목");
    h.click("B  지점");
    h.click("맞추기");
    assert_eq!(h.app.project.macros.len(), 1, "새로 넣지 않고 지금 매크로를 바꾼다");
    assert_eq!(h.app.project.macros[0].name, "지점별 집계와 차트");
    assert!(!h.nodes.iter().any(|(n, _)| n == "내 파일에 맞추기"));
    h.key(Key::Z, Modifiers::CTRL);
    h.frames(2);
    assert_eq!(h.app.project.macros[0].name, "품목별 집계와 차트");
    h.find("내 파일에 맞추기");
}

/// 누를 수 있는 것 위에서는 손 모양, 글자 입력칸과 표에서는 그에 맞는 커서가 보인다.
#[test]
fn cursor_shows_what_is_clickable() {
    use egui::CursorIcon::{Cell, Default, PointingHand, Text};
    let mut h = Harness::new();
    let t = &h.app.templates[6];
    let path = std::env::temp_dir().join(format!("exmacro-cursor-{}.xlsm", std::process::id()));
    apply::new_workbook(&t.to_project(), &(t.sample)(), &path).unwrap();
    h.app.use_template(6);
    h.app.preview = Some(preview::load(&path).unwrap());
    std::fs::remove_file(&path).unwrap();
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

/// 블록은 앱 안팎의 클립보드로 옮기고, 글자를 고치는 중에는 건드리지 않는다.
#[test]
fn copy_cut_and_paste_blocks() {
    let mut h = Harness::new();
    h.click("블록");
    h.click("값 넣기");
    h.click("지우기");
    h.click("값 넣기: ");
    h.frame(vec![Event::Copy]);
    let copied = h.copied.clone().unwrap();
    assert!(copied.contains("set_value"), "{copied}");
    // 커서는 고른 블록 바로 뒤에 있다.
    h.frame(vec![Event::Paste(copied.clone())]);
    h.frames(2);
    assert_eq!(h.titles(), ["값 넣기", "값 넣기", "지우기"]);
    assert_eq!(h.app.selected, Some(Loc::top(1)));
    h.frame(vec![Event::Cut]);
    h.frames(2);
    assert_eq!(h.titles(), ["값 넣기", "지우기"]);
    h.key(Key::Z, Modifiers::CTRL);
    assert_eq!(h.titles().len(), 3);
    // 다른 매크로에도 붙여 넣는다.
    h.click("+ 매크로");
    assert_eq!(h.app.project.macros[1].name, "매크로2");
    h.frame(vec![Event::Paste(copied.clone())]);
    assert_eq!(h.titles(), ["값 넣기"]);
    // 블록이 아닌 글자는 알려 주기만 한다.
    h.frame(vec![Event::Paste("안녕하세요".into())]);
    assert_eq!(h.titles().len(), 1);
    // 이름을 고치는 중이면 글자로 다룬다.
    h.click("매크로2");
    let name = h.rect("이름");
    let at = pos2(name.right() + 60.0, name.center().y);
    h.button(at, true);
    h.button(at, false);
    h.frame(vec![Event::Paste("보고서".into())]);
    h.frames(1);
    assert!(h.app.project.macros[1].name.contains("보고서"));
    assert_eq!(h.titles().len(), 1);
}

#[test]
fn macro_menu_copies_and_removes() {
    let mut h = Harness::new();
    h.app.use_template(1);
    h.app.toasts.clear();
    h.frames(3);
    h.click("매크로 메뉴");
    h.click("매크로 복제");
    let names = |h: &Harness| h.app.project.macros.iter().map(|m| m.name.clone()).collect::<Vec<_>>();
    assert_eq!(names(&h), ["중복 행 제거", "중복 행 제거 사본1"]);
    assert_eq!((h.app.current, h.app.steps().len()), (1, h.app.project.macros[0].steps.len()));
    h.click("매크로 메뉴");
    h.click("매크로 삭제");
    assert_eq!(names(&h), ["중복 행 제거"]);
}

/// 제목을 몰라도 하려는 일로 찾고, 템플릿과 블록을 함께 보여 준다.
#[test]
fn search_finds_by_everyday_words() {
    let mut h = Harness::new();
    let has = |h: &Harness, n: &str| h.nodes.iter().any(|(l, _)| l == n);
    for (q, template, block) in [
        ("vlookup", "다른 표에서 값 찾아 채우기", "수식 넣기"),
        ("피벗", "품목별 집계와 차트", "항목별 집계"),
        ("취합", "폴더의 파일 합치기", "모든 시트 합치기"),
        ("중복행", "중복 행 제거", "중복 행 제거"),
        ("시트 나누기", "지점별 시트 나누기", "열 값별로 시트 나누기"),
    ] {
        h.app.search = q.into();
        h.frames(3);
        assert!(has(&h, template) && has(&h, block), "{q}");
        assert!(!has(&h, "표 서식 꾸미기"), "{q}");
    }
    h.app.search = "없는 말".into();
    h.frames(3);
    h.find("찾는 것이 없습니다.");
    // 템플릿 탭에서도 찾은 블록을 바로 넣는다.
    h.app.search = "피벗".into();
    h.frames(3);
    h.click("항목별 집계");
    assert_eq!(h.titles(), ["항목별 집계"]);
}

#[test]
fn jumps_to_the_first_error() {
    let mut h = Harness::new();
    h.app.project.macros[0].steps = vec![Action::Stop.into()];
    let bad = Action::Repeat { count: Value::num("2"), var: String::new(), body: vec![Action::DeleteSheet { name: String::new() }.into()] };
    h.app.project.macros.push(Macro { name: "둘째".into(), description: String::new(), steps: vec![Action::Stop.into(), bad.into()], ..Default::default() });
    h.frames(3);
    h.click("오류가 있는 블록 보기");
    assert_eq!((h.app.current, h.app.selected.clone()), (1, Some(Loc::top(1).child(0, 0))));
    // 적용 창에서도 바로 간다.
    h.app.go_macro(0);
    h.app.open_excel_dialog();
    h.frames(3);
    h.click_last("오류가 있는 블록 보기");
    assert!(h.app.dialog.is_none());
    assert_eq!(h.app.current, 1);
}

#[test]
fn excel_dialog_offers_a_run_button() {
    let mut h = Harness::new();
    h.app.use_template(1);
    let dir = exmacro::run::TempDir::new().unwrap();
    let path = dir.0.join("매출.xlsx");
    let sheets = ["1월", "2월"].map(|name| exmacro::sample::SampleSheet { name, rows: vec![cell("가", 1.0)] });
    std::fs::write(&path, exmacro::sample::build(&sheets).unwrap()).unwrap();
    h.app.preview = Some(preview::load(&path).unwrap());
    (h.app.sheet, h.app.sheet_chosen) = (1, true);
    h.app.open_excel_dialog();
    h.frames(3);
    if !exmacro::excel::is_installed() {
        assert!(!h.nodes.iter().any(|(n, _)| n.contains("실행 단추")));
        return;
    }
    let state = |h: &Harness| match &h.app.dialog {
        Some(Dialog::Excel(x)) => (x.button, x.button_sheet.clone()),
        _ => panic!("적용 창이 없음"),
    };
    // 보고 있던 시트를 먼저 권하고, 끄면 다음에도 끈 채로 연다.
    assert_eq!(state(&h), (true, "2월".to_string()));
    h.click("시트에 실행 단추(▶) 넣기");
    assert!(!state(&h).0 && h.app.settings.skip_button);
    h.click("취소");
    h.app.open_excel_dialog();
    assert!(!state(&h).0);
}

/// 고르지 않은 블록도 가리키면 단추가 나오고, 단추로 옮겨 가도 사라지지 않는다.
#[test]
fn hover_reveals_block_buttons() {
    let mut h = Harness::new();
    h.app.use_template(0);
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
    h.app.use_template(0);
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
    h.app.use_template(0);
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

fn cell(name: &str, n: f64) -> Vec<exmacro::sample::Cell> {
    // 시험에서만 쓰는 글자라 끝까지 남겨도 된다.
    vec![exmacro::sample::Cell::T(name.to_string().leak()), exmacro::sample::Cell::N(n)]
}

/// Excel 없이 만든 시험 결과. '표'는 한 행이 지워지고, '요약'이 새로 생기고, '임시'는 없어졌다.
fn fake_trial(a: &App) -> Box<trial::Trial> {
    use exmacro::sample::{SampleSheet, build};
    let dir = exmacro::run::TempDir::new().unwrap();
    let write = |name: &str, sheets: Vec<SampleSheet>| {
        let f = dir.0.join(name);
        std::fs::write(&f, build(&sheets).unwrap()).unwrap();
        f
    };
    let (kim, lee, park) = (cell("김하나", 10.0), cell("이두리", 20.0), cell("박세찬", 30.0));
    let before = write("실행 전.xlsx", vec![
        SampleSheet { name: "표", rows: vec![kim.clone(), lee, park.clone()] },
        SampleSheet { name: "임시", rows: vec![cell("지울 것", 1.0)] },
    ]);
    let output = write("매출 결과 120000.xlsx", vec![
        SampleSheet { name: "표", rows: vec![kim, park] },
        SampleSheet { name: "요약", rows: vec![cell("합계", 40.0)] },
    ]);
    let made = dir.0.join("보고서.pdf");
    std::fs::write(&made, "%PDF").unwrap();
    let event = exmacro::run::Event { macro_name: "정리".into(), kind: "message".into(), text: "1개 지웠습니다.".into() };
    let ran = exmacro::run::Ran { output, backup: None, files: vec![made], events: vec![event], notes: vec![] };
    let request = trial::Request { macro_index: a.current, data: trial::Data::Blank, start_sheet: None, inputs: vec![] };
    Box::new(trial::Trial::new(dir, "정리".into(), request, ran, &before).unwrap())
}

#[test]
fn trial_shows_what_changed() {
    let mut h = Harness::new();
    h.app.use_template(1);
    h.app.toasts.clear();
    let t = fake_trial(&h.app);
    let folder = t.ran.output.parent().unwrap().to_path_buf();
    let steps = h.app.steps().to_vec();
    h.app.tried(steps, Ok(t));
    h.frames(3);
    h.find("시험 결과");
    h.find("정리 · 빈 파일");
    h.find("1개 지웠습니다.");
    h.find("보고서.pdf");
    h.find("없어진 시트");
    // 지워진 행 때문에 달라진 칸만 표시한다.
    h.find("표 · 4칸 바뀜");
    let t = h.app.trial.as_ref().unwrap();
    assert!(!t.changes[0].shown.contains(&(1, 1)) && t.changes[0].shown.contains(&(1, 2)));
    assert_eq!(t.file_name(), "매출 결과.xlsx");
    assert!(!h.nodes.iter().any(|(n, _)| n == "이두리"));
    h.click("실행 전");
    h.find("이두리");
    // 같은 글자가 위쪽 알림에도 있어 아래쪽의 시트 탭을 누른다.
    h.click_last("임시");
    h.find("지울 것");
    // 결과에 없는 시트를 보고 있었으면 첫 시트로 돌아온다.
    h.click("결과");
    h.find("박세찬");
    h.click("요약 · 2칸 바뀜");
    h.find("합계");

    // 가장 작은 창에서도 단추가 가려지지 않는다.
    h.size = vec2(1040.0, 640.0);
    h.frames(4);
    let edge = h.rect("블록 설정").left();
    for n in ["닫기", "결과 저장…", "Excel에서 열기", "다시 실행", "모양"] {
        assert!(h.rect(n).right() < edge && h.rect(n).left() > 264.0, "{n}: {:?}", h.rect(n));
    }

    // 저장하면 매크로가 만든 파일도 함께 저장하고, 이름이 겹치면 멈춘다.
    let to = exmacro::run::TempDir::new().unwrap();
    let t = h.app.trial.as_ref().unwrap();
    t.save(&to.0.join("결과.xlsx")).unwrap();
    assert!(to.0.join("결과.xlsx").is_file() && to.0.join("보고서.pdf").is_file());
    assert!(t.save(&to.0.join("다른 이름.xlsx")).is_err() && !to.0.join("다른 이름.xlsx").exists());
    h.click("닫기");
    assert!(h.app.trial.is_none() && !folder.exists());
}

#[test]
fn trial_asks_where_to_run() {
    let mut h = Harness::new();
    h.app.use_template(1);
    let ask = Action::Ask { name: "기준일".into(), prompt: "언제까지의 자료인가요?".into(), default: "{오늘}".into() };
    h.app.project.macros[0].steps.insert(0, ask.into());
    h.app.toasts.clear();
    h.frames(2);
    let request = |h: &Harness| match &h.app.dialog {
        Some(Dialog::Trial(d)) => d.request.clone(),
        _ => panic!("시험 실행 창이 없음"),
    };
    // 템플릿으로 만든 매크로는 연습용 데이터를 먼저 권한다.
    h.click("▶ 시험 실행");
    assert_eq!(request(&h).data, trial::Data::Sample("02_remove_duplicates"));
    h.find("언제까지의 자료인가요?");
    h.click("빈 파일");
    assert_eq!(request(&h).data, trial::Data::Blank);
    h.click("취소");
    assert!(h.app.dialog.is_none());

    // 파일을 연결했으면 그 파일과 보고 있던 시트를 쓴다.
    let dir = exmacro::run::TempDir::new().unwrap();
    let path = dir.0.join("매출.xlsx");
    let sheets = ["1월", "2월"].map(|name| exmacro::sample::SampleSheet { name, rows: vec![cell("가", 1.0)] });
    std::fs::write(&path, exmacro::sample::build(&sheets).unwrap()).unwrap();
    h.app.preview = Some(preview::load(&path).unwrap());
    (h.app.sheet, h.app.sheet_chosen) = (1, true);
    h.key(Key::F5, Modifiers::NONE);
    h.find("연결한 파일: 매출.xlsx");
    let r = request(&h);
    assert_eq!((r.data, r.start_sheet.as_deref()), (trial::Data::File(path), Some("2월")));
    assert_eq!((r.inputs[0].name.as_str(), r.inputs[0].value.as_str()), ("기준일", "{오늘}"));
    h.click("취소");

    // 오류가 있으면 실행하지 않고 까닭을 알려 준다.
    h.app.project.macros[0].steps.push(Action::ActivateSheet { sheet: SheetRef::named("") }.into());
    h.frames(2);
    h.key(Key::F5, Modifiers::NONE);
    h.find("이 매크로에 고쳐야 할 오류가 있습니다.");
    h.key(Key::Enter, Modifiers::NONE);
    assert!(h.app.busy.is_none());
}

#[test]
fn failed_trial_points_to_the_block() {
    let mut h = Harness::new();
    h.size = vec2(1360.0, 700.0);
    let note = |i: usize| Step::from(Action::Note { text: format!("메모 {i}") });
    let inner = Action::Repeat { count: Value::num("2"), var: String::new(), body: vec![note(100), note(101)] };
    let mut steps: Vec<Step> = (0..40).map(note).collect();
    steps.push(inner.into());
    h.app.project.macros[0].steps = steps.clone();
    h.app.open_trial_dialog();
    h.frames(3);
    let failed = |at: &str| {
        let f = exmacro::run::Failed { macro_index: 0, macro_name: "매크로1".into(), at: at.into(), text: "시트가 없습니다".into() };
        Err(f.into())
    };
    h.app.tried(steps.clone(), failed("41 > 2"));
    h.frames(8);
    assert!(h.app.dialog.is_none());
    assert_eq!(h.app.selected, Some(Loc::top(40).child(0, 1)));
    // 목록 끝에 있던 블록이 보이는 곳으로 올라온다.
    let at = h.find("시험 실행이 여기에서 멈췄습니다: 시트가 없습니다");
    assert!(at.y > 100.0 && at.y < 690.0, "{at:?}");
    // 고치면 표시가 사라진다.
    h.app.project.macros[0].steps.remove(0);
    h.frames(3);
    assert!(!h.nodes.iter().any(|(n, _)| n.starts_with("시험 실행이 여기에서")));
    // 실행하는 동안 블록을 바꿨으면 엉뚱한 블록을 가리키지 않는다.
    h.app.selected = None;
    h.app.tried(steps, failed("3"));
    h.frames(2);
    assert!(h.app.selected.is_none() && h.app.failed.is_none());
    assert!(h.app.toasts.iter().any(|(_, t, _)| t.contains("3번 블록에서 실패")));
}

/// 템플릿마다 연습용 데이터로 실제 Excel에서 시험 실행한다.
#[test]
#[ignore = "Excel을 띄운다"]
fn trials_in_excel() {
    let all = templates::all_templates();
    let next = std::sync::atomic::AtomicUsize::new(0);
    std::thread::scope(|s| {
        for _ in 0..4 {
            s.spawn(|| {
                while let Some(t) = all.get(next.fetch_add(1, std::sync::atomic::Ordering::Relaxed)) {
                    let start = Instant::now();
                    let request = trial::Request { macro_index: 0, data: trial::Data::Sample(t.id), start_sheet: None, inputs: vec![] };
                    let r = trial::execute(&t.to_project(), request, Arc::default()).unwrap_or_else(|e| panic!("{}: {e:#}", t.name));
                    let count: Vec<usize> = r.changes.iter().map(|c| c.count).collect();
                    println!("{} {:.1}초 바뀐 칸 {count:?} 파일 {} 메시지 {}", t.id, start.elapsed().as_secs_f32(), r.ran.files.len(), r.ran.events.len());
                }
            });
        }
    });
}

/// CSV로 시험 실행하고, 결과를 저장한 뒤 닫으면 임시 폴더가 남지 않는다.
#[test]
#[ignore = "Excel을 띄운다"]
fn trial_of_a_csv_leaves_nothing_behind() {
    let dir = exmacro::run::TempDir::new().unwrap();
    let csv = dir.0.join("회원.csv");
    std::fs::write(&csv, "코드,이름\n007, 가 \n,\n123,나\n").unwrap();
    let request = trial::Request { macro_index: 0, data: trial::Data::File(csv), start_sheet: None, inputs: vec![] };
    let mut p = templates::all_templates()[2].to_project();
    p.macros[0].steps.truncate(2);
    let r = trial::execute(&p, request, Arc::default()).unwrap();
    assert_eq!(r.sheet, "회원");
    let made = r.ran.output.clone();
    // 'Excel에서 열기'를 누르면 결과가 읽기 전용이 된다.
    let mut lock = std::fs::metadata(&made).unwrap().permissions();
    lock.set_readonly(true);
    std::fs::set_permissions(&made, lock).unwrap();
    let saved = dir.0.join("저장.xlsx");
    r.save(&saved).unwrap();
    assert!(!std::fs::metadata(&saved).unwrap().permissions().readonly());
    let rows = preview::load(&saved).unwrap().sheets[0].rows.clone();
    assert_eq!(rows, [["코드", "이름"], ["007", "가"], ["123", "나"]]);
    drop(r);
    assert!(!made.exists() && !made.parent().unwrap().parent().unwrap().exists());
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
        h.app.use_template(6);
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
        h.app.dialog = Some(Dialog::Help);
        h.app.search = "피벗".into();
        h.frames(4);
        h.save_bmp(&dir.join(format!("{name}-help.bmp")));
        h.app.dialog = Some(Dialog::Mcp);
        h.frames(4);
        h.save_bmp(&dir.join(format!("{name}-mcp.bmp")));
        h.app.dialog = Some(Dialog::Google(Default::default()));
        h.frames(4);
        h.save_bmp(&dir.join(format!("{name}-google.bmp")));
        h.app.dialog = None;
        h.frames(2);
        h.click("매크로 메뉴");
        h.save_bmp(&dir.join(format!("{name}-search.bmp")));
    }
}

/// README의 그림: 샘플 파일을 연결하고 블록 하나를 고른 화면
#[test]
#[ignore = "README의 그림을 새로 만들 때만 쓴다"]
fn readme_shots() {
    let dir = PathBuf::from(std::env::var_os("EXMACRO_SHOTS").expect("EXMACRO_SHOTS 폴더가 필요합니다"));
    for (name, dark) in [("screenshot", false), ("screenshot-dark", true)] {
        let mut h = Harness::new();
        h.size = vec2(1360.0, 860.0);
        theme::apply(&h.ctx, dark);
        h.app.use_template(6);
        h.app.connect(PathBuf::from("templates/07_group_report.xlsm"));
        h.app.toasts.clear();
        h.frames(4);
        h.click("항목별 집계");
        h.hover(pos2(820.0, 24.0));
        h.frames(10);
        h.save_bmp(&dir.join(format!("{name}.bmp")));
    }
}

/// 합계 줄까지 고른 범위의 경고와 권하는 단추
/// 블록 아래의 지적과 고치는 단추
#[test]
#[ignore = "그림을 눈으로 볼 때만 쓴다"]
fn fix_shots() {
    let dir = PathBuf::from(std::env::var("EXMACRO_SHOTS").expect("EXMACRO_SHOTS"));
    for (dark, size) in [(false, vec2(1280.0, 800.0)), (true, vec2(960.0, 640.0))] {
        let mut h = Harness::new();
        h.size = size;
        theme::apply(&h.ctx, dark);
        h.app.preview = Some(typed_file());
        (h.app.sheet, h.app.sheet_chosen, h.app.left) = (1, true, LeftTab::Blocks);
        h.app.project.macros[0].steps = vec![
            Action::Sort { target: Target::cur("A3:B"), column: "A".into(), ascending: true, then: vec![], header: true }.into(),
            Action::DeleteEmptyRows { target: Target::cur("*") }.into(),
            Action::Message { text: "끝".into() }.into(),
        ];
        h.app.selected = Some(Loc::top(0));
        h.frames(6);
        h.save_bmp(&dir.join(format!("fix_{}.bmp", if dark { "dark" } else { "light" })));
    }
}

/// 표가 나란히 있는 시트: 표를 고르는 칸과, 범위 아래의 안내
#[test]
#[ignore = "그림을 눈으로 볼 때만 쓴다"]
fn table_shots() {
    let dir = PathBuf::from(std::env::var("EXMACRO_SHOTS").expect("EXMACRO_SHOTS"));
    for dark in [false, true] {
        let mut h = Harness::new();
        h.size = vec2(1360.0, 860.0);
        theme::apply(&h.ctx, dark);
        h.app.preview = Some(two_table_file());
        (h.app.sheet, h.app.sheet_chosen, h.app.left) = (1, true, LeftTab::Blocks);
        h.app.project.macros[0].steps = vec![Action::Sort { target: Target::cur("A3:E"), column: "A".into(), ascending: true, then: vec![], header: true }.into()];
        h.app.selected = Some(Loc::top(0));
        h.frames(8);
        let name = |what: &str| dir.join(format!("table_{what}_{}.bmp", if dark { "dark" } else { "light" }));
        h.save_bmp(&name("range"));
        let i = h.app.templates.iter().position(|t| t.id == "08_amount_total").unwrap();
        h.app.use_template(i);
        h.frames(8);
        h.save_bmp(&name("fit"));
    }
}

#[test]
#[ignore = "그림을 눈으로 볼 때만 쓴다"]
fn range_shots() {
    let dir = PathBuf::from(std::env::var_os("EXMACRO_SHOTS").expect("EXMACRO_SHOTS 폴더가 필요합니다"));
    for (name, dark) in [("range-light", false), ("range-dark", true)] {
        let mut h = Harness::new();
        h.size = vec2(1360.0, 860.0);
        theme::apply(&h.ctx, dark);
        let mut p = my_file();
        p.sheets[1].rows.push(["합계", "", "", "6", ""].map(String::from).to_vec());
        p.sheets[1].total_rows += 1;
        h.app.preview = Some(p);
        (h.app.sheet, h.app.sheet_chosen) = (1, true);
        h.app.project.macros[0].steps = vec![Action::RangeStat { name: "합".into(), func: AggFunc::Sum, target: Target::cur("D4:D7") }.into()];
        h.app.selected = Some(Loc::top(0));
        h.app.pick = Some((4, 4, 4, 7));
        h.frames(10);
        h.save_bmp(&dir.join(format!("{name}.bmp")));
        h.app.pick = Some((1, 3, 5, 7));
        h.frames(4);
        h.save_bmp(&dir.join(format!("{name}-wide.bmp")));
    }
}

/// 내 파일에 맞추는 화면을 그림으로 남긴다.
#[test]
#[ignore = "그림을 눈으로 볼 때만 쓴다"]
fn fit_shots() {
    let dir = PathBuf::from(std::env::var_os("EXMACRO_SHOTS").expect("EXMACRO_SHOTS 폴더가 필요합니다"));
    for (name, dark, id) in [
        ("light", false, "11_vlookup"),
        ("dark", true, "14_monthly_crosstab"),
        ("missing", false, "17_move_done_rows"),
        ("merge", false, "04_merge_sheets"),
        ("lists", true, "12_compare_lists"),
    ] {
        let mut h = Harness::new();
        h.size = vec2(1040.0, 640.0);
        theme::apply(&h.ctx, dark);
        let i = h.app.templates.iter().position(|t| t.id == id).unwrap();
        h.app.use_template(i);
        h.app.toasts.clear();
        h.frames(3);
        h.save_bmp(&dir.join(format!("fit-{name}-offer.bmp")));
        h.app.preview = Some(if dark { typed_file() } else { my_file() });
        h.app.preview.as_mut().unwrap().sheets[2].name = "월별집계".into();
        (h.app.sheet, h.app.sheet_chosen) = (1, true);
        h.frames(2);
        h.save_bmp(&dir.join(format!("fit-{name}-file.bmp")));
        h.app.fit_current();
        h.frames(4);
        h.save_bmp(&dir.join(format!("fit-{name}-dialog.bmp")));
        if id == "11_vlookup" {
            h.click("B  제품명, C  단가");
            h.save_bmp(&dir.join(format!("fit-{name}-many.bmp")));
        }
    }
}

/// 계산을 넣는 화면을 그림으로 남긴다.
#[test]
#[ignore = "그림을 눈으로 볼 때만 쓴다"]
fn recipe_shots() {
    let dir = PathBuf::from(std::env::var_os("EXMACRO_SHOTS").expect("EXMACRO_SHOTS 폴더가 필요합니다"));
    let scenes = [("light", false, "r_if"), ("dark", true, "r_tax"), ("split", false, "r_split"), ("total", false, "r_total"), ("nofile", true, "r_mask")];
    for (name, dark, id) in scenes {
        let mut h = Harness::new();
        h.size = vec2(1040.0, 980.0);
        theme::apply(&h.ctx, dark);
        h.click("계산");
        let t = h.app.recipes.iter().position(|(t, _)| t.id == id).unwrap();
        if name != "nofile" {
            let sheets = exmacro::fit::sample_sheets(&(h.app.recipes[t].0.sample)());
            h.app.preview = Some(Preview { path: PathBuf::from("C:/업무/자료.xlsx"), sheets });
        }
        let p = h.find(h.app.recipes[t].0.name);
        h.hover(p);
        h.frames(60);
        h.save_bmp(&dir.join(format!("recipe-{name}-list.bmp")));
        h.click_at(p);
        h.frames(4);
        h.save_bmp(&dir.join(format!("recipe-{name}-dialog.bmp")));
        if name != "nofile" {
            h.click("추가");
            h.save_bmp(&dir.join(format!("recipe-{name}-after.bmp")));
        }
    }
}

/// 블록을 고쳤을 때 보이는 설정 화면을 그림으로 남긴다: (템플릿 차례, 블록 차례)
#[test]
#[ignore = "그림을 눈으로 볼 때만 쓴다"]
fn block_shots() {
    let dir = PathBuf::from(std::env::var_os("EXMACRO_SHOTS").expect("EXMACRO_SHOTS 폴더가 필요합니다"));
    for (name, dark, template, step) in [("months", false, 13, 2), ("formula", true, 7, 0)] {
        let mut h = Harness::new();
        h.size = vec2(1360.0, 860.0);
        theme::apply(&h.ctx, dark);
        let sheets = exmacro::fit::sample_sheets(&(h.app.templates[template].sample)());
        h.app.use_template(template);
        h.app.preview = Some(Preview { path: PathBuf::from("C:/업무/자료.xlsx"), sheets });
        h.app.toasts.clear();
        h.app.selected = Some(Loc::top(step));
        h.frames(60);
        h.save_bmp(&dir.join(format!("block-{name}.bmp")));
    }
}

/// 매크로의 이름을 고치면 부르는 블록도 따라가고, 메뉴에서 여러 파일에 실행하기를 연다.
#[test]
fn renaming_follows_and_many_files_open() {
    let mut h = Harness::new();
    let call = |n: &str| Step::from(Action::RunMacro { name: n.into() });
    h.app.project.macros[0].steps = vec![call("정리")];
    h.app.project.macros.push(Macro { name: "정리".into(), steps: vec![Action::Ask { name: "달".into(), prompt: "몇 월인가요?".into(), default: "1".into() }.into()], ..Default::default() });
    h.app.project.macros.push(Macro { name: "정리하기".into(), steps: vec![Action::Stop.into()], ..Default::default() });
    h.app.go_macro(1);
    h.frames(2);
    let called = |h: &Harness| match &h.app.project.macros[0].steps[0].action {
        Action::RunMacro { name } => name.clone(),
        _ => String::new(),
    };
    // 한 글자씩 고치는 동안 비거나 다른 매크로와 같은 이름을 지나가도 섞이지 않는다.
    for name in ["정리하기", "정리하기2", "", "마감"] {
        let old = std::mem::replace(&mut h.app.project.macros[1].name, name.into());
        h.app.follow_name(old);
    }
    assert_eq!(called(&h), "마감");
    h.app.go_macro(0);
    h.frames(2);
    assert!(h.app.issues.is_empty(), "{:?}", h.app.issues);
    h.app.open_batch_dialog();
    let Some(Dialog::Batch(d)) = &mut h.app.dialog else { panic!("창이 없음") };
    // 부르는 매크로가 묻는 것도 미리 적는다.
    assert_eq!(d.inputs.len(), 1);
    d.files = vec![PathBuf::from("C:/업무/1월.xlsx"), PathBuf::from("C:/업무/2월.xlsx")];
    assert!(d.to().unwrap().display().to_string().contains("결과 "));
    h.frames(3);
    h.find("여러 파일에 실행");
    h.find("2개 파일");
    h.find("몇 월인가요?");
    h.click("취소");
    h.frames(2);
    assert!(h.app.dialog.is_none());
}

/// 여러 파일에 실행한 결과. 실제 Excel을 쓴다.
#[test]
#[ignore = "그림을 눈으로 볼 때만 쓴다"]
fn batch_shots() {
    let dir = PathBuf::from(std::env::var_os("EXMACRO_SHOTS").expect("EXMACRO_SHOTS 폴더가 필요합니다"));
    let work = exmacro::run::TempDir::new().unwrap();
    let mut h = Harness::new();
    h.size = vec2(1360.0, 900.0);
    theme::apply(&h.ctx, false);
    h.app.use_template(1);
    h.app.toasts.clear();
    let sample = exmacro::sample::build(&(h.app.templates[1].sample)()).unwrap();
    let files: Vec<PathBuf> = ["서울", "부산", "대구", "광주"].iter().map(|n| work.0.join(format!("{n} 명단.xlsx"))).collect();
    files[..3].iter().for_each(|f| std::fs::write(f, &sample).unwrap());
    std::fs::write(&files[3], "엑셀 파일이 아님").unwrap();
    h.app.open_batch_dialog();
    let Some(Dialog::Batch(d)) = &mut h.app.dialog else { panic!("창이 없음") };
    d.files = files;
    h.frames(4);
    h.save_bmp(&dir.join("batch-0.bmp"));
    h.click("실행");
    let start = Instant::now();
    let mut n = 0;
    while h.app.busy.is_some() {
        std::thread::sleep(Duration::from_millis(100));
        h.frames(1);
        n += 1;
        if n == 15 {
            h.save_bmp(&dir.join("batch-1.bmp"));
        }
        assert!(start.elapsed().as_secs() < 90);
    }
    h.frames(4);
    h.save_bmp(&dir.join("batch-2.bmp"));
}

/// 여러 조건과 0.5.0에서 더한 블록의 설정 화면
#[test]
#[ignore = "그림을 눈으로 볼 때만 쓴다"]
fn new_block_shots() {
    let dir = PathBuf::from(std::env::var_os("EXMACRO_SHOTS").expect("EXMACRO_SHOTS 폴더가 필요합니다"));
    let titles = ["조건에 맞는 행 옮기기·지우기", "정렬", "항목별 집계", "다른 표에서 값 찾아 넣기", "글자 나누기", "드롭다운 목록 만들기", "숨기기·보이기", "다른 매크로 실행"];
    for (i, title) in titles.into_iter().enumerate() {
        let mut h = Harness::new();
        h.size = vec2(1360.0, 900.0);
        theme::apply(&h.ctx, i % 2 == 1);
        h.app.preview = Some(my_file());
        (h.app.sheet, h.app.sheet_chosen) = (1, true);
        let at = h.app.palette.iter().position(|a| a.title() == title).unwrap();
        let mut a = h.app.new_block(at, &Loc::top(0));
        match &mut a {
            Action::MatchRows { rest, .. } => {
                rest.more.push(Rule { column: "D".into(), op: CmpOp::Ge, value: "100".into() });
            }
            Action::Sort { then, .. } => then.push(SortKey { column: "D".into(), ascending: false }),
            Action::GroupSummary { across, .. } => *across = "E".into(),
            Action::RunMacro { name } => *name = "정리".into(),
            _ => {}
        }
        h.app.project.macros[0].steps = vec![a.into()];
        h.app.project.macros.push(Macro { name: "정리".into(), steps: vec![Action::Stop.into()], ..Default::default() });
        (h.app.project.macros[0].on_open, h.app.project.macros[0].shortcut) = (i == 1, if i < 2 { "K".into() } else { String::new() });
        h.app.selected = Some(Loc::top(0));
        h.frames(30);
        h.save_bmp(&dir.join(format!("new-{i}.bmp")));
    }
}

/// 시험 실행 화면을 그림으로 남긴다. 실제 Excel을 쓴다.
#[test]
#[ignore = "그림을 눈으로 볼 때만 쓴다"]
fn trial_shots() {
    let dir = PathBuf::from(std::env::var_os("EXMACRO_SHOTS").expect("EXMACRO_SHOTS 폴더가 필요합니다"));
    for (name, dark, template) in [("light", false, 6), ("dark", true, 0), ("files", false, 17)] {
        let mut h = Harness::new();
        h.size = vec2(1360.0, 860.0);
        theme::apply(&h.ctx, dark);
        h.app.use_template(template);
        h.app.toasts.clear();
        h.frames(3);
        h.click("▶ 시험 실행");
        h.frames(3);
        h.save_bmp(&dir.join(format!("trial-{name}-dialog.bmp")));
        h.click("실행");
        let start = Instant::now();
        while h.app.busy.is_some() {
            std::thread::sleep(Duration::from_millis(100));
            h.frames(1);
            assert!(start.elapsed().as_secs() < 60);
        }
        h.frames(4);
        h.save_bmp(&dir.join(format!("trial-{name}-after.bmp")));
        h.click("모양");
        while h.app.trial.as_ref().unwrap().pictures.is_none() {
            std::thread::sleep(Duration::from_millis(100));
            h.frames(1);
            assert!(start.elapsed().as_secs() < 90);
        }
        h.frames(4);
        h.save_bmp(&dir.join(format!("trial-{name}-picture.bmp")));
    }
}
