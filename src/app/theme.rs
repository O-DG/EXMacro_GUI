//! 색, 글꼴, 모서리 등 화면의 기본 규칙. 강조색은 딥그린 하나만 쓴다.

use eframe::egui::{
    self, Color32, CornerRadius, FontData, FontDefinitions, FontFamily, FontId, RichText, Shadow, Stroke, TextStyle,
    Theme, Visuals,
};
use exmacro::codegen::highlight::Tok;
use std::path::PathBuf;
use std::sync::Arc;

const fn rgb(hex: u32) -> Color32 {
    Color32::from_rgb((hex >> 16) as u8, (hex >> 8) as u8, hex as u8)
}

/// 테마 하나의 색 모음
pub struct Palette {
    /// 작업 공간 바탕
    pub bg: Color32,
    /// 패널과 카드
    pub surface: Color32,
    /// 카드 위에서 한 단계 가라앉은 면(입력칸, 코드, 전환 단추 바탕)
    pub sunken: Color32,
    pub hover: Color32,
    /// 누르고 있는 동안의 바탕
    pub press: Color32,
    pub border: Color32,
    /// 체크박스·라디오 바탕과 스크롤 막대
    pub control: Color32,
    pub text: Color32,
    pub weak: Color32,
    /// 글자와 아이콘에 쓰는 딥그린
    pub accent: Color32,
    /// 채운 단추의 딥그린
    pub accent_fill: Color32,
    /// 선택한 항목의 옅은 바탕
    pub accent_soft: Color32,
    pub error: Color32,
    pub warn: Color32,
}

pub const LIGHT: Palette = Palette {
    bg: rgb(0xF4F7F5),
    surface: rgb(0xFFFFFF),
    sunken: rgb(0xF1F4F2),
    hover: rgb(0xE3EEE8),
    press: rgb(0xCBE3D7),
    border: rgb(0xDCE3DF),
    control: rgb(0xC3CEC8),
    text: rgb(0x14201A),
    weak: rgb(0x5A6861),
    accent: rgb(0x0B5D3B),
    accent_fill: rgb(0x0B5D3B),
    accent_soft: rgb(0xDDEEE5),
    error: rgb(0xB3261E),
    warn: rgb(0x8A5200),
};

pub const DARK: Palette = Palette {
    bg: rgb(0x080A09),
    surface: rgb(0x111412),
    sunken: rgb(0x191D1B),
    hover: rgb(0x222C27),
    press: rgb(0x1D4330),
    border: rgb(0x2B322E),
    control: rgb(0x47524C),
    text: rgb(0xE9EEEB),
    weak: rgb(0x9AA69F),
    accent: rgb(0x55C592),
    accent_fill: rgb(0x0F6B45),
    accent_soft: rgb(0x14321F),
    error: rgb(0xFF8A80),
    warn: rgb(0xF0B45A),
};

/// 채운 단추 위의 글자
pub const ON_ACCENT: Color32 = Color32::WHITE;

pub fn palette(ui: &egui::Ui) -> &'static Palette {
    of(ui.visuals().dark_mode)
}

pub fn of(dark: bool) -> &'static Palette {
    if dark { &DARK } else { &LIGHT }
}

fn bold_family() -> FontFamily {
    FontFamily::Name("bold".into())
}

pub fn bold(text: impl Into<String>) -> RichText {
    RichText::new(text).family(bold_family())
}

fn visuals(dark: bool) -> Visuals {
    let p = of(dark);
    let mut v = if dark { Visuals::dark() } else { Visuals::light() };
    v.panel_fill = p.surface;
    v.window_fill = p.surface;
    v.window_stroke = Stroke::new(1.0, p.border);
    v.window_corner_radius = CornerRadius::same(14);
    v.menu_corner_radius = CornerRadius::same(10);
    let shadow = |y, blur, a| Shadow { offset: [0, y], blur, spread: 0, color: Color32::from_black_alpha(a) };
    v.window_shadow = shadow(12, 40, if dark { 160 } else { 50 });
    v.popup_shadow = shadow(6, 20, if dark { 130 } else { 32 });
    v.extreme_bg_color = p.sunken;
    v.text_edit_bg_color = Some(p.sunken);
    v.faint_bg_color = p.sunken;
    v.weak_text_color = Some(p.weak);
    v.hyperlink_color = p.accent;
    v.error_fg_color = p.error;
    v.warn_fg_color = p.warn;
    v.selection.bg_fill = p.accent_soft;
    v.selection.stroke = Stroke::new(1.5, p.accent);
    v.text_cursor.stroke.color = p.accent;
    let w = &mut v.widgets;
    for (s, fill, line, text) in [
        (&mut w.noninteractive, p.surface, p.border, p.text),
        (&mut w.inactive, p.sunken, p.border, p.text),
        (&mut w.hovered, p.hover, p.accent, p.text),
        (&mut w.active, p.press, p.accent, p.text),
        (&mut w.open, p.hover, p.accent, p.text),
    ] {
        s.bg_fill = fill;
        s.weak_bg_fill = fill;
        s.bg_stroke = Stroke::new(1.0, line);
        s.fg_stroke = Stroke::new(1.0, text);
        s.corner_radius = CornerRadius::same(8);
        s.expansion = 0.0;
    }
    w.inactive.bg_fill = p.control;
    // 누를 수 있는 단추 위에서는 손 모양 커서를 보인다.
    v.interact_cursor = Some(egui::CursorIcon::PointingHand);
    v
}

pub fn setup(ctx: &egui::Context) {
    let mut fonts = FontDefinitions::default();
    let windir = std::env::var("WINDIR").unwrap_or_else(|_| "C:/Windows".into());
    let win = |f: &str| format!("{windir}/Fonts/{f}");
    let regular = [
        win("malgun.ttf"),
        "/System/Library/Fonts/AppleSDGothicNeo.ttc".into(),
        "/usr/share/fonts/opentype/noto/NotoSansCJK-Regular.ttc".into(),
        "/usr/share/fonts/truetype/nanum/NanumGothic.ttf".into(),
    ];
    let bold = [
        win("malgunbd.ttf"),
        "/usr/share/fonts/opentype/noto/NotoSansCJK-Bold.ttc".into(),
        "/usr/share/fonts/truetype/nanum/NanumGothicBold.ttf".into(),
    ];
    let mut load = |name: &str, paths: &[String]| {
        let data = paths.iter().find_map(|p| std::fs::read(p).ok());
        data.map(|d| fonts.font_data.insert(name.into(), Arc::new(FontData::from_owned(d)))).is_some()
    };
    let has_regular = load("korean", &regular);
    let has_bold = load("korean-bold", &bold);
    if has_regular {
        fonts.families.entry(FontFamily::Proportional).or_default().insert(0, "korean".into());
        fonts.families.entry(FontFamily::Monospace).or_default().push("korean".into());
    }
    // 굵은 글꼴이 없으면 보통 글꼴로 대신한다.
    let mut family = fonts.families.get(&FontFamily::Proportional).cloned().unwrap_or_default();
    if has_bold {
        family.insert(0, "korean-bold".into());
    }
    fonts.families.insert(bold_family(), family);
    ctx.set_fonts(fonts);

    ctx.all_styles_mut(|s| {
        s.spacing.item_spacing = egui::vec2(8.0, 8.0);
        s.spacing.button_padding = egui::vec2(11.0, 5.0);
        s.spacing.interact_size.y = 30.0;
        s.spacing.combo_height = 340.0;
        s.spacing.menu_margin = 8.into();
        s.spacing.scroll = egui::style::ScrollStyle::thin();
        for (style, size) in [(TextStyle::Body, 14.0), (TextStyle::Button, 14.0), (TextStyle::Small, 12.0), (TextStyle::Monospace, 13.0)] {
            if let Some(f) = s.text_styles.get_mut(&style) {
                f.size = size;
            }
        }
        s.text_styles.insert(TextStyle::Heading, FontId::new(19.0, bold_family()));
    });
    ctx.set_visuals_of(Theme::Light, visuals(false));
    ctx.set_visuals_of(Theme::Dark, visuals(true));
}

/// 화면과 창 제목 표시줄의 테마를 함께 바꾼다.
pub fn apply(ctx: &egui::Context, dark: bool) {
    ctx.set_theme(if dark { Theme::Dark } else { Theme::Light });
    let t = if dark { egui::SystemTheme::Dark } else { egui::SystemTheme::Light };
    ctx.send_viewport_cmd(egui::ViewportCommand::SetTheme(t));
}

/// 다음 실행 때도 유지할 화면 설정
#[derive(Default, Clone)]
pub struct Settings {
    /// `None`이면 Windows의 앱 모드를 따른다.
    pub dark: Option<bool>,
    /// 시작할 때 새 버전을 확인하지 않는다.
    pub skip_update_check: bool,
    /// 엑셀에 적용할 때 실행 단추를 넣지 않는다.
    pub skip_button: bool,
    /// 저장할 파일(시험할 때는 없음)
    path: Option<PathBuf>,
}

impl Settings {
    pub fn load() -> Self {
        Self::load_from(dirs::config_dir().map(|d| d.join("EXMacro").join("settings.json")))
    }

    fn load_from(path: Option<PathBuf>) -> Self {
        let v = path
            .as_ref()
            .and_then(|p| std::fs::read_to_string(p).ok())
            .and_then(|s| serde_json::from_str::<serde_json::Value>(&s).ok())
            .unwrap_or_default();
        let on = |key: &str| v[key] == true;
        Settings {
            dark: v["dark"].as_bool(),
            skip_update_check: on("skip_update_check"),
            skip_button: on("skip_button"),
            path,
        }
    }

    pub fn save(&self) -> std::io::Result<()> {
        let Some(p) = &self.path else { return Ok(()) };
        if let Some(d) = p.parent() {
            std::fs::create_dir_all(d)?;
        }
        let mut v = serde_json::json!({ "skip_update_check": self.skip_update_check, "skip_button": self.skip_button });
        if let Some(d) = self.dark {
            v["dark"] = d.into();
        }
        std::fs::write(p, v.to_string())
    }
}

pub fn token(t: Tok, dark: bool) -> Color32 {
    let p = of(dark);
    match t {
        Tok::Plain => p.text,
        Tok::Keyword => p.accent,
        Tok::Comment => p.weak,
        Tok::Str => rgb(if dark { 0xE3B07A } else { 0x8F4A12 }),
        Tok::Number => rgb(if dark { 0x9CC4E8 } else { 0x1F5A8A }),
    }
}

pub fn app_icon() -> egui::IconData {
    egui::IconData { rgba: exmacro::icon::rgba(64), width: 64, height: 64 }
}

#[cfg(test)]
mod tests {
    use super::*;

    fn contrast(a: Color32, b: Color32) -> f32 {
        let lum = |c: Color32| {
            let f = |v: u8| {
                let v = v as f32 / 255.0;
                if v <= 0.04045 { v / 12.92 } else { ((v + 0.055) / 1.055).powf(2.4) }
            };
            0.2126 * f(c.r()) + 0.7152 * f(c.g()) + 0.0722 * f(c.b())
        };
        let (x, y) = (lum(a), lum(b));
        (x.max(y) + 0.05) / (x.min(y) + 0.05)
    }

    /// WCAG AA: 본문 글자는 어느 바탕에서도 4.5:1 이상
    #[test]
    fn text_is_readable_in_both_themes() {
        for dark in [false, true] {
            let p = of(dark);
            let toks = [Tok::Plain, Tok::Keyword, Tok::Str, Tok::Comment, Tok::Number].map(|t| token(t, dark));
            for fg in [p.text, p.weak, p.accent, p.error, p.warn].into_iter().chain(toks) {
                for bg in [p.bg, p.surface, p.sunken] {
                    assert!(contrast(fg, bg) >= 4.5, "dark={dark} {fg:?} on {bg:?}: {}", contrast(fg, bg));
                }
            }
            for fg in [p.text, p.weak, p.accent] {
                for bg in [p.accent_soft, p.hover] {
                    assert!(contrast(fg, bg) >= 4.5, "dark={dark} {fg:?} on {bg:?}: {}", contrast(fg, bg));
                }
            }
            assert!(contrast(p.text, p.press) >= 4.5);
            assert!(contrast(ON_ACCENT, p.accent_fill) >= 4.5);
        }
    }

    #[test]
    fn settings_round_trip() {
        let dir = std::env::temp_dir().join(format!("exmacro-settings-{}", std::process::id()));
        let path = Some(dir.join("settings.json"));
        assert_eq!(Settings::load_from(path.clone()).dark, None);
        let mut s = Settings::load_from(path.clone());
        s.skip_update_check = true;
        s.save().unwrap();
        assert_eq!(Settings::load_from(path.clone()).dark, None);
        s.dark = Some(true);
        s.skip_button = true;
        s.save().unwrap();
        let s = Settings::load_from(path.clone());
        assert_eq!((s.dark, s.skip_update_check, s.skip_button), (Some(true), true, true));
        std::fs::write(dir.join("settings.json"), "깨진 파일").unwrap();
        assert_eq!(Settings::load_from(path).dark, None);
        std::fs::remove_dir_all(dir).unwrap();
    }
}
