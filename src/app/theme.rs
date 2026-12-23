//! 글꼴과 색

use eframe::egui::{self, Color32, FontData, FontDefinitions, FontFamily};
use exmacro::codegen::highlight::Tok;
use exmacro::model::Category;
use std::sync::Arc;

pub fn setup(ctx: &egui::Context) {
    let mut fonts = FontDefinitions::default();
    let candidates: &[&str] = &[
        "C:/Windows/Fonts/malgun.ttf",
        "/System/Library/Fonts/AppleSDGothicNeo.ttc",
        "/usr/share/fonts/opentype/noto/NotoSansCJK-Regular.ttc",
        "/usr/share/fonts/truetype/nanum/NanumGothic.ttf",
    ];
    let windir = std::env::var("WINDIR").map(|w| format!("{w}/Fonts/malgun.ttf")).unwrap_or_default();
    if let Some(data) = std::iter::once(windir.as_str()).chain(candidates.iter().copied()).find_map(|p| std::fs::read(p).ok()) {
        fonts.font_data.insert("korean".into(), Arc::new(FontData::from_owned(data)));
        fonts.families.entry(FontFamily::Proportional).or_default().insert(0, "korean".into());
        fonts.families.entry(FontFamily::Monospace).or_default().push("korean".into());
    }
    ctx.set_fonts(fonts);
    ctx.all_styles_mut(|s| {
        s.spacing.item_spacing = egui::vec2(8.0, 6.0);
        s.spacing.button_padding = egui::vec2(9.0, 4.0);
        s.spacing.interact_size.y = 26.0;
        for (style, size) in [
            (egui::TextStyle::Body, 14.0),
            (egui::TextStyle::Button, 14.0),
            (egui::TextStyle::Small, 12.0),
            (egui::TextStyle::Heading, 18.0),
            (egui::TextStyle::Monospace, 13.0),
        ] {
            if let Some(f) = s.text_styles.get_mut(&style) {
                f.size = size;
            }
        }
    });
}

pub const ACCENT: Color32 = Color32::from_rgb(16, 124, 65);

pub fn category(c: Category, dark: bool) -> Color32 {
    let (l, d) = match c {
        Category::Cell => ((33, 115, 200), (110, 175, 245)),
        Category::Style => ((170, 70, 160), (225, 140, 215)),
        Category::Data => ((16, 124, 65), (90, 200, 140)),
        Category::Sheet => ((0, 125, 140), (90, 200, 215)),
        Category::Flow => ((200, 95, 10), (250, 165, 90)),
        Category::Var => ((180, 50, 60), (245, 135, 140)),
        Category::Dialog => ((95, 80, 190), (170, 160, 250)),
        Category::Etc => ((100, 105, 115), (165, 170, 180)),
    };
    let (r, g, b) = if dark { d } else { l };
    Color32::from_rgb(r, g, b)
}

pub fn token(t: Tok, dark: bool) -> Color32 {
    match (t, dark) {
        (Tok::Plain, false) => Color32::from_rgb(35, 38, 45),
        (Tok::Plain, true) => Color32::from_rgb(215, 218, 224),
        (Tok::Keyword, false) => Color32::from_rgb(20, 80, 190),
        (Tok::Keyword, true) => Color32::from_rgb(120, 175, 255),
        (Tok::Str, false) => Color32::from_rgb(165, 55, 30),
        (Tok::Str, true) => Color32::from_rgb(235, 165, 130),
        (Tok::Comment, false) => Color32::from_rgb(20, 115, 60),
        (Tok::Comment, true) => Color32::from_rgb(125, 190, 140),
        (Tok::Number, false) => Color32::from_rgb(125, 60, 165),
        (Tok::Number, true) => Color32::from_rgb(205, 165, 245),
    }
}
