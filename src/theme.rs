use eframe::egui;

pub const WPS_GREEN: egui::Color32 = egui::Color32::from_rgb(33, 163, 102);
pub const WPS_GREEN_DARK: egui::Color32 = egui::Color32::from_rgb(24, 128, 72);
pub const WPS_GREEN_SOFT: egui::Color32 = egui::Color32::from_rgb(222, 243, 231);
pub const WPS_TOP_BG: egui::Color32 = egui::Color32::from_rgb(247, 248, 250);
pub const WPS_HEADER_BG: egui::Color32 = egui::Color32::from_rgb(244, 246, 248);
pub const WPS_GRID_LINE: egui::Color32 = egui::Color32::from_rgb(214, 218, 224);
pub const WPS_HEADER_LINE: egui::Color32 = egui::Color32::from_rgb(198, 203, 210);
pub const WPS_FREEZE_LINE: egui::Color32 = egui::Color32::from_rgb(126, 134, 146);
pub const WPS_TEXT: egui::Color32 = egui::Color32::from_rgb(31, 35, 41);
pub const WPS_TEXT_MUTED: egui::Color32 = egui::Color32::from_rgb(100, 106, 115);
pub const WPS_SEARCH_HIT: egui::Color32 = egui::Color32::from_rgb(255, 244, 179);
pub const WPS_SEARCH_ACTIVE: egui::Color32 = egui::Color32::from_rgb(255, 214, 102);
pub const WPS_TAB_BAR_BG: egui::Color32 = egui::Color32::from_rgb(238, 241, 245);

pub const MIN_COL_WIDTH: f32 = 8.0;
pub const MAX_COL_WIDTH: f32 = 1200.0;
pub const DEFAULT_COL_WIDTH: f32 = 92.0;

pub const MIN_ROW_HEIGHT: f32 = 12.0;
pub const MAX_ROW_HEIGHT: f32 = 400.0;
pub const DEFAULT_ROW_HEIGHT: f32 = 24.0;

pub const MIN_DISPLAY_COLS: usize = 20;
pub const MIN_DISPLAY_ROWS: usize = 45;

/// 加载中文字体与粗体字体；若成功加载专用粗体字体返回 true
pub fn setup_cjk_font(ctx: &egui::Context) -> bool {
    let regular_candidates = [
        r"C:\Windows\Fonts\msyh.ttc",
        r"C:\Windows\Fonts\simhei.ttf",
        "/System/Library/Fonts/PingFang.ttc",
        "/System/Library/Fonts/STHeiti Light.ttc",
        "/usr/share/fonts/opentype/noto/NotoSansCJK-Regular.ttc",
        "/usr/share/fonts/noto-cjk/NotoSansCJK-Regular.ttc",
    ];
    let bold_candidates = [
        r"C:\Windows\Fonts\msyhbd.ttc",
        r"C:\Windows\Fonts\simhei.ttf",
        "/usr/share/fonts/opentype/noto/NotoSansCJK-Bold.ttc",
        "/usr/share/fonts/noto-cjk/NotoSansCJK-Bold.ttc",
    ];

    let mut fonts = egui::FontDefinitions::default();
    let mut loaded_regular = false;
    let mut loaded_bold = false;

    for path in regular_candidates {
        if let Ok(bytes) = std::fs::read(path) {
            fonts
                .font_data
                .insert("cjk".to_owned(), egui::FontData::from_owned(bytes).into());
            fonts
                .families
                .entry(egui::FontFamily::Proportional)
                .or_default()
                .insert(0, "cjk".to_owned());
            fonts
                .families
                .entry(egui::FontFamily::Monospace)
                .or_default()
                .insert(0, "cjk".to_owned());
            loaded_regular = true;
            break;
        }
    }

    for path in bold_candidates {
        if let Ok(bytes) = std::fs::read(path) {
            fonts.font_data.insert(
                "cjk_bold".to_owned(),
                egui::FontData::from_owned(bytes).into(),
            );
            let mut bold_list = vec!["cjk_bold".to_owned()];
            if loaded_regular {
                bold_list.push("cjk".to_owned());
            }
            fonts
                .families
                .insert(egui::FontFamily::Name("cjk_bold".into()), bold_list);
            loaded_bold = true;
            break;
        }
    }

    if loaded_regular || loaded_bold {
        ctx.set_fonts(fonts);
    }
    loaded_bold
}

pub fn apply_wps_theme(ctx: &egui::Context) {
    ctx.set_theme(egui::Theme::Light);

    let mut style = (*ctx.style_of(egui::Theme::Light)).clone();
    let mut visuals = egui::Visuals::light();

    visuals.window_fill = WPS_TOP_BG;
    visuals.panel_fill = WPS_TOP_BG;
    visuals.extreme_bg_color = egui::Color32::WHITE;
    visuals.selection.bg_fill = WPS_GREEN_SOFT;
    visuals.selection.stroke = egui::Stroke::new(1.0, WPS_GREEN);

    visuals.widgets.noninteractive.fg_stroke = egui::Stroke::new(1.0, WPS_TEXT);
    visuals.widgets.inactive.bg_fill = egui::Color32::WHITE;
    visuals.widgets.inactive.weak_bg_fill = egui::Color32::WHITE;
    visuals.widgets.inactive.bg_stroke =
        egui::Stroke::new(1.0, egui::Color32::from_rgb(218, 222, 228));
    visuals.widgets.inactive.fg_stroke = egui::Stroke::new(1.0, WPS_TEXT);
    visuals.widgets.inactive.corner_radius = egui::CornerRadius::same(3);

    visuals.widgets.hovered.bg_fill = WPS_GREEN_SOFT;
    visuals.widgets.hovered.weak_bg_fill = WPS_GREEN_SOFT;
    visuals.widgets.hovered.bg_stroke = egui::Stroke::new(1.0, WPS_GREEN);
    visuals.widgets.hovered.fg_stroke = egui::Stroke::new(1.0, WPS_GREEN_DARK);
    visuals.widgets.hovered.corner_radius = egui::CornerRadius::same(3);

    visuals.widgets.active.bg_fill = egui::Color32::from_rgb(200, 234, 215);
    visuals.widgets.active.fg_stroke = egui::Stroke::new(1.0, WPS_GREEN_DARK);
    visuals.widgets.active.corner_radius = egui::CornerRadius::same(3);

    style.visuals = visuals;
    style.spacing.item_spacing = egui::vec2(6.0, 4.0);
    style.spacing.button_padding = egui::vec2(8.0, 4.0);
    ctx.set_style_of(egui::Theme::Light, style);
}

pub fn col_to_excel_name(mut col: usize) -> String {
    let mut name = String::new();
    loop {
        let rem = col % 26;
        name.insert(0, (b'A' + rem as u8) as char);
        if col < 26 {
            break;
        }
        col = col / 26 - 1;
    }
    name
}

pub fn parse_excel_coord(input: &str) -> Option<(usize, usize)> {
    let s = input.trim().trim_start_matches('$').to_ascii_uppercase();
    let s = s.replace('$', "");
    let split = s.find(|c: char| c.is_ascii_digit())?;
    let (col_part, row_part) = s.split_at(split);
    if col_part.is_empty()
        || row_part.is_empty()
        || !col_part.chars().all(|c| c.is_ascii_alphabetic())
    {
        return None;
    }
    let mut col = 0usize;
    for b in col_part.bytes() {
        col = col.checked_mul(26)?.checked_add((b - b'A') as usize + 1)?;
    }
    let row = row_part.parse::<usize>().ok()?;
    if row == 0 || col == 0 {
        return None;
    }
    Some((row - 1, col - 1))
}

pub fn format_with_commas(num_str: &str) -> String {
    let (sign, rest) = if let Some(s) = num_str.strip_prefix('-') {
        ("-", s)
    } else {
        ("", num_str)
    };
    let (int_part, frac_part) = match rest.split_once('.') {
        Some((i, f)) => (i, Some(f)),
        None => (rest, None),
    };
    let mut out = String::with_capacity(num_str.len() + 4);
    for (idx, ch) in int_part.chars().rev().enumerate() {
        if idx > 0 && idx % 3 == 0 {
            out.push(',');
        }
        out.push(ch);
    }
    let int_fmt: String = out.chars().rev().collect();
    match frac_part {
        Some(f) => format!("{sign}{int_fmt}.{f}"),
        None => format!("{sign}{int_fmt}"),
    }
}
