use crate::model::{
    BorderEdge, BorderStyle, CellKind, CellStyle, CellValue, HAlign, MergeRange, SheetData,
    SheetLayoutState, VAlign, WorkbookData,
};
use crate::theme::{col_to_excel_name, parse_excel_coord};
use calamine::{open_workbook, Data, Dimensions, Ods, Reader, Xls, Xlsb, Xlsx};
use quick_xml::events::Event;
use quick_xml::Reader as XmlReader;
use rust_xlsxwriter::{Color, Format, FormatAlign, FormatBorder, Formula, Workbook};
use std::collections::{HashMap, HashSet};
use std::fs::File;
use std::io::Read;
use std::path::Path;
use zip::ZipArchive;
use quick_xml::XmlVersion;

enum DetectedFormat {
    ZipOoxml,
    Ole2Cfb,
    Csv,
    Ods,
    Xlsb,
    Unknown,
}

fn csv_delimiter(path: &Path) -> u8 {
    match path.extension().and_then(|e| e.to_str()) {
        Some(ext) if ext.eq_ignore_ascii_case("tsv") => b'\\t',
        _ => b',',
    }
}


fn detect_format(path: &Path) -> std::io::Result<DetectedFormat> {
    let mut file = File::open(path)?;
    let mut magic = [0u8; 8];
    let n = file.read(&mut magic)?;

    if n >= 4 && &magic[0..4] == b"PK\x03\x04" {
        if let Some(ext) = path.extension().and_then(|e| e.to_str()) {
            if ext.eq_ignore_ascii_case("ods") {
                return Ok(DetectedFormat::Ods);
            }
            if ext.eq_ignore_ascii_case("xlsb") {
                return Ok(DetectedFormat::Xlsb);
            }
        }
        return Ok(DetectedFormat::ZipOoxml);
    }

    if n >= 4 && magic[0..4] == [0xD0, 0xCF, 0x11, 0xE0] {
        return Ok(DetectedFormat::Ole2Cfb);
    }

    if let Some(ext) = path.extension().and_then(|e| e.to_str()) {
        if ext.eq_ignore_ascii_case("csv") || ext.eq_ignore_ascii_case("tsv") {
            return Ok(DetectedFormat::Csv);
        }
    }

    Ok(DetectedFormat::Unknown)
}

fn convert_cell(cell: &Data) -> CellValue {
    match cell {
        Data::Empty => CellValue::default(),
        Data::String(s) => CellValue {
            kind: if s.is_empty() {
                CellKind::Empty
            } else {
                CellKind::Text
            },
            text: s.clone(),
            style_idx: 0,
        },
        Data::Int(i) => CellValue {
            text: i.to_string(),
            kind: CellKind::Number,
            style_idx: 0,
        },
        Data::Float(f) => {
            let text = if f.fract() == 0.0 && f.abs() < 1e15 {
                format!("{:.0}", f)
            } else {
                f.to_string()
            };
            CellValue {
                text,
                kind: CellKind::Number,
                style_idx: 0,
            }
        }
        Data::Bool(b) => CellValue {
            text: if *b { "TRUE" } else { "FALSE" }.to_string(),
            kind: CellKind::Bool,
            style_idx: 0,
        },
        Data::DateTime(dt) => CellValue {
            text: dt.to_string(),
            kind: CellKind::Date,
            style_idx: 0,
        },
        Data::DateTimeIso(s) | Data::DurationIso(s) => CellValue {
            text: s.clone(),
            kind: CellKind::Date,
            style_idx: 0,
        },
        Data::Error(e) => CellValue {
            text: format!("#{e:?}"),
            kind: CellKind::Error,
            style_idx: 0,
        },
    }
}

fn convert_dims(dims: Vec<Dimensions>) -> Vec<MergeRange> {
    dims.into_iter()
        .map(|d| MergeRange {
            r0: d.start.0 as usize,
            c0: d.start.1 as usize,
            r1: d.end.0 as usize,
            c1: d.end.1 as usize,
        })
        .collect()
}

fn extract_from_reader<R, RS>(
    wb: &mut R,
    file_name: String,
    merges_by_sheet: &HashMap<String, Vec<MergeRange>>,
) -> Result<WorkbookData, String>
where
    R: Reader<RS>,
    RS: Read + std::io::Seek,
    R::Error: std::fmt::Display,
{
    let sheet_names = wb.sheet_names().to_vec();
    let mut sheets = Vec::with_capacity(sheet_names.len());

    for name in sheet_names {
        let range = wb
            .worksheet_range(&name)
            .map_err(|e| format!("读取工作表 [{name}] 失败: {e}"))?;

        let (_, mut col_count) = range.get_size();
        let mut rows: Vec<Vec<CellValue>> = range
            .rows()
            .map(|r| {
                let mut vec_r: Vec<CellValue> = r.iter().map(convert_cell).collect();
                while vec_r.last().is_some_and(CellValue::is_trivially_empty) {
                    vec_r.pop();
                }
                vec_r
            })
            .collect();
        while rows.last().is_some_and(|r| r.is_empty()) {
            rows.pop();
        }

        let mut formulas = HashMap::new();
        if let Ok(f_range) = wb.worksheet_formula(&name) {
            for (r_idx, f_row) in f_range.rows().enumerate() {
                for (c_idx, f_str) in f_row.iter().enumerate() {
                    if !f_str.is_empty() {
                        formulas.insert((r_idx, c_idx), format!("={f_str}"));
                    }
                }
            }
        }

        let merges = merges_by_sheet.get(&name).cloned().unwrap_or_default();
        for m in &merges {
            col_count = col_count.max(m.c1 + 1);
        }

        let mut sheet = SheetData {
            name,
            rows,
            formulas,
            merges,
            merge_map: HashMap::new(),
            styles: vec![CellStyle::default()],
            col_widths_hint: HashMap::new(),
            row_heights_hint: HashMap::new(),
            col_count,
        };
        sheet.rebuild_merge_map();
        sheets.push(sheet);
    }

    Ok(WorkbookData { file_name, sheets })
}

pub fn load_spreadsheet(path: &Path) -> Result<WorkbookData, String> {
    let file_name = path
        .file_name()
        .map(|s| s.to_string_lossy().to_string())
        .unwrap_or_else(|| "未命名".to_string());

    let fmt = detect_format(path).map_err(|e| format!("打开文件失败: {e}"))?;

    match fmt {
        DetectedFormat::ZipOoxml => {
            let mut wb: Xlsx<_> = open_workbook(path)
                .map_err(|e| format!("无法按 OOXML/新版ET 解析: {e}"))?;
            let names = wb.sheet_names().to_vec();
            let mut merges_map = HashMap::new();
            for name in &names {
                if let Ok(dims) = wb.merge_cells_by_sheet_name(name) {
                    merges_map.insert(name.clone(), convert_dims(dims));
                }
            }
            let mut workbook = extract_from_reader(&mut wb, file_name, &merges_map)?;
            // 补充解析 OOXML 原表样式、主题色、边框、列宽与行高（失败自动降级）
            enrich_ooxml_styles_and_sizes(path, &mut workbook);
            Ok(workbook)
        }
        DetectedFormat::Ole2Cfb => {
            let mut wb: Xls<_> = open_workbook(path).map_err(|e| {
                format!("无法按 OLE2/旧版ET 解析（可能已加密或为私有二进制流）: {e}")
            })?;
            let names = wb.sheet_names().to_vec();
            let mut merges_map = HashMap::new();
            for name in &names {
                if let Ok(dims) = wb.merge_cells_by_sheet_name(name) {
                    merges_map.insert(name.clone(), convert_dims(dims));
                }
            }
            extract_from_reader(&mut wb, file_name, &merges_map)
        }
        DetectedFormat::Ods => {
            let mut wb: Ods<_> =
                open_workbook(path).map_err(|e| format!("ODS 解析失败: {e}"))?;
            extract_from_reader(&mut wb, file_name, &HashMap::new())
        }
        DetectedFormat::Xlsb => {
            let mut wb: Xlsb<_> =
                open_workbook(path).map_err(|e| format!("XLSB 解析失败: {e}"))?;
            extract_from_reader(&mut wb, file_name, &HashMap::new())
        }
        DetectedFormat::Csv => {
            let mut rdr = csv::ReaderBuilder::new()
                .has_headers(false)
                .flexible(true)
                .delimiter(csv_delimiter(path))
                .from_path(path)
                .map_err(|e| format!("CSV/TSV 解析失败: {e}"))?;
            let mut rows = Vec::new();
            let mut col_count = 0;
            for result in rdr.records() {
                let record = result.map_err(|e| format!("CSV 行读取错误: {e}"))?;
                let row: Vec<CellValue> = record
                    .iter()
                    .map(|s| CellValue::infer_from_text(s.to_string()))
                    .collect();
                col_count = col_count.max(row.len());
                rows.push(row);
            }
            Ok(WorkbookData {
                file_name,
                sheets: vec![SheetData {
                    name: "CSV 数据".to_string(),
                    rows,
                    col_count,
                    ..Default::default()
                }],
            })
        }
        DetectedFormat::Unknown => Err("不支持或已加密的文件格式".to_string()),
    }
}

// ======================= OOXML 样式与列宽行高解析 =======================

const MAX_OOXML_ENTRY_BYTES: u64 = 16 * 1024 * 1024;

fn read_zip_string(archive: &mut ZipArchive<File>, path: &str) -> Option<String> {
    let normalized = path.trim_start_matches('/');
    let mut entry = archive.by_name(normalized).ok()?;
    // 限制 XML 条目解压后的大小，降低 ZIP 炸弹导致内存耗尽的风险。
    if entry.size() > MAX_OOXML_ENTRY_BYTES {
        return None;
    }
    let mut buf = String::new();
    entry
        .take(MAX_OOXML_ENTRY_BYTES + 1)
        .read_to_string(&mut buf)
        .ok()?;
    if buf.len() as u64 > MAX_OOXML_ENTRY_BYTES {
        return None;
    }
    Some(buf)
}

fn default_office_theme() -> Vec<[u8; 3]> {
    vec![
        [255, 255, 255], // 0: lt1
        [0, 0, 0],       // 1: dk1
        [231, 230, 230], // 2: lt2
        [68, 84, 106],   // 3: dk2
        [68, 114, 196],  // 4: accent1
        [237, 125, 49],  // 5: accent2
        [165, 165, 165], // 6: accent3
        [255, 192, 0],   // 7: accent4
        [91, 155, 213],  // 8: accent5
        [112, 173, 71],  // 9: accent6
    ]
}

fn parse_hex_rgb(hex: &str) -> Option<[u8; 3]> {
    let h = hex.trim().trim_start_matches('#');
    if h.len() == 8 {
        let r = u8::from_str_radix(&h[2..4], 16).ok()?;
        let g = u8::from_str_radix(&h[4..6], 16).ok()?;
        let b = u8::from_str_radix(&h[6..8], 16).ok()?;
        Some([r, g, b])
    } else if h.len() == 6 {
        let r = u8::from_str_radix(&h[0..2], 16).ok()?;
        let g = u8::from_str_radix(&h[2..4], 16).ok()?;
        let b = u8::from_str_radix(&h[4..6], 16).ok()?;
        Some([r, g, b])
    } else {
        None
    }
}

fn apply_tint(rgb: [u8; 3], tint: f64) -> [u8; 3] {
    if tint.abs() < 1e-6 {
        return rgb;
    }
    let adjust = |c: u8| -> u8 {
        let v = c as f64 / 255.0;
        let out = if tint < 0.0 {
            v * (1.0 + tint)
        } else {
            v * (1.0 - tint) + tint
        };
        (out.clamp(0.0, 1.0) * 255.0).round() as u8
    };
    [adjust(rgb[0]), adjust(rgb[1]), adjust(rgb[2])]
}

fn indexed_color_fallback(idx: usize) -> Option<[u8; 3]> {
    let palette: &[(usize, [u8; 3])] = &[
        (0, [0, 0, 0]),
        (1, [255, 255, 255]),
        (2, [255, 0, 0]),
        (3, [0, 255, 0]),
        (4, [0, 0, 255]),
        (5, [255, 255, 0]),
        (6, [255, 0, 255]),
        (7, [0, 255, 255]),
        (8, [0, 0, 0]),
        (9, [255, 255, 255]),
        (10, [255, 0, 0]),
        (11, [0, 255, 0]),
        (12, [0, 0, 255]),
        (13, [255, 255, 0]),
        (14, [255, 0, 255]),
        (15, [0, 255, 255]),
        (16, [128, 0, 0]),
        (17, [0, 128, 0]),
        (18, [0, 0, 128]),
        (19, [128, 128, 0]),
        (20, [128, 0, 128]),
        (21, [0, 128, 128]),
        (22, [192, 192, 192]),
        (23, [128, 128, 128]),
        (40, [0, 204, 255]),
        (41, [204, 255, 255]),
        (42, [204, 255, 204]),
        (43, [255, 255, 153]),
        (44, [153, 204, 255]),
        (45, [255, 153, 204]),
        (46, [204, 153, 255]),
        (47, [255, 204, 153]),
        (48, [51, 102, 255]),
        (49, [51, 204, 204]),
        (50, [153, 204, 0]),
        (51, [255, 204, 0]),
        (52, [255, 153, 0]),
        (53, [255, 102, 0]),
        (55, [150, 150, 150]),
        (64, [0, 0, 0]),
    ];
    palette.iter().find(|(k, _)| *k == idx).map(|(_, v)| *v)
}

fn parse_theme_colors(xml: &str) -> Vec<[u8; 3]> {
    let mut colors = default_office_theme();
    let mut reader = XmlReader::from_str(xml);
    let mut current_slot: Option<usize> = None;

    loop {
        match reader.read_event() {
            Ok(Event::Start(e)) => {
                let name = e.name();
                match name.as_ref() {
                    "a:lt1" | "lt1" => current_slot = Some(0),
                    "a:dk1" | "dk1" => current_slot = Some(1),
                    "a:lt2" | "lt2" => current_slot = Some(2),
                    "a:dk2" | "dk2" => current_slot = Some(3),
                    "a:accent1" | "accent1" => current_slot = Some(4),
                    "a:accent2" | "accent2" => current_slot = Some(5),
                    "a:accent3" | "accent3" => current_slot = Some(6),
                    "a:accent4" | "accent4" => current_slot = Some(7),
                    "a:accent5" | "accent5" => current_slot = Some(8),
                    "a:accent6" | "accent6" => current_slot = Some(9),
                    _ => {}
                }
            }
            Ok(Event::Empty(e)) => {
                if let Some(slot) = current_slot {
                    let name = e.name();
                    if matches!(name.as_ref(), "a:srgbClr" | "srgbClr" | "a:sysClr" | "sysClr") {
                        for attr in e.attributes().flatten() {
                            if matches!(attr.key.as_ref(), "val" | "lastClr") {
                                if let Some(rgb) = parse_hex_rgb(attr.value.as_ref()) {
                                    colors[slot] = rgb;
                                }
                            }
                        }
                    }
                }
            }
            Ok(Event::End(e)) => {
                let name = e.name();
                if matches!(
                    name.as_ref(),
                    "a:lt1"
                        | "lt1"
                        | "a:dk1"
                        | "dk1"
                        | "a:lt2"
                        | "lt2"
                        | "a:dk2"
                        | "dk2"
                        | "a:accent1"
                        | "accent1"
                        | "a:accent2"
                        | "accent2"
                        | "a:accent3"
                        | "accent3"
                        | "a:accent4"
                        | "accent4"
                        | "a:accent5"
                        | "accent5"
                        | "a:accent6"
                        | "accent6"
                ) {
                    current_slot = None;
                }
            }
            Ok(Event::Eof) | Err(_) => break,
            _ => {}
        }
    }
    colors
}

#[derive(Default, Clone)]
struct FontDef {
    bold: bool,
    italic: bool,
    size: Option<f32>,
    color: Option<[u8; 3]>,
}

#[derive(Default, Clone)]
struct FillDef {
    bg_color: Option<[u8; 3]>,
}

#[derive(Default, Clone)]
struct BorderDef {
    left: BorderEdge,
    right: BorderEdge,
    top: BorderEdge,
    bottom: BorderEdge,
}

fn parse_color_attrs(
    e: &quick_xml::events::BytesStart<'_>,
    theme: &[[u8; 3]],
    indexed: &[Option<[u8; 3]>],
) -> Option<[u8; 3]> {
    let mut rgb: Option<[u8; 3]> = None;
    let mut theme_idx: Option<usize> = None;
    let mut indexed_idx: Option<usize> = None;
    let mut tint = 0.0f64;

    for attr in e.attributes().flatten() {
        match attr.key.as_ref() {
            "rgb" => rgb = parse_hex_rgb(attr.value.as_ref()),
            "theme" => theme_idx = attr.value.as_ref().parse::<usize>().ok(),
            "indexed" => indexed_idx = attr.value.as_ref().parse::<usize>().ok(),
            "tint" => tint = attr.value.as_ref().parse::<f64>().unwrap_or(0.0),
            _ => {}
        }
    }

    let base = if let Some(c) = rgb {
        Some(c)
    } else if let Some(ti) = theme_idx {
        // OOXML 中 theme 0=lt1, 1=dk1, 2=lt2, 3=dk2，有时需按标准索引映射
        let mapped = match ti {
            0 => 0,
            1 => 1,
            2 => 2,
            3 => 3,
            _ => ti,
        };
        theme.get(mapped).copied()
    } else if let Some(ii) = indexed_idx {
        indexed
            .get(ii)
            .and_then(|x| *x)
            .or_else(|| indexed_color_fallback(ii))
    } else {
        None
    };

    base.map(|c| apply_tint(c, tint))
}

fn parse_border_style_str(s: &str) -> BorderStyle {
    match s {
        "thin" | "hair" => BorderStyle::Thin,
        "medium" | "mediumDashed" | "mediumDashDot" | "mediumDashDotDot" => BorderStyle::Medium,
        "thick" => BorderStyle::Thick,
        "dashed" | "dashDot" | "dashDotDot" => BorderStyle::Dashed,
        "dotted" => BorderStyle::Dotted,
        "double" => BorderStyle::Double,
        _ => BorderStyle::None,
    }
}

fn parse_styles_xml(xml: &str, theme: &[[u8; 3]]) -> Vec<CellStyle> {
    let mut indexed: Vec<Option<[u8; 3]>> = Vec::new();
    let mut fonts: Vec<FontDef> = Vec::new();
    let mut fills: Vec<FillDef> = Vec::new();
    let mut borders: Vec<BorderDef> = Vec::new();
    let mut xfs: Vec<CellStyle> = Vec::new();

    #[derive(PartialEq, Eq)]
    enum Section {
        None,
        IndexedColors,
        Fonts,
        Fills,
        Borders,
        CellXfs,
    }
    #[derive(PartialEq, Eq)]
    enum BorderSide {
        None,
        Left,
        Right,
        Top,
        Bottom,
    }

    let mut sec = Section::None;
    let mut in_font = false;
    let mut cur_font = FontDef::default();
    let mut in_fill = false;
    let mut cur_fill = FillDef::default();
    let mut pattern_is_solid = false;
    let mut in_border = false;
    let mut cur_border = BorderDef::default();
    let mut b_side = BorderSide::None;
    let mut cur_xf: Option<(usize, usize, usize, CellStyle)> = None;

    let mut reader = XmlReader::from_str(xml);

    loop {
        match reader.read_event() {
            Ok(Event::Start(e)) => match e.name().as_ref() {
                "indexedColors" => sec = Section::IndexedColors,
                "fonts" => sec = Section::Fonts,
                "fills" => sec = Section::Fills,
                "borders" => sec = Section::Borders,
                "cellXfs" => sec = Section::CellXfs,
                "font" if sec == Section::Fonts => {
                    in_font = true;
                    cur_font = FontDef::default();
                }
                "fill" if sec == Section::Fills => {
                    in_fill = true;
                    cur_fill = FillDef::default();
                    pattern_is_solid = false;
                }
                "patternFill" if in_fill => {
                    for a in e.attributes().flatten() {
                        if a.key.as_ref() == "patternType" {
                            pattern_is_solid = a.value.as_ref() == "solid";
                        }
                    }
                }
                "border" if sec == Section::Borders => {
                    in_border = true;
                    cur_border = BorderDef::default();
                    b_side = BorderSide::None;
                }
                "left" if in_border => {
                    b_side = BorderSide::Left;
                    for a in e.attributes().flatten() {
                        if a.key.as_ref() == "style" {
                            cur_border.left.style = parse_border_style_str(a.value.as_ref());
                        }
                    }
                }
                "right" if in_border => {
                    b_side = BorderSide::Right;
                    for a in e.attributes().flatten() {
                        if a.key.as_ref() == "style" {
                            cur_border.right.style = parse_border_style_str(a.value.as_ref());
                        }
                    }
                }
                "top" if in_border => {
                    b_side = BorderSide::Top;
                    for a in e.attributes().flatten() {
                        if a.key.as_ref() == "style" {
                            cur_border.top.style = parse_border_style_str(a.value.as_ref());
                        }
                    }
                }
                "bottom" if in_border => {
                    b_side = BorderSide::Bottom;
                    for a in e.attributes().flatten() {
                        if a.key.as_ref() == "style" {
                            cur_border.bottom.style = parse_border_style_str(a.value.as_ref());
                        }
                    }
                }
                "xf" if sec == Section::CellXfs => {
                    cur_xf = Some(parse_xf_attrs(&e, &fonts, &fills, &borders));
                }
                _ => {}
            },
            Ok(Event::Empty(e)) => match e.name().as_ref() {
                "rgbColor" if sec == Section::IndexedColors => {
                    let mut c = None;
                    for a in e.attributes().flatten() {
                        if a.key.as_ref() == "rgb" {
                            c = parse_hex_rgb(a.value.as_ref());
                        }
                    }
                    indexed.push(c);
                }
                "b" if in_font => {
                    let mut val = true;
                    for a in e.attributes().flatten() {
                        if a.key.as_ref() == "val" {
                            val = a.value.as_ref() != "0" && a.value.as_ref() != "false";
                        }
                    }
                    cur_font.bold = val;
                }
                "i" if in_font => {
                    let mut val = true;
                    for a in e.attributes().flatten() {
                        if a.key.as_ref() == "val" {
                            val = a.value.as_ref() != "0" && a.value.as_ref() != "false";
                        }
                    }
                    cur_font.italic = val;
                }
                "sz" if in_font => {
                    for a in e.attributes().flatten() {
                        if a.key.as_ref() == "val" {
                            cur_font.size = a.value.as_ref().parse::<f32>().ok();
                        }
                    }
                }
                "color" if in_font => {
                    cur_font.color = parse_color_attrs(&e, theme, &indexed);
                }
                "fgColor" if in_fill && pattern_is_solid => {
                    cur_fill.bg_color = parse_color_attrs(&e, theme, &indexed);
                }
                "color" if in_border => {
                    let c = parse_color_attrs(&e, theme, &indexed);
                    match b_side {
                        BorderSide::Left => cur_border.left.color = c,
                        BorderSide::Right => cur_border.right.color = c,
                        BorderSide::Top => cur_border.top.color = c,
                        BorderSide::Bottom => cur_border.bottom.color = c,
                        BorderSide::None => {}
                    }
                }
                "left" if in_border => {
                    for a in e.attributes().flatten() {
                        if a.key.as_ref() == "style" {
                            cur_border.left.style = parse_border_style_str(a.value.as_ref());
                        }
                    }
                }
                "right" if in_border => {
                    for a in e.attributes().flatten() {
                        if a.key.as_ref() == "style" {
                            cur_border.right.style = parse_border_style_str(a.value.as_ref());
                        }
                    }
                }
                "top" if in_border => {
                    for a in e.attributes().flatten() {
                        if a.key.as_ref() == "style" {
                            cur_border.top.style = parse_border_style_str(a.value.as_ref());
                        }
                    }
                }
                "bottom" if in_border => {
                    for a in e.attributes().flatten() {
                        if a.key.as_ref() == "style" {
                            cur_border.bottom.style = parse_border_style_str(a.value.as_ref());
                        }
                    }
                }
                "font" if sec == Section::Fonts => fonts.push(FontDef::default()),
                "fill" if sec == Section::Fills => fills.push(FillDef::default()),
                "border" if sec == Section::Borders => borders.push(BorderDef::default()),
                "xf" if sec == Section::CellXfs => {
                    let (_, _, _, style) = parse_xf_attrs(&e, &fonts, &fills, &borders);
                    xfs.push(style);
                }
                "alignment" => {
                    if let Some((_, _, _, ref mut st)) = cur_xf {
                        apply_alignment_attrs(&e, st);
                    }
                }
                _ => {}
            },
            Ok(Event::End(e)) => match e.name().as_ref() {
                "indexedColors" | "fonts" | "fills" | "borders" | "cellXfs" => sec = Section::None,
                "font" if in_font => {
                    fonts.push(cur_font.clone());
                    in_font = false;
                }
                "fill" if in_fill => {
                    fills.push(cur_fill.clone());
                    in_fill = false;
                }
                "border" if in_border => {
                    borders.push(cur_border.clone());
                    in_border = false;
                    b_side = BorderSide::None;
                }
                "left" | "right" | "top" | "bottom" if in_border => b_side = BorderSide::None,
                "xf" if sec == Section::CellXfs => {
                    if let Some((_, _, _, st)) = cur_xf.take() {
                        xfs.push(st);
                    }
                }
                _ => {}
            },
            Ok(Event::Eof) | Err(_) => break,
            _ => {}
        }
    }

    if xfs.is_empty() {
        vec![CellStyle::default()]
    } else {
        xfs
    }
}

fn parse_xf_attrs(
    e: &quick_xml::events::BytesStart<'_>,
    fonts: &[FontDef],
    fills: &[FillDef],
    borders: &[BorderDef],
) -> (usize, usize, usize, CellStyle) {
    let mut font_id = 0usize;
    let mut fill_id = 0usize;
    let mut border_id = 0usize;

    for a in e.attributes().flatten() {
        match a.key.as_ref() {
            "fontId" => font_id = a.value.as_ref().parse::<usize>().unwrap_or(0),
            "fillId" => fill_id = a.value.as_ref().parse::<usize>().unwrap_or(0),
            "borderId" => border_id = a.value.as_ref().parse::<usize>().unwrap_or(0),
            _ => {}
        }
    }

    let mut st = CellStyle::default();
    if let Some(f) = fonts.get(font_id) {
        st.bold = f.bold;
        st.italic = f.italic;
        st.font_size = f.size;
        st.font_color = f.color;
    }
    if let Some(fl) = fills.get(fill_id) {
        st.bg_color = fl.bg_color;
    }
    if let Some(bd) = borders.get(border_id) {
        st.border_left = bd.left;
        st.border_right = bd.right;
        st.border_top = bd.top;
        st.border_bottom = bd.bottom;
    }
    (font_id, fill_id, border_id, st)
}

fn apply_alignment_attrs(e: &quick_xml::events::BytesStart<'_>, st: &mut CellStyle) {
    for a in e.attributes().flatten() {
        match a.key.as_ref() {
            "horizontal" => {
                st.h_align = match a.value.as_ref() {
                    "left" => HAlign::Left,
                    "center" | "centerContinuous" => HAlign::Center,
                    "right" => HAlign::Right,
                    _ => HAlign::General,
                };
            }
            "vertical" => {
                st.v_align = match a.value.as_ref() {
                    "top" => VAlign::Top,
                    "bottom" => VAlign::Bottom,
                    _ => VAlign::Center,
                };
            }
            "wrapText" => {
                st.wrap_text = a.value.as_ref() == "1" || a.value.as_ref() == "true";
            }
            _ => {}
        }
    }
}

fn map_sheet_paths(archive: &mut ZipArchive<File>) -> HashMap<String, String> {
    let mut rels_map: HashMap<String, String> = HashMap::new();
    if let Some(rels_xml) = read_zip_string(archive, "xl/_rels/workbook.xml.rels") {
        let mut reader = XmlReader::from_str(&rels_xml);
        loop {
            match reader.read_event() {
                Ok(Event::Start(e)) | Ok(Event::Empty(e)) => {
                    if e.name().as_ref() == "Relationship" {
                        let mut id = String::new();
                        let mut target = String::new();
                        for a in e.attributes().flatten() {
                            match a.key.as_ref() {
                                "Id" => id = a.value.to_string(),
                                "Target" => target = a.value.to_string(),
                                _ => {}
                            }
                        }
                        if !id.is_empty() && !target.is_empty() {
                            let full = if target.starts_with('/') {
                                target.trim_start_matches('/').to_string()
                            } else if target.starts_with("xl/") {
                                target
                            } else {
                                format!("xl/{target}")
                            };
                            rels_map.insert(id, full);
                        }
                    }
                }
                Ok(Event::Eof) | Err(_) => break,
                _ => {}
            }
        }
    }

    let mut sheet_paths = HashMap::new();
    if let Some(wb_xml) = read_zip_string(archive, "xl/workbook.xml") {
        let mut reader = XmlReader::from_str(&wb_xml);
        loop {
            match reader.read_event() {
                Ok(Event::Start(e)) | Ok(Event::Empty(e)) => {
                    if e.name().as_ref() == "sheet" {
                        let mut name = String::new();
                        let mut rid = String::new();
                        for a in e.attributes().flatten() {
                            let k = a.key.as_ref();
                            if k == "name" {
                                name = a
									.normalized_value(XmlVersion::Implicit1_0)
									.map(|v| v.into_owned())
									.unwrap_or_else(|_| a.value.to_string());
                            } else if k == "r:id" || k.ends_with(":id") {
                                rid = a.value.to_string();
                            }
                        }
                        if !name.is_empty() {
                            if let Some(p) = rels_map.get(&rid) {
                                sheet_paths.insert(name, p.clone());
                            }
                        }
                    }
                }
                Ok(Event::Eof) | Err(_) => break,
                _ => {}
            }
        }
    }
    sheet_paths
}

fn enrich_ooxml_styles_and_sizes(path: &Path, workbook: &mut WorkbookData) {
    let Ok(file) = File::open(path) else { return };
    let Ok(mut archive) = ZipArchive::new(file) else {
        return;
    };

    let theme = read_zip_string(&mut archive, "xl/theme/theme1.xml")
        .map(|xml| parse_theme_colors(&xml))
        .unwrap_or_else(default_office_theme);

    let styles = read_zip_string(&mut archive, "xl/styles.xml")
        .map(|xml| parse_styles_xml(&xml, &theme))
        .unwrap_or_else(|| vec![CellStyle::default()]);

    let sheet_paths = map_sheet_paths(&mut archive);

    for (idx, sheet) in workbook.sheets.iter_mut().enumerate() {
        sheet.styles = styles.clone();
        let fallback_path = format!("xl/worksheets/sheet{}.xml", idx + 1);
        let xml_path = sheet_paths
            .get(&sheet.name)
            .map(String::as_str)
            .unwrap_or(&fallback_path);

        let Some(sheet_xml) = read_zip_string(&mut archive, xml_path) else {
            continue;
        };

        let mut reader = XmlReader::from_str(&sheet_xml);
        loop {
            match reader.read_event() {
                Ok(Event::Start(e)) | Ok(Event::Empty(e)) => match e.name().as_ref() {
                    "col" => {
                        let mut min_c = None;
                        let mut max_c = None;
                        let mut width = None;
                        let mut hidden = false;
                        for a in e.attributes().flatten() {
                            match a.key.as_ref() {
                                "min" => min_c = a.value.as_ref().parse::<usize>().ok(),
                                "max" => max_c = a.value.as_ref().parse::<usize>().ok(),
                                "width" => width = a.value.as_ref().parse::<f32>().ok(),
                                "hidden" => {
                                    hidden = a.value.as_ref() == "1" || a.value.as_ref() == "true";
                                }
                                _ => {}
                            }
                        }
                        if let (Some(c0), Some(c1), Some(w)) = (min_c, max_c, width) {
                            let px = if hidden {
                                8.0
                            } else {
                                (w * 7.6 + 10.0).clamp(16.0, 480.0)
                            };
                            for c in c0..=c1.min(c0 + 256) {
                                if c > 0 {
                                    sheet.col_widths_hint.insert(c - 1, px);
                                }
                            }
                        }
                    }
                    "row" => {
                        let mut r_num = None;
                        let mut ht = None;
                        let mut custom_ht = false;
                        for a in e.attributes().flatten() {
                            match a.key.as_ref() {
                                "r" => r_num = a.value.as_ref().parse::<usize>().ok(),
                                "ht" => ht = a.value.as_ref().parse::<f32>().ok(),
                                "customHeight" => {
                                    custom_ht =
                                        a.value.as_ref() == "1" || a.value.as_ref() == "true";
                                }
                                _ => {}
                            }
                        }
                        if let (Some(r), Some(h)) = (r_num, ht) {
                            if r > 0 && (custom_ht || h > 16.0) {
                                sheet
                                    .row_heights_hint
                                    .insert(r - 1, (h * 1.333).clamp(14.0, 320.0));
                            }
                        }
                    }
                    "c" => {
                        let mut coord = None;
                        let mut style_id = 0u32;
                        for a in e.attributes().flatten() {
                            match a.key.as_ref() {
                                "r" => coord = parse_excel_coord(a.value.as_ref()),
                                "s" => style_id = a.value.as_ref().parse::<u32>().unwrap_or(0),
                                _ => {}
                            }
                        }
                        if style_id != 0 && (style_id as usize) < sheet.styles.len() {
                            if let Some((r, c)) = coord {
                                let st = &sheet.styles[style_id as usize];
                                let has_visible_box = st.bg_color.is_some()
                                    || st.border_left.style != BorderStyle::None
                                    || st.border_right.style != BorderStyle::None
                                    || st.border_top.style != BorderStyle::None
                                    || st.border_bottom.style != BorderStyle::None;
                                if r < sheet.rows.len() && c < sheet.rows[r].len() {
                                    sheet.rows[r][c].style_idx = style_id;
                                } else if has_visible_box && r < 20_000 && c < 500 {
                                    if sheet.rows.len() <= r {
                                        sheet.rows.resize_with(r + 1, Vec::new);
                                    }
                                    if sheet.rows[r].len() <= c {
                                        sheet.rows[r].resize_with(c + 1, CellValue::default);
                                    }
                                    sheet.rows[r][c].style_idx = style_id;
                                    sheet.col_count = sheet.col_count.max(c + 1);
                                }
                            }
                        }
                    }
                    _ => {}
                },
                Ok(Event::Eof) | Err(_) => break,
                _ => {}
            }
        }
    }
}

// ======================= 保存与导出 .xlsx =======================

fn to_xlsx_color(rgb: [u8; 3]) -> Color {
    let val = ((rgb[0] as u32) << 16) | ((rgb[1] as u32) << 8) | (rgb[2] as u32);
    Color::RGB(val)
}

fn to_xlsx_border(style: BorderStyle) -> FormatBorder {
    match style {
        BorderStyle::None => FormatBorder::None,
        BorderStyle::Thin => FormatBorder::Thin,
        BorderStyle::Medium => FormatBorder::Medium,
        BorderStyle::Thick => FormatBorder::Thick,
        BorderStyle::Dashed => FormatBorder::Dashed,
        BorderStyle::Dotted => FormatBorder::Dotted,
        BorderStyle::Double => FormatBorder::Double,
    }
}

fn build_xlsx_format(st: &CellStyle) -> Format {
    let mut fmt = Format::new();
    if st.bold {
        fmt = fmt.set_bold();
    }
    if st.italic {
        fmt = fmt.set_italic();
    }
    if let Some(sz) = st.font_size {
        fmt = fmt.set_font_size(sz);
    }
    if let Some(fc) = st.font_color {
        fmt = fmt.set_font_color(to_xlsx_color(fc));
    }
    if let Some(bg) = st.bg_color {
        fmt = fmt.set_background_color(to_xlsx_color(bg));
    }
    if st.wrap_text {
        fmt = fmt.set_text_wrap();
    }
    match st.h_align {
        HAlign::Left => fmt = fmt.set_align(FormatAlign::Left),
        HAlign::Center => fmt = fmt.set_align(FormatAlign::Center),
        HAlign::Right => fmt = fmt.set_align(FormatAlign::Right),
        HAlign::General => {}
    }
    match st.v_align {
        VAlign::Top => fmt = fmt.set_align(FormatAlign::Top),
        VAlign::Center => fmt = fmt.set_align(FormatAlign::VerticalCenter),
        VAlign::Bottom => fmt = fmt.set_align(FormatAlign::Bottom),
    }
    if st.border_top.style != BorderStyle::None {
        fmt = fmt.set_border_top(to_xlsx_border(st.border_top.style));
        if let Some(c) = st.border_top.color {
            fmt = fmt.set_border_top_color(to_xlsx_color(c));
        }
    }
    if st.border_bottom.style != BorderStyle::None {
        fmt = fmt.set_border_bottom(to_xlsx_border(st.border_bottom.style));
        if let Some(c) = st.border_bottom.color {
            fmt = fmt.set_border_bottom_color(to_xlsx_color(c));
        }
    }
    if st.border_left.style != BorderStyle::None {
        fmt = fmt.set_border_left(to_xlsx_border(st.border_left.style));
        if let Some(c) = st.border_left.color {
            fmt = fmt.set_border_left_color(to_xlsx_color(c));
        }
    }
    if st.border_right.style != BorderStyle::None {
        fmt = fmt.set_border_right(to_xlsx_border(st.border_right.style));
        if let Some(c) = st.border_right.color {
            fmt = fmt.set_border_right_color(to_xlsx_color(c));
        }
    }
    fmt
}

fn sanitize_sheet_name(raw: &str, idx: usize) -> String {
    let cleaned: String = raw
        .chars()
        .filter(|c| !matches!(c, '[' | ']' | ':' | '*' | '?' | '/' | '\\'))
        .take(31)
        .collect();
    let trimmed = cleaned.trim().trim_matches('\'');
    if trimmed.is_empty() {
        format!("Sheet{}", idx + 1)
    } else {
        trimmed.to_string()
    }
}

fn unique_sheet_name(raw: &str, idx: usize, used: &mut HashSet<String>) -> String {
    let base = sanitize_sheet_name(raw, idx);
    if used.insert(base.to_lowercase()) {
        return base;
    }
    for suffix_idx in 2..=9999 {
        let suffix = format!(" ({suffix_idx})");
        let keep = 31usize.saturating_sub(suffix.chars().count());
        let prefix: String = base.chars().take(keep).collect();
        let candidate = format!("{prefix}{suffix}");
        if used.insert(candidate.to_lowercase()) {
            return candidate;
        }
    }
    format!("Sheet{}", idx + 1)
}

fn write_workbook_xlsx(
    wb: &WorkbookData,
    layouts: &[SheetLayoutState],
    path: &Path,
) -> Result<(), String> {
    let mut out_wb = Workbook::new();

    let mut used_sheet_names = HashSet::new();
    for (s_idx, sheet) in wb.sheets.iter().enumerate() {
        let ws = out_wb.add_worksheet();
        let safe_name = unique_sheet_name(&sheet.name, s_idx, &mut used_sheet_names);
        ws.set_name(&safe_name)
            .map_err(|e| format!("设置工作表名失败: {e}"))?;

        let layout = layouts.get(s_idx);

        // 写回列宽 & 冻结窗格
        if let Some(l) = layout {
            for (c, &px) in l.col_widths.iter().enumerate() {
                let excel_chars = ((px - 10.0) / 7.6).max(1.0) as f64;
                ws.set_column_width(c as u16, excel_chars)
                    .map_err(|e| format!("设置第 {} 列列宽失败: {e}", c + 1))?;
            }
            for (r, &px) in l.row_heights.iter().enumerate() {
                if (px - 24.0).abs() > 1.0 && r < sheet.rows.len() {
                    ws.set_row_height(r as u32, (px / 1.333) as f64)
                        .map_err(|e| format!("设置第 {} 行行高失败: {e}", r + 1))?;
                }
            }
            if l.freeze_rows > 0 || l.freeze_cols > 0 {
                ws.set_freeze_panes(l.freeze_rows as u32, l.freeze_cols as u16)
                    .map_err(|e| format!("设置冻结窗格失败: {e}"))?;
            }
        }

        let compiled_formats: Vec<Format> = sheet.styles.iter().map(build_xlsx_format).collect();
        let fallback_format = Format::new();

        // 写入单元格
        for (r, row) in sheet.rows.iter().enumerate() {
            for (c, cell) in row.iter().enumerate() {
                let fmt = compiled_formats
                    .get(cell.style_idx as usize)
                    .or_else(|| compiled_formats.first())
                    .unwrap_or(&fallback_format);

                if let Some(formula) = sheet.formulas.get(&(r, c)) {
                    ws.write_with_format(r as u32, c as u16, Formula::new(formula), fmt)
                        .map_err(|e| format!("写入公式失败: {e}"))?;
                    continue;
                }

                match cell.kind {
                    CellKind::Empty => {
                        if cell.style_idx != 0 {
                            let _ = ws.write_with_format(r as u32, c as u16, "", fmt);
                        }
                    }
                    CellKind::Number => {
                        if let Ok(n) = cell.text.trim().parse::<f64>() {
                            ws.write_with_format(r as u32, c as u16, n, fmt)
                                .map_err(|e| format!("写入数字失败: {e}"))?;
                        } else {
                            ws.write_with_format(r as u32, c as u16, &cell.text, fmt)
                                .map_err(|e| format!("写入文本失败: {e}"))?;
                        }
                    }
                    CellKind::Bool => {
                        let b = cell.text.eq_ignore_ascii_case("true");
                        ws.write_with_format(r as u32, c as u16, b, fmt)
                            .map_err(|e| format!("写入布尔值失败: {e}"))?;
                    }
                    _ => {
                        ws.write_with_format(r as u32, c as u16, &cell.text, fmt)
                            .map_err(|e| format!("写入单元格失败: {e}"))?;
                    }
                }
            }
        }

        // 写入只含公式但 rows 未覆盖的单元格
        for (&(r, c), formula) in &sheet.formulas {
            let in_rows = sheet.rows.get(r).and_then(|rw| rw.get(c)).is_some();
            if !in_rows {
                ws.write(r as u32, c as u16, Formula::new(formula))
                    .map_err(|e| format!("写入公式 {} 失败: {e}", col_to_excel_name(c)))?;
            }
        }

        // 写回合并单元格
        for m in &sheet.merges {
            let cell = sheet.rows.get(m.r0).and_then(|rw| rw.get(m.c0));
            let text = cell.map(|x| x.text.as_str()).unwrap_or("");
            let fmt = cell
                .and_then(|x| compiled_formats.get(x.style_idx as usize))
                .or_else(|| compiled_formats.first())
                .unwrap_or(&fallback_format);
            ws.merge_range(m.r0 as u32, m.c0 as u16, m.r1 as u32, m.c1 as u16, text, fmt)
                .map_err(|e| format!("写入合并区域失败: {e}"))?;
        }
    }

    out_wb
        .save(path)
        .map_err(|e| format!("保存 .xlsx 文件失败: {e}"))
}

/// 使用同目录临时文件保存，重新打开校验后才替换目标文件。
/// 覆盖已有文件时始终先创建 .bak；替换失败则尝试恢复原文件。
pub fn save_workbook_xlsx(
    wb: &WorkbookData,
    layouts: &[SheetLayoutState],
    path: &Path,
) -> Result<(), String> {
    use std::fs;
    use std::time::{SystemTime, UNIX_EPOCH};

    let parent = path
        .parent()
        .filter(|p| !p.as_os_str().is_empty())
        .unwrap_or(Path::new("."));
    let file_name = path
        .file_name()
        .and_then(|n| n.to_str())
        .ok_or_else(|| "目标文件名无效，无法安全保存".to_string())?;
    let nonce = SystemTime::now()
        .duration_since(UNIX_EPOCH)
        .map(|d| d.as_nanos())
        .unwrap_or(0);

    let mut temp = None;
    for n in 0..100u32 {
        let candidate = parent.join(format!(
            ".{file_name}.{}.{}.{}.tmp.xlsx",
            std::process::id(),
            nonce,
            n
        ));
        if !candidate.exists() {
            temp = Some(candidate);
            break;
        }
    }
    let temp = temp.ok_or_else(|| "无法分配安全的临时保存文件名".to_string())?;
    if let Err(e) = write_workbook_xlsx(wb, layouts, &temp) {
        let _ = fs::remove_file(&temp);
        return Err(e);
    }

    let validation = (|| -> Result<(), String> {
        let mut check: Xlsx<_> = open_workbook(&temp)
            .map_err(|e| format!("保存后校验失败：生成的 XLSX 无法重新打开: {e}"))?;
        let actual = check.sheet_names().to_vec();
        let mut used = HashSet::new();
        let expected: Vec<String> = wb
            .sheets
            .iter()
            .enumerate()
            .map(|(i, sh)| unique_sheet_name(&sh.name, i, &mut used))
            .collect();
        if actual != expected {
            return Err(format!("保存后校验失败：工作表列表不一致，预期 {} 张，实际 {} 张", expected.len(), actual.len()));
        }
        for (idx, name) in actual.iter().enumerate() {
            check
                .worksheet_range(name)
                .map_err(|e| format!("保存后校验失败：工作表 [{name}] 无法读取: {e}"))?;
            let expected_formula_count = wb.sheets[idx].formulas.len();
            let actual_formula_count = check
                .worksheet_formula(name)
                .map_err(|e| format!("保存后校验失败：工作表 [{name}] 公式读取失败: {e}"))?
                .rows()
                .flatten()
                .filter(|formula| !formula.is_empty())
                .count();
            if actual_formula_count != expected_formula_count {
                return Err(format!(
                    "保存后校验失败：工作表 [{name}] 公式数量不一致，预期 {expected_formula_count} 个，实际 {actual_formula_count} 个"
                ));
            }
            let expected_merge_count = wb.sheets[idx].merges.len();
            let actual_merge_count = check
                .merge_cells_by_sheet_name(name)
                .map_err(|e| format!("保存后校验失败：工作表 [{name}] 合并区域读取失败: {e}"))?
                .len();
            if actual_merge_count != expected_merge_count {
                return Err(format!(
                    "保存后校验失败：工作表 [{name}] 合并区域数量不一致，预期 {expected_merge_count} 个，实际 {actual_merge_count} 个"
                ));
            }
        }
        Ok(())
    })();
    if let Err(e) = validation {
        let _ = fs::remove_file(&temp);
        return Err(e);
    }

    if path.exists() {
        let mut backup_os = path.as_os_str().to_os_string();
        backup_os.push(".bak");
        let backup = std::path::PathBuf::from(backup_os);
        if let Err(e) = fs::copy(path, &backup) {
            let _ = fs::remove_file(&temp);
            return Err(format!("创建原文件备份失败，已取消覆盖: {e}"));
        }
        let rollback = parent.join(format!(
            ".{file_name}.{}.{}.rollback",
            std::process::id(),
            nonce
        ));
        if let Err(e) = fs::rename(path, &rollback) {
            let _ = fs::remove_file(&temp);
            return Err(format!("无法安全暂存原文件，已取消覆盖: {e}"));
        }
        if let Err(e) = fs::rename(&temp, path) {
            let restore = fs::rename(&rollback, path);
            let _ = fs::remove_file(&temp);
            return Err(match restore {
                Ok(()) => format!("替换文件失败，原文件已恢复: {e}"),
                Err(re) => format!(
                    "替换失败: {e}；原文件恢复失败: {re}，原文件暂存于 {}",
                    rollback.display()
                ),
            });
        }
        let _ = fs::remove_file(&rollback);
    } else if let Err(e) = fs::rename(&temp, path) {
        let _ = fs::remove_file(&temp);
        return Err(format!("移动已校验文件失败: {e}"));
    }
    Ok(())
}

#[cfg(test)]
mod file_safety_tests {
    use super::*;

    #[test]
    fn floating_point_values_keep_available_precision() {
        let value = convert_cell(&Data::Float(0.123456789012345));
        assert_eq!(value.text, "0.123456789012345");
    }

    #[test]
    fn tsv_uses_tab_delimiter_case_insensitively() {
        assert_eq!(csv_delimiter(Path::new("sample.tsv")), b'\\t');
        assert_eq!(csv_delimiter(Path::new("SAMPLE.TSV")), b'\\t');
        assert_eq!(csv_delimiter(Path::new("sample.csv")), b',');
    }

    #[test]
    fn sheet_names_are_sanitized_to_excel_constraints() {
        assert_eq!(sanitize_sheet_name("A/B:C*D?E[F]G", 0), "ABCDEFG");
        assert_eq!(sanitize_sheet_name("   ", 1), "Sheet2");
        assert_eq!(sanitize_sheet_name("abcdefghijklmnopqrstuvwxyz123456789", 0).len(), 31);
        let mut used = HashSet::new();
        assert_eq!(unique_sheet_name("A/B", 0, &mut used), "AB");
        assert_eq!(unique_sheet_name("AB", 1, &mut used), "AB (2)");
    }
}
