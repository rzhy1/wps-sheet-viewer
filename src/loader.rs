use crate::model::{
    AutoFilterRange, BorderEdge, BorderStyle, CellKind, CellStyle, CellValue, DefinedName, HAlign, MergeRange, SheetData,
    SheetLayoutState, SourceFormat, VAlign, WorkbookData, WorkbookRiskInfo,
};
use crate::theme::{col_to_excel_name, parse_excel_coord};
use calamine::{open_workbook, Data, Dimensions, Ods, Reader, SheetVisible, Xls, Xlsb, Xlsx};
use encoding_rs::{GB18030, UTF_16BE, UTF_16LE};
use quick_xml::events::Event;
use quick_xml::Reader as XmlReader;
use quick_xml::XmlVersion;
use rust_xlsxwriter::{Color, ExcelDateTime, Format, FormatAlign, FormatBorder, Formula, Workbook};
use std::collections::{HashMap, HashSet};
use std::fs::File;
use std::io::{Read, Write};
use std::path::{Path, PathBuf};
use std::sync::atomic::{AtomicU64, Ordering};

static TEMP_SAVE_COUNTER: AtomicU64 = AtomicU64::new(0);
use zip::write::SimpleFileOptions;
use zip::{ZipArchive, ZipWriter};

/// 单条 XML 文本读取上限（64 MiB），防止恶意 ZIP 炸弹导致 OOM
const MAX_XML_BYTES: u64 = 64 * 1024 * 1024;
/// 单个 CSV/TSV 最大允许读取字节数（256 MiB）
const MAX_TEXT_SHEET_BYTES: u64 = 256 * 1024 * 1024;

#[derive(Clone, Copy, PartialEq, Eq)]
enum ContainerKind {
    Zip,
    Ole2,
    Text,
    Unknown,
}

#[derive(Clone, Debug, Default)]
struct BiffFontDef {
    height_twips: u16,
    bold: bool,
    italic: bool,
    color_index: u16,
}

struct BiffStyleData {
    styles: Vec<CellStyle>,
    xf_to_style_idx: Vec<u32>,
    cells_by_sheet: HashMap<String, HashMap<(usize, usize), u16>>,
    row_heights_by_sheet: HashMap<String, HashMap<usize, f32>>,
    col_widths_by_sheet: HashMap<String, HashMap<usize, f32>>,
    hidden_cols_by_sheet: HashMap<String, HashSet<usize>>,
    defined_name_scopes: Vec<(Option<usize>, bool)>,
}

fn biff_u16(data: &[u8], offset: usize) -> Option<u16> {
    Some(u16::from_le_bytes(data.get(offset..offset + 2)?.try_into().ok()?))
}

fn biff_u32(data: &[u8], offset: usize) -> Option<u32> {
    Some(u32::from_le_bytes(data.get(offset..offset + 4)?.try_into().ok()?))
}

fn decode_biff8_chars(data: &[u8], char_count: usize, flags: u8) -> Option<String> {
    if flags & 0x01 != 0 {
        let byte_count = char_count.checked_mul(2)?;
        let bytes = data.get(..byte_count)?;
        let units = bytes
            .chunks_exact(2)
            .map(|pair| u16::from_le_bytes([pair[0], pair[1]]))
            .collect::<Vec<_>>();
        Some(String::from_utf16_lossy(&units))
    } else {
        let bytes = data.get(..char_count)?;
        // BIFF8 的压缩 Unicode 字符串表示 U+0000..U+00FF，不应按 Windows-1252 扩展映射。
        Some(bytes.iter().map(|byte| char::from(*byte)).collect())
    }
}

fn biff_default_palette() -> Vec<Option<[u8; 3]>> {
    // BIFF8 固定色索引 0..7，以及默认可变调色板 8..63。
    let fixed = [
        [0, 0, 0],
        [255, 255, 255],
        [255, 0, 0],
        [0, 255, 0],
        [0, 0, 255],
        [255, 255, 0],
        [255, 0, 255],
        [0, 255, 255],
    ];
    let indexed = [
        [0, 0, 0], [255, 255, 255], [255, 0, 0], [0, 255, 0],
        [0, 0, 255], [255, 255, 0], [255, 0, 255], [0, 255, 255],
        [128, 0, 0], [0, 128, 0], [0, 0, 128], [128, 128, 0],
        [128, 0, 128], [0, 128, 128], [192, 192, 192], [128, 128, 128],
        [153, 153, 255], [153, 51, 102], [255, 255, 204], [204, 255, 255],
        [102, 0, 102], [255, 128, 128], [0, 102, 204], [204, 204, 255],
        [0, 0, 128], [255, 0, 255], [255, 255, 0], [0, 255, 255],
        [128, 0, 128], [128, 0, 0], [0, 128, 128], [0, 0, 255],
        [0, 204, 255], [204, 255, 255], [204, 255, 204], [255, 255, 153],
        [153, 204, 255], [255, 153, 204], [204, 153, 255], [255, 204, 153],
        [51, 102, 255], [51, 204, 204], [153, 204, 0], [255, 204, 0],
        [255, 153, 0], [255, 102, 0], [102, 102, 153], [150, 150, 150],
        [0, 51, 102], [51, 153, 102], [0, 51, 0], [51, 51, 0],
        [153, 51, 0], [153, 51, 102], [51, 51, 153], [51, 51, 51],
    ];
    let mut palette = vec![None; 64];
    for (idx, color) in fixed.into_iter().enumerate() {
        palette[idx] = Some(color);
    }
    for (idx, color) in indexed.into_iter().enumerate() {
        palette[idx + 8] = Some(color);
    }
    palette
}

fn biff_palette_color(palette: &[Option<[u8; 3]>], index: u16) -> Option<[u8; 3]> {
    if index == 0x7FFF {
        return None;
    }
    palette.get(index as usize).copied().flatten()
}

fn biff_border_style(code: u32) -> BorderStyle {
    match code {
        1 => BorderStyle::Thin,
        2 | 10 | 12 => BorderStyle::Medium,
        3 | 8 | 9 | 11 | 13 => BorderStyle::Dashed,
        4 => BorderStyle::Dotted,
        5 => BorderStyle::Thick,
        6 => BorderStyle::Double,
        7 => BorderStyle::Dotted,
        _ => BorderStyle::None,
    }
}

fn biff_border_edge(
    code: u32,
    color_index: u16,
    palette: &[Option<[u8; 3]>],
) -> BorderEdge {
    let style = biff_border_style(code);
    BorderEdge {
        style,
        color: if style == BorderStyle::None {
            None
        } else {
            biff_palette_color(palette, color_index)
        },
    }
}

fn biff_builtin_num_format(index: u16) -> Option<String> {
    let value = match index {
        0 => "General",
        1 => "0",
        2 => "0.00",
        3 => "#,##0",
        4 => "#,##0.00",
        5 => "$#,##0;($#,##0)",
        6 => "$#,##0;[Red]($#,##0)",
        7 => "$#,##0.00;($#,##0.00)",
        8 => "$#,##0.00;[Red]($#,##0.00)",
        9 => "0%",
        10 => "0.00%",
        11 => "0.00E+00",
        12 => "# ?/?",
        13 => "# ??/??",
        14 => "m/d/yy",
        15 => "d-mmm-yy",
        16 => "d-mmm",
        17 => "mmm-yy",
        18 => "h:mm AM/PM",
        19 => "h:mm:ss AM/PM",
        20 => "h:mm",
        21 => "h:mm:ss",
        22 => "m/d/yy h:mm",
        37 => "#,##0;(#,##0)",
        38 => "#,##0;[Red](#,##0)",
        39 => "#,##0.00;(#,##0.00)",
        40 => "#,##0.00;[Red](#,##0.00)",
        41 => "#,##0;(#,##0);-",
        42 => "$#,##0;($#,##0);-",
        43 => "#,##0.00;(#,##0.00);-",
        44 => "$#,##0.00;($#,##0.00);-",
        45 => "mm:ss",
        46 => "[h]:mm:ss",
        47 => "mm:ss.0",
        48 => "##0.0E+0",
        49 => "@",
        _ => return None,
    };
    Some(value.to_string())
}

fn parse_biff8_style_data(stream: &[u8]) -> Option<BiffStyleData> {
    let mut fonts: HashMap<u16, BiffFontDef> = HashMap::new();
    let mut next_font_index = 0u16;
    let mut custom_num_formats: HashMap<u16, String> = HashMap::new();
    let mut palette = biff_default_palette();
    let mut raw_xfs: Vec<Vec<u8>> = Vec::new();
    let mut sheet_offsets: Vec<(String, usize)> = Vec::new();
    let mut defined_name_scopes: Vec<(Option<usize>, bool)> = Vec::new();

    let mut pos = 0usize;
    let mut globals_eof = false;
    while pos.checked_add(4)? <= stream.len() {
        let record_id = biff_u16(stream, pos)?;
        let record_len = biff_u16(stream, pos + 2)? as usize;
        let payload_start = pos + 4;
        let payload_end = payload_start.checked_add(record_len)?;
        let payload = stream.get(payload_start..payload_end)?;

        match record_id {
            0x0031 if payload.len() >= 16 => {
                if next_font_index == 4 {
                    next_font_index = 5;
                }
                let height_twips = biff_u16(payload, 0)?;
                let flags = biff_u16(payload, 2)?;
                let color_index = biff_u16(payload, 4)?;
                let bold_weight = biff_u16(payload, 6)?;
                fonts.insert(
                    next_font_index,
                    BiffFontDef {
                        height_twips,
                        bold: bold_weight >= 700,
                        italic: flags & 0x0002 != 0,
                        color_index,
                    },
                );
                next_font_index = next_font_index.saturating_add(1);
            }
            0x041E if payload.len() >= 5 => {
                let format_index = biff_u16(payload, 0)?;
                let char_count = biff_u16(payload, 2)? as usize;
                let flags = payload[4];
                if let Some(value) = decode_biff8_chars(payload.get(5..)?, char_count, flags) {
                    custom_num_formats.insert(format_index, value);
                }
            }
            0x0092 if payload.len() >= 2 => {
                let count = biff_u16(payload, 0)? as usize;
                for i in 0..count.min(56) {
                    let offset = 2 + i * 4;
                    if let Some(rgb) = payload.get(offset..offset + 3) {
                        palette[8 + i] = Some([rgb[0], rgb[1], rgb[2]]);
                    }
                }
            }
            0x00E0 if payload.len() >= 20 => raw_xfs.push(payload[..20].to_vec()),
            0x0018 if payload.len() >= 14 => {
                let flags = biff_u16(payload, 0)?;
                let local_sheet = biff_u16(payload, 8)?;
                defined_name_scopes.push((
                    (local_sheet > 0).then_some(local_sheet.saturating_sub(1) as usize),
                    flags & 0x0001 != 0,
                ));
            }
            0x0085 if payload.len() >= 8 => {
                let sheet_offset = biff_u32(payload, 0)? as usize;
                let sheet_type = payload[5];
                let char_count = payload[6] as usize;
                let flags = payload[7];
                if sheet_type == 0 {
                    let name = decode_biff8_chars(payload.get(8..)?, char_count, flags)?;
                    sheet_offsets.push((name, sheet_offset));
                }
            }
            0x002F => return None, // FILEPASS：加密工作簿，不能安全解析其后记录。
            0x000A => {
                globals_eof = true;
                break;
            }
            _ => {}
        }
        pos = payload_end;
    }

    if !globals_eof || raw_xfs.is_empty() || sheet_offsets.is_empty() {
        return None;
    }

    let mut styles = vec![CellStyle::default()];
    let mut xf_to_style_idx = Vec::with_capacity(raw_xfs.len());
    for xf in &raw_xfs {
        let font_index = biff_u16(xf, 0)?;
        let format_index = biff_u16(xf, 2)?;
        let alignment = xf[6];
        let border1 = biff_u32(xf, 10)?;
        let border2 = biff_u32(xf, 14)?;
        let fill = biff_u16(xf, 18)?;

        let font = fonts.get(&font_index).cloned().unwrap_or_default();
        let mut style = CellStyle {
            bold: font.bold,
            italic: font.italic,
            font_size: (font.height_twips > 0).then_some(font.height_twips as f32 / 20.0),
            font_color: biff_palette_color(&palette, font.color_index),
            h_align: match alignment & 0x07 {
                1 => HAlign::Left,
                2 | 6 => HAlign::Center,
                3 => HAlign::Right,
                _ => HAlign::General,
            },
            v_align: match (alignment >> 4) & 0x07 {
                0 => VAlign::Top,
                2 | 3 => VAlign::Bottom,
                _ => VAlign::Center,
            },
            wrap_text: alignment & 0x08 != 0,
            num_fmt: custom_num_formats
                .get(&format_index)
                .cloned()
                .or_else(|| biff_builtin_num_format(format_index)),
            ..CellStyle::default()
        };

        let left_style = border1 & 0x0F;
        let right_style = (border1 >> 4) & 0x0F;
        let top_style = (border1 >> 8) & 0x0F;
        let bottom_style = (border1 >> 12) & 0x0F;
        let left_color = ((border1 >> 16) & 0x7F) as u16;
        let right_color = ((border1 >> 23) & 0x7F) as u16;
        let top_color = (border2 & 0x7F) as u16;
        let bottom_color = ((border2 >> 7) & 0x7F) as u16;

        style.border_left = biff_border_edge(left_style, left_color, &palette);
        style.border_right = biff_border_edge(right_style, right_color, &palette);
        style.border_top = biff_border_edge(top_style, top_color, &palette);
        style.border_bottom = biff_border_edge(bottom_style, bottom_color, &palette);

        let fill_pattern = (border2 >> 26) & 0x3F;
        let fill_foreground = fill & 0x7F;
        if fill_pattern != 0 {
            style.bg_color = biff_palette_color(&palette, fill_foreground);
        }

        styles.push(style);
        xf_to_style_idx.push((styles.len() - 1) as u32);
    }

    let mut cells_by_sheet = HashMap::new();
    let mut row_heights_by_sheet = HashMap::new();
    let mut col_widths_by_sheet = HashMap::new();
    let mut hidden_cols_by_sheet = HashMap::new();
    for (sheet_name, sheet_offset) in sheet_offsets {
        if sheet_offset >= stream.len() {
            continue;
        }
        let mut cells = HashMap::new();
        let mut row_heights = HashMap::new();
        let mut col_widths = HashMap::new();
        let mut hidden_cols = HashSet::new();
        let mut sheet_pos = sheet_offset;
        while sheet_pos.checked_add(4)? <= stream.len() {
            let record_id = biff_u16(stream, sheet_pos)?;
            let record_len = biff_u16(stream, sheet_pos + 2)? as usize;
            let payload_start = sheet_pos + 4;
            let payload_end = payload_start.checked_add(record_len)?;
            let payload = stream.get(payload_start..payload_end)?;

            match record_id {
                0x0208 if payload.len() >= 16 => {
                    let row = biff_u16(payload, 0)? as usize;
                    let height_twips = biff_u16(payload, 6)?;
                    if height_twips > 0 {
                        // BIFF 行高使用 twips（1/20 磅）；界面尺寸按像素保存。
                        row_heights.insert(row, height_twips as f32 / 20.0 * (4.0 / 3.0));
                    }
                }
                0x007D if payload.len() >= 12 => {
                    let first_col = biff_u16(payload, 0)? as usize;
                    let last_col = biff_u16(payload, 2)? as usize;
                    let width_256 = biff_u16(payload, 4)? as f32;
                    let flags = biff_u16(payload, 8)?;
                    let width_px = (width_256 / 256.0) * 7.6 + 10.0;
                    if first_col <= last_col && last_col < 16_384 {
                        for col in first_col..=last_col {
                            col_widths.insert(col, width_px);
                            if flags & 0x0001 != 0 {
                                hidden_cols.insert(col);
                            }
                        }
                    }
                }
                0x0201 | 0x0203 | 0x0204 | 0x0205 | 0x0006 | 0x007E | 0x027E | 0x00D6 | 0x00FD
                    if payload.len() >= 6 =>
                {
                    let row = biff_u16(payload, 0)? as usize;
                    let col = biff_u16(payload, 2)? as usize;
                    let xf = biff_u16(payload, 4)?;
                    cells.insert((row, col), xf);
                }
                0x00BD if payload.len() >= 10 => {
                    let row = biff_u16(payload, 0)? as usize;
                    let first_col = biff_u16(payload, 2)? as usize;
                    let last_col = biff_u16(payload, payload.len() - 2)? as usize;
                    let entries = payload.get(4..payload.len() - 2)?;
                    if entries.len() % 6 == 0 {
                        for (i, entry) in entries.chunks_exact(6).enumerate() {
                            if first_col + i <= last_col {
                                cells.insert((row, first_col + i), biff_u16(entry, 0)?);
                            }
                        }
                    }
                }
                0x00BE if payload.len() >= 8 => {
                    let row = biff_u16(payload, 0)? as usize;
                    let first_col = biff_u16(payload, 2)? as usize;
                    let last_col = biff_u16(payload, payload.len() - 2)? as usize;
                    let entries = payload.get(4..payload.len() - 2)?;
                    if entries.len() % 2 == 0 {
                        for (i, entry) in entries.chunks_exact(2).enumerate() {
                            if first_col + i <= last_col {
                                cells.insert((row, first_col + i), biff_u16(entry, 0)?);
                            }
                        }
                    }
                }
                0x000A => break,
                _ => {}
            }
            sheet_pos = payload_end;
        }
        cells_by_sheet.insert(sheet_name.clone(), cells);
        row_heights_by_sheet.insert(sheet_name.clone(), row_heights);
        col_widths_by_sheet.insert(sheet_name.clone(), col_widths);
        hidden_cols_by_sheet.insert(sheet_name, hidden_cols);
    }

    Some(BiffStyleData {
        styles,
        xf_to_style_idx,
        cells_by_sheet,
        row_heights_by_sheet,
        col_widths_by_sheet,
        hidden_cols_by_sheet,
        defined_name_scopes,
    })
}

fn load_ole2_biff_style_data(path: &Path) -> Option<BiffStyleData> {
    let mut compound = cfb::open(path).ok()?;
    for stream_name in ["/Workbook", "/Book"] {
        if !compound.is_stream(stream_name) {
            continue;
        }
        let mut stream = compound.open_stream(stream_name).ok()?;
        if stream.len() > 512 * 1024 * 1024 {
            return None;
        }
        let mut bytes = Vec::with_capacity(stream.len() as usize);
        stream.read_to_end(&mut bytes).ok()?;
        return parse_biff8_style_data(&bytes);
    }
    None
}

fn apply_ole2_biff_styles(path: &Path, workbook: &mut WorkbookData) -> bool {
    let Some(parsed) = load_ole2_biff_style_data(path) else {
        return false;
    };

    // Calamine 已解析 NAME 记录的名称与公式；这里补回 BIFF 中的局部作用域和 hidden 标记。
    if parsed.defined_name_scopes.len() == workbook.risk_info.defined_names.len() {
        for (defined_name, (local_sheet_id, hidden)) in workbook
            .risk_info
            .defined_names
            .iter_mut()
            .zip(parsed.defined_name_scopes.iter().copied())
        {
            defined_name.local_sheet_id = local_sheet_id;
            defined_name.hidden = hidden;
            if let Some(sheet_idx) = local_sheet_id {
                if let Some(sheet) = workbook.sheets.get(sheet_idx) {
                    let prefix = format!("{}!", sheet.name);
                    if let Some(formula) = defined_name.formula.strip_prefix(&prefix) {
                        defined_name.formula = formula.to_string();
                    }
                }
            }
        }
    } else if !workbook.risk_info.defined_names.is_empty() {
        workbook.risk_info.metadata_scan_incomplete = true;
    }

    let mut matched_sheet = false;
    for sheet in &mut workbook.sheets {
        let Some(cell_styles) = parsed.cells_by_sheet.get(&sheet.name) else {
            continue;
        };
        matched_sheet = true;
        sheet.styles = parsed.styles.clone();
        if let Some(widths) = parsed.col_widths_by_sheet.get(&sheet.name) {
            sheet.col_widths_hint = widths.clone();
        }
        if let Some(heights) = parsed.row_heights_by_sheet.get(&sheet.name) {
            sheet.row_heights_hint = heights.clone();
        }
        if let Some(hidden_cols) = parsed.hidden_cols_by_sheet.get(&sheet.name) {
            sheet.hidden_cols_hint = hidden_cols.clone();
        }
        for (&(row, col), &xf_index) in cell_styles {
            let Some(style_idx) = parsed.xf_to_style_idx.get(xf_index as usize).copied() else {
                continue;
            };
            if row >= 1_048_576 || col >= 16_384 {
                continue;
            }
            if sheet.rows.len() <= row {
                sheet.rows.resize_with(row + 1, Vec::new);
            }
            if sheet.rows[row].len() <= col {
                sheet.rows[row].resize_with(col + 1, CellValue::default);
            }
            sheet.rows[row][col].style_idx = style_idx;
            sheet.col_count = sheet.col_count.max(col + 1);
        }
    }
    matched_sheet
}

fn sniff_container(path: &Path) -> std::io::Result<ContainerKind> {
    let mut file = File::open(path)?;
    let mut magic = [0u8; 8];
    let n = file.read(&mut magic)?;

    if n >= 4 && &magic[0..4] == b"PK\x03\x04" {
        return Ok(ContainerKind::Zip);
    }
    if n >= 4 && magic[0..4] == [0xD0, 0xCF, 0x11, 0xE0] {
        return Ok(ContainerKind::Ole2);
    }
    if n == 0 {
        return Ok(ContainerKind::Text);
    }
    // UTF-16 BOM 或可打印文本文件
    if (n >= 2 && (magic[0..2] == [0xFF, 0xFE] || magic[0..2] == [0xFE, 0xFF]))
        || !magic[..n]
            .iter()
            .any(|&b| b < 0x09 || (b > 0x0D && b < 0x20))
    {
        if let Some(ext) = path.extension().and_then(|e| e.to_str()) {
            if ext.eq_ignore_ascii_case("csv") || ext.eq_ignore_ascii_case("tsv") {
                return Ok(ContainerKind::Text);
            }
        }
        // 即便扩展名未知，只要没有扩展名或文本扩展名也允许尝试文本解析
        if path.extension().is_none() {
            return Ok(ContainerKind::Text);
        }
    }
    Ok(ContainerKind::Unknown)
}

/// 真实探测 ZIP 内部结构（不盲信扩展名）
fn inspect_zip_format(path: &Path) -> Result<SourceFormat, String> {
    let file = File::open(path).map_err(|e| format!("打开文件失败: {e}"))?;
    let mut archive = ZipArchive::new(file).map_err(|e| format!("ZIP 容器损坏: {e}"))?;

    let mut has_content_xml = false;
    let mut has_workbook_bin = false;
    let mut has_vba = false;
    let mut has_workbook_xml = false;

    for i in 0..archive.len() {
        if let Ok(entry) = archive.by_index(i) {
            let Ok(name) = entry.name() else { continue };
            if name.eq_ignore_ascii_case("content.xml") {
                has_content_xml = true;
            } else if name.eq_ignore_ascii_case("xl/workbook.bin") {
                has_workbook_bin = true;
            } else if name.eq_ignore_ascii_case("xl/vbaProject.bin") {
                has_vba = true;
            } else if name.eq_ignore_ascii_case("xl/workbook.xml") {
                has_workbook_xml = true;
            }
        }
    }

    if has_content_xml && !has_workbook_xml && !has_workbook_bin {
        return Ok(SourceFormat::Ods);
    }
    if has_workbook_bin {
        return Ok(SourceFormat::Xlsb);
    }
    if has_vba {
        return Ok(SourceFormat::Xlsm);
    }
    if has_workbook_xml {
        if let Some(ext) = path.extension().and_then(|e| e.to_str()) {
            if ext.eq_ignore_ascii_case("et") || ext.eq_ignore_ascii_case("ett") {
                return Ok(SourceFormat::EtOoxml);
            }
        }
        return Ok(SourceFormat::Xlsx);
    }
    Err("ZIP 容器中未发现电子表格工作簿结构（可能不是表格文件或已加密）".to_string())
}

fn normalize_date_serial(serial: f64, date1904: bool) -> f64 {
    if date1904 { serial + 1462.0 } else { serial }
}

fn convert_cell(cell: &Data, date1904: bool) -> CellValue {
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
            date_serial: None,
        },
        Data::Int(i) => CellValue {
            text: i.to_string(),
            kind: CellKind::Number,
            style_idx: 0,
            date_serial: None,
        },
        Data::Float(f) => {
            let text = if f.fract() == 0.0 && f.abs() < 1e15 {
                format!("{:.0}", f)
            } else {
                // f64::to_string 使用最短往返表示，避免固定 10 位小数截断原始精度。
                f.to_string()
            };
            CellValue {
                text,
                kind: CellKind::Number,
                style_idx: 0,
                date_serial: None,
            }
        }
        Data::Bool(b) => CellValue {
            text: if *b { "TRUE" } else { "FALSE" }.to_string(),
            kind: CellKind::Bool,
            style_idx: 0,
            date_serial: None,
        },
        Data::DateTime(dt) => {
            let serial = dt.as_f64();
            let (y, m, d, hh, mm, ss, _) = dt.to_ymd_hms_milli();
            let text = if serial > 0.0 && serial < 1.0 {
                format!("{hh:02}:{mm:02}:{ss:02}")
            } else if hh == 0 && mm == 0 && ss == 0 {
                format!("{y:04}-{m:02}-{d:02}")
            } else {
                format!("{y:04}-{m:02}-{d:02} {hh:02}:{mm:02}:{ss:02}")
            };
            CellValue {
                text,
                kind: CellKind::Date,
                style_idx: 0,
                // 内部统一使用 1900 日期系统序列，避免另存为 XLSX 时把 1904 日期错移 1462 天。
                date_serial: Some(normalize_date_serial(serial, date1904)),
            }
        }
        Data::DateTimeIso(s) | Data::DurationIso(s) => CellValue {
            text: s.clone(),
            kind: CellKind::Date,
            style_idx: 0,
            date_serial: None,
        },
        Data::Error(e) => CellValue {
            text: format!("#{e:?}"),
            kind: CellKind::Error,
            style_idx: 0,
            date_serial: None,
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

/// 清理 Calamine 对 BIFF 中失效外部引用的占位输出，确保写出的公式仍是合法 OOXML 公式。
/// 例如 #REF!AW19 和 [PtgNameX] 都不是可安全写入的 Excel 公式文本。
fn normalize_biff_formula(formula: &str) -> (String, bool) {
    let mut normalized = formula.replace("[PtgNameX]", "#REF!");
    let mut unresolved = normalized != formula;
    if normalized.contains("Unrecognised formula") {
        return ("=#REF!".to_string(), true);
    }

    let bytes = normalized.as_bytes();
    let mut out = Vec::with_capacity(normalized.len());
    let mut i = 0usize;
    while i < bytes.len() {
        if bytes[i..].starts_with(b"#REF!") {
            out.extend_from_slice(b"#REF!");
            i += 5;
            let mut j = i;
            if bytes.get(j) == Some(&b'    wb: &mut R,
    file_name: String,
    source_format: SourceFormat,
    date1904: bool,
    merges_by_sheet: &HashMap<String, Vec<MergeRange>>,
) -> Result<WorkbookData, String>
where
    R: Reader<RS>,
    RS: Read + std::io::Seek,
    R::Error: std::fmt::Display,
{
    let sheet_names = wb.sheet_names().to_vec();
    let sheet_visibility: HashMap<String, SheetVisible> = wb
        .sheets_metadata()
        .iter()
        .map(|meta| (meta.name.clone(), meta.visible))
        .collect();
    let defined_names: Vec<DefinedName> = wb
        .defined_names()
        .iter()
        .map(|(name, formula)| DefinedName {
            name: name.clone(),
            formula: formula.clone(),
            ..DefinedName::default()
        })
        .collect();
    let defined_names_count = defined_names.len();
    let mut unresolved_biff_formula_count = 0usize;
    let mut sheets = Vec::with_capacity(sheet_names.len());

    for name in sheet_names {
        let range = wb
            .worksheet_range(&name)
            .map_err(|e| format!("读取工作表 [{name}] 失败: {e}"))?;

        // Calamine 的 Range 可能从 B2、C5 等非 A1 位置开始。
        // 内部模型使用工作表绝对坐标，因此必须补齐起始空行和空列。
        let (start_r, start_c) = range.start().unwrap_or((0, 0));
        let (height, width) = range.get_size();
        let start_r = start_r as usize;
        let start_c = start_c as usize;
        let mut rows: Vec<Vec<CellValue>> = Vec::with_capacity(start_r + height);
        rows.resize_with(start_r, Vec::new);
        for source_row in range.rows() {
            let mut row = Vec::with_capacity(start_c + source_row.len());
            row.resize_with(start_c, CellValue::default);
            row.extend(source_row.iter().map(|cell| convert_cell(cell, date1904)));
            while row.last().is_some_and(CellValue::is_trivially_empty) {
                row.pop();
            }
            rows.push(row);
        }
        while rows.last().is_some_and(|r| r.is_empty()) {
            rows.pop();
        }
        let mut col_count = start_c + width;

        let mut formulas = HashMap::new();
        if let Ok(f_range) = wb.worksheet_formula(&name) {
            let (start_r, start_c) = f_range.start().unwrap_or((0, 0));
            for (r_idx, f_row) in f_range.rows().enumerate() {
                for (c_idx, f_str) in f_row.iter().enumerate() {
                    if !f_str.is_empty() {
                        let raw_formula = format!("={f_str}");
                        let (formula, unresolved) = if matches!(
                            source_format,
                            SourceFormat::EtOle2 | SourceFormat::Xls
                        ) {
                            normalize_biff_formula(&raw_formula)
                        } else {
                            (raw_formula, false)
                        };
                        if unresolved {
                            unresolved_biff_formula_count += 1;
                        }
                        formulas.insert(
                            (start_r as usize + r_idx, start_c as usize + c_idx),
                            formula,
                        );
                    }
                }
            }
        }

        let merges = merges_by_sheet.get(&name).cloned().unwrap_or_default();
        for m in &merges {
            col_count = col_count.max(m.c1 + 1);
        }

        let visibility = sheet_visibility
            .get(&name)
            .copied()
            .unwrap_or(SheetVisible::Visible);
        let mut sheet = SheetData {
            name,
            hidden: matches!(visibility, SheetVisible::Hidden | SheetVisible::VeryHidden),
            rows,
            formulas,
            merges,
            auto_filter_range: None,
            auto_filter_xml: None,
            merge_map: HashMap::new(),
            styles: vec![CellStyle::default()],
            col_widths_hint: HashMap::new(),
            row_heights_hint: HashMap::new(),
            hidden_rows_hint: HashSet::new(),
            hidden_cols_hint: HashSet::new(),
            freeze_rows_hint: 0,
            freeze_cols_hint: 0,
            col_count,
        };
        sheet.rebuild_merge_map();
        sheets.push(sheet);
    }

    let mut risk_info = WorkbookRiskInfo::default();
    risk_info.defined_names_count = defined_names_count;
    risk_info.defined_names = defined_names;
    risk_info.hidden_sheets_count = sheets.iter().filter(|sheet| sheet.hidden).count();
    if sheets.iter().any(|sheet| {
        sheet_visibility.get(&sheet.name) == Some(&SheetVisible::VeryHidden)
    }) {
        risk_info.has_unsupported_parts = true;
        risk_info.notes.push(
            "检测到 VeryHidden 工作表；当前界面仅能保留为普通隐藏状态，无法保证写回后仍为 VeryHidden。".to_string(),
        );
    }
    if defined_names_count > 0 && risk_info.defined_names.len() == defined_names_count {
        risk_info.notes.push(format!(
            "已读取 {defined_names_count} 个命名定义；工作表级作用域将在 BIFF 元数据补齐后写回。"
        ));
    }
    if unresolved_biff_formula_count > 0 {
        risk_info.has_external_links = true;
        risk_info.has_unsupported_parts = true;
        risk_info.notes.push(format!(
            "有 {unresolved_biff_formula_count} 个公式引用了已删除的外部工作表或外部名称，已规范为 #REF! 错误值，避免生成 Excel 无法解析的公式记录。"
        ));
    }

    Ok(WorkbookData {
        file_name,
        source_format,
        risk_info,
        sheets,
    })
}

fn decode_text_bytes(bytes: &[u8]) -> (String, &'static str) {
    if bytes.starts_with(&[0xEF, 0xBB, 0xBF]) {
        let s = String::from_utf8_lossy(&bytes[3..]).into_owned();
        return (s, "UTF-8 BOM");
    }
    if bytes.starts_with(&[0xFF, 0xFE]) {
        let (cow, _, _) = UTF_16LE.decode(&bytes[2..]);
        return (cow.into_owned(), "UTF-16LE");
    }
    if bytes.starts_with(&[0xFE, 0xFF]) {
        let (cow, _, _) = UTF_16BE.decode(&bytes[2..]);
        return (cow.into_owned(), "UTF-16BE");
    }
    if let Ok(utf8) = std::str::from_utf8(bytes) {
        return (utf8.to_string(), "UTF-8");
    }
    let (cow, _, _) = GB18030.decode(bytes);
    (cow.into_owned(), "GB18030")
}

fn infer_delimited_field(value: &str) -> CellValue {
    let trimmed = value.trim();
    let unsigned = trimmed.trim_start_matches(|c| c == '-' || c == '+');
    // CSV 中的 00123、-00123 常是编号/编码，按文本保留前导零。
    if unsigned.len() > 1
        && unsigned.starts_with('0')
        && unsigned.bytes().all(|b| b.is_ascii_digit())
    {
        return CellValue {
            text: value.to_string(),
            kind: CellKind::Text,
            style_idx: 0,
            date_serial: None,
        };
    }
    CellValue::infer_from_text(value.to_string())
}

fn load_delimited_text(path: &Path, file_name: String) -> Result<WorkbookData, String> {
    let meta = std::fs::metadata(path).map_err(|e| format!("读取文件信息失败: {e}"))?;
    if meta.len() > MAX_TEXT_SHEET_BYTES {
        return Err("文本表格超过 256MB 上限，暂不支持一次性全量载入".to_string());
    }
    let bytes = std::fs::read(path).map_err(|e| format!("读取文件失败: {e}"))?;
    let (decoded, enc_name) = decode_text_bytes(&bytes);

    let is_tsv_ext = path
        .extension()
        .and_then(|e| e.to_str())
        .is_some_and(|e| e.eq_ignore_ascii_case("tsv"));

    let first_line = decoded.lines().next().unwrap_or("");
    let delimiter = if is_tsv_ext || (!first_line.contains(',') && first_line.contains('\t')) {
        b'\t'
    } else {
        b','
    };
    let source_format = if delimiter == b'\t' {
        SourceFormat::Tsv
    } else {
        SourceFormat::Csv
    };

    let mut rdr = csv::ReaderBuilder::new()
        .has_headers(false)
        .flexible(true)
        .delimiter(delimiter)
        .from_reader(decoded.as_bytes());

    let mut rows = Vec::new();
    let mut col_count = 0;
    for result in rdr.records() {
        let record = result.map_err(|e| format!("文本表格行解析错误: {e}"))?;
        let row: Vec<CellValue> = record
            .iter()
            .map(|s| infer_delimited_field(s))
            .collect();
        col_count = col_count.max(row.len());
        rows.push(row);
    }

    let mut risk_info = WorkbookRiskInfo::default();
    risk_info.notes.push(format!(
        "已按 {enc_name} 编码载入（分隔符: {}）",
        if delimiter == b'\t' { "Tab" } else { "逗号" }
    ));

    Ok(WorkbookData {
        file_name,
        source_format,
        risk_info,
        sheets: vec![SheetData {
            name: if delimiter == b'\t' {
                "TSV 数据"
            } else {
                "CSV 数据"
            }
            .to_string(),
            rows,
            col_count,
            ..Default::default()
        }],
    })
}

pub fn load_spreadsheet(path: &Path) -> Result<WorkbookData, String> {
    let file_name = path
        .file_name()
        .map(|s| s.to_string_lossy().to_string())
        .unwrap_or_else(|| "未命名".to_string());

    let container = sniff_container(path).map_err(|e| format!("打开文件失败: {e}"))?;

    match container {
        ContainerKind::Zip => {
            let fmt = inspect_zip_format(path)?;
            match fmt {
                SourceFormat::Ods => {
                    let mut wb: Ods<_> =
                        open_workbook(path).map_err(|e| format!("ODS 解析失败: {e}"))?;
                    let mut out = extract_from_reader(&mut wb, file_name, fmt, false, &HashMap::new())?;
                    out.risk_info
                        .notes
                        .push("ODS 样式与公式仅支持基础读取，保存时需另存为 .xlsx".to_string());
                    Ok(out)
                }
                SourceFormat::Xlsb => {
                    let mut wb: Xlsb<_> =
                        open_workbook(path).map_err(|e| format!("XLSB 解析失败: {e}"))?;
                    let date1904 = wb.has_1904_epoch();
                    let mut out = extract_from_reader(&mut wb, file_name, fmt, date1904, &HashMap::new())?;
                    out.risk_info.notes.push(
                        "XLSB 为二进制工作簿，暂不支持直接写回 XLSB，可另存为 .xlsx".to_string(),
                    );
                    Ok(out)
                }
                SourceFormat::Xlsx | SourceFormat::Xlsm | SourceFormat::EtOoxml => {
                    // 注意：即使文件后缀是 .et/.ett，只要内部是 OOXML，calamine::Xlsx 也能打开
                    let mut wb: Xlsx<_> = open_workbook(path)
                        .map_err(|e| format!("无法按 OOXML 解析工作簿（可能已加密或损坏）: {e}"))?;
                    let names = wb.sheet_names().to_vec();
                    let mut merges_map = HashMap::new();
                    for name in &names {
                        if let Ok(dims) = wb.merge_cells_by_sheet_name(name) {
                            merges_map.insert(name.clone(), convert_dims(dims));
                        }
                    }
                    let date1904 = wb.has_1904_epoch();
                    let mut workbook = extract_from_reader(&mut wb, file_name, fmt, date1904, &merges_map)?;
                    enrich_ooxml_styles_and_risks(path, &mut workbook);
                    Ok(workbook)
                }
                _ => Err("不支持的 ZIP 容器表格格式".to_string()),
            }
        }
        ContainerKind::Ole2 => {
            let fmt = if path
                .extension()
                .and_then(|e| e.to_str())
                .is_some_and(|e| e.eq_ignore_ascii_case("et") || e.eq_ignore_ascii_case("ett"))
            {
                SourceFormat::EtOle2
            } else {
                SourceFormat::Xls
            };
            let mut wb: Xls<_> = open_workbook(path).map_err(|e| {
                format!("无法按 OLE2/BIFF8 解析（可能已加密或为早期 WPS 私有二进制流）: {e}")
            })?;
            let names = wb.sheet_names().to_vec();
            let mut merges_map = HashMap::new();
            for name in &names {
                if let Ok(dims) = wb.merge_cells_by_sheet_name(name) {
                    merges_map.insert(name.clone(), convert_dims(dims));
                }
            }
            let date1904 = wb.has_1904_epoch();
            let mut workbook = extract_from_reader(&mut wb, file_name, fmt, date1904, &merges_map)?;
            let styles_applied = apply_ole2_biff_styles(path, &mut workbook);
            workbook.risk_info.has_unsupported_parts = true;
            if styles_applied {
                workbook.risk_info.notes.push(
                    "已从 OLE2/BIFF 工作簿流解析并恢复单元格字体、颜色、填充、边框、对齐及常见数字格式；复杂图案填充以主色近似，其他 BIFF 专有对象仍可能无法无损保留。"
                        .to_string(),
                );
            } else {
                workbook.risk_info.notes.push(
                    "已读取 OLE2/BIFF 单元格数据与合并区域，但未能识别兼容的 BIFF8 样式流；原字体、填充、边框和数字格式可能无法保留。"
                        .to_string(),
                );
            }
            Ok(workbook)
        }
        ContainerKind::Text => load_delimited_text(path, file_name),
        ContainerKind::Unknown => Err("不支持或已加密的文件格式（无法识别文件头）".to_string()),
    }
}

// ======================= OOXML 安全 XML 读取与样式/风险探测 =======================

fn read_zip_string(archive: &mut ZipArchive<File>, path: &str) -> Option<String> {
    let normalized = path.trim_start_matches('/');
    let entry = archive.by_name(normalized).ok()?;
    if entry.size() > MAX_XML_BYTES {
        return None;
    }
    let mut limited = entry.take(MAX_XML_BYTES + 1);
    let mut buf = Vec::new();
    limited.read_to_end(&mut buf).ok()?;
    if buf.len() as u64 > MAX_XML_BYTES {
        return None;
    }
    String::from_utf8(buf).ok()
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

fn builtin_num_fmt(id: u32) -> Option<&'static str> {
    match id {
        1 => Some("0"),
        2 => Some("0.00"),
        3 => Some("#,##0"),
        4 => Some("#,##0.00"),
        9 => Some("0%"),
        10 => Some("0.00%"),
        11 => Some("0.00E+00"),
        14 => Some("yyyy-mm-dd"),
        15 => Some("d-mmm-yy"),
        16 => Some("d-mmm"),
        17 => Some("mmm-yy"),
        18 => Some("h:mm AM/PM"),
        19 => Some("h:mm:ss AM/PM"),
        20 => Some("h:mm"),
        21 => Some("h:mm:ss"),
        22 => Some("yyyy-mm-dd h:mm"),
        37 => Some("#,##0;(#,##0)"),
        38 => Some("#,##0;[Red](#,##0)"),
        39 => Some("#,##0.00;(#,##0.00)"),
        40 => Some("#,##0.00;[Red](#,##0.00)"),
        45 => Some("mm:ss"),
        46 => Some("[h]:mm:ss"),
        47 => Some("mmss.0"),
        _ => None,
    }
}

fn parse_theme_colors(xml: &str) -> Vec<[u8; 3]> {
    let mut colors = default_office_theme();
    let mut reader = XmlReader::from_str(xml);
    let mut current_slot: Option<usize> = None;

    loop {
        match reader.read_event() {
            Ok(Event::Start(e)) => match e.name().as_ref() {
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
            },
            Ok(Event::Empty(e)) => {
                if let Some(slot) = current_slot {
                    if matches!(
                        e.name().as_ref(),
                        "a:srgbClr" | "srgbClr" | "a:sysClr" | "sysClr"
                    ) {
                        for attr in e.attributes().flatten() {
                            if matches!(attr.key.as_ref(), "val" | "lastClr") {
                                if let Ok(s) = std::str::from_utf8(attr.value.as_bytes()) {
                                    if let Some(rgb) = parse_hex_rgb(s) {
                                        colors[slot] = rgb;
                                    }
                                }
                            }
                        }
                    }
                }
            }
            Ok(Event::End(e)) => {
                if matches!(
                    e.name().as_ref(),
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
        let Ok(val_s) = std::str::from_utf8(attr.value.as_bytes()) else {
            continue;
        };
        match attr.key.as_ref() {
            "rgb" => rgb = parse_hex_rgb(val_s),
            "theme" => theme_idx = val_s.parse::<usize>().ok(),
            "indexed" => indexed_idx = val_s.parse::<usize>().ok(),
            "tint" => tint = val_s.parse::<f64>().unwrap_or(0.0),
            _ => {}
        }
    }

    let base = if let Some(c) = rgb {
        Some(c)
    } else if let Some(ti) = theme_idx {
        theme.get(ti).copied()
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
    let mut custom_num_fmts: HashMap<u32, String> = HashMap::new();
    let mut indexed: Vec<Option<[u8; 3]>> = Vec::new();
    let mut fonts: Vec<FontDef> = Vec::new();
    let mut fills: Vec<FillDef> = Vec::new();
    let mut borders: Vec<BorderDef> = Vec::new();
    let mut xfs: Vec<CellStyle> = Vec::new();

    #[derive(PartialEq, Eq)]
    enum Section {
        None,
        NumFmts,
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
    let mut cur_xf: Option<CellStyle> = None;

    let mut reader = XmlReader::from_str(xml);

    loop {
        match reader.read_event() {
            Ok(Event::Start(e)) => match e.name().as_ref() {
                "numFmts" => sec = Section::NumFmts,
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
                            if let Ok(s) = std::str::from_utf8(a.value.as_bytes()) {
                                cur_border.left.style = parse_border_style_str(s);
                            }
                        }
                    }
                }
                "right" if in_border => {
                    b_side = BorderSide::Right;
                    for a in e.attributes().flatten() {
                        if a.key.as_ref() == "style" {
                            if let Ok(s) = std::str::from_utf8(a.value.as_bytes()) {
                                cur_border.right.style = parse_border_style_str(s);
                            }
                        }
                    }
                }
                "top" if in_border => {
                    b_side = BorderSide::Top;
                    for a in e.attributes().flatten() {
                        if a.key.as_ref() == "style" {
                            if let Ok(s) = std::str::from_utf8(a.value.as_bytes()) {
                                cur_border.top.style = parse_border_style_str(s);
                            }
                        }
                    }
                }
                "bottom" if in_border => {
                    b_side = BorderSide::Bottom;
                    for a in e.attributes().flatten() {
                        if a.key.as_ref() == "style" {
                            if let Ok(s) = std::str::from_utf8(a.value.as_bytes()) {
                                cur_border.bottom.style = parse_border_style_str(s);
                            }
                        }
                    }
                }
                "xf" if sec == Section::CellXfs => {
                    cur_xf = Some(parse_xf_attrs(
                        &e,
                        &fonts,
                        &fills,
                        &borders,
                        &custom_num_fmts,
                    ));
                }
                _ => {}
            },
            Ok(Event::Empty(e)) => match e.name().as_ref() {
                "numFmt" if sec == Section::NumFmts => {
                    let mut id = None;
                    let mut code = None;
                    for a in e.attributes().flatten() {
                        if a.key.as_ref() == "numFmtId" {
                            if let Ok(s) = std::str::from_utf8(a.value.as_bytes()) {
                                id = s.parse::<u32>().ok();
                            }
                        } else if a.key.as_ref() == "formatCode" {
                            if let Ok(v) = a.normalized_value(XmlVersion::Implicit1_0) {
                                code = Some(v.into_owned());
                            }
                        }
                    }
                    if let (Some(i), Some(c)) = (id, code) {
                        custom_num_fmts.insert(i, c);
                    }
                }
                "rgbColor" if sec == Section::IndexedColors => {
                    let mut c = None;
                    for a in e.attributes().flatten() {
                        if a.key.as_ref() == "rgb" {
                            if let Ok(s) = std::str::from_utf8(a.value.as_bytes()) {
                                c = parse_hex_rgb(s);
                            }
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
                            if let Ok(s) = std::str::from_utf8(a.value.as_bytes()) {
                                cur_font.size = s.parse::<f32>().ok();
                            }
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
                            if let Ok(s) = std::str::from_utf8(a.value.as_bytes()) {
                                cur_border.left.style = parse_border_style_str(s);
                            }
                        }
                    }
                }
                "right" if in_border => {
                    for a in e.attributes().flatten() {
                        if a.key.as_ref() == "style" {
                            if let Ok(s) = std::str::from_utf8(a.value.as_bytes()) {
                                cur_border.right.style = parse_border_style_str(s);
                            }
                        }
                    }
                }
                "top" if in_border => {
                    for a in e.attributes().flatten() {
                        if a.key.as_ref() == "style" {
                            if let Ok(s) = std::str::from_utf8(a.value.as_bytes()) {
                                cur_border.top.style = parse_border_style_str(s);
                            }
                        }
                    }
                }
                "bottom" if in_border => {
                    for a in e.attributes().flatten() {
                        if a.key.as_ref() == "style" {
                            if let Ok(s) = std::str::from_utf8(a.value.as_bytes()) {
                                cur_border.bottom.style = parse_border_style_str(s);
                            }
                        }
                    }
                }
                "font" if sec == Section::Fonts => fonts.push(FontDef::default()),
                "fill" if sec == Section::Fills => fills.push(FillDef::default()),
                "border" if sec == Section::Borders => borders.push(BorderDef::default()),
                "xf" if sec == Section::CellXfs => {
                    let style = parse_xf_attrs(&e, &fonts, &fills, &borders, &custom_num_fmts);
                    xfs.push(style);
                }
                "alignment" if sec == Section::CellXfs => {
                    if let Some(ref mut st) = cur_xf {
                        apply_alignment_attrs(&e, st);
                    }
                }
                _ => {}
            },
            Ok(Event::End(e)) => match e.name().as_ref() {
                "numFmts" | "indexedColors" | "fonts" | "fills" | "borders" | "cellXfs" => {
                    sec = Section::None
                }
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
                    if let Some(st) = cur_xf.take() {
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
    custom_num_fmts: &HashMap<u32, String>,
) -> CellStyle {
    let mut font_id = 0usize;
    let mut fill_id = 0usize;
    let mut border_id = 0usize;
    let mut num_fmt_id = 0u32;

    for a in e.attributes().flatten() {
        let Ok(s) = std::str::from_utf8(a.value.as_bytes()) else {
            continue;
        };
        match a.key.as_ref() {
            "fontId" => font_id = s.parse::<usize>().unwrap_or(0),
            "fillId" => fill_id = s.parse::<usize>().unwrap_or(0),
            "borderId" => border_id = s.parse::<usize>().unwrap_or(0),
            "numFmtId" => num_fmt_id = s.parse::<u32>().unwrap_or(0),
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
    if num_fmt_id != 0 {
        st.num_fmt = custom_num_fmts
            .get(&num_fmt_id)
            .cloned()
            .or_else(|| builtin_num_fmt(num_fmt_id).map(str::to_string));
    }
    st
}

fn apply_alignment_attrs(e: &quick_xml::events::BytesStart<'_>, st: &mut CellStyle) {
    for a in e.attributes().flatten() {
        let Ok(s) = std::str::from_utf8(a.value.as_bytes()) else {
            continue;
        };
        match a.key.as_ref() {
            "horizontal" => {
                st.h_align = match s {
                    "left" => HAlign::Left,
                    "center" | "centerContinuous" => HAlign::Center,
                    "right" => HAlign::Right,
                    _ => HAlign::General,
                };
            }
            "vertical" => {
                st.v_align = match s {
                    "top" => VAlign::Top,
                    "bottom" => VAlign::Bottom,
                    _ => VAlign::Center,
                };
            }
            "wrapText" => {
                st.wrap_text = s == "1" || s == "true";
            }
            _ => {}
        }
    }
}

struct WorkbookXmlMeta {
    sheet_paths: HashMap<String, String>,
    hidden_sheets: HashSet<String>,
    very_hidden_sheets: HashSet<String>,
    defined_names_count: usize,
    defined_names: Vec<DefinedName>,
}

fn parse_defined_name_attrs(e: &quick_xml::events::BytesStart<'_>) -> DefinedName {
    let mut defined = DefinedName::default();
    for attr in e.attributes().flatten() {
        let value = attr
            .normalized_value(XmlVersion::Implicit1_0)
            .map(|v| v.into_owned())
            .unwrap_or_default();
        match attr.key.as_ref() {
            "name" => defined.name = value,
            "localSheetId" => defined.local_sheet_id = value.parse().ok(),
            "hidden" => defined.hidden = value == "1" || value.eq_ignore_ascii_case("true"),
            _ => {}
        }
    }
    defined
}

fn parse_auto_filter_range(reference: &str) -> Option<AutoFilterRange> {
    let (start, end) = reference.split_once(':').unwrap_or((reference, reference));
    let (r0, c0) = parse_excel_coord(start.trim())?;
    let (r1, c1) = parse_excel_coord(end.trim())?;
    if r0 > r1 || c0 > c1 || r1 >= 1_048_576 || c1 >= 16_384 {
        return None;
    }
    Some(AutoFilterRange { r0, c0, r1, c1 })
}

fn parse_workbook_xml_meta(archive: &mut ZipArchive<File>) -> WorkbookXmlMeta {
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
                            if let Ok(v) = a.normalized_value(XmlVersion::Implicit1_0) {
                                match a.key.as_ref() {
                                    "Id" => id = v.into_owned(),
                                    "Target" => target = v.into_owned(),
                                    _ => {}
                                }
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
    let mut hidden_sheets = HashSet::new();
    let mut very_hidden_sheets = HashSet::new();
    let mut defined_names = Vec::new();
    let mut current_defined_name: Option<DefinedName> = None;
    let mut in_defined_names = false;

    if let Some(wb_xml) = read_zip_string(archive, "xl/workbook.xml") {
        let mut reader = XmlReader::from_str(&wb_xml);
        loop {
            match reader.read_event() {
                Ok(Event::Start(e)) => {
                    if e.name().as_ref() == "definedNames" {
                        in_defined_names = true;
                    } else if e.name().as_ref() == "definedName" && in_defined_names {
                        current_defined_name = Some(parse_defined_name_attrs(&e));
                    } else if e.name().as_ref() == "sheet" {
                        collect_sheet_meta(
                            &e,
                            &rels_map,
                            &mut sheet_paths,
                            &mut hidden_sheets,
                            &mut very_hidden_sheets,
                        );
                    }
                }
                Ok(Event::Empty(e)) => {
                    if e.name().as_ref() == "sheet" {
                        collect_sheet_meta(
                            &e,
                            &rels_map,
                            &mut sheet_paths,
                            &mut hidden_sheets,
                            &mut very_hidden_sheets,
                        );
                    } else if e.name().as_ref() == "definedName" && in_defined_names {
                        defined_names.push(parse_defined_name_attrs(&e));
                    }
                }
                Ok(Event::Text(e)) => {
                    if let Some(current) = current_defined_name.as_mut() {
                        current.formula.push_str(e.as_ref());
                    }
                }
                Ok(Event::CData(e)) => {
                    if let Some(current) = current_defined_name.as_mut() {
                        current.formula.push_str(e.as_ref());
                    }
                }
                Ok(Event::GeneralRef(e)) => {
                    if let Some(current) = current_defined_name.as_mut() {
                        let reference = format!("&{};", e.as_ref());
                        if let Ok(decoded) = quick_xml::escape::unescape(&reference) {
                            current.formula.push_str(&decoded);
                        } else {
                            current.formula.push_str(&reference);
                        }
                    }
                }
                Ok(Event::End(e)) => {
                    if e.name().as_ref() == "definedName" {
                        if let Some(current) = current_defined_name.take() {
                            defined_names.push(current);
                        }
                    } else if e.name().as_ref() == "definedNames" {
                        in_defined_names = false;
                    }
                }
                Ok(Event::Eof) | Err(_) => break,
                _ => {}
            }
        }
    }

    let defined_names_count = defined_names.len();
    WorkbookXmlMeta {
        sheet_paths,
        hidden_sheets,
        very_hidden_sheets,
        defined_names_count,
        defined_names,
    }
}

fn collect_sheet_meta(
    e: &quick_xml::events::BytesStart<'_>,
    rels_map: &HashMap<String, String>,
    sheet_paths: &mut HashMap<String, String>,
    hidden_sheets: &mut HashSet<String>,
    very_hidden_sheets: &mut HashSet<String>,
) {
    let mut name = String::new();
    let mut rid = String::new();
    let mut is_hidden = false;
    let mut is_very_hidden = false;
    for a in e.attributes().flatten() {
        let k = a.key.as_ref();
        if k == "name" {
            name = a
                .normalized_value(XmlVersion::Implicit1_0)
                .map(|v| v.into_owned())
                .unwrap_or_default();
        } else if k == "r:id" || k.ends_with(":id") {
            if let Ok(v) = a.normalized_value(XmlVersion::Implicit1_0) {
                rid = v.into_owned();
            }
        } else if k == "state" {
            is_hidden = a.value.as_ref() == "hidden" || a.value.as_ref() == "veryHidden";
            is_very_hidden = a.value.as_ref() == "veryHidden";
        }
    }
    if !name.is_empty() {
        if is_hidden {
            hidden_sheets.insert(name.clone());
        }
        if is_very_hidden {
            very_hidden_sheets.insert(name.clone());
        }
        if let Some(p) = rels_map.get(&rid) {
            sheet_paths.insert(name, p.clone());
        }
    }
}

fn is_well_formed_xml(xml: &str) -> bool {
    let mut reader = XmlReader::from_str(xml);
    loop {
        match reader.read_event() {
            Ok(Event::Eof) => return true,
            Ok(_) => {}
            Err(_) => return false,
        }
    }
}

/// 获取 XML 中指定元素的原始字节范围；支持嵌套子元素和自闭合元素。
fn xml_element_range(xml: &str, target: &[u8]) -> Result<Option<(usize, usize)>, ()> {
    let mut reader = XmlReader::from_str(xml);
    let mut start = None;
    let mut depth = 0usize;
    loop {
        let event_start = reader.buffer_position() as usize;
        let event = reader.read_event().map_err(|_| ())?;
        let event_end = reader.buffer_position() as usize;
        match event {
            Event::Start(e) => {
                if start.is_none() && e.name().as_ref().as_bytes() == target {
                    start = Some(event_start);
                    depth = 1;
                } else if start.is_some() {
                    depth += 1;
                }
            }
            Event::Empty(e) if start.is_none() && e.name().as_ref().as_bytes() == target => {
                return Ok(Some((event_start, event_end)));
            }
            Event::End(_) if start.is_some() => {
                depth = depth.saturating_sub(1);
                if depth == 0 {
                    return Ok(Some((start.unwrap(), event_end)));
                }
            }
            Event::Eof => break,
            _ => {}
        }
    }
    if start.is_some() { Err(()) } else { Ok(None) }
}

fn replace_xml_element(xml: &str, target: &[u8], replacement: &str) -> Result<String, String> {
    let Some((start, end)) = xml_element_range(xml, target)
        .map_err(|_| "定位工作表 XML 元素失败".to_string())? else {
        return Err("目标工作表 XML 中未找到待替换的自动筛选元素".to_string());
    };
    let mut out = String::with_capacity(xml.len() + replacement.len());
    out.push_str(&xml[..start]);
    out.push_str(replacement);
    out.push_str(&xml[end..]);
    Ok(out)
}

/// 将原始筛选 XML 注回 rust_xlsxwriter 生成的工作表 XML，其他 ZIP 部件保持原样。
fn restore_auto_filter_xml(path: &Path, sheets: &[SheetData]) -> Result<(), String> {
    if !sheets.iter().any(|sheet| sheet.auto_filter_xml.is_some()) {
        return Ok(());
    }
    let source = File::open(path).map_err(|e| format!("重新打开临时 XLSX 失败: {e}"))?;
    let mut archive = ZipArchive::new(source).map_err(|e| format!("读取临时 XLSX ZIP 失败: {e}"))?;
    let rewrite_path = path.with_extension("autofilter.tmp.xlsx");
    let guard = TempFileGuard(rewrite_path.clone());
    let target = File::create(&rewrite_path).map_err(|e| format!("创建筛选 XML 临时文件失败: {e}"))?;
    let mut writer = ZipWriter::new(target);
    for index in 0..archive.len() {
        let mut entry = archive.by_index(index).map_err(|e| format!("读取 XLSX ZIP 条目失败: {e}"))?;
        let name = entry.name().map_err(|e| format!("读取 XLSX ZIP 条目名称失败: {e}"))?.to_string();
        let is_dir = entry.is_dir();
        let mut data = Vec::new();
        entry.read_to_end(&mut data).map_err(|e| format!("读取 XLSX 部件 [{name}] 失败: {e}"))?;
        if !is_dir {
            if let Some(sheet_index) = (1..=sheets.len()).find(|i| name == format!("xl/worksheets/sheet{i}.xml")) {
                if let Some(raw_xml) = sheets[sheet_index - 1].auto_filter_xml.as_deref() {
                    let xml = String::from_utf8(data).map_err(|e| format!("工作表 [{name}] XML 不是 UTF-8: {e}"))?;
                    data = replace_xml_element(&xml, b"autoFilter", raw_xml)?.into_bytes();
                }
            }
        }
        if is_dir {
            writer.add_directory(name, SimpleFileOptions::default())
                .map_err(|e| format!("写入 XLSX 目录失败: {e}"))?;
        } else {
            writer.start_file(name, SimpleFileOptions::default())
                .map_err(|e| format!("写入 XLSX 部件失败: {e}"))?;
            writer.write_all(&data).map_err(|e| format!("写入 XLSX 部件内容失败: {e}"))?;
        }
    }
    writer.finish().map_err(|e| format!("完成 XLSX ZIP 重写失败: {e}"))?;
    replace_file_safely(&rewrite_path, path, false)?;
    drop(guard);
    Ok(())
}

fn enrich_ooxml_styles_and_risks(path: &Path, workbook: &mut WorkbookData) {
    let Ok(file) = File::open(path) else {
        workbook.risk_info.metadata_scan_incomplete = true;
        workbook.risk_info.notes.push("无法重新打开原始 OOXML 容器，元数据风险扫描不完整。".to_string());
        return;
    };
    let Ok(mut archive) = ZipArchive::new(file) else {
        workbook.risk_info.metadata_scan_incomplete = true;
        workbook.risk_info.notes.push("原始 OOXML 容器无法读取，元数据风险扫描不完整。".to_string());
        return;
    };

    let mut names = HashSet::new();
    for name in archive.file_names() {
        match name {
            Ok(name) => {
                names.insert(name.to_ascii_lowercase());
            }
            Err(_) => workbook.risk_info.metadata_scan_incomplete = true,
        }
    }
    for required in ["xl/workbook.xml", "xl/_rels/workbook.xml.rels"] {
        match read_zip_string(&mut archive, required) {
            Some(xml) if is_well_formed_xml(&xml) => {}
            _ => workbook.risk_info.metadata_scan_incomplete = true,
        }
    }
    if names.contains("xl/styles.xml") {
        match read_zip_string(&mut archive, "xl/styles.xml") {
            Some(xml) if is_well_formed_xml(&xml) => {}
            _ => workbook.risk_info.metadata_scan_incomplete = true,
        }
    }

    // 探测 ZIP 内的宏观特征（宏、图表、图片、批注、透视表、外部链接）
    for i in 0..archive.len() {
        let entry = match archive.by_index(i) {
            Ok(entry) => entry,
            Err(_) => {
                workbook.risk_info.metadata_scan_incomplete = true;
                continue;
            }
        };
        let name = match entry.name() {
            Ok(name) => name.to_ascii_lowercase(),
            Err(_) => {
                workbook.risk_info.metadata_scan_incomplete = true;
                continue;
            }
        };
            if name == "xl/vbaproject.bin" {
                workbook.risk_info.has_macros = true;
            } else if name.starts_with("xl/charts/") {
                workbook.risk_info.has_charts = true;
            } else if name.starts_with("xl/drawings/") || name.starts_with("xl/media/") {
                workbook.risk_info.has_drawings_or_images = true;
            } else if name.starts_with("xl/comments") || name.starts_with("xl/threadedcomments") {
                workbook.risk_info.has_comments = true;
            } else if name.starts_with("xl/pivottables/") {
                workbook.risk_info.has_pivot_tables = true;
            } else if name.starts_with("xl/externallinks/") {
                workbook.risk_info.has_external_links = true;
            }

            // 当前写入器会重建 OOXML 包，只能保证保留明确建模的核心部件。
            // 其他 xl/ 部件（如表格、超链接关系、切片器、嵌入对象、查询和打印设置）
            // 均视为可能丢失，禁止直接覆盖原文件。
            let supported_core_part = matches!(
                name.as_str(),
                "xl/workbook.xml"
                    | "xl/_rels/workbook.xml.rels"
                    | "xl/styles.xml"
                    | "xl/theme/theme1.xml"
                    | "xl/sharedstrings.xml"
            ) || (name.starts_with("xl/worksheets/sheet")
                && name.ends_with(".xml")
                && !name.contains("/_rels/"));
            if name.starts_with("xl/") && !supported_core_part {
                workbook.risk_info.has_unsupported_parts = true;
            }
    }

    let theme = read_zip_string(&mut archive, "xl/theme/theme1.xml")
        .filter(|xml| is_well_formed_xml(xml))
        .map(|xml| parse_theme_colors(&xml))
        .unwrap_or_else(default_office_theme);

    let styles = read_zip_string(&mut archive, "xl/styles.xml")
        .filter(|xml| is_well_formed_xml(xml))
        .map(|xml| parse_styles_xml(&xml, &theme))
        .unwrap_or_else(|| vec![CellStyle::default()]);

    let meta = parse_workbook_xml_meta(&mut archive);
    if meta.sheet_paths.len() < workbook.sheets.len() {
        workbook.risk_info.metadata_scan_incomplete = true;
    }
    if !meta.very_hidden_sheets.is_empty() {
        workbook.risk_info.has_unsupported_parts = true;
    }
    workbook.risk_info.defined_names_count = meta.defined_names_count;
    workbook.risk_info.defined_names = meta.defined_names.clone();
    workbook.risk_info.hidden_sheets_count = meta.hidden_sheets.len();
    workbook.risk_info.notes.retain(|note| !note.contains("命名区域"));
    if !meta.defined_names.is_empty() {
        workbook.risk_info.notes.push(format!(
            "已读取 {} 个工作簿级/工作表级命名区域定义；保存时将保留名称与引用公式。",
            meta.defined_names.len()
        ));
        if meta.defined_names.iter().any(|name| name.hidden) {
            workbook.risk_info.has_unsupported_parts = true;
            workbook.risk_info.notes.push(
                "部分命名区域带有 hidden 标记；当前 XLSX 写入器无法保留该隐藏标记。".to_string(),
            );
        }
    }

    for (idx, sheet) in workbook.sheets.iter_mut().enumerate() {
        sheet.hidden = meta.hidden_sheets.contains(&sheet.name);
        sheet.styles = styles.clone();
        let fallback_path = format!("xl/worksheets/sheet{}.xml", idx + 1);
        let xml_path = meta
            .sheet_paths
            .get(&sheet.name)
            .map(String::as_str)
            .unwrap_or(&fallback_path);

        let Some(sheet_xml) = read_zip_string(&mut archive, xml_path) else {
            workbook.risk_info.metadata_scan_incomplete = true;
            continue;
        };
        // 保留完整 autoFilter 子树，避免只读取范围而丢失具体筛选条件和排序状态。
        match xml_element_range(&sheet_xml, b"autoFilter") {
            Ok(Some((start, end))) => sheet.auto_filter_xml = Some(sheet_xml[start..end].to_string()),
            Ok(None) => {}
            Err(()) => workbook.risk_info.metadata_scan_incomplete = true,
        }
        // 本次解析循环会直接捕获 XML 错误；避免为每张大型工作表重复完整扫描一次。
        let mut reader = XmlReader::from_str(&sheet_xml);
        loop {
            match reader.read_event() {
                Ok(Event::Start(e)) | Ok(Event::Empty(e)) => match e.name().as_ref() {
                    "conditionalFormatting" => {
                        workbook.risk_info.has_conditional_formatting = true;
                    }
                    "pane" => {
                        let mut state = None;
                        let mut x_split = None;
                        let mut y_split = None;
                        let mut invalid_split = false;
                        for a in e.attributes().flatten() {
                            let Ok(value) = std::str::from_utf8(a.value.as_bytes()) else {
                                continue;
                            };
                            match a.key.as_ref() {
                                "state" => state = Some(value.to_string()),
                                "xSplit" => match value.parse::<usize>() {
                                    Ok(v) => x_split = Some(v),
                                    Err(_) => invalid_split = true,
                                },
                                "ySplit" => match value.parse::<usize>() {
                                    Ok(v) => y_split = Some(v),
                                    Err(_) => invalid_split = true,
                                },
                                _ => {}
                            }
                        }
                        if invalid_split {
                            workbook.risk_info.metadata_scan_incomplete = true;
                        } else if matches!(state.as_deref(), Some("frozen" | "frozenSplit")) {
                            sheet.freeze_cols_hint = x_split.unwrap_or(0);
                            sheet.freeze_rows_hint = y_split.unwrap_or(0);
                        } else {
                            // 普通 split pane 不能等同于冻结窗格；当前模型不支持时明确标记风险。
                            workbook.risk_info.has_unsupported_parts = true;
                        }
                    }
                    "autoFilter" => {
                        let mut reference = None;
                        for a in e.attributes().flatten() {
                            if a.key.as_ref() == "ref" {
                                if let Ok(value) = std::str::from_utf8(a.value.as_bytes()) {
                                    reference = Some(value.to_string());
                                }
                            }
                        }
                        if let Some(reference) = reference {
                            if let Some(range) = parse_auto_filter_range(&reference) {
                                sheet.auto_filter_range = Some(range);
                            } else {
                                workbook.risk_info.metadata_scan_incomplete = true;
                            }
                        } else {
                            workbook.risk_info.metadata_scan_incomplete = true;
                        }
                    }
                    "filterColumn" | "sortState" => {
                        // 已完整捕获 autoFilter 原始子树，可随工作表 XML 一起无损写回。
                        if sheet.auto_filter_xml.is_none() {
                            workbook.risk_info.has_unsupported_parts = true;
                        }
                    }
                    "hyperlink" | "sheetProtection" | "tableParts" | "pageSetup"
                    | "pageMargins" | "printOptions" | "headerFooter" | "drawing"
                    | "legacyDrawing" | "oleObjects" | "controls" | "extLst" => {
                        workbook.risk_info.has_unsupported_parts = true;
                    }
                    "dataValidations" | "dataValidation" => {
                        workbook.risk_info.has_data_validations = true;
                    }
                    "col" => {
                        let mut min_c = None;
                        let mut max_c = None;
                        let mut width = None;
                        let mut hidden = false;
                        for a in e.attributes().flatten() {
                            let Ok(vs) = std::str::from_utf8(a.value.as_bytes()) else {
                                continue;
                            };
                            match a.key.as_ref() {
                                "min" => min_c = vs.parse::<usize>().ok(),
                                "max" => max_c = vs.parse::<usize>().ok(),
                                "width" => width = vs.parse::<f32>().ok(),
                                "hidden" => hidden = vs == "1" || vs == "true",
                                _ => {}
                            }
                        }
                        if let (Some(c0), Some(c1)) = (min_c, max_c) {
                            for c in c0..=c1.min(c0 + 256) {
                                if c == 0 {
                                    continue;
                                }
                                if hidden {
                                    sheet.hidden_cols_hint.insert(c - 1);
                                }
                                if let Some(w) = width {
                                    let px = (w * 7.6 + 10.0).clamp(16.0, 480.0);
                                    sheet.col_widths_hint.insert(c - 1, px);
                                }
                            }
                        }
                    }
                    "row" => {
                        let mut r_num = None;
                        let mut ht = None;
                        let mut custom_ht = false;
                        let mut hidden = false;
                        for a in e.attributes().flatten() {
                            let Ok(vs) = std::str::from_utf8(a.value.as_bytes()) else {
                                continue;
                            };
                            match a.key.as_ref() {
                                "r" => r_num = vs.parse::<usize>().ok(),
                                "ht" => ht = vs.parse::<f32>().ok(),
                                "customHeight" => custom_ht = vs == "1" || vs == "true",
                                "hidden" => hidden = vs == "1" || vs == "true",
                                _ => {}
                            }
                        }
                        if let Some(r) = r_num.filter(|r| *r > 0) {
                            if hidden {
                                sheet.hidden_rows_hint.insert(r - 1);
                            }
                            if let Some(h) = ht {
                                if custom_ht || h > 16.0 {
                                    sheet
                                        .row_heights_hint
                                        .insert(r - 1, (h * 1.333).clamp(14.0, 320.0));
                                }
                            }
                        }
                    }
                    "c" => {
                        let mut coord = None;
                        let mut style_id = 0u32;
                        for a in e.attributes().flatten() {
                            let Ok(vs) = std::str::from_utf8(a.value.as_bytes()) else {
                                continue;
                            };
                            match a.key.as_ref() {
                                "r" => coord = parse_excel_coord(vs),
                                "s" => style_id = vs.parse::<u32>().unwrap_or(0),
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
                Ok(Event::Eof) => break,
                Err(_) => {
                    workbook.risk_info.metadata_scan_incomplete = true;
                    break;
                }
                _ => {}
            }
        }
    }
    if workbook.risk_info.metadata_scan_incomplete {
        workbook.risk_info.notes.push(
            "工作簿部分 OOXML 元数据无法完整读取；为避免漏检宏、图表或其他扩展内容，已禁用直接覆盖原文件。".to_string()
        );
    }
}

// ======================= 安全原子保存与写回后校验 =======================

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
    if let Some(nf) = &st.num_fmt {
        fmt = fmt.set_num_format(nf);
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

fn sanitize_unique_sheet_name(raw: &str, idx: usize, used: &mut HashSet<String>) -> String {
    let cleaned: String = raw
        .chars()
        .filter(|c| !matches!(c, '[' | ']' | ':' | '*' | '?' | '/' | '\\'))
        .collect();
    // Excel 允许工作表名包含首尾空格；trim() 会破坏 ET 中被公式引用的尾随空格名称。
    // 仅移除 Excel 明确禁止的首尾单引号，不改写合法空格。
    let trimmed = cleaned.trim_matches('\'');
    let base: String = if trimmed.is_empty() {
        format!("Sheet{}", idx + 1)
    } else {
        trimmed.chars().take(31).collect()
    };

    if used.insert(base.to_lowercase()) {
        return base;
    }
    for n in 2..1000 {
        let suffix = format!("_{n}");
        let max_base = 31usize.saturating_sub(suffix.chars().count());
        let prefix: String = base.chars().take(max_base).collect();
        let candidate = format!("{prefix}{suffix}");
        if used.insert(candidate.to_lowercase()) {
            return candidate;
        }
    }
    format!("Sheet_{}", idx + 1)
}

fn replace_file_safely(tmp_path: &Path, target: &Path, backup_first: bool) -> Result<(), String> {
    use std::time::{SystemTime, UNIX_EPOCH};

    let parent = target
        .parent()
        .filter(|p| !p.as_os_str().is_empty())
        .unwrap_or_else(|| Path::new("."));
    let file_name = target
        .file_name()
        .ok_or_else(|| "目标文件名无效".to_string())?
        .to_string_lossy();
    let nonce = SystemTime::now()
        .duration_since(UNIX_EPOCH)
        .map(|d| d.as_nanos())
        .unwrap_or(0);
    let rollback = parent.join(format!(
        ".{file_name}.{}.{}.rollback",
        std::process::id(),
        nonce
    ));

    if !target.exists() {
        return std::fs::rename(tmp_path, target)
            .map_err(|e| format!("移动已校验临时文件失败: {e}"));
    }
    if !target.is_file() {
        return Err("目标路径不是普通文件，已取消覆盖".to_string());
    }

    if backup_first {
        let mut backup_os = target.as_os_str().to_os_string();
        backup_os.push(".bak");
        let backup = PathBuf::from(backup_os);
        std::fs::copy(target, &backup)
            .map_err(|e| format!("创建原文件备份 (.bak) 失败，已取消覆盖: {e}"))?;
    }

    // Windows 的 rename 不会覆盖已有文件。先把旧文件改名到同目录回滚文件，
    // 再将已校验的新文件移入；失败时恢复旧文件，避免 copy() 部分覆盖原文件。
    std::fs::rename(target, &rollback)
        .map_err(|e| format!("无法安全暂存原文件，已取消覆盖: {e}"))?;

    if let Err(write_error) = std::fs::rename(tmp_path, target) {
        return match std::fs::rename(&rollback, target) {
            Ok(()) => Err(format!("替换新文件失败，原文件已恢复: {write_error}")),
            Err(restore_error) => Err(format!(
                "替换新文件失败: {write_error}；原文件恢复失败: {restore_error}，原文件保留在 {}",
                rollback.display()
            )),
        };
    }

    let _ = std::fs::remove_file(&rollback);
    Ok(())
}

struct TempFileGuard(PathBuf);

impl Drop for TempFileGuard {
    fn drop(&mut self) {
        if self.0.exists() {
            let _ = std::fs::remove_file(&self.0);
        }
    }
}

fn saved_cell_matches(expected: &CellValue, actual: Option<&Data>) -> bool {
    let Some(actual) = actual else {
        return expected.text.is_empty() && expected.kind == CellKind::Empty;
    };
    match expected.kind {
        CellKind::Empty => matches!(actual, Data::Empty) || matches!(actual, Data::String(value) if value.is_empty()),
        CellKind::Text | CellKind::Error => matches!(actual, Data::String(value) if value == &expected.text),
        CellKind::Bool => matches!(actual, Data::Bool(value) if *value == expected.text.eq_ignore_ascii_case("true")),
        CellKind::Number => {
            let Some(want) = expected.text.trim().parse::<f64>().ok() else { return false; };
            let got = match actual {
                Data::Int(value) => *value as f64,
                Data::Float(value) => *value,
                _ => return false,
            };
            (want - got).abs() <= 1e-10_f64.max(want.abs() * 1e-12)
        }
        CellKind::Date => {
            if let Some(want) = expected.date_serial {
                let got = match actual {
                    Data::DateTime(value) => value.as_f64(),
                    Data::Float(value) => *value,
                    Data::Int(value) => *value as f64,
                    _ => return false,
                };
                (want - got).abs() < 1e-8
            } else {
                matches!(actual, Data::String(value) if value == &expected.text)
                    || matches!(actual, Data::DateTimeIso(value) if value == &expected.text)
            }
        }
    }
}

fn verify_saved_xlsx(
    tmp_path: &Path,
    expected: &WorkbookData,
    written_names: &[String],
) -> Result<(), String> {
    let mut wb: Xlsx<_> =
        open_workbook(tmp_path).map_err(|e| format!("保存后重读校验失败（文件无法解析）: {e}"))?;
    let names = wb.sheet_names().to_vec();
    if names.len() != written_names.len() {
        return Err(format!(
            "保存校验失败：工作表数量不一致（预期 {}，实际 {}）",
            written_names.len(),
            names.len()
        ));
    }
    for (idx, (exp_name, got_name)) in written_names.iter().zip(names.iter()).enumerate() {
        if exp_name != got_name {
            return Err(format!(
                "保存校验失败：工作表名称不匹配（预期 {exp_name}，实际 {got_name}）"
            ));
        }
        let range = wb
            .worksheet_range(got_name)
            .map_err(|e| format!("保存校验失败：读取工作表 [{got_name}] 失败: {e}"))?;

        let orig_sheet = &expected.sheets[idx];
        let expected_non_empty: usize = orig_sheet
            .rows
            .iter()
            .flat_map(|r| r.iter())
            .filter(|c| !c.text.is_empty())
            .count();
        let got_non_empty: usize = range
            .rows()
            .flat_map(|r| r.iter())
            .filter(|d| match d {
                Data::Empty => false,
                Data::String(value) => !value.is_empty(),
                _ => true,
            })
            .count();
        if expected_non_empty != got_non_empty {
            return Err(format!(
                "保存校验失败：工作表 [{got_name}] 非空单元格数量不一致（预期 {expected_non_empty}，实际 {got_non_empty}）"
            ));
        }
        for (r, row) in orig_sheet.rows.iter().enumerate() {
            for (c, cell) in row.iter().enumerate() {
                if cell.text.is_empty() || orig_sheet.formulas.contains_key(&(r, c)) {
                    continue;
                }
                if !saved_cell_matches(cell, range.get_value((r as u32, c as u32))) {
                    return Err(format!(
                        "保存校验失败：工作表 [{got_name}] 单元格 {}{} 的值或类型发生变化",
                        col_to_excel_name(c),
                        r + 1
                    ));
                }
            }
        }

        let formula_range = wb
            .worksheet_formula(got_name)
            .map_err(|e| format!("保存校验失败：读取工作表 [{got_name}] 公式失败: {e}"))?;
        let (formula_start_r, formula_start_c) = formula_range.start().unwrap_or((0, 0));
        let mut actual_formulas = HashMap::new();
        for (r_offset, row) in formula_range.rows().enumerate() {
            for (c_offset, formula) in row.iter().enumerate() {
                if !formula.is_empty() {
                    actual_formulas.insert(
                        (
                            formula_start_r as usize + r_offset,
                            formula_start_c as usize + c_offset,
                        ),
                        formula.as_str(),
                    );
                }
            }
        }

        let expected_formula_count = orig_sheet.formulas.len();
        let actual_formula_count = actual_formulas.len();
        if expected_formula_count != actual_formula_count {
            return Err(format!(
                "保存校验失败：工作表 [{got_name}] 公式数量不一致（预期 {expected_formula_count}，实际 {actual_formula_count}）"
            ));
        }

        // 只比较公式总数无法发现“公式数量相同但坐标错位/公式文本被改写”。
        // 必须逐个核对单元格坐标与公式正文，避免错误文件通过保存校验。
        for (&(r, c), expected_formula) in &orig_sheet.formulas {
            let Some(actual_formula) = actual_formulas.get(&(r, c)) else {
                return Err(format!(
                    "保存校验失败：工作表 [{got_name}] 单元格 {}{} 的公式丢失或坐标发生变化",
                    col_to_excel_name(c),
                    r + 1
                ));
            };
            let expected_formula = expected_formula.strip_prefix('=').unwrap_or(expected_formula);
            let actual_formula = actual_formula.strip_prefix('=').unwrap_or(actual_formula);
            if expected_formula != actual_formula {
                return Err(format!(
                    "保存校验失败：工作表 [{got_name}] 单元格 {}{} 的公式内容发生变化（预期: {expected_formula}，实际: {actual_formula}）",
                    col_to_excel_name(c),
                    r + 1
                ));
            }
        }

        let expected_merge_count = orig_sheet.merges.len();
        let actual_merge_count = wb
            .merge_cells_by_sheet_name(got_name)
            .map_err(|e| format!("保存校验失败：读取工作表 [{got_name}] 合并区域失败: {e}"))?
            .len();
        if expected_merge_count != actual_merge_count {
            return Err(format!(
                "保存校验失败：工作表 [{got_name}] 合并区域数量不一致（预期 {expected_merge_count}，实际 {actual_merge_count}）"
            ));
        }
    }
    Ok(())
}

/// 安全原子保存 .xlsx：
/// 1. 写入同目录临时文件；2. 重读临时文件校验完整性；3. 必要时备份原文件 .bak；4. 原子重命名替换。
pub fn save_workbook_xlsx_safe(
    wb: &WorkbookData,
    layouts: &[SheetLayoutState],
    path: &Path,
    backup_first: bool,
) -> Result<(), String> {
    let parent = path
        .parent()
        .filter(|p| !p.as_os_str().is_empty())
        .unwrap_or_else(|| Path::new("."));
    let ts = std::time::SystemTime::now()
        .duration_since(std::time::UNIX_EPOCH)
        .map(|d| d.as_nanos())
        .unwrap_or(0);
    let sequence = TEMP_SAVE_COUNTER.fetch_add(1, Ordering::Relaxed);
    let tmp_path = parent.join(format!(
        ".wps_tmp_{}_{}_{}.xlsx",
        std::process::id(),
        ts,
        sequence
    ));
    let guard = TempFileGuard(tmp_path.clone());

    let mut out_wb = Workbook::new();
    let mut used_names = HashSet::new();
    let mut written_names = Vec::with_capacity(wb.sheets.len());

    if wb.sheets.is_empty() {
        return Err("工作簿至少需要包含一个工作表".to_string());
    }
    if wb.sheets.iter().all(|sheet| sheet.hidden) {
        return Err("工作簿不能将所有工作表都设为隐藏状态".to_string());
    }

    for (s_idx, sheet) in wb.sheets.iter().enumerate() {
        if sheet.rows.len() > 1_048_576 || sheet.col_count > 16_384
            || sheet.rows.iter().any(|row| row.len() > 16_384)
        {
            return Err(format!(
                "工作表 [{}] 超出 XLSX 行列上限（1,048,576 行 × 16,384 列），已取消保存",
                sheet.name
            ));
        }
        let ws = out_wb.add_worksheet();
        let safe_name = sanitize_unique_sheet_name(&sheet.name, s_idx, &mut used_names);
        written_names.push(safe_name.clone());
        ws.set_name(&safe_name)
            .map_err(|e| format!("设置工作表名失败: {e}"))?;

        if sheet.hidden {
            ws.set_hidden(true);
        }

        if let Some(filter) = sheet.auto_filter_range {
            if filter.r0 > filter.r1 || filter.c0 > filter.c1
                || filter.r1 >= 1_048_576 || filter.c1 >= 16_384
            {
                return Err(format!("工作表 [{}] 自动筛选范围无效或超出 XLSX 上限", sheet.name));
            }
            ws.autofilter(
                filter.r0 as u32,
                filter.c0 as u16,
                filter.r1 as u32,
                filter.c1 as u16,
            )
            .map_err(|e| format!("设置工作表 [{}] 自动筛选范围失败: {e}", sheet.name))?;
        }

        let layout = layouts.get(s_idx);
        if let Some(l) = layout {
            for (c, &px) in l.col_widths.iter().enumerate() {
                let excel_chars = ((px - 10.0) / 7.6).max(1.0) as f64;
                ws.set_column_width(c as u16, excel_chars)
                    .map_err(|e| format!("设置工作表 [{}] 第 {} 列列宽失败: {e}", sheet.name, c + 1))?;
            }
            for &c in &l.hidden_cols {
                if c >= 16_384 {
                    return Err(format!("工作表 [{}] 隐藏列坐标超出 XLSX 上限", sheet.name));
                }
                ws.set_column_hidden(c as u16)
                    .map_err(|e| format!("隐藏工作表 [{}] 第 {} 列失败: {e}", sheet.name, c + 1))?;
            }
            for (r, &px) in l.row_heights.iter().enumerate() {
                if (px - 24.0).abs() > 1.0 && r < sheet.rows.len() {
                    ws.set_row_height(r as u32, (px / 1.333) as f64)
                        .map_err(|e| format!("设置工作表 [{}] 第 {} 行行高失败: {e}", sheet.name, r + 1))?;
                }
            }
            for &r in &sheet.hidden_rows_hint {
                if r >= 1_048_576 {
                    return Err(format!("工作表 [{}] 隐藏行坐标超出 XLSX 上限", sheet.name));
                }
                ws.set_row_hidden(r as u32)
                    .map_err(|e| format!("隐藏工作表 [{}] 第 {} 行失败: {e}", sheet.name, r + 1))?;
            }
            if l.freeze_rows > 0 || l.freeze_cols > 0 {
                ws.set_freeze_panes(l.freeze_rows as u32, l.freeze_cols as u16)
                    .map_err(|e| format!("设置工作表 [{}] 冻结窗格失败: {e}", sheet.name))?;
            }
        }

        let compiled_formats: Vec<Format> = sheet.styles.iter().map(build_xlsx_format).collect();
        let fallback_format = Format::new();

        for (r, row) in sheet.rows.iter().enumerate() {
            for (c, cell) in row.iter().enumerate() {
                let fmt = compiled_formats
                    .get(cell.style_idx as usize)
                    .or_else(|| compiled_formats.first())
                    .unwrap_or(&fallback_format);

                if let Some(formula_str) = sheet.formulas.get(&(r, c)) {
                    let mut f = Formula::new(formula_str);
                    if !cell.text.is_empty() {
                        f = f.set_result(&cell.text);
                    }
                    ws.write_with_format(r as u32, c as u16, f, fmt)
                        .map_err(|e| format!("写入公式失败: {e}"))?;
                    continue;
                }

                match cell.kind {
                    CellKind::Empty => {
                        if cell.style_idx != 0 {
                            ws.write_with_format(r as u32, c as u16, "", fmt)
                                .map_err(|e| format!("写入空白单元格样式失败: {e}"))?;
                        }
                    }
                    CellKind::Date => {
                        if let Some(serial) = cell.date_serial {
                            if let Ok(dt) = ExcelDateTime::from_serial_datetime(serial) {
                                let has_number_format = sheet
                                    .styles
                                    .get(cell.style_idx as usize)
                                    .and_then(|style| style.num_fmt.as_ref())
                                    .is_some();
                                let date_fmt = if has_number_format {
                                    fmt.clone()
                                } else {
                                    fmt.clone().set_num_format("yyyy-mm-dd")
                                };
                                ws.write_with_format(r as u32, c as u16, &dt, &date_fmt)
                                    .map_err(|e| format!("写入日期失败: {e}"))?;
                                continue;
                            }
                        }
                        ws.write_with_format(r as u32, c as u16, &cell.text, fmt)
                            .map_err(|e| format!("写入日期文本失败: {e}"))?;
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

        for (&(r, c), formula_str) in &sheet.formulas {
            if r >= 1_048_576 || c >= 16_384 {
                return Err(format!("工作表 [{}] 公式坐标超出 XLSX 行列上限", sheet.name));
            }
            let in_rows = sheet.rows.get(r).and_then(|rw| rw.get(c)).is_some();
            if !in_rows {
                ws.write(r as u32, c as u16, Formula::new(formula_str))
                    .map_err(|e| format!("写入公式 {} 失败: {e}", col_to_excel_name(c)))?;
            }
        }

        for m in &sheet.merges {
            if m.r0 > m.r1 || m.c0 > m.c1 || m.r1 >= 1_048_576 || m.c1 >= 16_384 {
                return Err(format!("工作表 [{}] 存在无效或超出 XLSX 上限的合并区域", sheet.name));
            }
            let cell = sheet.rows.get(m.r0).and_then(|rw| rw.get(m.c0));
            let text = cell.map(|x| x.text.as_str()).unwrap_or("");
            let fmt = cell
                .and_then(|x| compiled_formats.get(x.style_idx as usize))
                .or_else(|| compiled_formats.first())
                .unwrap_or(&fallback_format);
            // merge_range() 只能写入字符串，会覆盖此前按原类型写入的左上角单元格。
            // 先建立合并区域，再按原始单元格类型重写锚点，避免数字/日期/布尔值/公式被转成文本。
            ws.merge_range(
                m.r0 as u32,
                m.c0 as u16,
                m.r1 as u32,
                m.c1 as u16,
                "",
                fmt,
            )
            .map_err(|e| format!("写入工作表 [{}] 合并区域失败: {e}", sheet.name))?;

            if let Some(formula_str) = sheet.formulas.get(&(m.r0, m.c0)) {
                let mut formula = Formula::new(formula_str);
                if !text.is_empty() {
                    formula = formula.set_result(text);
                }
                ws.write_with_format(m.r0 as u32, m.c0 as u16, formula, fmt)
                    .map_err(|e| format!("写入合并区域公式失败: {e}"))?;
            } else if let Some(anchor) = cell {
                match anchor.kind {
                    CellKind::Empty => {}
                    CellKind::Text | CellKind::Error => {
                        ws.write_with_format(m.r0 as u32, m.c0 as u16, text, fmt)
                            .map_err(|e| format!("写入合并区域文本失败: {e}"))?;
                    }
                    CellKind::Number => {
                        if let Ok(number) = text.trim().parse::<f64>() {
                            ws.write_with_format(m.r0 as u32, m.c0 as u16, number, fmt)
                                .map_err(|e| format!("写入合并区域数字失败: {e}"))?;
                        } else {
                            ws.write_with_format(m.r0 as u32, m.c0 as u16, text, fmt)
                                .map_err(|e| format!("写入合并区域文本失败: {e}"))?;
                        }
                    }
                    CellKind::Bool => {
                        let value = text.eq_ignore_ascii_case("true");
                        ws.write_with_format(m.r0 as u32, m.c0 as u16, value, fmt)
                            .map_err(|e| format!("写入合并区域布尔值失败: {e}"))?;
                    }
                    CellKind::Date => {
                        if let Some(serial) = anchor.date_serial {
                            if let Ok(datetime) = ExcelDateTime::from_serial_datetime(serial) {
                                let has_number_format = sheet
                                    .styles
                                    .get(anchor.style_idx as usize)
                                    .and_then(|style| style.num_fmt.as_ref())
                                    .is_some();
                                let date_format = if has_number_format {
                                    fmt.clone()
                                } else {
                                    fmt.clone().set_num_format("yyyy-mm-dd")
                                };
                                ws.write_with_format(
                                    m.r0 as u32,
                                    m.c0 as u16,
                                    &datetime,
                                    &date_format,
                                )
                                .map_err(|e| format!("写入合并区域日期失败: {e}"))?;
                            } else {
                                ws.write_with_format(m.r0 as u32, m.c0 as u16, text, fmt)
                                    .map_err(|e| format!("写入合并区域日期文本失败: {e}"))?;
                            }
                        } else {
                            ws.write_with_format(m.r0 as u32, m.c0 as u16, text, fmt)
                                .map_err(|e| format!("写入合并区域日期文本失败: {e}"))?;
                        }
                    }
                }
            }

            // merge_range() 会将合并区域格式统一为锚点格式；恢复区域内每个单元格
            // 原有的格式，尤其是分别存放在四周边缘单元格上的边框。
            for r in m.r0..=m.r1 {
                for c in m.c0..=m.c1 {
                    let style_idx = sheet
                        .rows
                        .get(r)
                        .and_then(|row| row.get(c))
                        .map(|cell| cell.style_idx)
                        .unwrap_or(0);
                    let cell_fmt = compiled_formats
                        .get(style_idx as usize)
                        .or_else(|| compiled_formats.first())
                        .unwrap_or(&fallback_format);
                    ws.set_cell_format(r as u32, c as u16, cell_fmt)
                        .map_err(|e| format!("恢复合并区域单元格样式失败: {e}"))?;
                }
            }
        }
    }

    // 命名区域必须在保存前写入；工作表级名称通过“工作表名!名称”指定作用域。
    for defined_name in &wb.risk_info.defined_names {
        if defined_name.name.trim().is_empty() || defined_name.formula.trim().is_empty() {
            return Err(format!(
                "命名区域 [{}] 缺少名称或引用公式，已取消保存以避免静默丢失",
                defined_name.name
            ));
        }
        let scoped_name = if let Some(sheet_idx) = defined_name.local_sheet_id {
            let sheet_name = written_names.get(sheet_idx).ok_or_else(|| {
                format!(
                    "命名区域 [{}] 引用了不存在的工作表索引 {}",
                    defined_name.name, sheet_idx
                )
            })?;
            format!("'{}'!{}", sheet_name.replace('\'', "''"), defined_name.name)
        } else {
            defined_name.name.clone()
        };
        let formula = if defined_name.formula.trim_start().starts_with('=') {
            defined_name.formula.clone()
        } else {
            format!("={}", defined_name.formula)
        };
        out_wb
            .define_name(scoped_name, &formula)
            .map_err(|e| format!("写入命名区域 [{}] 失败: {e}", defined_name.name))?;
    }

    // 1. 写入临时文件
    out_wb
        .save(&tmp_path)
        .map_err(|e| format!("写入临时文件失败: {e}"))?;

    // 2. 恢复原始筛选条件/排序状态，再重读校验临时文件完整性。
    restore_auto_filter_xml(&tmp_path, &wb.sheets)?;
    verify_saved_xlsx(&tmp_path, wb, &written_names)?;

    // 3. 若目标已存在且需要备份，先生成 .bak 备份
    if backup_first && path.exists() {
        let mut bak = path.as_os_str().to_os_string();
        bak.push(".bak");
        let bak_path = PathBuf::from(bak);
        std::fs::copy(path, &bak_path)
            .map_err(|e| format!("创建原文件备份 (.bak) 失败，已中止覆盖: {e}"))?;
    }

    // 4. 通过同目录改名替换；不再使用可能部分覆盖目标文件的 copy() 降级路径。
    replace_file_safely(&tmp_path, path, false)?;
    drop(guard);
    Ok(())
}

pub fn save_delimited_csv_safe(sheet: &SheetData, path: &Path) -> Result<(), String> {
    let parent = path
        .parent()
        .filter(|p| !p.as_os_str().is_empty())
        .unwrap_or_else(|| Path::new("."));
    let ts = std::time::SystemTime::now()
        .duration_since(std::time::UNIX_EPOCH)
        .map(|d| d.as_nanos())
        .unwrap_or(0);
    let tmp_path = parent.join(format!(".wps_csv_tmp_{}_{}.csv", std::process::id(), ts));
    let guard = TempFileGuard(tmp_path.clone());

    {
        let mut file =
            File::create(&tmp_path).map_err(|e| format!("创建临时 CSV 文件失败: {e}"))?;
        file.write_all(b"\xEF\xBB\xBF")
            .map_err(|e| format!("写入 BOM 失败: {e}"))?;
        let mut wtr = csv::Writer::from_writer(file);
        for row in &sheet.rows {
            let fields: Vec<&str> = row.iter().map(|c| c.text.as_str()).collect();
            wtr.write_record(&fields)
                .map_err(|e| format!("写入 CSV 行失败: {e}"))?;
        }
        wtr.flush().map_err(|e| format!("刷新 CSV 失败: {e}"))?;
    }

    replace_file_safely(&tmp_path, path, false)?;
    drop(guard);
    Ok(())
}

#[cfg(test)]
mod tests {
    #[test]
    fn sheet_name_sanitizer_preserves_leading_and_trailing_spaces() {
        let mut used = HashSet::new();
        let name = sanitize_unique_sheet_name("工作表名称 ", 0, &mut used);
        assert_eq!(name, "工作表名称 ");
    }


    use super::*;
    static TEST_TEMP_COUNTER: AtomicU64 = AtomicU64::new(0);

    fn temp_test_path(name: &str) -> PathBuf {
        let ts = std::time::SystemTime::now()
            .duration_since(std::time::UNIX_EPOCH)
            .unwrap()
            .as_nanos();
        let sequence = TEST_TEMP_COUNTER.fetch_add(1, Ordering::Relaxed);
        std::env::temp_dir().join(format!(
            "wps_test_{}_{}_{}_{}",
            std::process::id(),
            ts,
            sequence,
            name
        ))
    }

    #[test]
    fn test_freeze_panes_roundtrip_rows_columns_and_both() {
        let path = temp_test_path("freeze_panes_roundtrip.xlsx");
        let cases = [
            ("冻结首行", 1usize, 0usize),
            ("冻结首列", 0usize, 1usize),
            ("同时冻结首行首列", 1usize, 1usize),
        ];
        let sheets: Vec<SheetData> = cases
            .iter()
            .map(|(name, rows, cols)| SheetData {
                name: (*name).to_string(),
                rows: vec![vec![CellValue::infer_from_text("测试".to_string())]],
                freeze_rows_hint: *rows,
                freeze_cols_hint: *cols,
                col_count: 1,
                ..Default::default()
            })
            .collect();
        let workbook = WorkbookData {
            file_name: "freeze_panes_roundtrip.xlsx".to_string(),
            source_format: SourceFormat::Xlsx,
            risk_info: WorkbookRiskInfo::default(),
            sheets,
        };
        let layouts: Vec<SheetLayoutState> = workbook
            .sheets
            .iter()
            .map(SheetLayoutState::from_sheet)
            .collect();

        save_workbook_xlsx_safe(&workbook, &layouts, &path, false).unwrap();
        let reopened = load_spreadsheet(&path).unwrap();
        assert_eq!(reopened.sheets.len(), cases.len());
        for (sheet, (name, expected_rows, expected_cols)) in reopened.sheets.iter().zip(cases) {
            assert_eq!(sheet.name, name);
            assert_eq!(sheet.freeze_rows_hint, expected_rows, "{}", name);
            assert_eq!(sheet.freeze_cols_hint, expected_cols, "{}", name);
        }
        let _ = std::fs::remove_file(&path);
    }

    #[test]
    fn test_1904_date_serial_is_normalized_for_xlsx_output() {
        let date = CellValue {
            text: "1905-03-24".to_string(),
            kind: CellKind::Date,
            style_idx: 0,
            date_serial: Some(normalize_date_serial(448.0, true)),
        };
        assert_eq!(date.date_serial, Some(1910.0));
        let wb = WorkbookData {
            file_name: "date1904.xlsx".to_string(),
            source_format: SourceFormat::Xlsx,
            risk_info: WorkbookRiskInfo::default(),
            sheets: vec![SheetData {
                rows: vec![vec![date]],
                col_count: 1,
                ..Default::default()
            }],
        };
        let out = temp_test_path("date1904_roundtrip.xlsx");
        let layouts = vec![SheetLayoutState::from_sheet(&wb.sheets[0])];
        save_workbook_xlsx_safe(&wb, &layouts, &out, false).unwrap();
        let reopened = load_spreadsheet(&out).unwrap();
        assert_eq!(reopened.sheets[0].rows[0][0].text, "1905-03-24");
        assert_eq!(reopened.sheets[0].rows[0][0].date_serial, Some(1910.0));
        let _ = std::fs::remove_file(&out);
    }

    #[test]
    fn test_auto_filter_range_parse_and_xlsx_roundtrip() {
        assert_eq!(
            parse_auto_filter_range("$B$3:$F$28"),
            Some(AutoFilterRange { r0: 2, c0: 1, r1: 27, c1: 5 })
        );
        assert_eq!(parse_auto_filter_range("F28:B3"), None);
        assert_eq!(parse_auto_filter_range("A0:B3"), None);

        let path = temp_test_path("autofilter_roundtrip.xlsx");
        let mut sheet = SheetData {
            name: "筛选".to_string(),
            rows: vec![vec![CellValue::infer_from_text("编号".to_string())]],
            col_count: 5,
            auto_filter_range: Some(AutoFilterRange {
                r0: 0, c0: 0, r1: 20, c1: 4,
            }),
            ..Default::default()
        };
        sheet.rows[0][0].text = "编号".to_string();
        let workbook = WorkbookData {
            file_name: "autofilter_roundtrip.xlsx".to_string(),
            source_format: SourceFormat::Xlsx,
            risk_info: WorkbookRiskInfo::default(),
            sheets: vec![sheet],
        };
        let layouts = vec![SheetLayoutState::from_sheet(&workbook.sheets[0])];
        save_workbook_xlsx_safe(&workbook, &layouts, &path, false).unwrap();

        let loaded = load_spreadsheet(&path).unwrap();
        assert_eq!(
            loaded.sheets[0].auto_filter_range,
            Some(AutoFilterRange { r0: 0, c0: 0, r1: 20, c1: 4 })
        );
        let _ = std::fs::remove_file(&path);
    }

    #[test]
    fn test_auto_filter_conditions_and_sort_state_roundtrip() {
        let path = temp_test_path("autofilter_conditions_roundtrip.xlsx");
        let raw_filter = r#"<autoFilter ref="A1:B3"><filterColumn colId="0"><filters blank="0"><filter val="A"/><filter val="B"/></filters></filterColumn><sortState ref="A2:B3"><sortCondition ref="A2:A3" descending="1"/></sortState></autoFilter>"#;
        let sheet = SheetData {
            name: "筛选条件".to_string(),
            rows: vec![
                vec![CellValue::infer_from_text("类别".to_string()), CellValue::infer_from_text("数值".to_string())],
                vec![CellValue::infer_from_text("A".to_string()), CellValue::infer_from_text("1".to_string())],
                vec![CellValue::infer_from_text("B".to_string()), CellValue::infer_from_text("2".to_string())],
            ],
            col_count: 2,
            auto_filter_range: Some(AutoFilterRange { r0: 0, c0: 0, r1: 2, c1: 1 }),
            auto_filter_xml: Some(raw_filter.to_string()),
            ..Default::default()
        };
        let workbook = WorkbookData {
            file_name: "autofilter_conditions_roundtrip.xlsx".to_string(),
            source_format: SourceFormat::Xlsx,
            risk_info: WorkbookRiskInfo::default(),
            sheets: vec![sheet],
        };
        let layouts = vec![SheetLayoutState::from_sheet(&workbook.sheets[0])];
        save_workbook_xlsx_safe(&workbook, &layouts, &path, false).unwrap();

        let file = File::open(&path).unwrap();
        let mut archive = ZipArchive::new(file).unwrap();
        let mut xml = String::new();
        archive.by_name("xl/worksheets/sheet1.xml").unwrap().read_to_string(&mut xml).unwrap();
        assert!(xml.contains("<filterColumn colId=\"0\">"));
        assert!(xml.contains("<filter val=\"A\""));
        assert!(xml.contains("<filter val=\"B\""));
        assert!(xml.contains("<sortState ref=\"A2:B3\">"));
        assert!(xml.contains("<sortCondition ref=\"A2:A3\" descending=\"1\""));

        let loaded = load_spreadsheet(&path).unwrap();
        assert_eq!(loaded.sheets[0].auto_filter_xml.as_deref(), Some(raw_filter));
        let _ = std::fs::remove_file(&path);
    }

    #[test]
    fn test_merged_cell_perimeter_styles_survive_xlsx_roundtrip() {
        let path = temp_test_path("merged_perimeter_styles.xlsx");
        let styles = vec![
            CellStyle::default(),
            CellStyle {
                bold: true,
                bg_color: Some([255, 242, 204]),
                border_top: BorderEdge {
                    style: BorderStyle::Thin,
                    color: Some([220, 0, 0]),
                },
                border_left: BorderEdge {
                    style: BorderStyle::Medium,
                    color: Some([0, 80, 220]),
                },
                ..Default::default()
            },
            CellStyle {
                border_top: BorderEdge {
                    style: BorderStyle::Double,
                    color: Some([0, 150, 0]),
                },
                ..Default::default()
            },
            CellStyle {
                border_bottom: BorderEdge {
                    style: BorderStyle::Dashed,
                    color: Some([160, 0, 160]),
                },
                ..Default::default()
            },
            CellStyle {
                border_bottom: BorderEdge {
                    style: BorderStyle::Thick,
                    color: Some([30, 30, 30]),
                },
                border_right: BorderEdge {
                    style: BorderStyle::Dotted,
                    color: Some([90, 90, 90]),
                },
                ..Default::default()
            },
        ];
        let mut sheet = SheetData {
            name: "合并边框".to_string(),
            rows: vec![
                vec![
                    CellValue {
                        text: "合并标题".to_string(),
                        kind: CellKind::Text,
                        style_idx: 1,
                        date_serial: None,
                    },
                    CellValue {
                        style_idx: 2,
                        ..Default::default()
                    },
                ],
                vec![
                    CellValue {
                        style_idx: 3,
                        ..Default::default()
                    },
                    CellValue {
                        style_idx: 4,
                        ..Default::default()
                    },
                ],
            ],
            merges: vec![MergeRange {
                r0: 0,
                c0: 0,
                r1: 1,
                c1: 1,
            }],
            styles,
            col_count: 2,
            ..Default::default()
        };
        sheet.rebuild_merge_map();
        let workbook = WorkbookData {
            file_name: "merged_perimeter_styles.xlsx".to_string(),
            source_format: SourceFormat::Xlsx,
            risk_info: WorkbookRiskInfo::default(),
            sheets: vec![sheet],
        };
        let layouts = vec![SheetLayoutState::from_sheet(&workbook.sheets[0])];

        save_workbook_xlsx_safe(&workbook, &layouts, &path, false).unwrap();
        let loaded = load_spreadsheet(&path).unwrap();
        let sheet = &loaded.sheets[0];

        let top_left = sheet.style_of(sheet.rows[0][0].style_idx);
        assert!(top_left.bold);
        assert_eq!(top_left.bg_color, Some([255, 242, 204]));
        assert_eq!(top_left.border_top.style, BorderStyle::Thin);
        assert_eq!(top_left.border_left.style, BorderStyle::Medium);

        let top_right = sheet.style_of(sheet.rows[0][1].style_idx);
        assert_eq!(top_right.border_top.style, BorderStyle::Double);
        let bottom_left = sheet.style_of(sheet.rows[1][0].style_idx);
        assert_eq!(bottom_left.border_bottom.style, BorderStyle::Dashed);
        let bottom_right = sheet.style_of(sheet.rows[1][1].style_idx);
        assert_eq!(bottom_right.border_bottom.style, BorderStyle::Thick);
        assert_eq!(bottom_right.border_right.style, BorderStyle::Dotted);

        let _ = std::fs::remove_file(&path);
    }

    #[test]
    fn test_merged_numeric_anchor_preserves_value_type_on_save() {
        let mut sheet = SheetData::default();
        sheet.name = "审批表".to_string();
        sheet.col_count = 2;
        sheet.rows.resize_with(7, Vec::new);
        sheet.rows[6] = vec![
            CellValue {
                text: "42".to_string(),
                kind: CellKind::Number,
                style_idx: 0,
                date_serial: None,
            },
            CellValue::default(),
        ];
        sheet.merges.push(MergeRange {
            r0: 6,
            c0: 0,
            r1: 6,
            c1: 1,
        });
        sheet.rebuild_merge_map();

        let workbook = WorkbookData {
            file_name: "merged_numeric.xlsx".to_string(),
            source_format: SourceFormat::Xlsx,
            risk_info: WorkbookRiskInfo::default(),
            sheets: vec![sheet],
        };
        let path = temp_test_path("merged_numeric_anchor.xlsx");
        let layouts = vec![SheetLayoutState::from_sheet(&workbook.sheets[0])];

        save_workbook_xlsx_safe(&workbook, &layouts, &path, false).unwrap();

        let reopened = load_spreadsheet(&path).unwrap();
        let anchor = &reopened.sheets[0].rows[6][0];
        assert_eq!(anchor.kind, CellKind::Number);
        assert_eq!(anchor.text, "42");
        let _ = std::fs::remove_file(&path);
    }

    #[test]
    fn test_non_a1_used_range_keeps_absolute_coordinates() {
        let path = temp_test_path("offset_range.xlsx");
        let mut wb = Workbook::new();
        let ws = wb.add_worksheet();
        ws.write_string(1, 1, "B2-value").unwrap();
        ws.write_formula(3, 3, Formula::new("=B2")).unwrap();
        wb.save(&path).unwrap();

        let loaded = load_spreadsheet(&path).unwrap();
        let sheet = &loaded.sheets[0];
        assert_eq!(sheet.rows.get(1).and_then(|row| row.get(1)).map(|c| c.text.as_str()), Some("B2-value"));
        assert_eq!(sheet.formulas.get(&(3, 3)).map(String::as_str), Some("=B2"));
        assert_eq!(sheet.col_count, 4);
        let _ = std::fs::remove_file(&path);
    }

    #[test]
    fn test_incomplete_ooxml_scan_forces_safe_save_as() {
        let mut risk = WorkbookRiskInfo::default();
        risk.metadata_scan_incomplete = true;
        assert!(risk.requires_safe_save_as(SourceFormat::Xlsx));
        assert!(risk.loss_warnings(SourceFormat::Xlsx).iter().any(|w| w.contains("扫描不完整")));
    }

    #[test]
    fn test_unsupported_ooxml_parts_force_safe_save_as() {
        let mut risk = WorkbookRiskInfo::default();
        risk.has_unsupported_parts = true;
        assert!(risk.requires_safe_save_as(SourceFormat::Xlsx));
        assert!(risk.loss_warnings(SourceFormat::Xlsx).iter().any(|w| w.contains("无法完整保留")));
    }

    #[test]
    fn test_float_precision_and_csv_leading_zero_identifiers() {
        let value = convert_cell(&Data::Float(0.123456789012345), false);
        assert_eq!(value.text, "0.123456789012345");

        let csv_path = temp_test_path("leading_zero.csv");
        std::fs::write(&csv_path, "code,amount\n00123,12.5\n-0042,8\n").unwrap();
        let wb = load_spreadsheet(&csv_path).unwrap();
        assert_eq!(wb.sheets[0].rows[1][0].text, "00123");
        assert_eq!(wb.sheets[0].rows[1][0].kind, CellKind::Text);
        assert_eq!(wb.sheets[0].rows[2][0].text, "-0042");
        assert_eq!(wb.sheets[0].rows[2][0].kind, CellKind::Text);
        assert_eq!(wb.sheets[0].rows[1][1].kind, CellKind::Number);
        let _ = std::fs::remove_file(&csv_path);
    }

    #[test]
    fn test_tsv_and_gb18030_csv_loading() {
        // 1. TSV 制表符加载
        let tsv_path = temp_test_path("sample.tsv");
        std::fs::write(&tsv_path, "姓名\t部门\t分数\n张三\t研发\t98.5\n").unwrap();
        let wb = load_spreadsheet(&tsv_path).unwrap();
        assert_eq!(wb.source_format, SourceFormat::Tsv);
        assert_eq!(wb.sheets[0].rows[1][0].text, "张三");
        assert_eq!(wb.sheets[0].rows[1][2].kind, CellKind::Number);
        let _ = std::fs::remove_file(&tsv_path);

        // 2. GB18030 中文 CSV 无乱码加载
        let gbk_path = temp_test_path("gbk.csv");
        let (encoded, _, _) = GB18030.encode("科目,金额\n差旅费,1234.5\n");
        std::fs::write(&gbk_path, encoded.as_ref()).unwrap();
        let wb2 = load_spreadsheet(&gbk_path).unwrap();
        assert_eq!(wb2.source_format, SourceFormat::Csv);
        assert_eq!(wb2.sheets[0].rows[0][0].text, "科目");
        assert_eq!(wb2.sheets[0].rows[1][0].text, "差旅费");
        let _ = std::fs::remove_file(&gbk_path);
    }

    #[test]
    fn test_roundtrip_safe_save_preserves_data_styles_merges_dates_and_hidden_sheet() {
        let out_path = temp_test_path("roundtrip.xlsx");
        let mut style_pct = CellStyle::default();
        style_pct.bold = true;
        style_pct.bg_color = Some([220, 240, 230]);
        style_pct.font_color = Some([20, 90, 40]);
        style_pct.num_fmt = Some("0.00%".to_string());
        style_pct.border_bottom = BorderEdge {
            style: BorderStyle::Thin,
            color: Some([0, 0, 0]),
        };

        let mut sheet1 = SheetData {
            name: "销售汇总/2026:Q1".to_string(),
            hidden: false,
            rows: vec![
                vec![
                    CellValue {
                        text: "项目".to_string(),
                        kind: CellKind::Text,
                        style_idx: 1,
                        date_serial: None,
                    },
                    CellValue::default(),
                ],
                vec![
                    CellValue {
                        text: "增长率".to_string(),
                        kind: CellKind::Text,
                        style_idx: 0,
                        date_serial: None,
                    },
                    CellValue {
                        text: "0.256".to_string(),
                        kind: CellKind::Number,
                        style_idx: 1,
                        date_serial: None,
                    },
                ],
                vec![
                    CellValue {
                        text: "2026-12-13".to_string(),
                        kind: CellKind::Date,
                        style_idx: 0,
                        date_serial: Some(46369.0),
                    },
                    CellValue {
                        text: "0.256".to_string(),
                        kind: CellKind::Number,
                        style_idx: 0,
                        date_serial: None,
                    },
                ],
            ],
            formulas: HashMap::from([((2, 1), "=B2".to_string())]),
            merges: vec![MergeRange {
                r0: 0,
                c0: 0,
                r1: 0,
                c1: 1,
            }],
            auto_filter_range: None,
            auto_filter_xml: None,
            merge_map: HashMap::new(),
            styles: vec![CellStyle::default(), style_pct],
            col_widths_hint: HashMap::new(),
            row_heights_hint: HashMap::new(),
            hidden_rows_hint: HashSet::new(),
            hidden_cols_hint: HashSet::new(),
            freeze_rows_hint: 0,
            freeze_cols_hint: 0,
            col_count: 2,
        };
        sheet1.hidden_rows_hint.insert(1);
        sheet1.hidden_cols_hint.insert(1);
        sheet1.rebuild_merge_map();

        let sheet2 = SheetData {
            name: "销售汇总/2026:Q1".to_string(), // 故意同名测试防重名崩溃
            hidden: true,
            rows: vec![vec![CellValue::infer_from_text("隐藏表数据".to_string())]],
            col_count: 1,
            ..Default::default()
        };

        let wb = WorkbookData {
            file_name: "roundtrip.xlsx".to_string(),
            source_format: SourceFormat::Xlsx,
            risk_info: WorkbookRiskInfo::default(),
            sheets: vec![sheet1, sheet2],
        };
        let layouts = vec![
            SheetLayoutState::from_sheet(&wb.sheets[0]),
            SheetLayoutState::from_sheet(&wb.sheets[1]),
        ];

        save_workbook_xlsx_safe(&wb, &layouts, &out_path, false).unwrap();
        let reloaded = load_spreadsheet(&out_path).unwrap();

        assert_eq!(reloaded.source_format, SourceFormat::Xlsx);
        assert_eq!(reloaded.sheets.len(), 2);
        assert_eq!(reloaded.sheets[0].name, "销售汇总2026Q1");
        assert_eq!(reloaded.sheets[1].name, "销售汇总2026Q1_2");
        assert!(!reloaded.sheets[0].hidden);
        assert!(reloaded.sheets[1].hidden);
        assert_eq!(reloaded.risk_info.hidden_sheets_count, 1);
        // 隐藏行列必须在 XLSX 导入、导出往返后仍然保留。
        assert!(reloaded.sheets[0].hidden_rows_hint.contains(&1));
        assert!(reloaded.sheets[0].hidden_cols_hint.contains(&1));

        // 验证合并单元格与公式及缓存保留
        assert_eq!(reloaded.sheets[0].merges.len(), 1);
        assert_eq!(
            reloaded.sheets[0].formulas.get(&(2, 1)).map(String::as_str),
            Some("=B2")
        );
        // 验证日期写回后重新读取依然识别为 Date 且保留序列号
        assert_eq!(reloaded.sheets[0].rows[2][0].kind, CellKind::Date);
        assert!(reloaded.sheets[0].rows[2][0].date_serial.is_some());
        // 验证样式 numFmt 0.00% 写回与重读
        let st_idx = reloaded.sheets[0].rows[1][1].style_idx;
        let st = reloaded.sheets[0].style_of(st_idx);
        assert!(st.bold);
        assert_eq!(st.num_fmt.as_deref(), Some("0.00%"));
        assert_eq!(st.bg_color, Some([220, 240, 230]));

        let _ = std::fs::remove_file(&out_path);
    }

    #[test]
    fn test_spoofed_et_extension_and_risk_detection() {
        // 先生成合法 xlsx，然后伪装后缀为 .et 并写入 vbaProject.bin / charts，检测是否识别为 Xlsm 与风险
        let base_path = temp_test_path("base.xlsx");
        let et_path = temp_test_path("spoofed.et");

        let mut wb = Workbook::new();
        let ws = wb.add_worksheet();
        ws.write_string(0, 0, "WPS兼容测试").unwrap();
        wb.save(&base_path).unwrap();

        // 复制 ZIP 条目并注入 xl/vbaProject.bin 和 xl/charts/chart1.xml
        {
            let src = File::open(&base_path).unwrap();
            let mut zin = ZipArchive::new(src).unwrap();
            let dst = File::create(&et_path).unwrap();
            let mut zout = ZipWriter::new(dst);
            for i in 0..zin.len() {
                let mut entry = zin.by_index(i).unwrap();
                let name = entry.name().unwrap().to_string();
                let mut data = Vec::new();
                entry.read_to_end(&mut data).unwrap();
                zout.start_file(name, SimpleFileOptions::default()).unwrap();
                zout.write_all(&data).unwrap();
            }
            zout.start_file("xl/vbaProject.bin", SimpleFileOptions::default())
                .unwrap();
            zout.write_all(b"dummy-vba").unwrap();
            zout.start_file("xl/charts/chart1.xml", SimpleFileOptions::default())
                .unwrap();
            zout.write_all(b"<chartSpace/>").unwrap();
            zout.finish().unwrap();
        }

        let loaded = load_spreadsheet(&et_path).unwrap();
        assert_eq!(loaded.source_format, SourceFormat::Xlsm);
        assert!(loaded.risk_info.has_macros);
        assert!(loaded.risk_info.has_charts);
        assert!(loaded.risk_info.requires_safe_save_as(loaded.source_format));
        assert_eq!(loaded.sheets[0].rows[0][0].text, "WPS兼容测试");

        let _ = std::fs::remove_file(&base_path);
        let _ = std::fs::remove_file(&et_path);
    }

    #[test]
    fn test_corrupted_file_and_backup_protection() {
        let bad_path = temp_test_path("corrupted.xlsx");
        std::fs::write(&bad_path, b"PK\x03\x04broken_zip_payload_12345").unwrap();
        let err = load_spreadsheet(&bad_path).err().unwrap();
        assert!(!err.is_empty());
        let _ = std::fs::remove_file(&bad_path);

        // 验证备份保存生成 .bak 且原内容在 .bak 中完好
        let target = temp_test_path("backup_target.xlsx");
        let bak_path = PathBuf::from(format!("{}.bak", target.to_string_lossy()));

        let wb1 = WorkbookData {
            file_name: "backup_target.xlsx".to_string(),
            source_format: SourceFormat::Xlsx,
            risk_info: WorkbookRiskInfo::default(),
            sheets: vec![SheetData {
                name: "S1".to_string(),
                rows: vec![vec![CellValue::infer_from_text("旧版本".to_string())]],
                col_count: 1,
                ..Default::default()
            }],
        };
        let layouts1 = vec![SheetLayoutState::from_sheet(&wb1.sheets[0])];
        save_workbook_xlsx_safe(&wb1, &layouts1, &target, false).unwrap();

        let mut wb2 = wb1.clone();
        wb2.sheets[0].rows[0][0] = CellValue::infer_from_text("新版本".to_string());
        save_workbook_xlsx_safe(&wb2, &layouts1, &target, true).unwrap();

        assert!(bak_path.exists());
        let check_bak = load_spreadsheet(&bak_path).unwrap();
        let check_new = load_spreadsheet(&target).unwrap();
        assert_eq!(check_bak.sheets[0].rows[0][0].text, "旧版本");
        assert_eq!(check_new.sheets[0].rows[0][0].text, "新版本");

        let _ = std::fs::remove_file(&target);
        let _ = std::fs::remove_file(&bak_path);
    }
    #[test]
    fn defined_names_global_and_local_roundtrip() {
        let source = temp_test_path("defined_names_source.xlsx");
        let target = temp_test_path("defined_names_roundtrip.xlsx");
        let mut source_wb = Workbook::new();
        source_wb.add_worksheet().set_name("Data").unwrap();
        source_wb.define_name("TaxRate", "=0.05").unwrap();
        source_wb
            .define_name("Data!Sales", "=Data!$A$1:$A$2")
            .unwrap();
        source_wb.define_name("Label", "=\"A&B\"").unwrap();
        source_wb.save(&source).unwrap();

        let loaded = load_spreadsheet(&source).unwrap();
        assert_eq!(loaded.risk_info.defined_names_count, 3);
        assert_eq!(loaded.risk_info.defined_names.len(), 3);
        assert!(loaded.risk_info.defined_names.iter().any(|name| {
            name.name == "TaxRate" && name.local_sheet_id.is_none() && name.formula == "0.05"
        }));
        assert!(loaded.risk_info.defined_names.iter().any(|name| {
            name.name == "Sales" && name.local_sheet_id == Some(0)
        }));
        assert!(loaded.risk_info.defined_names.iter().any(|name| {
            name.name == "Label" && name.formula == "\"A&B\""
        }));

        let layouts = vec![SheetLayoutState::from_sheet(&loaded.sheets[0])];
        save_workbook_xlsx_safe(&loaded, &layouts, &target, false).unwrap();

        let mut archive = ZipArchive::new(File::open(&target).unwrap()).unwrap();
        let meta = parse_workbook_xml_meta(&mut archive);
        assert_eq!(meta.defined_names_count, 3);
        assert!(meta.defined_names.iter().any(|name| {
            name.name == "TaxRate" && name.local_sheet_id.is_none() && name.formula == "0.05"
        }));
        assert!(meta.defined_names.iter().any(|name| {
            name.name == "Sales" && name.local_sheet_id == Some(0)
        }));
        assert!(meta.defined_names.iter().any(|name| {
            name.name == "Label" && name.formula == "\"A&B\""
        }));

        let _ = std::fs::remove_file(&source);
        let _ = std::fs::remove_file(&target);
    }

}


#[cfg(test)]
mod biff8_style_tests {
    use super::*;

    fn append_record(stream: &mut Vec<u8>, record_id: u16, payload: &[u8]) -> usize {
        let start = stream.len();
        stream.extend_from_slice(&record_id.to_le_bytes());
        stream.extend_from_slice(&(payload.len() as u16).to_le_bytes());
        stream.extend_from_slice(payload);
        start
    }

    fn synthetic_biff8_stream() -> Vec<u8> {
        let mut stream = Vec::new();
        append_record(&mut stream, 0x0809, &[0; 16]);

        let mut font = vec![0; 16];
        font[0..2].copy_from_slice(&220u16.to_le_bytes());
        font[2..4].copy_from_slice(&2u16.to_le_bytes()); // italic
        font[4..6].copy_from_slice(&2u16.to_le_bytes()); // red font
        font[6..8].copy_from_slice(&700u16.to_le_bytes()); // bold
        font[14] = 0; // empty font name
        font[15] = 1; // compressed Unicode string
        append_record(&mut stream, 0x0031, &font);

        let mut xf = vec![0; 20];
        xf[0..2].copy_from_slice(&0u16.to_le_bytes()); // font index
        xf[2..4].copy_from_slice(&14u16.to_le_bytes()); // date format
        xf[6] = 0x1A; // centered, wrapped, vertically centered
        let border1 = 1u32 | (1 << 8) | (1 << 12) | (3 << 16);
        xf[10..14].copy_from_slice(&border1.to_le_bytes());
        let border2 = 3u32 | (3 << 7) | (1 << 26); // top/bottom red, solid fill
        xf[14..18].copy_from_slice(&border2.to_le_bytes());
        xf[18..20].copy_from_slice(&5u16.to_le_bytes()); // yellow fill
        append_record(&mut stream, 0x00E0, &xf);

        let mut boundsheet = vec![0; 8];
        boundsheet[6] = 1; // one character
        boundsheet[7] = 1; // UTF-16LE
        boundsheet.extend_from_slice(&(b'S' as u16).to_le_bytes());
        let boundsheet_start = append_record(&mut stream, 0x0085, &boundsheet);
        append_record(&mut stream, 0x000A, &[]);

        let sheet_offset = stream.len() as u32;
        stream[boundsheet_start + 4..boundsheet_start + 8]
            .copy_from_slice(&sheet_offset.to_le_bytes());

        append_record(&mut stream, 0x0809, &[0; 16]);
        let mut number = vec![0; 14];
        number[0..2].copy_from_slice(&0u16.to_le_bytes());
        number[2..4].copy_from_slice(&0u16.to_le_bytes());
        number[4..6].copy_from_slice(&0u16.to_le_bytes());
        append_record(&mut stream, 0x0203, &number);

        // MULRK: row 0, first column 1, one (XF, RK) pair, last column 1.
        let mut mulrk = Vec::new();
        mulrk.extend_from_slice(&0u16.to_le_bytes());
        mulrk.extend_from_slice(&1u16.to_le_bytes());
        mulrk.extend_from_slice(&0u16.to_le_bytes());
        mulrk.extend_from_slice(&0u32.to_le_bytes());
        mulrk.extend_from_slice(&1u16.to_le_bytes());
        append_record(&mut stream, 0x00BD, &mulrk);
        append_record(&mut stream, 0x000A, &[]);
        stream
    }

    #[test]
    fn parses_biff8_font_fill_border_alignment_and_cell_xfs() {
        let stream = synthetic_biff8_stream();
        let parsed = parse_biff8_style_data(&stream).expect("synthetic BIFF8 style stream");
        assert_eq!(parsed.cells_by_sheet["S"].get(&(0, 0)), Some(&0));
        assert_eq!(parsed.cells_by_sheet["S"].get(&(0, 1)), Some(&0));

        let style_idx = parsed.xf_to_style_idx[0] as usize;
        let style = &parsed.styles[style_idx];
        assert!(style.bold);
        assert!(style.italic);
        assert_eq!(style.font_size, Some(11.0));
        assert_eq!(style.font_color, Some([255, 0, 0]));
        assert_eq!(style.bg_color, Some([255, 255, 0]));
        assert_eq!(style.h_align, HAlign::Center);
        assert_eq!(style.v_align, VAlign::Center);
        assert!(style.wrap_text);
        assert_eq!(style.num_fmt.as_deref(), Some("m/d/yy"));
        assert_eq!(style.border_left.style, BorderStyle::Thin);
        assert_eq!(style.border_top.style, BorderStyle::Thin);
        assert_eq!(style.border_bottom.style, BorderStyle::Thin);
    }

    #[test]
    fn decodes_biff8_compressed_unicode_as_latin1_codepoints() {
        assert_eq!(decode_biff8_chars(&[0xE9], 1, 0).as_deref(), Some("é"));
    }

    #[test]
    fn rejects_truncated_or_encrypted_biff_streams_without_panicking() {
        assert!(parse_biff8_style_data(&[0x09, 0x08, 0xFF]).is_none());
        let mut encrypted = Vec::new();
        append_record(&mut encrypted, 0x002F, &[0; 4]);
        assert!(parse_biff8_style_data(&encrypted).is_none());
    }
    #[test]
    fn reads_workbook_stream_from_ole2_compound_file() {
        let path = std::env::temp_dir().join(format!(
            "wps_sheet_viewer_biff_style_{}.et",
            std::process::id()
        ));
        let _ = std::fs::remove_file(&path);
        let stream_data = synthetic_biff8_stream();
        {
            let mut compound = cfb::create(&path).unwrap();
            let mut stream = compound.create_stream("/Workbook").unwrap();
            stream.write_all(&stream_data).unwrap();
        }
        let parsed = load_ole2_biff_style_data(&path).expect("BIFF style stream");
        assert_eq!(parsed.cells_by_sheet["S"].get(&(0, 0)), Some(&0));
        assert!(parsed.styles.len() > 1);
        let _ = std::fs::remove_file(&path);
    }

}
) {
                j += 1;
            }
            let col_start = j;
            while j < bytes.len() && bytes[j].is_ascii_alphabetic() && j - col_start < 3 {
                j += 1;
            }
            let col_len = j - col_start;
            if bytes.get(j) == Some(&b'    wb: &mut R,
    file_name: String,
    source_format: SourceFormat,
    date1904: bool,
    merges_by_sheet: &HashMap<String, Vec<MergeRange>>,
) -> Result<WorkbookData, String>
where
    R: Reader<RS>,
    RS: Read + std::io::Seek,
    R::Error: std::fmt::Display,
{
    let sheet_names = wb.sheet_names().to_vec();
    let sheet_visibility: HashMap<String, SheetVisible> = wb
        .sheets_metadata()
        .iter()
        .map(|meta| (meta.name.clone(), meta.visible))
        .collect();
    let defined_names: Vec<DefinedName> = wb
        .defined_names()
        .iter()
        .map(|(name, formula)| DefinedName {
            name: name.clone(),
            formula: formula.clone(),
            ..DefinedName::default()
        })
        .collect();
    let defined_names_count = defined_names.len();
    let mut unresolved_biff_formula_count = 0usize;
    let mut sheets = Vec::with_capacity(sheet_names.len());

    for name in sheet_names {
        let range = wb
            .worksheet_range(&name)
            .map_err(|e| format!("读取工作表 [{name}] 失败: {e}"))?;

        // Calamine 的 Range 可能从 B2、C5 等非 A1 位置开始。
        // 内部模型使用工作表绝对坐标，因此必须补齐起始空行和空列。
        let (start_r, start_c) = range.start().unwrap_or((0, 0));
        let (height, width) = range.get_size();
        let start_r = start_r as usize;
        let start_c = start_c as usize;
        let mut rows: Vec<Vec<CellValue>> = Vec::with_capacity(start_r + height);
        rows.resize_with(start_r, Vec::new);
        for source_row in range.rows() {
            let mut row = Vec::with_capacity(start_c + source_row.len());
            row.resize_with(start_c, CellValue::default);
            row.extend(source_row.iter().map(|cell| convert_cell(cell, date1904)));
            while row.last().is_some_and(CellValue::is_trivially_empty) {
                row.pop();
            }
            rows.push(row);
        }
        while rows.last().is_some_and(|r| r.is_empty()) {
            rows.pop();
        }
        let mut col_count = start_c + width;

        let mut formulas = HashMap::new();
        if let Ok(f_range) = wb.worksheet_formula(&name) {
            let (start_r, start_c) = f_range.start().unwrap_or((0, 0));
            for (r_idx, f_row) in f_range.rows().enumerate() {
                for (c_idx, f_str) in f_row.iter().enumerate() {
                    if !f_str.is_empty() {
                        let raw_formula = format!("={f_str}");
                        let (formula, unresolved) = if matches!(
                            source_format,
                            SourceFormat::EtOle2 | SourceFormat::Xls
                        ) {
                            normalize_biff_formula(&raw_formula)
                        } else {
                            (raw_formula, false)
                        };
                        if unresolved {
                            unresolved_biff_formula_count += 1;
                        }
                        formulas.insert(
                            (start_r as usize + r_idx, start_c as usize + c_idx),
                            formula,
                        );
                    }
                }
            }
        }

        let merges = merges_by_sheet.get(&name).cloned().unwrap_or_default();
        for m in &merges {
            col_count = col_count.max(m.c1 + 1);
        }

        let visibility = sheet_visibility
            .get(&name)
            .copied()
            .unwrap_or(SheetVisible::Visible);
        let mut sheet = SheetData {
            name,
            hidden: matches!(visibility, SheetVisible::Hidden | SheetVisible::VeryHidden),
            rows,
            formulas,
            merges,
            auto_filter_range: None,
            auto_filter_xml: None,
            merge_map: HashMap::new(),
            styles: vec![CellStyle::default()],
            col_widths_hint: HashMap::new(),
            row_heights_hint: HashMap::new(),
            hidden_rows_hint: HashSet::new(),
            hidden_cols_hint: HashSet::new(),
            freeze_rows_hint: 0,
            freeze_cols_hint: 0,
            col_count,
        };
        sheet.rebuild_merge_map();
        sheets.push(sheet);
    }

    let mut risk_info = WorkbookRiskInfo::default();
    risk_info.defined_names_count = defined_names_count;
    risk_info.defined_names = defined_names;
    risk_info.hidden_sheets_count = sheets.iter().filter(|sheet| sheet.hidden).count();
    if sheets.iter().any(|sheet| {
        sheet_visibility.get(&sheet.name) == Some(&SheetVisible::VeryHidden)
    }) {
        risk_info.has_unsupported_parts = true;
        risk_info.notes.push(
            "检测到 VeryHidden 工作表；当前界面仅能保留为普通隐藏状态，无法保证写回后仍为 VeryHidden。".to_string(),
        );
    }
    if defined_names_count > 0 && risk_info.defined_names.len() == defined_names_count {
        risk_info.notes.push(format!(
            "已读取 {defined_names_count} 个命名定义；工作表级作用域将在 BIFF 元数据补齐后写回。"
        ));
    }
    if unresolved_biff_formula_count > 0 {
        risk_info.has_external_links = true;
        risk_info.has_unsupported_parts = true;
        risk_info.notes.push(format!(
            "有 {unresolved_biff_formula_count} 个公式引用了已删除的外部工作表或外部名称，已规范为 #REF! 错误值，避免生成 Excel 无法解析的公式记录。"
        ));
    }

    Ok(WorkbookData {
        file_name,
        source_format,
        risk_info,
        sheets,
    })
}

fn decode_text_bytes(bytes: &[u8]) -> (String, &'static str) {
    if bytes.starts_with(&[0xEF, 0xBB, 0xBF]) {
        let s = String::from_utf8_lossy(&bytes[3..]).into_owned();
        return (s, "UTF-8 BOM");
    }
    if bytes.starts_with(&[0xFF, 0xFE]) {
        let (cow, _, _) = UTF_16LE.decode(&bytes[2..]);
        return (cow.into_owned(), "UTF-16LE");
    }
    if bytes.starts_with(&[0xFE, 0xFF]) {
        let (cow, _, _) = UTF_16BE.decode(&bytes[2..]);
        return (cow.into_owned(), "UTF-16BE");
    }
    if let Ok(utf8) = std::str::from_utf8(bytes) {
        return (utf8.to_string(), "UTF-8");
    }
    let (cow, _, _) = GB18030.decode(bytes);
    (cow.into_owned(), "GB18030")
}

fn infer_delimited_field(value: &str) -> CellValue {
    let trimmed = value.trim();
    let unsigned = trimmed.trim_start_matches(|c| c == '-' || c == '+');
    // CSV 中的 00123、-00123 常是编号/编码，按文本保留前导零。
    if unsigned.len() > 1
        && unsigned.starts_with('0')
        && unsigned.bytes().all(|b| b.is_ascii_digit())
    {
        return CellValue {
            text: value.to_string(),
            kind: CellKind::Text,
            style_idx: 0,
            date_serial: None,
        };
    }
    CellValue::infer_from_text(value.to_string())
}

fn load_delimited_text(path: &Path, file_name: String) -> Result<WorkbookData, String> {
    let meta = std::fs::metadata(path).map_err(|e| format!("读取文件信息失败: {e}"))?;
    if meta.len() > MAX_TEXT_SHEET_BYTES {
        return Err("文本表格超过 256MB 上限，暂不支持一次性全量载入".to_string());
    }
    let bytes = std::fs::read(path).map_err(|e| format!("读取文件失败: {e}"))?;
    let (decoded, enc_name) = decode_text_bytes(&bytes);

    let is_tsv_ext = path
        .extension()
        .and_then(|e| e.to_str())
        .is_some_and(|e| e.eq_ignore_ascii_case("tsv"));

    let first_line = decoded.lines().next().unwrap_or("");
    let delimiter = if is_tsv_ext || (!first_line.contains(',') && first_line.contains('\t')) {
        b'\t'
    } else {
        b','
    };
    let source_format = if delimiter == b'\t' {
        SourceFormat::Tsv
    } else {
        SourceFormat::Csv
    };

    let mut rdr = csv::ReaderBuilder::new()
        .has_headers(false)
        .flexible(true)
        .delimiter(delimiter)
        .from_reader(decoded.as_bytes());

    let mut rows = Vec::new();
    let mut col_count = 0;
    for result in rdr.records() {
        let record = result.map_err(|e| format!("文本表格行解析错误: {e}"))?;
        let row: Vec<CellValue> = record
            .iter()
            .map(|s| infer_delimited_field(s))
            .collect();
        col_count = col_count.max(row.len());
        rows.push(row);
    }

    let mut risk_info = WorkbookRiskInfo::default();
    risk_info.notes.push(format!(
        "已按 {enc_name} 编码载入（分隔符: {}）",
        if delimiter == b'\t' { "Tab" } else { "逗号" }
    ));

    Ok(WorkbookData {
        file_name,
        source_format,
        risk_info,
        sheets: vec![SheetData {
            name: if delimiter == b'\t' {
                "TSV 数据"
            } else {
                "CSV 数据"
            }
            .to_string(),
            rows,
            col_count,
            ..Default::default()
        }],
    })
}

pub fn load_spreadsheet(path: &Path) -> Result<WorkbookData, String> {
    let file_name = path
        .file_name()
        .map(|s| s.to_string_lossy().to_string())
        .unwrap_or_else(|| "未命名".to_string());

    let container = sniff_container(path).map_err(|e| format!("打开文件失败: {e}"))?;

    match container {
        ContainerKind::Zip => {
            let fmt = inspect_zip_format(path)?;
            match fmt {
                SourceFormat::Ods => {
                    let mut wb: Ods<_> =
                        open_workbook(path).map_err(|e| format!("ODS 解析失败: {e}"))?;
                    let mut out = extract_from_reader(&mut wb, file_name, fmt, false, &HashMap::new())?;
                    out.risk_info
                        .notes
                        .push("ODS 样式与公式仅支持基础读取，保存时需另存为 .xlsx".to_string());
                    Ok(out)
                }
                SourceFormat::Xlsb => {
                    let mut wb: Xlsb<_> =
                        open_workbook(path).map_err(|e| format!("XLSB 解析失败: {e}"))?;
                    let date1904 = wb.has_1904_epoch();
                    let mut out = extract_from_reader(&mut wb, file_name, fmt, date1904, &HashMap::new())?;
                    out.risk_info.notes.push(
                        "XLSB 为二进制工作簿，暂不支持直接写回 XLSB，可另存为 .xlsx".to_string(),
                    );
                    Ok(out)
                }
                SourceFormat::Xlsx | SourceFormat::Xlsm | SourceFormat::EtOoxml => {
                    // 注意：即使文件后缀是 .et/.ett，只要内部是 OOXML，calamine::Xlsx 也能打开
                    let mut wb: Xlsx<_> = open_workbook(path)
                        .map_err(|e| format!("无法按 OOXML 解析工作簿（可能已加密或损坏）: {e}"))?;
                    let names = wb.sheet_names().to_vec();
                    let mut merges_map = HashMap::new();
                    for name in &names {
                        if let Ok(dims) = wb.merge_cells_by_sheet_name(name) {
                            merges_map.insert(name.clone(), convert_dims(dims));
                        }
                    }
                    let date1904 = wb.has_1904_epoch();
                    let mut workbook = extract_from_reader(&mut wb, file_name, fmt, date1904, &merges_map)?;
                    enrich_ooxml_styles_and_risks(path, &mut workbook);
                    Ok(workbook)
                }
                _ => Err("不支持的 ZIP 容器表格格式".to_string()),
            }
        }
        ContainerKind::Ole2 => {
            let fmt = if path
                .extension()
                .and_then(|e| e.to_str())
                .is_some_and(|e| e.eq_ignore_ascii_case("et") || e.eq_ignore_ascii_case("ett"))
            {
                SourceFormat::EtOle2
            } else {
                SourceFormat::Xls
            };
            let mut wb: Xls<_> = open_workbook(path).map_err(|e| {
                format!("无法按 OLE2/BIFF8 解析（可能已加密或为早期 WPS 私有二进制流）: {e}")
            })?;
            let names = wb.sheet_names().to_vec();
            let mut merges_map = HashMap::new();
            for name in &names {
                if let Ok(dims) = wb.merge_cells_by_sheet_name(name) {
                    merges_map.insert(name.clone(), convert_dims(dims));
                }
            }
            let date1904 = wb.has_1904_epoch();
            let mut workbook = extract_from_reader(&mut wb, file_name, fmt, date1904, &merges_map)?;
            let styles_applied = apply_ole2_biff_styles(path, &mut workbook);
            workbook.risk_info.has_unsupported_parts = true;
            if styles_applied {
                workbook.risk_info.notes.push(
                    "已从 OLE2/BIFF 工作簿流解析并恢复单元格字体、颜色、填充、边框、对齐及常见数字格式；复杂图案填充以主色近似，其他 BIFF 专有对象仍可能无法无损保留。"
                        .to_string(),
                );
            } else {
                workbook.risk_info.notes.push(
                    "已读取 OLE2/BIFF 单元格数据与合并区域，但未能识别兼容的 BIFF8 样式流；原字体、填充、边框和数字格式可能无法保留。"
                        .to_string(),
                );
            }
            Ok(workbook)
        }
        ContainerKind::Text => load_delimited_text(path, file_name),
        ContainerKind::Unknown => Err("不支持或已加密的文件格式（无法识别文件头）".to_string()),
    }
}

// ======================= OOXML 安全 XML 读取与样式/风险探测 =======================

fn read_zip_string(archive: &mut ZipArchive<File>, path: &str) -> Option<String> {
    let normalized = path.trim_start_matches('/');
    let entry = archive.by_name(normalized).ok()?;
    if entry.size() > MAX_XML_BYTES {
        return None;
    }
    let mut limited = entry.take(MAX_XML_BYTES + 1);
    let mut buf = Vec::new();
    limited.read_to_end(&mut buf).ok()?;
    if buf.len() as u64 > MAX_XML_BYTES {
        return None;
    }
    String::from_utf8(buf).ok()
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

fn builtin_num_fmt(id: u32) -> Option<&'static str> {
    match id {
        1 => Some("0"),
        2 => Some("0.00"),
        3 => Some("#,##0"),
        4 => Some("#,##0.00"),
        9 => Some("0%"),
        10 => Some("0.00%"),
        11 => Some("0.00E+00"),
        14 => Some("yyyy-mm-dd"),
        15 => Some("d-mmm-yy"),
        16 => Some("d-mmm"),
        17 => Some("mmm-yy"),
        18 => Some("h:mm AM/PM"),
        19 => Some("h:mm:ss AM/PM"),
        20 => Some("h:mm"),
        21 => Some("h:mm:ss"),
        22 => Some("yyyy-mm-dd h:mm"),
        37 => Some("#,##0;(#,##0)"),
        38 => Some("#,##0;[Red](#,##0)"),
        39 => Some("#,##0.00;(#,##0.00)"),
        40 => Some("#,##0.00;[Red](#,##0.00)"),
        45 => Some("mm:ss"),
        46 => Some("[h]:mm:ss"),
        47 => Some("mmss.0"),
        _ => None,
    }
}

fn parse_theme_colors(xml: &str) -> Vec<[u8; 3]> {
    let mut colors = default_office_theme();
    let mut reader = XmlReader::from_str(xml);
    let mut current_slot: Option<usize> = None;

    loop {
        match reader.read_event() {
            Ok(Event::Start(e)) => match e.name().as_ref() {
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
            },
            Ok(Event::Empty(e)) => {
                if let Some(slot) = current_slot {
                    if matches!(
                        e.name().as_ref(),
                        "a:srgbClr" | "srgbClr" | "a:sysClr" | "sysClr"
                    ) {
                        for attr in e.attributes().flatten() {
                            if matches!(attr.key.as_ref(), "val" | "lastClr") {
                                if let Ok(s) = std::str::from_utf8(attr.value.as_bytes()) {
                                    if let Some(rgb) = parse_hex_rgb(s) {
                                        colors[slot] = rgb;
                                    }
                                }
                            }
                        }
                    }
                }
            }
            Ok(Event::End(e)) => {
                if matches!(
                    e.name().as_ref(),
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
        let Ok(val_s) = std::str::from_utf8(attr.value.as_bytes()) else {
            continue;
        };
        match attr.key.as_ref() {
            "rgb" => rgb = parse_hex_rgb(val_s),
            "theme" => theme_idx = val_s.parse::<usize>().ok(),
            "indexed" => indexed_idx = val_s.parse::<usize>().ok(),
            "tint" => tint = val_s.parse::<f64>().unwrap_or(0.0),
            _ => {}
        }
    }

    let base = if let Some(c) = rgb {
        Some(c)
    } else if let Some(ti) = theme_idx {
        theme.get(ti).copied()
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
    let mut custom_num_fmts: HashMap<u32, String> = HashMap::new();
    let mut indexed: Vec<Option<[u8; 3]>> = Vec::new();
    let mut fonts: Vec<FontDef> = Vec::new();
    let mut fills: Vec<FillDef> = Vec::new();
    let mut borders: Vec<BorderDef> = Vec::new();
    let mut xfs: Vec<CellStyle> = Vec::new();

    #[derive(PartialEq, Eq)]
    enum Section {
        None,
        NumFmts,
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
    let mut cur_xf: Option<CellStyle> = None;

    let mut reader = XmlReader::from_str(xml);

    loop {
        match reader.read_event() {
            Ok(Event::Start(e)) => match e.name().as_ref() {
                "numFmts" => sec = Section::NumFmts,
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
                            if let Ok(s) = std::str::from_utf8(a.value.as_bytes()) {
                                cur_border.left.style = parse_border_style_str(s);
                            }
                        }
                    }
                }
                "right" if in_border => {
                    b_side = BorderSide::Right;
                    for a in e.attributes().flatten() {
                        if a.key.as_ref() == "style" {
                            if let Ok(s) = std::str::from_utf8(a.value.as_bytes()) {
                                cur_border.right.style = parse_border_style_str(s);
                            }
                        }
                    }
                }
                "top" if in_border => {
                    b_side = BorderSide::Top;
                    for a in e.attributes().flatten() {
                        if a.key.as_ref() == "style" {
                            if let Ok(s) = std::str::from_utf8(a.value.as_bytes()) {
                                cur_border.top.style = parse_border_style_str(s);
                            }
                        }
                    }
                }
                "bottom" if in_border => {
                    b_side = BorderSide::Bottom;
                    for a in e.attributes().flatten() {
                        if a.key.as_ref() == "style" {
                            if let Ok(s) = std::str::from_utf8(a.value.as_bytes()) {
                                cur_border.bottom.style = parse_border_style_str(s);
                            }
                        }
                    }
                }
                "xf" if sec == Section::CellXfs => {
                    cur_xf = Some(parse_xf_attrs(
                        &e,
                        &fonts,
                        &fills,
                        &borders,
                        &custom_num_fmts,
                    ));
                }
                _ => {}
            },
            Ok(Event::Empty(e)) => match e.name().as_ref() {
                "numFmt" if sec == Section::NumFmts => {
                    let mut id = None;
                    let mut code = None;
                    for a in e.attributes().flatten() {
                        if a.key.as_ref() == "numFmtId" {
                            if let Ok(s) = std::str::from_utf8(a.value.as_bytes()) {
                                id = s.parse::<u32>().ok();
                            }
                        } else if a.key.as_ref() == "formatCode" {
                            if let Ok(v) = a.normalized_value(XmlVersion::Implicit1_0) {
                                code = Some(v.into_owned());
                            }
                        }
                    }
                    if let (Some(i), Some(c)) = (id, code) {
                        custom_num_fmts.insert(i, c);
                    }
                }
                "rgbColor" if sec == Section::IndexedColors => {
                    let mut c = None;
                    for a in e.attributes().flatten() {
                        if a.key.as_ref() == "rgb" {
                            if let Ok(s) = std::str::from_utf8(a.value.as_bytes()) {
                                c = parse_hex_rgb(s);
                            }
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
                            if let Ok(s) = std::str::from_utf8(a.value.as_bytes()) {
                                cur_font.size = s.parse::<f32>().ok();
                            }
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
                            if let Ok(s) = std::str::from_utf8(a.value.as_bytes()) {
                                cur_border.left.style = parse_border_style_str(s);
                            }
                        }
                    }
                }
                "right" if in_border => {
                    for a in e.attributes().flatten() {
                        if a.key.as_ref() == "style" {
                            if let Ok(s) = std::str::from_utf8(a.value.as_bytes()) {
                                cur_border.right.style = parse_border_style_str(s);
                            }
                        }
                    }
                }
                "top" if in_border => {
                    for a in e.attributes().flatten() {
                        if a.key.as_ref() == "style" {
                            if let Ok(s) = std::str::from_utf8(a.value.as_bytes()) {
                                cur_border.top.style = parse_border_style_str(s);
                            }
                        }
                    }
                }
                "bottom" if in_border => {
                    for a in e.attributes().flatten() {
                        if a.key.as_ref() == "style" {
                            if let Ok(s) = std::str::from_utf8(a.value.as_bytes()) {
                                cur_border.bottom.style = parse_border_style_str(s);
                            }
                        }
                    }
                }
                "font" if sec == Section::Fonts => fonts.push(FontDef::default()),
                "fill" if sec == Section::Fills => fills.push(FillDef::default()),
                "border" if sec == Section::Borders => borders.push(BorderDef::default()),
                "xf" if sec == Section::CellXfs => {
                    let style = parse_xf_attrs(&e, &fonts, &fills, &borders, &custom_num_fmts);
                    xfs.push(style);
                }
                "alignment" if sec == Section::CellXfs => {
                    if let Some(ref mut st) = cur_xf {
                        apply_alignment_attrs(&e, st);
                    }
                }
                _ => {}
            },
            Ok(Event::End(e)) => match e.name().as_ref() {
                "numFmts" | "indexedColors" | "fonts" | "fills" | "borders" | "cellXfs" => {
                    sec = Section::None
                }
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
                    if let Some(st) = cur_xf.take() {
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
    custom_num_fmts: &HashMap<u32, String>,
) -> CellStyle {
    let mut font_id = 0usize;
    let mut fill_id = 0usize;
    let mut border_id = 0usize;
    let mut num_fmt_id = 0u32;

    for a in e.attributes().flatten() {
        let Ok(s) = std::str::from_utf8(a.value.as_bytes()) else {
            continue;
        };
        match a.key.as_ref() {
            "fontId" => font_id = s.parse::<usize>().unwrap_or(0),
            "fillId" => fill_id = s.parse::<usize>().unwrap_or(0),
            "borderId" => border_id = s.parse::<usize>().unwrap_or(0),
            "numFmtId" => num_fmt_id = s.parse::<u32>().unwrap_or(0),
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
    if num_fmt_id != 0 {
        st.num_fmt = custom_num_fmts
            .get(&num_fmt_id)
            .cloned()
            .or_else(|| builtin_num_fmt(num_fmt_id).map(str::to_string));
    }
    st
}

fn apply_alignment_attrs(e: &quick_xml::events::BytesStart<'_>, st: &mut CellStyle) {
    for a in e.attributes().flatten() {
        let Ok(s) = std::str::from_utf8(a.value.as_bytes()) else {
            continue;
        };
        match a.key.as_ref() {
            "horizontal" => {
                st.h_align = match s {
                    "left" => HAlign::Left,
                    "center" | "centerContinuous" => HAlign::Center,
                    "right" => HAlign::Right,
                    _ => HAlign::General,
                };
            }
            "vertical" => {
                st.v_align = match s {
                    "top" => VAlign::Top,
                    "bottom" => VAlign::Bottom,
                    _ => VAlign::Center,
                };
            }
            "wrapText" => {
                st.wrap_text = s == "1" || s == "true";
            }
            _ => {}
        }
    }
}

struct WorkbookXmlMeta {
    sheet_paths: HashMap<String, String>,
    hidden_sheets: HashSet<String>,
    very_hidden_sheets: HashSet<String>,
    defined_names_count: usize,
    defined_names: Vec<DefinedName>,
}

fn parse_defined_name_attrs(e: &quick_xml::events::BytesStart<'_>) -> DefinedName {
    let mut defined = DefinedName::default();
    for attr in e.attributes().flatten() {
        let value = attr
            .normalized_value(XmlVersion::Implicit1_0)
            .map(|v| v.into_owned())
            .unwrap_or_default();
        match attr.key.as_ref() {
            "name" => defined.name = value,
            "localSheetId" => defined.local_sheet_id = value.parse().ok(),
            "hidden" => defined.hidden = value == "1" || value.eq_ignore_ascii_case("true"),
            _ => {}
        }
    }
    defined
}

fn parse_auto_filter_range(reference: &str) -> Option<AutoFilterRange> {
    let (start, end) = reference.split_once(':').unwrap_or((reference, reference));
    let (r0, c0) = parse_excel_coord(start.trim())?;
    let (r1, c1) = parse_excel_coord(end.trim())?;
    if r0 > r1 || c0 > c1 || r1 >= 1_048_576 || c1 >= 16_384 {
        return None;
    }
    Some(AutoFilterRange { r0, c0, r1, c1 })
}

fn parse_workbook_xml_meta(archive: &mut ZipArchive<File>) -> WorkbookXmlMeta {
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
                            if let Ok(v) = a.normalized_value(XmlVersion::Implicit1_0) {
                                match a.key.as_ref() {
                                    "Id" => id = v.into_owned(),
                                    "Target" => target = v.into_owned(),
                                    _ => {}
                                }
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
    let mut hidden_sheets = HashSet::new();
    let mut very_hidden_sheets = HashSet::new();
    let mut defined_names = Vec::new();
    let mut current_defined_name: Option<DefinedName> = None;
    let mut in_defined_names = false;

    if let Some(wb_xml) = read_zip_string(archive, "xl/workbook.xml") {
        let mut reader = XmlReader::from_str(&wb_xml);
        loop {
            match reader.read_event() {
                Ok(Event::Start(e)) => {
                    if e.name().as_ref() == "definedNames" {
                        in_defined_names = true;
                    } else if e.name().as_ref() == "definedName" && in_defined_names {
                        current_defined_name = Some(parse_defined_name_attrs(&e));
                    } else if e.name().as_ref() == "sheet" {
                        collect_sheet_meta(
                            &e,
                            &rels_map,
                            &mut sheet_paths,
                            &mut hidden_sheets,
                            &mut very_hidden_sheets,
                        );
                    }
                }
                Ok(Event::Empty(e)) => {
                    if e.name().as_ref() == "sheet" {
                        collect_sheet_meta(
                            &e,
                            &rels_map,
                            &mut sheet_paths,
                            &mut hidden_sheets,
                            &mut very_hidden_sheets,
                        );
                    } else if e.name().as_ref() == "definedName" && in_defined_names {
                        defined_names.push(parse_defined_name_attrs(&e));
                    }
                }
                Ok(Event::Text(e)) => {
                    if let Some(current) = current_defined_name.as_mut() {
                        current.formula.push_str(e.as_ref());
                    }
                }
                Ok(Event::CData(e)) => {
                    if let Some(current) = current_defined_name.as_mut() {
                        current.formula.push_str(e.as_ref());
                    }
                }
                Ok(Event::GeneralRef(e)) => {
                    if let Some(current) = current_defined_name.as_mut() {
                        let reference = format!("&{};", e.as_ref());
                        if let Ok(decoded) = quick_xml::escape::unescape(&reference) {
                            current.formula.push_str(&decoded);
                        } else {
                            current.formula.push_str(&reference);
                        }
                    }
                }
                Ok(Event::End(e)) => {
                    if e.name().as_ref() == "definedName" {
                        if let Some(current) = current_defined_name.take() {
                            defined_names.push(current);
                        }
                    } else if e.name().as_ref() == "definedNames" {
                        in_defined_names = false;
                    }
                }
                Ok(Event::Eof) | Err(_) => break,
                _ => {}
            }
        }
    }

    let defined_names_count = defined_names.len();
    WorkbookXmlMeta {
        sheet_paths,
        hidden_sheets,
        very_hidden_sheets,
        defined_names_count,
        defined_names,
    }
}

fn collect_sheet_meta(
    e: &quick_xml::events::BytesStart<'_>,
    rels_map: &HashMap<String, String>,
    sheet_paths: &mut HashMap<String, String>,
    hidden_sheets: &mut HashSet<String>,
    very_hidden_sheets: &mut HashSet<String>,
) {
    let mut name = String::new();
    let mut rid = String::new();
    let mut is_hidden = false;
    let mut is_very_hidden = false;
    for a in e.attributes().flatten() {
        let k = a.key.as_ref();
        if k == "name" {
            name = a
                .normalized_value(XmlVersion::Implicit1_0)
                .map(|v| v.into_owned())
                .unwrap_or_default();
        } else if k == "r:id" || k.ends_with(":id") {
            if let Ok(v) = a.normalized_value(XmlVersion::Implicit1_0) {
                rid = v.into_owned();
            }
        } else if k == "state" {
            is_hidden = a.value.as_ref() == "hidden" || a.value.as_ref() == "veryHidden";
            is_very_hidden = a.value.as_ref() == "veryHidden";
        }
    }
    if !name.is_empty() {
        if is_hidden {
            hidden_sheets.insert(name.clone());
        }
        if is_very_hidden {
            very_hidden_sheets.insert(name.clone());
        }
        if let Some(p) = rels_map.get(&rid) {
            sheet_paths.insert(name, p.clone());
        }
    }
}

fn is_well_formed_xml(xml: &str) -> bool {
    let mut reader = XmlReader::from_str(xml);
    loop {
        match reader.read_event() {
            Ok(Event::Eof) => return true,
            Ok(_) => {}
            Err(_) => return false,
        }
    }
}

/// 获取 XML 中指定元素的原始字节范围；支持嵌套子元素和自闭合元素。
fn xml_element_range(xml: &str, target: &[u8]) -> Result<Option<(usize, usize)>, ()> {
    let mut reader = XmlReader::from_str(xml);
    let mut start = None;
    let mut depth = 0usize;
    loop {
        let event_start = reader.buffer_position() as usize;
        let event = reader.read_event().map_err(|_| ())?;
        let event_end = reader.buffer_position() as usize;
        match event {
            Event::Start(e) => {
                if start.is_none() && e.name().as_ref().as_bytes() == target {
                    start = Some(event_start);
                    depth = 1;
                } else if start.is_some() {
                    depth += 1;
                }
            }
            Event::Empty(e) if start.is_none() && e.name().as_ref().as_bytes() == target => {
                return Ok(Some((event_start, event_end)));
            }
            Event::End(_) if start.is_some() => {
                depth = depth.saturating_sub(1);
                if depth == 0 {
                    return Ok(Some((start.unwrap(), event_end)));
                }
            }
            Event::Eof => break,
            _ => {}
        }
    }
    if start.is_some() { Err(()) } else { Ok(None) }
}

fn replace_xml_element(xml: &str, target: &[u8], replacement: &str) -> Result<String, String> {
    let Some((start, end)) = xml_element_range(xml, target)
        .map_err(|_| "定位工作表 XML 元素失败".to_string())? else {
        return Err("目标工作表 XML 中未找到待替换的自动筛选元素".to_string());
    };
    let mut out = String::with_capacity(xml.len() + replacement.len());
    out.push_str(&xml[..start]);
    out.push_str(replacement);
    out.push_str(&xml[end..]);
    Ok(out)
}

/// 将原始筛选 XML 注回 rust_xlsxwriter 生成的工作表 XML，其他 ZIP 部件保持原样。
fn restore_auto_filter_xml(path: &Path, sheets: &[SheetData]) -> Result<(), String> {
    if !sheets.iter().any(|sheet| sheet.auto_filter_xml.is_some()) {
        return Ok(());
    }
    let source = File::open(path).map_err(|e| format!("重新打开临时 XLSX 失败: {e}"))?;
    let mut archive = ZipArchive::new(source).map_err(|e| format!("读取临时 XLSX ZIP 失败: {e}"))?;
    let rewrite_path = path.with_extension("autofilter.tmp.xlsx");
    let guard = TempFileGuard(rewrite_path.clone());
    let target = File::create(&rewrite_path).map_err(|e| format!("创建筛选 XML 临时文件失败: {e}"))?;
    let mut writer = ZipWriter::new(target);
    for index in 0..archive.len() {
        let mut entry = archive.by_index(index).map_err(|e| format!("读取 XLSX ZIP 条目失败: {e}"))?;
        let name = entry.name().map_err(|e| format!("读取 XLSX ZIP 条目名称失败: {e}"))?.to_string();
        let is_dir = entry.is_dir();
        let mut data = Vec::new();
        entry.read_to_end(&mut data).map_err(|e| format!("读取 XLSX 部件 [{name}] 失败: {e}"))?;
        if !is_dir {
            if let Some(sheet_index) = (1..=sheets.len()).find(|i| name == format!("xl/worksheets/sheet{i}.xml")) {
                if let Some(raw_xml) = sheets[sheet_index - 1].auto_filter_xml.as_deref() {
                    let xml = String::from_utf8(data).map_err(|e| format!("工作表 [{name}] XML 不是 UTF-8: {e}"))?;
                    data = replace_xml_element(&xml, b"autoFilter", raw_xml)?.into_bytes();
                }
            }
        }
        if is_dir {
            writer.add_directory(name, SimpleFileOptions::default())
                .map_err(|e| format!("写入 XLSX 目录失败: {e}"))?;
        } else {
            writer.start_file(name, SimpleFileOptions::default())
                .map_err(|e| format!("写入 XLSX 部件失败: {e}"))?;
            writer.write_all(&data).map_err(|e| format!("写入 XLSX 部件内容失败: {e}"))?;
        }
    }
    writer.finish().map_err(|e| format!("完成 XLSX ZIP 重写失败: {e}"))?;
    replace_file_safely(&rewrite_path, path, false)?;
    drop(guard);
    Ok(())
}

fn enrich_ooxml_styles_and_risks(path: &Path, workbook: &mut WorkbookData) {
    let Ok(file) = File::open(path) else {
        workbook.risk_info.metadata_scan_incomplete = true;
        workbook.risk_info.notes.push("无法重新打开原始 OOXML 容器，元数据风险扫描不完整。".to_string());
        return;
    };
    let Ok(mut archive) = ZipArchive::new(file) else {
        workbook.risk_info.metadata_scan_incomplete = true;
        workbook.risk_info.notes.push("原始 OOXML 容器无法读取，元数据风险扫描不完整。".to_string());
        return;
    };

    let mut names = HashSet::new();
    for name in archive.file_names() {
        match name {
            Ok(name) => {
                names.insert(name.to_ascii_lowercase());
            }
            Err(_) => workbook.risk_info.metadata_scan_incomplete = true,
        }
    }
    for required in ["xl/workbook.xml", "xl/_rels/workbook.xml.rels"] {
        match read_zip_string(&mut archive, required) {
            Some(xml) if is_well_formed_xml(&xml) => {}
            _ => workbook.risk_info.metadata_scan_incomplete = true,
        }
    }
    if names.contains("xl/styles.xml") {
        match read_zip_string(&mut archive, "xl/styles.xml") {
            Some(xml) if is_well_formed_xml(&xml) => {}
            _ => workbook.risk_info.metadata_scan_incomplete = true,
        }
    }

    // 探测 ZIP 内的宏观特征（宏、图表、图片、批注、透视表、外部链接）
    for i in 0..archive.len() {
        let entry = match archive.by_index(i) {
            Ok(entry) => entry,
            Err(_) => {
                workbook.risk_info.metadata_scan_incomplete = true;
                continue;
            }
        };
        let name = match entry.name() {
            Ok(name) => name.to_ascii_lowercase(),
            Err(_) => {
                workbook.risk_info.metadata_scan_incomplete = true;
                continue;
            }
        };
            if name == "xl/vbaproject.bin" {
                workbook.risk_info.has_macros = true;
            } else if name.starts_with("xl/charts/") {
                workbook.risk_info.has_charts = true;
            } else if name.starts_with("xl/drawings/") || name.starts_with("xl/media/") {
                workbook.risk_info.has_drawings_or_images = true;
            } else if name.starts_with("xl/comments") || name.starts_with("xl/threadedcomments") {
                workbook.risk_info.has_comments = true;
            } else if name.starts_with("xl/pivottables/") {
                workbook.risk_info.has_pivot_tables = true;
            } else if name.starts_with("xl/externallinks/") {
                workbook.risk_info.has_external_links = true;
            }

            // 当前写入器会重建 OOXML 包，只能保证保留明确建模的核心部件。
            // 其他 xl/ 部件（如表格、超链接关系、切片器、嵌入对象、查询和打印设置）
            // 均视为可能丢失，禁止直接覆盖原文件。
            let supported_core_part = matches!(
                name.as_str(),
                "xl/workbook.xml"
                    | "xl/_rels/workbook.xml.rels"
                    | "xl/styles.xml"
                    | "xl/theme/theme1.xml"
                    | "xl/sharedstrings.xml"
            ) || (name.starts_with("xl/worksheets/sheet")
                && name.ends_with(".xml")
                && !name.contains("/_rels/"));
            if name.starts_with("xl/") && !supported_core_part {
                workbook.risk_info.has_unsupported_parts = true;
            }
    }

    let theme = read_zip_string(&mut archive, "xl/theme/theme1.xml")
        .filter(|xml| is_well_formed_xml(xml))
        .map(|xml| parse_theme_colors(&xml))
        .unwrap_or_else(default_office_theme);

    let styles = read_zip_string(&mut archive, "xl/styles.xml")
        .filter(|xml| is_well_formed_xml(xml))
        .map(|xml| parse_styles_xml(&xml, &theme))
        .unwrap_or_else(|| vec![CellStyle::default()]);

    let meta = parse_workbook_xml_meta(&mut archive);
    if meta.sheet_paths.len() < workbook.sheets.len() {
        workbook.risk_info.metadata_scan_incomplete = true;
    }
    if !meta.very_hidden_sheets.is_empty() {
        workbook.risk_info.has_unsupported_parts = true;
    }
    workbook.risk_info.defined_names_count = meta.defined_names_count;
    workbook.risk_info.defined_names = meta.defined_names.clone();
    workbook.risk_info.hidden_sheets_count = meta.hidden_sheets.len();
    workbook.risk_info.notes.retain(|note| !note.contains("命名区域"));
    if !meta.defined_names.is_empty() {
        workbook.risk_info.notes.push(format!(
            "已读取 {} 个工作簿级/工作表级命名区域定义；保存时将保留名称与引用公式。",
            meta.defined_names.len()
        ));
        if meta.defined_names.iter().any(|name| name.hidden) {
            workbook.risk_info.has_unsupported_parts = true;
            workbook.risk_info.notes.push(
                "部分命名区域带有 hidden 标记；当前 XLSX 写入器无法保留该隐藏标记。".to_string(),
            );
        }
    }

    for (idx, sheet) in workbook.sheets.iter_mut().enumerate() {
        sheet.hidden = meta.hidden_sheets.contains(&sheet.name);
        sheet.styles = styles.clone();
        let fallback_path = format!("xl/worksheets/sheet{}.xml", idx + 1);
        let xml_path = meta
            .sheet_paths
            .get(&sheet.name)
            .map(String::as_str)
            .unwrap_or(&fallback_path);

        let Some(sheet_xml) = read_zip_string(&mut archive, xml_path) else {
            workbook.risk_info.metadata_scan_incomplete = true;
            continue;
        };
        // 保留完整 autoFilter 子树，避免只读取范围而丢失具体筛选条件和排序状态。
        match xml_element_range(&sheet_xml, b"autoFilter") {
            Ok(Some((start, end))) => sheet.auto_filter_xml = Some(sheet_xml[start..end].to_string()),
            Ok(None) => {}
            Err(()) => workbook.risk_info.metadata_scan_incomplete = true,
        }
        // 本次解析循环会直接捕获 XML 错误；避免为每张大型工作表重复完整扫描一次。
        let mut reader = XmlReader::from_str(&sheet_xml);
        loop {
            match reader.read_event() {
                Ok(Event::Start(e)) | Ok(Event::Empty(e)) => match e.name().as_ref() {
                    "conditionalFormatting" => {
                        workbook.risk_info.has_conditional_formatting = true;
                    }
                    "pane" => {
                        let mut state = None;
                        let mut x_split = None;
                        let mut y_split = None;
                        let mut invalid_split = false;
                        for a in e.attributes().flatten() {
                            let Ok(value) = std::str::from_utf8(a.value.as_bytes()) else {
                                continue;
                            };
                            match a.key.as_ref() {
                                "state" => state = Some(value.to_string()),
                                "xSplit" => match value.parse::<usize>() {
                                    Ok(v) => x_split = Some(v),
                                    Err(_) => invalid_split = true,
                                },
                                "ySplit" => match value.parse::<usize>() {
                                    Ok(v) => y_split = Some(v),
                                    Err(_) => invalid_split = true,
                                },
                                _ => {}
                            }
                        }
                        if invalid_split {
                            workbook.risk_info.metadata_scan_incomplete = true;
                        } else if matches!(state.as_deref(), Some("frozen" | "frozenSplit")) {
                            sheet.freeze_cols_hint = x_split.unwrap_or(0);
                            sheet.freeze_rows_hint = y_split.unwrap_or(0);
                        } else {
                            // 普通 split pane 不能等同于冻结窗格；当前模型不支持时明确标记风险。
                            workbook.risk_info.has_unsupported_parts = true;
                        }
                    }
                    "autoFilter" => {
                        let mut reference = None;
                        for a in e.attributes().flatten() {
                            if a.key.as_ref() == "ref" {
                                if let Ok(value) = std::str::from_utf8(a.value.as_bytes()) {
                                    reference = Some(value.to_string());
                                }
                            }
                        }
                        if let Some(reference) = reference {
                            if let Some(range) = parse_auto_filter_range(&reference) {
                                sheet.auto_filter_range = Some(range);
                            } else {
                                workbook.risk_info.metadata_scan_incomplete = true;
                            }
                        } else {
                            workbook.risk_info.metadata_scan_incomplete = true;
                        }
                    }
                    "filterColumn" | "sortState" => {
                        // 已完整捕获 autoFilter 原始子树，可随工作表 XML 一起无损写回。
                        if sheet.auto_filter_xml.is_none() {
                            workbook.risk_info.has_unsupported_parts = true;
                        }
                    }
                    "hyperlink" | "sheetProtection" | "tableParts" | "pageSetup"
                    | "pageMargins" | "printOptions" | "headerFooter" | "drawing"
                    | "legacyDrawing" | "oleObjects" | "controls" | "extLst" => {
                        workbook.risk_info.has_unsupported_parts = true;
                    }
                    "dataValidations" | "dataValidation" => {
                        workbook.risk_info.has_data_validations = true;
                    }
                    "col" => {
                        let mut min_c = None;
                        let mut max_c = None;
                        let mut width = None;
                        let mut hidden = false;
                        for a in e.attributes().flatten() {
                            let Ok(vs) = std::str::from_utf8(a.value.as_bytes()) else {
                                continue;
                            };
                            match a.key.as_ref() {
                                "min" => min_c = vs.parse::<usize>().ok(),
                                "max" => max_c = vs.parse::<usize>().ok(),
                                "width" => width = vs.parse::<f32>().ok(),
                                "hidden" => hidden = vs == "1" || vs == "true",
                                _ => {}
                            }
                        }
                        if let (Some(c0), Some(c1)) = (min_c, max_c) {
                            for c in c0..=c1.min(c0 + 256) {
                                if c == 0 {
                                    continue;
                                }
                                if hidden {
                                    sheet.hidden_cols_hint.insert(c - 1);
                                }
                                if let Some(w) = width {
                                    let px = (w * 7.6 + 10.0).clamp(16.0, 480.0);
                                    sheet.col_widths_hint.insert(c - 1, px);
                                }
                            }
                        }
                    }
                    "row" => {
                        let mut r_num = None;
                        let mut ht = None;
                        let mut custom_ht = false;
                        let mut hidden = false;
                        for a in e.attributes().flatten() {
                            let Ok(vs) = std::str::from_utf8(a.value.as_bytes()) else {
                                continue;
                            };
                            match a.key.as_ref() {
                                "r" => r_num = vs.parse::<usize>().ok(),
                                "ht" => ht = vs.parse::<f32>().ok(),
                                "customHeight" => custom_ht = vs == "1" || vs == "true",
                                "hidden" => hidden = vs == "1" || vs == "true",
                                _ => {}
                            }
                        }
                        if let Some(r) = r_num.filter(|r| *r > 0) {
                            if hidden {
                                sheet.hidden_rows_hint.insert(r - 1);
                            }
                            if let Some(h) = ht {
                                if custom_ht || h > 16.0 {
                                    sheet
                                        .row_heights_hint
                                        .insert(r - 1, (h * 1.333).clamp(14.0, 320.0));
                                }
                            }
                        }
                    }
                    "c" => {
                        let mut coord = None;
                        let mut style_id = 0u32;
                        for a in e.attributes().flatten() {
                            let Ok(vs) = std::str::from_utf8(a.value.as_bytes()) else {
                                continue;
                            };
                            match a.key.as_ref() {
                                "r" => coord = parse_excel_coord(vs),
                                "s" => style_id = vs.parse::<u32>().unwrap_or(0),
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
                Ok(Event::Eof) => break,
                Err(_) => {
                    workbook.risk_info.metadata_scan_incomplete = true;
                    break;
                }
                _ => {}
            }
        }
    }
    if workbook.risk_info.metadata_scan_incomplete {
        workbook.risk_info.notes.push(
            "工作簿部分 OOXML 元数据无法完整读取；为避免漏检宏、图表或其他扩展内容，已禁用直接覆盖原文件。".to_string()
        );
    }
}

// ======================= 安全原子保存与写回后校验 =======================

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
    if let Some(nf) = &st.num_fmt {
        fmt = fmt.set_num_format(nf);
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

fn sanitize_unique_sheet_name(raw: &str, idx: usize, used: &mut HashSet<String>) -> String {
    let cleaned: String = raw
        .chars()
        .filter(|c| !matches!(c, '[' | ']' | ':' | '*' | '?' | '/' | '\\'))
        .collect();
    // Excel 允许工作表名包含首尾空格；trim() 会破坏 ET 中被公式引用的尾随空格名称。
    // 仅移除 Excel 明确禁止的首尾单引号，不改写合法空格。
    let trimmed = cleaned.trim_matches('\'');
    let base: String = if trimmed.is_empty() {
        format!("Sheet{}", idx + 1)
    } else {
        trimmed.chars().take(31).collect()
    };

    if used.insert(base.to_lowercase()) {
        return base;
    }
    for n in 2..1000 {
        let suffix = format!("_{n}");
        let max_base = 31usize.saturating_sub(suffix.chars().count());
        let prefix: String = base.chars().take(max_base).collect();
        let candidate = format!("{prefix}{suffix}");
        if used.insert(candidate.to_lowercase()) {
            return candidate;
        }
    }
    format!("Sheet_{}", idx + 1)
}

fn replace_file_safely(tmp_path: &Path, target: &Path, backup_first: bool) -> Result<(), String> {
    use std::time::{SystemTime, UNIX_EPOCH};

    let parent = target
        .parent()
        .filter(|p| !p.as_os_str().is_empty())
        .unwrap_or_else(|| Path::new("."));
    let file_name = target
        .file_name()
        .ok_or_else(|| "目标文件名无效".to_string())?
        .to_string_lossy();
    let nonce = SystemTime::now()
        .duration_since(UNIX_EPOCH)
        .map(|d| d.as_nanos())
        .unwrap_or(0);
    let rollback = parent.join(format!(
        ".{file_name}.{}.{}.rollback",
        std::process::id(),
        nonce
    ));

    if !target.exists() {
        return std::fs::rename(tmp_path, target)
            .map_err(|e| format!("移动已校验临时文件失败: {e}"));
    }
    if !target.is_file() {
        return Err("目标路径不是普通文件，已取消覆盖".to_string());
    }

    if backup_first {
        let mut backup_os = target.as_os_str().to_os_string();
        backup_os.push(".bak");
        let backup = PathBuf::from(backup_os);
        std::fs::copy(target, &backup)
            .map_err(|e| format!("创建原文件备份 (.bak) 失败，已取消覆盖: {e}"))?;
    }

    // Windows 的 rename 不会覆盖已有文件。先把旧文件改名到同目录回滚文件，
    // 再将已校验的新文件移入；失败时恢复旧文件，避免 copy() 部分覆盖原文件。
    std::fs::rename(target, &rollback)
        .map_err(|e| format!("无法安全暂存原文件，已取消覆盖: {e}"))?;

    if let Err(write_error) = std::fs::rename(tmp_path, target) {
        return match std::fs::rename(&rollback, target) {
            Ok(()) => Err(format!("替换新文件失败，原文件已恢复: {write_error}")),
            Err(restore_error) => Err(format!(
                "替换新文件失败: {write_error}；原文件恢复失败: {restore_error}，原文件保留在 {}",
                rollback.display()
            )),
        };
    }

    let _ = std::fs::remove_file(&rollback);
    Ok(())
}

struct TempFileGuard(PathBuf);

impl Drop for TempFileGuard {
    fn drop(&mut self) {
        if self.0.exists() {
            let _ = std::fs::remove_file(&self.0);
        }
    }
}

fn saved_cell_matches(expected: &CellValue, actual: Option<&Data>) -> bool {
    let Some(actual) = actual else {
        return expected.text.is_empty() && expected.kind == CellKind::Empty;
    };
    match expected.kind {
        CellKind::Empty => matches!(actual, Data::Empty) || matches!(actual, Data::String(value) if value.is_empty()),
        CellKind::Text | CellKind::Error => matches!(actual, Data::String(value) if value == &expected.text),
        CellKind::Bool => matches!(actual, Data::Bool(value) if *value == expected.text.eq_ignore_ascii_case("true")),
        CellKind::Number => {
            let Some(want) = expected.text.trim().parse::<f64>().ok() else { return false; };
            let got = match actual {
                Data::Int(value) => *value as f64,
                Data::Float(value) => *value,
                _ => return false,
            };
            (want - got).abs() <= 1e-10_f64.max(want.abs() * 1e-12)
        }
        CellKind::Date => {
            if let Some(want) = expected.date_serial {
                let got = match actual {
                    Data::DateTime(value) => value.as_f64(),
                    Data::Float(value) => *value,
                    Data::Int(value) => *value as f64,
                    _ => return false,
                };
                (want - got).abs() < 1e-8
            } else {
                matches!(actual, Data::String(value) if value == &expected.text)
                    || matches!(actual, Data::DateTimeIso(value) if value == &expected.text)
            }
        }
    }
}

fn verify_saved_xlsx(
    tmp_path: &Path,
    expected: &WorkbookData,
    written_names: &[String],
) -> Result<(), String> {
    let mut wb: Xlsx<_> =
        open_workbook(tmp_path).map_err(|e| format!("保存后重读校验失败（文件无法解析）: {e}"))?;
    let names = wb.sheet_names().to_vec();
    if names.len() != written_names.len() {
        return Err(format!(
            "保存校验失败：工作表数量不一致（预期 {}，实际 {}）",
            written_names.len(),
            names.len()
        ));
    }
    for (idx, (exp_name, got_name)) in written_names.iter().zip(names.iter()).enumerate() {
        if exp_name != got_name {
            return Err(format!(
                "保存校验失败：工作表名称不匹配（预期 {exp_name}，实际 {got_name}）"
            ));
        }
        let range = wb
            .worksheet_range(got_name)
            .map_err(|e| format!("保存校验失败：读取工作表 [{got_name}] 失败: {e}"))?;

        let orig_sheet = &expected.sheets[idx];
        let expected_non_empty: usize = orig_sheet
            .rows
            .iter()
            .flat_map(|r| r.iter())
            .filter(|c| !c.text.is_empty())
            .count();
        let got_non_empty: usize = range
            .rows()
            .flat_map(|r| r.iter())
            .filter(|d| match d {
                Data::Empty => false,
                Data::String(value) => !value.is_empty(),
                _ => true,
            })
            .count();
        if expected_non_empty != got_non_empty {
            return Err(format!(
                "保存校验失败：工作表 [{got_name}] 非空单元格数量不一致（预期 {expected_non_empty}，实际 {got_non_empty}）"
            ));
        }
        for (r, row) in orig_sheet.rows.iter().enumerate() {
            for (c, cell) in row.iter().enumerate() {
                if cell.text.is_empty() || orig_sheet.formulas.contains_key(&(r, c)) {
                    continue;
                }
                if !saved_cell_matches(cell, range.get_value((r as u32, c as u32))) {
                    return Err(format!(
                        "保存校验失败：工作表 [{got_name}] 单元格 {}{} 的值或类型发生变化",
                        col_to_excel_name(c),
                        r + 1
                    ));
                }
            }
        }

        let formula_range = wb
            .worksheet_formula(got_name)
            .map_err(|e| format!("保存校验失败：读取工作表 [{got_name}] 公式失败: {e}"))?;
        let (formula_start_r, formula_start_c) = formula_range.start().unwrap_or((0, 0));
        let mut actual_formulas = HashMap::new();
        for (r_offset, row) in formula_range.rows().enumerate() {
            for (c_offset, formula) in row.iter().enumerate() {
                if !formula.is_empty() {
                    actual_formulas.insert(
                        (
                            formula_start_r as usize + r_offset,
                            formula_start_c as usize + c_offset,
                        ),
                        formula.as_str(),
                    );
                }
            }
        }

        let expected_formula_count = orig_sheet.formulas.len();
        let actual_formula_count = actual_formulas.len();
        if expected_formula_count != actual_formula_count {
            return Err(format!(
                "保存校验失败：工作表 [{got_name}] 公式数量不一致（预期 {expected_formula_count}，实际 {actual_formula_count}）"
            ));
        }

        // 只比较公式总数无法发现“公式数量相同但坐标错位/公式文本被改写”。
        // 必须逐个核对单元格坐标与公式正文，避免错误文件通过保存校验。
        for (&(r, c), expected_formula) in &orig_sheet.formulas {
            let Some(actual_formula) = actual_formulas.get(&(r, c)) else {
                return Err(format!(
                    "保存校验失败：工作表 [{got_name}] 单元格 {}{} 的公式丢失或坐标发生变化",
                    col_to_excel_name(c),
                    r + 1
                ));
            };
            let expected_formula = expected_formula.strip_prefix('=').unwrap_or(expected_formula);
            let actual_formula = actual_formula.strip_prefix('=').unwrap_or(actual_formula);
            if expected_formula != actual_formula {
                return Err(format!(
                    "保存校验失败：工作表 [{got_name}] 单元格 {}{} 的公式内容发生变化（预期: {expected_formula}，实际: {actual_formula}）",
                    col_to_excel_name(c),
                    r + 1
                ));
            }
        }

        let expected_merge_count = orig_sheet.merges.len();
        let actual_merge_count = wb
            .merge_cells_by_sheet_name(got_name)
            .map_err(|e| format!("保存校验失败：读取工作表 [{got_name}] 合并区域失败: {e}"))?
            .len();
        if expected_merge_count != actual_merge_count {
            return Err(format!(
                "保存校验失败：工作表 [{got_name}] 合并区域数量不一致（预期 {expected_merge_count}，实际 {actual_merge_count}）"
            ));
        }
    }
    Ok(())
}

/// 安全原子保存 .xlsx：
/// 1. 写入同目录临时文件；2. 重读临时文件校验完整性；3. 必要时备份原文件 .bak；4. 原子重命名替换。
pub fn save_workbook_xlsx_safe(
    wb: &WorkbookData,
    layouts: &[SheetLayoutState],
    path: &Path,
    backup_first: bool,
) -> Result<(), String> {
    let parent = path
        .parent()
        .filter(|p| !p.as_os_str().is_empty())
        .unwrap_or_else(|| Path::new("."));
    let ts = std::time::SystemTime::now()
        .duration_since(std::time::UNIX_EPOCH)
        .map(|d| d.as_nanos())
        .unwrap_or(0);
    let sequence = TEMP_SAVE_COUNTER.fetch_add(1, Ordering::Relaxed);
    let tmp_path = parent.join(format!(
        ".wps_tmp_{}_{}_{}.xlsx",
        std::process::id(),
        ts,
        sequence
    ));
    let guard = TempFileGuard(tmp_path.clone());

    let mut out_wb = Workbook::new();
    let mut used_names = HashSet::new();
    let mut written_names = Vec::with_capacity(wb.sheets.len());

    if wb.sheets.is_empty() {
        return Err("工作簿至少需要包含一个工作表".to_string());
    }
    if wb.sheets.iter().all(|sheet| sheet.hidden) {
        return Err("工作簿不能将所有工作表都设为隐藏状态".to_string());
    }

    for (s_idx, sheet) in wb.sheets.iter().enumerate() {
        if sheet.rows.len() > 1_048_576 || sheet.col_count > 16_384
            || sheet.rows.iter().any(|row| row.len() > 16_384)
        {
            return Err(format!(
                "工作表 [{}] 超出 XLSX 行列上限（1,048,576 行 × 16,384 列），已取消保存",
                sheet.name
            ));
        }
        let ws = out_wb.add_worksheet();
        let safe_name = sanitize_unique_sheet_name(&sheet.name, s_idx, &mut used_names);
        written_names.push(safe_name.clone());
        ws.set_name(&safe_name)
            .map_err(|e| format!("设置工作表名失败: {e}"))?;

        if sheet.hidden {
            ws.set_hidden(true);
        }

        if let Some(filter) = sheet.auto_filter_range {
            if filter.r0 > filter.r1 || filter.c0 > filter.c1
                || filter.r1 >= 1_048_576 || filter.c1 >= 16_384
            {
                return Err(format!("工作表 [{}] 自动筛选范围无效或超出 XLSX 上限", sheet.name));
            }
            ws.autofilter(
                filter.r0 as u32,
                filter.c0 as u16,
                filter.r1 as u32,
                filter.c1 as u16,
            )
            .map_err(|e| format!("设置工作表 [{}] 自动筛选范围失败: {e}", sheet.name))?;
        }

        let layout = layouts.get(s_idx);
        if let Some(l) = layout {
            for (c, &px) in l.col_widths.iter().enumerate() {
                let excel_chars = ((px - 10.0) / 7.6).max(1.0) as f64;
                ws.set_column_width(c as u16, excel_chars)
                    .map_err(|e| format!("设置工作表 [{}] 第 {} 列列宽失败: {e}", sheet.name, c + 1))?;
            }
            for &c in &l.hidden_cols {
                if c >= 16_384 {
                    return Err(format!("工作表 [{}] 隐藏列坐标超出 XLSX 上限", sheet.name));
                }
                ws.set_column_hidden(c as u16)
                    .map_err(|e| format!("隐藏工作表 [{}] 第 {} 列失败: {e}", sheet.name, c + 1))?;
            }
            for (r, &px) in l.row_heights.iter().enumerate() {
                if (px - 24.0).abs() > 1.0 && r < sheet.rows.len() {
                    ws.set_row_height(r as u32, (px / 1.333) as f64)
                        .map_err(|e| format!("设置工作表 [{}] 第 {} 行行高失败: {e}", sheet.name, r + 1))?;
                }
            }
            for &r in &sheet.hidden_rows_hint {
                if r >= 1_048_576 {
                    return Err(format!("工作表 [{}] 隐藏行坐标超出 XLSX 上限", sheet.name));
                }
                ws.set_row_hidden(r as u32)
                    .map_err(|e| format!("隐藏工作表 [{}] 第 {} 行失败: {e}", sheet.name, r + 1))?;
            }
            if l.freeze_rows > 0 || l.freeze_cols > 0 {
                ws.set_freeze_panes(l.freeze_rows as u32, l.freeze_cols as u16)
                    .map_err(|e| format!("设置工作表 [{}] 冻结窗格失败: {e}", sheet.name))?;
            }
        }

        let compiled_formats: Vec<Format> = sheet.styles.iter().map(build_xlsx_format).collect();
        let fallback_format = Format::new();

        for (r, row) in sheet.rows.iter().enumerate() {
            for (c, cell) in row.iter().enumerate() {
                let fmt = compiled_formats
                    .get(cell.style_idx as usize)
                    .or_else(|| compiled_formats.first())
                    .unwrap_or(&fallback_format);

                if let Some(formula_str) = sheet.formulas.get(&(r, c)) {
                    let mut f = Formula::new(formula_str);
                    if !cell.text.is_empty() {
                        f = f.set_result(&cell.text);
                    }
                    ws.write_with_format(r as u32, c as u16, f, fmt)
                        .map_err(|e| format!("写入公式失败: {e}"))?;
                    continue;
                }

                match cell.kind {
                    CellKind::Empty => {
                        if cell.style_idx != 0 {
                            ws.write_with_format(r as u32, c as u16, "", fmt)
                                .map_err(|e| format!("写入空白单元格样式失败: {e}"))?;
                        }
                    }
                    CellKind::Date => {
                        if let Some(serial) = cell.date_serial {
                            if let Ok(dt) = ExcelDateTime::from_serial_datetime(serial) {
                                let has_number_format = sheet
                                    .styles
                                    .get(cell.style_idx as usize)
                                    .and_then(|style| style.num_fmt.as_ref())
                                    .is_some();
                                let date_fmt = if has_number_format {
                                    fmt.clone()
                                } else {
                                    fmt.clone().set_num_format("yyyy-mm-dd")
                                };
                                ws.write_with_format(r as u32, c as u16, &dt, &date_fmt)
                                    .map_err(|e| format!("写入日期失败: {e}"))?;
                                continue;
                            }
                        }
                        ws.write_with_format(r as u32, c as u16, &cell.text, fmt)
                            .map_err(|e| format!("写入日期文本失败: {e}"))?;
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

        for (&(r, c), formula_str) in &sheet.formulas {
            if r >= 1_048_576 || c >= 16_384 {
                return Err(format!("工作表 [{}] 公式坐标超出 XLSX 行列上限", sheet.name));
            }
            let in_rows = sheet.rows.get(r).and_then(|rw| rw.get(c)).is_some();
            if !in_rows {
                ws.write(r as u32, c as u16, Formula::new(formula_str))
                    .map_err(|e| format!("写入公式 {} 失败: {e}", col_to_excel_name(c)))?;
            }
        }

        for m in &sheet.merges {
            if m.r0 > m.r1 || m.c0 > m.c1 || m.r1 >= 1_048_576 || m.c1 >= 16_384 {
                return Err(format!("工作表 [{}] 存在无效或超出 XLSX 上限的合并区域", sheet.name));
            }
            let cell = sheet.rows.get(m.r0).and_then(|rw| rw.get(m.c0));
            let text = cell.map(|x| x.text.as_str()).unwrap_or("");
            let fmt = cell
                .and_then(|x| compiled_formats.get(x.style_idx as usize))
                .or_else(|| compiled_formats.first())
                .unwrap_or(&fallback_format);
            // merge_range() 只能写入字符串，会覆盖此前按原类型写入的左上角单元格。
            // 先建立合并区域，再按原始单元格类型重写锚点，避免数字/日期/布尔值/公式被转成文本。
            ws.merge_range(
                m.r0 as u32,
                m.c0 as u16,
                m.r1 as u32,
                m.c1 as u16,
                "",
                fmt,
            )
            .map_err(|e| format!("写入工作表 [{}] 合并区域失败: {e}", sheet.name))?;

            if let Some(formula_str) = sheet.formulas.get(&(m.r0, m.c0)) {
                let mut formula = Formula::new(formula_str);
                if !text.is_empty() {
                    formula = formula.set_result(text);
                }
                ws.write_with_format(m.r0 as u32, m.c0 as u16, formula, fmt)
                    .map_err(|e| format!("写入合并区域公式失败: {e}"))?;
            } else if let Some(anchor) = cell {
                match anchor.kind {
                    CellKind::Empty => {}
                    CellKind::Text | CellKind::Error => {
                        ws.write_with_format(m.r0 as u32, m.c0 as u16, text, fmt)
                            .map_err(|e| format!("写入合并区域文本失败: {e}"))?;
                    }
                    CellKind::Number => {
                        if let Ok(number) = text.trim().parse::<f64>() {
                            ws.write_with_format(m.r0 as u32, m.c0 as u16, number, fmt)
                                .map_err(|e| format!("写入合并区域数字失败: {e}"))?;
                        } else {
                            ws.write_with_format(m.r0 as u32, m.c0 as u16, text, fmt)
                                .map_err(|e| format!("写入合并区域文本失败: {e}"))?;
                        }
                    }
                    CellKind::Bool => {
                        let value = text.eq_ignore_ascii_case("true");
                        ws.write_with_format(m.r0 as u32, m.c0 as u16, value, fmt)
                            .map_err(|e| format!("写入合并区域布尔值失败: {e}"))?;
                    }
                    CellKind::Date => {
                        if let Some(serial) = anchor.date_serial {
                            if let Ok(datetime) = ExcelDateTime::from_serial_datetime(serial) {
                                let has_number_format = sheet
                                    .styles
                                    .get(anchor.style_idx as usize)
                                    .and_then(|style| style.num_fmt.as_ref())
                                    .is_some();
                                let date_format = if has_number_format {
                                    fmt.clone()
                                } else {
                                    fmt.clone().set_num_format("yyyy-mm-dd")
                                };
                                ws.write_with_format(
                                    m.r0 as u32,
                                    m.c0 as u16,
                                    &datetime,
                                    &date_format,
                                )
                                .map_err(|e| format!("写入合并区域日期失败: {e}"))?;
                            } else {
                                ws.write_with_format(m.r0 as u32, m.c0 as u16, text, fmt)
                                    .map_err(|e| format!("写入合并区域日期文本失败: {e}"))?;
                            }
                        } else {
                            ws.write_with_format(m.r0 as u32, m.c0 as u16, text, fmt)
                                .map_err(|e| format!("写入合并区域日期文本失败: {e}"))?;
                        }
                    }
                }
            }

            // merge_range() 会将合并区域格式统一为锚点格式；恢复区域内每个单元格
            // 原有的格式，尤其是分别存放在四周边缘单元格上的边框。
            for r in m.r0..=m.r1 {
                for c in m.c0..=m.c1 {
                    let style_idx = sheet
                        .rows
                        .get(r)
                        .and_then(|row| row.get(c))
                        .map(|cell| cell.style_idx)
                        .unwrap_or(0);
                    let cell_fmt = compiled_formats
                        .get(style_idx as usize)
                        .or_else(|| compiled_formats.first())
                        .unwrap_or(&fallback_format);
                    ws.set_cell_format(r as u32, c as u16, cell_fmt)
                        .map_err(|e| format!("恢复合并区域单元格样式失败: {e}"))?;
                }
            }
        }
    }

    // 命名区域必须在保存前写入；工作表级名称通过“工作表名!名称”指定作用域。
    for defined_name in &wb.risk_info.defined_names {
        if defined_name.name.trim().is_empty() || defined_name.formula.trim().is_empty() {
            return Err(format!(
                "命名区域 [{}] 缺少名称或引用公式，已取消保存以避免静默丢失",
                defined_name.name
            ));
        }
        let scoped_name = if let Some(sheet_idx) = defined_name.local_sheet_id {
            let sheet_name = written_names.get(sheet_idx).ok_or_else(|| {
                format!(
                    "命名区域 [{}] 引用了不存在的工作表索引 {}",
                    defined_name.name, sheet_idx
                )
            })?;
            format!("'{}'!{}", sheet_name.replace('\'', "''"), defined_name.name)
        } else {
            defined_name.name.clone()
        };
        let formula = if defined_name.formula.trim_start().starts_with('=') {
            defined_name.formula.clone()
        } else {
            format!("={}", defined_name.formula)
        };
        out_wb
            .define_name(scoped_name, &formula)
            .map_err(|e| format!("写入命名区域 [{}] 失败: {e}", defined_name.name))?;
    }

    // 1. 写入临时文件
    out_wb
        .save(&tmp_path)
        .map_err(|e| format!("写入临时文件失败: {e}"))?;

    // 2. 恢复原始筛选条件/排序状态，再重读校验临时文件完整性。
    restore_auto_filter_xml(&tmp_path, &wb.sheets)?;
    verify_saved_xlsx(&tmp_path, wb, &written_names)?;

    // 3. 若目标已存在且需要备份，先生成 .bak 备份
    if backup_first && path.exists() {
        let mut bak = path.as_os_str().to_os_string();
        bak.push(".bak");
        let bak_path = PathBuf::from(bak);
        std::fs::copy(path, &bak_path)
            .map_err(|e| format!("创建原文件备份 (.bak) 失败，已中止覆盖: {e}"))?;
    }

    // 4. 通过同目录改名替换；不再使用可能部分覆盖目标文件的 copy() 降级路径。
    replace_file_safely(&tmp_path, path, false)?;
    drop(guard);
    Ok(())
}

pub fn save_delimited_csv_safe(sheet: &SheetData, path: &Path) -> Result<(), String> {
    let parent = path
        .parent()
        .filter(|p| !p.as_os_str().is_empty())
        .unwrap_or_else(|| Path::new("."));
    let ts = std::time::SystemTime::now()
        .duration_since(std::time::UNIX_EPOCH)
        .map(|d| d.as_nanos())
        .unwrap_or(0);
    let tmp_path = parent.join(format!(".wps_csv_tmp_{}_{}.csv", std::process::id(), ts));
    let guard = TempFileGuard(tmp_path.clone());

    {
        let mut file =
            File::create(&tmp_path).map_err(|e| format!("创建临时 CSV 文件失败: {e}"))?;
        file.write_all(b"\xEF\xBB\xBF")
            .map_err(|e| format!("写入 BOM 失败: {e}"))?;
        let mut wtr = csv::Writer::from_writer(file);
        for row in &sheet.rows {
            let fields: Vec<&str> = row.iter().map(|c| c.text.as_str()).collect();
            wtr.write_record(&fields)
                .map_err(|e| format!("写入 CSV 行失败: {e}"))?;
        }
        wtr.flush().map_err(|e| format!("刷新 CSV 失败: {e}"))?;
    }

    replace_file_safely(&tmp_path, path, false)?;
    drop(guard);
    Ok(())
}

#[cfg(test)]
mod tests {
    #[test]
    fn sheet_name_sanitizer_preserves_leading_and_trailing_spaces() {
        let mut used = HashSet::new();
        let name = sanitize_unique_sheet_name("工作表名称 ", 0, &mut used);
        assert_eq!(name, "工作表名称 ");
    }


    use super::*;
    static TEST_TEMP_COUNTER: AtomicU64 = AtomicU64::new(0);

    fn temp_test_path(name: &str) -> PathBuf {
        let ts = std::time::SystemTime::now()
            .duration_since(std::time::UNIX_EPOCH)
            .unwrap()
            .as_nanos();
        let sequence = TEST_TEMP_COUNTER.fetch_add(1, Ordering::Relaxed);
        std::env::temp_dir().join(format!(
            "wps_test_{}_{}_{}_{}",
            std::process::id(),
            ts,
            sequence,
            name
        ))
    }

    #[test]
    fn test_freeze_panes_roundtrip_rows_columns_and_both() {
        let path = temp_test_path("freeze_panes_roundtrip.xlsx");
        let cases = [
            ("冻结首行", 1usize, 0usize),
            ("冻结首列", 0usize, 1usize),
            ("同时冻结首行首列", 1usize, 1usize),
        ];
        let sheets: Vec<SheetData> = cases
            .iter()
            .map(|(name, rows, cols)| SheetData {
                name: (*name).to_string(),
                rows: vec![vec![CellValue::infer_from_text("测试".to_string())]],
                freeze_rows_hint: *rows,
                freeze_cols_hint: *cols,
                col_count: 1,
                ..Default::default()
            })
            .collect();
        let workbook = WorkbookData {
            file_name: "freeze_panes_roundtrip.xlsx".to_string(),
            source_format: SourceFormat::Xlsx,
            risk_info: WorkbookRiskInfo::default(),
            sheets,
        };
        let layouts: Vec<SheetLayoutState> = workbook
            .sheets
            .iter()
            .map(SheetLayoutState::from_sheet)
            .collect();

        save_workbook_xlsx_safe(&workbook, &layouts, &path, false).unwrap();
        let reopened = load_spreadsheet(&path).unwrap();
        assert_eq!(reopened.sheets.len(), cases.len());
        for (sheet, (name, expected_rows, expected_cols)) in reopened.sheets.iter().zip(cases) {
            assert_eq!(sheet.name, name);
            assert_eq!(sheet.freeze_rows_hint, expected_rows, "{}", name);
            assert_eq!(sheet.freeze_cols_hint, expected_cols, "{}", name);
        }
        let _ = std::fs::remove_file(&path);
    }

    #[test]
    fn test_1904_date_serial_is_normalized_for_xlsx_output() {
        let date = CellValue {
            text: "1905-03-24".to_string(),
            kind: CellKind::Date,
            style_idx: 0,
            date_serial: Some(normalize_date_serial(448.0, true)),
        };
        assert_eq!(date.date_serial, Some(1910.0));
        let wb = WorkbookData {
            file_name: "date1904.xlsx".to_string(),
            source_format: SourceFormat::Xlsx,
            risk_info: WorkbookRiskInfo::default(),
            sheets: vec![SheetData {
                rows: vec![vec![date]],
                col_count: 1,
                ..Default::default()
            }],
        };
        let out = temp_test_path("date1904_roundtrip.xlsx");
        let layouts = vec![SheetLayoutState::from_sheet(&wb.sheets[0])];
        save_workbook_xlsx_safe(&wb, &layouts, &out, false).unwrap();
        let reopened = load_spreadsheet(&out).unwrap();
        assert_eq!(reopened.sheets[0].rows[0][0].text, "1905-03-24");
        assert_eq!(reopened.sheets[0].rows[0][0].date_serial, Some(1910.0));
        let _ = std::fs::remove_file(&out);
    }

    #[test]
    fn test_auto_filter_range_parse_and_xlsx_roundtrip() {
        assert_eq!(
            parse_auto_filter_range("$B$3:$F$28"),
            Some(AutoFilterRange { r0: 2, c0: 1, r1: 27, c1: 5 })
        );
        assert_eq!(parse_auto_filter_range("F28:B3"), None);
        assert_eq!(parse_auto_filter_range("A0:B3"), None);

        let path = temp_test_path("autofilter_roundtrip.xlsx");
        let mut sheet = SheetData {
            name: "筛选".to_string(),
            rows: vec![vec![CellValue::infer_from_text("编号".to_string())]],
            col_count: 5,
            auto_filter_range: Some(AutoFilterRange {
                r0: 0, c0: 0, r1: 20, c1: 4,
            }),
            ..Default::default()
        };
        sheet.rows[0][0].text = "编号".to_string();
        let workbook = WorkbookData {
            file_name: "autofilter_roundtrip.xlsx".to_string(),
            source_format: SourceFormat::Xlsx,
            risk_info: WorkbookRiskInfo::default(),
            sheets: vec![sheet],
        };
        let layouts = vec![SheetLayoutState::from_sheet(&workbook.sheets[0])];
        save_workbook_xlsx_safe(&workbook, &layouts, &path, false).unwrap();

        let loaded = load_spreadsheet(&path).unwrap();
        assert_eq!(
            loaded.sheets[0].auto_filter_range,
            Some(AutoFilterRange { r0: 0, c0: 0, r1: 20, c1: 4 })
        );
        let _ = std::fs::remove_file(&path);
    }

    #[test]
    fn test_auto_filter_conditions_and_sort_state_roundtrip() {
        let path = temp_test_path("autofilter_conditions_roundtrip.xlsx");
        let raw_filter = r#"<autoFilter ref="A1:B3"><filterColumn colId="0"><filters blank="0"><filter val="A"/><filter val="B"/></filters></filterColumn><sortState ref="A2:B3"><sortCondition ref="A2:A3" descending="1"/></sortState></autoFilter>"#;
        let sheet = SheetData {
            name: "筛选条件".to_string(),
            rows: vec![
                vec![CellValue::infer_from_text("类别".to_string()), CellValue::infer_from_text("数值".to_string())],
                vec![CellValue::infer_from_text("A".to_string()), CellValue::infer_from_text("1".to_string())],
                vec![CellValue::infer_from_text("B".to_string()), CellValue::infer_from_text("2".to_string())],
            ],
            col_count: 2,
            auto_filter_range: Some(AutoFilterRange { r0: 0, c0: 0, r1: 2, c1: 1 }),
            auto_filter_xml: Some(raw_filter.to_string()),
            ..Default::default()
        };
        let workbook = WorkbookData {
            file_name: "autofilter_conditions_roundtrip.xlsx".to_string(),
            source_format: SourceFormat::Xlsx,
            risk_info: WorkbookRiskInfo::default(),
            sheets: vec![sheet],
        };
        let layouts = vec![SheetLayoutState::from_sheet(&workbook.sheets[0])];
        save_workbook_xlsx_safe(&workbook, &layouts, &path, false).unwrap();

        let file = File::open(&path).unwrap();
        let mut archive = ZipArchive::new(file).unwrap();
        let mut xml = String::new();
        archive.by_name("xl/worksheets/sheet1.xml").unwrap().read_to_string(&mut xml).unwrap();
        assert!(xml.contains("<filterColumn colId=\"0\">"));
        assert!(xml.contains("<filter val=\"A\""));
        assert!(xml.contains("<filter val=\"B\""));
        assert!(xml.contains("<sortState ref=\"A2:B3\">"));
        assert!(xml.contains("<sortCondition ref=\"A2:A3\" descending=\"1\""));

        let loaded = load_spreadsheet(&path).unwrap();
        assert_eq!(loaded.sheets[0].auto_filter_xml.as_deref(), Some(raw_filter));
        let _ = std::fs::remove_file(&path);
    }

    #[test]
    fn test_merged_cell_perimeter_styles_survive_xlsx_roundtrip() {
        let path = temp_test_path("merged_perimeter_styles.xlsx");
        let styles = vec![
            CellStyle::default(),
            CellStyle {
                bold: true,
                bg_color: Some([255, 242, 204]),
                border_top: BorderEdge {
                    style: BorderStyle::Thin,
                    color: Some([220, 0, 0]),
                },
                border_left: BorderEdge {
                    style: BorderStyle::Medium,
                    color: Some([0, 80, 220]),
                },
                ..Default::default()
            },
            CellStyle {
                border_top: BorderEdge {
                    style: BorderStyle::Double,
                    color: Some([0, 150, 0]),
                },
                ..Default::default()
            },
            CellStyle {
                border_bottom: BorderEdge {
                    style: BorderStyle::Dashed,
                    color: Some([160, 0, 160]),
                },
                ..Default::default()
            },
            CellStyle {
                border_bottom: BorderEdge {
                    style: BorderStyle::Thick,
                    color: Some([30, 30, 30]),
                },
                border_right: BorderEdge {
                    style: BorderStyle::Dotted,
                    color: Some([90, 90, 90]),
                },
                ..Default::default()
            },
        ];
        let mut sheet = SheetData {
            name: "合并边框".to_string(),
            rows: vec![
                vec![
                    CellValue {
                        text: "合并标题".to_string(),
                        kind: CellKind::Text,
                        style_idx: 1,
                        date_serial: None,
                    },
                    CellValue {
                        style_idx: 2,
                        ..Default::default()
                    },
                ],
                vec![
                    CellValue {
                        style_idx: 3,
                        ..Default::default()
                    },
                    CellValue {
                        style_idx: 4,
                        ..Default::default()
                    },
                ],
            ],
            merges: vec![MergeRange {
                r0: 0,
                c0: 0,
                r1: 1,
                c1: 1,
            }],
            styles,
            col_count: 2,
            ..Default::default()
        };
        sheet.rebuild_merge_map();
        let workbook = WorkbookData {
            file_name: "merged_perimeter_styles.xlsx".to_string(),
            source_format: SourceFormat::Xlsx,
            risk_info: WorkbookRiskInfo::default(),
            sheets: vec![sheet],
        };
        let layouts = vec![SheetLayoutState::from_sheet(&workbook.sheets[0])];

        save_workbook_xlsx_safe(&workbook, &layouts, &path, false).unwrap();
        let loaded = load_spreadsheet(&path).unwrap();
        let sheet = &loaded.sheets[0];

        let top_left = sheet.style_of(sheet.rows[0][0].style_idx);
        assert!(top_left.bold);
        assert_eq!(top_left.bg_color, Some([255, 242, 204]));
        assert_eq!(top_left.border_top.style, BorderStyle::Thin);
        assert_eq!(top_left.border_left.style, BorderStyle::Medium);

        let top_right = sheet.style_of(sheet.rows[0][1].style_idx);
        assert_eq!(top_right.border_top.style, BorderStyle::Double);
        let bottom_left = sheet.style_of(sheet.rows[1][0].style_idx);
        assert_eq!(bottom_left.border_bottom.style, BorderStyle::Dashed);
        let bottom_right = sheet.style_of(sheet.rows[1][1].style_idx);
        assert_eq!(bottom_right.border_bottom.style, BorderStyle::Thick);
        assert_eq!(bottom_right.border_right.style, BorderStyle::Dotted);

        let _ = std::fs::remove_file(&path);
    }

    #[test]
    fn test_merged_numeric_anchor_preserves_value_type_on_save() {
        let mut sheet = SheetData::default();
        sheet.name = "审批表".to_string();
        sheet.col_count = 2;
        sheet.rows.resize_with(7, Vec::new);
        sheet.rows[6] = vec![
            CellValue {
                text: "42".to_string(),
                kind: CellKind::Number,
                style_idx: 0,
                date_serial: None,
            },
            CellValue::default(),
        ];
        sheet.merges.push(MergeRange {
            r0: 6,
            c0: 0,
            r1: 6,
            c1: 1,
        });
        sheet.rebuild_merge_map();

        let workbook = WorkbookData {
            file_name: "merged_numeric.xlsx".to_string(),
            source_format: SourceFormat::Xlsx,
            risk_info: WorkbookRiskInfo::default(),
            sheets: vec![sheet],
        };
        let path = temp_test_path("merged_numeric_anchor.xlsx");
        let layouts = vec![SheetLayoutState::from_sheet(&workbook.sheets[0])];

        save_workbook_xlsx_safe(&workbook, &layouts, &path, false).unwrap();

        let reopened = load_spreadsheet(&path).unwrap();
        let anchor = &reopened.sheets[0].rows[6][0];
        assert_eq!(anchor.kind, CellKind::Number);
        assert_eq!(anchor.text, "42");
        let _ = std::fs::remove_file(&path);
    }

    #[test]
    fn test_non_a1_used_range_keeps_absolute_coordinates() {
        let path = temp_test_path("offset_range.xlsx");
        let mut wb = Workbook::new();
        let ws = wb.add_worksheet();
        ws.write_string(1, 1, "B2-value").unwrap();
        ws.write_formula(3, 3, Formula::new("=B2")).unwrap();
        wb.save(&path).unwrap();

        let loaded = load_spreadsheet(&path).unwrap();
        let sheet = &loaded.sheets[0];
        assert_eq!(sheet.rows.get(1).and_then(|row| row.get(1)).map(|c| c.text.as_str()), Some("B2-value"));
        assert_eq!(sheet.formulas.get(&(3, 3)).map(String::as_str), Some("=B2"));
        assert_eq!(sheet.col_count, 4);
        let _ = std::fs::remove_file(&path);
    }

    #[test]
    fn test_incomplete_ooxml_scan_forces_safe_save_as() {
        let mut risk = WorkbookRiskInfo::default();
        risk.metadata_scan_incomplete = true;
        assert!(risk.requires_safe_save_as(SourceFormat::Xlsx));
        assert!(risk.loss_warnings(SourceFormat::Xlsx).iter().any(|w| w.contains("扫描不完整")));
    }

    #[test]
    fn test_unsupported_ooxml_parts_force_safe_save_as() {
        let mut risk = WorkbookRiskInfo::default();
        risk.has_unsupported_parts = true;
        assert!(risk.requires_safe_save_as(SourceFormat::Xlsx));
        assert!(risk.loss_warnings(SourceFormat::Xlsx).iter().any(|w| w.contains("无法完整保留")));
    }

    #[test]
    fn test_float_precision_and_csv_leading_zero_identifiers() {
        let value = convert_cell(&Data::Float(0.123456789012345), false);
        assert_eq!(value.text, "0.123456789012345");

        let csv_path = temp_test_path("leading_zero.csv");
        std::fs::write(&csv_path, "code,amount\n00123,12.5\n-0042,8\n").unwrap();
        let wb = load_spreadsheet(&csv_path).unwrap();
        assert_eq!(wb.sheets[0].rows[1][0].text, "00123");
        assert_eq!(wb.sheets[0].rows[1][0].kind, CellKind::Text);
        assert_eq!(wb.sheets[0].rows[2][0].text, "-0042");
        assert_eq!(wb.sheets[0].rows[2][0].kind, CellKind::Text);
        assert_eq!(wb.sheets[0].rows[1][1].kind, CellKind::Number);
        let _ = std::fs::remove_file(&csv_path);
    }

    #[test]
    fn test_tsv_and_gb18030_csv_loading() {
        // 1. TSV 制表符加载
        let tsv_path = temp_test_path("sample.tsv");
        std::fs::write(&tsv_path, "姓名\t部门\t分数\n张三\t研发\t98.5\n").unwrap();
        let wb = load_spreadsheet(&tsv_path).unwrap();
        assert_eq!(wb.source_format, SourceFormat::Tsv);
        assert_eq!(wb.sheets[0].rows[1][0].text, "张三");
        assert_eq!(wb.sheets[0].rows[1][2].kind, CellKind::Number);
        let _ = std::fs::remove_file(&tsv_path);

        // 2. GB18030 中文 CSV 无乱码加载
        let gbk_path = temp_test_path("gbk.csv");
        let (encoded, _, _) = GB18030.encode("科目,金额\n差旅费,1234.5\n");
        std::fs::write(&gbk_path, encoded.as_ref()).unwrap();
        let wb2 = load_spreadsheet(&gbk_path).unwrap();
        assert_eq!(wb2.source_format, SourceFormat::Csv);
        assert_eq!(wb2.sheets[0].rows[0][0].text, "科目");
        assert_eq!(wb2.sheets[0].rows[1][0].text, "差旅费");
        let _ = std::fs::remove_file(&gbk_path);
    }

    #[test]
    fn test_roundtrip_safe_save_preserves_data_styles_merges_dates_and_hidden_sheet() {
        let out_path = temp_test_path("roundtrip.xlsx");
        let mut style_pct = CellStyle::default();
        style_pct.bold = true;
        style_pct.bg_color = Some([220, 240, 230]);
        style_pct.font_color = Some([20, 90, 40]);
        style_pct.num_fmt = Some("0.00%".to_string());
        style_pct.border_bottom = BorderEdge {
            style: BorderStyle::Thin,
            color: Some([0, 0, 0]),
        };

        let mut sheet1 = SheetData {
            name: "销售汇总/2026:Q1".to_string(),
            hidden: false,
            rows: vec![
                vec![
                    CellValue {
                        text: "项目".to_string(),
                        kind: CellKind::Text,
                        style_idx: 1,
                        date_serial: None,
                    },
                    CellValue::default(),
                ],
                vec![
                    CellValue {
                        text: "增长率".to_string(),
                        kind: CellKind::Text,
                        style_idx: 0,
                        date_serial: None,
                    },
                    CellValue {
                        text: "0.256".to_string(),
                        kind: CellKind::Number,
                        style_idx: 1,
                        date_serial: None,
                    },
                ],
                vec![
                    CellValue {
                        text: "2026-12-13".to_string(),
                        kind: CellKind::Date,
                        style_idx: 0,
                        date_serial: Some(46369.0),
                    },
                    CellValue {
                        text: "0.256".to_string(),
                        kind: CellKind::Number,
                        style_idx: 0,
                        date_serial: None,
                    },
                ],
            ],
            formulas: HashMap::from([((2, 1), "=B2".to_string())]),
            merges: vec![MergeRange {
                r0: 0,
                c0: 0,
                r1: 0,
                c1: 1,
            }],
            auto_filter_range: None,
            auto_filter_xml: None,
            merge_map: HashMap::new(),
            styles: vec![CellStyle::default(), style_pct],
            col_widths_hint: HashMap::new(),
            row_heights_hint: HashMap::new(),
            hidden_rows_hint: HashSet::new(),
            hidden_cols_hint: HashSet::new(),
            freeze_rows_hint: 0,
            freeze_cols_hint: 0,
            col_count: 2,
        };
        sheet1.hidden_rows_hint.insert(1);
        sheet1.hidden_cols_hint.insert(1);
        sheet1.rebuild_merge_map();

        let sheet2 = SheetData {
            name: "销售汇总/2026:Q1".to_string(), // 故意同名测试防重名崩溃
            hidden: true,
            rows: vec![vec![CellValue::infer_from_text("隐藏表数据".to_string())]],
            col_count: 1,
            ..Default::default()
        };

        let wb = WorkbookData {
            file_name: "roundtrip.xlsx".to_string(),
            source_format: SourceFormat::Xlsx,
            risk_info: WorkbookRiskInfo::default(),
            sheets: vec![sheet1, sheet2],
        };
        let layouts = vec![
            SheetLayoutState::from_sheet(&wb.sheets[0]),
            SheetLayoutState::from_sheet(&wb.sheets[1]),
        ];

        save_workbook_xlsx_safe(&wb, &layouts, &out_path, false).unwrap();
        let reloaded = load_spreadsheet(&out_path).unwrap();

        assert_eq!(reloaded.source_format, SourceFormat::Xlsx);
        assert_eq!(reloaded.sheets.len(), 2);
        assert_eq!(reloaded.sheets[0].name, "销售汇总2026Q1");
        assert_eq!(reloaded.sheets[1].name, "销售汇总2026Q1_2");
        assert!(!reloaded.sheets[0].hidden);
        assert!(reloaded.sheets[1].hidden);
        assert_eq!(reloaded.risk_info.hidden_sheets_count, 1);
        // 隐藏行列必须在 XLSX 导入、导出往返后仍然保留。
        assert!(reloaded.sheets[0].hidden_rows_hint.contains(&1));
        assert!(reloaded.sheets[0].hidden_cols_hint.contains(&1));

        // 验证合并单元格与公式及缓存保留
        assert_eq!(reloaded.sheets[0].merges.len(), 1);
        assert_eq!(
            reloaded.sheets[0].formulas.get(&(2, 1)).map(String::as_str),
            Some("=B2")
        );
        // 验证日期写回后重新读取依然识别为 Date 且保留序列号
        assert_eq!(reloaded.sheets[0].rows[2][0].kind, CellKind::Date);
        assert!(reloaded.sheets[0].rows[2][0].date_serial.is_some());
        // 验证样式 numFmt 0.00% 写回与重读
        let st_idx = reloaded.sheets[0].rows[1][1].style_idx;
        let st = reloaded.sheets[0].style_of(st_idx);
        assert!(st.bold);
        assert_eq!(st.num_fmt.as_deref(), Some("0.00%"));
        assert_eq!(st.bg_color, Some([220, 240, 230]));

        let _ = std::fs::remove_file(&out_path);
    }

    #[test]
    fn test_spoofed_et_extension_and_risk_detection() {
        // 先生成合法 xlsx，然后伪装后缀为 .et 并写入 vbaProject.bin / charts，检测是否识别为 Xlsm 与风险
        let base_path = temp_test_path("base.xlsx");
        let et_path = temp_test_path("spoofed.et");

        let mut wb = Workbook::new();
        let ws = wb.add_worksheet();
        ws.write_string(0, 0, "WPS兼容测试").unwrap();
        wb.save(&base_path).unwrap();

        // 复制 ZIP 条目并注入 xl/vbaProject.bin 和 xl/charts/chart1.xml
        {
            let src = File::open(&base_path).unwrap();
            let mut zin = ZipArchive::new(src).unwrap();
            let dst = File::create(&et_path).unwrap();
            let mut zout = ZipWriter::new(dst);
            for i in 0..zin.len() {
                let mut entry = zin.by_index(i).unwrap();
                let name = entry.name().unwrap().to_string();
                let mut data = Vec::new();
                entry.read_to_end(&mut data).unwrap();
                zout.start_file(name, SimpleFileOptions::default()).unwrap();
                zout.write_all(&data).unwrap();
            }
            zout.start_file("xl/vbaProject.bin", SimpleFileOptions::default())
                .unwrap();
            zout.write_all(b"dummy-vba").unwrap();
            zout.start_file("xl/charts/chart1.xml", SimpleFileOptions::default())
                .unwrap();
            zout.write_all(b"<chartSpace/>").unwrap();
            zout.finish().unwrap();
        }

        let loaded = load_spreadsheet(&et_path).unwrap();
        assert_eq!(loaded.source_format, SourceFormat::Xlsm);
        assert!(loaded.risk_info.has_macros);
        assert!(loaded.risk_info.has_charts);
        assert!(loaded.risk_info.requires_safe_save_as(loaded.source_format));
        assert_eq!(loaded.sheets[0].rows[0][0].text, "WPS兼容测试");

        let _ = std::fs::remove_file(&base_path);
        let _ = std::fs::remove_file(&et_path);
    }

    #[test]
    fn test_corrupted_file_and_backup_protection() {
        let bad_path = temp_test_path("corrupted.xlsx");
        std::fs::write(&bad_path, b"PK\x03\x04broken_zip_payload_12345").unwrap();
        let err = load_spreadsheet(&bad_path).err().unwrap();
        assert!(!err.is_empty());
        let _ = std::fs::remove_file(&bad_path);

        // 验证备份保存生成 .bak 且原内容在 .bak 中完好
        let target = temp_test_path("backup_target.xlsx");
        let bak_path = PathBuf::from(format!("{}.bak", target.to_string_lossy()));

        let wb1 = WorkbookData {
            file_name: "backup_target.xlsx".to_string(),
            source_format: SourceFormat::Xlsx,
            risk_info: WorkbookRiskInfo::default(),
            sheets: vec![SheetData {
                name: "S1".to_string(),
                rows: vec![vec![CellValue::infer_from_text("旧版本".to_string())]],
                col_count: 1,
                ..Default::default()
            }],
        };
        let layouts1 = vec![SheetLayoutState::from_sheet(&wb1.sheets[0])];
        save_workbook_xlsx_safe(&wb1, &layouts1, &target, false).unwrap();

        let mut wb2 = wb1.clone();
        wb2.sheets[0].rows[0][0] = CellValue::infer_from_text("新版本".to_string());
        save_workbook_xlsx_safe(&wb2, &layouts1, &target, true).unwrap();

        assert!(bak_path.exists());
        let check_bak = load_spreadsheet(&bak_path).unwrap();
        let check_new = load_spreadsheet(&target).unwrap();
        assert_eq!(check_bak.sheets[0].rows[0][0].text, "旧版本");
        assert_eq!(check_new.sheets[0].rows[0][0].text, "新版本");

        let _ = std::fs::remove_file(&target);
        let _ = std::fs::remove_file(&bak_path);
    }
    #[test]
    fn defined_names_global_and_local_roundtrip() {
        let source = temp_test_path("defined_names_source.xlsx");
        let target = temp_test_path("defined_names_roundtrip.xlsx");
        let mut source_wb = Workbook::new();
        source_wb.add_worksheet().set_name("Data").unwrap();
        source_wb.define_name("TaxRate", "=0.05").unwrap();
        source_wb
            .define_name("Data!Sales", "=Data!$A$1:$A$2")
            .unwrap();
        source_wb.define_name("Label", "=\"A&B\"").unwrap();
        source_wb.save(&source).unwrap();

        let loaded = load_spreadsheet(&source).unwrap();
        assert_eq!(loaded.risk_info.defined_names_count, 3);
        assert_eq!(loaded.risk_info.defined_names.len(), 3);
        assert!(loaded.risk_info.defined_names.iter().any(|name| {
            name.name == "TaxRate" && name.local_sheet_id.is_none() && name.formula == "0.05"
        }));
        assert!(loaded.risk_info.defined_names.iter().any(|name| {
            name.name == "Sales" && name.local_sheet_id == Some(0)
        }));
        assert!(loaded.risk_info.defined_names.iter().any(|name| {
            name.name == "Label" && name.formula == "\"A&B\""
        }));

        let layouts = vec![SheetLayoutState::from_sheet(&loaded.sheets[0])];
        save_workbook_xlsx_safe(&loaded, &layouts, &target, false).unwrap();

        let mut archive = ZipArchive::new(File::open(&target).unwrap()).unwrap();
        let meta = parse_workbook_xml_meta(&mut archive);
        assert_eq!(meta.defined_names_count, 3);
        assert!(meta.defined_names.iter().any(|name| {
            name.name == "TaxRate" && name.local_sheet_id.is_none() && name.formula == "0.05"
        }));
        assert!(meta.defined_names.iter().any(|name| {
            name.name == "Sales" && name.local_sheet_id == Some(0)
        }));
        assert!(meta.defined_names.iter().any(|name| {
            name.name == "Label" && name.formula == "\"A&B\""
        }));

        let _ = std::fs::remove_file(&source);
        let _ = std::fs::remove_file(&target);
    }

}


#[cfg(test)]
mod biff8_style_tests {
    use super::*;

    fn append_record(stream: &mut Vec<u8>, record_id: u16, payload: &[u8]) -> usize {
        let start = stream.len();
        stream.extend_from_slice(&record_id.to_le_bytes());
        stream.extend_from_slice(&(payload.len() as u16).to_le_bytes());
        stream.extend_from_slice(payload);
        start
    }

    fn synthetic_biff8_stream() -> Vec<u8> {
        let mut stream = Vec::new();
        append_record(&mut stream, 0x0809, &[0; 16]);

        let mut font = vec![0; 16];
        font[0..2].copy_from_slice(&220u16.to_le_bytes());
        font[2..4].copy_from_slice(&2u16.to_le_bytes()); // italic
        font[4..6].copy_from_slice(&2u16.to_le_bytes()); // red font
        font[6..8].copy_from_slice(&700u16.to_le_bytes()); // bold
        font[14] = 0; // empty font name
        font[15] = 1; // compressed Unicode string
        append_record(&mut stream, 0x0031, &font);

        let mut xf = vec![0; 20];
        xf[0..2].copy_from_slice(&0u16.to_le_bytes()); // font index
        xf[2..4].copy_from_slice(&14u16.to_le_bytes()); // date format
        xf[6] = 0x1A; // centered, wrapped, vertically centered
        let border1 = 1u32 | (1 << 8) | (1 << 12) | (3 << 16);
        xf[10..14].copy_from_slice(&border1.to_le_bytes());
        let border2 = 3u32 | (3 << 7) | (1 << 26); // top/bottom red, solid fill
        xf[14..18].copy_from_slice(&border2.to_le_bytes());
        xf[18..20].copy_from_slice(&5u16.to_le_bytes()); // yellow fill
        append_record(&mut stream, 0x00E0, &xf);

        let mut boundsheet = vec![0; 8];
        boundsheet[6] = 1; // one character
        boundsheet[7] = 1; // UTF-16LE
        boundsheet.extend_from_slice(&(b'S' as u16).to_le_bytes());
        let boundsheet_start = append_record(&mut stream, 0x0085, &boundsheet);
        append_record(&mut stream, 0x000A, &[]);

        let sheet_offset = stream.len() as u32;
        stream[boundsheet_start + 4..boundsheet_start + 8]
            .copy_from_slice(&sheet_offset.to_le_bytes());

        append_record(&mut stream, 0x0809, &[0; 16]);
        let mut number = vec![0; 14];
        number[0..2].copy_from_slice(&0u16.to_le_bytes());
        number[2..4].copy_from_slice(&0u16.to_le_bytes());
        number[4..6].copy_from_slice(&0u16.to_le_bytes());
        append_record(&mut stream, 0x0203, &number);

        // MULRK: row 0, first column 1, one (XF, RK) pair, last column 1.
        let mut mulrk = Vec::new();
        mulrk.extend_from_slice(&0u16.to_le_bytes());
        mulrk.extend_from_slice(&1u16.to_le_bytes());
        mulrk.extend_from_slice(&0u16.to_le_bytes());
        mulrk.extend_from_slice(&0u32.to_le_bytes());
        mulrk.extend_from_slice(&1u16.to_le_bytes());
        append_record(&mut stream, 0x00BD, &mulrk);
        append_record(&mut stream, 0x000A, &[]);
        stream
    }

    #[test]
    fn parses_biff8_font_fill_border_alignment_and_cell_xfs() {
        let stream = synthetic_biff8_stream();
        let parsed = parse_biff8_style_data(&stream).expect("synthetic BIFF8 style stream");
        assert_eq!(parsed.cells_by_sheet["S"].get(&(0, 0)), Some(&0));
        assert_eq!(parsed.cells_by_sheet["S"].get(&(0, 1)), Some(&0));

        let style_idx = parsed.xf_to_style_idx[0] as usize;
        let style = &parsed.styles[style_idx];
        assert!(style.bold);
        assert!(style.italic);
        assert_eq!(style.font_size, Some(11.0));
        assert_eq!(style.font_color, Some([255, 0, 0]));
        assert_eq!(style.bg_color, Some([255, 255, 0]));
        assert_eq!(style.h_align, HAlign::Center);
        assert_eq!(style.v_align, VAlign::Center);
        assert!(style.wrap_text);
        assert_eq!(style.num_fmt.as_deref(), Some("m/d/yy"));
        assert_eq!(style.border_left.style, BorderStyle::Thin);
        assert_eq!(style.border_top.style, BorderStyle::Thin);
        assert_eq!(style.border_bottom.style, BorderStyle::Thin);
    }

    #[test]
    fn decodes_biff8_compressed_unicode_as_latin1_codepoints() {
        assert_eq!(decode_biff8_chars(&[0xE9], 1, 0).as_deref(), Some("é"));
    }

    #[test]
    fn rejects_truncated_or_encrypted_biff_streams_without_panicking() {
        assert!(parse_biff8_style_data(&[0x09, 0x08, 0xFF]).is_none());
        let mut encrypted = Vec::new();
        append_record(&mut encrypted, 0x002F, &[0; 4]);
        assert!(parse_biff8_style_data(&encrypted).is_none());
    }
    #[test]
    fn reads_workbook_stream_from_ole2_compound_file() {
        let path = std::env::temp_dir().join(format!(
            "wps_sheet_viewer_biff_style_{}.et",
            std::process::id()
        ));
        let _ = std::fs::remove_file(&path);
        let stream_data = synthetic_biff8_stream();
        {
            let mut compound = cfb::create(&path).unwrap();
            let mut stream = compound.create_stream("/Workbook").unwrap();
            stream.write_all(&stream_data).unwrap();
        }
        let parsed = load_ole2_biff_style_data(&path).expect("BIFF style stream");
        assert_eq!(parsed.cells_by_sheet["S"].get(&(0, 0)), Some(&0));
        assert!(parsed.styles.len() > 1);
        let _ = std::fs::remove_file(&path);
    }

}
) {
                j += 1;
            }
            let row_start = j;
            while j < bytes.len() && bytes[j].is_ascii_digit() {
                j += 1;
            }
            if (1..=3).contains(&col_len) && j > row_start {
                // XTI 指向不存在的工作表时，Calamine 会输出 #REF!A1；Excel 只接受 #REF!。
                unresolved = true;
                i = j;
            }
            continue;
        }
        out.push(bytes[i]);
        i += 1;
    }
    normalized = String::from_utf8(out).unwrap_or_else(|_| formula.to_string());
    (normalized, unresolved)
}

fn extract_from_reader<R, RS>(
    wb: &mut R,
    file_name: String,
    source_format: SourceFormat,
    date1904: bool,
    merges_by_sheet: &HashMap<String, Vec<MergeRange>>,
) -> Result<WorkbookData, String>
where
    R: Reader<RS>,
    RS: Read + std::io::Seek,
    R::Error: std::fmt::Display,
{
    let sheet_names = wb.sheet_names().to_vec();
    let sheet_visibility: HashMap<String, SheetVisible> = wb
        .sheets_metadata()
        .iter()
        .map(|meta| (meta.name.clone(), meta.visible))
        .collect();
    let defined_names: Vec<DefinedName> = wb
        .defined_names()
        .iter()
        .map(|(name, formula)| DefinedName {
            name: name.clone(),
            formula: formula.clone(),
            ..DefinedName::default()
        })
        .collect();
    let defined_names_count = defined_names.len();
    let mut unresolved_biff_formula_count = 0usize;
    let mut sheets = Vec::with_capacity(sheet_names.len());

    for name in sheet_names {
        let range = wb
            .worksheet_range(&name)
            .map_err(|e| format!("读取工作表 [{name}] 失败: {e}"))?;

        // Calamine 的 Range 可能从 B2、C5 等非 A1 位置开始。
        // 内部模型使用工作表绝对坐标，因此必须补齐起始空行和空列。
        let (start_r, start_c) = range.start().unwrap_or((0, 0));
        let (height, width) = range.get_size();
        let start_r = start_r as usize;
        let start_c = start_c as usize;
        let mut rows: Vec<Vec<CellValue>> = Vec::with_capacity(start_r + height);
        rows.resize_with(start_r, Vec::new);
        for source_row in range.rows() {
            let mut row = Vec::with_capacity(start_c + source_row.len());
            row.resize_with(start_c, CellValue::default);
            row.extend(source_row.iter().map(|cell| convert_cell(cell, date1904)));
            while row.last().is_some_and(CellValue::is_trivially_empty) {
                row.pop();
            }
            rows.push(row);
        }
        while rows.last().is_some_and(|r| r.is_empty()) {
            rows.pop();
        }
        let mut col_count = start_c + width;

        let mut formulas = HashMap::new();
        if let Ok(f_range) = wb.worksheet_formula(&name) {
            let (start_r, start_c) = f_range.start().unwrap_or((0, 0));
            for (r_idx, f_row) in f_range.rows().enumerate() {
                for (c_idx, f_str) in f_row.iter().enumerate() {
                    if !f_str.is_empty() {
                        let raw_formula = format!("={f_str}");
                        let (formula, unresolved) = if matches!(
                            source_format,
                            SourceFormat::EtOle2 | SourceFormat::Xls
                        ) {
                            normalize_biff_formula(&raw_formula)
                        } else {
                            (raw_formula, false)
                        };
                        if unresolved {
                            unresolved_biff_formula_count += 1;
                        }
                        formulas.insert(
                            (start_r as usize + r_idx, start_c as usize + c_idx),
                            formula,
                        );
                    }
                }
            }
        }

        let merges = merges_by_sheet.get(&name).cloned().unwrap_or_default();
        for m in &merges {
            col_count = col_count.max(m.c1 + 1);
        }

        let visibility = sheet_visibility
            .get(&name)
            .copied()
            .unwrap_or(SheetVisible::Visible);
        let mut sheet = SheetData {
            name,
            hidden: matches!(visibility, SheetVisible::Hidden | SheetVisible::VeryHidden),
            rows,
            formulas,
            merges,
            auto_filter_range: None,
            auto_filter_xml: None,
            merge_map: HashMap::new(),
            styles: vec![CellStyle::default()],
            col_widths_hint: HashMap::new(),
            row_heights_hint: HashMap::new(),
            hidden_rows_hint: HashSet::new(),
            hidden_cols_hint: HashSet::new(),
            freeze_rows_hint: 0,
            freeze_cols_hint: 0,
            col_count,
        };
        sheet.rebuild_merge_map();
        sheets.push(sheet);
    }

    let mut risk_info = WorkbookRiskInfo::default();
    risk_info.defined_names_count = defined_names_count;
    risk_info.defined_names = defined_names;
    risk_info.hidden_sheets_count = sheets.iter().filter(|sheet| sheet.hidden).count();
    if sheets.iter().any(|sheet| {
        sheet_visibility.get(&sheet.name) == Some(&SheetVisible::VeryHidden)
    }) {
        risk_info.has_unsupported_parts = true;
        risk_info.notes.push(
            "检测到 VeryHidden 工作表；当前界面仅能保留为普通隐藏状态，无法保证写回后仍为 VeryHidden。".to_string(),
        );
    }
    if defined_names_count > 0 && risk_info.defined_names.len() == defined_names_count {
        risk_info.notes.push(format!(
            "已读取 {defined_names_count} 个命名定义；工作表级作用域将在 BIFF 元数据补齐后写回。"
        ));
    }
    if unresolved_biff_formula_count > 0 {
        risk_info.has_external_links = true;
        risk_info.has_unsupported_parts = true;
        risk_info.notes.push(format!(
            "有 {unresolved_biff_formula_count} 个公式引用了已删除的外部工作表或外部名称，已规范为 #REF! 错误值，避免生成 Excel 无法解析的公式记录。"
        ));
    }

    Ok(WorkbookData {
        file_name,
        source_format,
        risk_info,
        sheets,
    })
}

fn decode_text_bytes(bytes: &[u8]) -> (String, &'static str) {
    if bytes.starts_with(&[0xEF, 0xBB, 0xBF]) {
        let s = String::from_utf8_lossy(&bytes[3..]).into_owned();
        return (s, "UTF-8 BOM");
    }
    if bytes.starts_with(&[0xFF, 0xFE]) {
        let (cow, _, _) = UTF_16LE.decode(&bytes[2..]);
        return (cow.into_owned(), "UTF-16LE");
    }
    if bytes.starts_with(&[0xFE, 0xFF]) {
        let (cow, _, _) = UTF_16BE.decode(&bytes[2..]);
        return (cow.into_owned(), "UTF-16BE");
    }
    if let Ok(utf8) = std::str::from_utf8(bytes) {
        return (utf8.to_string(), "UTF-8");
    }
    let (cow, _, _) = GB18030.decode(bytes);
    (cow.into_owned(), "GB18030")
}

fn infer_delimited_field(value: &str) -> CellValue {
    let trimmed = value.trim();
    let unsigned = trimmed.trim_start_matches(|c| c == '-' || c == '+');
    // CSV 中的 00123、-00123 常是编号/编码，按文本保留前导零。
    if unsigned.len() > 1
        && unsigned.starts_with('0')
        && unsigned.bytes().all(|b| b.is_ascii_digit())
    {
        return CellValue {
            text: value.to_string(),
            kind: CellKind::Text,
            style_idx: 0,
            date_serial: None,
        };
    }
    CellValue::infer_from_text(value.to_string())
}

fn load_delimited_text(path: &Path, file_name: String) -> Result<WorkbookData, String> {
    let meta = std::fs::metadata(path).map_err(|e| format!("读取文件信息失败: {e}"))?;
    if meta.len() > MAX_TEXT_SHEET_BYTES {
        return Err("文本表格超过 256MB 上限，暂不支持一次性全量载入".to_string());
    }
    let bytes = std::fs::read(path).map_err(|e| format!("读取文件失败: {e}"))?;
    let (decoded, enc_name) = decode_text_bytes(&bytes);

    let is_tsv_ext = path
        .extension()
        .and_then(|e| e.to_str())
        .is_some_and(|e| e.eq_ignore_ascii_case("tsv"));

    let first_line = decoded.lines().next().unwrap_or("");
    let delimiter = if is_tsv_ext || (!first_line.contains(',') && first_line.contains('\t')) {
        b'\t'
    } else {
        b','
    };
    let source_format = if delimiter == b'\t' {
        SourceFormat::Tsv
    } else {
        SourceFormat::Csv
    };

    let mut rdr = csv::ReaderBuilder::new()
        .has_headers(false)
        .flexible(true)
        .delimiter(delimiter)
        .from_reader(decoded.as_bytes());

    let mut rows = Vec::new();
    let mut col_count = 0;
    for result in rdr.records() {
        let record = result.map_err(|e| format!("文本表格行解析错误: {e}"))?;
        let row: Vec<CellValue> = record
            .iter()
            .map(|s| infer_delimited_field(s))
            .collect();
        col_count = col_count.max(row.len());
        rows.push(row);
    }

    let mut risk_info = WorkbookRiskInfo::default();
    risk_info.notes.push(format!(
        "已按 {enc_name} 编码载入（分隔符: {}）",
        if delimiter == b'\t' { "Tab" } else { "逗号" }
    ));

    Ok(WorkbookData {
        file_name,
        source_format,
        risk_info,
        sheets: vec![SheetData {
            name: if delimiter == b'\t' {
                "TSV 数据"
            } else {
                "CSV 数据"
            }
            .to_string(),
            rows,
            col_count,
            ..Default::default()
        }],
    })
}

pub fn load_spreadsheet(path: &Path) -> Result<WorkbookData, String> {
    let file_name = path
        .file_name()
        .map(|s| s.to_string_lossy().to_string())
        .unwrap_or_else(|| "未命名".to_string());

    let container = sniff_container(path).map_err(|e| format!("打开文件失败: {e}"))?;

    match container {
        ContainerKind::Zip => {
            let fmt = inspect_zip_format(path)?;
            match fmt {
                SourceFormat::Ods => {
                    let mut wb: Ods<_> =
                        open_workbook(path).map_err(|e| format!("ODS 解析失败: {e}"))?;
                    let mut out = extract_from_reader(&mut wb, file_name, fmt, false, &HashMap::new())?;
                    out.risk_info
                        .notes
                        .push("ODS 样式与公式仅支持基础读取，保存时需另存为 .xlsx".to_string());
                    Ok(out)
                }
                SourceFormat::Xlsb => {
                    let mut wb: Xlsb<_> =
                        open_workbook(path).map_err(|e| format!("XLSB 解析失败: {e}"))?;
                    let date1904 = wb.has_1904_epoch();
                    let mut out = extract_from_reader(&mut wb, file_name, fmt, date1904, &HashMap::new())?;
                    out.risk_info.notes.push(
                        "XLSB 为二进制工作簿，暂不支持直接写回 XLSB，可另存为 .xlsx".to_string(),
                    );
                    Ok(out)
                }
                SourceFormat::Xlsx | SourceFormat::Xlsm | SourceFormat::EtOoxml => {
                    // 注意：即使文件后缀是 .et/.ett，只要内部是 OOXML，calamine::Xlsx 也能打开
                    let mut wb: Xlsx<_> = open_workbook(path)
                        .map_err(|e| format!("无法按 OOXML 解析工作簿（可能已加密或损坏）: {e}"))?;
                    let names = wb.sheet_names().to_vec();
                    let mut merges_map = HashMap::new();
                    for name in &names {
                        if let Ok(dims) = wb.merge_cells_by_sheet_name(name) {
                            merges_map.insert(name.clone(), convert_dims(dims));
                        }
                    }
                    let date1904 = wb.has_1904_epoch();
                    let mut workbook = extract_from_reader(&mut wb, file_name, fmt, date1904, &merges_map)?;
                    enrich_ooxml_styles_and_risks(path, &mut workbook);
                    Ok(workbook)
                }
                _ => Err("不支持的 ZIP 容器表格格式".to_string()),
            }
        }
        ContainerKind::Ole2 => {
            let fmt = if path
                .extension()
                .and_then(|e| e.to_str())
                .is_some_and(|e| e.eq_ignore_ascii_case("et") || e.eq_ignore_ascii_case("ett"))
            {
                SourceFormat::EtOle2
            } else {
                SourceFormat::Xls
            };
            let mut wb: Xls<_> = open_workbook(path).map_err(|e| {
                format!("无法按 OLE2/BIFF8 解析（可能已加密或为早期 WPS 私有二进制流）: {e}")
            })?;
            let names = wb.sheet_names().to_vec();
            let mut merges_map = HashMap::new();
            for name in &names {
                if let Ok(dims) = wb.merge_cells_by_sheet_name(name) {
                    merges_map.insert(name.clone(), convert_dims(dims));
                }
            }
            let date1904 = wb.has_1904_epoch();
            let mut workbook = extract_from_reader(&mut wb, file_name, fmt, date1904, &merges_map)?;
            let styles_applied = apply_ole2_biff_styles(path, &mut workbook);
            workbook.risk_info.has_unsupported_parts = true;
            if styles_applied {
                workbook.risk_info.notes.push(
                    "已从 OLE2/BIFF 工作簿流解析并恢复单元格字体、颜色、填充、边框、对齐及常见数字格式；复杂图案填充以主色近似，其他 BIFF 专有对象仍可能无法无损保留。"
                        .to_string(),
                );
            } else {
                workbook.risk_info.notes.push(
                    "已读取 OLE2/BIFF 单元格数据与合并区域，但未能识别兼容的 BIFF8 样式流；原字体、填充、边框和数字格式可能无法保留。"
                        .to_string(),
                );
            }
            Ok(workbook)
        }
        ContainerKind::Text => load_delimited_text(path, file_name),
        ContainerKind::Unknown => Err("不支持或已加密的文件格式（无法识别文件头）".to_string()),
    }
}

// ======================= OOXML 安全 XML 读取与样式/风险探测 =======================

fn read_zip_string(archive: &mut ZipArchive<File>, path: &str) -> Option<String> {
    let normalized = path.trim_start_matches('/');
    let entry = archive.by_name(normalized).ok()?;
    if entry.size() > MAX_XML_BYTES {
        return None;
    }
    let mut limited = entry.take(MAX_XML_BYTES + 1);
    let mut buf = Vec::new();
    limited.read_to_end(&mut buf).ok()?;
    if buf.len() as u64 > MAX_XML_BYTES {
        return None;
    }
    String::from_utf8(buf).ok()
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

fn builtin_num_fmt(id: u32) -> Option<&'static str> {
    match id {
        1 => Some("0"),
        2 => Some("0.00"),
        3 => Some("#,##0"),
        4 => Some("#,##0.00"),
        9 => Some("0%"),
        10 => Some("0.00%"),
        11 => Some("0.00E+00"),
        14 => Some("yyyy-mm-dd"),
        15 => Some("d-mmm-yy"),
        16 => Some("d-mmm"),
        17 => Some("mmm-yy"),
        18 => Some("h:mm AM/PM"),
        19 => Some("h:mm:ss AM/PM"),
        20 => Some("h:mm"),
        21 => Some("h:mm:ss"),
        22 => Some("yyyy-mm-dd h:mm"),
        37 => Some("#,##0;(#,##0)"),
        38 => Some("#,##0;[Red](#,##0)"),
        39 => Some("#,##0.00;(#,##0.00)"),
        40 => Some("#,##0.00;[Red](#,##0.00)"),
        45 => Some("mm:ss"),
        46 => Some("[h]:mm:ss"),
        47 => Some("mmss.0"),
        _ => None,
    }
}

fn parse_theme_colors(xml: &str) -> Vec<[u8; 3]> {
    let mut colors = default_office_theme();
    let mut reader = XmlReader::from_str(xml);
    let mut current_slot: Option<usize> = None;

    loop {
        match reader.read_event() {
            Ok(Event::Start(e)) => match e.name().as_ref() {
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
            },
            Ok(Event::Empty(e)) => {
                if let Some(slot) = current_slot {
                    if matches!(
                        e.name().as_ref(),
                        "a:srgbClr" | "srgbClr" | "a:sysClr" | "sysClr"
                    ) {
                        for attr in e.attributes().flatten() {
                            if matches!(attr.key.as_ref(), "val" | "lastClr") {
                                if let Ok(s) = std::str::from_utf8(attr.value.as_bytes()) {
                                    if let Some(rgb) = parse_hex_rgb(s) {
                                        colors[slot] = rgb;
                                    }
                                }
                            }
                        }
                    }
                }
            }
            Ok(Event::End(e)) => {
                if matches!(
                    e.name().as_ref(),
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
        let Ok(val_s) = std::str::from_utf8(attr.value.as_bytes()) else {
            continue;
        };
        match attr.key.as_ref() {
            "rgb" => rgb = parse_hex_rgb(val_s),
            "theme" => theme_idx = val_s.parse::<usize>().ok(),
            "indexed" => indexed_idx = val_s.parse::<usize>().ok(),
            "tint" => tint = val_s.parse::<f64>().unwrap_or(0.0),
            _ => {}
        }
    }

    let base = if let Some(c) = rgb {
        Some(c)
    } else if let Some(ti) = theme_idx {
        theme.get(ti).copied()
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
    let mut custom_num_fmts: HashMap<u32, String> = HashMap::new();
    let mut indexed: Vec<Option<[u8; 3]>> = Vec::new();
    let mut fonts: Vec<FontDef> = Vec::new();
    let mut fills: Vec<FillDef> = Vec::new();
    let mut borders: Vec<BorderDef> = Vec::new();
    let mut xfs: Vec<CellStyle> = Vec::new();

    #[derive(PartialEq, Eq)]
    enum Section {
        None,
        NumFmts,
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
    let mut cur_xf: Option<CellStyle> = None;

    let mut reader = XmlReader::from_str(xml);

    loop {
        match reader.read_event() {
            Ok(Event::Start(e)) => match e.name().as_ref() {
                "numFmts" => sec = Section::NumFmts,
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
                            if let Ok(s) = std::str::from_utf8(a.value.as_bytes()) {
                                cur_border.left.style = parse_border_style_str(s);
                            }
                        }
                    }
                }
                "right" if in_border => {
                    b_side = BorderSide::Right;
                    for a in e.attributes().flatten() {
                        if a.key.as_ref() == "style" {
                            if let Ok(s) = std::str::from_utf8(a.value.as_bytes()) {
                                cur_border.right.style = parse_border_style_str(s);
                            }
                        }
                    }
                }
                "top" if in_border => {
                    b_side = BorderSide::Top;
                    for a in e.attributes().flatten() {
                        if a.key.as_ref() == "style" {
                            if let Ok(s) = std::str::from_utf8(a.value.as_bytes()) {
                                cur_border.top.style = parse_border_style_str(s);
                            }
                        }
                    }
                }
                "bottom" if in_border => {
                    b_side = BorderSide::Bottom;
                    for a in e.attributes().flatten() {
                        if a.key.as_ref() == "style" {
                            if let Ok(s) = std::str::from_utf8(a.value.as_bytes()) {
                                cur_border.bottom.style = parse_border_style_str(s);
                            }
                        }
                    }
                }
                "xf" if sec == Section::CellXfs => {
                    cur_xf = Some(parse_xf_attrs(
                        &e,
                        &fonts,
                        &fills,
                        &borders,
                        &custom_num_fmts,
                    ));
                }
                _ => {}
            },
            Ok(Event::Empty(e)) => match e.name().as_ref() {
                "numFmt" if sec == Section::NumFmts => {
                    let mut id = None;
                    let mut code = None;
                    for a in e.attributes().flatten() {
                        if a.key.as_ref() == "numFmtId" {
                            if let Ok(s) = std::str::from_utf8(a.value.as_bytes()) {
                                id = s.parse::<u32>().ok();
                            }
                        } else if a.key.as_ref() == "formatCode" {
                            if let Ok(v) = a.normalized_value(XmlVersion::Implicit1_0) {
                                code = Some(v.into_owned());
                            }
                        }
                    }
                    if let (Some(i), Some(c)) = (id, code) {
                        custom_num_fmts.insert(i, c);
                    }
                }
                "rgbColor" if sec == Section::IndexedColors => {
                    let mut c = None;
                    for a in e.attributes().flatten() {
                        if a.key.as_ref() == "rgb" {
                            if let Ok(s) = std::str::from_utf8(a.value.as_bytes()) {
                                c = parse_hex_rgb(s);
                            }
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
                            if let Ok(s) = std::str::from_utf8(a.value.as_bytes()) {
                                cur_font.size = s.parse::<f32>().ok();
                            }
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
                            if let Ok(s) = std::str::from_utf8(a.value.as_bytes()) {
                                cur_border.left.style = parse_border_style_str(s);
                            }
                        }
                    }
                }
                "right" if in_border => {
                    for a in e.attributes().flatten() {
                        if a.key.as_ref() == "style" {
                            if let Ok(s) = std::str::from_utf8(a.value.as_bytes()) {
                                cur_border.right.style = parse_border_style_str(s);
                            }
                        }
                    }
                }
                "top" if in_border => {
                    for a in e.attributes().flatten() {
                        if a.key.as_ref() == "style" {
                            if let Ok(s) = std::str::from_utf8(a.value.as_bytes()) {
                                cur_border.top.style = parse_border_style_str(s);
                            }
                        }
                    }
                }
                "bottom" if in_border => {
                    for a in e.attributes().flatten() {
                        if a.key.as_ref() == "style" {
                            if let Ok(s) = std::str::from_utf8(a.value.as_bytes()) {
                                cur_border.bottom.style = parse_border_style_str(s);
                            }
                        }
                    }
                }
                "font" if sec == Section::Fonts => fonts.push(FontDef::default()),
                "fill" if sec == Section::Fills => fills.push(FillDef::default()),
                "border" if sec == Section::Borders => borders.push(BorderDef::default()),
                "xf" if sec == Section::CellXfs => {
                    let style = parse_xf_attrs(&e, &fonts, &fills, &borders, &custom_num_fmts);
                    xfs.push(style);
                }
                "alignment" if sec == Section::CellXfs => {
                    if let Some(ref mut st) = cur_xf {
                        apply_alignment_attrs(&e, st);
                    }
                }
                _ => {}
            },
            Ok(Event::End(e)) => match e.name().as_ref() {
                "numFmts" | "indexedColors" | "fonts" | "fills" | "borders" | "cellXfs" => {
                    sec = Section::None
                }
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
                    if let Some(st) = cur_xf.take() {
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
    custom_num_fmts: &HashMap<u32, String>,
) -> CellStyle {
    let mut font_id = 0usize;
    let mut fill_id = 0usize;
    let mut border_id = 0usize;
    let mut num_fmt_id = 0u32;

    for a in e.attributes().flatten() {
        let Ok(s) = std::str::from_utf8(a.value.as_bytes()) else {
            continue;
        };
        match a.key.as_ref() {
            "fontId" => font_id = s.parse::<usize>().unwrap_or(0),
            "fillId" => fill_id = s.parse::<usize>().unwrap_or(0),
            "borderId" => border_id = s.parse::<usize>().unwrap_or(0),
            "numFmtId" => num_fmt_id = s.parse::<u32>().unwrap_or(0),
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
    if num_fmt_id != 0 {
        st.num_fmt = custom_num_fmts
            .get(&num_fmt_id)
            .cloned()
            .or_else(|| builtin_num_fmt(num_fmt_id).map(str::to_string));
    }
    st
}

fn apply_alignment_attrs(e: &quick_xml::events::BytesStart<'_>, st: &mut CellStyle) {
    for a in e.attributes().flatten() {
        let Ok(s) = std::str::from_utf8(a.value.as_bytes()) else {
            continue;
        };
        match a.key.as_ref() {
            "horizontal" => {
                st.h_align = match s {
                    "left" => HAlign::Left,
                    "center" | "centerContinuous" => HAlign::Center,
                    "right" => HAlign::Right,
                    _ => HAlign::General,
                };
            }
            "vertical" => {
                st.v_align = match s {
                    "top" => VAlign::Top,
                    "bottom" => VAlign::Bottom,
                    _ => VAlign::Center,
                };
            }
            "wrapText" => {
                st.wrap_text = s == "1" || s == "true";
            }
            _ => {}
        }
    }
}

struct WorkbookXmlMeta {
    sheet_paths: HashMap<String, String>,
    hidden_sheets: HashSet<String>,
    very_hidden_sheets: HashSet<String>,
    defined_names_count: usize,
    defined_names: Vec<DefinedName>,
}

fn parse_defined_name_attrs(e: &quick_xml::events::BytesStart<'_>) -> DefinedName {
    let mut defined = DefinedName::default();
    for attr in e.attributes().flatten() {
        let value = attr
            .normalized_value(XmlVersion::Implicit1_0)
            .map(|v| v.into_owned())
            .unwrap_or_default();
        match attr.key.as_ref() {
            "name" => defined.name = value,
            "localSheetId" => defined.local_sheet_id = value.parse().ok(),
            "hidden" => defined.hidden = value == "1" || value.eq_ignore_ascii_case("true"),
            _ => {}
        }
    }
    defined
}

fn parse_auto_filter_range(reference: &str) -> Option<AutoFilterRange> {
    let (start, end) = reference.split_once(':').unwrap_or((reference, reference));
    let (r0, c0) = parse_excel_coord(start.trim())?;
    let (r1, c1) = parse_excel_coord(end.trim())?;
    if r0 > r1 || c0 > c1 || r1 >= 1_048_576 || c1 >= 16_384 {
        return None;
    }
    Some(AutoFilterRange { r0, c0, r1, c1 })
}

fn parse_workbook_xml_meta(archive: &mut ZipArchive<File>) -> WorkbookXmlMeta {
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
                            if let Ok(v) = a.normalized_value(XmlVersion::Implicit1_0) {
                                match a.key.as_ref() {
                                    "Id" => id = v.into_owned(),
                                    "Target" => target = v.into_owned(),
                                    _ => {}
                                }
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
    let mut hidden_sheets = HashSet::new();
    let mut very_hidden_sheets = HashSet::new();
    let mut defined_names = Vec::new();
    let mut current_defined_name: Option<DefinedName> = None;
    let mut in_defined_names = false;

    if let Some(wb_xml) = read_zip_string(archive, "xl/workbook.xml") {
        let mut reader = XmlReader::from_str(&wb_xml);
        loop {
            match reader.read_event() {
                Ok(Event::Start(e)) => {
                    if e.name().as_ref() == "definedNames" {
                        in_defined_names = true;
                    } else if e.name().as_ref() == "definedName" && in_defined_names {
                        current_defined_name = Some(parse_defined_name_attrs(&e));
                    } else if e.name().as_ref() == "sheet" {
                        collect_sheet_meta(
                            &e,
                            &rels_map,
                            &mut sheet_paths,
                            &mut hidden_sheets,
                            &mut very_hidden_sheets,
                        );
                    }
                }
                Ok(Event::Empty(e)) => {
                    if e.name().as_ref() == "sheet" {
                        collect_sheet_meta(
                            &e,
                            &rels_map,
                            &mut sheet_paths,
                            &mut hidden_sheets,
                            &mut very_hidden_sheets,
                        );
                    } else if e.name().as_ref() == "definedName" && in_defined_names {
                        defined_names.push(parse_defined_name_attrs(&e));
                    }
                }
                Ok(Event::Text(e)) => {
                    if let Some(current) = current_defined_name.as_mut() {
                        current.formula.push_str(e.as_ref());
                    }
                }
                Ok(Event::CData(e)) => {
                    if let Some(current) = current_defined_name.as_mut() {
                        current.formula.push_str(e.as_ref());
                    }
                }
                Ok(Event::GeneralRef(e)) => {
                    if let Some(current) = current_defined_name.as_mut() {
                        let reference = format!("&{};", e.as_ref());
                        if let Ok(decoded) = quick_xml::escape::unescape(&reference) {
                            current.formula.push_str(&decoded);
                        } else {
                            current.formula.push_str(&reference);
                        }
                    }
                }
                Ok(Event::End(e)) => {
                    if e.name().as_ref() == "definedName" {
                        if let Some(current) = current_defined_name.take() {
                            defined_names.push(current);
                        }
                    } else if e.name().as_ref() == "definedNames" {
                        in_defined_names = false;
                    }
                }
                Ok(Event::Eof) | Err(_) => break,
                _ => {}
            }
        }
    }

    let defined_names_count = defined_names.len();
    WorkbookXmlMeta {
        sheet_paths,
        hidden_sheets,
        very_hidden_sheets,
        defined_names_count,
        defined_names,
    }
}

fn collect_sheet_meta(
    e: &quick_xml::events::BytesStart<'_>,
    rels_map: &HashMap<String, String>,
    sheet_paths: &mut HashMap<String, String>,
    hidden_sheets: &mut HashSet<String>,
    very_hidden_sheets: &mut HashSet<String>,
) {
    let mut name = String::new();
    let mut rid = String::new();
    let mut is_hidden = false;
    let mut is_very_hidden = false;
    for a in e.attributes().flatten() {
        let k = a.key.as_ref();
        if k == "name" {
            name = a
                .normalized_value(XmlVersion::Implicit1_0)
                .map(|v| v.into_owned())
                .unwrap_or_default();
        } else if k == "r:id" || k.ends_with(":id") {
            if let Ok(v) = a.normalized_value(XmlVersion::Implicit1_0) {
                rid = v.into_owned();
            }
        } else if k == "state" {
            is_hidden = a.value.as_ref() == "hidden" || a.value.as_ref() == "veryHidden";
            is_very_hidden = a.value.as_ref() == "veryHidden";
        }
    }
    if !name.is_empty() {
        if is_hidden {
            hidden_sheets.insert(name.clone());
        }
        if is_very_hidden {
            very_hidden_sheets.insert(name.clone());
        }
        if let Some(p) = rels_map.get(&rid) {
            sheet_paths.insert(name, p.clone());
        }
    }
}

fn is_well_formed_xml(xml: &str) -> bool {
    let mut reader = XmlReader::from_str(xml);
    loop {
        match reader.read_event() {
            Ok(Event::Eof) => return true,
            Ok(_) => {}
            Err(_) => return false,
        }
    }
}

/// 获取 XML 中指定元素的原始字节范围；支持嵌套子元素和自闭合元素。
fn xml_element_range(xml: &str, target: &[u8]) -> Result<Option<(usize, usize)>, ()> {
    let mut reader = XmlReader::from_str(xml);
    let mut start = None;
    let mut depth = 0usize;
    loop {
        let event_start = reader.buffer_position() as usize;
        let event = reader.read_event().map_err(|_| ())?;
        let event_end = reader.buffer_position() as usize;
        match event {
            Event::Start(e) => {
                if start.is_none() && e.name().as_ref().as_bytes() == target {
                    start = Some(event_start);
                    depth = 1;
                } else if start.is_some() {
                    depth += 1;
                }
            }
            Event::Empty(e) if start.is_none() && e.name().as_ref().as_bytes() == target => {
                return Ok(Some((event_start, event_end)));
            }
            Event::End(_) if start.is_some() => {
                depth = depth.saturating_sub(1);
                if depth == 0 {
                    return Ok(Some((start.unwrap(), event_end)));
                }
            }
            Event::Eof => break,
            _ => {}
        }
    }
    if start.is_some() { Err(()) } else { Ok(None) }
}

fn replace_xml_element(xml: &str, target: &[u8], replacement: &str) -> Result<String, String> {
    let Some((start, end)) = xml_element_range(xml, target)
        .map_err(|_| "定位工作表 XML 元素失败".to_string())? else {
        return Err("目标工作表 XML 中未找到待替换的自动筛选元素".to_string());
    };
    let mut out = String::with_capacity(xml.len() + replacement.len());
    out.push_str(&xml[..start]);
    out.push_str(replacement);
    out.push_str(&xml[end..]);
    Ok(out)
}

/// 将原始筛选 XML 注回 rust_xlsxwriter 生成的工作表 XML，其他 ZIP 部件保持原样。
fn restore_auto_filter_xml(path: &Path, sheets: &[SheetData]) -> Result<(), String> {
    if !sheets.iter().any(|sheet| sheet.auto_filter_xml.is_some()) {
        return Ok(());
    }
    let source = File::open(path).map_err(|e| format!("重新打开临时 XLSX 失败: {e}"))?;
    let mut archive = ZipArchive::new(source).map_err(|e| format!("读取临时 XLSX ZIP 失败: {e}"))?;
    let rewrite_path = path.with_extension("autofilter.tmp.xlsx");
    let guard = TempFileGuard(rewrite_path.clone());
    let target = File::create(&rewrite_path).map_err(|e| format!("创建筛选 XML 临时文件失败: {e}"))?;
    let mut writer = ZipWriter::new(target);
    for index in 0..archive.len() {
        let mut entry = archive.by_index(index).map_err(|e| format!("读取 XLSX ZIP 条目失败: {e}"))?;
        let name = entry.name().map_err(|e| format!("读取 XLSX ZIP 条目名称失败: {e}"))?.to_string();
        let is_dir = entry.is_dir();
        let mut data = Vec::new();
        entry.read_to_end(&mut data).map_err(|e| format!("读取 XLSX 部件 [{name}] 失败: {e}"))?;
        if !is_dir {
            if let Some(sheet_index) = (1..=sheets.len()).find(|i| name == format!("xl/worksheets/sheet{i}.xml")) {
                if let Some(raw_xml) = sheets[sheet_index - 1].auto_filter_xml.as_deref() {
                    let xml = String::from_utf8(data).map_err(|e| format!("工作表 [{name}] XML 不是 UTF-8: {e}"))?;
                    data = replace_xml_element(&xml, b"autoFilter", raw_xml)?.into_bytes();
                }
            }
        }
        if is_dir {
            writer.add_directory(name, SimpleFileOptions::default())
                .map_err(|e| format!("写入 XLSX 目录失败: {e}"))?;
        } else {
            writer.start_file(name, SimpleFileOptions::default())
                .map_err(|e| format!("写入 XLSX 部件失败: {e}"))?;
            writer.write_all(&data).map_err(|e| format!("写入 XLSX 部件内容失败: {e}"))?;
        }
    }
    writer.finish().map_err(|e| format!("完成 XLSX ZIP 重写失败: {e}"))?;
    replace_file_safely(&rewrite_path, path, false)?;
    drop(guard);
    Ok(())
}

fn enrich_ooxml_styles_and_risks(path: &Path, workbook: &mut WorkbookData) {
    let Ok(file) = File::open(path) else {
        workbook.risk_info.metadata_scan_incomplete = true;
        workbook.risk_info.notes.push("无法重新打开原始 OOXML 容器，元数据风险扫描不完整。".to_string());
        return;
    };
    let Ok(mut archive) = ZipArchive::new(file) else {
        workbook.risk_info.metadata_scan_incomplete = true;
        workbook.risk_info.notes.push("原始 OOXML 容器无法读取，元数据风险扫描不完整。".to_string());
        return;
    };

    let mut names = HashSet::new();
    for name in archive.file_names() {
        match name {
            Ok(name) => {
                names.insert(name.to_ascii_lowercase());
            }
            Err(_) => workbook.risk_info.metadata_scan_incomplete = true,
        }
    }
    for required in ["xl/workbook.xml", "xl/_rels/workbook.xml.rels"] {
        match read_zip_string(&mut archive, required) {
            Some(xml) if is_well_formed_xml(&xml) => {}
            _ => workbook.risk_info.metadata_scan_incomplete = true,
        }
    }
    if names.contains("xl/styles.xml") {
        match read_zip_string(&mut archive, "xl/styles.xml") {
            Some(xml) if is_well_formed_xml(&xml) => {}
            _ => workbook.risk_info.metadata_scan_incomplete = true,
        }
    }

    // 探测 ZIP 内的宏观特征（宏、图表、图片、批注、透视表、外部链接）
    for i in 0..archive.len() {
        let entry = match archive.by_index(i) {
            Ok(entry) => entry,
            Err(_) => {
                workbook.risk_info.metadata_scan_incomplete = true;
                continue;
            }
        };
        let name = match entry.name() {
            Ok(name) => name.to_ascii_lowercase(),
            Err(_) => {
                workbook.risk_info.metadata_scan_incomplete = true;
                continue;
            }
        };
            if name == "xl/vbaproject.bin" {
                workbook.risk_info.has_macros = true;
            } else if name.starts_with("xl/charts/") {
                workbook.risk_info.has_charts = true;
            } else if name.starts_with("xl/drawings/") || name.starts_with("xl/media/") {
                workbook.risk_info.has_drawings_or_images = true;
            } else if name.starts_with("xl/comments") || name.starts_with("xl/threadedcomments") {
                workbook.risk_info.has_comments = true;
            } else if name.starts_with("xl/pivottables/") {
                workbook.risk_info.has_pivot_tables = true;
            } else if name.starts_with("xl/externallinks/") {
                workbook.risk_info.has_external_links = true;
            }

            // 当前写入器会重建 OOXML 包，只能保证保留明确建模的核心部件。
            // 其他 xl/ 部件（如表格、超链接关系、切片器、嵌入对象、查询和打印设置）
            // 均视为可能丢失，禁止直接覆盖原文件。
            let supported_core_part = matches!(
                name.as_str(),
                "xl/workbook.xml"
                    | "xl/_rels/workbook.xml.rels"
                    | "xl/styles.xml"
                    | "xl/theme/theme1.xml"
                    | "xl/sharedstrings.xml"
            ) || (name.starts_with("xl/worksheets/sheet")
                && name.ends_with(".xml")
                && !name.contains("/_rels/"));
            if name.starts_with("xl/") && !supported_core_part {
                workbook.risk_info.has_unsupported_parts = true;
            }
    }

    let theme = read_zip_string(&mut archive, "xl/theme/theme1.xml")
        .filter(|xml| is_well_formed_xml(xml))
        .map(|xml| parse_theme_colors(&xml))
        .unwrap_or_else(default_office_theme);

    let styles = read_zip_string(&mut archive, "xl/styles.xml")
        .filter(|xml| is_well_formed_xml(xml))
        .map(|xml| parse_styles_xml(&xml, &theme))
        .unwrap_or_else(|| vec![CellStyle::default()]);

    let meta = parse_workbook_xml_meta(&mut archive);
    if meta.sheet_paths.len() < workbook.sheets.len() {
        workbook.risk_info.metadata_scan_incomplete = true;
    }
    if !meta.very_hidden_sheets.is_empty() {
        workbook.risk_info.has_unsupported_parts = true;
    }
    workbook.risk_info.defined_names_count = meta.defined_names_count;
    workbook.risk_info.defined_names = meta.defined_names.clone();
    workbook.risk_info.hidden_sheets_count = meta.hidden_sheets.len();
    workbook.risk_info.notes.retain(|note| !note.contains("命名区域"));
    if !meta.defined_names.is_empty() {
        workbook.risk_info.notes.push(format!(
            "已读取 {} 个工作簿级/工作表级命名区域定义；保存时将保留名称与引用公式。",
            meta.defined_names.len()
        ));
        if meta.defined_names.iter().any(|name| name.hidden) {
            workbook.risk_info.has_unsupported_parts = true;
            workbook.risk_info.notes.push(
                "部分命名区域带有 hidden 标记；当前 XLSX 写入器无法保留该隐藏标记。".to_string(),
            );
        }
    }

    for (idx, sheet) in workbook.sheets.iter_mut().enumerate() {
        sheet.hidden = meta.hidden_sheets.contains(&sheet.name);
        sheet.styles = styles.clone();
        let fallback_path = format!("xl/worksheets/sheet{}.xml", idx + 1);
        let xml_path = meta
            .sheet_paths
            .get(&sheet.name)
            .map(String::as_str)
            .unwrap_or(&fallback_path);

        let Some(sheet_xml) = read_zip_string(&mut archive, xml_path) else {
            workbook.risk_info.metadata_scan_incomplete = true;
            continue;
        };
        // 保留完整 autoFilter 子树，避免只读取范围而丢失具体筛选条件和排序状态。
        match xml_element_range(&sheet_xml, b"autoFilter") {
            Ok(Some((start, end))) => sheet.auto_filter_xml = Some(sheet_xml[start..end].to_string()),
            Ok(None) => {}
            Err(()) => workbook.risk_info.metadata_scan_incomplete = true,
        }
        // 本次解析循环会直接捕获 XML 错误；避免为每张大型工作表重复完整扫描一次。
        let mut reader = XmlReader::from_str(&sheet_xml);
        loop {
            match reader.read_event() {
                Ok(Event::Start(e)) | Ok(Event::Empty(e)) => match e.name().as_ref() {
                    "conditionalFormatting" => {
                        workbook.risk_info.has_conditional_formatting = true;
                    }
                    "pane" => {
                        let mut state = None;
                        let mut x_split = None;
                        let mut y_split = None;
                        let mut invalid_split = false;
                        for a in e.attributes().flatten() {
                            let Ok(value) = std::str::from_utf8(a.value.as_bytes()) else {
                                continue;
                            };
                            match a.key.as_ref() {
                                "state" => state = Some(value.to_string()),
                                "xSplit" => match value.parse::<usize>() {
                                    Ok(v) => x_split = Some(v),
                                    Err(_) => invalid_split = true,
                                },
                                "ySplit" => match value.parse::<usize>() {
                                    Ok(v) => y_split = Some(v),
                                    Err(_) => invalid_split = true,
                                },
                                _ => {}
                            }
                        }
                        if invalid_split {
                            workbook.risk_info.metadata_scan_incomplete = true;
                        } else if matches!(state.as_deref(), Some("frozen" | "frozenSplit")) {
                            sheet.freeze_cols_hint = x_split.unwrap_or(0);
                            sheet.freeze_rows_hint = y_split.unwrap_or(0);
                        } else {
                            // 普通 split pane 不能等同于冻结窗格；当前模型不支持时明确标记风险。
                            workbook.risk_info.has_unsupported_parts = true;
                        }
                    }
                    "autoFilter" => {
                        let mut reference = None;
                        for a in e.attributes().flatten() {
                            if a.key.as_ref() == "ref" {
                                if let Ok(value) = std::str::from_utf8(a.value.as_bytes()) {
                                    reference = Some(value.to_string());
                                }
                            }
                        }
                        if let Some(reference) = reference {
                            if let Some(range) = parse_auto_filter_range(&reference) {
                                sheet.auto_filter_range = Some(range);
                            } else {
                                workbook.risk_info.metadata_scan_incomplete = true;
                            }
                        } else {
                            workbook.risk_info.metadata_scan_incomplete = true;
                        }
                    }
                    "filterColumn" | "sortState" => {
                        // 已完整捕获 autoFilter 原始子树，可随工作表 XML 一起无损写回。
                        if sheet.auto_filter_xml.is_none() {
                            workbook.risk_info.has_unsupported_parts = true;
                        }
                    }
                    "hyperlink" | "sheetProtection" | "tableParts" | "pageSetup"
                    | "pageMargins" | "printOptions" | "headerFooter" | "drawing"
                    | "legacyDrawing" | "oleObjects" | "controls" | "extLst" => {
                        workbook.risk_info.has_unsupported_parts = true;
                    }
                    "dataValidations" | "dataValidation" => {
                        workbook.risk_info.has_data_validations = true;
                    }
                    "col" => {
                        let mut min_c = None;
                        let mut max_c = None;
                        let mut width = None;
                        let mut hidden = false;
                        for a in e.attributes().flatten() {
                            let Ok(vs) = std::str::from_utf8(a.value.as_bytes()) else {
                                continue;
                            };
                            match a.key.as_ref() {
                                "min" => min_c = vs.parse::<usize>().ok(),
                                "max" => max_c = vs.parse::<usize>().ok(),
                                "width" => width = vs.parse::<f32>().ok(),
                                "hidden" => hidden = vs == "1" || vs == "true",
                                _ => {}
                            }
                        }
                        if let (Some(c0), Some(c1)) = (min_c, max_c) {
                            for c in c0..=c1.min(c0 + 256) {
                                if c == 0 {
                                    continue;
                                }
                                if hidden {
                                    sheet.hidden_cols_hint.insert(c - 1);
                                }
                                if let Some(w) = width {
                                    let px = (w * 7.6 + 10.0).clamp(16.0, 480.0);
                                    sheet.col_widths_hint.insert(c - 1, px);
                                }
                            }
                        }
                    }
                    "row" => {
                        let mut r_num = None;
                        let mut ht = None;
                        let mut custom_ht = false;
                        let mut hidden = false;
                        for a in e.attributes().flatten() {
                            let Ok(vs) = std::str::from_utf8(a.value.as_bytes()) else {
                                continue;
                            };
                            match a.key.as_ref() {
                                "r" => r_num = vs.parse::<usize>().ok(),
                                "ht" => ht = vs.parse::<f32>().ok(),
                                "customHeight" => custom_ht = vs == "1" || vs == "true",
                                "hidden" => hidden = vs == "1" || vs == "true",
                                _ => {}
                            }
                        }
                        if let Some(r) = r_num.filter(|r| *r > 0) {
                            if hidden {
                                sheet.hidden_rows_hint.insert(r - 1);
                            }
                            if let Some(h) = ht {
                                if custom_ht || h > 16.0 {
                                    sheet
                                        .row_heights_hint
                                        .insert(r - 1, (h * 1.333).clamp(14.0, 320.0));
                                }
                            }
                        }
                    }
                    "c" => {
                        let mut coord = None;
                        let mut style_id = 0u32;
                        for a in e.attributes().flatten() {
                            let Ok(vs) = std::str::from_utf8(a.value.as_bytes()) else {
                                continue;
                            };
                            match a.key.as_ref() {
                                "r" => coord = parse_excel_coord(vs),
                                "s" => style_id = vs.parse::<u32>().unwrap_or(0),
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
                Ok(Event::Eof) => break,
                Err(_) => {
                    workbook.risk_info.metadata_scan_incomplete = true;
                    break;
                }
                _ => {}
            }
        }
    }
    if workbook.risk_info.metadata_scan_incomplete {
        workbook.risk_info.notes.push(
            "工作簿部分 OOXML 元数据无法完整读取；为避免漏检宏、图表或其他扩展内容，已禁用直接覆盖原文件。".to_string()
        );
    }
}

// ======================= 安全原子保存与写回后校验 =======================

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
    if let Some(nf) = &st.num_fmt {
        fmt = fmt.set_num_format(nf);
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

fn sanitize_unique_sheet_name(raw: &str, idx: usize, used: &mut HashSet<String>) -> String {
    let cleaned: String = raw
        .chars()
        .filter(|c| !matches!(c, '[' | ']' | ':' | '*' | '?' | '/' | '\\'))
        .collect();
    // Excel 允许工作表名包含首尾空格；trim() 会破坏 ET 中被公式引用的尾随空格名称。
    // 仅移除 Excel 明确禁止的首尾单引号，不改写合法空格。
    let trimmed = cleaned.trim_matches('\'');
    let base: String = if trimmed.is_empty() {
        format!("Sheet{}", idx + 1)
    } else {
        trimmed.chars().take(31).collect()
    };

    if used.insert(base.to_lowercase()) {
        return base;
    }
    for n in 2..1000 {
        let suffix = format!("_{n}");
        let max_base = 31usize.saturating_sub(suffix.chars().count());
        let prefix: String = base.chars().take(max_base).collect();
        let candidate = format!("{prefix}{suffix}");
        if used.insert(candidate.to_lowercase()) {
            return candidate;
        }
    }
    format!("Sheet_{}", idx + 1)
}

fn replace_file_safely(tmp_path: &Path, target: &Path, backup_first: bool) -> Result<(), String> {
    use std::time::{SystemTime, UNIX_EPOCH};

    let parent = target
        .parent()
        .filter(|p| !p.as_os_str().is_empty())
        .unwrap_or_else(|| Path::new("."));
    let file_name = target
        .file_name()
        .ok_or_else(|| "目标文件名无效".to_string())?
        .to_string_lossy();
    let nonce = SystemTime::now()
        .duration_since(UNIX_EPOCH)
        .map(|d| d.as_nanos())
        .unwrap_or(0);
    let rollback = parent.join(format!(
        ".{file_name}.{}.{}.rollback",
        std::process::id(),
        nonce
    ));

    if !target.exists() {
        return std::fs::rename(tmp_path, target)
            .map_err(|e| format!("移动已校验临时文件失败: {e}"));
    }
    if !target.is_file() {
        return Err("目标路径不是普通文件，已取消覆盖".to_string());
    }

    if backup_first {
        let mut backup_os = target.as_os_str().to_os_string();
        backup_os.push(".bak");
        let backup = PathBuf::from(backup_os);
        std::fs::copy(target, &backup)
            .map_err(|e| format!("创建原文件备份 (.bak) 失败，已取消覆盖: {e}"))?;
    }

    // Windows 的 rename 不会覆盖已有文件。先把旧文件改名到同目录回滚文件，
    // 再将已校验的新文件移入；失败时恢复旧文件，避免 copy() 部分覆盖原文件。
    std::fs::rename(target, &rollback)
        .map_err(|e| format!("无法安全暂存原文件，已取消覆盖: {e}"))?;

    if let Err(write_error) = std::fs::rename(tmp_path, target) {
        return match std::fs::rename(&rollback, target) {
            Ok(()) => Err(format!("替换新文件失败，原文件已恢复: {write_error}")),
            Err(restore_error) => Err(format!(
                "替换新文件失败: {write_error}；原文件恢复失败: {restore_error}，原文件保留在 {}",
                rollback.display()
            )),
        };
    }

    let _ = std::fs::remove_file(&rollback);
    Ok(())
}

struct TempFileGuard(PathBuf);

impl Drop for TempFileGuard {
    fn drop(&mut self) {
        if self.0.exists() {
            let _ = std::fs::remove_file(&self.0);
        }
    }
}

fn saved_cell_matches(expected: &CellValue, actual: Option<&Data>) -> bool {
    let Some(actual) = actual else {
        return expected.text.is_empty() && expected.kind == CellKind::Empty;
    };
    match expected.kind {
        CellKind::Empty => matches!(actual, Data::Empty) || matches!(actual, Data::String(value) if value.is_empty()),
        CellKind::Text | CellKind::Error => matches!(actual, Data::String(value) if value == &expected.text),
        CellKind::Bool => matches!(actual, Data::Bool(value) if *value == expected.text.eq_ignore_ascii_case("true")),
        CellKind::Number => {
            let Some(want) = expected.text.trim().parse::<f64>().ok() else { return false; };
            let got = match actual {
                Data::Int(value) => *value as f64,
                Data::Float(value) => *value,
                _ => return false,
            };
            (want - got).abs() <= 1e-10_f64.max(want.abs() * 1e-12)
        }
        CellKind::Date => {
            if let Some(want) = expected.date_serial {
                let got = match actual {
                    Data::DateTime(value) => value.as_f64(),
                    Data::Float(value) => *value,
                    Data::Int(value) => *value as f64,
                    _ => return false,
                };
                (want - got).abs() < 1e-8
            } else {
                matches!(actual, Data::String(value) if value == &expected.text)
                    || matches!(actual, Data::DateTimeIso(value) if value == &expected.text)
            }
        }
    }
}

fn verify_saved_xlsx(
    tmp_path: &Path,
    expected: &WorkbookData,
    written_names: &[String],
) -> Result<(), String> {
    let mut wb: Xlsx<_> =
        open_workbook(tmp_path).map_err(|e| format!("保存后重读校验失败（文件无法解析）: {e}"))?;
    let names = wb.sheet_names().to_vec();
    if names.len() != written_names.len() {
        return Err(format!(
            "保存校验失败：工作表数量不一致（预期 {}，实际 {}）",
            written_names.len(),
            names.len()
        ));
    }
    for (idx, (exp_name, got_name)) in written_names.iter().zip(names.iter()).enumerate() {
        if exp_name != got_name {
            return Err(format!(
                "保存校验失败：工作表名称不匹配（预期 {exp_name}，实际 {got_name}）"
            ));
        }
        let range = wb
            .worksheet_range(got_name)
            .map_err(|e| format!("保存校验失败：读取工作表 [{got_name}] 失败: {e}"))?;

        let orig_sheet = &expected.sheets[idx];
        let expected_non_empty: usize = orig_sheet
            .rows
            .iter()
            .flat_map(|r| r.iter())
            .filter(|c| !c.text.is_empty())
            .count();
        let got_non_empty: usize = range
            .rows()
            .flat_map(|r| r.iter())
            .filter(|d| match d {
                Data::Empty => false,
                Data::String(value) => !value.is_empty(),
                _ => true,
            })
            .count();
        if expected_non_empty != got_non_empty {
            return Err(format!(
                "保存校验失败：工作表 [{got_name}] 非空单元格数量不一致（预期 {expected_non_empty}，实际 {got_non_empty}）"
            ));
        }
        for (r, row) in orig_sheet.rows.iter().enumerate() {
            for (c, cell) in row.iter().enumerate() {
                if cell.text.is_empty() || orig_sheet.formulas.contains_key(&(r, c)) {
                    continue;
                }
                if !saved_cell_matches(cell, range.get_value((r as u32, c as u32))) {
                    return Err(format!(
                        "保存校验失败：工作表 [{got_name}] 单元格 {}{} 的值或类型发生变化",
                        col_to_excel_name(c),
                        r + 1
                    ));
                }
            }
        }

        let formula_range = wb
            .worksheet_formula(got_name)
            .map_err(|e| format!("保存校验失败：读取工作表 [{got_name}] 公式失败: {e}"))?;
        let (formula_start_r, formula_start_c) = formula_range.start().unwrap_or((0, 0));
        let mut actual_formulas = HashMap::new();
        for (r_offset, row) in formula_range.rows().enumerate() {
            for (c_offset, formula) in row.iter().enumerate() {
                if !formula.is_empty() {
                    actual_formulas.insert(
                        (
                            formula_start_r as usize + r_offset,
                            formula_start_c as usize + c_offset,
                        ),
                        formula.as_str(),
                    );
                }
            }
        }

        let expected_formula_count = orig_sheet.formulas.len();
        let actual_formula_count = actual_formulas.len();
        if expected_formula_count != actual_formula_count {
            return Err(format!(
                "保存校验失败：工作表 [{got_name}] 公式数量不一致（预期 {expected_formula_count}，实际 {actual_formula_count}）"
            ));
        }

        // 只比较公式总数无法发现“公式数量相同但坐标错位/公式文本被改写”。
        // 必须逐个核对单元格坐标与公式正文，避免错误文件通过保存校验。
        for (&(r, c), expected_formula) in &orig_sheet.formulas {
            let Some(actual_formula) = actual_formulas.get(&(r, c)) else {
                return Err(format!(
                    "保存校验失败：工作表 [{got_name}] 单元格 {}{} 的公式丢失或坐标发生变化",
                    col_to_excel_name(c),
                    r + 1
                ));
            };
            let expected_formula = expected_formula.strip_prefix('=').unwrap_or(expected_formula);
            let actual_formula = actual_formula.strip_prefix('=').unwrap_or(actual_formula);
            if expected_formula != actual_formula {
                return Err(format!(
                    "保存校验失败：工作表 [{got_name}] 单元格 {}{} 的公式内容发生变化（预期: {expected_formula}，实际: {actual_formula}）",
                    col_to_excel_name(c),
                    r + 1
                ));
            }
        }

        let expected_merge_count = orig_sheet.merges.len();
        let actual_merge_count = wb
            .merge_cells_by_sheet_name(got_name)
            .map_err(|e| format!("保存校验失败：读取工作表 [{got_name}] 合并区域失败: {e}"))?
            .len();
        if expected_merge_count != actual_merge_count {
            return Err(format!(
                "保存校验失败：工作表 [{got_name}] 合并区域数量不一致（预期 {expected_merge_count}，实际 {actual_merge_count}）"
            ));
        }
    }
    Ok(())
}

/// 安全原子保存 .xlsx：
/// 1. 写入同目录临时文件；2. 重读临时文件校验完整性；3. 必要时备份原文件 .bak；4. 原子重命名替换。
pub fn save_workbook_xlsx_safe(
    wb: &WorkbookData,
    layouts: &[SheetLayoutState],
    path: &Path,
    backup_first: bool,
) -> Result<(), String> {
    let parent = path
        .parent()
        .filter(|p| !p.as_os_str().is_empty())
        .unwrap_or_else(|| Path::new("."));
    let ts = std::time::SystemTime::now()
        .duration_since(std::time::UNIX_EPOCH)
        .map(|d| d.as_nanos())
        .unwrap_or(0);
    let sequence = TEMP_SAVE_COUNTER.fetch_add(1, Ordering::Relaxed);
    let tmp_path = parent.join(format!(
        ".wps_tmp_{}_{}_{}.xlsx",
        std::process::id(),
        ts,
        sequence
    ));
    let guard = TempFileGuard(tmp_path.clone());

    let mut out_wb = Workbook::new();
    let mut used_names = HashSet::new();
    let mut written_names = Vec::with_capacity(wb.sheets.len());

    if wb.sheets.is_empty() {
        return Err("工作簿至少需要包含一个工作表".to_string());
    }
    if wb.sheets.iter().all(|sheet| sheet.hidden) {
        return Err("工作簿不能将所有工作表都设为隐藏状态".to_string());
    }

    for (s_idx, sheet) in wb.sheets.iter().enumerate() {
        if sheet.rows.len() > 1_048_576 || sheet.col_count > 16_384
            || sheet.rows.iter().any(|row| row.len() > 16_384)
        {
            return Err(format!(
                "工作表 [{}] 超出 XLSX 行列上限（1,048,576 行 × 16,384 列），已取消保存",
                sheet.name
            ));
        }
        let ws = out_wb.add_worksheet();
        let safe_name = sanitize_unique_sheet_name(&sheet.name, s_idx, &mut used_names);
        written_names.push(safe_name.clone());
        ws.set_name(&safe_name)
            .map_err(|e| format!("设置工作表名失败: {e}"))?;

        if sheet.hidden {
            ws.set_hidden(true);
        }

        if let Some(filter) = sheet.auto_filter_range {
            if filter.r0 > filter.r1 || filter.c0 > filter.c1
                || filter.r1 >= 1_048_576 || filter.c1 >= 16_384
            {
                return Err(format!("工作表 [{}] 自动筛选范围无效或超出 XLSX 上限", sheet.name));
            }
            ws.autofilter(
                filter.r0 as u32,
                filter.c0 as u16,
                filter.r1 as u32,
                filter.c1 as u16,
            )
            .map_err(|e| format!("设置工作表 [{}] 自动筛选范围失败: {e}", sheet.name))?;
        }

        let layout = layouts.get(s_idx);
        if let Some(l) = layout {
            for (c, &px) in l.col_widths.iter().enumerate() {
                let excel_chars = ((px - 10.0) / 7.6).max(1.0) as f64;
                ws.set_column_width(c as u16, excel_chars)
                    .map_err(|e| format!("设置工作表 [{}] 第 {} 列列宽失败: {e}", sheet.name, c + 1))?;
            }
            for &c in &l.hidden_cols {
                if c >= 16_384 {
                    return Err(format!("工作表 [{}] 隐藏列坐标超出 XLSX 上限", sheet.name));
                }
                ws.set_column_hidden(c as u16)
                    .map_err(|e| format!("隐藏工作表 [{}] 第 {} 列失败: {e}", sheet.name, c + 1))?;
            }
            for (r, &px) in l.row_heights.iter().enumerate() {
                if (px - 24.0).abs() > 1.0 && r < sheet.rows.len() {
                    ws.set_row_height(r as u32, (px / 1.333) as f64)
                        .map_err(|e| format!("设置工作表 [{}] 第 {} 行行高失败: {e}", sheet.name, r + 1))?;
                }
            }
            for &r in &sheet.hidden_rows_hint {
                if r >= 1_048_576 {
                    return Err(format!("工作表 [{}] 隐藏行坐标超出 XLSX 上限", sheet.name));
                }
                ws.set_row_hidden(r as u32)
                    .map_err(|e| format!("隐藏工作表 [{}] 第 {} 行失败: {e}", sheet.name, r + 1))?;
            }
            if l.freeze_rows > 0 || l.freeze_cols > 0 {
                ws.set_freeze_panes(l.freeze_rows as u32, l.freeze_cols as u16)
                    .map_err(|e| format!("设置工作表 [{}] 冻结窗格失败: {e}", sheet.name))?;
            }
        }

        let compiled_formats: Vec<Format> = sheet.styles.iter().map(build_xlsx_format).collect();
        let fallback_format = Format::new();

        for (r, row) in sheet.rows.iter().enumerate() {
            for (c, cell) in row.iter().enumerate() {
                let fmt = compiled_formats
                    .get(cell.style_idx as usize)
                    .or_else(|| compiled_formats.first())
                    .unwrap_or(&fallback_format);

                if let Some(formula_str) = sheet.formulas.get(&(r, c)) {
                    let mut f = Formula::new(formula_str);
                    if !cell.text.is_empty() {
                        f = f.set_result(&cell.text);
                    }
                    ws.write_with_format(r as u32, c as u16, f, fmt)
                        .map_err(|e| format!("写入公式失败: {e}"))?;
                    continue;
                }

                match cell.kind {
                    CellKind::Empty => {
                        if cell.style_idx != 0 {
                            ws.write_with_format(r as u32, c as u16, "", fmt)
                                .map_err(|e| format!("写入空白单元格样式失败: {e}"))?;
                        }
                    }
                    CellKind::Date => {
                        if let Some(serial) = cell.date_serial {
                            if let Ok(dt) = ExcelDateTime::from_serial_datetime(serial) {
                                let has_number_format = sheet
                                    .styles
                                    .get(cell.style_idx as usize)
                                    .and_then(|style| style.num_fmt.as_ref())
                                    .is_some();
                                let date_fmt = if has_number_format {
                                    fmt.clone()
                                } else {
                                    fmt.clone().set_num_format("yyyy-mm-dd")
                                };
                                ws.write_with_format(r as u32, c as u16, &dt, &date_fmt)
                                    .map_err(|e| format!("写入日期失败: {e}"))?;
                                continue;
                            }
                        }
                        ws.write_with_format(r as u32, c as u16, &cell.text, fmt)
                            .map_err(|e| format!("写入日期文本失败: {e}"))?;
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

        for (&(r, c), formula_str) in &sheet.formulas {
            if r >= 1_048_576 || c >= 16_384 {
                return Err(format!("工作表 [{}] 公式坐标超出 XLSX 行列上限", sheet.name));
            }
            let in_rows = sheet.rows.get(r).and_then(|rw| rw.get(c)).is_some();
            if !in_rows {
                ws.write(r as u32, c as u16, Formula::new(formula_str))
                    .map_err(|e| format!("写入公式 {} 失败: {e}", col_to_excel_name(c)))?;
            }
        }

        for m in &sheet.merges {
            if m.r0 > m.r1 || m.c0 > m.c1 || m.r1 >= 1_048_576 || m.c1 >= 16_384 {
                return Err(format!("工作表 [{}] 存在无效或超出 XLSX 上限的合并区域", sheet.name));
            }
            let cell = sheet.rows.get(m.r0).and_then(|rw| rw.get(m.c0));
            let text = cell.map(|x| x.text.as_str()).unwrap_or("");
            let fmt = cell
                .and_then(|x| compiled_formats.get(x.style_idx as usize))
                .or_else(|| compiled_formats.first())
                .unwrap_or(&fallback_format);
            // merge_range() 只能写入字符串，会覆盖此前按原类型写入的左上角单元格。
            // 先建立合并区域，再按原始单元格类型重写锚点，避免数字/日期/布尔值/公式被转成文本。
            ws.merge_range(
                m.r0 as u32,
                m.c0 as u16,
                m.r1 as u32,
                m.c1 as u16,
                "",
                fmt,
            )
            .map_err(|e| format!("写入工作表 [{}] 合并区域失败: {e}", sheet.name))?;

            if let Some(formula_str) = sheet.formulas.get(&(m.r0, m.c0)) {
                let mut formula = Formula::new(formula_str);
                if !text.is_empty() {
                    formula = formula.set_result(text);
                }
                ws.write_with_format(m.r0 as u32, m.c0 as u16, formula, fmt)
                    .map_err(|e| format!("写入合并区域公式失败: {e}"))?;
            } else if let Some(anchor) = cell {
                match anchor.kind {
                    CellKind::Empty => {}
                    CellKind::Text | CellKind::Error => {
                        ws.write_with_format(m.r0 as u32, m.c0 as u16, text, fmt)
                            .map_err(|e| format!("写入合并区域文本失败: {e}"))?;
                    }
                    CellKind::Number => {
                        if let Ok(number) = text.trim().parse::<f64>() {
                            ws.write_with_format(m.r0 as u32, m.c0 as u16, number, fmt)
                                .map_err(|e| format!("写入合并区域数字失败: {e}"))?;
                        } else {
                            ws.write_with_format(m.r0 as u32, m.c0 as u16, text, fmt)
                                .map_err(|e| format!("写入合并区域文本失败: {e}"))?;
                        }
                    }
                    CellKind::Bool => {
                        let value = text.eq_ignore_ascii_case("true");
                        ws.write_with_format(m.r0 as u32, m.c0 as u16, value, fmt)
                            .map_err(|e| format!("写入合并区域布尔值失败: {e}"))?;
                    }
                    CellKind::Date => {
                        if let Some(serial) = anchor.date_serial {
                            if let Ok(datetime) = ExcelDateTime::from_serial_datetime(serial) {
                                let has_number_format = sheet
                                    .styles
                                    .get(anchor.style_idx as usize)
                                    .and_then(|style| style.num_fmt.as_ref())
                                    .is_some();
                                let date_format = if has_number_format {
                                    fmt.clone()
                                } else {
                                    fmt.clone().set_num_format("yyyy-mm-dd")
                                };
                                ws.write_with_format(
                                    m.r0 as u32,
                                    m.c0 as u16,
                                    &datetime,
                                    &date_format,
                                )
                                .map_err(|e| format!("写入合并区域日期失败: {e}"))?;
                            } else {
                                ws.write_with_format(m.r0 as u32, m.c0 as u16, text, fmt)
                                    .map_err(|e| format!("写入合并区域日期文本失败: {e}"))?;
                            }
                        } else {
                            ws.write_with_format(m.r0 as u32, m.c0 as u16, text, fmt)
                                .map_err(|e| format!("写入合并区域日期文本失败: {e}"))?;
                        }
                    }
                }
            }

            // merge_range() 会将合并区域格式统一为锚点格式；恢复区域内每个单元格
            // 原有的格式，尤其是分别存放在四周边缘单元格上的边框。
            for r in m.r0..=m.r1 {
                for c in m.c0..=m.c1 {
                    let style_idx = sheet
                        .rows
                        .get(r)
                        .and_then(|row| row.get(c))
                        .map(|cell| cell.style_idx)
                        .unwrap_or(0);
                    let cell_fmt = compiled_formats
                        .get(style_idx as usize)
                        .or_else(|| compiled_formats.first())
                        .unwrap_or(&fallback_format);
                    ws.set_cell_format(r as u32, c as u16, cell_fmt)
                        .map_err(|e| format!("恢复合并区域单元格样式失败: {e}"))?;
                }
            }
        }
    }

    // 命名区域必须在保存前写入；工作表级名称通过“工作表名!名称”指定作用域。
    for defined_name in &wb.risk_info.defined_names {
        if defined_name.name.trim().is_empty() || defined_name.formula.trim().is_empty() {
            return Err(format!(
                "命名区域 [{}] 缺少名称或引用公式，已取消保存以避免静默丢失",
                defined_name.name
            ));
        }
        let scoped_name = if let Some(sheet_idx) = defined_name.local_sheet_id {
            let sheet_name = written_names.get(sheet_idx).ok_or_else(|| {
                format!(
                    "命名区域 [{}] 引用了不存在的工作表索引 {}",
                    defined_name.name, sheet_idx
                )
            })?;
            format!("'{}'!{}", sheet_name.replace('\'', "''"), defined_name.name)
        } else {
            defined_name.name.clone()
        };
        let formula = if defined_name.formula.trim_start().starts_with('=') {
            defined_name.formula.clone()
        } else {
            format!("={}", defined_name.formula)
        };
        out_wb
            .define_name(scoped_name, &formula)
            .map_err(|e| format!("写入命名区域 [{}] 失败: {e}", defined_name.name))?;
    }

    // 1. 写入临时文件
    out_wb
        .save(&tmp_path)
        .map_err(|e| format!("写入临时文件失败: {e}"))?;

    // 2. 恢复原始筛选条件/排序状态，再重读校验临时文件完整性。
    restore_auto_filter_xml(&tmp_path, &wb.sheets)?;
    verify_saved_xlsx(&tmp_path, wb, &written_names)?;

    // 3. 若目标已存在且需要备份，先生成 .bak 备份
    if backup_first && path.exists() {
        let mut bak = path.as_os_str().to_os_string();
        bak.push(".bak");
        let bak_path = PathBuf::from(bak);
        std::fs::copy(path, &bak_path)
            .map_err(|e| format!("创建原文件备份 (.bak) 失败，已中止覆盖: {e}"))?;
    }

    // 4. 通过同目录改名替换；不再使用可能部分覆盖目标文件的 copy() 降级路径。
    replace_file_safely(&tmp_path, path, false)?;
    drop(guard);
    Ok(())
}

pub fn save_delimited_csv_safe(sheet: &SheetData, path: &Path) -> Result<(), String> {
    let parent = path
        .parent()
        .filter(|p| !p.as_os_str().is_empty())
        .unwrap_or_else(|| Path::new("."));
    let ts = std::time::SystemTime::now()
        .duration_since(std::time::UNIX_EPOCH)
        .map(|d| d.as_nanos())
        .unwrap_or(0);
    let tmp_path = parent.join(format!(".wps_csv_tmp_{}_{}.csv", std::process::id(), ts));
    let guard = TempFileGuard(tmp_path.clone());

    {
        let mut file =
            File::create(&tmp_path).map_err(|e| format!("创建临时 CSV 文件失败: {e}"))?;
        file.write_all(b"\xEF\xBB\xBF")
            .map_err(|e| format!("写入 BOM 失败: {e}"))?;
        let mut wtr = csv::Writer::from_writer(file);
        for row in &sheet.rows {
            let fields: Vec<&str> = row.iter().map(|c| c.text.as_str()).collect();
            wtr.write_record(&fields)
                .map_err(|e| format!("写入 CSV 行失败: {e}"))?;
        }
        wtr.flush().map_err(|e| format!("刷新 CSV 失败: {e}"))?;
    }

    replace_file_safely(&tmp_path, path, false)?;
    drop(guard);
    Ok(())
}

#[cfg(test)]
mod tests {
    #[test]
    fn sheet_name_sanitizer_preserves_leading_and_trailing_spaces() {
        let mut used = HashSet::new();
        let name = sanitize_unique_sheet_name("工作表名称 ", 0, &mut used);
        assert_eq!(name, "工作表名称 ");
    }


    use super::*;
    static TEST_TEMP_COUNTER: AtomicU64 = AtomicU64::new(0);

    fn temp_test_path(name: &str) -> PathBuf {
        let ts = std::time::SystemTime::now()
            .duration_since(std::time::UNIX_EPOCH)
            .unwrap()
            .as_nanos();
        let sequence = TEST_TEMP_COUNTER.fetch_add(1, Ordering::Relaxed);
        std::env::temp_dir().join(format!(
            "wps_test_{}_{}_{}_{}",
            std::process::id(),
            ts,
            sequence,
            name
        ))
    }

    #[test]
    fn test_freeze_panes_roundtrip_rows_columns_and_both() {
        let path = temp_test_path("freeze_panes_roundtrip.xlsx");
        let cases = [
            ("冻结首行", 1usize, 0usize),
            ("冻结首列", 0usize, 1usize),
            ("同时冻结首行首列", 1usize, 1usize),
        ];
        let sheets: Vec<SheetData> = cases
            .iter()
            .map(|(name, rows, cols)| SheetData {
                name: (*name).to_string(),
                rows: vec![vec![CellValue::infer_from_text("测试".to_string())]],
                freeze_rows_hint: *rows,
                freeze_cols_hint: *cols,
                col_count: 1,
                ..Default::default()
            })
            .collect();
        let workbook = WorkbookData {
            file_name: "freeze_panes_roundtrip.xlsx".to_string(),
            source_format: SourceFormat::Xlsx,
            risk_info: WorkbookRiskInfo::default(),
            sheets,
        };
        let layouts: Vec<SheetLayoutState> = workbook
            .sheets
            .iter()
            .map(SheetLayoutState::from_sheet)
            .collect();

        save_workbook_xlsx_safe(&workbook, &layouts, &path, false).unwrap();
        let reopened = load_spreadsheet(&path).unwrap();
        assert_eq!(reopened.sheets.len(), cases.len());
        for (sheet, (name, expected_rows, expected_cols)) in reopened.sheets.iter().zip(cases) {
            assert_eq!(sheet.name, name);
            assert_eq!(sheet.freeze_rows_hint, expected_rows, "{}", name);
            assert_eq!(sheet.freeze_cols_hint, expected_cols, "{}", name);
        }
        let _ = std::fs::remove_file(&path);
    }

    #[test]
    fn test_1904_date_serial_is_normalized_for_xlsx_output() {
        let date = CellValue {
            text: "1905-03-24".to_string(),
            kind: CellKind::Date,
            style_idx: 0,
            date_serial: Some(normalize_date_serial(448.0, true)),
        };
        assert_eq!(date.date_serial, Some(1910.0));
        let wb = WorkbookData {
            file_name: "date1904.xlsx".to_string(),
            source_format: SourceFormat::Xlsx,
            risk_info: WorkbookRiskInfo::default(),
            sheets: vec![SheetData {
                rows: vec![vec![date]],
                col_count: 1,
                ..Default::default()
            }],
        };
        let out = temp_test_path("date1904_roundtrip.xlsx");
        let layouts = vec![SheetLayoutState::from_sheet(&wb.sheets[0])];
        save_workbook_xlsx_safe(&wb, &layouts, &out, false).unwrap();
        let reopened = load_spreadsheet(&out).unwrap();
        assert_eq!(reopened.sheets[0].rows[0][0].text, "1905-03-24");
        assert_eq!(reopened.sheets[0].rows[0][0].date_serial, Some(1910.0));
        let _ = std::fs::remove_file(&out);
    }

    #[test]
    fn test_auto_filter_range_parse_and_xlsx_roundtrip() {
        assert_eq!(
            parse_auto_filter_range("$B$3:$F$28"),
            Some(AutoFilterRange { r0: 2, c0: 1, r1: 27, c1: 5 })
        );
        assert_eq!(parse_auto_filter_range("F28:B3"), None);
        assert_eq!(parse_auto_filter_range("A0:B3"), None);

        let path = temp_test_path("autofilter_roundtrip.xlsx");
        let mut sheet = SheetData {
            name: "筛选".to_string(),
            rows: vec![vec![CellValue::infer_from_text("编号".to_string())]],
            col_count: 5,
            auto_filter_range: Some(AutoFilterRange {
                r0: 0, c0: 0, r1: 20, c1: 4,
            }),
            ..Default::default()
        };
        sheet.rows[0][0].text = "编号".to_string();
        let workbook = WorkbookData {
            file_name: "autofilter_roundtrip.xlsx".to_string(),
            source_format: SourceFormat::Xlsx,
            risk_info: WorkbookRiskInfo::default(),
            sheets: vec![sheet],
        };
        let layouts = vec![SheetLayoutState::from_sheet(&workbook.sheets[0])];
        save_workbook_xlsx_safe(&workbook, &layouts, &path, false).unwrap();

        let loaded = load_spreadsheet(&path).unwrap();
        assert_eq!(
            loaded.sheets[0].auto_filter_range,
            Some(AutoFilterRange { r0: 0, c0: 0, r1: 20, c1: 4 })
        );
        let _ = std::fs::remove_file(&path);
    }

    #[test]
    fn test_auto_filter_conditions_and_sort_state_roundtrip() {
        let path = temp_test_path("autofilter_conditions_roundtrip.xlsx");
        let raw_filter = r#"<autoFilter ref="A1:B3"><filterColumn colId="0"><filters blank="0"><filter val="A"/><filter val="B"/></filters></filterColumn><sortState ref="A2:B3"><sortCondition ref="A2:A3" descending="1"/></sortState></autoFilter>"#;
        let sheet = SheetData {
            name: "筛选条件".to_string(),
            rows: vec![
                vec![CellValue::infer_from_text("类别".to_string()), CellValue::infer_from_text("数值".to_string())],
                vec![CellValue::infer_from_text("A".to_string()), CellValue::infer_from_text("1".to_string())],
                vec![CellValue::infer_from_text("B".to_string()), CellValue::infer_from_text("2".to_string())],
            ],
            col_count: 2,
            auto_filter_range: Some(AutoFilterRange { r0: 0, c0: 0, r1: 2, c1: 1 }),
            auto_filter_xml: Some(raw_filter.to_string()),
            ..Default::default()
        };
        let workbook = WorkbookData {
            file_name: "autofilter_conditions_roundtrip.xlsx".to_string(),
            source_format: SourceFormat::Xlsx,
            risk_info: WorkbookRiskInfo::default(),
            sheets: vec![sheet],
        };
        let layouts = vec![SheetLayoutState::from_sheet(&workbook.sheets[0])];
        save_workbook_xlsx_safe(&workbook, &layouts, &path, false).unwrap();

        let file = File::open(&path).unwrap();
        let mut archive = ZipArchive::new(file).unwrap();
        let mut xml = String::new();
        archive.by_name("xl/worksheets/sheet1.xml").unwrap().read_to_string(&mut xml).unwrap();
        assert!(xml.contains("<filterColumn colId=\"0\">"));
        assert!(xml.contains("<filter val=\"A\""));
        assert!(xml.contains("<filter val=\"B\""));
        assert!(xml.contains("<sortState ref=\"A2:B3\">"));
        assert!(xml.contains("<sortCondition ref=\"A2:A3\" descending=\"1\""));

        let loaded = load_spreadsheet(&path).unwrap();
        assert_eq!(loaded.sheets[0].auto_filter_xml.as_deref(), Some(raw_filter));
        let _ = std::fs::remove_file(&path);
    }

    #[test]
    fn test_merged_cell_perimeter_styles_survive_xlsx_roundtrip() {
        let path = temp_test_path("merged_perimeter_styles.xlsx");
        let styles = vec![
            CellStyle::default(),
            CellStyle {
                bold: true,
                bg_color: Some([255, 242, 204]),
                border_top: BorderEdge {
                    style: BorderStyle::Thin,
                    color: Some([220, 0, 0]),
                },
                border_left: BorderEdge {
                    style: BorderStyle::Medium,
                    color: Some([0, 80, 220]),
                },
                ..Default::default()
            },
            CellStyle {
                border_top: BorderEdge {
                    style: BorderStyle::Double,
                    color: Some([0, 150, 0]),
                },
                ..Default::default()
            },
            CellStyle {
                border_bottom: BorderEdge {
                    style: BorderStyle::Dashed,
                    color: Some([160, 0, 160]),
                },
                ..Default::default()
            },
            CellStyle {
                border_bottom: BorderEdge {
                    style: BorderStyle::Thick,
                    color: Some([30, 30, 30]),
                },
                border_right: BorderEdge {
                    style: BorderStyle::Dotted,
                    color: Some([90, 90, 90]),
                },
                ..Default::default()
            },
        ];
        let mut sheet = SheetData {
            name: "合并边框".to_string(),
            rows: vec![
                vec![
                    CellValue {
                        text: "合并标题".to_string(),
                        kind: CellKind::Text,
                        style_idx: 1,
                        date_serial: None,
                    },
                    CellValue {
                        style_idx: 2,
                        ..Default::default()
                    },
                ],
                vec![
                    CellValue {
                        style_idx: 3,
                        ..Default::default()
                    },
                    CellValue {
                        style_idx: 4,
                        ..Default::default()
                    },
                ],
            ],
            merges: vec![MergeRange {
                r0: 0,
                c0: 0,
                r1: 1,
                c1: 1,
            }],
            styles,
            col_count: 2,
            ..Default::default()
        };
        sheet.rebuild_merge_map();
        let workbook = WorkbookData {
            file_name: "merged_perimeter_styles.xlsx".to_string(),
            source_format: SourceFormat::Xlsx,
            risk_info: WorkbookRiskInfo::default(),
            sheets: vec![sheet],
        };
        let layouts = vec![SheetLayoutState::from_sheet(&workbook.sheets[0])];

        save_workbook_xlsx_safe(&workbook, &layouts, &path, false).unwrap();
        let loaded = load_spreadsheet(&path).unwrap();
        let sheet = &loaded.sheets[0];

        let top_left = sheet.style_of(sheet.rows[0][0].style_idx);
        assert!(top_left.bold);
        assert_eq!(top_left.bg_color, Some([255, 242, 204]));
        assert_eq!(top_left.border_top.style, BorderStyle::Thin);
        assert_eq!(top_left.border_left.style, BorderStyle::Medium);

        let top_right = sheet.style_of(sheet.rows[0][1].style_idx);
        assert_eq!(top_right.border_top.style, BorderStyle::Double);
        let bottom_left = sheet.style_of(sheet.rows[1][0].style_idx);
        assert_eq!(bottom_left.border_bottom.style, BorderStyle::Dashed);
        let bottom_right = sheet.style_of(sheet.rows[1][1].style_idx);
        assert_eq!(bottom_right.border_bottom.style, BorderStyle::Thick);
        assert_eq!(bottom_right.border_right.style, BorderStyle::Dotted);

        let _ = std::fs::remove_file(&path);
    }

    #[test]
    fn test_merged_numeric_anchor_preserves_value_type_on_save() {
        let mut sheet = SheetData::default();
        sheet.name = "审批表".to_string();
        sheet.col_count = 2;
        sheet.rows.resize_with(7, Vec::new);
        sheet.rows[6] = vec![
            CellValue {
                text: "42".to_string(),
                kind: CellKind::Number,
                style_idx: 0,
                date_serial: None,
            },
            CellValue::default(),
        ];
        sheet.merges.push(MergeRange {
            r0: 6,
            c0: 0,
            r1: 6,
            c1: 1,
        });
        sheet.rebuild_merge_map();

        let workbook = WorkbookData {
            file_name: "merged_numeric.xlsx".to_string(),
            source_format: SourceFormat::Xlsx,
            risk_info: WorkbookRiskInfo::default(),
            sheets: vec![sheet],
        };
        let path = temp_test_path("merged_numeric_anchor.xlsx");
        let layouts = vec![SheetLayoutState::from_sheet(&workbook.sheets[0])];

        save_workbook_xlsx_safe(&workbook, &layouts, &path, false).unwrap();

        let reopened = load_spreadsheet(&path).unwrap();
        let anchor = &reopened.sheets[0].rows[6][0];
        assert_eq!(anchor.kind, CellKind::Number);
        assert_eq!(anchor.text, "42");
        let _ = std::fs::remove_file(&path);
    }

    #[test]
    fn test_non_a1_used_range_keeps_absolute_coordinates() {
        let path = temp_test_path("offset_range.xlsx");
        let mut wb = Workbook::new();
        let ws = wb.add_worksheet();
        ws.write_string(1, 1, "B2-value").unwrap();
        ws.write_formula(3, 3, Formula::new("=B2")).unwrap();
        wb.save(&path).unwrap();

        let loaded = load_spreadsheet(&path).unwrap();
        let sheet = &loaded.sheets[0];
        assert_eq!(sheet.rows.get(1).and_then(|row| row.get(1)).map(|c| c.text.as_str()), Some("B2-value"));
        assert_eq!(sheet.formulas.get(&(3, 3)).map(String::as_str), Some("=B2"));
        assert_eq!(sheet.col_count, 4);
        let _ = std::fs::remove_file(&path);
    }

    #[test]
    fn test_incomplete_ooxml_scan_forces_safe_save_as() {
        let mut risk = WorkbookRiskInfo::default();
        risk.metadata_scan_incomplete = true;
        assert!(risk.requires_safe_save_as(SourceFormat::Xlsx));
        assert!(risk.loss_warnings(SourceFormat::Xlsx).iter().any(|w| w.contains("扫描不完整")));
    }

    #[test]
    fn test_unsupported_ooxml_parts_force_safe_save_as() {
        let mut risk = WorkbookRiskInfo::default();
        risk.has_unsupported_parts = true;
        assert!(risk.requires_safe_save_as(SourceFormat::Xlsx));
        assert!(risk.loss_warnings(SourceFormat::Xlsx).iter().any(|w| w.contains("无法完整保留")));
    }

    #[test]
    fn test_float_precision_and_csv_leading_zero_identifiers() {
        let value = convert_cell(&Data::Float(0.123456789012345), false);
        assert_eq!(value.text, "0.123456789012345");

        let csv_path = temp_test_path("leading_zero.csv");
        std::fs::write(&csv_path, "code,amount\n00123,12.5\n-0042,8\n").unwrap();
        let wb = load_spreadsheet(&csv_path).unwrap();
        assert_eq!(wb.sheets[0].rows[1][0].text, "00123");
        assert_eq!(wb.sheets[0].rows[1][0].kind, CellKind::Text);
        assert_eq!(wb.sheets[0].rows[2][0].text, "-0042");
        assert_eq!(wb.sheets[0].rows[2][0].kind, CellKind::Text);
        assert_eq!(wb.sheets[0].rows[1][1].kind, CellKind::Number);
        let _ = std::fs::remove_file(&csv_path);
    }

    #[test]
    fn test_tsv_and_gb18030_csv_loading() {
        // 1. TSV 制表符加载
        let tsv_path = temp_test_path("sample.tsv");
        std::fs::write(&tsv_path, "姓名\t部门\t分数\n张三\t研发\t98.5\n").unwrap();
        let wb = load_spreadsheet(&tsv_path).unwrap();
        assert_eq!(wb.source_format, SourceFormat::Tsv);
        assert_eq!(wb.sheets[0].rows[1][0].text, "张三");
        assert_eq!(wb.sheets[0].rows[1][2].kind, CellKind::Number);
        let _ = std::fs::remove_file(&tsv_path);

        // 2. GB18030 中文 CSV 无乱码加载
        let gbk_path = temp_test_path("gbk.csv");
        let (encoded, _, _) = GB18030.encode("科目,金额\n差旅费,1234.5\n");
        std::fs::write(&gbk_path, encoded.as_ref()).unwrap();
        let wb2 = load_spreadsheet(&gbk_path).unwrap();
        assert_eq!(wb2.source_format, SourceFormat::Csv);
        assert_eq!(wb2.sheets[0].rows[0][0].text, "科目");
        assert_eq!(wb2.sheets[0].rows[1][0].text, "差旅费");
        let _ = std::fs::remove_file(&gbk_path);
    }

    #[test]
    fn test_roundtrip_safe_save_preserves_data_styles_merges_dates_and_hidden_sheet() {
        let out_path = temp_test_path("roundtrip.xlsx");
        let mut style_pct = CellStyle::default();
        style_pct.bold = true;
        style_pct.bg_color = Some([220, 240, 230]);
        style_pct.font_color = Some([20, 90, 40]);
        style_pct.num_fmt = Some("0.00%".to_string());
        style_pct.border_bottom = BorderEdge {
            style: BorderStyle::Thin,
            color: Some([0, 0, 0]),
        };

        let mut sheet1 = SheetData {
            name: "销售汇总/2026:Q1".to_string(),
            hidden: false,
            rows: vec![
                vec![
                    CellValue {
                        text: "项目".to_string(),
                        kind: CellKind::Text,
                        style_idx: 1,
                        date_serial: None,
                    },
                    CellValue::default(),
                ],
                vec![
                    CellValue {
                        text: "增长率".to_string(),
                        kind: CellKind::Text,
                        style_idx: 0,
                        date_serial: None,
                    },
                    CellValue {
                        text: "0.256".to_string(),
                        kind: CellKind::Number,
                        style_idx: 1,
                        date_serial: None,
                    },
                ],
                vec![
                    CellValue {
                        text: "2026-12-13".to_string(),
                        kind: CellKind::Date,
                        style_idx: 0,
                        date_serial: Some(46369.0),
                    },
                    CellValue {
                        text: "0.256".to_string(),
                        kind: CellKind::Number,
                        style_idx: 0,
                        date_serial: None,
                    },
                ],
            ],
            formulas: HashMap::from([((2, 1), "=B2".to_string())]),
            merges: vec![MergeRange {
                r0: 0,
                c0: 0,
                r1: 0,
                c1: 1,
            }],
            auto_filter_range: None,
            auto_filter_xml: None,
            merge_map: HashMap::new(),
            styles: vec![CellStyle::default(), style_pct],
            col_widths_hint: HashMap::new(),
            row_heights_hint: HashMap::new(),
            hidden_rows_hint: HashSet::new(),
            hidden_cols_hint: HashSet::new(),
            freeze_rows_hint: 0,
            freeze_cols_hint: 0,
            col_count: 2,
        };
        sheet1.hidden_rows_hint.insert(1);
        sheet1.hidden_cols_hint.insert(1);
        sheet1.rebuild_merge_map();

        let sheet2 = SheetData {
            name: "销售汇总/2026:Q1".to_string(), // 故意同名测试防重名崩溃
            hidden: true,
            rows: vec![vec![CellValue::infer_from_text("隐藏表数据".to_string())]],
            col_count: 1,
            ..Default::default()
        };

        let wb = WorkbookData {
            file_name: "roundtrip.xlsx".to_string(),
            source_format: SourceFormat::Xlsx,
            risk_info: WorkbookRiskInfo::default(),
            sheets: vec![sheet1, sheet2],
        };
        let layouts = vec![
            SheetLayoutState::from_sheet(&wb.sheets[0]),
            SheetLayoutState::from_sheet(&wb.sheets[1]),
        ];

        save_workbook_xlsx_safe(&wb, &layouts, &out_path, false).unwrap();
        let reloaded = load_spreadsheet(&out_path).unwrap();

        assert_eq!(reloaded.source_format, SourceFormat::Xlsx);
        assert_eq!(reloaded.sheets.len(), 2);
        assert_eq!(reloaded.sheets[0].name, "销售汇总2026Q1");
        assert_eq!(reloaded.sheets[1].name, "销售汇总2026Q1_2");
        assert!(!reloaded.sheets[0].hidden);
        assert!(reloaded.sheets[1].hidden);
        assert_eq!(reloaded.risk_info.hidden_sheets_count, 1);
        // 隐藏行列必须在 XLSX 导入、导出往返后仍然保留。
        assert!(reloaded.sheets[0].hidden_rows_hint.contains(&1));
        assert!(reloaded.sheets[0].hidden_cols_hint.contains(&1));

        // 验证合并单元格与公式及缓存保留
        assert_eq!(reloaded.sheets[0].merges.len(), 1);
        assert_eq!(
            reloaded.sheets[0].formulas.get(&(2, 1)).map(String::as_str),
            Some("=B2")
        );
        // 验证日期写回后重新读取依然识别为 Date 且保留序列号
        assert_eq!(reloaded.sheets[0].rows[2][0].kind, CellKind::Date);
        assert!(reloaded.sheets[0].rows[2][0].date_serial.is_some());
        // 验证样式 numFmt 0.00% 写回与重读
        let st_idx = reloaded.sheets[0].rows[1][1].style_idx;
        let st = reloaded.sheets[0].style_of(st_idx);
        assert!(st.bold);
        assert_eq!(st.num_fmt.as_deref(), Some("0.00%"));
        assert_eq!(st.bg_color, Some([220, 240, 230]));

        let _ = std::fs::remove_file(&out_path);
    }

    #[test]
    fn test_spoofed_et_extension_and_risk_detection() {
        // 先生成合法 xlsx，然后伪装后缀为 .et 并写入 vbaProject.bin / charts，检测是否识别为 Xlsm 与风险
        let base_path = temp_test_path("base.xlsx");
        let et_path = temp_test_path("spoofed.et");

        let mut wb = Workbook::new();
        let ws = wb.add_worksheet();
        ws.write_string(0, 0, "WPS兼容测试").unwrap();
        wb.save(&base_path).unwrap();

        // 复制 ZIP 条目并注入 xl/vbaProject.bin 和 xl/charts/chart1.xml
        {
            let src = File::open(&base_path).unwrap();
            let mut zin = ZipArchive::new(src).unwrap();
            let dst = File::create(&et_path).unwrap();
            let mut zout = ZipWriter::new(dst);
            for i in 0..zin.len() {
                let mut entry = zin.by_index(i).unwrap();
                let name = entry.name().unwrap().to_string();
                let mut data = Vec::new();
                entry.read_to_end(&mut data).unwrap();
                zout.start_file(name, SimpleFileOptions::default()).unwrap();
                zout.write_all(&data).unwrap();
            }
            zout.start_file("xl/vbaProject.bin", SimpleFileOptions::default())
                .unwrap();
            zout.write_all(b"dummy-vba").unwrap();
            zout.start_file("xl/charts/chart1.xml", SimpleFileOptions::default())
                .unwrap();
            zout.write_all(b"<chartSpace/>").unwrap();
            zout.finish().unwrap();
        }

        let loaded = load_spreadsheet(&et_path).unwrap();
        assert_eq!(loaded.source_format, SourceFormat::Xlsm);
        assert!(loaded.risk_info.has_macros);
        assert!(loaded.risk_info.has_charts);
        assert!(loaded.risk_info.requires_safe_save_as(loaded.source_format));
        assert_eq!(loaded.sheets[0].rows[0][0].text, "WPS兼容测试");

        let _ = std::fs::remove_file(&base_path);
        let _ = std::fs::remove_file(&et_path);
    }

    #[test]
    fn test_corrupted_file_and_backup_protection() {
        let bad_path = temp_test_path("corrupted.xlsx");
        std::fs::write(&bad_path, b"PK\x03\x04broken_zip_payload_12345").unwrap();
        let err = load_spreadsheet(&bad_path).err().unwrap();
        assert!(!err.is_empty());
        let _ = std::fs::remove_file(&bad_path);

        // 验证备份保存生成 .bak 且原内容在 .bak 中完好
        let target = temp_test_path("backup_target.xlsx");
        let bak_path = PathBuf::from(format!("{}.bak", target.to_string_lossy()));

        let wb1 = WorkbookData {
            file_name: "backup_target.xlsx".to_string(),
            source_format: SourceFormat::Xlsx,
            risk_info: WorkbookRiskInfo::default(),
            sheets: vec![SheetData {
                name: "S1".to_string(),
                rows: vec![vec![CellValue::infer_from_text("旧版本".to_string())]],
                col_count: 1,
                ..Default::default()
            }],
        };
        let layouts1 = vec![SheetLayoutState::from_sheet(&wb1.sheets[0])];
        save_workbook_xlsx_safe(&wb1, &layouts1, &target, false).unwrap();

        let mut wb2 = wb1.clone();
        wb2.sheets[0].rows[0][0] = CellValue::infer_from_text("新版本".to_string());
        save_workbook_xlsx_safe(&wb2, &layouts1, &target, true).unwrap();

        assert!(bak_path.exists());
        let check_bak = load_spreadsheet(&bak_path).unwrap();
        let check_new = load_spreadsheet(&target).unwrap();
        assert_eq!(check_bak.sheets[0].rows[0][0].text, "旧版本");
        assert_eq!(check_new.sheets[0].rows[0][0].text, "新版本");

        let _ = std::fs::remove_file(&target);
        let _ = std::fs::remove_file(&bak_path);
    }
    #[test]
    fn defined_names_global_and_local_roundtrip() {
        let source = temp_test_path("defined_names_source.xlsx");
        let target = temp_test_path("defined_names_roundtrip.xlsx");
        let mut source_wb = Workbook::new();
        source_wb.add_worksheet().set_name("Data").unwrap();
        source_wb.define_name("TaxRate", "=0.05").unwrap();
        source_wb
            .define_name("Data!Sales", "=Data!$A$1:$A$2")
            .unwrap();
        source_wb.define_name("Label", "=\"A&B\"").unwrap();
        source_wb.save(&source).unwrap();

        let loaded = load_spreadsheet(&source).unwrap();
        assert_eq!(loaded.risk_info.defined_names_count, 3);
        assert_eq!(loaded.risk_info.defined_names.len(), 3);
        assert!(loaded.risk_info.defined_names.iter().any(|name| {
            name.name == "TaxRate" && name.local_sheet_id.is_none() && name.formula == "0.05"
        }));
        assert!(loaded.risk_info.defined_names.iter().any(|name| {
            name.name == "Sales" && name.local_sheet_id == Some(0)
        }));
        assert!(loaded.risk_info.defined_names.iter().any(|name| {
            name.name == "Label" && name.formula == "\"A&B\""
        }));

        let layouts = vec![SheetLayoutState::from_sheet(&loaded.sheets[0])];
        save_workbook_xlsx_safe(&loaded, &layouts, &target, false).unwrap();

        let mut archive = ZipArchive::new(File::open(&target).unwrap()).unwrap();
        let meta = parse_workbook_xml_meta(&mut archive);
        assert_eq!(meta.defined_names_count, 3);
        assert!(meta.defined_names.iter().any(|name| {
            name.name == "TaxRate" && name.local_sheet_id.is_none() && name.formula == "0.05"
        }));
        assert!(meta.defined_names.iter().any(|name| {
            name.name == "Sales" && name.local_sheet_id == Some(0)
        }));
        assert!(meta.defined_names.iter().any(|name| {
            name.name == "Label" && name.formula == "\"A&B\""
        }));

        let _ = std::fs::remove_file(&source);
        let _ = std::fs::remove_file(&target);
    }

}


#[cfg(test)]
mod biff8_style_tests {
    use super::*;

    fn append_record(stream: &mut Vec<u8>, record_id: u16, payload: &[u8]) -> usize {
        let start = stream.len();
        stream.extend_from_slice(&record_id.to_le_bytes());
        stream.extend_from_slice(&(payload.len() as u16).to_le_bytes());
        stream.extend_from_slice(payload);
        start
    }

    fn synthetic_biff8_stream() -> Vec<u8> {
        let mut stream = Vec::new();
        append_record(&mut stream, 0x0809, &[0; 16]);

        let mut font = vec![0; 16];
        font[0..2].copy_from_slice(&220u16.to_le_bytes());
        font[2..4].copy_from_slice(&2u16.to_le_bytes()); // italic
        font[4..6].copy_from_slice(&2u16.to_le_bytes()); // red font
        font[6..8].copy_from_slice(&700u16.to_le_bytes()); // bold
        font[14] = 0; // empty font name
        font[15] = 1; // compressed Unicode string
        append_record(&mut stream, 0x0031, &font);

        let mut xf = vec![0; 20];
        xf[0..2].copy_from_slice(&0u16.to_le_bytes()); // font index
        xf[2..4].copy_from_slice(&14u16.to_le_bytes()); // date format
        xf[6] = 0x1A; // centered, wrapped, vertically centered
        let border1 = 1u32 | (1 << 8) | (1 << 12) | (3 << 16);
        xf[10..14].copy_from_slice(&border1.to_le_bytes());
        let border2 = 3u32 | (3 << 7) | (1 << 26); // top/bottom red, solid fill
        xf[14..18].copy_from_slice(&border2.to_le_bytes());
        xf[18..20].copy_from_slice(&5u16.to_le_bytes()); // yellow fill
        append_record(&mut stream, 0x00E0, &xf);

        let mut boundsheet = vec![0; 8];
        boundsheet[6] = 1; // one character
        boundsheet[7] = 1; // UTF-16LE
        boundsheet.extend_from_slice(&(b'S' as u16).to_le_bytes());
        let boundsheet_start = append_record(&mut stream, 0x0085, &boundsheet);
        append_record(&mut stream, 0x000A, &[]);

        let sheet_offset = stream.len() as u32;
        stream[boundsheet_start + 4..boundsheet_start + 8]
            .copy_from_slice(&sheet_offset.to_le_bytes());

        append_record(&mut stream, 0x0809, &[0; 16]);
        let mut number = vec![0; 14];
        number[0..2].copy_from_slice(&0u16.to_le_bytes());
        number[2..4].copy_from_slice(&0u16.to_le_bytes());
        number[4..6].copy_from_slice(&0u16.to_le_bytes());
        append_record(&mut stream, 0x0203, &number);

        // MULRK: row 0, first column 1, one (XF, RK) pair, last column 1.
        let mut mulrk = Vec::new();
        mulrk.extend_from_slice(&0u16.to_le_bytes());
        mulrk.extend_from_slice(&1u16.to_le_bytes());
        mulrk.extend_from_slice(&0u16.to_le_bytes());
        mulrk.extend_from_slice(&0u32.to_le_bytes());
        mulrk.extend_from_slice(&1u16.to_le_bytes());
        append_record(&mut stream, 0x00BD, &mulrk);
        append_record(&mut stream, 0x000A, &[]);
        stream
    }

    #[test]
    fn parses_biff8_font_fill_border_alignment_and_cell_xfs() {
        let stream = synthetic_biff8_stream();
        let parsed = parse_biff8_style_data(&stream).expect("synthetic BIFF8 style stream");
        assert_eq!(parsed.cells_by_sheet["S"].get(&(0, 0)), Some(&0));
        assert_eq!(parsed.cells_by_sheet["S"].get(&(0, 1)), Some(&0));

        let style_idx = parsed.xf_to_style_idx[0] as usize;
        let style = &parsed.styles[style_idx];
        assert!(style.bold);
        assert!(style.italic);
        assert_eq!(style.font_size, Some(11.0));
        assert_eq!(style.font_color, Some([255, 0, 0]));
        assert_eq!(style.bg_color, Some([255, 255, 0]));
        assert_eq!(style.h_align, HAlign::Center);
        assert_eq!(style.v_align, VAlign::Center);
        assert!(style.wrap_text);
        assert_eq!(style.num_fmt.as_deref(), Some("m/d/yy"));
        assert_eq!(style.border_left.style, BorderStyle::Thin);
        assert_eq!(style.border_top.style, BorderStyle::Thin);
        assert_eq!(style.border_bottom.style, BorderStyle::Thin);
    }

    #[test]
    fn decodes_biff8_compressed_unicode_as_latin1_codepoints() {
        assert_eq!(decode_biff8_chars(&[0xE9], 1, 0).as_deref(), Some("é"));
    }

    #[test]
    fn rejects_truncated_or_encrypted_biff_streams_without_panicking() {
        assert!(parse_biff8_style_data(&[0x09, 0x08, 0xFF]).is_none());
        let mut encrypted = Vec::new();
        append_record(&mut encrypted, 0x002F, &[0; 4]);
        assert!(parse_biff8_style_data(&encrypted).is_none());
    }
    #[test]
    fn reads_workbook_stream_from_ole2_compound_file() {
        let path = std::env::temp_dir().join(format!(
            "wps_sheet_viewer_biff_style_{}.et",
            std::process::id()
        ));
        let _ = std::fs::remove_file(&path);
        let stream_data = synthetic_biff8_stream();
        {
            let mut compound = cfb::create(&path).unwrap();
            let mut stream = compound.create_stream("/Workbook").unwrap();
            stream.write_all(&stream_data).unwrap();
        }
        let parsed = load_ole2_biff_style_data(&path).expect("BIFF style stream");
        assert_eq!(parsed.cells_by_sheet["S"].get(&(0, 0)), Some(&0));
        assert!(parsed.styles.len() > 1);
        let _ = std::fs::remove_file(&path);
    }

}
