use crate::model::{
    AutoFilterRange, BorderEdge, BorderStyle, CellKind, CellStyle, CellValue, DefinedName, ExternalSheetReference, ExternalWorkbookLink, HAlign, MergeRange, SheetData,
    SheetLayoutState, SourceFormat, VAlign, WorkbookData, WorkbookRiskInfo,
};
use crate::theme::{col_to_excel_name, parse_excel_coord};
use calamine::{open_workbook, Data, Dimensions, Ods, Reader, SheetVisible, Xls, Xlsb, Xlsx};
use encoding_rs::{GB18030, UTF_16BE, UTF_16LE};
use quick_xml::events::Event;
use quick_xml::Reader as XmlReader;
use quick_xml::XmlVersion;
use rust_xlsxwriter::{Color, ExcelDateTime, Format, FormatAlign, FormatBorder, FormatUnderline, Formula, Workbook};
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
    underline: bool,
    strikeout: bool,
    font_name: Option<String>,
    color_index: u16,
}

struct BiffStyleData {
    styles: Vec<CellStyle>,
    xf_to_style_idx: Vec<u32>,
    cells_by_sheet: HashMap<String, HashMap<(usize, usize), u16>>,
    row_heights_by_sheet: HashMap<String, HashMap<usize, f32>>,
    col_widths_by_sheet: HashMap<String, HashMap<usize, f32>>,
    hidden_cols_by_sheet: HashMap<String, HashSet<usize>>,
    hidden_rows_by_sheet: HashMap<String, HashSet<usize>>,
    row_styles_by_sheet: HashMap<String, HashMap<usize, (usize, usize, u16)>>,
    unresolvable_formula_cells_by_sheet: HashMap<String, HashSet<(usize, usize)>>,
    /// 上述无法解析的公式单元格在 BIFF FORMULA 记录中的缓存结果。
    cached_formula_values_by_sheet: HashMap<String, HashMap<(usize, usize), BiffCachedResult>>,
    has_external_supbooks: bool,
    external_workbook_links: Vec<ExternalWorkbookLink>,
    extern_sheet_refs: Vec<(u16, u16, u16)>,
    defined_name_scopes: Vec<(Option<usize>, bool, Option<String>)>,
    defined_names: Vec<DefinedName>,
    defined_name_record_count: usize,
    unresolved_defined_name_count: usize,
    freeze_panes_by_sheet: HashMap<String, (usize, usize)>,
    auto_filter_ranges_by_sheet: HashMap<String, AutoFilterRange>,
}

/// BIFF FORMULA 记录中缓存的公式结果。
#[derive(Clone, Copy, Debug, PartialEq)]
enum BiffCachedResult {
    Number(f64),
    Bool(bool),
    Error(&'static str),
    Empty,
}

/// 按 MS-XLS FormulaValue 结构解析缓存结果：
/// 末两字节为 0xFF 0xFF 时首字节是类型（0 字符串 / 1 布尔 / 2 错误 / 3 空），否则是 IEEE 双精度数值。
fn biff_formula_cached_result(payload: &[u8]) -> Option<BiffCachedResult> {
    let bytes = payload.get(6..14)?;
    if bytes[6] == 0xFF && bytes[7] == 0xFF {
        return match bytes[0] {
            1 => Some(BiffCachedResult::Bool(bytes[2] != 0)),
            2 => Some(BiffCachedResult::Error(biff_error_text(bytes[2]))),
            3 => Some(BiffCachedResult::Empty),
            _ => None,
        };
    }
    let value = f64::from_le_bytes(bytes.try_into().ok()?);
    value.is_finite().then_some(BiffCachedResult::Number(value))
}

/// BIFF 错误码对应的显示文本。
fn biff_error_text(code: u8) -> &'static str {
    match code {
        0x00 => "#NULL!",
        0x07 => "#DIV/0!",
        0x0F => "#VALUE!",
        0x1D => "#NAME?",
        0x24 => "#NUM!",
        0x2A => "#N/A",
        0x2B => "#GETTING_DATA",
        _ => "#REF!",
    }
}

/// 把缓存数值转成显示文本（整数不带小数点，其余最多保留 10 位并去掉尾随 0）。
fn format_plain_number(value: f64) -> String {
    if value.fract() == 0.0 && value.abs() < 1e15 {
        return format!("{}", value as i64);
    }
    let text = format!("{value:.10}");
    let trimmed = text.trim_end_matches('0').trim_end_matches('.');
    if trimmed.is_empty() {
        "0".to_string()
    } else {
        trimmed.to_string()
    }
}

/// 粗略判断数字格式是否属于日期/时间类型，用于把缓存数值还原成日期单元格。
fn looks_like_date_num_fmt(fmt: &str) -> bool {
    let lower = fmt.to_ascii_lowercase();
    let stripped: String = lower
        .chars()
        .filter(|c| !matches!(c, '"' | '[' | ']' | '\\'))
        .collect();
    if stripped.contains("general") {
        return false;
    }
    stripped.contains('y')
        || stripped.contains('d')
        || (stripped.contains('m') && (stripped.contains('/') || stripped.contains('-')))
        || (stripped.contains('h') && stripped.contains(':'))
}

/// 纯错误字面量公式（如 `=#REF!`）不是合法 Excel 公式，写回时会破坏文件，需按值写入。
pub(crate) fn is_error_literal_formula(formula: &str) -> bool {
    let body = formula.trim().trim_start_matches('=');
    matches!(
        body,
        "#REF!" | "#DIV/0!" | "#N/A" | "#VALUE!" | "#NAME?" | "#NUM!" | "#NULL!" | "#GETTING_DATA"
    )
}

fn biff_formula_has_unresolvable_xref(
    tokens: &[u8],
    extern_sheets: &[(u16, u16, u16)],
) -> bool {
    let mut offset = 0usize;
    while offset < tokens.len() {
        let token = tokens[offset];
        offset += 1;
        let base = if (0x40..=0x9F).contains(&token) {
            (token & 0x1F) | 0x20
        } else {
            token
        };

        let payload_len = match base {
            0x01 => 4, // PtgExp
            0x03..=0x16 => 0,
            0x17 => {
                if offset + 2 > tokens.len() {
                    return false;
                }
                let char_count = tokens[offset] as usize;
                let flags = tokens[offset + 1];
                2 + char_count * if flags & 0x01 != 0 { 2 } else { 1 }
            }
            0x18 => 5,
            0x19 => {
                if offset >= tokens.len() {
                    return false;
                }
                let attr = tokens[offset];
                match attr {
                    0x01 | 0x02 | 0x08 | 0x20 | 0x21 | 0x10 | 0x40 | 0x41 => 3,
                    0x04 => {
                        if offset + 3 > tokens.len() {
                            return false;
                        }
                        3 + 2 * (u16::from_le_bytes([tokens[offset + 1], tokens[offset + 2]]) as usize + 1)
                    }
                    _ => return false,
                }
            }
            0x1C | 0x1D => 1,
            0x1E => 2,
            0x1F => 8,
            0x20 => 7,
            0x21 => 2,
            0x22 => 3,
            0x23 => 4,
            0x24 | 0x2C => 4,
            0x25 | 0x2D => 8,
            0x26 | 0x27 | 0x28 => 6,
            0x29 => 2,
            0x2A => 4,
            0x2B => 8,
            0x39 | 0x3A => 6,
            0x3B => 10,
            0x3C => 6,
            0x3D => 10,
            _ => return false,
        };

        if matches!(base, 0x39 | 0x3A | 0x3B) {
            if offset + 2 > tokens.len() {
                return false;
            }
            let xti = u16::from_le_bytes([tokens[offset], tokens[offset + 1]]) as usize;
            if let Some((supbook, first_sheet, last_sheet)) = extern_sheets.get(xti) {
                if *supbook != 0 || *first_sheet >= 0xFFFE || *last_sheet >= 0xFFFE {
                    return true;
                }
            } else {
                return true;
            }
        } else if matches!(base, 0x3C | 0x3D) {
            return true;
        }

        if offset + payload_len > tokens.len() {
            return false;
        }
        offset += payload_len;
    }
    false
}

fn biff_defined_name_formula(
    tokens: &[u8],
    local_sheet_id: Option<usize>,
    extern_sheets: &[(u16, u16, u16)],
    supbooks: &[Option<ExternalWorkbookLink>],
    sheet_offsets: &[(String, usize)],
) -> Option<(String, bool)> {
    if tokens.is_empty() {
        return None;
    }
    let token = tokens[0];
    let base = if (0x40..=0x9F).contains(&token) {
        (token & 0x1F) | 0x20
    } else {
        token
    };
    let cell_ref = |row: u16, col_word: u16| -> Option<String> {
        // BIFF8 将相对/绝对标记放在列字的最高两位；
        // 此处保留名称公式中的 A1 显示坐标与 $ 标记，不能将其当作非法坐标。
        let col = (col_word & 0x00FF) as usize;
        if row as usize >= 65_536 || col >= 256 {
            return None;
        }
        let col_prefix = if col_word & 0x4000 == 0 { "$" } else { "" };
        let row_prefix = if col_word & 0x8000 == 0 { "$" } else { "" };
        Some(format!(
            "{col_prefix}{}{row_prefix}{}",
            col_to_excel_name(col),
            row as usize + 1
        ))
    };
    let sheet_prefix = |sheet_index: usize| -> Option<String> {
        let name = &sheet_offsets.get(sheet_index)?.0;
        Some(format!("'{}'!", name.replace("'", "''")))
    };
    let external_sheet_prefix = |supbook_index: u16, sheet_index: usize| -> Option<String> {
        let link = supbooks.get(supbook_index as usize)?.as_ref()?;
        let target = link.target.as_deref()?;
        let sheet = link.sheet_names.get(sheet_index)?;
        let target = target.strip_prefix("file:///").unwrap_or(target).replace('/', "\\");
        let (directory, file_name) = target.rsplit_once(char::from(92)).unwrap_or(("", target.as_str()));
        if file_name.is_empty() { return None; }
        let qualifier = if directory.is_empty() {
            format!("[{file_name}]{sheet}")
        } else {
            format!("{directory}{}[{file_name}]{sheet}", char::from(92))
        };
        Some(format!("'{}'!", qualifier.replace("'", "''")))
    };
    let unresolved = || Some(("#REF!".to_string(), true));

    match base {
        0x3B if tokens.len() == 11 => {
            let xti = biff_u16(tokens, 1)? as usize;
            let Some((supbook, first_sheet, last_sheet)) = extern_sheets.get(xti) else {
                return unresolved();
            };
            if first_sheet != last_sheet {
                return unresolved();
            }
            // SUPBOOK index 0 is the current workbook. Any non-zero index
            // identifies an external/add-in SUPBOOK and must never be
            // reinterpreted as a local worksheet when its metadata is missing.
            let prefix = if *supbook == 0 {
                sheet_prefix(*first_sheet as usize)
            } else {
                external_sheet_prefix(*supbook, *first_sheet as usize)
            };
            let Some(prefix) = prefix else { return unresolved(); };
            let Some(first) = cell_ref(biff_u16(tokens, 3)?, biff_u16(tokens, 7)?) else {
                return unresolved();
            };
            let Some(last) = cell_ref(biff_u16(tokens, 5)?, biff_u16(tokens, 9)?) else {
                return unresolved();
            };
            Some((format!("{prefix}{first}:{last}"), false))
        }
        0x3A if tokens.len() == 7 => {
            let xti = biff_u16(tokens, 1)? as usize;
            let Some((supbook, first_sheet, last_sheet)) = extern_sheets.get(xti) else {
                return unresolved();
            };
            if first_sheet != last_sheet {
                return unresolved();
            }
            let prefix = if *supbook == 0 {
                sheet_prefix(*first_sheet as usize)
            } else {
                external_sheet_prefix(*supbook, *first_sheet as usize)
            };
            let Some(prefix) = prefix else { return unresolved(); };
            let Some(reference) = cell_ref(biff_u16(tokens, 3)?, biff_u16(tokens, 5)?) else {
                return unresolved();
            };
            Some((format!("{prefix}{reference}"), false))
        }
        0x25 if tokens.len() == 9 => {
            let Some(first) = cell_ref(biff_u16(tokens, 1)?, biff_u16(tokens, 5)?) else {
                return unresolved();
            };
            let Some(last) = cell_ref(biff_u16(tokens, 3)?, biff_u16(tokens, 7)?) else {
                return unresolved();
            };
            let prefix = local_sheet_id.and_then(|idx| sheet_prefix(idx)).unwrap_or_default();
            Some((format!("{prefix}{first}:{last}"), false))
        }
        0x24 if tokens.len() == 5 => {
            let Some(reference) = cell_ref(biff_u16(tokens, 1)?, biff_u16(tokens, 3)?) else {
                return unresolved();
            };
            let prefix = local_sheet_id.and_then(|idx| sheet_prefix(idx)).unwrap_or_default();
            Some((format!("{prefix}{reference}"), false))
        }
        0x1E if tokens.len() == 3 => Some((biff_u16(tokens, 1)?.to_string(), false)),
        0x1F if tokens.len() == 9 => {
            let value = f64::from_le_bytes(tokens[1..9].try_into().ok()?);
            value.is_finite().then(|| (value.to_string(), false)).or_else(unresolved)
        }
        0x1D if tokens.len() == 2 => Some((if tokens[1] == 0 { "FALSE" } else { "TRUE" }.to_string(), false)),
        0x1C if tokens.len() == 2 => {
            let error = match tokens[1] {
                0x00 => "#NULL!",
                0x07 => "#DIV/0!",
                0x0F => "#VALUE!",
                0x17 => "#REF!",
                0x1D => "#NAME?",
                0x24 => "#NUM!",
                0x2A => "#N/A",
                _ => "#REF!",
            };
            Some((error.to_string(), error == "#REF!" || error == "#NAME?"))
        }
        0x17 if tokens.len() >= 3 => {
            let count = tokens[1] as usize;
            let flags = tokens[2];
            let Some(value) = decode_biff8_chars(&tokens[3..], count, flags) else {
                return unresolved();
            };
            Some((format!("\"{}\"", value.replace('"', "\"\"")), false))
        }
        _ => unresolved(),
    }
}

fn biff_builtin_filter_range(
    tokens: &[u8],
    extern_sheets: &[(u16, u16, u16)],
    sheet_offsets: &[(String, usize)],
) -> Option<(String, AutoFilterRange)> {
    if tokens.len() != 11 {
        return None;
    }
    let token = tokens[0];
    let base = if (0x40..=0x9F).contains(&token) {
        (token & 0x1F) | 0x20
    } else {
        token
    };
    if base != 0x3B {
        return None;
    }
    let xti = biff_u16(tokens, 1)? as usize;
    let (supbook, first_sheet, last_sheet) = extern_sheets.get(xti)?;
    if *supbook != 0 || first_sheet != last_sheet {
        return None;
    }
    let sheet_name = sheet_offsets.get(*first_sheet as usize)?.0.clone();
    let r0 = biff_u16(tokens, 3)? as usize;
    let r1 = biff_u16(tokens, 5)? as usize;
    let c0_word = biff_u16(tokens, 7)?;
    let c1_word = biff_u16(tokens, 9)?;
    // _FilterDatabase 必须指向绝对区域；BIFF8 的列号仅占低 8 位。
    if c0_word & 0xC000 != 0 || c1_word & 0xC000 != 0 {
        return None;
    }
    let c0 = (c0_word & 0x00FF) as usize;
    let c1 = (c1_word & 0x00FF) as usize;
    if r0 > r1 || c0 > c1 || r1 >= 65_536 || c1 >= 256 {
        return None;
    }
    Some((sheet_name, AutoFilterRange { r0, c0, r1, c1 }))
}

#[cfg(test)]
mod biff_filter_reference_tests {
    use super::{biff_builtin_filter_range, AutoFilterRange};

    #[test]
    fn filter_database_uses_only_absolute_biff8_column_coordinates() {
        let extern_sheets = [(0u16, 0u16, 0u16)];
        let sheets = [("S".to_string(), 0usize)];
        let absolute = [0x3B, 0, 0, 0, 0, 10, 0, 0, 0, 3, 0];
        assert_eq!(
            biff_builtin_filter_range(&absolute, &extern_sheets, &sheets),
            Some(("S".to_string(), AutoFilterRange { r0: 0, c0: 0, r1: 10, c1: 3 }))
        );
        for class_variant in [0x5B, 0x7B] {
            let mut variant = absolute;
            variant[0] = class_variant;
            assert_eq!(
                biff_builtin_filter_range(&variant, &extern_sheets, &sheets),
                Some(("S".to_string(), AutoFilterRange { r0: 0, c0: 0, r1: 10, c1: 3 }))
            );
        }

        let relative_column = [0x3B, 0, 0, 0, 0, 10, 0, 3, 0x40, 3, 0];
        assert_eq!(
            biff_builtin_filter_range(&relative_column, &extern_sheets, &sheets),
            None
        );
    }
}

/// BIFF8 stores built-in names as compact numeric IDs. OOXML requires the
/// reserved "_xlnm." prefix in workbook.xml; writing the BIFF display name
/// verbatim creates invalid definedName entries that Excel repairs by deleting.
#[cfg(test)]
mod biff_builtin_defined_name_tests {
    use super::biff_builtin_defined_name;

    #[test]
    fn every_biff8_builtin_name_uses_the_ooxml_reserved_prefix() {
        let expected = [
            "_xlnm.Consolidate_Area",
            "_xlnm.Auto_Open",
            "_xlnm.Auto_Close",
            "_xlnm.Extract",
            "_xlnm.Database",
            "_xlnm.Criteria",
            "_xlnm.Print_Area",
            "_xlnm.Print_Titles",
            "_xlnm.Recorder",
            "_xlnm.Data_Form",
            "_xlnm.Auto_Activate",
            "_xlnm.Auto_Deactivate",
            "_xlnm.Sheet_Title",
            "_xlnm._FilterDatabase",
        ];
        for (code, name) in expected.iter().enumerate() {
            assert_eq!(biff_builtin_defined_name(code as u8), Some(*name));
        }
        assert_eq!(biff_builtin_defined_name(0x0E), None);
    }
}

fn biff_builtin_defined_name(code: u8) -> Option<&'static str> {
    match code {
        0x00 => Some("_xlnm.Consolidate_Area"),
        0x01 => Some("_xlnm.Auto_Open"),
        0x02 => Some("_xlnm.Auto_Close"),
        0x03 => Some("_xlnm.Extract"),
        0x04 => Some("_xlnm.Database"),
        0x05 => Some("_xlnm.Criteria"),
        0x06 => Some("_xlnm.Print_Area"),
        0x07 => Some("_xlnm.Print_Titles"),
        0x08 => Some("_xlnm.Recorder"),
        0x09 => Some("_xlnm.Data_Form"),
        0x0A => Some("_xlnm.Auto_Activate"),
        0x0B => Some("_xlnm.Auto_Deactivate"),
        0x0C => Some("_xlnm.Sheet_Title"),
        0x0D => Some("_xlnm._FilterDatabase"),
        _ => None,
    }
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
 
fn read_biff8_unicode_string(data: &[u8], offset: usize) -> Option<(String, usize)> {
    let char_count = biff_u16(data, offset)? as usize;
    let flags_offset = offset.checked_add(2)?;
    let flags = *data.get(flags_offset)?;
    let chars_offset = flags_offset.checked_add(1)?;
    let byte_count = char_count.checked_mul(if flags & 0x01 != 0 { 2 } else { 1 })?;
    let end = chars_offset.checked_add(byte_count)?;
    let value = decode_biff8_chars(data.get(chars_offset..end)?, char_count, flags)?;
    Some((value, end))
}

/// 将 BIFF8 SUPBOOK 编码路径转换为 OOXML externalLink 所需的 file URI。
fn biff_external_target_uri(target: &str) -> Result<String, String> {
    let mut chars = target.chars();
    if chars.next() != Some('\x01') {
        return Err(format!("不支持的 BIFF 外部工作簿路径编码: {target:?}"));
    }
    let marker = chars.next().ok_or_else(|| format!("BIFF 外部工作簿路径不完整: {target:?}"))?;
    let mut path = String::new();
    match marker {
        '\x01' => {
            let root = chars.next().ok_or_else(|| format!("BIFF 外部工作簿路径缺少驱动器或服务器: {target:?}"))?;
            if root == '@' {
                let remainder: String = chars.collect();
                let (server, rest) = remainder.split_once('\x03')
                    .ok_or_else(|| format!("BIFF UNC 外部工作簿路径缺少共享目录: {target:?}"))?;
                if server.is_empty() || rest.is_empty() {
                    return Err(format!("BIFF UNC 外部工作簿路径无效: {target:?}"));
                }
                path.push_str("file://");
                path.push_str(server);
                path.push('/');
                path.push_str(&rest.replace('\x03', "/"));
            } else if root.is_ascii_alphabetic() {
                path.push_str("file:///");
                path.push(root);
                path.push_str(":/");
                let remainder: String = chars.collect();
                path.push_str(&remainder.replace('\x03', "/"));
            } else {
                return Err(format!("BIFF 外部工作簿驱动器标记无效: {target:?}"));
            }
        }
        _ => return Err(format!("暂不支持该 BIFF 外部工作簿路径类型（标记 U+{:04X}）: {target:?}", marker as u32)),
    }
    let mut uri = String::with_capacity(path.len());
    for byte in path.bytes() {
        if byte.is_ascii_alphanumeric()
            || matches!(byte, b'-' | b'.' | b'_' | b'~' | b'/' | b':' | b'@'
                | b'!' | b'
    if payload.len() < 5 { return None; }
    let sheet_count = biff_u16(payload, 0)? as usize;
    let path_chars = biff_u16(payload, 2)?;
    // 0x0401 表示当前工作簿，0x3A01 表示加载项 SUPBOOK，不是外部工作簿文件。
    if path_chars == 0x0401 || path_chars == 0x3A01 { return None; }
    let flags = payload[4];
    let path_byte_count = (path_chars as usize).checked_mul(if flags & 0x01 != 0 { 2 } else { 1 })?;
    let path_end = 5usize.checked_add(path_byte_count)?;
    let target = decode_biff8_chars(payload.get(5..path_end)?, path_chars as usize, flags)?;
    let mut offset = path_end;
    let mut sheet_names = Vec::with_capacity(sheet_count.min(4096));
    for _ in 0..sheet_count.min(4096) {
        let (name, next) = read_biff8_unicode_string(payload, offset)?;
        sheet_names.push(name);
        offset = next;
    }
    let (ooxml_part_path, ooxml_xml, ooxml_rels_xml) =
        if let Ok(uri) = biff_external_target_uri(&target) {
            let part = format!("xl/externalLinks/externalLink{}.xml", supbook_index + 1);
            let mut sheet_nodes = String::new();
            for sheet_name in &sheet_names {
                let escaped = quick_xml::escape::escape(sheet_name).to_string();
                sheet_nodes.push_str(&format!(r#"<sheetName val="{escaped}"/>"#));
            }
            let xml = format!(
                r#"<?xml version="1.0" encoding="UTF-8" standalone="yes"?><externalLink xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"><externalBook r:id="rId1"><sheetNames>{sheet_nodes}</sheetNames></externalBook></externalLink>"#
            ).into_bytes();
            let escaped_uri = quick_xml::escape::escape(&uri).to_string();
            let rels = format!(
                r#"<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/externalLinkPath" Target="{escaped_uri}" TargetMode="External"/></Relationships>"#
            ).into_bytes();
            (Some(part), Some(xml), Some(rels))
        } else {
            (None, None, None)
        };
    Some(ExternalWorkbookLink {
        supbook_index: Some(supbook_index),
        target: Some(target),
        sheet_names,
        defined_names: Vec::new(),
        ooxml_part_path,
        ooxml_xml,
        ooxml_rels_xml,
    })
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
    let mut defined_name_scopes: Vec<(Option<usize>, bool, Option<String>)> = Vec::new();
    let mut raw_defined_names: Vec<(Option<String>, Option<usize>, bool, Vec<u8>)> = Vec::new();
    let mut raw_filter_name_formulas: Vec<Vec<u8>> = Vec::new();
    let mut extern_sheets: Vec<(u16, u16, u16)> = Vec::new();
    let mut supbooks: Vec<Option<ExternalWorkbookLink>> = Vec::new();
    let mut has_external_supbooks = false;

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
                let font_name = if payload.len() >= 16 {
                    decode_biff8_chars(
                        payload.get(16..)?,
                        payload[14] as usize,
                        payload[15],
                    ).filter(|name| !name.trim().is_empty())
                } else {
                    None
                };
                fonts.insert(
                    next_font_index,
                    BiffFontDef {
                        height_twips,
                        bold: bold_weight >= 700,
                        italic: flags & 0x0002 != 0,
                        underline: payload[10] != 0,
                        strikeout: flags & 0x0008 != 0,
                        font_name,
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
            0x01AE => {
                let index = u16::try_from(supbooks.len()).ok()?;
                supbooks.push(parse_biff_supbook(payload, index));
            }
            0x0017 if payload.len() >= 2 => {
                let count = biff_u16(payload, 0)? as usize;
                if payload.len() >= 2 + count * 6 {
                    for index in 0..count {
                        let offset = 2 + index * 6;
                        let supbook = biff_u16(payload, offset)?;
                        let first_sheet = biff_u16(payload, offset + 2)?;
                        let last_sheet = biff_u16(payload, offset + 4)?;
                        has_external_supbooks |= supbook != 0;
                        extern_sheets.push((supbook, first_sheet, last_sheet));
                    }
                }
            }
            0x0018 if payload.len() >= 15 => {
                let flags = biff_u16(payload, 0)?;
                let local_sheet = biff_u16(payload, 8)?;
                let is_builtin = flags & 0x0020 != 0;
                let name_len = payload[3] as usize;
                let formula_len = biff_u16(payload, 4)? as usize;
                let local_sheet_id = (local_sheet > 0 && local_sheet < u16::MAX)
                    .then_some(local_sheet.saturating_sub(1) as usize);
                let hidden = flags & 0x0001 != 0;
                let name_flags = *payload.get(14)?;
                let name_byte_len = if is_builtin {
                    1
                } else if name_flags & 0x01 != 0 {
                    name_len.checked_mul(2)?
                } else {
                    name_len
                };
                let name = if is_builtin {
                    payload.get(15).and_then(|code| biff_builtin_defined_name(*code)).map(str::to_string)
                } else {
                    decode_biff8_chars(payload.get(15..15usize.checked_add(name_byte_len)?)?, name_len, name_flags)
                };
                let formula_start = 15usize.checked_add(name_byte_len)?;
                if let Some(tokens) = payload.get(formula_start..formula_start.checked_add(formula_len)?) {
                    if name.as_deref() == Some("_xlnm._FilterDatabase") {
                        raw_filter_name_formulas.push(tokens.to_vec());
                    }
                    raw_defined_names.push((name, local_sheet_id, hidden, tokens.to_vec()));
                }
                let builtin_name = if is_builtin {
                    payload.get(15).and_then(|code| biff_builtin_defined_name(*code)).map(str::to_string)
                } else {
                    None
                };
                defined_name_scopes.push((local_sheet_id, hidden, builtin_name));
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

    has_external_supbooks |= supbooks.iter().any(|link| link.is_some());

    if !globals_eof || raw_xfs.is_empty() || sheet_offsets.is_empty() {
        return None;
    }

    let mut styles = vec![CellStyle::default()];
    let mut xf_to_style_idx = Vec::with_capacity(raw_xfs.len());
    for xf in &raw_xfs {
        let font_index = biff_u16(xf, 0)?;
        let format_index = biff_u16(xf, 2)?;
        let alignment = xf[6];
        let rotation = xf[7];
        let text_properties = xf[8];
        let border1 = biff_u32(xf, 10)?;
        let border2 = biff_u32(xf, 14)?;
        let fill = biff_u16(xf, 18)?;

        let font = fonts.get(&font_index).cloned().unwrap_or_default();
        let mut style = CellStyle {
            bold: font.bold,
            italic: font.italic,
            underline: font.underline,
            strikeout: font.strikeout,
            font_name: font.font_name.clone(),
            font_size: (font.height_twips > 0).then_some(font.height_twips as f32 / 20.0),
            font_color: biff_palette_color(&palette, font.color_index),
            text_rotation: (rotation != 0).then_some(rotation as u16),
            indent: text_properties & 0x0F,
            shrink_to_fit: text_properties & 0x10 != 0,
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

    let mut defined_names = Vec::new();
    let mut unresolved_defined_name_count = 0usize;
    for (name, local_sheet_id, hidden, tokens) in &raw_defined_names {
        let Some(name) = name.as_ref().filter(|name| !name.trim().is_empty()) else {
            continue;
        };
        let Some((formula, unresolved)) = biff_defined_name_formula(
            tokens,
            *local_sheet_id,
            &extern_sheets,
            &supbooks,
            &sheet_offsets,
        ) else {
            continue;
        };
        if unresolved {
            unresolved_defined_name_count += 1;
        }
        defined_names.push(DefinedName {
            name: canonical_defined_name(name),
            formula: normalize_defined_name_formula(&formula),
            local_sheet_id: *local_sheet_id,
            hidden: *hidden,
        });
    }

    let mut cells_by_sheet = HashMap::new();
    let mut row_heights_by_sheet = HashMap::new();
    let mut col_widths_by_sheet = HashMap::new();
    let mut hidden_cols_by_sheet = HashMap::new();
    let mut hidden_rows_by_sheet = HashMap::new();
    let mut row_styles_by_sheet = HashMap::new();
    let mut unresolvable_formula_cells_by_sheet = HashMap::new();
    let mut cached_formula_values_by_sheet = HashMap::new();
    let mut freeze_panes_by_sheet = HashMap::new();
    let mut auto_filter_ranges_by_sheet = HashMap::new();
    for tokens in &raw_filter_name_formulas {
        if let Some((sheet_name, range)) = biff_builtin_filter_range(tokens, &extern_sheets, &sheet_offsets) {
            auto_filter_ranges_by_sheet.insert(sheet_name, range);
        }
    }
    for (sheet_name, sheet_offset) in sheet_offsets {
        if sheet_offset >= stream.len() {
            continue;
        }
        let mut cells = HashMap::new();
        let mut row_heights = HashMap::new();
        let mut col_widths = HashMap::new();
        let mut hidden_cols = HashSet::new();
        let mut hidden_rows = HashSet::new();
        let mut row_styles = HashMap::new();
        let mut unresolvable_formula_cells = HashSet::new();
        let mut cached_formula_values = HashMap::new();
        let mut freeze_panes = None;
        let mut shared_formula_cells = Vec::new();
        let mut unresolvable_shared_ranges = Vec::new();
        let mut sheet_pos = sheet_offset;
        while sheet_pos.checked_add(4)? <= stream.len() {
            let record_id = biff_u16(stream, sheet_pos)?;
            let record_len = biff_u16(stream, sheet_pos + 2)? as usize;
            let payload_start = sheet_pos + 4;
            let payload_end = payload_start.checked_add(record_len)?;
            let payload = stream.get(payload_start..payload_end)?;

            match record_id {
                0x0006 if payload.len() >= 22 => {
                    let row = biff_u16(payload, 0)? as usize;
                    let col = biff_u16(payload, 2)? as usize;
                    let xf = biff_u16(payload, 4)?;
                    cells.insert((row, col), xf);
                    let token_len = biff_u16(payload, 20)? as usize;
                    if let Some(tokens) = payload.get(22..22 + token_len) {
                        let is_shared = tokens.first() == Some(&0x01);
                        let unresolvable =
                            !is_shared && biff_formula_has_unresolvable_xref(tokens, &extern_sheets);
                        if is_shared {
                            shared_formula_cells.push((row, col));
                        } else if unresolvable {
                            unresolvable_formula_cells.insert((row, col));
                        }
                        // 无法解析（或所属共享公式组无法解析）时，记录文件里的数值缓存结果，
                        // 供后续恢复单元格显示值，避免界面出现 #REF!。
                        // 记录所有公式单元格的缓存结果：公式无法解码时用它还原显示值。
                        if let Some(value) = biff_formula_cached_result(payload) {
                            cached_formula_values.insert((row, col), value);
                        }
                    }
                }
                0x04BC if payload.len() >= 10 => {
                    let token_len = biff_u16(payload, 8)? as usize;
                    if let Some(tokens) = payload.get(10..10 + token_len) {
                        if biff_formula_has_unresolvable_xref(tokens, &extern_sheets) {
                            let first_row = biff_u16(payload, 0)? as usize;
                            let last_row = biff_u16(payload, 2)? as usize;
                            let first_col = payload[4] as usize;
                            let last_col = payload[5] as usize;
                            unresolvable_shared_ranges.push((first_row, last_row, first_col, last_col));
                        }
                    }
                }
                0x0041 if payload.len() >= 10 => {
                    let x_split = biff_u16(payload, 0)? as usize;
                    let y_split = biff_u16(payload, 2)? as usize;
                    let pane_state = payload[9];
                    if pane_state <= 1 && (x_split > 0 || y_split > 0) {
                        freeze_panes = Some((y_split, x_split));
                    }
                }
                0x0208 if payload.len() >= 16 => {
                    let row = biff_u16(payload, 0)? as usize;
                    let first_col = biff_u16(payload, 2)? as usize;
                    let last_col = biff_u16(payload, 4)? as usize;
                    let height_twips = biff_u16(payload, 6)?;
                    let flags = biff_u16(payload, 12)?;
                    let row_xf = biff_u16(payload, 14)?;
                    if first_col <= last_col && last_col <= 16_384 {
                        row_styles.insert(row, (first_col, last_col, row_xf));
                    }
                    if height_twips > 0 {
                        // BIFF 行高使用 twips（1/20 磅）；界面尺寸按像素保存。
                        row_heights.insert(row, height_twips as f32 / 20.0 * (4.0 / 3.0));
                    }
                    if height_twips == 0 || flags & 0x0002 != 0 {
                        hidden_rows.insert(row);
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
                0x0201 | 0x0203 | 0x0204 | 0x0205 | 0x007E | 0x027E | 0x00D6 | 0x00FD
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
        for (row, col) in shared_formula_cells {
            if unresolvable_shared_ranges.iter().any(|(first_row, last_row, first_col, last_col)| {
                row >= *first_row && row <= *last_row && col >= *first_col && col <= *last_col
            }) {
                unresolvable_formula_cells.insert((row, col));
            }
        }
        if let Some((freeze_rows, freeze_cols)) = freeze_panes {
            freeze_panes_by_sheet.insert(sheet_name.clone(), (freeze_rows, freeze_cols));
        }
        cells_by_sheet.insert(sheet_name.clone(), cells);
        unresolvable_formula_cells_by_sheet.insert(sheet_name.clone(), unresolvable_formula_cells);
        cached_formula_values_by_sheet.insert(sheet_name.clone(), cached_formula_values);
        row_heights_by_sheet.insert(sheet_name.clone(), row_heights);
        col_widths_by_sheet.insert(sheet_name.clone(), col_widths);
        hidden_cols_by_sheet.insert(sheet_name.clone(), hidden_cols);
        hidden_rows_by_sheet.insert(sheet_name.clone(), hidden_rows);
        row_styles_by_sheet.insert(sheet_name, row_styles);
    }

    Some(BiffStyleData {
        styles,
        xf_to_style_idx,
        cells_by_sheet,
        row_heights_by_sheet,
        col_widths_by_sheet,
        hidden_cols_by_sheet,
        hidden_rows_by_sheet,
        row_styles_by_sheet,
        unresolvable_formula_cells_by_sheet,
        cached_formula_values_by_sheet,
        has_external_supbooks,
        external_workbook_links: supbooks.into_iter().flatten().collect(),
        extern_sheet_refs: extern_sheets.clone(),
        defined_name_record_count: defined_name_scopes.len(),
        defined_name_scopes,
        unresolved_defined_name_count,
        defined_names,
        freeze_panes_by_sheet,
        auto_filter_ranges_by_sheet,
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

    // Calamine 对部分 WPS OLE2/BIFF 工作簿不返回 NAME 记录；此时从原始 BIFF NAME 中恢复名称、公式与作用域。
    if parsed.defined_name_record_count > 0 {
        workbook.risk_info.defined_names_count = parsed.defined_name_record_count;
    }
    if workbook.risk_info.defined_names.is_empty() && !parsed.defined_names.is_empty() {
        workbook.risk_info.defined_names = parsed.defined_names.clone();
        workbook.risk_info.notes.push(format!(
            "已从 BIFF NAME 记录恢复 {} 个命名定义（共检测到 {} 个）。",
            parsed.defined_names.len(), parsed.defined_name_record_count
        ));
        if parsed.unresolved_defined_name_count > 0 {
            workbook.risk_info.has_external_links = true;
            workbook
                .risk_info
                .mark_unsupported(&format!(
                    "{} 个无法解析的命名定义",
                    parsed.unresolved_defined_name_count
                ));
            workbook.risk_info.notes.push(format!(
                "其中 {} 个名称公式引用外部工作簿或包含当前解析器不支持的 BIFF 公式标记，已按 #REF! 保存；这些名称的原始计算语义无法保证。",
                parsed.unresolved_defined_name_count
            ));
        }
    } else if parsed.defined_name_scopes.len() == workbook.risk_info.defined_names.len() {
        for (defined_name, (local_sheet_id, hidden, builtin_name)) in workbook
            .risk_info
            .defined_names
            .iter_mut()
            .zip(parsed.defined_name_scopes.iter())
        {
            if let Some(name) = builtin_name {
                defined_name.name = name.clone();
            }
            let valid_scope = (*local_sheet_id).filter(|idx| *idx < workbook.sheets.len());
            if local_sheet_id.is_some() && valid_scope.is_none() {
                workbook.risk_info.metadata_scan_incomplete = true;
            }
            defined_name.local_sheet_id = valid_scope;
            defined_name.hidden = *hidden;
            if let Some(sheet_idx) = valid_scope {
                if let Some(sheet) = workbook.sheets.get(sheet_idx) {
                    let prefix = format!("{}!", sheet.name);
                    if let Some(formula) = defined_name.formula.strip_prefix(&prefix) {
                        defined_name.formula = formula.to_string();
                    }
                }
            }
        }
        workbook.risk_info.notes.retain(|note| {
            !note.contains("工作表级作用域将在 BIFF 元数据补齐后写回")
        });
        if !workbook.risk_info.defined_names.is_empty() {
            workbook.risk_info.notes.push(format!(
                "已从 BIFF NAME 记录恢复 {} 个命名定义的工作表作用域与 hidden 标记。",
                workbook.risk_info.defined_names.len()
            ));
        }
    } else if !workbook.risk_info.defined_names.is_empty() {
        workbook.risk_info.metadata_scan_incomplete = true;
        workbook.risk_info.notes.push(
            "BIFF NAME 记录数量与公式解析器返回的命名定义数量不一致，已禁止将不完整名称元数据视为完整保留。".to_string(),
        );
    }

    let mut matched_sheet = false;
    let mut unresolvable_formula_count = 0usize;
    let mut row_style_cell_budget = 2_000_000usize;
    let mut row_style_budget_exceeded = false;
    for sheet in &mut workbook.sheets {
        if let Some(widths) = parsed.col_widths_by_sheet.get(&sheet.name) {
            sheet.col_widths_hint = widths.clone();
        }
        if let Some(heights) = parsed.row_heights_by_sheet.get(&sheet.name) {
            sheet.row_heights_hint = heights.clone();
        }
        if let Some(hidden_cols) = parsed.hidden_cols_by_sheet.get(&sheet.name) {
            sheet.hidden_cols_hint = hidden_cols.clone();
        }
        if let Some(hidden_rows) = parsed.hidden_rows_by_sheet.get(&sheet.name) {
            sheet.hidden_rows_hint = hidden_rows.clone();
        }
        if let Some((freeze_rows, freeze_cols)) = parsed.freeze_panes_by_sheet.get(&sheet.name) {
            sheet.freeze_rows_hint = *freeze_rows;
            sheet.freeze_cols_hint = *freeze_cols;
        }
        if let Some(filter_range) = parsed.auto_filter_ranges_by_sheet.get(&sheet.name) {
            sheet.auto_filter_range = Some(*filter_range);
        }
        let Some(cell_styles) = parsed.cells_by_sheet.get(&sheet.name) else {
            continue;
        };
        matched_sheet = true;
        sheet.styles = parsed.styles.clone();
        let mut recovered_numbers: Vec<(usize, usize, f64)> = Vec::new();
        if let Some(formula_cells) = parsed.unresolvable_formula_cells_by_sheet.get(&sheet.name) {
            // 这些公式引用了外部工作簿或已失效的引用，本工具无法像 Excel 一样求值。
            // 改用 BIFF FORMULA 记录里的数值缓存结果恢复显示值，避免界面出现 #REF!。
            let cached = parsed.cached_formula_values_by_sheet.get(&sheet.name);
            for &(row, col) in formula_cells {
                if row >= 1_048_576 || col >= 16_384 {
                    continue;
                }
                unresolvable_formula_count += 1;
                if sheet.rows.len() <= row {
                    sheet.rows.resize_with(row + 1, Vec::new);
                }
                if sheet.rows[row].len() <= col {
                    sheet.rows[row].resize_with(col + 1, CellValue::default);
                }
                let Some(result) = cached.and_then(|map| map.get(&(row, col))) else {
                    // 无缓存时保留 Calamine 已读出的值；若它只是合成的 #REF!，则回退为空白默认值。
                    preserve_external_formula_cache_or_blank(sheet, row, col);
                    sheet.col_count = sheet.col_count.max(col + 1);
                    continue;
                };
                let cell = &mut sheet.rows[row][col];
                let mut error_formula = None;
                match result {
                    BiffCachedResult::Number(value) => {
                        cell.text = format_plain_number(*value);
                        cell.kind = CellKind::Number;
                        recovered_numbers.push((row, col, *value));
                    }
                    BiffCachedResult::Bool(flag) => {
                        cell.text = if *flag { "TRUE" } else { "FALSE" }.to_string();
                        cell.kind = CellKind::Bool;
                    }
                    BiffCachedResult::Error(text) => {
                        // 原文件里该公式的缓存结果本身就是错误值（如 #REF!），
                        // 用等值错误公式保持语义，避免另存为 .xlsx 后退化成普通文本。
                        cell.text = (*text).to_string();
                        cell.kind = CellKind::Error;
                        error_formula = Some(format!("={text}"));
                    }
                    BiffCachedResult::Empty => {
                        cell.text.clear();
                        cell.kind = CellKind::Empty;
                    }
                }
                cell.date_serial = None;
                match error_formula {
                    Some(formula) => {
                        sheet.formulas.insert((row, col), formula);
                    }
                    None => {
                        // 仅保留缓存结果时，清掉 calamine 生成的近似公式，
                        // 避免内存值与另存为后的文件值不一致。
                        sheet.formulas.remove(&(row, col));
                    }
                }
                sheet.col_count = sheet.col_count.max(col + 1);
            }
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

        // 缓存数值已经套用单元格格式：若格式是日期/时间，按日期类型显示，避免出现序列号。
        for (row, col, value) in recovered_numbers {
            let Some(cell) = sheet.rows.get_mut(row).and_then(|r| r.get_mut(col)) else {
                continue;
            };
            let is_date = sheet
                .styles
                .get(cell.style_idx as usize)
                .and_then(|style| style.num_fmt.as_deref())
                .is_some_and(looks_like_date_num_fmt);
            if is_date {
                cell.kind = CellKind::Date;
                cell.date_serial = Some(value);
            }
        }

        // 公式引用了外部工作簿或已失效引用、无法解码时，用文件里保存的缓存结果还原显示值，
        // 与 WPS/Excel 打开时的效果一致：不再重算，但直接显示原来的结果。
        if let Some(cached) = parsed.cached_formula_values_by_sheet.get(&sheet.name) {
            for (&(row, col), result) in cached {
                if row >= 1_048_576 || col >= 16_384 {
                    continue;
                }
                if sheet.rows.len() <= row {
                    sheet.rows.resize_with(row + 1, Vec::new);
                }
                if sheet.rows[row].len() <= col {
                    sheet.rows[row].resize_with(col + 1, CellValue::default);
                }
                // 只覆盖错误值或空白显示，避免破坏正常数值/文本/日期的既有显示。
                let current = &sheet.rows[row][col];
                let overwritable = matches!(current.kind, CellKind::Error | CellKind::Empty)
                    || current.text.starts_with('#');
                if !overwritable {
                    continue;
                }
                let style_idx = current.style_idx as usize;
                let is_date = sheet
                    .styles
                    .get(style_idx)
                    .and_then(|style| style.num_fmt.as_deref())
                    .is_some_and(looks_like_date_num_fmt);
                let cell = &mut sheet.rows[row][col];
                match result {
                    BiffCachedResult::Number(value) => {
                        cell.text = format_plain_number(*value);
                        cell.kind = CellKind::Number;
                        cell.date_serial = None;
                        if is_date {
                            cell.kind = CellKind::Date;
                            cell.date_serial = Some(*value);
                        }
                    }
                    BiffCachedResult::Error(text) => {
                        cell.text = (*text).to_string();
                        cell.kind = CellKind::Error;
                    }
                    _ => continue,
                }
                sheet.col_count = sheet.col_count.max(col + 1);
            }
        }

        // BIFF ROW 记录还携带整行默认 XF；只给没有显式单元格格式的格子应用，
        // 这样行背景色/字体等默认格式不会覆盖单元格自己的格式。
        if let Some(row_styles) = parsed.row_styles_by_sheet.get(&sheet.name) {
            for (&row, &(first_col, last_col, xf_index)) in row_styles {
                let Some(style_idx) = parsed.xf_to_style_idx.get(xf_index as usize).copied() else {
                    continue;
                };
                if row >= 1_048_576 || first_col >= 16_384 {
                    continue;
                }
                let end_col = last_col.min(16_384);
                if end_col <= first_col {
                    continue;
                }
                let row_style_cells = end_col - first_col;
                if row_style_cells > row_style_cell_budget {
                    row_style_budget_exceeded = true;
                    continue;
                }
                row_style_cell_budget -= row_style_cells;
                if sheet.rows.len() <= row {
                    sheet.rows.resize_with(row + 1, Vec::new);
                }
                if sheet.rows[row].len() < end_col {
                    sheet.rows[row].resize_with(end_col, CellValue::default);
                }
                for col in first_col..end_col {
                    if sheet.rows[row][col].style_idx == 0 {
                        sheet.rows[row][col].style_idx = style_idx;
                    }
                }
                sheet.col_count = sheet.col_count.max(end_col);
            }
        }
    }
    workbook.risk_info.external_sheet_references = parsed.extern_sheet_refs.iter().map(|(supbook_index, first_sheet_index, last_sheet_index)| ExternalSheetReference { supbook_index: *supbook_index, first_sheet_index: *first_sheet_index, last_sheet_index: *last_sheet_index }).collect();
    if !parsed.external_workbook_links.is_empty() {
        workbook.risk_info.external_workbook_links.extend(parsed.external_workbook_links.clone());
    }
    if parsed.has_external_supbooks {
        // SUPBOOK 即外部引用表，已经由 has_external_links 统一提示，避免重复条目。
        workbook.risk_info.has_external_links = true;
    }
    if unresolvable_formula_count > 0 {
        workbook.risk_info.external_ref_formula_count = unresolvable_formula_count;
        workbook.risk_info.notes.push(format!(
            "有 {unresolvable_formula_count} 个 BIFF 公式引用外部工作簿或已失效的引用；已保留单元格的原始显示值，但这些单元格不会自动重算。"
        ));
    }
    if row_style_budget_exceeded {
        workbook.risk_info.metadata_scan_incomplete = true;
        workbook.risk_info.notes.push(
            "BIFF 行默认样式展开超过安全单元格预算，部分空白单元格行格式未展开。".to_string(),
        );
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
            text: calamine_error_text(e),
            kind: CellKind::Error,
            style_idx: 0,
            date_serial: None,
        },
    }
}

/// 将 Calamine 的错误枚举转换为 Excel 规范错误标记，避免 Debug 名称（如 Ref）泄漏到单元格文本。
fn calamine_error_text(error: &calamine::CellErrorType) -> String {
    match error {
        calamine::CellErrorType::Div0 => "#DIV/0!".to_string(),
        calamine::CellErrorType::NA => "#N/A".to_string(),
        calamine::CellErrorType::Name => "#NAME?".to_string(),
        calamine::CellErrorType::Null => "#NULL!".to_string(),
        calamine::CellErrorType::Num => "#NUM!".to_string(),
        calamine::CellErrorType::Ref => "#REF!".to_string(),
        calamine::CellErrorType::Value => "#VALUE!".to_string(),
        calamine::CellErrorType::GettingData => "#GETTING_DATA".to_string(),
        _ => error.to_string(),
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
fn is_unsupported_biff_formula(formula: &str) -> bool {
    let formula = formula.trim().trim_start_matches('=').trim_start();
    formula.starts_with("Unrecognised formula")
        || formula.starts_with("Unsupported ptg:")
}

fn normalize_biff_formula(formula: &str) -> (String, bool) {
    if formula.starts_with("=Unrecognised formula")
        || formula.starts_with("Unrecognised formula")
        || formula.starts_with("=Unsupported ptg:")
        || formula.starts_with("Unsupported ptg:")
    {
        return ("=#REF!".to_string(), true);
    }

    fn consume_a1_ref(bytes: &[u8], start: usize) -> Option<usize> {
        let mut i = start;
        if bytes.get(i) == Some(&b'$') {
            i += 1;
        }
        let col_start = i;
        while i < bytes.len() && bytes[i].is_ascii_alphabetic() && i - col_start < 3 {
            i += 1;
        }
        if !(1..=3).contains(&(i - col_start)) {
            return None;
        }
        if bytes.get(i) == Some(&b'$') {
            i += 1;
        }
        let row_start = i;
        while i < bytes.len() && bytes[i].is_ascii_digit() {
            i += 1;
        }
        (i > row_start).then_some(i)
    }

    let bytes = formula.as_bytes();
    let mut out = Vec::with_capacity(bytes.len());
    let mut i = 0usize;
    let mut in_string = false;
    let mut unresolved = false;
    while i < bytes.len() {
        if bytes[i] == b'"' {
            out.push(bytes[i]);
            if in_string && bytes.get(i + 1) == Some(&b'"') {
                out.push(b'"');
                i += 2;
                continue;
            }
            in_string = !in_string;
            i += 1;
            continue;
        }
        if !in_string && bytes[i..].starts_with(b"[PtgNameX]") {
            out.extend_from_slice(b"#REF!");
            i += b"[PtgNameX]".len();
            unresolved = true;
            continue;
        }
        if !in_string && bytes[i..].starts_with(b"#REF!") {
            out.extend_from_slice(b"#REF!");
            i += 5;
            if let Some(mut end) = consume_a1_ref(bytes, i) {
                // 无效的 3D 区域引用可能是 #REF!A1:B3，两个端点都必须移除。
                if bytes.get(end) == Some(&b':') {
                    if let Some(second_end) = consume_a1_ref(bytes, end + 1) {
                        end = second_end;
                    }
                }
                unresolved = true;
                i = end;
            }
            continue;
        }
        out.push(bytes[i]);
        i += 1;
    }
    (String::from_utf8(out).unwrap_or_else(|_| formula.to_string()), unresolved)
}

/// Calamine 在读取 BIFF 内置名称时会剥离 OOXML 保留前缀；写回 XLSX 前必须恢复。
fn canonical_defined_name(name: &str) -> String {
    match name {
        "Print_Area" => "_xlnm.Print_Area".to_string(),
        "Print_Titles" => "_xlnm.Print_Titles".to_string(),
        "_FilterDatabase" => "_xlnm._FilterDatabase".to_string(),
        _ => name.to_string(),
    }
}

/// BIFF 损坏/失效引用可能被解码成相邻的多个 #REF! 或带工作表前缀的错误 token。
/// Excel 的 definedName 文本必须是合法公式；将这些纯失效引用规范为单个 #REF!。
fn normalize_defined_name_formula(formula: &str) -> String {
    let trimmed = formula.trim();
    let formula = trimmed.strip_prefix('=').unwrap_or(trimmed).trim();
    if formula == "#REF!#REF!" || formula.ends_with("!#REF!") {
        return "#REF!".to_string();
    }
    formula.to_string()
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
    let mut unresolved_biff_formula_count = 0usize;
    let mut unsupported_biff_formula_count = 0usize;
    let defined_names: Vec<DefinedName> = wb
        .defined_names()
        .iter()
        .map(|(name, formula)| {
            let formula = if matches!(source_format, SourceFormat::EtOle2 | SourceFormat::Xls) {
                let (normalized, unresolved) = normalize_biff_formula(formula);
                if unresolved {
                    unresolved_biff_formula_count += 1;
                }
                normalized
            } else {
                formula.clone()
            };
            DefinedName {
                name: canonical_defined_name(name),
                formula: normalize_defined_name_formula(&formula),
                ..DefinedName::default()
            }
        })
        .collect();
    let defined_names_count = defined_names.len();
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
                        if matches!(source_format, SourceFormat::EtOle2 | SourceFormat::Xls)
                            && is_unsupported_biff_formula(&raw_formula)
                        {
                            // Calamine 无法解码该 BIFF 公式时，保留单元格的缓存结果，
                            // 不把未知公式伪造成 #REF! 写回并覆盖原有显示值。
                            unsupported_biff_formula_count += 1;
                            continue;
                        }
                        let (formula, unresolved) = if matches!(
                            source_format,
                            SourceFormat::EtOle2 | SourceFormat::Xls
                        ) {
                            normalize_biff_formula(&raw_formula)
                        } else {
                            (raw_formula, false)
                        };
                        if unresolved {
                            // 外部引用或失效引用无法解码：保留 calamine 给出的等价错误文本（如 =#REF!），
                            // 保证另存为 .xlsx 后仍是错误值而不是普通文本。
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
        risk_info.mark_unsupported("VeryHidden 工作表状态");
        risk_info.notes.push(
            "检测到 VeryHidden 工作表；当前界面仅能保留为普通隐藏状态，无法保证写回后仍为 VeryHidden。".to_string(),
        );
    }
    if defined_names_count > 0 && risk_info.defined_names.len() == defined_names_count {
        risk_info.notes.push(format!(
            "已读取 {defined_names_count} 个命名定义；工作表级作用域将在 BIFF 元数据补齐后写回。"
        ));
    }
    if unresolved_biff_formula_count > 0 || unsupported_biff_formula_count > 0 {
        risk_info.has_external_links = true;
        risk_info.notes.push(format!(
            "有 {} 个公式或名称的引用无法在本工具内解析（多为外部工作簿或已失效引用）；已保留单元格的原始显示值，这些位置不会自动重算。",
            unresolved_biff_formula_count + unsupported_biff_formula_count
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

fn read_zip_bytes(archive: &mut ZipArchive<File>, path: &str) -> Option<Vec<u8>> {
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
    Some(buf)
}
 
fn parse_external_workbook_link(
    archive: &mut ZipArchive<File>,
    part_path: &str,
) -> Option<crate::model::ExternalWorkbookLink> {
    use crate::model::{ExternalWorkbookDefinedName, ExternalWorkbookLink};

    let xml = read_zip_string(archive, part_path)?;
    let (directory, file_name) = part_path.rsplit_once('/')?;
    let rels_path = format!("{directory}/_rels/{file_name}.rels");
    let rels_xml = read_zip_string(archive, &rels_path)?;
    let mut target = None;
    {
        let mut reader = XmlReader::from_str(&rels_xml);
        loop {
            match reader.read_event().ok()? {
                Event::Start(e) | Event::Empty(e) if e.name().as_ref() == "Relationship" => {
                    let mut is_external_path = false;
                    let mut candidate = None;
                    for attr in e.attributes().flatten() {
                        match attr.key.as_ref() {
                            "Type" => {
                                is_external_path = attr.normalized_value(XmlVersion::Implicit1_0)
                                    .ok()?.ends_with("/externalLinkPath");
                            }
                            "Target" => {
                                candidate = Some(attr.normalized_value(XmlVersion::Implicit1_0)
                                    .ok()?.into_owned());
                            }
                            _ => {}
                        }
                    }
                    if is_external_path { target = candidate; }
                }
                Event::Eof => break,
                _ => {}
            }
        }
    }
    if target.is_none() { return None; }

    let mut sheet_names = Vec::new();
    let mut defined_names = Vec::new();
    let mut in_defined_names = false;
    let mut current_defined_name: Option<ExternalWorkbookDefinedName> = None;
    let mut reader = XmlReader::from_str(&xml);
    loop {
        match reader.read_event().ok()? {
            Event::Start(e) => match e.name().as_ref() {
                "definedNames" => in_defined_names = true,
                "definedName" if in_defined_names => {
                    let mut name = String::new();
                    for attr in e.attributes().flatten() {
                        if attr.key.as_ref() == "name" {
                            name = attr.normalized_value(XmlVersion::Implicit1_0).ok()?.into_owned();
                        }
                    }
                    current_defined_name = Some(ExternalWorkbookDefinedName { name, formula: String::new() });
                }
                _ => {}
            },
            Event::Empty(e) => match e.name().as_ref() {
                "sheetName" => {
                    for attr in e.attributes().flatten() {
                        if attr.key.as_ref() == "val" {
                            sheet_names.push(attr.normalized_value(XmlVersion::Implicit1_0).ok()?.into_owned());
                        }
                    }
                }
                "definedName" if in_defined_names => {
                    let mut name = String::new();
                    for attr in e.attributes().flatten() {
                        if attr.key.as_ref() == "name" {
                            name = attr.normalized_value(XmlVersion::Implicit1_0).ok()?.into_owned();
                        }
                    }
                    defined_names.push(ExternalWorkbookDefinedName { name, formula: String::new() });
                }
                _ => {}
            },
            Event::Text(e) => {
                if let Some(current) = current_defined_name.as_mut() {
                    current.formula.push_str(e.as_ref());
                }
            }
            Event::CData(e) => {
                if let Some(current) = current_defined_name.as_mut() {
                    current.formula.push_str(e.as_ref());
                }
            }
            Event::GeneralRef(e) => {
                if let Some(current) = current_defined_name.as_mut() {
                    let reference = format!("&{};", e.as_ref());
                    if let Ok(decoded) = quick_xml::escape::unescape(&reference) {
                        current.formula.push_str(&decoded);
                    } else {
                        current.formula.push_str(&reference);
                    }
                }
            }
            Event::End(e) => match e.name().as_ref() {
                "definedName" => {
                    if let Some(current) = current_defined_name.take() {
                        defined_names.push(current);
                    }
                }
                "definedNames" => in_defined_names = false,
                _ => {}
            },
            Event::Eof => break,
            _ => {}
        }
    }
    Some(ExternalWorkbookLink {
        supbook_index: None,
        target,
        sheet_names,
        defined_names,
        ooxml_part_path: None,
        ooxml_xml: None,
        ooxml_rels_xml: None,
    })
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
    underline: bool,
    strikeout: bool,
    name: Option<String>,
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
                "alignment" if sec == Section::CellXfs => {
                    if let Some(ref mut st) = cur_xf {
                        apply_alignment_attrs(&e, st);
                    }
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
                "u" if in_font => {
                    let mut val = true;
                    for a in e.attributes().flatten() {
                        if a.key.as_ref() == "val" {
                            val = a.value.as_ref() != "none" && a.value.as_ref() != "0" && a.value.as_ref() != "false";
                        }
                    }
                    cur_font.underline = val;
                }
                "strike" if in_font => {
                    let mut val = true;
                    for a in e.attributes().flatten() {
                        if a.key.as_ref() == "val" {
                            val = a.value.as_ref() != "0" && a.value.as_ref() != "false";
                        }
                    }
                    cur_font.strikeout = val;
                }
                "name" if in_font => {
                    for a in e.attributes().flatten() {
                        if a.key.as_ref() == "val" {
                            if let Ok(value) = a.normalized_value(XmlVersion::Implicit1_0) {
                                let name = value.into_owned();
                                if !name.trim().is_empty() {
                                    cur_font.name = Some(name);
                                }
                            }
                        }
                    }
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

    // ECMA-376 / SpreadsheetML 默认垂直对齐为 bottom。rust_xlsxwriter
    // 会省略 vertical="bottom"，因此缺少 vertical 属性不能解释为 Center。
    let mut st = CellStyle {
        v_align: VAlign::Bottom,
        ..CellStyle::default()
    };
    if let Some(f) = fonts.get(font_id) {
        st.bold = f.bold;
        st.italic = f.italic;
        st.underline = f.underline;
        st.strikeout = f.strikeout;
        st.font_name = f.name.clone();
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
            "textRotation" => st.text_rotation = s.parse::<u16>().ok(),
            "indent" => st.indent = s.parse::<u8>().unwrap_or(0),
            "shrinkToFit" => st.shrink_to_fit = s == "1" || s == "true",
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

fn excel_column_width_to_pixels(width: f64) -> f64 {
    // Excel stores widths in character units. rust_xlsxwriter's Calibri 11
    // conversion is 7 px per digit plus 5 px cell padding.
    let pixels = if width < 1.0 { width * 12.0 } else { width * 7.0 + 5.0 };
    pixels.clamp(16.0, 480.0)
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
 
fn resolve_ooxml_relationship_target(rels_path: &str, target: &str) -> Option<String> {
    let target = target.split(['?', '#']).next()?;
    if target.is_empty() || target.starts_with("//") { return None; }
    let base = if target.starts_with('/') {
        String::new()
    } else {
        let rels_dir = rels_path.rsplit_once('/')?.0;
        if let Some(prefix) = rels_dir.strip_suffix("/_rels") {
            prefix.to_string()
        } else if rels_dir == "_rels" {
            String::new()
        } else {
            return None;
        }
    };
    let mut parts: Vec<&str> = base.split('/').filter(|p| !p.is_empty()).collect();
    for part in target.trim_start_matches('/').split('/') {
        match part {
            "" | "." => {}
            ".." => { parts.pop()?; }
            value if value.contains(':') => return None,
            value => parts.push(value),
        }
    }
    Some(parts.join("/"))
}

fn verify_xlsx_package_integrity(path: &Path) -> Result<(), String> {
    let file = File::open(path).map_err(|e| format!("打开 XLSX 包失败: {e}"))?;
    let mut archive = ZipArchive::new(file).map_err(|e| format!("XLSX ZIP 中央目录损坏: {e}"))?;
    let mut names = HashSet::new();
    let mut xml_parts: HashMap<String, String> = HashMap::new();
    for index in 0..archive.len() {
        let mut entry = archive.by_index(index).map_err(|e| format!("读取 XLSX ZIP 条目失败: {e}"))?;
        let name = entry.name().map_err(|e| format!("读取 XLSX ZIP 条目名称失败: {e}"))?.to_string();
        if !names.insert(name.clone()) { return Err(format!("XLSX ZIP 存在重复条目: {name}")); }
        let is_xml = name == "[Content_Types].xml" || name.ends_with(".xml") || name.ends_with(".rels");
        if is_xml {
            if entry.size() > MAX_XML_BYTES { return Err(format!("XLSX XML 部件超过安全读取上限: {name}")); }
            let mut bytes = Vec::with_capacity(entry.size() as usize);
            entry.read_to_end(&mut bytes).map_err(|e| format!("XLSX ZIP CRC/数据校验失败 [{name}]: {e}"))?;
            let xml = String::from_utf8(bytes).map_err(|e| format!("XLSX XML 不是有效 UTF-8 [{name}]: {e}"))?;
            if !is_well_formed_xml(&xml) { return Err(format!("XLSX XML 语法错误: {name}")); }
            xml_parts.insert(name, xml);
        } else {
            std::io::copy(&mut entry, &mut std::io::sink()).map_err(|e| format!("XLSX ZIP CRC/数据校验失败 [{name}]: {e}"))?;
        }
    }
    let content_types = xml_parts.get("[Content_Types].xml").ok_or_else(|| "XLSX 包缺少 [Content_Types].xml".to_string())?;
    let mut overrides = Vec::new();
    let mut reader = XmlReader::from_str(content_types);
    loop {
        match reader.read_event() {
            Ok(Event::Start(e)) | Ok(Event::Empty(e)) if e.name().as_ref() == "Override" => {
                for attr in e.attributes().flatten() {
                    if attr.key.as_ref() == "PartName" {
                        let value = attr.normalized_value(XmlVersion::Implicit1_0).map_err(|e| format!("解析内容类型 PartName 失败: {e}"))?;
                        overrides.push(value.into_owned());
                    }
                }
            }
            Ok(Event::Eof) => break,
            Err(e) => return Err(format!("解析 [Content_Types].xml 失败: {e}")),
            _ => {}
        }
    }
    for part in overrides {
        let part = part.trim_start_matches('/');
        if !names.contains(part) { return Err(format!("内容类型声明指向不存在的部件: {part}")); }
    }
    for (rels_path, xml) in xml_parts.iter().filter(|(name, _)| name.ends_with(".rels")) {
        let mut reader = XmlReader::from_str(xml);
        loop {
            match reader.read_event() {
                Ok(Event::Start(e)) | Ok(Event::Empty(e)) if e.name().as_ref() == "Relationship" => {
                    let mut target = None;
                    let mut external = false;
                    for attr in e.attributes().flatten() {
                        match attr.key.as_ref() {
                            "Target" => target = Some(attr.normalized_value(XmlVersion::Implicit1_0).map_err(|e| format!("解析关系 Target 失败 [{rels_path}]: {e}"))?.into_owned()),
                            "TargetMode" => external = attr.normalized_value(XmlVersion::Implicit1_0).map(|v| v.eq_ignore_ascii_case("External")).unwrap_or(false),
                            _ => {}
                        }
                    }
                    if !external {
                        let target = target.ok_or_else(|| format!("关系缺少 Target 属性: {rels_path}"))?;
                        let resolved = resolve_ooxml_relationship_target(rels_path, &target).ok_or_else(|| format!("关系目标路径无效 [{rels_path}]: {target}"))?;
                        if !names.contains(&resolved) { return Err(format!("关系目标部件不存在 [{rels_path}]: {resolved}")); }
                    }
                }
                Ok(Event::Eof) => break,
                Err(e) => return Err(format!("解析关系文件失败 [{rels_path}]: {e}")),
                _ => {}
            }
        }
    }
    Ok(())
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


fn restore_defined_name_hidden_in_workbook_xml(
    xml: &str,
    defined_names: &[DefinedName],
) -> Result<String, String> {
    let hidden: HashSet<(String, Option<usize>)> = defined_names
        .iter()
        .filter(|name| name.hidden)
        .map(|name| (name.name.clone(), name.local_sheet_id))
        .collect();
    if hidden.is_empty() {
        return Ok(xml.to_string());
    }

    let mut reader = XmlReader::from_str(xml);
    let mut edits: Vec<(usize, usize, String)> = Vec::new();
    loop {
        match reader.read_event() {
            Ok(Event::Start(e)) | Ok(Event::Empty(e)) if e.name().as_ref().ends_with("definedName") => {
                let mut name = String::new();
                let mut local_sheet_id = None;
                let mut hidden_value = None;
                for attr in e.attributes().flatten() {
                    if let Ok(value) = attr.normalized_value(XmlVersion::Implicit1_0) {
                        match attr.key.as_ref() {
                            "name" => name = value.into_owned(),
                            "localSheetId" => local_sheet_id = value.parse::<usize>().ok(),
                            "hidden" => hidden_value = Some(value.into_owned()),
                            _ => {}
                        }
                    }
                }
                if hidden.contains(&(name, local_sheet_id)) {
                    let end = reader.buffer_position() as usize;
                    let start = xml[..end].rfind('<')
                        .ok_or_else(|| "定位 definedName XML 起始标签失败".to_string())?;
                    let tag_end = xml[start..end].rfind('>')
                        .map(|offset| start + offset)
                        .ok_or_else(|| "定位 definedName XML 标签结束符失败".to_string())?;
                    let tag = &xml[start..=tag_end];
                    let replacement = if hidden_value.as_deref() == Some("1")
                        || hidden_value.as_deref().is_some_and(|v| v.eq_ignore_ascii_case("true"))
                    {
                        tag.to_string()
                    } else if hidden_value.is_some() {
                        let attr_pos = tag.find(" hidden=")
                            .map(|offset| offset + 1)
                            .ok_or_else(|| "定位 definedName hidden 属性失败".to_string())?;
                        let value_start = tag[attr_pos..].find('=')
                            .map(|offset| attr_pos + offset + 1)
                            .ok_or_else(|| "解析 definedName hidden 属性失败".to_string())?;
                        let quote_pos = tag[value_start..].find(|ch| ch == '"' || ch == '\'')
                            .map(|offset| value_start + offset)
                            .ok_or_else(|| "解析 definedName hidden 属性引号失败".to_string())?;
                        let quote = tag.as_bytes()[quote_pos] as char;
                        let value_end = tag[quote_pos + 1..].find(quote)
                            .map(|offset| quote_pos + 1 + offset)
                            .ok_or_else(|| "解析 definedName hidden 属性值失败".to_string())?;
                        let mut updated = tag.to_string();
                        updated.replace_range(quote_pos + 1..value_end, "1");
                        updated
                    } else {
                        let insert_at = if tag.ends_with("/>") { tag.len() - 2 } else { tag.len() - 1 };
                        let mut updated = tag.to_string();
                        updated.insert_str(insert_at, " hidden=\"1\"");
                        updated
                    };
                    if replacement != tag {
                        edits.push((start, tag_end + 1, replacement));
                    }
                }
            }
            Ok(Event::Eof) => break,
            Err(error) => return Err(format!("解析 workbook.xml 失败: {error}")),
            _ => {}
        }
    }

    let mut output = xml.to_string();
    for (start, end, replacement) in edits.into_iter().rev() {
        output.replace_range(start..end, &replacement);
    }
    Ok(output)
}


/// 将 BIFF/OOXML 的 Excel 保留名称直接恢复到 workbook.xml。
/// rust_xlsxwriter 会拒绝通过 define_name() 写入 _xlnm.*，但这些名称是
/// SpreadsheetML 的合法内置名称，必须作为 OOXML 节点写入，而不能改名或丢弃。
fn restore_builtin_defined_names_xml(path: &Path, defined_names: &[DefinedName]) -> Result<(), String> {
    let builtins: Vec<_> = defined_names.iter()
        .filter(|name| canonical_defined_name(&name.name).starts_with("_xlnm."))
        .collect();
    if builtins.is_empty() {
        return Ok(());
    }

    let source = File::open(path).map_err(|e| format!("重新打开临时 XLSX 失败: {e}"))?;
    let mut archive = ZipArchive::new(source).map_err(|e| format!("读取临时 XLSX ZIP 失败: {e}"))?;
    let rewrite_path = path.with_extension("builtin-names.tmp.xlsx");
    let guard = TempFileGuard(rewrite_path.clone());
    let target = File::create(&rewrite_path).map_err(|e| format!("创建内置命名区域临时文件失败: {e}"))?;
    let mut writer = ZipWriter::new(target);
    let mut found_workbook = false;

    for index in 0..archive.len() {
        let mut entry = archive.by_index(index).map_err(|e| format!("读取 XLSX ZIP 条目失败: {e}"))?;
        let name = entry.name().map_err(|e| format!("读取 XLSX ZIP 条目名称失败: {e}"))?.to_string();
        let is_dir = entry.is_dir();
        let mut data = Vec::new();
        entry.read_to_end(&mut data).map_err(|e| format!("读取 XLSX 部件 [{name}] 失败: {e}"))?;

        if !is_dir && name == "xl/workbook.xml" {
            let mut xml = String::from_utf8(data).map_err(|e| format!("workbook.xml 不是 UTF-8: {e}"))?;
            let mut current_archive = ZipArchive::new(File::open(path)
                .map_err(|e| format!("重新解析内置命名区域失败: {e}"))?)
                .map_err(|e| format!("重新解析内置命名区域 ZIP 失败: {e}"))?;
            let current = parse_workbook_xml_meta(&mut current_archive).defined_names;
            let mut nodes = String::new();

            for expected in &builtins {
                if let Some(actual) = current.iter().find(|actual| {
                    canonical_defined_name(&actual.name) == canonical_defined_name(&expected.name)
                        && actual.local_sheet_id == expected.local_sheet_id
                }) {
                    let expected_formula = normalize_defined_name_formula(&expected.formula);
                    let actual_formula = normalize_defined_name_formula(&actual.formula);
                    // 自动筛选名称由 rust_xlsxwriter 根据工作表 autoFilter
                    // 自动生成；其公式引号格式可能与 BIFF 原始公式不同。
                    // 名称、作用域与 hidden 仍由后续完整性校验严格核对。
                    if canonical_defined_name(&expected.name) != "_xlnm._FilterDatabase"
                        && expected_formula != actual_formula
                    {
                        return Err(format!(
                            "恢复内置命名区域 [{}] 失败：自动生成的公式与源文件不一致",
                            expected.name
                        ));
                    }
                    continue;
                }

                let canonical_name = canonical_defined_name(&expected.name);
                let name = quick_xml::escape::escape(&canonical_name);
                let normalized_formula = normalize_defined_name_formula(&expected.formula);
                let formula = quick_xml::escape::escape(&normalized_formula);
                let mut attrs = format!("name=\"{name}\"");
                if let Some(sheet_id) = expected.local_sheet_id {
                    attrs.push_str(&format!(" localSheetId=\"{sheet_id}\""));
                }
                if expected.hidden {
                    attrs.push_str(" hidden=\"1\"");
                }
                nodes.push_str(&format!("<definedName {attrs}>{formula}</definedName>"));
            }

            if !nodes.is_empty() {
                if let Some(position) = xml.find("</definedNames>") {
                    xml.insert_str(position, &nodes);
                } else if let Some(position) = xml.find("</workbook>") {
                    xml.insert_str(position, &format!("<definedNames>{nodes}</definedNames>"));
                } else {
                    return Err("workbook.xml 缺少 workbook 结束标签，无法恢复内置命名区域".to_string());
                }
            }
            data = xml.into_bytes();
            found_workbook = true;
        }

        if is_dir {
            writer.add_directory(name, SimpleFileOptions::default())
                .map_err(|e| format!("复制 XLSX 目录失败: {e}"))?;
        } else {
            writer.start_file(name, SimpleFileOptions::default())
                .map_err(|e| format!("复制 XLSX 部件失败: {e}"))?;
            writer.write_all(&data).map_err(|e| format!("写入 XLSX 部件失败: {e}"))?;
        }
    }
    if !found_workbook {
        return Err("导出 XLSX 缺少 xl/workbook.xml，无法恢复内置命名区域".to_string());
    }
    writer.finish().map_err(|e| format!("完成内置命名区域 ZIP 重写失败: {e}"))?;
    replace_file_safely(&rewrite_path, path, false)?;
    drop(guard);
    Ok(())
}

/// 将模型中的命名定义 hidden 属性注回 workbook.xml，避免写入器丢失该 OOXML 属性。
fn restore_defined_name_hidden_xml(path: &Path, defined_names: &[DefinedName]) -> Result<(), String> {
    if !defined_names.iter().any(|name| name.hidden) {
        return Ok(());
    }
    let source = File::open(path).map_err(|e| format!("重新打开临时 XLSX 失败: {e}"))?;
    let mut archive = ZipArchive::new(source).map_err(|e| format!("读取临时 XLSX ZIP 失败: {e}"))?;
    let rewrite_path = path.with_extension("definednames.tmp.xlsx");
    let guard = TempFileGuard(rewrite_path.clone());
    let target = File::create(&rewrite_path).map_err(|e| format!("创建命名定义临时文件失败: {e}"))?;
    let mut writer = ZipWriter::new(target);
    let mut found_workbook = false;

    for index in 0..archive.len() {
        let mut entry = archive.by_index(index).map_err(|e| format!("读取 XLSX ZIP 条目失败: {e}"))?;
        let name = entry.name().map_err(|e| format!("读取 XLSX ZIP 条目名称失败: {e}"))?.to_string();
        let is_dir = entry.is_dir();
        let mut data = Vec::new();
        entry.read_to_end(&mut data).map_err(|e| format!("读取 XLSX 部件 [{name}] 失败: {e}"))?;
        if !is_dir && name == "xl/workbook.xml" {
            let xml = String::from_utf8(data).map_err(|e| format!("workbook.xml 不是 UTF-8: {e}"))?;
            data = restore_defined_name_hidden_in_workbook_xml(&xml, defined_names)?.into_bytes();
            found_workbook = true;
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
    if !found_workbook {
        return Err("导出 XLSX 缺少 xl/workbook.xml，无法恢复命名定义 hidden 属性".to_string());
    }
    writer.finish().map_err(|e| format!("完成 XLSX ZIP 重写失败: {e}"))?;
    replace_file_safely(&rewrite_path, path, false)?;
    drop(guard);
    Ok(())
}

/// 把 xl/ 下未建模的部件路径转换成用户能看懂的功能名。
fn unsupported_part_label(part: &str) -> String {
    let label = if part.starts_with("xl/charts/") {
        "图表"
    } else if part.starts_with("xl/drawings/") {
        "图形/图片对象"
    } else if part.starts_with("xl/media/") {
        "图片文件"
    } else if part.starts_with("xl/pivotTables/") || part.starts_with("xl/pivotCache/") {
        "数据透视表"
    } else if part.starts_with("xl/tables/") {
        "表格（ListObject）"
    } else if part.starts_with("xl/comments") || part.starts_with("xl/threadedComments") {
        "批注"
    } else if part.starts_with("xl/externalLinks/") {
        "外部工作簿链接"
    } else if part.contains("vbaProject") {
        "VBA 宏工程"
    } else if part.starts_with("xl/embeddings/")
        || part.starts_with("xl/ctrlProps/")
        || part.starts_with("xl/activeX/")
    {
        "嵌入对象/控件"
    } else if part.starts_with("xl/customXml/") || part.starts_with("xl/metadata") {
        "自定义 XML/元数据"
    } else if part.starts_with("xl/printerSettings/") {
        "打印机设置"
    } else if part.starts_with("xl/persons/") {
        "批注作者信息"
    } else {
        return format!("扩展部件（{part}）");
    };
    label.to_string()
}

/// Calamine 可能把 OOXML 中以数值类型存储、但带有自定义显示格式的单元格返回为文本。
/// OOXML 的 c/@t 缺省或为 "n" 时，单元格底层值就是数值；应以原始 <v> 为准恢复类型，
/// 不应依赖解析后的样式表判断（样式映射可能因第三方格式或自定义格式而不完整）。
fn restore_zero_padded_numeric_cells(sheet: &mut SheetData, xml: &str) {
    let mut reader = XmlReader::from_str(xml);
    let mut current: Option<(usize, usize, bool)> = None;
    let mut in_value = false;
    let mut raw_value = String::new();

    loop {
        match reader.read_event() {
            Ok(Event::Start(element)) if element.name().as_ref() == "c" => {
                let mut coordinate = None;
                let mut numeric_storage = true;
                for attribute in element.attributes().flatten() {
                    let Ok(value) = std::str::from_utf8(attribute.value.as_bytes()) else {
                        continue;
                    };
                    match attribute.key.as_ref() {
                        "r" => coordinate = parse_excel_coord(value),
                        "t" => numeric_storage = value.is_empty() || value == "n",
                        _ => {}
                    }
                }
                current = coordinate.map(|(row, col)| (row, col, numeric_storage));
                raw_value.clear();
                in_value = false;
            }
            Ok(Event::Start(element)) if element.name().as_ref() == "v" => {
                in_value = current.is_some();
            }
            Ok(Event::Text(element)) if in_value => {
                raw_value.push_str(element.as_ref());
            }
            Ok(Event::End(element)) if element.name().as_ref() == "v" => {
                in_value = false;
            }
            Ok(Event::End(element)) if element.name().as_ref() == "c" => {
                if let Some((row, col, numeric_storage)) = current.take() {
                    if numeric_storage && !sheet.formulas.contains_key(&(row, col)) {
                        if let Ok(value) = raw_value.parse::<f64>() {
                            if value.is_finite() {
                                if let Some(cell) = sheet.rows.get_mut(row).and_then(|cells| cells.get_mut(col)) {
                                    if cell.kind == CellKind::Text {
                                        cell.text = format_plain_number(value);
                                        cell.kind = CellKind::Number;
                                    }
                                }
                            }
                        }
                    }
                }
                raw_value.clear();
                in_value = false;
            }
            Ok(Event::Eof) => break,
            Err(_) => break,
            _ => {}
        }
    }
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
                    // 计算链只是缓存，Excel/WPS 会按需重建，丢失无害。
                    | "xl/calcChain.xml"
            ) || (name.starts_with("xl/worksheets/sheet")
                && name.ends_with(".xml")
                && !name.contains("/_rels/"))
                // 工作表关系文件只描述超链接/表格等引用，对应功能已单独提示。
                || (name.starts_with("xl/worksheets/_rels/") && name.ends_with(".rels"));
            if name.starts_with("xl/") && !supported_core_part {
                if name.starts_with("xl/printerSettings/") {
                    workbook.risk_info.mark_layout_loss("页面设置与打印布局");
                } else {
                    let label = unsupported_part_label(name.as_str());
                    workbook.risk_info.mark_unsupported(&label);
                }
            }
    }


    let external_link_parts: Vec<String> = archive.file_names()
        .filter_map(|name| name.ok().map(|value| value.to_string()))
        .filter(|name| {
            let lower = name.to_ascii_lowercase();
            lower.starts_with("xl/externallinks/externallink")
                && lower.ends_with(".xml")
                && !lower.ends_with(".rels")
        })
        .collect();
    for part in external_link_parts {
        match parse_external_workbook_link(&mut archive, &part) {
            Some(mut link) => {
                let (directory, file_name) = match part.rsplit_once('/') {
                    Some(value) => value,
                    None => {
                        workbook.risk_info.metadata_scan_incomplete = true;
                        continue;
                    }
                };
                let rels_path = format!("{directory}/_rels/{file_name}.rels");
                match (read_zip_bytes(&mut archive, &part), read_zip_bytes(&mut archive, &rels_path)) {
                    (Some(xml), Some(rels_xml)) => {
                        link.ooxml_part_path = Some(part.clone());
                        link.ooxml_xml = Some(xml);
                        link.ooxml_rels_xml = Some(rels_xml);
                        workbook.risk_info.external_workbook_links.push(link);
                    }
                    _ => {
                        workbook.risk_info.metadata_scan_incomplete = true;
                        workbook.risk_info.notes.push(format!("无法读取外部工作簿链接原始部件: {part}"));
                    }
                }
            }
            None => {
                workbook.risk_info.metadata_scan_incomplete = true;
                workbook.risk_info.notes.push(format!("无法完整解析外部工作簿链接元数据: {part}"));
            }
        }
    }

    // OOXML 外部链接文件丢失时，部分读取器会把缓存公式值报告为 #REF!。
    // 仅对确实包含 externalLink 部件的工作簿，将独立的 #REF! 占位公式回退到缓存/空白值；
    // 复杂公式中的真实 #REF! 错误仍按原样保留。
    if workbook.risk_info.has_external_links {
        for sheet in &mut workbook.sheets {
            let unresolved: Vec<(usize, usize)> = sheet.formulas.iter()
                .filter(|(_, formula)| formula.trim().eq_ignore_ascii_case("=#REF!"))
                .map(|(&(row, col), _)| (row, col))
                .collect();
            for (row, col) in unresolved {
                preserve_external_formula_cache_or_blank(sheet, row, col);
            }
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
        workbook
            .risk_info
            .mark_unsupported("VeryHidden 工作表状态");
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
        restore_zero_padded_numeric_cells(sheet, &sheet_xml);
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
                            workbook
                                .risk_info
                                .mark_unsupported("非冻结的拆分窗格");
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
                            workbook
                                .risk_info
                                .mark_unsupported("筛选/排序状态");
                        }
                    }
                    "hyperlink" => workbook.risk_info.mark_unsupported("超链接"),
                    "sheetProtection" => workbook.risk_info.mark_unsupported("工作表保护"),
                    "tableParts" => workbook.risk_info.mark_unsupported("表格（ListObject）"),
                    "pageSetup" | "pageMargins" | "printOptions" | "headerFooter" => {
                        workbook.risk_info.mark_layout_loss("页面设置与打印布局")
                    }
                    "drawing" | "legacyDrawing" => {
                        workbook.risk_info.mark_unsupported("图形/图片对象")
                    }
                    "oleObjects" | "controls" => workbook.risk_info.mark_unsupported("OLE 对象/控件"),
                    "extLst" => workbook.risk_info.mark_unsupported("扩展功能列表（extLst）"),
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
                                    let px = excel_column_width_to_pixels(f64::from(w)) as f32;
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
                                // Explicit styled blank cells may carry font, alignment, or
                                // number-format semantics even without a fill or border. Restore
                                // every bounded OOXML cell record so trailing formatted rows survive
                                // Calamine's used-range truncation.
                                if r < sheet.rows.len() && c < sheet.rows[r].len() {
                                    sheet.rows[r][c].style_idx = style_id;
                                } else if r < 20_000 && c < 500 {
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

fn xlsxwriter_rotation(rotation: u16) -> Option<i16> {
    match rotation {
        0 => None,
        1..=90 => Some(rotation as i16),
        91..=180 => Some(90 - rotation as i16),
        255 => Some(270),
        _ => None,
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
    if st.underline {
        fmt = fmt.set_underline(FormatUnderline::Single);
    }
    if st.strikeout {
        fmt = fmt.set_font_strikethrough();
    }
    if let Some(name) = &st.font_name {
        fmt = fmt.set_font_name(name);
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
    if let Some(rotation) = st.text_rotation.and_then(xlsxwriter_rotation) {
        fmt = fmt.set_rotation(rotation);
    }
    if st.indent > 0 {
        fmt = fmt.set_indent(st.indent);
    }
    if st.shrink_to_fit {
        fmt = fmt.set_shrink();
    }
    if let Some(nf) = &st.num_fmt {
        fmt = fmt.set_num_format(nf);
    }
    // rust_xlsxwriter 0.102 的 set_align() 会根据 FormatAlign 变体分别更新
    // Alignment.horizontal 或 Alignment.vertical；两次调用可以组合水平和垂直对齐。
    match st.v_align {
        VAlign::Top => fmt = fmt.set_align(FormatAlign::Top),
        VAlign::Center => fmt = fmt.set_align(FormatAlign::VerticalCenter),
        VAlign::Bottom => fmt = fmt.set_align(FormatAlign::Bottom),
    }
    match st.h_align {
        HAlign::Left => fmt = fmt.set_align(FormatAlign::Left),
        HAlign::Center => fmt = fmt.set_align(FormatAlign::Center),
        HAlign::Right => fmt = fmt.set_align(FormatAlign::Right),
        HAlign::General => {}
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

fn saved_cell_matches(
    expected: &CellValue,
    actual: Option<&Data>,
    expected_error: Option<&str>,
) -> bool {
    let Some(actual) = actual else {
        return expected_error.is_none()
            && expected.text.is_empty()
            && expected.kind == CellKind::Empty;
    };

    if let Some(expected_error) = expected_error {
        return matches!(actual, Data::Error(error) if {
            calamine_error_text(error) == expected_error
        });
    }

    match expected.kind {
        CellKind::Empty => matches!(actual, Data::Empty) || matches!(actual, Data::String(value) if value.is_empty()),
        CellKind::Text => matches!(actual, Data::String(value) if value == &expected.text),
        CellKind::Error => match actual {
            Data::Error(error) => {
                calamine_error_text(error) == expected.text
            }
            Data::String(value) => value == &expected.text,
            _ => false,
        },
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

fn preserve_external_formula_cache_or_blank(sheet: &mut SheetData, row: usize, col: usize) {
    if let Some(cell) = sheet.rows.get_mut(row).and_then(|cells| cells.get_mut(col)) {
        // Keep any cached value supplied by the workbook reader. If the only available
        // value is the synthetic #REF! produced for a missing external workbook, show
        // an empty/default cell instead of inventing an error value.
        if cell.kind == CellKind::Error && cell.text.eq_ignore_ascii_case("#REF!") {
            cell.text.clear();
            cell.kind = CellKind::Empty;
            cell.date_serial = None;
        }
    }
    // Do not let a later recalculation replace the preserved cache with #REF!.
    sheet.formulas.remove(&(row, col));
}

fn blank_cell_has_visible_style(style: &CellStyle) -> bool {
    style.bg_color.is_some()
        || style.border_left.style != BorderStyle::None
        || style.border_right.style != BorderStyle::None
        || style.border_top.style != BorderStyle::None
        || style.border_bottom.style != BorderStyle::None
}

fn blank_cell_visible_style_is_preserved(expected: &CellStyle, actual: &CellStyle) -> bool {
    expected.bg_color == actual.bg_color
        && expected.border_top.style == actual.border_top.style
        && expected.border_bottom.style == actual.border_bottom.style
        && expected.border_left.style == actual.border_left.style
        && expected.border_right.style == actual.border_right.style
        && expected.border_top.color.is_none_or(|value| actual.border_top.color == Some(value))
        && expected.border_bottom.color.is_none_or(|value| actual.border_bottom.color == Some(value))
        && expected.border_left.color.is_none_or(|value| actual.border_left.color == Some(value))
        && expected.border_right.color.is_none_or(|value| actual.border_right.color == Some(value))
}

fn style_is_preserved(expected: &CellStyle, actual: &CellStyle) -> bool {
    // Excel/XlsxWriter 的格式语义：缩进会覆盖不兼容的水平对齐；同时设置 wrapText 与
    // shrinkToFit 时，写入器优先保留自动换行。此两种冲突组合按实际生效属性校验。
    expected.bold == actual.bold
        && expected.italic == actual.italic
        && expected.underline == actual.underline
        && expected.strikeout == actual.strikeout
        && expected.font_name.as_ref().is_none_or(|value| actual.font_name.as_ref() == Some(value))
        && expected.font_size.is_none_or(|value| actual.font_size.is_some_and(|got| (value - got).abs() < 0.02))
        && expected.font_color.is_none_or(|value| actual.font_color == Some(value))
        && expected.text_rotation.is_none_or(|value| actual.text_rotation == Some(value))
        && (expected.indent == 0 || expected.indent == actual.indent)
        && (!expected.shrink_to_fit || actual.shrink_to_fit || expected.wrap_text)
        && expected.bg_color.is_none_or(|value| actual.bg_color == Some(value))
        && expected.border_top.style == actual.border_top.style
        && expected.border_bottom.style == actual.border_bottom.style
        && expected.border_left.style == actual.border_left.style
        && expected.border_right.style == actual.border_right.style
        && expected.border_top.color.is_none_or(|value| actual.border_top.color == Some(value))
        && expected.border_bottom.color.is_none_or(|value| actual.border_bottom.color == Some(value))
        && expected.border_left.color.is_none_or(|value| actual.border_left.color == Some(value))
        && expected.border_right.color.is_none_or(|value| actual.border_right.color == Some(value))
        && (expected.h_align == HAlign::General || expected.indent > 0 || expected.h_align == actual.h_align)
        && (expected.v_align == VAlign::Center || expected.v_align == actual.v_align)
        && (!expected.wrap_text || actual.wrap_text)
        && expected.num_fmt.as_ref().is_none_or(|value| actual.num_fmt.as_ref() == Some(value))
}

fn extract_xf_xml_fragment(styles_xml: &str, style_idx: usize) -> Option<String> {
    let section_start = styles_xml.find("<cellXfs")?;
    let section_end = styles_xml[section_start..].find("</cellXfs>")? + section_start;
    let section = &styles_xml[section_start..section_end];
    let starts: Vec<usize> = section
        .match_indices("<xf")
        .filter_map(|(index, marker)| {
            let next = section[index + marker.len()..].chars().next()?;
            (next.is_ascii_whitespace() || next == '>').then_some(index)
        })
        .collect();
    let start = *starts.get(style_idx)?;
    let fragment = &section[start..];
    if let Some(end) = fragment.find("</xf>") {
        Some(fragment[..end + "</xf>".len()].to_string())
    } else {
        let end = fragment.find("/>")? + 2;
        Some(fragment[..end].to_string())
    }
}

fn style_difference_summary(expected: &CellStyle, actual: &CellStyle) -> String {
    let mut differences = Vec::new();
    macro_rules! compare {
        ($name:literal, $different:expr) => {
            if $different { differences.push($name.to_string()); }
        };
    }
    // 与 style_is_preserved 使用相同的“源值存在时才强制校验”规则，
    // 避免把写入器补齐的默认属性误报为真正差异。
    compare!("bold", expected.bold != actual.bold);
    compare!("italic", expected.italic != actual.italic);
    compare!("underline", expected.underline != actual.underline);
    compare!("strikeout", expected.strikeout != actual.strikeout);
    compare!("font_name", expected.font_name.as_ref()
        .is_some_and(|value| actual.font_name.as_ref() != Some(value)));
    compare!("font_size", expected.font_size
        .is_some_and(|value| actual.font_size.is_none_or(|got| (value - got).abs() >= 0.02)));
    compare!("font_color", expected.font_color
        .is_some_and(|value| actual.font_color != Some(value)));
    compare!("text_rotation", expected.text_rotation
        .is_some_and(|value| actual.text_rotation != Some(value)));
    compare!("indent", expected.indent != 0 && expected.indent != actual.indent);
    compare!("shrink_to_fit", expected.shrink_to_fit
        && !actual.shrink_to_fit && !expected.wrap_text);
    compare!("fill", expected.bg_color
        .is_some_and(|value| actual.bg_color != Some(value)));
    compare!("border_top_style", expected.border_top.style != actual.border_top.style);
    compare!("border_bottom_style", expected.border_bottom.style != actual.border_bottom.style);
    compare!("border_left_style", expected.border_left.style != actual.border_left.style);
    compare!("border_right_style", expected.border_right.style != actual.border_right.style);
    compare!("border_top_color", expected.border_top.color
        .is_some_and(|value| actual.border_top.color != Some(value)));
    compare!("border_bottom_color", expected.border_bottom.color
        .is_some_and(|value| actual.border_bottom.color != Some(value)));
    compare!("border_left_color", expected.border_left.color
        .is_some_and(|value| actual.border_left.color != Some(value)));
    compare!("border_right_color", expected.border_right.color
        .is_some_and(|value| actual.border_right.color != Some(value)));
    compare!("horizontal_alignment", expected.h_align != HAlign::General
        && expected.indent == 0 && expected.h_align != actual.h_align);
    if expected.v_align != VAlign::Center && expected.v_align != actual.v_align {
        differences.push(format!(
            "vertical_alignment(source={:?}, exported={:?})",
            expected.v_align, actual.v_align
        ));
    }
    compare!("wrap_text", expected.wrap_text && !actual.wrap_text);
    compare!("number_format", expected.num_fmt.as_ref()
        .is_some_and(|value| actual.num_fmt.as_ref() != Some(value)));
    if differences.is_empty() {
        "校验规则未通过，但字段级快照未发现直接差异".to_string()
    } else {
        format!(
            "{}（源 numFmt={:?}，导出 numFmt={:?}）",
            differences.join("、"),
            expected.num_fmt,
            actual.num_fmt
        )
    }
}

/// 对每个源文件中显式使用的单元格样式做语义往返校验。
/// Calamine 不暴露样式，因此直接读取导出 XLSX 的 worksheet XML 与 styles.xml。
fn verify_saved_styles(
    tmp_path: &Path,
    expected: &WorkbookData,
    written_names: &[String],
) -> Result<(), String> {
    let file = File::open(tmp_path).map_err(|e| format!("样式校验失败：重新打开 XLSX 失败: {e}"))?;
    let mut archive = ZipArchive::new(file).map_err(|e| format!("样式校验失败：读取 XLSX ZIP 失败: {e}"))?;
    let theme = read_zip_string(&mut archive, "xl/theme/theme1.xml")
        .filter(|xml| is_well_formed_xml(xml))
        .map(|xml| parse_theme_colors(&xml))
        .unwrap_or_else(default_office_theme);
    let styles_xml = read_zip_string(&mut archive, "xl/styles.xml")
        .ok_or_else(|| "样式校验失败：导出文件缺少 xl/styles.xml".to_string())?;
    if !is_well_formed_xml(&styles_xml) {
        return Err("样式校验失败：导出 styles.xml 不是合法 XML".to_string());
    }
    let actual_styles = parse_styles_xml(&styles_xml, &theme);
    let meta = parse_workbook_xml_meta(&mut archive);

    for (sheet_index, sheet) in expected.sheets.iter().enumerate() {
        let sheet_name = written_names.get(sheet_index)
            .ok_or_else(|| "样式校验失败：工作表名称映射缺失".to_string())?;
        let sheet_path = meta.sheet_paths.get(sheet_name)
            .ok_or_else(|| format!("样式校验失败：找不到工作表 [{sheet_name}] 的 XML 路径"))?;
        let xml = read_zip_string(&mut archive, sheet_path)
            .ok_or_else(|| format!("样式校验失败：无法读取工作表 [{sheet_name}] XML"))?;
        let mut actual_cell_styles = HashMap::new();
        let mut reader = XmlReader::from_str(&xml);
        loop {
            match reader.read_event() {
                Ok(Event::Start(element)) | Ok(Event::Empty(element)) if element.name().as_ref() == "c" => {
                    let mut coordinate = None;
                    let mut style_id = 0usize;
                    for attribute in element.attributes().flatten() {
                        let Ok(value) = std::str::from_utf8(attribute.value.as_bytes()) else { continue; };
                        match attribute.key.as_ref() {
                            "r" => coordinate = parse_excel_coord(value),
                            "s" => style_id = value.parse::<usize>().unwrap_or(usize::MAX),
                            _ => {}
                        }
                    }
                    if let Some(coordinate) = coordinate {
                        actual_cell_styles.insert(coordinate, style_id);
                    }
                }
                Ok(Event::Eof) => break,
                Err(error) => return Err(format!("样式校验失败：解析工作表 [{sheet_name}] XML 失败: {error}")),
                _ => {}
            }
        }

        for (row_index, row) in sheet.rows.iter().enumerate() {
            for (col_index, cell) in row.iter().enumerate() {
                if cell.style_idx == 0 { continue; }
                let expected_style = sheet.styles.get(cell.style_idx as usize)
                    .ok_or_else(|| format!("样式校验失败：源工作表 [{}] 单元格 {}{} 引用了不存在的样式索引 {}",
                        sheet.name, col_to_excel_name(col_index), row_index + 1, cell.style_idx))?;
                // Empty cells often carry irrelevant font/alignment/number-format metadata.
                // Verify only their visible fill/border properties; content cells still get
                // the complete style comparison below.
                let is_blank = cell.kind == CellKind::Empty
                    && cell.text.is_empty()
                    && !sheet.formulas.contains_key(&(row_index, col_index));
                if is_blank && !blank_cell_has_visible_style(expected_style) {
                    continue;
                }
                let actual_id = actual_cell_styles.get(&(row_index, col_index))
                    .ok_or_else(|| format!("样式校验失败：工作表 [{sheet_name}] 单元格 {}{} 的样式记录丢失",
                        col_to_excel_name(col_index), row_index + 1))?;
                let actual_style = actual_styles.get(*actual_id)
                    .ok_or_else(|| format!("样式校验失败：工作表 [{sheet_name}] 单元格 {}{} 引用了不存在的 XLSX 样式 {}",
                        col_to_excel_name(col_index), row_index + 1, actual_id))?;
                let preserved = if is_blank {
                    blank_cell_visible_style_is_preserved(expected_style, actual_style)
                } else {
                    style_is_preserved(expected_style, actual_style)
                };
                if !preserved {
                    let coordinate = format!("{}{}", col_to_excel_name(col_index), row_index + 1);
                    let details = style_difference_summary(expected_style, actual_style);
                    let exported_xf = extract_xf_xml_fragment(&styles_xml, *actual_id)
                        .unwrap_or_else(|| "<xf XML unavailable>".to_string());
                    return Err(format!(
                        "样式校验失败：工作表 [{sheet_name}] 单元格 {coordinate} 的格式发生变化；源样式索引 {}，导出样式索引 {}；差异属性：{details}；导出 xf XML：{exported_xf}。已阻止导出不完整文件",
                        cell.style_idx, actual_id
                    ));
                }
            }
        }
    }
    Ok(())
}

/// 验证工作表可见性、冻结窗格、筛选范围及隐藏行列等关键 ET 元数据。
fn verify_saved_sheet_metadata(
    tmp_path: &Path,
    expected: &WorkbookData,
    layouts: &[SheetLayoutState],
    written_names: &[String],
) -> Result<(), String> {
    let file = File::open(tmp_path).map_err(|e| format!("工作表元数据校验失败：打开 XLSX 失败: {e}"))?;
    let mut archive = ZipArchive::new(file).map_err(|e| format!("工作表元数据校验失败：读取 XLSX ZIP 失败: {e}"))?;
    let meta = parse_workbook_xml_meta(&mut archive);

    for (index, sheet) in expected.sheets.iter().enumerate() {
        let name = written_names.get(index).ok_or_else(|| "工作表元数据校验失败：工作表名称映射缺失".to_string())?;
        if sheet.hidden != meta.hidden_sheets.contains(name) {
            return Err(format!("工作表元数据校验失败：工作表 [{name}] 的隐藏状态发生变化"));
        }
        let path = meta.sheet_paths.get(name)
            .ok_or_else(|| format!("工作表元数据校验失败：找不到工作表 [{name}] 的 XML 路径"))?;
        let xml = read_zip_string(&mut archive, path)
            .ok_or_else(|| format!("工作表元数据校验失败：无法读取工作表 [{name}] XML"))?;

        let mut pane: Option<(usize, usize)> = None;
        let mut auto_filter = None;
        let mut hidden_rows = HashSet::new();
        let mut hidden_cols = HashSet::new();
        let mut row_heights: HashMap<usize, f64> = HashMap::new();
        let mut col_widths: HashMap<usize, f64> = HashMap::new();
        let mut reader = XmlReader::from_str(&xml);
        loop {
            match reader.read_event() {
                Ok(Event::Start(element)) | Ok(Event::Empty(element)) => {
                    match element.name().as_ref() {
                        "pane" => {
                            let mut state = None;
                            let mut x_split = 0usize;
                            let mut y_split = 0usize;
                            for attribute in element.attributes().flatten() {
                                let Ok(value) = std::str::from_utf8(attribute.value.as_bytes()) else { continue; };
                                match attribute.key.as_ref() {
                                    "state" => state = Some(value.to_string()),
                                    "xSplit" => x_split = value.parse().unwrap_or(0),
                                    "ySplit" => y_split = value.parse().unwrap_or(0),
                                    _ => {}
                                }
                            }
                            if matches!(state.as_deref(), Some("frozen" | "frozenSplit")) {
                                pane = Some((y_split, x_split));
                            }
                        }
                        "autoFilter" => {
                            for attribute in element.attributes().flatten() {
                                if attribute.key.as_ref() == "ref" {
                                    if let Ok(value) = std::str::from_utf8(attribute.value.as_bytes()) {
                                        auto_filter = parse_auto_filter_range(value);
                                    }
                                }
                            }
                        }
                        "row" => {
                            let mut row = None;
                            let mut height = None;
                            let mut hidden = false;
                            for attribute in element.attributes().flatten() {
                                let Ok(value) = std::str::from_utf8(attribute.value.as_bytes()) else { continue; };
                                match attribute.key.as_ref() {
                                    "r" => row = value.parse::<usize>().ok(),
                                    "ht" => height = value.parse::<f64>().ok(),
                                    "hidden" => hidden = value == "1" || value.eq_ignore_ascii_case("true"),
                                    _ => {}
                                }
                            }
                            if let Some(row) = row.filter(|row| *row > 0) {
                                if hidden { hidden_rows.insert(row - 1); }
                                if let Some(height) = height { row_heights.insert(row - 1, height); }
                            }
                        }
                        "col" => {
                            let mut first = None;
                            let mut last = None;
                            let mut width = None;
                            let mut hidden = false;
                            for attribute in element.attributes().flatten() {
                                let Ok(value) = std::str::from_utf8(attribute.value.as_bytes()) else { continue; };
                                match attribute.key.as_ref() {
                                    "min" => first = value.parse::<usize>().ok(),
                                    "max" => last = value.parse::<usize>().ok(),
                                    "width" => width = value.parse::<f64>().ok(),
                                    "hidden" => hidden = value == "1" || value.eq_ignore_ascii_case("true"),
                                    _ => {}
                                }
                            }
                            if let (Some(first), Some(last)) = (first, last) {
                                if first > 0 && last >= first && last - first <= 16_384 {
                                    if hidden { hidden_cols.extend((first - 1)..last); }
                                    if let Some(width) = width {
                                        for column in (first - 1)..last { col_widths.insert(column, width); }
                                    }
                                }
                            }
                        }
                        _ => {}
                    }
                }
                Ok(Event::Eof) => break,
                Err(error) => return Err(format!("工作表元数据校验失败：解析工作表 [{name}] XML 失败: {error}")),
                _ => {}
            }
        }

        if sheet.auto_filter_range != auto_filter {
            return Err(format!("工作表元数据校验失败：工作表 [{name}] 的自动筛选范围发生变化"));
        }
        if let Some(layout) = layouts.get(index) {
            if (layout.freeze_rows > 0 || layout.freeze_cols > 0)
                && pane != Some((layout.freeze_rows, layout.freeze_cols))
            {
                return Err(format!("工作表元数据校验失败：工作表 [{name}] 的冻结窗格发生变化"));
            }
            if layout.freeze_rows == 0 && layout.freeze_cols == 0 && pane.is_some() {
                return Err(format!("工作表元数据校验失败：工作表 [{name}] 意外增加了冻结窗格"));
            }
            if hidden_rows != sheet.hidden_rows_hint {
                return Err(format!("工作表元数据校验失败：工作表 [{name}] 的隐藏行集合发生变化"));
            }
            if hidden_cols != layout.hidden_cols {
                return Err(format!("工作表元数据校验失败：工作表 [{name}] 的隐藏列集合发生变化"));
            }
            for (row_index, expected_px) in layout.row_heights.iter().enumerate() {
                if (*expected_px - 24.0).abs() <= 1.0 { continue; }
                let expected_points = f64::from(*expected_px) / 1.333;
                let actual_points = row_heights.get(&row_index).copied().ok_or_else(|| {
                    format!("工作表元数据校验失败：工作表 [{name}] 第 {} 行行高记录丢失", row_index + 1)
                })?;
                if (actual_points - expected_points).abs() > 0.15 {
                    return Err(format!(
                        "工作表元数据校验失败：工作表 [{name}] 第 {} 行行高发生变化（源像素={expected_px:.3}，期望点数={expected_points:.3}，导出点数={actual_points:.3}，差值={:.3}）",
                        row_index + 1,
                        (actual_points - expected_points).abs()
                    ));
                }
            }
            for (column_index, expected_px) in layout.col_widths.iter().enumerate() {
                if layout.hidden_cols.contains(&column_index) { continue; }
                let actual_width = col_widths.get(&column_index).copied().ok_or_else(|| {
                    format!("工作表元数据校验失败：工作表 [{name}] 第 {} 列列宽记录丢失", column_index + 1)
                })?;
                let actual_px = excel_column_width_to_pixels(actual_width);
                if (actual_px - f64::from(*expected_px)).abs() > 1.5 {
                    return Err(format!(
                        "工作表元数据校验失败：工作表 [{name}] 第 {} 列列宽发生变化（源像素={expected_px:.2}，导出像素={actual_px:.2}）",
                        column_index + 1
                    ));
                }
            }
        }
    }
    Ok(())
}

fn verify_saved_xlsx(
    tmp_path: &Path,
    expected: &WorkbookData,
    layouts: &[SheetLayoutState],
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
                let expected_error = orig_sheet
                    .formulas
                    .get(&(r, c))
                    .filter(|formula| is_error_literal_formula(formula))
                    .map(|formula| formula.trim().trim_start_matches('='));
                if (cell.text.is_empty() && expected_error.is_none())
                    || (orig_sheet.formulas.contains_key(&(r, c)) && expected_error.is_none())
                {
                    continue;
                }
                if !saved_cell_matches(
                    cell,
                    range.get_value((r as u32, c as u32)),
                    expected_error,
                ) {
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

        // 纯错误字面量（如 =#REF!）不写成公式，而是按值写入，校验时同样忽略。
        let expected_formulas: Vec<_> = orig_sheet
            .formulas
            .iter()
            .filter(|(_, f)| !is_error_literal_formula(f))
            .collect();
        let expected_formula_count = expected_formulas.len();
        let actual_formula_count = actual_formulas.len();
        if expected_formula_count != actual_formula_count {
            return Err(format!(
                "保存校验失败：工作表 [{got_name}] 公式数量不一致（预期 {expected_formula_count}，实际 {actual_formula_count}）"
            ));
        }

        // 只比较公式总数无法发现“公式数量相同但坐标错位/公式文本被改写”。
        // 必须逐个核对单元格坐标与公式正文，避免错误文件通过保存校验。
        for (&(r, c), expected_formula) in expected_formulas {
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

        let mut expected_merges: Vec<_> = orig_sheet.merges.iter()
            .map(|merge| (merge.r0, merge.c0, merge.r1, merge.c1))
            .collect();
        let actual_merge_dims = wb
            .merge_cells_by_sheet_name(got_name)
            .map_err(|e| format!("保存校验失败：读取工作表 [{got_name}] 合并区域失败: {e}"))?;
        let mut actual_merges: Vec<_> = convert_dims(actual_merge_dims).into_iter()
            .map(|merge| (merge.r0, merge.c0, merge.r1, merge.c1))
            .collect();
        expected_merges.sort_unstable();
        actual_merges.sort_unstable();
        if expected_merges != actual_merges {
            return Err(format!(
                "保存校验失败：工作表 [{got_name}] 合并区域坐标发生变化；已阻止导出不完整文件"
            ));
        }
    }

    // 样式是 ET→XLSX 保真度的核心数据，必须逐单元格验证，不能只比较样式表条目数。
    verify_saved_styles(tmp_path, expected, written_names)?;
    verify_saved_sheet_metadata(tmp_path, expected, layouts, written_names)?;

    // 不能只校验 ZIP/XML 语法：Excel 会在加载时修复或删除语义非法的
    // definedNames。重新解析 workbook.xml，并逐项核对名称、公式、作用域和 hidden。
    let file = File::open(tmp_path).map_err(|e| format!("保存校验失败：重新打开命名区域 XML 失败: {e}"))?;
    let mut archive = ZipArchive::new(file).map_err(|e| format!("保存校验失败：读取命名区域 XML 容器失败: {e}"))?;
    let actual_defined_names = parse_workbook_xml_meta(&mut archive).defined_names;
    let expected_defined_names = &expected.risk_info.defined_names;
    // rust_xlsxwriter 会为每个启用自动筛选的工作表自动生成
    // _xlnm._FilterDatabase；它不属于输入模型中的显式命名区域。
    let generated_filter_names = expected.sheets.iter().enumerate().filter(|(sheet_idx, sheet)| {
        sheet.auto_filter_range.is_some()
            && !expected_defined_names.iter().any(|name| {
                name.name == "_xlnm._FilterDatabase"
                    && name.local_sheet_id == Some(*sheet_idx)
            })
    }).count();
    let expected_count = expected_defined_names.len() + generated_filter_names;
    if actual_defined_names.len() != expected_count {
        return Err(format!(
            "保存校验失败：命名区域数量不一致（预期 {}，实际 {}，其中自动筛选内置名称 {} 个）；已阻止输出可能被 Excel/WPS 修复删除名称的文件",
            expected_count,
            actual_defined_names.len(),
            generated_filter_names
        ));
    }
    for expected_name in expected_defined_names {
        let expected_formula = expected_name.formula.strip_prefix('=').unwrap_or(&expected_name.formula);
        let found = actual_defined_names.iter().any(|actual| {
            actual.name == expected_name.name
                && actual.local_sheet_id == expected_name.local_sheet_id
                && actual.hidden == expected_name.hidden
                && (expected_name.name == "_xlnm._FilterDatabase"
                    || actual.formula.strip_prefix('=').unwrap_or(&actual.formula) == expected_formula)
        });
        if !found {
            return Err(format!(
                "保存校验失败：命名区域 [{}] 的公式、作用域或 hidden 属性发生变化；已阻止输出",
                expected_name.name
            ));
        }
    }
    Ok(())
}

/// 将原始 OOXML 外部工作簿链接部件及关系恢复到新生成的 XLSX。
/// 该操作只复制经过加载阶段验证的 externalLink XML 和其关系文件，
/// 并在新工作簿中重建 externalReferences、workbook relationship 与 Content Type 声明。
fn restore_external_workbook_links(path: &Path, links: &[ExternalWorkbookLink]) -> Result<(), String> {
    let links: Vec<_> = links.iter().filter(|link| link.ooxml_part_path.is_some()).collect();
    if links.is_empty() {
        return Ok(());
    }

    let source = File::open(path).map_err(|e| format!("重新打开临时 XLSX 失败: {e}"))?;
    let mut archive = ZipArchive::new(source).map_err(|e| format!("读取临时 XLSX ZIP 失败: {e}"))?;
    let mut entries: Vec<(String, bool, Vec<u8>)> = Vec::with_capacity(archive.len() + links.len() * 2);
    let mut existing_names = HashSet::new();
    for index in 0..archive.len() {
        let mut entry = archive.by_index(index).map_err(|e| format!("读取 XLSX ZIP 条目失败: {e}"))?;
        let name = entry.name().map_err(|e| format!("读取 XLSX ZIP 条目名称失败: {e}"))?.to_string();
        existing_names.insert(name.clone());
        let is_dir = entry.is_dir();
        let mut data = Vec::new();
        entry.read_to_end(&mut data).map_err(|e| format!("读取 XLSX 部件 [{name}] 失败: {e}"))?;
        entries.push((name, is_dir, data));
    }

    let mut workbook_xml = String::from_utf8(
        entries.iter().find(|(name, _, _)| name == "xl/workbook.xml")
            .map(|(_, _, data)| data.clone()).ok_or_else(|| "导出 XLSX 缺少 xl/workbook.xml".to_string())?
    ).map_err(|e| format!("工作簿 XML 编码错误: {e}"))?;
    let mut workbook_rels_xml = String::from_utf8(
        entries.iter().find(|(name, _, _)| name == "xl/_rels/workbook.xml.rels")
            .map(|(_, _, data)| data.clone()).ok_or_else(|| "导出 XLSX 缺少 xl/_rels/workbook.xml.rels".to_string())?
    ).map_err(|e| format!("工作簿关系 XML 编码错误: {e}"))?;
    let mut content_types_xml = String::from_utf8(
        entries.iter().find(|(name, _, _)| name == "[Content_Types].xml")
            .map(|(_, _, data)| data.clone()).ok_or_else(|| "导出 XLSX 缺少 [Content_Types].xml".to_string())?
    ).map_err(|e| format!("内容类型 XML 编码错误: {e}"))?;

    let mut reference_nodes = String::new();
    let mut relationship_nodes = String::new();
    let mut content_type_nodes = String::new();
    let mut restored_parts = Vec::new();

    for (index, link) in links.iter().enumerate() {
        let part = link.ooxml_part_path.as_deref().ok_or_else(|| "外部链接缺少原始部件路径".to_string())?;
        let file_name = part.strip_prefix("xl/externalLinks/")
            .filter(|name| !name.contains('/'))
            .ok_or_else(|| format!("外部链接部件路径不安全: {part}"))?;
        let numeric_suffix = file_name.strip_prefix("externalLink")
            .and_then(|name| name.strip_suffix(".xml"))
            .filter(|suffix| !suffix.is_empty() && suffix.chars().all(|ch| ch.is_ascii_digit()));
        if numeric_suffix.is_none() {
            return Err(format!("外部链接部件路径不安全: {part}"));
        }
        let xml = link.ooxml_xml.as_ref().ok_or_else(|| format!("外部链接原始 XML 缺失: {part}"))?;
        let rels = link.ooxml_rels_xml.as_ref().ok_or_else(|| format!("外部链接关系 XML 缺失: {part}"))?;
        let (directory, file_name) = part.rsplit_once('/').ok_or_else(|| format!("外部链接部件路径无效: {part}"))?;
        let rels_path = format!("{directory}/_rels/{file_name}.rels");
        if !existing_names.insert(part.to_string()) || !existing_names.insert(rels_path.clone()) {
            return Err(format!("导出 XLSX 存在重复外部链接部件，拒绝覆盖: {part}"));
        }
        let xml_text = std::str::from_utf8(xml).map_err(|e| format!("外部链接 XML 编码错误: {e}"))?;
        let rels_text = std::str::from_utf8(rels).map_err(|e| format!("外部链接关系 XML 编码错误: {e}"))?;
        if !is_well_formed_xml(xml_text) || !is_well_formed_xml(rels_text) {
            return Err(format!("外部链接原始 XML 不合法: {part}"));
        }

        let mut relationship_id = format!("rIdWpsExternal{}", index + 1);
        while workbook_rels_xml.contains(&format!("Id=\"{relationship_id}\"")) {
            relationship_id.push('X');
        }
        let target = part.strip_prefix("xl/").ok_or_else(|| format!("外部链接目标路径无效: {part}"))?;
        reference_nodes.push_str(&format!("<externalReference r:id=\"{relationship_id}\"/>"));
        relationship_nodes.push_str(&format!(
            "<Relationship Id=\"{relationship_id}\" Type=\"http://schemas.openxmlformats.org/officeDocument/2006/relationships/externalLink\" Target=\"{target}\"/>"
        ));
        content_type_nodes.push_str(&format!(
            "<Override PartName=\"/{part}\" ContentType=\"application/vnd.openxmlformats-officedocument.spreadsheetml.externalLink+xml\"/>"
        ));
        restored_parts.push((part.to_string(), xml.clone()));
        restored_parts.push((rels_path, rels.clone()));
    }

    if !workbook_xml.contains("xmlns:r=") {
        let root_start = workbook_xml.find("<workbook").ok_or_else(|| "工作簿 XML 根元素无效".to_string())?;
        let root_end = workbook_xml[root_start..].find('>').map(|offset| root_start + offset)
            .ok_or_else(|| "工作簿 XML 根元素无效".to_string())?;
        workbook_xml.insert_str(root_end, " xmlns:r=\"http://schemas.openxmlformats.org/officeDocument/2006/relationships\"");
    }
    if let Some(start) = workbook_xml.find("<externalReferences") {
        let close = workbook_xml[start..].find("</externalReferences>")
            .map(|offset| start + offset)
            .ok_or_else(|| "工作簿 externalReferences 缺少结束标签".to_string())?;
        workbook_xml.insert_str(close, &reference_nodes);
    } else {
        let references = format!("<externalReferences>{reference_nodes}</externalReferences>");
        let workbook_insert = ["<definedNames", "<calcPr", "<extLst", "</workbook>"]
            .iter().find_map(|needle| workbook_xml.find(needle))
            .ok_or_else(|| "无法定位工作簿 XML externalReferences 插入位置".to_string())?;
        workbook_xml.insert_str(workbook_insert, &references);
    }

    let rels_insert = workbook_rels_xml.find("</Relationships>").ok_or_else(|| "工作簿关系 XML 缺少结束标签".to_string())?;
    workbook_rels_xml.insert_str(rels_insert, &relationship_nodes);
    let types_insert = content_types_xml.find("</Types>").ok_or_else(|| "内容类型 XML 缺少结束标签".to_string())?;
    content_types_xml.insert_str(types_insert, &content_type_nodes);

    let rewrite_path = path.with_extension("external-links.tmp.xlsx");
    let guard = TempFileGuard(rewrite_path.clone());
    let target_file = File::create(&rewrite_path).map_err(|e| format!("创建外部链接恢复文件失败: {e}"))?;
    let mut writer = ZipWriter::new(target_file);
    for (name, is_dir, original_data) in entries {
        if is_dir {
            writer.add_directory(name, SimpleFileOptions::default()).map_err(|e| format!("复制 XLSX 目录失败: {e}"))?;
            continue;
        }
        writer.start_file(name.as_str(), SimpleFileOptions::default()).map_err(|e| format!("复制 XLSX 部件失败: {e}"))?;
        let replacement = match name.as_str() {
            "xl/workbook.xml" => workbook_xml.as_bytes(),
            "xl/_rels/workbook.xml.rels" => workbook_rels_xml.as_bytes(),
            "[Content_Types].xml" => content_types_xml.as_bytes(),
            _ => original_data.as_slice(),
        };
        writer.write_all(replacement).map_err(|e| format!("写入 XLSX 部件失败: {e}"))?;
    }
    for (name, bytes) in restored_parts {
        writer.start_file(name, SimpleFileOptions::default()).map_err(|e| format!("添加外部链接部件失败: {e}"))?;
        writer.write_all(&bytes).map_err(|e| format!("写入外部链接部件失败: {e}"))?;
    }
    writer.finish().map_err(|e| format!("完成外部链接 ZIP 恢复失败: {e}"))?;
    replace_file_safely(&rewrite_path, path, false)?;
    drop(guard);
    Ok(())
}

/// 修复 rust_xlsxwriter 将行高转换为整数像素时产生的精度损失。
/// BIFF 行高以 1/20 磅保存，转换成像素后可能是小数（例如 22.2pt = 29.6px）。
/// rust_xlsxwriter 的 set_row_height() 会把磅转换为整数像素，导致 22.2pt 被写成 22.5pt。
/// 在 XLSX 写出后直接恢复 SpreadsheetML 的精确 ht 值，避免静默改变源行高。
fn patch_row_height_xml(xml: &str, heights: &HashMap<usize, f32>) -> Result<String, String> {
    let bytes = xml.as_bytes();
    let mut output = Vec::with_capacity(bytes.len() + heights.len() * 48);
    let mut remaining = heights.clone();
    let mut cursor = 0usize;

    while cursor < bytes.len() {
        let Some(relative) = xml[cursor..].find("<row") else {
            output.extend_from_slice(&bytes[cursor..]);
            break;
        };
        let start = cursor + relative;
        let name_end = start + 4;
        if bytes.get(name_end).is_some_and(|byte| {
            !byte.is_ascii_whitespace() && *byte != b'>' && *byte != b'/'
        }) {
            output.extend_from_slice(&bytes[cursor..name_end]);
            cursor = name_end;
            continue;
        }

        output.extend_from_slice(&bytes[cursor..start]);
        let mut end = name_end;
        let mut quote = None;
        while end < bytes.len() {
            let byte = bytes[end];
            if let Some(active_quote) = quote {
                if byte == active_quote {
                    quote = None;
                }
            } else if byte == b'"' || byte == b'\'' {
                quote = Some(byte);
            } else if byte == b'>' {
                break;
            }
            end += 1;
        }
        if end >= bytes.len() {
            return Err("修复行高失败：工作表 XML 中存在未闭合的 row 标签".to_string());
        }

        let mut tag = bytes[start..=end].to_vec();
        let mut position = 4usize;
        let mut row_number = None;
        let mut height_value = None;
        let mut custom_height_value = None;
        while position < tag.len() - 1 {
            while position < tag.len() - 1
                && (tag[position].is_ascii_whitespace() || tag[position] == b'/')
            {
                position += 1;
            }
            let name_start = position;
            while position < tag.len() - 1
                && !tag[position].is_ascii_whitespace()
                && tag[position] != b'='
                && tag[position] != b'/'
                && tag[position] != b'>'
            {
                position += 1;
            }
            if position == name_start {
                position += 1;
                continue;
            }
            let name = &tag[name_start..position];
            while position < tag.len() - 1 && tag[position].is_ascii_whitespace() {
                position += 1;
            }
            if position >= tag.len() - 1 || tag[position] != b'=' {
                continue;
            }
            position += 1;
            while position < tag.len() - 1 && tag[position].is_ascii_whitespace() {
                position += 1;
            }
            let Some(&delimiter @ (b'"' | b'\'')) = tag.get(position) else {
                continue;
            };
            position += 1;
            let value_start = position;
            while position < tag.len() - 1 && tag[position] != delimiter {
                position += 1;
            }
            if position >= tag.len() - 1 {
                return Err("修复行高失败：row 标签属性引号未闭合".to_string());
            }
            match name {
                b"r" => {
                    row_number = std::str::from_utf8(&tag[value_start..position])
                        .ok()
                        .and_then(|value| value.parse::<usize>().ok());
                }
                b"ht" => height_value = Some((value_start, position)),
                b"customHeight" => custom_height_value = Some((value_start, position)),
                _ => {}
            }
            position += 1;
        }

        if let Some((row_index, exact_height)) = row_number
            .filter(|row| *row > 0)
            .and_then(|row| heights.get(&(row - 1)).map(|height| (row - 1, *height)))
        {
            remaining.remove(&row_index);
            let exact_value = format!("{exact_height:.4}");
            // 先从右向左替换属性值，避免前面的长度变化使后续字节偏移失效。
            let mut replacements = Vec::with_capacity(2);
            if let Some((value_start, value_end)) = height_value {
                replacements.push((value_start, value_end, exact_value.clone()));
            }
            if let Some((value_start, value_end)) = custom_height_value {
                replacements.push((value_start, value_end, "1".to_string()));
            }
            replacements.sort_unstable_by(|left, right| right.0.cmp(&left.0));
            for (value_start, value_end, value) in replacements {
                tag.splice(value_start..value_end, value.bytes());
            }

            // 即使写入库将 15pt 左右的行高视为默认值，也必须显式保留 BIFF ROW 记录。
            let mut missing_attributes = String::new();
            if height_value.is_none() {
                missing_attributes.push_str(&format!(" ht=\"{exact_value}\""));
            }
            if custom_height_value.is_none() {
                missing_attributes.push_str(" customHeight=\"1\"");
            }
            if !missing_attributes.is_empty() {
                let insert_at = tag.len() - 1
                    - usize::from(tag.get(tag.len() - 2) == Some(&b'/'));
                tag.splice(insert_at..insert_at, missing_attributes.bytes());
            }
        }

        output.extend_from_slice(&tag);
        cursor = end + 1;
    }

    let mut patched = String::from_utf8(output)
        .map_err(|error| format!("修复行高后的 XML 编码无效: {error}"))?;
    if remaining.is_empty() {
        return Ok(patched);
    }

    // 写入库可能省略与默认 15pt 相同的空白行，也可能省略末尾没有单元格的行。
    // 这些行仍可能来自 BIFF ROW 记录，必须显式插入 OOXML row 节点，才能保留源元数据。
    let sheet_data_start = patched
        .find("<sheetData")
        .ok_or_else(|| "修复行高失败：工作表 XML 缺少 sheetData".to_string())?;
    let sheet_data_open_end = patched[sheet_data_start..]
        .find('>')
        .map(|offset| sheet_data_start + offset + 1)
        .ok_or_else(|| "修复行高失败：sheetData 起始标签未闭合".to_string())?;
    let sheet_data_end = patched[sheet_data_open_end..]
        .find("</sheetData>")
        .map(|offset| sheet_data_open_end + offset)
        .ok_or_else(|| "修复行高失败：sheetData 缺少结束标签".to_string())?;

    let mut missing: Vec<_> = remaining.into_iter().collect();
    missing.sort_unstable_by_key(|(row, _)| *row);
    let mut insertions: Vec<(usize, usize, String)> = Vec::with_capacity(missing.len());

    for (row_index, points) in missing {
        let row_number = row_index + 1;
        let mut search = sheet_data_open_end;
        let mut insertion_at = sheet_data_end;

        while search < sheet_data_end {
            let Some(relative) = patched[search..sheet_data_end].find("<row") else {
                break;
            };
            let row_start = search + relative;
            let name_end = row_start + 4;
            if patched.as_bytes().get(name_end).is_some_and(|byte| {
                !byte.is_ascii_whitespace() && *byte != b'>' && *byte != b'/'
            }) {
                search = name_end;
                continue;
            }
            let Some(tag_end_relative) = patched[row_start..sheet_data_end].find('>') else {
                return Err("修复行高失败：工作表 XML 中存在未闭合的 row 标签".to_string());
            };
            let tag_end = row_start + tag_end_relative;
            let tag = &patched[row_start..=tag_end];
            let mut reader = XmlReader::from_str(tag);
            let existing_row = match reader.read_event() {
                Ok(Event::Start(element)) | Ok(Event::Empty(element)) => {
                    element.attributes().flatten().find_map(|attribute| {
                        if attribute.key.as_ref() == "r" {
                            std::str::from_utf8(attribute.value.as_bytes())
                                .ok()
                                .and_then(|value| value.parse::<usize>().ok())
                        } else {
                            None
                        }
                    })
                }
                _ => None,
            };
            if existing_row.is_some_and(|existing| existing > row_number) {
                insertion_at = row_start;
                break;
            }
            search = tag_end + 1;
        }

        insertions.push((
            insertion_at,
            row_number,
            format!("<row r=\"{row_number}\" ht=\"{points:.4}\" customHeight=\"1\"/>"),
        ));
    }

    insertions.sort_unstable_by_key(|(position, row, _)| (*position, *row));
    let mut result = String::with_capacity(patched.len() + insertions.iter().map(|(_, _, tag)| tag.len()).sum::<usize>());
    let mut copied_until = 0usize;
    let mut index = 0usize;
    while index < insertions.len() {
        let position = insertions[index].0;
        result.push_str(&patched[copied_until..position]);
        while index < insertions.len() && insertions[index].0 == position {
            result.push_str(&insertions[index].2);
            index += 1;
        }
        copied_until = position;
    }
    result.push_str(&patched[copied_until..]);
    patched = result;
    Ok(patched)
}

/// 将纯错误字面量公式写成 OOXML 错误单元格，而不是普通字符串。
/// Excel 不接受 =#REF! 这类公式；正确表示应为 <c t="e"><v>#REF!</v></c>。
fn patch_error_formula_cells_xml(
    xml: &str,
    errors: &HashMap<String, String>,
) -> Result<String, String> {
    let bytes = xml.as_bytes();
    let mut output = Vec::with_capacity(bytes.len() + errors.len() * 12);
    let mut remaining: HashSet<String> = errors.keys().cloned().collect();
    let mut cursor = 0usize;

    while cursor < bytes.len() {
        let Some(relative) = xml[cursor..].find("<c") else {
            output.extend_from_slice(&bytes[cursor..]);
            break;
        };
        let start = cursor + relative;
        let name_end = start + 2;
        if bytes.get(name_end).is_some_and(|byte| {
            !byte.is_ascii_whitespace() && *byte != b'>' && *byte != b'/'
        }) {
            output.extend_from_slice(&bytes[cursor..name_end]);
            cursor = name_end;
            continue;
        }

        let mut end = name_end;
        let mut quote = None;
        while end < bytes.len() {
            let byte = bytes[end];
            if let Some(active_quote) = quote {
                if byte == active_quote {
                    quote = None;
                }
            } else if byte == b'"' {
                quote = Some(byte);
            } else if byte == b'>' {
                break;
            }
            end += 1;
        }
        if end >= bytes.len() {
            return Err("修复错误单元格失败：工作表 XML 中存在未闭合的 c 标签".to_string());
        }

        let tag = std::str::from_utf8(&bytes[start..=end])
            .map_err(|error| format!("错误单元格标签不是 UTF-8: {error}"))?;
        let mut cell_ref = None;
        let mut style_id = None;
        let mut reader = XmlReader::from_str(tag);
        match reader.read_event() {
            Ok(Event::Start(element)) | Ok(Event::Empty(element)) => {
                for attribute in element.attributes().flatten() {
                    let value = attribute.value.as_ref().to_string();
                    match attribute.key.as_ref() {
                        "r" => cell_ref = Some(value),
                        "s" => style_id = Some(value),
                        _ => {}
                    }
                }
            }
            _ => return Err("修复错误单元格失败：无法解析 c 标签属性".to_string()),
        }

        if let Some(reference) = cell_ref.as_ref().filter(|reference| errors.contains_key(*reference)) {
            if tag.ends_with("/>") {
                return Err(format!("错误单元格 [{reference}] 被写成空标签，无法恢复错误值"));
            }
            let closing_start = xml[end + 1..]
                .find("</c>")
                .map(|offset| end + 1 + offset)
                .ok_or_else(|| format!("错误单元格 [{reference}] 缺少结束标签"))?;
            let closing_end = closing_start + "</c>".len();
            let error_value = errors.get(reference).expect("checked above");
            if !matches!(
                error_value.as_str(),
                "#NULL!" | "#DIV/0!" | "#VALUE!" | "#REF!" | "#NAME?" | "#NUM!" | "#N/A" | "#GETTING_DATA"
            ) {
                return Err(format!("错误单元格 [{reference}] 使用了不支持的 Excel 错误值 [{error_value}]"));
            }

            output.extend_from_slice(&bytes[cursor..start]);
            let style_attr = style_id
                .as_ref()
                .map(|style| format!(" s=\"{style}\""))
                .unwrap_or_default();
            let replacement = format!(
                "<c r=\"{reference}\"{style_attr} t=\"e\"><v>{error_value}</v></c>"
            );
            output.extend_from_slice(replacement.as_bytes());
            remaining.remove(reference);
            cursor = closing_end;
        } else {
            output.extend_from_slice(&bytes[cursor..=end]);
            cursor = end + 1;
        }
    }

    if !remaining.is_empty() {
        let mut missing: Vec<_> = remaining.into_iter().collect();
        missing.sort();
        return Err(format!(
            "错误单元格恢复失败：以下错误公式单元格未出现在工作表 XML 中：{}",
            missing.join("、")
        ));
    }

    String::from_utf8(output).map_err(|error| format!("修复错误单元格后的 XML 编码无效: {error}"))
}

/// 将纯错误字面量公式写回为 Excel 原生错误单元格，避免被保存成普通文本。
/// 为公式的文本型缓存结果补齐 OOXML t="str"。Formula::set_result() 在部分
/// 写入路径下会省略该属性，导致 Calamine/Excel 将以数字字符开头的文本结果误读为数值。
fn patch_formula_string_result_cells_xml(
    xml: &str,
    coordinates: &HashSet<String>,
) -> Result<String, String> {
    let mut output = xml.to_string();
    let mut missing = Vec::new();
    let mut ordered: Vec<_> = coordinates.iter().collect();
    ordered.sort();
    for coordinate in ordered {
        let attribute = format!("r=\"{coordinate}\"");
        let Some(attribute_pos) = output.find(&attribute) else {
            missing.push(coordinate.clone());
            continue;
        };
        let Some(cell_start) = output[..attribute_pos].rfind("<c") else {
            missing.push(coordinate.clone());
            continue;
        };
        let Some(relative_end) = output[attribute_pos..].find('>') else {
            missing.push(coordinate.clone());
            continue;
        };
        let opening_end = attribute_pos + relative_end;
        let Some(cell_end_rel) = output[opening_end..].find("</c>") else {
            missing.push(coordinate.clone());
            continue;
        };
        let cell_end = opening_end + cell_end_rel + 4;
        if !output[cell_start..cell_end].contains("<f") {
            return Err(format!("公式文本缓存类型恢复失败：单元格 [{coordinate}] 不含公式节点"));
        }
        let opening = &output[cell_start..=opening_end];
        if opening.contains(" t=") {
            if !opening.contains("t=\"str\"") {
                return Err(format!("公式文本缓存类型冲突：单元格 [{coordinate}] 已有非 str 类型属性"));
            }
            continue;
        }
        output.insert_str(opening_end, " t=\"str\"");
    }
    if !missing.is_empty() {
        return Err(format!("公式文本缓存类型恢复失败：找不到单元格 {}", missing.join("、")));
    }
    Ok(output)
}

/// 将模型中标记为文本的公式缓存结果明确写为 OOXML 字符串类型。
fn restore_formula_string_result_types_xml(
    path: &Path,
    workbook: &WorkbookData,
    written_names: &[String],
) -> Result<(), String> {
    let mut coordinates_by_path: HashMap<String, HashSet<String>> = HashMap::new();
    {
        let source = File::open(path).map_err(|error| format!("重新打开公式结果类型恢复 XLSX 失败: {error}"))?;
        let mut archive = ZipArchive::new(source)
            .map_err(|error| format!("读取公式结果类型恢复 XLSX ZIP 失败: {error}"))?;
        let meta = parse_workbook_xml_meta(&mut archive);
        for (sheet_index, sheet) in workbook.sheets.iter().enumerate() {
            let Some(sheet_name) = written_names.get(sheet_index) else { continue; };
            let Some(sheet_path) = meta.sheet_paths.get(sheet_name) else {
                return Err(format!("公式结果类型恢复失败：找不到工作表 [{sheet_name}] 的 XML 路径"));
            };
            for (&(row, col), formula) in &sheet.formulas {
                if is_error_literal_formula(formula) { continue; }
                if sheet.rows.get(row).and_then(|cells| cells.get(col)).is_some_and(|cell| cell.kind == CellKind::Text && !cell.text.is_empty()) {
                    if row >= 1_048_576 || col >= 16_384 {
                        return Err(format!("工作表 [{}] 的文本公式坐标超出 XLSX 行列上限", sheet.name));
                    }
                    coordinates_by_path.entry(sheet_path.clone()).or_default()
                        .insert(format!("{}{}", col_to_excel_name(col), row + 1));
                }
            }
        }
    }
    coordinates_by_path.retain(|_, coordinates| !coordinates.is_empty());
    if coordinates_by_path.is_empty() { return Ok(()); }

    let source = File::open(path).map_err(|error| format!("重新打开公式结果类型恢复 XLSX 失败: {error}"))?;
    let mut archive = ZipArchive::new(source)
        .map_err(|error| format!("读取公式结果类型恢复 XLSX ZIP 失败: {error}"))?;
    let rewrite_path = path.with_extension("formula-result-types.tmp.xlsx");
    let guard = TempFileGuard(rewrite_path.clone());
    let target = File::create(&rewrite_path)
        .map_err(|error| format!("创建公式结果类型恢复文件失败: {error}"))?;
    let mut writer = ZipWriter::new(target);
    let mut patched_paths = HashSet::new();
    for index in 0..archive.len() {
        let mut entry = archive.by_index(index)
            .map_err(|error| format!("读取 XLSX ZIP 条目失败: {error}"))?;
        let name = entry.name().map_err(|error| format!("读取 XLSX ZIP 条目名称失败: {error}"))?.to_string();
        let is_dir = entry.is_dir();
        let mut data = Vec::new();
        entry.read_to_end(&mut data).map_err(|error| format!("读取 XLSX 部件 [{name}] 失败: {error}"))?;
        if !is_dir {
            if let Some(coordinates) = coordinates_by_path.get(&name) {
                let xml = String::from_utf8(data)
                    .map_err(|error| format!("工作表 [{name}] XML 不是 UTF-8: {error}"))?;
                data = patch_formula_string_result_cells_xml(&xml, coordinates)?.into_bytes();
                patched_paths.insert(name.clone());
            }
        }
        if is_dir {
            writer.add_directory(name, SimpleFileOptions::default())
                .map_err(|error| format!("写入 XLSX 目录失败: {error}"))?;
        } else {
            writer.start_file(name, SimpleFileOptions::default())
                .map_err(|error| format!("写入 XLSX 部件失败: {error}"))?;
            writer.write_all(&data).map_err(|error| format!("写入 XLSX 部件内容失败: {error}"))?;
        }
    }
    if patched_paths.len() != coordinates_by_path.len() {
        return Err("公式结果类型恢复失败：至少一个工作表 XML 部件未能定位".to_string());
    }
    writer.finish().map_err(|error| format!("完成公式结果类型恢复 ZIP 失败: {error}"))?;
    replace_file_safely(&rewrite_path, path, false)?;
    drop(guard);
    Ok(())
}

fn restore_error_formula_values_xml(
    path: &Path,
    workbook: &WorkbookData,
    written_names: &[String],
) -> Result<(), String> {
    let mut errors_by_path: HashMap<String, HashMap<String, String>> = HashMap::new();
    {
        let source = File::open(path).map_err(|error| format!("重新打开错误单元格恢复 XLSX 失败: {error}"))?;
        let mut archive = ZipArchive::new(source)
            .map_err(|error| format!("读取错误单元格恢复 XLSX ZIP 失败: {error}"))?;
        let meta = parse_workbook_xml_meta(&mut archive);
        for (sheet_index, sheet) in workbook.sheets.iter().enumerate() {
            let Some(sheet_name) = written_names.get(sheet_index) else {
                continue;
            };
            let Some(sheet_path) = meta.sheet_paths.get(sheet_name) else {
                return Err(format!("错误单元格恢复失败：找不到工作表 [{sheet_name}] 的 XML 路径"));
            };
            let errors = errors_by_path.entry(sheet_path.clone()).or_default();
            for (&(row, col), formula) in &sheet.formulas {
                if !is_error_literal_formula(formula) {
                    continue;
                }
                if row >= 1_048_576 || col >= 16_384 {
                    return Err(format!("工作表 [{}] 的错误公式坐标超出 XLSX 行列上限", sheet.name));
                }
                let coordinate = format!("{}{}", col_to_excel_name(col), row + 1);
                let value = formula.trim().trim_start_matches('=').to_string();
                if errors.insert(coordinate.clone(), value).is_some() {
                    return Err(format!("工作表 [{}] 存在重复错误公式坐标 [{coordinate}]", sheet.name));
                }
            }
        }
    }
    errors_by_path.retain(|_, errors| !errors.is_empty());
    if errors_by_path.is_empty() {
        return Ok(());
    }

    let source = File::open(path).map_err(|error| format!("重新打开错误单元格恢复 XLSX 失败: {error}"))?;
    let mut archive = ZipArchive::new(source)
        .map_err(|error| format!("读取错误单元格恢复 XLSX ZIP 失败: {error}"))?;
    let rewrite_path = path.with_extension("error-cells.tmp.xlsx");
    let guard = TempFileGuard(rewrite_path.clone());
    let target = File::create(&rewrite_path)
        .map_err(|error| format!("创建错误单元格恢复文件失败: {error}"))?;
    let mut writer = ZipWriter::new(target);
    let mut patched_paths = HashSet::new();

    for index in 0..archive.len() {
        let mut entry = archive.by_index(index)
            .map_err(|error| format!("读取 XLSX ZIP 条目失败: {error}"))?;
        let name = entry.name()
            .map_err(|error| format!("读取 XLSX ZIP 条目名称失败: {error}"))?
            .to_string();
        let is_dir = entry.is_dir();
        let mut data = Vec::new();
        entry.read_to_end(&mut data)
            .map_err(|error| format!("读取 XLSX 部件 [{name}] 失败: {error}"))?;

        if !is_dir {
            if let Some(errors) = errors_by_path.get(&name) {
                let xml = String::from_utf8(data)
                    .map_err(|error| format!("工作表 [{name}] XML 不是 UTF-8: {error}"))?;
                data = patch_error_formula_cells_xml(&xml, errors)?.into_bytes();
                patched_paths.insert(name.clone());
            }
        }
        if is_dir {
            writer.add_directory(name, SimpleFileOptions::default())
                .map_err(|error| format!("写入 XLSX 目录失败: {error}"))?;
        } else {
            writer.start_file(name, SimpleFileOptions::default())
                .map_err(|error| format!("写入 XLSX 部件失败: {error}"))?;
            writer.write_all(&data)
                .map_err(|error| format!("写入 XLSX 部件失败: {error}"))?;
        }
    }

    if patched_paths.len() != errors_by_path.len() {
        return Err("错误单元格恢复失败：至少一个工作表 XML 部件未能定位".to_string());
    }
    writer.finish().map_err(|error| format!("完成错误单元格恢复 ZIP 失败: {error}"))?;
    replace_file_safely(&rewrite_path, path, false)?;
    drop(guard);
    Ok(())
}

/// 将源布局中的精确行高写回各工作表 XML，绕过写入库的整数像素量化。
fn restore_row_height_precision_xml(
    path: &Path,
    layouts: &[SheetLayoutState],
    written_names: &[String],
) -> Result<(), String> {
    let mut heights_by_path: HashMap<String, HashMap<usize, f32>> = HashMap::new();
    {
        let source = File::open(path).map_err(|error| format!("重新打开临时 XLSX 失败: {error}"))?;
        let mut archive = ZipArchive::new(source)
            .map_err(|error| format!("读取行高恢复 XLSX ZIP 失败: {error}"))?;
        let meta = parse_workbook_xml_meta(&mut archive);
        for (sheet_index, layout) in layouts.iter().enumerate() {
            let Some(sheet_name) = written_names.get(sheet_index) else {
                continue;
            };
            let Some(sheet_path) = meta.sheet_paths.get(sheet_name) else {
                return Err(format!("行高恢复失败：找不到工作表 [{sheet_name}] 的 XML 路径"));
            };
            let heights = heights_by_path.entry(sheet_path.clone()).or_default();
            for (row_index, &pixels) in layout.row_heights.iter().enumerate() {
                if (pixels - 24.0).abs() > 1.0 && row_index < 1_048_576 {
                    // BIFF/模型像素与磅的关系是 4/3；反向换算必须使用精确的 3/4。
                    heights.insert(row_index, pixels * 0.75);
                }
            }
        }
    }
    heights_by_path.retain(|_, heights| !heights.is_empty());
    if heights_by_path.is_empty() {
        return Ok(());
    }

    let source = File::open(path).map_err(|error| format!("重新打开临时 XLSX 失败: {error}"))?;
    let mut archive = ZipArchive::new(source)
        .map_err(|error| format!("读取行高恢复 XLSX ZIP 失败: {error}"))?;
    let rewrite_path = path.with_extension("row-heights.tmp.xlsx");
    let guard = TempFileGuard(rewrite_path.clone());
    let target = File::create(&rewrite_path)
        .map_err(|error| format!("创建行高精度恢复文件失败: {error}"))?;
    let mut writer = ZipWriter::new(target);
    let mut patched_paths = HashSet::new();

    for index in 0..archive.len() {
        let mut entry = archive.by_index(index)
            .map_err(|error| format!("读取 XLSX ZIP 条目失败: {error}"))?;
        let name = entry.name()
            .map_err(|error| format!("读取 XLSX ZIP 条目名称失败: {error}"))?
            .to_string();
        let is_dir = entry.is_dir();
        let mut data = Vec::new();
        entry.read_to_end(&mut data)
            .map_err(|error| format!("读取 XLSX 部件 [{name}] 失败: {error}"))?;

        if !is_dir {
            if let Some(heights) = heights_by_path.get(&name) {
                let xml = String::from_utf8(data)
                    .map_err(|error| format!("工作表 [{name}] XML 不是 UTF-8: {error}"))?;
                data = patch_row_height_xml(&xml, heights)?.into_bytes();
                patched_paths.insert(name.clone());
            }
        }
        if is_dir {
            writer.add_directory(name, SimpleFileOptions::default())
                .map_err(|error| format!("写入 XLSX 目录失败: {error}"))?;
        } else {
            writer.start_file(name, SimpleFileOptions::default())
                .map_err(|error| format!("写入 XLSX 部件失败: {error}"))?;
            writer.write_all(&data)
                .map_err(|error| format!("写入 XLSX 部件内容失败: {error}"))?;
        }
    }

    if patched_paths.len() != heights_by_path.len() {
        return Err("行高恢复失败：至少一个工作表 XML 部件未能定位".to_string());
    }
    writer.finish().map_err(|error| format!("完成行高精度恢复 ZIP 失败: {error}"))?;
    replace_file_safely(&rewrite_path, path, false)?;
    drop(guard);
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
                // rust_xlsxwriter serializes pixels as character width (px / 7); Excel adds 5 px cell padding.
                // Subtract that padding here so the displayed width matches the model's pixel width.
                let width_pixels = (px.round() - 5.0).clamp(11.0, 475.0) as u32;
                ws.set_column_width_pixels(c as u16, width_pixels)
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
                // 行高元数据可能位于数据区域之外（例如 ET 中只有格式/高度的尾部空行）。
                // 不应因 Calamine 的 used-range 截断而丢弃这些行的版式信息。
                if (px - 24.0).abs() > 1.0 && r < 1_048_576 {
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

                if let Some(error_formula) = sheet
                    .formulas
                    .get(&(r, c))
                    .filter(|formula| is_error_literal_formula(formula))
                {
                    let error_value = error_formula.trim().trim_start_matches('=');
                    ws.write_with_format(r as u32, c as u16, error_value, fmt)
                        .map_err(|e| format!("写入 Excel 错误值失败: {e}"))?;
                    continue;
                }

                if let Some(formula_str) = sheet
                    .formulas
                    .get(&(r, c))
                    .filter(|f| !is_error_literal_formula(f))
                {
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
            if is_error_literal_formula(formula_str) {
                // 公式坐标可能超出 Calamine 返回的 used range；即使 rows 中没有该单元格，
                // 也必须创建 XML 错误单元格，后续才能恢复为 t="e"。
                let in_rows = sheet.rows.get(r).and_then(|row| row.get(c)).is_some();
                if !in_rows {
                    if r >= 1_048_576 || c >= 16_384 {
                        return Err(format!("工作表 [{}] 的错误公式坐标超出 XLSX 行列上限", sheet.name));
                    }
                    let fmt = compiled_formats.first().unwrap_or(&fallback_format);
                    let error_value = formula_str.trim().trim_start_matches('=');
                    ws.write_with_format(r as u32, c as u16, error_value, fmt)
                        .map_err(|e| format!("写入范围外 Excel 错误值失败: {e}"))?;
                }
                continue;
            }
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

            if let Some(formula_str) = sheet
                .formulas
                .get(&(m.r0, m.c0))
                .filter(|f| !is_error_literal_formula(f))
            {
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
        // Excel 保留名称不能通过 rust_xlsxwriter::define_name() 写入；
        // 这些名称在工作簿保存后以 OOXML definedName 节点恢复。
        let canonical_name = canonical_defined_name(&defined_name.name);
        let normalized_formula = normalize_defined_name_formula(&defined_name.formula);
        if canonical_name.starts_with("_xlnm.") {
            continue;
        }
        if canonical_name.trim().is_empty() || normalized_formula.trim().is_empty() {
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
            format!("'{}'!{}", sheet_name.replace('\'', "''"), canonical_name)
        } else {
            canonical_name.clone()
        };
        let formula = if normalized_formula.starts_with('=') {
            normalized_formula
        } else {
            format!("={normalized_formula}")
        };
        out_wb
            .define_name(scoped_name, &formula)
            .map_err(|e| format!("写入命名区域 [{}] 失败: {e}", canonical_name))?;
    }

    // 1. 写入临时文件
    out_wb
        .save(&tmp_path)
        .map_err(|e| format!("写入临时文件失败: {e}"))?;

    // 2. 恢复原始行高精度及筛选条件/排序状态，再重读校验临时文件完整性。
    restore_row_height_precision_xml(&tmp_path, layouts, &written_names)?;
    restore_error_formula_values_xml(&tmp_path, wb, &written_names)?;
    restore_formula_string_result_types_xml(&tmp_path, wb, &written_names)?;
    restore_auto_filter_xml(&tmp_path, &wb.sheets)?;
    restore_builtin_defined_names_xml(&tmp_path, &wb.risk_info.defined_names)?;
    restore_defined_name_hidden_xml(&tmp_path, &wb.risk_info.defined_names)?;
    restore_external_workbook_links(&tmp_path, &wb.risk_info.external_workbook_links)?;
    verify_xlsx_package_integrity(&tmp_path)?;
    verify_saved_xlsx(&tmp_path, wb, layouts, &written_names)?;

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

    #[test]
    fn detects_biff_external_and_deleted_sheet_references() {
        let extern_sheets = vec![(0, 0, 0), (12, 4, 4), (0, u16::MAX, u16::MAX)];
        // PtgRef3d + ixti + row + column
        assert!(biff_formula_has_unresolvable_xref(
            &[0x5A, 1, 0, 0, 0, 0, 0],
            &extern_sheets
        ));
        assert!(biff_formula_has_unresolvable_xref(
            &[0x5A, 2, 0, 0, 0, 0, 0],
            &extern_sheets
        ));
        assert!(!biff_formula_has_unresolvable_xref(
            &[0x5A, 0, 0, 0, 0, 0, 0],
            &extern_sheets
        ));
    }

    #[test]
    fn normalizes_unresolvable_biff_external_references() {
        assert_eq!(
            normalize_biff_formula("=#REF!AW19*0.45"),
            ("=#REF!*0.45".to_string(), true)
        );
        assert_eq!(
            normalize_biff_formula("=#REF!A1:B3*2"),
            ("=#REF!*2".to_string(), true)
        );
        assert_eq!(
            normalize_biff_formula("=A1+[PtgNameX]"),
            ("=A1+#REF!".to_string(), true)
        );
        assert_eq!(
            normalize_biff_formula("=IF(A1=\"#REF!A1\",B1,C1)"),
            ("=IF(A1=\"#REF!A1\",B1,C1)".to_string(), false)
        );
        assert_eq!(
            normalize_biff_formula("=#REF!"),
            ("=#REF!".to_string(), false)
        );
        assert_eq!(
            normalize_biff_formula("Unsupported ptg: 1e"),
            ("=#REF!".to_string(), true)
        );
        assert!(is_unsupported_biff_formula("=Unrecognised formula: token 0x1e"));
        assert!(is_unsupported_biff_formula("Unsupported ptg: 1e"));
        assert!(!is_unsupported_biff_formula("=SUM(A1:A3)"));
        assert!(!is_unsupported_biff_formula("=#REF!"));
    }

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
    fn formula_text_cached_result_is_written_as_ooxml_string() {
        let path = temp_test_path("formula_text_cached_result.xlsx");
        let mut sheet = SheetData::default();
        sheet.name = "Sheet1".to_string();
        sheet.rows = vec![vec![CellValue {
            text: "080202001001".to_string(),
            kind: CellKind::Text,
            ..CellValue::default()
        }]];
        sheet.col_count = 1;
        sheet.formulas.insert((0, 0), "=A2".to_string());
        let workbook = WorkbookData {
            file_name: "formula_text_cached_result.et".to_string(),
            source_format: SourceFormat::EtOle2,
            risk_info: WorkbookRiskInfo::default(),
            sheets: vec![sheet],
        };
        let layouts = workbook.sheets.iter().map(SheetLayoutState::from_sheet).collect::<Vec<_>>();
        save_workbook_xlsx_safe(&workbook, &layouts, &path, false).unwrap();
        let file = File::open(&path).unwrap();
        let mut archive = ZipArchive::new(file).unwrap();
        let xml = read_zip_string(&mut archive, "xl/worksheets/sheet1.xml").unwrap();
        let cell_xml = xml
            .split("<c ")
            .find(|part| part.starts_with("r=\"A1\""))
            .and_then(|part| part.split("</c>").next())
            .expect("A1 cell XML must exist");
        assert!(
            cell_xml.contains(" t=\"str\"")
                && cell_xml.contains("<f>A2</f><v>080202001001</v>"),
            "text formula result must be stored as OOXML t=\"str\": {cell_xml}"
        );
        let reopened = load_spreadsheet(&path).unwrap();
        let cell = &reopened.sheets[0].rows[0][0];
        assert_eq!(cell.kind, CellKind::Text);
        assert_eq!(cell.text, "080202001001");
        assert_eq!(reopened.sheets[0].formulas.get(&(0, 0)).map(String::as_str), Some("=A2"));
        let _ = std::fs::remove_file(path);
    }

    #[test]
    fn error_literal_formula_roundtrips_as_native_excel_error_cell() {
        let path = temp_test_path("error_literal_formula.xlsx");
        let mut sheet = SheetData::default();
        sheet.name = "Sheet1".to_string();
        sheet.rows = vec![vec![CellValue {
            text: "#REF!".to_string(),
            kind: CellKind::Error,
            ..CellValue::default()
        }]];
        sheet.col_count = 1;
        sheet.formulas.insert((0, 0), "=#REF!".to_string());
        let workbook = WorkbookData {
            file_name: "error_literal_formula.et".to_string(),
            source_format: SourceFormat::EtOle2,
            risk_info: WorkbookRiskInfo::default(),
            sheets: vec![sheet],
        };
        let layouts = workbook.sheets.iter()
            .map(SheetLayoutState::from_sheet)
            .collect::<Vec<_>>();

        save_workbook_xlsx_safe(&workbook, &layouts, &path, false)
            .expect("error literal formula must be preserved as an Excel error cell");

        let file = File::open(&path).unwrap();
        let mut archive = ZipArchive::new(file).unwrap();
        let xml = read_zip_string(&mut archive, "xl/worksheets/sheet1.xml")
            .expect("worksheet XML must exist");
        assert!(xml.contains("r=\"A1\"") && xml.contains("t=\"e\"") && xml.contains("<v>#REF!</v>"),
            "error literal must be represented as an OOXML error cell: {xml}");

        let reopened = load_spreadsheet(&path).unwrap();
        assert_eq!(reopened.sheets[0].rows[0][0].kind, CellKind::Error);
        assert_eq!(reopened.sheets[0].rows[0][0].text, "#REF!");
        assert!(!reopened.sheets[0].formulas.contains_key(&(0, 0)),
            "an invalid formula literal must not be reintroduced as a formula");
        let _ = std::fs::remove_file(&path);
    }

    #[test]
    fn preserves_row_height_metadata_beyond_used_cell_range() {
        let path = temp_test_path("tail_row_height.xlsx");
        let mut sheet = SheetData::default();
        sheet.name = "Sheet1".to_string();
        sheet.rows = vec![vec![CellValue::infer_from_text("data".to_string())]];
        sheet.col_count = 1;
        // 20.0px / 20.2px are close to the XLSX writer's 15pt default and
        // were previously omitted from sheetData even though BIFF stores them explicitly.
        sheet.row_heights_hint.insert(10, 20.0);
        sheet.row_heights_hint.insert(12, 20.2);
        let workbook = WorkbookData {
            file_name: "tail_row_height.et".to_string(),
            source_format: SourceFormat::EtOle2,
            risk_info: WorkbookRiskInfo::default(),
            sheets: vec![sheet],
        };
        let layouts = workbook.sheets.iter().map(SheetLayoutState::from_sheet).collect::<Vec<_>>();

        save_workbook_xlsx_safe(&workbook, &layouts, &path, false).unwrap();
        let reopened = load_spreadsheet(&path).unwrap();
        let actual_10 = reopened.sheets[0].row_heights_hint.get(&10).copied();
        let actual_12 = reopened.sheets[0].row_heights_hint.get(&12).copied();
        assert!(actual_10.is_some_and(|height| (height - 20.0).abs() < 0.1),
            "15pt default-like tail row height was not preserved: {actual_10:?}");
        assert!(actual_12.is_some_and(|height| (height - 20.2).abs() < 0.1),
            "15.15pt default-like tail row height was not preserved: {actual_12:?}");
        let _ = std::fs::remove_file(&path);
    }

    #[test]
    fn row_height_xml_inserts_missing_rows_in_numeric_order() {
        let xml = "<worksheet><sheetData><row r=\"1\"/><row r=\"4\"/></sheetData></worksheet>";
        let heights = [(1usize, 15.0f32), (2, 22.5), (3, 30.0)]
            .into_iter()
            .collect::<HashMap<_, _>>();
        let patched = patch_row_height_xml(xml, &heights).unwrap();
        let row1 = patched.find("<row r=\"1\"").unwrap();
        let row2 = patched.find("<row r=\"2\"").unwrap();
        let row3 = patched.find("<row r=\"3\"").unwrap();
        let row4 = patched.find("<row r=\"4\"").unwrap();
        assert!(row1 < row2 && row2 < row3 && row3 < row4, "row order changed: {patched}");
        assert!(patched.contains("<row r=\"2\" ht=\"15.0000\" customHeight=\"1\"/>"));
        assert!(patched.contains("<row r=\"3\" ht=\"22.5000\" customHeight=\"1\"/>"));
        assert!(patched.contains("<row r=\"4\" ht=\"30.0000\" customHeight=\"1\"/>"));
    }

    #[test]
    fn fractional_biff_row_height_is_preserved_exactly_in_xlsx_xml() {
        let path = temp_test_path("fractional_row_height_roundtrip.xlsx");
        let mut sheet = SheetData::default();
        sheet.name = "Sheet1".to_string();
        sheet.rows = vec![vec![CellValue::infer_from_text("data".to_string())]];
        sheet.col_count = 1;
        // BIFF 444 twips = 22.2 pt = 29.6 px；不能被量化成 22.5 pt。
        sheet.row_heights_hint.insert(0, 29.6);
        let workbook = WorkbookData {
            file_name: "fractional_row_height.et".to_string(),
            source_format: SourceFormat::EtOle2,
            risk_info: WorkbookRiskInfo::default(),
            sheets: vec![sheet],
        };
        let layouts = workbook.sheets.iter()
            .map(SheetLayoutState::from_sheet)
            .collect::<Vec<_>>();

        save_workbook_xlsx_safe(&workbook, &layouts, &path, false)
            .expect("fractional row height must survive XLSX export");

        let file = File::open(&path).unwrap();
        let mut archive = ZipArchive::new(file).unwrap();
        let xml = read_zip_string(&mut archive, "xl/worksheets/sheet1.xml")
            .expect("worksheet XML must exist");
        assert!(
            xml.contains("ht=\"22.2000\""),
            "fractional row height was quantized instead of preserved: {xml}"
        );
        let _ = std::fs::remove_file(path);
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
    fn xlsx_non_empty_alignment_elements_are_parsed() {
        let xml = r#"<styleSheet>
            <fonts count="1"><font><name val="Arial"/></font></fonts>
            <fills count="1"><fill><patternFill patternType="none"/></fill></fills>
            <borders count="1"><border/></borders>
            <cellXfs count="1">
                <xf fontId="0" fillId="0" borderId="0" numFmtId="0">
                    <alignment horizontal="right" vertical="bottom" wrapText="1"></alignment>
                </xf>
            </cellXfs>
        </styleSheet>"#;
        let styles = parse_styles_xml(xml, &[]);
        assert_eq!(styles.len(), 1);
        assert_eq!(styles[0].h_align, HAlign::Right);
        assert_eq!(styles[0].v_align, VAlign::Bottom);
        assert!(styles[0].wrap_text);
    }

    #[test]
    fn xlsx_font_underline_is_parsed_and_preserved_in_cell_style() {
        let xml = r#"<styleSheet>
            <fonts count="2">
                <font><name val="宋体"/><sz val="11"/><u/><strike/></font>
                <font><name val="Arial"/><sz val="11"/><u val="none"/></font>
            </fonts>
            <fills count="1"><fill><patternFill patternType="none"/></fill></fills>
            <borders count="1"><border/></borders>
            <cellXfs count="2">
                <xf fontId="0" fillId="0" borderId="0" numFmtId="0"><alignment textRotation="45" indent="2" shrinkToFit="1"/></xf>
                <xf fontId="1" fillId="0" borderId="0" numFmtId="0"/>
            </cellXfs>
        </styleSheet>"#;
        let styles = parse_styles_xml(xml, &[]);
        assert_eq!(styles.len(), 2);
        assert!(styles[0].underline, "single underline must be retained");
        assert!(styles[0].strikeout, "strike-through must be retained");
        assert_eq!(styles[0].font_name.as_deref(), Some("宋体"));
        assert_eq!(styles[0].text_rotation, Some(45));
        assert_eq!(styles[0].indent, 2);
        assert!(styles[0].shrink_to_fit);
        assert!(!styles[1].underline, "explicit underline=none must remain disabled");
        assert_eq!(styles[1].font_name.as_deref(), Some("Arial"));
        let format = build_xlsx_format(&styles[0]);
        let path = temp_test_path("font_underline_roundtrip.xlsx");
        let mut workbook = Workbook::new();
        workbook
            .add_worksheet()
            .write_string_with_format(0, 0, "underlined", &format)
            .unwrap();
        workbook.save(&path).unwrap();

        let file = File::open(&path).unwrap();
        let mut archive = ZipArchive::new(file).unwrap();
        let mut exported_xml = String::new();
        archive
            .by_name("xl/styles.xml")
            .unwrap()
            .read_to_string(&mut exported_xml)
            .unwrap();
        let exported_styles = parse_styles_xml(&exported_xml, &[]);
        assert!(
            exported_styles.iter().any(|style| {
                style.underline
                    && style.strikeout
                    && style.font_name.as_deref() == Some("宋体")
                    && style.text_rotation == Some(45)
                    && style.indent == 2
                    && style.shrink_to_fit
            }),
            "XLSX writer must emit font name, underline, strike-through and alignment formatting"
        );
        let _ = std::fs::remove_file(path);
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
    fn xlsx_zero_padded_numeric_cells_keep_numeric_storage_semantics() {
        let path = temp_test_path("zero_padded_numeric.xlsx");
        let mut workbook = Workbook::new();
        let format = Format::new().set_num_format("000000000000");
        workbook.add_worksheet()
            .write_with_format(0, 0, 80202001001.0, &format)
            .unwrap();
        workbook.save(&path).unwrap();

        let loaded = load_spreadsheet(&path).unwrap();
        let cell = &loaded.sheets[0].rows[0][0];
        assert_eq!(cell.kind, CellKind::Number);
        assert_eq!(cell.text, "80202001001");
        assert_eq!(
            loaded.sheets[0].style_of(cell.style_idx).num_fmt.as_deref(),
            Some("000000000000")
        );
        let _ = std::fs::remove_file(path);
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
    fn defined_name_hidden_attribute_survives_read_save_and_reopen() {
        let source = temp_test_path("defined_name_hidden_source.xlsx");
        let target = temp_test_path("defined_name_hidden_roundtrip.xlsx");
        let mut source_wb = Workbook::new();
        source_wb.add_worksheet().set_name("Data").unwrap();
        source_wb.define_name("VisibleRate", "=0.05").unwrap();
        source_wb.define_name("HiddenRate", "=0.08").unwrap();
        source_wb.save(&source).unwrap();

        restore_defined_name_hidden_xml(&source, &[DefinedName {
            name: "HiddenRate".to_string(),
            formula: "0.08".to_string(),
            local_sheet_id: None,
            hidden: true,
        }]).unwrap();
        let loaded = load_spreadsheet(&source).unwrap();
        assert!(loaded.risk_info.defined_names.iter().any(|name| {
            name.name == "HiddenRate" && name.hidden && name.formula == "0.08"
        }));

        let layouts = vec![SheetLayoutState::from_sheet(&loaded.sheets[0])];
        save_workbook_xlsx_safe(&loaded, &layouts, &target, false).unwrap();

        let reopened = load_spreadsheet(&target).unwrap();
        assert!(reopened.risk_info.defined_names.iter().any(|name| {
            name.name == "HiddenRate" && name.hidden && name.formula == "0.08"
        }));
        assert!(reopened.risk_info.defined_names.iter().any(|name| {
            name.name == "VisibleRate" && !name.hidden && name.formula == "0.05"
        }));
        assert!(!reopened.risk_info.loss_warnings(SourceFormat::Xlsx)
            .iter().any(|warning| warning.contains("hidden 标记")));

        let _ = std::fs::remove_file(&source);
        let _ = std::fs::remove_file(&target);
    }


    #[test]
    fn xlsx_package_integrity_checks_relationship_targets_and_xml() {
        let valid = temp_test_path("package_integrity_valid.xlsx");
        let mut workbook = Workbook::new();
        workbook.add_worksheet().write_string(0, 0, "valid").unwrap();
        workbook.save(&valid).unwrap();
        verify_xlsx_package_integrity(&valid).unwrap();

        let invalid = temp_test_path("package_integrity_broken_relationship.xlsx");
        let file = File::create(&invalid).unwrap();
        let mut zip = ZipWriter::new(file);
        zip.start_file("[Content_Types].xml", SimpleFileOptions::default()).unwrap();
        zip.write_all(br#"<?xml version="1.0" encoding="UTF-8"?><Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/></Types>"#).unwrap();
        zip.start_file("_rels/.rels", SimpleFileOptions::default()).unwrap();
        zip.write_all(br#"<?xml version="1.0" encoding="UTF-8"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="urn:test" Target="missing.xml"/></Relationships>"#).unwrap();
        zip.finish().unwrap();
        let error = verify_xlsx_package_integrity(&invalid).unwrap_err();
        assert!(error.contains("关系目标部件不存在"), "{error}");

        let _ = std::fs::remove_file(valid);
        let _ = std::fs::remove_file(invalid);
    }



    #[test]
    fn biff_external_workbook_path_encoding_becomes_file_uri() {
        assert_eq!(
            biff_external_target_uri("\x01\x01D工作文件\x031.SG5-6标\x03计量支付\x03源文件.xls").unwrap(),
            "file:///D:/工作文件/1.SG5-6标/计量支付/源文件.xls"
        );
        assert_eq!(
            biff_external_target_uri("\x01\x01@NTS01\x03共享\x03源文件.xls").unwrap(),
            "file://NTS01/共享/源文件.xls"
        );
    }

    #[test]
    fn biff_supbook_parses_external_workbook_path_and_sheet_names() {
        let mut payload = Vec::new();
        payload.extend_from_slice(&1u16.to_le_bytes()); // one external sheet
        payload.extend_from_slice(&9u16.to_le_bytes()); // "Book.xlsx"
        payload.push(0); // compressed Unicode
        payload.extend_from_slice(b"Book.xlsx");
        payload.extend_from_slice(&6u16.to_le_bytes()); // sheet name length
        payload.push(0);
        payload.extend_from_slice(b"Sheet1");

        let link = parse_biff_supbook(&payload, 1).unwrap();
        assert_eq!(link.supbook_index, Some(1));
        assert_eq!(link.target.as_deref(), Some("Book.xlsx"));
        assert_eq!(link.sheet_names, vec!["Sheet1"]);
        assert!(link.defined_names.is_empty());

        let mut internal = Vec::new();
        internal.extend_from_slice(&1u16.to_le_bytes());
        internal.extend_from_slice(&0x0401u16.to_le_bytes());
        internal.extend_from_slice(&[0, 0, 0]);
        assert!(parse_biff_supbook(&internal, 0).is_none());
    }

    #[test]
    fn external_workbook_link_metadata_reads_target_sheets_and_names() {
        let path = temp_test_path("external_link_metadata.xlsx");
        let file = File::create(&path).unwrap();
        let mut zip = ZipWriter::new(file);
        zip.start_file("xl/externalLinks/externalLink1.xml", SimpleFileOptions::default()).unwrap();
        zip.write_all(br#"<?xml version="1.0"?><externalLink><externalBook><sheetNames><sheetName val="Summary"/><sheetName val="Rates"/></sheetNames><definedNames><definedName name="TaxRate">Rates!$B$2</definedName></definedNames></externalBook></externalLink>"#).unwrap();
        zip.start_file("xl/externalLinks/_rels/externalLink1.xml.rels", SimpleFileOptions::default()).unwrap();
        zip.write_all(br#"<?xml version="1.0"?><Relationships><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/externalLinkPath" Target="file:///C:/Data/Source.xlsx" TargetMode="External"/></Relationships>"#).unwrap();
        zip.finish().unwrap();

        let file = File::open(&path).unwrap();
        let mut archive = ZipArchive::new(file).unwrap();
        let link = parse_external_workbook_link(&mut archive, "xl/externalLinks/externalLink1.xml").unwrap();
        assert_eq!(link.target.as_deref(), Some("file:///C:/Data/Source.xlsx"));
        assert_eq!(link.sheet_names, vec!["Summary", "Rates"]);
        assert_eq!(link.defined_names.len(), 1);
        assert_eq!(link.defined_names[0].name, "TaxRate");
        assert_eq!(link.defined_names[0].formula, "Rates!$B$2");

        let _ = std::fs::remove_file(path);
    }

    #[test]
    fn external_workbook_link_raw_parts_survive_safe_xlsx_export() {
        let path = temp_test_path("external_link_raw_roundtrip.xlsx");
        let mut generated = Workbook::new();
        generated.add_worksheet().write_string(0, 0, "value").unwrap();
        generated.save(&path).unwrap();

        let raw_xml = br#"<?xml version="1.0"?><externalLink xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"><externalBook r:id="rId1"><sheetNames><sheetName val="Summary"/></sheetNames><definedNames><definedName name="TaxRate">Summary!$B$2</definedName></definedNames></externalBook></externalLink>"#.to_vec();
        let raw_rels = br#"<?xml version="1.0"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/externalLinkPath" Target="file:///C:/Data/Source.xlsx" TargetMode="External"/></Relationships>"#.to_vec();
        let link = ExternalWorkbookLink {
            supbook_index: None,
            target: Some("file:///C:/Data/Source.xlsx".to_string()),
            sheet_names: vec!["Summary".to_string()],
            defined_names: vec![crate::model::ExternalWorkbookDefinedName {
                name: "TaxRate".to_string(),
                formula: "Summary!$B$2".to_string(),
            }],
            ooxml_part_path: Some("xl/externalLinks/externalLink1.xml".to_string()),
            ooxml_xml: Some(raw_xml.clone()),
            ooxml_rels_xml: Some(raw_rels.clone()),
        };

        restore_external_workbook_links(&path, &[link]).unwrap();
        verify_xlsx_package_integrity(&path).unwrap();

        let file = File::open(&path).unwrap();
        let mut archive = ZipArchive::new(file).unwrap();
        let mut exported_xml = Vec::new();
        archive.by_name("xl/externalLinks/externalLink1.xml").unwrap().read_to_end(&mut exported_xml).unwrap();
        assert_eq!(exported_xml, raw_xml);
        let mut exported_rels = Vec::new();
        archive.by_name("xl/externalLinks/_rels/externalLink1.xml.rels").unwrap().read_to_end(&mut exported_rels).unwrap();
        assert_eq!(exported_rels, raw_rels);

        let mut workbook_xml = String::new();
        archive.by_name("xl/workbook.xml").unwrap().read_to_string(&mut workbook_xml).unwrap();
        assert!(workbook_xml.contains("<externalReferences><externalReference r:id=\"rIdWpsExternal1\"/></externalReferences>"));
        let mut workbook_rels = String::new();
        archive.by_name("xl/_rels/workbook.xml.rels").unwrap().read_to_string(&mut workbook_rels).unwrap();
        assert!(workbook_rels.contains("relationships/externalLink"));
        assert!(workbook_rels.contains("Target=\"externalLinks/externalLink1.xml\""));
        let mut content_types = String::new();
        archive.by_name("[Content_Types].xml").unwrap().read_to_string(&mut content_types).unwrap();
        assert!(content_types.contains("/xl/externalLinks/externalLink1.xml"));
        drop(archive);

        let reopened = load_spreadsheet(&path).unwrap();
        assert!(reopened.risk_info.external_workbook_links.iter().any(|item| {
            item.target.as_deref() == Some("file:///C:/Data/Source.xlsx")
                && item.sheet_names == vec!["Summary".to_string()]
                && item.ooxml_xml.as_deref() == Some(raw_xml.as_slice())
        }));
        let _ = std::fs::remove_file(path);
    }

    #[test]
    fn external_workbook_link_without_relationship_is_rejected() {
        let path = temp_test_path("external_link_missing_relationship.xlsx");
        let file = File::create(&path).unwrap();
        let mut zip = ZipWriter::new(file);
        zip.start_file("xl/externalLinks/externalLink1.xml", SimpleFileOptions::default()).unwrap();
        zip.write_all(br#"<?xml version="1.0"?><externalLink><externalBook><sheetNames><sheetName val="Sheet1"/></sheetNames></externalBook></externalLink>"#).unwrap();
        zip.finish().unwrap();

        let file = File::open(&path).unwrap();
        let mut archive = ZipArchive::new(file).unwrap();
        assert!(parse_external_workbook_link(&mut archive, "xl/externalLinks/externalLink1.xml").is_none());
        let _ = std::fs::remove_file(path);
    }

    #[test]
    fn safe_export_preserves_ooxml_builtin_defined_name_names_and_scope() {
        let target = temp_test_path("builtin_defined_names_roundtrip.xlsx");
        let workbook = WorkbookData {
            file_name: "builtin.et".to_string(),
            source_format: SourceFormat::EtOle2,
            risk_info: WorkbookRiskInfo {
                defined_names_count: 2,
                defined_names: vec![
                    DefinedName {
                        name: "_xlnm.Print_Area".to_string(),
                        formula: "'Data'!$A$1:$D$20".to_string(),
                        local_sheet_id: Some(0),
                        hidden: true,
                    },
                    DefinedName {
                        name: "_xlnm._FilterDatabase".to_string(),
                        formula: "'Data'!$A$1:$D$20".to_string(),
                        local_sheet_id: Some(0),
                        hidden: true,
                    },
                ],
                ..Default::default()
            },
            sheets: vec![SheetData {
                name: "Data".to_string(),
                rows: vec![vec![CellValue::infer_from_text("value".to_string())]],
                col_count: 1,
                ..Default::default()
            }],
        };
        let layouts = vec![SheetLayoutState::from_sheet(&workbook.sheets[0])];
        save_workbook_xlsx_safe(&workbook, &layouts, &target, false).unwrap();

        let mut archive = ZipArchive::new(File::open(&target).unwrap()).unwrap();
        let meta = parse_workbook_xml_meta(&mut archive);
        assert_eq!(meta.defined_names.len(), 2);
        for name in [
            "_xlnm.Print_Area",
            "_xlnm._FilterDatabase",
        ] {
            assert!(meta.defined_names.iter().any(|item| {
                item.name == name
                    && item.local_sheet_id == Some(0)
                    && item.hidden
                    && item.formula == "'Data'!$A$1:$D$20"
            }), "missing or changed built-in name: {name}");
        }
        let _ = std::fs::remove_file(target);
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
        font[2..4].copy_from_slice(&0x000Au16.to_le_bytes()); // italic + strikeout
        font[4..6].copy_from_slice(&2u16.to_le_bytes()); // red font
        font[6..8].copy_from_slice(&700u16.to_le_bytes()); // bold
        font[14] = 2; // font name character count
        font[15] = 1; // UTF-16LE
        font.extend_from_slice(&('宋' as u16).to_le_bytes());
        font.extend_from_slice(&('体' as u16).to_le_bytes());
        append_record(&mut stream, 0x0031, &font);

        let mut xf = vec![0; 20];
        xf[0..2].copy_from_slice(&0u16.to_le_bytes()); // font index
        xf[2..4].copy_from_slice(&14u16.to_le_bytes()); // date format
        xf[6] = 0x1A; // centered, wrapped, vertically centered
        xf[7] = 45; // text rotation
        xf[8] = 0x15; // indent 5 + shrink-to-fit
        let border1 = 1u32 | (1 << 8) | (1 << 12) | (3 << 16);
        xf[10..14].copy_from_slice(&border1.to_le_bytes());
        let border2 = 3u32 | (3 << 7) | (1 << 26); // top/bottom red, solid fill
        xf[14..18].copy_from_slice(&border2.to_le_bytes());
        xf[18..20].copy_from_slice(&5u16.to_le_bytes()); // yellow fill
        append_record(&mut stream, 0x00E0, &xf);

        // EXTERNSHEET：第 2 项引用外部工作簿，即使 iTabFirst 与本工作表索引相同也不能误映射为本地表。
        let mut extern_sheet = Vec::new();
        extern_sheet.extend_from_slice(&2u16.to_le_bytes());
        extern_sheet.extend_from_slice(&[0, 0, 0, 0, 0, 0]); // local workbook / first sheet
        extern_sheet.extend_from_slice(&1u16.to_le_bytes()); // external SUPBOOK
        extern_sheet.extend_from_slice(&0u16.to_le_bytes());
        extern_sheet.extend_from_slice(&0u16.to_le_bytes());
        append_record(&mut stream, 0x0017, &extern_sheet);

        // NAME：工作表级且隐藏的名称，localSheetId 在 BIFF 中从 1 开始。
        let mut defined_name = vec![0; 27];
        defined_name[0..2].copy_from_slice(&0x0021u16.to_le_bytes()); // hidden + built-in
        defined_name[3] = 1; // one-character built-in name code
        defined_name[4..6].copy_from_slice(&11u16.to_le_bytes()); // PtgArea3d formula length
        defined_name[8..10].copy_from_slice(&1u16.to_le_bytes()); // local sheet 0
        defined_name[14] = 0; // compressed string
        defined_name[15] = 0x0D; // _FilterDatabase
        defined_name[16] = 0x3B; // PtgArea3d
        defined_name[17..19].copy_from_slice(&0u16.to_le_bytes()); // internal XTI
        defined_name[19..21].copy_from_slice(&2u16.to_le_bytes()); // first row
        defined_name[21..23].copy_from_slice(&10u16.to_le_bytes()); // last row
        defined_name[23..25].copy_from_slice(&0u16.to_le_bytes()); // first column
        defined_name[25..27].copy_from_slice(&3u16.to_le_bytes()); // last column
        append_record(&mut stream, 0x0018, &defined_name);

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

        let mut pane = vec![0; 10];
        pane[0..2].copy_from_slice(&1u16.to_le_bytes()); // freeze one column
        pane[2..4].copy_from_slice(&2u16.to_le_bytes()); // freeze two rows
        pane[9] = 0; // frozen pane
        append_record(&mut stream, 0x0041, &pane);

        let mut row_info = vec![0; 16];
        row_info[0..2].copy_from_slice(&2u16.to_le_bytes());
        row_info[2..4].copy_from_slice(&0u16.to_le_bytes()); // first column
        row_info[4..6].copy_from_slice(&4u16.to_le_bytes()); // last column, exclusive
        row_info[6..8].copy_from_slice(&360u16.to_le_bytes()); // 18 pt
        row_info[14..16].copy_from_slice(&0u16.to_le_bytes()); // default row XF
        row_info[12..14].copy_from_slice(&0x0002u16.to_le_bytes()); // zero-height/hidden
        append_record(&mut stream, 0x0208, &row_info);

        let mut col_info = vec![0; 12];
        col_info[0..2].copy_from_slice(&2u16.to_le_bytes());
        col_info[2..4].copy_from_slice(&3u16.to_le_bytes());
        col_info[4..6].copy_from_slice(&2560u16.to_le_bytes()); // 10 characters
        col_info[8..10].copy_from_slice(&1u16.to_le_bytes()); // hidden
        append_record(&mut stream, 0x007D, &col_info);

        let mut rk = vec![0; 10];
        rk[0..2].copy_from_slice(&0u16.to_le_bytes());
        rk[2..4].copy_from_slice(&2u16.to_le_bytes());
        rk[4..6].copy_from_slice(&0u16.to_le_bytes());
        append_record(&mut stream, 0x027E, &rk);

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

        // 三个单元格共用一个相对引用公式，验证 BIFF PtgExp/SHRFMLA 展开。
        for row in 0u16..3 {
            let mut formula = vec![0; 22];
            formula[0..2].copy_from_slice(&row.to_le_bytes());
            formula[2..4].copy_from_slice(&1u16.to_le_bytes());
            formula[20..22].copy_from_slice(&5u16.to_le_bytes());
            formula.push(0x01); // PtgExp
            formula.extend_from_slice(&0u16.to_le_bytes()); // shared formula anchor row
            formula.extend_from_slice(&1u16.to_le_bytes()); // shared formula anchor column
            append_record(&mut stream, 0x0006, &formula);
        }
        let mut shared_formula = Vec::new();
        shared_formula.extend_from_slice(&0u16.to_le_bytes()); // first row
        shared_formula.extend_from_slice(&2u16.to_le_bytes()); // last row
        shared_formula.push(1); // first column
        shared_formula.push(1); // last column
        shared_formula.extend_from_slice(&[0, 0]); // reserved / cUse
        shared_formula.extend_from_slice(&11u16.to_le_bytes()); // formula token bytes
        shared_formula.extend_from_slice(&[
            0x4C, 0, 0, 0xFF, 0xC0, // PtgRefN: previous column, same row
            0x4C, 0, 0, 0x00, 0xC0, // PtgRefN: same column and row
            0x05, // multiply
        ]);
        append_record(&mut stream, 0x04BC, &shared_formula);

        let mut external_formula = vec![0; 22];
        external_formula[0..2].copy_from_slice(&3u16.to_le_bytes());
        external_formula[2..4].copy_from_slice(&1u16.to_le_bytes());
        external_formula[20..22].copy_from_slice(&7u16.to_le_bytes());
        external_formula.extend_from_slice(&[0x5A, 1, 0, 0, 0, 0, 0]); // external PtgRef3d
        append_record(&mut stream, 0x0006, &external_formula);
        append_record(&mut stream, 0x000A, &[]);
        stream
    }

    #[test]
    fn parses_biff8_font_fill_border_alignment_and_cell_xfs() {
        let stream = synthetic_biff8_stream();
        let parsed = parse_biff8_style_data(&stream).expect("synthetic BIFF8 style stream");
        assert_eq!(parsed.cells_by_sheet["S"].get(&(0, 0)), Some(&0));
        assert_eq!(parsed.cells_by_sheet["S"].get(&(0, 1)), Some(&0));
        assert_eq!(parsed.cells_by_sheet["S"].get(&(0, 2)), Some(&0));
        assert_eq!(parsed.row_heights_by_sheet["S"].get(&2), Some(&24.0));
        assert_eq!(parsed.col_widths_by_sheet["S"].get(&2), Some(&86.0));
        assert!(parsed.hidden_cols_by_sheet["S"].contains(&2));
        assert!(parsed.hidden_rows_by_sheet["S"].contains(&2));
        assert_eq!(parsed.freeze_panes_by_sheet.get("S"), Some(&(2, 1)));
        assert_eq!(parsed.extern_sheet_refs, vec![(0, 0, 0), (1, 0, 0)]);
        assert!(parsed.has_external_supbooks);
        assert_eq!(
            parsed.auto_filter_ranges_by_sheet.get("S"),
            Some(&AutoFilterRange { r0: 2, c0: 0, r1: 10, c1: 3 })
        );
        assert_eq!(
            parsed.defined_name_scopes,
            vec![(Some(0), true, Some("_xlnm._FilterDatabase".to_string()))]
        );
        assert_eq!(parsed.defined_name_record_count, 1);
        assert_eq!(parsed.defined_names.len(), 1);
        assert_eq!(parsed.defined_names[0].name, "_xlnm._FilterDatabase");
        assert_eq!(parsed.defined_names[0].formula, "'S'!$A$3:$D$11");

        let style_idx = parsed.xf_to_style_idx[0] as usize;
        let style = &parsed.styles[style_idx];
        assert!(style.bold);
        assert!(style.italic);
        assert!(style.strikeout);
        assert_eq!(style.font_name.as_deref(), Some("宋体"));
        assert_eq!(style.text_rotation, Some(45));
        assert_eq!(style.indent, 5);
        assert!(style.shrink_to_fit);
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
    fn biff_defined_names_preserve_relative_and_absolute_reference_flags() {
        let sheets = [("Sheet1".to_string(), 0usize)];
        let external_sheets = [(0u16, 0u16, 0u16)];
        let supbooks = vec![None];

        // B$6：列相对、行绝对。
        let relative_column = [0x24, 5, 0, 0x01, 0x40];
        assert_eq!(
            biff_defined_name_formula(&relative_column, None, &external_sheets, &supbooks, &sheets),
            Some(("B$6".to_string(), false))
        );

        // $B6：列绝对、行相对。
        let relative_row = [0x24, 5, 0, 0x01, 0x80];
        assert_eq!(
            biff_defined_name_formula(&relative_row, None, &external_sheets, &supbooks, &sheets),
            Some(("$B6".to_string(), false))
        );

        // B6：行列均相对。
        let both_relative = [0x24, 5, 0, 0x01, 0xC0];
        assert_eq!(
            biff_defined_name_formula(&both_relative, None, &external_sheets, &supbooks, &sheets),
            Some(("B6".to_string(), false))
        );
    }

    #[test]
    fn biff_name_formula_resolves_external_workbook_from_supbook() {
        let tokens = [
            0x3B, 0x01, 0x00, // PtgArea3d, XTI 1
            0x00, 0x00, 0x09, 0x00, 0x00, 0x00, 0x03, 0x00,
        ];
        let external_sheets = [(0u16, 0u16, 0u16), (1u16, 0u16, 0u16)];
        let sheets = [("S".to_string(), 0usize)];
        let supbooks = vec![
            None,
            Some(ExternalWorkbookLink {
                supbook_index: Some(1),
                target: Some("Book.xlsx".to_string()),
                sheet_names: vec!["Sheet1".to_string()],
                defined_names: Vec::new(),
                ooxml_part_path: None,
                ooxml_xml: None,
                ooxml_rels_xml: None,
            }),
        ];
        assert_eq!(
            biff_defined_name_formula(&tokens, Some(0), &external_sheets, &supbooks, &sheets),
            Some(("'[Book.xlsx]Sheet1'!$A$1:$D$10".to_string(), false))
        );
        let ref_tokens = [0x3A, 0x01, 0x00, 0x00, 0x00, 0x01, 0x00];
        assert_eq!(
            biff_defined_name_formula(&ref_tokens, Some(0), &external_sheets, &supbooks, &sheets),
            Some(("'[Book.xlsx]Sheet1'!$B$1".to_string(), false))
        );
        assert_eq!(
            biff_defined_name_formula(&tokens, Some(0), &external_sheets, &[], &sheets),
            Some(("#REF!".to_string(), true))
        );
    }

    #[test]
    fn decodes_biff8_builtin_filter_database_area_reference() {
        let tokens = [
            0x3B, 0x00, 0x00, // PtgArea3d, XTI 0
            0x04, 0x00, // first row (zero-based)
            0x09, 0x00, // last row
            0x01, 0x00, // first column
            0x05, 0x00, // last column
        ];
        let external_sheets = [(0u16, 0u16, 0u16)];
        let sheets = [("明细".to_string(), 0usize)];
        assert_eq!(
            biff_builtin_filter_range(&tokens, &external_sheets, &sheets),
            Some(("明细".to_string(), AutoFilterRange { r0: 4, c0: 1, r1: 9, c1: 5 }))
        );
        let external = [(1u16, 0u16, 0u16)];
        assert!(biff_builtin_filter_range(&tokens, &external, &sheets).is_none());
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
    fn expands_biff_shared_formulas_with_relative_references() {
        let path = std::env::temp_dir().join(format!(
            "wps_sheet_viewer_shared_formula_{}.et",
            std::process::id()
        ));
        let _ = std::fs::remove_file(&path);
        {
            let mut compound = cfb::create(&path).unwrap();
            let mut stream = compound.create_stream("/Workbook").unwrap();
            stream.write_all(&synthetic_biff8_stream()).unwrap();
        }
        let loaded = load_spreadsheet(&path).unwrap();
        assert_eq!(loaded.sheets[0].formulas.get(&(0, 1)).map(String::as_str), Some("=A1*B1"));
        assert_eq!(loaded.sheets[0].formulas.get(&(1, 1)).map(String::as_str), Some("=A2*B2"));
        assert_eq!(loaded.sheets[0].formulas.get(&(2, 1)).map(String::as_str), Some("=A3*B3"));
        let _ = std::fs::remove_file(&path);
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

        let mut workbook = WorkbookData {
            file_name: "synthetic.et".to_string(),
            source_format: SourceFormat::EtOle2,
            risk_info: WorkbookRiskInfo {
                defined_names_count: 1,
                defined_names: vec![DefinedName {
                    name: "LocalName".to_string(),
                    formula: "S!$A$1".to_string(),
                    ..Default::default()
                }],
                ..Default::default()
            },
            sheets: vec![SheetData {
                name: "S".to_string(),
                rows: vec![vec![CellValue::default()]],
                col_count: 4,
                ..Default::default()
            }],
        };
        assert!(apply_ole2_biff_styles(&path, &mut workbook));
        assert_eq!(workbook.risk_info.defined_names[0].name, "_xlnm._FilterDatabase");
        assert_eq!(workbook.risk_info.defined_names[0].local_sheet_id, Some(0));
        assert!(workbook.risk_info.defined_names[0].hidden);
        assert_eq!(workbook.risk_info.defined_names[0].formula, "$A$1");
        assert_eq!(workbook.sheets[0].row_heights_hint.get(&2), Some(&24.0));
        assert_eq!(workbook.sheets[0].col_widths_hint.get(&2), Some(&86.0));
        assert_eq!(workbook.sheets[0].freeze_rows_hint, 2);
        assert_eq!(workbook.sheets[0].freeze_cols_hint, 1);
        assert_eq!(
            workbook.sheets[0].auto_filter_range,
            Some(AutoFilterRange { r0: 2, c0: 0, r1: 10, c1: 3 })
        );
        assert!(workbook.sheets[0].hidden_rows_hint.contains(&2));
        assert!(workbook.sheets[0].hidden_cols_hint.contains(&2));
        assert_eq!(workbook.sheets[0].rows[2][0].style_idx, 1);
        assert_eq!(workbook.sheets[0].rows[2][3].style_idx, 1);
        // 外部引用公式无法解码时，优先保留 BIFF 记录里的缓存结果（此夹具缓存为 0），
        // 不写入 #REF! 伪公式。
        assert_eq!(workbook.sheets[0].formulas.get(&(3, 1)).map(String::as_str), None);
        assert_eq!(workbook.sheets[0].rows[3][1].text, "0");
        assert!(workbook.risk_info.has_external_links);

        let _ = std::fs::remove_file(&path);
    }

    #[test]
    fn restores_biff_names_when_calamine_returns_none() {
        let path = std::env::temp_dir().join(format!(
            "wps_sheet_viewer_biff_names_{}.et",
            std::process::id()
        ));
        let _ = std::fs::remove_file(&path);
        {
            let stream_data = synthetic_biff8_stream();
            let mut compound = cfb::create(&path).unwrap();
            let mut stream = compound.create_stream("/Workbook").unwrap();
            stream.write_all(&stream_data).unwrap();
        }
        let mut workbook = WorkbookData {
            file_name: "synthetic.et".to_string(),
            source_format: SourceFormat::EtOle2,
            risk_info: WorkbookRiskInfo::default(),
            sheets: vec![SheetData {
                name: "S".to_string(),
                rows: vec![vec![CellValue::default()]],
                col_count: 4,
                ..Default::default()
            }],
        };
        assert!(apply_ole2_biff_styles(&path, &mut workbook));
        assert_eq!(workbook.risk_info.defined_names_count, 1);
        assert_eq!(workbook.risk_info.defined_names.len(), 1);
        let name = &workbook.risk_info.defined_names[0];
        assert_eq!(name.name, "_xlnm._FilterDatabase");
        assert_eq!(name.formula, "'S'!$A$3:$D$11");
        assert_eq!(name.local_sheet_id, Some(0));
        assert!(name.hidden);
        assert!(workbook.risk_info.notes.iter().any(|note| note.contains("恢复 1 个命名定义")));
        let _ = std::fs::remove_file(&path);
    }


    fn biff_test_temp_path(name: &str) -> PathBuf {
        let ts = std::time::SystemTime::now()
            .duration_since(std::time::UNIX_EPOCH)
            .unwrap()
            .as_nanos();
        std::env::temp_dir().join(format!(
            "wps_biff_builtin_{}_{}_{}",
            std::process::id(),
            ts,
            name
        ))
    }

    fn append_builtin_name_record(stream: &mut Vec<u8>, code: u8, local_sheet: u16, hidden: bool) {
        let mut payload = vec![0u8; 15];
        let flags = 0x0020u16 | if hidden { 0x0001 } else { 0 };
        payload[0..2].copy_from_slice(&flags.to_le_bytes());
        payload[3] = 1; // built-in names use one-byte name codes
        payload[4..6].copy_from_slice(&11u16.to_le_bytes());
        payload[8..10].copy_from_slice(&local_sheet.to_le_bytes());
        payload[14] = 0; // built-in name code is not a Unicode string
        payload.push(code);
        // PtgArea3d: XTI 0, rows 2..10, columns A..D.
        payload.extend_from_slice(&[0x3B, 0, 0, 2, 0, 10, 0, 0, 0, 3, 0]);
        append_record(stream, 0x0018, &payload);
    }

    fn synthetic_biff8_stream_with_builtin_names() -> Vec<u8> {
        let mut stream = synthetic_biff8_stream();

        let mut global_eof = None;
        let mut original_sheet_offset = None;
        let mut pos = 0usize;
        while pos + 4 <= stream.len() {
            let record_id = u16::from_le_bytes([stream[pos], stream[pos + 1]]);
            let record_len = u16::from_le_bytes([stream[pos + 2], stream[pos + 3]]) as usize;
            if record_id == 0x0085 && original_sheet_offset.is_none() {
                original_sheet_offset = Some(u32::from_le_bytes(
                    stream[pos + 4..pos + 8].try_into().unwrap(),
                ) as usize);
            }
            if record_id == 0x000A {
                global_eof = Some(pos);
                break;
            }
            pos += 4 + record_len;
        }
        let insertion = global_eof.expect("BIFF globals EOF");
        let old_sheet_offset = original_sheet_offset.expect("first BOUNDSHEET");
        let original_sheet_len = stream.len() - old_sheet_offset;

        let mut inserted = Vec::new();
        append_builtin_name_record(&mut inserted, 0x06, 1, false); // Print_Area, sheet S
        append_builtin_name_record(&mut inserted, 0x07, 1, true);  // Print_Titles, hidden, sheet S
        append_builtin_name_record(&mut inserted, 0x06, 2, true);  // Print_Area, hidden, sheet T

        let second_sheet_offset = old_sheet_offset + inserted.len() + 14 + original_sheet_len;
        let mut second_boundsheet = Vec::new();
        second_boundsheet.extend_from_slice(&(second_sheet_offset as u32).to_le_bytes());
        second_boundsheet.extend_from_slice(&[0, 0, 1, 1]); // visible worksheet named T
        second_boundsheet.extend_from_slice(&(b'T' as u16).to_le_bytes());
        append_record(&mut inserted, 0x0085, &second_boundsheet);

        stream.splice(insertion..insertion, inserted.iter().copied());

        // The original BOUNDSHEET now points past the inserted global records.
        let mut pos = 0usize;
        let mut boundsheet_index = 0usize;
        while pos + 4 <= stream.len() {
            let record_id = u16::from_le_bytes([stream[pos], stream[pos + 1]]);
            let record_len = u16::from_le_bytes([stream[pos + 2], stream[pos + 3]]) as usize;
            if record_id == 0x0085 {
                let offset = if boundsheet_index == 0 {
                    old_sheet_offset + inserted.len()
                } else {
                    second_sheet_offset
                };
                stream[pos + 4..pos + 8].copy_from_slice(&(offset as u32).to_le_bytes());
                boundsheet_index += 1;
            }
            if record_id == 0x000A {
                break;
            }
            pos += 4 + record_len;
        }

        // A minimal second worksheet stream (BOF + EOF).
        append_record(&mut stream, 0x0809, &[0; 16]);
        append_record(&mut stream, 0x000A, &[]);
        stream
    }

    fn defined_name_snapshot(names: &[DefinedName]) -> Vec<(String, String, Option<usize>, bool)> {
        let mut snapshot: Vec<_> = names
            .iter()
            .map(|name| {
                let canonical_name = canonical_defined_name(&name.name);
                let mut formula = normalize_defined_name_formula(&name.formula);
                // _FilterDatabase 的 localSheetId 已明确作用域，公式可带或不带工作表前缀。
                if canonical_name == "_xlnm._FilterDatabase" {
                    if let Some((_, range)) = formula.rsplit_once('!') {
                        formula = range.to_string();
                    }
                }
                (canonical_name, formula, name.local_sheet_id, name.hidden)
            })
            .collect();
        snapshot.sort();
        snapshot
    }

    #[test]
    fn defined_name_aliases_and_broken_biff_refs_are_excel_safe() {
        assert_eq!(canonical_defined_name("Print_Area"), "_xlnm.Print_Area");
        assert_eq!(canonical_defined_name("Print_Titles"), "_xlnm.Print_Titles");
        assert_eq!(canonical_defined_name("_FilterDatabase"), "_xlnm._FilterDatabase");
        assert_eq!(normalize_defined_name_formula("#REF!#REF!"), "#REF!");
        assert_eq!(normalize_defined_name_formula("封面!#REF!"), "#REF!");
        assert_eq!(
            normalize_defined_name_formula("IF(A1=\"#REF!\",#REF!,0)"),
            "IF(A1=\"#REF!\",#REF!,0)"
        );
    }

    #[test]
    fn biff8_print_area_titles_filter_hidden_and_sheet_scopes_survive_xlsx_roundtrip() {
        let path = biff_test_temp_path("builtin_names_multi_sheet.et");
        let output = biff_test_temp_path("builtin_names_multi_sheet_roundtrip.xlsx");
        let _ = std::fs::remove_file(&path);
        let stream = synthetic_biff8_stream_with_builtin_names();
        {
            let mut compound = cfb::create(&path).unwrap();
            let mut workbook_stream = compound.create_stream("/Workbook").unwrap();
            workbook_stream.write_all(&stream).unwrap();
        }

        let mut workbook = WorkbookData {
            file_name: "builtin_names_multi_sheet.et".to_string(),
            source_format: SourceFormat::EtOle2,
            risk_info: WorkbookRiskInfo::default(),
            sheets: vec![
                SheetData {
                    name: "S".to_string(),
                    rows: vec![vec![CellValue::infer_from_text("header".to_string())]],
                    col_count: 4,
                    ..Default::default()
                },
                SheetData {
                    name: "T".to_string(),
                    rows: vec![vec![CellValue::infer_from_text("header".to_string())]],
                    col_count: 4,
                    ..Default::default()
                },
            ],
        };
        assert!(apply_ole2_biff_styles(&path, &mut workbook));
        let names = &workbook.risk_info.defined_names;
        assert_eq!(names.len(), 4, "one filter name plus three print names");
        for (name, scope, hidden) in [
            ("_xlnm._FilterDatabase", Some(0), true),
            ("_xlnm.Print_Area", Some(0), false),
            ("_xlnm.Print_Titles", Some(0), true),
            ("_xlnm.Print_Area", Some(1), true),
        ] {
            assert_eq!(
                names.iter().filter(|item| {
                    item.name == name && item.local_sheet_id == scope && item.hidden == hidden
                }).count(),
                1,
                "expected exactly one {name} for scope {scope:?} (hidden={hidden})"
            );
        }

        let before = defined_name_snapshot(names);
        let layouts: Vec<_> = workbook.sheets.iter().map(SheetLayoutState::from_sheet).collect();
        save_workbook_xlsx_safe(&workbook, &layouts, &output, false).unwrap();
        let reopened = load_spreadsheet(&output).unwrap();
        let after = defined_name_snapshot(&reopened.risk_info.defined_names);
        assert_eq!(after, before, "BIFF built-in names changed during XLSX save/reopen");

        for key in [
            ("_xlnm._FilterDatabase", Some(0), true),
            ("_xlnm.Print_Area", Some(0), false),
            ("_xlnm.Print_Titles", Some(0), true),
            ("_xlnm.Print_Area", Some(1), true),
        ] {
            assert_eq!(
                reopened.risk_info.defined_names.iter().filter(|item| {
                    item.name == key.0 && item.local_sheet_id == key.1 && item.hidden == key.2
                }).count(),
                1,
                "duplicate or missing built-in name after reopen: {key:?}"
            );
        }

        let _ = std::fs::remove_file(&path);
        let _ = std::fs::remove_file(&output);
    }

    #[test]
    #[ignore = "requires the original WPS ET and its WPS/Excel-converted XLSX fixture"]
    fn real_et_metadata_and_defined_names_match_converted_xlsx_and_survive_roundtrip() {
        let source_path = std::env::var_os("WPS_ET_REGRESSION_SOURCE")
            .expect("set WPS_ET_REGRESSION_SOURCE to the original .et file");
        let expected_xlsx_path = std::env::var_os("WPS_ET_REGRESSION_EXPECTED_XLSX");
        let source = load_spreadsheet(Path::new(&source_path)).expect("load original ET");

        let structure_snapshot = |workbook: &WorkbookData| {
            workbook.sheets.iter().map(|sheet| {
                let mut hidden_rows: Vec<_> = sheet.hidden_rows_hint.iter().copied().collect();
                let mut hidden_cols: Vec<_> = sheet.hidden_cols_hint.iter().copied().collect();
                let layout = SheetLayoutState::from_sheet(sheet);
                let mut row_heights: Vec<_> = layout.row_heights.iter()
                    .enumerate()
                    // 默认 24px 行高不需要写入 XML；只比较有实际版式意义的自定义行高。
                    .filter(|(_, value)| (**value - 24.0).abs() > 1.0)
                    .map(|(idx, value)| (idx, *value))
                    .collect();
                let mut col_widths: Vec<_> = layout.col_widths.iter()
                    .enumerate()
                    .map(|(idx, value)| (idx, *value))
                    .collect();
                hidden_rows.sort_unstable();
                hidden_cols.sort_unstable();
                row_heights.sort_by_key(|(idx, _)| *idx);
                col_widths.sort_by_key(|(idx, _)| *idx);
                let mut merges: Vec<_> = sheet.merges.iter()
                    .map(|m| (m.r0, m.c0, m.r1, m.c1)).collect();
                merges.sort_unstable();
                let filter = sheet.auto_filter_range.map(|r| (r.r0, r.c0, r.r1, r.c1));
                let nonempty = sheet.rows.iter().flatten().filter(|cell| !cell.text.is_empty()).count();
                // BIFF ROW records can extend the in-memory vector with trailing blank rows.
                // Those rows are not part of the logical used range unless they carry cell
                // content/style, formulas, merges, or explicit row metadata. Cell/style and
                // metadata snapshots below verify those meaningful records independently.
                let logical_row_count = sheet.rows.iter().enumerate()
                    .filter_map(|(r, row)| row.iter().any(|cell| {
                        !cell.text.is_empty() || cell.style_idx != 0
                    }).then_some(r + 1))
                    .chain(sheet.formulas.iter()
                        .filter(|(_, formula)| !is_error_literal_formula(formula))
                        .map(|(&(r, _), _)| r + 1))
                    .chain(sheet.merges.iter().map(|merge| merge.r1 + 1))
                    .chain(sheet.row_heights_hint.iter()
                        .filter(|(_, height)| (**height - 24.0).abs() > 1.0)
                        .map(|(r, _)| r + 1))
                    .chain(sheet.hidden_rows_hint.iter().map(|r| r + 1))
                    .max()
                    .unwrap_or(0);
                // OOXML column widths are quantized to 1/256 character units; compare
                // their resulting display widths at pixel precision, not raw f32 values.
                let row_heights = row_heights.into_iter()
                    .map(|(r, height)| (r, (height * 10.0).round() as i32))
                    .collect::<Vec<_>>();
                let col_widths = col_widths.into_iter()
                    .map(|(c, width)| (c, width.round() as i32))
                    .collect::<Vec<_>>();
                // BIFF 自动筛选只携带范围；XLSX 写入器会为同一范围生成最小 autoFilter 节点。
                // 只有 filterColumn / sortState 才代表需要无损比较的额外筛选语义。
                let advanced_auto_filter_xml = sheet.auto_filter_xml.as_ref()
                    .filter(|xml| xml.contains("<filterColumn") || xml.contains("<sortState"))
                    .cloned();
                (
                    sheet.name.clone(),
                    sheet.hidden,
                    (
                        logical_row_count,
                        layout.col_widths.len(),
                        nonempty,
                        sheet.formulas.values()
                            .filter(|formula| !is_error_literal_formula(formula))
                            .count(),
                    ),
                    (merges, filter, advanced_auto_filter_xml),
                    (hidden_rows, hidden_cols),
                    (sheet.freeze_rows_hint, sheet.freeze_cols_hint, row_heights, col_widths),
                )
            }).collect::<Vec<_>>()
        };
        let cell_value_snapshot = |workbook: &WorkbookData| {
            workbook.sheets.iter().map(|sheet| {
                let cells = sheet.rows.iter().enumerate().flat_map(|(r, row)| {
                    row.iter().enumerate().filter_map(move |(c, cell)| {
                        let error_value = sheet.formulas.get(&(r, c))
                            .filter(|formula| is_error_literal_formula(formula))
                            .map(|formula| formula.trim().trim_start_matches('=').to_string());
                        (cell.style_idx != 0 || !cell.text.is_empty() || sheet.formulas.contains_key(&(r, c)))
                            .then(|| {
                                if let Some(error_value) = error_value {
                                    (r, c, error_value, CellKind::Error, None)
                                } else {
                                    (r, c, cell.text.clone(), cell.kind, cell.date_serial)
                                }
                            })
                    })
                }).collect::<Vec<_>>();
                let mut formulas: Vec<_> = sheet.formulas.iter()
                    .filter(|(_, formula)| !is_error_literal_formula(formula))
                    .map(|((r, c), formula)| (*r, *c, formula.clone())).collect();
                formulas.sort_by_key(|(r, c, _)| (*r, *c));
                (sheet.name.clone(), cells, formulas)
            }).collect::<Vec<_>>()
        };
        // BIFF 的 0x7FFF 字体颜色表示自动颜色（模型中为 None）。
        // rust_xlsxwriter 写出的默认 Office 主题字体可能显式解析为黑色 RGB。
        // 在默认 Office 主题下两者视觉等效，比较前统一为自动默认色，避免把
        // OOXML 对默认字体颜色的显式序列化误判成样式变化。
        // Excel 的换行与缩小字体填充属于互斥的对齐行为；当两者同时存在时，
        // XLSX 写入器按换行优先输出。与 style_is_preserved 的校验规则保持一致，
        // 仅在换行已启用时忽略 shrinkToFit 的冗余标志，其他样式字段仍严格比较。
        let canonicalize_style = |mut style: CellStyle| {
            if style.font_color == Some([0, 0, 0]) {
                style.font_color = None;
            }
            if style.wrap_text {
                style.shrink_to_fit = false;
            }
            style
        };
        let cell_style_snapshot = |workbook: &WorkbookData| {
            workbook.sheets.iter().map(|sheet| {
                let cells = sheet.rows.iter().enumerate().flat_map(|(r, row)| {
                    row.iter().enumerate().filter_map(move |(c, cell)| {
                        (cell.style_idx != 0 || !cell.text.is_empty())
                            .then(|| {
                                (
                                    r,
                                    c,
                                    canonicalize_style(sheet.style_of(cell.style_idx).clone()),
                                )
                            })
                    })
                }).collect::<Vec<_>>();
                (sheet.name.clone(), cells)
            }).collect::<Vec<_>>()
        };

        let source_structure = structure_snapshot(&source);
        let source_values_and_formulas = cell_value_snapshot(&source);
        let source_cell_styles = cell_style_snapshot(&source);
        let source_external_links = source.risk_info.external_workbook_links.clone();
        let source_names = defined_name_snapshot(&source.risk_info.defined_names);
        assert_eq!(
            source.risk_info.defined_names_count,
            source.risk_info.defined_names.len(),
            "original ET contains defined names that the parser did not recover"
        );

        let source_keys: Vec<_> = source.risk_info.defined_names.iter()
            .map(|name| (name.name.clone(), name.local_sheet_id))
            .collect();
        assert_eq!(source_keys.len(), source_keys.iter().collect::<HashSet<_>>().len(),
            "duplicate defined-name keys in original ET");

        // The real ET roundtrip is independently testable. A separately
        // converted WPS/Excel XLSX is optional because some conversion paths
        // (including LibreOffice and certain supplied exports) drop definedNames.
        let roundtrip_path = biff_test_temp_path("real_et_roundtrip.xlsx");
        let layouts: Vec<_> = source.sheets.iter().map(SheetLayoutState::from_sheet).collect();
        save_workbook_xlsx_safe(&source, &layouts, &roundtrip_path, false)
            .expect("save original ET as XLSX");
        let roundtrip = load_spreadsheet(&roundtrip_path).expect("reopen roundtrip XLSX");
        let roundtrip_names = defined_name_snapshot(&roundtrip.risk_info.defined_names);
        assert_eq!(
            roundtrip_names,
            source_names,
            "defined names changed after ET -> XLSX -> reopen"
        );
        let roundtrip_structure = structure_snapshot(&roundtrip);
        if roundtrip_structure != source_structure {
            for (index, (source_item, roundtrip_item)) in source_structure.iter()
                .zip(roundtrip_structure.iter()).enumerate()
            {
                if source_item != roundtrip_item {
                    eprintln!(
                        "[ET snapshot diff] sheet_index={} source={:?} roundtrip={:?}",
                        index, source_item, roundtrip_item
                    );
                }
            }
            for (source_sheet, roundtrip_sheet) in source.sheets.iter().zip(roundtrip.sheets.iter()) {
                let source_widths: Vec<_> = source_sheet.col_widths_hint.iter()
                    .map(|(index, width)| (*index, *width)).collect();
                let roundtrip_widths: Vec<_> = roundtrip_sheet.col_widths_hint.iter()
                    .map(|(index, width)| (*index, *width)).collect();
                let source_heights: Vec<_> = source_sheet.row_heights_hint.iter().map(|(index, height)| (*index, *height)).collect();
                let roundtrip_heights: Vec<_> = roundtrip_sheet.row_heights_hint.iter().map(|(index, height)| (*index, *height)).collect();
                let source_hidden: Vec<_> = source_sheet.hidden_rows_hint.iter().copied().collect();
                let roundtrip_hidden: Vec<_> = roundtrip_sheet.hidden_rows_hint.iter().copied().collect();
                eprintln!(
                    "[ET roundtrip diagnostic] sheet={} source_rows={} roundtrip_rows={} source_hidden={:?} roundtrip_hidden={:?} source_heights={:?} roundtrip_heights={:?} source_widths={:?} roundtrip_widths={:?}",
                    source_sheet.name,
                    source_sheet.rows.len(),
                    roundtrip_sheet.rows.len(),
                    &source_hidden.iter().take(20).collect::<Vec<_>>(),
                    &roundtrip_hidden.iter().take(20).collect::<Vec<_>>(),
                    format!("len={} first20={:?}", source_heights.len(), source_heights.iter().take(20).collect::<Vec<_>>()),
                    format!("len={} first20={:?}", roundtrip_heights.len(), roundtrip_heights.iter().take(20).collect::<Vec<_>>()),
                    format!("len={} first8={:?}", source_widths.len(), source_widths.iter().take(8).collect::<Vec<_>>()),
                    format!("len={} first8={:?}", roundtrip_widths.len(), roundtrip_widths.iter().take(8).collect::<Vec<_>>())
                );
            }
            if let Ok(file) = File::open(&roundtrip_path) {
                if let Ok(mut archive) = ZipArchive::new(file) {
                    let meta = parse_workbook_xml_meta(&mut archive);
                    let approval_path = meta.sheet_paths.get("审批表").cloned();
                    eprintln!(
                        "[ET roundtrip diagnostic] approval sheet path={:?}; sheet paths={:?}",
                        approval_path,
                        meta.sheet_paths
                    );
                    if let Some(path) = approval_path {
                        if let Some(xml) = read_zip_string(&mut archive, &path) {
                            let row_tags: Vec<_> = xml
                                .split("<row")
                                .skip(1)
                                .filter_map(|part| part.split('>').next())
                                .filter(|tag| {
                                    tag.contains("hidden")
                                        || tag.contains("r=\"19\"")
                                        || tag.contains("r=\"20\"")
                                        || tag.contains("r=\"21\"")
                                        || tag.contains("r=\"22\"")
                                        || tag.contains("r=\"23\"")
                                })
                                .map(|tag| format!("<row{tag}>"))
                                .collect();
                            eprintln!(
                                "[ET roundtrip diagnostic] approval resolved XML row tags={:?}",
                                row_tags
                            );
                        }
                    }
                }
            }
        }
        assert!(
            roundtrip_structure == source_structure,
            "sheet visibility, values, formulas, merges, filters, hidden rows/columns, freeze panes, or dimensions changed after ET roundtrip; see compact diagnostics above"
        );
        // 诊断真实 ET 工程编码在 XLSX 导出后的底层 XML 存储形态，避免仅凭 Calamine 显示值推断。
        if let (Some(source_sheet), Some(roundtrip_sheet)) = (
            source.sheets.iter().find(|sheet| sheet.name == "调差明细2026.9"),
            roundtrip.sheets.iter().find(|sheet| sheet.name == "调差明细2026.9"),
        ) {
            for (row, col) in [(3usize, 2usize), (4, 2), (5, 2)] {
                let source_cell = source_sheet.rows.get(row).and_then(|cells| cells.get(col));
                eprintln!(
                    "[ET code diagnostic] source={}{} value={:?} kind={:?} style_idx={} num_fmt={:?}; roundtrip={:?}",
                    col_to_excel_name(col), row + 1,
                    source_cell.map(|cell| cell.text.as_str()),
                    source_cell.map(|cell| cell.kind),
                    source_cell.map(|cell| cell.style_idx).unwrap_or(0),
                    source_cell.and_then(|cell| source_sheet.styles.get(cell.style_idx as usize)).and_then(|style| style.num_fmt.as_deref()),
                    roundtrip_sheet.rows.get(row).and_then(|cells| cells.get(col)).map(|cell| (&cell.text, cell.kind, cell.style_idx))
                );
            }
        }
        if let Ok(file) = File::open(&roundtrip_path) {
            if let Ok(mut archive) = ZipArchive::new(file) {
                let meta = parse_workbook_xml_meta(&mut archive);
                if let Some(path) = meta.sheet_paths.get("调差明细2026.9") {
                    if let Some(xml) = read_zip_string(&mut archive, path) {
                        for coordinate in ["C4", "C5", "C6"] {
                            if let Some(position) = xml.find(&format!("r=\"{coordinate}\"")) {
                                let start = xml[..position].rfind("<c").unwrap_or(position);
                                let end = xml[position..].find("</c>").map(|offset| position + offset + 4).unwrap_or(position + 160).min(xml.len());
                                eprintln!("[ET code raw OOXML] {} {}", coordinate, &xml[start..end]);
                            }
                        }
                    }
                }
            }
        }
        let roundtrip_values_and_formulas = cell_value_snapshot(&roundtrip);
        if roundtrip_values_and_formulas != source_values_and_formulas {
            for (index, (source_sheet, actual_sheet)) in source_values_and_formulas.iter()
                .zip(roundtrip_values_and_formulas.iter()).enumerate()
            {
                let (source_name, source_cells, source_formulas) = source_sheet;
                let (actual_name, actual_cells, actual_formulas) = actual_sheet;
                let cell_diffs = source_cells.iter().zip(actual_cells.iter())
                    .enumerate().filter(|(_, (left, right))| left != right)
                    .take(20).collect::<Vec<_>>();
                let formula_diffs = source_formulas.iter().zip(actual_formulas.iter())
                    .enumerate().filter(|(_, (left, right))| left != right)
                    .take(20).collect::<Vec<_>>();
                if source_cells != actual_cells || source_formulas != actual_formulas {
                    eprintln!(
                        "[ET value diff] sheet_index={} source_sheet={:?} actual_sheet={:?} source_cells={} actual_cells={} source_formulas={} actual_formulas={} cell_diffs={:?} formula_diffs={:?} source_cell_tail={:?} actual_cell_tail={:?}",
                        index, source_name, actual_name, source_cells.len(), actual_cells.len(),
                        source_formulas.len(), actual_formulas.len(), cell_diffs, formula_diffs,
                        source_cells.iter().rev().take(5).collect::<Vec<_>>(),
                        actual_cells.iter().rev().take(5).collect::<Vec<_>>()
                    );
                }
            }
        }
        assert!(
            roundtrip_values_and_formulas == source_values_and_formulas,
            "individual cell values, types, date serials, or formula coordinates/text changed after ET roundtrip"
        );
        let roundtrip_cell_styles = cell_style_snapshot(&roundtrip);
        if roundtrip_cell_styles != source_cell_styles {
            for (index, (source_sheet, actual_sheet)) in source_cell_styles.iter()
                .zip(roundtrip_cell_styles.iter()).enumerate()
            {
                let (source_name, source_cells) = source_sheet;
                let (actual_name, actual_cells) = actual_sheet;
                let style_diffs = source_cells.iter().zip(actual_cells.iter())
                    .enumerate().filter(|(_, (left, right))| left != right)
                    .take(20).collect::<Vec<_>>();
                if source_cells != actual_cells {
                    eprintln!(
                        "[ET style diff] sheet_index={} source_sheet={:?} actual_sheet={:?} source_cells={} actual_cells={} style_diffs={:?}",
                        index, source_name, actual_name, source_cells.len(), actual_cells.len(), style_diffs
                    );
                }
            }
        }
        assert!(
            roundtrip_cell_styles == source_cell_styles,
            "cell font, fill, border, number format, or alignment changed after ET roundtrip"
        );
        assert_eq!(
            external_workbook_link_snapshot(&roundtrip.risk_info.external_workbook_links),
            external_workbook_link_snapshot(&source_external_links),
            "external workbook link targets, sheet names, or defined names changed after ET roundtrip"
        );
        if let Some(expected_xlsx_path) = expected_xlsx_path {
            let expected = load_spreadsheet(Path::new(&expected_xlsx_path))
                .expect("load optional WPS/Excel-converted XLSX");
            let expected_names = defined_name_snapshot(&expected.risk_info.defined_names);
            assert_eq!(
                expected.risk_info.defined_names_count,
                expected.risk_info.defined_names.len(),
                "converted XLSX contains defined names that the parser did not recover"
            );
            let expected_keys: Vec<_> = expected.risk_info.defined_names.iter()
                .map(|name| (name.name.clone(), name.local_sheet_id))
                .collect();
            assert_eq!(expected_keys.len(), expected_keys.iter().collect::<HashSet<_>>().len(),
                "duplicate defined-name keys in converted XLSX");
            assert_eq!(
                source_names,
                expected_names,
                "defined names differ between original ET and separately converted XLSX"
            );
            assert_eq!(
                source_structure,
                structure_snapshot(&expected),
                "sheet visibility, cell/formula counts, merges, filters, hidden rows/columns, freeze panes, or dimensions differ from converted XLSX"
            );
            assert_eq!(
                source_values_and_formulas,
                cell_value_snapshot(&expected),
                "individual cell values, types, date serials, or formula coordinates/text differ from converted XLSX"
            );
            assert_eq!(
                source_cell_styles,
                cell_style_snapshot(&expected),
                "cell-level font, fill, border, number format, or alignment differs from the independently converted XLSX"
            );
            assert_eq!(
                source.risk_info.external_workbook_links.len(),
                expected.risk_info.external_workbook_links.len(),
                "external workbook link counts differ from converted XLSX"
            );
        }
        let _ = std::fs::remove_file(roundtrip_path);
    }

}


#[cfg(test)]
mod export_fallback_regression_tests {
    use super::*;
    use crate::model::{CellValue, SheetData};

    #[test]
    fn repository_root_1_et_roundtrips_l317_style_without_loss() {
        let source_path = Path::new(env!("CARGO_MANIFEST_DIR")).join("1.et");
        assert!(source_path.is_file(), "repository regression fixture 1.et is missing");
        let workbook = load_spreadsheet(&source_path).expect("load repository root 1.et");
        let sheet_index = workbook.sheets.iter().position(|sheet| {
            sheet.name.trim() == "零号工程量清单计量支付明细表"
        }).expect("target worksheet is missing from 1.et");
        let source_sheet = &workbook.sheets[sheet_index];
        let source_cell = source_sheet.rows.get(316)
            .and_then(|row| row.get(11))
            .expect("target cell L317 is missing from 1.et");
        let source_style = source_sheet.style_of(source_cell.style_idx).clone();

        let output = std::env::temp_dir().join(format!(
            "wps_sheet_viewer_1_et_l317_{}.xlsx",
            std::process::id()
        ));
        let layouts: Vec<_> = workbook.sheets.iter().map(SheetLayoutState::from_sheet).collect();
        save_workbook_xlsx_safe(&workbook, &layouts, &output, false)
            .expect("1.et -> XLSX export must pass style validation");
        let reopened = load_spreadsheet(&output).expect("reopen 1.et roundtrip XLSX");
        let reopened_sheet = reopened.sheets.iter().find(|sheet| {
            sheet.name.trim() == "零号工程量清单计量支付明细表"
        }).expect("target worksheet missing after XLSX roundtrip");
        let reopened_cell = reopened_sheet.rows.get(316)
            .and_then(|row| row.get(11))
            .expect("target cell L317 missing after XLSX roundtrip");
        let reopened_style = reopened_sheet.style_of(reopened_cell.style_idx);
        assert!(
            style_is_preserved(&source_style, reopened_style),
            "L317 style changed: source={source_style:#?}, reopened={reopened_style:#?}"
        );
        let _ = std::fs::remove_file(output);
    }

    #[test]
    fn xlsx_format_preserves_horizontal_and_vertical_alignment_together() {
        let path = std::env::temp_dir().join(format!(
            "wps_sheet_viewer_combined_alignment_{}.xlsx",
            std::process::id()
        ));
        let style = CellStyle {
            h_align: HAlign::Center,
            v_align: VAlign::Bottom,
            ..CellStyle::default()
        };
        let format = build_xlsx_format(&style);
        let mut workbook = Workbook::new();
        workbook.add_worksheet()
            .write_with_format(0, 0, "alignment", &format)
            .unwrap();
        workbook.save(&path).unwrap();

        let file = File::open(&path).unwrap();
        let mut archive = ZipArchive::new(file).unwrap();
        let xml = read_zip_string(&mut archive, "xl/styles.xml")
            .expect("generated XLSX must contain styles.xml");
        let parsed = parse_styles_xml(&xml, &default_office_theme());
        assert!(
            parsed.iter().any(|actual| {
                actual.h_align == HAlign::Center && actual.v_align == VAlign::Bottom
            }),
            "generated styles must preserve horizontal center and vertical bottom together: {xml}"
        );
        let _ = std::fs::remove_file(path);
    }

    #[test]
    fn unresolved_external_ref_uses_cached_value_or_blank_default() {
        let mut sheet = SheetData::default();
        sheet.rows = vec![vec![
            CellValue { text: "#REF!".into(), kind: CellKind::Error, ..CellValue::default() },
            CellValue { text: "123.5".into(), kind: CellKind::Number, ..CellValue::default() },
        ]];
        sheet.formulas.insert((0, 0), "=#REF!".into());
        sheet.formulas.insert((0, 1), "=#REF!".into());

        preserve_external_formula_cache_or_blank(&mut sheet, 0, 0);
        preserve_external_formula_cache_or_blank(&mut sheet, 0, 1);

        assert_eq!(sheet.rows[0][0].kind, CellKind::Empty);
        assert!(sheet.rows[0][0].text.is_empty());
        assert_eq!(sheet.rows[0][1].kind, CellKind::Number);
        assert_eq!(sheet.rows[0][1].text, "123.5");
        assert!(sheet.formulas.is_empty());
    }

    #[test]
    fn blank_cells_only_require_verification_for_visible_fill_or_borders() {
        let mut style = CellStyle::default();
        assert!(!blank_cell_has_visible_style(&style));
        style.num_fmt = Some("0.00".into());
        style.font_size = Some(12.0);
        assert!(!blank_cell_has_visible_style(&style));
        style.bg_color = Some([255, 255, 0]);
        assert!(blank_cell_has_visible_style(&style));
        style.bg_color = None;
        style.border_bottom.style = BorderStyle::Thin;
        assert!(blank_cell_has_visible_style(&style));

        let mut actual = style.clone();
        actual.font_size = None;
        actual.h_align = HAlign::Right;
        assert!(blank_cell_visible_style_is_preserved(&style, &actual));
        actual.border_bottom.style = BorderStyle::None;
        assert!(!blank_cell_visible_style_is_preserved(&style, &actual));
    }
}

 | b'&' | b'\'' | b'(' | b')' | b'*' | b'+' | b',' | b';' | b'=')
        {
            uri.push(byte as char);
        } else {
            uri.push_str(&format!("%{byte:02X}"));
        }
    }
    Ok(uri)
}

/// 忽略 BIFF/OOXML 容器级索引和原始部件字节，比较外部链接的语义信息。
fn external_workbook_link_snapshot(
    links: &[ExternalWorkbookLink],
) -> Vec<(Option<String>, Vec<String>, Vec<(String, String)>)> {
    links.iter().map(|link| {
        let target = link.target.as_deref().map(|value| {
            if value.starts_with('\x01') {
                biff_external_target_uri(value).unwrap_or_else(|_| value.to_string())
            } else {
                value.to_string()
            }
        });
        let mut names: Vec<_> = link.defined_names.iter()
            .map(|name| (name.name.clone(), name.formula.clone()))
            .collect();
        names.sort();
        (target, link.sheet_names.clone(), names)
    }).collect()
}

fn parse_biff_supbook(payload: &[u8], supbook_index: u16) -> Option<ExternalWorkbookLink> {
    if payload.len() < 5 { return None; }
    let sheet_count = biff_u16(payload, 0)? as usize;
    let path_chars = biff_u16(payload, 2)?;
    // 0x0401 表示当前工作簿，0x3A01 表示加载项 SUPBOOK，不是外部工作簿文件。
    if path_chars == 0x0401 || path_chars == 0x3A01 { return None; }
    let flags = payload[4];
    let path_byte_count = (path_chars as usize).checked_mul(if flags & 0x01 != 0 { 2 } else { 1 })?;
    let path_end = 5usize.checked_add(path_byte_count)?;
    let target = decode_biff8_chars(payload.get(5..path_end)?, path_chars as usize, flags)?;
    let mut offset = path_end;
    let mut sheet_names = Vec::with_capacity(sheet_count.min(4096));
    for _ in 0..sheet_count.min(4096) {
        let (name, next) = read_biff8_unicode_string(payload, offset)?;
        sheet_names.push(name);
        offset = next;
    }
    Some(ExternalWorkbookLink {
        supbook_index: Some(supbook_index),
        target: Some(target),
        sheet_names,
        defined_names: Vec::new(),
        ooxml_part_path: None,
        ooxml_xml: None,
        ooxml_rels_xml: None,
    })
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
    let mut defined_name_scopes: Vec<(Option<usize>, bool, Option<String>)> = Vec::new();
    let mut raw_defined_names: Vec<(Option<String>, Option<usize>, bool, Vec<u8>)> = Vec::new();
    let mut raw_filter_name_formulas: Vec<Vec<u8>> = Vec::new();
    let mut extern_sheets: Vec<(u16, u16, u16)> = Vec::new();
    let mut supbooks: Vec<Option<ExternalWorkbookLink>> = Vec::new();
    let mut has_external_supbooks = false;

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
                let font_name = if payload.len() >= 16 {
                    decode_biff8_chars(
                        payload.get(16..)?,
                        payload[14] as usize,
                        payload[15],
                    ).filter(|name| !name.trim().is_empty())
                } else {
                    None
                };
                fonts.insert(
                    next_font_index,
                    BiffFontDef {
                        height_twips,
                        bold: bold_weight >= 700,
                        italic: flags & 0x0002 != 0,
                        underline: payload[10] != 0,
                        strikeout: flags & 0x0008 != 0,
                        font_name,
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
            0x01AE => {
                let index = u16::try_from(supbooks.len()).ok()?;
                supbooks.push(parse_biff_supbook(payload, index));
            }
            0x0017 if payload.len() >= 2 => {
                let count = biff_u16(payload, 0)? as usize;
                if payload.len() >= 2 + count * 6 {
                    for index in 0..count {
                        let offset = 2 + index * 6;
                        let supbook = biff_u16(payload, offset)?;
                        let first_sheet = biff_u16(payload, offset + 2)?;
                        let last_sheet = biff_u16(payload, offset + 4)?;
                        has_external_supbooks |= supbook != 0;
                        extern_sheets.push((supbook, first_sheet, last_sheet));
                    }
                }
            }
            0x0018 if payload.len() >= 15 => {
                let flags = biff_u16(payload, 0)?;
                let local_sheet = biff_u16(payload, 8)?;
                let is_builtin = flags & 0x0020 != 0;
                let name_len = payload[3] as usize;
                let formula_len = biff_u16(payload, 4)? as usize;
                let local_sheet_id = (local_sheet > 0 && local_sheet < u16::MAX)
                    .then_some(local_sheet.saturating_sub(1) as usize);
                let hidden = flags & 0x0001 != 0;
                let name_flags = *payload.get(14)?;
                let name_byte_len = if is_builtin {
                    1
                } else if name_flags & 0x01 != 0 {
                    name_len.checked_mul(2)?
                } else {
                    name_len
                };
                let name = if is_builtin {
                    payload.get(15).and_then(|code| biff_builtin_defined_name(*code)).map(str::to_string)
                } else {
                    decode_biff8_chars(payload.get(15..15usize.checked_add(name_byte_len)?)?, name_len, name_flags)
                };
                let formula_start = 15usize.checked_add(name_byte_len)?;
                if let Some(tokens) = payload.get(formula_start..formula_start.checked_add(formula_len)?) {
                    if name.as_deref() == Some("_xlnm._FilterDatabase") {
                        raw_filter_name_formulas.push(tokens.to_vec());
                    }
                    raw_defined_names.push((name, local_sheet_id, hidden, tokens.to_vec()));
                }
                let builtin_name = if is_builtin {
                    payload.get(15).and_then(|code| biff_builtin_defined_name(*code)).map(str::to_string)
                } else {
                    None
                };
                defined_name_scopes.push((local_sheet_id, hidden, builtin_name));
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

    has_external_supbooks |= supbooks.iter().any(|link| link.is_some());

    if !globals_eof || raw_xfs.is_empty() || sheet_offsets.is_empty() {
        return None;
    }

    let mut styles = vec![CellStyle::default()];
    let mut xf_to_style_idx = Vec::with_capacity(raw_xfs.len());
    for xf in &raw_xfs {
        let font_index = biff_u16(xf, 0)?;
        let format_index = biff_u16(xf, 2)?;
        let alignment = xf[6];
        let rotation = xf[7];
        let text_properties = xf[8];
        let border1 = biff_u32(xf, 10)?;
        let border2 = biff_u32(xf, 14)?;
        let fill = biff_u16(xf, 18)?;

        let font = fonts.get(&font_index).cloned().unwrap_or_default();
        let mut style = CellStyle {
            bold: font.bold,
            italic: font.italic,
            underline: font.underline,
            strikeout: font.strikeout,
            font_name: font.font_name.clone(),
            font_size: (font.height_twips > 0).then_some(font.height_twips as f32 / 20.0),
            font_color: biff_palette_color(&palette, font.color_index),
            text_rotation: (rotation != 0).then_some(rotation as u16),
            indent: text_properties & 0x0F,
            shrink_to_fit: text_properties & 0x10 != 0,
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

    let mut defined_names = Vec::new();
    let mut unresolved_defined_name_count = 0usize;
    for (name, local_sheet_id, hidden, tokens) in &raw_defined_names {
        let Some(name) = name.as_ref().filter(|name| !name.trim().is_empty()) else {
            continue;
        };
        let Some((formula, unresolved)) = biff_defined_name_formula(
            tokens,
            *local_sheet_id,
            &extern_sheets,
            &supbooks,
            &sheet_offsets,
        ) else {
            continue;
        };
        if unresolved {
            unresolved_defined_name_count += 1;
        }
        defined_names.push(DefinedName {
            name: canonical_defined_name(name),
            formula: normalize_defined_name_formula(&formula),
            local_sheet_id: *local_sheet_id,
            hidden: *hidden,
        });
    }

    let mut cells_by_sheet = HashMap::new();
    let mut row_heights_by_sheet = HashMap::new();
    let mut col_widths_by_sheet = HashMap::new();
    let mut hidden_cols_by_sheet = HashMap::new();
    let mut hidden_rows_by_sheet = HashMap::new();
    let mut row_styles_by_sheet = HashMap::new();
    let mut unresolvable_formula_cells_by_sheet = HashMap::new();
    let mut cached_formula_values_by_sheet = HashMap::new();
    let mut freeze_panes_by_sheet = HashMap::new();
    let mut auto_filter_ranges_by_sheet = HashMap::new();
    for tokens in &raw_filter_name_formulas {
        if let Some((sheet_name, range)) = biff_builtin_filter_range(tokens, &extern_sheets, &sheet_offsets) {
            auto_filter_ranges_by_sheet.insert(sheet_name, range);
        }
    }
    for (sheet_name, sheet_offset) in sheet_offsets {
        if sheet_offset >= stream.len() {
            continue;
        }
        let mut cells = HashMap::new();
        let mut row_heights = HashMap::new();
        let mut col_widths = HashMap::new();
        let mut hidden_cols = HashSet::new();
        let mut hidden_rows = HashSet::new();
        let mut row_styles = HashMap::new();
        let mut unresolvable_formula_cells = HashSet::new();
        let mut cached_formula_values = HashMap::new();
        let mut freeze_panes = None;
        let mut shared_formula_cells = Vec::new();
        let mut unresolvable_shared_ranges = Vec::new();
        let mut sheet_pos = sheet_offset;
        while sheet_pos.checked_add(4)? <= stream.len() {
            let record_id = biff_u16(stream, sheet_pos)?;
            let record_len = biff_u16(stream, sheet_pos + 2)? as usize;
            let payload_start = sheet_pos + 4;
            let payload_end = payload_start.checked_add(record_len)?;
            let payload = stream.get(payload_start..payload_end)?;

            match record_id {
                0x0006 if payload.len() >= 22 => {
                    let row = biff_u16(payload, 0)? as usize;
                    let col = biff_u16(payload, 2)? as usize;
                    let xf = biff_u16(payload, 4)?;
                    cells.insert((row, col), xf);
                    let token_len = biff_u16(payload, 20)? as usize;
                    if let Some(tokens) = payload.get(22..22 + token_len) {
                        let is_shared = tokens.first() == Some(&0x01);
                        let unresolvable =
                            !is_shared && biff_formula_has_unresolvable_xref(tokens, &extern_sheets);
                        if is_shared {
                            shared_formula_cells.push((row, col));
                        } else if unresolvable {
                            unresolvable_formula_cells.insert((row, col));
                        }
                        // 无法解析（或所属共享公式组无法解析）时，记录文件里的数值缓存结果，
                        // 供后续恢复单元格显示值，避免界面出现 #REF!。
                        // 记录所有公式单元格的缓存结果：公式无法解码时用它还原显示值。
                        if let Some(value) = biff_formula_cached_result(payload) {
                            cached_formula_values.insert((row, col), value);
                        }
                    }
                }
                0x04BC if payload.len() >= 10 => {
                    let token_len = biff_u16(payload, 8)? as usize;
                    if let Some(tokens) = payload.get(10..10 + token_len) {
                        if biff_formula_has_unresolvable_xref(tokens, &extern_sheets) {
                            let first_row = biff_u16(payload, 0)? as usize;
                            let last_row = biff_u16(payload, 2)? as usize;
                            let first_col = payload[4] as usize;
                            let last_col = payload[5] as usize;
                            unresolvable_shared_ranges.push((first_row, last_row, first_col, last_col));
                        }
                    }
                }
                0x0041 if payload.len() >= 10 => {
                    let x_split = biff_u16(payload, 0)? as usize;
                    let y_split = biff_u16(payload, 2)? as usize;
                    let pane_state = payload[9];
                    if pane_state <= 1 && (x_split > 0 || y_split > 0) {
                        freeze_panes = Some((y_split, x_split));
                    }
                }
                0x0208 if payload.len() >= 16 => {
                    let row = biff_u16(payload, 0)? as usize;
                    let first_col = biff_u16(payload, 2)? as usize;
                    let last_col = biff_u16(payload, 4)? as usize;
                    let height_twips = biff_u16(payload, 6)?;
                    let flags = biff_u16(payload, 12)?;
                    let row_xf = biff_u16(payload, 14)?;
                    if first_col <= last_col && last_col <= 16_384 {
                        row_styles.insert(row, (first_col, last_col, row_xf));
                    }
                    if height_twips > 0 {
                        // BIFF 行高使用 twips（1/20 磅）；界面尺寸按像素保存。
                        row_heights.insert(row, height_twips as f32 / 20.0 * (4.0 / 3.0));
                    }
                    if height_twips == 0 || flags & 0x0002 != 0 {
                        hidden_rows.insert(row);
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
                0x0201 | 0x0203 | 0x0204 | 0x0205 | 0x007E | 0x027E | 0x00D6 | 0x00FD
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
        for (row, col) in shared_formula_cells {
            if unresolvable_shared_ranges.iter().any(|(first_row, last_row, first_col, last_col)| {
                row >= *first_row && row <= *last_row && col >= *first_col && col <= *last_col
            }) {
                unresolvable_formula_cells.insert((row, col));
            }
        }
        if let Some((freeze_rows, freeze_cols)) = freeze_panes {
            freeze_panes_by_sheet.insert(sheet_name.clone(), (freeze_rows, freeze_cols));
        }
        cells_by_sheet.insert(sheet_name.clone(), cells);
        unresolvable_formula_cells_by_sheet.insert(sheet_name.clone(), unresolvable_formula_cells);
        cached_formula_values_by_sheet.insert(sheet_name.clone(), cached_formula_values);
        row_heights_by_sheet.insert(sheet_name.clone(), row_heights);
        col_widths_by_sheet.insert(sheet_name.clone(), col_widths);
        hidden_cols_by_sheet.insert(sheet_name.clone(), hidden_cols);
        hidden_rows_by_sheet.insert(sheet_name.clone(), hidden_rows);
        row_styles_by_sheet.insert(sheet_name, row_styles);
    }

    Some(BiffStyleData {
        styles,
        xf_to_style_idx,
        cells_by_sheet,
        row_heights_by_sheet,
        col_widths_by_sheet,
        hidden_cols_by_sheet,
        hidden_rows_by_sheet,
        row_styles_by_sheet,
        unresolvable_formula_cells_by_sheet,
        cached_formula_values_by_sheet,
        has_external_supbooks,
        external_workbook_links: supbooks.into_iter().flatten().collect(),
        extern_sheet_refs: extern_sheets.clone(),
        defined_name_record_count: defined_name_scopes.len(),
        defined_name_scopes,
        unresolved_defined_name_count,
        defined_names,
        freeze_panes_by_sheet,
        auto_filter_ranges_by_sheet,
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

    // Calamine 对部分 WPS OLE2/BIFF 工作簿不返回 NAME 记录；此时从原始 BIFF NAME 中恢复名称、公式与作用域。
    if parsed.defined_name_record_count > 0 {
        workbook.risk_info.defined_names_count = parsed.defined_name_record_count;
    }
    if workbook.risk_info.defined_names.is_empty() && !parsed.defined_names.is_empty() {
        workbook.risk_info.defined_names = parsed.defined_names.clone();
        workbook.risk_info.notes.push(format!(
            "已从 BIFF NAME 记录恢复 {} 个命名定义（共检测到 {} 个）。",
            parsed.defined_names.len(), parsed.defined_name_record_count
        ));
        if parsed.unresolved_defined_name_count > 0 {
            workbook.risk_info.has_external_links = true;
            workbook
                .risk_info
                .mark_unsupported(&format!(
                    "{} 个无法解析的命名定义",
                    parsed.unresolved_defined_name_count
                ));
            workbook.risk_info.notes.push(format!(
                "其中 {} 个名称公式引用外部工作簿或包含当前解析器不支持的 BIFF 公式标记，已按 #REF! 保存；这些名称的原始计算语义无法保证。",
                parsed.unresolved_defined_name_count
            ));
        }
    } else if parsed.defined_name_scopes.len() == workbook.risk_info.defined_names.len() {
        for (defined_name, (local_sheet_id, hidden, builtin_name)) in workbook
            .risk_info
            .defined_names
            .iter_mut()
            .zip(parsed.defined_name_scopes.iter())
        {
            if let Some(name) = builtin_name {
                defined_name.name = name.clone();
            }
            let valid_scope = (*local_sheet_id).filter(|idx| *idx < workbook.sheets.len());
            if local_sheet_id.is_some() && valid_scope.is_none() {
                workbook.risk_info.metadata_scan_incomplete = true;
            }
            defined_name.local_sheet_id = valid_scope;
            defined_name.hidden = *hidden;
            if let Some(sheet_idx) = valid_scope {
                if let Some(sheet) = workbook.sheets.get(sheet_idx) {
                    let prefix = format!("{}!", sheet.name);
                    if let Some(formula) = defined_name.formula.strip_prefix(&prefix) {
                        defined_name.formula = formula.to_string();
                    }
                }
            }
        }
        workbook.risk_info.notes.retain(|note| {
            !note.contains("工作表级作用域将在 BIFF 元数据补齐后写回")
        });
        if !workbook.risk_info.defined_names.is_empty() {
            workbook.risk_info.notes.push(format!(
                "已从 BIFF NAME 记录恢复 {} 个命名定义的工作表作用域与 hidden 标记。",
                workbook.risk_info.defined_names.len()
            ));
        }
    } else if !workbook.risk_info.defined_names.is_empty() {
        workbook.risk_info.metadata_scan_incomplete = true;
        workbook.risk_info.notes.push(
            "BIFF NAME 记录数量与公式解析器返回的命名定义数量不一致，已禁止将不完整名称元数据视为完整保留。".to_string(),
        );
    }

    let mut matched_sheet = false;
    let mut unresolvable_formula_count = 0usize;
    let mut row_style_cell_budget = 2_000_000usize;
    let mut row_style_budget_exceeded = false;
    for sheet in &mut workbook.sheets {
        if let Some(widths) = parsed.col_widths_by_sheet.get(&sheet.name) {
            sheet.col_widths_hint = widths.clone();
        }
        if let Some(heights) = parsed.row_heights_by_sheet.get(&sheet.name) {
            sheet.row_heights_hint = heights.clone();
        }
        if let Some(hidden_cols) = parsed.hidden_cols_by_sheet.get(&sheet.name) {
            sheet.hidden_cols_hint = hidden_cols.clone();
        }
        if let Some(hidden_rows) = parsed.hidden_rows_by_sheet.get(&sheet.name) {
            sheet.hidden_rows_hint = hidden_rows.clone();
        }
        if let Some((freeze_rows, freeze_cols)) = parsed.freeze_panes_by_sheet.get(&sheet.name) {
            sheet.freeze_rows_hint = *freeze_rows;
            sheet.freeze_cols_hint = *freeze_cols;
        }
        if let Some(filter_range) = parsed.auto_filter_ranges_by_sheet.get(&sheet.name) {
            sheet.auto_filter_range = Some(*filter_range);
        }
        let Some(cell_styles) = parsed.cells_by_sheet.get(&sheet.name) else {
            continue;
        };
        matched_sheet = true;
        sheet.styles = parsed.styles.clone();
        let mut recovered_numbers: Vec<(usize, usize, f64)> = Vec::new();
        if let Some(formula_cells) = parsed.unresolvable_formula_cells_by_sheet.get(&sheet.name) {
            // 这些公式引用了外部工作簿或已失效的引用，本工具无法像 Excel 一样求值。
            // 改用 BIFF FORMULA 记录里的数值缓存结果恢复显示值，避免界面出现 #REF!。
            let cached = parsed.cached_formula_values_by_sheet.get(&sheet.name);
            for &(row, col) in formula_cells {
                if row >= 1_048_576 || col >= 16_384 {
                    continue;
                }
                unresolvable_formula_count += 1;
                if sheet.rows.len() <= row {
                    sheet.rows.resize_with(row + 1, Vec::new);
                }
                if sheet.rows[row].len() <= col {
                    sheet.rows[row].resize_with(col + 1, CellValue::default);
                }
                let Some(result) = cached.and_then(|map| map.get(&(row, col))) else {
                    // 无缓存时保留 Calamine 已读出的值；若它只是合成的 #REF!，则回退为空白默认值。
                    preserve_external_formula_cache_or_blank(sheet, row, col);
                    sheet.col_count = sheet.col_count.max(col + 1);
                    continue;
                };
                let cell = &mut sheet.rows[row][col];
                let mut error_formula = None;
                match result {
                    BiffCachedResult::Number(value) => {
                        cell.text = format_plain_number(*value);
                        cell.kind = CellKind::Number;
                        recovered_numbers.push((row, col, *value));
                    }
                    BiffCachedResult::Bool(flag) => {
                        cell.text = if *flag { "TRUE" } else { "FALSE" }.to_string();
                        cell.kind = CellKind::Bool;
                    }
                    BiffCachedResult::Error(text) => {
                        // 原文件里该公式的缓存结果本身就是错误值（如 #REF!），
                        // 用等值错误公式保持语义，避免另存为 .xlsx 后退化成普通文本。
                        cell.text = (*text).to_string();
                        cell.kind = CellKind::Error;
                        error_formula = Some(format!("={text}"));
                    }
                    BiffCachedResult::Empty => {
                        cell.text.clear();
                        cell.kind = CellKind::Empty;
                    }
                }
                cell.date_serial = None;
                match error_formula {
                    Some(formula) => {
                        sheet.formulas.insert((row, col), formula);
                    }
                    None => {
                        // 仅保留缓存结果时，清掉 calamine 生成的近似公式，
                        // 避免内存值与另存为后的文件值不一致。
                        sheet.formulas.remove(&(row, col));
                    }
                }
                sheet.col_count = sheet.col_count.max(col + 1);
            }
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

        // 缓存数值已经套用单元格格式：若格式是日期/时间，按日期类型显示，避免出现序列号。
        for (row, col, value) in recovered_numbers {
            let Some(cell) = sheet.rows.get_mut(row).and_then(|r| r.get_mut(col)) else {
                continue;
            };
            let is_date = sheet
                .styles
                .get(cell.style_idx as usize)
                .and_then(|style| style.num_fmt.as_deref())
                .is_some_and(looks_like_date_num_fmt);
            if is_date {
                cell.kind = CellKind::Date;
                cell.date_serial = Some(value);
            }
        }

        // 公式引用了外部工作簿或已失效引用、无法解码时，用文件里保存的缓存结果还原显示值，
        // 与 WPS/Excel 打开时的效果一致：不再重算，但直接显示原来的结果。
        if let Some(cached) = parsed.cached_formula_values_by_sheet.get(&sheet.name) {
            for (&(row, col), result) in cached {
                if row >= 1_048_576 || col >= 16_384 {
                    continue;
                }
                if sheet.rows.len() <= row {
                    sheet.rows.resize_with(row + 1, Vec::new);
                }
                if sheet.rows[row].len() <= col {
                    sheet.rows[row].resize_with(col + 1, CellValue::default);
                }
                // 只覆盖错误值或空白显示，避免破坏正常数值/文本/日期的既有显示。
                let current = &sheet.rows[row][col];
                let overwritable = matches!(current.kind, CellKind::Error | CellKind::Empty)
                    || current.text.starts_with('#');
                if !overwritable {
                    continue;
                }
                let style_idx = current.style_idx as usize;
                let is_date = sheet
                    .styles
                    .get(style_idx)
                    .and_then(|style| style.num_fmt.as_deref())
                    .is_some_and(looks_like_date_num_fmt);
                let cell = &mut sheet.rows[row][col];
                match result {
                    BiffCachedResult::Number(value) => {
                        cell.text = format_plain_number(*value);
                        cell.kind = CellKind::Number;
                        cell.date_serial = None;
                        if is_date {
                            cell.kind = CellKind::Date;
                            cell.date_serial = Some(*value);
                        }
                    }
                    BiffCachedResult::Error(text) => {
                        cell.text = (*text).to_string();
                        cell.kind = CellKind::Error;
                    }
                    _ => continue,
                }
                sheet.col_count = sheet.col_count.max(col + 1);
            }
        }

        // BIFF ROW 记录还携带整行默认 XF；只给没有显式单元格格式的格子应用，
        // 这样行背景色/字体等默认格式不会覆盖单元格自己的格式。
        if let Some(row_styles) = parsed.row_styles_by_sheet.get(&sheet.name) {
            for (&row, &(first_col, last_col, xf_index)) in row_styles {
                let Some(style_idx) = parsed.xf_to_style_idx.get(xf_index as usize).copied() else {
                    continue;
                };
                if row >= 1_048_576 || first_col >= 16_384 {
                    continue;
                }
                let end_col = last_col.min(16_384);
                if end_col <= first_col {
                    continue;
                }
                let row_style_cells = end_col - first_col;
                if row_style_cells > row_style_cell_budget {
                    row_style_budget_exceeded = true;
                    continue;
                }
                row_style_cell_budget -= row_style_cells;
                if sheet.rows.len() <= row {
                    sheet.rows.resize_with(row + 1, Vec::new);
                }
                if sheet.rows[row].len() < end_col {
                    sheet.rows[row].resize_with(end_col, CellValue::default);
                }
                for col in first_col..end_col {
                    if sheet.rows[row][col].style_idx == 0 {
                        sheet.rows[row][col].style_idx = style_idx;
                    }
                }
                sheet.col_count = sheet.col_count.max(end_col);
            }
        }
    }
    workbook.risk_info.external_sheet_references = parsed.extern_sheet_refs.iter().map(|(supbook_index, first_sheet_index, last_sheet_index)| ExternalSheetReference { supbook_index: *supbook_index, first_sheet_index: *first_sheet_index, last_sheet_index: *last_sheet_index }).collect();
    if !parsed.external_workbook_links.is_empty() {
        workbook.risk_info.external_workbook_links.extend(parsed.external_workbook_links.clone());
    }
    if parsed.has_external_supbooks {
        // SUPBOOK 即外部引用表，已经由 has_external_links 统一提示，避免重复条目。
        workbook.risk_info.has_external_links = true;
    }
    if unresolvable_formula_count > 0 {
        workbook.risk_info.external_ref_formula_count = unresolvable_formula_count;
        workbook.risk_info.notes.push(format!(
            "有 {unresolvable_formula_count} 个 BIFF 公式引用外部工作簿或已失效的引用；已保留单元格的原始显示值，但这些单元格不会自动重算。"
        ));
    }
    if row_style_budget_exceeded {
        workbook.risk_info.metadata_scan_incomplete = true;
        workbook.risk_info.notes.push(
            "BIFF 行默认样式展开超过安全单元格预算，部分空白单元格行格式未展开。".to_string(),
        );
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
            text: calamine_error_text(e),
            kind: CellKind::Error,
            style_idx: 0,
            date_serial: None,
        },
    }
}

/// 将 Calamine 的错误枚举转换为 Excel 规范错误标记，避免 Debug 名称（如 Ref）泄漏到单元格文本。
fn calamine_error_text(error: &calamine::CellErrorType) -> String {
    match error {
        calamine::CellErrorType::Div0 => "#DIV/0!".to_string(),
        calamine::CellErrorType::NA => "#N/A".to_string(),
        calamine::CellErrorType::Name => "#NAME?".to_string(),
        calamine::CellErrorType::Null => "#NULL!".to_string(),
        calamine::CellErrorType::Num => "#NUM!".to_string(),
        calamine::CellErrorType::Ref => "#REF!".to_string(),
        calamine::CellErrorType::Value => "#VALUE!".to_string(),
        calamine::CellErrorType::GettingData => "#GETTING_DATA".to_string(),
        _ => error.to_string(),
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
fn is_unsupported_biff_formula(formula: &str) -> bool {
    let formula = formula.trim().trim_start_matches('=').trim_start();
    formula.starts_with("Unrecognised formula")
        || formula.starts_with("Unsupported ptg:")
}

fn normalize_biff_formula(formula: &str) -> (String, bool) {
    if formula.starts_with("=Unrecognised formula")
        || formula.starts_with("Unrecognised formula")
        || formula.starts_with("=Unsupported ptg:")
        || formula.starts_with("Unsupported ptg:")
    {
        return ("=#REF!".to_string(), true);
    }

    fn consume_a1_ref(bytes: &[u8], start: usize) -> Option<usize> {
        let mut i = start;
        if bytes.get(i) == Some(&b'$') {
            i += 1;
        }
        let col_start = i;
        while i < bytes.len() && bytes[i].is_ascii_alphabetic() && i - col_start < 3 {
            i += 1;
        }
        if !(1..=3).contains(&(i - col_start)) {
            return None;
        }
        if bytes.get(i) == Some(&b'$') {
            i += 1;
        }
        let row_start = i;
        while i < bytes.len() && bytes[i].is_ascii_digit() {
            i += 1;
        }
        (i > row_start).then_some(i)
    }

    let bytes = formula.as_bytes();
    let mut out = Vec::with_capacity(bytes.len());
    let mut i = 0usize;
    let mut in_string = false;
    let mut unresolved = false;
    while i < bytes.len() {
        if bytes[i] == b'"' {
            out.push(bytes[i]);
            if in_string && bytes.get(i + 1) == Some(&b'"') {
                out.push(b'"');
                i += 2;
                continue;
            }
            in_string = !in_string;
            i += 1;
            continue;
        }
        if !in_string && bytes[i..].starts_with(b"[PtgNameX]") {
            out.extend_from_slice(b"#REF!");
            i += b"[PtgNameX]".len();
            unresolved = true;
            continue;
        }
        if !in_string && bytes[i..].starts_with(b"#REF!") {
            out.extend_from_slice(b"#REF!");
            i += 5;
            if let Some(mut end) = consume_a1_ref(bytes, i) {
                // 无效的 3D 区域引用可能是 #REF!A1:B3，两个端点都必须移除。
                if bytes.get(end) == Some(&b':') {
                    if let Some(second_end) = consume_a1_ref(bytes, end + 1) {
                        end = second_end;
                    }
                }
                unresolved = true;
                i = end;
            }
            continue;
        }
        out.push(bytes[i]);
        i += 1;
    }
    (String::from_utf8(out).unwrap_or_else(|_| formula.to_string()), unresolved)
}

/// Calamine 在读取 BIFF 内置名称时会剥离 OOXML 保留前缀；写回 XLSX 前必须恢复。
fn canonical_defined_name(name: &str) -> String {
    match name {
        "Print_Area" => "_xlnm.Print_Area".to_string(),
        "Print_Titles" => "_xlnm.Print_Titles".to_string(),
        "_FilterDatabase" => "_xlnm._FilterDatabase".to_string(),
        _ => name.to_string(),
    }
}

/// BIFF 损坏/失效引用可能被解码成相邻的多个 #REF! 或带工作表前缀的错误 token。
/// Excel 的 definedName 文本必须是合法公式；将这些纯失效引用规范为单个 #REF!。
fn normalize_defined_name_formula(formula: &str) -> String {
    let trimmed = formula.trim();
    let formula = trimmed.strip_prefix('=').unwrap_or(trimmed).trim();
    if formula == "#REF!#REF!" || formula.ends_with("!#REF!") {
        return "#REF!".to_string();
    }
    formula.to_string()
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
    let mut unresolved_biff_formula_count = 0usize;
    let mut unsupported_biff_formula_count = 0usize;
    let defined_names: Vec<DefinedName> = wb
        .defined_names()
        .iter()
        .map(|(name, formula)| {
            let formula = if matches!(source_format, SourceFormat::EtOle2 | SourceFormat::Xls) {
                let (normalized, unresolved) = normalize_biff_formula(formula);
                if unresolved {
                    unresolved_biff_formula_count += 1;
                }
                normalized
            } else {
                formula.clone()
            };
            DefinedName {
                name: canonical_defined_name(name),
                formula: normalize_defined_name_formula(&formula),
                ..DefinedName::default()
            }
        })
        .collect();
    let defined_names_count = defined_names.len();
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
                        if matches!(source_format, SourceFormat::EtOle2 | SourceFormat::Xls)
                            && is_unsupported_biff_formula(&raw_formula)
                        {
                            // Calamine 无法解码该 BIFF 公式时，保留单元格的缓存结果，
                            // 不把未知公式伪造成 #REF! 写回并覆盖原有显示值。
                            unsupported_biff_formula_count += 1;
                            continue;
                        }
                        let (formula, unresolved) = if matches!(
                            source_format,
                            SourceFormat::EtOle2 | SourceFormat::Xls
                        ) {
                            normalize_biff_formula(&raw_formula)
                        } else {
                            (raw_formula, false)
                        };
                        if unresolved {
                            // 外部引用或失效引用无法解码：保留 calamine 给出的等价错误文本（如 =#REF!），
                            // 保证另存为 .xlsx 后仍是错误值而不是普通文本。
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
        risk_info.mark_unsupported("VeryHidden 工作表状态");
        risk_info.notes.push(
            "检测到 VeryHidden 工作表；当前界面仅能保留为普通隐藏状态，无法保证写回后仍为 VeryHidden。".to_string(),
        );
    }
    if defined_names_count > 0 && risk_info.defined_names.len() == defined_names_count {
        risk_info.notes.push(format!(
            "已读取 {defined_names_count} 个命名定义；工作表级作用域将在 BIFF 元数据补齐后写回。"
        ));
    }
    if unresolved_biff_formula_count > 0 || unsupported_biff_formula_count > 0 {
        risk_info.has_external_links = true;
        risk_info.notes.push(format!(
            "有 {} 个公式或名称的引用无法在本工具内解析（多为外部工作簿或已失效引用）；已保留单元格的原始显示值，这些位置不会自动重算。",
            unresolved_biff_formula_count + unsupported_biff_formula_count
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

fn read_zip_bytes(archive: &mut ZipArchive<File>, path: &str) -> Option<Vec<u8>> {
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
    Some(buf)
}
 
fn parse_external_workbook_link(
    archive: &mut ZipArchive<File>,
    part_path: &str,
) -> Option<crate::model::ExternalWorkbookLink> {
    use crate::model::{ExternalWorkbookDefinedName, ExternalWorkbookLink};

    let xml = read_zip_string(archive, part_path)?;
    let (directory, file_name) = part_path.rsplit_once('/')?;
    let rels_path = format!("{directory}/_rels/{file_name}.rels");
    let rels_xml = read_zip_string(archive, &rels_path)?;
    let mut target = None;
    {
        let mut reader = XmlReader::from_str(&rels_xml);
        loop {
            match reader.read_event().ok()? {
                Event::Start(e) | Event::Empty(e) if e.name().as_ref() == "Relationship" => {
                    let mut is_external_path = false;
                    let mut candidate = None;
                    for attr in e.attributes().flatten() {
                        match attr.key.as_ref() {
                            "Type" => {
                                is_external_path = attr.normalized_value(XmlVersion::Implicit1_0)
                                    .ok()?.ends_with("/externalLinkPath");
                            }
                            "Target" => {
                                candidate = Some(attr.normalized_value(XmlVersion::Implicit1_0)
                                    .ok()?.into_owned());
                            }
                            _ => {}
                        }
                    }
                    if is_external_path { target = candidate; }
                }
                Event::Eof => break,
                _ => {}
            }
        }
    }
    if target.is_none() { return None; }

    let mut sheet_names = Vec::new();
    let mut defined_names = Vec::new();
    let mut in_defined_names = false;
    let mut current_defined_name: Option<ExternalWorkbookDefinedName> = None;
    let mut reader = XmlReader::from_str(&xml);
    loop {
        match reader.read_event().ok()? {
            Event::Start(e) => match e.name().as_ref() {
                "definedNames" => in_defined_names = true,
                "definedName" if in_defined_names => {
                    let mut name = String::new();
                    for attr in e.attributes().flatten() {
                        if attr.key.as_ref() == "name" {
                            name = attr.normalized_value(XmlVersion::Implicit1_0).ok()?.into_owned();
                        }
                    }
                    current_defined_name = Some(ExternalWorkbookDefinedName { name, formula: String::new() });
                }
                _ => {}
            },
            Event::Empty(e) => match e.name().as_ref() {
                "sheetName" => {
                    for attr in e.attributes().flatten() {
                        if attr.key.as_ref() == "val" {
                            sheet_names.push(attr.normalized_value(XmlVersion::Implicit1_0).ok()?.into_owned());
                        }
                    }
                }
                "definedName" if in_defined_names => {
                    let mut name = String::new();
                    for attr in e.attributes().flatten() {
                        if attr.key.as_ref() == "name" {
                            name = attr.normalized_value(XmlVersion::Implicit1_0).ok()?.into_owned();
                        }
                    }
                    defined_names.push(ExternalWorkbookDefinedName { name, formula: String::new() });
                }
                _ => {}
            },
            Event::Text(e) => {
                if let Some(current) = current_defined_name.as_mut() {
                    current.formula.push_str(e.as_ref());
                }
            }
            Event::CData(e) => {
                if let Some(current) = current_defined_name.as_mut() {
                    current.formula.push_str(e.as_ref());
                }
            }
            Event::GeneralRef(e) => {
                if let Some(current) = current_defined_name.as_mut() {
                    let reference = format!("&{};", e.as_ref());
                    if let Ok(decoded) = quick_xml::escape::unescape(&reference) {
                        current.formula.push_str(&decoded);
                    } else {
                        current.formula.push_str(&reference);
                    }
                }
            }
            Event::End(e) => match e.name().as_ref() {
                "definedName" => {
                    if let Some(current) = current_defined_name.take() {
                        defined_names.push(current);
                    }
                }
                "definedNames" => in_defined_names = false,
                _ => {}
            },
            Event::Eof => break,
            _ => {}
        }
    }
    Some(ExternalWorkbookLink {
        supbook_index: None,
        target,
        sheet_names,
        defined_names,
        ooxml_part_path: None,
        ooxml_xml: None,
        ooxml_rels_xml: None,
    })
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
    underline: bool,
    strikeout: bool,
    name: Option<String>,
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
                "alignment" if sec == Section::CellXfs => {
                    if let Some(ref mut st) = cur_xf {
                        apply_alignment_attrs(&e, st);
                    }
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
                "u" if in_font => {
                    let mut val = true;
                    for a in e.attributes().flatten() {
                        if a.key.as_ref() == "val" {
                            val = a.value.as_ref() != "none" && a.value.as_ref() != "0" && a.value.as_ref() != "false";
                        }
                    }
                    cur_font.underline = val;
                }
                "strike" if in_font => {
                    let mut val = true;
                    for a in e.attributes().flatten() {
                        if a.key.as_ref() == "val" {
                            val = a.value.as_ref() != "0" && a.value.as_ref() != "false";
                        }
                    }
                    cur_font.strikeout = val;
                }
                "name" if in_font => {
                    for a in e.attributes().flatten() {
                        if a.key.as_ref() == "val" {
                            if let Ok(value) = a.normalized_value(XmlVersion::Implicit1_0) {
                                let name = value.into_owned();
                                if !name.trim().is_empty() {
                                    cur_font.name = Some(name);
                                }
                            }
                        }
                    }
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

    // ECMA-376 / SpreadsheetML 默认垂直对齐为 bottom。rust_xlsxwriter
    // 会省略 vertical="bottom"，因此缺少 vertical 属性不能解释为 Center。
    let mut st = CellStyle {
        v_align: VAlign::Bottom,
        ..CellStyle::default()
    };
    if let Some(f) = fonts.get(font_id) {
        st.bold = f.bold;
        st.italic = f.italic;
        st.underline = f.underline;
        st.strikeout = f.strikeout;
        st.font_name = f.name.clone();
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
            "textRotation" => st.text_rotation = s.parse::<u16>().ok(),
            "indent" => st.indent = s.parse::<u8>().unwrap_or(0),
            "shrinkToFit" => st.shrink_to_fit = s == "1" || s == "true",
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

fn excel_column_width_to_pixels(width: f64) -> f64 {
    // Excel stores widths in character units. rust_xlsxwriter's Calibri 11
    // conversion is 7 px per digit plus 5 px cell padding.
    let pixels = if width < 1.0 { width * 12.0 } else { width * 7.0 + 5.0 };
    pixels.clamp(16.0, 480.0)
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
 
fn resolve_ooxml_relationship_target(rels_path: &str, target: &str) -> Option<String> {
    let target = target.split(['?', '#']).next()?;
    if target.is_empty() || target.starts_with("//") { return None; }
    let base = if target.starts_with('/') {
        String::new()
    } else {
        let rels_dir = rels_path.rsplit_once('/')?.0;
        if let Some(prefix) = rels_dir.strip_suffix("/_rels") {
            prefix.to_string()
        } else if rels_dir == "_rels" {
            String::new()
        } else {
            return None;
        }
    };
    let mut parts: Vec<&str> = base.split('/').filter(|p| !p.is_empty()).collect();
    for part in target.trim_start_matches('/').split('/') {
        match part {
            "" | "." => {}
            ".." => { parts.pop()?; }
            value if value.contains(':') => return None,
            value => parts.push(value),
        }
    }
    Some(parts.join("/"))
}

fn verify_xlsx_package_integrity(path: &Path) -> Result<(), String> {
    let file = File::open(path).map_err(|e| format!("打开 XLSX 包失败: {e}"))?;
    let mut archive = ZipArchive::new(file).map_err(|e| format!("XLSX ZIP 中央目录损坏: {e}"))?;
    let mut names = HashSet::new();
    let mut xml_parts: HashMap<String, String> = HashMap::new();
    for index in 0..archive.len() {
        let mut entry = archive.by_index(index).map_err(|e| format!("读取 XLSX ZIP 条目失败: {e}"))?;
        let name = entry.name().map_err(|e| format!("读取 XLSX ZIP 条目名称失败: {e}"))?.to_string();
        if !names.insert(name.clone()) { return Err(format!("XLSX ZIP 存在重复条目: {name}")); }
        let is_xml = name == "[Content_Types].xml" || name.ends_with(".xml") || name.ends_with(".rels");
        if is_xml {
            if entry.size() > MAX_XML_BYTES { return Err(format!("XLSX XML 部件超过安全读取上限: {name}")); }
            let mut bytes = Vec::with_capacity(entry.size() as usize);
            entry.read_to_end(&mut bytes).map_err(|e| format!("XLSX ZIP CRC/数据校验失败 [{name}]: {e}"))?;
            let xml = String::from_utf8(bytes).map_err(|e| format!("XLSX XML 不是有效 UTF-8 [{name}]: {e}"))?;
            if !is_well_formed_xml(&xml) { return Err(format!("XLSX XML 语法错误: {name}")); }
            xml_parts.insert(name, xml);
        } else {
            std::io::copy(&mut entry, &mut std::io::sink()).map_err(|e| format!("XLSX ZIP CRC/数据校验失败 [{name}]: {e}"))?;
        }
    }
    let content_types = xml_parts.get("[Content_Types].xml").ok_or_else(|| "XLSX 包缺少 [Content_Types].xml".to_string())?;
    let mut overrides = Vec::new();
    let mut reader = XmlReader::from_str(content_types);
    loop {
        match reader.read_event() {
            Ok(Event::Start(e)) | Ok(Event::Empty(e)) if e.name().as_ref() == "Override" => {
                for attr in e.attributes().flatten() {
                    if attr.key.as_ref() == "PartName" {
                        let value = attr.normalized_value(XmlVersion::Implicit1_0).map_err(|e| format!("解析内容类型 PartName 失败: {e}"))?;
                        overrides.push(value.into_owned());
                    }
                }
            }
            Ok(Event::Eof) => break,
            Err(e) => return Err(format!("解析 [Content_Types].xml 失败: {e}")),
            _ => {}
        }
    }
    for part in overrides {
        let part = part.trim_start_matches('/');
        if !names.contains(part) { return Err(format!("内容类型声明指向不存在的部件: {part}")); }
    }
    for (rels_path, xml) in xml_parts.iter().filter(|(name, _)| name.ends_with(".rels")) {
        let mut reader = XmlReader::from_str(xml);
        loop {
            match reader.read_event() {
                Ok(Event::Start(e)) | Ok(Event::Empty(e)) if e.name().as_ref() == "Relationship" => {
                    let mut target = None;
                    let mut external = false;
                    for attr in e.attributes().flatten() {
                        match attr.key.as_ref() {
                            "Target" => target = Some(attr.normalized_value(XmlVersion::Implicit1_0).map_err(|e| format!("解析关系 Target 失败 [{rels_path}]: {e}"))?.into_owned()),
                            "TargetMode" => external = attr.normalized_value(XmlVersion::Implicit1_0).map(|v| v.eq_ignore_ascii_case("External")).unwrap_or(false),
                            _ => {}
                        }
                    }
                    if !external {
                        let target = target.ok_or_else(|| format!("关系缺少 Target 属性: {rels_path}"))?;
                        let resolved = resolve_ooxml_relationship_target(rels_path, &target).ok_or_else(|| format!("关系目标路径无效 [{rels_path}]: {target}"))?;
                        if !names.contains(&resolved) { return Err(format!("关系目标部件不存在 [{rels_path}]: {resolved}")); }
                    }
                }
                Ok(Event::Eof) => break,
                Err(e) => return Err(format!("解析关系文件失败 [{rels_path}]: {e}")),
                _ => {}
            }
        }
    }
    Ok(())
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


fn restore_defined_name_hidden_in_workbook_xml(
    xml: &str,
    defined_names: &[DefinedName],
) -> Result<String, String> {
    let hidden: HashSet<(String, Option<usize>)> = defined_names
        .iter()
        .filter(|name| name.hidden)
        .map(|name| (name.name.clone(), name.local_sheet_id))
        .collect();
    if hidden.is_empty() {
        return Ok(xml.to_string());
    }

    let mut reader = XmlReader::from_str(xml);
    let mut edits: Vec<(usize, usize, String)> = Vec::new();
    loop {
        match reader.read_event() {
            Ok(Event::Start(e)) | Ok(Event::Empty(e)) if e.name().as_ref().ends_with("definedName") => {
                let mut name = String::new();
                let mut local_sheet_id = None;
                let mut hidden_value = None;
                for attr in e.attributes().flatten() {
                    if let Ok(value) = attr.normalized_value(XmlVersion::Implicit1_0) {
                        match attr.key.as_ref() {
                            "name" => name = value.into_owned(),
                            "localSheetId" => local_sheet_id = value.parse::<usize>().ok(),
                            "hidden" => hidden_value = Some(value.into_owned()),
                            _ => {}
                        }
                    }
                }
                if hidden.contains(&(name, local_sheet_id)) {
                    let end = reader.buffer_position() as usize;
                    let start = xml[..end].rfind('<')
                        .ok_or_else(|| "定位 definedName XML 起始标签失败".to_string())?;
                    let tag_end = xml[start..end].rfind('>')
                        .map(|offset| start + offset)
                        .ok_or_else(|| "定位 definedName XML 标签结束符失败".to_string())?;
                    let tag = &xml[start..=tag_end];
                    let replacement = if hidden_value.as_deref() == Some("1")
                        || hidden_value.as_deref().is_some_and(|v| v.eq_ignore_ascii_case("true"))
                    {
                        tag.to_string()
                    } else if hidden_value.is_some() {
                        let attr_pos = tag.find(" hidden=")
                            .map(|offset| offset + 1)
                            .ok_or_else(|| "定位 definedName hidden 属性失败".to_string())?;
                        let value_start = tag[attr_pos..].find('=')
                            .map(|offset| attr_pos + offset + 1)
                            .ok_or_else(|| "解析 definedName hidden 属性失败".to_string())?;
                        let quote_pos = tag[value_start..].find(|ch| ch == '"' || ch == '\'')
                            .map(|offset| value_start + offset)
                            .ok_or_else(|| "解析 definedName hidden 属性引号失败".to_string())?;
                        let quote = tag.as_bytes()[quote_pos] as char;
                        let value_end = tag[quote_pos + 1..].find(quote)
                            .map(|offset| quote_pos + 1 + offset)
                            .ok_or_else(|| "解析 definedName hidden 属性值失败".to_string())?;
                        let mut updated = tag.to_string();
                        updated.replace_range(quote_pos + 1..value_end, "1");
                        updated
                    } else {
                        let insert_at = if tag.ends_with("/>") { tag.len() - 2 } else { tag.len() - 1 };
                        let mut updated = tag.to_string();
                        updated.insert_str(insert_at, " hidden=\"1\"");
                        updated
                    };
                    if replacement != tag {
                        edits.push((start, tag_end + 1, replacement));
                    }
                }
            }
            Ok(Event::Eof) => break,
            Err(error) => return Err(format!("解析 workbook.xml 失败: {error}")),
            _ => {}
        }
    }

    let mut output = xml.to_string();
    for (start, end, replacement) in edits.into_iter().rev() {
        output.replace_range(start..end, &replacement);
    }
    Ok(output)
}


/// 将 BIFF/OOXML 的 Excel 保留名称直接恢复到 workbook.xml。
/// rust_xlsxwriter 会拒绝通过 define_name() 写入 _xlnm.*，但这些名称是
/// SpreadsheetML 的合法内置名称，必须作为 OOXML 节点写入，而不能改名或丢弃。
fn restore_builtin_defined_names_xml(path: &Path, defined_names: &[DefinedName]) -> Result<(), String> {
    let builtins: Vec<_> = defined_names.iter()
        .filter(|name| canonical_defined_name(&name.name).starts_with("_xlnm."))
        .collect();
    if builtins.is_empty() {
        return Ok(());
    }

    let source = File::open(path).map_err(|e| format!("重新打开临时 XLSX 失败: {e}"))?;
    let mut archive = ZipArchive::new(source).map_err(|e| format!("读取临时 XLSX ZIP 失败: {e}"))?;
    let rewrite_path = path.with_extension("builtin-names.tmp.xlsx");
    let guard = TempFileGuard(rewrite_path.clone());
    let target = File::create(&rewrite_path).map_err(|e| format!("创建内置命名区域临时文件失败: {e}"))?;
    let mut writer = ZipWriter::new(target);
    let mut found_workbook = false;

    for index in 0..archive.len() {
        let mut entry = archive.by_index(index).map_err(|e| format!("读取 XLSX ZIP 条目失败: {e}"))?;
        let name = entry.name().map_err(|e| format!("读取 XLSX ZIP 条目名称失败: {e}"))?.to_string();
        let is_dir = entry.is_dir();
        let mut data = Vec::new();
        entry.read_to_end(&mut data).map_err(|e| format!("读取 XLSX 部件 [{name}] 失败: {e}"))?;

        if !is_dir && name == "xl/workbook.xml" {
            let mut xml = String::from_utf8(data).map_err(|e| format!("workbook.xml 不是 UTF-8: {e}"))?;
            let mut current_archive = ZipArchive::new(File::open(path)
                .map_err(|e| format!("重新解析内置命名区域失败: {e}"))?)
                .map_err(|e| format!("重新解析内置命名区域 ZIP 失败: {e}"))?;
            let current = parse_workbook_xml_meta(&mut current_archive).defined_names;
            let mut nodes = String::new();

            for expected in &builtins {
                if let Some(actual) = current.iter().find(|actual| {
                    canonical_defined_name(&actual.name) == canonical_defined_name(&expected.name)
                        && actual.local_sheet_id == expected.local_sheet_id
                }) {
                    let expected_formula = normalize_defined_name_formula(&expected.formula);
                    let actual_formula = normalize_defined_name_formula(&actual.formula);
                    // 自动筛选名称由 rust_xlsxwriter 根据工作表 autoFilter
                    // 自动生成；其公式引号格式可能与 BIFF 原始公式不同。
                    // 名称、作用域与 hidden 仍由后续完整性校验严格核对。
                    if canonical_defined_name(&expected.name) != "_xlnm._FilterDatabase"
                        && expected_formula != actual_formula
                    {
                        return Err(format!(
                            "恢复内置命名区域 [{}] 失败：自动生成的公式与源文件不一致",
                            expected.name
                        ));
                    }
                    continue;
                }

                let canonical_name = canonical_defined_name(&expected.name);
                let name = quick_xml::escape::escape(&canonical_name);
                let normalized_formula = normalize_defined_name_formula(&expected.formula);
                let formula = quick_xml::escape::escape(&normalized_formula);
                let mut attrs = format!("name=\"{name}\"");
                if let Some(sheet_id) = expected.local_sheet_id {
                    attrs.push_str(&format!(" localSheetId=\"{sheet_id}\""));
                }
                if expected.hidden {
                    attrs.push_str(" hidden=\"1\"");
                }
                nodes.push_str(&format!("<definedName {attrs}>{formula}</definedName>"));
            }

            if !nodes.is_empty() {
                if let Some(position) = xml.find("</definedNames>") {
                    xml.insert_str(position, &nodes);
                } else if let Some(position) = xml.find("</workbook>") {
                    xml.insert_str(position, &format!("<definedNames>{nodes}</definedNames>"));
                } else {
                    return Err("workbook.xml 缺少 workbook 结束标签，无法恢复内置命名区域".to_string());
                }
            }
            data = xml.into_bytes();
            found_workbook = true;
        }

        if is_dir {
            writer.add_directory(name, SimpleFileOptions::default())
                .map_err(|e| format!("复制 XLSX 目录失败: {e}"))?;
        } else {
            writer.start_file(name, SimpleFileOptions::default())
                .map_err(|e| format!("复制 XLSX 部件失败: {e}"))?;
            writer.write_all(&data).map_err(|e| format!("写入 XLSX 部件失败: {e}"))?;
        }
    }
    if !found_workbook {
        return Err("导出 XLSX 缺少 xl/workbook.xml，无法恢复内置命名区域".to_string());
    }
    writer.finish().map_err(|e| format!("完成内置命名区域 ZIP 重写失败: {e}"))?;
    replace_file_safely(&rewrite_path, path, false)?;
    drop(guard);
    Ok(())
}

/// 将模型中的命名定义 hidden 属性注回 workbook.xml，避免写入器丢失该 OOXML 属性。
fn restore_defined_name_hidden_xml(path: &Path, defined_names: &[DefinedName]) -> Result<(), String> {
    if !defined_names.iter().any(|name| name.hidden) {
        return Ok(());
    }
    let source = File::open(path).map_err(|e| format!("重新打开临时 XLSX 失败: {e}"))?;
    let mut archive = ZipArchive::new(source).map_err(|e| format!("读取临时 XLSX ZIP 失败: {e}"))?;
    let rewrite_path = path.with_extension("definednames.tmp.xlsx");
    let guard = TempFileGuard(rewrite_path.clone());
    let target = File::create(&rewrite_path).map_err(|e| format!("创建命名定义临时文件失败: {e}"))?;
    let mut writer = ZipWriter::new(target);
    let mut found_workbook = false;

    for index in 0..archive.len() {
        let mut entry = archive.by_index(index).map_err(|e| format!("读取 XLSX ZIP 条目失败: {e}"))?;
        let name = entry.name().map_err(|e| format!("读取 XLSX ZIP 条目名称失败: {e}"))?.to_string();
        let is_dir = entry.is_dir();
        let mut data = Vec::new();
        entry.read_to_end(&mut data).map_err(|e| format!("读取 XLSX 部件 [{name}] 失败: {e}"))?;
        if !is_dir && name == "xl/workbook.xml" {
            let xml = String::from_utf8(data).map_err(|e| format!("workbook.xml 不是 UTF-8: {e}"))?;
            data = restore_defined_name_hidden_in_workbook_xml(&xml, defined_names)?.into_bytes();
            found_workbook = true;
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
    if !found_workbook {
        return Err("导出 XLSX 缺少 xl/workbook.xml，无法恢复命名定义 hidden 属性".to_string());
    }
    writer.finish().map_err(|e| format!("完成 XLSX ZIP 重写失败: {e}"))?;
    replace_file_safely(&rewrite_path, path, false)?;
    drop(guard);
    Ok(())
}

/// 把 xl/ 下未建模的部件路径转换成用户能看懂的功能名。
fn unsupported_part_label(part: &str) -> String {
    let label = if part.starts_with("xl/charts/") {
        "图表"
    } else if part.starts_with("xl/drawings/") {
        "图形/图片对象"
    } else if part.starts_with("xl/media/") {
        "图片文件"
    } else if part.starts_with("xl/pivotTables/") || part.starts_with("xl/pivotCache/") {
        "数据透视表"
    } else if part.starts_with("xl/tables/") {
        "表格（ListObject）"
    } else if part.starts_with("xl/comments") || part.starts_with("xl/threadedComments") {
        "批注"
    } else if part.starts_with("xl/externalLinks/") {
        "外部工作簿链接"
    } else if part.contains("vbaProject") {
        "VBA 宏工程"
    } else if part.starts_with("xl/embeddings/")
        || part.starts_with("xl/ctrlProps/")
        || part.starts_with("xl/activeX/")
    {
        "嵌入对象/控件"
    } else if part.starts_with("xl/customXml/") || part.starts_with("xl/metadata") {
        "自定义 XML/元数据"
    } else if part.starts_with("xl/printerSettings/") {
        "打印机设置"
    } else if part.starts_with("xl/persons/") {
        "批注作者信息"
    } else {
        return format!("扩展部件（{part}）");
    };
    label.to_string()
}

/// Calamine 可能把 OOXML 中以数值类型存储、但带有自定义显示格式的单元格返回为文本。
/// OOXML 的 c/@t 缺省或为 "n" 时，单元格底层值就是数值；应以原始 <v> 为准恢复类型，
/// 不应依赖解析后的样式表判断（样式映射可能因第三方格式或自定义格式而不完整）。
fn restore_zero_padded_numeric_cells(sheet: &mut SheetData, xml: &str) {
    let mut reader = XmlReader::from_str(xml);
    let mut current: Option<(usize, usize, bool)> = None;
    let mut in_value = false;
    let mut raw_value = String::new();

    loop {
        match reader.read_event() {
            Ok(Event::Start(element)) if element.name().as_ref() == "c" => {
                let mut coordinate = None;
                let mut numeric_storage = true;
                for attribute in element.attributes().flatten() {
                    let Ok(value) = std::str::from_utf8(attribute.value.as_bytes()) else {
                        continue;
                    };
                    match attribute.key.as_ref() {
                        "r" => coordinate = parse_excel_coord(value),
                        "t" => numeric_storage = value.is_empty() || value == "n",
                        _ => {}
                    }
                }
                current = coordinate.map(|(row, col)| (row, col, numeric_storage));
                raw_value.clear();
                in_value = false;
            }
            Ok(Event::Start(element)) if element.name().as_ref() == "v" => {
                in_value = current.is_some();
            }
            Ok(Event::Text(element)) if in_value => {
                raw_value.push_str(element.as_ref());
            }
            Ok(Event::End(element)) if element.name().as_ref() == "v" => {
                in_value = false;
            }
            Ok(Event::End(element)) if element.name().as_ref() == "c" => {
                if let Some((row, col, numeric_storage)) = current.take() {
                    if numeric_storage && !sheet.formulas.contains_key(&(row, col)) {
                        if let Ok(value) = raw_value.parse::<f64>() {
                            if value.is_finite() {
                                if let Some(cell) = sheet.rows.get_mut(row).and_then(|cells| cells.get_mut(col)) {
                                    if cell.kind == CellKind::Text {
                                        cell.text = format_plain_number(value);
                                        cell.kind = CellKind::Number;
                                    }
                                }
                            }
                        }
                    }
                }
                raw_value.clear();
                in_value = false;
            }
            Ok(Event::Eof) => break,
            Err(_) => break,
            _ => {}
        }
    }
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
                    // 计算链只是缓存，Excel/WPS 会按需重建，丢失无害。
                    | "xl/calcChain.xml"
            ) || (name.starts_with("xl/worksheets/sheet")
                && name.ends_with(".xml")
                && !name.contains("/_rels/"))
                // 工作表关系文件只描述超链接/表格等引用，对应功能已单独提示。
                || (name.starts_with("xl/worksheets/_rels/") && name.ends_with(".rels"));
            if name.starts_with("xl/") && !supported_core_part {
                if name.starts_with("xl/printerSettings/") {
                    workbook.risk_info.mark_layout_loss("页面设置与打印布局");
                } else {
                    let label = unsupported_part_label(name.as_str());
                    workbook.risk_info.mark_unsupported(&label);
                }
            }
    }


    let external_link_parts: Vec<String> = archive.file_names()
        .filter_map(|name| name.ok().map(|value| value.to_string()))
        .filter(|name| {
            let lower = name.to_ascii_lowercase();
            lower.starts_with("xl/externallinks/externallink")
                && lower.ends_with(".xml")
                && !lower.ends_with(".rels")
        })
        .collect();
    for part in external_link_parts {
        match parse_external_workbook_link(&mut archive, &part) {
            Some(mut link) => {
                let (directory, file_name) = match part.rsplit_once('/') {
                    Some(value) => value,
                    None => {
                        workbook.risk_info.metadata_scan_incomplete = true;
                        continue;
                    }
                };
                let rels_path = format!("{directory}/_rels/{file_name}.rels");
                match (read_zip_bytes(&mut archive, &part), read_zip_bytes(&mut archive, &rels_path)) {
                    (Some(xml), Some(rels_xml)) => {
                        link.ooxml_part_path = Some(part.clone());
                        link.ooxml_xml = Some(xml);
                        link.ooxml_rels_xml = Some(rels_xml);
                        workbook.risk_info.external_workbook_links.push(link);
                    }
                    _ => {
                        workbook.risk_info.metadata_scan_incomplete = true;
                        workbook.risk_info.notes.push(format!("无法读取外部工作簿链接原始部件: {part}"));
                    }
                }
            }
            None => {
                workbook.risk_info.metadata_scan_incomplete = true;
                workbook.risk_info.notes.push(format!("无法完整解析外部工作簿链接元数据: {part}"));
            }
        }
    }

    // OOXML 外部链接文件丢失时，部分读取器会把缓存公式值报告为 #REF!。
    // 仅对确实包含 externalLink 部件的工作簿，将独立的 #REF! 占位公式回退到缓存/空白值；
    // 复杂公式中的真实 #REF! 错误仍按原样保留。
    if workbook.risk_info.has_external_links {
        for sheet in &mut workbook.sheets {
            let unresolved: Vec<(usize, usize)> = sheet.formulas.iter()
                .filter(|(_, formula)| formula.trim().eq_ignore_ascii_case("=#REF!"))
                .map(|(&(row, col), _)| (row, col))
                .collect();
            for (row, col) in unresolved {
                preserve_external_formula_cache_or_blank(sheet, row, col);
            }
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
        workbook
            .risk_info
            .mark_unsupported("VeryHidden 工作表状态");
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
        restore_zero_padded_numeric_cells(sheet, &sheet_xml);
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
                            workbook
                                .risk_info
                                .mark_unsupported("非冻结的拆分窗格");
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
                            workbook
                                .risk_info
                                .mark_unsupported("筛选/排序状态");
                        }
                    }
                    "hyperlink" => workbook.risk_info.mark_unsupported("超链接"),
                    "sheetProtection" => workbook.risk_info.mark_unsupported("工作表保护"),
                    "tableParts" => workbook.risk_info.mark_unsupported("表格（ListObject）"),
                    "pageSetup" | "pageMargins" | "printOptions" | "headerFooter" => {
                        workbook.risk_info.mark_layout_loss("页面设置与打印布局")
                    }
                    "drawing" | "legacyDrawing" => {
                        workbook.risk_info.mark_unsupported("图形/图片对象")
                    }
                    "oleObjects" | "controls" => workbook.risk_info.mark_unsupported("OLE 对象/控件"),
                    "extLst" => workbook.risk_info.mark_unsupported("扩展功能列表（extLst）"),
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
                                    let px = excel_column_width_to_pixels(f64::from(w)) as f32;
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
                                // Explicit styled blank cells may carry font, alignment, or
                                // number-format semantics even without a fill or border. Restore
                                // every bounded OOXML cell record so trailing formatted rows survive
                                // Calamine's used-range truncation.
                                if r < sheet.rows.len() && c < sheet.rows[r].len() {
                                    sheet.rows[r][c].style_idx = style_id;
                                } else if r < 20_000 && c < 500 {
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

fn xlsxwriter_rotation(rotation: u16) -> Option<i16> {
    match rotation {
        0 => None,
        1..=90 => Some(rotation as i16),
        91..=180 => Some(90 - rotation as i16),
        255 => Some(270),
        _ => None,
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
    if st.underline {
        fmt = fmt.set_underline(FormatUnderline::Single);
    }
    if st.strikeout {
        fmt = fmt.set_font_strikethrough();
    }
    if let Some(name) = &st.font_name {
        fmt = fmt.set_font_name(name);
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
    if let Some(rotation) = st.text_rotation.and_then(xlsxwriter_rotation) {
        fmt = fmt.set_rotation(rotation);
    }
    if st.indent > 0 {
        fmt = fmt.set_indent(st.indent);
    }
    if st.shrink_to_fit {
        fmt = fmt.set_shrink();
    }
    if let Some(nf) = &st.num_fmt {
        fmt = fmt.set_num_format(nf);
    }
    // rust_xlsxwriter 0.102 的 set_align() 会根据 FormatAlign 变体分别更新
    // Alignment.horizontal 或 Alignment.vertical；两次调用可以组合水平和垂直对齐。
    match st.v_align {
        VAlign::Top => fmt = fmt.set_align(FormatAlign::Top),
        VAlign::Center => fmt = fmt.set_align(FormatAlign::VerticalCenter),
        VAlign::Bottom => fmt = fmt.set_align(FormatAlign::Bottom),
    }
    match st.h_align {
        HAlign::Left => fmt = fmt.set_align(FormatAlign::Left),
        HAlign::Center => fmt = fmt.set_align(FormatAlign::Center),
        HAlign::Right => fmt = fmt.set_align(FormatAlign::Right),
        HAlign::General => {}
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

fn saved_cell_matches(
    expected: &CellValue,
    actual: Option<&Data>,
    expected_error: Option<&str>,
) -> bool {
    let Some(actual) = actual else {
        return expected_error.is_none()
            && expected.text.is_empty()
            && expected.kind == CellKind::Empty;
    };

    if let Some(expected_error) = expected_error {
        return matches!(actual, Data::Error(error) if {
            calamine_error_text(error) == expected_error
        });
    }

    match expected.kind {
        CellKind::Empty => matches!(actual, Data::Empty) || matches!(actual, Data::String(value) if value.is_empty()),
        CellKind::Text => matches!(actual, Data::String(value) if value == &expected.text),
        CellKind::Error => match actual {
            Data::Error(error) => {
                calamine_error_text(error) == expected.text
            }
            Data::String(value) => value == &expected.text,
            _ => false,
        },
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

fn preserve_external_formula_cache_or_blank(sheet: &mut SheetData, row: usize, col: usize) {
    if let Some(cell) = sheet.rows.get_mut(row).and_then(|cells| cells.get_mut(col)) {
        // Keep any cached value supplied by the workbook reader. If the only available
        // value is the synthetic #REF! produced for a missing external workbook, show
        // an empty/default cell instead of inventing an error value.
        if cell.kind == CellKind::Error && cell.text.eq_ignore_ascii_case("#REF!") {
            cell.text.clear();
            cell.kind = CellKind::Empty;
            cell.date_serial = None;
        }
    }
    // Do not let a later recalculation replace the preserved cache with #REF!.
    sheet.formulas.remove(&(row, col));
}

fn blank_cell_has_visible_style(style: &CellStyle) -> bool {
    style.bg_color.is_some()
        || style.border_left.style != BorderStyle::None
        || style.border_right.style != BorderStyle::None
        || style.border_top.style != BorderStyle::None
        || style.border_bottom.style != BorderStyle::None
}

fn blank_cell_visible_style_is_preserved(expected: &CellStyle, actual: &CellStyle) -> bool {
    expected.bg_color == actual.bg_color
        && expected.border_top.style == actual.border_top.style
        && expected.border_bottom.style == actual.border_bottom.style
        && expected.border_left.style == actual.border_left.style
        && expected.border_right.style == actual.border_right.style
        && expected.border_top.color.is_none_or(|value| actual.border_top.color == Some(value))
        && expected.border_bottom.color.is_none_or(|value| actual.border_bottom.color == Some(value))
        && expected.border_left.color.is_none_or(|value| actual.border_left.color == Some(value))
        && expected.border_right.color.is_none_or(|value| actual.border_right.color == Some(value))
}

fn style_is_preserved(expected: &CellStyle, actual: &CellStyle) -> bool {
    // Excel/XlsxWriter 的格式语义：缩进会覆盖不兼容的水平对齐；同时设置 wrapText 与
    // shrinkToFit 时，写入器优先保留自动换行。此两种冲突组合按实际生效属性校验。
    expected.bold == actual.bold
        && expected.italic == actual.italic
        && expected.underline == actual.underline
        && expected.strikeout == actual.strikeout
        && expected.font_name.as_ref().is_none_or(|value| actual.font_name.as_ref() == Some(value))
        && expected.font_size.is_none_or(|value| actual.font_size.is_some_and(|got| (value - got).abs() < 0.02))
        && expected.font_color.is_none_or(|value| actual.font_color == Some(value))
        && expected.text_rotation.is_none_or(|value| actual.text_rotation == Some(value))
        && (expected.indent == 0 || expected.indent == actual.indent)
        && (!expected.shrink_to_fit || actual.shrink_to_fit || expected.wrap_text)
        && expected.bg_color.is_none_or(|value| actual.bg_color == Some(value))
        && expected.border_top.style == actual.border_top.style
        && expected.border_bottom.style == actual.border_bottom.style
        && expected.border_left.style == actual.border_left.style
        && expected.border_right.style == actual.border_right.style
        && expected.border_top.color.is_none_or(|value| actual.border_top.color == Some(value))
        && expected.border_bottom.color.is_none_or(|value| actual.border_bottom.color == Some(value))
        && expected.border_left.color.is_none_or(|value| actual.border_left.color == Some(value))
        && expected.border_right.color.is_none_or(|value| actual.border_right.color == Some(value))
        && (expected.h_align == HAlign::General || expected.indent > 0 || expected.h_align == actual.h_align)
        && (expected.v_align == VAlign::Center || expected.v_align == actual.v_align)
        && (!expected.wrap_text || actual.wrap_text)
        && expected.num_fmt.as_ref().is_none_or(|value| actual.num_fmt.as_ref() == Some(value))
}

fn extract_xf_xml_fragment(styles_xml: &str, style_idx: usize) -> Option<String> {
    let section_start = styles_xml.find("<cellXfs")?;
    let section_end = styles_xml[section_start..].find("</cellXfs>")? + section_start;
    let section = &styles_xml[section_start..section_end];
    let starts: Vec<usize> = section
        .match_indices("<xf")
        .filter_map(|(index, marker)| {
            let next = section[index + marker.len()..].chars().next()?;
            (next.is_ascii_whitespace() || next == '>').then_some(index)
        })
        .collect();
    let start = *starts.get(style_idx)?;
    let fragment = &section[start..];
    if let Some(end) = fragment.find("</xf>") {
        Some(fragment[..end + "</xf>".len()].to_string())
    } else {
        let end = fragment.find("/>")? + 2;
        Some(fragment[..end].to_string())
    }
}

fn style_difference_summary(expected: &CellStyle, actual: &CellStyle) -> String {
    let mut differences = Vec::new();
    macro_rules! compare {
        ($name:literal, $different:expr) => {
            if $different { differences.push($name.to_string()); }
        };
    }
    // 与 style_is_preserved 使用相同的“源值存在时才强制校验”规则，
    // 避免把写入器补齐的默认属性误报为真正差异。
    compare!("bold", expected.bold != actual.bold);
    compare!("italic", expected.italic != actual.italic);
    compare!("underline", expected.underline != actual.underline);
    compare!("strikeout", expected.strikeout != actual.strikeout);
    compare!("font_name", expected.font_name.as_ref()
        .is_some_and(|value| actual.font_name.as_ref() != Some(value)));
    compare!("font_size", expected.font_size
        .is_some_and(|value| actual.font_size.is_none_or(|got| (value - got).abs() >= 0.02)));
    compare!("font_color", expected.font_color
        .is_some_and(|value| actual.font_color != Some(value)));
    compare!("text_rotation", expected.text_rotation
        .is_some_and(|value| actual.text_rotation != Some(value)));
    compare!("indent", expected.indent != 0 && expected.indent != actual.indent);
    compare!("shrink_to_fit", expected.shrink_to_fit
        && !actual.shrink_to_fit && !expected.wrap_text);
    compare!("fill", expected.bg_color
        .is_some_and(|value| actual.bg_color != Some(value)));
    compare!("border_top_style", expected.border_top.style != actual.border_top.style);
    compare!("border_bottom_style", expected.border_bottom.style != actual.border_bottom.style);
    compare!("border_left_style", expected.border_left.style != actual.border_left.style);
    compare!("border_right_style", expected.border_right.style != actual.border_right.style);
    compare!("border_top_color", expected.border_top.color
        .is_some_and(|value| actual.border_top.color != Some(value)));
    compare!("border_bottom_color", expected.border_bottom.color
        .is_some_and(|value| actual.border_bottom.color != Some(value)));
    compare!("border_left_color", expected.border_left.color
        .is_some_and(|value| actual.border_left.color != Some(value)));
    compare!("border_right_color", expected.border_right.color
        .is_some_and(|value| actual.border_right.color != Some(value)));
    compare!("horizontal_alignment", expected.h_align != HAlign::General
        && expected.indent == 0 && expected.h_align != actual.h_align);
    if expected.v_align != VAlign::Center && expected.v_align != actual.v_align {
        differences.push(format!(
            "vertical_alignment(source={:?}, exported={:?})",
            expected.v_align, actual.v_align
        ));
    }
    compare!("wrap_text", expected.wrap_text && !actual.wrap_text);
    compare!("number_format", expected.num_fmt.as_ref()
        .is_some_and(|value| actual.num_fmt.as_ref() != Some(value)));
    if differences.is_empty() {
        "校验规则未通过，但字段级快照未发现直接差异".to_string()
    } else {
        format!(
            "{}（源 numFmt={:?}，导出 numFmt={:?}）",
            differences.join("、"),
            expected.num_fmt,
            actual.num_fmt
        )
    }
}

/// 对每个源文件中显式使用的单元格样式做语义往返校验。
/// Calamine 不暴露样式，因此直接读取导出 XLSX 的 worksheet XML 与 styles.xml。
fn verify_saved_styles(
    tmp_path: &Path,
    expected: &WorkbookData,
    written_names: &[String],
) -> Result<(), String> {
    let file = File::open(tmp_path).map_err(|e| format!("样式校验失败：重新打开 XLSX 失败: {e}"))?;
    let mut archive = ZipArchive::new(file).map_err(|e| format!("样式校验失败：读取 XLSX ZIP 失败: {e}"))?;
    let theme = read_zip_string(&mut archive, "xl/theme/theme1.xml")
        .filter(|xml| is_well_formed_xml(xml))
        .map(|xml| parse_theme_colors(&xml))
        .unwrap_or_else(default_office_theme);
    let styles_xml = read_zip_string(&mut archive, "xl/styles.xml")
        .ok_or_else(|| "样式校验失败：导出文件缺少 xl/styles.xml".to_string())?;
    if !is_well_formed_xml(&styles_xml) {
        return Err("样式校验失败：导出 styles.xml 不是合法 XML".to_string());
    }
    let actual_styles = parse_styles_xml(&styles_xml, &theme);
    let meta = parse_workbook_xml_meta(&mut archive);

    for (sheet_index, sheet) in expected.sheets.iter().enumerate() {
        let sheet_name = written_names.get(sheet_index)
            .ok_or_else(|| "样式校验失败：工作表名称映射缺失".to_string())?;
        let sheet_path = meta.sheet_paths.get(sheet_name)
            .ok_or_else(|| format!("样式校验失败：找不到工作表 [{sheet_name}] 的 XML 路径"))?;
        let xml = read_zip_string(&mut archive, sheet_path)
            .ok_or_else(|| format!("样式校验失败：无法读取工作表 [{sheet_name}] XML"))?;
        let mut actual_cell_styles = HashMap::new();
        let mut reader = XmlReader::from_str(&xml);
        loop {
            match reader.read_event() {
                Ok(Event::Start(element)) | Ok(Event::Empty(element)) if element.name().as_ref() == "c" => {
                    let mut coordinate = None;
                    let mut style_id = 0usize;
                    for attribute in element.attributes().flatten() {
                        let Ok(value) = std::str::from_utf8(attribute.value.as_bytes()) else { continue; };
                        match attribute.key.as_ref() {
                            "r" => coordinate = parse_excel_coord(value),
                            "s" => style_id = value.parse::<usize>().unwrap_or(usize::MAX),
                            _ => {}
                        }
                    }
                    if let Some(coordinate) = coordinate {
                        actual_cell_styles.insert(coordinate, style_id);
                    }
                }
                Ok(Event::Eof) => break,
                Err(error) => return Err(format!("样式校验失败：解析工作表 [{sheet_name}] XML 失败: {error}")),
                _ => {}
            }
        }

        for (row_index, row) in sheet.rows.iter().enumerate() {
            for (col_index, cell) in row.iter().enumerate() {
                if cell.style_idx == 0 { continue; }
                let expected_style = sheet.styles.get(cell.style_idx as usize)
                    .ok_or_else(|| format!("样式校验失败：源工作表 [{}] 单元格 {}{} 引用了不存在的样式索引 {}",
                        sheet.name, col_to_excel_name(col_index), row_index + 1, cell.style_idx))?;
                // Empty cells often carry irrelevant font/alignment/number-format metadata.
                // Verify only their visible fill/border properties; content cells still get
                // the complete style comparison below.
                let is_blank = cell.kind == CellKind::Empty
                    && cell.text.is_empty()
                    && !sheet.formulas.contains_key(&(row_index, col_index));
                if is_blank && !blank_cell_has_visible_style(expected_style) {
                    continue;
                }
                let actual_id = actual_cell_styles.get(&(row_index, col_index))
                    .ok_or_else(|| format!("样式校验失败：工作表 [{sheet_name}] 单元格 {}{} 的样式记录丢失",
                        col_to_excel_name(col_index), row_index + 1))?;
                let actual_style = actual_styles.get(*actual_id)
                    .ok_or_else(|| format!("样式校验失败：工作表 [{sheet_name}] 单元格 {}{} 引用了不存在的 XLSX 样式 {}",
                        col_to_excel_name(col_index), row_index + 1, actual_id))?;
                let preserved = if is_blank {
                    blank_cell_visible_style_is_preserved(expected_style, actual_style)
                } else {
                    style_is_preserved(expected_style, actual_style)
                };
                if !preserved {
                    let coordinate = format!("{}{}", col_to_excel_name(col_index), row_index + 1);
                    let details = style_difference_summary(expected_style, actual_style);
                    let exported_xf = extract_xf_xml_fragment(&styles_xml, *actual_id)
                        .unwrap_or_else(|| "<xf XML unavailable>".to_string());
                    return Err(format!(
                        "样式校验失败：工作表 [{sheet_name}] 单元格 {coordinate} 的格式发生变化；源样式索引 {}，导出样式索引 {}；差异属性：{details}；导出 xf XML：{exported_xf}。已阻止导出不完整文件",
                        cell.style_idx, actual_id
                    ));
                }
            }
        }
    }
    Ok(())
}

/// 验证工作表可见性、冻结窗格、筛选范围及隐藏行列等关键 ET 元数据。
fn verify_saved_sheet_metadata(
    tmp_path: &Path,
    expected: &WorkbookData,
    layouts: &[SheetLayoutState],
    written_names: &[String],
) -> Result<(), String> {
    let file = File::open(tmp_path).map_err(|e| format!("工作表元数据校验失败：打开 XLSX 失败: {e}"))?;
    let mut archive = ZipArchive::new(file).map_err(|e| format!("工作表元数据校验失败：读取 XLSX ZIP 失败: {e}"))?;
    let meta = parse_workbook_xml_meta(&mut archive);

    for (index, sheet) in expected.sheets.iter().enumerate() {
        let name = written_names.get(index).ok_or_else(|| "工作表元数据校验失败：工作表名称映射缺失".to_string())?;
        if sheet.hidden != meta.hidden_sheets.contains(name) {
            return Err(format!("工作表元数据校验失败：工作表 [{name}] 的隐藏状态发生变化"));
        }
        let path = meta.sheet_paths.get(name)
            .ok_or_else(|| format!("工作表元数据校验失败：找不到工作表 [{name}] 的 XML 路径"))?;
        let xml = read_zip_string(&mut archive, path)
            .ok_or_else(|| format!("工作表元数据校验失败：无法读取工作表 [{name}] XML"))?;

        let mut pane: Option<(usize, usize)> = None;
        let mut auto_filter = None;
        let mut hidden_rows = HashSet::new();
        let mut hidden_cols = HashSet::new();
        let mut row_heights: HashMap<usize, f64> = HashMap::new();
        let mut col_widths: HashMap<usize, f64> = HashMap::new();
        let mut reader = XmlReader::from_str(&xml);
        loop {
            match reader.read_event() {
                Ok(Event::Start(element)) | Ok(Event::Empty(element)) => {
                    match element.name().as_ref() {
                        "pane" => {
                            let mut state = None;
                            let mut x_split = 0usize;
                            let mut y_split = 0usize;
                            for attribute in element.attributes().flatten() {
                                let Ok(value) = std::str::from_utf8(attribute.value.as_bytes()) else { continue; };
                                match attribute.key.as_ref() {
                                    "state" => state = Some(value.to_string()),
                                    "xSplit" => x_split = value.parse().unwrap_or(0),
                                    "ySplit" => y_split = value.parse().unwrap_or(0),
                                    _ => {}
                                }
                            }
                            if matches!(state.as_deref(), Some("frozen" | "frozenSplit")) {
                                pane = Some((y_split, x_split));
                            }
                        }
                        "autoFilter" => {
                            for attribute in element.attributes().flatten() {
                                if attribute.key.as_ref() == "ref" {
                                    if let Ok(value) = std::str::from_utf8(attribute.value.as_bytes()) {
                                        auto_filter = parse_auto_filter_range(value);
                                    }
                                }
                            }
                        }
                        "row" => {
                            let mut row = None;
                            let mut height = None;
                            let mut hidden = false;
                            for attribute in element.attributes().flatten() {
                                let Ok(value) = std::str::from_utf8(attribute.value.as_bytes()) else { continue; };
                                match attribute.key.as_ref() {
                                    "r" => row = value.parse::<usize>().ok(),
                                    "ht" => height = value.parse::<f64>().ok(),
                                    "hidden" => hidden = value == "1" || value.eq_ignore_ascii_case("true"),
                                    _ => {}
                                }
                            }
                            if let Some(row) = row.filter(|row| *row > 0) {
                                if hidden { hidden_rows.insert(row - 1); }
                                if let Some(height) = height { row_heights.insert(row - 1, height); }
                            }
                        }
                        "col" => {
                            let mut first = None;
                            let mut last = None;
                            let mut width = None;
                            let mut hidden = false;
                            for attribute in element.attributes().flatten() {
                                let Ok(value) = std::str::from_utf8(attribute.value.as_bytes()) else { continue; };
                                match attribute.key.as_ref() {
                                    "min" => first = value.parse::<usize>().ok(),
                                    "max" => last = value.parse::<usize>().ok(),
                                    "width" => width = value.parse::<f64>().ok(),
                                    "hidden" => hidden = value == "1" || value.eq_ignore_ascii_case("true"),
                                    _ => {}
                                }
                            }
                            if let (Some(first), Some(last)) = (first, last) {
                                if first > 0 && last >= first && last - first <= 16_384 {
                                    if hidden { hidden_cols.extend((first - 1)..last); }
                                    if let Some(width) = width {
                                        for column in (first - 1)..last { col_widths.insert(column, width); }
                                    }
                                }
                            }
                        }
                        _ => {}
                    }
                }
                Ok(Event::Eof) => break,
                Err(error) => return Err(format!("工作表元数据校验失败：解析工作表 [{name}] XML 失败: {error}")),
                _ => {}
            }
        }

        if sheet.auto_filter_range != auto_filter {
            return Err(format!("工作表元数据校验失败：工作表 [{name}] 的自动筛选范围发生变化"));
        }
        if let Some(layout) = layouts.get(index) {
            if (layout.freeze_rows > 0 || layout.freeze_cols > 0)
                && pane != Some((layout.freeze_rows, layout.freeze_cols))
            {
                return Err(format!("工作表元数据校验失败：工作表 [{name}] 的冻结窗格发生变化"));
            }
            if layout.freeze_rows == 0 && layout.freeze_cols == 0 && pane.is_some() {
                return Err(format!("工作表元数据校验失败：工作表 [{name}] 意外增加了冻结窗格"));
            }
            if hidden_rows != sheet.hidden_rows_hint {
                return Err(format!("工作表元数据校验失败：工作表 [{name}] 的隐藏行集合发生变化"));
            }
            if hidden_cols != layout.hidden_cols {
                return Err(format!("工作表元数据校验失败：工作表 [{name}] 的隐藏列集合发生变化"));
            }
            for (row_index, expected_px) in layout.row_heights.iter().enumerate() {
                if (*expected_px - 24.0).abs() <= 1.0 { continue; }
                let expected_points = f64::from(*expected_px) / 1.333;
                let actual_points = row_heights.get(&row_index).copied().ok_or_else(|| {
                    format!("工作表元数据校验失败：工作表 [{name}] 第 {} 行行高记录丢失", row_index + 1)
                })?;
                if (actual_points - expected_points).abs() > 0.15 {
                    return Err(format!(
                        "工作表元数据校验失败：工作表 [{name}] 第 {} 行行高发生变化（源像素={expected_px:.3}，期望点数={expected_points:.3}，导出点数={actual_points:.3}，差值={:.3}）",
                        row_index + 1,
                        (actual_points - expected_points).abs()
                    ));
                }
            }
            for (column_index, expected_px) in layout.col_widths.iter().enumerate() {
                if layout.hidden_cols.contains(&column_index) { continue; }
                let actual_width = col_widths.get(&column_index).copied().ok_or_else(|| {
                    format!("工作表元数据校验失败：工作表 [{name}] 第 {} 列列宽记录丢失", column_index + 1)
                })?;
                let actual_px = excel_column_width_to_pixels(actual_width);
                if (actual_px - f64::from(*expected_px)).abs() > 1.5 {
                    return Err(format!(
                        "工作表元数据校验失败：工作表 [{name}] 第 {} 列列宽发生变化（源像素={expected_px:.2}，导出像素={actual_px:.2}）",
                        column_index + 1
                    ));
                }
            }
        }
    }
    Ok(())
}

fn verify_saved_xlsx(
    tmp_path: &Path,
    expected: &WorkbookData,
    layouts: &[SheetLayoutState],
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
                let expected_error = orig_sheet
                    .formulas
                    .get(&(r, c))
                    .filter(|formula| is_error_literal_formula(formula))
                    .map(|formula| formula.trim().trim_start_matches('='));
                if (cell.text.is_empty() && expected_error.is_none())
                    || (orig_sheet.formulas.contains_key(&(r, c)) && expected_error.is_none())
                {
                    continue;
                }
                if !saved_cell_matches(
                    cell,
                    range.get_value((r as u32, c as u32)),
                    expected_error,
                ) {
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

        // 纯错误字面量（如 =#REF!）不写成公式，而是按值写入，校验时同样忽略。
        let expected_formulas: Vec<_> = orig_sheet
            .formulas
            .iter()
            .filter(|(_, f)| !is_error_literal_formula(f))
            .collect();
        let expected_formula_count = expected_formulas.len();
        let actual_formula_count = actual_formulas.len();
        if expected_formula_count != actual_formula_count {
            return Err(format!(
                "保存校验失败：工作表 [{got_name}] 公式数量不一致（预期 {expected_formula_count}，实际 {actual_formula_count}）"
            ));
        }

        // 只比较公式总数无法发现“公式数量相同但坐标错位/公式文本被改写”。
        // 必须逐个核对单元格坐标与公式正文，避免错误文件通过保存校验。
        for (&(r, c), expected_formula) in expected_formulas {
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

        let mut expected_merges: Vec<_> = orig_sheet.merges.iter()
            .map(|merge| (merge.r0, merge.c0, merge.r1, merge.c1))
            .collect();
        let actual_merge_dims = wb
            .merge_cells_by_sheet_name(got_name)
            .map_err(|e| format!("保存校验失败：读取工作表 [{got_name}] 合并区域失败: {e}"))?;
        let mut actual_merges: Vec<_> = convert_dims(actual_merge_dims).into_iter()
            .map(|merge| (merge.r0, merge.c0, merge.r1, merge.c1))
            .collect();
        expected_merges.sort_unstable();
        actual_merges.sort_unstable();
        if expected_merges != actual_merges {
            return Err(format!(
                "保存校验失败：工作表 [{got_name}] 合并区域坐标发生变化；已阻止导出不完整文件"
            ));
        }
    }

    // 样式是 ET→XLSX 保真度的核心数据，必须逐单元格验证，不能只比较样式表条目数。
    verify_saved_styles(tmp_path, expected, written_names)?;
    verify_saved_sheet_metadata(tmp_path, expected, layouts, written_names)?;

    // 不能只校验 ZIP/XML 语法：Excel 会在加载时修复或删除语义非法的
    // definedNames。重新解析 workbook.xml，并逐项核对名称、公式、作用域和 hidden。
    let file = File::open(tmp_path).map_err(|e| format!("保存校验失败：重新打开命名区域 XML 失败: {e}"))?;
    let mut archive = ZipArchive::new(file).map_err(|e| format!("保存校验失败：读取命名区域 XML 容器失败: {e}"))?;
    let actual_defined_names = parse_workbook_xml_meta(&mut archive).defined_names;
    let expected_defined_names = &expected.risk_info.defined_names;
    // rust_xlsxwriter 会为每个启用自动筛选的工作表自动生成
    // _xlnm._FilterDatabase；它不属于输入模型中的显式命名区域。
    let generated_filter_names = expected.sheets.iter().enumerate().filter(|(sheet_idx, sheet)| {
        sheet.auto_filter_range.is_some()
            && !expected_defined_names.iter().any(|name| {
                name.name == "_xlnm._FilterDatabase"
                    && name.local_sheet_id == Some(*sheet_idx)
            })
    }).count();
    let expected_count = expected_defined_names.len() + generated_filter_names;
    if actual_defined_names.len() != expected_count {
        return Err(format!(
            "保存校验失败：命名区域数量不一致（预期 {}，实际 {}，其中自动筛选内置名称 {} 个）；已阻止输出可能被 Excel/WPS 修复删除名称的文件",
            expected_count,
            actual_defined_names.len(),
            generated_filter_names
        ));
    }
    for expected_name in expected_defined_names {
        let expected_formula = expected_name.formula.strip_prefix('=').unwrap_or(&expected_name.formula);
        let found = actual_defined_names.iter().any(|actual| {
            actual.name == expected_name.name
                && actual.local_sheet_id == expected_name.local_sheet_id
                && actual.hidden == expected_name.hidden
                && (expected_name.name == "_xlnm._FilterDatabase"
                    || actual.formula.strip_prefix('=').unwrap_or(&actual.formula) == expected_formula)
        });
        if !found {
            return Err(format!(
                "保存校验失败：命名区域 [{}] 的公式、作用域或 hidden 属性发生变化；已阻止输出",
                expected_name.name
            ));
        }
    }
    Ok(())
}

/// 将原始 OOXML 外部工作簿链接部件及关系恢复到新生成的 XLSX。
/// 该操作只复制经过加载阶段验证的 externalLink XML 和其关系文件，
/// 并在新工作簿中重建 externalReferences、workbook relationship 与 Content Type 声明。
fn restore_external_workbook_links(path: &Path, links: &[ExternalWorkbookLink]) -> Result<(), String> {
    let links: Vec<_> = links.iter().filter(|link| link.ooxml_part_path.is_some()).collect();
    if links.is_empty() {
        return Ok(());
    }

    let source = File::open(path).map_err(|e| format!("重新打开临时 XLSX 失败: {e}"))?;
    let mut archive = ZipArchive::new(source).map_err(|e| format!("读取临时 XLSX ZIP 失败: {e}"))?;
    let mut entries: Vec<(String, bool, Vec<u8>)> = Vec::with_capacity(archive.len() + links.len() * 2);
    let mut existing_names = HashSet::new();
    for index in 0..archive.len() {
        let mut entry = archive.by_index(index).map_err(|e| format!("读取 XLSX ZIP 条目失败: {e}"))?;
        let name = entry.name().map_err(|e| format!("读取 XLSX ZIP 条目名称失败: {e}"))?.to_string();
        existing_names.insert(name.clone());
        let is_dir = entry.is_dir();
        let mut data = Vec::new();
        entry.read_to_end(&mut data).map_err(|e| format!("读取 XLSX 部件 [{name}] 失败: {e}"))?;
        entries.push((name, is_dir, data));
    }

    let mut workbook_xml = String::from_utf8(
        entries.iter().find(|(name, _, _)| name == "xl/workbook.xml")
            .map(|(_, _, data)| data.clone()).ok_or_else(|| "导出 XLSX 缺少 xl/workbook.xml".to_string())?
    ).map_err(|e| format!("工作簿 XML 编码错误: {e}"))?;
    let mut workbook_rels_xml = String::from_utf8(
        entries.iter().find(|(name, _, _)| name == "xl/_rels/workbook.xml.rels")
            .map(|(_, _, data)| data.clone()).ok_or_else(|| "导出 XLSX 缺少 xl/_rels/workbook.xml.rels".to_string())?
    ).map_err(|e| format!("工作簿关系 XML 编码错误: {e}"))?;
    let mut content_types_xml = String::from_utf8(
        entries.iter().find(|(name, _, _)| name == "[Content_Types].xml")
            .map(|(_, _, data)| data.clone()).ok_or_else(|| "导出 XLSX 缺少 [Content_Types].xml".to_string())?
    ).map_err(|e| format!("内容类型 XML 编码错误: {e}"))?;

    let mut reference_nodes = String::new();
    let mut relationship_nodes = String::new();
    let mut content_type_nodes = String::new();
    let mut restored_parts = Vec::new();

    for (index, link) in links.iter().enumerate() {
        let part = link.ooxml_part_path.as_deref().ok_or_else(|| "外部链接缺少原始部件路径".to_string())?;
        let file_name = part.strip_prefix("xl/externalLinks/")
            .filter(|name| !name.contains('/'))
            .ok_or_else(|| format!("外部链接部件路径不安全: {part}"))?;
        let numeric_suffix = file_name.strip_prefix("externalLink")
            .and_then(|name| name.strip_suffix(".xml"))
            .filter(|suffix| !suffix.is_empty() && suffix.chars().all(|ch| ch.is_ascii_digit()));
        if numeric_suffix.is_none() {
            return Err(format!("外部链接部件路径不安全: {part}"));
        }
        let xml = link.ooxml_xml.as_ref().ok_or_else(|| format!("外部链接原始 XML 缺失: {part}"))?;
        let rels = link.ooxml_rels_xml.as_ref().ok_or_else(|| format!("外部链接关系 XML 缺失: {part}"))?;
        let (directory, file_name) = part.rsplit_once('/').ok_or_else(|| format!("外部链接部件路径无效: {part}"))?;
        let rels_path = format!("{directory}/_rels/{file_name}.rels");
        if !existing_names.insert(part.to_string()) || !existing_names.insert(rels_path.clone()) {
            return Err(format!("导出 XLSX 存在重复外部链接部件，拒绝覆盖: {part}"));
        }
        let xml_text = std::str::from_utf8(xml).map_err(|e| format!("外部链接 XML 编码错误: {e}"))?;
        let rels_text = std::str::from_utf8(rels).map_err(|e| format!("外部链接关系 XML 编码错误: {e}"))?;
        if !is_well_formed_xml(xml_text) || !is_well_formed_xml(rels_text) {
            return Err(format!("外部链接原始 XML 不合法: {part}"));
        }

        let mut relationship_id = format!("rIdWpsExternal{}", index + 1);
        while workbook_rels_xml.contains(&format!("Id=\"{relationship_id}\"")) {
            relationship_id.push('X');
        }
        let target = part.strip_prefix("xl/").ok_or_else(|| format!("外部链接目标路径无效: {part}"))?;
        reference_nodes.push_str(&format!("<externalReference r:id=\"{relationship_id}\"/>"));
        relationship_nodes.push_str(&format!(
            "<Relationship Id=\"{relationship_id}\" Type=\"http://schemas.openxmlformats.org/officeDocument/2006/relationships/externalLink\" Target=\"{target}\"/>"
        ));
        content_type_nodes.push_str(&format!(
            "<Override PartName=\"/{part}\" ContentType=\"application/vnd.openxmlformats-officedocument.spreadsheetml.externalLink+xml\"/>"
        ));
        restored_parts.push((part.to_string(), xml.clone()));
        restored_parts.push((rels_path, rels.clone()));
    }

    if !workbook_xml.contains("xmlns:r=") {
        let root_start = workbook_xml.find("<workbook").ok_or_else(|| "工作簿 XML 根元素无效".to_string())?;
        let root_end = workbook_xml[root_start..].find('>').map(|offset| root_start + offset)
            .ok_or_else(|| "工作簿 XML 根元素无效".to_string())?;
        workbook_xml.insert_str(root_end, " xmlns:r=\"http://schemas.openxmlformats.org/officeDocument/2006/relationships\"");
    }
    if let Some(start) = workbook_xml.find("<externalReferences") {
        let close = workbook_xml[start..].find("</externalReferences>")
            .map(|offset| start + offset)
            .ok_or_else(|| "工作簿 externalReferences 缺少结束标签".to_string())?;
        workbook_xml.insert_str(close, &reference_nodes);
    } else {
        let references = format!("<externalReferences>{reference_nodes}</externalReferences>");
        let workbook_insert = ["<definedNames", "<calcPr", "<extLst", "</workbook>"]
            .iter().find_map(|needle| workbook_xml.find(needle))
            .ok_or_else(|| "无法定位工作簿 XML externalReferences 插入位置".to_string())?;
        workbook_xml.insert_str(workbook_insert, &references);
    }

    let rels_insert = workbook_rels_xml.find("</Relationships>").ok_or_else(|| "工作簿关系 XML 缺少结束标签".to_string())?;
    workbook_rels_xml.insert_str(rels_insert, &relationship_nodes);
    let types_insert = content_types_xml.find("</Types>").ok_or_else(|| "内容类型 XML 缺少结束标签".to_string())?;
    content_types_xml.insert_str(types_insert, &content_type_nodes);

    let rewrite_path = path.with_extension("external-links.tmp.xlsx");
    let guard = TempFileGuard(rewrite_path.clone());
    let target_file = File::create(&rewrite_path).map_err(|e| format!("创建外部链接恢复文件失败: {e}"))?;
    let mut writer = ZipWriter::new(target_file);
    for (name, is_dir, original_data) in entries {
        if is_dir {
            writer.add_directory(name, SimpleFileOptions::default()).map_err(|e| format!("复制 XLSX 目录失败: {e}"))?;
            continue;
        }
        writer.start_file(name.as_str(), SimpleFileOptions::default()).map_err(|e| format!("复制 XLSX 部件失败: {e}"))?;
        let replacement = match name.as_str() {
            "xl/workbook.xml" => workbook_xml.as_bytes(),
            "xl/_rels/workbook.xml.rels" => workbook_rels_xml.as_bytes(),
            "[Content_Types].xml" => content_types_xml.as_bytes(),
            _ => original_data.as_slice(),
        };
        writer.write_all(replacement).map_err(|e| format!("写入 XLSX 部件失败: {e}"))?;
    }
    for (name, bytes) in restored_parts {
        writer.start_file(name, SimpleFileOptions::default()).map_err(|e| format!("添加外部链接部件失败: {e}"))?;
        writer.write_all(&bytes).map_err(|e| format!("写入外部链接部件失败: {e}"))?;
    }
    writer.finish().map_err(|e| format!("完成外部链接 ZIP 恢复失败: {e}"))?;
    replace_file_safely(&rewrite_path, path, false)?;
    drop(guard);
    Ok(())
}

/// 修复 rust_xlsxwriter 将行高转换为整数像素时产生的精度损失。
/// BIFF 行高以 1/20 磅保存，转换成像素后可能是小数（例如 22.2pt = 29.6px）。
/// rust_xlsxwriter 的 set_row_height() 会把磅转换为整数像素，导致 22.2pt 被写成 22.5pt。
/// 在 XLSX 写出后直接恢复 SpreadsheetML 的精确 ht 值，避免静默改变源行高。
fn patch_row_height_xml(xml: &str, heights: &HashMap<usize, f32>) -> Result<String, String> {
    let bytes = xml.as_bytes();
    let mut output = Vec::with_capacity(bytes.len() + heights.len() * 48);
    let mut remaining = heights.clone();
    let mut cursor = 0usize;

    while cursor < bytes.len() {
        let Some(relative) = xml[cursor..].find("<row") else {
            output.extend_from_slice(&bytes[cursor..]);
            break;
        };
        let start = cursor + relative;
        let name_end = start + 4;
        if bytes.get(name_end).is_some_and(|byte| {
            !byte.is_ascii_whitespace() && *byte != b'>' && *byte != b'/'
        }) {
            output.extend_from_slice(&bytes[cursor..name_end]);
            cursor = name_end;
            continue;
        }

        output.extend_from_slice(&bytes[cursor..start]);
        let mut end = name_end;
        let mut quote = None;
        while end < bytes.len() {
            let byte = bytes[end];
            if let Some(active_quote) = quote {
                if byte == active_quote {
                    quote = None;
                }
            } else if byte == b'"' || byte == b'\'' {
                quote = Some(byte);
            } else if byte == b'>' {
                break;
            }
            end += 1;
        }
        if end >= bytes.len() {
            return Err("修复行高失败：工作表 XML 中存在未闭合的 row 标签".to_string());
        }

        let mut tag = bytes[start..=end].to_vec();
        let mut position = 4usize;
        let mut row_number = None;
        let mut height_value = None;
        let mut custom_height_value = None;
        while position < tag.len() - 1 {
            while position < tag.len() - 1
                && (tag[position].is_ascii_whitespace() || tag[position] == b'/')
            {
                position += 1;
            }
            let name_start = position;
            while position < tag.len() - 1
                && !tag[position].is_ascii_whitespace()
                && tag[position] != b'='
                && tag[position] != b'/'
                && tag[position] != b'>'
            {
                position += 1;
            }
            if position == name_start {
                position += 1;
                continue;
            }
            let name = &tag[name_start..position];
            while position < tag.len() - 1 && tag[position].is_ascii_whitespace() {
                position += 1;
            }
            if position >= tag.len() - 1 || tag[position] != b'=' {
                continue;
            }
            position += 1;
            while position < tag.len() - 1 && tag[position].is_ascii_whitespace() {
                position += 1;
            }
            let Some(&delimiter @ (b'"' | b'\'')) = tag.get(position) else {
                continue;
            };
            position += 1;
            let value_start = position;
            while position < tag.len() - 1 && tag[position] != delimiter {
                position += 1;
            }
            if position >= tag.len() - 1 {
                return Err("修复行高失败：row 标签属性引号未闭合".to_string());
            }
            match name {
                b"r" => {
                    row_number = std::str::from_utf8(&tag[value_start..position])
                        .ok()
                        .and_then(|value| value.parse::<usize>().ok());
                }
                b"ht" => height_value = Some((value_start, position)),
                b"customHeight" => custom_height_value = Some((value_start, position)),
                _ => {}
            }
            position += 1;
        }

        if let Some((row_index, exact_height)) = row_number
            .filter(|row| *row > 0)
            .and_then(|row| heights.get(&(row - 1)).map(|height| (row - 1, *height)))
        {
            remaining.remove(&row_index);
            let exact_value = format!("{exact_height:.4}");
            // 先从右向左替换属性值，避免前面的长度变化使后续字节偏移失效。
            let mut replacements = Vec::with_capacity(2);
            if let Some((value_start, value_end)) = height_value {
                replacements.push((value_start, value_end, exact_value.clone()));
            }
            if let Some((value_start, value_end)) = custom_height_value {
                replacements.push((value_start, value_end, "1".to_string()));
            }
            replacements.sort_unstable_by(|left, right| right.0.cmp(&left.0));
            for (value_start, value_end, value) in replacements {
                tag.splice(value_start..value_end, value.bytes());
            }

            // 即使写入库将 15pt 左右的行高视为默认值，也必须显式保留 BIFF ROW 记录。
            let mut missing_attributes = String::new();
            if height_value.is_none() {
                missing_attributes.push_str(&format!(" ht=\"{exact_value}\""));
            }
            if custom_height_value.is_none() {
                missing_attributes.push_str(" customHeight=\"1\"");
            }
            if !missing_attributes.is_empty() {
                let insert_at = tag.len() - 1
                    - usize::from(tag.get(tag.len() - 2) == Some(&b'/'));
                tag.splice(insert_at..insert_at, missing_attributes.bytes());
            }
        }

        output.extend_from_slice(&tag);
        cursor = end + 1;
    }

    let mut patched = String::from_utf8(output)
        .map_err(|error| format!("修复行高后的 XML 编码无效: {error}"))?;
    if remaining.is_empty() {
        return Ok(patched);
    }

    // 写入库可能省略与默认 15pt 相同的空白行，也可能省略末尾没有单元格的行。
    // 这些行仍可能来自 BIFF ROW 记录，必须显式插入 OOXML row 节点，才能保留源元数据。
    let sheet_data_start = patched
        .find("<sheetData")
        .ok_or_else(|| "修复行高失败：工作表 XML 缺少 sheetData".to_string())?;
    let sheet_data_open_end = patched[sheet_data_start..]
        .find('>')
        .map(|offset| sheet_data_start + offset + 1)
        .ok_or_else(|| "修复行高失败：sheetData 起始标签未闭合".to_string())?;
    let sheet_data_end = patched[sheet_data_open_end..]
        .find("</sheetData>")
        .map(|offset| sheet_data_open_end + offset)
        .ok_or_else(|| "修复行高失败：sheetData 缺少结束标签".to_string())?;

    let mut missing: Vec<_> = remaining.into_iter().collect();
    missing.sort_unstable_by_key(|(row, _)| *row);
    let mut insertions: Vec<(usize, usize, String)> = Vec::with_capacity(missing.len());

    for (row_index, points) in missing {
        let row_number = row_index + 1;
        let mut search = sheet_data_open_end;
        let mut insertion_at = sheet_data_end;

        while search < sheet_data_end {
            let Some(relative) = patched[search..sheet_data_end].find("<row") else {
                break;
            };
            let row_start = search + relative;
            let name_end = row_start + 4;
            if patched.as_bytes().get(name_end).is_some_and(|byte| {
                !byte.is_ascii_whitespace() && *byte != b'>' && *byte != b'/'
            }) {
                search = name_end;
                continue;
            }
            let Some(tag_end_relative) = patched[row_start..sheet_data_end].find('>') else {
                return Err("修复行高失败：工作表 XML 中存在未闭合的 row 标签".to_string());
            };
            let tag_end = row_start + tag_end_relative;
            let tag = &patched[row_start..=tag_end];
            let mut reader = XmlReader::from_str(tag);
            let existing_row = match reader.read_event() {
                Ok(Event::Start(element)) | Ok(Event::Empty(element)) => {
                    element.attributes().flatten().find_map(|attribute| {
                        if attribute.key.as_ref() == "r" {
                            std::str::from_utf8(attribute.value.as_bytes())
                                .ok()
                                .and_then(|value| value.parse::<usize>().ok())
                        } else {
                            None
                        }
                    })
                }
                _ => None,
            };
            if existing_row.is_some_and(|existing| existing > row_number) {
                insertion_at = row_start;
                break;
            }
            search = tag_end + 1;
        }

        insertions.push((
            insertion_at,
            row_number,
            format!("<row r=\"{row_number}\" ht=\"{points:.4}\" customHeight=\"1\"/>"),
        ));
    }

    insertions.sort_unstable_by_key(|(position, row, _)| (*position, *row));
    let mut result = String::with_capacity(patched.len() + insertions.iter().map(|(_, _, tag)| tag.len()).sum::<usize>());
    let mut copied_until = 0usize;
    let mut index = 0usize;
    while index < insertions.len() {
        let position = insertions[index].0;
        result.push_str(&patched[copied_until..position]);
        while index < insertions.len() && insertions[index].0 == position {
            result.push_str(&insertions[index].2);
            index += 1;
        }
        copied_until = position;
    }
    result.push_str(&patched[copied_until..]);
    patched = result;
    Ok(patched)
}

/// 将纯错误字面量公式写成 OOXML 错误单元格，而不是普通字符串。
/// Excel 不接受 =#REF! 这类公式；正确表示应为 <c t="e"><v>#REF!</v></c>。
fn patch_error_formula_cells_xml(
    xml: &str,
    errors: &HashMap<String, String>,
) -> Result<String, String> {
    let bytes = xml.as_bytes();
    let mut output = Vec::with_capacity(bytes.len() + errors.len() * 12);
    let mut remaining: HashSet<String> = errors.keys().cloned().collect();
    let mut cursor = 0usize;

    while cursor < bytes.len() {
        let Some(relative) = xml[cursor..].find("<c") else {
            output.extend_from_slice(&bytes[cursor..]);
            break;
        };
        let start = cursor + relative;
        let name_end = start + 2;
        if bytes.get(name_end).is_some_and(|byte| {
            !byte.is_ascii_whitespace() && *byte != b'>' && *byte != b'/'
        }) {
            output.extend_from_slice(&bytes[cursor..name_end]);
            cursor = name_end;
            continue;
        }

        let mut end = name_end;
        let mut quote = None;
        while end < bytes.len() {
            let byte = bytes[end];
            if let Some(active_quote) = quote {
                if byte == active_quote {
                    quote = None;
                }
            } else if byte == b'"' {
                quote = Some(byte);
            } else if byte == b'>' {
                break;
            }
            end += 1;
        }
        if end >= bytes.len() {
            return Err("修复错误单元格失败：工作表 XML 中存在未闭合的 c 标签".to_string());
        }

        let tag = std::str::from_utf8(&bytes[start..=end])
            .map_err(|error| format!("错误单元格标签不是 UTF-8: {error}"))?;
        let mut cell_ref = None;
        let mut style_id = None;
        let mut reader = XmlReader::from_str(tag);
        match reader.read_event() {
            Ok(Event::Start(element)) | Ok(Event::Empty(element)) => {
                for attribute in element.attributes().flatten() {
                    let value = attribute.value.as_ref().to_string();
                    match attribute.key.as_ref() {
                        "r" => cell_ref = Some(value),
                        "s" => style_id = Some(value),
                        _ => {}
                    }
                }
            }
            _ => return Err("修复错误单元格失败：无法解析 c 标签属性".to_string()),
        }

        if let Some(reference) = cell_ref.as_ref().filter(|reference| errors.contains_key(*reference)) {
            if tag.ends_with("/>") {
                return Err(format!("错误单元格 [{reference}] 被写成空标签，无法恢复错误值"));
            }
            let closing_start = xml[end + 1..]
                .find("</c>")
                .map(|offset| end + 1 + offset)
                .ok_or_else(|| format!("错误单元格 [{reference}] 缺少结束标签"))?;
            let closing_end = closing_start + "</c>".len();
            let error_value = errors.get(reference).expect("checked above");
            if !matches!(
                error_value.as_str(),
                "#NULL!" | "#DIV/0!" | "#VALUE!" | "#REF!" | "#NAME?" | "#NUM!" | "#N/A" | "#GETTING_DATA"
            ) {
                return Err(format!("错误单元格 [{reference}] 使用了不支持的 Excel 错误值 [{error_value}]"));
            }

            output.extend_from_slice(&bytes[cursor..start]);
            let style_attr = style_id
                .as_ref()
                .map(|style| format!(" s=\"{style}\""))
                .unwrap_or_default();
            let replacement = format!(
                "<c r=\"{reference}\"{style_attr} t=\"e\"><v>{error_value}</v></c>"
            );
            output.extend_from_slice(replacement.as_bytes());
            remaining.remove(reference);
            cursor = closing_end;
        } else {
            output.extend_from_slice(&bytes[cursor..=end]);
            cursor = end + 1;
        }
    }

    if !remaining.is_empty() {
        let mut missing: Vec<_> = remaining.into_iter().collect();
        missing.sort();
        return Err(format!(
            "错误单元格恢复失败：以下错误公式单元格未出现在工作表 XML 中：{}",
            missing.join("、")
        ));
    }

    String::from_utf8(output).map_err(|error| format!("修复错误单元格后的 XML 编码无效: {error}"))
}

/// 将纯错误字面量公式写回为 Excel 原生错误单元格，避免被保存成普通文本。
/// 为公式的文本型缓存结果补齐 OOXML t="str"。Formula::set_result() 在部分
/// 写入路径下会省略该属性，导致 Calamine/Excel 将以数字字符开头的文本结果误读为数值。
fn patch_formula_string_result_cells_xml(
    xml: &str,
    coordinates: &HashSet<String>,
) -> Result<String, String> {
    let mut output = xml.to_string();
    let mut missing = Vec::new();
    let mut ordered: Vec<_> = coordinates.iter().collect();
    ordered.sort();
    for coordinate in ordered {
        let attribute = format!("r=\"{coordinate}\"");
        let Some(attribute_pos) = output.find(&attribute) else {
            missing.push(coordinate.clone());
            continue;
        };
        let Some(cell_start) = output[..attribute_pos].rfind("<c") else {
            missing.push(coordinate.clone());
            continue;
        };
        let Some(relative_end) = output[attribute_pos..].find('>') else {
            missing.push(coordinate.clone());
            continue;
        };
        let opening_end = attribute_pos + relative_end;
        let Some(cell_end_rel) = output[opening_end..].find("</c>") else {
            missing.push(coordinate.clone());
            continue;
        };
        let cell_end = opening_end + cell_end_rel + 4;
        if !output[cell_start..cell_end].contains("<f") {
            return Err(format!("公式文本缓存类型恢复失败：单元格 [{coordinate}] 不含公式节点"));
        }
        let opening = &output[cell_start..=opening_end];
        if opening.contains(" t=") {
            if !opening.contains("t=\"str\"") {
                return Err(format!("公式文本缓存类型冲突：单元格 [{coordinate}] 已有非 str 类型属性"));
            }
            continue;
        }
        output.insert_str(opening_end, " t=\"str\"");
    }
    if !missing.is_empty() {
        return Err(format!("公式文本缓存类型恢复失败：找不到单元格 {}", missing.join("、")));
    }
    Ok(output)
}

/// 将模型中标记为文本的公式缓存结果明确写为 OOXML 字符串类型。
fn restore_formula_string_result_types_xml(
    path: &Path,
    workbook: &WorkbookData,
    written_names: &[String],
) -> Result<(), String> {
    let mut coordinates_by_path: HashMap<String, HashSet<String>> = HashMap::new();
    {
        let source = File::open(path).map_err(|error| format!("重新打开公式结果类型恢复 XLSX 失败: {error}"))?;
        let mut archive = ZipArchive::new(source)
            .map_err(|error| format!("读取公式结果类型恢复 XLSX ZIP 失败: {error}"))?;
        let meta = parse_workbook_xml_meta(&mut archive);
        for (sheet_index, sheet) in workbook.sheets.iter().enumerate() {
            let Some(sheet_name) = written_names.get(sheet_index) else { continue; };
            let Some(sheet_path) = meta.sheet_paths.get(sheet_name) else {
                return Err(format!("公式结果类型恢复失败：找不到工作表 [{sheet_name}] 的 XML 路径"));
            };
            for (&(row, col), formula) in &sheet.formulas {
                if is_error_literal_formula(formula) { continue; }
                if sheet.rows.get(row).and_then(|cells| cells.get(col)).is_some_and(|cell| cell.kind == CellKind::Text && !cell.text.is_empty()) {
                    if row >= 1_048_576 || col >= 16_384 {
                        return Err(format!("工作表 [{}] 的文本公式坐标超出 XLSX 行列上限", sheet.name));
                    }
                    coordinates_by_path.entry(sheet_path.clone()).or_default()
                        .insert(format!("{}{}", col_to_excel_name(col), row + 1));
                }
            }
        }
    }
    coordinates_by_path.retain(|_, coordinates| !coordinates.is_empty());
    if coordinates_by_path.is_empty() { return Ok(()); }

    let source = File::open(path).map_err(|error| format!("重新打开公式结果类型恢复 XLSX 失败: {error}"))?;
    let mut archive = ZipArchive::new(source)
        .map_err(|error| format!("读取公式结果类型恢复 XLSX ZIP 失败: {error}"))?;
    let rewrite_path = path.with_extension("formula-result-types.tmp.xlsx");
    let guard = TempFileGuard(rewrite_path.clone());
    let target = File::create(&rewrite_path)
        .map_err(|error| format!("创建公式结果类型恢复文件失败: {error}"))?;
    let mut writer = ZipWriter::new(target);
    let mut patched_paths = HashSet::new();
    for index in 0..archive.len() {
        let mut entry = archive.by_index(index)
            .map_err(|error| format!("读取 XLSX ZIP 条目失败: {error}"))?;
        let name = entry.name().map_err(|error| format!("读取 XLSX ZIP 条目名称失败: {error}"))?.to_string();
        let is_dir = entry.is_dir();
        let mut data = Vec::new();
        entry.read_to_end(&mut data).map_err(|error| format!("读取 XLSX 部件 [{name}] 失败: {error}"))?;
        if !is_dir {
            if let Some(coordinates) = coordinates_by_path.get(&name) {
                let xml = String::from_utf8(data)
                    .map_err(|error| format!("工作表 [{name}] XML 不是 UTF-8: {error}"))?;
                data = patch_formula_string_result_cells_xml(&xml, coordinates)?.into_bytes();
                patched_paths.insert(name.clone());
            }
        }
        if is_dir {
            writer.add_directory(name, SimpleFileOptions::default())
                .map_err(|error| format!("写入 XLSX 目录失败: {error}"))?;
        } else {
            writer.start_file(name, SimpleFileOptions::default())
                .map_err(|error| format!("写入 XLSX 部件失败: {error}"))?;
            writer.write_all(&data).map_err(|error| format!("写入 XLSX 部件内容失败: {error}"))?;
        }
    }
    if patched_paths.len() != coordinates_by_path.len() {
        return Err("公式结果类型恢复失败：至少一个工作表 XML 部件未能定位".to_string());
    }
    writer.finish().map_err(|error| format!("完成公式结果类型恢复 ZIP 失败: {error}"))?;
    replace_file_safely(&rewrite_path, path, false)?;
    drop(guard);
    Ok(())
}

fn restore_error_formula_values_xml(
    path: &Path,
    workbook: &WorkbookData,
    written_names: &[String],
) -> Result<(), String> {
    let mut errors_by_path: HashMap<String, HashMap<String, String>> = HashMap::new();
    {
        let source = File::open(path).map_err(|error| format!("重新打开错误单元格恢复 XLSX 失败: {error}"))?;
        let mut archive = ZipArchive::new(source)
            .map_err(|error| format!("读取错误单元格恢复 XLSX ZIP 失败: {error}"))?;
        let meta = parse_workbook_xml_meta(&mut archive);
        for (sheet_index, sheet) in workbook.sheets.iter().enumerate() {
            let Some(sheet_name) = written_names.get(sheet_index) else {
                continue;
            };
            let Some(sheet_path) = meta.sheet_paths.get(sheet_name) else {
                return Err(format!("错误单元格恢复失败：找不到工作表 [{sheet_name}] 的 XML 路径"));
            };
            let errors = errors_by_path.entry(sheet_path.clone()).or_default();
            for (&(row, col), formula) in &sheet.formulas {
                if !is_error_literal_formula(formula) {
                    continue;
                }
                if row >= 1_048_576 || col >= 16_384 {
                    return Err(format!("工作表 [{}] 的错误公式坐标超出 XLSX 行列上限", sheet.name));
                }
                let coordinate = format!("{}{}", col_to_excel_name(col), row + 1);
                let value = formula.trim().trim_start_matches('=').to_string();
                if errors.insert(coordinate.clone(), value).is_some() {
                    return Err(format!("工作表 [{}] 存在重复错误公式坐标 [{coordinate}]", sheet.name));
                }
            }
        }
    }
    errors_by_path.retain(|_, errors| !errors.is_empty());
    if errors_by_path.is_empty() {
        return Ok(());
    }

    let source = File::open(path).map_err(|error| format!("重新打开错误单元格恢复 XLSX 失败: {error}"))?;
    let mut archive = ZipArchive::new(source)
        .map_err(|error| format!("读取错误单元格恢复 XLSX ZIP 失败: {error}"))?;
    let rewrite_path = path.with_extension("error-cells.tmp.xlsx");
    let guard = TempFileGuard(rewrite_path.clone());
    let target = File::create(&rewrite_path)
        .map_err(|error| format!("创建错误单元格恢复文件失败: {error}"))?;
    let mut writer = ZipWriter::new(target);
    let mut patched_paths = HashSet::new();

    for index in 0..archive.len() {
        let mut entry = archive.by_index(index)
            .map_err(|error| format!("读取 XLSX ZIP 条目失败: {error}"))?;
        let name = entry.name()
            .map_err(|error| format!("读取 XLSX ZIP 条目名称失败: {error}"))?
            .to_string();
        let is_dir = entry.is_dir();
        let mut data = Vec::new();
        entry.read_to_end(&mut data)
            .map_err(|error| format!("读取 XLSX 部件 [{name}] 失败: {error}"))?;

        if !is_dir {
            if let Some(errors) = errors_by_path.get(&name) {
                let xml = String::from_utf8(data)
                    .map_err(|error| format!("工作表 [{name}] XML 不是 UTF-8: {error}"))?;
                data = patch_error_formula_cells_xml(&xml, errors)?.into_bytes();
                patched_paths.insert(name.clone());
            }
        }
        if is_dir {
            writer.add_directory(name, SimpleFileOptions::default())
                .map_err(|error| format!("写入 XLSX 目录失败: {error}"))?;
        } else {
            writer.start_file(name, SimpleFileOptions::default())
                .map_err(|error| format!("写入 XLSX 部件失败: {error}"))?;
            writer.write_all(&data)
                .map_err(|error| format!("写入 XLSX 部件失败: {error}"))?;
        }
    }

    if patched_paths.len() != errors_by_path.len() {
        return Err("错误单元格恢复失败：至少一个工作表 XML 部件未能定位".to_string());
    }
    writer.finish().map_err(|error| format!("完成错误单元格恢复 ZIP 失败: {error}"))?;
    replace_file_safely(&rewrite_path, path, false)?;
    drop(guard);
    Ok(())
}

/// 将源布局中的精确行高写回各工作表 XML，绕过写入库的整数像素量化。
fn restore_row_height_precision_xml(
    path: &Path,
    layouts: &[SheetLayoutState],
    written_names: &[String],
) -> Result<(), String> {
    let mut heights_by_path: HashMap<String, HashMap<usize, f32>> = HashMap::new();
    {
        let source = File::open(path).map_err(|error| format!("重新打开临时 XLSX 失败: {error}"))?;
        let mut archive = ZipArchive::new(source)
            .map_err(|error| format!("读取行高恢复 XLSX ZIP 失败: {error}"))?;
        let meta = parse_workbook_xml_meta(&mut archive);
        for (sheet_index, layout) in layouts.iter().enumerate() {
            let Some(sheet_name) = written_names.get(sheet_index) else {
                continue;
            };
            let Some(sheet_path) = meta.sheet_paths.get(sheet_name) else {
                return Err(format!("行高恢复失败：找不到工作表 [{sheet_name}] 的 XML 路径"));
            };
            let heights = heights_by_path.entry(sheet_path.clone()).or_default();
            for (row_index, &pixels) in layout.row_heights.iter().enumerate() {
                if (pixels - 24.0).abs() > 1.0 && row_index < 1_048_576 {
                    // BIFF/模型像素与磅的关系是 4/3；反向换算必须使用精确的 3/4。
                    heights.insert(row_index, pixels * 0.75);
                }
            }
        }
    }
    heights_by_path.retain(|_, heights| !heights.is_empty());
    if heights_by_path.is_empty() {
        return Ok(());
    }

    let source = File::open(path).map_err(|error| format!("重新打开临时 XLSX 失败: {error}"))?;
    let mut archive = ZipArchive::new(source)
        .map_err(|error| format!("读取行高恢复 XLSX ZIP 失败: {error}"))?;
    let rewrite_path = path.with_extension("row-heights.tmp.xlsx");
    let guard = TempFileGuard(rewrite_path.clone());
    let target = File::create(&rewrite_path)
        .map_err(|error| format!("创建行高精度恢复文件失败: {error}"))?;
    let mut writer = ZipWriter::new(target);
    let mut patched_paths = HashSet::new();

    for index in 0..archive.len() {
        let mut entry = archive.by_index(index)
            .map_err(|error| format!("读取 XLSX ZIP 条目失败: {error}"))?;
        let name = entry.name()
            .map_err(|error| format!("读取 XLSX ZIP 条目名称失败: {error}"))?
            .to_string();
        let is_dir = entry.is_dir();
        let mut data = Vec::new();
        entry.read_to_end(&mut data)
            .map_err(|error| format!("读取 XLSX 部件 [{name}] 失败: {error}"))?;

        if !is_dir {
            if let Some(heights) = heights_by_path.get(&name) {
                let xml = String::from_utf8(data)
                    .map_err(|error| format!("工作表 [{name}] XML 不是 UTF-8: {error}"))?;
                data = patch_row_height_xml(&xml, heights)?.into_bytes();
                patched_paths.insert(name.clone());
            }
        }
        if is_dir {
            writer.add_directory(name, SimpleFileOptions::default())
                .map_err(|error| format!("写入 XLSX 目录失败: {error}"))?;
        } else {
            writer.start_file(name, SimpleFileOptions::default())
                .map_err(|error| format!("写入 XLSX 部件失败: {error}"))?;
            writer.write_all(&data)
                .map_err(|error| format!("写入 XLSX 部件内容失败: {error}"))?;
        }
    }

    if patched_paths.len() != heights_by_path.len() {
        return Err("行高恢复失败：至少一个工作表 XML 部件未能定位".to_string());
    }
    writer.finish().map_err(|error| format!("完成行高精度恢复 ZIP 失败: {error}"))?;
    replace_file_safely(&rewrite_path, path, false)?;
    drop(guard);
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
                // rust_xlsxwriter serializes pixels as character width (px / 7); Excel adds 5 px cell padding.
                // Subtract that padding here so the displayed width matches the model's pixel width.
                let width_pixels = (px.round() - 5.0).clamp(11.0, 475.0) as u32;
                ws.set_column_width_pixels(c as u16, width_pixels)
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
                // 行高元数据可能位于数据区域之外（例如 ET 中只有格式/高度的尾部空行）。
                // 不应因 Calamine 的 used-range 截断而丢弃这些行的版式信息。
                if (px - 24.0).abs() > 1.0 && r < 1_048_576 {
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

                if let Some(error_formula) = sheet
                    .formulas
                    .get(&(r, c))
                    .filter(|formula| is_error_literal_formula(formula))
                {
                    let error_value = error_formula.trim().trim_start_matches('=');
                    ws.write_with_format(r as u32, c as u16, error_value, fmt)
                        .map_err(|e| format!("写入 Excel 错误值失败: {e}"))?;
                    continue;
                }

                if let Some(formula_str) = sheet
                    .formulas
                    .get(&(r, c))
                    .filter(|f| !is_error_literal_formula(f))
                {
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
            if is_error_literal_formula(formula_str) {
                // 公式坐标可能超出 Calamine 返回的 used range；即使 rows 中没有该单元格，
                // 也必须创建 XML 错误单元格，后续才能恢复为 t="e"。
                let in_rows = sheet.rows.get(r).and_then(|row| row.get(c)).is_some();
                if !in_rows {
                    if r >= 1_048_576 || c >= 16_384 {
                        return Err(format!("工作表 [{}] 的错误公式坐标超出 XLSX 行列上限", sheet.name));
                    }
                    let fmt = compiled_formats.first().unwrap_or(&fallback_format);
                    let error_value = formula_str.trim().trim_start_matches('=');
                    ws.write_with_format(r as u32, c as u16, error_value, fmt)
                        .map_err(|e| format!("写入范围外 Excel 错误值失败: {e}"))?;
                }
                continue;
            }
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

            if let Some(formula_str) = sheet
                .formulas
                .get(&(m.r0, m.c0))
                .filter(|f| !is_error_literal_formula(f))
            {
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
        // Excel 保留名称不能通过 rust_xlsxwriter::define_name() 写入；
        // 这些名称在工作簿保存后以 OOXML definedName 节点恢复。
        let canonical_name = canonical_defined_name(&defined_name.name);
        let normalized_formula = normalize_defined_name_formula(&defined_name.formula);
        if canonical_name.starts_with("_xlnm.") {
            continue;
        }
        if canonical_name.trim().is_empty() || normalized_formula.trim().is_empty() {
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
            format!("'{}'!{}", sheet_name.replace('\'', "''"), canonical_name)
        } else {
            canonical_name.clone()
        };
        let formula = if normalized_formula.starts_with('=') {
            normalized_formula
        } else {
            format!("={normalized_formula}")
        };
        out_wb
            .define_name(scoped_name, &formula)
            .map_err(|e| format!("写入命名区域 [{}] 失败: {e}", canonical_name))?;
    }

    // 1. 写入临时文件
    out_wb
        .save(&tmp_path)
        .map_err(|e| format!("写入临时文件失败: {e}"))?;

    // 2. 恢复原始行高精度及筛选条件/排序状态，再重读校验临时文件完整性。
    restore_row_height_precision_xml(&tmp_path, layouts, &written_names)?;
    restore_error_formula_values_xml(&tmp_path, wb, &written_names)?;
    restore_formula_string_result_types_xml(&tmp_path, wb, &written_names)?;
    restore_auto_filter_xml(&tmp_path, &wb.sheets)?;
    restore_builtin_defined_names_xml(&tmp_path, &wb.risk_info.defined_names)?;
    restore_defined_name_hidden_xml(&tmp_path, &wb.risk_info.defined_names)?;
    restore_external_workbook_links(&tmp_path, &wb.risk_info.external_workbook_links)?;
    verify_xlsx_package_integrity(&tmp_path)?;
    verify_saved_xlsx(&tmp_path, wb, layouts, &written_names)?;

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

    #[test]
    fn detects_biff_external_and_deleted_sheet_references() {
        let extern_sheets = vec![(0, 0, 0), (12, 4, 4), (0, u16::MAX, u16::MAX)];
        // PtgRef3d + ixti + row + column
        assert!(biff_formula_has_unresolvable_xref(
            &[0x5A, 1, 0, 0, 0, 0, 0],
            &extern_sheets
        ));
        assert!(biff_formula_has_unresolvable_xref(
            &[0x5A, 2, 0, 0, 0, 0, 0],
            &extern_sheets
        ));
        assert!(!biff_formula_has_unresolvable_xref(
            &[0x5A, 0, 0, 0, 0, 0, 0],
            &extern_sheets
        ));
    }

    #[test]
    fn normalizes_unresolvable_biff_external_references() {
        assert_eq!(
            normalize_biff_formula("=#REF!AW19*0.45"),
            ("=#REF!*0.45".to_string(), true)
        );
        assert_eq!(
            normalize_biff_formula("=#REF!A1:B3*2"),
            ("=#REF!*2".to_string(), true)
        );
        assert_eq!(
            normalize_biff_formula("=A1+[PtgNameX]"),
            ("=A1+#REF!".to_string(), true)
        );
        assert_eq!(
            normalize_biff_formula("=IF(A1=\"#REF!A1\",B1,C1)"),
            ("=IF(A1=\"#REF!A1\",B1,C1)".to_string(), false)
        );
        assert_eq!(
            normalize_biff_formula("=#REF!"),
            ("=#REF!".to_string(), false)
        );
        assert_eq!(
            normalize_biff_formula("Unsupported ptg: 1e"),
            ("=#REF!".to_string(), true)
        );
        assert!(is_unsupported_biff_formula("=Unrecognised formula: token 0x1e"));
        assert!(is_unsupported_biff_formula("Unsupported ptg: 1e"));
        assert!(!is_unsupported_biff_formula("=SUM(A1:A3)"));
        assert!(!is_unsupported_biff_formula("=#REF!"));
    }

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
    fn formula_text_cached_result_is_written_as_ooxml_string() {
        let path = temp_test_path("formula_text_cached_result.xlsx");
        let mut sheet = SheetData::default();
        sheet.name = "Sheet1".to_string();
        sheet.rows = vec![vec![CellValue {
            text: "080202001001".to_string(),
            kind: CellKind::Text,
            ..CellValue::default()
        }]];
        sheet.col_count = 1;
        sheet.formulas.insert((0, 0), "=A2".to_string());
        let workbook = WorkbookData {
            file_name: "formula_text_cached_result.et".to_string(),
            source_format: SourceFormat::EtOle2,
            risk_info: WorkbookRiskInfo::default(),
            sheets: vec![sheet],
        };
        let layouts = workbook.sheets.iter().map(SheetLayoutState::from_sheet).collect::<Vec<_>>();
        save_workbook_xlsx_safe(&workbook, &layouts, &path, false).unwrap();
        let file = File::open(&path).unwrap();
        let mut archive = ZipArchive::new(file).unwrap();
        let xml = read_zip_string(&mut archive, "xl/worksheets/sheet1.xml").unwrap();
        let cell_xml = xml
            .split("<c ")
            .find(|part| part.starts_with("r=\"A1\""))
            .and_then(|part| part.split("</c>").next())
            .expect("A1 cell XML must exist");
        assert!(
            cell_xml.contains(" t=\"str\"")
                && cell_xml.contains("<f>A2</f><v>080202001001</v>"),
            "text formula result must be stored as OOXML t=\"str\": {cell_xml}"
        );
        let reopened = load_spreadsheet(&path).unwrap();
        let cell = &reopened.sheets[0].rows[0][0];
        assert_eq!(cell.kind, CellKind::Text);
        assert_eq!(cell.text, "080202001001");
        assert_eq!(reopened.sheets[0].formulas.get(&(0, 0)).map(String::as_str), Some("=A2"));
        let _ = std::fs::remove_file(path);
    }

    #[test]
    fn error_literal_formula_roundtrips_as_native_excel_error_cell() {
        let path = temp_test_path("error_literal_formula.xlsx");
        let mut sheet = SheetData::default();
        sheet.name = "Sheet1".to_string();
        sheet.rows = vec![vec![CellValue {
            text: "#REF!".to_string(),
            kind: CellKind::Error,
            ..CellValue::default()
        }]];
        sheet.col_count = 1;
        sheet.formulas.insert((0, 0), "=#REF!".to_string());
        let workbook = WorkbookData {
            file_name: "error_literal_formula.et".to_string(),
            source_format: SourceFormat::EtOle2,
            risk_info: WorkbookRiskInfo::default(),
            sheets: vec![sheet],
        };
        let layouts = workbook.sheets.iter()
            .map(SheetLayoutState::from_sheet)
            .collect::<Vec<_>>();

        save_workbook_xlsx_safe(&workbook, &layouts, &path, false)
            .expect("error literal formula must be preserved as an Excel error cell");

        let file = File::open(&path).unwrap();
        let mut archive = ZipArchive::new(file).unwrap();
        let xml = read_zip_string(&mut archive, "xl/worksheets/sheet1.xml")
            .expect("worksheet XML must exist");
        assert!(xml.contains("r=\"A1\"") && xml.contains("t=\"e\"") && xml.contains("<v>#REF!</v>"),
            "error literal must be represented as an OOXML error cell: {xml}");

        let reopened = load_spreadsheet(&path).unwrap();
        assert_eq!(reopened.sheets[0].rows[0][0].kind, CellKind::Error);
        assert_eq!(reopened.sheets[0].rows[0][0].text, "#REF!");
        assert!(!reopened.sheets[0].formulas.contains_key(&(0, 0)),
            "an invalid formula literal must not be reintroduced as a formula");
        let _ = std::fs::remove_file(&path);
    }

    #[test]
    fn preserves_row_height_metadata_beyond_used_cell_range() {
        let path = temp_test_path("tail_row_height.xlsx");
        let mut sheet = SheetData::default();
        sheet.name = "Sheet1".to_string();
        sheet.rows = vec![vec![CellValue::infer_from_text("data".to_string())]];
        sheet.col_count = 1;
        // 20.0px / 20.2px are close to the XLSX writer's 15pt default and
        // were previously omitted from sheetData even though BIFF stores them explicitly.
        sheet.row_heights_hint.insert(10, 20.0);
        sheet.row_heights_hint.insert(12, 20.2);
        let workbook = WorkbookData {
            file_name: "tail_row_height.et".to_string(),
            source_format: SourceFormat::EtOle2,
            risk_info: WorkbookRiskInfo::default(),
            sheets: vec![sheet],
        };
        let layouts = workbook.sheets.iter().map(SheetLayoutState::from_sheet).collect::<Vec<_>>();

        save_workbook_xlsx_safe(&workbook, &layouts, &path, false).unwrap();
        let reopened = load_spreadsheet(&path).unwrap();
        let actual_10 = reopened.sheets[0].row_heights_hint.get(&10).copied();
        let actual_12 = reopened.sheets[0].row_heights_hint.get(&12).copied();
        assert!(actual_10.is_some_and(|height| (height - 20.0).abs() < 0.1),
            "15pt default-like tail row height was not preserved: {actual_10:?}");
        assert!(actual_12.is_some_and(|height| (height - 20.2).abs() < 0.1),
            "15.15pt default-like tail row height was not preserved: {actual_12:?}");
        let _ = std::fs::remove_file(&path);
    }

    #[test]
    fn row_height_xml_inserts_missing_rows_in_numeric_order() {
        let xml = "<worksheet><sheetData><row r=\"1\"/><row r=\"4\"/></sheetData></worksheet>";
        let heights = [(1usize, 15.0f32), (2, 22.5), (3, 30.0)]
            .into_iter()
            .collect::<HashMap<_, _>>();
        let patched = patch_row_height_xml(xml, &heights).unwrap();
        let row1 = patched.find("<row r=\"1\"").unwrap();
        let row2 = patched.find("<row r=\"2\"").unwrap();
        let row3 = patched.find("<row r=\"3\"").unwrap();
        let row4 = patched.find("<row r=\"4\"").unwrap();
        assert!(row1 < row2 && row2 < row3 && row3 < row4, "row order changed: {patched}");
        assert!(patched.contains("<row r=\"2\" ht=\"15.0000\" customHeight=\"1\"/>"));
        assert!(patched.contains("<row r=\"3\" ht=\"22.5000\" customHeight=\"1\"/>"));
        assert!(patched.contains("<row r=\"4\" ht=\"30.0000\" customHeight=\"1\"/>"));
    }

    #[test]
    fn fractional_biff_row_height_is_preserved_exactly_in_xlsx_xml() {
        let path = temp_test_path("fractional_row_height_roundtrip.xlsx");
        let mut sheet = SheetData::default();
        sheet.name = "Sheet1".to_string();
        sheet.rows = vec![vec![CellValue::infer_from_text("data".to_string())]];
        sheet.col_count = 1;
        // BIFF 444 twips = 22.2 pt = 29.6 px；不能被量化成 22.5 pt。
        sheet.row_heights_hint.insert(0, 29.6);
        let workbook = WorkbookData {
            file_name: "fractional_row_height.et".to_string(),
            source_format: SourceFormat::EtOle2,
            risk_info: WorkbookRiskInfo::default(),
            sheets: vec![sheet],
        };
        let layouts = workbook.sheets.iter()
            .map(SheetLayoutState::from_sheet)
            .collect::<Vec<_>>();

        save_workbook_xlsx_safe(&workbook, &layouts, &path, false)
            .expect("fractional row height must survive XLSX export");

        let file = File::open(&path).unwrap();
        let mut archive = ZipArchive::new(file).unwrap();
        let xml = read_zip_string(&mut archive, "xl/worksheets/sheet1.xml")
            .expect("worksheet XML must exist");
        assert!(
            xml.contains("ht=\"22.2000\""),
            "fractional row height was quantized instead of preserved: {xml}"
        );
        let _ = std::fs::remove_file(path);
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
    fn xlsx_non_empty_alignment_elements_are_parsed() {
        let xml = r#"<styleSheet>
            <fonts count="1"><font><name val="Arial"/></font></fonts>
            <fills count="1"><fill><patternFill patternType="none"/></fill></fills>
            <borders count="1"><border/></borders>
            <cellXfs count="1">
                <xf fontId="0" fillId="0" borderId="0" numFmtId="0">
                    <alignment horizontal="right" vertical="bottom" wrapText="1"></alignment>
                </xf>
            </cellXfs>
        </styleSheet>"#;
        let styles = parse_styles_xml(xml, &[]);
        assert_eq!(styles.len(), 1);
        assert_eq!(styles[0].h_align, HAlign::Right);
        assert_eq!(styles[0].v_align, VAlign::Bottom);
        assert!(styles[0].wrap_text);
    }

    #[test]
    fn xlsx_font_underline_is_parsed_and_preserved_in_cell_style() {
        let xml = r#"<styleSheet>
            <fonts count="2">
                <font><name val="宋体"/><sz val="11"/><u/><strike/></font>
                <font><name val="Arial"/><sz val="11"/><u val="none"/></font>
            </fonts>
            <fills count="1"><fill><patternFill patternType="none"/></fill></fills>
            <borders count="1"><border/></borders>
            <cellXfs count="2">
                <xf fontId="0" fillId="0" borderId="0" numFmtId="0"><alignment textRotation="45" indent="2" shrinkToFit="1"/></xf>
                <xf fontId="1" fillId="0" borderId="0" numFmtId="0"/>
            </cellXfs>
        </styleSheet>"#;
        let styles = parse_styles_xml(xml, &[]);
        assert_eq!(styles.len(), 2);
        assert!(styles[0].underline, "single underline must be retained");
        assert!(styles[0].strikeout, "strike-through must be retained");
        assert_eq!(styles[0].font_name.as_deref(), Some("宋体"));
        assert_eq!(styles[0].text_rotation, Some(45));
        assert_eq!(styles[0].indent, 2);
        assert!(styles[0].shrink_to_fit);
        assert!(!styles[1].underline, "explicit underline=none must remain disabled");
        assert_eq!(styles[1].font_name.as_deref(), Some("Arial"));
        let format = build_xlsx_format(&styles[0]);
        let path = temp_test_path("font_underline_roundtrip.xlsx");
        let mut workbook = Workbook::new();
        workbook
            .add_worksheet()
            .write_string_with_format(0, 0, "underlined", &format)
            .unwrap();
        workbook.save(&path).unwrap();

        let file = File::open(&path).unwrap();
        let mut archive = ZipArchive::new(file).unwrap();
        let mut exported_xml = String::new();
        archive
            .by_name("xl/styles.xml")
            .unwrap()
            .read_to_string(&mut exported_xml)
            .unwrap();
        let exported_styles = parse_styles_xml(&exported_xml, &[]);
        assert!(
            exported_styles.iter().any(|style| {
                style.underline
                    && style.strikeout
                    && style.font_name.as_deref() == Some("宋体")
                    && style.text_rotation == Some(45)
                    && style.indent == 2
                    && style.shrink_to_fit
            }),
            "XLSX writer must emit font name, underline, strike-through and alignment formatting"
        );
        let _ = std::fs::remove_file(path);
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
    fn xlsx_zero_padded_numeric_cells_keep_numeric_storage_semantics() {
        let path = temp_test_path("zero_padded_numeric.xlsx");
        let mut workbook = Workbook::new();
        let format = Format::new().set_num_format("000000000000");
        workbook.add_worksheet()
            .write_with_format(0, 0, 80202001001.0, &format)
            .unwrap();
        workbook.save(&path).unwrap();

        let loaded = load_spreadsheet(&path).unwrap();
        let cell = &loaded.sheets[0].rows[0][0];
        assert_eq!(cell.kind, CellKind::Number);
        assert_eq!(cell.text, "80202001001");
        assert_eq!(
            loaded.sheets[0].style_of(cell.style_idx).num_fmt.as_deref(),
            Some("000000000000")
        );
        let _ = std::fs::remove_file(path);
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
    fn defined_name_hidden_attribute_survives_read_save_and_reopen() {
        let source = temp_test_path("defined_name_hidden_source.xlsx");
        let target = temp_test_path("defined_name_hidden_roundtrip.xlsx");
        let mut source_wb = Workbook::new();
        source_wb.add_worksheet().set_name("Data").unwrap();
        source_wb.define_name("VisibleRate", "=0.05").unwrap();
        source_wb.define_name("HiddenRate", "=0.08").unwrap();
        source_wb.save(&source).unwrap();

        restore_defined_name_hidden_xml(&source, &[DefinedName {
            name: "HiddenRate".to_string(),
            formula: "0.08".to_string(),
            local_sheet_id: None,
            hidden: true,
        }]).unwrap();
        let loaded = load_spreadsheet(&source).unwrap();
        assert!(loaded.risk_info.defined_names.iter().any(|name| {
            name.name == "HiddenRate" && name.hidden && name.formula == "0.08"
        }));

        let layouts = vec![SheetLayoutState::from_sheet(&loaded.sheets[0])];
        save_workbook_xlsx_safe(&loaded, &layouts, &target, false).unwrap();

        let reopened = load_spreadsheet(&target).unwrap();
        assert!(reopened.risk_info.defined_names.iter().any(|name| {
            name.name == "HiddenRate" && name.hidden && name.formula == "0.08"
        }));
        assert!(reopened.risk_info.defined_names.iter().any(|name| {
            name.name == "VisibleRate" && !name.hidden && name.formula == "0.05"
        }));
        assert!(!reopened.risk_info.loss_warnings(SourceFormat::Xlsx)
            .iter().any(|warning| warning.contains("hidden 标记")));

        let _ = std::fs::remove_file(&source);
        let _ = std::fs::remove_file(&target);
    }


    #[test]
    fn xlsx_package_integrity_checks_relationship_targets_and_xml() {
        let valid = temp_test_path("package_integrity_valid.xlsx");
        let mut workbook = Workbook::new();
        workbook.add_worksheet().write_string(0, 0, "valid").unwrap();
        workbook.save(&valid).unwrap();
        verify_xlsx_package_integrity(&valid).unwrap();

        let invalid = temp_test_path("package_integrity_broken_relationship.xlsx");
        let file = File::create(&invalid).unwrap();
        let mut zip = ZipWriter::new(file);
        zip.start_file("[Content_Types].xml", SimpleFileOptions::default()).unwrap();
        zip.write_all(br#"<?xml version="1.0" encoding="UTF-8"?><Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/></Types>"#).unwrap();
        zip.start_file("_rels/.rels", SimpleFileOptions::default()).unwrap();
        zip.write_all(br#"<?xml version="1.0" encoding="UTF-8"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="urn:test" Target="missing.xml"/></Relationships>"#).unwrap();
        zip.finish().unwrap();
        let error = verify_xlsx_package_integrity(&invalid).unwrap_err();
        assert!(error.contains("关系目标部件不存在"), "{error}");

        let _ = std::fs::remove_file(valid);
        let _ = std::fs::remove_file(invalid);
    }



    #[test]
    fn biff_supbook_parses_external_workbook_path_and_sheet_names() {
        let mut payload = Vec::new();
        payload.extend_from_slice(&1u16.to_le_bytes()); // one external sheet
        payload.extend_from_slice(&9u16.to_le_bytes()); // "Book.xlsx"
        payload.push(0); // compressed Unicode
        payload.extend_from_slice(b"Book.xlsx");
        payload.extend_from_slice(&6u16.to_le_bytes()); // sheet name length
        payload.push(0);
        payload.extend_from_slice(b"Sheet1");

        let link = parse_biff_supbook(&payload, 1).unwrap();
        assert_eq!(link.supbook_index, Some(1));
        assert_eq!(link.target.as_deref(), Some("Book.xlsx"));
        assert_eq!(link.sheet_names, vec!["Sheet1"]);
        assert!(link.defined_names.is_empty());

        let mut internal = Vec::new();
        internal.extend_from_slice(&1u16.to_le_bytes());
        internal.extend_from_slice(&0x0401u16.to_le_bytes());
        internal.extend_from_slice(&[0, 0, 0]);
        assert!(parse_biff_supbook(&internal, 0).is_none());
    }

    #[test]
    fn external_workbook_link_metadata_reads_target_sheets_and_names() {
        let path = temp_test_path("external_link_metadata.xlsx");
        let file = File::create(&path).unwrap();
        let mut zip = ZipWriter::new(file);
        zip.start_file("xl/externalLinks/externalLink1.xml", SimpleFileOptions::default()).unwrap();
        zip.write_all(br#"<?xml version="1.0"?><externalLink><externalBook><sheetNames><sheetName val="Summary"/><sheetName val="Rates"/></sheetNames><definedNames><definedName name="TaxRate">Rates!$B$2</definedName></definedNames></externalBook></externalLink>"#).unwrap();
        zip.start_file("xl/externalLinks/_rels/externalLink1.xml.rels", SimpleFileOptions::default()).unwrap();
        zip.write_all(br#"<?xml version="1.0"?><Relationships><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/externalLinkPath" Target="file:///C:/Data/Source.xlsx" TargetMode="External"/></Relationships>"#).unwrap();
        zip.finish().unwrap();

        let file = File::open(&path).unwrap();
        let mut archive = ZipArchive::new(file).unwrap();
        let link = parse_external_workbook_link(&mut archive, "xl/externalLinks/externalLink1.xml").unwrap();
        assert_eq!(link.target.as_deref(), Some("file:///C:/Data/Source.xlsx"));
        assert_eq!(link.sheet_names, vec!["Summary", "Rates"]);
        assert_eq!(link.defined_names.len(), 1);
        assert_eq!(link.defined_names[0].name, "TaxRate");
        assert_eq!(link.defined_names[0].formula, "Rates!$B$2");

        let _ = std::fs::remove_file(path);
    }

    #[test]
    fn external_workbook_link_raw_parts_survive_safe_xlsx_export() {
        let path = temp_test_path("external_link_raw_roundtrip.xlsx");
        let mut generated = Workbook::new();
        generated.add_worksheet().write_string(0, 0, "value").unwrap();
        generated.save(&path).unwrap();

        let raw_xml = br#"<?xml version="1.0"?><externalLink xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"><externalBook r:id="rId1"><sheetNames><sheetName val="Summary"/></sheetNames><definedNames><definedName name="TaxRate">Summary!$B$2</definedName></definedNames></externalBook></externalLink>"#.to_vec();
        let raw_rels = br#"<?xml version="1.0"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/externalLinkPath" Target="file:///C:/Data/Source.xlsx" TargetMode="External"/></Relationships>"#.to_vec();
        let link = ExternalWorkbookLink {
            supbook_index: None,
            target: Some("file:///C:/Data/Source.xlsx".to_string()),
            sheet_names: vec!["Summary".to_string()],
            defined_names: vec![crate::model::ExternalWorkbookDefinedName {
                name: "TaxRate".to_string(),
                formula: "Summary!$B$2".to_string(),
            }],
            ooxml_part_path: Some("xl/externalLinks/externalLink1.xml".to_string()),
            ooxml_xml: Some(raw_xml.clone()),
            ooxml_rels_xml: Some(raw_rels.clone()),
        };

        restore_external_workbook_links(&path, &[link]).unwrap();
        verify_xlsx_package_integrity(&path).unwrap();

        let file = File::open(&path).unwrap();
        let mut archive = ZipArchive::new(file).unwrap();
        let mut exported_xml = Vec::new();
        archive.by_name("xl/externalLinks/externalLink1.xml").unwrap().read_to_end(&mut exported_xml).unwrap();
        assert_eq!(exported_xml, raw_xml);
        let mut exported_rels = Vec::new();
        archive.by_name("xl/externalLinks/_rels/externalLink1.xml.rels").unwrap().read_to_end(&mut exported_rels).unwrap();
        assert_eq!(exported_rels, raw_rels);

        let mut workbook_xml = String::new();
        archive.by_name("xl/workbook.xml").unwrap().read_to_string(&mut workbook_xml).unwrap();
        assert!(workbook_xml.contains("<externalReferences><externalReference r:id=\"rIdWpsExternal1\"/></externalReferences>"));
        let mut workbook_rels = String::new();
        archive.by_name("xl/_rels/workbook.xml.rels").unwrap().read_to_string(&mut workbook_rels).unwrap();
        assert!(workbook_rels.contains("relationships/externalLink"));
        assert!(workbook_rels.contains("Target=\"externalLinks/externalLink1.xml\""));
        let mut content_types = String::new();
        archive.by_name("[Content_Types].xml").unwrap().read_to_string(&mut content_types).unwrap();
        assert!(content_types.contains("/xl/externalLinks/externalLink1.xml"));
        drop(archive);

        let reopened = load_spreadsheet(&path).unwrap();
        assert!(reopened.risk_info.external_workbook_links.iter().any(|item| {
            item.target.as_deref() == Some("file:///C:/Data/Source.xlsx")
                && item.sheet_names == vec!["Summary".to_string()]
                && item.ooxml_xml.as_deref() == Some(raw_xml.as_slice())
        }));
        let _ = std::fs::remove_file(path);
    }

    #[test]
    fn external_workbook_link_without_relationship_is_rejected() {
        let path = temp_test_path("external_link_missing_relationship.xlsx");
        let file = File::create(&path).unwrap();
        let mut zip = ZipWriter::new(file);
        zip.start_file("xl/externalLinks/externalLink1.xml", SimpleFileOptions::default()).unwrap();
        zip.write_all(br#"<?xml version="1.0"?><externalLink><externalBook><sheetNames><sheetName val="Sheet1"/></sheetNames></externalBook></externalLink>"#).unwrap();
        zip.finish().unwrap();

        let file = File::open(&path).unwrap();
        let mut archive = ZipArchive::new(file).unwrap();
        assert!(parse_external_workbook_link(&mut archive, "xl/externalLinks/externalLink1.xml").is_none());
        let _ = std::fs::remove_file(path);
    }

    #[test]
    fn safe_export_preserves_ooxml_builtin_defined_name_names_and_scope() {
        let target = temp_test_path("builtin_defined_names_roundtrip.xlsx");
        let workbook = WorkbookData {
            file_name: "builtin.et".to_string(),
            source_format: SourceFormat::EtOle2,
            risk_info: WorkbookRiskInfo {
                defined_names_count: 2,
                defined_names: vec![
                    DefinedName {
                        name: "_xlnm.Print_Area".to_string(),
                        formula: "'Data'!$A$1:$D$20".to_string(),
                        local_sheet_id: Some(0),
                        hidden: true,
                    },
                    DefinedName {
                        name: "_xlnm._FilterDatabase".to_string(),
                        formula: "'Data'!$A$1:$D$20".to_string(),
                        local_sheet_id: Some(0),
                        hidden: true,
                    },
                ],
                ..Default::default()
            },
            sheets: vec![SheetData {
                name: "Data".to_string(),
                rows: vec![vec![CellValue::infer_from_text("value".to_string())]],
                col_count: 1,
                ..Default::default()
            }],
        };
        let layouts = vec![SheetLayoutState::from_sheet(&workbook.sheets[0])];
        save_workbook_xlsx_safe(&workbook, &layouts, &target, false).unwrap();

        let mut archive = ZipArchive::new(File::open(&target).unwrap()).unwrap();
        let meta = parse_workbook_xml_meta(&mut archive);
        assert_eq!(meta.defined_names.len(), 2);
        for name in [
            "_xlnm.Print_Area",
            "_xlnm._FilterDatabase",
        ] {
            assert!(meta.defined_names.iter().any(|item| {
                item.name == name
                    && item.local_sheet_id == Some(0)
                    && item.hidden
                    && item.formula == "'Data'!$A$1:$D$20"
            }), "missing or changed built-in name: {name}");
        }
        let _ = std::fs::remove_file(target);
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
        font[2..4].copy_from_slice(&0x000Au16.to_le_bytes()); // italic + strikeout
        font[4..6].copy_from_slice(&2u16.to_le_bytes()); // red font
        font[6..8].copy_from_slice(&700u16.to_le_bytes()); // bold
        font[14] = 2; // font name character count
        font[15] = 1; // UTF-16LE
        font.extend_from_slice(&('宋' as u16).to_le_bytes());
        font.extend_from_slice(&('体' as u16).to_le_bytes());
        append_record(&mut stream, 0x0031, &font);

        let mut xf = vec![0; 20];
        xf[0..2].copy_from_slice(&0u16.to_le_bytes()); // font index
        xf[2..4].copy_from_slice(&14u16.to_le_bytes()); // date format
        xf[6] = 0x1A; // centered, wrapped, vertically centered
        xf[7] = 45; // text rotation
        xf[8] = 0x15; // indent 5 + shrink-to-fit
        let border1 = 1u32 | (1 << 8) | (1 << 12) | (3 << 16);
        xf[10..14].copy_from_slice(&border1.to_le_bytes());
        let border2 = 3u32 | (3 << 7) | (1 << 26); // top/bottom red, solid fill
        xf[14..18].copy_from_slice(&border2.to_le_bytes());
        xf[18..20].copy_from_slice(&5u16.to_le_bytes()); // yellow fill
        append_record(&mut stream, 0x00E0, &xf);

        // EXTERNSHEET：第 2 项引用外部工作簿，即使 iTabFirst 与本工作表索引相同也不能误映射为本地表。
        let mut extern_sheet = Vec::new();
        extern_sheet.extend_from_slice(&2u16.to_le_bytes());
        extern_sheet.extend_from_slice(&[0, 0, 0, 0, 0, 0]); // local workbook / first sheet
        extern_sheet.extend_from_slice(&1u16.to_le_bytes()); // external SUPBOOK
        extern_sheet.extend_from_slice(&0u16.to_le_bytes());
        extern_sheet.extend_from_slice(&0u16.to_le_bytes());
        append_record(&mut stream, 0x0017, &extern_sheet);

        // NAME：工作表级且隐藏的名称，localSheetId 在 BIFF 中从 1 开始。
        let mut defined_name = vec![0; 27];
        defined_name[0..2].copy_from_slice(&0x0021u16.to_le_bytes()); // hidden + built-in
        defined_name[3] = 1; // one-character built-in name code
        defined_name[4..6].copy_from_slice(&11u16.to_le_bytes()); // PtgArea3d formula length
        defined_name[8..10].copy_from_slice(&1u16.to_le_bytes()); // local sheet 0
        defined_name[14] = 0; // compressed string
        defined_name[15] = 0x0D; // _FilterDatabase
        defined_name[16] = 0x3B; // PtgArea3d
        defined_name[17..19].copy_from_slice(&0u16.to_le_bytes()); // internal XTI
        defined_name[19..21].copy_from_slice(&2u16.to_le_bytes()); // first row
        defined_name[21..23].copy_from_slice(&10u16.to_le_bytes()); // last row
        defined_name[23..25].copy_from_slice(&0u16.to_le_bytes()); // first column
        defined_name[25..27].copy_from_slice(&3u16.to_le_bytes()); // last column
        append_record(&mut stream, 0x0018, &defined_name);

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

        let mut pane = vec![0; 10];
        pane[0..2].copy_from_slice(&1u16.to_le_bytes()); // freeze one column
        pane[2..4].copy_from_slice(&2u16.to_le_bytes()); // freeze two rows
        pane[9] = 0; // frozen pane
        append_record(&mut stream, 0x0041, &pane);

        let mut row_info = vec![0; 16];
        row_info[0..2].copy_from_slice(&2u16.to_le_bytes());
        row_info[2..4].copy_from_slice(&0u16.to_le_bytes()); // first column
        row_info[4..6].copy_from_slice(&4u16.to_le_bytes()); // last column, exclusive
        row_info[6..8].copy_from_slice(&360u16.to_le_bytes()); // 18 pt
        row_info[14..16].copy_from_slice(&0u16.to_le_bytes()); // default row XF
        row_info[12..14].copy_from_slice(&0x0002u16.to_le_bytes()); // zero-height/hidden
        append_record(&mut stream, 0x0208, &row_info);

        let mut col_info = vec![0; 12];
        col_info[0..2].copy_from_slice(&2u16.to_le_bytes());
        col_info[2..4].copy_from_slice(&3u16.to_le_bytes());
        col_info[4..6].copy_from_slice(&2560u16.to_le_bytes()); // 10 characters
        col_info[8..10].copy_from_slice(&1u16.to_le_bytes()); // hidden
        append_record(&mut stream, 0x007D, &col_info);

        let mut rk = vec![0; 10];
        rk[0..2].copy_from_slice(&0u16.to_le_bytes());
        rk[2..4].copy_from_slice(&2u16.to_le_bytes());
        rk[4..6].copy_from_slice(&0u16.to_le_bytes());
        append_record(&mut stream, 0x027E, &rk);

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

        // 三个单元格共用一个相对引用公式，验证 BIFF PtgExp/SHRFMLA 展开。
        for row in 0u16..3 {
            let mut formula = vec![0; 22];
            formula[0..2].copy_from_slice(&row.to_le_bytes());
            formula[2..4].copy_from_slice(&1u16.to_le_bytes());
            formula[20..22].copy_from_slice(&5u16.to_le_bytes());
            formula.push(0x01); // PtgExp
            formula.extend_from_slice(&0u16.to_le_bytes()); // shared formula anchor row
            formula.extend_from_slice(&1u16.to_le_bytes()); // shared formula anchor column
            append_record(&mut stream, 0x0006, &formula);
        }
        let mut shared_formula = Vec::new();
        shared_formula.extend_from_slice(&0u16.to_le_bytes()); // first row
        shared_formula.extend_from_slice(&2u16.to_le_bytes()); // last row
        shared_formula.push(1); // first column
        shared_formula.push(1); // last column
        shared_formula.extend_from_slice(&[0, 0]); // reserved / cUse
        shared_formula.extend_from_slice(&11u16.to_le_bytes()); // formula token bytes
        shared_formula.extend_from_slice(&[
            0x4C, 0, 0, 0xFF, 0xC0, // PtgRefN: previous column, same row
            0x4C, 0, 0, 0x00, 0xC0, // PtgRefN: same column and row
            0x05, // multiply
        ]);
        append_record(&mut stream, 0x04BC, &shared_formula);

        let mut external_formula = vec![0; 22];
        external_formula[0..2].copy_from_slice(&3u16.to_le_bytes());
        external_formula[2..4].copy_from_slice(&1u16.to_le_bytes());
        external_formula[20..22].copy_from_slice(&7u16.to_le_bytes());
        external_formula.extend_from_slice(&[0x5A, 1, 0, 0, 0, 0, 0]); // external PtgRef3d
        append_record(&mut stream, 0x0006, &external_formula);
        append_record(&mut stream, 0x000A, &[]);
        stream
    }

    #[test]
    fn parses_biff8_font_fill_border_alignment_and_cell_xfs() {
        let stream = synthetic_biff8_stream();
        let parsed = parse_biff8_style_data(&stream).expect("synthetic BIFF8 style stream");
        assert_eq!(parsed.cells_by_sheet["S"].get(&(0, 0)), Some(&0));
        assert_eq!(parsed.cells_by_sheet["S"].get(&(0, 1)), Some(&0));
        assert_eq!(parsed.cells_by_sheet["S"].get(&(0, 2)), Some(&0));
        assert_eq!(parsed.row_heights_by_sheet["S"].get(&2), Some(&24.0));
        assert_eq!(parsed.col_widths_by_sheet["S"].get(&2), Some(&86.0));
        assert!(parsed.hidden_cols_by_sheet["S"].contains(&2));
        assert!(parsed.hidden_rows_by_sheet["S"].contains(&2));
        assert_eq!(parsed.freeze_panes_by_sheet.get("S"), Some(&(2, 1)));
        assert_eq!(parsed.extern_sheet_refs, vec![(0, 0, 0), (1, 0, 0)]);
        assert!(parsed.has_external_supbooks);
        assert_eq!(
            parsed.auto_filter_ranges_by_sheet.get("S"),
            Some(&AutoFilterRange { r0: 2, c0: 0, r1: 10, c1: 3 })
        );
        assert_eq!(
            parsed.defined_name_scopes,
            vec![(Some(0), true, Some("_xlnm._FilterDatabase".to_string()))]
        );
        assert_eq!(parsed.defined_name_record_count, 1);
        assert_eq!(parsed.defined_names.len(), 1);
        assert_eq!(parsed.defined_names[0].name, "_xlnm._FilterDatabase");
        assert_eq!(parsed.defined_names[0].formula, "'S'!$A$3:$D$11");

        let style_idx = parsed.xf_to_style_idx[0] as usize;
        let style = &parsed.styles[style_idx];
        assert!(style.bold);
        assert!(style.italic);
        assert!(style.strikeout);
        assert_eq!(style.font_name.as_deref(), Some("宋体"));
        assert_eq!(style.text_rotation, Some(45));
        assert_eq!(style.indent, 5);
        assert!(style.shrink_to_fit);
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
    fn biff_defined_names_preserve_relative_and_absolute_reference_flags() {
        let sheets = [("Sheet1".to_string(), 0usize)];
        let external_sheets = [(0u16, 0u16, 0u16)];
        let supbooks = vec![None];

        // B$6：列相对、行绝对。
        let relative_column = [0x24, 5, 0, 0x01, 0x40];
        assert_eq!(
            biff_defined_name_formula(&relative_column, None, &external_sheets, &supbooks, &sheets),
            Some(("B$6".to_string(), false))
        );

        // $B6：列绝对、行相对。
        let relative_row = [0x24, 5, 0, 0x01, 0x80];
        assert_eq!(
            biff_defined_name_formula(&relative_row, None, &external_sheets, &supbooks, &sheets),
            Some(("$B6".to_string(), false))
        );

        // B6：行列均相对。
        let both_relative = [0x24, 5, 0, 0x01, 0xC0];
        assert_eq!(
            biff_defined_name_formula(&both_relative, None, &external_sheets, &supbooks, &sheets),
            Some(("B6".to_string(), false))
        );
    }

    #[test]
    fn biff_name_formula_resolves_external_workbook_from_supbook() {
        let tokens = [
            0x3B, 0x01, 0x00, // PtgArea3d, XTI 1
            0x00, 0x00, 0x09, 0x00, 0x00, 0x00, 0x03, 0x00,
        ];
        let external_sheets = [(0u16, 0u16, 0u16), (1u16, 0u16, 0u16)];
        let sheets = [("S".to_string(), 0usize)];
        let supbooks = vec![
            None,
            Some(ExternalWorkbookLink {
                supbook_index: Some(1),
                target: Some("Book.xlsx".to_string()),
                sheet_names: vec!["Sheet1".to_string()],
                defined_names: Vec::new(),
                ooxml_part_path: None,
                ooxml_xml: None,
                ooxml_rels_xml: None,
            }),
        ];
        assert_eq!(
            biff_defined_name_formula(&tokens, Some(0), &external_sheets, &supbooks, &sheets),
            Some(("'[Book.xlsx]Sheet1'!$A$1:$D$10".to_string(), false))
        );
        let ref_tokens = [0x3A, 0x01, 0x00, 0x00, 0x00, 0x01, 0x00];
        assert_eq!(
            biff_defined_name_formula(&ref_tokens, Some(0), &external_sheets, &supbooks, &sheets),
            Some(("'[Book.xlsx]Sheet1'!$B$1".to_string(), false))
        );
        assert_eq!(
            biff_defined_name_formula(&tokens, Some(0), &external_sheets, &[], &sheets),
            Some(("#REF!".to_string(), true))
        );
    }

    #[test]
    fn decodes_biff8_builtin_filter_database_area_reference() {
        let tokens = [
            0x3B, 0x00, 0x00, // PtgArea3d, XTI 0
            0x04, 0x00, // first row (zero-based)
            0x09, 0x00, // last row
            0x01, 0x00, // first column
            0x05, 0x00, // last column
        ];
        let external_sheets = [(0u16, 0u16, 0u16)];
        let sheets = [("明细".to_string(), 0usize)];
        assert_eq!(
            biff_builtin_filter_range(&tokens, &external_sheets, &sheets),
            Some(("明细".to_string(), AutoFilterRange { r0: 4, c0: 1, r1: 9, c1: 5 }))
        );
        let external = [(1u16, 0u16, 0u16)];
        assert!(biff_builtin_filter_range(&tokens, &external, &sheets).is_none());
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
    fn expands_biff_shared_formulas_with_relative_references() {
        let path = std::env::temp_dir().join(format!(
            "wps_sheet_viewer_shared_formula_{}.et",
            std::process::id()
        ));
        let _ = std::fs::remove_file(&path);
        {
            let mut compound = cfb::create(&path).unwrap();
            let mut stream = compound.create_stream("/Workbook").unwrap();
            stream.write_all(&synthetic_biff8_stream()).unwrap();
        }
        let loaded = load_spreadsheet(&path).unwrap();
        assert_eq!(loaded.sheets[0].formulas.get(&(0, 1)).map(String::as_str), Some("=A1*B1"));
        assert_eq!(loaded.sheets[0].formulas.get(&(1, 1)).map(String::as_str), Some("=A2*B2"));
        assert_eq!(loaded.sheets[0].formulas.get(&(2, 1)).map(String::as_str), Some("=A3*B3"));
        let _ = std::fs::remove_file(&path);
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

        let mut workbook = WorkbookData {
            file_name: "synthetic.et".to_string(),
            source_format: SourceFormat::EtOle2,
            risk_info: WorkbookRiskInfo {
                defined_names_count: 1,
                defined_names: vec![DefinedName {
                    name: "LocalName".to_string(),
                    formula: "S!$A$1".to_string(),
                    ..Default::default()
                }],
                ..Default::default()
            },
            sheets: vec![SheetData {
                name: "S".to_string(),
                rows: vec![vec![CellValue::default()]],
                col_count: 4,
                ..Default::default()
            }],
        };
        assert!(apply_ole2_biff_styles(&path, &mut workbook));
        assert_eq!(workbook.risk_info.defined_names[0].name, "_xlnm._FilterDatabase");
        assert_eq!(workbook.risk_info.defined_names[0].local_sheet_id, Some(0));
        assert!(workbook.risk_info.defined_names[0].hidden);
        assert_eq!(workbook.risk_info.defined_names[0].formula, "$A$1");
        assert_eq!(workbook.sheets[0].row_heights_hint.get(&2), Some(&24.0));
        assert_eq!(workbook.sheets[0].col_widths_hint.get(&2), Some(&86.0));
        assert_eq!(workbook.sheets[0].freeze_rows_hint, 2);
        assert_eq!(workbook.sheets[0].freeze_cols_hint, 1);
        assert_eq!(
            workbook.sheets[0].auto_filter_range,
            Some(AutoFilterRange { r0: 2, c0: 0, r1: 10, c1: 3 })
        );
        assert!(workbook.sheets[0].hidden_rows_hint.contains(&2));
        assert!(workbook.sheets[0].hidden_cols_hint.contains(&2));
        assert_eq!(workbook.sheets[0].rows[2][0].style_idx, 1);
        assert_eq!(workbook.sheets[0].rows[2][3].style_idx, 1);
        // 外部引用公式无法解码时，优先保留 BIFF 记录里的缓存结果（此夹具缓存为 0），
        // 不写入 #REF! 伪公式。
        assert_eq!(workbook.sheets[0].formulas.get(&(3, 1)).map(String::as_str), None);
        assert_eq!(workbook.sheets[0].rows[3][1].text, "0");
        assert!(workbook.risk_info.has_external_links);

        let _ = std::fs::remove_file(&path);
    }

    #[test]
    fn restores_biff_names_when_calamine_returns_none() {
        let path = std::env::temp_dir().join(format!(
            "wps_sheet_viewer_biff_names_{}.et",
            std::process::id()
        ));
        let _ = std::fs::remove_file(&path);
        {
            let stream_data = synthetic_biff8_stream();
            let mut compound = cfb::create(&path).unwrap();
            let mut stream = compound.create_stream("/Workbook").unwrap();
            stream.write_all(&stream_data).unwrap();
        }
        let mut workbook = WorkbookData {
            file_name: "synthetic.et".to_string(),
            source_format: SourceFormat::EtOle2,
            risk_info: WorkbookRiskInfo::default(),
            sheets: vec![SheetData {
                name: "S".to_string(),
                rows: vec![vec![CellValue::default()]],
                col_count: 4,
                ..Default::default()
            }],
        };
        assert!(apply_ole2_biff_styles(&path, &mut workbook));
        assert_eq!(workbook.risk_info.defined_names_count, 1);
        assert_eq!(workbook.risk_info.defined_names.len(), 1);
        let name = &workbook.risk_info.defined_names[0];
        assert_eq!(name.name, "_xlnm._FilterDatabase");
        assert_eq!(name.formula, "'S'!$A$3:$D$11");
        assert_eq!(name.local_sheet_id, Some(0));
        assert!(name.hidden);
        assert!(workbook.risk_info.notes.iter().any(|note| note.contains("恢复 1 个命名定义")));
        let _ = std::fs::remove_file(&path);
    }


    fn biff_test_temp_path(name: &str) -> PathBuf {
        let ts = std::time::SystemTime::now()
            .duration_since(std::time::UNIX_EPOCH)
            .unwrap()
            .as_nanos();
        std::env::temp_dir().join(format!(
            "wps_biff_builtin_{}_{}_{}",
            std::process::id(),
            ts,
            name
        ))
    }

    fn append_builtin_name_record(stream: &mut Vec<u8>, code: u8, local_sheet: u16, hidden: bool) {
        let mut payload = vec![0u8; 15];
        let flags = 0x0020u16 | if hidden { 0x0001 } else { 0 };
        payload[0..2].copy_from_slice(&flags.to_le_bytes());
        payload[3] = 1; // built-in names use one-byte name codes
        payload[4..6].copy_from_slice(&11u16.to_le_bytes());
        payload[8..10].copy_from_slice(&local_sheet.to_le_bytes());
        payload[14] = 0; // built-in name code is not a Unicode string
        payload.push(code);
        // PtgArea3d: XTI 0, rows 2..10, columns A..D.
        payload.extend_from_slice(&[0x3B, 0, 0, 2, 0, 10, 0, 0, 0, 3, 0]);
        append_record(stream, 0x0018, &payload);
    }

    fn synthetic_biff8_stream_with_builtin_names() -> Vec<u8> {
        let mut stream = synthetic_biff8_stream();

        let mut global_eof = None;
        let mut original_sheet_offset = None;
        let mut pos = 0usize;
        while pos + 4 <= stream.len() {
            let record_id = u16::from_le_bytes([stream[pos], stream[pos + 1]]);
            let record_len = u16::from_le_bytes([stream[pos + 2], stream[pos + 3]]) as usize;
            if record_id == 0x0085 && original_sheet_offset.is_none() {
                original_sheet_offset = Some(u32::from_le_bytes(
                    stream[pos + 4..pos + 8].try_into().unwrap(),
                ) as usize);
            }
            if record_id == 0x000A {
                global_eof = Some(pos);
                break;
            }
            pos += 4 + record_len;
        }
        let insertion = global_eof.expect("BIFF globals EOF");
        let old_sheet_offset = original_sheet_offset.expect("first BOUNDSHEET");
        let original_sheet_len = stream.len() - old_sheet_offset;

        let mut inserted = Vec::new();
        append_builtin_name_record(&mut inserted, 0x06, 1, false); // Print_Area, sheet S
        append_builtin_name_record(&mut inserted, 0x07, 1, true);  // Print_Titles, hidden, sheet S
        append_builtin_name_record(&mut inserted, 0x06, 2, true);  // Print_Area, hidden, sheet T

        let second_sheet_offset = old_sheet_offset + inserted.len() + 14 + original_sheet_len;
        let mut second_boundsheet = Vec::new();
        second_boundsheet.extend_from_slice(&(second_sheet_offset as u32).to_le_bytes());
        second_boundsheet.extend_from_slice(&[0, 0, 1, 1]); // visible worksheet named T
        second_boundsheet.extend_from_slice(&(b'T' as u16).to_le_bytes());
        append_record(&mut inserted, 0x0085, &second_boundsheet);

        stream.splice(insertion..insertion, inserted.iter().copied());

        // The original BOUNDSHEET now points past the inserted global records.
        let mut pos = 0usize;
        let mut boundsheet_index = 0usize;
        while pos + 4 <= stream.len() {
            let record_id = u16::from_le_bytes([stream[pos], stream[pos + 1]]);
            let record_len = u16::from_le_bytes([stream[pos + 2], stream[pos + 3]]) as usize;
            if record_id == 0x0085 {
                let offset = if boundsheet_index == 0 {
                    old_sheet_offset + inserted.len()
                } else {
                    second_sheet_offset
                };
                stream[pos + 4..pos + 8].copy_from_slice(&(offset as u32).to_le_bytes());
                boundsheet_index += 1;
            }
            if record_id == 0x000A {
                break;
            }
            pos += 4 + record_len;
        }

        // A minimal second worksheet stream (BOF + EOF).
        append_record(&mut stream, 0x0809, &[0; 16]);
        append_record(&mut stream, 0x000A, &[]);
        stream
    }

    fn defined_name_snapshot(names: &[DefinedName]) -> Vec<(String, String, Option<usize>, bool)> {
        let mut snapshot: Vec<_> = names
            .iter()
            .map(|name| {
                let canonical_name = canonical_defined_name(&name.name);
                let mut formula = normalize_defined_name_formula(&name.formula);
                // _FilterDatabase 的 localSheetId 已明确作用域，公式可带或不带工作表前缀。
                if canonical_name == "_xlnm._FilterDatabase" {
                    if let Some((_, range)) = formula.rsplit_once('!') {
                        formula = range.to_string();
                    }
                }
                (canonical_name, formula, name.local_sheet_id, name.hidden)
            })
            .collect();
        snapshot.sort();
        snapshot
    }

    #[test]
    fn defined_name_aliases_and_broken_biff_refs_are_excel_safe() {
        assert_eq!(canonical_defined_name("Print_Area"), "_xlnm.Print_Area");
        assert_eq!(canonical_defined_name("Print_Titles"), "_xlnm.Print_Titles");
        assert_eq!(canonical_defined_name("_FilterDatabase"), "_xlnm._FilterDatabase");
        assert_eq!(normalize_defined_name_formula("#REF!#REF!"), "#REF!");
        assert_eq!(normalize_defined_name_formula("封面!#REF!"), "#REF!");
        assert_eq!(
            normalize_defined_name_formula("IF(A1=\"#REF!\",#REF!,0)"),
            "IF(A1=\"#REF!\",#REF!,0)"
        );
    }

    #[test]
    fn biff8_print_area_titles_filter_hidden_and_sheet_scopes_survive_xlsx_roundtrip() {
        let path = biff_test_temp_path("builtin_names_multi_sheet.et");
        let output = biff_test_temp_path("builtin_names_multi_sheet_roundtrip.xlsx");
        let _ = std::fs::remove_file(&path);
        let stream = synthetic_biff8_stream_with_builtin_names();
        {
            let mut compound = cfb::create(&path).unwrap();
            let mut workbook_stream = compound.create_stream("/Workbook").unwrap();
            workbook_stream.write_all(&stream).unwrap();
        }

        let mut workbook = WorkbookData {
            file_name: "builtin_names_multi_sheet.et".to_string(),
            source_format: SourceFormat::EtOle2,
            risk_info: WorkbookRiskInfo::default(),
            sheets: vec![
                SheetData {
                    name: "S".to_string(),
                    rows: vec![vec![CellValue::infer_from_text("header".to_string())]],
                    col_count: 4,
                    ..Default::default()
                },
                SheetData {
                    name: "T".to_string(),
                    rows: vec![vec![CellValue::infer_from_text("header".to_string())]],
                    col_count: 4,
                    ..Default::default()
                },
            ],
        };
        assert!(apply_ole2_biff_styles(&path, &mut workbook));
        let names = &workbook.risk_info.defined_names;
        assert_eq!(names.len(), 4, "one filter name plus three print names");
        for (name, scope, hidden) in [
            ("_xlnm._FilterDatabase", Some(0), true),
            ("_xlnm.Print_Area", Some(0), false),
            ("_xlnm.Print_Titles", Some(0), true),
            ("_xlnm.Print_Area", Some(1), true),
        ] {
            assert_eq!(
                names.iter().filter(|item| {
                    item.name == name && item.local_sheet_id == scope && item.hidden == hidden
                }).count(),
                1,
                "expected exactly one {name} for scope {scope:?} (hidden={hidden})"
            );
        }

        let before = defined_name_snapshot(names);
        let layouts: Vec<_> = workbook.sheets.iter().map(SheetLayoutState::from_sheet).collect();
        save_workbook_xlsx_safe(&workbook, &layouts, &output, false).unwrap();
        let reopened = load_spreadsheet(&output).unwrap();
        let after = defined_name_snapshot(&reopened.risk_info.defined_names);
        assert_eq!(after, before, "BIFF built-in names changed during XLSX save/reopen");

        for key in [
            ("_xlnm._FilterDatabase", Some(0), true),
            ("_xlnm.Print_Area", Some(0), false),
            ("_xlnm.Print_Titles", Some(0), true),
            ("_xlnm.Print_Area", Some(1), true),
        ] {
            assert_eq!(
                reopened.risk_info.defined_names.iter().filter(|item| {
                    item.name == key.0 && item.local_sheet_id == key.1 && item.hidden == key.2
                }).count(),
                1,
                "duplicate or missing built-in name after reopen: {key:?}"
            );
        }

        let _ = std::fs::remove_file(&path);
        let _ = std::fs::remove_file(&output);
    }

    #[test]
    #[ignore = "requires the original WPS ET and its WPS/Excel-converted XLSX fixture"]
    fn real_et_metadata_and_defined_names_match_converted_xlsx_and_survive_roundtrip() {
        let source_path = std::env::var_os("WPS_ET_REGRESSION_SOURCE")
            .expect("set WPS_ET_REGRESSION_SOURCE to the original .et file");
        let expected_xlsx_path = std::env::var_os("WPS_ET_REGRESSION_EXPECTED_XLSX");
        let source = load_spreadsheet(Path::new(&source_path)).expect("load original ET");

        let structure_snapshot = |workbook: &WorkbookData| {
            workbook.sheets.iter().map(|sheet| {
                let mut hidden_rows: Vec<_> = sheet.hidden_rows_hint.iter().copied().collect();
                let mut hidden_cols: Vec<_> = sheet.hidden_cols_hint.iter().copied().collect();
                let layout = SheetLayoutState::from_sheet(sheet);
                let mut row_heights: Vec<_> = layout.row_heights.iter()
                    .enumerate()
                    // 默认 24px 行高不需要写入 XML；只比较有实际版式意义的自定义行高。
                    .filter(|(_, value)| (**value - 24.0).abs() > 1.0)
                    .map(|(idx, value)| (idx, *value))
                    .collect();
                let mut col_widths: Vec<_> = layout.col_widths.iter()
                    .enumerate()
                    .map(|(idx, value)| (idx, *value))
                    .collect();
                hidden_rows.sort_unstable();
                hidden_cols.sort_unstable();
                row_heights.sort_by_key(|(idx, _)| *idx);
                col_widths.sort_by_key(|(idx, _)| *idx);
                let mut merges: Vec<_> = sheet.merges.iter()
                    .map(|m| (m.r0, m.c0, m.r1, m.c1)).collect();
                merges.sort_unstable();
                let filter = sheet.auto_filter_range.map(|r| (r.r0, r.c0, r.r1, r.c1));
                let nonempty = sheet.rows.iter().flatten().filter(|cell| !cell.text.is_empty()).count();
                // BIFF ROW records can extend the in-memory vector with trailing blank rows.
                // Those rows are not part of the logical used range unless they carry cell
                // content/style, formulas, merges, or explicit row metadata. Cell/style and
                // metadata snapshots below verify those meaningful records independently.
                let logical_row_count = sheet.rows.iter().enumerate()
                    .filter_map(|(r, row)| row.iter().any(|cell| {
                        !cell.text.is_empty() || cell.style_idx != 0
                    }).then_some(r + 1))
                    .chain(sheet.formulas.iter()
                        .filter(|(_, formula)| !is_error_literal_formula(formula))
                        .map(|(&(r, _), _)| r + 1))
                    .chain(sheet.merges.iter().map(|merge| merge.r1 + 1))
                    .chain(sheet.row_heights_hint.iter()
                        .filter(|(_, height)| (**height - 24.0).abs() > 1.0)
                        .map(|(r, _)| r + 1))
                    .chain(sheet.hidden_rows_hint.iter().map(|r| r + 1))
                    .max()
                    .unwrap_or(0);
                // OOXML column widths are quantized to 1/256 character units; compare
                // their resulting display widths at pixel precision, not raw f32 values.
                let row_heights = row_heights.into_iter()
                    .map(|(r, height)| (r, (height * 10.0).round() as i32))
                    .collect::<Vec<_>>();
                let col_widths = col_widths.into_iter()
                    .map(|(c, width)| (c, width.round() as i32))
                    .collect::<Vec<_>>();
                // BIFF 自动筛选只携带范围；XLSX 写入器会为同一范围生成最小 autoFilter 节点。
                // 只有 filterColumn / sortState 才代表需要无损比较的额外筛选语义。
                let advanced_auto_filter_xml = sheet.auto_filter_xml.as_ref()
                    .filter(|xml| xml.contains("<filterColumn") || xml.contains("<sortState"))
                    .cloned();
                (
                    sheet.name.clone(),
                    sheet.hidden,
                    (
                        logical_row_count,
                        layout.col_widths.len(),
                        nonempty,
                        sheet.formulas.values()
                            .filter(|formula| !is_error_literal_formula(formula))
                            .count(),
                    ),
                    (merges, filter, advanced_auto_filter_xml),
                    (hidden_rows, hidden_cols),
                    (sheet.freeze_rows_hint, sheet.freeze_cols_hint, row_heights, col_widths),
                )
            }).collect::<Vec<_>>()
        };
        let cell_value_snapshot = |workbook: &WorkbookData| {
            workbook.sheets.iter().map(|sheet| {
                let cells = sheet.rows.iter().enumerate().flat_map(|(r, row)| {
                    row.iter().enumerate().filter_map(move |(c, cell)| {
                        let error_value = sheet.formulas.get(&(r, c))
                            .filter(|formula| is_error_literal_formula(formula))
                            .map(|formula| formula.trim().trim_start_matches('=').to_string());
                        (cell.style_idx != 0 || !cell.text.is_empty() || sheet.formulas.contains_key(&(r, c)))
                            .then(|| {
                                if let Some(error_value) = error_value {
                                    (r, c, error_value, CellKind::Error, None)
                                } else {
                                    (r, c, cell.text.clone(), cell.kind, cell.date_serial)
                                }
                            })
                    })
                }).collect::<Vec<_>>();
                let mut formulas: Vec<_> = sheet.formulas.iter()
                    .filter(|(_, formula)| !is_error_literal_formula(formula))
                    .map(|((r, c), formula)| (*r, *c, formula.clone())).collect();
                formulas.sort_by_key(|(r, c, _)| (*r, *c));
                (sheet.name.clone(), cells, formulas)
            }).collect::<Vec<_>>()
        };
        // BIFF 的 0x7FFF 字体颜色表示自动颜色（模型中为 None）。
        // rust_xlsxwriter 写出的默认 Office 主题字体可能显式解析为黑色 RGB。
        // 在默认 Office 主题下两者视觉等效，比较前统一为自动默认色，避免把
        // OOXML 对默认字体颜色的显式序列化误判成样式变化。
        // Excel 的换行与缩小字体填充属于互斥的对齐行为；当两者同时存在时，
        // XLSX 写入器按换行优先输出。与 style_is_preserved 的校验规则保持一致，
        // 仅在换行已启用时忽略 shrinkToFit 的冗余标志，其他样式字段仍严格比较。
        let canonicalize_style = |mut style: CellStyle| {
            if style.font_color == Some([0, 0, 0]) {
                style.font_color = None;
            }
            if style.wrap_text {
                style.shrink_to_fit = false;
            }
            style
        };
        let cell_style_snapshot = |workbook: &WorkbookData| {
            workbook.sheets.iter().map(|sheet| {
                let cells = sheet.rows.iter().enumerate().flat_map(|(r, row)| {
                    row.iter().enumerate().filter_map(move |(c, cell)| {
                        (cell.style_idx != 0 || !cell.text.is_empty())
                            .then(|| {
                                (
                                    r,
                                    c,
                                    canonicalize_style(sheet.style_of(cell.style_idx).clone()),
                                )
                            })
                    })
                }).collect::<Vec<_>>();
                (sheet.name.clone(), cells)
            }).collect::<Vec<_>>()
        };

        let source_structure = structure_snapshot(&source);
        let source_values_and_formulas = cell_value_snapshot(&source);
        let source_cell_styles = cell_style_snapshot(&source);
        let source_external_links = source.risk_info.external_workbook_links.clone();
        let source_names = defined_name_snapshot(&source.risk_info.defined_names);
        assert_eq!(
            source.risk_info.defined_names_count,
            source.risk_info.defined_names.len(),
            "original ET contains defined names that the parser did not recover"
        );

        let source_keys: Vec<_> = source.risk_info.defined_names.iter()
            .map(|name| (name.name.clone(), name.local_sheet_id))
            .collect();
        assert_eq!(source_keys.len(), source_keys.iter().collect::<HashSet<_>>().len(),
            "duplicate defined-name keys in original ET");

        // The real ET roundtrip is independently testable. A separately
        // converted WPS/Excel XLSX is optional because some conversion paths
        // (including LibreOffice and certain supplied exports) drop definedNames.
        let roundtrip_path = biff_test_temp_path("real_et_roundtrip.xlsx");
        let layouts: Vec<_> = source.sheets.iter().map(SheetLayoutState::from_sheet).collect();
        save_workbook_xlsx_safe(&source, &layouts, &roundtrip_path, false)
            .expect("save original ET as XLSX");
        let roundtrip = load_spreadsheet(&roundtrip_path).expect("reopen roundtrip XLSX");
        let roundtrip_names = defined_name_snapshot(&roundtrip.risk_info.defined_names);
        assert_eq!(
            roundtrip_names,
            source_names,
            "defined names changed after ET -> XLSX -> reopen"
        );
        let roundtrip_structure = structure_snapshot(&roundtrip);
        if roundtrip_structure != source_structure {
            for (index, (source_item, roundtrip_item)) in source_structure.iter()
                .zip(roundtrip_structure.iter()).enumerate()
            {
                if source_item != roundtrip_item {
                    eprintln!(
                        "[ET snapshot diff] sheet_index={} source={:?} roundtrip={:?}",
                        index, source_item, roundtrip_item
                    );
                }
            }
            for (source_sheet, roundtrip_sheet) in source.sheets.iter().zip(roundtrip.sheets.iter()) {
                let source_widths: Vec<_> = source_sheet.col_widths_hint.iter()
                    .map(|(index, width)| (*index, *width)).collect();
                let roundtrip_widths: Vec<_> = roundtrip_sheet.col_widths_hint.iter()
                    .map(|(index, width)| (*index, *width)).collect();
                let source_heights: Vec<_> = source_sheet.row_heights_hint.iter().map(|(index, height)| (*index, *height)).collect();
                let roundtrip_heights: Vec<_> = roundtrip_sheet.row_heights_hint.iter().map(|(index, height)| (*index, *height)).collect();
                let source_hidden: Vec<_> = source_sheet.hidden_rows_hint.iter().copied().collect();
                let roundtrip_hidden: Vec<_> = roundtrip_sheet.hidden_rows_hint.iter().copied().collect();
                eprintln!(
                    "[ET roundtrip diagnostic] sheet={} source_rows={} roundtrip_rows={} source_hidden={:?} roundtrip_hidden={:?} source_heights={:?} roundtrip_heights={:?} source_widths={:?} roundtrip_widths={:?}",
                    source_sheet.name,
                    source_sheet.rows.len(),
                    roundtrip_sheet.rows.len(),
                    &source_hidden.iter().take(20).collect::<Vec<_>>(),
                    &roundtrip_hidden.iter().take(20).collect::<Vec<_>>(),
                    format!("len={} first20={:?}", source_heights.len(), source_heights.iter().take(20).collect::<Vec<_>>()),
                    format!("len={} first20={:?}", roundtrip_heights.len(), roundtrip_heights.iter().take(20).collect::<Vec<_>>()),
                    format!("len={} first8={:?}", source_widths.len(), source_widths.iter().take(8).collect::<Vec<_>>()),
                    format!("len={} first8={:?}", roundtrip_widths.len(), roundtrip_widths.iter().take(8).collect::<Vec<_>>())
                );
            }
            if let Ok(file) = File::open(&roundtrip_path) {
                if let Ok(mut archive) = ZipArchive::new(file) {
                    let meta = parse_workbook_xml_meta(&mut archive);
                    let approval_path = meta.sheet_paths.get("审批表").cloned();
                    eprintln!(
                        "[ET roundtrip diagnostic] approval sheet path={:?}; sheet paths={:?}",
                        approval_path,
                        meta.sheet_paths
                    );
                    if let Some(path) = approval_path {
                        if let Some(xml) = read_zip_string(&mut archive, &path) {
                            let row_tags: Vec<_> = xml
                                .split("<row")
                                .skip(1)
                                .filter_map(|part| part.split('>').next())
                                .filter(|tag| {
                                    tag.contains("hidden")
                                        || tag.contains("r=\"19\"")
                                        || tag.contains("r=\"20\"")
                                        || tag.contains("r=\"21\"")
                                        || tag.contains("r=\"22\"")
                                        || tag.contains("r=\"23\"")
                                })
                                .map(|tag| format!("<row{tag}>"))
                                .collect();
                            eprintln!(
                                "[ET roundtrip diagnostic] approval resolved XML row tags={:?}",
                                row_tags
                            );
                        }
                    }
                }
            }
        }
        assert!(
            roundtrip_structure == source_structure,
            "sheet visibility, values, formulas, merges, filters, hidden rows/columns, freeze panes, or dimensions changed after ET roundtrip; see compact diagnostics above"
        );
        // 诊断真实 ET 工程编码在 XLSX 导出后的底层 XML 存储形态，避免仅凭 Calamine 显示值推断。
        if let (Some(source_sheet), Some(roundtrip_sheet)) = (
            source.sheets.iter().find(|sheet| sheet.name == "调差明细2026.9"),
            roundtrip.sheets.iter().find(|sheet| sheet.name == "调差明细2026.9"),
        ) {
            for (row, col) in [(3usize, 2usize), (4, 2), (5, 2)] {
                let source_cell = source_sheet.rows.get(row).and_then(|cells| cells.get(col));
                eprintln!(
                    "[ET code diagnostic] source={}{} value={:?} kind={:?} style_idx={} num_fmt={:?}; roundtrip={:?}",
                    col_to_excel_name(col), row + 1,
                    source_cell.map(|cell| cell.text.as_str()),
                    source_cell.map(|cell| cell.kind),
                    source_cell.map(|cell| cell.style_idx).unwrap_or(0),
                    source_cell.and_then(|cell| source_sheet.styles.get(cell.style_idx as usize)).and_then(|style| style.num_fmt.as_deref()),
                    roundtrip_sheet.rows.get(row).and_then(|cells| cells.get(col)).map(|cell| (&cell.text, cell.kind, cell.style_idx))
                );
            }
        }
        if let Ok(file) = File::open(&roundtrip_path) {
            if let Ok(mut archive) = ZipArchive::new(file) {
                let meta = parse_workbook_xml_meta(&mut archive);
                if let Some(path) = meta.sheet_paths.get("调差明细2026.9") {
                    if let Some(xml) = read_zip_string(&mut archive, path) {
                        for coordinate in ["C4", "C5", "C6"] {
                            if let Some(position) = xml.find(&format!("r=\"{coordinate}\"")) {
                                let start = xml[..position].rfind("<c").unwrap_or(position);
                                let end = xml[position..].find("</c>").map(|offset| position + offset + 4).unwrap_or(position + 160).min(xml.len());
                                eprintln!("[ET code raw OOXML] {} {}", coordinate, &xml[start..end]);
                            }
                        }
                    }
                }
            }
        }
        let roundtrip_values_and_formulas = cell_value_snapshot(&roundtrip);
        if roundtrip_values_and_formulas != source_values_and_formulas {
            for (index, (source_sheet, actual_sheet)) in source_values_and_formulas.iter()
                .zip(roundtrip_values_and_formulas.iter()).enumerate()
            {
                let (source_name, source_cells, source_formulas) = source_sheet;
                let (actual_name, actual_cells, actual_formulas) = actual_sheet;
                let cell_diffs = source_cells.iter().zip(actual_cells.iter())
                    .enumerate().filter(|(_, (left, right))| left != right)
                    .take(20).collect::<Vec<_>>();
                let formula_diffs = source_formulas.iter().zip(actual_formulas.iter())
                    .enumerate().filter(|(_, (left, right))| left != right)
                    .take(20).collect::<Vec<_>>();
                if source_cells != actual_cells || source_formulas != actual_formulas {
                    eprintln!(
                        "[ET value diff] sheet_index={} source_sheet={:?} actual_sheet={:?} source_cells={} actual_cells={} source_formulas={} actual_formulas={} cell_diffs={:?} formula_diffs={:?} source_cell_tail={:?} actual_cell_tail={:?}",
                        index, source_name, actual_name, source_cells.len(), actual_cells.len(),
                        source_formulas.len(), actual_formulas.len(), cell_diffs, formula_diffs,
                        source_cells.iter().rev().take(5).collect::<Vec<_>>(),
                        actual_cells.iter().rev().take(5).collect::<Vec<_>>()
                    );
                }
            }
        }
        assert!(
            roundtrip_values_and_formulas == source_values_and_formulas,
            "individual cell values, types, date serials, or formula coordinates/text changed after ET roundtrip"
        );
        let roundtrip_cell_styles = cell_style_snapshot(&roundtrip);
        if roundtrip_cell_styles != source_cell_styles {
            for (index, (source_sheet, actual_sheet)) in source_cell_styles.iter()
                .zip(roundtrip_cell_styles.iter()).enumerate()
            {
                let (source_name, source_cells) = source_sheet;
                let (actual_name, actual_cells) = actual_sheet;
                let style_diffs = source_cells.iter().zip(actual_cells.iter())
                    .enumerate().filter(|(_, (left, right))| left != right)
                    .take(20).collect::<Vec<_>>();
                if source_cells != actual_cells {
                    eprintln!(
                        "[ET style diff] sheet_index={} source_sheet={:?} actual_sheet={:?} source_cells={} actual_cells={} style_diffs={:?}",
                        index, source_name, actual_name, source_cells.len(), actual_cells.len(), style_diffs
                    );
                }
            }
        }
        assert!(
            roundtrip_cell_styles == source_cell_styles,
            "cell font, fill, border, number format, or alignment changed after ET roundtrip"
        );
        assert_eq!(
            roundtrip.risk_info.external_workbook_links,
            source_external_links,
            "external workbook link metadata changed or was dropped after ET roundtrip"
        );
        if let Some(expected_xlsx_path) = expected_xlsx_path {
            let expected = load_spreadsheet(Path::new(&expected_xlsx_path))
                .expect("load optional WPS/Excel-converted XLSX");
            let expected_names = defined_name_snapshot(&expected.risk_info.defined_names);
            assert_eq!(
                expected.risk_info.defined_names_count,
                expected.risk_info.defined_names.len(),
                "converted XLSX contains defined names that the parser did not recover"
            );
            let expected_keys: Vec<_> = expected.risk_info.defined_names.iter()
                .map(|name| (name.name.clone(), name.local_sheet_id))
                .collect();
            assert_eq!(expected_keys.len(), expected_keys.iter().collect::<HashSet<_>>().len(),
                "duplicate defined-name keys in converted XLSX");
            assert_eq!(
                source_names,
                expected_names,
                "defined names differ between original ET and separately converted XLSX"
            );
            assert_eq!(
                source_structure,
                structure_snapshot(&expected),
                "sheet visibility, cell/formula counts, merges, filters, hidden rows/columns, freeze panes, or dimensions differ from converted XLSX"
            );
            assert_eq!(
                source_values_and_formulas,
                cell_value_snapshot(&expected),
                "individual cell values, types, date serials, or formula coordinates/text differ from converted XLSX"
            );
            assert_eq!(
                source_cell_styles,
                cell_style_snapshot(&expected),
                "cell-level font, fill, border, number format, or alignment differs from the independently converted XLSX"
            );
            assert_eq!(
                source.risk_info.external_workbook_links.len(),
                expected.risk_info.external_workbook_links.len(),
                "external workbook link counts differ from converted XLSX"
            );
        }
        let _ = std::fs::remove_file(roundtrip_path);
    }

}


#[cfg(test)]
mod export_fallback_regression_tests {
    use super::*;
    use crate::model::{CellValue, SheetData};

    #[test]
    fn repository_root_1_et_roundtrips_l317_style_without_loss() {
        let source_path = Path::new(env!("CARGO_MANIFEST_DIR")).join("1.et");
        assert!(source_path.is_file(), "repository regression fixture 1.et is missing");
        let workbook = load_spreadsheet(&source_path).expect("load repository root 1.et");
        let sheet_index = workbook.sheets.iter().position(|sheet| {
            sheet.name.trim() == "零号工程量清单计量支付明细表"
        }).expect("target worksheet is missing from 1.et");
        let source_sheet = &workbook.sheets[sheet_index];
        let source_cell = source_sheet.rows.get(316)
            .and_then(|row| row.get(11))
            .expect("target cell L317 is missing from 1.et");
        let source_style = source_sheet.style_of(source_cell.style_idx).clone();

        let output = std::env::temp_dir().join(format!(
            "wps_sheet_viewer_1_et_l317_{}.xlsx",
            std::process::id()
        ));
        let layouts: Vec<_> = workbook.sheets.iter().map(SheetLayoutState::from_sheet).collect();
        save_workbook_xlsx_safe(&workbook, &layouts, &output, false)
            .expect("1.et -> XLSX export must pass style validation");
        let reopened = load_spreadsheet(&output).expect("reopen 1.et roundtrip XLSX");
        let reopened_sheet = reopened.sheets.iter().find(|sheet| {
            sheet.name.trim() == "零号工程量清单计量支付明细表"
        }).expect("target worksheet missing after XLSX roundtrip");
        let reopened_cell = reopened_sheet.rows.get(316)
            .and_then(|row| row.get(11))
            .expect("target cell L317 missing after XLSX roundtrip");
        let reopened_style = reopened_sheet.style_of(reopened_cell.style_idx);
        assert!(
            style_is_preserved(&source_style, reopened_style),
            "L317 style changed: source={source_style:#?}, reopened={reopened_style:#?}"
        );
        let _ = std::fs::remove_file(output);
    }

    #[test]
    fn xlsx_format_preserves_horizontal_and_vertical_alignment_together() {
        let path = std::env::temp_dir().join(format!(
            "wps_sheet_viewer_combined_alignment_{}.xlsx",
            std::process::id()
        ));
        let style = CellStyle {
            h_align: HAlign::Center,
            v_align: VAlign::Bottom,
            ..CellStyle::default()
        };
        let format = build_xlsx_format(&style);
        let mut workbook = Workbook::new();
        workbook.add_worksheet()
            .write_with_format(0, 0, "alignment", &format)
            .unwrap();
        workbook.save(&path).unwrap();

        let file = File::open(&path).unwrap();
        let mut archive = ZipArchive::new(file).unwrap();
        let xml = read_zip_string(&mut archive, "xl/styles.xml")
            .expect("generated XLSX must contain styles.xml");
        let parsed = parse_styles_xml(&xml, &default_office_theme());
        assert!(
            parsed.iter().any(|actual| {
                actual.h_align == HAlign::Center && actual.v_align == VAlign::Bottom
            }),
            "generated styles must preserve horizontal center and vertical bottom together: {xml}"
        );
        let _ = std::fs::remove_file(path);
    }

    #[test]
    fn unresolved_external_ref_uses_cached_value_or_blank_default() {
        let mut sheet = SheetData::default();
        sheet.rows = vec![vec![
            CellValue { text: "#REF!".into(), kind: CellKind::Error, ..CellValue::default() },
            CellValue { text: "123.5".into(), kind: CellKind::Number, ..CellValue::default() },
        ]];
        sheet.formulas.insert((0, 0), "=#REF!".into());
        sheet.formulas.insert((0, 1), "=#REF!".into());

        preserve_external_formula_cache_or_blank(&mut sheet, 0, 0);
        preserve_external_formula_cache_or_blank(&mut sheet, 0, 1);

        assert_eq!(sheet.rows[0][0].kind, CellKind::Empty);
        assert!(sheet.rows[0][0].text.is_empty());
        assert_eq!(sheet.rows[0][1].kind, CellKind::Number);
        assert_eq!(sheet.rows[0][1].text, "123.5");
        assert!(sheet.formulas.is_empty());
    }

    #[test]
    fn blank_cells_only_require_verification_for_visible_fill_or_borders() {
        let mut style = CellStyle::default();
        assert!(!blank_cell_has_visible_style(&style));
        style.num_fmt = Some("0.00".into());
        style.font_size = Some(12.0);
        assert!(!blank_cell_has_visible_style(&style));
        style.bg_color = Some([255, 255, 0]);
        assert!(blank_cell_has_visible_style(&style));
        style.bg_color = None;
        style.border_bottom.style = BorderStyle::Thin;
        assert!(blank_cell_has_visible_style(&style));

        let mut actual = style.clone();
        actual.font_size = None;
        actual.h_align = HAlign::Right;
        assert!(blank_cell_visible_style_is_preserved(&style, &actual));
        actual.border_bottom.style = BorderStyle::None;
        assert!(!blank_cell_visible_style_is_preserved(&style, &actual));
    }
}

