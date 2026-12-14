use crate::theme::{
    col_to_excel_name, format_with_commas, DEFAULT_COL_WIDTH, DEFAULT_ROW_HEIGHT, MIN_DISPLAY_COLS,
    MIN_DISPLAY_ROWS,
};
use std::collections::{HashMap, HashSet};

#[derive(Clone, Copy, PartialEq, Eq, Default, Debug)]
pub enum SourceFormat {
    #[default]
    Unknown,
    Xlsx,
    Xlsm,
    EtOoxml,
    EtOle2,
    Xls,
    Xlsb,
    Ods,
    Csv,
    Tsv,
}

impl SourceFormat {
    pub fn display_name(self) -> &'static str {
        match self {
            SourceFormat::Unknown => "未知",
            SourceFormat::Xlsx => "XLSX",
            SourceFormat::Xlsm => "XLSM(含宏)",
            SourceFormat::EtOoxml => "WPS ET(OOXML)",
            SourceFormat::EtOle2 => "WPS ET(OLE2)",
            SourceFormat::Xls => "XLS(97-2003)",
            SourceFormat::Xlsb => "XLSB",
            SourceFormat::Ods => "ODS",
            SourceFormat::Csv => "CSV",
            SourceFormat::Tsv => "TSV",
        }
    }
}

#[derive(Clone, Default, Debug)]
pub struct WorkbookRiskInfo {
    pub has_macros: bool,
    pub has_charts: bool,
    pub has_drawings_or_images: bool,
    pub has_comments: bool,
    pub has_pivot_tables: bool,
    pub has_conditional_formatting: bool,
    pub has_data_validations: bool,
    pub has_external_links: bool,
    /// 元数据扫描不完整时必须禁止覆盖原文件，避免把未知扩展内容当成不存在。
    pub metadata_scan_incomplete: bool,
    /// 当前模型/写入器无法保留的 OOXML 扩展部件或工作表功能。
    pub has_unsupported_parts: bool,
    pub defined_names_count: usize,
    pub hidden_sheets_count: usize,
    pub notes: Vec<String>,
}

impl WorkbookRiskInfo {
    /// 检测是否存在“重建写回 .xlsx 时无法无损保留”的原文件高级元素或专有格式
    pub fn loss_warnings(&self, source_format: SourceFormat) -> Vec<String> {
        let mut list = Vec::new();
        match source_format {
            SourceFormat::Xlsm => {
                list.push(
                    "原文件为 .xlsm（包含 VBA 宏），覆盖或导出为 .xlsx 将移除所有宏代码。"
                        .to_string(),
                );
            }
            SourceFormat::EtOoxml | SourceFormat::EtOle2 => {
                list.push(
                    "原文件为 WPS 专有 .et/.ett 格式，不允许直接覆盖原文件，请安全另存为 .xlsx。"
                        .to_string(),
                );
            }
            SourceFormat::Xls | SourceFormat::Xlsb | SourceFormat::Ods => {
                list.push(format!(
                    "原文件为 {} 格式，必须通过安全的“另存为 .xlsx”输出，不修改原文件。",
                    source_format.display_name()
                ));
            }
            _ => {}
        }
        if self.has_macros && source_format != SourceFormat::Xlsm {
            list.push("检测到 VBA 宏工程 (vbaProject.bin)，写回 .xlsx 时无法保留宏。".to_string());
        }
        if self.has_charts {
            list.push("检测到图表 (xl/charts)，当前保存会丢失图表对象。".to_string());
        }
        if self.has_drawings_or_images {
            list.push(
                "检测到图片/绘图形状 (xl/drawings 或 xl/media)，当前保存会丢失图片与图形。"
                    .to_string(),
            );
        }
        if self.has_pivot_tables {
            list.push("检测到数据透视表 (xl/pivotTables)，当前保存会丢失透视表定义。".to_string());
        }
        if self.has_comments {
            list.push("检测到批注/注释 (xl/comments)，当前保存会丢失批注内容。".to_string());
        }
        if self.has_conditional_formatting {
            list.push("检测到条件格式规则，当前保存会丢失条件格式。".to_string());
        }
        if self.has_data_validations {
            list.push("检测到数据验证（下拉框/有效性规则），当前保存会丢失验证规则。".to_string());
        }
        if self.has_external_links {
            list.push("检测到外部工作簿链接，当前保存不会保留外部链接元数据。".to_string());
        }
        if self.defined_names_count > 0 {
            list.push(format!(
                "检测到 {} 个命名区域 (definedNames)，当前保存不会写回名称管理器定义。",
                self.defined_names_count
            ));
        }
        if self.metadata_scan_incomplete {
            list.push("原工作簿元数据扫描不完整，无法确认是否存在未支持的宏、图表或扩展对象；已禁止直接覆盖原文件。".to_string());
        }
        if self.has_unsupported_parts {
            list.push("检测到当前程序无法完整保留的 OOXML 扩展部件或工作表功能（例如超链接、表格、隐藏行列、VeryHidden 状态、页面设置等）；请另存为 .xlsx，原文件不会被覆盖。".to_string());
        }
        list
    }

    pub fn requires_safe_save_as(&self, source_format: SourceFormat) -> bool {
        !matches!(source_format, SourceFormat::Xlsx)
            || self.has_macros
            || self.has_charts
            || self.has_drawings_or_images
            || self.has_pivot_tables
            || self.has_comments
            || self.has_conditional_formatting
            || self.has_data_validations
            || self.has_external_links
            || self.metadata_scan_incomplete
            || self.has_unsupported_parts
            || self.defined_names_count > 0
    }
}

#[derive(Clone, Copy, PartialEq, Eq, Default, Debug)]
pub enum CellKind {
    #[default]
    Empty,
    Text,
    Number,
    Bool,
    Date,
    Error,
}

#[derive(Clone, Copy, PartialEq, Eq, Default, Debug)]
pub enum BorderStyle {
    #[default]
    None,
    Thin,
    Medium,
    Thick,
    Dashed,
    Dotted,
    Double,
}

#[derive(Clone, Copy, PartialEq, Eq, Default, Debug)]
pub struct BorderEdge {
    pub style: BorderStyle,
    pub color: Option<[u8; 3]>,
}

#[derive(Clone, Copy, PartialEq, Eq, Default, Debug)]
pub enum HAlign {
    #[default]
    General,
    Left,
    Center,
    Right,
}

#[derive(Clone, Copy, PartialEq, Eq, Default, Debug)]
pub enum VAlign {
    Top,
    #[default]
    Center,
    Bottom,
}

#[derive(Clone, PartialEq, Default, Debug)]
pub struct CellStyle {
    pub bold: bool,
    pub italic: bool,
    pub font_size: Option<f32>,
    pub font_color: Option<[u8; 3]>,
    pub bg_color: Option<[u8; 3]>,
    pub border_top: BorderEdge,
    pub border_bottom: BorderEdge,
    pub border_left: BorderEdge,
    pub border_right: BorderEdge,
    pub h_align: HAlign,
    pub v_align: VAlign,
    pub wrap_text: bool,
    pub num_fmt: Option<String>,
}

#[derive(Clone, Default, Debug)]
pub struct CellValue {
    pub text: String,
    pub kind: CellKind,
    /// 指向 SheetData::styles 的索引；0 代表默认无特殊样式
    pub style_idx: u32,
    /// 当单元格为 Excel 日期/时间时保留原始序列值，确保写回 .xlsx 时维持真实日期类型
    pub date_serial: Option<f64>,
}

impl CellValue {
    pub fn is_trivially_empty(&self) -> bool {
        self.kind == CellKind::Empty
            && self.text.is_empty()
            && self.style_idx == 0
            && self.date_serial.is_none()
    }

    pub fn infer_from_text(text: String) -> Self {
        let trimmed = text.trim();
        let kind = if text.is_empty() {
            CellKind::Empty
        } else if trimmed.parse::<f64>().is_ok() {
            CellKind::Number
        } else if trimmed.eq_ignore_ascii_case("true") || trimmed.eq_ignore_ascii_case("false") {
            CellKind::Bool
        } else if trimmed.starts_with('#') {
            CellKind::Error
        } else {
            CellKind::Text
        };
        Self {
            text,
            kind,
            style_idx: 0,
            date_serial: None,
        }
    }
}

#[derive(Clone, Copy, Debug)]
pub struct MergeRange {
    pub r0: usize,
    pub c0: usize,
    pub r1: usize,
    pub c1: usize,
}

#[derive(Clone)]
pub struct SheetData {
    pub name: String,
    pub hidden: bool,
    pub rows: Vec<Vec<CellValue>>,
    pub formulas: HashMap<(usize, usize), String>,
    pub merges: Vec<MergeRange>,
    pub merge_map: HashMap<(usize, usize), usize>,
    pub styles: Vec<CellStyle>,
    pub col_widths_hint: HashMap<usize, f32>,
    pub row_heights_hint: HashMap<usize, f32>,
    pub col_count: usize,
}

impl Default for SheetData {
    fn default() -> Self {
        Self {
            name: String::new(),
            hidden: false,
            rows: Vec::new(),
            formulas: HashMap::new(),
            merges: Vec::new(),
            merge_map: HashMap::new(),
            styles: vec![CellStyle::default()],
            col_widths_hint: HashMap::new(),
            row_heights_hint: HashMap::new(),
            col_count: 0,
        }
    }
}

impl SheetData {
    pub fn rebuild_merge_map(&mut self) {
        self.merge_map.clear();
        for (idx, m) in self.merges.iter().enumerate() {
            for r in m.r0..=m.r1 {
                for c in m.c0..=m.c1 {
                    self.merge_map.insert((r, c), idx);
                }
            }
        }
    }

    pub fn style_of(&self, style_idx: u32) -> &CellStyle {
        self.styles
            .get(style_idx as usize)
            .unwrap_or_else(|| &self.styles[0])
    }

    pub fn set_cell_text_preserve_style(&mut self, r: usize, c: usize, new_text: String) {
        if self.rows.len() <= r {
            self.rows.resize_with(r + 1, Vec::new);
        }
        if self.rows[r].len() <= c {
            self.rows[r].resize_with(c + 1, CellValue::default);
        }
        let style_idx = self.rows[r][c].style_idx;
        let mut cell = CellValue::infer_from_text(new_text);
        cell.style_idx = style_idx;
        self.rows[r][c] = cell;
        self.col_count = self.col_count.max(c + 1);
    }

    pub fn insert_row_at(&mut self, at: usize) {
        if at <= self.rows.len() {
            self.rows.insert(at, Vec::new());
        }
        let old_formulas = std::mem::take(&mut self.formulas);
        for ((r, c), f) in old_formulas {
            let nr = if r >= at { r + 1 } else { r };
            self.formulas
                .insert((nr, c), shift_formula_refs(&f, Some((at, 1)), None));
        }
        for m in &mut self.merges {
            if m.r0 >= at {
                m.r0 += 1;
                m.r1 += 1;
            } else if m.r1 >= at {
                m.r1 += 1;
            }
        }
        self.rebuild_merge_map();
    }

    pub fn delete_row_at(&mut self, at: usize) {
        if at < self.rows.len() {
            self.rows.remove(at);
        }
        let old_formulas = std::mem::take(&mut self.formulas);
        for ((r, c), f) in old_formulas {
            if r == at {
                continue;
            }
            let nr = if r > at { r - 1 } else { r };
            self.formulas
                .insert((nr, c), shift_formula_refs(&f, Some((at, -1)), None));
        }
        self.merges.retain_mut(|m| {
            if m.r0 == at && m.r1 == at {
                return false;
            }
            if m.r0 > at {
                m.r0 -= 1;
                m.r1 -= 1;
            } else if m.r1 >= at {
                m.r1 -= 1;
            }
            m.r0 <= m.r1
        });
        self.rebuild_merge_map();
    }

    pub fn insert_col_at(&mut self, at: usize) {
        for row in &mut self.rows {
            if at <= row.len() {
                row.insert(at, CellValue::default());
            }
        }
        self.col_count += 1;
        let old_formulas = std::mem::take(&mut self.formulas);
        for ((r, c), f) in old_formulas {
            let nc = if c >= at { c + 1 } else { c };
            self.formulas
                .insert((r, nc), shift_formula_refs(&f, None, Some((at, 1))));
        }
        for m in &mut self.merges {
            if m.c0 >= at {
                m.c0 += 1;
                m.c1 += 1;
            } else if m.c1 >= at {
                m.c1 += 1;
            }
        }
        self.rebuild_merge_map();
    }

    /// Reorders complete worksheet rows and keeps formula positions and relative references aligned.
    /// Returns false for invalid permutations or multi-row merged cells crossing the sorted region.
    pub fn reorder_rows(&mut self, order: &[usize]) -> bool {
        if order.len() != self.rows.len() {
            return false;
        }
        let mut seen = vec![false; order.len()];
        for &old_row in order {
            if old_row >= order.len() || seen[old_row] {
                return false;
            }
            seen[old_row] = true;
        }
        let mut row_map = vec![0usize; order.len()];
        for (new_row, &old_row) in order.iter().enumerate() {
            row_map[old_row] = new_row;
        }
        if self.merges.iter().any(|m| {
            m.r0 != m.r1
                && (m.r0..=m.r1).any(|r| row_map.get(r).is_some_and(|&nr| nr != r))
        }) {
            return false;
        }

        let old_rows = std::mem::take(&mut self.rows);
        self.rows = order.iter().map(|&old_row| old_rows[old_row].clone()).collect();

        let old_formulas = std::mem::take(&mut self.formulas);
        for ((old_row, col), formula) in old_formulas {
            if let Some(&new_row) = row_map.get(old_row) {
                let delta = new_row as isize - old_row as isize;
                self.formulas.insert(
                    (new_row, col),
                    translate_formula_for_row_move(&formula, delta),
                );
            }
        }

        for merge in &mut self.merges {
            if merge.r0 == merge.r1 {
                if let Some(&new_row) = row_map.get(merge.r0) {
                    merge.r0 = new_row;
                    merge.r1 = new_row;
                }
            }
        }
        let old_heights = std::mem::take(&mut self.row_heights_hint);
        for (old_row, height) in old_heights {
            if let Some(&new_row) = row_map.get(old_row) {
                self.row_heights_hint.insert(new_row, height);
            } else {
                self.row_heights_hint.insert(old_row, height);
            }
        }
        self.rebuild_merge_map();
        true
    }

    pub fn delete_col_at(&mut self, at: usize) {
        for row in &mut self.rows {
            if at < row.len() {
                row.remove(at);
            }
        }
        self.col_count = self.col_count.saturating_sub(1);
        let old_formulas = std::mem::take(&mut self.formulas);
        for ((r, c), f) in old_formulas {
            if c == at {
                continue;
            }
            let nc = if c > at { c - 1 } else { c };
            self.formulas
                .insert((r, nc), shift_formula_refs(&f, None, Some((at, -1))));
        }
        self.merges.retain_mut(|m| {
            if m.c0 == at && m.c1 == at {
                return false;
            }
            if m.c0 > at {
                m.c0 -= 1;
                m.c1 -= 1;
            } else if m.c1 >= at {
                m.c1 -= 1;
            }
            m.c0 <= m.c1
        });
        self.rebuild_merge_map();
    }
}

/// Adjusts relative row references when a formula cell moves with a sorted row.
fn translate_formula_for_row_move(formula: &str, delta: isize) -> String {
    if delta == 0 { return formula.to_string(); }
    let bytes = formula.as_bytes();
    let mut out = Vec::with_capacity(bytes.len() + 8);
    let mut i = 0;
    let mut in_quotes = false;
    while i < bytes.len() {
        if bytes[i] == b'"' {
            in_quotes = !in_quotes;
            out.push(bytes[i]);
            i += 1;
            continue;
        }
        if in_quotes {
            out.push(bytes[i]);
            i += 1;
            continue;
        }
        let prev_is_ident = i > 0
            && ((bytes[i - 1] as char).is_ascii_alphanumeric() || bytes[i - 1] == b'_');
        if !prev_is_ident && (bytes[i] == b'    formula: &str,
    row_shift: Option<(usize, isize)>,
    col_shift: Option<(usize, isize)>,
) -> String {
    let bytes = formula.as_bytes();
    let mut out = String::with_capacity(formula.len() + 4);
    let mut i = 0;
    let mut in_quotes = false;

    while i < bytes.len() {
        let ch = bytes[i] as char;
        if ch == '"' {
            in_quotes = !in_quotes;
            out.push(ch);
            i += 1;
            continue;
        }
        if in_quotes {
            out.push(ch);
            i += 1;
            continue;
        }

        let prev_is_ident =
            i > 0 && ((bytes[i - 1] as char).is_ascii_alphanumeric() || bytes[i - 1] == b'_');
        if !prev_is_ident && (ch == '$' || ch.is_ascii_alphabetic()) {
            let start = i;
            let mut j = i;
            let col_dollar = bytes.get(j) == Some(&b'$');
            if col_dollar {
                j += 1;
            }
            let col_start = j;
            while j < bytes.len() && (bytes[j] as char).is_ascii_alphabetic() {
                j += 1;
            }
            let col_end = j;
            let row_dollar = bytes.get(j) == Some(&b'$');
            if row_dollar {
                j += 1;
            }
            let row_start = j;
            while j < bytes.len() && (bytes[j] as char).is_ascii_digit() {
                j += 1;
            }
            let row_end = j;

            let next_is_fn_or_ident = j < bytes.len()
                && ((bytes[j] as char) == '('
                    || (bytes[j] as char).is_ascii_alphanumeric()
                    || bytes[j] == b'_');

            if !next_is_fn_or_ident
                && col_end > col_start
                && col_end - col_start <= 3
                && row_end > row_start
            {
                let col_str = &formula[col_start..col_end].to_ascii_uppercase();
                if let Ok(row_1based) = formula[row_start..row_end].parse::<usize>() {
                    let mut col_idx = 0usize;
                    let mut valid = true;
                    for b in col_str.bytes() {
                        if let Some(next) = col_idx
                            .checked_mul(26)
                            .and_then(|v| v.checked_add((b - b'A') as usize + 1))
                        {
                            col_idx = next;
                        } else {
                            valid = false;
                            break;
                        }
                    }
                    if valid && row_1based > 0 && col_idx > 0 {
                        let mut r0 = row_1based - 1;
                        let mut c0 = col_idx - 1;
                        let prev_non_space = formula[..start]
                            .bytes()
                            .rev()
                            .find(|b| !b.is_ascii_whitespace());
                        let next_non_space = formula[j..]
                            .bytes()
                            .find(|b| !b.is_ascii_whitespace());
                        let is_range_end = prev_non_space == Some(b':');
                        let is_range_start = next_non_space == Some(b':');
                        let mut deleted_reference = false;

                        if let Some((at, delta)) = row_shift {
                            if delta > 0 && r0 >= at {
                                r0 += delta as usize;
                            } else if delta < 0 {
                                if r0 > at {
                                    r0 = r0.saturating_sub((-delta) as usize);
                                } else if r0 == at {
                                    if is_range_start && !is_range_end {
                                        // 删除区域起点：后续单元格顶替起点，坐标不变。
                                    } else if is_range_end && !is_range_start {
                                        r0 = r0.saturating_sub(1);
                                    } else {
                                        deleted_reference = true;
                                    }
                                }
                            }
                        }
                        if let Some((at, delta)) = col_shift {
                            if delta > 0 && c0 >= at {
                                c0 += delta as usize;
                            } else if delta < 0 {
                                if c0 > at {
                                    c0 = c0.saturating_sub((-delta) as usize);
                                } else if c0 == at {
                                    if is_range_start && !is_range_end {
                                        // 删除区域起点：后续单元格顶替起点，坐标不变。
                                    } else if is_range_end && !is_range_start {
                                        c0 = c0.saturating_sub(1);
                                    } else {
                                        deleted_reference = true;
                                    }
                                }
                            }
                        }
                        if deleted_reference {
                            out.push_str("#REF!");
                            i = row_end;
                            continue;
                        }
                        if col_dollar {
                            out.push('$');
                        }
                        out.push_str(&col_to_excel_name(c0));
                        if row_dollar {
                            out.push('$');
                        }
                        out.push_str(&(r0 + 1).to_string());
                        i = row_end;
                        continue;
                    }
                }
            }
            out.push_str(&formula[start..start + 1]);
            i = start + 1;
            continue;
        }

        out.push(ch);
        i += 1;
    }
    out
}

#[derive(Clone, Default)]
pub struct WorkbookData {
    pub file_name: String,
    pub source_format: SourceFormat,
    pub risk_info: WorkbookRiskInfo,
    pub sheets: Vec<SheetData>,
}

#[derive(Clone, Copy, PartialEq, Eq, Default)]
pub enum NumFormatMode {
    #[default]
    Auto,
    Thousands,
    TwoDecimals,
    Percent,
}

impl NumFormatMode {
    pub fn format_cell(self, cell: &CellValue) -> String {
        if cell.kind != CellKind::Number || self == NumFormatMode::Auto {
            return cell.text.clone();
        }
        let Ok(v) = cell.text.parse::<f64>() else {
            return cell.text.clone();
        };
        match self {
            NumFormatMode::Auto => cell.text.clone(),
            NumFormatMode::Thousands => {
                let rounded = format!("{v:.4}");
                let trimmed = rounded.trim_end_matches('0').trim_end_matches('.');
                format_with_commas(trimmed)
            }
            NumFormatMode::TwoDecimals => format_with_commas(&format!("{v:.2}")),
            NumFormatMode::Percent => format!("{:.2}%", v * 100.0),
        }
    }
}

/// 综合列级临时格式与原表自带的 numFmt，格式化展示数字（百分比/货币/千分位等）
pub fn format_cell_display(
    cell: &CellValue,
    style: &CellStyle,
    col_override: NumFormatMode,
) -> String {
    if col_override != NumFormatMode::Auto {
        return col_override.format_cell(cell);
    }
    if cell.kind != CellKind::Number {
        return cell.text.clone();
    }
    let Some(raw_fmt) = &style.num_fmt else {
        return cell.text.clone();
    };
    let Ok(v) = cell.text.parse::<f64>() else {
        return cell.text.clone();
    };

    // 取正数分支格式串（分号分隔正/负/零/文本）
    let pos_fmt = raw_fmt.split(';').next().unwrap_or(raw_fmt);
    let cleaned = strip_bracket_tokens(pos_fmt);

    if cleaned.contains('%') {
        let dec = count_decimal_places(&cleaned);
        return format!("{:.*}%", dec, v * 100.0);
    }

    let currency_prefix = if cleaned.contains('¥') || cleaned.contains('￥') {
        "¥"
    } else if cleaned.contains('$') {
        "$"
    } else if cleaned.contains('€') {
        "€"
    } else if cleaned.contains('£') {
        "£"
    } else {
        ""
    };

    let has_comma = cleaned.contains(',');
    let dec = count_decimal_places(&cleaned);

    if !currency_prefix.is_empty() || has_comma || cleaned.contains("0.0") {
        let num_s = format!("{:.*}", dec, v.abs());
        let formatted = if has_comma {
            format_with_commas(&num_s)
        } else {
            num_s
        };
        return if v < 0.0 {
            format!("-{currency_prefix}{formatted}")
        } else {
            format!("{currency_prefix}{formatted}")
        };
    }

    cell.text.clone()
}

fn strip_bracket_tokens(fmt: &str) -> String {
    let mut out = String::with_capacity(fmt.len());
    let mut in_bracket = false;
    let mut in_quote = false;
    for ch in fmt.chars() {
        if ch == '"' {
            in_quote = !in_quote;
            continue;
        }
        if in_quote {
            out.push(ch);
            continue;
        }
        if ch == '[' {
            in_bracket = true;
            continue;
        }
        if ch == ']' {
            in_bracket = false;
            continue;
        }
        if !in_bracket {
            out.push(ch);
        }
    }
    out
}

fn count_decimal_places(fmt: &str) -> usize {
    let Some((_, after_dot)) = fmt.split_once('.') else {
        return 0;
    };
    after_dot
        .chars()
        .take_while(|c| *c == '0' || *c == '#')
        .count()
        .min(6)
}

#[derive(Clone, Copy, PartialEq, Eq)]
pub enum RibbonTab {
    File,
    Home,
    View,
    Data,
}

#[derive(Clone)]
pub struct SheetLayoutState {
    pub col_widths: Vec<f32>,
    pub row_heights: Vec<f32>,
    pub hidden_cols: HashSet<usize>,
    pub freeze_rows: usize,
    pub freeze_cols: usize,
    pub col_formats: HashMap<usize, NumFormatMode>,
    pub col_filters: HashMap<usize, HashSet<String>>,
    pub filter_keep_header: bool,
    pub original_rows_backup: Option<Vec<Vec<CellValue>>>,
    pub original_formulas_backup: Option<HashMap<(usize, usize), String>>,
    pub original_row_heights_backup: Option<Vec<f32>>,
    pub original_row_heights_hint_backup: Option<HashMap<usize, f32>>,
    pub original_merges_backup: Option<Vec<MergeRange>>,
}

impl SheetLayoutState {
    pub fn from_sheet(sheet: &SheetData) -> Self {
        let cols = sheet.col_count.max(MIN_DISPLAY_COLS);
        let rows = sheet.rows.len().max(MIN_DISPLAY_ROWS);
        let col_widths = (0..cols)
            .map(|c| {
                if let Some(&hint) = sheet.col_widths_hint.get(&c) {
                    hint.clamp(16.0, 480.0)
                } else {
                    estimate_col_width(sheet, c)
                }
            })
            .collect();
        let row_heights = (0..rows)
            .map(|r| {
                sheet
                    .row_heights_hint
                    .get(&r)
                    .copied()
                    .unwrap_or(DEFAULT_ROW_HEIGHT)
                    .clamp(14.0, 300.0)
            })
            .collect();

        Self {
            col_widths,
            row_heights,
            hidden_cols: HashSet::new(),
            freeze_rows: 0,
            freeze_cols: 0,
            col_formats: HashMap::new(),
            col_filters: HashMap::new(),
            filter_keep_header: true,
            original_rows_backup: None,
            original_formulas_backup: None,
            original_row_heights_backup: None,
            original_row_heights_hint_backup: None,
            original_merges_backup: None,
        }
    }
}

pub fn estimate_col_width(sheet: &SheetData, col: usize) -> f32 {
    let mut max_units: f32 = 0.0;
    for (r_idx, row) in sheet.rows.iter().take(250).enumerate() {
        if let Some(&m_idx) = sheet.merge_map.get(&(r_idx, col)) {
            if let Some(m) = sheet.merges.get(m_idx) {
                if m.c1 > m.c0 {
                    continue;
                }
            }
        }
        if let Some(cell) = row.get(col) {
            let units: f32 = cell
                .text
                .chars()
                .map(|ch| if ch.is_ascii() { 7.5 } else { 13.5 })
                .sum();
            max_units = max_units.max(units);
        }
    }
    if max_units <= 0.0 {
        DEFAULT_COL_WIDTH
    } else {
        (max_units + 18.0).clamp(64.0, 240.0)
    }
}

pub struct FilterModalState {
    pub col: usize,
    pub search: String,
    pub all_values: Vec<String>,
    pub checked: HashSet<String>,
    pub keep_header: bool,
}

pub struct SelectionStats {
    pub count: usize,
    pub numeric_count: usize,
    pub sum: f64,
    pub avg: f64,
    pub min: f64,
    pub max: f64,
}

#[derive(Clone)]
pub struct SheetSnapshot {
    pub sheet_idx: usize,
    pub rows: Vec<Vec<CellValue>>,
    pub formulas: HashMap<(usize, usize), String>,
    pub merges: Vec<MergeRange>,
    pub col_count: usize,
    pub col_widths: Vec<f32>,
    pub row_heights: Vec<f32>,
    pub focus: Option<(usize, usize)>,
}

#[derive(Clone)]
pub enum UndoAction {
    CellEdit {
        sheet_idx: usize,
        r: usize,
        c: usize,
        old_cell: CellValue,
        old_formula: Option<String>,
        new_cell: CellValue,
        new_formula: Option<String>,
    },
    SheetState {
        before: SheetSnapshot,
        after: SheetSnapshot,
    },
}


#[cfg(test)]
mod formula_reference_edit_tests {
    use super::shift_formula_refs;

    #[test]
    fn deleting_referenced_row_turns_single_cell_reference_into_ref_error() {
        assert_eq!(
            shift_formula_refs("=A3+1", Some((2, -1)), None),
            "=#REF!+1"
        );
    }

    #[test]
    fn deleting_range_end_shrinks_range() {
        assert_eq!(
            shift_formula_refs("=SUM(A1:A3)", Some((2, -1)), None),
            "=SUM(A1:A2)"
        );
    }

    #[test]
    fn deleting_range_start_keeps_next_row_at_range_start() {
        assert_eq!(
            shift_formula_refs("=SUM(A3:A5)", Some((2, -1)), None),
            "=SUM(A3:A4)"
        );
    }

    #[test]
    fn deleting_referenced_column_turns_single_cell_reference_into_ref_error() {
        assert_eq!(
            shift_formula_refs("=B1+2", None, Some((1, -1))),
            "=#REF!+2"
        );
    }

    #[test]
    fn references_inside_string_literals_are_not_changed() {
        assert_eq!(
            shift_formula_refs("=\"A3\"&A3", Some((2, -1)), None),
            "=\"A3\"&#REF!"
        );
    }
}
 || (bytes[i] as char).is_ascii_alphabetic()) {
            let start = i;
            let mut j = i;
            if bytes.get(j) == Some(&b'    formula: &str,
    row_shift: Option<(usize, isize)>,
    col_shift: Option<(usize, isize)>,
) -> String {
    let bytes = formula.as_bytes();
    let mut out = String::with_capacity(formula.len() + 4);
    let mut i = 0;
    let mut in_quotes = false;

    while i < bytes.len() {
        let ch = bytes[i] as char;
        if ch == '"' {
            in_quotes = !in_quotes;
            out.push(ch);
            i += 1;
            continue;
        }
        if in_quotes {
            out.push(ch);
            i += 1;
            continue;
        }

        let prev_is_ident =
            i > 0 && ((bytes[i - 1] as char).is_ascii_alphanumeric() || bytes[i - 1] == b'_');
        if !prev_is_ident && (ch == '$' || ch.is_ascii_alphabetic()) {
            let start = i;
            let mut j = i;
            let col_dollar = bytes.get(j) == Some(&b'$');
            if col_dollar {
                j += 1;
            }
            let col_start = j;
            while j < bytes.len() && (bytes[j] as char).is_ascii_alphabetic() {
                j += 1;
            }
            let col_end = j;
            let row_dollar = bytes.get(j) == Some(&b'$');
            if row_dollar {
                j += 1;
            }
            let row_start = j;
            while j < bytes.len() && (bytes[j] as char).is_ascii_digit() {
                j += 1;
            }
            let row_end = j;

            let next_is_fn_or_ident = j < bytes.len()
                && ((bytes[j] as char) == '('
                    || (bytes[j] as char).is_ascii_alphanumeric()
                    || bytes[j] == b'_');

            if !next_is_fn_or_ident
                && col_end > col_start
                && col_end - col_start <= 3
                && row_end > row_start
            {
                let col_str = &formula[col_start..col_end].to_ascii_uppercase();
                if let Ok(row_1based) = formula[row_start..row_end].parse::<usize>() {
                    let mut col_idx = 0usize;
                    let mut valid = true;
                    for b in col_str.bytes() {
                        if let Some(next) = col_idx
                            .checked_mul(26)
                            .and_then(|v| v.checked_add((b - b'A') as usize + 1))
                        {
                            col_idx = next;
                        } else {
                            valid = false;
                            break;
                        }
                    }
                    if valid && row_1based > 0 && col_idx > 0 {
                        let mut r0 = row_1based - 1;
                        let mut c0 = col_idx - 1;
                        let prev_non_space = formula[..start]
                            .bytes()
                            .rev()
                            .find(|b| !b.is_ascii_whitespace());
                        let next_non_space = formula[j..]
                            .bytes()
                            .find(|b| !b.is_ascii_whitespace());
                        let is_range_end = prev_non_space == Some(b':');
                        let is_range_start = next_non_space == Some(b':');
                        let mut deleted_reference = false;

                        if let Some((at, delta)) = row_shift {
                            if delta > 0 && r0 >= at {
                                r0 += delta as usize;
                            } else if delta < 0 {
                                if r0 > at {
                                    r0 = r0.saturating_sub((-delta) as usize);
                                } else if r0 == at {
                                    if is_range_start && !is_range_end {
                                        // 删除区域起点：后续单元格顶替起点，坐标不变。
                                    } else if is_range_end && !is_range_start {
                                        r0 = r0.saturating_sub(1);
                                    } else {
                                        deleted_reference = true;
                                    }
                                }
                            }
                        }
                        if let Some((at, delta)) = col_shift {
                            if delta > 0 && c0 >= at {
                                c0 += delta as usize;
                            } else if delta < 0 {
                                if c0 > at {
                                    c0 = c0.saturating_sub((-delta) as usize);
                                } else if c0 == at {
                                    if is_range_start && !is_range_end {
                                        // 删除区域起点：后续单元格顶替起点，坐标不变。
                                    } else if is_range_end && !is_range_start {
                                        c0 = c0.saturating_sub(1);
                                    } else {
                                        deleted_reference = true;
                                    }
                                }
                            }
                        }
                        if deleted_reference {
                            out.push_str("#REF!");
                            i = row_end;
                            continue;
                        }
                        if col_dollar {
                            out.push('$');
                        }
                        out.push_str(&col_to_excel_name(c0));
                        if row_dollar {
                            out.push('$');
                        }
                        out.push_str(&(r0 + 1).to_string());
                        i = row_end;
                        continue;
                    }
                }
            }
            out.push_str(&formula[start..start + 1]);
            i = start + 1;
            continue;
        }

        out.push(ch);
        i += 1;
    }
    out
}

#[derive(Clone, Default)]
pub struct WorkbookData {
    pub file_name: String,
    pub source_format: SourceFormat,
    pub risk_info: WorkbookRiskInfo,
    pub sheets: Vec<SheetData>,
}

#[derive(Clone, Copy, PartialEq, Eq, Default)]
pub enum NumFormatMode {
    #[default]
    Auto,
    Thousands,
    TwoDecimals,
    Percent,
}

impl NumFormatMode {
    pub fn format_cell(self, cell: &CellValue) -> String {
        if cell.kind != CellKind::Number || self == NumFormatMode::Auto {
            return cell.text.clone();
        }
        let Ok(v) = cell.text.parse::<f64>() else {
            return cell.text.clone();
        };
        match self {
            NumFormatMode::Auto => cell.text.clone(),
            NumFormatMode::Thousands => {
                let rounded = format!("{v:.4}");
                let trimmed = rounded.trim_end_matches('0').trim_end_matches('.');
                format_with_commas(trimmed)
            }
            NumFormatMode::TwoDecimals => format_with_commas(&format!("{v:.2}")),
            NumFormatMode::Percent => format!("{:.2}%", v * 100.0),
        }
    }
}

/// 综合列级临时格式与原表自带的 numFmt，格式化展示数字（百分比/货币/千分位等）
pub fn format_cell_display(
    cell: &CellValue,
    style: &CellStyle,
    col_override: NumFormatMode,
) -> String {
    if col_override != NumFormatMode::Auto {
        return col_override.format_cell(cell);
    }
    if cell.kind != CellKind::Number {
        return cell.text.clone();
    }
    let Some(raw_fmt) = &style.num_fmt else {
        return cell.text.clone();
    };
    let Ok(v) = cell.text.parse::<f64>() else {
        return cell.text.clone();
    };

    // 取正数分支格式串（分号分隔正/负/零/文本）
    let pos_fmt = raw_fmt.split(';').next().unwrap_or(raw_fmt);
    let cleaned = strip_bracket_tokens(pos_fmt);

    if cleaned.contains('%') {
        let dec = count_decimal_places(&cleaned);
        return format!("{:.*}%", dec, v * 100.0);
    }

    let currency_prefix = if cleaned.contains('¥') || cleaned.contains('￥') {
        "¥"
    } else if cleaned.contains('$') {
        "$"
    } else if cleaned.contains('€') {
        "€"
    } else if cleaned.contains('£') {
        "£"
    } else {
        ""
    };

    let has_comma = cleaned.contains(',');
    let dec = count_decimal_places(&cleaned);

    if !currency_prefix.is_empty() || has_comma || cleaned.contains("0.0") {
        let num_s = format!("{:.*}", dec, v.abs());
        let formatted = if has_comma {
            format_with_commas(&num_s)
        } else {
            num_s
        };
        return if v < 0.0 {
            format!("-{currency_prefix}{formatted}")
        } else {
            format!("{currency_prefix}{formatted}")
        };
    }

    cell.text.clone()
}

fn strip_bracket_tokens(fmt: &str) -> String {
    let mut out = String::with_capacity(fmt.len());
    let mut in_bracket = false;
    let mut in_quote = false;
    for ch in fmt.chars() {
        if ch == '"' {
            in_quote = !in_quote;
            continue;
        }
        if in_quote {
            out.push(ch);
            continue;
        }
        if ch == '[' {
            in_bracket = true;
            continue;
        }
        if ch == ']' {
            in_bracket = false;
            continue;
        }
        if !in_bracket {
            out.push(ch);
        }
    }
    out
}

fn count_decimal_places(fmt: &str) -> usize {
    let Some((_, after_dot)) = fmt.split_once('.') else {
        return 0;
    };
    after_dot
        .chars()
        .take_while(|c| *c == '0' || *c == '#')
        .count()
        .min(6)
}

#[derive(Clone, Copy, PartialEq, Eq)]
pub enum RibbonTab {
    File,
    Home,
    View,
    Data,
}

#[derive(Clone)]
pub struct SheetLayoutState {
    pub col_widths: Vec<f32>,
    pub row_heights: Vec<f32>,
    pub hidden_cols: HashSet<usize>,
    pub freeze_rows: usize,
    pub freeze_cols: usize,
    pub col_formats: HashMap<usize, NumFormatMode>,
    pub col_filters: HashMap<usize, HashSet<String>>,
    pub filter_keep_header: bool,
    pub original_rows_backup: Option<Vec<Vec<CellValue>>>,
}

impl SheetLayoutState {
    pub fn from_sheet(sheet: &SheetData) -> Self {
        let cols = sheet.col_count.max(MIN_DISPLAY_COLS);
        let rows = sheet.rows.len().max(MIN_DISPLAY_ROWS);
        let col_widths = (0..cols)
            .map(|c| {
                if let Some(&hint) = sheet.col_widths_hint.get(&c) {
                    hint.clamp(16.0, 480.0)
                } else {
                    estimate_col_width(sheet, c)
                }
            })
            .collect();
        let row_heights = (0..rows)
            .map(|r| {
                sheet
                    .row_heights_hint
                    .get(&r)
                    .copied()
                    .unwrap_or(DEFAULT_ROW_HEIGHT)
                    .clamp(14.0, 300.0)
            })
            .collect();

        Self {
            col_widths,
            row_heights,
            hidden_cols: HashSet::new(),
            freeze_rows: 0,
            freeze_cols: 0,
            col_formats: HashMap::new(),
            col_filters: HashMap::new(),
            filter_keep_header: true,
            original_rows_backup: None,
        }
    }
}

pub fn estimate_col_width(sheet: &SheetData, col: usize) -> f32 {
    let mut max_units: f32 = 0.0;
    for (r_idx, row) in sheet.rows.iter().take(250).enumerate() {
        if let Some(&m_idx) = sheet.merge_map.get(&(r_idx, col)) {
            if let Some(m) = sheet.merges.get(m_idx) {
                if m.c1 > m.c0 {
                    continue;
                }
            }
        }
        if let Some(cell) = row.get(col) {
            let units: f32 = cell
                .text
                .chars()
                .map(|ch| if ch.is_ascii() { 7.5 } else { 13.5 })
                .sum();
            max_units = max_units.max(units);
        }
    }
    if max_units <= 0.0 {
        DEFAULT_COL_WIDTH
    } else {
        (max_units + 18.0).clamp(64.0, 240.0)
    }
}

pub struct FilterModalState {
    pub col: usize,
    pub search: String,
    pub all_values: Vec<String>,
    pub checked: HashSet<String>,
    pub keep_header: bool,
}

pub struct SelectionStats {
    pub count: usize,
    pub numeric_count: usize,
    pub sum: f64,
    pub avg: f64,
    pub min: f64,
    pub max: f64,
}

#[derive(Clone)]
pub struct SheetSnapshot {
    pub sheet_idx: usize,
    pub rows: Vec<Vec<CellValue>>,
    pub formulas: HashMap<(usize, usize), String>,
    pub merges: Vec<MergeRange>,
    pub col_count: usize,
    pub col_widths: Vec<f32>,
    pub row_heights: Vec<f32>,
    pub focus: Option<(usize, usize)>,
}

#[derive(Clone)]
pub enum UndoAction {
    CellEdit {
        sheet_idx: usize,
        r: usize,
        c: usize,
        old_cell: CellValue,
        old_formula: Option<String>,
        new_cell: CellValue,
        new_formula: Option<String>,
    },
    SheetState {
        before: SheetSnapshot,
        after: SheetSnapshot,
    },
}


#[cfg(test)]
mod formula_reference_edit_tests {
    use super::shift_formula_refs;

    #[test]
    fn deleting_referenced_row_turns_single_cell_reference_into_ref_error() {
        assert_eq!(
            shift_formula_refs("=A3+1", Some((2, -1)), None),
            "=#REF!+1"
        );
    }

    #[test]
    fn deleting_range_end_shrinks_range() {
        assert_eq!(
            shift_formula_refs("=SUM(A1:A3)", Some((2, -1)), None),
            "=SUM(A1:A2)"
        );
    }

    #[test]
    fn deleting_range_start_keeps_next_row_at_range_start() {
        assert_eq!(
            shift_formula_refs("=SUM(A3:A5)", Some((2, -1)), None),
            "=SUM(A3:A4)"
        );
    }

    #[test]
    fn deleting_referenced_column_turns_single_cell_reference_into_ref_error() {
        assert_eq!(
            shift_formula_refs("=B1+2", None, Some((1, -1))),
            "=#REF!+2"
        );
    }

    #[test]
    fn references_inside_string_literals_are_not_changed() {
        assert_eq!(
            shift_formula_refs("=\"A3\"&A3", Some((2, -1)), None),
            "=\"A3\"&#REF!"
        );
    }
}
) { j += 1; }
            let col_start = j;
            while j < bytes.len() && (bytes[j] as char).is_ascii_alphabetic() { j += 1; }
            let col_end = j;
            let row_is_absolute = bytes.get(j) == Some(&b'    formula: &str,
    row_shift: Option<(usize, isize)>,
    col_shift: Option<(usize, isize)>,
) -> String {
    let bytes = formula.as_bytes();
    let mut out = String::with_capacity(formula.len() + 4);
    let mut i = 0;
    let mut in_quotes = false;

    while i < bytes.len() {
        let ch = bytes[i] as char;
        if ch == '"' {
            in_quotes = !in_quotes;
            out.push(ch);
            i += 1;
            continue;
        }
        if in_quotes {
            out.push(ch);
            i += 1;
            continue;
        }

        let prev_is_ident =
            i > 0 && ((bytes[i - 1] as char).is_ascii_alphanumeric() || bytes[i - 1] == b'_');
        if !prev_is_ident && (ch == '$' || ch.is_ascii_alphabetic()) {
            let start = i;
            let mut j = i;
            let col_dollar = bytes.get(j) == Some(&b'$');
            if col_dollar {
                j += 1;
            }
            let col_start = j;
            while j < bytes.len() && (bytes[j] as char).is_ascii_alphabetic() {
                j += 1;
            }
            let col_end = j;
            let row_dollar = bytes.get(j) == Some(&b'$');
            if row_dollar {
                j += 1;
            }
            let row_start = j;
            while j < bytes.len() && (bytes[j] as char).is_ascii_digit() {
                j += 1;
            }
            let row_end = j;

            let next_is_fn_or_ident = j < bytes.len()
                && ((bytes[j] as char) == '('
                    || (bytes[j] as char).is_ascii_alphanumeric()
                    || bytes[j] == b'_');

            if !next_is_fn_or_ident
                && col_end > col_start
                && col_end - col_start <= 3
                && row_end > row_start
            {
                let col_str = &formula[col_start..col_end].to_ascii_uppercase();
                if let Ok(row_1based) = formula[row_start..row_end].parse::<usize>() {
                    let mut col_idx = 0usize;
                    let mut valid = true;
                    for b in col_str.bytes() {
                        if let Some(next) = col_idx
                            .checked_mul(26)
                            .and_then(|v| v.checked_add((b - b'A') as usize + 1))
                        {
                            col_idx = next;
                        } else {
                            valid = false;
                            break;
                        }
                    }
                    if valid && row_1based > 0 && col_idx > 0 {
                        let mut r0 = row_1based - 1;
                        let mut c0 = col_idx - 1;
                        let prev_non_space = formula[..start]
                            .bytes()
                            .rev()
                            .find(|b| !b.is_ascii_whitespace());
                        let next_non_space = formula[j..]
                            .bytes()
                            .find(|b| !b.is_ascii_whitespace());
                        let is_range_end = prev_non_space == Some(b':');
                        let is_range_start = next_non_space == Some(b':');
                        let mut deleted_reference = false;

                        if let Some((at, delta)) = row_shift {
                            if delta > 0 && r0 >= at {
                                r0 += delta as usize;
                            } else if delta < 0 {
                                if r0 > at {
                                    r0 = r0.saturating_sub((-delta) as usize);
                                } else if r0 == at {
                                    if is_range_start && !is_range_end {
                                        // 删除区域起点：后续单元格顶替起点，坐标不变。
                                    } else if is_range_end && !is_range_start {
                                        r0 = r0.saturating_sub(1);
                                    } else {
                                        deleted_reference = true;
                                    }
                                }
                            }
                        }
                        if let Some((at, delta)) = col_shift {
                            if delta > 0 && c0 >= at {
                                c0 += delta as usize;
                            } else if delta < 0 {
                                if c0 > at {
                                    c0 = c0.saturating_sub((-delta) as usize);
                                } else if c0 == at {
                                    if is_range_start && !is_range_end {
                                        // 删除区域起点：后续单元格顶替起点，坐标不变。
                                    } else if is_range_end && !is_range_start {
                                        c0 = c0.saturating_sub(1);
                                    } else {
                                        deleted_reference = true;
                                    }
                                }
                            }
                        }
                        if deleted_reference {
                            out.push_str("#REF!");
                            i = row_end;
                            continue;
                        }
                        if col_dollar {
                            out.push('$');
                        }
                        out.push_str(&col_to_excel_name(c0));
                        if row_dollar {
                            out.push('$');
                        }
                        out.push_str(&(r0 + 1).to_string());
                        i = row_end;
                        continue;
                    }
                }
            }
            out.push_str(&formula[start..start + 1]);
            i = start + 1;
            continue;
        }

        out.push(ch);
        i += 1;
    }
    out
}

#[derive(Clone, Default)]
pub struct WorkbookData {
    pub file_name: String,
    pub source_format: SourceFormat,
    pub risk_info: WorkbookRiskInfo,
    pub sheets: Vec<SheetData>,
}

#[derive(Clone, Copy, PartialEq, Eq, Default)]
pub enum NumFormatMode {
    #[default]
    Auto,
    Thousands,
    TwoDecimals,
    Percent,
}

impl NumFormatMode {
    pub fn format_cell(self, cell: &CellValue) -> String {
        if cell.kind != CellKind::Number || self == NumFormatMode::Auto {
            return cell.text.clone();
        }
        let Ok(v) = cell.text.parse::<f64>() else {
            return cell.text.clone();
        };
        match self {
            NumFormatMode::Auto => cell.text.clone(),
            NumFormatMode::Thousands => {
                let rounded = format!("{v:.4}");
                let trimmed = rounded.trim_end_matches('0').trim_end_matches('.');
                format_with_commas(trimmed)
            }
            NumFormatMode::TwoDecimals => format_with_commas(&format!("{v:.2}")),
            NumFormatMode::Percent => format!("{:.2}%", v * 100.0),
        }
    }
}

/// 综合列级临时格式与原表自带的 numFmt，格式化展示数字（百分比/货币/千分位等）
pub fn format_cell_display(
    cell: &CellValue,
    style: &CellStyle,
    col_override: NumFormatMode,
) -> String {
    if col_override != NumFormatMode::Auto {
        return col_override.format_cell(cell);
    }
    if cell.kind != CellKind::Number {
        return cell.text.clone();
    }
    let Some(raw_fmt) = &style.num_fmt else {
        return cell.text.clone();
    };
    let Ok(v) = cell.text.parse::<f64>() else {
        return cell.text.clone();
    };

    // 取正数分支格式串（分号分隔正/负/零/文本）
    let pos_fmt = raw_fmt.split(';').next().unwrap_or(raw_fmt);
    let cleaned = strip_bracket_tokens(pos_fmt);

    if cleaned.contains('%') {
        let dec = count_decimal_places(&cleaned);
        return format!("{:.*}%", dec, v * 100.0);
    }

    let currency_prefix = if cleaned.contains('¥') || cleaned.contains('￥') {
        "¥"
    } else if cleaned.contains('$') {
        "$"
    } else if cleaned.contains('€') {
        "€"
    } else if cleaned.contains('£') {
        "£"
    } else {
        ""
    };

    let has_comma = cleaned.contains(',');
    let dec = count_decimal_places(&cleaned);

    if !currency_prefix.is_empty() || has_comma || cleaned.contains("0.0") {
        let num_s = format!("{:.*}", dec, v.abs());
        let formatted = if has_comma {
            format_with_commas(&num_s)
        } else {
            num_s
        };
        return if v < 0.0 {
            format!("-{currency_prefix}{formatted}")
        } else {
            format!("{currency_prefix}{formatted}")
        };
    }

    cell.text.clone()
}

fn strip_bracket_tokens(fmt: &str) -> String {
    let mut out = String::with_capacity(fmt.len());
    let mut in_bracket = false;
    let mut in_quote = false;
    for ch in fmt.chars() {
        if ch == '"' {
            in_quote = !in_quote;
            continue;
        }
        if in_quote {
            out.push(ch);
            continue;
        }
        if ch == '[' {
            in_bracket = true;
            continue;
        }
        if ch == ']' {
            in_bracket = false;
            continue;
        }
        if !in_bracket {
            out.push(ch);
        }
    }
    out
}

fn count_decimal_places(fmt: &str) -> usize {
    let Some((_, after_dot)) = fmt.split_once('.') else {
        return 0;
    };
    after_dot
        .chars()
        .take_while(|c| *c == '0' || *c == '#')
        .count()
        .min(6)
}

#[derive(Clone, Copy, PartialEq, Eq)]
pub enum RibbonTab {
    File,
    Home,
    View,
    Data,
}

#[derive(Clone)]
pub struct SheetLayoutState {
    pub col_widths: Vec<f32>,
    pub row_heights: Vec<f32>,
    pub hidden_cols: HashSet<usize>,
    pub freeze_rows: usize,
    pub freeze_cols: usize,
    pub col_formats: HashMap<usize, NumFormatMode>,
    pub col_filters: HashMap<usize, HashSet<String>>,
    pub filter_keep_header: bool,
    pub original_rows_backup: Option<Vec<Vec<CellValue>>>,
}

impl SheetLayoutState {
    pub fn from_sheet(sheet: &SheetData) -> Self {
        let cols = sheet.col_count.max(MIN_DISPLAY_COLS);
        let rows = sheet.rows.len().max(MIN_DISPLAY_ROWS);
        let col_widths = (0..cols)
            .map(|c| {
                if let Some(&hint) = sheet.col_widths_hint.get(&c) {
                    hint.clamp(16.0, 480.0)
                } else {
                    estimate_col_width(sheet, c)
                }
            })
            .collect();
        let row_heights = (0..rows)
            .map(|r| {
                sheet
                    .row_heights_hint
                    .get(&r)
                    .copied()
                    .unwrap_or(DEFAULT_ROW_HEIGHT)
                    .clamp(14.0, 300.0)
            })
            .collect();

        Self {
            col_widths,
            row_heights,
            hidden_cols: HashSet::new(),
            freeze_rows: 0,
            freeze_cols: 0,
            col_formats: HashMap::new(),
            col_filters: HashMap::new(),
            filter_keep_header: true,
            original_rows_backup: None,
        }
    }
}

pub fn estimate_col_width(sheet: &SheetData, col: usize) -> f32 {
    let mut max_units: f32 = 0.0;
    for (r_idx, row) in sheet.rows.iter().take(250).enumerate() {
        if let Some(&m_idx) = sheet.merge_map.get(&(r_idx, col)) {
            if let Some(m) = sheet.merges.get(m_idx) {
                if m.c1 > m.c0 {
                    continue;
                }
            }
        }
        if let Some(cell) = row.get(col) {
            let units: f32 = cell
                .text
                .chars()
                .map(|ch| if ch.is_ascii() { 7.5 } else { 13.5 })
                .sum();
            max_units = max_units.max(units);
        }
    }
    if max_units <= 0.0 {
        DEFAULT_COL_WIDTH
    } else {
        (max_units + 18.0).clamp(64.0, 240.0)
    }
}

pub struct FilterModalState {
    pub col: usize,
    pub search: String,
    pub all_values: Vec<String>,
    pub checked: HashSet<String>,
    pub keep_header: bool,
}

pub struct SelectionStats {
    pub count: usize,
    pub numeric_count: usize,
    pub sum: f64,
    pub avg: f64,
    pub min: f64,
    pub max: f64,
}

#[derive(Clone)]
pub struct SheetSnapshot {
    pub sheet_idx: usize,
    pub rows: Vec<Vec<CellValue>>,
    pub formulas: HashMap<(usize, usize), String>,
    pub merges: Vec<MergeRange>,
    pub col_count: usize,
    pub col_widths: Vec<f32>,
    pub row_heights: Vec<f32>,
    pub focus: Option<(usize, usize)>,
}

#[derive(Clone)]
pub enum UndoAction {
    CellEdit {
        sheet_idx: usize,
        r: usize,
        c: usize,
        old_cell: CellValue,
        old_formula: Option<String>,
        new_cell: CellValue,
        new_formula: Option<String>,
    },
    SheetState {
        before: SheetSnapshot,
        after: SheetSnapshot,
    },
}


#[cfg(test)]
mod formula_reference_edit_tests {
    use super::shift_formula_refs;

    #[test]
    fn deleting_referenced_row_turns_single_cell_reference_into_ref_error() {
        assert_eq!(
            shift_formula_refs("=A3+1", Some((2, -1)), None),
            "=#REF!+1"
        );
    }

    #[test]
    fn deleting_range_end_shrinks_range() {
        assert_eq!(
            shift_formula_refs("=SUM(A1:A3)", Some((2, -1)), None),
            "=SUM(A1:A2)"
        );
    }

    #[test]
    fn deleting_range_start_keeps_next_row_at_range_start() {
        assert_eq!(
            shift_formula_refs("=SUM(A3:A5)", Some((2, -1)), None),
            "=SUM(A3:A4)"
        );
    }

    #[test]
    fn deleting_referenced_column_turns_single_cell_reference_into_ref_error() {
        assert_eq!(
            shift_formula_refs("=B1+2", None, Some((1, -1))),
            "=#REF!+2"
        );
    }

    #[test]
    fn references_inside_string_literals_are_not_changed() {
        assert_eq!(
            shift_formula_refs("=\"A3\"&A3", Some((2, -1)), None),
            "=\"A3\"&#REF!"
        );
    }
}
);
            if row_is_absolute { j += 1; }
            let row_start = j;
            while j < bytes.len() && (bytes[j] as char).is_ascii_digit() { j += 1; }
            let next_is_ident = j < bytes.len()
                && ((bytes[j] as char) == '('
                    || (bytes[j] as char).is_ascii_alphanumeric()
                    || bytes[j] == b'_');
            if col_end > col_start && col_end - col_start <= 3
                && row_start < j && !next_is_ident && !row_is_absolute
            {
                if let Ok(row) = formula[row_start..j].parse::<usize>() {
                    if row > 0 {
                        if let Some(new_row) = (row as isize).checked_add(delta).filter(|v| *v > 0) {
                            out.extend_from_slice(&bytes[start..row_start]);
                            out.extend_from_slice(new_row.to_string().as_bytes());
                        } else {
                            out.extend_from_slice(b"#REF!");
                        }
                        i = j;
                        continue;
                    }
                }
            }
        }
        out.push(bytes[i]);
        i += 1;
    }
    String::from_utf8(out).unwrap_or_else(|_| formula.to_string())
}

fn shift_formula_refs(
    formula: &str,
    row_shift: Option<(usize, isize)>,
    col_shift: Option<(usize, isize)>,
) -> String {
    let bytes = formula.as_bytes();
    let mut out = String::with_capacity(formula.len() + 4);
    let mut i = 0;
    let mut in_quotes = false;

    while i < bytes.len() {
        let ch = bytes[i] as char;
        if ch == '"' {
            in_quotes = !in_quotes;
            out.push(ch);
            i += 1;
            continue;
        }
        if in_quotes {
            out.push(ch);
            i += 1;
            continue;
        }

        let prev_is_ident =
            i > 0 && ((bytes[i - 1] as char).is_ascii_alphanumeric() || bytes[i - 1] == b'_');
        if !prev_is_ident && (ch == '$' || ch.is_ascii_alphabetic()) {
            let start = i;
            let mut j = i;
            let col_dollar = bytes.get(j) == Some(&b'$');
            if col_dollar {
                j += 1;
            }
            let col_start = j;
            while j < bytes.len() && (bytes[j] as char).is_ascii_alphabetic() {
                j += 1;
            }
            let col_end = j;
            let row_dollar = bytes.get(j) == Some(&b'$');
            if row_dollar {
                j += 1;
            }
            let row_start = j;
            while j < bytes.len() && (bytes[j] as char).is_ascii_digit() {
                j += 1;
            }
            let row_end = j;

            let next_is_fn_or_ident = j < bytes.len()
                && ((bytes[j] as char) == '('
                    || (bytes[j] as char).is_ascii_alphanumeric()
                    || bytes[j] == b'_');

            if !next_is_fn_or_ident
                && col_end > col_start
                && col_end - col_start <= 3
                && row_end > row_start
            {
                let col_str = &formula[col_start..col_end].to_ascii_uppercase();
                if let Ok(row_1based) = formula[row_start..row_end].parse::<usize>() {
                    let mut col_idx = 0usize;
                    let mut valid = true;
                    for b in col_str.bytes() {
                        if let Some(next) = col_idx
                            .checked_mul(26)
                            .and_then(|v| v.checked_add((b - b'A') as usize + 1))
                        {
                            col_idx = next;
                        } else {
                            valid = false;
                            break;
                        }
                    }
                    if valid && row_1based > 0 && col_idx > 0 {
                        let mut r0 = row_1based - 1;
                        let mut c0 = col_idx - 1;
                        let prev_non_space = formula[..start]
                            .bytes()
                            .rev()
                            .find(|b| !b.is_ascii_whitespace());
                        let next_non_space = formula[j..]
                            .bytes()
                            .find(|b| !b.is_ascii_whitespace());
                        let is_range_end = prev_non_space == Some(b':');
                        let is_range_start = next_non_space == Some(b':');
                        let mut deleted_reference = false;

                        if let Some((at, delta)) = row_shift {
                            if delta > 0 && r0 >= at {
                                r0 += delta as usize;
                            } else if delta < 0 {
                                if r0 > at {
                                    r0 = r0.saturating_sub((-delta) as usize);
                                } else if r0 == at {
                                    if is_range_start && !is_range_end {
                                        // 删除区域起点：后续单元格顶替起点，坐标不变。
                                    } else if is_range_end && !is_range_start {
                                        r0 = r0.saturating_sub(1);
                                    } else {
                                        deleted_reference = true;
                                    }
                                }
                            }
                        }
                        if let Some((at, delta)) = col_shift {
                            if delta > 0 && c0 >= at {
                                c0 += delta as usize;
                            } else if delta < 0 {
                                if c0 > at {
                                    c0 = c0.saturating_sub((-delta) as usize);
                                } else if c0 == at {
                                    if is_range_start && !is_range_end {
                                        // 删除区域起点：后续单元格顶替起点，坐标不变。
                                    } else if is_range_end && !is_range_start {
                                        c0 = c0.saturating_sub(1);
                                    } else {
                                        deleted_reference = true;
                                    }
                                }
                            }
                        }
                        if deleted_reference {
                            out.push_str("#REF!");
                            i = row_end;
                            continue;
                        }
                        if col_dollar {
                            out.push('$');
                        }
                        out.push_str(&col_to_excel_name(c0));
                        if row_dollar {
                            out.push('$');
                        }
                        out.push_str(&(r0 + 1).to_string());
                        i = row_end;
                        continue;
                    }
                }
            }
            out.push_str(&formula[start..start + 1]);
            i = start + 1;
            continue;
        }

        out.push(ch);
        i += 1;
    }
    out
}

#[derive(Clone, Default)]
pub struct WorkbookData {
    pub file_name: String,
    pub source_format: SourceFormat,
    pub risk_info: WorkbookRiskInfo,
    pub sheets: Vec<SheetData>,
}

#[derive(Clone, Copy, PartialEq, Eq, Default)]
pub enum NumFormatMode {
    #[default]
    Auto,
    Thousands,
    TwoDecimals,
    Percent,
}

impl NumFormatMode {
    pub fn format_cell(self, cell: &CellValue) -> String {
        if cell.kind != CellKind::Number || self == NumFormatMode::Auto {
            return cell.text.clone();
        }
        let Ok(v) = cell.text.parse::<f64>() else {
            return cell.text.clone();
        };
        match self {
            NumFormatMode::Auto => cell.text.clone(),
            NumFormatMode::Thousands => {
                let rounded = format!("{v:.4}");
                let trimmed = rounded.trim_end_matches('0').trim_end_matches('.');
                format_with_commas(trimmed)
            }
            NumFormatMode::TwoDecimals => format_with_commas(&format!("{v:.2}")),
            NumFormatMode::Percent => format!("{:.2}%", v * 100.0),
        }
    }
}

/// 综合列级临时格式与原表自带的 numFmt，格式化展示数字（百分比/货币/千分位等）
pub fn format_cell_display(
    cell: &CellValue,
    style: &CellStyle,
    col_override: NumFormatMode,
) -> String {
    if col_override != NumFormatMode::Auto {
        return col_override.format_cell(cell);
    }
    if cell.kind != CellKind::Number {
        return cell.text.clone();
    }
    let Some(raw_fmt) = &style.num_fmt else {
        return cell.text.clone();
    };
    let Ok(v) = cell.text.parse::<f64>() else {
        return cell.text.clone();
    };

    // 取正数分支格式串（分号分隔正/负/零/文本）
    let pos_fmt = raw_fmt.split(';').next().unwrap_or(raw_fmt);
    let cleaned = strip_bracket_tokens(pos_fmt);

    if cleaned.contains('%') {
        let dec = count_decimal_places(&cleaned);
        return format!("{:.*}%", dec, v * 100.0);
    }

    let currency_prefix = if cleaned.contains('¥') || cleaned.contains('￥') {
        "¥"
    } else if cleaned.contains('$') {
        "$"
    } else if cleaned.contains('€') {
        "€"
    } else if cleaned.contains('£') {
        "£"
    } else {
        ""
    };

    let has_comma = cleaned.contains(',');
    let dec = count_decimal_places(&cleaned);

    if !currency_prefix.is_empty() || has_comma || cleaned.contains("0.0") {
        let num_s = format!("{:.*}", dec, v.abs());
        let formatted = if has_comma {
            format_with_commas(&num_s)
        } else {
            num_s
        };
        return if v < 0.0 {
            format!("-{currency_prefix}{formatted}")
        } else {
            format!("{currency_prefix}{formatted}")
        };
    }

    cell.text.clone()
}

fn strip_bracket_tokens(fmt: &str) -> String {
    let mut out = String::with_capacity(fmt.len());
    let mut in_bracket = false;
    let mut in_quote = false;
    for ch in fmt.chars() {
        if ch == '"' {
            in_quote = !in_quote;
            continue;
        }
        if in_quote {
            out.push(ch);
            continue;
        }
        if ch == '[' {
            in_bracket = true;
            continue;
        }
        if ch == ']' {
            in_bracket = false;
            continue;
        }
        if !in_bracket {
            out.push(ch);
        }
    }
    out
}

fn count_decimal_places(fmt: &str) -> usize {
    let Some((_, after_dot)) = fmt.split_once('.') else {
        return 0;
    };
    after_dot
        .chars()
        .take_while(|c| *c == '0' || *c == '#')
        .count()
        .min(6)
}

#[derive(Clone, Copy, PartialEq, Eq)]
pub enum RibbonTab {
    File,
    Home,
    View,
    Data,
}

#[derive(Clone)]
pub struct SheetLayoutState {
    pub col_widths: Vec<f32>,
    pub row_heights: Vec<f32>,
    pub hidden_cols: HashSet<usize>,
    pub freeze_rows: usize,
    pub freeze_cols: usize,
    pub col_formats: HashMap<usize, NumFormatMode>,
    pub col_filters: HashMap<usize, HashSet<String>>,
    pub filter_keep_header: bool,
    pub original_rows_backup: Option<Vec<Vec<CellValue>>>,
}

impl SheetLayoutState {
    pub fn from_sheet(sheet: &SheetData) -> Self {
        let cols = sheet.col_count.max(MIN_DISPLAY_COLS);
        let rows = sheet.rows.len().max(MIN_DISPLAY_ROWS);
        let col_widths = (0..cols)
            .map(|c| {
                if let Some(&hint) = sheet.col_widths_hint.get(&c) {
                    hint.clamp(16.0, 480.0)
                } else {
                    estimate_col_width(sheet, c)
                }
            })
            .collect();
        let row_heights = (0..rows)
            .map(|r| {
                sheet
                    .row_heights_hint
                    .get(&r)
                    .copied()
                    .unwrap_or(DEFAULT_ROW_HEIGHT)
                    .clamp(14.0, 300.0)
            })
            .collect();

        Self {
            col_widths,
            row_heights,
            hidden_cols: HashSet::new(),
            freeze_rows: 0,
            freeze_cols: 0,
            col_formats: HashMap::new(),
            col_filters: HashMap::new(),
            filter_keep_header: true,
            original_rows_backup: None,
        }
    }
}

pub fn estimate_col_width(sheet: &SheetData, col: usize) -> f32 {
    let mut max_units: f32 = 0.0;
    for (r_idx, row) in sheet.rows.iter().take(250).enumerate() {
        if let Some(&m_idx) = sheet.merge_map.get(&(r_idx, col)) {
            if let Some(m) = sheet.merges.get(m_idx) {
                if m.c1 > m.c0 {
                    continue;
                }
            }
        }
        if let Some(cell) = row.get(col) {
            let units: f32 = cell
                .text
                .chars()
                .map(|ch| if ch.is_ascii() { 7.5 } else { 13.5 })
                .sum();
            max_units = max_units.max(units);
        }
    }
    if max_units <= 0.0 {
        DEFAULT_COL_WIDTH
    } else {
        (max_units + 18.0).clamp(64.0, 240.0)
    }
}

pub struct FilterModalState {
    pub col: usize,
    pub search: String,
    pub all_values: Vec<String>,
    pub checked: HashSet<String>,
    pub keep_header: bool,
}

pub struct SelectionStats {
    pub count: usize,
    pub numeric_count: usize,
    pub sum: f64,
    pub avg: f64,
    pub min: f64,
    pub max: f64,
}

#[derive(Clone)]
pub struct SheetSnapshot {
    pub sheet_idx: usize,
    pub rows: Vec<Vec<CellValue>>,
    pub formulas: HashMap<(usize, usize), String>,
    pub merges: Vec<MergeRange>,
    pub col_count: usize,
    pub col_widths: Vec<f32>,
    pub row_heights: Vec<f32>,
    pub focus: Option<(usize, usize)>,
}

#[derive(Clone)]
pub enum UndoAction {
    CellEdit {
        sheet_idx: usize,
        r: usize,
        c: usize,
        old_cell: CellValue,
        old_formula: Option<String>,
        new_cell: CellValue,
        new_formula: Option<String>,
    },
    SheetState {
        before: SheetSnapshot,
        after: SheetSnapshot,
    },
}


#[cfg(test)]
mod formula_reference_edit_tests {
    use super::shift_formula_refs;

    #[test]
    fn deleting_referenced_row_turns_single_cell_reference_into_ref_error() {
        assert_eq!(
            shift_formula_refs("=A3+1", Some((2, -1)), None),
            "=#REF!+1"
        );
    }

    #[test]
    fn deleting_range_end_shrinks_range() {
        assert_eq!(
            shift_formula_refs("=SUM(A1:A3)", Some((2, -1)), None),
            "=SUM(A1:A2)"
        );
    }

    #[test]
    fn deleting_range_start_keeps_next_row_at_range_start() {
        assert_eq!(
            shift_formula_refs("=SUM(A3:A5)", Some((2, -1)), None),
            "=SUM(A3:A4)"
        );
    }

    #[test]
    fn deleting_referenced_column_turns_single_cell_reference_into_ref_error() {
        assert_eq!(
            shift_formula_refs("=B1+2", None, Some((1, -1))),
            "=#REF!+2"
        );
    }

    #[test]
    fn references_inside_string_literals_are_not_changed() {
        assert_eq!(
            shift_formula_refs("=\"A3\"&A3", Some((2, -1)), None),
            "=\"A3\"&#REF!"
        );
    }
}


#[cfg(test)]
mod row_sort_formula_tests {
    use super::{translate_formula_for_row_move, CellValue, SheetData};

    #[test]
    fn moved_formula_adjusts_relative_row_references() {
        assert_eq!(translate_formula_for_row_move("=A2+$B3+C$4+$D$5", 2), "=A4+$B5+C$4+$D$5");
    }

    #[test]
    fn moved_formula_preserves_string_literals_and_sheet_names() {
        assert_eq!(
            translate_formula_for_row_move("='销售 数据'!A2&\"A2\"+Sheet2!B3", -1),
            "='销售 数据'!A1&\"A2\"+Sheet2!B2"
        );
    }

    #[test]
    fn moved_formula_does_not_allow_row_zero() {
        assert_eq!(translate_formula_for_row_move("=A1+1", -1), "=#REF!+1");
    }

    #[test]
    fn reorder_rows_moves_formula_positions_and_rebases_formula() {
        let mut sheet = SheetData::default();
        sheet.rows = vec![
            vec![CellValue::infer_from_text("a".into())],
            vec![CellValue::infer_from_text("b".into())],
            vec![CellValue::infer_from_text("c".into())],
        ];
        sheet.formulas.insert((1, 1), "=A2*2".into());
        assert!(sheet.reorder_rows(&[0, 2, 1]));
        assert_eq!(sheet.rows[1][0].text, "c");
        assert_eq!(sheet.formulas.get(&(2, 1)).map(String::as_str), Some("=A3*2"));
    }

    #[test]
    fn reorder_rows_rejects_invalid_permutation() {
        let mut sheet = SheetData::default();
        sheet.rows = vec![vec![], vec![]];
        assert!(!sheet.reorder_rows(&[0, 0]));
    }
}
