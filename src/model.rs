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

#[derive(Clone, Default, Debug, PartialEq, Eq)]
pub struct DefinedName {
    pub name: String,
    /// OOXML definedName 元素的公式文本，不含前导等号。
    pub formula: String,
    /// None 表示工作簿级名称；Some(index) 表示工作表级名称。
    pub local_sheet_id: Option<usize>,
    pub hidden: bool,
}

#[derive(Clone, Default, Debug, PartialEq, Eq)]
pub struct ExternalWorkbookDefinedName {
    pub name: String,
    pub formula: String,
}

#[derive(Clone, Copy, Default, Debug, PartialEq, Eq)]
pub struct ExternalSheetReference {
    pub supbook_index: u16,
    pub first_sheet_index: u16,
    pub last_sheet_index: u16,
}

#[derive(Clone, Default, Debug, PartialEq, Eq)]
pub struct ExternalWorkbookLink {
    /// BIFF SUPBOOK table index; None for OOXML externalLink parts.
    pub supbook_index: Option<u16>,
    pub target: Option<String>,
    pub sheet_names: Vec<String>,
    pub defined_names: Vec<ExternalWorkbookDefinedName>,
    /// 原始 OOXML externalLink 部件路径与字节；BIFF 来源为空。
    pub ooxml_part_path: Option<String>,
    pub ooxml_xml: Option<Vec<u8>>,
    pub ooxml_rels_xml: Option<Vec<u8>>,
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
    /// 已解析的外部工作簿链接元数据；写入器尚未完成原始部件回写，风险提示继续保留。
    pub external_workbook_links: Vec<ExternalWorkbookLink>,
    /// BIFF EXTERNSHEET 的 XTI 索引映射，供外部 3D 公式引用解析使用。
    pub external_sheet_references: Vec<ExternalSheetReference>,
    /// 元数据扫描不完整时必须禁止覆盖原文件，避免把未知扩展内容当成不存在。
    pub metadata_scan_incomplete: bool,
    /// 当前模型/写入器无法保留的 OOXML 扩展部件或工作表功能。
    pub has_unsupported_parts: bool,
    pub defined_names_count: usize,
    pub defined_names: Vec<DefinedName>,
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
            let raw_ooxml_links_preservable = !self.external_workbook_links.is_empty()
                && self.external_workbook_links.iter().all(|link| {
                    link.supbook_index.is_none()
                        && link.ooxml_part_path.is_some()
                        && link.ooxml_xml.is_some()
                        && link.ooxml_rels_xml.is_some()
                });
            if raw_ooxml_links_preservable {
                list.push("检测到外部工作簿链接；原始链接部件及关系会随另存保留，但外部公式引用和缓存值仍需在 WPS/Excel 中验证。".to_string());
            } else {
                list.push("检测到外部工作簿链接，当前保存无法保证保留全部外部链接元数据。".to_string());
            }
        }
        if self.defined_names_count > self.defined_names.len() {
            list.push(format!(
                "检测到 {} 个命名定义，但仅成功读取 {} 个；未读取的名称无法保证写回。",
                self.defined_names_count,
                self.defined_names.len()
            ));
        }
        if self.metadata_scan_incomplete {
            list.push("原工作簿元数据扫描不完整，无法确认是否存在未支持的宏、图表或扩展对象；已禁止直接覆盖原文件。".to_string());
        }
        if self.has_unsupported_parts {
            let warning = match source_format {
                SourceFormat::EtOle2 => {
                    "检测到 ET/BIFF 专有内容无法由当前解析器完整建模；导出为 .xlsx 时，这些专有对象或记录可能无法保留。"
                }
                SourceFormat::EtOoxml => {
                    "检测到 ET OOXML 扩展部件或未支持的工作表功能；导出为 .xlsx 时，这些内容可能无法保留。"
                }
                _ => {
                    "检测到当前程序无法完整保留的 OOXML 扩展部件或工作表功能（例如超链接、表格、VeryHidden 状态、页面设置等）；请另存为 .xlsx，原文件不会被覆盖。"
                }
            };
            list.push(warning.to_string());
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
            || self.defined_names_count > self.defined_names.len()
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
    /// 字体下划线；读取 OOXML/BIFF 并在界面和 XLSX 导出中保留。
    pub underline: bool,
    /// 字体删除线。
    pub strikeout: bool,
    /// 原始字体名称；界面可能使用回退字体，但另存时保留字体族。
    pub font_name: Option<String>,
    pub font_size: Option<f32>,
    pub font_color: Option<[u8; 3]>,
    /// OOXML/BIFF 文本旋转角度（原始格式值）。
    pub text_rotation: Option<u16>,
    /// 文本缩进级别。
    pub indent: u8,
    /// 缩小字体以适应单元格。
    pub shrink_to_fit: bool,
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

/// XLSX 自动筛选范围（含表头行，坐标为从 0 开始）。
#[derive(Clone, Copy, Debug, PartialEq, Eq)]
pub struct AutoFilterRange {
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
    pub auto_filter_range: Option<AutoFilterRange>,
    /// 原始 OOXML autoFilter 元素（含 filterColumn / sortState），用于无损往返保留。
    pub auto_filter_xml: Option<String>,
    pub merge_map: HashMap<(usize, usize), usize>,
    pub styles: Vec<CellStyle>,
    pub col_widths_hint: HashMap<usize, f32>,
    pub row_heights_hint: HashMap<usize, f32>,
    pub hidden_rows_hint: HashSet<usize>,
    pub hidden_cols_hint: HashSet<usize>,
    /// XLSX OOXML 冻结窗格提示：冻结的顶部行数。
    pub freeze_rows_hint: usize,
    /// XLSX OOXML 冻结窗格提示：冻结的左侧列数。
    pub freeze_cols_hint: usize,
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
            col_count: 0,
        }
    }
}

fn shift_index_map_on_insert<T>(map: &mut HashMap<usize, T>, at: usize) {
    let old = std::mem::take(map);
    for (index, value) in old {
        map.insert(if index >= at { index.saturating_add(1) } else { index }, value);
    }
}

fn shift_index_set_on_insert(set: &mut HashSet<usize>, at: usize) {
    let old = std::mem::take(set);
    set.extend(old.into_iter().map(|index| {
        if index >= at { index.saturating_add(1) } else { index }
    }));
}

fn shift_index_map_on_delete<T>(map: &mut HashMap<usize, T>, at: usize) {
    let old = std::mem::take(map);
    for (index, value) in old {
        if index != at {
            map.insert(if index > at { index - 1 } else { index }, value);
        }
    }
}

fn shift_index_set_on_delete(set: &mut HashSet<usize>, at: usize) {
    let old = std::mem::take(set);
    set.extend(old.into_iter().filter_map(|index| {
        if index == at { None } else if index > at { Some(index - 1) } else { Some(index) }
    }));
}

fn shift_filter_axis(start: usize, end: usize, at: usize, delta: isize) -> Option<(usize, usize)> {
    if delta > 0 {
        let amount = delta as usize;
        if at <= start {
            Some((start.saturating_add(amount), end.saturating_add(amount)))
        } else if at <= end {
            Some((start, end.saturating_add(amount)))
        } else {
            Some((start, end))
        }
    } else if delta < 0 {
        let amount = (-delta) as usize;
        if at < start {
            Some((start.saturating_sub(amount), end.saturating_sub(amount)))
        } else if at <= end {
            if start == end {
                None
            } else if at == start {
                Some((start, end.saturating_sub(amount)))
            } else {
                Some((start, end.saturating_sub(amount)))
            }
        } else {
            Some((start, end))
        }
    } else {
        Some((start, end))
    }
}

fn map_xml_tag_attribute(
    xml: &str,
    tag_name: &str,
    attribute: &str,
    mut map_value: impl FnMut(&str) -> Option<String>,
) -> String {
    let mut output = String::with_capacity(xml.len() + 16);
    let mut cursor = 0;
    let open = format!("<{tag_name}");
    let needle = format!("{attribute}=");
    while let Some(relative) = xml[cursor..].find('<') {
        let tag_start = cursor + relative;
        output.push_str(&xml[cursor..tag_start]);
        if !xml[tag_start..].starts_with(&open) {
            output.push('<');
            cursor = tag_start + 1;
            continue;
        }
        let name_end = tag_start + open.len();
        if xml.as_bytes().get(name_end).is_some_and(|b| !b.is_ascii_whitespace() && *b != b'>' && *b != b'/') {
            output.push('<');
            cursor = tag_start + 1;
            continue;
        }
        let Some(relative_end) = xml[tag_start..].find('>') else {
            output.push_str(&xml[tag_start..]);
            return output;
        };
        let tag_end = tag_start + relative_end + 1;
        let tag = &xml[tag_start..tag_end];
        if let Some(attribute_start) = tag.find(&needle) {
            let value_start = attribute_start + needle.len();
            if let Some(quote) = tag.as_bytes().get(value_start).copied().filter(|q| *q == b'"' || *q == b'\'') {
                let content_start = value_start + 1;
                if let Some(relative_value_end) = tag[content_start..].find(quote as char) {
                    let content_end = content_start + relative_value_end;
                    if let Some(new_value) = map_value(&tag[content_start..content_end]) {
                        output.push_str(&tag[..content_start]);
                        output.push_str(&new_value);
                        output.push_str(&tag[content_end..]);
                    } else {
                        output.push_str(tag);
                    }
                } else {
                    output.push_str(tag);
                }
            } else {
                output.push_str(tag);
            }
        } else {
            output.push_str(tag);
        }
        cursor = tag_end;
    }
    output.push_str(&xml[cursor..]);
    output
}

fn remove_filter_column(xml: &str, target_col_id: usize) -> String {
    let mut output = String::with_capacity(xml.len());
    let mut cursor = 0;
    while let Some(relative) = xml[cursor..].find("<filterColumn") {
        let start = cursor + relative;
        output.push_str(&xml[cursor..start]);
        let Some(relative_end) = xml[start..].find('>') else {
            output.push_str(&xml[start..]);
            return output;
        };
        let end = start + relative_end + 1;
        let tag = &xml[start..end];
        let col_id = tag.find("colId=").and_then(|pos| {
            let value_start = pos + "colId=".len();
            let quote = tag.as_bytes().get(value_start).copied()?;
            if quote != b'"' && quote != b'\'' { return None; }
            let content_start = value_start + 1;
            let value_end = content_start + tag[content_start..].find(quote as char)?;
            tag[content_start..value_end].parse::<usize>().ok()
        });
        if col_id == Some(target_col_id) {
            if tag.trim_end().ends_with("/>") {
                cursor = end;
            } else if let Some(close_relative) = xml[end..].find("</filterColumn>") {
                cursor = end + close_relative + "</filterColumn>".len();
            } else {
                output.push_str(tag);
                cursor = end;
            }
        } else {
            output.push_str(tag);
            cursor = end;
        }
    }
    output.push_str(&xml[cursor..]);
    output
}

fn format_auto_filter_range(range: AutoFilterRange) -> String {
    format!(
        "{}{}:{}{}",
        col_to_excel_name(range.c0),
        range.r0 + 1,
        col_to_excel_name(range.c1),
        range.r1 + 1
    )
}

fn parse_cell_reference_column(reference: &str) -> Option<usize> {
    let value = reference.trim().trim_start_matches('
impl SheetData {
    fn adjust_auto_filter_for_edit(
        &mut self,
        row_shift: Option<(usize, isize)>,
        col_shift: Option<(usize, isize)>,
    ) {
        let Some(old_range) = self.auto_filter_range else { return };
        let mut next = old_range;
        if let Some((at, delta)) = row_shift {
            let Some((r0, r1)) = shift_filter_axis(next.r0, next.r1, at, delta) else {
                self.auto_filter_range = None;
                self.auto_filter_xml = None;
                return;
            };
            next.r0 = r0;
            next.r1 = r1;
        }
        if let Some((at, delta)) = col_shift {
            let Some((c0, c1)) = shift_filter_axis(next.c0, next.c1, at, delta) else {
                self.auto_filter_range = None;
                self.auto_filter_xml = None;
                return;
            };
            next.c0 = c0;
            next.c1 = c1;
        }
        self.auto_filter_range = Some(next);

        let Some(mut xml) = self.auto_filter_xml.take() else { return };
        if let Some((at, delta)) = row_shift {
            for tag in ["sortState", "sortCondition"] {
                xml = map_xml_tag_attribute(&xml, tag, "ref", |value| {
                    Some(shift_formula_refs(&format!("={value}"), Some((at, delta)), None).trim_start_matches('=').to_string())
                });
            }
        }
        if let Some((at, delta)) = col_shift {
            if delta < 0 && at >= old_range.c0 && at <= old_range.c1 {
                xml = remove_sort_conditions_for_column(&xml, at);
            }
            for tag in ["sortState", "sortCondition"] {
                xml = map_xml_tag_attribute(&xml, tag, "ref", |value| {
                    Some(shift_formula_refs(&format!("={value}"), None, Some((at, delta))).trim_start_matches('=').to_string())
                });
            }
            if delta < 0 && at >= old_range.c0 && at <= old_range.c1 {
                let removed_id = at - old_range.c0;
                xml = remove_filter_column(&xml, removed_id);
                xml = map_xml_tag_attribute(&xml, "filterColumn", "colId", |value| {
                    value.parse::<usize>().ok().map(|id| {
                        if id > removed_id { (id - 1).to_string() } else { id.to_string() }
                    })
                });
            } else if delta > 0 && at > old_range.c0 && at <= old_range.c1 {
                let inserted_id = at - old_range.c0;
                xml = map_xml_tag_attribute(&xml, "filterColumn", "colId", |value| {
                    value.parse::<usize>().ok().map(|id| {
                        if id >= inserted_id { (id + delta as usize).to_string() } else { id.to_string() }
                    })
                });
            }
        }
        let new_ref = format_auto_filter_range(next);
        xml = map_xml_tag_attribute(&xml, "autoFilter", "ref", |_| Some(new_ref.clone()));
        self.auto_filter_xml = Some(xml);
    }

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
        // 行标题允许点击当前已用区域之外的空白行；模型层统一将其安全折算为末尾插入。
        // 公式与合并区域必须使用实际插入位置，不能再用越界的原始 at。
        let at = at.min(self.rows.len());
        shift_index_map_on_insert(&mut self.row_heights_hint, at);
        shift_index_set_on_insert(&mut self.hidden_rows_hint, at);
        if at < self.freeze_rows_hint { self.freeze_rows_hint += 1; }
        self.adjust_auto_filter_for_edit(Some((at, 1)), None);
        self.rows.insert(at, Vec::new());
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
            shift_index_map_on_delete(&mut self.row_heights_hint, at);
            shift_index_set_on_delete(&mut self.hidden_rows_hint, at);
            if at < self.freeze_rows_hint { self.freeze_rows_hint = self.freeze_rows_hint.saturating_sub(1); }
            self.adjust_auto_filter_for_edit(Some((at, -1)), None);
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
        shift_index_map_on_insert(&mut self.col_widths_hint, at);
        shift_index_set_on_insert(&mut self.hidden_cols_hint, at);
        if at < self.freeze_cols_hint { self.freeze_cols_hint += 1; }
        self.adjust_auto_filter_for_edit(None, Some((at, 1)));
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
        let old_hidden_rows = std::mem::take(&mut self.hidden_rows_hint);
        self.hidden_rows_hint = old_hidden_rows.into_iter().map(|old_row| {
            row_map.get(old_row).copied().unwrap_or(old_row)
        }).collect();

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
        if at < self.col_count {
            shift_index_map_on_delete(&mut self.col_widths_hint, at);
            shift_index_set_on_delete(&mut self.hidden_cols_hint, at);
            if at < self.freeze_cols_hint { self.freeze_cols_hint = self.freeze_cols_hint.saturating_sub(1); }
            self.adjust_auto_filter_for_edit(None, Some((at, -1)));
        }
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
    if delta == 0 {
        return formula.to_string();
    }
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
        if !prev_is_ident && (bytes[i] == b'$' || (bytes[i] as char).is_ascii_alphabetic()) {
            let start_ref = i;
            let mut j = i;
            let col_is_absolute = bytes.get(j) == Some(&b'$');
            if col_is_absolute {
                j += 1;
            }
            let col_start = j;
            while j < bytes.len() && (bytes[j] as char).is_ascii_alphabetic() {
                j += 1;
            }
            let col_end = j;
            let row_is_absolute = bytes.get(j) == Some(&b'$');
            if row_is_absolute {
                j += 1;
            }
            let row_start = j;
            while j < bytes.len() && (bytes[j] as char).is_ascii_digit() {
                j += 1;
            }

            let next_is_ident = j < bytes.len()
                && ((bytes[j] as char) == '('
                    || (bytes[j] as char).is_ascii_alphanumeric()
                    || bytes[j] == b'_');
            if col_end > col_start
                && col_end - col_start <= 3
                && row_start < j
                && !next_is_ident
            {
                if let Ok(row) = formula[row_start..j].parse::<usize>() {
                    if row > 0 {
                        if row_is_absolute {
                            out.extend_from_slice(&bytes[start_ref..j]);
                        } else if let Some(new_row) =
                            (row as isize).checked_add(delta).filter(|value| *value > 0)
                        {
                            out.extend_from_slice(&bytes[start_ref..row_start]);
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
    pub original_formulas_backup: Option<HashMap<(usize, usize), String>>,
    pub original_row_heights_backup: Option<Vec<f32>>,
    pub original_row_heights_hint_backup: Option<HashMap<usize, f32>>,
    pub original_hidden_rows_backup: Option<HashSet<usize>>,
    pub original_merges_backup: Option<Vec<MergeRange>>,
}

impl SheetLayoutState {
    pub fn clear_sort_backup(&mut self) {
        self.original_rows_backup = None;
        self.original_formulas_backup = None;
        self.original_row_heights_backup = None;
        self.original_row_heights_hint_backup = None;
        self.original_hidden_rows_backup = None;
        self.original_merges_backup = None;
    }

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
            hidden_cols: sheet.hidden_cols_hint.clone(),
            freeze_rows: sheet.freeze_rows_hint,
            freeze_cols: sheet.freeze_cols_hint,
            col_formats: HashMap::new(),
            col_filters: HashMap::new(),
            filter_keep_header: true,
            original_rows_backup: None,
            original_formulas_backup: None,
            original_row_heights_backup: None,
            original_row_heights_hint_backup: None,
            original_hidden_rows_backup: None,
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

#[derive(Clone, Copy, Debug, PartialEq, Eq)]
pub enum SelectionKind {
    Cells,
    Rows,
    Columns,
}

/// 一个连续选区。多个实例组成工作表的非连续选区集合。
#[derive(Clone, Copy, Debug, PartialEq, Eq)]
pub struct SelectionRange {
    pub r0: usize,
    pub c0: usize,
    pub r1: usize,
    pub c1: usize,
    pub kind: SelectionKind,
}

impl SelectionRange {
    pub fn new(
        r0: usize,
        c0: usize,
        r1: usize,
        c1: usize,
        kind: SelectionKind,
    ) -> Self {
        Self {
            r0: r0.min(r1),
            c0: c0.min(c1),
            r1: r0.max(r1),
            c1: c0.max(c1),
            kind,
        }
    }

    pub fn bounds(self) -> (usize, usize, usize, usize) {
        (self.r0, self.c0, self.r1, self.c1)
    }

    pub fn area(self) -> usize {
        self.r1.saturating_sub(self.r0).saturating_add(1)
            .saturating_mul(self.c1.saturating_sub(self.c0).saturating_add(1))
    }

    pub fn contains(self, row: usize, col: usize) -> bool {
        row >= self.r0 && row <= self.r1 && col >= self.c0 && col <= self.c1
    }

    fn subtract(self, cut: Self) -> Vec<Self> {
        let ir0 = self.r0.max(cut.r0);
        let ic0 = self.c0.max(cut.c0);
        let ir1 = self.r1.min(cut.r1);
        let ic1 = self.c1.min(cut.c1);
        if ir0 > ir1 || ic0 > ic1 {
            return vec![self];
        }

        let mut parts = Vec::with_capacity(4);
        let piece_kind = if self.kind == SelectionKind::Rows
            && cut.kind == SelectionKind::Rows
            && self.c0 == cut.c0 && self.c1 == cut.c1 {
            SelectionKind::Rows
        } else if self.kind == SelectionKind::Columns
            && cut.kind == SelectionKind::Columns
            && self.r0 == cut.r0 && self.r1 == cut.r1 {
            SelectionKind::Columns
        } else {
            SelectionKind::Cells
        };
        let mut push = |r0, c0, r1, c1| {
            if r0 <= r1 && c0 <= c1 {
                parts.push(Self::new(r0, c0, r1, c1, piece_kind));
            }
        };
        if self.r0 < ir0 {
            push(self.r0, self.c0, ir0 - 1, self.c1);
        }
        if ir1 < self.r1 {
            push(ir1 + 1, self.c0, self.r1, self.c1);
        }
        if self.c0 < ic0 {
            push(ir0, self.c0, ir1, ic0 - 1);
        }
        if ic1 < self.c1 {
            push(ir0, ic1 + 1, ir1, self.c1);
        }
        parts
    }
}

/// 将新区域并入选区集合，不重复覆盖已选中的单元格。
pub fn add_selection_range(
    ranges: &mut Vec<SelectionRange>,
    target: SelectionRange,
) {
    if target.kind != SelectionKind::Cells {
        let existing = std::mem::take(ranges);
        for current in existing {
            ranges.extend(current.subtract(target));
        }
        ranges.push(target);
        ranges.sort_by_key(|r| (r.r0, r.c0, r.r1, r.c1));
        return;
    }

    let mut uncovered = vec![target];
    for current in ranges.iter().copied() {
        let mut next = Vec::new();
        for piece in uncovered {
            next.extend(piece.subtract(current));
        }
        uncovered = next;
        if uncovered.is_empty() {
            break;
        }
    }
    ranges.extend(uncovered);
    ranges.sort_by_key(|r| (r.r0, r.c0, r.r1, r.c1));
}

pub fn toggle_axis_selection_range(
    ranges: &mut Vec<SelectionRange>,
    target: SelectionRange,
) {
    // 行/列选区也使用对称差，保证一次 Ctrl 操作可跨越多个已有片段撤销选择。
    toggle_selection_range(ranges, target);
}

/// 对一个新选区执行 Ctrl 式对称差：未选中的部分加入，已选中的交集移除。
/// 输入和输出的矩形互不重叠，因此后续复制、统计和格式操作不会重复处理单元格。
pub fn toggle_selection_range(
    ranges: &mut Vec<SelectionRange>,
    target: SelectionRange,
) {
    let existing = std::mem::take(ranges);
    let mut uncovered = vec![target];
    let mut result = Vec::new();

    for current in existing {
        result.extend(current.subtract(target));
        let mut next_uncovered = Vec::new();
        for piece in uncovered {
            next_uncovered.extend(piece.subtract(current));
        }
        uncovered = next_uncovered;
    }

    result.extend(uncovered);
    result.sort_by_key(|r| (r.r0, r.c0, r.r1, r.c1));
    *ranges = result;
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
    pub styles: Vec<CellStyle>,
    pub col_count: usize,
    pub col_widths: Vec<f32>,
    pub row_heights: Vec<f32>,
    pub row_heights_hint: HashMap<usize, f32>,
    pub col_widths_hint: HashMap<usize, f32>,
    pub hidden_rows_hint: HashSet<usize>,
    pub hidden_cols_hint: HashSet<usize>,
    pub auto_filter_range: Option<AutoFilterRange>,
    pub auto_filter_xml: Option<String>,
    pub freeze_rows_hint: usize,
    pub freeze_cols_hint: usize,
    pub layout_hidden_cols: HashSet<usize>,
    pub layout_freeze_rows: usize,
    pub layout_freeze_cols: usize,
    pub layout_col_formats: HashMap<usize, NumFormatMode>,
    pub layout_col_filters: HashMap<usize, HashSet<String>>,
    pub layout_filter_keep_header: bool,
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


#[cfg(test)]
mod row_insert_and_risk_regression_tests {
    use super::{CellValue, DefinedName, SheetData, SourceFormat, WorkbookRiskInfo};

    #[test]
    fn inserting_after_visible_blank_rows_appends_safely() {
        let mut sheet = SheetData::default();
        sheet.rows = vec![
            vec![CellValue::infer_from_text("first".to_string())],
            vec![CellValue::infer_from_text("second".to_string())],
        ];
        sheet.insert_row_at(10_000);
        assert_eq!(sheet.rows.len(), 3);
        assert!(sheet.rows[2].is_empty());
    }

    #[test]
    fn fully_loaded_public_defined_names_do_not_trigger_loss_warning() {
        let risk = WorkbookRiskInfo {
            defined_names_count: 2,
            defined_names: vec![
                DefinedName {
                    name: "Print_Area".to_string(),
                    formula: "Sheet1!$A$1:$D$20".to_string(),
                    local_sheet_id: Some(0),
                    hidden: false,
                },
                DefinedName {
                    name: "Rate".to_string(),
                    formula: "0.05".to_string(),
                    local_sheet_id: None,
                    hidden: false,
                },
            ],
            ..Default::default()
        };
        assert!(risk.loss_warnings(SourceFormat::Xlsx).is_empty());
        assert!(!risk.requires_safe_save_as(SourceFormat::Xlsx));
    }

    #[test]
    fn raw_ooxml_external_link_metadata_has_accurate_loss_warning() {
        let risk = WorkbookRiskInfo {
            has_external_links: true,
            external_workbook_links: vec![super::ExternalWorkbookLink {
                supbook_index: None,
                target: Some("file:///C:/Data/Source.xlsx".to_string()),
                sheet_names: vec!["Sheet1".to_string()],
                defined_names: Vec::new(),
                ooxml_part_path: Some("xl/externalLinks/externalLink1.xml".to_string()),
                ooxml_xml: Some(b"<externalLink/>".to_vec()),
                ooxml_rels_xml: Some(b"<Relationships/>".to_vec()),
            }],
            ..Default::default()
        };
        let warnings = risk.loss_warnings(SourceFormat::Xlsx);
        assert!(warnings.iter().any(|warning| warning.contains("原始链接部件及关系会随另存保留")));
        assert!(!warnings.iter().any(|warning| warning.contains("不会保留外部链接元数据")));
    }

    #[test]
    fn incomplete_defined_names_still_require_safe_save() {
        let risk = WorkbookRiskInfo {
            defined_names_count: 2,
            defined_names: vec![DefinedName {
                name: "Rate".to_string(),
                formula: "0.05".to_string(),
                local_sheet_id: None,
                hidden: false,
            }],
            ..Default::default()
        };
        assert!(risk.requires_safe_save_as(SourceFormat::Xlsx));
        assert!(risk.loss_warnings(SourceFormat::Xlsx).iter().any(|warning| warning.contains("仅成功读取 1 个")));
    }
}


#[cfg(test)]
mod format_specific_risk_warning_tests {
    use super::{SourceFormat, WorkbookRiskInfo};

    #[test]
    fn et_ole2_risk_warning_does_not_mislabel_biff_content_as_ooxml() {
        let risk = WorkbookRiskInfo {
            has_unsupported_parts: true,
            ..Default::default()
        };
        let warnings = risk.loss_warnings(SourceFormat::EtOle2);
        assert!(warnings.iter().any(|warning| warning.contains("ET/BIFF")));
        assert!(!warnings.iter().any(|warning| warning.contains("OOXML 扩展部件")));
    }
}

#[cfg(test)]
mod selection_range_tests {
    use super::{toggle_axis_selection_range, toggle_selection_range, SelectionKind, SelectionRange};

    #[test]
    fn ctrl_toggle_cell_splits_and_restores_a_selected_row() {
        let row = SelectionRange::new(4, 0, 4, 5, SelectionKind::Rows);
        let cell = SelectionRange::new(4, 2, 4, 2, SelectionKind::Cells);
        let mut ranges = vec![row];

        toggle_selection_range(&mut ranges, cell);
        assert_eq!(ranges.iter().map(|r| r.area()).sum::<usize>(), 5);
        assert!(!ranges.iter().any(|r| r.contains(4, 2)));
        assert!(ranges.iter().all(|r| r.kind == SelectionKind::Cells));

        toggle_selection_range(&mut ranges, cell);
        assert_eq!(ranges.iter().map(|r| r.area()).sum::<usize>(), 6);
        assert!(ranges.iter().any(|r| r.contains(4, 2)));
    }

    #[test]
    fn ctrl_toggle_overlapping_rectangles_keeps_disjoint_regions() {
        let mut ranges = vec![SelectionRange::new(0, 0, 2, 2, SelectionKind::Cells)];
        toggle_selection_range(
            &mut ranges,
            SelectionRange::new(1, 1, 3, 3, SelectionKind::Cells),
        );
        let total = ranges.iter().map(|r| r.area()).sum::<usize>();
        assert_eq!(total, 10);
        for i in 0..ranges.len() {
            for j in i + 1..ranges.len() {
                let a = ranges[i];
                let b = ranges[j];
                assert!(a.r1 < b.r0 || b.r1 < a.r0 || a.c1 < b.c0 || b.c1 < a.c0);
            }
        }
    }

    #[test]
    fn ctrl_toggle_one_row_splits_a_multirow_selection_without_losing_row_kind() {
        let mut ranges = vec![SelectionRange::new(2, 0, 4, 9, SelectionKind::Rows)];
        let row = SelectionRange::new(3, 0, 3, 9, SelectionKind::Rows);
        toggle_axis_selection_range(&mut ranges, row);
        assert_eq!(ranges.iter().map(|r| r.area()).sum::<usize>(), 20);
        assert!(ranges.iter().all(|r| r.kind == SelectionKind::Rows));
        assert!(!ranges.iter().any(|r| r.contains(3, 5)));

        toggle_axis_selection_range(&mut ranges, row);
        assert_eq!(ranges.iter().map(|r| r.area()).sum::<usize>(), 30);
        assert!(ranges.iter().all(|r| r.kind == SelectionKind::Rows));
    }

    #[test]
    fn ctrl_toggle_axis_range_across_multiple_fragments_removes_and_restores() {
        let mut rows = vec![
            SelectionRange::new(2, 0, 2, 9, SelectionKind::Rows),
            SelectionRange::new(3, 0, 3, 9, SelectionKind::Rows),
        ];
        let two_rows = SelectionRange::new(2, 0, 3, 9, SelectionKind::Rows);
        toggle_axis_selection_range(&mut rows, two_rows);
        assert!(rows.is_empty());
        toggle_axis_selection_range(&mut rows, two_rows);
        assert_eq!(rows, vec![two_rows]);

        let mut cols = vec![
            SelectionRange::new(0, 4, 20, 4, SelectionKind::Columns),
            SelectionRange::new(0, 5, 20, 5, SelectionKind::Columns),
        ];
        let two_cols = SelectionRange::new(0, 4, 20, 5, SelectionKind::Columns);
        toggle_axis_selection_range(&mut cols, two_cols);
        assert!(cols.is_empty());
        toggle_axis_selection_range(&mut cols, two_cols);
        assert_eq!(cols, vec![two_cols]);
    }

    #[test]
    fn toggling_same_column_twice_restores_it() {
        let column = SelectionRange::new(0, 7, 9, 7, SelectionKind::Columns);
        let mut ranges = Vec::new();
        toggle_selection_range(&mut ranges, column);
        assert_eq!(ranges, vec![column]);
        toggle_selection_range(&mut ranges, column);
        assert!(ranges.is_empty());
    }
}

#[cfg(test)]
mod row_column_metadata_shift_tests {
    use super::SheetData;

    #[test]
    fn inserting_and_deleting_rows_shifts_height_and_hidden_metadata() {
        let mut sheet = SheetData::default();
        sheet.rows.resize_with(5, Vec::new);
        sheet.row_heights_hint.insert(1, 31.0);
        sheet.row_heights_hint.insert(3, 42.0);
        sheet.hidden_rows_hint.extend([1, 3]);

        sheet.insert_row_at(1);
        assert_eq!(sheet.row_heights_hint.get(&2), Some(&31.0));
        assert_eq!(sheet.row_heights_hint.get(&4), Some(&42.0));
        assert!(sheet.hidden_rows_hint.contains(&2));
        assert!(sheet.hidden_rows_hint.contains(&4));
        assert!(!sheet.hidden_rows_hint.contains(&1));

        sheet.delete_row_at(2);
        assert!(!sheet.row_heights_hint.contains_key(&2));
        assert_eq!(sheet.row_heights_hint.get(&3), Some(&42.0));
        assert!(!sheet.hidden_rows_hint.contains(&2));
        assert!(sheet.hidden_rows_hint.contains(&3));
    }

    #[test]
    fn inserting_and_deleting_columns_shifts_width_and_hidden_metadata() {
        let mut sheet = SheetData::default();
        sheet.col_count = 5;
        sheet.col_widths_hint.insert(1, 91.0);
        sheet.col_widths_hint.insert(3, 123.0);
        sheet.hidden_cols_hint.extend([1, 3]);

        sheet.insert_col_at(1);
        assert_eq!(sheet.col_widths_hint.get(&2), Some(&91.0));
        assert_eq!(sheet.col_widths_hint.get(&4), Some(&123.0));
        assert!(sheet.hidden_cols_hint.contains(&2));
        assert!(sheet.hidden_cols_hint.contains(&4));
        assert!(!sheet.hidden_cols_hint.contains(&1));

        sheet.delete_col_at(2);
        assert!(!sheet.col_widths_hint.contains_key(&2));
        assert_eq!(sheet.col_widths_hint.get(&3), Some(&123.0));
        assert!(!sheet.hidden_cols_hint.contains(&2));
        assert!(sheet.hidden_cols_hint.contains(&3));
    }
}


#[cfg(test)]
mod final_metadata_integrity_tests {
    use super::{AutoFilterRange, CellValue, SheetData};

    #[test]
    fn row_sort_moves_hidden_row_and_row_height_metadata() {
        let mut sheet = SheetData::default();
        sheet.rows = vec![
            vec![CellValue::infer_from_text("a".into())],
            vec![CellValue::infer_from_text("b".into())],
            vec![CellValue::infer_from_text("c".into())],
        ];
        sheet.hidden_rows_hint.insert(1);
        sheet.row_heights_hint.insert(1, 37.0);

        assert!(sheet.reorder_rows(&[0, 2, 1]));

        assert!(sheet.hidden_rows_hint.contains(&2));
        assert!(!sheet.hidden_rows_hint.contains(&1));
        assert_eq!(sheet.row_heights_hint.get(&2), Some(&37.0));
        assert!(!sheet.row_heights_hint.contains_key(&1));
    }

    #[test]
    fn inserting_and_deleting_rows_and_columns_moves_freeze_boundaries() {
        let mut sheet = SheetData::default();
        sheet.rows.resize_with(4, Vec::new);
        sheet.col_count = 4;
        sheet.freeze_rows_hint = 2;
        sheet.freeze_cols_hint = 2;

        sheet.insert_row_at(1);
        sheet.insert_col_at(1);
        assert_eq!(sheet.freeze_rows_hint, 3);
        assert_eq!(sheet.freeze_cols_hint, 3);

        sheet.delete_row_at(0);
        sheet.delete_col_at(0);
        assert_eq!(sheet.freeze_rows_hint, 2);
        assert_eq!(sheet.freeze_cols_hint, 2);
    }

    #[test]
    fn row_and_column_edits_keep_filter_range_and_filter_metadata_aligned() {
        let mut sheet = SheetData {
            rows: vec![vec![CellValue::default(); 3]; 3],
            col_count: 3,
            auto_filter_range: Some(AutoFilterRange { r0: 0, c0: 0, r1: 2, c1: 2 }),
            auto_filter_xml: Some(
                r#"<autoFilter ref="A1:C3"><filterColumn colId="0"><filters><filter val="A"/></filters></filterColumn><filterColumn colId="1"><filters><filter val="B"/></filters></filterColumn><filterColumn colId="2"><filters><filter val="C"/></filters></filterColumn><sortState ref="A2:C3"><sortCondition ref="B2:B3" descending="1"/></sortState></autoFilter>"#.to_string()
            ),
            ..Default::default()
        };

        sheet.insert_row_at(1);
        let range = sheet.auto_filter_range.unwrap();
        assert_eq!((range.r0, range.c0, range.r1, range.c1), (0, 0, 3, 2));
        let xml = sheet.auto_filter_xml.as_deref().unwrap();
        assert!(xml.contains(r#"autoFilter ref="A1:C4""#));
        assert!(xml.contains(r#"sortState ref="A3:C4""#));
        assert!(xml.contains(r#"sortCondition ref="B3:B4""#));

        sheet.insert_col_at(1);
        let range = sheet.auto_filter_range.unwrap();
        assert_eq!((range.r0, range.c0, range.r1, range.c1), (0, 0, 3, 3));
        let xml = sheet.auto_filter_xml.as_deref().unwrap();
        assert!(xml.contains(r#"autoFilter ref="A1:D4""#));
        assert!(xml.contains(r#"filterColumn colId="2""#));
        assert!(xml.contains(r#"filterColumn colId="3""#));
        assert!(xml.contains(r#"sortState ref="A3:D4""#));
        assert!(xml.contains(r#"sortCondition ref="C3:C4""#));

        sheet.delete_col_at(2);
        let range = sheet.auto_filter_range.unwrap();
        assert_eq!((range.r0, range.c0, range.r1, range.c1), (0, 0, 3, 2));
        let xml = sheet.auto_filter_xml.as_deref().unwrap();
        assert!(xml.contains(r#"autoFilter ref="A1:C4""#));
        assert!(xml.contains(r#"filterColumn colId="0""#));
        assert!(xml.contains(r#"filterColumn colId="2""#));
        assert!(!xml.contains(r#"filterColumn colId="3""#));
        assert!(!xml.contains("sortCondition"), "sort conditions targeting a deleted column must be removed");
    }

    #[test]
    fn deleting_the_entire_filter_range_clears_filter_metadata() {
        let mut sheet = SheetData {
            rows: vec![vec![CellValue::default(); 1]],
            col_count: 1,
            auto_filter_range: Some(AutoFilterRange { r0: 0, c0: 0, r1: 0, c1: 0 }),
            auto_filter_xml: Some(r#"<autoFilter ref="A1"><filterColumn colId="0"/></autoFilter>"#.to_string()),
            ..Default::default()
        };
        sheet.delete_row_at(0);
        assert!(sheet.auto_filter_range.is_none());
        assert!(sheet.auto_filter_xml.is_none());
    }
}
);
    let letters: String = value.chars().take_while(|ch| ch.is_ascii_alphabetic()).collect();
    if letters.is_empty() {
        return None;
    }
    let mut column = 0usize;
    for byte in letters.to_ascii_uppercase().bytes() {
        column = column.checked_mul(26)?.checked_add((byte - b'A') as usize + 1)?;
    }
    Some(column - 1)
}

fn remove_sort_conditions_for_column(xml: &str, target_column: usize) -> String {
    let mut output = String::with_capacity(xml.len());
    let mut cursor = 0;
    while let Some(relative) = xml[cursor..].find("<sortCondition") {
        let start = cursor + relative;
        output.push_str(&xml[cursor..start]);
        let Some(relative_end) = xml[start..].find('>') else {
            output.push_str(&xml[start..]);
            return output;
        };
        let end = start + relative_end + 1;
        let tag = &xml[start..end];
        let reference = tag.find("ref=").and_then(|pos| {
            let value_start = pos + "ref=".len();
            let quote = tag.as_bytes().get(value_start).copied()?;
            if quote != b'"' && quote != b'\'' { return None; }
            let content_start = value_start + 1;
            let value_end = content_start + tag[content_start..].find(quote as char)?;
            Some(tag[content_start..value_end].to_string())
        });
        let only_deleted_column = reference.as_deref().is_some_and(|value| {
            value.split(':').all(|cell| parse_cell_reference_column(cell) == Some(target_column))
        });
        if only_deleted_column {
            if tag.trim_end().ends_with("/>") {
                cursor = end;
            } else if let Some(close_relative) = xml[end..].find("</sortCondition>") {
                cursor = end + close_relative + "</sortCondition>".len();
            } else {
                output.push_str(tag);
                cursor = end;
            }
        } else {
            output.push_str(tag);
            cursor = end;
        }
    }
    output.push_str(&xml[cursor..]);
    output
}

impl SheetData {
    fn adjust_auto_filter_for_edit(
        &mut self,
        row_shift: Option<(usize, isize)>,
        col_shift: Option<(usize, isize)>,
    ) {
        let Some(old_range) = self.auto_filter_range else { return };
        let mut next = old_range;
        if let Some((at, delta)) = row_shift {
            let Some((r0, r1)) = shift_filter_axis(next.r0, next.r1, at, delta) else {
                self.auto_filter_range = None;
                self.auto_filter_xml = None;
                return;
            };
            next.r0 = r0;
            next.r1 = r1;
        }
        if let Some((at, delta)) = col_shift {
            let Some((c0, c1)) = shift_filter_axis(next.c0, next.c1, at, delta) else {
                self.auto_filter_range = None;
                self.auto_filter_xml = None;
                return;
            };
            next.c0 = c0;
            next.c1 = c1;
        }
        self.auto_filter_range = Some(next);

        let Some(mut xml) = self.auto_filter_xml.take() else { return };
        if let Some((at, delta)) = row_shift {
            for tag in ["sortState", "sortCondition"] {
                xml = map_xml_tag_attribute(&xml, tag, "ref", |value| {
                    Some(shift_formula_refs(&format!("={value}"), Some((at, delta)), None).trim_start_matches('=').to_string())
                });
            }
        }
        if let Some((at, delta)) = col_shift {
            for tag in ["sortState", "sortCondition"] {
                xml = map_xml_tag_attribute(&xml, tag, "ref", |value| {
                    Some(shift_formula_refs(&format!("={value}"), None, Some((at, delta))).trim_start_matches('=').to_string())
                });
            }
            if delta < 0 && at >= old_range.c0 && at <= old_range.c1 {
                let removed_id = at - old_range.c0;
                xml = remove_filter_column(&xml, removed_id);
                xml = map_xml_tag_attribute(&xml, "filterColumn", "colId", |value| {
                    value.parse::<usize>().ok().map(|id| {
                        if id > removed_id { (id - 1).to_string() } else { id.to_string() }
                    })
                });
            } else if delta > 0 && at > old_range.c0 && at <= old_range.c1 {
                let inserted_id = at - old_range.c0;
                xml = map_xml_tag_attribute(&xml, "filterColumn", "colId", |value| {
                    value.parse::<usize>().ok().map(|id| {
                        if id >= inserted_id { (id + delta as usize).to_string() } else { id.to_string() }
                    })
                });
            }
        }
        let new_ref = format_auto_filter_range(next);
        xml = map_xml_tag_attribute(&xml, "autoFilter", "ref", |_| Some(new_ref.clone()));
        self.auto_filter_xml = Some(xml);
    }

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
        // 行标题允许点击当前已用区域之外的空白行；模型层统一将其安全折算为末尾插入。
        // 公式与合并区域必须使用实际插入位置，不能再用越界的原始 at。
        let at = at.min(self.rows.len());
        shift_index_map_on_insert(&mut self.row_heights_hint, at);
        shift_index_set_on_insert(&mut self.hidden_rows_hint, at);
        if at < self.freeze_rows_hint { self.freeze_rows_hint += 1; }
        self.adjust_auto_filter_for_edit(Some((at, 1)), None);
        self.rows.insert(at, Vec::new());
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
            shift_index_map_on_delete(&mut self.row_heights_hint, at);
            shift_index_set_on_delete(&mut self.hidden_rows_hint, at);
            if at < self.freeze_rows_hint { self.freeze_rows_hint = self.freeze_rows_hint.saturating_sub(1); }
            self.adjust_auto_filter_for_edit(Some((at, -1)), None);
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
        shift_index_map_on_insert(&mut self.col_widths_hint, at);
        shift_index_set_on_insert(&mut self.hidden_cols_hint, at);
        if at < self.freeze_cols_hint { self.freeze_cols_hint += 1; }
        self.adjust_auto_filter_for_edit(None, Some((at, 1)));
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
        let old_hidden_rows = std::mem::take(&mut self.hidden_rows_hint);
        self.hidden_rows_hint = old_hidden_rows.into_iter().map(|old_row| {
            row_map.get(old_row).copied().unwrap_or(old_row)
        }).collect();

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
        if at < self.col_count {
            shift_index_map_on_delete(&mut self.col_widths_hint, at);
            shift_index_set_on_delete(&mut self.hidden_cols_hint, at);
            if at < self.freeze_cols_hint { self.freeze_cols_hint = self.freeze_cols_hint.saturating_sub(1); }
            self.adjust_auto_filter_for_edit(None, Some((at, -1)));
        }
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
    if delta == 0 {
        return formula.to_string();
    }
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
        if !prev_is_ident && (bytes[i] == b'$' || (bytes[i] as char).is_ascii_alphabetic()) {
            let start_ref = i;
            let mut j = i;
            let col_is_absolute = bytes.get(j) == Some(&b'$');
            if col_is_absolute {
                j += 1;
            }
            let col_start = j;
            while j < bytes.len() && (bytes[j] as char).is_ascii_alphabetic() {
                j += 1;
            }
            let col_end = j;
            let row_is_absolute = bytes.get(j) == Some(&b'$');
            if row_is_absolute {
                j += 1;
            }
            let row_start = j;
            while j < bytes.len() && (bytes[j] as char).is_ascii_digit() {
                j += 1;
            }

            let next_is_ident = j < bytes.len()
                && ((bytes[j] as char) == '('
                    || (bytes[j] as char).is_ascii_alphanumeric()
                    || bytes[j] == b'_');
            if col_end > col_start
                && col_end - col_start <= 3
                && row_start < j
                && !next_is_ident
            {
                if let Ok(row) = formula[row_start..j].parse::<usize>() {
                    if row > 0 {
                        if row_is_absolute {
                            out.extend_from_slice(&bytes[start_ref..j]);
                        } else if let Some(new_row) =
                            (row as isize).checked_add(delta).filter(|value| *value > 0)
                        {
                            out.extend_from_slice(&bytes[start_ref..row_start]);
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
            hidden_cols: sheet.hidden_cols_hint.clone(),
            freeze_rows: sheet.freeze_rows_hint,
            freeze_cols: sheet.freeze_cols_hint,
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

#[derive(Clone, Copy, Debug, PartialEq, Eq)]
pub enum SelectionKind {
    Cells,
    Rows,
    Columns,
}

/// 一个连续选区。多个实例组成工作表的非连续选区集合。
#[derive(Clone, Copy, Debug, PartialEq, Eq)]
pub struct SelectionRange {
    pub r0: usize,
    pub c0: usize,
    pub r1: usize,
    pub c1: usize,
    pub kind: SelectionKind,
}

impl SelectionRange {
    pub fn new(
        r0: usize,
        c0: usize,
        r1: usize,
        c1: usize,
        kind: SelectionKind,
    ) -> Self {
        Self {
            r0: r0.min(r1),
            c0: c0.min(c1),
            r1: r0.max(r1),
            c1: c0.max(c1),
            kind,
        }
    }

    pub fn bounds(self) -> (usize, usize, usize, usize) {
        (self.r0, self.c0, self.r1, self.c1)
    }

    pub fn area(self) -> usize {
        self.r1.saturating_sub(self.r0).saturating_add(1)
            .saturating_mul(self.c1.saturating_sub(self.c0).saturating_add(1))
    }

    pub fn contains(self, row: usize, col: usize) -> bool {
        row >= self.r0 && row <= self.r1 && col >= self.c0 && col <= self.c1
    }

    fn subtract(self, cut: Self) -> Vec<Self> {
        let ir0 = self.r0.max(cut.r0);
        let ic0 = self.c0.max(cut.c0);
        let ir1 = self.r1.min(cut.r1);
        let ic1 = self.c1.min(cut.c1);
        if ir0 > ir1 || ic0 > ic1 {
            return vec![self];
        }

        let mut parts = Vec::with_capacity(4);
        let piece_kind = if self.kind == SelectionKind::Rows
            && cut.kind == SelectionKind::Rows
            && self.c0 == cut.c0 && self.c1 == cut.c1 {
            SelectionKind::Rows
        } else if self.kind == SelectionKind::Columns
            && cut.kind == SelectionKind::Columns
            && self.r0 == cut.r0 && self.r1 == cut.r1 {
            SelectionKind::Columns
        } else {
            SelectionKind::Cells
        };
        let mut push = |r0, c0, r1, c1| {
            if r0 <= r1 && c0 <= c1 {
                parts.push(Self::new(r0, c0, r1, c1, piece_kind));
            }
        };
        if self.r0 < ir0 {
            push(self.r0, self.c0, ir0 - 1, self.c1);
        }
        if ir1 < self.r1 {
            push(ir1 + 1, self.c0, self.r1, self.c1);
        }
        if self.c0 < ic0 {
            push(ir0, self.c0, ir1, ic0 - 1);
        }
        if ic1 < self.c1 {
            push(ir0, ic1 + 1, ir1, self.c1);
        }
        parts
    }
}

/// 将新区域并入选区集合，不重复覆盖已选中的单元格。
pub fn add_selection_range(
    ranges: &mut Vec<SelectionRange>,
    target: SelectionRange,
) {
    if target.kind != SelectionKind::Cells {
        let existing = std::mem::take(ranges);
        for current in existing {
            ranges.extend(current.subtract(target));
        }
        ranges.push(target);
        ranges.sort_by_key(|r| (r.r0, r.c0, r.r1, r.c1));
        return;
    }

    let mut uncovered = vec![target];
    for current in ranges.iter().copied() {
        let mut next = Vec::new();
        for piece in uncovered {
            next.extend(piece.subtract(current));
        }
        uncovered = next;
        if uncovered.is_empty() {
            break;
        }
    }
    ranges.extend(uncovered);
    ranges.sort_by_key(|r| (r.r0, r.c0, r.r1, r.c1));
}

pub fn toggle_axis_selection_range(
    ranges: &mut Vec<SelectionRange>,
    target: SelectionRange,
) {
    // 行/列选区也使用对称差，保证一次 Ctrl 操作可跨越多个已有片段撤销选择。
    toggle_selection_range(ranges, target);
}

/// 对一个新选区执行 Ctrl 式对称差：未选中的部分加入，已选中的交集移除。
/// 输入和输出的矩形互不重叠，因此后续复制、统计和格式操作不会重复处理单元格。
pub fn toggle_selection_range(
    ranges: &mut Vec<SelectionRange>,
    target: SelectionRange,
) {
    let existing = std::mem::take(ranges);
    let mut uncovered = vec![target];
    let mut result = Vec::new();

    for current in existing {
        result.extend(current.subtract(target));
        let mut next_uncovered = Vec::new();
        for piece in uncovered {
            next_uncovered.extend(piece.subtract(current));
        }
        uncovered = next_uncovered;
    }

    result.extend(uncovered);
    result.sort_by_key(|r| (r.r0, r.c0, r.r1, r.c1));
    *ranges = result;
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
    pub styles: Vec<CellStyle>,
    pub col_count: usize,
    pub col_widths: Vec<f32>,
    pub row_heights: Vec<f32>,
    pub row_heights_hint: HashMap<usize, f32>,
    pub col_widths_hint: HashMap<usize, f32>,
    pub hidden_rows_hint: HashSet<usize>,
    pub hidden_cols_hint: HashSet<usize>,
    pub auto_filter_range: Option<AutoFilterRange>,
    pub auto_filter_xml: Option<String>,
    pub freeze_rows_hint: usize,
    pub freeze_cols_hint: usize,
    pub layout_hidden_cols: HashSet<usize>,
    pub layout_freeze_rows: usize,
    pub layout_freeze_cols: usize,
    pub layout_col_formats: HashMap<usize, NumFormatMode>,
    pub layout_col_filters: HashMap<usize, HashSet<String>>,
    pub layout_filter_keep_header: bool,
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


#[cfg(test)]
mod row_insert_and_risk_regression_tests {
    use super::{CellValue, DefinedName, SheetData, SourceFormat, WorkbookRiskInfo};

    #[test]
    fn inserting_after_visible_blank_rows_appends_safely() {
        let mut sheet = SheetData::default();
        sheet.rows = vec![
            vec![CellValue::infer_from_text("first".to_string())],
            vec![CellValue::infer_from_text("second".to_string())],
        ];
        sheet.insert_row_at(10_000);
        assert_eq!(sheet.rows.len(), 3);
        assert!(sheet.rows[2].is_empty());
    }

    #[test]
    fn fully_loaded_public_defined_names_do_not_trigger_loss_warning() {
        let risk = WorkbookRiskInfo {
            defined_names_count: 2,
            defined_names: vec![
                DefinedName {
                    name: "Print_Area".to_string(),
                    formula: "Sheet1!$A$1:$D$20".to_string(),
                    local_sheet_id: Some(0),
                    hidden: false,
                },
                DefinedName {
                    name: "Rate".to_string(),
                    formula: "0.05".to_string(),
                    local_sheet_id: None,
                    hidden: false,
                },
            ],
            ..Default::default()
        };
        assert!(risk.loss_warnings(SourceFormat::Xlsx).is_empty());
        assert!(!risk.requires_safe_save_as(SourceFormat::Xlsx));
    }

    #[test]
    fn raw_ooxml_external_link_metadata_has_accurate_loss_warning() {
        let risk = WorkbookRiskInfo {
            has_external_links: true,
            external_workbook_links: vec![super::ExternalWorkbookLink {
                supbook_index: None,
                target: Some("file:///C:/Data/Source.xlsx".to_string()),
                sheet_names: vec!["Sheet1".to_string()],
                defined_names: Vec::new(),
                ooxml_part_path: Some("xl/externalLinks/externalLink1.xml".to_string()),
                ooxml_xml: Some(b"<externalLink/>".to_vec()),
                ooxml_rels_xml: Some(b"<Relationships/>".to_vec()),
            }],
            ..Default::default()
        };
        let warnings = risk.loss_warnings(SourceFormat::Xlsx);
        assert!(warnings.iter().any(|warning| warning.contains("原始链接部件及关系会随另存保留")));
        assert!(!warnings.iter().any(|warning| warning.contains("不会保留外部链接元数据")));
    }

    #[test]
    fn incomplete_defined_names_still_require_safe_save() {
        let risk = WorkbookRiskInfo {
            defined_names_count: 2,
            defined_names: vec![DefinedName {
                name: "Rate".to_string(),
                formula: "0.05".to_string(),
                local_sheet_id: None,
                hidden: false,
            }],
            ..Default::default()
        };
        assert!(risk.requires_safe_save_as(SourceFormat::Xlsx));
        assert!(risk.loss_warnings(SourceFormat::Xlsx).iter().any(|warning| warning.contains("仅成功读取 1 个")));
    }
}


#[cfg(test)]
mod format_specific_risk_warning_tests {
    use super::{SourceFormat, WorkbookRiskInfo};

    #[test]
    fn et_ole2_risk_warning_does_not_mislabel_biff_content_as_ooxml() {
        let risk = WorkbookRiskInfo {
            has_unsupported_parts: true,
            ..Default::default()
        };
        let warnings = risk.loss_warnings(SourceFormat::EtOle2);
        assert!(warnings.iter().any(|warning| warning.contains("ET/BIFF")));
        assert!(!warnings.iter().any(|warning| warning.contains("OOXML 扩展部件")));
    }
}

#[cfg(test)]
mod selection_range_tests {
    use super::{toggle_axis_selection_range, toggle_selection_range, SelectionKind, SelectionRange};

    #[test]
    fn ctrl_toggle_cell_splits_and_restores_a_selected_row() {
        let row = SelectionRange::new(4, 0, 4, 5, SelectionKind::Rows);
        let cell = SelectionRange::new(4, 2, 4, 2, SelectionKind::Cells);
        let mut ranges = vec![row];

        toggle_selection_range(&mut ranges, cell);
        assert_eq!(ranges.iter().map(|r| r.area()).sum::<usize>(), 5);
        assert!(!ranges.iter().any(|r| r.contains(4, 2)));
        assert!(ranges.iter().all(|r| r.kind == SelectionKind::Cells));

        toggle_selection_range(&mut ranges, cell);
        assert_eq!(ranges.iter().map(|r| r.area()).sum::<usize>(), 6);
        assert!(ranges.iter().any(|r| r.contains(4, 2)));
    }

    #[test]
    fn ctrl_toggle_overlapping_rectangles_keeps_disjoint_regions() {
        let mut ranges = vec![SelectionRange::new(0, 0, 2, 2, SelectionKind::Cells)];
        toggle_selection_range(
            &mut ranges,
            SelectionRange::new(1, 1, 3, 3, SelectionKind::Cells),
        );
        let total = ranges.iter().map(|r| r.area()).sum::<usize>();
        assert_eq!(total, 10);
        for i in 0..ranges.len() {
            for j in i + 1..ranges.len() {
                let a = ranges[i];
                let b = ranges[j];
                assert!(a.r1 < b.r0 || b.r1 < a.r0 || a.c1 < b.c0 || b.c1 < a.c0);
            }
        }
    }

    #[test]
    fn ctrl_toggle_one_row_splits_a_multirow_selection_without_losing_row_kind() {
        let mut ranges = vec![SelectionRange::new(2, 0, 4, 9, SelectionKind::Rows)];
        let row = SelectionRange::new(3, 0, 3, 9, SelectionKind::Rows);
        toggle_axis_selection_range(&mut ranges, row);
        assert_eq!(ranges.iter().map(|r| r.area()).sum::<usize>(), 20);
        assert!(ranges.iter().all(|r| r.kind == SelectionKind::Rows));
        assert!(!ranges.iter().any(|r| r.contains(3, 5)));

        toggle_axis_selection_range(&mut ranges, row);
        assert_eq!(ranges.iter().map(|r| r.area()).sum::<usize>(), 30);
        assert!(ranges.iter().all(|r| r.kind == SelectionKind::Rows));
    }

    #[test]
    fn ctrl_toggle_axis_range_across_multiple_fragments_removes_and_restores() {
        let mut rows = vec![
            SelectionRange::new(2, 0, 2, 9, SelectionKind::Rows),
            SelectionRange::new(3, 0, 3, 9, SelectionKind::Rows),
        ];
        let two_rows = SelectionRange::new(2, 0, 3, 9, SelectionKind::Rows);
        toggle_axis_selection_range(&mut rows, two_rows);
        assert!(rows.is_empty());
        toggle_axis_selection_range(&mut rows, two_rows);
        assert_eq!(rows, vec![two_rows]);

        let mut cols = vec![
            SelectionRange::new(0, 4, 20, 4, SelectionKind::Columns),
            SelectionRange::new(0, 5, 20, 5, SelectionKind::Columns),
        ];
        let two_cols = SelectionRange::new(0, 4, 20, 5, SelectionKind::Columns);
        toggle_axis_selection_range(&mut cols, two_cols);
        assert!(cols.is_empty());
        toggle_axis_selection_range(&mut cols, two_cols);
        assert_eq!(cols, vec![two_cols]);
    }

    #[test]
    fn toggling_same_column_twice_restores_it() {
        let column = SelectionRange::new(0, 7, 9, 7, SelectionKind::Columns);
        let mut ranges = Vec::new();
        toggle_selection_range(&mut ranges, column);
        assert_eq!(ranges, vec![column]);
        toggle_selection_range(&mut ranges, column);
        assert!(ranges.is_empty());
    }
}

#[cfg(test)]
mod row_column_metadata_shift_tests {
    use super::SheetData;

    #[test]
    fn inserting_and_deleting_rows_shifts_height_and_hidden_metadata() {
        let mut sheet = SheetData::default();
        sheet.rows.resize_with(5, Vec::new);
        sheet.row_heights_hint.insert(1, 31.0);
        sheet.row_heights_hint.insert(3, 42.0);
        sheet.hidden_rows_hint.extend([1, 3]);

        sheet.insert_row_at(1);
        assert_eq!(sheet.row_heights_hint.get(&2), Some(&31.0));
        assert_eq!(sheet.row_heights_hint.get(&4), Some(&42.0));
        assert!(sheet.hidden_rows_hint.contains(&2));
        assert!(sheet.hidden_rows_hint.contains(&4));
        assert!(!sheet.hidden_rows_hint.contains(&1));

        sheet.delete_row_at(2);
        assert!(!sheet.row_heights_hint.contains_key(&2));
        assert_eq!(sheet.row_heights_hint.get(&3), Some(&42.0));
        assert!(!sheet.hidden_rows_hint.contains(&2));
        assert!(sheet.hidden_rows_hint.contains(&3));
    }

    #[test]
    fn inserting_and_deleting_columns_shifts_width_and_hidden_metadata() {
        let mut sheet = SheetData::default();
        sheet.col_count = 5;
        sheet.col_widths_hint.insert(1, 91.0);
        sheet.col_widths_hint.insert(3, 123.0);
        sheet.hidden_cols_hint.extend([1, 3]);

        sheet.insert_col_at(1);
        assert_eq!(sheet.col_widths_hint.get(&2), Some(&91.0));
        assert_eq!(sheet.col_widths_hint.get(&4), Some(&123.0));
        assert!(sheet.hidden_cols_hint.contains(&2));
        assert!(sheet.hidden_cols_hint.contains(&4));
        assert!(!sheet.hidden_cols_hint.contains(&1));

        sheet.delete_col_at(2);
        assert!(!sheet.col_widths_hint.contains_key(&2));
        assert_eq!(sheet.col_widths_hint.get(&3), Some(&123.0));
        assert!(!sheet.hidden_cols_hint.contains(&2));
        assert!(sheet.hidden_cols_hint.contains(&3));
    }
}


#[cfg(test)]
mod final_metadata_integrity_tests {
    use super::{AutoFilterRange, CellValue, SheetData};

    #[test]
    fn row_sort_moves_hidden_row_and_row_height_metadata() {
        let mut sheet = SheetData::default();
        sheet.rows = vec![
            vec![CellValue::infer_from_text("a".into())],
            vec![CellValue::infer_from_text("b".into())],
            vec![CellValue::infer_from_text("c".into())],
        ];
        sheet.hidden_rows_hint.insert(1);
        sheet.row_heights_hint.insert(1, 37.0);

        assert!(sheet.reorder_rows(&[0, 2, 1]));

        assert!(sheet.hidden_rows_hint.contains(&2));
        assert!(!sheet.hidden_rows_hint.contains(&1));
        assert_eq!(sheet.row_heights_hint.get(&2), Some(&37.0));
        assert!(!sheet.row_heights_hint.contains_key(&1));
    }

    #[test]
    fn inserting_and_deleting_rows_and_columns_moves_freeze_boundaries() {
        let mut sheet = SheetData::default();
        sheet.rows.resize_with(4, Vec::new);
        sheet.col_count = 4;
        sheet.freeze_rows_hint = 2;
        sheet.freeze_cols_hint = 2;

        sheet.insert_row_at(1);
        sheet.insert_col_at(1);
        assert_eq!(sheet.freeze_rows_hint, 3);
        assert_eq!(sheet.freeze_cols_hint, 3);

        sheet.delete_row_at(0);
        sheet.delete_col_at(0);
        assert_eq!(sheet.freeze_rows_hint, 2);
        assert_eq!(sheet.freeze_cols_hint, 2);
    }

    #[test]
    fn row_and_column_edits_keep_filter_range_and_filter_metadata_aligned() {
        let mut sheet = SheetData {
            rows: vec![vec![CellValue::default(); 3]; 3],
            col_count: 3,
            auto_filter_range: Some(AutoFilterRange { r0: 0, c0: 0, r1: 2, c1: 2 }),
            auto_filter_xml: Some(
                r#"<autoFilter ref="A1:C3"><filterColumn colId="0"><filters><filter val="A"/></filters></filterColumn><filterColumn colId="1"><filters><filter val="B"/></filters></filterColumn><filterColumn colId="2"><filters><filter val="C"/></filters></filterColumn><sortState ref="A2:C3"><sortCondition ref="B2:B3" descending="1"/></sortState></autoFilter>"#.to_string()
            ),
            ..Default::default()
        };

        sheet.insert_row_at(1);
        let range = sheet.auto_filter_range.unwrap();
        assert_eq!((range.r0, range.c0, range.r1, range.c1), (0, 0, 3, 2));
        let xml = sheet.auto_filter_xml.as_deref().unwrap();
        assert!(xml.contains(r#"autoFilter ref="A1:C4""#));
        assert!(xml.contains(r#"sortState ref="A3:C4""#));
        assert!(xml.contains(r#"sortCondition ref="B3:B4""#));

        sheet.insert_col_at(1);
        let range = sheet.auto_filter_range.unwrap();
        assert_eq!((range.r0, range.c0, range.r1, range.c1), (0, 0, 3, 3));
        let xml = sheet.auto_filter_xml.as_deref().unwrap();
        assert!(xml.contains(r#"autoFilter ref="A1:D4""#));
        assert!(xml.contains(r#"filterColumn colId="2""#));
        assert!(xml.contains(r#"filterColumn colId="3""#));
        assert!(xml.contains(r#"sortState ref="A3:D4""#));
        assert!(xml.contains(r#"sortCondition ref="C3:C4""#));

        sheet.delete_col_at(2);
        let range = sheet.auto_filter_range.unwrap();
        assert_eq!((range.r0, range.c0, range.r1, range.c1), (0, 0, 3, 2));
        let xml = sheet.auto_filter_xml.as_deref().unwrap();
        assert!(xml.contains(r#"autoFilter ref="A1:C4""#));
        assert!(xml.contains(r#"filterColumn colId="0""#));
        assert!(xml.contains(r#"filterColumn colId="2""#));
        assert!(!xml.contains(r#"filterColumn colId="3""#));
    }

    #[test]
    fn deleting_the_entire_filter_range_clears_filter_metadata() {
        let mut sheet = SheetData {
            rows: vec![vec![CellValue::default(); 1]],
            col_count: 1,
            auto_filter_range: Some(AutoFilterRange { r0: 0, c0: 0, r1: 0, c1: 0 }),
            auto_filter_xml: Some(r#"<autoFilter ref="A1"><filterColumn colId="0"/></autoFilter>"#.to_string()),
            ..Default::default()
        };
        sheet.delete_row_at(0);
        assert!(sheet.auto_filter_range.is_none());
        assert!(sheet.auto_filter_xml.is_none());
    }
}
