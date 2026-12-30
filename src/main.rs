#![cfg_attr(not(debug_assertions), windows_subsystem = "windows")]
pub mod formula;
mod grid;
mod loader;
mod model;
mod ribbon;
mod theme;

use eframe::egui;
use formula::{recalculate_workbook_incremental, recalculate_workbook_with_graph, FormulaDependencyGraph};
use grid::{draw_spreadsheet_grid, GridCommand, GridEditAction};
use loader::{load_spreadsheet, save_delimited_csv_safe, save_workbook_xlsx_safe};
use model::{
    add_selection_range, adjust_num_format_decimal_places, BorderEdge, BorderStyle, CellKind, CellStyle, CellValue, FilterModalState, HAlign, NumFormatMode, RibbonTab,
    SelectionKind, SelectionRange, SelectionStats, SheetData, SheetLayoutState, SheetSnapshot, SourceFormat, UndoAction, VAlign,
    WorkbookData, WorkbookRiskInfo,
};
use std::collections::{BTreeSet, HashSet};
use std::path::{Path, PathBuf};
use std::sync::mpsc::{self, Receiver};
use std::time::{Duration, Instant};
use theme::{
    apply_wps_theme, col_to_excel_name, setup_cjk_font, DEFAULT_COL_WIDTH, DEFAULT_ROW_HEIGHT,
    MIN_COL_WIDTH, MIN_DISPLAY_COLS, MIN_DISPLAY_ROWS, WPS_GREEN, WPS_TEXT_MUTED,
};

const MAX_UNDO_STEPS: usize = 40;

fn normalized_output_path(path: &Path) -> PathBuf {
    if let Ok(canonical) = path.canonicalize() {
        return canonical;
    }
    let parent = path.parent().unwrap_or_else(|| Path::new("."));
    let parent = parent.canonicalize().unwrap_or_else(|_| parent.to_path_buf());
    parent.join(path.file_name().unwrap_or_default())
}

fn same_output_path(source: &Path, target: &Path) -> bool {
    // The exact same path must be rejected even when the file does not exist
    // yet (or cannot be canonicalized).
    if source == target {
        return true;
    }
    let source_path = normalized_output_path(source);
    let target_path = normalized_output_path(target);
    #[cfg(windows)]
    {
        source_path.to_string_lossy().eq_ignore_ascii_case(&target_path.to_string_lossy())
    }
    #[cfg(not(windows))]
    {
        source_path == target_path
    }
}

fn validate_xlsx_save_path(
    source_path: Option<&Path>,
    source_format: SourceFormat,
    target: &Path,
) -> Result<(), String> {
    if source_format != SourceFormat::Xlsx
        && source_path.is_some_and(|source| same_output_path(source, target))
    {
        return Err("安全保护：禁止将 .xlsx 导出到原始工作簿路径。请另选一个 .xlsx 文件名，原始 .et/.ett 文件保持不变。".to_string());
    }
    if !target.extension().and_then(|ext| ext.to_str()).is_some_and(|ext| ext.eq_ignore_ascii_case("xlsx")) {
        return Err("导出文件必须使用 .xlsx 扩展名；原始 .et/.ett 文件不会被覆盖。".to_string());
    }
    Ok(())
}

fn encode_tsv_field(value: &str) -> String {
    if value.chars().any(|ch| matches!(ch, '\t' | '\r' | '\n' | '"')) {
        format!("\"{}\"", value.replace('"', "\"\""))
    } else {
        value.to_string()
    }
}

fn parse_clipboard_tsv(text: &str) -> Result<Vec<Vec<String>>, String> {
    let mut reader = csv::ReaderBuilder::new()
        .delimiter(b'\t')
        .has_headers(false)
        .flexible(true)
        .from_reader(text.as_bytes());
    reader
        .records()
        .map(|record| {
            record
                .map(|record| record.iter().map(str::to_owned).collect())
                .map_err(|error| format!("解析剪贴板表格数据失败: {error}"))
        })
        .collect()
}

/// 运行时绘制 64×64 的表格应用图标，避免依赖仓库中缺失的二进制 RGBA 资源。
fn app_icon_rgba() -> Vec<u8> {
    let mut rgba = vec![0u8; 64 * 64 * 4];
    for y in 0..64usize {
        for x in 0..64usize {
            let inside = (5..59).contains(&x) && (5..59).contains(&y);
            let border = inside && (x == 5 || x == 58 || y == 5 || y == 58);
            let header = inside && (9..55).contains(&x) && (9..20).contains(&y);
            let grid = inside && (9..55).contains(&x) && (22..55).contains(&y)
                && ((x == 23 || x == 39) || (y == 32 || y == 44));
            let (r, g, b, a) = if border {
                (20, 91, 61, 255)
            } else if header {
                (31, 145, 91, 255)
            } else if grid {
                (255, 255, 255, 255)
            } else if inside {
                (224, 243, 232, 255)
            } else {
                (0, 0, 0, 0)
            };
            let offset = (y * 64 + x) * 4;
            rgba[offset..offset + 4].copy_from_slice(&[r, g, b, a]);
        }
    }
    rgba
}

fn main() -> eframe::Result<()> {
    let initial_file = std::env::args_os().nth(1).map(PathBuf::from);

    let options = eframe::NativeOptions {
        viewport: egui::ViewportBuilder::default()
            .with_inner_size([1000.0, 650.0])
            .with_min_inner_size([480.0, 360.0])
            .with_title("WPS 表格查看器")
            .with_icon(std::sync::Arc::new(egui::IconData {
                rgba: app_icon_rgba(),
                width: 64,
                height: 64,
            })),
        ..Default::default()
    };

    eframe::run_native(
        "WPS 表格查看器",
        options,
        Box::new(move |cc| {
            let has_bold = setup_cjk_font(&cc.egui_ctx);
            apply_wps_theme(&cc.egui_ctx);
            let mut app = ViewerApp::new(has_bold);
            if let Some(path) = initial_file {
                if path.exists() {
                    app.start_async_open(path);
                }
            }
            Ok(Box::new(app))
        }),
    )
}

pub struct ViewerApp {
    pub has_bold_font: bool,
    initial_window_placement_done: bool,
    pub current_path: Option<PathBuf>,
    pub recent_files: Vec<PathBuf>,
    pub workbook: Option<WorkbookData>,
    formula_graph: FormulaDependencyGraph,
    pub active_sheet: usize,
    pub sheet_layouts: Vec<SheetLayoutState>,
    pub is_dirty: bool,
    /// 当前工作表网格的焦点 ID，用于仅在网格获得焦点时接管剪贴板快捷键。
    grid_focus_id: Option<egui::Id>,

    // 异步后台加载状态
    pub loading_file_name: Option<String>,
    pub loading_rx: Option<Receiver<(PathBuf, Result<WorkbookData, String>)>>,

    // Ribbon & 工具栏状态
    pub ribbon_tab: RibbonTab,
    pub ribbon_collapsed: bool,
    pub show_gridlines: bool,
    pub show_formulas: bool,
    pub sort_has_header: bool,
    pub zoom: f32,

    // 选区与公式栏
    pub sel_anchor: Option<(usize, usize)>,
    pub sel_focus: Option<(usize, usize)>,
    /// 所有连续选区；多个矩形可组成 Ctrl 非连续选择，且彼此不重叠。
    pub selection_ranges: Vec<SelectionRange>,
    pub dragging_selection: bool,
    /// 行标题拖动选择独立于单元格拖动，避免拖入网格后被单元格命中逻辑覆盖。
    pub dragging_row_selection: bool,
    /// 列标题拖动选择独立于列宽拖动，支持连续多列选区。
    pub dragging_col_selection: bool,
    pub name_box_text: String,
    pub formula_bar_text: String,
    /// 公式栏获得焦点时锁定的目标单元格，防止失焦后选区已改变而写错目标。 
    pub formula_bar_edit_cell: Option<(usize, usize, usize)>,

    // 查找、替换与防抖
    pub show_find_bar: bool,
    pub focus_find_input: bool,
    pub search_query: String,
    pub replace_query: String,
    pub debounced_query: String,
    pub search_dirty_at: Option<Instant>,
    pub filter_only_matching: bool,
    pub find_matches: Vec<(usize, usize)>,
    pub find_cursor: usize,
    pub last_find_signature: String,

    // 弹窗与确认
    pub filter_modal: Option<FilterModalState>,
    pub pending_overwrite_path: Option<PathBuf>,
    pub pending_open_path: Option<PathBuf>,
    pub rename_sheet_idx: Option<usize>,
    pub rename_sheet_text: String,

    // 就地单元格编辑
    pub editing_cell: Option<(usize, usize)>,
    pub editing_text: String,
    pub editing_just_started: bool,

    // 撤销 / 重做栈
    pub undo_stack: Vec<UndoAction>,
    pub redo_stack: Vec<UndoAction>,

    // 右键与拖动
    pub ctx_cell: Option<(usize, usize)>,
    pub ctx_col: Option<usize>,
    pub ctx_row: Option<usize>,
    pub resizing_col: Option<(usize, f32, f32)>,
    pub resizing_row: Option<(usize, f32, f32)>,
    pub pending_scroll_to: Option<(usize, usize, bool)>,

    pub error_msg: Option<String>,
    pub status_toast: Option<String>,
}

impl ViewerApp {
    pub fn new(has_bold_font: bool) -> Self {
        Self {
            has_bold_font,
            initial_window_placement_done: false,
            current_path: None,
            recent_files: Vec::new(),
            workbook: None,
            formula_graph: FormulaDependencyGraph::default(),
            active_sheet: 0,
            sheet_layouts: Vec::new(),
            is_dirty: false,
            grid_focus_id: None,
            loading_file_name: None,
            loading_rx: None,
            ribbon_tab: RibbonTab::Home,
            ribbon_collapsed: false,
            show_gridlines: true,
            show_formulas: false,
            sort_has_header: true,
            zoom: 1.0,
            sel_anchor: None,
            sel_focus: None,
            selection_ranges: Vec::new(),
            dragging_selection: false,
            dragging_row_selection: false,
            dragging_col_selection: false,
            name_box_text: "A1".to_string(),
            formula_bar_text: String::new(),
            formula_bar_edit_cell: None,
            show_find_bar: false,
            focus_find_input: false,
            search_query: String::new(),
            replace_query: String::new(),
            debounced_query: String::new(),
            search_dirty_at: None,
            filter_only_matching: false,
            find_matches: Vec::new(),
            find_cursor: 0,
            last_find_signature: String::new(),
            filter_modal: None,
            pending_overwrite_path: None,
            pending_open_path: None,
            rename_sheet_idx: None,
            rename_sheet_text: String::new(),
            editing_cell: None,
            editing_text: String::new(),
            editing_just_started: false,
            undo_stack: Vec::new(),
            redo_stack: Vec::new(),
            ctx_cell: None,
            ctx_col: None,
            ctx_row: None,
            resizing_col: None,
            resizing_row: None,
            pending_scroll_to: None,
            error_msg: None,
            status_toast: None,
        }
    }

    pub fn rename_sheet(&mut self, idx: usize, requested_name: &str) -> Result<(), String> {
        let name = requested_name.trim();
        if name.is_empty() {
            return Err("工作表名称不能为空".to_string());
        }
        if name.chars().count() > 31 {
            return Err("工作表名称不能超过 31 个字符".to_string());
        }
        if name.chars().any(|c| matches!(c, '[' | ']' | ':' | '*' | '?' | '/' | '\\')) {
            return Err("工作表名称不能包含 [ ] : * ? / \\\\ 字符".to_string());
        }
        let Some(wb) = self.workbook.as_ref() else {
            return Err("当前没有打开工作簿".to_string());
        };
        if idx >= wb.sheets.len() {
            return Err("工作表不存在".to_string());
        }
        if wb.sheets.iter().enumerate().any(|(i, s)| i != idx && s.name.eq_ignore_ascii_case(name)) {
            return Err("工作表名称不能与其他工作表重复".to_string());
        }
        let old_name = wb.sheets[idx].name.clone();
        if old_name != name {
            self.workbook.as_mut().unwrap().sheets[idx].name = name.to_string();
            self.is_dirty = true;
            self.status_toast = Some(format!("工作表已重命名：{old_name} → {name}"));
        }
        self.rename_sheet_idx = None;
        Ok(())
    }

    pub fn hide_sheet(&mut self, idx: usize) -> Result<(), String> {
        let Some(wb) = self.workbook.as_ref() else { return Err("当前没有打开工作簿".to_string()) };
        if idx >= wb.sheets.len() { return Err("工作表不存在".to_string()); }
        if wb.sheets[idx].hidden { return Ok(()); }
        if wb.sheets.iter().filter(|s| !s.hidden).count() <= 1 {
            return Err("至少保留一个可见工作表".to_string());
        }
        self.workbook.as_mut().unwrap().sheets[idx].hidden = true;
        if self.active_sheet == idx {
            self.active_sheet = self.workbook.as_ref().unwrap().sheets.iter().position(|s| !s.hidden).unwrap_or(0);
            self.select_single_cell(Some((0, 0)), false);
        }
        self.is_dirty = true;
        self.status_toast = Some("工作表已隐藏；可在其他工作表标签的右键菜单中取消隐藏".to_string());
        Ok(())
    }

    pub fn unhide_sheet(&mut self, idx: usize) -> Result<(), String> {
        let Some(wb) = self.workbook.as_ref() else { return Err("当前没有打开工作簿".to_string()) };
        if idx >= wb.sheets.len() { return Err("工作表不存在".to_string()); }
        if !wb.sheets[idx].hidden { return Ok(()); }
        self.workbook.as_mut().unwrap().sheets[idx].hidden = false;
        self.is_dirty = true;
        self.status_toast = Some(format!("已取消隐藏工作表：{}", self.workbook.as_ref().unwrap().sheets[idx].name));
        Ok(())
    }

    pub fn start_async_open(&mut self, path: PathBuf) {
        if (self.is_dirty || self.editing_cell.is_some()) && self.workbook.is_some() {
            self.pending_open_path = Some(path);
            return;
        }
        self.begin_async_open(path);
    }

    pub(crate) fn begin_async_open(&mut self, path: PathBuf) {
        self.pending_open_path = None;
        let name = path
            .file_name()
            .map(|s| s.to_string_lossy().to_string())
            .unwrap_or_else(|| "工作簿".to_string());
        self.loading_file_name = Some(name);
        self.error_msg = None;
        self.editing_cell = None;
        self.filter_modal = None;

        let (tx, rx) = mpsc::channel();
        self.loading_rx = Some(rx);

        std::thread::spawn(move || {
            let res = load_spreadsheet(&path);
            let _ = tx.send((path, res));
        });
    }

    fn poll_async_loader(&mut self, ctx: &egui::Context) {
        let Some(rx) = &self.loading_rx else {
            return;
        };
        match rx.try_recv() {
            Ok((path, result)) => {
                self.loading_rx = None;
                self.loading_file_name = None;
                match result {
                    Ok(wb) => {
                        self.recent_files.retain(|x| x != &path);
                        self.recent_files.insert(0, path.clone());
                        self.recent_files.truncate(8);

                        self.current_path = Some(path);
                        self.sheet_layouts =
                            wb.sheets.iter().map(SheetLayoutState::from_sheet).collect();
                        self.active_sheet = wb.sheets.iter().position(|s| !s.hidden).unwrap_or(0);
                        self.workbook = Some(wb);
                        self.formula_graph = FormulaDependencyGraph::default();
                        self.is_dirty = false;
                        self.undo_stack.clear();
                        self.redo_stack.clear();
                        self.last_find_signature.clear();
                        self.select_single_cell(Some((0, 0)), false);
                        self.error_msg = None;
                        self.status_toast = Some("工作簿加载完成".to_string());
                        self.resizing_col = None;
                        self.resizing_row = None;
                    }
                    Err(err) => {
                        self.error_msg = Some(err);
                    }
                }
            }
            Err(mpsc::TryRecvError::Empty) => {
                ctx.request_repaint_after(Duration::from_millis(50));
            }
            Err(mpsc::TryRecvError::Disconnected) => {
                self.loading_rx = None;
                self.loading_file_name = None;
            }
        }
    }

    pub fn pick_and_open(&mut self) {
        if let Some(path) = rfd::FileDialog::new()
            .add_filter(
                "WPS / Excel 表格",
                &["et", "ett", "xlsx", "xlsm", "xls", "xlsb", "ods", "csv"],
            )
            .pick_file()
        {
            self.start_async_open(path);
        }
    }

    pub fn trigger_save_current(&mut self) {
        let Some(wb) = &self.workbook else { return };
        if let Some(p) = &self.current_path {
            if wb.source_format == SourceFormat::Xlsx {
                self.pending_overwrite_path = Some(p.clone());
                return;
            }
            if wb.risk_info.requires_safe_save_as(wb.source_format) {
                // 弹出安全检查窗口解释为何不能直接覆盖原文件，并引导安全另存为
                self.pending_overwrite_path = Some(p.clone());
                return;
            }
        }
        self.save_as_xlsx();
    }

    pub fn save_as_xlsx(&mut self) {
        let Some(wb) = &self.workbook else { return };
        let default_name = if wb.file_name.to_ascii_lowercase().ends_with(".xlsx") {
            wb.file_name.clone()
        } else {
            let stem = Path::new(&wb.file_name)
                .file_stem()
                .map(|s| s.to_string_lossy().to_string())
                .unwrap_or_else(|| "导出表格".to_string());
            format!("{stem}.xlsx")
        };

        let Some(save_path) = rfd::FileDialog::new()
            .set_file_name(&default_name)
            .add_filter("Excel 工作簿 (*.xlsx)", &["xlsx"])
            .save_file()
        else {
            return;
        };

        self.execute_save_xlsx(&save_path, false);
    }

    pub fn execute_save_xlsx(&mut self, path: &Path, backup_first: bool) {
        let Some(current) = self.workbook.as_ref() else {
            return;
        };
        if let Err(error) = validate_xlsx_save_path(
            self.current_path.as_deref(),
            current.source_format,
            path,
        ) {
            self.error_msg = Some(error);
            return;
        }
        let Some(wb) = &mut self.workbook else {
            return;
        };
        match save_workbook_xlsx_safe(wb, &self.sheet_layouts, path, backup_first) {
            Ok(()) => {
                wb.source_format = SourceFormat::Xlsx;
                wb.file_name = path
                    .file_name()
                    .map(|name| name.to_string_lossy().to_string())
                    .unwrap_or_else(|| "工作簿.xlsx".to_string());
                wb.risk_info = WorkbookRiskInfo::default();
                self.is_dirty = false;
                self.current_path = Some(path.to_path_buf());
                self.status_toast = Some("已通过临时文件校验并安全保存 .xlsx".to_string());
           }
            Err(e) => {
                self.error_msg = Some(e);
            }
        }
    }

    pub fn export_current_sheet_csv(&mut self) {
        let Some(wb) = &self.workbook else { return };
        let Some(sheet) = wb.sheets.get(self.active_sheet) else {
            return;
        };
        let default_name = format!("{}.csv", sheet.name);
        let Some(save_path) = rfd::FileDialog::new()
            .set_file_name(&default_name)
            .add_filter("CSV (UTF-8)", &["csv"])
            .save_file()
        else {
            return;
        };

        match save_delimited_csv_safe(sheet, &save_path) {
            Ok(()) => {
                self.status_toast = Some("已安全导出 CSV（UTF-8 BOM）".to_string());
            }
            Err(e) => {
                self.error_msg = Some(e);
            }
        }
    }

    pub fn select_single_cell(&mut self, cell: Option<(usize, usize)>, scroll_center: bool) {
        self.sel_anchor = cell;
        self.sel_focus = cell;
        self.selection_ranges = cell
            .map(|(r, c)| vec![SelectionRange::new(r, c, r, c, SelectionKind::Cells)])
            .unwrap_or_default();
        if let Some((r, c)) = cell {
            self.pending_scroll_to = Some((r, c, scroll_center));
        }
        self.update_name_box_for_selection();
    }

    pub fn selection_bounds(&self) -> Option<(usize, usize, usize, usize)> {
        if let Some(range) = self.selection_ranges.last() {
            return Some(range.bounds());
        }
        let (r0, c0) = self.sel_anchor?;
        let (r1, c1) = self.sel_focus.unwrap_or((r0, c0));
        Some((
            r0.min(r1),
            c0.min(c1),
            r0.max(r1),
            c0.max(c1),
        ))
    }

    fn selected_ranges(&self) -> Vec<SelectionRange> {
        if !self.selection_ranges.is_empty() {
            return self.selection_ranges.clone();
        }
        self.selection_bounds()
            .map(|(r0, c0, r1, c1)| {
                vec![SelectionRange::new(r0, c0, r1, c1, SelectionKind::Cells)]
            })
            .unwrap_or_default()
    }

    fn selected_axis_indices(
        &self,
        kind: SelectionKind,
        fallback: usize,
        max_exclusive: usize,
    ) -> Vec<usize> {
        let mut indices = Vec::new();
        for range in self.selected_ranges().into_iter().filter(|range| range.kind == kind) {
            let (start, end) = match kind {
                SelectionKind::Rows => (range.r0, range.r1),
                SelectionKind::Columns => (range.c0, range.c1),
                SelectionKind::Cells => continue,
            };
            if start < max_exclusive {
                indices.extend(start..=end.min(max_exclusive.saturating_sub(1)));
            }
        }
        if indices.is_empty() {
            if fallback < max_exclusive {
                indices.push(fallback);
            }
        }
        indices.sort_unstable();
        indices.dedup();
        indices
    }

    pub fn focus_cell(&self) -> Option<(usize, usize)> {
        self.sel_focus.or(self.sel_anchor)
    }

    pub fn update_name_box_for_selection(&mut self) {
        if let Some((r0, c0, r1, c1)) = self.selection_bounds() {
            if r0 == r1 && c0 == c1 {
                self.name_box_text = format!("{}{}", col_to_excel_name(c0), r0 + 1);
            } else {
                self.name_box_text = format!(
                    "{}{}:{}{}",
                    col_to_excel_name(c0),
                    r0 + 1,
                    col_to_excel_name(c1),
                    r1 + 1
                );
            }
        } else {
            self.name_box_text.clear();
        }
        self.sync_formula_bar_from_focus();
    }

    pub fn sync_formula_bar_from_focus(&mut self) {
        // 公式栏正在编辑时，网格选区变化不能覆盖尚未提交的输入文本。
        if self.formula_bar_edit_cell.is_some() {
            return;
        }
        let Some((r, c)) = self.focus_cell() else {
            self.formula_bar_text.clear();
            return;
        };
        let (val, formula, _) = self.resolve_cell_value(r, c);
        self.formula_bar_text = formula.unwrap_or(val);
    }

    pub fn resolve_cell_value(
        &self,
        r: usize,
        c: usize,
    ) -> (String, Option<String>, Option<CellKind>) {
        let Some(wb) = &self.workbook else {
            return (String::new(), None, None);
        };
        let Some(sheet) = wb.sheets.get(self.active_sheet) else {
            return (String::new(), None, None);
        };
        let (tr, tc) = if let Some(&m_idx) = sheet.merge_map.get(&(r, c)) {
            let m = &sheet.merges[m_idx];
            (m.r0, m.c0)
        } else {
            (r, c)
        };
        let cell = sheet.rows.get(tr).and_then(|row| row.get(tc));
        let val = cell.map(|x| x.text.clone()).unwrap_or_default();
        let kind = cell.map(|x| x.kind);
        let formula = sheet.formulas.get(&(tr, tc)).cloned();
        (val, formula, kind)
    }

    pub fn compute_selection_stats(&self) -> Option<SelectionStats> {
        let ranges = self.selected_ranges();
        let selected_area = ranges.iter().map(|range| range.area()).sum::<usize>();
        if selected_area <= 1 || selected_area > 150_000 {
            return None;
        }
        let wb = self.workbook.as_ref()?;
        let sheet = wb.sheets.get(self.active_sheet)?;

        let mut count = 0usize;
        let mut numeric_count = 0usize;
        let mut sum = 0.0f64;
        let mut min = f64::INFINITY;
        let mut max = f64::NEG_INFINITY;
        let mut scanned = 0usize;

        for range in ranges {
            if range.r0 >= sheet.rows.len() {
                continue;
            }
            let r_end = range.r1.min(sheet.rows.len().saturating_sub(1));
            for r in range.r0..=r_end {
                let Some(row) = sheet.rows.get(r) else { continue };
                if range.c0 >= row.len() {
                    continue;
                }
                let c_end = range.c1.min(row.len().saturating_sub(1));
                for c in range.c0..=c_end {
                    scanned += 1;
                    if scanned > 150_000 {
                        return None;
                    }
                    let cell = &row[c];
                    if !cell.text.is_empty() {
                        count += 1;
                        if cell.kind == CellKind::Number {
                            if let Ok(value) = cell.text.parse::<f64>() {
                                numeric_count += 1;
                                sum += value;
                                min = min.min(value);
                                max = max.max(value);
                            }
                        }
                    }
                }
            }
        }

        if count == 0 {
            return None;
        }
        Some(SelectionStats {
            count,
            numeric_count,
            sum,
            avg: if numeric_count > 0 { sum / numeric_count as f64 } else { 0.0 },
            min: if numeric_count > 0 { min } else { 0.0 },
            max: if numeric_count > 0 { max } else { 0.0 },
        })
    }

    pub fn copy_selection_to_clipboard(&mut self, ctx: &egui::Context) {
        let ranges = self.selected_ranges();
        if ranges.is_empty() {
            return;
        }
        let selected_area = ranges.iter().fold(0usize, |total, range| {
            total.saturating_add(range.area())
        });
        if selected_area > 1_000_000 {
            self.status_toast = Some("当前多区域选区超过 100 万个单元格，已取消复制".to_string());
            return;
        }
        let Some(wb) = &self.workbook else { return };
        let Some(sheet) = wb.sheets.get(self.active_sheet) else { return };

        let max_used_col = sheet.rows.iter().map(Vec::len).max().unwrap_or(0)
            .max(sheet.col_count).saturating_sub(1);
        let mut blocks = Vec::new();
        let mut copied_cells = 0usize;
        for range in ranges {
            if range.r0 >= sheet.rows.len() || range.c0 > max_used_col {
                continue;
            }
            let max_r = range.r1.min(sheet.rows.len().saturating_sub(1));
            let max_c = range.c1.min(max_used_col);
            if range.r0 > max_r || range.c0 > max_c {
                continue;
            }
            let mut block = String::new();
            for r in range.r0..=max_r {
                if r > range.r0 {
                    block.push('\n');
                }
                let row = sheet.rows.get(r);
                for c in range.c0..=max_c {
                    if c > range.c0 {
                        block.push('\t');
                    }
                    if let Some(cell) = row.and_then(|values| values.get(c)) {
                        // 公式单元格在 cell.text 中保存的是计算结果；复制时必须优先
                        // 读取公式表，才能让粘贴路径重新写入公式而不是只写入数值。
                        let clipboard_value = sheet
                            .formulas
                            .get(&(r, c))
                            .map(String::as_str)
                            .unwrap_or(&cell.text);
                        block.push_str(&encode_tsv_field(clipboard_value));
                    }
                }
            }
            copied_cells = copied_cells.saturating_add(
                (max_r - range.r0 + 1).saturating_mul(max_c - range.c0 + 1)
            );
            blocks.push(block);
        }
        if blocks.is_empty() {
            ctx.copy_text(String::new());
            return;
        }
        // 多个不连续区域以空行分隔，保持每个区域内部的 TSV 行列结构。
        let clipboard_text = blocks.join("\n\n");
        match arboard::Clipboard::new().and_then(|mut clipboard| clipboard.set_text(clipboard_text.clone())) {
            Ok(()) => {}
            Err(error) => {
                // 保留 egui 后端作为兜底，避免系统剪贴板接口暂时不可用时完全失效。
                ctx.copy_text(clipboard_text);
                self.status_toast = Some(format!("系统剪贴板写入失败，已交由界面后端处理：{error}"));
                return;
            }
        }
        self.status_toast = Some(if copied_cells == 1 {
            "已复制单元格内容".to_string()
        } else {
            format!("已复制 {copied_cells} 个单元格（{} 个区域）", blocks.len())
        });
    }

    pub fn paste_clipboard_text(&mut self, text: &str) {
        if text.is_empty() {
            return;
        }
        let matrix = match parse_clipboard_tsv(text) {
            Ok(matrix) => matrix,
            Err(error) => {
                self.status_toast = Some(error);
                return;
            }
        };
        if matrix.is_empty() {
            return;
        }

        let row_count = matrix.len();
        let col_count = matrix.iter().map(Vec::len).max().unwrap_or(0);
        let cell_count = matrix.iter().fold(0usize, |total, row| total.saturating_add(row.len()));
        if cell_count == 0 {
            return;
        }
        if cell_count > 1_000_000 {
            self.status_toast = Some("剪贴板包含超过 100 万个单元格，已取消粘贴".to_string());
            return;
        }

        let start = self
            .selection_ranges
            .last()
            .filter(|range| range.kind == SelectionKind::Cells)
            .map(|range| (range.r0, range.c0))
            .or_else(|| self.focus_cell());
        let Some((start_row, start_col)) = start else {
            self.status_toast = Some("请先选择粘贴目标单元格".to_string());
            return;
        };
        if start_row.saturating_add(row_count) > 1_048_576
            || start_col.saturating_add(col_count) > 16_384
        {
            self.status_toast = Some("粘贴区域超出 Excel 工作表行列上限，已取消粘贴".to_string());
            return;
        }

        let sheet_idx = self.active_sheet;
        let Some(before) = self.capture_sheet_snapshot(sheet_idx) else {
            return;
        };
        let mut changed = false;
        let mut written_cells = HashSet::new();

        if let Some(workbook) = &mut self.workbook {
            if let Some(sheet) = workbook.sheets.get_mut(sheet_idx) {
                for (row_offset, values) in matrix.iter().enumerate() {
                    for (col_offset, value) in values.iter().enumerate() {
                        let row = start_row + row_offset;
                        let col = start_col + col_offset;
                        let (target_row, target_col) =
                            if let Some(&merge_index) = sheet.merge_map.get(&(row, col)) {
                                let merge = &sheet.merges[merge_index];
                                (merge.r0, merge.c0)
                            } else {
                                (row, col)
                            };
                        if !written_cells.insert((target_row, target_col)) {
                            continue;
                        }

                        let old_cell = sheet
                            .rows
                            .get(target_row)
                            .and_then(|cells| cells.get(target_col))
                            .cloned()
                            .unwrap_or_default();
                        let old_formula = sheet.formulas.get(&(target_row, target_col)).cloned();

                        if value.trim_start().starts_with('=') {
                            let formula = value.trim().to_string();
                            sheet.formulas.insert((target_row, target_col), formula.clone());
                            sheet.set_cell_text_preserve_style(target_row, target_col, formula);
                        } else {
                            sheet.formulas.remove(&(target_row, target_col));
                            sheet.set_cell_text_preserve_style(target_row, target_col, value.clone());
                        }

                        let new_cell = sheet
                            .rows
                            .get(target_row)
                            .and_then(|cells| cells.get(target_col))
                            .cloned()
                            .unwrap_or_default();
                        let new_formula = sheet.formulas.get(&(target_row, target_col));
                        if old_cell.text != new_cell.text
                            || old_cell.kind != new_cell.kind
                            || old_formula.as_ref() != new_formula
                        {
                            changed = true;
                        }
                    }
                }
            }
            if changed {
                recalculate_workbook_with_graph(workbook, &mut self.formula_graph);
            }
        }

        if !changed {
            self.status_toast = Some("剪贴板内容与目标单元格相同".to_string());
            return;
        }

        if let Some(after) = self.capture_sheet_snapshot(sheet_idx) {
            self.push_undo(UndoAction::SheetState { before, after });
        }
        self.is_dirty = true;
        self.last_find_signature.clear();

        let end = (
            start_row + row_count.saturating_sub(1),
            start_col + col_count.saturating_sub(1),
        );
        self.sel_anchor = Some((start_row, start_col));
        self.sel_focus = Some(end);
        self.selection_ranges = vec![SelectionRange::new(
            start_row,
            start_col,
            end.0,
            end.1,
            SelectionKind::Cells,
        )];
        self.update_name_box_for_selection();
        self.status_toast = Some(format!("已粘贴 {cell_count} 个单元格"));
    }

    /// 将字体色/填充色应用到当前矩形选区，并纳入撤销/重做。
    fn apply_selection_style_update<F>(&mut self, mut update: F, label: &str)
    where
        F: FnMut(&mut CellStyle, usize, usize, (usize, usize, usize, usize)),
    {
        let ranges = self.selected_ranges();
        if ranges.is_empty() {
            return;
        }
        let cell_count = ranges.iter().fold(0usize, |total, range| {
            total.saturating_add(range.area())
        });
        if cell_count > 250_000 {
            self.status_toast = Some("当前多区域选区超过 25 万个单元格，请缩小选区后再设置格式".to_string());
            return;
        }
        let Some(before) = self.capture_sheet_snapshot(self.active_sheet) else { return };
        let Some(wb) = self.workbook.as_mut() else { return };
        let Some(sheet) = wb.sheets.get_mut(self.active_sheet) else { return };

        for range in &ranges {
            let bounds = range.bounds();
            for r in range.r0..=range.r1.min(1_048_575) {
                for c in range.c0..=range.c1.min(16_383) {
                    if sheet.rows.len() <= r {
                        sheet.rows.resize_with(r + 1, Vec::new);
                    }
                    if sheet.rows[r].len() <= c {
                        sheet.rows[r].resize_with(c + 1, CellValue::default);
                    }
                    let old_idx = sheet.rows[r][c].style_idx;
                    let mut style = sheet.style_of(old_idx).clone();
                    update(&mut style, r, c, bounds);
                    let style_idx = if let Some(idx) = sheet.styles.iter().position(|item| item == &style) {
                        idx as u32
                    } else {
                        sheet.styles.push(style);
                        (sheet.styles.len() - 1) as u32
                    };
                    sheet.rows[r][c].style_idx = style_idx;
                }
            }
        }
        let after = self.capture_sheet_snapshot(self.active_sheet);
        if let Some(after) = after {
            self.push_undo(UndoAction::SheetState { before, after });
            self.is_dirty = true;
            self.status_toast = Some(format!(
                "已将{label}应用到 {} 个区域（共 {cell_count} 个单元格）",
                ranges.len()
            ));
        }
    }

    pub fn apply_selection_colors(
        &mut self,
        font_color: Option<[u8; 3]>,
        bg_color: Option<[u8; 3]>,
    ) {
        self.apply_selection_style_update(
            |style, _, _, _| {
                if let Some(color) = font_color {
                    style.font_color = Some(color);
                }
                if let Some(color) = bg_color {
                    style.bg_color = Some(color);
                }
            },
            "颜色",
        );
    }

    pub fn apply_selection_number_format(&mut self, mode: NumFormatMode) {
        let code = match mode {
            NumFormatMode::Auto => None,
            NumFormatMode::Thousands => Some("#,##0.####"),
            NumFormatMode::TwoDecimals => Some("#,##0.00"),
            NumFormatMode::Percent => Some("0.00%"),
        };
        self.apply_selection_style_update(
            |style, _, _, _| style.num_fmt = code.map(str::to_string),
            "数字格式",
        );
    }

    pub fn toggle_selection_percent_format(&mut self) {
        let ranges = self.selected_ranges();
        if ranges.is_empty() {
            return;
        }
        let all_percent = self.workbook.as_ref()
            .and_then(|wb| wb.sheets.get(self.active_sheet))
            .is_some_and(|sheet| {
                ranges.iter().all(|range| {
                    (range.r0..=range.r1).all(|row| {
                        (range.c0..=range.c1).all(|col| {
                            sheet.rows.get(row).and_then(|cells| cells.get(col))
                                .is_some_and(|cell| {
                                    sheet.style_of(cell.style_idx).num_fmt.as_deref()
                                        .is_some_and(|fmt| fmt.contains('%'))
                                })
                        })
                    })
                })
            });
        self.apply_selection_style_update(
            |style, _, _, _| {
                style.num_fmt = if all_percent { None } else { Some("0.00%".to_string()) };
            },
            if all_percent { "取消百分比格式" } else { "百分比格式" },
        );
    }

    pub fn adjust_selection_decimal_places(&mut self, increase: bool) {
        self.apply_selection_style_update(
            |style, _, _, _| {
                style.num_fmt = adjust_num_format_decimal_places(style.num_fmt.as_deref(), increase);
            },
            if increase { "增加小数位数" } else { "减少小数位数" },
        );
    }

    pub fn apply_selection_format(
        &mut self,
        bold: Option<bool>,
        italic: Option<bool>,
        wrap_text: Option<bool>,
        h_align: Option<HAlign>,
        v_align: Option<VAlign>,
    ) {
        self.apply_selection_style_update(
            |style, _, _, _| {
                if let Some(value) = bold {
                    style.bold = value;
                }
                if let Some(value) = italic {
                    style.italic = value;
                }
                if let Some(value) = wrap_text {
                    style.wrap_text = value;
                }
                if let Some(value) = h_align {
                    style.h_align = value;
                }
                if let Some(value) = v_align {
                    style.v_align = value;
                }
            },
            "格式",
        );
    }

    pub fn apply_selection_border_mode(&mut self, mode: u8) {
        self.apply_selection_style_update(
            |style, row, col, (r0, c0, r1, c1)| {
                let edge = BorderEdge {
                    style: BorderStyle::Thin,
                    color: Some([0, 0, 0]),
                };
                match mode {
                    0 => {
                        if row == r0 { style.border_top = edge; }
                        if row == r1 { style.border_bottom = edge; }
                        if col == c0 { style.border_left = edge; }
                        if col == c1 { style.border_right = edge; }
                    }
                    1 => {
                        style.border_top = edge;
                        style.border_bottom = edge;
                        style.border_left = edge;
                        style.border_right = edge;
                    }
                    2 => style.border_bottom = edge,
                    _ => {
                        style.border_top = BorderEdge::default();
                        style.border_bottom = BorderEdge::default();
                        style.border_left = BorderEdge::default();
                        style.border_right = BorderEdge::default();
                    }
                }
            },
            "边框",
        );
    }

    fn push_undo(&mut self, action: UndoAction) {
        self.undo_stack.push(action);
        if self.undo_stack.len() > MAX_UNDO_STEPS {
            self.undo_stack.remove(0);
        }
        self.redo_stack.clear();
    }

    fn capture_sheet_snapshot(&self, idx: usize) -> Option<SheetSnapshot> {
        let wb = self.workbook.as_ref()?;
        let sheet = wb.sheets.get(idx)?;
        let layout = self.sheet_layouts.get(idx)?;
        Some(SheetSnapshot {
            sheet_idx: idx,
            rows: sheet.rows.clone(),
            formulas: sheet.formulas.clone(),
            merges: sheet.merges.clone(),
            styles: sheet.styles.clone(),
            col_count: sheet.col_count,
            col_widths: layout.col_widths.clone(),
            row_heights: layout.row_heights.clone(),
            focus: self.focus_cell(),
        })
    }

    fn restore_sheet_snapshot(&mut self, snap: SheetSnapshot) {
        if let Some(wb) = &mut self.workbook {
            if let Some(sheet) = wb.sheets.get_mut(snap.sheet_idx) {
                sheet.rows = snap.rows;
                sheet.formulas = snap.formulas;
                sheet.merges = snap.merges;
                sheet.styles = snap.styles;
                sheet.col_count = snap.col_count;
                sheet.rebuild_merge_map();
                recalculate_workbook_with_graph(wb, &mut self.formula_graph);
            }
        }
        if let Some(layout) = self.sheet_layouts.get_mut(snap.sheet_idx) {
            layout.col_widths = snap.col_widths;
            layout.row_heights = snap.row_heights;
        }
        self.active_sheet = snap.sheet_idx;
        if let Some(pos) = snap.focus {
            self.select_single_cell(Some(pos), false);
        }
        self.is_dirty = true;
        self.last_find_signature.clear();
    }

    pub fn perform_undo(&mut self) {
        let Some(action) = self.undo_stack.pop() else {
            return;
        };
        match action {
            UndoAction::CellEdit {
                sheet_idx,
                r,
                c,
                old_cell,
                old_formula,
                new_cell,
                new_formula,
            } => {
                if let Some(wb) = &mut self.workbook {
                    if let Some(sheet) = wb.sheets.get_mut(sheet_idx) {
                        if sheet.rows.len() <= r {
                            sheet.rows.resize_with(r + 1, Vec::new);
                        }
                        if sheet.rows[r].len() <= c {
                            sheet.rows[r].resize_with(c + 1, CellValue::default);
                        }
                        sheet.rows[r][c] = old_cell.clone();
                        match &old_formula {
                            Some(f) => {
                                sheet.formulas.insert((r, c), f.clone());
                            }
                            None => {
                                sheet.formulas.remove(&(r, c));
                            }
                        }
                if old_formula == new_formula {
                            recalculate_workbook_incremental(wb, &mut self.formula_graph, sheet_idx, r, c);
                        } else {
                            recalculate_workbook_with_graph(wb, &mut self.formula_graph);
                        }
                    }
                }
                self.active_sheet = sheet_idx;
                self.select_single_cell(Some((r, c)), false);
                self.is_dirty = true;
                self.last_find_signature.clear();
                self.redo_stack.push(UndoAction::CellEdit {
                    sheet_idx,
                    r,
                    c,
                    old_cell,
                    old_formula,
                    new_cell,
                    new_formula,
                });
                self.status_toast = Some("已撤销".to_string());
            }
            UndoAction::SheetState { before, after } => {
                self.restore_sheet_snapshot(before.clone());
                self.redo_stack
                    .push(UndoAction::SheetState { before, after });
                self.status_toast = Some("已撤销操作".to_string());
            }
        }
    }

    pub fn perform_redo(&mut self) {
        let Some(action) = self.redo_stack.pop() else {
            return;
        };
        match action {
            UndoAction::CellEdit {
                sheet_idx,
                r,
                c,
                old_cell,
                old_formula,
                new_cell,
                new_formula,
            } => {
                if let Some(wb) = &mut self.workbook {
                    if let Some(sheet) = wb.sheets.get_mut(sheet_idx) {
                        if sheet.rows.len() <= r {
                            sheet.rows.resize_with(r + 1, Vec::new);
                        }
                        if sheet.rows[r].len() <= c {
                            sheet.rows[r].resize_with(c + 1, CellValue::default);
                        }
                        sheet.rows[r][c] = new_cell.clone();
                        match &new_formula {
                            Some(f) => {
                                sheet.formulas.insert((r, c), f.clone());
                            }
                            None => {
                                sheet.formulas.remove(&(r, c));
                            }
                        }
                        if old_formula == new_formula {
                            recalculate_workbook_incremental(wb, &mut self.formula_graph, sheet_idx, r, c);
                        } else {
                            recalculate_workbook_with_graph(wb, &mut self.formula_graph);
                        }
                    }
                }
                self.active_sheet = sheet_idx;
                self.select_single_cell(Some((r, c)), false);
                self.is_dirty = true;
                self.last_find_signature.clear();
                self.undo_stack.push(UndoAction::CellEdit {
                    sheet_idx,
                    r,
                    c,
                    old_cell,
                    old_formula,
                    new_cell,
                    new_formula,
                });
                self.status_toast = Some("已重做".to_string());
            }
            UndoAction::SheetState { before, after } => {
                self.restore_sheet_snapshot(after.clone());
                self.undo_stack
                    .push(UndoAction::SheetState { before, after });
                self.status_toast = Some("已重做操作".to_string());
            }
        }
    }

    pub fn begin_edit_cell(&mut self, r: usize, c: usize) {
        let (val, formula, _) = self.resolve_cell_value(r, c);
        self.editing_cell = Some((r, c));
        self.editing_text = formula.unwrap_or(val);
        self.editing_just_started = true;
    }

    pub fn commit_edit_cell(&mut self, move_down: bool) {
        let Some((r, c)) = self.editing_cell.take() else {
            return;
        };
        let input = self.editing_text.clone();
        self.apply_cell_input(r, c, input, move_down);
    }

    pub fn apply_cell_input(&mut self, r: usize, c: usize, input: String, move_down: bool) {
        self.apply_cell_input_on_sheet(self.active_sheet, r, c, input, move_down);
    }

    fn apply_cell_input_on_sheet(
        &mut self,
        sheet_idx: usize,
        r: usize,
        c: usize,
        input: String,
        move_down: bool,
    ) {
        let mut undo_item: Option<UndoAction> = None;
        if let Some(wb) = &mut self.workbook {
            let mut edit_info: Option<(usize, usize, CellValue, Option<String>)> = None;
            if let Some(sheet) = wb.sheets.get_mut(sheet_idx) {
                let (tr, tc) = if let Some(&m_idx) = sheet.merge_map.get(&(r, c)) {
                    let m = &sheet.merges[m_idx];
                    (m.r0, m.c0)
                } else { (r, c) };
                let old_cell = sheet.rows.get(tr).and_then(|rw| rw.get(tc)).cloned().unwrap_or_default();
                let old_formula = sheet.formulas.get(&(tr, tc)).cloned();
                if input.trim_start().starts_with('=') {
                    let formula = input.trim().to_string();
                    sheet.formulas.insert((tr, tc), formula.clone());
                    sheet.set_cell_text_preserve_style(tr, tc, formula);
                } else {
                    sheet.formulas.remove(&(tr, tc));
                    sheet.set_cell_text_preserve_style(tr, tc, input);
                }
                edit_info = Some((tr, tc, old_cell, old_formula));
            }
            if let Some((tr, tc, old_cell, old_formula)) = edit_info {
                let current_formula = wb.sheets.get(sheet_idx)
                    .and_then(|sheet| sheet.formulas.get(&(tr, tc)));
                let formula_changed = current_formula != old_formula.as_ref();
                // 公式单元格即使重新提交了相同公式，也必须完整重算。
                // 增量重算入口针对普通输入单元格：它会失效该坐标的缓存，
                // 但不会把该坐标本身作为公式重新求值，导致公式文本留在单元格中。
                if formula_changed || current_formula.is_some() {
                    recalculate_workbook_with_graph(wb, &mut self.formula_graph);
                } else {
                    recalculate_workbook_incremental(wb, &mut self.formula_graph, sheet_idx, tr, tc);
                }
                if let Some(sheet) = wb.sheets.get(sheet_idx) {
                    let new_cell = sheet.rows.get(tr).and_then(|rw| rw.get(tc)).cloned().unwrap_or_default();
                    let new_formula = sheet.formulas.get(&(tr, tc)).cloned();
                    if old_cell.text != new_cell.text || old_formula != new_formula {
                        undo_item = Some(UndoAction::CellEdit {
                            sheet_idx, r: tr, c: tc, old_cell, old_formula, new_cell, new_formula,
                        });
                    }
                }
            }
        }
        if let Some(act) = undo_item {
            self.push_undo(act);
            self.is_dirty = true;
            self.last_find_signature.clear();
        }
        if move_down { self.select_single_cell(Some((r + 1, c)), false); }
        else { self.sync_formula_bar_from_focus(); }
    }

    /// 提交公式栏中的内容到当前单元格。
    /// 独立封装提交路径，确保公式栏与网格内编辑使用同一套重算、撤销和脏状态逻辑。
    pub fn commit_formula_bar(&mut self, move_down: bool) {
        let input = self.formula_bar_text.clone();
        if let Some((sheet_idx, r, c)) = self.formula_bar_edit_cell.take() {
            self.apply_cell_input_on_sheet(sheet_idx, r, c, input, move_down);
        } else if let Some((r, c)) = self.focus_cell() {
            self.apply_cell_input(r, c, input, move_down);
        }
    }

    pub fn clear_selection_content(&mut self) {
        let ranges = self.selected_ranges();
        if ranges.is_empty() {
            return;
        }
        let selected_area = ranges.iter().fold(0usize, |total, range| {
            total.saturating_add(range.area())
        });
        if selected_area > 1_000_000 {
            self.status_toast = Some("当前选区超过 100 万个单元格，请缩小选区后再清空".to_string());
            return;
        }
        let sheet_idx = self.active_sheet;
        let Some(before) = self.capture_sheet_snapshot(sheet_idx) else { return };

        let mut changed = false;
        if let Some(wb) = &mut self.workbook {
            if let Some(sheet) = wb.sheets.get_mut(sheet_idx) {
                for range in &ranges {
                    let max_r = range.r1.min(sheet.rows.len().saturating_sub(1));
                    if range.r0 > max_r {
                        continue;
                    }
                    for r in range.r0..=max_r {
                        let Some(row) = sheet.rows.get_mut(r) else { continue };
                        let max_c = range.c1.min(row.len().saturating_sub(1));
                        if range.c0 > max_c {
                            continue;
                        }
                        for c in range.c0..=max_c {
                            if !row[c].text.is_empty() || sheet.formulas.contains_key(&(r, c)) {
                                row[c].text.clear();
                                row[c].kind = CellKind::Empty;
                                sheet.formulas.remove(&(r, c));
                                changed = true;
                            }
                        }
                    }
                }
                if changed {
                    recalculate_workbook_with_graph(wb, &mut self.formula_graph);
                }
            }
        }

        if changed {
            if let Some(after) = self.capture_sheet_snapshot(sheet_idx) {
                self.push_undo(UndoAction::SheetState { before, after });
            }
            self.is_dirty = true;
            self.last_find_signature.clear();
            self.sync_formula_bar_from_focus();
            self.status_toast = Some(format!("已清空 {} 个选区的内容", ranges.len()));
        }
    }

    pub fn insert_row(&mut self, at: usize) {
        let sheet_idx = self.active_sheet;
        let current_rows = self.workbook.as_ref()
            .and_then(|wb| wb.sheets.get(sheet_idx))
            .map(|sheet| sheet.rows.len())
            .unwrap_or(0);
        let has_row_selection = self.selected_ranges().iter().any(|range| range.kind == SelectionKind::Rows);
        let selected = self.selected_axis_indices(SelectionKind::Rows, at, 1_048_576);
        let insert_positions: Vec<usize> = if has_row_selection {
            selected.iter().map(|row| (*row).min(current_rows)).collect()
        } else {
            vec![at.min(current_rows)]
        };
        let insert_at = insert_positions.first().copied().unwrap_or(at.min(current_rows));
        let insert_count = insert_positions.len().max(1);
        if current_rows.saturating_add(insert_count) > 1_048_576 {
            self.status_toast = Some("工作表已达到 Excel 最大行数，无法插入所选数量的行".to_string());
            return;
        }
        let Some(before) = self.capture_sheet_snapshot(sheet_idx) else { return };
        if let Some(wb) = &mut self.workbook {
            if let Some(sheet) = wb.sheets.get_mut(sheet_idx) {
                for &position in insert_positions.iter().rev() {
                    sheet.insert_row_at(position);
                }
                recalculate_workbook_with_graph(wb, &mut self.formula_graph);
            }
        }
        if let Some(layout) = self.sheet_layouts.get_mut(sheet_idx) {
            for &position in insert_positions.iter().rev() {
                let layout_at = position.min(layout.row_heights.len());
                layout.row_heights.insert(layout_at, DEFAULT_ROW_HEIGHT);
            }
        }
        if let Some(after) = self.capture_sheet_snapshot(sheet_idx) {
            self.push_undo(UndoAction::SheetState { before, after });
        }
        self.is_dirty = true;
        self.last_find_signature.clear();
        self.select_single_cell(Some((insert_at, 0)), false);
        self.status_toast = Some(format!("已在第 {} 行上方插入 {} 行", insert_at + 1, insert_count));
    }

    pub fn delete_row(&mut self, at: usize) {
        let sheet_idx = self.active_sheet;
        let row_count = self.workbook.as_ref()
            .and_then(|wb| wb.sheets.get(sheet_idx))
            .map(|sheet| sheet.rows.len())
            .unwrap_or(0);
        let rows = self.selected_axis_indices(SelectionKind::Rows, at, row_count);
        if rows.is_empty() {
            return;
        }
        let Some(before) = self.capture_sheet_snapshot(sheet_idx) else { return };
        if let Some(wb) = &mut self.workbook {
            if let Some(sheet) = wb.sheets.get_mut(sheet_idx) {
                for &row in rows.iter().rev() {
                    sheet.delete_row_at(row);
                }
                recalculate_workbook_with_graph(wb, &mut self.formula_graph);
            }
        }
        if let Some(layout) = self.sheet_layouts.get_mut(sheet_idx) {
            for &row in rows.iter().rev() {
                if row < layout.row_heights.len() {
                    layout.row_heights.remove(row);
                }
            }
        }
        if let Some(after) = self.capture_sheet_snapshot(sheet_idx) {
            self.push_undo(UndoAction::SheetState { before, after });
        }
        self.is_dirty = true;
        self.last_find_signature.clear();
        let focus_row = rows[0].min(self.workbook.as_ref()
            .and_then(|wb| wb.sheets.get(sheet_idx))
            .map(|sheet| sheet.rows.len().saturating_sub(1))
            .unwrap_or(0));
        self.select_single_cell(Some((focus_row, 0)), false);
        self.status_toast = Some(format!("已删除 {} 行", rows.len()));
    }

    pub fn insert_col(&mut self, at: usize) {
        let sheet_idx = self.active_sheet;
        let current_cols = self.workbook.as_ref()
            .and_then(|wb| wb.sheets.get(sheet_idx))
            .map(|sheet| sheet.col_count)
            .unwrap_or(0);
        let has_column_selection = self.selected_ranges().iter().any(|range| range.kind == SelectionKind::Columns);
        let selected = self.selected_axis_indices(SelectionKind::Columns, at, 16_384);
        let insert_positions: Vec<usize> = if has_column_selection {
            selected.iter().map(|col| (*col).min(current_cols)).collect()
        } else {
            vec![at.min(current_cols)]
        };
        let insert_at = insert_positions.first().copied().unwrap_or(at.min(current_cols));
        let insert_count = insert_positions.len().max(1);
        if current_cols.saturating_add(insert_count) > 16_384 {
            self.status_toast = Some("工作表已达到 Excel 最大列数，无法插入所选数量的列".to_string());
            return;
        }
        let Some(before) = self.capture_sheet_snapshot(sheet_idx) else { return };
        if let Some(wb) = &mut self.workbook {
            if let Some(sheet) = wb.sheets.get_mut(sheet_idx) {
                for &position in insert_positions.iter().rev() {
                    sheet.insert_col_at(position);
                }
                recalculate_workbook_with_graph(wb, &mut self.formula_graph);
            }
        }
        if let Some(layout) = self.sheet_layouts.get_mut(sheet_idx) {
            for &position in insert_positions.iter().rev() {
                let old_hidden = std::mem::take(&mut layout.hidden_cols);
                layout.hidden_cols = old_hidden
                    .into_iter()
                    .map(|col| if col >= position { col.saturating_add(1) } else { col })
                    .collect();
                let layout_at = position.min(layout.col_widths.len());
                layout.col_widths.insert(layout_at, DEFAULT_COL_WIDTH);
            }
        }
        if let Some(after) = self.capture_sheet_snapshot(sheet_idx) {
            self.push_undo(UndoAction::SheetState { before, after });
        }
        self.is_dirty = true;
        self.last_find_signature.clear();
        self.select_single_cell(Some((0, insert_at)), false);
        self.status_toast = Some(format!("已在 {} 列左侧插入 {} 列", col_to_excel_name(insert_at), insert_count));
    }

    pub fn delete_col(&mut self, at: usize) {
        let sheet_idx = self.active_sheet;
        let col_count = self.workbook.as_ref()
            .and_then(|wb| wb.sheets.get(sheet_idx))
            .map(|sheet| sheet.col_count)
            .unwrap_or(0);
        let cols = self.selected_axis_indices(SelectionKind::Columns, at, col_count);
        if cols.is_empty() {
            return;
        }
        let Some(before) = self.capture_sheet_snapshot(sheet_idx) else { return };
        if let Some(wb) = &mut self.workbook {
            if let Some(sheet) = wb.sheets.get_mut(sheet_idx) {
                for &col in cols.iter().rev() {
                    sheet.delete_col_at(col);
                }
                recalculate_workbook_with_graph(wb, &mut self.formula_graph);
            }
        }
        if let Some(layout) = self.sheet_layouts.get_mut(sheet_idx) {
            for &col in cols.iter().rev() {
                let old_hidden = std::mem::take(&mut layout.hidden_cols);
                layout.hidden_cols = old_hidden
                    .into_iter()
                    .filter_map(|hidden| {
                        if hidden == col {
                            None
                        } else if hidden > col {
                            Some(hidden - 1)
                        } else {
                            Some(hidden)
                        }
                    })
                    .collect();
                if col < layout.col_widths.len() {
                    layout.col_widths.remove(col);
                }
            }
        }
        if let Some(after) = self.capture_sheet_snapshot(sheet_idx) {
            self.push_undo(UndoAction::SheetState { before, after });
        }
        self.is_dirty = true;
        self.last_find_signature.clear();
        let focus_col = cols[0].min(self.workbook.as_ref()
            .and_then(|wb| wb.sheets.get(sheet_idx))
            .map(|sheet| sheet.col_count.saturating_sub(1))
            .unwrap_or(0));
        self.select_single_cell(Some((0, focus_col)), false);
        self.status_toast = Some(format!("已删除 {} 列", cols.len()));
    }

    pub fn sort_by_column(&mut self, col: usize, ascending: bool) {
        let sheet_idx = self.active_sheet;
        let Some(before) = self.capture_sheet_snapshot(sheet_idx) else { return };
        let Some(wb) = &mut self.workbook else { return };
        let Some(sheet) = wb.sheets.get_mut(sheet_idx) else { return };
        let Some(layout) = self.sheet_layouts.get_mut(sheet_idx) else { return };
        if sheet.rows.is_empty() { return; }

        let created_backup = layout.original_rows_backup.is_none();
        if created_backup {
            layout.original_rows_backup = Some(sheet.rows.clone());
            layout.original_formulas_backup = Some(sheet.formulas.clone());
            layout.original_row_heights_backup = Some(layout.row_heights.clone());
            layout.original_row_heights_hint_backup = Some(sheet.row_heights_hint.clone());
            layout.original_merges_backup = Some(sheet.merges.clone());
        }
        let start = if self.sort_has_header && sheet.rows.len() > 1 { 1 } else { 0 };
        let mut order: Vec<usize> = (0..sheet.rows.len()).collect();
        order[start..].sort_by(|&ia, &ib| {
            let ca = sheet.rows[ia].get(col).map(|x| x.text.trim()).unwrap_or("");
            let cb = sheet.rows[ib].get(col).map(|x| x.text.trim()).unwrap_or("");
            match (ca.is_empty(), cb.is_empty()) {
                (true, true) => return std::cmp::Ordering::Equal,
                (true, false) => return std::cmp::Ordering::Greater,
                (false, true) => return std::cmp::Ordering::Less,
                _ => {}
            }
            let ord = match (ca.parse::<f64>(), cb.parse::<f64>()) {
                (Ok(na), Ok(nb)) => na.partial_cmp(&nb).unwrap_or(std::cmp::Ordering::Equal),
                _ => ca.to_lowercase().cmp(&cb.to_lowercase()),
            };
            if ascending { ord } else { ord.reverse() }
        });

        if !sheet.reorder_rows(&order) {
            if created_backup {
                layout.original_rows_backup = None;
                layout.original_formulas_backup = None;
                layout.original_row_heights_backup = None;
                layout.original_row_heights_hint_backup = None;
                layout.original_merges_backup = None;
            }
            self.status_toast = Some("排序已取消：排序区域包含跨多行合并单元格，当前无法安全重排".to_string());
            return;
        }
                recalculate_workbook_with_graph(wb, &mut self.formula_graph);
        let old_heights = layout.row_heights.clone();
        let mut reordered_heights: Vec<f32> = order.iter()
            .map(|&old_row| old_heights.get(old_row).copied().unwrap_or(DEFAULT_ROW_HEIGHT))
            .collect();
        reordered_heights.extend(old_heights.into_iter().skip(order.len()));
        layout.row_heights = reordered_heights;

        if let Some(after) = self.capture_sheet_snapshot(sheet_idx) {
            self.push_undo(UndoAction::SheetState { before, after });
        }
        self.last_find_signature.clear();
        self.is_dirty = true;
        self.status_toast = Some(format!(
            "已按 {} 列{}排序（公式位置已同步）",
            col_to_excel_name(col),
            if ascending { "升序" } else { "降序" }
        ));
    }

    pub fn restore_original_order(&mut self) {
        let sheet_idx = self.active_sheet;
        let Some(before) = self.capture_sheet_snapshot(sheet_idx) else { return };
        let Some(wb) = &mut self.workbook else { return };
        let Some(sheet) = wb.sheets.get_mut(sheet_idx) else { return };
        let Some(layout) = self.sheet_layouts.get_mut(sheet_idx) else { return };
        if let Some(backup) = layout.original_rows_backup.take() {
            sheet.rows = backup;
            if let Some(formulas) = layout.original_formulas_backup.take() {
                sheet.formulas = formulas;
            }
            if let Some(heights) = layout.original_row_heights_backup.take() {
                layout.row_heights = heights;
            }
            if let Some(heights_hint) = layout.original_row_heights_hint_backup.take() {
                sheet.row_heights_hint = heights_hint;
            }
            if let Some(merges) = layout.original_merges_backup.take() {
                sheet.merges = merges;
                sheet.rebuild_merge_map();
            }
                recalculate_workbook_with_graph(wb, &mut self.formula_graph);
            if let Some(after) = self.capture_sheet_snapshot(sheet_idx) {
                self.push_undo(UndoAction::SheetState { before, after });
            }
            self.last_find_signature.clear();
            self.is_dirty = true;
            self.status_toast = Some("已恢复工作表原始行顺序及公式".to_string());
        }
    }

    pub fn open_column_filter_modal(&mut self, col: usize) {
        let Some(wb) = &self.workbook else { return };
        let Some(sheet) = wb.sheets.get(self.active_sheet) else {
            return;
        };
        let Some(layout) = self.sheet_layouts.get(self.active_sheet) else {
            return;
        };

        let keep_header = layout.filter_keep_header;
        let start_r = if keep_header && sheet.rows.len() > 1 {
            1
        } else {
            0
        };
        let mut set = BTreeSet::new();
        for row in sheet.rows.iter().skip(start_r) {
            let val = row.get(col).map(|c| c.text.clone()).unwrap_or_default();
            set.insert(val);
            if set.len() >= 1000 {
                break;
            }
        }
        let all_values: Vec<String> = set.into_iter().collect();
        let checked = if let Some(existing) = layout.col_filters.get(&col) {
            existing.clone()
        } else {
            all_values.iter().cloned().collect()
        };

        self.filter_modal = Some(FilterModalState {
            col,
            search: String::new(),
            all_values,
            checked,
            keep_header,
        });
    }

    pub fn filter_by_cell_value(&mut self, r: usize, c: usize) {
        let (val, _, _) = self.resolve_cell_value(r, c);
        if let Some(layout) = self.sheet_layouts.get_mut(self.active_sheet) {
            let mut allowed = HashSet::new();
            allowed.insert(val.clone());
            layout.col_filters.insert(c, allowed);
            self.last_find_signature.clear();
            self.status_toast = Some(format!(
                "已筛选 {} 列等于 \"{}\" 的行",
                col_to_excel_name(c),
                if val.is_empty() { "(空)" } else { &val }
            ));
        }
    }

    pub fn clear_all_filters(&mut self) {
        if let Some(layout) = self.sheet_layouts.get_mut(self.active_sheet) {
            layout.col_filters.clear();
        }
        self.filter_only_matching = false;
        self.last_find_signature.clear();
        self.status_toast = Some("已清除全部筛选条件".to_string());
    }

    pub fn autofit_column(&mut self, col: usize) {
        let Some(wb) = &self.workbook else { return };
        let Some(sheet) = wb.sheets.get(self.active_sheet) else {
            return;
        };
        let Some(layout) = self.sheet_layouts.get_mut(self.active_sheet) else {
            return;
        };
        if col < layout.col_widths.len() {
            let mut max_w = 56.0f32;
            for (r_idx, row) in sheet.rows.iter().take(2000).enumerate() {
                if let Some(&m_idx) = sheet.merge_map.get(&(r_idx, col)) {
                    let m = &sheet.merges[m_idx];
                    if m.c1 > m.c0 {
                        continue;
                    }
                }
                if let Some(cell) = row.get(col) {
                    if !cell.text.is_empty() {
                        let w: f32 = cell
                            .text
                            .chars()
                            .map(|ch| if ch.is_ascii() { 7.8 } else { 14.0 })
                            .sum::<f32>()
                            + 18.0;
                        max_w = max_w.max(w);
                    }
                }
            }
            layout.col_widths[col] = max_w.clamp(MIN_COL_WIDTH, 480.0);
        }
    }

    pub fn autofit_all_columns(&mut self) {
        let Some(layout) = self.sheet_layouts.get(self.active_sheet) else {
            return;
        };
        let col_len = layout.col_widths.len();
        for c in 0..col_len {
            self.autofit_column(c);
        }
        self.status_toast = Some("已按内容自适应全部列宽".to_string());
    }

    pub fn reset_all_sizes(&mut self) {
        if let Some(layout) = self.sheet_layouts.get_mut(self.active_sheet) {
            layout.col_widths.fill(DEFAULT_COL_WIDTH);
            layout.row_heights.fill(DEFAULT_ROW_HEIGHT);
            self.status_toast = Some("已重置默认列宽与行高".to_string());
        }
    }

    pub fn compute_visible_rows(
        sheet: &SheetData,
        layout: &SheetLayoutState,
        debounced_query: &str,
        filter_only_matching: bool,
    ) -> (Vec<usize>, bool) {
        let query = debounced_query.trim().to_lowercase();
        let text_filtering = filter_only_matching && !query.is_empty();
        let col_filtering = !layout.col_filters.is_empty();

        if !text_filtering && !col_filtering {
            return ((0..sheet.rows.len().max(MIN_DISPLAY_ROWS)).collect(), false);
        }

        let mut rows = Vec::new();
        for (r_idx, row) in sheet.rows.iter().enumerate() {
            if col_filtering {
                if layout.filter_keep_header && r_idx == 0 && sheet.rows.len() > 1 {
                    rows.push(0);
                    continue;
                }
                let mut ok = true;
                for (&col, allowed) in &layout.col_filters {
                    let text = row.get(col).map(|c| c.text.as_str()).unwrap_or("");
                    if !allowed.contains(text) {
                        ok = false;
                        break;
                    }
                }
                if !ok {
                    continue;
                }
            }

            if text_filtering {
                let hit = row.iter().any(|c| c.text.to_lowercase().contains(&query));
                if !hit {
                    continue;
                }
            }

            rows.push(r_idx);
        }
        (rows, true)
    }

    pub fn mark_search_dirty(&mut self) {
        self.search_dirty_at = Some(Instant::now());
    }

    pub fn refresh_find_matches_if_ready(&mut self) {
        // 160ms 防抖，输入大表搜索词时不卡手
        if let Some(ts) = self.search_dirty_at {
            if ts.elapsed() < Duration::from_millis(160) {
                return;
            }
            self.search_dirty_at = None;
            self.debounced_query = self.search_query.clone();
            self.last_find_signature.clear();
        } else if self.debounced_query != self.search_query && self.search_query.is_empty() {
            self.debounced_query.clear();
            self.last_find_signature.clear();
        }

        let query = self.debounced_query.trim().to_lowercase();
        let sig = format!(
            "{}:{}:{}",
            self.active_sheet,
            self.workbook
                .as_ref()
                .map(|w| w.file_name.as_str())
                .unwrap_or(""),
            query
        );
        if sig == self.last_find_signature {
            return;
        }
        self.last_find_signature = sig;
        self.find_matches.clear();
        self.find_cursor = 0;

        if query.is_empty() {
            return;
        }
        let Some(wb) = &self.workbook else { return };
        let Some(sheet) = wb.sheets.get(self.active_sheet) else {
            return;
        };

        for (r, row) in sheet.rows.iter().enumerate() {
            for (c, cell) in row.iter().enumerate() {
                if cell.text.to_lowercase().contains(&query) {
                    self.find_matches.push((r, c));
                    if self.find_matches.len() >= 5000 {
                        return;
                    }
                }
            }
        }
    }

    pub fn jump_find(&mut self, forward: bool) {
        self.debounced_query = self.search_query.clone();
        self.search_dirty_at = None;
        self.refresh_find_matches_if_ready();
        if self.find_matches.is_empty() {
            self.status_toast = Some("未找到匹配内容".to_string());
            return;
        }
        if forward {
            self.find_cursor = (self.find_cursor + 1) % self.find_matches.len();
        } else {
            self.find_cursor = if self.find_cursor == 0 {
                self.find_matches.len() - 1
            } else {
                self.find_cursor - 1
            };
        }
        let target = self.find_matches[self.find_cursor];
        self.select_single_cell(Some(target), true);
    }

    pub fn replace_current_match(&mut self) {
        self.debounced_query = self.search_query.clone();
        self.refresh_find_matches_if_ready();
        let needle = self.debounced_query.trim().to_string();
        if needle.is_empty() || self.find_matches.is_empty() {
            return;
        }
        let (r, c) = self.find_matches[self.find_cursor.min(self.find_matches.len() - 1)];
        let (cur_val, _, _) = self.resolve_cell_value(r, c);
        if let Some(new_val) = replace_case_insensitive(&cur_val, &needle, &self.replace_query) {
            self.apply_cell_input(r, c, new_val, false);
            self.last_find_signature.clear();
            self.refresh_find_matches_if_ready();
            self.status_toast = Some("已替换 1 处匹配".to_string());
        }
    }

    pub fn replace_all_matches(&mut self) {
        let needle = self.search_query.trim().to_string();
        if needle.is_empty() {
            return;
        }
        let sheet_idx = self.active_sheet;
        let Some(before) = self.capture_sheet_snapshot(sheet_idx) else {
            return;
        };

        let mut count = 0usize;
        if let Some(wb) = &mut self.workbook {
            if let Some(sheet) = wb.sheets.get_mut(sheet_idx) {
                for r in 0..sheet.rows.len() {
                    for c in 0..sheet.rows[r].len() {
                        if let Some(new_val) = replace_case_insensitive(
                            &sheet.rows[r][c].text,
                            &needle,
                            &self.replace_query,
                        ) {
                            let st = sheet.rows[r][c].style_idx;
                            let mut cell = CellValue::infer_from_text(new_val);
                            cell.style_idx = st;
                            sheet.rows[r][c] = cell;
                            sheet.formulas.remove(&(r, c));
                            count += 1;
                        }
                    }
                }
                if count > 0 {
                recalculate_workbook_with_graph(wb, &mut self.formula_graph);
                }
            }
        }

        if count > 0 {
            if let Some(after) = self.capture_sheet_snapshot(sheet_idx) {
                self.push_undo(UndoAction::SheetState { before, after });
            }
            self.is_dirty = true;
            self.last_find_signature.clear();
            self.sync_formula_bar_from_focus();
            self.status_toast = Some(format!("全部替换完成：共替换 {count} 处"));
        } else {
            self.status_toast = Some("未找到可替换的内容".to_string());
        }
    }

    fn handle_shortcuts_and_navigation(&mut self, ui: &mut egui::Ui) {
        let zoom_delta = ui.input(|i| i.zoom_delta());
        if (zoom_delta - 1.0).abs() > 0.001 {
            self.zoom = (self.zoom * zoom_delta).clamp(0.6, 1.8);
        }

        if ui.input(|i| i.modifiers.command && i.key_pressed(egui::Key::F))
            || ui.input(|i| i.modifiers.command && i.key_pressed(egui::Key::H))
        {
            self.show_find_bar = true;
            self.focus_find_input = true;
        }

        if ui.input(|i| i.modifiers.command && i.key_pressed(egui::Key::S)) {
            self.trigger_save_current();
            return;
        }

        // 文本输入框（公式栏、名称框、就地编辑器）拥有键盘焦点时，
        // 不得把 Delete、方向键、F2、撤销等网格快捷键抢走。
        // 就地编辑器的 Enter/Esc 由 grid.rs 统一处理。
        if ui.ctx().egui_wants_keyboard_input() {
            return;
        }

        if ui.input(|i| i.key_pressed(egui::Key::Escape)) {
            if self.editing_cell.is_some() {
                self.editing_cell = None;
                self.editing_text.clear();
                self.sync_formula_bar_from_focus();
            } else if self.filter_modal.is_some() {
                self.filter_modal = None;
            } else if self.show_find_bar {
                self.show_find_bar = false;
            }
        }

        if ui.input(|i| i.modifiers.command && i.key_pressed(egui::Key::Z)) {
            self.perform_undo();
            return;
        }
        if ui.input(|i| i.modifiers.command && i.key_pressed(egui::Key::Y)) {
            self.perform_redo();
            return;
        }
        if ui.input(|i| i.key_pressed(egui::Key::Delete)) {
            self.clear_selection_content();
            return;
        }
        if ui.input(|i| i.key_pressed(egui::Key::F2)) {
            if let Some((r, c)) = self.focus_cell() {
                self.begin_edit_cell(r, c);
            }
            return;
        }

        let Some(wb) = &self.workbook else { return };
        let Some(sheet) = wb.sheets.get(self.active_sheet) else {
            return;
        };
        let Some(layout) = self.sheet_layouts.get(self.active_sheet) else {
            return;
        };

        let max_r = sheet
            .rows
            .len()
            .max(MIN_DISPLAY_ROWS)
            .min(layout.row_heights.len())
            .saturating_sub(1);
        let max_c = sheet
            .col_count
            .max(MIN_DISPLAY_COLS)
            .min(layout.col_widths.len())
            .saturating_sub(1);

        let (mut r, mut c) = self.focus_cell().unwrap_or((0, 0));
        let mut moved = false;
        let shift = ui.input(|i| i.modifiers.shift);

        ui.input(|i| {
            if i.key_pressed(egui::Key::ArrowUp) {
                r = r.saturating_sub(1);
                moved = true;
            } else if i.key_pressed(egui::Key::ArrowDown) || i.key_pressed(egui::Key::Enter) {
                r = (r + 1).min(max_r);
                moved = true;
            } else if i.key_pressed(egui::Key::ArrowLeft) {
                c = c.saturating_sub(1);
                moved = true;
            } else if i.key_pressed(egui::Key::ArrowRight) || i.key_pressed(egui::Key::Tab) {
                c = (c + 1).min(max_c);
                moved = true;
            }
        });

        if moved {
            if shift {
                if self.sel_anchor.is_none() {
                    self.sel_anchor = Some((0, 0));
                }
                self.sel_focus = Some((r, c));
                let anchor = self.sel_anchor.unwrap_or((r, c));
                let range = SelectionRange::new(anchor.0, anchor.1, r, c, SelectionKind::Cells);
                if !self.selection_ranges.is_empty() {
                    self.selection_ranges.pop();
                }
                add_selection_range(&mut self.selection_ranges, range);
                if let Some(index) = self.selection_ranges.iter().position(|item| item.contains(r, c)) {
                    let active = self.selection_ranges.remove(index);
                    self.selection_ranges.push(active);
                }
                self.pending_scroll_to = Some((r, c, false));
                self.update_name_box_for_selection();
            } else {
                self.select_single_cell(Some((r, c)), false);
            }
        }
    }

    // 在工作表网格绘制完成后处理剪贴板快捷键：
    // draw_spreadsheet_grid 会在当前帧响应单击并 request_focus，只有此时读取焦点
    // 才能拿到最新的网格焦点 ID，避免在 UI 绘制前使用上一帧的焦点状态误判。
    fn handle_clipboard_shortcuts(&mut self, ui: &mut egui::Ui) {
        let grid_has_focus = self.grid_focus_id.is_some_and(|id| {
            ui.ctx().memory(|memory| memory.focused() == Some(id))
        });
        let text_input_has_focus = ui.ctx().egui_wants_keyboard_input();

        if self.editing_cell.is_some() || (text_input_has_focus && !grid_has_focus) {
            return;
        }

        // 不同平台/窗口后端对 Ctrl+C 的表示并不完全一致：
        // 有的发送 Key(C)，有的直接发送 Event::Copy。两种都处理，
        // 否则只监听 key_pressed 会漏掉系统剪贴板复制命令。
        let (copy_pressed, paste_pressed, pasted_text) = ui.input(|i| {
            let command = i.modifiers.ctrl || i.modifiers.command;
            let copy_event = i.events.iter().any(|event| matches!(event, egui::Event::Copy));
            let paste_text = i.events.iter().find_map(|event| {
                if let egui::Event::Paste(text) = event {
                    Some(text.clone())
                } else {
                    None
                }
            });
            (
                copy_event || (command && i.key_pressed(egui::Key::C)),
                command && i.key_pressed(egui::Key::V),
                paste_text,
            )
        });

        if let Some(text) = pasted_text {
            self.paste_clipboard_text(&text);
            return;
        }
        if paste_pressed {
            match arboard::Clipboard::new().and_then(|mut clipboard| clipboard.get_text()) {
                Ok(text) => self.paste_clipboard_text(&text),
                Err(error) => self.status_toast = Some(format!("读取系统剪贴板失败：{error}")),
            }
            return;
        }
        if copy_pressed {
            self.copy_selection_to_clipboard(ui.ctx());
        }
    }

    fn execute_grid_command(&mut self, ctx: &egui::Context, cmd: GridCommand) {
        match cmd {
            GridCommand::CopySelection => self.copy_selection_to_clipboard(ctx),
            GridCommand::EditCell(r, c) => {
                self.commit_edit_cell(false);
                self.begin_edit_cell(r, c);
            }
            GridCommand::SortCol(c, asc) => self.sort_by_column(c, asc),
            GridCommand::FilterSameValue(r, c) => self.filter_by_cell_value(r, c),
            GridCommand::ClearFilters => self.clear_all_filters(),
            GridCommand::FreezeAt(r, c) => {
                if let Some(l) = self.sheet_layouts.get_mut(self.active_sheet) {
                    l.freeze_rows = r;
                    l.freeze_cols = c;
                    self.status_toast = Some(if r == 0 && c == 0 {
                        "已取消冻结窗格".to_string()
                    } else {
                        format!("已冻结前 {r} 行、前 {c} 列")
                    });
                }
            }
            GridCommand::AutofitCol(c) => self.autofit_column(c),
            GridCommand::ClearSelectionContent => self.clear_selection_content(),
            GridCommand::InsertRow(r) => self.insert_row(r),
            GridCommand::DeleteRow(r) => self.delete_row(r),
            GridCommand::InsertCol(c) => self.insert_col(c),
            GridCommand::DeleteCol(c) => self.delete_col(c),
            GridCommand::OpenColFilter(c) => self.open_column_filter_modal(c),
            GridCommand::HideCol(c) => {
                if let Some(l) = self.sheet_layouts.get_mut(self.active_sheet) {
                    l.hidden_cols.insert(c);
                }
            }
            GridCommand::UnhideAllCols => {
                if let Some(l) = self.sheet_layouts.get_mut(self.active_sheet) {
                    l.hidden_cols.clear();
                }
            }
            GridCommand::ResetRowHeight(r) => {
                if let Some(l) = self.sheet_layouts.get_mut(self.active_sheet) {
                    if let Some(slot) = l.row_heights.get_mut(r) {
                        *slot = DEFAULT_ROW_HEIGHT;
                    }
                }
            }
        }
    }
}

fn replace_case_insensitive(text: &str, needle: &str, replacement: &str) -> Option<String> {
    let lower_text = text.to_lowercase();
    let lower_needle = needle.to_lowercase();
    if lower_needle.is_empty() || !lower_text.contains(&lower_needle) {
        return None;
    }
    // 只有字节位置一致时可直接切片替换；兼容常规 ASCII/中文等长大小写替换
    if let Some(pos) = lower_text.find(&lower_needle) {
        if pos + needle.len() <= text.len()
            && text.is_char_boundary(pos)
            && text.is_char_boundary(pos + needle.len())
        {
            let mut out = String::with_capacity(text.len() + replacement.len());
            out.push_str(&text[..pos]);
            out.push_str(replacement);
            out.push_str(&text[pos + needle.len()..]);
            return Some(out);
        }
    }
    Some(text.replace(needle, replacement))
}

fn initial_window_size(monitor_size: Option<egui::Vec2>) -> egui::Vec2 {
    let Some(monitor) = monitor_size.filter(|size| size.x > 0.0 && size.y > 0.0) else {
        return egui::vec2(1000.0, 650.0);
    };
    egui::vec2(
        (monitor.x * 0.92).clamp(480.0, 1280.0),
        (monitor.y * 0.88).clamp(360.0, 820.0),
    )
}

impl eframe::App for ViewerApp {
    fn ui(&mut self, ui: &mut egui::Ui, _frame: &mut eframe::Frame) {
        if !self.initial_window_placement_done {
            let ctx = ui.ctx();
            let monitor_size = ctx.input(|input| input.viewport().monitor_size);
            let window_size = initial_window_size(monitor_size);
            ctx.send_viewport_cmd(egui::ViewportCommand::InnerSize(window_size));
            if let Some(monitor) = monitor_size {
                let position = egui::pos2(
                    ((monitor.x - window_size.x) * 0.5).max(0.0),
                    ((monitor.y - window_size.y) * 0.5).max(0.0),
                );
                ctx.send_viewport_cmd(egui::ViewportCommand::OuterPosition(position));
            }
            self.initial_window_placement_done = true;
        }

        self.poll_async_loader(ui.ctx());

        if self.search_dirty_at.is_some() {
            ui.ctx().request_repaint_after(Duration::from_millis(60));
        }

        let dropped = ui.input(|i| i.raw.dropped_files.clone());
        if let Some(file) = dropped.first() {
            self.start_async_open(file.path().to_path_buf());
        }

        self.handle_shortcuts_and_navigation(ui);
        self.draw_top_bars(ui);
        self.draw_bottom_bars(ui);
        self.draw_filter_modal(ui.ctx());
        self.draw_save_confirm_modal(ui.ctx());
        self.draw_open_confirm_modal(ui.ctx());

        egui::CentralPanel::default()
            .frame(
                egui::Frame::default()
                    .fill(egui::Color32::WHITE)
                    .inner_margin(egui::Margin::ZERO)
                    .stroke(egui::Stroke::NONE),
            )
            .show(ui, |ui| {
                if let Some(err) = &self.error_msg {
                    let mut dismiss = false;
                    egui::Frame::default()
                        .fill(egui::Color32::from_rgb(255, 240, 240))
                        .inner_margin(egui::Margin::symmetric(12, 6))
                        .show(ui, |ui| {
                            ui.horizontal(|ui| {
                                ui.colored_label(
                                    egui::Color32::from_rgb(196, 43, 28),
                                    format!("⚠ {err}"),
                                );
                                ui.with_layout(
                                    egui::Layout::right_to_left(egui::Align::Center),
                                    |ui| {
                                        if ui.small_button("✕").clicked() {
                                            dismiss = true;
                                        }
                                    },
                                );
                            });
                        });
                    if dismiss {
                        self.error_msg = None;
                    }
                }

                if let Some(wb) = &self.workbook {
                    let warnings = wb.risk_info.loss_warnings(wb.source_format);
                    if !warnings.is_empty() || !wb.risk_info.notes.is_empty() {
                        let summary = if !warnings.is_empty() {
                            format!("兼容性提示：{}", warnings.join("；"))
                        } else {
                            wb.risk_info.notes.join(" | ")
                        };
                        egui::Frame::default()
                            .fill(egui::Color32::from_rgb(255, 250, 232))
                            .inner_margin(egui::Margin::symmetric(12, 4))
                            .show(ui, |ui| {
                                ui.label(
                                    egui::RichText::new(summary)
                                        .color(egui::Color32::from_rgb(128, 92, 18))
                                        .size(11.5),
                                );
                            });
                    }
                }

                if self.workbook.is_none() {
                    self.draw_empty_welcome(ui);
                } else {
                    self.refresh_find_matches_if_ready();
                    let active_find_cell = if !self.debounced_query.trim().is_empty()
                        && !self.find_matches.is_empty()
                    {
                        self.find_matches.get(self.find_cursor).copied()
                    } else {
                        None
                    };

                    let prev_sel = (self.sel_anchor, self.sel_focus, self.selection_ranges.clone());
                    let mut grid_cmd: Option<GridCommand> = None;
                    let mut edit_action: Option<GridEditAction> = None;

                    if let (Some(wb), Some(layout)) = (
                        self.workbook.as_ref(),
                        self.sheet_layouts.get_mut(self.active_sheet),
                    ) {
                        if let Some(sheet) = wb.sheets.get(self.active_sheet) {
                            let (visible_rows, filtering) = Self::compute_visible_rows(
                                sheet,
                                layout,
                                &self.debounced_query,
                                self.filter_only_matching,
                            );

                            let (c, e, grid_focus_id) = draw_spreadsheet_grid(
                                ui,
                                sheet,
                                layout,
                                self.active_sheet,
                                self.zoom,
                                self.has_bold_font,
                                self.show_gridlines,
                                self.show_formulas,
                                &self.debounced_query,
                                self.filter_only_matching,
                                active_find_cell,
                                &mut self.sel_anchor,
                                &mut self.sel_focus,
                                &mut self.selection_ranges,
                                &mut self.dragging_selection,
                                &mut self.dragging_row_selection,
                                 &mut self.dragging_col_selection,
                                &mut self.pending_scroll_to,
                                &mut self.resizing_col,
                                &mut self.resizing_row,
                                &mut self.ctx_cell,
                                &mut self.ctx_col,
                                &mut self.ctx_row,
                                self.editing_cell,
                                &mut self.editing_text,
                                &mut self.editing_just_started,
                                &visible_rows,
                                filtering,
                            );
                            self.grid_focus_id = Some(grid_focus_id);
                            grid_cmd = c;
                            edit_action = e;
                        }
                    }

                    if (self.sel_anchor, self.sel_focus, self.selection_ranges.clone()) != prev_sel {
                        self.update_name_box_for_selection();
                    }
                    if let Some(action) = edit_action {
                        match action {
                            GridEditAction::Commit { move_down } => {
                                self.commit_edit_cell(move_down);
                            }
                            GridEditAction::Cancel => {
                                self.editing_cell = None;
                                self.editing_text.clear();
                                self.sync_formula_bar_from_focus();
                            }
                        }
                    }
                    if let Some(cmd) = grid_cmd {
                        self.execute_grid_command(ui.ctx(), cmd);
                    }
                }
            });

        // 网格完成本帧绘制并更新焦点后，再分发 Ctrl+C / Ctrl+V。
        self.handle_clipboard_shortcuts(ui);

        // 后台大文件解析遮罩提示
        if let Some(name) = &self.loading_file_name {
            egui::Area::new(ui.scope_id().with("wps_loading_overlay"))
                .order(egui::Order::Foreground)
                .anchor(egui::Align2::CENTER_CENTER, egui::Vec2::ZERO)
                .show(ui.ctx(), |ui| {
                    egui::Frame::default()
                        .fill(egui::Color32::WHITE)
                        .stroke(egui::Stroke::new(1.5, WPS_GREEN))
                        .corner_radius(egui::CornerRadius::same(8))
                        .inner_margin(egui::Margin::symmetric(28, 20))
                        .show(ui, |ui| {
                            ui.horizontal(|ui| {
                                ui.spinner();
                                ui.add_space(10.0);
                                ui.vertical(|ui| {
                                    ui.strong(format!("正在后台解析工作簿：{name}"));
                                    ui.label(
                                        egui::RichText::new("大文件加载期间界面保持响应，请稍候…")
                                            .color(WPS_TEXT_MUTED)
                                            .size(12.0),
                                    );
                                });
                            });
                        });
                });
        }
    }
}


#[cfg(test)]
mod selection_format_tests {
    use super::*;
    use crate::model::{BorderStyle, CellStyle, HAlign, VAlign, WorkbookRiskInfo};

    #[test]
    fn et_save_as_rejects_original_path_and_non_xlsx_extension() {
        let source = std::env::temp_dir().join("wps_sheet_viewer_safety_source.et");
        let same_path = validate_xlsx_save_path(Some(&source), SourceFormat::EtOle2, &source)
            .expect_err("must reject overwriting the original ET file");
        assert!(same_path.contains("禁止"));

        let spoofed_xlsx_source = std::env::temp_dir().join("wps_sheet_viewer_safety_source.xlsx");
        let same_xlsx_path = validate_xlsx_save_path(
            Some(&spoofed_xlsx_source),
            SourceFormat::EtOle2,
            &spoofed_xlsx_source,
        )
        .expect_err("must reject writing an ET-origin workbook to its original path even if the extension is spoofed");
        assert!(same_xlsx_path.contains("禁止"));

        let wrong_extension = std::env::temp_dir().join("wps_sheet_viewer_safety_target.et");
        let extension_error = validate_xlsx_save_path(
            Some(&source),
            SourceFormat::EtOle2,
            &wrong_extension,
        )
        .expect_err("must reject non-XLSX output");
        assert!(extension_error.contains(".xlsx"));

        let valid_target = std::env::temp_dir().join("wps_sheet_viewer_safety_target.xlsx");
        assert!(validate_xlsx_save_path(Some(&source), SourceFormat::EtOle2, &valid_target).is_ok());
    }

    #[test]
    fn applying_colors_formats_every_selected_cell_and_undo_restores_styles() {
        let mut sheet = SheetData::default();
        sheet.name = "格式测试".to_string();
        sheet.col_count = 3;
        sheet.rows = vec![
            vec![CellValue::infer_from_text("A1".into()), CellValue::default(), CellValue::default()],
            vec![CellValue::default(), CellValue::default(), CellValue::default()],
        ];
        sheet.styles = vec![CellStyle::default()];
        let mut app = ViewerApp::new(false);
        app.workbook = Some(WorkbookData {
            file_name: "format-test.xlsx".to_string(),
            source_format: SourceFormat::Xlsx,
            risk_info: WorkbookRiskInfo::default(),
            sheets: vec![sheet],
        });
        app.sheet_layouts = vec![SheetLayoutState::from_sheet(
            &app.workbook.as_ref().unwrap().sheets[0],
        )];
        app.sel_anchor = Some((0, 0));
        app.sel_focus = Some((1, 1));

        app.apply_selection_colors(Some([10, 20, 30]), Some([240, 230, 220]));

        let wb = app.workbook.as_ref().unwrap();
        let sheet = &wb.sheets[0];
        for r in 0..=1 {
            for c in 0..=1 {
                let style = sheet.style_of(sheet.rows[r][c].style_idx);
                assert_eq!(style.font_color, Some([10, 20, 30]));
                assert_eq!(style.bg_color, Some([240, 230, 220]));
            }
        }
        assert_eq!(sheet.rows[0][2].style_idx, 0);
        assert_eq!(sheet.rows[1][2].style_idx, 0);

        app.perform_undo();
        let sheet = &app.workbook.as_ref().unwrap().sheets[0];
        for row in &sheet.rows {
            for cell in row {
                assert_eq!(cell.style_idx, 0);
            }
        }
        assert_eq!(sheet.styles.len(), 1);
    }
    #[test]
    fn basic_format_and_border_operations_apply_to_the_whole_selection() {
        let mut sheet = SheetData::default();
        sheet.name = "格式测试".to_string();
        sheet.col_count = 2;
        sheet.rows = vec![vec![CellValue::default(); 2], vec![CellValue::default(); 2]];
        sheet.styles = vec![CellStyle::default()];
        let mut app = ViewerApp::new(false);
        app.workbook = Some(WorkbookData {
            file_name: "format-test.xlsx".to_string(),
            source_format: SourceFormat::Xlsx,
            risk_info: WorkbookRiskInfo::default(),
            sheets: vec![sheet],
        });
        app.sheet_layouts = vec![SheetLayoutState::from_sheet(
            &app.workbook.as_ref().unwrap().sheets[0],
        )];
        app.sel_anchor = Some((0, 0));
        app.sel_focus = Some((1, 1));

        app.apply_selection_format(
            Some(true),
            Some(true),
            Some(true),
            Some(HAlign::Center),
            Some(VAlign::Top),
        );
        app.apply_selection_border_mode(1);

        let sheet = &app.workbook.as_ref().unwrap().sheets[0];
        for row in &sheet.rows {
            for cell in row {
                let style = sheet.style_of(cell.style_idx);
                assert!(style.bold && style.italic && style.wrap_text);
                assert_eq!(style.h_align, HAlign::Center);
                assert_eq!(style.v_align, VAlign::Top);
                assert_eq!(style.border_top.style, BorderStyle::Thin);
                assert_eq!(style.border_bottom.style, BorderStyle::Thin);
                assert_eq!(style.border_left.style, BorderStyle::Thin);
                assert_eq!(style.border_right.style, BorderStyle::Thin);
            }
        }

        app.perform_undo();
        let sheet = &app.workbook.as_ref().unwrap().sheets[0];
        for row in &sheet.rows {
            for cell in row {
                assert_eq!(sheet.style_of(cell.style_idx).border_top.style, BorderStyle::None);
                assert!(sheet.style_of(cell.style_idx).bold);
            }
        }
        app.perform_undo();
        let sheet = &app.workbook.as_ref().unwrap().sheets[0];
        for row in &sheet.rows {
            for cell in row {
                assert!(!sheet.style_of(cell.style_idx).bold);
            }
        }
    }

}


#[cfg(test)]
mod row_insert_app_regression_tests {
    use super::ViewerApp;
    use crate::model::{CellValue, SheetData, SheetLayoutState, SourceFormat, WorkbookData, WorkbookRiskInfo};

    #[test]
    fn inserting_after_full_row_selection_collapses_focus_to_new_row() {
        let mut sheet = SheetData::default();
        sheet.rows = vec![
            vec![CellValue::infer_from_text("one".to_string())],
            vec![CellValue::infer_from_text("two".to_string())],
        ];
        sheet.col_count = 8;
        let mut app = ViewerApp::new(false);
        app.workbook = Some(WorkbookData {
            file_name: "insert-selected-row.xlsx".to_string(),
            source_format: SourceFormat::Xlsx,
            risk_info: WorkbookRiskInfo::default(),
            sheets: vec![sheet],
        });
        app.sheet_layouts = vec![SheetLayoutState::from_sheet(
            &app.workbook.as_ref().unwrap().sheets[0],
        )];
        app.sel_anchor = Some((1, 0));
        app.sel_focus = Some((1, 7));

        app.insert_row(1);

        let sheet = &app.workbook.as_ref().unwrap().sheets[0];
        assert_eq!(sheet.rows.len(), 3);
        assert!(sheet.rows[1].is_empty());
        assert_eq!(app.selection_bounds(), Some((1, 0, 1, 0)));
        assert_eq!(app.focus_cell(), Some((1, 0)));
    }

    #[test]
    fn inserting_from_blank_row_header_clamps_to_used_row_end() {
        let mut sheet = SheetData::default();
        sheet.rows = vec![
            vec![CellValue::infer_from_text("one".to_string())],
            vec![CellValue::infer_from_text("two".to_string())],
        ];
        sheet.col_count = 1;
        let mut app = ViewerApp::new(false);
        app.workbook = Some(WorkbookData {
            file_name: "insert-row-test.xlsx".to_string(),
            source_format: SourceFormat::Xlsx,
            risk_info: WorkbookRiskInfo::default(),
            sheets: vec![sheet],
        });
        app.sheet_layouts = vec![SheetLayoutState::from_sheet(
            &app.workbook.as_ref().unwrap().sheets[0],
        )];

        app.insert_row(500);

        let sheet = &app.workbook.as_ref().unwrap().sheets[0];
        assert_eq!(sheet.rows.len(), 3);
        assert!(sheet.rows[2].is_empty());
        assert_eq!(
            app.status_toast.as_deref(),
            Some("已在第 3 行上方插入 1 行")
        );
    }
}


#[cfg(test)]
mod large_selection_stats_regression_tests {
    use super::ViewerApp;
    use crate::model::{SheetData, SheetLayoutState, SourceFormat, WorkbookData, WorkbookRiskInfo};

    #[test]
    fn large_sparse_full_sheet_selection_skips_expensive_stats_scan() {
        let mut sheet = SheetData::default();
        // 选区本身模拟整个工作表；数据只需保留一行即可验证统计保护先于逐行扫描执行。
        sheet.rows = vec![Vec::new()];
        sheet.col_count = 16_384;
        let mut app = ViewerApp::new(false);
        app.workbook = Some(WorkbookData {
            file_name: "large-selection.xlsx".to_string(),
            source_format: SourceFormat::Xlsx,
            risk_info: WorkbookRiskInfo::default(),
            sheets: vec![sheet],
        });
        app.sheet_layouts = vec![SheetLayoutState::from_sheet(
            &app.workbook.as_ref().unwrap().sheets[0],
        )];
        app.sel_anchor = Some((0, 0));
        app.sel_focus = Some((150_000, 16_383));

        assert!(app.compute_selection_stats().is_none());
    }
}


#[cfg(test)]
mod selection_number_format_regression_tests {
    use super::ViewerApp;
    use crate::model::{CellValue, NumFormatMode, SheetData, SheetLayoutState, SourceFormat, WorkbookData, WorkbookRiskInfo};

    #[test]
    fn number_format_changes_only_cells_inside_selection() {
        let mut sheet = SheetData::default();
        sheet.rows = vec![
            (0..4).map(|c| CellValue::infer_from_text(format!("{}", c + 1))).collect(),
            (0..4).map(|c| CellValue::infer_from_text(format!("{}", c + 5))).collect(),
            (0..4).map(|c| CellValue::infer_from_text(format!("{}", c + 9))).collect(),
        ];
        sheet.col_count = 4;
        let mut app = ViewerApp::new(false);
        app.workbook = Some(WorkbookData {
            file_name: "selection-number-format.xlsx".to_string(),
            source_format: SourceFormat::Xlsx,
            risk_info: WorkbookRiskInfo::default(),
            sheets: vec![sheet],
        });
        app.sheet_layouts = vec![SheetLayoutState::from_sheet(
            &app.workbook.as_ref().unwrap().sheets[0],
        )];
        app.sel_anchor = Some((0, 1));
        app.sel_focus = Some((1, 2));

        app.apply_selection_number_format(NumFormatMode::TwoDecimals);

        let sheet = &app.workbook.as_ref().unwrap().sheets[0];
        for r in 0..3 {
            for c in 0..4 {
                let expected = (r <= 1 && (1..=2).contains(&c)).then_some("#,##0.00");
                assert_eq!(sheet.style_of(sheet.rows[r][c].style_idx).num_fmt.as_deref(), expected);
            }
        }
        app.perform_undo();
        let sheet = &app.workbook.as_ref().unwrap().sheets[0];
        assert!(sheet.rows.iter().flatten().all(|cell| sheet.style_of(cell.style_idx).num_fmt.is_none()));
    }
}


#[cfg(test)]
mod multi_selection_app_regression_tests {
    use super::ViewerApp;
    use crate::model::{
        CellValue, SelectionKind, SelectionRange, SheetData, SheetLayoutState,
        SourceFormat, WorkbookData, WorkbookRiskInfo,
    };

    fn app_with_values() -> ViewerApp {
        let mut sheet = SheetData::default();
        sheet.name = "多区域选区测试".to_string();
        sheet.col_count = 4;
        sheet.rows = vec![
            vec![
                CellValue::infer_from_text("1".into()),
                CellValue::infer_from_text("2".into()),
                CellValue::infer_from_text("3".into()),
                CellValue::infer_from_text("4".into()),
            ],
            vec![
                CellValue::infer_from_text("5".into()),
                CellValue::infer_from_text("6".into()),
                CellValue::infer_from_text("7".into()),
                CellValue::infer_from_text("8".into()),
            ],
        ];
        let mut app = ViewerApp::new(false);
        app.workbook = Some(WorkbookData {
            file_name: "multi-selection-test.xlsx".to_string(),
            source_format: SourceFormat::Xlsx,
            risk_info: WorkbookRiskInfo::default(),
            sheets: vec![sheet],
        });
        app.sheet_layouts = vec![SheetLayoutState::from_sheet(
            &app.workbook.as_ref().unwrap().sheets[0],
        )];
        app.selection_ranges = vec![
            SelectionRange::new(0, 0, 0, 0, SelectionKind::Cells),
            SelectionRange::new(1, 2, 1, 3, SelectionKind::Cells),
        ];
        app.sel_anchor = Some((1, 2));
        app.sel_focus = Some((1, 3));
        app
    }

    #[test]
    fn format_applies_to_all_disjoint_ranges_and_undo_restores_them() {
        let mut app = app_with_values();
        app.apply_selection_colors(Some([10, 20, 30]), None);

        let sheet = &app.workbook.as_ref().unwrap().sheets[0];
        for (r, c) in [(0, 0), (1, 2), (1, 3)] {
            assert_eq!(sheet.style_of(sheet.rows[r][c].style_idx).font_color, Some([10, 20, 30]));
        }
        for (r, c) in [(0, 1), (0, 2), (1, 0), (1, 1)] {
            assert_eq!(sheet.rows[r][c].style_idx, 0);
        }

        app.perform_undo();
        let sheet = &app.workbook.as_ref().unwrap().sheets[0];
        assert!(sheet.rows.iter().flatten().all(|cell| cell.style_idx == 0));
    }

    #[test]
    fn inserting_noncontiguous_selected_rows_inserts_at_each_original_position() {
        let mut app = app_with_values();
        {
            let sheet = &mut app.workbook.as_mut().unwrap().sheets[0];
            sheet.rows.push((9..=12).map(|value| CellValue::infer_from_text(value.to_string())).collect());
            sheet.rows.push((13..=16).map(|value| CellValue::infer_from_text(value.to_string())).collect());
        }
        app.selection_ranges = vec![
            SelectionRange::new(0, 0, 0, 3, SelectionKind::Rows),
            SelectionRange::new(2, 0, 2, 3, SelectionKind::Rows),
        ];
        app.sel_anchor = Some((0, 0));
        app.sel_focus = Some((2, 3));

        app.insert_row(0);

        let sheet = &app.workbook.as_ref().unwrap().sheets[0];
        assert_eq!(sheet.rows.len(), 6);
        assert!(sheet.rows[0].is_empty());
        assert_eq!(sheet.rows[1][0].text, "1");
        assert_eq!(sheet.rows[2][0].text, "5");
        assert!(sheet.rows[3].is_empty());
        assert_eq!(sheet.rows[4][0].text, "9");
        assert_eq!(sheet.rows[5][0].text, "13");
    }

    #[test]
    fn inserting_multiple_selected_columns_preserves_existing_column_order() {
        let mut app = app_with_values();
        app.selection_ranges = vec![
            SelectionRange::new(0, 1, 1, 1, SelectionKind::Columns),
            SelectionRange::new(0, 3, 1, 3, SelectionKind::Columns),
        ];
        app.sel_anchor = Some((0, 1));
        app.sel_focus = Some((1, 3));

        app.insert_col(1);

        let sheet = &app.workbook.as_ref().unwrap().sheets[0];
        assert_eq!(sheet.col_count, 6);
        assert_eq!(
            sheet.rows[0].iter().map(|cell| cell.text.as_str()).collect::<Vec<_>>(),
            vec!["1", "", "2", "3", "", "4"]
        );
        assert_eq!(
            sheet.rows[1].iter().map(|cell| cell.text.as_str()).collect::<Vec<_>>(),
            vec!["5", "", "6", "7", "", "8"]
        );
    }

    #[test]
    fn deleting_noncontiguous_selected_rows_removes_only_selected_rows() {
        let mut app = app_with_values();
        {
            let sheet = &mut app.workbook.as_mut().unwrap().sheets[0];
            sheet.rows.push((9..=12).map(|value| CellValue::infer_from_text(value.to_string())).collect());
            sheet.rows.push((13..=16).map(|value| CellValue::infer_from_text(value.to_string())).collect());
        }
        app.selection_ranges = vec![
            SelectionRange::new(0, 0, 0, 3, SelectionKind::Rows),
            SelectionRange::new(2, 0, 2, 3, SelectionKind::Rows),
        ];
        app.sel_anchor = Some((0, 0));
        app.sel_focus = Some((2, 3));

        app.delete_row(0);

        let sheet = &app.workbook.as_ref().unwrap().sheets[0];
        assert_eq!(sheet.rows.len(), 2);
        assert_eq!(sheet.rows[0][0].text, "5");
        assert_eq!(sheet.rows[1][0].text, "13");
    }

    #[test]
    fn deleting_multiple_selected_columns_keeps_unselected_columns_in_order() {
        let mut app = app_with_values();
        app.selection_ranges = vec![
            SelectionRange::new(0, 1, 1, 1, SelectionKind::Columns),
            SelectionRange::new(0, 3, 1, 3, SelectionKind::Columns),
        ];
        app.sel_anchor = Some((0, 1));
        app.sel_focus = Some((1, 3));

        app.delete_col(1);

        let sheet = &app.workbook.as_ref().unwrap().sheets[0];
        assert_eq!(sheet.col_count, 2);
        assert_eq!(sheet.rows[0].iter().map(|cell| cell.text.as_str()).collect::<Vec<_>>(), vec!["1", "3"]);
        assert_eq!(sheet.rows[1].iter().map(|cell| cell.text.as_str()).collect::<Vec<_>>(), vec!["5", "7"]);
    }

    #[test]
    fn clear_and_statistics_cover_all_disjoint_ranges_without_touching_gaps() {
        let mut app = app_with_values();
        let stats = app.compute_selection_stats().expect("two selected values");
        assert_eq!(stats.count, 3);
        assert_eq!(stats.numeric_count, 3);
        assert_eq!(stats.sum, 16.0);
        assert!((stats.avg - (16.0 / 3.0)).abs() < 1e-9);

        app.clear_selection_content();
        let sheet = &app.workbook.as_ref().unwrap().sheets[0];
        assert!(sheet.rows[0][0].text.is_empty());
        assert!(sheet.rows[1][2].text.is_empty());
        assert!(sheet.rows[1][3].text.is_empty());
        assert_eq!(sheet.rows[0][1].text, "2");
        assert_eq!(sheet.rows[0][2].text, "3");
        assert_eq!(sheet.rows[1][0].text, "5");
    }

    #[test]
    fn inserting_and_deleting_columns_shifts_runtime_hidden_column_state() {
        let mut app = app_with_values();
        app.sheet_layouts[0].hidden_cols.insert(2);
        app.workbook.as_mut().unwrap().sheets[0].hidden_cols_hint.insert(2);
        app.selection_ranges = vec![SelectionRange::new(0, 1, 1, 1, SelectionKind::Columns)];
        app.sel_anchor = Some((0, 1));
        app.sel_focus = Some((1, 1));

        app.insert_col(1);
        assert!(app.sheet_layouts[0].hidden_cols.contains(&3));
        assert!(app.workbook.as_ref().unwrap().sheets[0].hidden_cols_hint.contains(&3));

        app.selection_ranges = vec![SelectionRange::new(0, 1, 1, 1, SelectionKind::Columns)];
        app.sel_anchor = Some((0, 1));
        app.sel_focus = Some((1, 1));
        app.delete_col(1);
        assert!(app.sheet_layouts[0].hidden_cols.contains(&2));
        assert!(app.workbook.as_ref().unwrap().sheets[0].hidden_cols_hint.contains(&2));
    }

}
#[cfg(test)]
mod window_and_decimal_toolbar_regression_tests {
    use super::{initial_window_size, ViewerApp};
    use eframe::egui;
    use crate::model::{CellValue, SheetData, SheetLayoutState, SourceFormat, WorkbookData, WorkbookRiskInfo};

    #[test]
    fn initial_window_is_scaled_to_monitor_work_area() {
        let size = initial_window_size(Some(egui::vec2(1092.0, 614.0)));
        assert!(size.x <= 1092.0 && size.y <= 614.0);
        assert!(size.x >= 480.0 && size.y >= 360.0);
        assert_eq!(initial_window_size(None), egui::vec2(1000.0, 650.0));
    }

    #[test]
    fn percent_button_toggles_format_on_and_off() {
        let mut sheet = SheetData::default();
        sheet.rows = vec![vec![CellValue::infer_from_text("0.125".into())]];
        sheet.col_count = 1;
        let mut app = ViewerApp::new(false);
        app.workbook = Some(WorkbookData {
            file_name: "percent-toggle.xlsx".into(),
            source_format: SourceFormat::Xlsx,
            risk_info: WorkbookRiskInfo::default(),
            sheets: vec![sheet],
        });
        app.sheet_layouts = vec![SheetLayoutState::from_sheet(&app.workbook.as_ref().unwrap().sheets[0])];
        app.sel_anchor = Some((0, 0));
        app.sel_focus = Some((0, 0));

        app.toggle_selection_percent_format();
        let sheet = &app.workbook.as_ref().unwrap().sheets[0];
        assert_eq!(sheet.style_of(sheet.rows[0][0].style_idx).num_fmt.as_deref(), Some("0.00%"));

        app.toggle_selection_percent_format();
        let sheet = &app.workbook.as_ref().unwrap().sheets[0];
        assert_eq!(sheet.style_of(sheet.rows[0][0].style_idx).num_fmt, None);

        // 回归用户实际操作顺序：百分比开启 -> 关闭 -> 减少小数位。
        // 取消百分比回到常规格式后，减少小数位必须落到整数格式，而不是空操作。
        app.adjust_selection_decimal_places(false);
        let sheet = &app.workbook.as_ref().unwrap().sheets[0];
        assert_eq!(sheet.style_of(sheet.rows[0][0].style_idx).num_fmt.as_deref(), Some("0"));
    }

    #[test]
    fn decimal_adjustment_updates_selected_cells_and_supports_undo() {
        let mut sheet = SheetData::default();
        sheet.rows = vec![vec![CellValue::infer_from_text("12.345".into())]];
        sheet.col_count = 1;
        let mut app = ViewerApp::new(false);
        app.workbook = Some(WorkbookData {
            file_name: "decimal-adjustment.xlsx".into(),
            source_format: SourceFormat::Xlsx,
            risk_info: WorkbookRiskInfo::default(),
            sheets: vec![sheet],
        });
        app.sheet_layouts = vec![SheetLayoutState::from_sheet(&app.workbook.as_ref().unwrap().sheets[0])];
        app.sel_anchor = Some((0, 0));
        app.sel_focus = Some((0, 0));

        app.adjust_selection_decimal_places(true);
        let sheet = &app.workbook.as_ref().unwrap().sheets[0];
        assert_eq!(sheet.style_of(sheet.rows[0][0].style_idx).num_fmt.as_deref(), Some("0.00"));

        app.adjust_selection_decimal_places(true);
        let sheet = &app.workbook.as_ref().unwrap().sheets[0];
        assert_eq!(sheet.style_of(sheet.rows[0][0].style_idx).num_fmt.as_deref(), Some("0.000"));

        app.adjust_selection_decimal_places(false);
        let sheet = &app.workbook.as_ref().unwrap().sheets[0];
        assert_eq!(sheet.style_of(sheet.rows[0][0].style_idx).num_fmt.as_deref(), Some("0.00"));

        app.perform_undo();
        let sheet = &app.workbook.as_ref().unwrap().sheets[0];
        assert_eq!(sheet.style_of(sheet.rows[0][0].style_idx).num_fmt.as_deref(), Some("0.000"));
    }
}

#[cfg(test)]
mod inline_formula_edit_regression_tests {
    use super::ViewerApp;
    use crate::model::{CellValue, SheetData, SheetLayoutState, SourceFormat, WorkbookData, WorkbookRiskInfo};

    #[test]
    fn formula_bar_commits_formula_and_plain_text_to_selected_cell() {
        let mut sheet = SheetData::default();
        sheet.rows = vec![vec![CellValue::default(); 2]];
        sheet.col_count = 2;

        let mut app = ViewerApp::new(false);
        app.workbook = Some(WorkbookData {
            file_name: "formula-bar-edit-regression.xlsx".into(),
            source_format: SourceFormat::Xlsx,
            risk_info: WorkbookRiskInfo::default(),
            sheets: vec![sheet],
        });
        app.sheet_layouts = vec![SheetLayoutState::from_sheet(
            &app.workbook.as_ref().unwrap().sheets[0],
        )];
        app.select_single_cell(Some((0, 0)), false);

        app.formula_bar_text = "=40+2".to_string();
        app.commit_formula_bar(false);
        let sheet = &app.workbook.as_ref().unwrap().sheets[0];
        assert_eq!(sheet.formulas.get(&(0, 0)).map(String::as_str), Some("=40+2"));
        assert_eq!(sheet.rows[0][0].text, "42");

        app.formula_bar_text = "formula bar text".to_string();
        app.commit_formula_bar(false);
        let sheet = &app.workbook.as_ref().unwrap().sheets[0];
        assert!(!sheet.formulas.contains_key(&(0, 0)));
        assert_eq!(sheet.rows[0][0].text, "formula bar text");
        assert!(app.is_dirty);
    }

    #[test]
    fn committing_after_clicking_another_cell_does_not_steal_selection() {
        let mut sheet = SheetData::default();
        sheet.rows = vec![vec![CellValue::default(); 2]];
        sheet.col_count = 2;

        let mut app = ViewerApp::new(false);
        app.workbook = Some(WorkbookData {
            file_name: "inline-edit-selection-regression.xlsx".into(),
            source_format: SourceFormat::Xlsx,
            risk_info: WorkbookRiskInfo::default(),
            sheets: vec![sheet],
        });
        app.sheet_layouts = vec![SheetLayoutState::from_sheet(
            &app.workbook.as_ref().unwrap().sheets[0],
        )];

        app.select_single_cell(Some((0, 0)), false);
        app.begin_edit_cell(0, 0);
        app.editing_text = "edited value".to_string();

        // 模拟用户编辑 A1 后单击 B1：先切换选区，再提交旧单元格编辑。
        app.select_single_cell(Some((0, 1)), false);
        app.commit_edit_cell(false);

        let sheet = &app.workbook.as_ref().unwrap().sheets[0];
        assert_eq!(sheet.rows[0][0].text, "edited value");
        assert_eq!(app.focus_cell(), Some((0, 1)));
        assert_eq!(app.formula_bar_text, "");
        assert!(app.is_dirty);
    }

    #[test]
    fn formula_bar_commits_to_cell_that_was_selected_when_editing_started() {
        let mut sheet = SheetData::default();
        sheet.rows = vec![vec![CellValue::default(); 2]];
        sheet.col_count = 2;

        let mut app = ViewerApp::new(false);
        app.workbook = Some(WorkbookData {
            file_name: "formula-bar-target-regression.xlsx".into(),
            source_format: SourceFormat::Xlsx,
            risk_info: WorkbookRiskInfo::default(),
            sheets: vec![sheet, SheetData::default()],
        });
        app.sheet_layouts = app.workbook.as_ref().unwrap().sheets.iter()
            .map(SheetLayoutState::from_sheet)
            .collect();

        app.select_single_cell(Some((0, 0)), false);
        app.formula_bar_edit_cell = app.focus_cell().map(|(r, c)| (app.active_sheet, r, c));
        app.formula_bar_text = "=20+22".to_string();

        // 模拟公式栏失焦前，网格点击已经把选区切换到了 B1。
        app.select_single_cell(Some((0, 1)), false);
        assert_eq!(app.formula_bar_text, "=20+22");
        // 模拟切换工作表后才触发公式栏失焦提交，仍应写回原工作表。
        app.active_sheet = 1;
        app.commit_formula_bar(false);

        let workbook = app.workbook.as_ref().unwrap();
        let sheet = &workbook.sheets[0];
        assert_eq!(sheet.formulas.get(&(0, 0)).map(String::as_str), Some("=20+22"));
        assert_eq!(sheet.rows[0][0].text, "42");
        assert!(!sheet.formulas.contains_key(&(0, 1)));
        assert!(!workbook.sheets[1].formulas.contains_key(&(0, 0)));
    }

    #[test]
    fn recommitting_unchanged_formula_recalculates_cell_value() {
        let mut sheet = SheetData::default();
        sheet.rows = vec![vec![CellValue::default()]];
        sheet.col_count = 1;

        let mut app = ViewerApp::new(false);
        app.workbook = Some(WorkbookData {
            file_name: "formula-edit-regression.xlsx".into(),
            source_format: SourceFormat::Xlsx,
            risk_info: WorkbookRiskInfo::default(),
            sheets: vec![sheet],
        });
        app.sheet_layouts = vec![SheetLayoutState::from_sheet(
            &app.workbook.as_ref().unwrap().sheets[0],
        )];

        app.apply_cell_input(0, 0, "=1+1".to_string(), false);
        assert_eq!(
            app.workbook.as_ref().unwrap().sheets[0].rows[0][0].text,
            "2"
        );

        app.begin_edit_cell(0, 0);
        assert_eq!(app.editing_text, "=1+1");
        app.commit_edit_cell(false);

        let sheet = &app.workbook.as_ref().unwrap().sheets[0];
        assert_eq!(sheet.formulas.get(&(0, 0)).map(String::as_str), Some("=1+1"));
        assert_eq!(sheet.rows[0][0].text, "2");
    }
}

#[cfg(test)]
mod clipboard_tsv_regression_tests {
    use super::{encode_tsv_field, parse_clipboard_tsv, ViewerApp};
    use crate::model::{
        CellKind, CellValue, SelectionKind, SelectionRange, SheetData, SheetLayoutState,
        SourceFormat, WorkbookData, WorkbookRiskInfo,
    };

    #[test]
    fn tsv_encoding_and_parsing_preserve_tabs_quotes_and_newlines() {
        let source = vec![
            vec!["plain".to_string(), "tab\tinside".to_string()],
            vec!["quote \"inside\"".to_string(), "line1\nline2".to_string()],
        ];
        let encoded = source
            .iter()
            .map(|row| row.iter().map(|value| encode_tsv_field(value)).collect::<Vec<_>>().join("\t"))
            .collect::<Vec<_>>()
            .join("\r\n");
        assert_eq!(parse_clipboard_tsv(&encoded).unwrap(), source);
    }

    #[test]
    fn paste_tsv_updates_cells_recalculates_formulas_and_supports_undo() {
        let mut sheet = SheetData::default();
        sheet.name = "Paste".to_string();
        sheet.rows = vec![
            vec![CellValue::infer_from_text("old-a".to_string()), CellValue::infer_from_text("old-b".to_string())],
            vec![CellValue::infer_from_text("old-c".to_string()), CellValue::infer_from_text("old-d".to_string())],
        ];
        sheet.col_count = 2;
        let mut app = ViewerApp::new(false);
        app.workbook = Some(WorkbookData {
            file_name: "paste-regression.xlsx".to_string(),
            source_format: SourceFormat::Xlsx,
            risk_info: WorkbookRiskInfo::default(),
            sheets: vec![sheet],
        });
        app.sheet_layouts = vec![SheetLayoutState::from_sheet(
            &app.workbook.as_ref().unwrap().sheets[0],
        )];
        app.sel_anchor = Some((0, 0));
        app.sel_focus = Some((0, 0));
        app.selection_ranges = vec![SelectionRange::new(0, 0, 0, 0, SelectionKind::Cells)];

        app.paste_clipboard_text("alpha\t=1+1\r\n#NAME?\t4");

        let sheet = &app.workbook.as_ref().unwrap().sheets[0];
        assert_eq!(sheet.rows[0][0].text, "alpha");
        assert_eq!(sheet.rows[0][1].text, "2");
        assert_eq!(sheet.formulas.get(&(0, 1)).map(String::as_str), Some("=1+1"));
        assert_eq!(sheet.rows[1][0].text, "#NAME?");
        assert_eq!(sheet.rows[1][0].kind, CellKind::Error);
        assert_eq!(sheet.rows[1][1].text, "4");
        assert!(app.is_dirty);

        app.perform_undo();
        let sheet = &app.workbook.as_ref().unwrap().sheets[0];
        assert_eq!(sheet.rows[0][0].text, "old-a");
        assert_eq!(sheet.rows[0][1].text, "old-b");
        assert_eq!(sheet.rows[1][0].text, "old-c");
        assert_eq!(sheet.rows[1][1].text, "old-d");
        assert!(sheet.formulas.is_empty());
    }
}
