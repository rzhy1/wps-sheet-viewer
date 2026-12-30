use crate::model::{
    add_selection_range, format_cell_display, toggle_axis_selection_range, toggle_selection_range, BorderEdge, BorderStyle, CellKind, CellStyle, HAlign, NumFormatMode,
    SelectionKind, SelectionRange, SheetData, SheetLayoutState, VAlign,
};
use crate::theme::{
    col_to_excel_name, DEFAULT_COL_WIDTH, DEFAULT_ROW_HEIGHT, MAX_COL_WIDTH, MAX_ROW_HEIGHT,
    MIN_COL_WIDTH, MIN_DISPLAY_COLS, MIN_DISPLAY_ROWS, MIN_ROW_HEIGHT, WPS_FREEZE_LINE, WPS_GREEN,
    WPS_GREEN_DARK, WPS_GREEN_SOFT, WPS_GRID_LINE, WPS_HEADER_BG, WPS_HEADER_LINE,
    WPS_SEARCH_ACTIVE, WPS_SEARCH_HIT, WPS_TEXT, WPS_TEXT_MUTED,
};
use eframe::egui;

const INLINE_EDITOR_MIN_WIDTH: f32 = 420.0;
const INLINE_EDITOR_MIN_HEIGHT: f32 = 30.0;

/// 扩展就地编辑框，避免长文本/公式被原单元格宽度限制。
/// 编辑框始终限制在工作表视口内；靠近右侧或底部时向内移动。
fn expanded_inline_editor_rect(cell_rect: egui::Rect, viewport: egui::Rect) -> egui::Rect {
    let width = cell_rect.width().max(INLINE_EDITOR_MIN_WIDTH).min(viewport.width());
    let height = cell_rect.height().max(INLINE_EDITOR_MIN_HEIGHT).min(viewport.height());
    let max_left = (viewport.right() - width).max(viewport.left());
    let max_top = (viewport.bottom() - height).max(viewport.top());
    let left = cell_rect.left().clamp(viewport.left(), max_left);
    let top = cell_rect.top().clamp(viewport.top(), max_top);
    egui::Rect::from_min_size(egui::pos2(left, top), egui::vec2(width, height))
}

fn replace_selection(
    ranges: &mut Vec<SelectionRange>,
    anchor: &mut Option<(usize, usize)>,
    focus: &mut Option<(usize, usize)>,
    range: SelectionRange,
) {
    ranges.clear();
    add_selection_range(ranges, range);
    if let Some(index) = ranges.iter().position(|item| item.contains(range.r0, range.c0)) {
        let active = ranges.remove(index);
        ranges.push(active);
    }
    *anchor = Some((range.r0, range.c0));
    *focus = Some((range.r1, range.c1));
}

fn append_selection(
    ranges: &mut Vec<SelectionRange>,
    anchor: &mut Option<(usize, usize)>,
    focus: &mut Option<(usize, usize)>,
    range: SelectionRange,
) {
    add_selection_range(ranges, range);
    if let Some(index) = ranges.iter().position(|item| item.contains(range.r0, range.c0)) {
        let active = ranges.remove(index);
        ranges.push(active);
    }
    *anchor = Some((range.r0, range.c0));
    *focus = Some((range.r1, range.c1));
}

fn update_active_selection_range(
    ranges: &mut Vec<SelectionRange>,
    anchor: &mut Option<(usize, usize)>,
    focus: &mut Option<(usize, usize)>,
    range: SelectionRange,
    anchor_cell: (usize, usize),
    focus_cell: (usize, usize),
) {
    if !ranges.is_empty() {
        ranges.pop();
    }
    add_selection_range(ranges, range);
    if let Some(index) = ranges.iter().position(|item| item.contains(focus_cell.0, focus_cell.1)) {
        let active = ranges.remove(index);
        ranges.push(active);
    }
    *anchor = Some(anchor_cell);
    *focus = Some(focus_cell);
}

fn extend_active_selection(
    ranges: &mut Vec<SelectionRange>,
    anchor: &mut Option<(usize, usize)>,
    focus: &mut Option<(usize, usize)>,
    row: usize,
    col: usize,
    kind: SelectionKind,
) {
    let start = anchor.unwrap_or((row, col));
    let range = SelectionRange::new(start.0, start.1, row, col, kind);
    update_active_selection_range(ranges, anchor, focus, range, start, (row, col));
}

fn toggle_active_selection(
    ranges: &mut Vec<SelectionRange>,
    anchor: &mut Option<(usize, usize)>,
    focus: &mut Option<(usize, usize)>,
    range: SelectionRange,
) {
    if range.kind == SelectionKind::Cells {
        toggle_selection_range(ranges, range);
    } else {
        toggle_axis_selection_range(ranges, range);
    }
    if let Some(index) = ranges.iter().position(|item| item.contains(range.r0, range.c0)) {
        let active = ranges.remove(index);
        ranges.push(active);
    }
    if let Some(active) = ranges.last().copied() {
        *anchor = Some((active.r0, active.c0));
        *focus = Some((active.r1, active.c1));
    } else {
        *anchor = None;
        *focus = None;
    }
}

#[derive(Clone, Copy, Debug, PartialEq, Eq)]
pub enum GridEditAction {
    Commit { move_down: bool },
    Cancel,
}

pub enum GridCommand {
    CopySelection,
    EditCell(usize, usize),
    SortCol(usize, bool),
    FilterSameValue(usize, usize),
    ClearFilters,
    FreezeAt(usize, usize),
    AutofitCol(usize),
    ClearSelectionContent,
    InsertRow(usize),
    DeleteRow(usize),
    InsertCol(usize),
    DeleteCol(usize),
    OpenColFilter(usize),
    HideCol(usize),
    UnhideAllCols,
    ResetRowHeight(usize),
}

pub fn draw_spreadsheet_grid(
    ui: &mut egui::Ui,
    sheet: &SheetData,
    layout: &mut SheetLayoutState,
    active_sheet: usize,
    zoom: f32,
    has_bold_font: bool,
    show_gridlines: bool,
    show_formulas: bool,
    search_query: &str,
    filter_only_matching: bool,
    active_find_cell: Option<(usize, usize)>,
    sel_anchor: &mut Option<(usize, usize)>,
    sel_focus: &mut Option<(usize, usize)>,
    selection_ranges: &mut Vec<SelectionRange>,
    dragging_selection: &mut bool,
    dragging_row_selection: &mut bool,
    dragging_col_selection: &mut bool,
    pending_scroll_to: &mut Option<(usize, usize, bool)>,
    resizing_col: &mut Option<(usize, f32, f32)>,
    resizing_row: &mut Option<(usize, f32, f32)>,
    ctx_cell: &mut Option<(usize, usize)>,
    ctx_col: &mut Option<usize>,
    ctx_row: &mut Option<usize>,
    editing_cell: Option<(usize, usize)>,
    editing_text: &mut String,
    editing_just_started: &mut bool,
    visible_rows: &[usize],
    filtering: bool,
) -> (Option<GridCommand>, Option<GridEditAction>, egui::Id) {
    // 编辑结束动作明确区分：Enter 提交并下移，失焦/切换单元格只提交，Esc 取消。
    let mut cmd: Option<GridCommand> = None;
    let mut edit_action: Option<GridEditAction> = None;

    if selection_ranges.is_empty() {
        if let Some((r0, c0)) = *sel_anchor {
            let (r1, c1) = sel_focus.unwrap_or((r0, c0));
            selection_ranges.push(SelectionRange::new(r0, c0, r1, c1, SelectionKind::Cells));
        }
    }

    let display_rows = if filtering {
        visible_rows.len()
    } else {
        visible_rows.len().max(MIN_DISPLAY_ROWS)
    };
    let display_cols = sheet.col_count.max(MIN_DISPLAY_COLS);
    // 列选择按工作表真实行坐标覆盖全部数据行；过滤只影响可见绘制，不缩小列选区。
    let selection_row_count = sheet.rows.len().max(display_rows).max(1);

    if layout.col_widths.len() < display_cols {
        layout.col_widths.resize(display_cols, DEFAULT_COL_WIDTH);
    }
    if layout.row_heights.len() < display_rows {
        layout.row_heights.resize(display_rows, DEFAULT_ROW_HEIGHT);
    }

    let mut col_x = Vec::with_capacity(display_cols + 1);
    col_x.push(0.0);
    for c in 0..display_cols {
        let prev = *col_x.last().unwrap();
        let w = if layout.hidden_cols.contains(&c) {
            0.0
        } else {
            layout.col_widths[c] * zoom
        };
        col_x.push(prev + w);
    }

    let mut row_y = Vec::with_capacity(display_rows + 1);
    row_y.push(0.0);
    for r in 0..display_rows {
        let prev = *row_y.last().unwrap();
        row_y.push(prev + layout.row_heights[r] * zoom);
    }

    let total_w = *col_x.last().unwrap_or(&0.0);
    let total_h = *row_y.last().unwrap_or(&0.0);

    let full_rect = ui.available_rect_before_wrap();
    let row_hdr_w = if display_rows >= 10_000 { 58.0 } else { 48.0 } * zoom;
    let col_hdr_h = 26.0 * zoom;

    let corner_rect = egui::Rect::from_min_size(full_rect.min, egui::vec2(row_hdr_w, col_hdr_h));
    let col_header_rect = egui::Rect::from_min_max(
        egui::pos2(full_rect.min.x + row_hdr_w, full_rect.min.y),
        egui::pos2(full_rect.max.x, full_rect.min.y + col_hdr_h),
    );
    let row_header_rect = egui::Rect::from_min_max(
        egui::pos2(full_rect.min.x, full_rect.min.y + col_hdr_h),
        egui::pos2(full_rect.min.x + row_hdr_w, full_rect.max.y),
    );
    let grid_rect = egui::Rect::from_min_max(
        egui::pos2(full_rect.min.x + row_hdr_w, full_rect.min.y + col_hdr_h),
        full_rect.max,
    );

    let mut fc = if filtering {
        0
    } else {
        layout.freeze_cols.min(display_cols)
    };
    let mut fr = if filtering {
        0
    } else {
        layout.freeze_rows.min(display_rows)
    };
    while fc > 0 && col_x[fc] > grid_rect.width() * 0.65 {
        fc -= 1;
    }
    while fr > 0 && row_y[fr] > grid_rect.height() * 0.65 {
        fr -= 1;
    }

    let frozen_w = col_x[fc];
    let frozen_h = row_y[fr];

    let body_rect = egui::Rect::from_min_max(
        egui::pos2(grid_rect.left() + frozen_w, grid_rect.top() + frozen_h),
        grid_rect.max,
    );
    let top_left_rect = egui::Rect::from_min_max(
        grid_rect.min,
        egui::pos2(grid_rect.left() + frozen_w, grid_rect.top() + frozen_h),
    );
    let top_right_rect = egui::Rect::from_min_max(
        egui::pos2(grid_rect.left() + frozen_w, grid_rect.top()),
        egui::pos2(grid_rect.right(), grid_rect.top() + frozen_h),
    );
    let bottom_left_rect = egui::Rect::from_min_max(
        egui::pos2(grid_rect.left(), grid_rect.top() + frozen_h),
        egui::pos2(grid_rect.left() + frozen_w, grid_rect.bottom()),
    );

    let scroll_w = (total_w - frozen_w).max(1.0);
    let scroll_h = (total_h - frozen_h).max(1.0);

    let mut unfrozen_ox = body_rect.left();
    let mut unfrozen_oy = body_rect.top();
    let pending_scroll = pending_scroll_to.take();
    let active_selection = selection_ranges.last().copied();
    let query_lower = search_query.trim().to_lowercase();
    let _ = filter_only_matching;

    ui.painter().with_clip_rect(grid_rect).rect_filled(
        grid_rect,
        egui::CornerRadius::ZERO,
        egui::Color32::WHITE,
    );

    let scroll_out = ui.scope_builder(egui::UiBuilder::new().max_rect(body_rect), |ui| {
        egui::ScrollArea::both()
            .id_salt(("wps_grid_scroll", active_sheet))
            .auto_shrink([false, false])
            .scroll_source(
                egui::scroll_area::ScrollSource::SCROLL_BAR
                    | egui::scroll_area::ScrollSource::MOUSE_WHEEL,
            )
            .show_viewport(ui, |ui, _viewport| {
                let (canvas_rect, resp) = ui.allocate_exact_size(
                    egui::vec2(scroll_w, scroll_h),
                    egui::Sense::click_and_drag()
                        .union(egui::Sense::focusable_noninteractive()),
                );
                unfrozen_ox = canvas_rect.min.x - frozen_w;
                unfrozen_oy = canvas_rect.min.y - frozen_h;

                if let Some((jr, jc, center)) = pending_scroll {
                    if jr >= fr && jc >= fc && jr < display_rows && jc < display_cols {
                        let target = egui::Rect::from_min_max(
                            egui::pos2(unfrozen_ox + col_x[jc], unfrozen_oy + row_y[jr]),
                            egui::pos2(unfrozen_ox + col_x[jc + 1], unfrozen_oy + row_y[jr + 1]),
                        );
                        ui.scroll_to_rect(
                            target,
                            if center {
                                Some(egui::Align::Center)
                            } else {
                                None
                            },
                        );
                    }
                }

                if display_rows == 0 || display_cols == 0 {
                    ui.painter().text(
                        body_rect.center(),
                        egui::Align2::CENTER_CENTER,
                        "没有匹配筛选条件的数据行",
                        egui::FontId::proportional(14.0),
                        WPS_TEXT_MUTED,
                    );
                } else {
                    paint_quadrant(
                        ui.painter(),
                        body_rect,
                        unfrozen_ox,
                        unfrozen_oy,
                        fr..display_rows,
                        fc..display_cols,
                        sheet,
                        layout,
                        &col_x,
                        &row_y,
                        visible_rows,
                        filtering,
                        show_gridlines,
                        show_formulas,
                        &query_lower,
                        active_find_cell,
                        selection_ranges,
                        active_selection,
                        zoom,
                        has_bold_font,
                    );
                }
                resp
            })
    });

    let body_resp = scroll_out.inner.inner;

    if fr > 0 && fc < display_cols {
        paint_quadrant(
            ui.painter(),
            top_right_rect,
            unfrozen_ox,
            grid_rect.top(),
            0..fr,
            fc..display_cols,
            sheet,
            layout,
            &col_x,
            &row_y,
            visible_rows,
            filtering,
            show_gridlines,
            show_formulas,
            &query_lower,
            active_find_cell,
            selection_ranges,
            active_selection,
            zoom,
            has_bold_font,
        );
    }
    if fc > 0 && fr < display_rows {
        paint_quadrant(
            ui.painter(),
            bottom_left_rect,
            grid_rect.left(),
            unfrozen_oy,
            fr..display_rows,
            0..fc,
            sheet,
            layout,
            &col_x,
            &row_y,
            visible_rows,
            filtering,
            show_gridlines,
            show_formulas,
            &query_lower,
            active_find_cell,
            selection_ranges,
            active_selection,
            zoom,
            has_bold_font,
        );
    }
    if fr > 0 && fc > 0 {
        paint_quadrant(
            ui.painter(),
            top_left_rect,
            grid_rect.left(),
            grid_rect.top(),
            0..fr,
            0..fc,
            sheet,
            layout,
            &col_x,
            &row_y,
            visible_rows,
            filtering,
            show_gridlines,
            show_formulas,
            &query_lower,
            active_find_cell,
            selection_ranges,
            active_selection,
            zoom,
            has_bold_font,
        );
    }

    let freeze_painter = ui.painter().with_clip_rect(grid_rect);
    if fr > 0 {
        let fy = (grid_rect.top() + frozen_h).round();
        freeze_painter.line_segment(
            [
                egui::pos2(grid_rect.left(), fy),
                egui::pos2(grid_rect.right(), fy),
            ],
            egui::Stroke::new(1.5, WPS_FREEZE_LINE),
        );
    }
    if fc > 0 {
        let fx = (grid_rect.left() + frozen_w).round();
        freeze_painter.line_segment(
            [
                egui::pos2(fx, grid_rect.top()),
                egui::pos2(fx, grid_rect.bottom()),
            ],
            egui::Stroke::new(1.5, WPS_FREEZE_LINE),
        );
    }

    let hit_test_cell = |pos: egui::Pos2| -> Option<(usize, usize)> {
        if !grid_rect.contains(pos) || display_rows == 0 || display_cols == 0 {
            return None;
        }
        let c = if fc > 0 && pos.x < grid_rect.left() + frozen_w {
            let lx = pos.x - grid_rect.left();
            col_x[..=fc].partition_point(|&x| x <= lx).saturating_sub(1)
        } else {
            let lx = pos.x - unfrozen_ox;
            col_x.partition_point(|&x| x <= lx).saturating_sub(1)
        };
        let vr = if fr > 0 && pos.y < grid_rect.top() + frozen_h {
            let ly = pos.y - grid_rect.top();
            row_y[..=fr].partition_point(|&y| y <= ly).saturating_sub(1)
        } else {
            let ly = pos.y - unfrozen_oy;
            row_y.partition_point(|&y| y <= ly).saturating_sub(1)
        };
        if vr < display_rows && c < display_cols {
            let real_r = if filtering { visible_rows[vr] } else { vr };
            Some((real_r, c))
        } else {
            None
        }
    };

    let frozen_top_resp = if fr > 0 {
        Some(ui.interact(
            egui::Rect::from_min_max(
                grid_rect.min,
                egui::pos2(grid_rect.right(), grid_rect.top() + frozen_h),
            ),
            ui.scope_id().with("wps_frozen_top_hit"),
            egui::Sense::click_and_drag()
                .union(egui::Sense::focusable_noninteractive()),
        ))
    } else {
        None
    };
    let frozen_left_resp = if fc > 0 {
        Some(ui.interact(
            egui::Rect::from_min_max(
                grid_rect.min,
                egui::pos2(grid_rect.left() + frozen_w, grid_rect.bottom()),
            ),
            ui.scope_id().with("wps_frozen_left_hit"),
            egui::Sense::click_and_drag(),
        ))
    } else {
        None
    };

    let ctrl_down = ui.input(|i| i.modifiers.ctrl || i.modifiers.command);
    let shift_down = ui.input(|i| i.modifiers.shift);
    let double_clicked = body_resp.double_clicked()
        || frozen_top_resp.as_ref().is_some_and(|r| r.double_clicked())
        || frozen_left_resp.as_ref().is_some_and(|r| r.double_clicked());

    let drag_started = body_resp.drag_started_by(egui::PointerButton::Primary)
        || frozen_top_resp.as_ref().is_some_and(|r| r.drag_started_by(egui::PointerButton::Primary))
        || frozen_left_resp.as_ref().is_some_and(|r| r.drag_started_by(egui::PointerButton::Primary));
    let clicked = body_resp.clicked_by(egui::PointerButton::Primary)
        || frozen_top_resp.as_ref().is_some_and(|r| r.clicked_by(egui::PointerButton::Primary))
        || frozen_left_resp.as_ref().is_some_and(|r| r.clicked_by(egui::PointerButton::Primary));

    if clicked {
        // 单击网格后将键盘焦点从工具栏/公式栏输入框切回工作表，
        // 这样 Ctrl+C / Ctrl+V 等表格快捷键不会被上一个文本框截获。
        body_resp.request_focus();
    }

    if double_clicked {
        if let Some(pos) = ui.input(|i| i.pointer.interact_pos()) {
            if let Some((r, c)) = hit_test_cell(pos) {
                replace_selection(
                    selection_ranges, sel_anchor, sel_focus,
                    SelectionRange::new(r, c, r, c, SelectionKind::Cells),
                );
                cmd = Some(GridCommand::EditCell(r, c));
            }
        }
    } else if drag_started || clicked {
        if let Some(pos) = ui.input(|i| i.pointer.interact_pos()) {
            if let Some((r, c)) = hit_test_cell(pos) {
                if editing_cell.is_some() && editing_cell != Some((r, c)) {
                    edit_action = Some(GridEditAction::Commit { move_down: false });
                }
                let target = SelectionRange::new(r, c, r, c, SelectionKind::Cells);
                if drag_started {
                    if ctrl_down {
                        append_selection(selection_ranges, sel_anchor, sel_focus, target);
                    } else if shift_down && sel_anchor.is_some() {
                        extend_active_selection(selection_ranges, sel_anchor, sel_focus, r, c, SelectionKind::Cells);
                    } else {
                        replace_selection(selection_ranges, sel_anchor, sel_focus, target);
                    }
                    *dragging_selection = true;
                } else if ctrl_down {
                    toggle_active_selection(selection_ranges, sel_anchor, sel_focus, target);
                } else if shift_down && sel_anchor.is_some() {
                    extend_active_selection(selection_ranges, sel_anchor, sel_focus, r, c, SelectionKind::Cells);
                } else {
                    replace_selection(selection_ranges, sel_anchor, sel_focus, target);
                }
            }
        }
    }

    if *dragging_selection {
        if ui.input(|i| i.pointer.primary_down()) {
            if let Some(pos) = ui.input(|i| i.pointer.latest_pos()) {
                if let Some((r, c)) = hit_test_cell(pos) {
                    extend_active_selection(
                        selection_ranges, sel_anchor, sel_focus, r, c, SelectionKind::Cells,
                    );
                }
            }
        } else {
            *dragging_selection = false;
        }
    }

    if body_resp.secondary_clicked()
        || frozen_top_resp
            .as_ref()
            .is_some_and(|r| r.secondary_clicked())
        || frozen_left_resp
            .as_ref()
            .is_some_and(|r| r.secondary_clicked())
    {
        if let Some(pos) = ui.input(|i| i.pointer.interact_pos()) {
            if let Some((r, c)) = hit_test_cell(pos) {
                *ctx_cell = Some((r, c));
                let in_sel = selection_ranges.iter().any(|range| range.contains(r, c));
                if !in_sel {
                    replace_selection(
                        selection_ranges, sel_anchor, sel_focus,
                        SelectionRange::new(r, c, r, c, SelectionKind::Cells),
                    );
                }
            }
        }
    }

    let mut show_cell_menu = |ui: &mut egui::Ui| {
        let (cr, cc) = (*ctx_cell).or(*sel_focus).unwrap_or((0, 0));
        if ui.button("📋 复制 (Ctrl+C)").clicked() {
            cmd = Some(GridCommand::CopySelection);
            ui.close();
        }
        if ui.button("✏ 编辑单元格 (F2)").clicked() {
            cmd = Some(GridCommand::EditCell(cr, cc));
            ui.close();
        }
        if ui.button("🧹 清空选区内容 (Del)").clicked() {
            cmd = Some(GridCommand::ClearSelectionContent);
            ui.close();
        }
        ui.separator();
        if ui.button("↑ 按此列升序").clicked() {
            cmd = Some(GridCommand::SortCol(cc, true));
            ui.close();
        }
        if ui.button("↓ 按此列降序").clicked() {
            cmd = Some(GridCommand::SortCol(cc, false));
            ui.close();
        }
        if ui.button("▽ 仅看此列相同值").clicked() {
            cmd = Some(GridCommand::FilterSameValue(cr, cc));
            ui.close();
        }
        if ui.button("↺ 清除筛选").clicked() {
            cmd = Some(GridCommand::ClearFilters);
            ui.close();
        }
        ui.separator();
        if ui.button("➕ 在上方插入行").clicked() {
            cmd = Some(GridCommand::InsertRow(cr));
            ui.close();
        }
        if ui.button("➖ 删除当前行").clicked() {
            cmd = Some(GridCommand::DeleteRow(cr));
            ui.close();
        }
        if ui.button("➕ 在左侧插入列").clicked() {
            cmd = Some(GridCommand::InsertCol(cc));
            ui.close();
        }
        if ui.button("➖ 删除当前列").clicked() {
            cmd = Some(GridCommand::DeleteCol(cc));
            ui.close();
        }
        ui.separator();
        if ui.button("❄ 冻结至此单元格").clicked() {
            cmd = Some(GridCommand::FreezeAt(cr, cc));
            ui.close();
        }
        if ui.button("↔ 自适应此列宽").clicked() {
            cmd = Some(GridCommand::AutofitCol(cc));
            ui.close();
        }
    };
    body_resp.context_menu(&mut show_cell_menu);
    if let Some(r) = &frozen_top_resp {
        r.context_menu(&mut show_cell_menu);
    }
    if let Some(r) = &frozen_left_resp {
        r.context_menu(&mut show_cell_menu);
    }

    // 就地单元格浮动编辑器
    if let Some((er, ec)) = editing_cell {
        let vis_er = if filtering {
            visible_rows.iter().position(|&r| r == er)
        } else if er < display_rows {
            Some(er)
        } else {
            None
        };
        if let (Some(vr), true) = (vis_er, ec < display_cols) {
            let ox = if ec < fc {
                grid_rect.left()
            } else {
                unfrozen_ox
            };
            let oy = if vr < fr {
                grid_rect.top()
            } else {
                unfrozen_oy
            };
            let edit_rect = egui::Rect::from_min_max(
                egui::pos2(ox + col_x[ec], oy + row_y[vr]),
                egui::pos2(ox + col_x[ec + 1], oy + row_y[vr + 1]),
            );
            // 单元格滚出工作表可视区域后，不再绘制独立前景编辑器；
            // 部分可见时也必须裁剪到 grid_rect，避免滚动时编辑框漂浮到表头或表格外。
            if edit_rect.intersects(grid_rect) {
                // 编辑框横向扩展到至少 420pt（受视口宽度限制），长内容可在单行输入框内水平滚动；
                // 左对齐使公式开头始终从可预测的位置显示，箭头键用于移动文本光标。
                let editor_rect = expanded_inline_editor_rect(edit_rect, grid_rect);
                let editor_size = editor_rect.size();
                let inner_size = egui::vec2(
                    (editor_size.x - 12.0).max(24.0),
                    (editor_size.y - 8.0).max(20.0),
                );

                egui::Area::new(ui.scope_id().with("wps_cell_inline_editor"))
                    .order(egui::Order::Foreground)
                    .fixed_pos(editor_rect.min)
                    .show(ui.ctx(), |ui| {
                        // Area 独立于 ScrollArea，因此显式继承工作表视口的裁剪边界。
                        ui.set_clip_rect(ui.clip_rect().intersect(grid_rect));
                        egui::Frame::default()
                            .fill(egui::Color32::WHITE)
                            .stroke(egui::Stroke::new(2.0, WPS_GREEN))
                            .inner_margin(egui::Margin::symmetric(4, 2))
                            .show(ui, |ui| {
                                ui.set_min_size(inner_size);
                                let te = ui.add_sized(
                                    inner_size,
                                    egui::TextEdit::singleline(editing_text)
                                        .align(egui::Align2::LEFT_CENTER)
                                        .frame(egui::Frame::NONE),
                                );
                                if *editing_just_started {
                                    te.request_focus();
                                    *editing_just_started = false;
                                }
                                if ui.input(|i| i.key_pressed(egui::Key::Enter)) {
                                    edit_action = Some(GridEditAction::Commit { move_down: true });
                                } else if ui.input(|i| i.key_pressed(egui::Key::Escape)) {
                                    edit_action = Some(GridEditAction::Cancel);
                                } else if te.lost_focus() {
                                    edit_action = Some(GridEditAction::Commit { move_down: false });
                                }
                            });
                    });
            }
        }
    }

    // 顶部列头
    if let Some(c_cmd) = draw_col_headers(
        ui,
        col_header_rect,
        &col_x,
        unfrozen_ox,
        grid_rect,
        fc,
        frozen_w,
        selection_row_count,
        zoom,
        layout,
        sel_anchor,
        sel_focus,
        selection_ranges,
        dragging_col_selection,
        resizing_col,
        ctx_col,
    ) {
        cmd = Some(c_cmd);
    }

    // 左侧行号
    if let Some(r_cmd) = draw_row_headers(
        ui,
        row_header_rect,
        &row_y,
        unfrozen_oy,
        grid_rect,
        fr,
        frozen_h,
        filtering,
        visible_rows,
        display_cols,
        zoom,
        layout,
        sel_anchor,
        sel_focus,
        selection_ranges,
        dragging_row_selection,
        resizing_row,
        ctx_row,
    ) {
        cmd = Some(r_cmd);
    }

    // 左上角全选角标
    let corner_painter = ui.painter().with_clip_rect(corner_rect);
    corner_painter.rect_filled(corner_rect, egui::CornerRadius::ZERO, WPS_HEADER_BG);
    corner_painter.rect_stroke(
        corner_rect,
        egui::CornerRadius::ZERO,
        egui::Stroke::new(1.0, WPS_HEADER_LINE),
        egui::StrokeKind::Inside,
    );
    let tri_offset = 4.0 * zoom;
    let rb = corner_rect.right_bottom() - egui::vec2(tri_offset, tri_offset);
    let tri_size = 9.0 * zoom;
    corner_painter.add(egui::Shape::convex_polygon(
        vec![
            rb,
            rb - egui::vec2(tri_size, 0.0),
            rb - egui::vec2(0.0, tri_size),
        ],
        egui::Color32::from_rgb(168, 174, 184),
        egui::Stroke::NONE,
    ));
    let corner_resp = ui.interact(
        corner_rect,
        ui.scope_id().with("wps_corner_all"),
        egui::Sense::click(),
    );
    if corner_resp.clicked() {
        // 全选采用工作表实际已用范围，不把仅用于显示空白网格的最小行列数
        // 当成数据范围，避免选区被错误扩张并触发大范围统计/格式操作。
        let used_rows = sheet.rows.len().max(1);
        let used_cols = sheet
            .rows
            .iter()
            .map(Vec::len)
            .max()
            .unwrap_or(0)
            .max(sheet.col_count)
            .max(1);
        replace_selection(
            selection_ranges, sel_anchor, sel_focus,
            SelectionRange::new(0, 0, used_rows - 1, used_cols - 1, SelectionKind::Cells),
        );
        *dragging_selection = false;
        *dragging_row_selection = false;
        *dragging_col_selection = false;
    }

    (cmd, edit_action, body_resp.id)
}

#[allow(clippy::too_many_arguments)]
fn draw_col_headers(
    ui: &mut egui::Ui,
    col_header_rect: egui::Rect,
    col_x: &[f32],
    unfrozen_ox: f32,
    grid_rect: egui::Rect,
    fc: usize,
    frozen_w: f32,
    display_rows: usize,
    zoom: f32,
    layout: &mut SheetLayoutState,
    sel_anchor: &mut Option<(usize, usize)>,
    sel_focus: &mut Option<(usize, usize)>,
    selection_ranges: &mut Vec<SelectionRange>,
    dragging_col_selection: &mut bool,
    resizing_col: &mut Option<(usize, f32, f32)>,
    ctx_col: &mut Option<usize>,
) -> Option<GridCommand> {
    let mut cmd: Option<GridCommand> = None;
    let display_cols = col_x.len().saturating_sub(1);
    let header_font = egui::FontId::proportional(12.5 * zoom);

    let painter = ui.painter().with_clip_rect(col_header_rect);
    painter.rect_filled(col_header_rect, egui::CornerRadius::ZERO, WPS_HEADER_BG);

    let paint_col_range =
        |p: &egui::Painter, clip: egui::Rect, ox: f32, c_start: usize, c_end: usize| {
            let cp = p.with_clip_rect(clip);
            for c in c_start..c_end {
                if layout.hidden_cols.contains(&c) {
                    continue;
                }
                let x0 = (ox + col_x[c]).round();
                let x1 = (ox + col_x[c + 1]).round();
                let rect = egui::Rect::from_min_max(
                    egui::pos2(x0, col_header_rect.top()),
                    egui::pos2(x1, col_header_rect.bottom()),
                );
                let is_sel = selection_ranges.iter().any(|range| range.kind != SelectionKind::Rows && c >= range.c0 && c <= range.c1);
                if is_sel {
                    cp.rect_filled(rect, egui::CornerRadius::ZERO, WPS_GREEN_SOFT);
                }
                cp.line_segment(
                    [rect.right_top(), rect.right_bottom()],
                    egui::Stroke::new(1.0, WPS_HEADER_LINE),
                );
                cp.line_segment(
                    [rect.left_bottom(), rect.right_bottom()],
                    egui::Stroke::new(
                        if is_sel { 2.0 } else { 1.0 },
                        if is_sel { WPS_GREEN } else { WPS_HEADER_LINE },
                    ),
                );

                if rect.width() >= 14.0 {
                    cp.with_clip_rect(rect.shrink(1.0)).text(
                        rect.center(),
                        egui::Align2::CENTER_CENTER,
                        col_to_excel_name(c),
                        header_font.clone(),
                        if is_sel { WPS_GREEN_DARK } else { WPS_TEXT },
                    );
                }
                if layout.col_filters.contains_key(&c) && rect.width() >= 24.0 {
                    let tri_c = egui::pos2(rect.right() - 7.0, rect.center().y);
                    cp.add(egui::Shape::convex_polygon(
                        vec![
                            tri_c + egui::vec2(-3.5, -2.5),
                            tri_c + egui::vec2(3.5, -2.5),
                            tri_c + egui::vec2(0.0, 3.0),
                        ],
                        WPS_GREEN,
                        egui::Stroke::NONE,
                    ));
                }
            }
        };

    if fc > 0 {
        let left_clip = egui::Rect::from_min_max(
            col_header_rect.min,
            egui::pos2(col_header_rect.left() + frozen_w, col_header_rect.bottom()),
        );
        paint_col_range(&painter, left_clip, col_header_rect.left(), 0, fc);
    }

    let right_clip = egui::Rect::from_min_max(
        egui::pos2(col_header_rect.left() + frozen_w, col_header_rect.top()),
        col_header_rect.max,
    );
    let vis_c_start = col_x
        .partition_point(|&x| unfrozen_ox + x < right_clip.left())
        .saturating_sub(1)
        .max(fc);
    let vis_c_end =
        (col_x.partition_point(|&x| unfrozen_ox + x <= right_clip.right()) + 1).min(display_cols);
    paint_col_range(&painter, right_clip, unfrozen_ox, vis_c_start, vis_c_end);

    if fc > 0 {
        let fx = (col_header_rect.left() + frozen_w).round();
        painter.line_segment(
            [
                egui::pos2(fx, col_header_rect.top()),
                egui::pos2(fx, col_header_rect.bottom()),
            ],
            egui::Stroke::new(1.5, WPS_FREEZE_LINE),
        );
    }

    let hdr_resp = ui.interact(
        col_header_rect,
        ui.scope_id().with("wps_col_hdr"),
        egui::Sense::click_and_drag(),
    );

    let col_edge_x = |c: usize| -> f32 {
        if c < fc {
            col_header_rect.left() + col_x[c + 1]
        } else {
            unfrozen_ox + col_x[c + 1]
        }
    };

    let find_divider = |px: f32| -> Option<usize> {
        for c in (0..fc).chain(vis_c_start..vis_c_end) {
            if layout.hidden_cols.contains(&c) {
                continue;
            }
            if (px - col_edge_x(c)).abs() <= 5.0 {
                return Some(c);
            }
        }
        None
    };

    let hit_col_body = |px: f32| -> Option<usize> {
        let c = if fc > 0 && px < col_header_rect.left() + frozen_w {
            let lx = px - col_header_rect.left();
            col_x[..=fc].partition_point(|&x| x <= lx).saturating_sub(1)
        } else {
            let lx = px - unfrozen_ox;
            col_x.partition_point(|&x| x <= lx).saturating_sub(1)
        };
        (c < display_cols).then_some(c)
    };

    if let Some(hover) = hdr_resp.hover_pos() {
        if resizing_col.is_some() || find_divider(hover.x).is_some() {
            ui.ctx().set_cursor_icon(egui::CursorIcon::ResizeHorizontal);
        }
    }

    if hdr_resp.double_clicked() {
        if let Some(pos) = hdr_resp.interact_pointer_pos() {
            if let Some(c) = find_divider(pos.x) {
                return Some(GridCommand::AutofitCol(c));
            }
        }
    }

    if hdr_resp.drag_started_by(egui::PointerButton::Primary) {
        if let Some(pos) = hdr_resp.interact_pointer_pos() {
            if let Some(c) = find_divider(pos.x) {
                if let Some(&w) = layout.col_widths.get(c) {
                    *resizing_col = Some((c, pos.x, w));
                }
            } else if let Some(c) = hit_col_body(pos.x) {
                let target = SelectionRange::new(
                    0, c, display_rows.saturating_sub(1), c, SelectionKind::Columns,
                );
                let modifiers = ui.input(|i| (i.modifiers.ctrl || i.modifiers.command, i.modifiers.shift));
                if modifiers.0 {
                    append_selection(selection_ranges, sel_anchor, sel_focus, target);
                } else if modifiers.1 && sel_anchor.is_some() {
                    let anchor_col = sel_anchor.map(|(_, col)| col).unwrap_or(c);
                    let range = SelectionRange::new(
                        0, anchor_col, display_rows.saturating_sub(1), c, SelectionKind::Columns,
                    );
                    update_active_selection_range(
                        selection_ranges, sel_anchor, sel_focus, range,
                        (0, anchor_col), (display_rows.saturating_sub(1), c),
                    );
                } else {
                    replace_selection(selection_ranges, sel_anchor, sel_focus, target);
                }
                *dragging_col_selection = true;
            }
        }
    }

    if let Some((c, start_x, start_w)) = *resizing_col {
        if ui.input(|i| i.pointer.primary_down()) {
            if let Some(pos) = ui.input(|i| i.pointer.latest_pos()) {
                let delta = (pos.x - start_x) / zoom;
                let new_w = (start_w + delta).clamp(MIN_COL_WIDTH, MAX_COL_WIDTH);
                if let Some(slot) = layout.col_widths.get_mut(c) {
                    *slot = new_w;
                }
                let ox = if c < fc {
                    col_header_rect.left()
                } else {
                    unfrozen_ox
                };
                let guide_x = (ox + col_x[c] + new_w * zoom).round();
                ui.painter().line_segment(
                    [
                        egui::pos2(guide_x, col_header_rect.top()),
                        egui::pos2(guide_x, grid_rect.bottom()),
                    ],
                    egui::Stroke::new(1.5, WPS_GREEN),
                );
                ui.ctx().set_cursor_icon(egui::CursorIcon::ResizeHorizontal);
            }
        } else {
            *resizing_col = None;
        }
    } else if *dragging_col_selection {
        if ui.input(|i| i.pointer.primary_down()) {
            if let Some(pos) = ui.input(|i| i.pointer.latest_pos()) {
                if col_header_rect.contains(pos) || grid_rect.contains(pos) {
                    if let Some(c) = hit_col_body(pos.x) {
                        let anchor_col = sel_anchor.map(|(_, col)| col).unwrap_or(c);
                        let range = SelectionRange::new(
                            0, anchor_col, display_rows.saturating_sub(1), c, SelectionKind::Columns,
                        );
                        update_active_selection_range(
                            selection_ranges, sel_anchor, sel_focus, range,
                            (0, anchor_col), (display_rows.saturating_sub(1), c),
                        );
                    }
                }
            }
        } else {
            *dragging_col_selection = false;
        }
    } else if hdr_resp.clicked_by(egui::PointerButton::Primary) {
        if let Some(pos) = hdr_resp.interact_pointer_pos() {
            if find_divider(pos.x).is_none() {
                if let Some(c) = hit_col_body(pos.x) {
                    let target = SelectionRange::new(
                        0, c, display_rows.saturating_sub(1), c, SelectionKind::Columns,
                    );
                    let modifiers = ui.input(|i| (i.modifiers.ctrl || i.modifiers.command, i.modifiers.shift));
                    if modifiers.0 {
                        toggle_active_selection(selection_ranges, sel_anchor, sel_focus, target);
                    } else if modifiers.1 && sel_anchor.is_some() {
                        let anchor_col = sel_anchor.map(|(_, col)| col).unwrap_or(c);
                        let range = SelectionRange::new(
                            0, anchor_col, display_rows.saturating_sub(1), c, SelectionKind::Columns,
                        );
                        update_active_selection_range(
                            selection_ranges, sel_anchor, sel_focus, range,
                            (0, anchor_col), (display_rows.saturating_sub(1), c),
                        );
                    } else {
                        replace_selection(selection_ranges, sel_anchor, sel_focus, target);
                    }
                }
            }
        }
    }

    if hdr_resp.secondary_clicked() {
        if let Some(pos) = hdr_resp.interact_pointer_pos() {
            *ctx_col = hit_col_body(pos.x);
            if let Some(c) = *ctx_col {
                // 右键未选中的列时切换到该列；右键已选中列时保留多区域选区。
                if !selection_ranges.iter().any(|range| {
                    range.kind == SelectionKind::Columns && c >= range.c0 && c <= range.c1
                }) {
                    replace_selection(
                        selection_ranges, sel_anchor, sel_focus,
                        SelectionRange::new(
                            0, c, display_rows.saturating_sub(1), c, SelectionKind::Columns,
                        ),
                    );
                }
            }
        }
    }

    hdr_resp.context_menu(|ui| {
        let c = ctx_col.unwrap_or(0);
        if ui.button("↑ 按此列升序").clicked() {
            cmd = Some(GridCommand::SortCol(c, true));
            ui.close();
        }
        if ui.button("↓ 按此列降序").clicked() {
            cmd = Some(GridCommand::SortCol(c, false));
            ui.close();
        }
        if ui.button("▽ 筛选此列...").clicked() {
            cmd = Some(GridCommand::OpenColFilter(c));
            ui.close();
        }
        ui.separator();
        if ui.button("➕ 插入列").clicked() {
            cmd = Some(GridCommand::InsertCol(c));
            ui.close();
        }
        if ui.button("➖ 删除此列").clicked() {
            cmd = Some(GridCommand::DeleteCol(c));
            ui.close();
        }
        ui.separator();
        if ui.button("↔ 自适应此列宽").clicked() {
            cmd = Some(GridCommand::AutofitCol(c));
            ui.close();
        }
        if ui.button("🙈 隐藏此列").clicked() {
            cmd = Some(GridCommand::HideCol(c));
            ui.close();
        }
        if ui.button("👁 取消隐藏全部列").clicked() {
            cmd = Some(GridCommand::UnhideAllCols);
            ui.close();
        }
        ui.separator();
        if ui.button("❄ 冻结至此列").clicked() {
            cmd = Some(GridCommand::FreezeAt(0, c + 1));
            ui.close();
        }
    });

    cmd
}

#[allow(clippy::too_many_arguments)]
fn draw_row_headers(
    ui: &mut egui::Ui,
    row_header_rect: egui::Rect,
    row_y: &[f32],
    unfrozen_oy: f32,
    grid_rect: egui::Rect,
    fr: usize,
    frozen_h: f32,
    filtering: bool,
    visible_rows: &[usize],
    display_cols: usize,
    zoom: f32,
    layout: &mut SheetLayoutState,
    sel_anchor: &mut Option<(usize, usize)>,
    sel_focus: &mut Option<(usize, usize)>,
    selection_ranges: &mut Vec<SelectionRange>,
    dragging_row_selection: &mut bool,
    resizing_row: &mut Option<(usize, f32, f32)>,
    ctx_row: &mut Option<usize>,
) -> Option<GridCommand> {
    let mut cmd: Option<GridCommand> = None;
    let display_rows = row_y.len().saturating_sub(1);
    let header_font = egui::FontId::proportional(12.0 * zoom);

    let painter = ui.painter().with_clip_rect(row_header_rect);
    painter.rect_filled(row_header_rect, egui::CornerRadius::ZERO, WPS_HEADER_BG);

    let paint_row_range =
        |p: &egui::Painter, clip: egui::Rect, oy: f32, r_start: usize, r_end: usize| {
            let cp = p.with_clip_rect(clip);
            for vr in r_start..r_end {
                let real_r = if filtering { visible_rows[vr] } else { vr };
                let y0 = (oy + row_y[vr]).round();
                let y1 = (oy + row_y[vr + 1]).round();
                let rect = egui::Rect::from_min_max(
                    egui::pos2(row_header_rect.left(), y0),
                    egui::pos2(row_header_rect.right(), y1),
                );
                let is_sel = selection_ranges.iter().any(|range| range.kind != SelectionKind::Columns && real_r >= range.r0 && real_r <= range.r1);
                if is_sel {
                    cp.rect_filled(rect, egui::CornerRadius::ZERO, WPS_GREEN_SOFT);
                }
                cp.line_segment(
                    [rect.left_bottom(), rect.right_bottom()],
                    egui::Stroke::new(1.0, WPS_HEADER_LINE),
                );
                cp.line_segment(
                    [rect.right_top(), rect.right_bottom()],
                    egui::Stroke::new(
                        if is_sel { 2.0 } else { 1.0 },
                        if is_sel { WPS_GREEN } else { WPS_HEADER_LINE },
                    ),
                );
                if rect.height() >= 11.0 {
                    cp.with_clip_rect(rect.shrink(1.0)).text(
                        rect.center(),
                        egui::Align2::CENTER_CENTER,
                        (real_r + 1).to_string(),
                        header_font.clone(),
                        if is_sel {
                            WPS_GREEN_DARK
                        } else {
                            WPS_TEXT_MUTED
                        },
                    );
                }
            }
        };

    if fr > 0 {
        let top_clip = egui::Rect::from_min_max(
            row_header_rect.min,
            egui::pos2(row_header_rect.right(), row_header_rect.top() + frozen_h),
        );
        paint_row_range(&painter, top_clip, row_header_rect.top(), 0, fr);
    }

    let bot_clip = egui::Rect::from_min_max(
        egui::pos2(row_header_rect.left(), row_header_rect.top() + frozen_h),
        row_header_rect.max,
    );
    let vis_r_start = row_y
        .partition_point(|&y| unfrozen_oy + y < bot_clip.top())
        .saturating_sub(1)
        .max(fr);
    let vis_r_end =
        (row_y.partition_point(|&y| unfrozen_oy + y <= bot_clip.bottom()) + 1).min(display_rows);
    paint_row_range(&painter, bot_clip, unfrozen_oy, vis_r_start, vis_r_end);

    if fr > 0 {
        let fy = (row_header_rect.top() + frozen_h).round();
        painter.line_segment(
            [
                egui::pos2(row_header_rect.left(), fy),
                egui::pos2(row_header_rect.right(), fy),
            ],
            egui::Stroke::new(1.5, WPS_FREEZE_LINE),
        );
    }

    let hdr_resp = ui.interact(
        row_header_rect,
        ui.scope_id().with("wps_row_hdr"),
        egui::Sense::click_and_drag(),
    );

    let row_edge_y = |r: usize| -> f32 {
        if r < fr {
            row_header_rect.top() + row_y[r + 1]
        } else {
            unfrozen_oy + row_y[r + 1]
        }
    };

    let find_divider = |py: f32| -> Option<usize> {
        for r in (0..fr).chain(vis_r_start..vis_r_end) {
            if (py - row_edge_y(r)).abs() <= 4.0 {
                return Some(r);
            }
        }
        None
    };

    let hit_row_body = |py: f32| -> Option<usize> {
        let vr = if fr > 0 && py < row_header_rect.top() + frozen_h {
            let ly = py - row_header_rect.top();
            row_y[..=fr].partition_point(|&y| y <= ly).saturating_sub(1)
        } else {
            let ly = py - unfrozen_oy;
            row_y.partition_point(|&y| y <= ly).saturating_sub(1)
        };
        (vr < display_rows).then_some(vr)
    };

    if let Some(hover) = hdr_resp.hover_pos() {
        if resizing_row.is_some() || find_divider(hover.y).is_some() {
            ui.ctx().set_cursor_icon(egui::CursorIcon::ResizeVertical);
        }
    }

    if hdr_resp.drag_started_by(egui::PointerButton::Primary) {
        if let Some(pos) = hdr_resp.interact_pointer_pos() {
            if let Some(r) = find_divider(pos.y) {
                if let Some(&h) = layout.row_heights.get(r) {
                    *resizing_row = Some((r, pos.y, h));
                }
            }
        }
    }

    if let Some((r, start_y, start_h)) = *resizing_row {
        if ui.input(|i| i.pointer.primary_down()) {
            if let Some(pos) = ui.input(|i| i.pointer.latest_pos()) {
                let delta = (pos.y - start_y) / zoom;
                let new_h = (start_h + delta).clamp(MIN_ROW_HEIGHT, MAX_ROW_HEIGHT);
                if let Some(slot) = layout.row_heights.get_mut(r) {
                    *slot = new_h;
                }
                let oy = if r < fr {
                    row_header_rect.top()
                } else {
                    unfrozen_oy
                };
                let guide_y = (oy + row_y[r] + new_h * zoom).round();
                ui.painter().line_segment(
                    [
                        egui::pos2(row_header_rect.left(), guide_y),
                        egui::pos2(grid_rect.right(), guide_y),
                    ],
                    egui::Stroke::new(1.5, WPS_GREEN),
                );
                ui.ctx().set_cursor_icon(egui::CursorIcon::ResizeVertical);
            }
        } else {
            *resizing_row = None;
        }
    } else {
        let drag_started = hdr_resp.drag_started_by(egui::PointerButton::Primary);
        let clicked = hdr_resp.clicked_by(egui::PointerButton::Primary);
        if drag_started || clicked {
            if let Some(pos) = hdr_resp.interact_pointer_pos() {
                if find_divider(pos.y).is_none() {
                    if let Some(vr) = hit_row_body(pos.y) {
                        let real_r = if filtering {
                            visible_rows.get(vr).copied().unwrap_or(vr)
                        } else {
                            vr
                        };
                        let target = SelectionRange::new(
                            real_r, 0, real_r, display_cols.saturating_sub(1), SelectionKind::Rows,
                        );
                        let modifiers = ui.input(|i| (i.modifiers.ctrl || i.modifiers.command, i.modifiers.shift));
                        if drag_started {
                            if modifiers.0 {
                                append_selection(selection_ranges, sel_anchor, sel_focus, target);
                            } else if modifiers.1 && sel_anchor.is_some() {
                                let anchor_row = sel_anchor.map(|(r, _)| r).unwrap_or(real_r);
                                let range = SelectionRange::new(
                                    anchor_row, 0, real_r, display_cols.saturating_sub(1), SelectionKind::Rows,
                                );
                                update_active_selection_range(
                                    selection_ranges, sel_anchor, sel_focus, range,
                                    (anchor_row, 0), (real_r, display_cols.saturating_sub(1)),
                                );
                            } else {
                                replace_selection(selection_ranges, sel_anchor, sel_focus, target);
                            }
                            *dragging_row_selection = true;
                        } else if modifiers.0 {
                            toggle_active_selection(selection_ranges, sel_anchor, sel_focus, target);
                        } else if modifiers.1 && sel_anchor.is_some() {
                            let anchor_row = sel_anchor.map(|(r, _)| r).unwrap_or(real_r);
                            let range = SelectionRange::new(
                                anchor_row, 0, real_r, display_cols.saturating_sub(1), SelectionKind::Rows,
                            );
                            update_active_selection_range(
                                selection_ranges, sel_anchor, sel_focus, range,
                                (anchor_row, 0), (real_r, display_cols.saturating_sub(1)),
                            );
                        } else {
                            replace_selection(selection_ranges, sel_anchor, sel_focus, target);
                        }
                    }
                }
            }
        }
    }

    if *dragging_row_selection {
        if ui.input(|i| i.pointer.primary_down()) {
            if let Some(pos) = ui.input(|i| i.pointer.latest_pos()) {
                if row_header_rect.contains(pos) || grid_rect.contains(pos) {
                    if let Some(vr) = hit_row_body(pos.y) {
                        let real_r = if filtering {
                            visible_rows.get(vr).copied().unwrap_or(vr)
                        } else {
                            vr
                        };
                        let anchor_row = sel_anchor.map(|(r, _)| r).unwrap_or(real_r);
                        let range = SelectionRange::new(
                            anchor_row, 0, real_r, display_cols.saturating_sub(1), SelectionKind::Rows,
                        );
                        update_active_selection_range(
                            selection_ranges, sel_anchor, sel_focus, range,
                            (anchor_row, 0), (real_r, display_cols.saturating_sub(1)),
                        );
                    }
                }
            }
        } else {
            *dragging_row_selection = false;
        }
    }

    if hdr_resp.secondary_clicked() {
        *ctx_row = None;
        if let Some(pos) = hdr_resp.interact_pointer_pos() {
            if let Some(vr) = hit_row_body(pos.y) {
                let real_r = if filtering {
                    visible_rows.get(vr).copied().unwrap_or(vr)
                } else {
                    vr
                };
                *ctx_row = Some(real_r);
                // 右键未选中的行时切换到该行；右键已选中行时保留整个多区域选区。
                if !selection_ranges.iter().any(|range| range.kind == SelectionKind::Rows && real_r >= range.r0 && real_r <= range.r1) {
                    replace_selection(
                        selection_ranges, sel_anchor, sel_focus,
                        SelectionRange::new(real_r, 0, real_r, display_cols.saturating_sub(1), SelectionKind::Rows),
                    );
                }
                *dragging_row_selection = false;
            }
        }
    }

    hdr_resp.context_menu(|ui| {
        let r = ctx_row.unwrap_or(0);
        if ui.button("➕ 在上方插入行").clicked() {
            cmd = Some(GridCommand::InsertRow(r));
            ui.close();
        }
        if ui.button("➖ 删除此行").clicked() {
            cmd = Some(GridCommand::DeleteRow(r));
            ui.close();
        }
        ui.separator();
        if ui.button("❄ 冻结至此行").clicked() {
            cmd = Some(GridCommand::FreezeAt(r + 1, 0));
            ui.close();
        }
        if ui.button("↺ 重置此行高度").clicked() {
            cmd = Some(GridCommand::ResetRowHeight(r));
            ui.close();
        }
    });

    cmd
}

#[allow(clippy::too_many_arguments)]
fn paint_quadrant(
    root_painter: &egui::Painter,
    clip_rect: egui::Rect,
    origin_x: f32,
    origin_y: f32,
    row_range: std::ops::Range<usize>,
    col_range: std::ops::Range<usize>,
    sheet: &SheetData,
    layout: &SheetLayoutState,
    col_x: &[f32],
    row_y: &[f32],
    visible_rows: &[usize],
    filtering: bool,
    show_gridlines: bool,
    show_formulas: bool,
    query: &str,
    active_find_cell: Option<(usize, usize)>,
    selection_ranges: &[SelectionRange],
    active_selection: Option<SelectionRange>,
    zoom: f32,
    has_bold_font: bool,
) {
    if clip_rect.width() <= 0.5
        || clip_rect.height() <= 0.5
        || row_range.is_empty()
        || col_range.is_empty()
    {
        return;
    }

    let painter = root_painter.with_clip_rect(clip_rect);
    let c_start = col_x
        .partition_point(|&x| origin_x + x < clip_rect.left())
        .saturating_sub(1)
        .max(col_range.start);
    let c_end =
        (col_x.partition_point(|&x| origin_x + x <= clip_rect.right()) + 1).min(col_range.end);

    let r_start = row_y
        .partition_point(|&y| origin_y + y < clip_rect.top())
        .saturating_sub(1)
        .max(row_range.start);
    let r_end =
        (row_y.partition_point(|&y| origin_y + y <= clip_rect.bottom()) + 1).min(row_range.end);

    if c_start >= c_end || r_start >= r_end {
        return;
    }

    // 1. 基础网格线
    if show_gridlines {
        let grid_stroke = egui::Stroke::new(1.0, WPS_GRID_LINE);
        let vis_top = (origin_y + row_y[r_start]).max(clip_rect.top());
        let vis_bottom = (origin_y + row_y[r_end]).min(clip_rect.bottom());
        let vis_left = (origin_x + col_x[c_start]).max(clip_rect.left());
        let vis_right = (origin_x + col_x[c_end]).min(clip_rect.right());

        for c in c_start..=c_end {
            if c > 0 && layout.hidden_cols.contains(&(c - 1)) {
                continue;
            }
            let x = (origin_x + col_x[c]).round();
            painter.line_segment(
                [egui::pos2(x, vis_top), egui::pos2(x, vis_bottom)],
                grid_stroke,
            );
        }
        for r in r_start..=r_end {
            let y = (origin_y + row_y[r]).round();
            painter.line_segment(
                [egui::pos2(vis_left, y), egui::pos2(vis_right, y)],
                grid_stroke,
            );
        }
    }

    // 2. 单元格背景、内容与独立边框
    for vis_r in r_start..r_end {
        let real_r = if filtering {
            visible_rows[vis_r]
        } else {
            vis_r
        };
        let y0 = origin_y + row_y[vis_r];
        let y1 = origin_y + row_y[vis_r + 1];

        for c in c_start..c_end {
            if layout.hidden_cols.contains(&c) {
                continue;
            }
            if !filtering && sheet.merge_map.contains_key(&(real_r, c)) {
                continue;
            }

            let x0 = origin_x + col_x[c];
            let x1 = origin_x + col_x[c + 1];
            let cell_rect = egui::Rect::from_min_max(egui::pos2(x0, y0), egui::pos2(x1, y1));

            let cell = sheet.rows.get(real_r).and_then(|row| row.get(c));
            let st = cell
                .map(|x| sheet.style_of(x.style_idx))
                .unwrap_or(&sheet.styles[0]);

            // 背景填充色
            if let Some(bg) = st.bg_color {
                painter.rect_filled(
                    cell_rect,
                    egui::CornerRadius::ZERO,
                    egui::Color32::from_rgb(bg[0], bg[1], bg[2]),
                );
            }

            // 查找高亮
            if let Some(cell) = cell {
                if !query.is_empty()
                    && !cell.text.is_empty()
                    && cell.text.to_lowercase().contains(query)
                {
                    let hit_bg = if active_find_cell == Some((real_r, c)) {
                        WPS_SEARCH_ACTIVE
                    } else {
                        WPS_SEARCH_HIT
                    };
                    painter.rect_filled(cell_rect.shrink(0.5), egui::CornerRadius::ZERO, hit_bg);
                }
            }

            // 绘制文本或公式
            let formula_opt = if show_formulas {
                sheet.formulas.get(&(real_r, c))
            } else {
                None
            };
            if let Some(f) = formula_opt {
                paint_styled_text(
                    &painter,
                    cell_rect,
                    f,
                    CellKind::Text,
                    st,
                    zoom,
                    has_bold_font,
                );
            } else if let Some(cell) = cell {
                if !cell.text.is_empty() {
                    let display_text = format_cell_display(cell, st, NumFormatMode::Auto);
                    paint_styled_text(
                        &painter,
                        cell_rect,
                        &display_text,
                        cell.kind,
                        st,
                        zoom,
                        has_bold_font,
                    );
                }
            }

            // 单元格边框
            paint_cell_borders(&painter, cell_rect, st);
        }
    }

    // 3. 合并单元格（非筛选模式）
    if !filtering {
        for m in &sheet.merges {
            if m.r1 < r_start || m.r0 >= r_end || m.c1 < c_start || m.c0 >= c_end {
                continue;
            }
            let c0 = m.c0.min(col_x.len() - 2);
            let c1 = (m.c1 + 1).min(col_x.len() - 1);
            let r0 = m.r0.min(row_y.len() - 2);
            let r1 = (m.r1 + 1).min(row_y.len() - 1);

            let m_rect = egui::Rect::from_min_max(
                egui::pos2(origin_x + col_x[c0], origin_y + row_y[r0]),
                egui::pos2(origin_x + col_x[c1], origin_y + row_y[r1]),
            );

            let cell = sheet.rows.get(m.r0).and_then(|row| row.get(m.c0));
            let st = cell
                .map(|x| sheet.style_of(x.style_idx))
                .unwrap_or(&sheet.styles[0]);

            let bg = st
                .bg_color
                .map(|rgb| egui::Color32::from_rgb(rgb[0], rgb[1], rgb[2]))
                .unwrap_or(egui::Color32::WHITE);
            painter.rect_filled(m_rect, egui::CornerRadius::ZERO, bg);

            if show_gridlines {
                painter.rect_stroke(
                    m_rect,
                    egui::CornerRadius::ZERO,
                    egui::Stroke::new(1.0, WPS_GRID_LINE),
                    egui::StrokeKind::Inside,
                );
            }

            if let Some(cell) = cell {
                if !cell.text.is_empty() {
                    // 跨列合并且未指定对齐时默认偏居中展示
                    let mut merged_st = st.clone();
                    if m.c1 > m.c0 && merged_st.h_align == HAlign::General {
                        merged_st.h_align = HAlign::Center;
                    }
                    let m_text = format_cell_display(cell, st, NumFormatMode::Auto);
                    paint_styled_text(
                        &painter,
                        m_rect,
                        &m_text,
                        cell.kind,
                        &merged_st,
                        zoom,
                        has_bold_font,
                    );
                }
            }

            // 合并区域的边框可能分散存储在各边缘单元格上，不能只取左上角样式。
            paint_merged_cell_borders(
                &painter, sheet, m.r0, m.c0, m.r1, m.c1, col_x, row_y, origin_x, origin_y,
            );
        }
    }

    // 4. 绘制全部连续选区；最后一个区域为活动选区并显示填充柄。
    for range in selection_ranges {
        let vis_r0 = if filtering {
            visible_rows.iter().position(|&r| r >= range.r0 && r <= range.r1)
        } else {
            Some(range.r0)
        };
        let vis_r1 = if filtering {
            visible_rows.iter().rposition(|&r| r >= range.r0 && r <= range.r1)
        } else {
            Some(range.r1)
        };

        if let (Some(vr0), Some(vr1)) = (vis_r0, vis_r1) {
            if vr0 <= vr1 {
                let mut r_a = vr0;
                let mut r_b = vr1;
                let mut c_a = range.c0;
                let mut c_b = range.c1;
                if !filtering && r_a == r_b && c_a == c_b {
                    if let Some(&m_idx) = sheet.merge_map.get(&(r_a, c_a)) {
                        let m = &sheet.merges[m_idx];
                        r_a = m.r0;
                        r_b = m.r1;
                        c_a = m.c0;
                        c_b = m.c1;
                    }
                }

                let c_max = col_x.len().saturating_sub(1);
                let r_max = row_y.len().saturating_sub(1);
                let sel_rect = egui::Rect::from_min_max(
                    egui::pos2(
                        origin_x + col_x[c_a.min(c_max)],
                        origin_y + row_y[r_a.min(r_max)],
                    ),
                    egui::pos2(
                        origin_x + col_x[c_b.saturating_add(1).min(c_max)],
                        origin_y + row_y[r_b.saturating_add(1).min(r_max)],
                    ),
                );

                if sel_rect.intersects(clip_rect) {
                    let is_active = active_selection == Some(*range);
                    painter.rect_filled(
                        sel_rect,
                        egui::CornerRadius::ZERO,
                        egui::Color32::from_rgba_unmultiplied(33, 163, 102, if is_active { 24 } else { 16 }),
                    );
                    painter.rect_stroke(
                        sel_rect,
                        egui::CornerRadius::ZERO,
                        egui::Stroke::new(if is_active { 2.0 } else { 1.5 }, WPS_GREEN),
                        egui::StrokeKind::Inside,
                    );
                    if is_active {
                        let handle = egui::Rect::from_center_size(
                            sel_rect.right_bottom(),
                            egui::vec2(6.0, 6.0),
                        );
                        painter.rect_filled(handle, egui::CornerRadius::ZERO, WPS_GREEN);
                        painter.rect_stroke(
                            handle,
                            egui::CornerRadius::ZERO,
                            egui::Stroke::new(1.0, egui::Color32::WHITE),
                            egui::StrokeKind::Outside,
                        );
                    }
                }
            }
        }
    }
}

fn paint_styled_text(
    painter: &egui::Painter,
    rect: egui::Rect,
    text: &str,
    kind: CellKind,
    st: &CellStyle,
    zoom: f32,
    has_bold_font: bool,
) {
    let pad = (5.0 + st.indent as f32 * 3.0) * zoom;
    let clip_rect = rect.shrink2(egui::vec2(2.0, 1.0));
    if clip_rect.width() <= 2.0 || clip_rect.height() <= 2.0 {
        return;
    }
    let clipped = painter.with_clip_rect(clip_rect);

    let base_pt = st.font_size.unwrap_or(11.0);
    let font_size = (base_pt * 1.18).clamp(8.5, 36.0) * zoom;
    let family = if st.bold && has_bold_font {
        egui::FontFamily::Name("cjk_bold".into())
    } else {
        egui::FontFamily::Proportional
    };
    let font = egui::FontId::new(font_size, family);

    let color = if kind == CellKind::Error && st.font_color.is_none() {
        egui::Color32::from_rgb(207, 34, 46)
    } else if let Some(rgb) = st.font_color {
        egui::Color32::from_rgb(rgb[0], rgb[1], rgb[2])
    } else {
        WPS_TEXT
    };

    let eff_h = match st.h_align {
        HAlign::General => match kind {
            CellKind::Number => HAlign::Right,
            CellKind::Bool | CellKind::Date | CellKind::Error => HAlign::Center,
            _ => HAlign::Left,
        },
        other => other,
    };

    if st.wrap_text || text.contains('\n') {
        let wrap_w = (rect.width() - pad * 2.0).max(16.0);
        let galley = clipped.layout(text.to_string(), font, color, wrap_w);
        let gx = match eff_h {
            HAlign::Left | HAlign::General => rect.left() + pad,
            HAlign::Center => rect.center().x - galley.rect.width() * 0.5,
            HAlign::Right => rect.right() - pad - galley.rect.width(),
        };
        let gy = match st.v_align {
            VAlign::Top => rect.top() + 2.0 * zoom,
            VAlign::Center => rect.center().y - galley.rect.height() * 0.5,
            VAlign::Bottom => rect.bottom() - galley.rect.height() - 2.0 * zoom,
        };
        clipped.galley(egui::pos2(gx, gy), galley.clone(), color);
        if st.underline {
            let y = gy + galley.rect.height() - 1.0 * zoom;
            clipped.line_segment(
                [egui::pos2(gx, y), egui::pos2(gx + galley.rect.width(), y)],
                egui::Stroke::new((1.0 * zoom).max(0.7), color),
            );
        }
        if st.strikeout {
            let y = gy + galley.rect.height() * 0.5;
            clipped.line_segment(
                [egui::pos2(gx, y), egui::pos2(gx + galley.rect.width(), y)],
                egui::Stroke::new((1.0 * zoom).max(0.7), color),
            );
        }
        return;
    }

    let x = match eff_h {
        HAlign::Left | HAlign::General => rect.left() + pad,
        HAlign::Center => rect.center().x,
        HAlign::Right => rect.right() - pad,
    };
    let y = match st.v_align {
        VAlign::Top => rect.top() + 2.0 * zoom,
        VAlign::Center => rect.center().y,
        VAlign::Bottom => rect.bottom() - 2.0 * zoom,
    };
    let align = match (eff_h, st.v_align) {
        (HAlign::Left | HAlign::General, VAlign::Top) => egui::Align2::LEFT_TOP,
        (HAlign::Left | HAlign::General, VAlign::Center) => egui::Align2::LEFT_CENTER,
        (HAlign::Left | HAlign::General, VAlign::Bottom) => egui::Align2::LEFT_BOTTOM,
        (HAlign::Center, VAlign::Top) => egui::Align2::CENTER_TOP,
        (HAlign::Center, VAlign::Center) => egui::Align2::CENTER_CENTER,
        (HAlign::Center, VAlign::Bottom) => egui::Align2::CENTER_BOTTOM,
        (HAlign::Right, VAlign::Top) => egui::Align2::RIGHT_TOP,
        (HAlign::Right, VAlign::Center) => egui::Align2::RIGHT_CENTER,
        (HAlign::Right, VAlign::Bottom) => egui::Align2::RIGHT_BOTTOM,
    };

    let text_rect = clipped.text(egui::pos2(x, y), align, text, font, color);
    if st.underline {
        let underline_y = text_rect.bottom() - 1.0 * zoom;
        clipped.line_segment(
            [egui::pos2(text_rect.left(), underline_y), egui::pos2(text_rect.right(), underline_y)],
            egui::Stroke::new((1.0 * zoom).max(0.7), color),
        );
    }
    if st.strikeout {
        let strike_y = text_rect.center().y;
        clipped.line_segment(
            [egui::pos2(text_rect.left(), strike_y), egui::pos2(text_rect.right(), strike_y)],
            egui::Stroke::new((1.0 * zoom).max(0.7), color),
        );
    }
}

fn edge_stroke(edge: BorderEdge) -> Option<(egui::Stroke, BorderStyle)> {
    if edge.style == BorderStyle::None {
        return None;
    }
    let width = match edge.style {
        BorderStyle::None => 0.0,
        BorderStyle::Hair => 0.5,
        BorderStyle::Thin | BorderStyle::Dashed | BorderStyle::Dotted
        | BorderStyle::DashDot | BorderStyle::DashDotDot => 1.0,
        BorderStyle::Medium | BorderStyle::MediumDashed | BorderStyle::MediumDashDot
        | BorderStyle::MediumDashDotDot | BorderStyle::SlantDashDot => 1.8,
        BorderStyle::Thick => 2.6,
        BorderStyle::Double => 1.0,
    };
    let color = edge
        .color
        .map(|c| egui::Color32::from_rgb(c[0], c[1], c[2]))
        .unwrap_or(egui::Color32::from_rgb(60, 66, 74));
    Some((egui::Stroke::new(width, color), edge.style))
}

fn draw_edge_line(painter: &egui::Painter, p1: egui::Pos2, p2: egui::Pos2, edge: BorderEdge) {
    let Some((stroke, style)) = edge_stroke(edge) else {
        return;
    };
    match style {
        BorderStyle::Dashed | BorderStyle::MediumDashed => {
            painter.add(egui::Shape::dashed_line(&[p1, p2], stroke, 4.0, 3.0));
        }
        BorderStyle::Dotted | BorderStyle::Hair => {
            painter.add(egui::Shape::dashed_line(&[p1, p2], stroke, 1.5, 2.0));
        }
        BorderStyle::DashDot | BorderStyle::MediumDashDot | BorderStyle::SlantDashDot => {
            painter.add(egui::Shape::dashed_line(&[p1, p2], stroke, 4.0, 2.0));
        }
        BorderStyle::DashDotDot | BorderStyle::MediumDashDotDot => {
            painter.add(egui::Shape::dashed_line(&[p1, p2], stroke, 4.0, 1.5));
        }
        BorderStyle::Double => {
            painter.line_segment([p1, p2], stroke);
            let off = if (p1.x - p2.x).abs() < 0.5 {
                egui::vec2(2.0, 0.0)
            } else {
                egui::vec2(0.0, 2.0)
            };
            painter.line_segment([p1 + off, p2 + off], stroke);
        }
        _ => {
            painter.line_segment([p1, p2], stroke);
        }
    }
}

fn paint_merged_cell_borders(
    painter: &egui::Painter,
    sheet: &SheetData,
    r0: usize,
    c0: usize,
    r1: usize,
    c1: usize,
    col_x: &[f32],
    row_y: &[f32],
    origin_x: f32,
    origin_y: f32,
) {
    if col_x.len() < 2 || row_y.len() < 2 {
        return;
    }
    // Excel/WPS 通常把合并区域的边框分配给边缘单元格，而不是集中在左上角。
    // 按每一段边缘分别读取样式，避免边框颜色、线型或粗细丢失。
    for c in c0..=c1 {
        if c + 1 >= col_x.len() {
            continue;
        }
        let x0 = origin_x + col_x[c];
        let x1 = origin_x + col_x[c + 1];
        let top_style = sheet
            .rows
            .get(r0)
            .and_then(|row| row.get(c))
            .map(|cell| sheet.style_of(cell.style_idx))
            .unwrap_or(&sheet.styles[0]);
        let top_y = origin_y + row_y[r0.min(row_y.len() - 1)];
        draw_edge_line(painter, egui::pos2(x0, top_y), egui::pos2(x1, top_y), top_style.border_top);

        let bottom_style = sheet
            .rows
            .get(r1)
            .and_then(|row| row.get(c))
            .map(|cell| sheet.style_of(cell.style_idx))
            .unwrap_or(&sheet.styles[0]);
        let bottom_y = origin_y + row_y[(r1 + 1).min(row_y.len() - 1)];
        draw_edge_line(
            painter,
            egui::pos2(x0, bottom_y),
            egui::pos2(x1, bottom_y),
            bottom_style.border_bottom,
        );
    }

    for r in r0..=r1 {
        if r + 1 >= row_y.len() {
            continue;
        }
        let y0 = origin_y + row_y[r];
        let y1 = origin_y + row_y[r + 1];
        let left_style = sheet
            .rows
            .get(r)
            .and_then(|row| row.get(c0))
            .map(|cell| sheet.style_of(cell.style_idx))
            .unwrap_or(&sheet.styles[0]);
        let left_x = origin_x + col_x[c0.min(col_x.len() - 1)];
        draw_edge_line(
            painter,
            egui::pos2(left_x, y0),
            egui::pos2(left_x, y1),
            left_style.border_left,
        );

        let right_style = sheet
            .rows
            .get(r)
            .and_then(|row| row.get(c1))
            .map(|cell| sheet.style_of(cell.style_idx))
            .unwrap_or(&sheet.styles[0]);
        let right_x = origin_x + col_x[(c1 + 1).min(col_x.len() - 1)];
        draw_edge_line(
            painter,
            egui::pos2(right_x, y0),
            egui::pos2(right_x, y1),
            right_style.border_right,
        );
    }
}

fn paint_cell_borders(painter: &egui::Painter, rect: egui::Rect, st: &CellStyle) {
    draw_edge_line(painter, rect.left_top(), rect.right_top(), st.border_top);
    draw_edge_line(
        painter,
        rect.left_bottom(),
        rect.right_bottom(),
        st.border_bottom,
    );
    draw_edge_line(painter, rect.left_top(), rect.left_bottom(), st.border_left);
    draw_edge_line(
        painter,
        rect.right_top(),
        rect.right_bottom(),
        st.border_right,
    );
}


#[cfg(test)]
mod inline_editor_geometry_tests {
    use super::expanded_inline_editor_rect;
    use eframe::egui::{pos2, vec2, Rect};

    #[test]
    fn long_cell_editor_expands_and_stays_inside_viewport() {
        let viewport = Rect::from_min_size(pos2(100.0, 80.0), vec2(900.0, 600.0));
        let cell = Rect::from_min_size(pos2(250.0, 180.0), vec2(64.0, 22.0));
        let editor = expanded_inline_editor_rect(cell, viewport);

        assert!(editor.width() >= 420.0);
        assert!(editor.height() >= 30.0);
        assert!(viewport.contains(editor.min));
        assert!(viewport.contains(editor.max));
        assert_eq!(editor.left(), cell.left());
        assert_eq!(editor.top(), cell.top());
    }

    #[test]
    fn long_cell_editor_shifts_left_near_right_edge() {
        let viewport = Rect::from_min_size(pos2(100.0, 80.0), vec2(700.0, 500.0));
        let cell = Rect::from_min_size(pos2(760.0, 200.0), vec2(60.0, 22.0));
        let editor = expanded_inline_editor_rect(cell, viewport);

        assert!(viewport.contains(editor.min));
        assert!(viewport.contains(editor.max));
        assert_eq!(editor.right(), viewport.right());
    }

    #[test]
    fn editor_uses_full_width_when_viewport_is_narrow() {
        let viewport = Rect::from_min_size(pos2(10.0, 20.0), vec2(280.0, 180.0));
        let cell = Rect::from_min_size(pos2(30.0, 40.0), vec2(55.0, 20.0));
        let editor = expanded_inline_editor_rect(cell, viewport);

        assert_eq!(editor.width(), viewport.width());
        assert!(viewport.contains(editor.min));
        assert!(viewport.contains(editor.max));
    }
}
