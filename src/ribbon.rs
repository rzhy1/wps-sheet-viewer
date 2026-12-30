use crate::model::{CellKind, HAlign, NumFormatMode, RibbonTab, VAlign};
use crate::theme::{
    col_to_excel_name, format_with_commas, parse_excel_coord, WPS_GREEN, WPS_GREEN_DARK,
    WPS_GRID_LINE, WPS_TAB_BAR_BG, WPS_TEXT, WPS_TEXT_MUTED, WPS_TOP_BG,
};
use crate::ViewerApp;
use eframe::egui;

impl ViewerApp {
    pub fn draw_top_bars(&mut self, ui: &mut egui::Ui) {
        // 1. WPS 品牌翠绿顶栏 + Ribbon 选项卡
        egui::Panel::top("wps_brand_bar")
            .frame(
                egui::Frame::default()
                    .fill(WPS_GREEN)
                    .inner_margin(egui::Margin::symmetric(12, 5))
                    .stroke(egui::Stroke::NONE),
            )
            .show(ui, |ui| {
                ui.horizontal(|ui| {
                    ui.label(
                        egui::RichText::new("⊞ WPS 表格")
                            .color(egui::Color32::WHITE)
                            .strong()
                            .size(14.0),
                    );
                    ui.add_space(12.0);

                    let tabs = [
                        (RibbonTab::File, "文件"),
                        (RibbonTab::Home, "开始"),
                        (RibbonTab::View, "视图"),
                        (RibbonTab::Data, "数据"),
                    ];
                    for (tab, label) in tabs {
                        let active = self.ribbon_tab == tab && !self.ribbon_collapsed;
                        let bg = if active {
                            WPS_TOP_BG
                        } else {
                            egui::Color32::TRANSPARENT
                        };
                        let fg = if active {
                            WPS_GREEN_DARK
                        } else {
                            egui::Color32::WHITE
                        };
                        let resp = ui.add(
                            egui::Button::new(egui::RichText::new(label).color(fg).size(12.5))
                                .fill(bg)
                                .stroke(egui::Stroke::NONE)
                                .corner_radius(egui::CornerRadius::same(3)),
                        );
                        if resp.clicked() {
                            if self.ribbon_tab == tab {
                                self.ribbon_collapsed = !self.ribbon_collapsed;
                            } else {
                                self.ribbon_tab = tab;
                                self.ribbon_collapsed = false;
                            }
                        }
                    }

                    if let Some(wb) = &self.workbook {
                        ui.add_space(10.0);
                        let title = if self.is_dirty {
                            format!("{} *", wb.file_name)
                        } else {
                            wb.file_name.clone()
                        };
                        egui::Frame::default()
                            .fill(egui::Color32::from_rgba_unmultiplied(255, 255, 255, 38))
                            .corner_radius(egui::CornerRadius::same(4))
                            .inner_margin(egui::Margin::symmetric(8, 2))
                            .show(ui, |ui| {
                                ui.label(
                                    egui::RichText::new(format!(
                                        "{}  [{}]",
                                        title,
                                        wb.source_format.display_name()
                                    ))
                                    .color(egui::Color32::WHITE)
                                    .size(12.0),
                                );
                            });
                    }

                    ui.with_layout(egui::Layout::right_to_left(egui::Align::Center), |ui| {
                        let toggle_txt = if self.ribbon_collapsed {
                            "▾ 展开功能区"
                        } else {
                            "▴ 收起"
                        };
                        if ui
                            .add(
                                egui::Button::new(
                                    egui::RichText::new(toggle_txt)
                                        .color(egui::Color32::WHITE)
                                        .size(11.5),
                                )
                                .fill(egui::Color32::TRANSPARENT)
                                .stroke(egui::Stroke::NONE),
                            )
                            .clicked()
                        {
                            self.ribbon_collapsed = !self.ribbon_collapsed;
                        }
                    });
                });
            });

        // 2. Ribbon 功能区
        if !self.ribbon_collapsed {
            egui::Panel::top("wps_ribbon_body")
                .frame(
                    egui::Frame::default()
                        .fill(WPS_TOP_BG)
                        .inner_margin(egui::Margin::symmetric(10, 5))
                        .stroke(egui::Stroke::new(
                            1.0,
                            egui::Color32::from_rgb(226, 229, 234),
                        )),
                )
                .show(ui, |ui| {
                    let has_wb = self.workbook.is_some();
                    let active_col = self.focus_cell().map(|(_, c)| c).unwrap_or(0);
                    let active_style = self.workbook.as_ref().and_then(|wb| {
                        let (row, col) = self.focus_cell()?;
                        let sheet = wb.sheets.get(self.active_sheet)?;
                        let cell = sheet.rows.get(row)?.get(col)?;
                        Some(sheet.style_of(cell.style_idx).clone())
                    });
                    let active_bold = active_style.as_ref().is_some_and(|style| style.bold);
                    let active_italic = active_style.as_ref().is_some_and(|style| style.italic);
                    let active_wrap = active_style.as_ref().is_some_and(|style| style.wrap_text);
                    let active_h_align = active_style.as_ref().map(|style| style.h_align).unwrap_or_default();
                    let active_v_align = active_style.as_ref().map(|style| style.v_align).unwrap_or_default();
                    let mut picked_font_color = None;
                    let mut picked_bg_color = None;
                    let mut picked_bold = None;
                    let mut picked_italic = None;
                    let mut picked_wrap = None;
                    let mut picked_h_align = None;
                    let mut picked_v_align = None;
                    let mut picked_border_mode = None;

                    ui.horizontal(|ui| match self.ribbon_tab {
                        RibbonTab::File => {
                            if ui.button("📂 打开表格").clicked() {
                                self.pick_and_open();
                            }
                            if ui
                                .add_enabled(has_wb, egui::Button::new("💾 保存 (Ctrl+S)"))
                                .clicked()
                            {
                                self.trigger_save_current();
                            }
                            if ui
                                .add_enabled(has_wb, egui::Button::new("📑 另存为 .xlsx"))
                                .clicked()
                            {
                                self.save_as_xlsx();
                            }
                            if ui
                                .add_enabled(has_wb, egui::Button::new("导出 CSV"))
                                .clicked()
                            {
                                self.export_current_sheet_csv();
                            }
                            if ui
                                .add_enabled(
                                    self.current_path.is_some(),
                                    egui::Button::new("🔄 刷新"),
                                )
                                .clicked()
                            {
                                if let Some(p) = self.current_path.clone() {
                                    self.start_async_open(p);
                                }
                            }
                            if !self.recent_files.is_empty() {
                                ui.separator();
                                ui.label(
                                    egui::RichText::new("最近:")
                                        .color(WPS_TEXT_MUTED)
                                        .size(12.0),
                                );
                                let recents = self.recent_files.clone();
                                for p in recents.into_iter().take(3) {
                                    let name = p
                                        .file_name()
                                        .map(|s| s.to_string_lossy().to_string())
                                        .unwrap_or_default();
                                    if ui.button(name).clicked() {
                                        self.start_async_open(p);
                                    }
                                }
                            }
                        }

                        RibbonTab::Home => {
                            if ui.button("📂 打开").clicked() {
                                self.pick_and_open();
                            }
                            if ui
                                .add_enabled(
                                    !self.undo_stack.is_empty(),
                                    egui::Button::new("↶ 撤销"),
                                )
                                .clicked()
                            {
                                self.perform_undo();
                            }
                            if ui
                                .add_enabled(
                                    !self.redo_stack.is_empty(),
                                    egui::Button::new("↷ 重做"),
                                )
                                .clicked()
                            {
                                self.perform_redo();
                            }
                            ui.separator();
                            if ui
                                .add_enabled(has_wb, egui::Button::new("📋 复制"))
                                .clicked()
                            {
                                self.copy_selection_to_clipboard(ui.ctx());
                            }
                            if ui
                                .add_enabled(has_wb, egui::Button::new("🔍 查找替换"))
                                .clicked()
                            {
                                self.show_find_bar = !self.show_find_bar;
                                self.focus_find_input = self.show_find_bar;
                            }
                            ui.separator();
                            if ui
                                .add_enabled(has_wb, egui::Button::new("↑ 升序"))
                                .clicked()
                            {
                                self.sort_by_column(active_col, true);
                            }
                            if ui
                                .add_enabled(has_wb, egui::Button::new("↓ 降序"))
                                .clicked()
                            {
                                self.sort_by_column(active_col, false);
                            }
                            let can_restore = self
                                .sheet_layouts
                                .get(self.active_sheet)
                                .is_some_and(|l| l.original_rows_backup.is_some());
                            if ui
                                .add_enabled(can_restore, egui::Button::new("↺ 恢复原序"))
                                .clicked()
                            {
                                self.restore_original_order();
                            }
                            ui.separator();
                            if ui
                                .add_enabled(has_wb, egui::Button::new("↔ 自适应列宽"))
                                .clicked()
                            {
                                self.autofit_all_columns();
                            }

                            ui.separator();
                            // 采用常用固定色板，避免原生颜色编辑器展开大量不常用颜色。
                            const COMMON_PALETTE: [(&str, egui::Color32); 10] = [
                                ("深红", egui::Color32::from_rgb(156, 0, 6)),
                                ("红色", egui::Color32::from_rgb(255, 0, 0)),
                                ("橙色", egui::Color32::from_rgb(255, 153, 0)),
                                ("黄色", egui::Color32::from_rgb(255, 255, 0)),
                                ("浅绿", egui::Color32::from_rgb(169, 208, 142)),
                                ("绿色", egui::Color32::from_rgb(0, 176, 80)),
                                ("浅蓝", egui::Color32::from_rgb(155, 194, 230)),
                                ("蓝色", egui::Color32::from_rgb(0, 112, 192)),
                                ("深蓝", egui::Color32::from_rgb(31, 78, 121)),
                                ("紫色", egui::Color32::from_rgb(112, 48, 160)),
                            ];
                            ui.add_enabled_ui(has_wb, |ui| {
                                ui.menu_button("A 字体颜色", |ui| {
                                    ui.horizontal_wrapped(|ui| {
                                        for (label, color) in COMMON_PALETTE {
                                            let response = ui
                                                .add_sized(egui::vec2(22.0, 22.0), egui::Button::new(" ").fill(color))
                                                .on_hover_text(label);
                                            if response.clicked() {
                                                picked_font_color = Some([color.r(), color.g(), color.b()]);
                                                ui.close();
                                            }
                                        }
                                    });
                                });
                                ui.menu_button("▰ 填充颜色", |ui| {
                                    ui.horizontal_wrapped(|ui| {
                                        for (label, color) in COMMON_PALETTE {
                                            let response = ui
                                                .add_sized(egui::vec2(22.0, 22.0), egui::Button::new(" ").fill(color))
                                                .on_hover_text(label);
                                            if response.clicked() {
                                                picked_bg_color = Some([color.r(), color.g(), color.b()]);
                                                ui.close();
                                            }
                                        }
                                    });
                                });
                            });
                            if ui.add_enabled(
                                has_wb,
                                egui::Button::new(egui::RichText::new("B").strong()).selected(active_bold),
                            ).clicked() {
                                picked_bold = Some(!active_bold);
                            }
                            if ui.add_enabled(
                                has_wb,
                                egui::Button::new(egui::RichText::new("I").italics()).selected(active_italic),
                            ).clicked() {
                                picked_italic = Some(!active_italic);
                            }
                            if ui.add_enabled(has_wb, egui::Button::new("自动换行").selected(active_wrap)).clicked() {
                                picked_wrap = Some(!active_wrap);
                            }
                            ui.add_enabled_ui(has_wb, |ui| {
                                ui.menu_button("对齐", |ui| {
                                    for (label, align) in [
                                        ("左对齐", HAlign::Left),
                                        ("居中", HAlign::Center),
                                        ("右对齐", HAlign::Right),
                                        ("常规", HAlign::General),
                                    ] {
                                        if ui.selectable_label(active_h_align == align, label).clicked() {
                                            picked_h_align = Some(align);
                                            ui.close();
                                        }
                                    }
                                    ui.separator();
                                    for (label, align) in [
                                        ("顶端对齐", VAlign::Top),
                                        ("垂直居中", VAlign::Center),
                                        ("底端对齐", VAlign::Bottom),
                                    ] {
                                        if ui.selectable_label(active_v_align == align, label).clicked() {
                                            picked_v_align = Some(align);
                                            ui.close();
                                        }
                                    }
                                });
                                ui.menu_button("边框", |ui| {
                                    for (label, mode) in [
                                        ("外边框", 0u8),
                                        ("所有边框", 1u8),
                                        ("底部边框", 2u8),
                                        ("清除边框", 3u8),
                                    ] {
                                        if ui.button(label).clicked() {
                                            picked_border_mode = Some(mode);
                                            ui.close();
                                        }
                                    }
                                });
                            });
                            let cur_fmt = self
                                .focus_cell()
                                .and_then(|(r, c)| self.workbook.as_ref()?.sheets.get(self.active_sheet)?.rows.get(r)?.get(c))
                                .and_then(|cell| self.workbook.as_ref()?.sheets.get(self.active_sheet)?.style_of(cell.style_idx).num_fmt.as_deref())
                                .map(|code| {
                                    if code == "0.00%" {
                                        NumFormatMode::Percent
                                    } else {
                                        NumFormatMode::Auto
                                    }
                                })
                                .unwrap_or(NumFormatMode::Auto);
                            let mut set_fmt: Option<NumFormatMode> = None;
                            let mut toggle_percent = false;
                            let mut increase_decimal_places = false;
                            let mut decrease_decimal_places = false;
                            if ui
                                .add_enabled(
                                    has_wb,
                                    egui::Button::new("常规")
                                        .selected(cur_fmt == NumFormatMode::Auto),
                                )
                                .clicked()
                            {
                                set_fmt = Some(NumFormatMode::Auto);
                            }
                            if ui
                                .add_enabled(has_wb, egui::Button::new("← .0"))
                                .on_hover_text("增加小数位数")
                                .clicked()
                            {
                                increase_decimal_places = true;
                            }
                            if ui
                                .add_enabled(has_wb, egui::Button::new(".0 →"))
                                .on_hover_text("减少小数位数")
                                .clicked()
                            {
                                decrease_decimal_places = true;
                            }
                            if ui
                                .add_enabled(
                                    has_wb,
                                    egui::Button::new("%")
                                        .selected(cur_fmt == NumFormatMode::Percent),
                                )
                                .on_hover_text("切换百分比格式")
                                .clicked()
                            {
                                toggle_percent = true;
                            }
                            if let Some(fmt) = set_fmt {
                                self.apply_selection_number_format(fmt);
                            }
                            if toggle_percent {
                                self.toggle_selection_percent_format();
                            }
                            if increase_decimal_places {
                                self.adjust_selection_decimal_places(true);
                            } else if decrease_decimal_places {
                                self.adjust_selection_decimal_places(false);
                            }
                        }

                        RibbonTab::View => {
                            if ui
                                .add_enabled(has_wb, egui::Button::new("❄ 冻结首行"))
                                .clicked()
                            {
                                if let Some(l) = self.sheet_layouts.get_mut(self.active_sheet) {
                                    l.freeze_rows = 1;
                                    l.freeze_cols = 0;
                                    self.status_toast = Some("已冻结首行".to_string());
                                }
                            }
                            if ui
                                .add_enabled(has_wb, egui::Button::new("❄ 冻结首列"))
                                .clicked()
                            {
                                if let Some(l) = self.sheet_layouts.get_mut(self.active_sheet) {
                                    l.freeze_rows = 0;
                                    l.freeze_cols = 1;
                                    self.status_toast = Some("已冻结首列".to_string());
                                }
                            }
                            if ui
                                .add_enabled(has_wb, egui::Button::new("❄ 冻结至当前格"))
                                .clicked()
                            {
                                if let Some((r, c)) = self.focus_cell() {
                                    if let Some(l) = self.sheet_layouts.get_mut(self.active_sheet) {
                                        l.freeze_rows = r;
                                        l.freeze_cols = c;
                                        self.status_toast =
                                            Some(format!("已冻结前 {r} 行、前 {c} 列"));
                                    }
                                }
                            }
                            let is_frozen = self
                                .sheet_layouts
                                .get(self.active_sheet)
                                .is_some_and(|l| l.freeze_rows > 0 || l.freeze_cols > 0);
                            if ui
                                .add_enabled(is_frozen, egui::Button::new("取消冻结"))
                                .clicked()
                            {
                                if let Some(l) = self.sheet_layouts.get_mut(self.active_sheet) {
                                    l.freeze_rows = 0;
                                    l.freeze_cols = 0;
                                    self.status_toast = Some("已取消冻结窗格".to_string());
                                }
                            }
                            ui.separator();
                            ui.checkbox(&mut self.show_gridlines, "网格线");
                            ui.checkbox(&mut self.show_formulas, "显示公式");
                            ui.separator();
                            if ui.button("重置列宽").clicked() {
                                self.reset_all_sizes();
                            }
                            if ui.button("100% 缩放").clicked() {
                                self.zoom = 1.0;
                            }
                        }

                        RibbonTab::Data => {
                            if ui
                                .add_enabled(has_wb, egui::Button::new("▽ 按列筛选"))
                                .clicked()
                            {
                                self.open_column_filter_modal(active_col);
                            }
                            if ui
                                .add_enabled(has_wb, egui::Button::new("筛选当前格值"))
                                .clicked()
                            {
                                if let Some((r, c)) = self.focus_cell() {
                                    self.filter_by_cell_value(r, c);
                                }
                            }
                            let has_filters = self
                                .sheet_layouts
                                .get(self.active_sheet)
                                .is_some_and(|l| !l.col_filters.is_empty())
                                || self.filter_only_matching;
                            if ui
                                .add_enabled(has_filters, egui::Button::new("清除全部筛选"))
                                .clicked()
                            {
                                self.clear_all_filters();
                            }
                            ui.separator();
                            ui.checkbox(&mut self.sort_has_header, "数据包含首行标题");
                            ui.separator();
                            if ui
                                .add_enabled(has_wb, egui::Button::new("隐藏当前列"))
                                .clicked()
                            {
                                if let Some(l) = self.sheet_layouts.get_mut(self.active_sheet) {
                                    l.hidden_cols.insert(active_col);
                                }
                            }
                            let has_hidden = self
                                .sheet_layouts
                                .get(self.active_sheet)
                                .is_some_and(|l| !l.hidden_cols.is_empty());
                            if ui
                                .add_enabled(has_hidden, egui::Button::new("取消隐藏全部列"))
                                .clicked()
                            {
                                if let Some(l) = self.sheet_layouts.get_mut(self.active_sheet) {
                                    l.hidden_cols.clear();
                                }
                            }
                        }
                    });
                    if picked_font_color.is_some() || picked_bg_color.is_some() {
                        self.apply_selection_colors(picked_font_color, picked_bg_color);
                    }
                    if picked_bold.is_some()
                        || picked_italic.is_some()
                        || picked_wrap.is_some()
                        || picked_h_align.is_some()
                        || picked_v_align.is_some()
                    {
                        self.apply_selection_format(
                            picked_bold,
                            picked_italic,
                            picked_wrap,
                            picked_h_align,
                            picked_v_align,
                        );
                    }
                    if let Some(mode) = picked_border_mode {
                        self.apply_selection_border_mode(mode);
                    }
                });
        }

        // 3. 名称框 + 可编辑 fx 公式栏
        egui::Panel::top("wps_formula_bar")
            .frame(
                egui::Frame::default()
                    .fill(egui::Color32::WHITE)
                    .inner_margin(egui::Margin::symmetric(8, 4))
                    .stroke(egui::Stroke::new(1.0, WPS_GRID_LINE)),
            )
            .show(ui, |ui| {
                ui.horizontal(|ui| {
                    let name_resp = ui.add(
                        egui::TextEdit::singleline(&mut self.name_box_text)
                            .desired_width(82.0)
                            .align(egui::Align2::CENTER_CENTER)
                            .hint_text("A1"),
                    );
                    let name_enter_pressed = ui.input(|i| i.key_pressed(egui::Key::Enter));
                    if name_enter_pressed && (name_resp.has_focus() || name_resp.lost_focus()) {
                        if let Some((r, c)) = parse_excel_coord(&self.name_box_text) {
                            self.select_single_cell(Some((r, c)), true);
                        } else {
                            self.update_name_box_for_selection();
                        }
                    }

                    ui.separator();
                    ui.label(
                        egui::RichText::new("fx")
                            .italics()
                            .strong()
                            .color(WPS_TEXT_MUTED)
                            .size(13.5),
                    );
                    ui.separator();

                    let has_focus = self.workbook.is_some() && self.focus_cell().is_some();
                    let fx_resp = ui.add_enabled(
                        has_focus,
                        egui::TextEdit::singleline(&mut self.formula_bar_text)
                            .desired_width(f32::INFINITY)
                            .hint_text("可在此输入内容或 =SUM(B2:B10) 公式后按回车生效")
                            .frame(egui::Frame::NONE),
                    );
                    if fx_resp.gained_focus() {
                        self.formula_bar_edit_cell = self
                            .focus_cell()
                            .map(|(r, c)| (self.active_sheet, r, c));
                    }
                    // egui 单行输入框在 Enter 时的失焦行为会随焦点转移路径变化；
                    // 同时检查“仍持有焦点”和“本帧刚失焦”，避免 Enter 被漏掉。
                    let enter_pressed = ui.input(|i| i.key_pressed(egui::Key::Enter));
                    let escape_pressed = ui.input(|i| i.key_pressed(egui::Key::Escape));
                    if escape_pressed && (fx_resp.has_focus() || fx_resp.lost_focus()) {
                        self.formula_bar_edit_cell = None;
                        self.sync_formula_bar_from_focus();
                        fx_resp.surrender_focus();
                    } else if enter_pressed && (fx_resp.has_focus() || fx_resp.lost_focus()) {
                        self.commit_formula_bar(true);
                    } else if fx_resp.lost_focus() {
                        // 公式栏编辑后切换到网格或其他控件，也应提交当前单元格，
                        // 避免输入内容被下一次选区同步直接覆盖。
                        self.commit_formula_bar(false);
                    }
                });
            });

        // 4. 查找与替换栏（Ctrl+F / Ctrl+H）
        if self.show_find_bar {
            self.refresh_find_matches_if_ready();
            egui::Panel::top("wps_find_bar")
                .frame(
                    egui::Frame::default()
                        .fill(egui::Color32::from_rgb(252, 253, 255))
                        .inner_margin(egui::Margin::symmetric(10, 4))
                        .stroke(egui::Stroke::new(1.0, WPS_GRID_LINE)),
                )
                .show(ui, |ui| {
                    ui.horizontal_wrapped(|ui| {
                        ui.label("查找:");
                        let resp = ui.add(
                            egui::TextEdit::singleline(&mut self.search_query)
                                .hint_text("输入关键字...")
                                .desired_width(170.0),
                        );
                        if resp.changed() {
                            self.mark_search_dirty();
                        }
                        if self.focus_find_input {
                            resp.request_focus();
                            self.focus_find_input = false;
                        }
                        if resp.has_focus() && ui.input(|i| i.key_pressed(egui::Key::Enter)) {
                            self.jump_find(true);
                        }

                        if ui.button("⬆ 上一个").clicked() {
                            self.jump_find(false);
                        }
                        if ui.button("⬇ 下一个").clicked() {
                            self.jump_find(true);
                        }

                        if !self.search_query.trim().is_empty() {
                            let info = if self.find_matches.is_empty() {
                                "0 匹配".to_string()
                            } else {
                                format!(
                                    "{}/{}",
                                    (self.find_cursor + 1).min(self.find_matches.len()),
                                    self.find_matches.len()
                                )
                            };
                            ui.label(egui::RichText::new(info).color(WPS_GREEN_DARK).size(12.0));
                        }

                        ui.separator();
                        ui.label("替换为:");
                        ui.add(
                            egui::TextEdit::singleline(&mut self.replace_query)
                                .hint_text("新内容...")
                                .desired_width(130.0),
                        );
                        if ui.button("替换").clicked() {
                            self.replace_current_match();
                        }
                        if ui.button("全部替换").clicked() {
                            self.replace_all_matches();
                        }

                        ui.separator();
                        if ui
                            .checkbox(&mut self.filter_only_matching, "仅看匹配行")
                            .changed()
                        {
                            self.mark_search_dirty();
                        }

                        ui.with_layout(egui::Layout::right_to_left(egui::Align::Center), |ui| {
                            if ui.small_button("✕ 关闭").clicked() {
                                self.show_find_bar = false;
                            }
                        });
                    });
                });
        }
    }

    pub fn draw_bottom_bars(&mut self, ui: &mut egui::Ui) {
        let stats = self.compute_selection_stats();

        egui::Panel::bottom("wps_status_bar")
            .frame(
                egui::Frame::default()
                    .fill(WPS_TOP_BG)
                    .inner_margin(egui::Margin::symmetric(10, 3))
                    .stroke(egui::Stroke::new(1.0, WPS_GRID_LINE)),
            )
            .show(ui, |ui| {
                ui.horizontal(|ui| {
                    ui.label(egui::RichText::new("●").color(WPS_GREEN).size(10.0));
                    ui.label(egui::RichText::new("就绪").color(WPS_TEXT_MUTED).size(11.5));

                    if let Some(toast) = &self.status_toast {
                        ui.separator();
                        ui.label(egui::RichText::new(toast).color(WPS_GREEN_DARK).size(11.5));
                    }

                    ui.with_layout(egui::Layout::right_to_left(egui::Align::Center), |ui| {
                        if ui.small_button("+").clicked() {
                            self.zoom = (self.zoom + 0.1).min(1.8);
                        }
                        ui.label(
                            egui::RichText::new(format!("{:.0}%", self.zoom * 100.0))
                                .color(WPS_TEXT_MUTED)
                                .size(11.5),
                        );
                        if ui.small_button("−").clicked() {
                            self.zoom = (self.zoom - 0.1).max(0.6);
                        }

                        if let Some(wb) = &self.workbook {
							ui.add_space(10.0);
							let title = if self.is_dirty {
								format!("{} *", wb.file_name)
							} else {
								wb.file_name.clone()
							};
							egui::Frame::default()
								.fill(egui::Color32::from_rgba_unmultiplied(255, 255, 255, 38))
								.corner_radius(egui::CornerRadius::same(4))
								.inner_margin(egui::Margin::symmetric(8, 2))
								.show(ui, |ui| {
									ui.label(
										egui::RichText::new(format!(
											"{}  [{}]",
											title,
											wb.source_format.display_name()
										))
										.color(egui::Color32::WHITE)
										.size(12.0),
									);
								});
						}

                        if let Some(st) = stats {
                            ui.separator();
                            let fmt_n = |v: f64| {
                                format_with_commas(
                                    format!("{v:.4}").trim_end_matches('0').trim_end_matches('.'),
                                )
                            };
                            let stat_str = if st.numeric_count > 0 {
                                format!(
                                    "平均值: {:.2}   计数: {}   数值: {}   最小: {}   最大: {}   求和: {}",
                                    st.avg,
                                    st.count,
                                    st.numeric_count,
                                    fmt_n(st.min),
                                    fmt_n(st.max),
                                    fmt_n(st.sum),
                                )
                            } else {
                                format!("计数: {}", st.count)
                            };
                            ui.label(egui::RichText::new(stat_str).color(WPS_TEXT).size(11.5));
                        } else if let Some((r, c)) = self.focus_cell() {
                            if let Some(wb) = &self.workbook {
                                if let Some(sheet) = wb.sheets.get(self.active_sheet) {
                                    let kind = sheet
                                        .rows
                                        .get(r)
                                        .and_then(|rw| rw.get(c))
                                        .map(|cell| cell.kind)
                                        .unwrap_or(CellKind::Empty);
                                    let k_str = if sheet.formulas.contains_key(&(r, c)) {
                                        "公式"
                                    } else {
                                        match kind {
                                            CellKind::Empty => "空",
                                            CellKind::Text => "文本",
                                            CellKind::Number => "数值",
                                            CellKind::Bool => "布尔",
                                            CellKind::Date => "日期",
                                            CellKind::Error => "错误",
                                        }
                                    };
                                    ui.separator();
                                    ui.label(
                                        egui::RichText::new(format!("类型: {k_str}"))
                                            .color(WPS_TEXT_MUTED)
                                            .size(11.5),
                                    );
                                }
                            }
                        }
                    });
                });
            });

        let (visible_tabs, hidden_tabs): (Vec<(usize, String)>, Vec<(usize, String)>) = match &self.workbook {
            Some(wb) => (
                wb.sheets.iter().enumerate().filter(|(_, s)| !s.hidden).map(|(i, s)| (i, s.name.clone())).collect(),
                wb.sheets.iter().enumerate().filter(|(_, s)| s.hidden).map(|(i, s)| (i, s.name.clone())).collect(),
            ),
            None => return,
        };

        let mut switch_to: Option<usize> = None;
        let mut rename_request: Option<(usize, String)> = None;
        let current_active = self.active_sheet;
        let visible_count = visible_tabs.len();

        egui::Panel::bottom("wps_sheet_tabs")
            .frame(
                egui::Frame::default()
                    .fill(WPS_TAB_BAR_BG)
                    .inner_margin(egui::Margin::symmetric(8, 0))
                    .stroke(egui::Stroke::new(1.0, WPS_GRID_LINE)),
            )
            .show(ui, |ui| {
                egui::ScrollArea::horizontal()
                    .id_salt("sheet_tabs_scroll")
                    .show(ui, |ui| {
                        ui.horizontal(|ui| {
                            ui.spacing_mut().item_spacing.x = 2.0;
                            for (idx, name) in &visible_tabs {
                                let active = *idx == current_active;
                                let bg = if active { egui::Color32::WHITE } else { egui::Color32::from_rgb(230, 234, 240) };
                                let text_color = if active { WPS_GREEN_DARK } else { WPS_TEXT };
                                let resp = ui.add(
                                    egui::Button::new(egui::RichText::new(name).color(text_color).strong().size(12.0))
                                        .fill(bg)
                                        .corner_radius(egui::CornerRadius::ZERO)
                                        .stroke(egui::Stroke::new(1.0, WPS_GRID_LINE))
                                        .min_size(egui::vec2(64.0, 26.0)),
                                );
                                if active {
                                    let r = resp.rect;
                                    ui.painter().line_segment(
                                        [egui::pos2(r.left() + 1.0, r.bottom() - 1.5), egui::pos2(r.right() - 1.0, r.bottom() - 1.5)],
                                        egui::Stroke::new(2.5, WPS_GREEN),
                                    );
                                }
                                if resp.clicked() && !active { switch_to = Some(*idx); }
                                resp.context_menu(|ui| {
                                    if ui.button("重命名工作表...").clicked() {
                                        rename_request = Some((*idx, name.clone()));
                                        ui.close();
                                    }
                                    if ui.add_enabled(visible_count > 1, egui::Button::new("隐藏工作表")).clicked() {
                                        if let Err(err) = self.hide_sheet(*idx) { self.status_toast = Some(err); }
                                        ui.close();
                                    }
                                    if !hidden_tabs.is_empty() {
                                        ui.separator();
                                        ui.menu_button("取消隐藏工作表", |ui| {
                                            for (hidden_idx, hidden_name) in &hidden_tabs {
                                                if ui.button(hidden_name).clicked() {
                                                    if let Err(err) = self.unhide_sheet(*hidden_idx) { self.status_toast = Some(err); }
                                                    ui.close();
                                                }
                                            }
                                        });
                                    }
                                });
                            }
                            if !hidden_tabs.is_empty() {
                                ui.menu_button("显示隐藏工作表", |ui| {
                                    for (hidden_idx, hidden_name) in &hidden_tabs {
                                        if ui.button(hidden_name).clicked() {
                                            if let Err(err) = self.unhide_sheet(*hidden_idx) { self.status_toast = Some(err); }
                                            ui.close();
                                        }
                                    }
                                });
                            }
                        });
                    });
            });

        if let Some((idx, name)) = rename_request {
            self.rename_sheet_idx = Some(idx);
            self.rename_sheet_text = name;
        }
        if let Some(idx) = switch_to {
            self.commit_edit_cell(false);
            self.active_sheet = idx;
            self.last_find_signature.clear();
            self.filter_modal = None;
            self.select_single_cell(Some((0, 0)), true);
            self.resizing_col = None;
            self.resizing_row = None;
        }

        self.draw_sheet_rename_modal(ui.ctx());
    }

    fn draw_sheet_rename_modal(&mut self, ctx: &egui::Context) {
        let Some(idx) = self.rename_sheet_idx else { return; };
        let mut open = true;
        let mut confirm = false;
        let mut cancel = false;
        egui::Window::new("重命名工作表")
            .open(&mut open)
            .collapsible(false)
            .resizable(false)
            .default_width(320.0)
            .show(ctx, |ui| {
                ui.label("请输入新的工作表名称（最多 31 个字符）：");
                let response = ui.add(egui::TextEdit::singleline(&mut self.rename_sheet_text).desired_width(f32::INFINITY));
                response.request_focus();
                if response.lost_focus() && ui.input(|i| i.key_pressed(egui::Key::Enter)) { confirm = true; }
                ui.horizontal(|ui| {
                    if ui.button("确定").clicked() { confirm = true; }
                    if ui.button("取消").clicked() { cancel = true; }
                });
            });
        if confirm {
            let new_name = self.rename_sheet_text.clone();
            if let Err(err) = self.rename_sheet(idx, &new_name) {
                self.status_toast = Some(err);
            }
        } else if cancel || !open {
            self.rename_sheet_idx = None;
        }
    }

    pub fn draw_empty_welcome(&mut self, ui: &mut egui::Ui) {
        ui.centered_and_justified(|ui| {
            egui::Frame::default()
                .fill(egui::Color32::WHITE)
                .corner_radius(egui::CornerRadius::same(8))
                .stroke(egui::Stroke::new(1.0, WPS_GRID_LINE))
                .inner_margin(egui::Margin::same(32))
                .show(ui, |ui| {
                    ui.vertical_centered(|ui| {
                        ui.label(
                            egui::RichText::new("⊞ WPS 表格查看器")
                                .size(24.0)
                                .strong()
                                .color(WPS_GREEN_DARK),
                        );
                        ui.add_space(10.0);
                        ui.label(
                            egui::RichText::new(
                                "将 .et / .ett / .xlsx / .xls / .ods / .csv 文件拖拽到此窗口",
                            )
                            .size(14.5)
                            .color(WPS_TEXT_MUTED),
                        );
                        ui.add_space(18.0);
                        if ui
                            .add(
                                egui::Button::new(
                                    egui::RichText::new("  📂 选择本地表格文件  ")
                                        .color(egui::Color32::WHITE)
                                        .size(14.0),
                                )
                                .fill(WPS_GREEN)
                                .min_size(egui::vec2(180.0, 36.0)),
                            )
                            .clicked()
                        {
                            self.pick_and_open();
                        }
                    });
                });
        });
    }

    pub fn draw_filter_modal(&mut self, ctx: &egui::Context) {
        let Some(modal) = &mut self.filter_modal else {
            return;
        };
        let col_name = col_to_excel_name(modal.col);
        let mut open = true;
        let mut apply_filter = false;
        let mut clear_col_filter = false;
        let mut cancel_modal = false;

        egui::Window::new(format!("筛选列 {col_name}"))
            .open(&mut open)
            .collapsible(false)
            .resizable(false)
            .default_width(290.0)
            .show(ctx, |ui| {
                ui.add(
                    egui::TextEdit::singleline(&mut modal.search)
                        .hint_text("搜索本列值...")
                        .desired_width(f32::INFINITY),
                );
                ui.checkbox(&mut modal.keep_header, "首行作为表头（始终保留第1行）");

                ui.horizontal(|ui| {
                    if ui.small_button("全选").clicked() {
                        for v in &modal.all_values {
                            modal.checked.insert(v.clone());
                        }
                    }
                    if ui.small_button("全不选").clicked() {
                        modal.checked.clear();
                    }
                    if ui.small_button("清除此列筛选").clicked() {
                        clear_col_filter = true;
                    }
                });

                ui.separator();
                let q = modal.search.trim().to_lowercase();
                egui::ScrollArea::vertical()
                    .max_height(240.0)
                    .show(ui, |ui| {
                        for val in &modal.all_values {
                            if !q.is_empty() && !val.to_lowercase().contains(&q) {
                                continue;
                            }
                            let mut is_on = modal.checked.contains(val);
                            let label = if val.is_empty() {
                                "(空白)"
                            } else {
                                val.as_str()
                            };
                            if ui.checkbox(&mut is_on, label).changed() {
                                if is_on {
                                    modal.checked.insert(val.clone());
                                } else {
                                    modal.checked.remove(val);
                                }
                            }
                        }
                    });

                ui.separator();
                ui.horizontal(|ui| {
                    if ui.button("✓ 确定应用").clicked() {
                        apply_filter = true;
                    }
                    if ui.button("取消").clicked() {
                        cancel_modal = true;
                    }
                });
            });

        if clear_col_filter {
            let col = modal.col;
            if let Some(layout) = self.sheet_layouts.get_mut(self.active_sheet) {
                layout.col_filters.remove(&col);
            }
            self.filter_modal = None;
            self.last_find_signature.clear();
        } else if apply_filter {
            let col = modal.col;
            let checked = modal.checked.clone();
            let all_len = modal.all_values.len();
            let keep_header = modal.keep_header;
            if let Some(layout) = self.sheet_layouts.get_mut(self.active_sheet) {
                layout.filter_keep_header = keep_header;
                if checked.len() == all_len {
                    layout.col_filters.remove(&col);
                } else {
                    layout.col_filters.insert(col, checked);
                }
            }
            self.filter_modal = None;
            self.last_find_signature.clear();
        } else if cancel_modal || !open {
            self.filter_modal = None;
        }
    }

    pub fn draw_open_confirm_modal(&mut self, ctx: &egui::Context) {
        let Some(path) = self.pending_open_path.clone() else {
            return;
        };
        let mut open = true;
        let mut discard_and_open = false;
        let mut cancel = false;
        egui::Window::new("尚有未保存的修改")
            .open(&mut open)
            .collapsible(false)
            .resizable(false)
            .default_width(420.0)
            .show(ctx, |ui| {
                ui.label(format!(
                    "当前工作簿有未保存的修改。继续打开下面的文件将放弃这些修改：\n{}",
                    path.to_string_lossy()
                ));
                ui.add_space(10.0);
                ui.horizontal(|ui| {
                    if ui.button("放弃修改并打开").clicked() {
                        discard_and_open = true;
                    }
                    if ui.button("取消").clicked() {
                        cancel = true;
                    }
                });
                ui.label(
                    egui::RichText::new("如需保留当前修改，请先取消，保存当前工作簿后再打开新文件。")
                        .color(WPS_TEXT_MUTED)
                        .size(11.5),
                );
            });
        if discard_and_open {
            self.begin_async_open(path);
        } else if cancel || !open {
            self.pending_open_path = None;
        }
    }

    pub fn draw_save_confirm_modal(&mut self, ctx: &egui::Context) {
        let Some(target_path) = self.pending_overwrite_path.clone() else {
            return;
        };
        let Some(wb) = &self.workbook else {
            self.pending_overwrite_path = None;
            return;
        };

        let warnings = wb.risk_info.loss_warnings(wb.source_format);
        let must_save_as = wb.risk_info.requires_safe_save_as(wb.source_format);

        let mut open = true;
        let mut choice = 0u8; // 1=直接安全替换, 2=备份后安全覆盖, 3=另存为新 .xlsx
        let mut cancel = false;

        egui::Window::new("保存安全检查")
            .open(&mut open)
            .collapsible(false)
            .resizable(false)
            .default_width(420.0)
            .show(ctx, |ui| {
                ui.label(format!("当前目标文件：\n{}", target_path.to_string_lossy()));
                ui.add_space(6.0);

                if !warnings.is_empty() {
                    egui::Frame::default()
                        .fill(egui::Color32::from_rgb(255, 248, 225))
                        .stroke(egui::Stroke::new(
                            1.0,
                            egui::Color32::from_rgb(235, 192, 80),
                        ))
                        .corner_radius(egui::CornerRadius::same(4))
                        .inner_margin(egui::Margin::same(8))
                        .show(ui, |ui| {
                            ui.strong("⚠ 检测到以下不能无损覆盖的内容：");
                            for w in &warnings {
                                ui.label(egui::RichText::new(format!("• {w}")).size(12.0));
                            }
                        });
                    ui.add_space(8.0);
                }

                if must_save_as {
                    ui.label(
                        egui::RichText::new(
                            "为防止原文件宏/图表/批注/专有格式丢失，已禁用直接覆盖原文件，请使用安全“另存为 .xlsx”。",
                        )
                        .color(egui::Color32::from_rgb(180, 50, 30))
                        .size(12.5),
                    );
                    ui.add_space(10.0);
                    ui.horizontal(|ui| {
                        if ui.button("📑 安全另存为新 .xlsx（不修改原文件）").clicked() {
                            choice = 3;
                        }
                        if ui.button("取消").clicked() {
                            cancel = true;
                        }
                    });
                } else {
                    ui.label(
                        egui::RichText::new(
                            "将先写入并校验临时文件，再暂存原文件后替换；替换失败时会尝试恢复原文件。",
                        )
                        .color(WPS_TEXT_MUTED)
                        .size(12.0),
                    );
                    ui.add_space(10.0);
                    ui.horizontal(|ui| {
                        if ui.button("🛡 备份(.bak)并安全替换").clicked() {
                            choice = 2;
                        }
                        if ui.button("直接安全覆盖").clicked() {
                            choice = 1;
                        }
                        if ui.button("另存为新文件").clicked() {
                            choice = 3;
                        }
                    });
                }
            });

        if choice == 1 {
            self.pending_overwrite_path = None;
            self.execute_save_xlsx(&target_path, false);
        } else if choice == 2 {
            self.pending_overwrite_path = None;
            self.execute_save_xlsx(&target_path, true);
        } else if choice == 3 {
            self.pending_overwrite_path = None;
            self.save_as_xlsx();
        } else if cancel || !open {
            self.pending_overwrite_path = None;
        }
    }
}
