// SPDX-License-Identifier: AGPL-3.0-only
// Additional terms under AGPL-3.0 section 7(b): see NOTICE.

use std::borrow::Cow;
use std::collections::BTreeMap;
use std::fmt::Write as _;
use std::sync::Arc;

mod validation;

use ibis_calc::{
    CellValue,
    formula::parser::{MAX_COLUMN, MAX_ROW},
};
use ibis_doc_model::{
    CellAlign, CellInput, CellRange, CellUnderline, CellVerticalAlign, Command, EMU_PER_POINT,
    Presentation, Rgb, SheetCommand, SlideId, StyleChange,
    sheet::{CalcMode, SheetPrint, SheetState, SubtotalParams},
    sheet_command::{Axis, SortBy},
};

use crate::vba_host::{
    MAX_CELL_WRITES, WorkbookSelection,
    axis_visibility::column_width_characters,
    cut_move_target,
    range_delete::{delete_cost, delete_lines_cost},
    validate_cut_move,
};
use crate::clipboard::{Clip, PasteSpecialOptions};

const MAX_SOURCE_BYTES: usize = 48 * 1024;

#[derive(Default)]
pub(crate) struct Recording {
    body: String,
    skipped: usize,
    overflowed: bool,
    cell_writes: usize,
    secondary_text: bool,
    third_text: bool,
    current_sheet: Option<SlideId>,
    renamed_in_batch: BTreeMap<SlideId, String>,
    relative_origin: Option<(SlideId, u32, u32)>,
    copied_from: Option<(SlideId, CellRange, Arc<ibis_doc_model::Sheet>)>,
}

fn worksheet_order(book: &Presentation) -> Vec<Option<SlideId>> {
    book.workbook.iter().flat_map(|workbook| workbook.sheets.iter().map(|entry| entry.slide)).collect()
}

impl Recording {
    pub(super) fn relative(selection: &WorkbookSelection) -> Self {
        Self {
            relative_origin: Some((selection.worksheet, selection.row, selection.column)),
            ..Self::default()
        }
    }

    pub(super) fn capture(&self, commands: &[Command], book: &Presentation) -> Self {
        let mut capture = self.next_recording();
        let mut sheet_order = None;
        let moves_names = commands
            .iter()
            .any(|command| matches!(command, Command::Sheet(SheetCommand::MoveName { .. })));
        for command in commands {
            let (sheet, cells) = match command {
                Command::Sheet(SheetCommand::SetCells { sheet, edits }) => (
                    *sheet,
                    edits
                        .iter()
                        .map(|cell| (cell.row, cell.column, &cell.input)),
                ),
                Command::Sheet(SheetCommand::PasteCells { sheet, cells }) => {
                    if cells.iter().any(|cell| cell.style.is_some()) {
                        capture.skipped += 1;
                    }
                    for cell in cells {
                        capture.record_cell(book, *sheet, cell.row, cell.column, &cell.input);
                        if capture.overflowed {
                            return capture;
                        }
                    }
                    continue;
                }
                Command::Sheet(SheetCommand::SetFormat {
                    sheet,
                    ranges,
                    change,
                }) => {
                    capture.record_format(book, *sheet, ranges, change);
                    if capture.overflowed {
                        return capture;
                    }
                    continue;
                }
                Command::Sheet(
                    SheetCommand::SetCalculationMode { .. }
                    | SheetCommand::CalculateNow
                    | SheetCommand::CalculateFullRebuild,
                ) => {
                    let member = match command {
                        Command::Sheet(SheetCommand::SetCalculationMode { mode }) => match mode {
                            CalcMode::Auto => "Calculation = xlCalculationAutomatic",
                            CalcMode::AutoNoTable => "Calculation = xlCalculationSemiautomatic",
                            CalcMode::Manual => "Calculation = xlCalculationManual",
                        },
                        Command::Sheet(SheetCommand::CalculateNow) => "Calculate",
                        _ => "CalculateFullRebuild",
                    };
                    capture.write_statement(&format!("Application.{member}"));
                    if capture.overflowed {
                        return capture;
                    }
                    continue;
                }
                Command::Sheet(SheetCommand::CalculateSheet { sheet }) => {
                    if capture.select_sheet(book, *sheet) {
                        let receiver = capture.worksheet_receiver(*sheet);
                        capture.write_statement(&format!("{receiver}.Calculate"));
                    }
                    if capture.overflowed {
                        return capture;
                    }
                    continue;
                }
                Command::Sheet(SheetCommand::MoveSheet { sheet, to }) => {
                    let order = sheet_order.get_or_insert_with(|| worksheet_order(book));
                    capture.record_sheet_move(book, order, *sheet, *to);
                    if capture.overflowed {
                        return capture;
                    }
                    continue;
                }
                Command::Sheet(SheetCommand::CopySheet { sheet, name, new_slide, .. }) => {
                    let order = sheet_order.get_or_insert_with(|| worksheet_order(book));
                    capture.record_sheet_copy(book, order, *sheet, *new_slide, name);
                    if capture.overflowed {
                        return capture;
                    }
                    continue;
                }
                Command::Sheet(SheetCommand::HideSheet { sheet, .. }
                    | SheetCommand::SetSheetVisibility { sheet, .. }) => {
                    let state = match command {
                        Command::Sheet(SheetCommand::HideSheet { hidden: true, .. })
                        | Command::Sheet(SheetCommand::SetSheetVisibility { state: SheetState::Hidden, .. }) => "xlSheetHidden",
                        Command::Sheet(SheetCommand::SetSheetVisibility { state: SheetState::VeryHidden, .. }) => "xlSheetVeryHidden",
                        _ => "xlSheetVisible",
                    };
                    if capture.select_sheet(book, *sheet) && capture.reserve_writes(1) {
                        let receiver = capture.worksheet_receiver(*sheet);
                        capture.write_statement(&format!("{receiver}.Visible = {state}"));
                    }
                    if capture.overflowed {
                        return capture;
                    }
                    continue;
                }
                Command::Sheet(SheetCommand::RenameSheet { sheet, name }) => {
                    if capture.select_sheet(book, *sheet) && capture.reserve_writes(1) {
                        capture.write_text(name);
                        let receiver = capture.worksheet_receiver(*sheet);
                        capture.write_statement(&format!("{receiver}.Name = recordedText"));
                        capture.renamed_in_batch.insert(*sheet, name.clone());
                    }
                    if capture.overflowed {
                        return capture;
                    }
                    continue;
                }
                Command::Sheet(SheetCommand::Sort {
                    sheet,
                    range,
                    keys,
                    header,
                }) => {
                    let keys = keys
                        .iter()
                        .map(|&(column, ascending)| (column, SortBy::Value(ascending)))
                        .collect::<Vec<_>>();
                    capture.record_sort(book, *sheet, *range, &keys, *header, false);
                    if capture.overflowed {
                        return capture;
                    }
                    continue;
                }
                Command::Sheet(SheetCommand::SortByKeys {
                    sheet,
                    range,
                    keys,
                    header,
                    match_case,
                }) => {
                    capture.record_sort(book, *sheet, *range, keys, *header, *match_case);
                    if capture.overflowed {
                        return capture;
                    }
                    continue;
                }
                Command::Sheet(SheetCommand::SetTable { sheet, index, table: Some(table), .. }) => {
                    capture.record_table_totals(book, *sheet, *index, table);
                    if capture.overflowed {
                        return capture;
                    }
                    continue;
                }
                Command::Sheet(SheetCommand::SetPrint { sheet, print, area }) => {
                    capture.record_print(book, *sheet, print, *area);
                    if capture.overflowed {
                        return capture;
                    }
                    continue;
                }
                Command::Sheet(
                    view @ (SheetCommand::SetGridLines { sheet, shown }
                    | SheetCommand::SetHeadings { sheet, shown }
                    | SheetCommand::SetShowFormulas { sheet, shown }
                    | SheetCommand::SetShowZeros { sheet, shown }
                    | SheetCommand::SetShowRuler { sheet, shown }),
                ) => {
                    let property = match view {
                        SheetCommand::SetGridLines { .. } => "DisplayGridlines",
                        SheetCommand::SetHeadings { .. } => "DisplayHeadings",
                        SheetCommand::SetShowFormulas { .. } => "DisplayFormulas",
                        SheetCommand::SetShowZeros { .. } => "DisplayZeros",
                        _ => "DisplayRuler",
                    };
                    let value = if *shown { "True" } else { "False" };
                    capture.record_window_setting(book, *sheet, property, value);
                    if capture.overflowed {
                        return capture;
                    }
                    continue;
                }
                Command::Sheet(
                    pane @ (SheetCommand::Freeze { sheet, frozen: position }
                    | SheetCommand::Split { sheet, split: position }),
                ) => {
                    capture.record_panes(book, *sheet, *position, matches!(pane, SheetCommand::Freeze { .. }));
                    if capture.overflowed {
                        return capture;
                    }
                    continue;
                }
                Command::Sheet(SheetCommand::SetZoom { sheet, zoom }) => {
                    capture.record_window_setting(
                        book, *sheet, "Zoom", &zoom.unwrap_or(100).to_string(),
                    );
                    if capture.overflowed {
                        return capture;
                    }
                    continue;
                }
                Command::Sheet(SheetCommand::SetIndexedTabColor { sheet, index }) => {
                    if capture.select_sheet(book, *sheet) && capture.reserve_writes(1) {
                        let receiver = capture.worksheet_receiver(*sheet);
                        capture.write_statement(&format!("{receiver}.Tab.ColorIndex = {index}"));
                    }
                    if capture.overflowed {
                        return capture;
                    }
                    continue;
                }
                Command::Sheet(SheetCommand::SetTabColor { sheet, color }) => {
                    if capture.select_sheet(book, *sheet) && capture.reserve_writes(1) {
                        let receiver = capture.worksheet_receiver(*sheet);
                        let action = match color {
                            Some(color) => format!("Color = {}", rgb(*color)),
                            None => "ColorIndex = xlColorIndexNone".into(),
                        };
                        capture.write_statement(&format!("{receiver}.Tab.{action}"));
                    }
                    if capture.overflowed {
                        return capture;
                    }
                    continue;
                }
                Command::Sheet(SheetCommand::CalculateRange {
                    sheet,
                    ranges,
                    row_major,
                }) => {
                    if !(1..=30).contains(&ranges.len()) {
                        capture.skipped += 1;
                        continue;
                    }
                    if capture.select_sheet(book, *sheet) {
                        let receiver = capture.areas_receiver(*sheet, ranges);
                        let member = if *row_major {
                            "CalculateRowMajorOrder"
                        } else {
                            "Calculate"
                        };
                        capture.write_statement(&format!("{receiver}.{member}"));
                    }
                    if capture.overflowed {
                        return capture;
                    }
                    continue;
                }
                Command::Sheet(SheetCommand::SetValidation {
                    sheet,
                    ranges,
                    rule: Some(rule),
                }) => {
                    capture.record_validation(book, *sheet, ranges, rule);
                    if capture.overflowed {
                        return capture;
                    }
                    continue;
                }
                Command::Sheet(SheetCommand::SetComment { sheet, row, column, comment }) => {
                    capture.record_note(book, *sheet, *row, *column, comment.as_ref());
                    if capture.overflowed {
                        return capture;
                    }
                    continue;
                }
                Command::Sheet(SheetCommand::SetHyperlink { sheet, range, link }) => {
                    capture.record_hyperlink(book, *sheet, *range, link.as_ref());
                    if capture.overflowed {
                        return capture;
                    }
                    continue;
                }
                Command::Sheet(SheetCommand::SetName {
                    name,
                    sheet,
                    formula,
                }) => {
                    if moves_names {
                        capture.skipped += 1;
                        continue;
                    }
                    let previous = book.workbook.as_ref().and_then(|book| {
                        book.names.iter().find(|entry| {
                            entry.sheet == *sheet && entry.name.eq_ignore_ascii_case(name)
                        })
                    });
                    capture.record_name(
                        book,
                        sheet_order.as_deref(),
                        *sheet,
                        name,
                        formula.as_deref(),
                        previous.is_none_or(|entry| !entry.hidden),
                    );
                    if capture.overflowed {
                        return capture;
                    }
                    continue;
                }
                Command::Sheet(SheetCommand::SetNameWithVisibility {
                    name,
                    sheet,
                    formula,
                    visible,
                }) => {
                    if moves_names {
                        capture.skipped += 1;
                        continue;
                    }
                    capture.record_name(
                        book,
                        sheet_order.as_deref(),
                        *sheet,
                        name,
                        Some(formula),
                        *visible,
                    );
                    if capture.overflowed {
                        return capture;
                    }
                    continue;
                }
                Command::Sheet(SheetCommand::RenameName { name, sheet, new }) => {
                    if moves_names {
                        capture.skipped += 1;
                        continue;
                    }
                    if capture.reserve_writes(1)
                        && let Some(receiver) =
                            capture.name_receiver(book, sheet_order.as_deref(), *sheet)
                    {
                        capture.write_text(name);
                        capture.secondary_text = true;
                        capture.write_text_to("recordedText2", new);
                        capture.write_statement(&format!(
                            "{receiver}.Names(recordedText).Name = recordedText2"
                        ));
                    }
                    if capture.overflowed {
                        return capture;
                    }
                    continue;
                }
                Command::Sheet(SheetCommand::ClearFormats { sheet, ranges })
                | Command::Sheet(SheetCommand::ClearHyperlinks { sheet, ranges })
                | Command::Sheet(SheetCommand::ClearNotes { sheet, ranges })
                | Command::Sheet(SheetCommand::SetValidation {
                    sheet,
                    ranges,
                    rule: None,
                }) => {
                    if !ranges.is_empty() && capture.select_sheet(book, *sheet) {
                        let member = match command {
                            Command::Sheet(SheetCommand::ClearFormats { .. }) => "ClearFormats",
                            Command::Sheet(SheetCommand::ClearNotes { .. }) => "ClearNotes",
                            Command::Sheet(SheetCommand::SetValidation { .. }) => {
                                "Validation.Delete"
                            }
                            _ => "ClearHyperlinks",
                        };
                        for &range in ranges {
                            capture.write_range_action(*sheet, range, member);
                            if capture.overflowed {
                                return capture;
                            }
                        }
                    }
                    continue;
                }
                Command::Sheet(SheetCommand::ApplySubtotal { sheet, params }) => {
                    capture.record_subtotal(book, *sheet, params);
                    if capture.overflowed {
                        return capture;
                    }
                    continue;
                }
                Command::Sheet(SheetCommand::RemoveSubtotal { sheet, range }) => {
                    if capture.select_sheet(book, *sheet) {
                        capture.write_range_action(*sheet, *range, "RemoveSubtotal");
                    }
                    if capture.overflowed {
                        return capture;
                    }
                    continue;
                }
                Command::Sheet(SheetCommand::Group {
                    sheet,
                    axis,
                    first,
                    last,
                })
                | Command::Sheet(SheetCommand::Ungroup {
                    sheet,
                    axis,
                    first,
                    last,
                })
                | Command::Sheet(SheetCommand::SetOutlineLevel {
                    sheet,
                    axis,
                    first,
                    last,
                    ..
                }) => {
                    let member = match command {
                        Command::Sheet(SheetCommand::Group { .. }) => Cow::Borrowed("Group"),
                        Command::Sheet(SheetCommand::Ungroup { .. }) => Cow::Borrowed("Ungroup"),
                        Command::Sheet(SheetCommand::SetOutlineLevel { level, .. })
                            if *level <= 7 =>
                        {
                            Cow::Owned(format!("OutlineLevel = {}", *level + 1))
                        }
                        _ => {
                            capture.skipped += 1;
                            continue;
                        }
                    };
                    capture.record_axis(book, *sheet, *axis, *first..=*last, &member);
                    if capture.overflowed {
                        return capture;
                    }
                    continue;
                }
                Command::Sheet(SheetCommand::SetHidden {
                    sheet,
                    axis,
                    first,
                    last,
                    hidden,
                }) => {
                    capture.record_axis(
                        book,
                        *sheet,
                        *axis,
                        *first..=*last,
                        &format!("Hidden = {}", boolean(*hidden)),
                    );
                    if capture.overflowed {
                        return capture;
                    }
                    continue;
                }
                Command::Sheet(SheetCommand::SetSize {
                    sheet,
                    axis,
                    first,
                    last,
                    size,
                }) => {
                    let (member, units, limit) = match axis {
                        Axis::Rows => ("RowHeight", *size as f64 / EMU_PER_POINT as f64, 409.),
                        Axis::Columns => {
                            ("ColumnWidth", column_width_characters(book, *size), 255.)
                        }
                    };
                    let rounds_to_hidden = *axis == Axis::Columns
                        && *size > 0
                        && *size as f64
                            / (EMU_PER_POINT as f64 * ibis_formats::EXCEL_METRICS.pixel_pt())
                            < 0.5;
                    if (0. ..=limit).contains(&units) && !rounds_to_hidden {
                        capture.record_axis(
                            book,
                            *sheet,
                            *axis,
                            *first..=*last,
                            &format!("{member} = {units}"),
                        );
                    } else {
                        capture.skipped += 1;
                    }
                    if capture.overflowed {
                        return capture;
                    }
                    continue;
                }
                Command::Sheet(SheetCommand::MoveCells {
                    sheet,
                    from,
                    row,
                    column,
                }) => {
                    let Some(contents) = book
                        .slide(*sheet)
                        .and_then(ibis_doc_model::sheet_calc::sheet_of_slide)
                    else {
                        capture.skipped += 1;
                        continue;
                    };
                    let Ok(target) = cut_move_target(*from, *row, *column) else {
                        capture.skipped += 1;
                        continue;
                    };
                    if target == *from {
                        continue;
                    }
                    let Ok(cost) = validate_cut_move(contents, *from, target, MAX_CELL_WRITES)
                    else {
                        capture.skipped += 1;
                        continue;
                    };
                    if crate::clipboard::cut_range(contents, *from) != Some(*from) {
                        capture.skipped += 1;
                        continue;
                    }
                    if capture.select_sheet(book, *sheet) && capture.reserve_writes(cost) {
                        let source = capture.receiver(*sheet, *from);
                        let destination = capture.receiver(
                            *sheet,
                            CellRange {
                                first_row: *row,
                                last_row: *row,
                                first_column: *column,
                                last_column: *column,
                            },
                        );
                        writeln!(capture.body, "    {source}.Cut Destination:={destination}")
                            .unwrap();
                        capture.overflowed |= capture.body.len() > MAX_SOURCE_BYTES;
                    }
                    if capture.overflowed {
                        return capture;
                    }
                    continue;
                }
                Command::Sheet(SheetCommand::InsertOrDeleteCells {
                    sheet,
                    range,
                    down,
                    insert: false,
                }) => {
                    let Some(contents) = book
                        .slide(*sheet)
                        .and_then(ibis_doc_model::sheet_calc::sheet_of_slide)
                    else {
                        capture.skipped += 1;
                        continue;
                    };
                    let Ok(cost) = delete_cost(contents, *range, *down, MAX_CELL_WRITES, None)
                    else {
                        capture.skipped += 1;
                        continue;
                    };
                    if capture.select_sheet(book, *sheet) && capture.reserve_writes(cost) {
                        let direction = if *down { "xlShiftUp" } else { "xlShiftToLeft" };
                        let receiver = capture.receiver(*sheet, *range);
                        writeln!(capture.body, "    {receiver}.Delete Shift:={direction}").unwrap();
                        capture.overflowed |= capture.body.len() > MAX_SOURCE_BYTES;
                    }
                    if capture.overflowed {
                        return capture;
                    }
                    continue;
                }
                Command::Sheet(SheetCommand::Delete {
                    sheet,
                    axis,
                    at,
                    count,
                }) => {
                    let Some(contents) = book
                        .slide(*sheet)
                        .and_then(ibis_doc_model::sheet_calc::sheet_of_slide)
                    else {
                        capture.skipped += 1;
                        continue;
                    };
                    let Ok(cost) = delete_lines_cost(contents, *axis, *at, *count, MAX_CELL_WRITES)
                    else {
                        capture.skipped += 1;
                        continue;
                    };
                    if capture.select_sheet(book, *sheet) && capture.reserve_writes(cost) {
                        capture.write_axis_action(
                            *sheet,
                            *axis,
                            *at..=*at + (*count - 1),
                            "Delete",
                        );
                    }
                    if capture.overflowed {
                        return capture;
                    }
                    continue;
                }
                Command::Sheet(SheetCommand::Merge { sheet, range, .. })
                | Command::Sheet(SheetCommand::Unmerge { sheet, range }) => {
                    let member = if matches!(command, Command::Sheet(SheetCommand::Unmerge { .. }))
                    {
                        "UnMerge"
                    } else if book
                        .slide(*sheet)
                        .and_then(ibis_doc_model::sheet_calc::sheet_of_slide)
                        .is_some_and(|contents| {
                            contents.cells.iter().any(|cell| {
                                (range.first_row..=range.last_row).contains(&cell.row)
                                    && (range.first_column..=range.last_column)
                                        .contains(&cell.column)
                                    && (cell.row, cell.column)
                                        != (range.first_row, range.first_column)
                                    && (!cell.value.is_empty() || cell.formula.is_some())
                            })
                        })
                    {
                        capture.skipped += 1;
                        continue;
                    } else {
                        "Merge"
                    };
                    if capture.select_sheet(book, *sheet) {
                        capture.write_range_action(*sheet, *range, member);
                        if matches!(
                            command,
                            Command::Sheet(SheetCommand::Merge { center: true, .. })
                        ) && !capture.overflowed
                        {
                            let anchor = CellRange {
                                last_row: range.first_row,
                                last_column: range.first_column,
                                ..*range
                            };
                            capture.write_range_action(
                                *sheet,
                                anchor,
                                "HorizontalAlignment = xlHAlignCenter",
                            );
                        }
                    }
                    if capture.overflowed {
                        return capture;
                    }
                    continue;
                }
                _ => {
                    capture.skipped += 1;
                    continue;
                }
            };
            for (row, column, input) in cells {
                capture.record_cell(book, sheet, row, column, input);
                if capture.overflowed {
                    return capture;
                }
            }
        }
        capture
    }

    fn next_recording(&self) -> Self {
        Self {
            current_sheet: self.current_sheet,
            relative_origin: self.relative_origin,
            ..Self::default()
        }
    }

    fn record_table_totals(
        &mut self, book: &Presentation, sheet: SlideId, index: usize, after: &ibis_doc_model::SheetTable,
    ) {
        let Some(before) = ibis_doc_model::sheet_calc::worksheet_by_id(book, sheet)
            .and_then(|sheet| sheet.tables.get(index))
        else {
            self.skipped += 1;
            return;
        };
        let before_data = before.range.last_row.checked_sub(before.totals_rows);
        let after_data = after.range.last_row.checked_sub(after.totals_rows);
        let mut remaining = after.clone();
        remaining.totals.clone_from(&before.totals);
        remaining.totals_rows = before.totals_rows;
        remaining.range.last_row = before.range.last_row;
        if before_data != after_data || remaining != *before {
            self.skipped += 1;
            return;
        }
        let changed_visibility = before.totals_rows != after.totals_rows;
        let functions = if changed_visibility {
            Vec::new()
        } else {
            let result: Option<Vec<_>> = (0..after.columns.len()).filter_map(|column| {
                let old = before.totals.get(column);
                let new = after.totals.get(column);
                (old != new).then(|| {
                    let total = new.cloned().unwrap_or_default();
                    if total.label.is_some() || total.formula.is_some() {
                        return None;
                    }
                    crate::vba_host::list_objects::totals::calculation_symbol(total.function.as_deref())
                        .map(|symbol| (column, symbol))
                })
            }).collect();
            let Some(result) = result else {
                self.skipped += 1;
                return;
            };
            result
        };
        if !changed_visibility && functions.is_empty() {
            self.skipped += 1;
            return;
        }
        let count = if changed_visibility { after.columns.len() } else { functions.len() };
        if !self.select_sheet(book, sheet) || !self.reserve_writes(count) {
            return;
        }
        let worksheet = self.worksheet_receiver(sheet);
        self.write_text(&before.name);
        let table = format!("{worksheet}.ListObjects(recordedText)");
        if changed_visibility {
            let shown = if after.totals_rows == 0 { "False" } else { "True" };
            self.write_statement(&format!("{table}.ShowTotals = {shown}"));
        }
        for (column, symbol) in functions {
            self.write_statement(&format!("{table}.ListColumns({}).TotalsCalculation = {symbol}", column + 1));
        }
    }

    fn record_window_setting(&mut self, book: &Presentation, sheet: SlideId, property: &str, value: &str) {
        if self.select_sheet(book, sheet) && self.reserve_writes(1) {
            self.write_statement(&format!("{}.Activate", self.worksheet_receiver(sheet)));
            self.write_statement(&format!("ActiveWindow.{property} = {value}"));
        }
    }

    fn record_panes(
        &mut self,
        book: &Presentation,
        sheet: SlideId,
        position: Option<(u32, u32)>,
        frozen: bool,
    ) {
        if !self.select_sheet(book, sheet) || !self.reserve_writes(4) {
            return;
        }
        self.write_statement(&format!("{}.Activate", self.worksheet_receiver(sheet)));
        match position.filter(|&position| position != (0, 0)) {
            Some((column, row)) => {
                self.write_statement("ActiveWindow.FreezePanes = False");
                self.write_statement(&format!("ActiveWindow.SplitRow = {row}"));
                self.write_statement(&format!("ActiveWindow.SplitColumn = {column}"));
                if frozen {
                    self.write_statement("ActiveWindow.FreezePanes = True");
                }
            }
            None if frozen => {
                self.write_statement("If ActiveWindow.FreezePanes Then");
                self.write_statement("    ActiveWindow.FreezePanes = False");
                self.write_statement("    ActiveWindow.Split = False");
                self.write_statement("End If");
            }
            None => self.write_statement("If Not ActiveWindow.FreezePanes Then ActiveWindow.Split = False"),
        }
    }

    pub(super) fn remember_copy(&mut self, copy: Option<(SlideId, CellRange, Arc<ibis_doc_model::Sheet>)>) {
        self.copied_from = copy;
    }

    pub(super) fn capture_paste_special(
        &self,
        book: &Presentation,
        clip: &Clip,
        sheet: SlideId,
        target: CellRange,
        options: PasteSpecialOptions,
    ) -> Option<Self> {
        let (source, area, snapshot) = self.copied_from.as_ref()?;
        let current = ibis_doc_model::sheet_calc::worksheet_by_id(book, *source)?;
        if clip.foreign || clip.cut || (*source, *area) != (clip.slide, clip.range)
            || !Arc::ptr_eq(current, snapshot) || !clip.cell_images.is_empty()
        {
            return None;
        }
        let (paste, operation) = crate::vba_host::range_clipboard::recorded_options(options)?;
        let source_rows = u64::from(area.last_row - area.first_row + 1);
        let source_columns = u64::from(area.last_column - area.first_column + 1);
        let destination_rows = u64::from(target.last_row - target.first_row + 1);
        let destination_columns = u64::from(target.last_column - target.first_column + 1);
        let (rows, columns) = if options.transpose {
            (source_columns, source_rows)
        } else {
            (source_rows, source_columns)
        };
        let cost = rows.max(destination_rows) * columns.max(destination_columns);
        let mut capture = self.next_recording();
        if !capture.reserve_writes(usize::try_from(cost).ok()?)
            || !capture.select_sheet(book, *source)
        {
            return None;
        }
        let source = capture.receiver(*source, *area);
        capture.write_statement(&format!("{source}.Copy"));
        if !capture.select_sheet(book, sheet) {
            return None;
        }
        let target = capture.receiver(sheet, target);
        let boolean = |value| if value { "True" } else { "False" };
        capture.write_statement(&format!(
            "{target}.PasteSpecial Paste:={paste}, Operation:={operation}, SkipBlanks:={}, Transpose:={}",
            boolean(options.skip_blanks), boolean(options.transpose)
        ));
        capture.write_statement("Application.CutCopyMode = False");
        Some(capture)
    }

    pub(super) fn capture_auto_fit(
        &self,
        book: &Presentation,
        sheet: SlideId,
        axis: Axis,
        first: u32,
        last: u32,
    ) -> Self {
        let mut capture = self.next_recording();
        capture.record_axis(book, sheet, axis, first..=last, "AutoFit");
        capture
    }

    pub(super) fn capture_selection(
        &self,
        book: &Presentation,
        selection: &WorkbookSelection,
    ) -> Self {
        let mut capture = self.next_recording();
        // Excel's Application.Union accepts up to 30 Range arguments.
        if selection.areas.is_empty() || selection.areas.len() > 30 {
            capture.skipped += 1;
            return capture;
        }
        let sheet = selection.worksheet;
        if !capture.select_sheet(book, sheet) {
            return capture;
        }
        if capture.origin(sheet).is_none() {
            capture.body.push_str("    recordedSheet.Activate\n");
        }
        let receiver = capture.areas_receiver(sheet, &selection.areas);
        capture.write_statement(&format!("{receiver}.Select"));
        capture
    }

    fn areas_receiver(&self, sheet: SlideId, areas: &[CellRange]) -> String {
        if let [area] = areas {
            self.receiver(sheet, *area)
        } else {
            let arguments = areas
                .iter()
                .map(|&area| self.receiver(sheet, area))
                .collect::<Vec<_>>();
            format!("Application.Union({})", arguments.join(", "))
        }
    }

    fn write_statement(&mut self, code: &str) {
        writeln!(self.body, "    {code}").unwrap();
        self.overflowed |= self.body.len() > MAX_SOURCE_BYTES;
    }

    fn record_cell(
        &mut self,
        book: &Presentation,
        sheet: SlideId,
        row: u32,
        column: u32,
        input: &CellInput,
    ) {
        let relative = self.origin(sheet).is_some();
        let text = match input {
            CellInput::Formula(formula) if relative => {
                let Some(converted) =
                    ibis_calc::formula::formula_to_r1c1(formula, Some((row, column)))
                else {
                    self.skipped += 1;
                    return;
                };
                Some(Cow::Owned(format!("={converted}")))
            }
            CellInput::Formula(formula) => Some(Cow::Owned(format!("={formula}"))),
            CellInput::Value(CellValue::Text(text)) => Some(Cow::Borrowed(text.as_str())),
            CellInput::Value(CellValue::Number(value)) if !value.is_finite() => {
                self.skipped += 1;
                return;
            }
            CellInput::Value(CellValue::Error(error))
                if !crate::vba_host::CELL_ERRORS
                    .iter()
                    .any(|(_, _, candidate)| error == candidate) =>
            {
                self.skipped += 1;
                return;
            }
            _ => None,
        };
        if !self.select_sheet(book, sheet) || !self.reserve_writes(1) {
            return;
        }
        if let Some(text) = text {
            self.write_text(&text);
        }
        let address = self.receiver(
            sheet,
            CellRange {
                first_row: row,
                last_row: row,
                first_column: column,
                last_column: column,
            },
        );
        let receiver = format!("    {address}");
        match input {
            CellInput::Clear | CellInput::Value(CellValue::Empty) => {
                writeln!(self.body, "{receiver}.ClearContents").unwrap();
            }
            CellInput::Formula(_) => {
                let member = if relative { "Formula2R1C1" } else { "Formula2" };
                writeln!(self.body, "{receiver}.{member} = recordedText").unwrap();
            }
            CellInput::Value(CellValue::Text(_)) => {
                writeln!(self.body, "{receiver}.Value2 = recordedText").unwrap();
            }
            CellInput::Value(CellValue::Number(value)) => {
                writeln!(self.body, "{receiver}.Value2 = {value:e}").unwrap();
            }
            CellInput::Value(CellValue::Bool(value)) => {
                let literal = boolean(*value);
                writeln!(self.body, "{receiver}.Value2 = {literal}").unwrap();
            }
            CellInput::Value(CellValue::Error(error)) => {
                let (_, code, _) = crate::vba_host::CELL_ERRORS
                    .iter()
                    .find(|(_, _, candidate)| error == candidate)
                    .unwrap();
                writeln!(self.body, "{receiver}.Value2 = CVErr({code})").unwrap();
            }
        }
        self.overflowed |= self.body.len() > MAX_SOURCE_BYTES;
    }

    fn record_print(
        &mut self,
        book: &Presentation,
        sheet: SlideId,
        print: &SheetPrint,
        area: Option<Option<CellRange>>,
    ) {
        let Some(worksheet) = book
            .slide(sheet)
            .and_then(ibis_doc_model::sheet_calc::sheet_of_slide)
        else {
            self.skipped += 1;
            return;
        };
        let previous = &worksheet.print;
        let expected = SheetPrint {
            row_breaks: print.row_breaks.clone(),
            column_breaks: print.column_breaks.clone(),
            landscape: print.landscape,
            centered: print.centered,
            grid_lines: print.grid_lines,
            headings: print.headings,
            black_and_white: print.black_and_white,
            draft: print.draft,
            over_then_down: print.over_then_down,
            ..previous.clone()
        };
        if expected != *print {
            self.skipped += 1;
            return;
        }
        if !self.select_sheet(book, sheet) {
            return;
        }
        let worksheet = self.worksheet_receiver(sheet);
        if previous.landscape != print.landscape && self.reserve_writes(1) {
            let orientation = if print.landscape {
                "xlLandscape"
            } else {
                "xlPortrait"
            };
            self.write_statement(&format!(
                "{worksheet}.PageSetup.Orientation = {orientation}"
            ));
        }
        if previous.over_then_down != print.over_then_down && self.reserve_writes(1) {
            let order = if print.over_then_down {
                "xlOverThenDown"
            } else {
                "xlDownThenOver"
            };
            self.write_statement(&format!("{worksheet}.PageSetup.Order = {order}"));
        }
        for (property, before, after) in [
            ("CenterHorizontally", previous.centered.0, print.centered.0),
            ("CenterVertically", previous.centered.1, print.centered.1),
            ("PrintGridlines", previous.grid_lines, print.grid_lines),
            ("PrintHeadings", previous.headings, print.headings),
            (
                "BlackAndWhite",
                previous.black_and_white,
                print.black_and_white,
            ),
            ("Draft", previous.draft, print.draft),
        ] {
            if before != after && self.reserve_writes(1) {
                let value = boolean(after);
                self.write_statement(&format!("{worksheet}.PageSetup.{property} = {value}"));
            }
        }
        for (axis, before, after) in [
            (Axis::Rows, &previous.row_breaks, &print.row_breaks),
            (Axis::Columns, &previous.column_breaks, &print.column_breaks),
        ] {
            let before = before
                .iter()
                .copied()
                .collect::<std::collections::BTreeSet<_>>();
            let after = after
                .iter()
                .copied()
                .collect::<std::collections::BTreeSet<_>>();
            for index in before.symmetric_difference(&after).copied() {
                if !self.reserve_writes(1) {
                    return;
                }
                let action = if after.contains(&index) {
                    "PageBreak = xlPageBreakManual"
                } else {
                    "PageBreak = xlPageBreakNone"
                };
                self.write_axis_action(sheet, axis, index..=index, action);
                if self.overflowed {
                    return;
                }
            }
        }
        if let Some(area) = area
            && self.reserve_writes(1)
        {
            let address = area.map_or_else(
                || "False".into(),
                |range| format!("{}.Address", self.receiver(sheet, range)),
            );
            self.write_statement(&format!("{worksheet}.PageSetup.PrintArea = {address}"));
        }
    }

    fn record_note(
        &mut self,
        book: &Presentation,
        worksheet: SlideId,
        row: u32,
        column: u32,
        note: Option<&ibis_doc_model::sheet::SheetComment>,
    ) {
        let Some(sheet) = ibis_doc_model::sheet_calc::worksheet_by_id(book, worksheet) else {
            self.skipped += 1;
            return;
        };
        let previous = sheet.comment_at(row, column);
        if sheet.threads.iter().any(|thread| thread.row == row && thread.column == column) {
            self.skipped += 1;
            return;
        }
        if let Some(note) = note {
            let has_custom_layout = if let Some(previous) = previous {
                note.rect != previous.rect || note.author != previous.author || !previous.runs.is_empty()
            } else {
                note.rect.is_some_and(|rect| {
                    let top = sheet.row_offsets().get(row as usize).copied().unwrap_or_default();
                    rect != ibis_doc_model::sheet::NoteRect::default_for(top)
                })
            };
            if !note.runs.is_empty() || has_custom_layout {
                self.skipped += 1;
                return;
            }
        }
        if !self.select_sheet(book, worksheet) || !self.reserve_writes(1) {
            return;
        }
        let receiver = self.receiver(worksheet, CellRange {
            first_row: row,
            first_column: column,
            last_row: row,
            last_column: column,
        });
        let comment = format!("{receiver}.Comment");
        if let Some(note) = note {
            self.write_text(&note.text);
            self.write_statement(&format!("If {comment} Is Nothing Then"));
            self.write_statement(&format!("    {receiver}.AddComment Text:=recordedText"));
            self.write_statement("Else");
            self.write_statement(&format!("    {comment}.Text Text:=recordedText"));
            self.write_statement("End If");
        } else {
            self.write_statement(&format!("If Not ({comment} Is Nothing) Then {comment}.Delete"));
        }
    }

    fn record_hyperlink(
        &mut self,
        book: &Presentation,
        sheet: SlideId,
        range: CellRange,
        link: Option<&ibis_doc_model::Hyperlink>,
    ) {
        let Some(link) = link else {
            if self.select_sheet(book, sheet) {
                self.write_range_action(sheet, range, "ClearHyperlinks");
            }
            return;
        };
        if range.first_row != range.last_row
            || range.first_column != range.last_column
            || (link.target.as_deref().is_none_or(str::is_empty)
                && link.location.as_deref().is_none_or(str::is_empty))
        {
            self.skipped += 1;
            return;
        }
        if !self.select_sheet(book, sheet) {
            return;
        }
        let anchor = self.receiver(sheet, range);
        let previous = book.slide(sheet).and_then(ibis_doc_model::sheet_calc::sheet_of_slide)
            .and_then(|sheet| sheet.hyperlinks.iter().find(|existing| existing.range == range));
        if let Some(previous) = previous
            && (link.display.is_some() || previous.display.is_none())
        {
            let changes = [("Address", &previous.target, &link.target),
                ("SubAddress", &previous.location, &link.location)];
            let tooltip_changed = previous.tooltip != link.tooltip;
            let display = link.display.as_ref().filter(|display| previous.display.as_ref() != Some(display));
            let writes = changes.iter().filter(|(_, old, new)| old != new).count()
                + usize::from(tooltip_changed) + usize::from(display.is_some());
            if !self.reserve_writes(writes) {
                return;
            }
            for set_target in [true, false] {
                for (member, old, new) in changes {
                    if old != new && new.is_some() == set_target {
                        self.write_text(new.as_deref().unwrap_or_default());
                        self.write_statement(&format!("{anchor}.Hyperlinks(1).{member} = recordedText"));
                    }
                }
            }
            if tooltip_changed {
                self.write_text(link.tooltip.as_deref().unwrap_or_default());
                self.write_statement(&format!("{anchor}.Hyperlinks(1).ScreenTip = recordedText"));
            }
            if let Some(display) = display {
                self.write_text(display);
                self.write_statement(&format!("{anchor}.Hyperlinks(1).TextToDisplay = recordedText"));
            }
            return;
        }
        if !self.reserve_writes(1 + usize::from(previous.is_some()) + usize::from(link.display.is_some())) {
            return;
        }
        let target = link.target.as_deref().unwrap_or_default();
        self.write_range_action(sheet, range, "ClearHyperlinks");
        self.write_text(target);
        let mut statement = format!(
            "{}.Hyperlinks.Add Anchor:={anchor}, Address:=recordedText",
            self.worksheet_receiver(sheet)
        );
        if let Some(location) = &link.location {
            self.secondary_text = true;
            self.write_text_to("recordedText2", location);
            statement.push_str(", SubAddress:=recordedText2");
        }
        if let Some(tooltip) = &link.tooltip {
            self.third_text = true;
            self.write_text_to("recordedText3", tooltip);
            statement.push_str(", ScreenTip:=recordedText3");
        }
        self.write_statement(&statement);
        if let Some(display) = &link.display {
            self.write_text(display);
            self.write_statement(&format!("{anchor}.Hyperlinks(1).TextToDisplay = recordedText"));
        }
    }

    fn record_name(
        &mut self,
        book: &Presentation,
        order: Option<&[Option<SlideId>]>,
        scope: Option<usize>,
        name: &str,
        formula: Option<&str>,
        visible: bool,
    ) {
        if !self.reserve_writes(1) {
            return;
        }
        let Some(receiver) = self.name_receiver(book, order, scope) else {
            return;
        };
        self.write_text(name);
        if let Some(formula) = formula {
            self.secondary_text = true;
            self.write_text_to(
                "recordedText2",
                &format!("={}", formula.strip_prefix('=').unwrap_or(formula)),
            );
            self.write_statement(&format!(
                "{receiver}.Names.Add Name:=recordedText, RefersTo:=recordedText2, Visible:={}",
                boolean(visible)
            ));
        } else {
            self.write_statement(&format!("{receiver}.Names(recordedText).Delete"));
        }
    }

    fn name_receiver(
        &mut self,
        book: &Presentation,
        order: Option<&[Option<SlideId>]>,
        scope: Option<usize>,
    ) -> Option<&'static str> {
        if let Some(index) = scope {
            let sheet = if let Some(order) = order {
                order.get(index).copied().flatten()
            } else {
                book.workbook
                    .as_ref()
                    .and_then(|book| book.sheets.get(index)?.slide)
            };
            let Some(sheet) = sheet else {
                self.skipped += 1;
                return None;
            };
            self.select_sheet(book, sheet)
                .then(|| self.worksheet_receiver(sheet))
        } else {
            Some("ThisWorkbook")
        }
    }

    fn record_sheet_copy(
        &mut self,
        book: &Presentation,
        order: &mut Vec<Option<SlideId>>,
        source: SlideId,
        copy: SlideId,
        name: &str,
    ) {
        let Some(index) = order.iter().position(|entry| *entry == Some(source)) else {
            self.skipped += 1;
            return;
        };
        // The grid's CopySheet command copies worksheet data. VBA also copies
        // drawing objects, so only record this operation for an ordinary grid.
        if book.slide(source).is_none_or(|slide| {
            slide.shapes.iter().any(|shape| !matches!(shape.kind, ibis_doc_model::ShapeKind::Sheet(_)))
        }) {
            self.skipped += 1;
            return;
        }
        if !self.select_sheet(book, source) || !self.reserve_writes(2) {
            return;
        }
        let receiver = self.worksheet_receiver(source);
        self.write_statement(&format!("{receiver}.Copy After:={receiver}"));
        self.write_statement(&format!("Set recordedSheet = ThisWorkbook.Sheets({receiver}.Index + 1)"));
        self.current_sheet = Some(copy);
        self.write_text(name);
        self.write_statement("recordedSheet.Name = recordedText");
        self.renamed_in_batch.insert(copy, name.to_owned());
        order.insert(index + 1, Some(copy));
    }

    fn record_sheet_move(
        &mut self,
        book: &Presentation,
        order: &mut [Option<SlideId>],
        sheet: SlideId,
        destination: usize,
    ) {
        let Some(source) = order.iter().position(|entry| *entry == Some(sheet)) else {
            self.skipped += 1;
            return;
        };
        if source == destination {
            return;
        }
        let Some(anchor) = order
            .get(destination)
            .and_then(|entry| *entry)
            .and_then(|anchor| self.sheet_name(book, anchor))
        else {
            self.skipped += 1;
            return;
        };
        if !self.select_sheet(book, sheet) || !self.reserve_writes(1) {
            return;
        }
        self.write_text(&anchor);
        let receiver = self.worksheet_receiver(sheet);
        let relation = if source < destination {
            order[source..=destination].rotate_left(1);
            "After"
        } else {
            order[destination..=source].rotate_right(1);
            "Before"
        };
        self.write_statement(&format!(
            "{receiver}.Move {relation}:=ThisWorkbook.Worksheets(recordedText)"
        ));
    }

    fn record_subtotal(&mut self, book: &Presentation, sheet: SlideId, params: &SubtotalParams) {
        const FUNCTIONS: [&str; 11] = [
            "xlAverage", "xlCountNums", "xlCount", "xlMax", "xlMin", "xlProduct",
            "xlStDev", "xlStDevP", "xlSum", "xlVar", "xlVarP",
        ];
        let Some(function) = params.function_code.checked_sub(1)
            .and_then(|code| FUNCTIONS.get(code as usize))
        else {
            self.skipped += 1;
            return;
        };
        let range = params.range;
        let offset = |column| (range.first_column..=range.last_column).contains(&column)
            .then(|| column - range.first_column + 1);
        let Some(group_by) = offset(params.group_by_column) else {
            self.skipped += 1;
            return;
        };
        let Some(total_list) = params.subtotal_columns.iter()
            .map(|&column| offset(column).map(|field| field.to_string()))
            .collect::<Option<Vec<_>>>()
            .filter(|fields| !fields.is_empty())
        else {
            self.skipped += 1;
            return;
        };
        let summary = if params.summary_below { "xlSummaryBelow" } else { "xlSummaryAbove" };
        if self.select_sheet(book, sheet) {
            self.write_range_action(sheet, range, &format!(
                "Subtotal GroupBy:={group_by}, Function:={function}, TotalList:=Array({}), Replace:={}, PageBreaks:={}, SummaryBelowData:={summary}",
                total_list.join(", "), boolean(params.replace_existing), boolean(params.page_breaks),
            ));
        }
    }

    fn record_sort(
        &mut self,
        book: &Presentation,
        sheet: SlideId,
        range: CellRange,
        keys: &[(u32, SortBy)],
        header: bool,
        match_case: bool,
    ) {
        if !(1..=3).contains(&keys.len())
            || range.first_row + u32::from(header) >= range.last_row
            || range.last_row == MAX_ROW
            || range.last_column == MAX_COLUMN
        {
            self.skipped += 1;
            return;
        }
        let mut arguments = format!(
            "Header:={}, MatchCase:={}",
            if header { "xlYes" } else { "xlNo" },
            boolean(match_case)
        );
        for (index, (column, sort)) in keys.iter().enumerate() {
            let (SortBy::Value(ascending) | SortBy::ValueTextAsNumbers(ascending)) = sort else {
                self.skipped += 1;
                return;
            };
            if !(range.first_column..=range.last_column).contains(column)
                || keys[..index].iter().any(|(other, _)| other == column)
            {
                self.skipped += 1;
                return;
            }
            let cell = CellRange {
                first_row: range.first_row,
                last_row: range.first_row,
                first_column: *column,
                last_column: *column,
            };
            let key = self.receiver(sheet, cell);
            let number = index + 1;
            let order = if *ascending {
                "xlAscending"
            } else {
                "xlDescending"
            };
            write!(arguments, ", Key{number}:={key}, Order{number}:={order}").unwrap();
            if matches!(sort, SortBy::ValueTextAsNumbers(_)) {
                write!(arguments, ", DataOption{number}:=xlSortTextAsNumbers").unwrap();
            }
        }
        if self.select_sheet(book, sheet) {
            self.write_range_action(sheet, range, &format!("Sort {arguments}"));
        }
    }

    fn record_format(
        &mut self,
        book: &Presentation,
        sheet: SlideId,
        ranges: &[CellRange],
        change: &StyleChange,
    ) {
        let (property, value): (&str, Cow<'_, str>) = match change {
            StyleChange::Font(Some(name))
                if !name.trim().is_empty() && name.len() <= 255 && !name.contains('\0') =>
            {
                ("Font.Name", "recordedText".into())
            }
            StyleChange::FontSize(size @ 100..=40900) => {
                ("Font.Size", (f64::from(*size) / 100.).to_string().into())
            }
            StyleChange::Bold(flag) => ("Font.Bold", boolean(*flag).into()),
            StyleChange::Italic(flag) => ("Font.Italic", boolean(*flag).into()),
            StyleChange::Strikethrough(flag) => ("Font.Strikethrough", boolean(*flag).into()),
            StyleChange::Underline(flag) => (
                "Font.Underline",
                underline(if *flag {
                    CellUnderline::Single
                } else {
                    CellUnderline::None
                })
                .into(),
            ),
            StyleChange::UnderlineKind(kind) => ("Font.Underline", underline(*kind).into()),
            StyleChange::Color(color) => ("Font.Color", rgb(*color).into()),
            StyleChange::Fill(Some(color)) => ("Interior.Color", rgb(*color).into()),
            StyleChange::ColorIndexed(_, 64) => ("Font.ColorIndex", "-4105".into()),
            StyleChange::ColorIndexed(_, i @ 8..=63) => {
                ("Font.ColorIndex", (i - 7).to_string().into())
            }
            StyleChange::FillIndexed(_, 65) => ("Interior.ColorIndex", "-4105".into()),
            StyleChange::FillIndexed(_, i @ 8..=63) => {
                ("Interior.ColorIndex", (i - 7).to_string().into())
            }
            StyleChange::Fill(None) => ("Interior.ColorIndex", "xlColorIndexNone".into()),
            StyleChange::NumberFormat(_) => ("NumberFormat", "recordedText".into()),
            StyleChange::HorizontalAlignment(align) => {
                ("HorizontalAlignment", horizontal_alignment(*align).into())
            }
            StyleChange::VerticalAlignment(align) => {
                ("VerticalAlignment", vertical_alignment(*align).into())
            }
            StyleChange::WrapText(flag) => ("WrapText", boolean(*flag).into()),
            StyleChange::ShrinkToFit(flag) => ("ShrinkToFit", boolean(*flag).into()),
            StyleChange::IndentLevel(level @ 0..=15) => ("IndentLevel", level.to_string().into()),
            StyleChange::Rotation(degrees @ 0..=90) => ("Orientation", degrees.to_string().into()),
            StyleChange::Rotation(degrees @ 91..=180) => {
                ("Orientation", (90 - i32::from(*degrees)).to_string().into())
            }
            StyleChange::Rotation(255) => ("Orientation", "xlVertical".into()),
            StyleChange::Locked(flag) => ("Locked", boolean(*flag).into()),
            StyleChange::FormulaHidden(flag) => ("FormulaHidden", boolean(*flag).into()),
            _ => {
                self.skipped += 1;
                return;
            }
        };
        if ranges.is_empty() || !self.select_sheet(book, sheet) {
            return;
        }
        if let StyleChange::Font(Some(text)) | StyleChange::NumberFormat(text) = change {
            self.write_text(text);
        }
        let assignment = format!("{property} = {value}");
        for &range in ranges {
            self.write_range_action(sheet, range, &assignment);
            if self.overflowed {
                return;
            }
        }
    }

    fn write_range_action(&mut self, sheet: SlideId, range: CellRange, action: &str) {
        let rows = range.last_row.saturating_sub(range.first_row) as usize + 1;
        let columns = range.last_column.saturating_sub(range.first_column) as usize + 1;
        if !self.reserve_writes(rows.saturating_mul(columns)) {
            return;
        }
        let receiver = self.receiver(sheet, range);
        writeln!(self.body, "    {receiver}.{action}").unwrap();
        self.overflowed |= self.body.len() > MAX_SOURCE_BYTES;
    }

    fn origin(&self, worksheet: SlideId) -> Option<(u32, u32)> {
        self.relative_origin
            .filter(|(sheet, _, _)| worksheet == *sheet)
            .map(|(_, row, column)| (row, column))
    }

    fn receiver(&self, sheet: SlideId, range: CellRange) -> String {
        if let Some((row, column)) = self.origin(sheet) {
            let row = i64::from(range.first_row) - i64::from(row);
            let column = i64::from(range.first_column) - i64::from(column);
            let rows = range.last_row.saturating_sub(range.first_row) + 1;
            let columns = range.last_column.saturating_sub(range.first_column) + 1;
            let mut receiver = format!("recordedOrigin.Offset({row}, {column})");
            if rows > 1 || columns > 1 {
                write!(receiver, ".Resize({rows}, {columns})").unwrap();
            }
            return receiver;
        }
        let first = ibis_doc_model::cell_name(range.first_column, range.first_row);
        let last = ibis_doc_model::cell_name(range.last_column, range.last_row);
        let address = if first == last {
            first
        } else {
            format!("{first}:{last}")
        };
        format!("recordedSheet.Range(\"{address}\")")
    }

    fn record_axis(
        &mut self,
        book: &Presentation,
        sheet: SlideId,
        axis: Axis,
        interval: std::ops::RangeInclusive<u32>,
        action: &str,
    ) {
        if !self.select_sheet(book, sheet) || !self.reserve_writes(interval.clone().count()) {
            return;
        }
        self.write_axis_action(sheet, axis, interval, action);
    }

    fn write_axis_action(
        &mut self,
        sheet: SlideId,
        axis: Axis,
        interval: std::ops::RangeInclusive<u32>,
        action: &str,
    ) {
        let first = *interval.start();
        let last = *interval.end();
        let (row, column) = self.origin(sheet).unwrap_or((0, 0));
        let (range, qualifier) = match axis {
            Axis::Rows => (
                CellRange {
                    first_row: first,
                    last_row: last,
                    first_column: column,
                    last_column: column,
                },
                "EntireRow",
            ),
            Axis::Columns => (
                CellRange {
                    first_row: row,
                    last_row: row,
                    first_column: first,
                    last_column: last,
                },
                "EntireColumn",
            ),
        };
        let receiver = self.receiver(sheet, range);
        writeln!(self.body, "    {receiver}.{qualifier}.{action}").unwrap();
        self.overflowed |= self.body.len() > MAX_SOURCE_BYTES;
    }

    fn worksheet_receiver(&self, sheet: SlideId) -> &'static str {
        if self.origin(sheet).is_some() {
            "recordedOrigin.Worksheet"
        } else {
            "recordedSheet"
        }
    }

    fn select_sheet(&mut self, book: &Presentation, sheet: SlideId) -> bool {
        if self.origin(sheet).is_some() || self.current_sheet == Some(sheet) {
            return true;
        }
        let Some(name) = self.sheet_name(book, sheet) else {
            self.skipped += 1;
            return false;
        };
        self.write_text(&name);
        self.body
            .push_str("    Set recordedSheet = ThisWorkbook.Worksheets(recordedText)\n");
        self.current_sheet = Some(sheet);
        true
    }

    fn sheet_name<'book>(
        &self,
        book: &'book Presentation,
        sheet: SlideId,
    ) -> Option<Cow<'book, str>> {
        self.renamed_in_batch
            .get(&sheet)
            .map(|name| Cow::Owned(name.clone()))
            .or_else(|| {
                ibis_doc_model::sheet_calc::worksheet_tabs(book)
                    .find_map(|(id, name)| (id == Some(sheet)).then_some(Cow::Borrowed(name)))
            })
    }

    fn reserve_writes(&mut self, count: usize) -> bool {
        self.cell_writes = self.cell_writes.saturating_add(count);
        self.overflowed |= self.cell_writes > MAX_CELL_WRITES;
        !self.overflowed
    }

    fn write_text(&mut self, text: &str) {
        self.write_text_to("recordedText", text);
    }

    fn write_text_to(&mut self, variable: &str, text: &str) {
        writeln!(self.body, "    {variable} = \"\"").unwrap();
        let mut ascii = String::new();
        for character in text.chars() {
            if character.is_ascii_graphic() || character == ' ' {
                if character == '"' {
                    ascii.push('"');
                }
                ascii.push(character);
                if ascii.len() >= 220 {
                    self.flush_ascii(variable, &mut ascii);
                }
            } else {
                self.flush_ascii(variable, &mut ascii);
                for &mut unit in character.encode_utf16(&mut [0; 2]) {
                    writeln!(
                        self.body,
                        "    {variable} = {variable} & ChrW({})",
                        unit as i16
                    )
                    .unwrap();
                }
            }
            if self.body.len() > MAX_SOURCE_BYTES {
                self.overflowed = true;
                return;
            }
        }
        self.flush_ascii(variable, &mut ascii);
    }

    fn flush_ascii(&mut self, variable: &str, ascii: &mut String) {
        if !ascii.is_empty() {
            writeln!(self.body, "    {variable} = {variable} & \"{ascii}\"").unwrap();
            ascii.clear();
        }
    }

    pub(super) fn append(&mut self, accepted: Self) {
        self.skipped = self.skipped.saturating_add(accepted.skipped);
        self.reserve_writes(accepted.cell_writes);
        self.overflowed |=
            accepted.overflowed || self.body.len() + accepted.body.len() > MAX_SOURCE_BYTES;
        if self.overflowed {
            self.body.clear();
        } else {
            self.body.push_str(&accepted.body);
            self.current_sheet = accepted.current_sheet;
            self.secondary_text |= accepted.secondary_text;
            self.third_text |= accepted.third_text;
        }
    }

    pub(super) fn overflowed(&self) -> bool {
        self.overflowed
    }

    pub(super) fn skipped(&self) -> usize {
        self.skipped
    }

    pub(super) fn draft(&self, previous: &str) -> Option<(String, String)> {
        if self.body.is_empty() || self.overflowed {
            return None;
        }
        let identifiers: std::collections::HashSet<_> = previous
            .split(|character: char| !character.is_alphanumeric() && character != '_')
            .map(str::to_ascii_lowercase)
            .collect();
        let name = (1..)
            .map(|index| format!("RecordedMacro{index}"))
            .find(|candidate| !identifiers.contains(&candidate.to_ascii_lowercase()))?;
        let relative = if self.relative_origin.is_some() {
            "    Dim recordedOrigin As Range\n    Set recordedOrigin = ActiveCell\n"
        } else {
            ""
        };
        let formulas = if self.secondary_text {
            "    Dim recordedText2 As String\n"
        } else {
            ""
        };
        let hyperlinks = if self.third_text {
            "    Dim recordedText3 As String\n"
        } else {
            ""
        };
        let source = format!(
            "{previous}\n\nPublic Sub {name}()\n    Dim recordedSheet As Worksheet\n    Dim recordedText As String\n{formulas}{hyperlinks}{relative}{}End Sub\n",
            self.body
        );
        Some((name, source))
    }
}

fn boolean(value: bool) -> &'static str {
    if value { "True" } else { "False" }
}

fn underline(kind: CellUnderline) -> &'static str {
    match kind {
        CellUnderline::None => "xlUnderlineStyleNone",
        CellUnderline::Single => "xlUnderlineStyleSingle",
        CellUnderline::Double => "xlUnderlineStyleDouble",
        CellUnderline::SingleAccounting => "xlUnderlineStyleSingleAccounting",
        CellUnderline::DoubleAccounting => "xlUnderlineStyleDoubleAccounting",
    }
}

fn horizontal_alignment(align: CellAlign) -> &'static str {
    match align {
        CellAlign::General => "xlHAlignGeneral",
        CellAlign::Left => "xlHAlignLeft",
        CellAlign::Center => "xlHAlignCenter",
        CellAlign::Right => "xlHAlignRight",
        CellAlign::Fill => "xlHAlignFill",
        CellAlign::Justify => "xlHAlignJustify",
        CellAlign::CenterAcross => "xlHAlignCenterAcrossSelection",
        CellAlign::Distributed => "xlHAlignDistributed",
    }
}

fn vertical_alignment(align: CellVerticalAlign) -> &'static str {
    match align {
        CellVerticalAlign::Top => "xlVAlignTop",
        CellVerticalAlign::Center => "xlVAlignCenter",
        CellVerticalAlign::Bottom => "xlVAlignBottom",
        CellVerticalAlign::Justify => "xlVAlignJustify",
        CellVerticalAlign::Distributed => "xlVAlignDistributed",
    }
}

fn rgb(color: Rgb) -> String {
    let [_, red, green, blue] = color.0.to_be_bytes();
    format!("RGB({red}, {green}, {blue})")
}

#[cfg(test)]
mod tests {
    use ibis_calc::CellError;
    use ibis_doc_model::{CellEdit, CellStyle, Document, PutCell};
    use ibis_formats::{Kind, blank};

    use super::*;

    #[test]
    fn vba_recorder_updates_a_hyperlink_without_resetting_its_cell_format() {
        let mut book = Document::new(blank(Kind::Workbook));
        let sheet = book.presentation().slides[0].id;
        let seed = r#"Sub Seed()
    ActiveSheet.Hyperlinks.Add Range("B2"), "https://example.org/external", , , "old"
    Range("B2").Font.Color = RGB(128, 50, 5)
End Sub"#;
        crate::vba_host::run_workbook_macro(&mut book, sheet, seed, "Seed", &[]).unwrap();
        let data = ibis_doc_model::sheet_calc::sheet_of_slide(&book.presentation().slides[0]).unwrap();
        let range = data.hyperlinks[0].range;
        let hyperlink = ibis_doc_model::Hyperlink {
            range, target: None, location: Some("Sheet1!D5".into()), tooltip: Some("明細".into()),
            display: Some("updated".into()),
        };
        let commands = [
            Command::Sheet(SheetCommand::SetCells { sheet, edits: vec![
                CellEdit { row: 1, column: 1, input: CellInput::Value(CellValue::Text("updated".into())) }
            ] }),
            Command::Sheet(SheetCommand::SetHyperlink { sheet, range, link: Some(hyperlink) }),
        ];
        let recorder = Recording::default().capture(&commands, book.presentation());
        assert_eq!(recorder.skipped(), 0);
        let (procedure, source) = recorder.draft("").unwrap();
        assert!(source.find(".SubAddress = ").unwrap() < source.find(".Address = ").unwrap());
        let mut expected = Document::new(book.presentation().clone());
        expected.execute(commands.to_vec()).unwrap();
        crate::vba_host::run_workbook_macro(&mut book, sheet, &source, &procedure, &[]).unwrap();
        assert_eq!(book.presentation(), expected.presentation());
    }

    #[test]
    fn vba_recorder_replays_local_names_and_hyperlinks_with_screen_tips() {
        let mut book = Document::new(blank(Kind::Workbook));
        let sheet = book.presentation().slides[0].id;
        let range = CellRange {
            first_row: 1,
            last_row: 1,
            first_column: 1,
            last_column: 1,
        };
        let hyperlink = ibis_doc_model::Hyperlink {
            range,
            target: None,
            location: Some("Sheet1!D5".into()),
            tooltip: Some("明細を参照".into()),
            display: None,
        };
        let commands = [
            SheetCommand::SetCells {
                sheet,
                edits: vec![CellEdit {
                    row: 1,
                    column: 1,
                    input: CellInput::Value(CellValue::Text("Existing label".into())),
                }],
            },
            SheetCommand::SetHyperlink {
                sheet,
                range,
                link: Some(hyperlink.clone()),
            },
            SheetCommand::SetNameWithVisibility {
                name: "SalesInput".into(),
                sheet: None,
                formula: "Sheet1!$B$2".into(),
                visible: false,
            },
            SheetCommand::SetName {
                name: "SalesInput".into(),
                sheet: Some(0),
                formula: Some("Sheet1!$D$5".into()),
            },
            SheetCommand::SetName {
                name: "SalesInput".into(),
                sheet: Some(0),
                formula: None,
            },
        ]
        .into_iter()
        .map(Command::Sheet)
        .collect::<Vec<_>>();
        let recording = Recording::default().capture(&commands, book.presentation());
        assert_eq!(recording.skipped(), 0);
        let (procedure, source) = recording.draft("").unwrap();
        crate::vba_host::run_workbook_macro(&mut book, sheet, &source, &procedure, &[]).unwrap();
        let data =
            ibis_doc_model::sheet_calc::sheet_of_slide(&book.presentation().slides[0]).unwrap();
        assert_eq!(data.hyperlinks, [hyperlink]);
        assert_eq!(
            data.cell(1, 1).unwrap().value,
            CellValue::Text("Existing label".into())
        );
        let names = &book.presentation().workbook.as_ref().unwrap().names;
        assert_eq!(names.len(), 1);
        assert!(names[0].hidden);
        assert_eq!(names[0].sheet, None);
    }

    #[test]
    fn vba_recorded_relative_references_follow_the_active_cell_and_shift_formulas() {
        let mut workbook = Document::new(blank(Kind::Workbook));
        let sheet = workbook.presentation().slides[0].id;
        let other = workbook.ids().new_slide_id();
        let shape = workbook.ids().new_shape_id();
        let selection = |row, column| WorkbookSelection {
            worksheet: sheet,
            row,
            column,
            areas: vec![CellRange {
                first_row: row,
                last_row: row,
                first_column: column,
                last_column: column,
            }],
            goto_scroll: None,
        };
        let set_cells = |sheet, edits| Command::Sheet(SheetCommand::SetCells { sheet, edits });
        let number = |row, column, value| CellEdit {
            row,
            column,
            input: CellInput::Value(CellValue::Number(value)),
        };
        workbook
            .execute(vec![
                Command::Sheet(SheetCommand::AddSheet {
                    index: 1,
                    name: "Fixed".into(),
                    sheet: other,
                    shape,
                }),
                set_cells(sheet, vec![number(0, 0, 5.)]),
            ])
            .unwrap();
        let edits = [
            set_cells(
                sheet,
                vec![
                    number(2, 2, 2.),
                    number(2, 1, 9.),
                    CellEdit {
                        row: 2,
                        column: 3,
                        input: CellInput::Formula("B3+$A$1".into()),
                    },
                ],
            ),
            Command::Sheet(SheetCommand::SetFormat {
                sheet,
                ranges: vec![CellRange {
                    first_row: 2,
                    last_row: 2,
                    first_column: 1,
                    last_column: 3,
                }],
                change: StyleChange::Bold(true),
            }),
            set_cells(other, vec![number(0, 0, 77.)]),
        ];
        let recorder =
            Recording::relative(&selection(2, 2)).capture(&edits, workbook.presentation());
        assert_eq!(recorder.skipped(), 0);
        let (name, source) = recorder.draft("").unwrap();
        assert!(source.contains("Set recordedOrigin = ActiveCell"));
        assert!(source.contains(".Formula2R1C1 = recordedText"));
        assert!(source.contains("recordedOrigin.Offset(0, -1).Resize(1, 3).Font.Bold"));
        let undo = workbook.undo_len();

        let mut runner = crate::vba_host::WorkbookMacro::load(&source).unwrap();
        runner.set_selection(Some(selection(0, 0)));
        assert!(runner.invoke(&mut workbook, sheet, &name, &[]).is_err());
        assert_eq!(workbook.undo_len(), undo);
        let data = |book: &Document, sheet| {
            ibis_doc_model::sheet_calc::sheet_of_slide(book.presentation().slide(sheet).unwrap())
                .unwrap()
                .clone()
        };
        assert_eq!(
            data(&workbook, sheet).cell(0, 0).unwrap().value,
            CellValue::Number(5.)
        );

        let mut runner = crate::vba_host::WorkbookMacro::load(&source).unwrap();
        runner.set_selection(Some(selection(7, 5)));
        runner
            .invoke(&mut workbook, sheet, &name, &[])
            .unwrap_or_else(|error| panic!("{error}\n{source}"));
        let shifted = data(&workbook, sheet);
        assert!(shifted.cell(2, 1).is_none());
        assert_eq!(shifted.cell(7, 4).unwrap().value, CellValue::Number(9.));
        let result = shifted.cell(7, 6).unwrap();
        assert_eq!(result.value, CellValue::Number(14.));
        assert_eq!(result.formula.as_deref(), Some("E8+$A$1"));
        assert!(shifted.styles[result.style as usize].bold);
        assert_eq!(
            data(&workbook, other).cell(0, 0).unwrap().value,
            CellValue::Number(77.)
        );
        assert_eq!(workbook.undo_len(), undo + 1);
    }

    #[test]
    fn vba_recorded_cell_edits_replay_in_order_without_replacing_the_draft() {
        let mut expected = Document::new(blank(Kind::Workbook));
        let first = expected.presentation().slides[0].id;
        let second = expected.ids().new_slide_id();
        let shape = expected.ids().new_shape_id();
        expected
            .execute(vec![Command::Sheet(SheetCommand::AddSheet {
                index: 1,
                name: "記録 \"2026\"".into(),
                sheet: second,
                shape,
            })])
            .unwrap();
        let mut actual = Document::new(expected.presentation().clone());
        let multiline = format!("First\r\nTab\t\"東京🥝\"{}", "a".repeat(300));
        let commands = vec![
            Command::Sheet(SheetCommand::SetCells {
                sheet: first,
                edits: vec![
                    CellEdit {
                        row: 0,
                        column: 0,
                        input: CellInput::Value(CellValue::Number(0.25)),
                    },
                    CellEdit {
                        row: 0,
                        column: 1,
                        input: CellInput::Formula("A1*4".into()),
                    },
                    CellEdit {
                        row: 0,
                        column: 2,
                        input: CellInput::Value(CellValue::Bool(true)),
                    },
                    CellEdit {
                        row: 0,
                        column: 3,
                        input: CellInput::Value(CellValue::Error(CellError::NA)),
                    },
                    CellEdit {
                        row: 0,
                        column: 4,
                        input: CellInput::Value(CellValue::Number(8.0)),
                    },
                ],
            }),
            Command::Sheet(SheetCommand::PasteCells {
                sheet: second,
                cells: vec![PutCell {
                    row: 1,
                    column: 30,
                    input: CellInput::Value(CellValue::Text(multiline.clone())),
                    style: Some(CellStyle::default()),
                }],
            }),
            Command::Sheet(SheetCommand::SetCells {
                sheet: first,
                edits: vec![CellEdit {
                    row: 0,
                    column: 4,
                    input: CellInput::Clear,
                }],
            }),
        ];

        let capture = Recording::default().capture(&commands, expected.presentation());
        expected.execute(commands).unwrap();
        let mut recording = Recording::default();
        recording.append(capture);
        assert_eq!(recording.skipped(), 1);
        let previous = "Option Explicit\nPublic Sub recordedmacro1()\n    Debug.Print 7\nEnd Sub\n";
        let (name, source) = recording.draft(previous).unwrap();
        assert_eq!(name, "RecordedMacro2");
        assert!(source.starts_with(previous));
        assert!(source.is_ascii());
        assert!(source.lines().all(|line| line.len() < 1024));

        let result = crate::vba_host::run_workbook_macro(&mut actual, second, &source, &name, &[]);
        assert!(result.is_ok(), "{result:?}\n{source}");
        assert_eq!(actual.undo_len(), 1);
        for (id, positions) in [
            (first, &[(0, 0), (0, 1), (0, 2), (0, 3), (0, 4)][..]),
            (second, &[(1, 30)][..]),
        ] {
            let sheet = |book: &Document| {
                ibis_doc_model::sheet_calc::sheet_of_slide(book.presentation().slide(id).unwrap())
                    .unwrap()
                    .clone()
            };
            let (expected, actual) = (sheet(&expected), sheet(&actual));
            for &(row, column) in positions {
                let read = |sheet: &ibis_doc_model::Sheet| {
                    sheet
                        .cell(row, column)
                        .map(|cell| (cell.value.clone(), cell.formula.clone()))
                };
                assert_eq!(read(&actual), read(&expected), "{row}, {column}");
            }
        }
    }

    #[test]
    fn vba_recording_refuses_empty_and_truncated_macros() {
        let mut recording = Recording::default();
        assert!(recording.draft("Sub Draft()\nEnd Sub").is_none());
        let expected = Document::new(blank(Kind::Workbook));
        let id = expected.presentation().slides[0].id;
        let capture = |text: String| {
            Recording::default().capture(
                &[Command::Sheet(SheetCommand::SetCells {
                    sheet: id,
                    edits: vec![CellEdit {
                        row: 0,
                        column: 0,
                        input: CellInput::Value(CellValue::Text(text)),
                    }],
                })],
                expected.presentation(),
            )
        };
        recording.append(capture("valid".into()));
        assert!(recording.draft("").is_some());
        recording.append(capture("x".repeat(MAX_SOURCE_BYTES)));
        assert!(recording.overflowed());
        assert!(recording.draft("Sub Draft()\nEnd Sub").is_none());
    }

    #[test]
    fn vba_recorded_formats_replay_ranges_and_preserve_their_cell_values() {
        let mut expected = Document::new(blank(Kind::Workbook));
        let sheet = expected.presentation().slides[0].id;
        let pair = CellRange {
            first_row: 1,
            last_row: 1,
            first_column: 1,
            last_column: 2,
        };
        let single = CellRange {
            last_column: 1,
            ..pair
        };
        let mut actual = Document::new(expected.presentation().clone());
        let format = |ranges, change| {
            Command::Sheet(SheetCommand::SetFormat {
                sheet,
                ranges,
                change,
            })
        };
        let commands = vec![
            Command::Sheet(SheetCommand::SetCells {
                sheet,
                edits: vec![CellEdit {
                    row: 1,
                    column: 1,
                    input: CellInput::Value(CellValue::Number(12.5)),
                }],
            }),
            format(vec![pair], StyleChange::Font(Some("游ゴシック".into()))),
            format(vec![pair], StyleChange::FontSize(1535)),
            format(vec![pair], StyleChange::Bold(true)),
            format(vec![pair], StyleChange::Italic(true)),
            format(vec![pair], StyleChange::Strikethrough(true)),
            format(
                vec![pair],
                StyleChange::UnderlineKind(CellUnderline::DoubleAccounting),
            ),
            format(vec![pair], StyleChange::Color(Rgb(0x123456))),
            format(vec![pair], StyleChange::ColorIndexed(Rgb(0x0000ff), 39)),
            format(vec![single], StyleChange::ColorIndexed(Rgb::BLACK, 64)),
            format(vec![pair], StyleChange::Fill(Some(Rgb(0xabcdef)))),
            format(vec![single], StyleChange::Fill(None)),
            format(vec![pair], StyleChange::FillIndexed(Rgb(0x0000ff), 39)),
            format(vec![single], StyleChange::FillIndexed(Rgb(0xffffff), 65)),
            format(vec![single], StyleChange::NumberFormat("0.00\"円\"".into())),
            format(
                vec![pair],
                StyleChange::HorizontalAlignment(CellAlign::CenterAcross),
            ),
            format(
                vec![single],
                StyleChange::VerticalAlignment(CellVerticalAlign::Distributed),
            ),
            format(vec![pair], StyleChange::Locked(false)),
            format(vec![pair], StyleChange::FormulaHidden(true)),
            format(vec![single], StyleChange::WrapText(true)),
            format(vec![pair], StyleChange::ShrinkToFit(true)),
            format(vec![single], StyleChange::IndentLevel(15)),
            format(vec![pair], StyleChange::Rotation(135)),
            format(vec![single], StyleChange::Rotation(255)),
        ];
        let recording = Recording::default().capture(&commands, expected.presentation());
        assert_eq!(recording.skipped(), 0);
        let (name, source) = recording.draft("Option Explicit").unwrap();
        assert!(source.contains(".Font.ColorIndex = 32"));
        assert!(source.contains(".Font.ColorIndex = -4105"));
        assert!(source.contains(".Interior.ColorIndex = 32"));
        assert!(source.contains(".Interior.ColorIndex = -4105"));
        expected.execute(commands).unwrap();
        crate::vba_host::run_workbook_macro(&mut actual, sheet, &source, &name, &[])
            .unwrap_or_else(|error| panic!("{error:?}\n{source}"));
        let states = [expected, actual].map(|book| {
            let data = ibis_doc_model::sheet_calc::sheet_of_slide(
                book.presentation().slide(sheet).unwrap(),
            )
            .unwrap();
            [1, 2].map(|column| {
                data.cell(1, column)
                    .map(|cell| (cell.value.clone(), cell.style.clone()))
            })
        });
        assert_eq!(states[0], states[1]);
    }

    #[test]
    fn vba_format_recording_tracks_skips_and_the_combined_write_limit() {
        let book = blank(Kind::Workbook);
        let sheet = book.slides[0].id;
        let span = CellRange {
            first_row: 0,
            last_row: MAX_CELL_WRITES as u32 / 2,
            first_column: 0,
            last_column: 0,
        };
        let format = |change| {
            Command::Sheet(SheetCommand::SetFormat {
                sheet,
                ranges: vec![span],
                change,
            })
        };
        let mut recording =
            Recording::default().capture(&[format(StyleChange::Gradient(None))], &book);
        assert_eq!(recording.skipped(), 1);
        assert!(recording.draft("").is_none());
        for change in [StyleChange::Italic(true), StyleChange::Italic(false)] {
            recording.append(recording.capture(&[format(change)], &book));
        }
        assert!(recording.overflowed());
        assert!(recording.draft("").is_none());
    }

    #[test]
    fn vba_recorder_replays_geometry_with_one_sheet_binding_across_edits() {
        let mut expected = Document::new(blank(Kind::Workbook));
        let sheet = expected.presentation().slides[0].id;
        let previous_merge = CellRange {
            first_row: 5,
            last_row: 5,
            first_column: 1,
            last_column: 3,
        };
        let new_merge = CellRange {
            first_row: 1,
            last_row: 1,
            first_column: 1,
            last_column: 2,
        };
        expected
            .execute(vec![Command::Sheet(SheetCommand::Merge {
                sheet,
                range: previous_merge,
                center: false,
            })])
            .unwrap();
        let mut actual = Document::new(expected.presentation().clone());
        let mut recording = Recording::default();
        for command in [
            SheetCommand::SetHidden {
                sheet,
                axis: Axis::Columns,
                first: 2,
                last: 3,
                hidden: true,
            },
            SheetCommand::SetHidden {
                sheet,
                axis: Axis::Rows,
                first: 7,
                last: 7,
                hidden: true,
            },
            SheetCommand::SetSize {
                sheet,
                axis: Axis::Rows,
                first: 4,
                last: 5,
                size: 23 * EMU_PER_POINT,
            },
            SheetCommand::SetSize {
                sheet,
                axis: Axis::Columns,
                first: 8,
                last: 9,
                size: (113. * ibis_formats::EXCEL_METRICS.pixel_pt() * EMU_PER_POINT as f64).round()
                    as ibis_doc_model::Emu,
            },
            SheetCommand::Merge {
                sheet,
                range: new_merge,
                center: true,
            },
            SheetCommand::Unmerge {
                sheet,
                range: previous_merge,
            },
        ] {
            let commands = vec![Command::Sheet(command)];
            recording.append(recording.capture(&commands, expected.presentation()));
            expected.execute(commands).unwrap();
        }
        assert_eq!(recording.skipped(), 0);
        let (procedure, source) = recording.draft("").unwrap();
        assert_eq!(source.matches("Set recordedSheet").count(), 1);
        crate::vba_host::run_workbook_macro(&mut actual, sheet, &source, &procedure, &[])
            .unwrap_or_else(|error| panic!("{error:?}\n{source}"));
        assert_eq!(actual.undo_len(), 1);
        let read = |book: Document| {
            ibis_doc_model::sheet_calc::sheet_of_slide(book.presentation().slide(sheet).unwrap())
                .unwrap()
                .clone()
        };
        let expected = read(expected);
        let actual = read(actual);
        assert_eq!(actual.merges, [new_merge]);
        assert_eq!(actual.merges, expected.merges);
        assert_eq!(actual.rows, expected.rows);
        assert_eq!(actual.columns, expected.columns);
        assert_eq!(actual.hidden_rows, expected.hidden_rows);
        assert_eq!(actual.hidden_columns, expected.hidden_columns);
        for column in new_merge.first_column..=new_merge.last_column {
            let alignment = |data: &ibis_doc_model::Sheet| {
                data.cell(new_merge.first_row, column)
                    .map(|cell| data.styles[cell.style as usize].align)
            };
            assert_eq!(alignment(&actual), alignment(&expected));
        }
        assert!(source.contains("Range(\"B2\").HorizontalAlignment = xlHAlignCenter"));
    }

    #[test]
    fn vba_recorder_replays_autofit_as_an_action_on_the_current_cell_contents() {
        let mut workbook = Document::new(blank(Kind::Workbook));
        let sheet = workbook.presentation().slides[0].id;
        let run = crate::vba_host::run_workbook_macro;
        run(
            &mut workbook,
            sheet,
            r#"
Sub Seed()
    Range("A1").Value = "an especially long value to measure"
    Range("A1").Font.Size = 24
End Sub
"#,
            "Seed",
            &[],
        )
        .unwrap();
        let mut recording = Recording::default();
        recording.append(recording.capture_auto_fit(
            workbook.presentation(),
            sheet,
            Axis::Rows,
            0,
            0,
        ));
        recording.append(recording.capture_auto_fit(
            workbook.presentation(),
            sheet,
            Axis::Columns,
            0,
            0,
        ));
        let (procedure, source) = recording.draft("").unwrap();
        assert!(source.contains(".EntireRow.AutoFit"));
        assert!(source.contains(".EntireColumn.AutoFit"));
        assert_eq!(recording.skipped(), 0);
        let mut comparison = Document::new(workbook.presentation().clone());
        run(
            &mut comparison,
            sheet,
            "Sub Fit()
Rows(1).AutoFit
Columns(1).AutoFit
End Sub",
            "Fit",
            &[],
        )
        .unwrap();
        run(&mut workbook, sheet, &source, &procedure, &[]).unwrap();
        let read = |book: &Document| {
            let content =
                ibis_doc_model::sheet_calc::sheet_of_slide(&book.presentation().slides[0]).unwrap();
            (content.rows[0], content.columns[0])
        };
        assert_eq!(read(&workbook), read(&comparison));
        assert_eq!(workbook.undo_len(), 2);
    }

    #[test]
    fn records_and_replays_a_multiarea_worksheet_selection() {
        use crate::vba_host::{WorkbookEventRuntime, WorkbookExecution, WorkbookMacro};
        use std::collections::BTreeMap;

        let mut document = Document::new(blank(Kind::Workbook));
        let sheet = document.presentation().slides[0].id;
        let areas = vec![
            CellRange {
                first_row: 1,
                last_row: 2,
                first_column: 1,
                last_column: 1,
            },
            CellRange {
                first_row: 5,
                last_row: 5,
                first_column: 4,
                last_column: 4,
            },
        ];
        let target = WorkbookSelection {
            worksheet: sheet,
            row: 1,
            column: 1,
            areas: areas.clone(),
            goto_scroll: None,
        };
        let recording = Recording::default().capture_selection(document.presentation(), &target);
        assert_eq!(recording.skipped(), 0);
        let (procedure, source) = recording.draft("").unwrap();
        assert!(source.contains("recordedSheet.Activate"));
        assert!(source.contains(
            "Application.Union(recordedSheet.Range(\"B2:B3\"), recordedSheet.Range(\"E6\")).Select"
        ));
        let mut runner = WorkbookMacro::load(&source).unwrap();
        let mut runtime = WorkbookEventRuntime::default();
        runtime
            .dispatch(
                &mut document,
                sheet,
                WorkbookExecution::Procedure {
                    runner: &mut runner,
                    procedure: &procedure,
                    form: None,
                    arguments: &mut [],
                },
                &mut BTreeMap::new(),
                None,
                &mut true,
            )
            .unwrap();
        assert_eq!(runtime.selection().unwrap().areas, areas);
        assert_eq!(document.undo_len(), 0);

        let too_many = WorkbookSelection {
            areas: vec![target.areas[0]; 31],
            ..target
        };
        let skipped = Recording::default().capture_selection(document.presentation(), &too_many);
        assert_eq!(skipped.skipped(), 1);
        assert!(skipped.draft("").is_none());
    }

    #[test]
    fn vba_recorder_keeps_data_and_unselected_rules_when_clearing_notes_and_validation() {
        let mut expected = Document::new(blank(Kind::Workbook));
        let sheet = expected.presentation().slides[0].id;
        let seed = r#"Sub Seed()
Range("B2").Value2 = 3
Range("B2").AddComment "legacy note"
Range("C2").AddComment "retain note"
Range("B2:C2").Validation.Add xlValidateWholeNumber, xlValidAlertStop, xlBetween, 1, 4
End Sub"#;
        crate::vba_host::run_workbook_macro(&mut expected, sheet, seed, "Seed", &[]).unwrap();
        let original = expected.presentation().clone();
        let mut actual = Document::new(original.clone());
        let area = CellRange {
            first_row: 1,
            last_row: 1,
            first_column: 1,
            last_column: 1,
        };
        let commands = [
            Command::Sheet(SheetCommand::ClearNotes {
                sheet,
                ranges: vec![area],
            }),
            Command::Sheet(SheetCommand::SetValidation {
                sheet,
                ranges: vec![area],
                rule: None,
            }),
        ];
        let recording = Recording::default().capture(&commands, expected.presentation());
        assert_eq!(recording.skipped(), 0);
        let (procedure, source) = recording.draft("").unwrap();
        assert!(source.contains("Range(\"B2\").ClearNotes"));
        assert!(source.contains("Range(\"B2\").Validation.Delete"));
        expected.execute(commands.to_vec()).unwrap();
        crate::vba_host::run_workbook_macro(&mut actual, sheet, &source, &procedure, &[])
            .unwrap_or_else(|error| panic!("{error:?}\n{source}"));
        assert_eq!(actual.presentation(), expected.presentation());
        assert!(actual.undo());
        assert_eq!(actual.presentation(), &original);
    }

    #[test]
    fn vba_recorder_replays_calculation_modes_and_multi_area_calculation() {
        let mut expected = Document::new(blank(Kind::Workbook));
        let sheet = expected.presentation().slides[0].id;
        let seed = r#"Sub Seed()
Range("A1").Value2 = 2
Range("B1").Formula = "=A1*3"
Range("D1").Formula = "=A1*4"
End Sub"#;
        crate::vba_host::run_workbook_macro(&mut expected, sheet, seed, "Seed", &[]).unwrap();
        let original = expected.presentation().clone();
        let mut actual = Document::new(original.clone());
        let cell = |column| CellRange {
            first_row: 0,
            last_row: 0,
            first_column: column,
            last_column: column,
        };
        let commands = [
            SheetCommand::SetCalculationMode {
                mode: CalcMode::Manual,
            },
            SheetCommand::SetCells {
                sheet,
                edits: vec![ibis_doc_model::CellEdit {
                    row: 0,
                    column: 0,
                    input: CellInput::Value(CellValue::Number(5.0)),
                }],
            },
            SheetCommand::CalculateRange {
                sheet,
                ranges: vec![cell(1), cell(3)],
                row_major: true,
            },
        ];
        let mut recording = Recording::default();
        for command in commands {
            let edits = vec![Command::Sheet(command)];
            recording.append(recording.capture(&edits, expected.presentation()));
            expected.execute(edits).unwrap();
        }
        assert_eq!(recording.skipped(), 0);
        let (procedure, source) = recording.draft("").unwrap();
        assert!(source.contains("Application.Calculation = xlCalculationManual"));
        assert!(source.contains("Application.Union(recordedSheet.Range(\"B1\"), recordedSheet.Range(\"D1\")).CalculateRowMajorOrder"));
        crate::vba_host::run_workbook_macro(&mut actual, sheet, &source, &procedure, &[])
            .unwrap_or_else(|error| panic!("{error:?}\n{source}"));
        assert_eq!(actual.presentation(), expected.presentation());
        assert_eq!(actual.undo_len(), 1);
        assert!(actual.undo());
        assert_eq!(actual.presentation(), &original);
        let commands = [
            Command::Sheet(SheetCommand::CalculateNow),
            Command::Sheet(SheetCommand::CalculateSheet { sheet }),
            Command::Sheet(SheetCommand::CalculateFullRebuild),
        ];
        let recording = Recording::default().capture(&commands, expected.presentation());
        let (_, source) = recording.draft("").unwrap();
        assert!(source.contains("Application.Calculate\n"));
        assert!(source.contains("recordedSheet.Calculate\n"));
        assert!(source.contains("Application.CalculateFullRebuild\n"));
    }

    #[test]
    fn vba_recorder_replays_same_sheet_cut_and_updates_dependent_formulas() {
        let mut expected = Document::new(blank(Kind::Workbook));
        let sheet = expected.presentation().slides[0].id;
        let seed = r#"Sub Seed()
Range("B2").Value2 = 3
Range("B2").NumberFormat = "0.00"
Range("B3").Formula = "=B2+1"
Range("D4").Formula = "=B3*2"
ActiveSheet.Hyperlinks.Add Range("F5"), "https://example.com", , , "link"
End Sub"#;
        crate::vba_host::run_workbook_macro(&mut expected, sheet, seed, "Seed", &[]).unwrap();
        let mut actual = Document::new(expected.presentation().clone());
        let original = expected.presentation().clone();
        let from = CellRange {
            first_row: 1,
            last_row: 2,
            first_column: 1,
            last_column: 1,
        };
        let commands = vec![Command::Sheet(SheetCommand::MoveCells {
            sheet,
            from,
            row: 2,
            column: 1,
        })];
        let recording = Recording::default().capture(&commands, expected.presentation());
        assert_eq!(recording.skipped(), 0);
        let (procedure, source) = recording.draft("").unwrap();
        assert!(source.contains("Range(\"B2:B3\").Cut Destination:=recordedSheet.Range(\"B3\")"));
        expected.execute(commands).unwrap();
        crate::vba_host::run_workbook_macro(&mut actual, sheet, &source, &procedure, &[])
            .unwrap_or_else(|error| panic!("{error:?}\n{source}"));
        assert_eq!(actual.presentation(), expected.presentation());
        assert_eq!(actual.undo_len(), 1);
        assert!(actual.undo());
        assert_eq!(actual.presentation(), &original);
        let overwrite = vec![Command::Sheet(SheetCommand::MoveCells {
            sheet,
            from,
            row: 4,
            column: 5,
        })];
        let recording = Recording::default().capture(&overwrite, actual.presentation());
        assert_eq!(recording.skipped(), 0);
        let (procedure, source) = recording.draft("").unwrap();
        assert!(expected.undo());
        expected.execute(overwrite).unwrap();
        crate::vba_host::run_workbook_macro(&mut actual, sheet, &source, &procedure, &[]).unwrap();
        assert_eq!(actual.presentation(), expected.presentation());
        let worksheet = ibis_doc_model::sheet_calc::sheet_of_slide(&actual.presentation().slides[0]).unwrap();
        assert!(worksheet.hyperlinks.is_empty());
    }

    #[test]
    fn vba_recorder_replays_the_table_totals_action_instead_of_static_cell_writes() {
        let mut document = Document::new(blank(Kind::Workbook));
        let sheet = document.presentation().slides[0].id;
        let seed = r#"
Sub Seed()
    Range("A1").Value2 = "Units"
    Range("A2").Value2 = 4
    Range("A3").Value2 = 9
    ActiveSheet.ListObjects.Add xlSrcRange, Range("A1:A3"), , xlYes
End Sub
"#;
        crate::vba_host::run_workbook_macro(&mut document, sheet, seed, "Seed", &[]).unwrap();
        let model = ibis_doc_model::sheet_calc::worksheet_by_id(document.presentation(), sheet).unwrap();
        let mut table = model.tables[0].clone();
        let edited = crate::table_design::change_table_totals_visibility(model, 0, &mut table, true).unwrap();
        let cells = edited.into_iter().map(|(row,column,input)| ibis_doc_model::PutCell { row, column, input, style: None }).collect();
        let command = Command::Sheet(SheetCommand::SetTable { sheet, index: 0, table: Some(table), cells });
        let trigger = Recording::default().capture(&[command], document.presentation());
        let (procedure, macro_code) = trigger.draft("").unwrap();
        assert!(macro_code.contains(".ListObjects(recordedText).ShowTotals = True"));
        crate::vba_host::run_workbook_macro(&mut document, sheet, &macro_code, &procedure, &[]).unwrap();
        let model = ibis_doc_model::sheet_calc::worksheet_by_id(document.presentation(), sheet).unwrap();
        assert_eq!(model.cell(3, 0).unwrap().value, CellValue::Number(13.));
    }

    #[test]
    fn vba_recorder_replays_local_paste_special_options() {
        use crate::clipboard::{PasteOp, PasteType};

        let mut document = Document::new(blank(Kind::Workbook));
        let sheet = document.presentation().slides[0].id;
        let seed = r#"
Sub Seed()
    Range("A1:B1").Value2 = Array(2, 4)
    Range("A3").Value2 = 10
    Range("A4").Value2 = 20
End Sub
"#;
        crate::vba_host::run_workbook_macro(&mut document, sheet, seed, "Seed", &[]).unwrap();
        let mut recording = Recording::default();
        let area = CellRange { first_row: 0, last_row: 0, first_column: 0, last_column: 1 };
        let snapshot = ibis_doc_model::sheet_calc::worksheet_by_id(document.presentation(), sheet).unwrap().clone();
        recording.remember_copy(Some((sheet, area, snapshot)));
        let clip = Clip {
            slide: sheet, range: area, cut: false, foreign: false, cut_elsewhere: false,
            origin: None, source: None, text: "2\t4".into(),
            cells: Vec::new(), validations: Vec::new(), cell_images: Vec::new(),
            col_widths: Vec::new(), comments: Vec::new(), merges: Vec::new(), spill_ghosts: Vec::new(),
        };
        let target = CellRange { first_row: 2, last_row: 3, first_column: 0, last_column: 0 };
        let options = PasteSpecialOptions {
            paste_type: PasteType::Values, operation: PasteOp::Add,
            skip_blanks: true, transpose: true,
        };
        let captured = recording.capture_paste_special(document.presentation(), &clip, sheet, target, options).unwrap();
        let (procedure, source) = captured.draft("").unwrap();
        assert!(source.contains("PasteSpecial Paste:=xlpastevalues, Operation:=xlpastespecialoperationadd, SkipBlanks:=True, Transpose:=True"));
        crate::vba_host::run_workbook_macro(&mut document, sheet, &source, &procedure, &[]).unwrap();
        let data = ibis_doc_model::sheet_calc::worksheet_by_id(document.presentation(), sheet).unwrap();
        assert_eq!(data.cell(2, 0).unwrap().value, CellValue::Number(12.));
        assert_eq!(data.cell(3, 0).unwrap().value, CellValue::Number(24.));
        assert!(recording.capture_paste_special(document.presentation(), &clip, sheet, target, options).is_none());
    }

    #[test]
    fn vba_recorder_replays_clearing_formats_links_and_outline_edits_as_one_undo() {
        let mut expected = Document::new(blank(Kind::Workbook));
        let sheet = expected.presentation().slides[0].id;
        let seed = r#"Sub Seed()
Range("B2").Value2 = 3
Range("B2").NumberFormat = "0.00"
ActiveSheet.Hyperlinks.Add Range("B3"), "https://example.com", , , "link"
End Sub"#;
        crate::vba_host::run_workbook_macro(&mut expected, sheet, seed, "Seed", &[]).unwrap();
        let mut actual = Document::new(expected.presentation().clone());
        let original = expected.presentation().clone();
        let cell = |row, column| CellRange {
            first_row: row,
            last_row: row,
            first_column: column,
            last_column: column,
        };
        let commands = [
            SheetCommand::ClearFormats {
                sheet,
                ranges: vec![cell(1, 1)],
            },
            SheetCommand::ClearHyperlinks {
                sheet,
                ranges: vec![cell(2, 1)],
            },
            SheetCommand::Group {
                sheet,
                axis: Axis::Rows,
                first: 1,
                last: 2,
            },
            SheetCommand::Group {
                sheet,
                axis: Axis::Rows,
                first: 2,
                last: 3,
            },
            SheetCommand::Ungroup {
                sheet,
                axis: Axis::Rows,
                first: 2,
                last: 3,
            },
            SheetCommand::SetOutlineLevel {
                sheet,
                axis: Axis::Columns,
                first: 2,
                last: 3,
                level: 2,
            },
        ];
        let mut recording = Recording::default();
        for command in commands {
            let edits = vec![Command::Sheet(command)];
            recording.append(recording.capture(&edits, expected.presentation()));
            expected.execute(edits).unwrap();
        }
        assert_eq!(recording.skipped(), 0);
        let (procedure, source) = recording.draft("").unwrap();
        assert!(source.contains(".ClearFormats"));
        assert!(source.contains(".ClearHyperlinks"));
        assert!(source.contains(".EntireRow.Ungroup"));
        assert!(source.contains(".EntireColumn.OutlineLevel = 3"));
        crate::vba_host::run_workbook_macro(&mut actual, sheet, &source, &procedure, &[])
            .unwrap_or_else(|error| panic!("{error:?}\n{source}"));
        assert_eq!(actual.presentation(), expected.presentation());
        assert_eq!(actual.undo_len(), 1);
        assert!(actual.undo());
        assert_eq!(actual.presentation(), &original);
    }

    #[test]
    fn vba_recorder_replays_subtotals_and_removes_them_as_one_macro() {
        let mut expected = Document::new(blank(Kind::Workbook));
        let sheet = expected.presentation().slides[0].id;
        crate::vba_host::run_workbook_macro(&mut expected, sheet, r#"
Sub Seed()
    Range("B2:C2").Value2 = Array("Group", "Amount")
    Range("B3:B4").Value2 = "North"
    Range("B5").Value2 = "South"
    Range("C3").Value2 = 2
    Range("C4").Value2 = 3
    Range("C5").Value2 = 4
End Sub
"#, "Seed", &[]).unwrap();
        let original = expected.presentation().clone();
        let mut actual = Document::new(original.clone());
        let range = CellRange { first_row: 1, last_row: 4, first_column: 1, last_column: 2 };
        let commands = [
            SheetCommand::ApplySubtotal {
                sheet,
                params: ibis_doc_model::sheet::SubtotalParams {
                    range,
                    group_by_column: 1,
                    function_code: 9,
                    subtotal_columns: vec![2],
                    replace_existing: true,
                    summary_below: true,
                    page_breaks: false,
                },
            },
            SheetCommand::RemoveSubtotal {
                sheet,
                range: CellRange { last_row: 7, ..range },
            },
        ];
        let mut recording = Recording::default();
        for command in commands {
            let commands = vec![Command::Sheet(command)];
            recording.append(recording.capture(&commands, expected.presentation()));
            expected.execute(commands).unwrap();
        }
        assert_eq!(recording.skipped(), 0);
        let (procedure, source) = recording.draft("").unwrap();
        assert!(source.contains(".Subtotal GroupBy:=1, Function:=xlSum, TotalList:=Array(2)"));
        assert!(source.contains(".RemoveSubtotal"));
        crate::vba_host::run_workbook_macro(&mut actual, sheet, &source, &procedure, &[])
            .unwrap_or_else(|error| panic!("{error:?}\n{source}"));
        assert_eq!(actual.presentation(), expected.presentation());
        assert_eq!(actual.undo_len(), 1);
        assert!(actual.undo());
        assert_eq!(actual.presentation(), &original);
    }

    #[test]
    fn vba_recorder_replays_plain_note_add_replace_and_delete() {
        let mut original = Document::new(blank(Kind::Workbook));
        let sheet = original.presentation().slides[0].id;
        crate::vba_host::run_workbook_macro(
            &mut original, sheet,
            "Sub Seed()\nRange(\"B2\").AddComment \"old long note\"\nRange(\"C3\").AddComment \"remove\"\nEnd Sub",
            "Seed", &[],
        ).unwrap();
        let model = ibis_doc_model::sheet_calc::worksheet_by_id(original.presentation(), sheet).unwrap();
        let mut replaced = model.comment_at(1, 1).unwrap().clone();
        replaced.text = "更新".into();
        let created = ibis_doc_model::sheet::SheetComment {
            row: 3, column: 3, text: "一行目\n二行目".into(), ..Default::default()
        };
        let edits = [
            SheetCommand::SetComment { sheet, row: 1, column: 1, comment: Some(replaced.clone()) },
            SheetCommand::SetComment { sheet, row: 2, column: 2, comment: None },
            SheetCommand::SetComment { sheet, row: 3, column: 3, comment: Some(created.clone()) },
        ].into_iter().map(Command::Sheet).collect::<Vec<_>>();
        let capture = Recording::default().capture(&edits, original.presentation());
        assert_eq!(capture.skipped(), 0);
        let (procedure, source) = capture.draft("").unwrap();
        let mut replay = Document::new(original.presentation().clone());
        crate::vba_host::run_workbook_macro(&mut replay, sheet, &source, &procedure, &[])
            .unwrap_or_else(|error| panic!("{error:?}\n{source}"));
        let model = ibis_doc_model::sheet_calc::worksheet_by_id(replay.presentation(), sheet).unwrap();
        assert_eq!(model.comment_at(1, 1), Some(&replaced));
        assert!(model.comment_at(2, 2).is_none());
        assert_eq!(model.comment_at(3, 3).unwrap().text, created.text);
        assert!(replay.undo());
        assert_eq!(replay.presentation(), original.presentation());
    }

    #[test]
    fn vba_recorder_replays_frozen_and_split_panes_on_the_recorded_sheet() {
        let mut original = Document::new(blank(Kind::Workbook));
        let first = original.presentation().slides[0].id;
        let second = ibis_doc_model::SlideId(first.0 + 31);
        let shape = ibis_doc_model::ShapeId(91);
        original.execute(vec![Command::Sheet(SheetCommand::AddSheet {
            sheet: second, shape, index: 1, name: "Panes".into(),
        })]).unwrap();
        let commands = [
            SheetCommand::Freeze { sheet: second, frozen: Some((1, 2)) },
            SheetCommand::SetZoom { sheet: second, zoom: Some(135) },
            SheetCommand::Freeze { sheet: second, frozen: None },
            SheetCommand::Split { sheet: second, split: Some((0, 4)) },
            SheetCommand::Freeze { sheet: second, frozen: None },
        ].into_iter().map(Command::Sheet).collect::<Vec<_>>();
        let capture = Recording::default().capture(&commands, original.presentation());
        assert_eq!(capture.skipped(), 0);
        let (procedure, source) = capture.draft("").unwrap();
        let mut actual = Document::new(original.presentation().clone());
        crate::vba_host::run_workbook_macro(&mut actual, first, &source, &procedure, &[])
            .unwrap_or_else(|error| panic!("{error:?}\n{source}"));
        let original_sheet = ibis_doc_model::sheet_calc::worksheet_by_id(actual.presentation(), first).unwrap();
        let target_sheet = ibis_doc_model::sheet_calc::worksheet_by_id(actual.presentation(), second).unwrap();
        assert_eq!((original_sheet.frozen, original_sheet.split, original_sheet.zoom), (None, None, None));
        assert_eq!((target_sheet.frozen, target_sheet.split, target_sheet.zoom), (None, Some((0, 4)), Some(135)));
        assert!(actual.undo());
        assert_eq!(actual.presentation(), original.presentation());
    }

    #[test]
    fn vba_recorder_replays_sheet_page_orientation_and_print_options() {
        let mut expected = Document::new(blank(Kind::Workbook));
        let sheet = expected.presentation().slides[0].id;
        let original = expected.presentation().clone();
        let print = SheetPrint {
            landscape: true,
            centered: (true, true),
            grid_lines: true,
            headings: true,
            black_and_white: true,
            draft: true,
            over_then_down: true,
            ..ibis_doc_model::sheet_calc::sheet_of_slide(&original.slides[0])
                .unwrap()
                .print
                .clone()
        };
        let commands = vec![Command::Sheet(SheetCommand::SetPrint {
            sheet,
            print,
            area: None,
        })];
        let captured = Recording::default().capture(&commands, &original);
        assert_eq!(captured.skipped(), 0);
        let (procedure, source) = captured.draft("").unwrap();
        assert!(source.contains(".PageSetup.Orientation = xlLandscape"));
        assert!(source.contains(".PageSetup.Order = xlOverThenDown"));
        assert!(source.contains(".PageSetup.Draft = True"));
        expected.execute(commands).unwrap();
        let mut actual = Document::new(original.clone());
        crate::vba_host::run_workbook_macro(&mut actual, sheet, &source, &procedure, &[])
            .unwrap_or_else(|error| panic!("{error:?}\n{source}"));
        assert_eq!(actual.presentation(), expected.presentation());
        assert_eq!(actual.undo_len(), 1);
        assert!(actual.undo());
        assert_eq!(actual.presentation(), &original);
    }

    #[test]
    fn vba_recorder_replays_print_areas_and_manual_page_breaks() {
        let mut expected = Document::new(blank(Kind::Workbook));
        let sheet = expected.presentation().slides[0].id;
        let read_print = |doc: &Document| {
            ibis_doc_model::sheet_calc::sheet_of_slide(doc.presentation().slide(sheet).unwrap())
                .unwrap()
                .print
                .clone()
        };
        let original = expected.presentation().clone();
        let mut first = read_print(&expected);
        first.row_breaks.push(9);
        first.column_breaks.push(6);
        let print_area = CellRange {
            first_row: 1,
            last_row: 12,
            first_column: 1,
            last_column: 7,
        };
        let mut last = first.clone();
        last.column_breaks.clear();
        let commands = [
            SheetCommand::SetPrint {
                sheet,
                print: first,
                area: Some(Some(print_area)),
            },
            SheetCommand::SetPrint {
                sheet,
                print: last,
                area: Some(None),
            },
        ]
        .map(Command::Sheet);
        let mut recording = Recording::default();
        for command in commands {
            let commands = vec![command];
            recording.append(recording.capture(&commands, expected.presentation()));
            expected.execute(commands).unwrap();
        }
        assert_eq!(recording.skipped(), 0);
        let (procedure, source) = recording.draft("").unwrap();
        assert!(source.contains(".EntireRow.PageBreak = xlPageBreakManual"));
        assert!(source.contains(".EntireColumn.PageBreak = xlPageBreakNone"));
        assert!(source.contains(".PageSetup.PrintArea = recordedSheet.Range(\"B2:H13\").Address"));
        assert!(source.contains(".PageSetup.PrintArea = False"));
        let mut actual = Document::new(original.clone());
        crate::vba_host::run_workbook_macro(&mut actual, sheet, &source, &procedure, &[])
            .unwrap_or_else(|error| panic!("{error:?}\n{source}"));
        assert_eq!(actual.presentation(), expected.presentation());
        assert_eq!(actual.undo_len(), 1);
        assert!(actual.undo());
        assert_eq!(actual.presentation(), &original);
    }

    #[test]
    fn vba_recorder_replays_worksheet_visibility_from_hidden_and_visible_tabs() {
        use ibis_doc_model::SheetState;

        let mut expected = Document::new(blank(Kind::Workbook));
        let first = expected.presentation().slides[0].id;
        let sheet = expected.ids().new_slide_id();
        let shape = expected.ids().new_shape_id();
        let second = expected.ids().new_slide_id();
        let second_shape = expected.ids().new_shape_id();
        expected.execute(vec![
            Command::Sheet(SheetCommand::AddSheet { sheet, shape, index: 1, name: "Hidden Start".into() }),
            Command::Sheet(SheetCommand::AddSheet { sheet: second, shape: second_shape, index: 2, name: "Hidden End".into() }),
            Command::Sheet(SheetCommand::HideSheet { sheet, index: 1, hidden: true, shape }),
        ]).unwrap();
        let original = expected.presentation().clone();
        let commands = [
            SheetCommand::HideSheet { sheet, index: 1, hidden: false, shape },
            SheetCommand::HideSheet { sheet, index: 1, hidden: true, shape },
            SheetCommand::SetSheetVisibility {
                sheet: second, index: 2, state: SheetState::VeryHidden, shape: second_shape,
            },
        ].map(Command::Sheet);
        expected.execute(commands.to_vec()).unwrap();

        let mut recording = Recording::default();
        recording.append(recording.capture(&commands, &original));
        assert_eq!(recording.skipped(), 0);
        let (procedure, source) = recording.draft("").unwrap();
        for constant in ["xlSheetVisible", "xlSheetHidden", "xlSheetVeryHidden"] {
            assert!(source.contains(&format!(".Visible = {constant}")));
        }
        let mut actual = Document::new(original);
        crate::vba_host::run_workbook_macro(&mut actual, first, &source, &procedure, &[]).unwrap();
        let states = |document: &Document| {
            document.presentation().workbook.as_ref().unwrap().sheets
                .iter().map(|entry| (entry.name.clone(), entry.state)).collect::<Vec<_>>()
        };
        assert_eq!(states(&actual), states(&expected));
    }

    #[test]
    fn vba_recorder_replays_sheet_moves_in_order_with_renamed_anchors() {
        let mut expected = Document::new(blank(Kind::Workbook));
        let first = expected.presentation().slides[0].id;
        let second = expected.ids().new_slide_id();
        let third = expected.ids().new_slide_id();
        let second_shape = expected.ids().new_shape_id();
        let third_shape = expected.ids().new_shape_id();
        expected
            .execute(vec![
                Command::Sheet(SheetCommand::AddSheet {
                    index: 1,
                    sheet: second,
                    name: "Second".into(),
                    shape: second_shape,
                }),
                Command::Sheet(SheetCommand::AddSheet {
                    index: 2,
                    sheet: third,
                    name: "Third".into(),
                    shape: third_shape,
                }),
            ])
            .unwrap();
        let original = expected.presentation().clone();
        let commands = [
            SheetCommand::MoveSheet {
                sheet: first,
                to: 2,
            },
            SheetCommand::RenameSheet {
                sheet: second,
                name: "月次集計".into(),
            },
            SheetCommand::MoveSheet {
                sheet: third,
                to: 0,
            },
            SheetCommand::MoveSheet {
                sheet: first,
                to: 1,
            },
        ]
        .map(Command::Sheet);
        expected.execute(commands.to_vec()).unwrap();

        let selection = WorkbookSelection {
            worksheet: first,
            row: 0,
            column: 0,
            areas: Vec::new(),
            goto_scroll: None,
        };
        for mut recording in [Recording::default(), Recording::relative(&selection)] {
            recording.append(recording.capture(&commands, &original));
            assert_eq!(recording.skipped(), 0);
            let (procedure, source) = recording.draft("").unwrap();
            assert_eq!(source.matches(".Move After:=").count(), 1);
            assert_eq!(source.matches(".Move Before:=").count(), 2);
            let mut actual = Document::new(original.clone());
            let mut runner = crate::vba_host::WorkbookMacro::load(&source).unwrap();
            runner.set_selection(Some(selection.clone()));
            runner
                .invoke(&mut actual, first, &procedure, &[])
                .unwrap_or_else(|error| panic!("{error:?}\n{source}"));
            assert_eq!(actual.presentation(), expected.presentation());
            assert_eq!(actual.undo_len(), 1);
            assert!(actual.undo());
            assert_eq!(actual.presentation(), &original);
        }
    }

    #[test]
    fn vba_recorder_replays_copied_sheets_and_edits_the_new_worksheet() {
        let mut expected = Document::new(blank(Kind::Workbook));
        let first = expected.presentation().slides[0].id;
        let copy = expected.ids().new_slide_id();
        let shape = expected.ids().new_shape_id();
        expected.execute(vec![Command::Sheet(SheetCommand::SetCells {
            sheet: first,
            edits: vec![CellEdit {
                row: 0, column: 0, input: CellInput::Value(CellValue::Number(42.)),
            }],
        })]).unwrap();
        let original = expected.presentation().clone();
        let commands = [
            SheetCommand::CopySheet { sheet: first, name: "月次控え".into(), new_slide: copy, shape },
            SheetCommand::SetCells {
                sheet: copy,
                edits: vec![CellEdit {
                    row: 0, column: 1, input: CellInput::Formula("A1+1".into()),
                }],
            },
            SheetCommand::MoveSheet { sheet: copy, to: 0 },
        ].map(Command::Sheet);
        expected.execute(commands.to_vec()).unwrap();
        let mut recording = Recording::default();
        recording.append(recording.capture(&commands, &original));
        assert_eq!(recording.skipped(), 0);
        let (procedure, source) = recording.draft("").unwrap();
        assert!(source.contains(".Copy After:="));
        let mut actual = Document::new(original.clone());
        crate::vba_host::run_workbook_macro(&mut actual, first, &source, &procedure, &[])
            .unwrap_or_else(|error| panic!("{error:?}\n{source}"));
        let book = actual.presentation().workbook.as_ref().unwrap();
        assert_eq!(book.sheets[0].name, "月次控え");
        let copied = ibis_doc_model::sheet_calc::worksheet_by_id(
            actual.presentation(), book.sheets[0].worksheet_id().unwrap(),
        ).unwrap();
        assert_eq!(copied.cell(0, 0).unwrap().value, CellValue::Number(42.));
        assert_eq!(copied.cell(0, 1).unwrap().value, CellValue::Number(43.));
        assert_eq!(actual.undo_len(), 1);
        assert!(actual.undo());
        assert_eq!(actual.presentation().slides, original.slides);
        assert_eq!(actual.presentation().workbook, original.workbook);
    }

    #[test]
    fn vba_recorder_replays_sheet_renames_and_tab_colors_in_one_batch() {
        let mut expected = Document::new(blank(Kind::Workbook));
        let first = expected.presentation().slides[0].id;
        let second = expected.ids().new_slide_id();
        let shape = expected.ids().new_shape_id();
        expected
            .execute(vec![Command::Sheet(SheetCommand::AddSheet {
                index: 1,
                sheet: second,
                name: "Second".into(),
                shape,
            })])
            .unwrap();
        let original = expected.presentation().clone();
        let commands = [
            SheetCommand::SetTabColor {
                sheet: first,
                color: Some(Rgb(0xabcdef)),
            },
            SheetCommand::RenameSheet {
                sheet: first,
                name: "月次 \"集計\"".into(),
            },
            SheetCommand::SetTabColor {
                sheet: second,
                color: Some(Rgb(0x123456)),
            },
            SheetCommand::SetIndexedTabColor {
                sheet: second,
                index: 32,
            },
            SheetCommand::SetTabColor {
                sheet: first,
                color: None,
            },
        ]
        .map(Command::Sheet);
        expected.execute(commands.to_vec()).unwrap();

        let selection = WorkbookSelection {
            worksheet: second,
            row: 2,
            column: 3,
            areas: Vec::new(),
            goto_scroll: None,
        };
        for mut recording in [Recording::default(), Recording::relative(&selection)] {
            recording.append(recording.capture(&commands, &original));
            assert_eq!(recording.skipped(), 0);
            let (procedure, source) = recording.draft("").unwrap();
            assert!(source.contains(".Tab.Color = RGB(18, 52, 86)"));
            assert!(source.contains(".Tab.ColorIndex = 32"));
            assert!(source.contains(".Tab.ColorIndex = xlColorIndexNone"));
            let mut actual = Document::new(original.clone());
            let mut runner = crate::vba_host::WorkbookMacro::load(&source).unwrap();
            runner.set_selection(Some(selection.clone()));
            runner
                .invoke(&mut actual, second, &procedure, &[])
                .unwrap_or_else(|error| panic!("{error:?}\n{source}"));
            assert_eq!(actual.presentation(), expected.presentation());
            assert_eq!(actual.undo_len(), 1);
            assert!(actual.undo());
            assert_eq!(actual.presentation(), &original);
        }
    }

    #[test]
    fn vba_recorder_replays_value_sorts_with_relative_keys_and_named_options() {
        let mut expected = Document::new(blank(Kind::Workbook));
        let sheet = expected.presentation().slides[0].id;
        let source = r#"Sub Seed()
        Range("B2").Value2 = "Group"
        Range("C2").Value2 = "ID"
        Range("D2").Value2 = "Payload"
        Range("B3").Value2 = "g"
        Range("C3").Value2 = "2"
        Range("D3").Value2 = "Two"
        Range("B4").Value2 = "G"
        Range("C4").Value2 = "3"
        Range("D4").Value2 = "Capital"
        Range("B5").Value2 = "g"
        Range("C5").Value2 = "11"
        Range("D5").Value2 = "Eleven"
        End Sub"#;
        crate::vba_host::run_workbook_macro(&mut expected, sheet, source, "Seed", &[]).unwrap();
        let original = expected.presentation().clone();
        let range = CellRange {
            first_row: 1,
            last_row: 4,
            first_column: 1,
            last_column: 3,
        };
        let commands = [Command::Sheet(SheetCommand::SortByKeys {
            sheet,
            range,
            keys: vec![
                (1, SortBy::Value(true)),
                (2, SortBy::ValueTextAsNumbers(false)),
            ],
            header: true,
            match_case: true,
        })];
        expected.execute(commands.to_vec()).unwrap();
        let selection = WorkbookSelection {
            worksheet: sheet,
            row: 0,
            column: 0,
            areas: Vec::new(),
            goto_scroll: None,
        };
        for mut recording in [Recording::default(), Recording::relative(&selection)] {
            recording.append(recording.capture(&commands, &original));
            assert_eq!(recording.skipped(), 0);
            let (procedure, source) = recording.draft("").unwrap();
            assert!(source.contains("Header:=xlYes, MatchCase:=True"));
            assert!(source.contains("Order2:=xlDescending, DataOption2:=xlSortTextAsNumbers"));
            let mut actual = Document::new(original.clone());
            let mut runner = crate::vba_host::WorkbookMacro::load(&source).unwrap();
            runner.set_selection(Some(selection.clone()));
            runner
                .invoke(&mut actual, sheet, &procedure, &[])
                .unwrap_or_else(|error| panic!("{error:?}\n{source}"));
            assert_eq!(actual.presentation(), expected.presentation());
            assert_eq!(actual.undo_len(), 1);
            assert!(actual.undo());
            assert_eq!(actual.presentation(), &original);
        }
        let unsupported = [Command::Sheet(SheetCommand::SortByKeys {
            sheet,
            range,
            keys: vec![(
                1,
                SortBy::CellColor {
                    color: None,
                    top: false,
                },
            )],
            header: true,
            match_case: false,
        })];
        let captured = Recording::default().capture(&unsupported, &original);
        assert_eq!(captured.skipped(), 1);
        assert!(captured.draft("").is_none());
    }

    #[test]
    fn vba_recorder_replays_complete_row_and_column_deletion() {
        let mut expected = Document::new(blank(Kind::Workbook));
        let sheet = expected.presentation().slides[0].id;
        let seed = r#"Sub Seed()
Range("A1:B1").Value2 = Array(1, 2)
Range("A2:B2").Value2 = Array(3, 4)
Range("A3:B3").Value2 = Array(5, 6)
Range("C3").Formula = "=B3+1"
End Sub"#;
        crate::vba_host::run_workbook_macro(&mut expected, sheet, seed, "Seed", &[]).unwrap();
        let mut actual = Document::new(expected.presentation().clone());
        let mut recording = Recording::default();
        for (axis, at) in [(Axis::Rows, 1), (Axis::Columns, 0)] {
            let commands = vec![Command::Sheet(SheetCommand::Delete {
                sheet,
                axis,
                at,
                count: 1,
            })];
            recording.append(recording.capture(&commands, expected.presentation()));
            expected.execute(commands).unwrap();
        }
        assert_eq!(recording.skipped(), 0);
        let (procedure, source) = recording.draft("").unwrap();
        assert!(source.contains("Range(\"A2\").EntireRow.Delete"));
        assert!(source.contains("Range(\"A1\").EntireColumn.Delete"));
        crate::vba_host::run_workbook_macro(&mut actual, sheet, &source, &procedure, &[])
            .unwrap_or_else(|error| panic!("{error:?}\n{source}"));
        assert_eq!(actual.undo_len(), 1);
        assert_eq!(actual.presentation(), expected.presentation());
    }

    #[test]
    fn vba_recorder_replays_cell_deletion_in_both_shift_directions() {
        let mut expected = Document::new(blank(Kind::Workbook));
        let sheet = expected.presentation().slides[0].id;
        let seed = r#"Sub Seed()
Range("A1:A3").Value2 = Application.Transpose(Array(1, 2, 3))
Range("D1:F1").Value2 = Array(4, 5, 6)
Range("D1").NumberFormat = "0.00"
Range("G1").Formula = "=F1"
End Sub"#;
        crate::vba_host::run_workbook_macro(&mut expected, sheet, seed, "Seed", &[]).unwrap();
        let mut actual = Document::new(expected.presentation().clone());
        let mut recording = Recording::default();
        for (row, column, down) in [(0, 0, true), (0, 4, false)] {
            let range = CellRange {
                first_row: row,
                last_row: row,
                first_column: column,
                last_column: column,
            };
            let commands = vec![Command::Sheet(SheetCommand::InsertOrDeleteCells {
                sheet,
                range,
                down,
                insert: false,
            })];
            recording.append(recording.capture(&commands, expected.presentation()));
            expected.execute(commands).unwrap();
        }
        assert_eq!(recording.skipped(), 0);
        let (procedure, source) = recording.draft("").unwrap();
        assert!(source.contains("Range(\"A1\").Delete Shift:=xlShiftUp"));
        assert!(source.contains("Range(\"E1\").Delete Shift:=xlShiftToLeft"));
        crate::vba_host::run_workbook_macro(&mut actual, sheet, &source, &procedure, &[])
            .unwrap_or_else(|error| panic!("{error:?}\n{source}"));
        assert_eq!(actual.undo_len(), 1);
        let read = |book: &Document| {
            let contents = ibis_doc_model::sheet_calc::sheet_of_slide(
                book.presentation().slide(sheet).unwrap(),
            )
            .unwrap();
            let cell = |row, column| contents.cell(row, column).unwrap().clone();
            [cell(0, 0), cell(1, 0), cell(0, 3), cell(0, 4), cell(0, 5)]
        };
        assert_eq!(read(&actual), read(&expected));
        assert_eq!(read(&actual)[0].value, CellValue::Number(2.0));
        assert_eq!(read(&actual)[4].formula.as_deref(), Some("E1"));
    }

    #[test]
    fn vba_recorder_skips_column_sizes_that_would_hide_or_exceed_excel_limits() {
        let book = blank(Kind::Workbook);
        let sheet = book.slides[0].id;
        let width = |size| {
            Command::Sheet(SheetCommand::SetSize {
                sheet,
                axis: Axis::Columns,
                first: 1,
                last: 1,
                size,
            })
        };
        let recording = Recording::default()
            .capture(&[width(1), width(10_000 * EMU_PER_POINT), width(0)], &book);
        assert_eq!(recording.skipped(), 2);
        let (_, source) = recording.draft("").unwrap();
        assert_eq!(source.matches(".ColumnWidth =").count(), 1);
        assert!(source.contains(".ColumnWidth = 0\n"));
    }
}
