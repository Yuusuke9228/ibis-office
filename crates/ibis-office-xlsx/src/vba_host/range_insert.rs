// SPDX-License-Identifier: AGPL-3.0-only

use ibis_doc_model::{
    CellEdit, CellInput, CellRange, Command, SheetCommand,
    sheet_command::{Axis, PutCell},
};
use ibis_vba::{HostError, Value};

use super::{
    MAX_CELL_WRITES, MAX_COLUMN, MAX_ROW, RangeObject, WorksheetHost, XL_DOWN, XL_TO_RIGHT,
    range_count, range_geometry_argument, range_remove_duplicates::has_unmovable_content_except_table,
};

// An omitted Shift moves along the shorter dimension. Equal sides shift vertically.
pub(super) fn default_shift_is_vertical(area: CellRange) -> bool {
    area.last_column - area.first_column >= area.last_row - area.first_row
}

impl WorksheetHost<'_> {
    pub(super) fn shift_sheet(
        &self,
        destination: Option<ibis_vba::ObjectHandle>,
        worksheet: ibis_doc_model::SlideId,
    ) -> Result<&ibis_doc_model::Sheet, HostError> {
        match destination {
            Some(handle) => Ok(self.ranges.opened_workbooks.paste_target(handle)?.2),
            None => self.sheet(worksheet),
        }
    }

    pub(super) fn apply_range_shift(
        &mut self,
        range: &RangeObject,
        destination: Option<ibis_vba::ObjectHandle>,
        area: CellRange,
        commands: Vec<Command>,
        cost: usize,
    ) -> Result<(), HostError> {
        if let Some(handle) = destination {
            let (book, _, _, _) = self.ranges.opened_workbooks.paste_target(handle)?;
            return self.edit_added_workbook(book, commands, cost, self.text_bytes);
        }
        self.apply_cell_edits(range.worksheet, Some(&[area]), Vec::new(), 0, commands)?;
        self.writes += cost;
        Ok(())
    }

    pub(super) fn insert_range_cells(
        &mut self,
        range: &RangeObject,
        destination: Option<ibis_vba::ObjectHandle>,
        arguments: &[Value],
    ) -> Result<Option<Value>, HostError> {
        if arguments.len() > 2 {
            return Err(HostError::new(
                450,
                "Range.Insert takes at most two arguments",
            ));
        }
        let &[area] = range.areas.as_ref() else {
            return Err(HostError::new(
                1004,
                "Range.Insert requires a contiguous range",
            ));
        };
        let rows = area.first_column == 0 && area.last_column == MAX_COLUMN;
        let columns = area.first_row == 0 && area.last_row == MAX_ROW;
        if rows && columns {
            return Err(HostError::new(
                1004,
                "Range.Insert cannot insert an entire worksheet",
            ));
        }
        let shift = range_geometry_argument(arguments.first())?;
        let after = match range_geometry_argument(arguments.get(1))? {
            None | Some(0) => false,
            Some(1) => true,
            _ => return Err(HostError::new(1004, "Invalid Range.Insert CopyOrigin")),
        };
        let sheet = self.shift_sheet(destination, range.worksheet)?;
        if sheet.protection.is_some() {
            return Err(HostError::new(
                1004,
                "Worksheet protection restricts inserting cells",
            ));
        }
        if rows || columns {
            let expected = if rows { XL_DOWN } else { XL_TO_RIGHT };
            if shift.is_some_and(|direction| direction != expected) {
                return Err(HostError::new(
                    1004,
                    "Shift does not agree with the entire row or column",
                ));
            }
            let axis = if rows { Axis::Rows } else { Axis::Columns };
            return self.insert_whole_lines(range, destination, area, axis, after);
        }
        let down = match shift {
            None => default_shift_is_vertical(area),
            Some(XL_DOWN) => true,
            Some(XL_TO_RIGHT) => false,
            _ => {
                return Err(HostError::new(
                    1004,
                    "Range.Insert requires xlShiftDown or xlShiftToRight",
                ));
            }
        };
        let (commands, writes) = self.prepare_insert_on(sheet, range.worksheet, area, down, after, None)?;
        self.apply_range_shift(range, destination, area, commands, writes)?;
        Ok(Some(Value::Empty))
    }

    pub(super) fn prepare_partial_insert(
        &self,
        worksheet: ibis_doc_model::SlideId,
        area: CellRange,
        down: bool,
        after: bool,
        table: Option<usize>,
    ) -> Result<(Vec<Command>, usize), HostError> {
        self.prepare_insert_on(self.sheet(worksheet)?, worksheet, area, down, after, table)
    }

    fn prepare_insert_on(
        &self,
        sheet: &ibis_doc_model::Sheet,
        worksheet: ibis_doc_model::SlideId,
        area: CellRange,
        down: bool,
        after: bool,
        table: Option<usize>,
    ) -> Result<(Vec<Command>, usize), HostError> {
        let (band, count, axis_limit, first) = if down {
            (
                CellRange {
                    last_row: MAX_ROW,
                    ..area
                },
                area.last_row - area.first_row + 1,
                sheet.rows.len() as u32,
                area.first_row,
            )
        } else {
            (
                CellRange {
                    last_column: MAX_COLUMN,
                    ..area
                },
                area.last_column - area.first_column + 1,
                sheet.columns.len() as u32,
                area.first_column,
            )
        };
        if has_unmovable_content_except_table(sheet, band, table) {
            return Err(HostError::new(
                1004,
                "Range.Insert cannot shift this worksheet content",
            ));
        }
        let capacity = MAX_CELL_WRITES - self.writes;
        let inserted = range_count(area);
        if inserted > capacity as u64 {
            return Err(HostError::new(28, "VBA cell write limit exceeded"));
        }
        let remaining = capacity - inserted as usize;
        let mut moved = 0;
        let mut last_destination = first + count - 1;
        let maximum = if down { MAX_ROW } else { MAX_COLUMN };
        for cell in sheet.cells_in_rows(band.first_row, band.last_row) {
            if !band.contains_cell(cell.row, cell.column) {
                continue;
            }
            let position = if down { cell.row } else { cell.column };
            let destination = position + count;
            if destination > maximum {
                return Err(HostError::new(
                    1004,
                    "Range.Insert would push cells off the worksheet",
                ));
            }
            last_destination = last_destination.max(destination);
            moved += 1;
            if moved > remaining {
                return Err(HostError::new(28, "VBA cell write limit exceeded"));
            }
        }
        // The following neighbor will move before the format is applied. Read
        // it from the pre-insert sheet, alongside any unaffected preceding cell.
        let origin = if after {
            Some(first)
        } else {
            first.checked_sub(1)
        };
        let mut formats = Vec::new();
        if let Some(origin) = origin {
            for row in area.first_row..=area.last_row {
                for column in area.first_column..=area.last_column {
                    let (origin_row, origin_column) = if down {
                        (origin, column)
                    } else {
                        (row, origin)
                    };
                    let Some(style) = sheet
                        .cell(origin_row, origin_column)
                        .filter(|cell| cell.style != 0)
                        .and_then(|cell| sheet.styles.get(cell.style as usize))
                    else {
                        continue;
                    };
                    formats.push(PutCell {
                        row,
                        column,
                        input: CellInput::Clear,
                        style: Some(style.clone()),
                    });
                }
            }
        }
        let mut commands = Vec::new();
        if last_destination >= axis_limit {
            // Materialize the worksheet extent before the model shifts cells.
            // This coordinate lies past the existing rows or columns.
            let (row, column) = if down {
                (last_destination, area.first_column)
            } else {
                (area.first_row, last_destination)
            };
            commands.push(Command::Sheet(SheetCommand::SetCells {
                sheet: worksheet,
                edits: vec![CellEdit {
                    row,
                    column,
                    input: CellInput::Clear,
                }],
            }));
        }
        commands.push(Command::Sheet(SheetCommand::InsertOrDeleteCells {
            sheet: worksheet,
            range: area,
            down,
            insert: true,
        }));
        if !formats.is_empty() {
            commands.push(Command::Sheet(SheetCommand::PasteCells {
                sheet: worksheet,
                cells: formats,
            }));
        }
        Ok((commands, inserted as usize + moved))
    }

    fn insert_whole_lines(
        &mut self,
        range: &RangeObject,
        destination: Option<ibis_vba::ObjectHandle>,
        area: CellRange,
        axis: Axis,
        after: bool,
    ) -> Result<Option<Value>, HostError> {
        let sheet = self.shift_sheet(destination, range.worksheet)?;
        let (first, last, materialized, max) = match axis {
            Axis::Rows => (area.first_row, area.last_row, sheet.rows.len(), MAX_ROW),
            Axis::Columns => (
                area.first_column,
                area.last_column,
                sheet.columns.len(),
                MAX_COLUMN,
            ),
        };
        if sheet.legacy_array_regions.values().any(|area| match axis {
            Axis::Rows => area.last_row >= first,
            Axis::Columns => area.last_column >= first,
        }) {
            return Err(HostError::new(
                1004,
                "Range.Insert cannot move a legacy array formula",
            ));
        }
        let count = last - first + 1;
        if first as usize > materialized || materialized + count as usize > max as usize + 1 {
            return Err(HostError::new(
                1004,
                "Range.Insert exceeds the worksheet dimensions",
            ));
        }
        if sheet.pivots.iter().any(|pivot| {
            let pivot = crate::pivot_protect::area(pivot);
            let (start, end) = match axis {
                Axis::Rows => (pivot.first_row, pivot.last_row),
                Axis::Columns => (pivot.first_column, pivot.last_column),
            };
            start < first && first <= end
        }) {
            return Err(HostError::new(
                1004,
                "Inserting these lines affects a pivot table",
            ));
        }

        let coordinate = |cell: &ibis_doc_model::SheetCell| match axis {
            Axis::Rows => cell.row,
            Axis::Columns => cell.column,
        };
        let exhausted = || HostError::new(28, "VBA cell write limit exceeded");
        let budget = MAX_CELL_WRITES - self.writes;
        let move_budget = budget.checked_sub(count as usize).ok_or_else(exhausted)?;
        let moved = sheet
            .cells
            .iter()
            .filter(|cell| coordinate(cell) >= first)
            .take(move_budget + 1)
            .count();
        let format_budget = move_budget.checked_sub(moved).ok_or_else(exhausted)?;
        let mut formats = Vec::new();
        let origin = if after {
            Some(first)
        } else {
            first.checked_sub(1)
        };
        if let Some(origin) = origin {
            for cell in sheet
                .cells
                .iter()
                .filter(|cell| coordinate(cell) == origin && cell.style != 0)
            {
                let style = sheet.styles.get(cell.style as usize).ok_or_else(|| {
                    HostError::new(1004, "Range.Insert origin style is unavailable")
                })?;
                if formats.len() + count as usize > format_budget {
                    return Err(exhausted());
                }
                for position in first..=last {
                    let (row, column) = match axis {
                        Axis::Rows => (position, cell.column),
                        Axis::Columns => (cell.row, position),
                    };
                    formats.push(PutCell {
                        row,
                        column,
                        input: CellInput::Clear,
                        style: Some(style.clone()),
                    });
                }
            }
        }
        let cost = count as usize + moved + formats.len();
        let mut commands = vec![Command::Sheet(SheetCommand::Insert {
            sheet: range.worksheet,
            axis,
            at: first,
            count,
        })];
        if !formats.is_empty() {
            commands.push(Command::Sheet(SheetCommand::PasteCells {
                sheet: range.worksheet,
                cells: formats,
            }));
        }
        self.apply_range_shift(range, destination, area, commands, cost)?;
        Ok(Some(Value::Empty))
    }
}

#[cfg(test)]
mod tests {
    use crate::vba_host::run_workbook_macro;
    use ibis_doc_model::Document;
    use ibis_formats::{Kind, blank};

    #[test]
    fn vba_added_workbook_shifts_cells_and_lines_without_mutating_the_caller() {
        let mut document = Document::new(blank(Kind::Workbook));
        let worksheet = document.presentation().slides[0].id;
        let source = r#"
Sub Probe()
    Dim book As Workbook, ws As Worksheet
    Range("A1").Value2 = "caller"
    Set book = Workbooks.Add
    Set ws = book.Worksheets(1)
    ThisWorkbook.Activate
    ws.Range("A1").Value2 = 10
    ws.Range("B1").Value2 = 20
    ws.Range("A1").Insert Shift:=xlShiftToRight
    Debug.Print IsEmpty(ws.Range("A1").Value2), ws.Range("B1").Value2, ws.Range("C1").Value2
    ws.Range("A1").Delete Shift:=xlShiftToLeft
    ws.Range("A1").EntireRow.Insert
    Debug.Print IsEmpty(ws.Range("A1").Value2), ws.Range("A2").Value2
    ws.Range("A1").EntireRow.Delete
    ws.Range("A1").EntireColumn.Insert
    Debug.Print ws.Range("B1").Value2, ws.Range("C1").Value2
    ws.Range("A1").EntireColumn.Delete
    Debug.Print ws.Range("A1").Value2, ws.Range("B1").Value2, Range("A1").Value2
    book.Close False
End Sub
"#;
        let result = run_workbook_macro(&mut document, worksheet, source, "Probe", &[]).unwrap();
        assert_eq!(result.immediate_output, ["True\t10\t20", "True\t10", "10\t20", "10\t20\tcaller"]);
    }

    #[test]
    fn vba_default_partial_range_shift_matches_native_excel() {
        use ibis_doc_model::{CellValue, sheet_calc::sheet_of_slide};
        use ibis_formats::{blank_file, open};
        use std::path::Path;

        let source = include_str!("../../../ibis-vba/tests/fixtures/worksheet_shift_default.bas");
        let workbook = open(blank_file(Kind::Workbook).unwrap()).unwrap();
        if let Some(path) = std::env::var_os("IBIS_VBA_DEFAULT_SHIFT_PROBE_PATH") {
            let startup = format!(
                "{source}\nSub Auto_Open()\n    CaptureDefaultRangeShift\n    ThisWorkbook.Save\nEnd Sub"
            );
            crate::vba_inspector::save_new_project_copy(
                &workbook.source,
                &workbook.presentation,
                &startup,
                Path::new(&path),
            )
            .unwrap();
        }
        let mut document = Document::new(workbook.presentation);
        let worksheet = document.presentation().slides[0].id;
        run_workbook_macro(&mut document, worksheet, source, "CaptureDefaultRangeShift", &[])
            .unwrap();
        let read = |sheet: &ibis_doc_model::Sheet, row, column| {
            sheet
                .cell(row, column)
                .map_or(CellValue::Empty, |cell| cell.value.clone())
        };
        let rust = sheet_of_slide(&document.presentation().slides[0]).unwrap();
        for (row, (vertical, horizontal)) in [
            (0., Some(11.)),
            (22., Some(0.)),
            (33., Some(0.)),
            (44., Some(0.)),
            (52., None),
            (61., None),
            (71., None),
            (81., None),
        ]
        .into_iter()
        .enumerate()
        {
            assert_eq!(read(rust, row as u32, 26), CellValue::Number(vertical));
            assert_eq!(
                read(rust, row as u32, 27),
                horizontal.map_or(CellValue::Empty, CellValue::Number)
            );
        }
        if let Some(path) = std::env::var_os("IBIS_VBA_DEFAULT_SHIFT_EXCEL_RESULT") {
            let native = open(std::fs::read(path).unwrap()).unwrap();
            let native = sheet_of_slide(&native.presentation.slides[0]).unwrap();
            for row in 0..8u32 {
                for column in 26..28u32 {
                    assert_eq!(
                        read(rust, row, column),
                        read(native, row, column),
                        "Excel omitted Shift at row {}, column {}",
                        row + 1,
                        column + 1
                    );
                }
            }
        }
    }

    #[test]
    fn vba_whole_line_insert_uses_default_shift_and_copies_origin_formats() {
        let mut document = Document::new(blank(Kind::Workbook));
        let sheet = document.presentation().slides[0].id;
        let source = r#"
Option Explicit
Sub Seed()
    Range("A1").Value2 = 11
    Range("A1").NumberFormat = "0.000"
    Range("A2").Value2 = 22
    Range("B2").Value2 = 0.25
    Range("B2").NumberFormat = "0.0%"
    Range("C2").Formula = "=A2+1"
End Sub
Sub InsertLines()
    On Error Resume Next
    Columns(2).Insert Shift:=xlShiftDown
    Debug.Print Err.Number
    On Error GoTo 0
    Rows(2).Insert
    Columns(2).Insert CopyOrigin:=xlFormatFromRightOrBelow
    Debug.Print IsEmpty(Range("A2").Value2), Range("A2").NumberFormat, Range("A3").Value2
    Debug.Print IsEmpty(Range("B3").Value2), Range("B3").NumberFormat, Range("C3").Value2, Range("D3").Formula
End Sub
"#;
        run_workbook_macro(&mut document, sheet, source, "Seed", &[]).unwrap();
        let original = document.presentation().clone();
        let baseline = document.undo_len();
        let result = run_workbook_macro(&mut document, sheet, source, "InsertLines", &[]).unwrap();
        assert_eq!(
            result.immediate_output,
            ["1004", "True\t0.000\t22", "True\t0.0%\t0.25\t=A3+1"]
        );
        assert_eq!(document.undo_len(), baseline + 1);
        assert!(document.undo());
        assert_eq!(document.presentation(), &original);
    }

    #[test]
    fn vba_range_insert_copies_neighbor_formats_and_preserves_data_at_the_edge() {
        let mut document = Document::new(blank(Kind::Workbook));
        let sheet = document.presentation().slides[0].id;
        let source = r#"
Option Explicit
Sub Seed()
    Range("B1").Value2 = 11
    Range("B1").NumberFormat = "0.000"
    Range("B2").Value2 = 12
    Range("B2").NumberFormat = "0.0%"
    Range("B3").Formula = "=B2+1"
    Range("D5").Value2 = 21
    Range("D5").NumberFormat = "0.00"
    Range("E5").Value2 = 22
    Range("XFD7").Value2 = 99
    Range("A20011").Value2 = 55
End Sub
Sub InsertCells()
    Dim direction As Excel.XlInsertShiftDirection
    Dim origin As Excel.XlInsertFormatOrigin
    direction = xlShiftToRight
    origin = xlFormatFromRightOrBelow
    Range("B2").Insert Shift:=xlShiftDown
    Range("D5").Insert CopyOrigin:=origin, Shift:=direction
    Range("A20011").Insert Shift:=xlShiftDown
    On Error Resume Next
    Range("XFD7").Insert Shift:=direction
    Debug.Print Err.Number, Range("XFD7").Value2
End Sub
Sub CheckCells()
    Debug.Print IsEmpty(Range("B2").Value2), Range("B2").NumberFormat, Range("B3").Value2, Range("B4").Formula
    Debug.Print IsEmpty(Range("D5").Value2), Range("D5").NumberFormat, Range("E5").Value2, Range("F5").Value2
    Debug.Print IsEmpty(Range("A20011").Value2), Range("A20012").Value2
End Sub
"#;
        let run = |document: &mut Document, name| {
            run_workbook_macro(document, sheet, source, name, &[])
                .unwrap()
                .immediate_output
        };
        run(&mut document, "Seed");
        let original = document.presentation().clone();
        let undo_count = document.undo_len();
        assert_eq!(run(&mut document, "InsertCells"), ["1004\t99"]);
        assert_eq!(
            run(&mut document, "CheckCells"),
            ["True\t0.000\t12\t=B3+1", "True\t0.00\t21\t22", "True\t55"]
        );
        assert_eq!(document.undo_len(), undo_count + 1);
        assert!(document.undo());
        assert_eq!(document.presentation(), &original);
    }
}
