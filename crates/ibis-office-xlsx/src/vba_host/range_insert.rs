// SPDX-License-Identifier: AGPL-3.0-only

use ibis_doc_model::{
    CellEdit, CellInput, CellRange, Command, SheetCommand, sheet_command::PutCell,
};
use ibis_vba::{HostError, Value};

use super::{
    MAX_CELL_WRITES, MAX_COLUMN, MAX_ROW, RangeObject, WorksheetHost, XL_DOWN, XL_TO_RIGHT,
    range_count, range_geometry_argument, range_remove_duplicates::has_unmovable_content,
};

impl WorksheetHost<'_> {
    pub(super) fn insert_range_cells(
        &mut self,
        range: &RangeObject,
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
        if (area.first_row == 0 && area.last_row == MAX_ROW)
            || (area.first_column == 0 && area.last_column == MAX_COLUMN)
        {
            return Err(HostError::new(
                1004,
                "Range.Insert requires an ordinary cell range",
            ));
        }
        let down = match range_geometry_argument(arguments.first())? {
            Some(XL_DOWN) => true,
            Some(XL_TO_RIGHT) => false,
            _ => {
                return Err(HostError::new(
                    1004,
                    "Range.Insert requires xlShiftDown or xlShiftToRight",
                ));
            }
        };
        let after = match range_geometry_argument(arguments.get(1))? {
            None | Some(0) => false,
            Some(1) => true,
            _ => return Err(HostError::new(1004, "Invalid Range.Insert CopyOrigin")),
        };
        let sheet = self.sheet(range.worksheet)?;
        if sheet.protection.is_some() {
            return Err(HostError::new(
                1004,
                "Worksheet protection restricts inserting cells",
            ));
        }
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
        if has_unmovable_content(sheet, band) {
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
                sheet: range.worksheet,
                edits: vec![CellEdit {
                    row,
                    column,
                    input: CellInput::Clear,
                }],
            }));
        }
        commands.push(Command::Sheet(SheetCommand::InsertOrDeleteCells {
            sheet: range.worksheet,
            range: area,
            down,
            insert: true,
        }));
        if !formats.is_empty() {
            commands.push(Command::Sheet(SheetCommand::PasteCells {
                sheet: range.worksheet,
                cells: formats,
            }));
        }
        self.apply_cell_edits(range.worksheet, Some(&[area]), Vec::new(), 0, commands)?;
        self.writes += inserted as usize + moved;
        Ok(Some(Value::Empty))
    }
}

#[cfg(test)]
mod tests {
    use crate::vba_host::run_workbook_macro;
    use ibis_doc_model::Document;
    use ibis_formats::{Kind, blank};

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
