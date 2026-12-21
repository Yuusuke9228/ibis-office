// SPDX-License-Identifier: AGPL-3.0-only

use ibis_doc_model::{CellRange, Command, Sheet, SheetCommand, sheet_command::Axis};
use ibis_vba::{HostError, Value};

use super::{
    MAX_CELL_WRITES, MAX_COLUMN, MAX_ROW, RangeObject, WorksheetHost, XL_TO_LEFT, XL_UP,
    range_geometry_argument, range_insert::default_shift_is_vertical,
    range_remove_duplicates::has_unmovable_content_except_table,
};

impl WorksheetHost<'_> {
    pub(super) fn delete_range_cells(
        &mut self,
        range: &RangeObject,
        destination: Option<ibis_vba::ObjectHandle>,
        arguments: &[Value],
    ) -> Result<Option<Value>, HostError> {
        if arguments.len() > 1 {
            return Err(HostError::new(450, "Range.Delete takes one argument"));
        }
        let &[area] = range.areas.as_ref() else {
            return Err(HostError::new(
                1004,
                "Range.Delete requires a contiguous range",
            ));
        };
        let shift = range_geometry_argument(arguments.first())?;
        let rows = area.first_column == 0 && area.last_column == MAX_COLUMN;
        let columns = area.first_row == 0 && area.last_row == MAX_ROW;
        if rows && columns {
            return Err(HostError::new(
                1004,
                "Range.Delete cannot delete the entire worksheet",
            ));
        }
        if rows || columns {
            let axis = if rows { Axis::Rows } else { Axis::Columns };
            let expected = if rows { XL_UP } else { XL_TO_LEFT };
            if shift.is_some_and(|value| value != expected) {
                return Err(HostError::new(
                    1004,
                    "Shift does not agree with the entire row or column",
                ));
            }
            return self.delete_whole_lines(range, destination, area, axis);
        }
        let up = match shift {
            None => default_shift_is_vertical(area),
            Some(XL_UP) => true,
            Some(XL_TO_LEFT) => false,
            _ => {
                return Err(HostError::new(
                    1004,
                    "Range.Delete requires xlShiftUp or xlShiftToLeft",
                ));
            }
        };
        let sheet = self.shift_sheet(destination, range.worksheet)?;
        let shifts = delete_cost(sheet, area, up, MAX_CELL_WRITES - self.writes, None)?;
        let command = Command::Sheet(SheetCommand::InsertOrDeleteCells {
            sheet: range.worksheet,
            range: area,
            down: up,
            insert: false,
        });
        self.apply_range_shift(range, destination, area, vec![command], shifts)?;
        Ok(Some(Value::Empty))
    }

    fn delete_whole_lines(
        &mut self,
        range: &RangeObject,
        destination: Option<ibis_vba::ObjectHandle>,
        area: CellRange,
        axis: Axis,
    ) -> Result<Option<Value>, HostError> {
        let sheet = self.shift_sheet(destination, range.worksheet)?;
        let (at, last) = match axis {
            Axis::Rows => (area.first_row, area.last_row),
            Axis::Columns => (area.first_column, area.last_column),
        };
        let count = last - at + 1;
        let shifted = delete_lines_cost(sheet, axis, at, count, MAX_CELL_WRITES - self.writes)?;
        let command = Command::Sheet(SheetCommand::Delete {
            sheet: range.worksheet,
            axis,
            at,
            count,
        });
        self.apply_range_shift(range, destination, area, vec![command], shifted)?;
        Ok(Some(Value::Empty))
    }
}

pub(crate) fn axis_range(axis: Axis, at: u32, count: u32) -> Option<CellRange> {
    let last = at.checked_add(count.checked_sub(1)?)?;
    match axis {
        Axis::Rows if last <= MAX_ROW => Some(CellRange {
            first_row: at,
            last_row: last,
            first_column: 0,
            last_column: MAX_COLUMN,
        }),
        Axis::Columns if last <= MAX_COLUMN => Some(CellRange {
            first_row: 0,
            last_row: MAX_ROW,
            first_column: at,
            last_column: last,
        }),
        _ => None,
    }
}

pub(crate) fn delete_lines_cost(
    sheet: &Sheet,
    axis: Axis,
    at: u32,
    count: u32,
    capacity: usize,
) -> Result<usize, HostError> {
    let range = axis_range(axis, at, count)
        .ok_or_else(|| HostError::new(1004, "Range.Delete exceeds the worksheet"))?;
    if sheet.protection.is_some() {
        return Err(HostError::new(
            1004,
            "Worksheet protection restricts deleting cells",
        ));
    }
    if sheet.pivots.iter().any(|table| {
        crate::pivot_protect::area(table)
            .intersection(range)
            .is_some()
    }) {
        return Err(HostError::new(
            1004,
            "Deleting these lines affects a pivot table",
        ));
    }
    if sheet.legacy_array_regions.values().any(|area| match axis {
        Axis::Rows => area.last_row >= at,
        Axis::Columns => area.last_column >= at,
    }) {
        return Err(HostError::new(
            1004,
            "Range.Delete cannot move a legacy array formula",
        ));
    }
    let len = match axis {
        Axis::Rows => sheet.rows.len(),
        Axis::Columns => sheet.columns.len(),
    };
    if (at + count) as usize > len {
        return Err(HostError::new(
            1004,
            "Range.Delete exceeds the materialized worksheet",
        ));
    }
    let shifted = sheet
        .cells
        .iter()
        .filter(|cell| match axis {
            Axis::Rows => cell.row >= at,
            Axis::Columns => cell.column >= at,
        })
        .take(capacity + 1)
        .count()
        .max(count as usize);
    if shifted > capacity {
        return Err(HostError::new(28, "VBA cell write limit exceeded"));
    }
    Ok(shifted)
}

pub(crate) fn delete_cost(
    sheet: &Sheet,
    area: CellRange,
    up: bool,
    capacity: usize,
    table: Option<usize>,
) -> Result<usize, HostError> {
    if (area.first_row == 0 && area.last_row == MAX_ROW)
        || (area.first_column == 0 && area.last_column == MAX_COLUMN)
    {
        return Err(HostError::new(
            1004,
            "Range.Delete requires an ordinary cell range",
        ));
    }
    if sheet.protection.is_some() {
        return Err(HostError::new(
            1004,
            "Worksheet protection restricts deleting cells",
        ));
    }
    let band = if up {
        CellRange {
            last_row: MAX_ROW,
            ..area
        }
    } else {
        CellRange {
            last_column: MAX_COLUMN,
            ..area
        }
    };
    if has_unmovable_content_except_table(sheet, band, table) {
        return Err(HostError::new(
            1004,
            "Range.Delete cannot shift this worksheet content",
        ));
    }
    let shifts = sheet
        .cells_in_rows(band.first_row, band.last_row)
        .iter()
        .filter(|cell| band.contains_cell(cell.row, cell.column))
        .take(capacity + 1)
        .count()
        .max(1);
    if shifts > capacity {
        return Err(HostError::new(28, "VBA cell write limit exceeded"));
    }
    Ok(shifts)
}

#[cfg(test)]
mod tests {
    use crate::vba_host::{
        WorkbookEventRuntime, WorkbookExecution, WorkbookMacro, run_workbook_macro,
    };
    use ibis_doc_model::{
        CellRange, Command, Document, SheetCommand, SheetTable, sheet_calc::sheet_of_slide,
    };
    use ibis_formats::{Kind, blank};
    use std::collections::BTreeMap;

    #[test]
    fn vba_deletes_whole_rows_and_columns_and_rewrites_the_moved_formulas() {
        let mut document = Document::new(blank(Kind::Workbook));
        let sheet = document.presentation().slides[0].id;
        let source = r#"
Option Explicit
Sub Seed()
    Range("A1:B1").Value2 = Array(10, 20)
    Range("A2:B2").Value2 = Array(30, 40)
    Range("A3:B3").Value2 = Array(50, 60)
    Range("C3").Formula = "=B3+1"
    Range("C3").NumberFormat = "0.00"
End Sub
Sub DeleteLines()
    On Error Resume Next
    Range("2:2").Delete Shift:=xlShiftToLeft
    Debug.Print Err.Number, Range("A2").Value2
    Cells.Delete
    Debug.Print Err.Number, Range("A2").Value2
    On Error GoTo 0
    Rows(2).Delete
    Range("A:A").Delete Shift:=xlShiftToLeft
    Debug.Print Range("A2").Value2, Range("B2").Value2, Range("B2").Formula, Range("B2").NumberFormat
End Sub
"#;
        run_workbook_macro(&mut document, sheet, source, "Seed", &[]).unwrap();
        let original = document.presentation().clone();
        let baseline = document.undo_len();
        let result = run_workbook_macro(&mut document, sheet, source, "DeleteLines", &[]).unwrap();
        assert_eq!(
            result.immediate_output,
            ["1004\t30", "1004\t30", "60\t61\t=A2+1\t0.00"]
        );
        assert_eq!(document.undo_len(), baseline + 1);
        assert!(document.undo());
        assert_eq!(document.presentation(), &original);
    }

    #[test]
    fn vba_range_delete_retargets_formulas_and_shifts_styled_data_with_undo() {
        let mut document = Document::new(blank(Kind::Workbook));
        let worksheet = document.presentation().slides[0].id;
        let source = r#"
Option Explicit
Sub Seed()
    Range("A2").Value2 = 2
    Range("A3").Value2 = 5
    Range("A4").Value2 = 6
    Range("B3").Formula = "=A3*2"
    Range("B3").NumberFormat = "0.00"
    Range("C2").Value2 = "beside"
    Range("D1").Formula = "=SUM($A$3:$B$3)"
    Range("E1").Formula = "=A2"
    Range("D6:G6").Value2 = Array("left", 11, 12, 13)
    Range("F7").Formula = "=G6"
End Sub
Sub DeleteCells()
    Dim direction As Excel.XlDeleteShiftDirection
    direction = xlShiftToLeft
    Range("A2:B2").Delete Shift:=xlShiftUp
    Application.EnableEvents = False
    Range("E6").Delete direction
    Application.EnableEvents = True
End Sub
Sub ReadBack()
    Debug.Print Range("A2").Value2, Range("A3").Value2, Range("B2").Formula, Range("B2").NumberFormat, Range("C2").Value2
    Debug.Print Range("D1").Formula, Range("D1").Value2, Range("E1").Formula
    Debug.Print Range("D6").Value2, Range("E6").Value2, Range("F6").Value2, IsEmpty(Range("G6").Value2), Range("F7").Formula, Range("F7").Value2
End Sub
"#;
        let run = |doc: &mut Document, name: &str| {
            run_workbook_macro(doc, worksheet, source, name, &[]).unwrap()
        };
        run(&mut document, "Seed");
        let original = run(&mut document, "ReadBack").immediate_output;
        let baseline = document.undo_len();
        let mut runner = WorkbookMacro::load(source).unwrap();
        let mut sheets = BTreeMap::from([(
            worksheet,
            WorkbookMacro::load(
                r#"
Private Sub Worksheet_Change(ByVal Target As Range)
    Debug.Print Target.Address, Range("A2").Value2
End Sub
"#,
            )
            .unwrap(),
        )]);
        let mut events_enabled = true;
        let result = WorkbookEventRuntime::default()
            .dispatch(
                &mut document,
                worksheet,
                WorkbookExecution::Procedure {
                    runner: &mut runner,
                    procedure: "DeleteCells",
                    form: None,
                    arguments: &mut [],
                },
                &mut sheets,
                None,
                &mut events_enabled,
            )
            .unwrap();
        assert!(events_enabled);
        assert_eq!(result.immediate_output, ["$A$2:$B$2	5"]);
        let shifted = run(&mut document, "ReadBack").immediate_output;
        assert_eq!(
            shifted,
            [
                "5	6	=A2*2	0.00	beside",
                "=SUM($A$2:$B$2)	15	=#REF!",
                "left	12	13	True	=F6	13",
            ],
        );
        assert_eq!(document.undo_len(), baseline + 1);
        assert!(document.undo());
        assert_eq!(run(&mut document, "ReadBack").immediate_output, original);
        assert!(document.redo());
        assert_eq!(run(&mut document, "ReadBack").immediate_output, shifted);
    }

    #[test]
    fn vba_range_delete_rejects_unsafe_or_ambiguous_shifts_before_editing_cells() {
        let mut document = Document::new(blank(Kind::Workbook));
        let worksheet = document.presentation().slides[0].id;
        let source = r#"
Sub Seed()
    Range("A2:B2").Value2 = Array("A", "B")
    Range("B4:C4").Merge
    Range("J3").Formula2 = "=SEQUENCE(2)"
End Sub
Sub Invalid()
    On Error Resume Next
    Range("A2:B2").Delete
    Debug.Print Err.Number
    Err.Clear
    Range("A2,C2").Delete xlShiftUp
    Debug.Print Err.Number
    Err.Clear
    Range("A:A").Delete xlShiftUp
    Debug.Print Err.Number
    Err.Clear
    Range("A2:B2").Delete xlShiftUp
    Debug.Print Err.Number
    Err.Clear
    Range("J2").Delete xlShiftUp
    Debug.Print Err.Number, Range("A2").Value2, Range("B2").Value2, Range("J4").Value2
    Err.Clear
    Range("L2").Delete xlShiftUp
    Debug.Print Err.Number
End Sub
"#;
        run_workbook_macro(&mut document, worksheet, source, "Seed", &[]).unwrap();
        let table = SheetTable {
            object_name: None,
            name: "KeepTable".into(),
            range: CellRange {
                first_row: 2,
                first_column: 11,
                last_row: 5,
                last_column: 11,
            },
            header_rows: 1,
            totals_rows: 0,
            columns: vec!["Column1".into()],
            style: None,
            filter: None,
            totals: Vec::new(),
        };
        document
            .execute(vec![Command::Sheet(SheetCommand::SetTable {
                sheet: worksheet,
                index: 0,
                table: Some(table.clone()),
                cells: Vec::new(),
            })])
            .unwrap();
        let baseline = document.undo_len();
        let result = run_workbook_macro(&mut document, worksheet, source, "Invalid", &[]).unwrap();
        assert_eq!(
            result.immediate_output,
            ["1004", "1004", "1004", "1004", "1004	A	B	2", "1004"]
        );
        let sheet = sheet_of_slide(&document.presentation().slides[0]).unwrap();
        assert_eq!(sheet.tables, [table]);
        assert_eq!(document.undo_len(), baseline);
    }
}
