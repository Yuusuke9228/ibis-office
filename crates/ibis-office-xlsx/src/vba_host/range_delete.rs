// SPDX-License-Identifier: AGPL-3.0-only

use ibis_doc_model::{CellRange, Command, Sheet, SheetCommand};
use ibis_vba::{HostError, Value};

use super::{
    MAX_CELL_WRITES, MAX_COLUMN, MAX_ROW, RangeObject, WorksheetHost, XL_TO_LEFT, XL_UP,
    range_geometry_argument, range_remove_duplicates::has_unmovable_content,
};

impl WorksheetHost<'_> {
    pub(super) fn delete_range_cells(
        &mut self,
        range: &RangeObject,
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
        let up = match range_geometry_argument(arguments.first())? {
            Some(XL_UP) => true,
            Some(XL_TO_LEFT) => false,
            _ => {
                return Err(HostError::new(
                    1004,
                    "Range.Delete requires xlShiftUp or xlShiftToLeft",
                ));
            }
        };
        let sheet = self.sheet(range.worksheet)?;
        let shifts = delete_cost(sheet, area, up, MAX_CELL_WRITES - self.writes)?;
        let command = Command::Sheet(SheetCommand::InsertOrDeleteCells {
            sheet: range.worksheet,
            range: area,
            down: up,
            insert: false,
        });
        self.apply_cell_edits(range.worksheet, Some(&[area]), Vec::new(), 0, vec![command])?;
        self.writes += shifts;
        Ok(Some(Value::Empty))
    }
}

pub(crate) fn delete_cost(
    sheet: &Sheet,
    area: CellRange,
    up: bool,
    capacity: usize,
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
    if has_unmovable_content(sheet, band) {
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
