// SPDX-License-Identifier: AGPL-3.0-only

use ibis_doc_model::{
    CalcMode, CellEdit, CellInput, CellRange, CellValue,
    goal_seek::{GoalSeekError, goal_seek},
};
use ibis_vba::{HostError, Value};

use super::{MAX_CELL_WRITES, RangeObject, RangeView, WorksheetHost, ensure_writable, range_count};

pub(super) const PARAMETERS: &[&str] = &["goal", "changingcell"];

impl WorksheetHost<'_> {
    pub(super) fn range_goal_seek(
        &mut self,
        formula: &RangeObject,
        arguments: &[Value],
    ) -> Result<Option<Value>, HostError> {
        if arguments.len() > PARAMETERS.len() {
            return Err(HostError::new(450, "Too many Range.GoalSeek arguments"));
        }
        let [target, changing] = arguments else {
            return Err(HostError::new(
                449,
                "GoalSeek requires Goal and ChangingCell",
            ));
        };
        if arguments.contains(&Value::Missing) {
            return Err(HostError::new(
                449,
                "GoalSeek requires Goal and ChangingCell",
            ));
        }
        let goal = self.goal_seek_target(target)?;
        let changing = match changing {
            Value::Object(changing) => self.range(*changing)?,
            Value::Nothing => return Err(HostError::new(91, "ChangingCell is Nothing")),
            _ => return Err(HostError::new(13, "GoalSeek requires a ChangingCell Range")),
        };
        let result_cell = single_cell(formula)?;
        let changing_cell = single_cell(&changing)?;
        let worksheet = formula.worksheet;
        if changing.worksheet != worksheet || changing_cell == result_cell {
            return Err(HostError::new(
                1004,
                "GoalSeek requires separate cells on one worksheet",
            ));
        }
        let presentation = self.staged.presentation();
        if presentation
            .workbook
            .as_ref()
            .is_some_and(|book| book.calc_mode == CalcMode::Manual)
        {
            return Err(HostError::new(
                1004,
                "GoalSeek requires automatic calculation",
            ));
        }
        if self.writes >= MAX_CELL_WRITES {
            return Err(HostError::new(28, "VBA cell write limit exceeded"));
        }
        let sheet = self.sheet(worksheet)?;
        let (row, column) = (changing_cell.first_row, changing_cell.first_column);
        ensure_writable(sheet, row, column)?;
        if sheet.merge_at(row, column).is_some()
            || sheet
                .pivots
                .iter()
                .any(|pivot| crate::pivot_protect::area(pivot).contains_cell(row, column))
            || sheet
                .data_tables
                .iter()
                .any(|table| table.range.contains_cell(row, column))
        {
            return Err(HostError::new(
                1004,
                "ChangingCell intersects a merged cell, PivotTable or data table",
            ));
        }
        let value = match goal_seek(
            presentation,
            worksheet,
            (result_cell.first_row, result_cell.first_column),
            goal,
            (row, column),
        ) {
            Ok(value) => value,
            Err(GoalSeekError::NotFound) => return Ok(Some(Value::Boolean(false))),
            Err(GoalSeekError::ChangingCell) => {
                return Err(HostError::new(
                    1004,
                    "ChangingCell must hold a numeric constant",
                ));
            }
            Err(GoalSeekError::NotANumber) => {
                return Err(HostError::new(
                    1004,
                    "GoalSeek requires a numeric formula result",
                ));
            }
        };
        if sheet
            .cell(row, column)
            .is_none_or(|cell| cell.value != CellValue::Number(value))
        {
            self.apply_cell_edits(
                worksheet,
                Some(&[changing_cell]),
                vec![CellEdit {
                    row,
                    column,
                    input: CellInput::Value(CellValue::Number(value)),
                }],
                0,
                Vec::new(),
            )?;
        }
        Ok(Some(Value::Boolean(true)))
    }

    fn goal_seek_target(&self, value: &Value) -> Result<f64, HostError> {
        let number = match value {
            Value::Object(target) => {
                let range = self.range(*target)?;
                let cell = single_cell(&range)?;
                let sheet = self.sheet(range.worksheet)?;
                match sheet
                    .cell(cell.first_row, cell.first_column)
                    .map(|cell| &cell.value)
                {
                    Some(CellValue::Number(number)) => Some(*number),
                    Some(CellValue::Empty) | None => Some(0.0),
                    _ => None,
                }
            }
            Value::Text(text) => text.trim().parse().ok(),
            Value::Empty => Some(0.0),
            Value::Null => return Err(HostError::new(94, "Invalid use of Null")),
            Value::Nothing => return Err(HostError::new(91, "Goal is Nothing")),
            _ => value.worksheet_number(),
        };
        number
            .filter(|number| number.is_finite())
            .ok_or_else(|| HostError::new(13, "GoalSeek requires a numeric goal"))
    }
}

fn single_cell(range: &RangeObject) -> Result<CellRange, HostError> {
    let [area] = range.areas.as_ref() else {
        return Err(HostError::new(1004, "GoalSeek requires single-cell ranges"));
    };
    if range.view == RangeView::Areas || range_count(*area) != 1 {
        return Err(HostError::new(1004, "GoalSeek requires single-cell ranges"));
    }
    Ok(*area)
}

#[cfg(test)]
mod tests {
    use crate::vba_host::run_workbook_macro;
    use ibis_doc_model::Document;
    use ibis_formats::{Kind, SaveOptions, blank_file, open};

    #[test]
    fn vba_range_goal_seek_commits_a_converged_solution_and_preserves_formula_and_undo() {
        let workbook = open(blank_file(Kind::Workbook).unwrap()).unwrap();
        let mut document = Document::new(workbook.presentation);
        let worksheet = document.presentation().slides[0].id;
        let source = r#"
Option Explicit
Sub Seed()
    Range("A2").Value2 = 2
    Range("B2").Formula = "=A2*A2+3"
    Range("C2").Value2 = 28
End Sub
Sub Solve()
    Dim reached As Variant
    reached = Range("B2").GoalSeek(ChangingCell:=Range("A2"), Goal:=Range("C2"))
    Debug.Print reached, VarType(reached)
End Sub
Sub ReadSolution()
    Debug.Print Round(Range("A2").Value2, 6), Round(Range("B2").Value2, 6), Range("B2").Formula
End Sub
"#;
        let run = |doc: &mut Document, sheet, name: &str| {
            run_workbook_macro(doc, sheet, source, name, &[])
                .unwrap()
                .immediate_output
        };
        run(&mut document, worksheet, "Seed");
        let undo = document.undo_len();
        assert_eq!(run(&mut document, worksheet, "Solve"), ["True\t11"]);
        assert_eq!(run(&mut document, worksheet, "Solve"), ["True\t11"]);
        let expected = ["5\t28\t=A2*A2+3"];
        assert_eq!(run(&mut document, worksheet, "ReadSolution"), expected);
        let bytes = workbook
            .source
            .save(document.presentation(), SaveOptions::default())
            .unwrap();
        let mut reopened = Document::new(open(bytes).unwrap().presentation);
        let reopened_worksheet = reopened.presentation().slides[0].id;
        assert_eq!(
            run(&mut reopened, reopened_worksheet, "ReadSolution"),
            expected
        );
        assert_eq!(document.undo_len(), undo + 1);
        assert!(document.undo());
        assert_eq!(
            run(&mut document, worksheet, "ReadSolution"),
            ["2\t7\t=A2*A2+3"]
        );
    }

    #[test]
    fn vba_range_goal_seek_does_not_write_when_unreachable_or_invalid() {
        let workbook = open(blank_file(Kind::Workbook).unwrap()).unwrap();
        let mut document = Document::new(workbook.presentation);
        let worksheet = document.presentation().slides[0].id;
        let source = r#"
Option Explicit
Sub Seed()
    Range("A1").Value2 = 1
    Range("B1").Formula = "=IF(A1<0,-1,1)"
    Range("C1").Formula = "=A1+2"
    Range("C2").Value2 = 14
End Sub
Sub Reject()
    Debug.Print Range("B1").GoalSeek(0, Range("A1")), Range("A1").Value2
    On Error Resume Next
    Debug.Print Range("B1").GoalSeek(0, Range("A1:B1"))
    Debug.Print Err.Number
    Err.Clear
    Debug.Print Range("B1").GoalSeek(0, Range("C1"))
    Debug.Print Err.Number
    Err.Clear
    Debug.Print Range("C2").GoalSeek(0, Range("A1"))
    Debug.Print Err.Number
    Err.Clear
    Debug.Print Range("B1").GoalSeek(ChangingCell:=Range("A1"))
    Debug.Print Err.Number
    Debug.Print Range("A1").Value2, Range("B1").Value2
End Sub
Sub ProtectSheet()
    ActiveSheet.Protect
End Sub
Sub RejectProtected()
    On Error Resume Next
    Debug.Print Range("C1").GoalSeek(0, Range("A1"))
    Debug.Print Err.Number, Range("A1").Value2
End Sub
"#;
        let run = |doc: &mut Document, name: &str| {
            run_workbook_macro(doc, worksheet, source, name, &[])
                .unwrap()
                .immediate_output
        };
        run(&mut document, "Seed");
        let undo = document.undo_len();
        assert_eq!(
            run(&mut document, "Reject"),
            ["False\t1", "1004", "1004", "1004", "449", "1\t1"]
        );
        assert_eq!(document.undo_len(), undo);
        run(&mut document, "ProtectSheet");
        let undo = document.undo_len();
        assert_eq!(run(&mut document, "RejectProtected"), ["1004\t1"]);
        assert_eq!(document.undo_len(), undo);
    }
}
