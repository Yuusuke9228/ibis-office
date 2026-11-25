// SPDX-License-Identifier: AGPL-3.0-only

use ibis_calc::{
    eval::{Ctx, Stored, Value as CalcValue},
    formula::parse,
};
use ibis_doc_model::{CellError, CellValue, SlideId, sheet_calc::BookView};
use ibis_vba::{HostError, Value};

use super::{
    MAX_RANGE_AREAS, MAX_RANGE_INSPECT_CELLS, RangeView, WorksheetHost, corners,
    worksheet_functions::{array_result, cell_result},
};

impl WorksheetHost<'_> {
    pub(super) fn evaluate(
        &mut self,
        worksheet: SlideId,
        arguments: &[Value],
    ) -> Result<Option<Value>, HostError> {
        let source = match arguments {
            [Value::Text(text)] => text,
            [] | [Value::Missing] => {
                return Err(HostError::new(449, "Evaluate requires Name"));
            }
            [Value::Null] => return Err(HostError::new(94, "Invalid use of Null")),
            [_] => {
                return Err(HostError::new(
                    13,
                    "Evaluate requires a name or formula string",
                ));
            }
            _ => return Err(HostError::new(450, "Evaluate requires one argument")),
        };
        if source.encode_utf16().count() > 255 {
            return Err(HostError::new(
                1004,
                "Evaluate accepts at most 255 characters",
            ));
        }
        let source = source.trim();
        let error = |error| cell_result(CellValue::Error(error), "Evaluate", false).map(Some);
        let source = source.strip_prefix('=').unwrap_or(source);
        let Ok(expr) = parse(source).or_else(|_| parse(&format!("({source})"))) else {
            return error(CellError::Value);
        };
        let book = BookView::new(self.staged.presentation());
        let sheet = book
            .index_of_slide(worksheet)
            .ok_or_else(|| HostError::new(1004, "Evaluate worksheet is unavailable"))?;
        let (row, column) = self
            .selection
            .as_ref()
            .filter(|selection| selection.worksheet == worksheet)
            .map_or((0, 0), |selection| (selection.row, selection.column));
        let mut context = Ctx::new(&book, &Stored, sheet, row, column);
        let result = context.eval(&expr);
        if context.unsupported || context.image.is_some() {
            return error(CellError::Name);
        }
        match result {
            CalcValue::Ref(areas) => {
                let Some(first) = areas.first() else {
                    return error(CellError::Null);
                };
                if areas.len() > MAX_RANGE_AREAS {
                    return Err(HostError::new(1004, "Evaluate range has too many areas"));
                }
                if areas
                    .iter()
                    .any(|area| area.sheet != first.sheet || area.last_sheet != first.sheet)
                {
                    return error(CellError::Ref);
                }
                let Some(worksheet) = book.slide_of(first.sheet) else {
                    return error(CellError::Ref);
                };
                let ranges = areas
                    .iter()
                    .map(|area| {
                        corners(
                            area.first_row,
                            area.first_column,
                            area.last_row,
                            area.last_column,
                        )
                    })
                    .collect();
                self.register_range(worksheet, ranges, RangeView::Cells)
            }
            CalcValue::Array(array) => {
                if array.data.len() > MAX_RANGE_INSPECT_CELLS as usize {
                    return Err(HostError::new(
                        28,
                        "Evaluate result exceeds the array element limit",
                    ));
                }
                array_result(&array, "Evaluate").map(Some)
            }
            value => cell_result(value.to_cell(), "Evaluate", false).map(Some),
        }
    }
}

#[cfg(test)]
mod tests {
    use ibis_doc_model::Document;
    use ibis_formats::{Kind, blank};

    use super::super::run_workbook_macro;

    #[test]
    fn vba_evaluate_returns_workbook_values_arrays_and_range_objects() {
        let mut document = Document::new(blank(Kind::Workbook));
        let sheet = document.presentation().slides[0].id;
        let source = r#"
Sub CheckEvaluate()
    Dim other As Worksheet, selected As Range, data As Variant
    Set other = Worksheets.Add(After:=Worksheets(1))
    other.Name = "Other sheet"
    Worksheets(1).Range("A1").Value2 = 3
    other.Range("A1").Value2 = 7
    other.Range("B1").Value2 = 8
    ThisWorkbook.Names.Add Name:="Rate", RefersTo:="=0.5"
    ThisWorkbook.Names.Add Name:="NamedCell", RefersTo:="='Other sheet'!$B$1"
    Set selected = Application.Evaluate(Name:="A1, B1")
    Debug.Print selected.Parent.Name, selected.Address, selected.Areas.Count
    Set selected = Worksheets(1).Evaluate("A1")
    Debug.Print selected.Parent.Name, selected.Value2
    Set selected = Evaluate("NamedCell")
    Debug.Print selected.Parent.Name, selected.Value2
    Set selected = Application.Evaluate("A1:B2 B2:C3")
    Debug.Print selected.Address
    Debug.Print Worksheets(1).Evaluate("=A1*Rate + 'Other sheet'!A1")
    Debug.Print Application.Evaluate("SUM(A1:B1)")
    data = Evaluate("{1,2;3,4}")
    Debug.Print UBound(data, 1), UBound(data, 2), data(2, 1)
    Debug.Print CStr(Application.Evaluate("=1/0")), CStr(Evaluate("MissingName"))
    On Error Resume Next
    Debug.Print Evaluate(String$(256, "a"))
    Debug.Print Err.Number
End Sub
"#;
        let result =
            run_workbook_macro(&mut document, sheet, source, "CheckEvaluate", &[]).unwrap();
        assert_eq!(
            result.immediate_output,
            [
                "Other sheet\t$A$1,$B$1\t2",
                "Sheet1\t3",
                "Other sheet\t8",
                "$B$2",
                "8.5",
                "15",
                "2\t2\t3",
                "Error 2007\tError 2029",
                "1004",
            ]
        );
    }
}
