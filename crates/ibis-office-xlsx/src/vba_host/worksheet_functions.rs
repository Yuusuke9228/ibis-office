// SPDX-License-Identifier: AGPL-3.0-only

use ibis_calc::{
    eval::{Book, Ctx, Stored, Value as CalcValue, evaluate_cell},
    formula::{AreaRef, Corner, Expr, SheetRef},
};
use ibis_doc_model::{CellError, CellValue, sheet_calc::BookView};
use ibis_vba::{HostError, Value, VbaArray};
use std::sync::Arc;

use super::{
    CELL_ERRORS, MAX_RANGE_INSPECT_CELLS, RANGE_COMBINATION_PARAMETERS, RangeView, WorksheetHost,
    corners, range_count,
};

pub(super) fn function(name: &str) -> Option<&'static str> {
    Some(match name {
        "sum" => "SUM",
        "average" => "AVERAGE",
        "averagea" => "AVERAGEA",
        "count" => "COUNT",
        "counta" => "COUNTA",
        "countblank" => "COUNTBLANK",
        "min" => "MIN",
        "mina" => "MINA",
        "max" => "MAX",
        "maxa" => "MAXA",
        "product" => "PRODUCT",
        "sumproduct" => "SUMPRODUCT",
        "subtotal" => "SUBTOTAL",
        "aggregate" => "AGGREGATE",
        "sumif" => "SUMIF",
        "countif" => "COUNTIF",
        "averageif" => "AVERAGEIF",
        "sumifs" => "SUMIFS",
        "countifs" => "COUNTIFS",
        "averageifs" => "AVERAGEIFS",
        "match" => "MATCH",
        "lookup" => "LOOKUP",
        "vlookup" => "VLOOKUP",
        "hlookup" => "HLOOKUP",
        "round" => "ROUND",
        "roundup" => "ROUNDUP",
        "rounddown" => "ROUNDDOWN",
        "median" => "MEDIAN",
        "large" => "LARGE",
        "small" => "SMALL",
        "index" => "INDEX",
        "find" => "FIND",
        "search" => "SEARCH",

        _ => return None,
    })
}

pub(super) fn function_parameters(function: &str) -> &'static [&'static str] {
    match function {
        "COUNTBLANK" => &RANGE_COMBINATION_PARAMETERS[..1],
        "COUNTIF" | "ROUND" | "ROUNDUP" | "ROUNDDOWN" | "LARGE" | "SMALL" => {
            &RANGE_COMBINATION_PARAMETERS[..2]
        }

        "SUMIF" | "AVERAGEIF" | "MATCH" | "LOOKUP" | "FIND" | "SEARCH" => {
            &RANGE_COMBINATION_PARAMETERS[..3]
        }
        "VLOOKUP" | "HLOOKUP" | "INDEX" => &RANGE_COMBINATION_PARAMETERS[..4],
        _ => &RANGE_COMBINATION_PARAMETERS,
    }
}

fn required_arguments(arguments: &[Value], minimum: usize) -> Result<&[Value], HostError> {
    let end = arguments
        .iter()
        .rposition(|value| *value != Value::Missing)
        .map_or(0, |last| last + 1);
    let arguments = &arguments[..end];
    if end < minimum || arguments.contains(&Value::Missing) {
        return Err(HostError::new(449, "Missing worksheet function argument"));
    }
    Ok(arguments)
}

fn fixed_arguments<'a>(
    function: &str,
    arguments: &'a [Value],
) -> Result<Option<&'a [Value]>, HostError> {
    if function == "AGGREGATE" {
        let end = arguments
            .iter()
            .rposition(|value| *value != Value::Missing)
            .map_or(0, |i| i + 1);
        if end < 3 || arguments[0] == Value::Missing || arguments[2] == Value::Missing {
            return Err(HostError::new(
                449,
                "Aggregate requires a function number and reference or array",
            ));
        }
        return Ok(Some(&arguments[..end]));
    }
    if function == "SUBTOTAL" {
        if arguments.len() < 2 || arguments[..2].contains(&Value::Missing) {
            return Err(HostError::new(
                449,
                "Subtotal requires a function number and range",
            ));
        }
        if !arguments[1..]
            .iter()
            .all(|value| matches!(value, Value::Object(_) | Value::Missing))
        {
            return Err(HostError::new(
                13,
                "A worksheet subtotal argument requires a range",
            ));
        }
        return Ok(Some(arguments));
    }
    let minimum = match function {
        "COUNTBLANK" => 1,
        "SUMPRODUCT" => 2,
        "MATCH" | "LOOKUP" | "ROUND" | "ROUNDUP" | "ROUNDDOWN" | "LARGE" | "SMALL" | "FIND"
        | "SEARCH" => 2,
        "VLOOKUP" | "HLOOKUP" => 3,
        _ => return Ok(None),
    };
    let arguments = required_arguments(arguments, minimum)?;
    let valid_table = |value: &Value| {
        matches!(value, Value::Object(_))
            || matches!(value, Value::Array(array) if array.bounds().len() <= 2)
    };
    let valid = match function {
        "COUNTBLANK" => matches!(arguments[0], Value::Object(_)),
        "SUMPRODUCT" => arguments.iter().all(valid_table),
        "ROUND" | "ROUNDUP" | "ROUNDDOWN" | "FIND" | "SEARCH" => true,
        "LARGE" | "SMALL" => valid_table(&arguments[0]),
        "LOOKUP" => valid_table(&arguments[1]) && arguments.get(2).is_none_or(valid_table),
        _ => valid_table(&arguments[1]),
    };
    if !valid {
        return Err(HostError::new(
            13,
            "A worksheet function argument requires a range or array",
        ));
    }
    Ok(Some(arguments))
}

fn criterion_arguments<'a>(
    function: &str,
    arguments: &'a [Value],
) -> Result<Option<&'a [Value]>, HostError> {
    let (required, pairs, output_range) = match function {
        "COUNTIF" | "SUMIF" | "AVERAGEIF" => (2, false, false),
        "COUNTIFS" => (2, true, false),
        "SUMIFS" | "AVERAGEIFS" => (3, true, true),
        _ => return Ok(None),
    };
    let arguments = required_arguments(arguments, required)?;
    let end = arguments.len();
    if pairs && !(end - required).is_multiple_of(2) {
        return Err(HostError::new(
            450,
            "Worksheet criteria require a range and a criterion",
        ));
    }
    for (index, value) in arguments.iter().enumerate() {
        let require_range = if output_range {
            index == 0 || !index.is_multiple_of(2)
        } else {
            index.is_multiple_of(2)
        };
        if require_range && !matches!(value, Value::Object(_)) {
            return Err(HostError::new(13, "A worksheet criteria range is required"));
        }
    }
    Ok(Some(arguments))
}

impl WorksheetHost<'_> {
    pub(super) fn call_worksheet_function(
        &mut self,
        function: &str,
        arguments: &[Value],
        throw_cell_errors: bool,
    ) -> Result<Option<Value>, HostError> {
        if arguments.len() > function_parameters(function).len() {
            return Err(HostError::new(450, "Too many worksheet function arguments"));
        }
        if function == "INDEX" {
            return self.call_index(arguments, throw_cell_errors).map(Some);
        }
        let book = BookView::new(self.staged.presentation());
        let sheet = book
            .index_of_slide(self.worksheet)
            .ok_or_else(|| HostError::new(1004, "No active worksheet"))?;
        let arguments = match fixed_arguments(function, arguments)? {
            Some(arguments) => arguments,
            None => criterion_arguments(function, arguments)?.unwrap_or(arguments),
        };
        let mut remaining = MAX_RANGE_INSPECT_CELLS as usize;
        let arguments = arguments
            .iter()
            .filter(|value| function == "AGGREGATE" || !matches!(value, Value::Missing))
            .map(|value| {
                if function == "SUMPRODUCT"
                    && let Value::Object(handle) = value
                {
                    let range = self.range(*handle)?;
                    let cells: u64 = range.areas.iter().copied().map(range_count).sum();
                    remaining = usize::try_from(cells)
                        .ok()
                        .and_then(|cells| remaining.checked_sub(cells))
                        .ok_or_else(|| {
                            HostError::new(
                                28,
                                "Worksheet function range argument exceeds the element limit",
                            )
                        })?;
                }
                self.function_argument(value, &book, &mut remaining)
            })
            .collect::<Result<Vec<_>, _>>()?;
        if arguments.is_empty() {
            return Err(HostError::new(
                449,
                "A worksheet function argument is required",
            ));
        }
        let (row, column) = self
            .selection
            .as_ref()
            .filter(|selection| selection.worksheet == self.worksheet)
            .map_or((0, 0), |selection| (selection.row, selection.column));
        let result = evaluate_cell(
            &book,
            &Stored,
            sheet,
            row,
            column,
            &Expr::Call {
                name: function.into(),
                args: arguments,
            },
        );
        cell_result(result, function, throw_cell_errors).map(Some)
    }

    fn call_index(
        &mut self,
        arguments: &[Value],
        throw_cell_errors: bool,
    ) -> Result<Value, HostError> {
        let end = arguments
            .iter()
            .rposition(|value| *value != Value::Missing)
            .map_or(0, |i| i + 1);
        let arguments = &arguments[..end];
        let Some(first) = arguments.first().filter(|value| **value != Value::Missing) else {
            return Err(HostError::new(449, "Index requires a range or array"));
        };
        let range = match first {
            Value::Object(handle) => Some(self.range(*handle)?.worksheet),
            Value::Array(array) if (1..=2).contains(&array.bounds().len()) && end < 4 => None,
            _ => return Err(HostError::new(13, "Invalid Index range or array")),
        };
        if end < 2 {
            return Err(HostError::new(449, "Index requires at least one position"));
        }
        for position in &arguments[1..] {
            if matches!(position, Value::Array(_))
                || matches!(position, Value::Object(handle)
                    if self.range(*handle)?.areas.iter().map(|area| super::range_count(*area)).sum::<u64>() != 1)
            {
                return Err(HostError::new(13, "An Index position must be scalar"));
            }
        }
        let book = BookView::new(self.staged.presentation());
        let sheet = book
            .index_of_slide(self.worksheet)
            .ok_or_else(|| HostError::new(1004, "No active worksheet"))?;
        let mut remaining = MAX_RANGE_INSPECT_CELLS as usize;
        let args = arguments
            .iter()
            .map(|value| self.function_argument(value, &book, &mut remaining))
            .collect::<Result<Vec<_>, _>>()?;
        let mut ctx = Ctx::new(&book, &Stored, sheet, 0, 0);
        let mut result = ctx.eval(&Expr::Call {
            name: "INDEX".into(),
            args,
        });
        if let CalcValue::Ref(areas) = &result {
            if let [area] = areas.as_slice() {
                if end == 4
                    && let Some(worksheet) = range
                {
                    let cell = corners(
                        area.first_row,
                        area.first_column,
                        area.last_row,
                        area.last_column,
                    );
                    return self
                        .register_range(worksheet, Arc::from([cell]), RangeView::Cells)?
                        .ok_or_else(|| HostError::new(1004, "Index did not return a Range"));
                }
                if !area.is_cell() {
                    if u64::from(area.rows()) * u64::from(area.columns()) > MAX_RANGE_INSPECT_CELLS
                    {
                        return Err(HostError::new(
                            28,
                            "Index result exceeds the array element limit",
                        ));
                    }
                    result = ctx.ref_to_array(areas);
                }
            }
        }
        if let CalcValue::Array(array) = result {
            let values = (0..array.columns)
                .flat_map(|column| {
                    (0..array.rows).map({
                        let array = &array;
                        move |row| cell_result(array.get(row, column).to_cell(), "INDEX", false)
                    })
                })
                .collect::<Result<Vec<_>, _>>()?;
            return VbaArray::from_automation_values(
                vec![(1, array.rows as i32), (1, array.columns as i32)],
                values,
            )
            .map(|array| Value::Array(Box::new(array)))
            .ok_or_else(|| HostError::new(13, "Invalid Index result dimensions"));
        }
        cell_result(ctx.cell_result(result), "INDEX", throw_cell_errors)
    }

    fn function_argument(
        &self,
        value: &Value,
        book: &BookView<'_>,
        remaining: &mut usize,
    ) -> Result<Expr, HostError> {
        if let Value::Object(handle) = value {
            let range = self.range(*handle)?;
            if range.view == RangeView::Areas {
                return Err(HostError::new(
                    13,
                    "A Range is required, not its Areas collection",
                ));
            }
            let name = book
                .index_of_slide(range.worksheet)
                .map(|index| book.sheet_name(index).to_owned())
                .ok_or_else(|| HostError::new(1004, "Worksheet is unavailable"))?;
            let mut references = range.areas.iter().map(|area| {
                let corner = |row, column| Corner {
                    row,
                    column,
                    row_fixed: true,
                    column_fixed: true,
                };
                Expr::Ref(AreaRef {
                    sheet: Some(SheetRef {
                        first: name.clone(),
                        last: None,
                        book: None,
                        path: None,
                    }),
                    start: corner(area.first_row, area.first_column),
                    end: corner(area.last_row, area.last_column),
                    whole_columns: range.view == RangeView::Columns,
                    whole_rows: range.view == RangeView::Rows,
                })
            });
            let first = references
                .next()
                .ok_or_else(|| HostError::new(1004, "Range is empty"))?;
            let rest: Vec<_> = references.collect();
            return Ok(if rest.is_empty() {
                first
            } else {
                Expr::Union(std::iter::once(first).chain(rest).collect())
            });
        }
        if let Value::Array(array) = value {
            let mut cell = |index: &[i32]| {
                *remaining = remaining.checked_sub(1).ok_or_else(|| {
                    HostError::new(
                        28,
                        "Worksheet function array argument exceeds the element limit",
                    )
                })?;
                let value = array.value_at(index).ok_or_else(|| {
                    HostError::new(9, "Could not read the worksheet function array")
                })?;
                Ok(scalar_argument(&value))
            };
            let rows = match array.bounds() {
                &[(first_row, last_row), (first_column, last_column)]
                    if first_row <= last_row && first_column <= last_column =>
                {
                    (first_row..=last_row)
                        .map(|row| {
                            (first_column..=last_column)
                                .map(|column| cell(&[row, column]))
                                .collect::<Result<Vec<_>, _>>()
                        })
                        .collect::<Result<Vec<_>, _>>()?
                }
                _ => {
                    let values = array
                        .indices()
                        .map(|index| cell(&index))
                        .collect::<Result<Vec<_>, _>>()?;
                    if values.is_empty() {
                        return Ok(Expr::Error(CellError::Value));
                    }
                    vec![values]
                }
            };
            return Ok(Expr::Array(rows));
        }
        Ok(scalar_argument(value))
    }
}

fn cell_result(
    result: CellValue,
    function: &str,
    throw_cell_errors: bool,
) -> Result<Value, HostError> {
    Ok(match result {
        CellValue::Number(number) => Value::Double(number),
        CellValue::Error(error) if throw_cell_errors => {
            return Err(HostError::new(
                1004,
                format!("WorksheetFunction {function} returned {error}"),
            ));
        }
        CellValue::Error(error) => Value::Error(
            CELL_ERRORS
                .iter()
                .find(|(_, _, known)| *known == error)
                .map_or(2015, |(_, number, _)| *number),
        ),
        CellValue::Text(value) => Value::Text(value),
        CellValue::Bool(value) => Value::Boolean(value),
        CellValue::Empty => Value::Empty,
    })
}

fn scalar_argument(value: &Value) -> Expr {
    match value {
        Value::Empty | Value::Missing => Expr::Missing,
        Value::Boolean(value) => Expr::Bool(*value),
        Value::Text(text) => Expr::Text(text.clone()),
        Value::Error(number) => Expr::Error(
            CELL_ERRORS
                .iter()
                .find(|(_, known, _)| known == number)
                .map_or(CellError::Value, |(_, _, error)| *error),
        ),
        value => value
            .worksheet_number()
            .map_or(Expr::Error(CellError::Value), Expr::Number),
    }
}

#[cfg(test)]
mod tests {
    use ibis_doc_model::Document;
    use ibis_formats::{Kind, blank};

    use super::super::{WorkbookMacroError, run_workbook_macro};

    #[test]
    fn vba_worksheet_aggregate_preserves_options_and_array_k_positions() {
        let mut document = Document::new(blank(Kind::Workbook));
        let sheet = document.presentation().slides[0].id;
        let result = run_workbook_macro(
            &mut document,
            sheet,
            r#"
Option Explicit
Sub Run()
    Dim wf As Excel.WorksheetFunction
    Set wf = Application.WorksheetFunction
    Range("A1").Value2 = 2
    Range("A2").Value2 = 4
    Range("A3").Value2 = CVErr(2042)
    Range("A4").Formula = "=SUBTOTAL(9,A1:A2)"
    Range("B1").Value2 = 10
    Rows(2).Hidden = True
    Debug.Print wf.Aggregate(Arg5:=Range("B1"), Arg3:=Range("A1:A4"), Arg2:=3, Arg1:=9)
    Debug.Print wf.Aggregate(Arg3:=Range("A1:A2"), Arg1:=9)
    Debug.Print wf.Aggregate(14, 6, Array(2, 8, CVErr(2042), 5), 2)
    Debug.Print IsError(Application.Aggregate(Arg1:=14, Arg3:=Array(8, 5), Arg5:=2))
    On Error Resume Next
    Debug.Print wf.Aggregate(14, 6, Array(8, 5))
    Debug.Print Err.Number
    Err.Clear
    Debug.Print wf.Aggregate(9, 0, Array(8, 5))
    Debug.Print Err.Number
End Sub
"#,
            "Run",
            &[],
        )
        .unwrap();
        assert_eq!(
            result.immediate_output,
            ["12", "6", "5", "True", "1004", "1004"]
        );
    }

    #[test]
    fn vba_worksheet_subtotal_observes_hidden_rows_nested_totals_and_named_ranges() {
        let mut document = Document::new(blank(Kind::Workbook));
        let sheet = document.presentation().slides[0].id;
        let result = run_workbook_macro(
            &mut document,
            sheet,
            r#"
Option Explicit
Sub Run()
    Dim wf As Excel.WorksheetFunction
    Set wf = Application.WorksheetFunction
    Range("A1:A3").Value2 = 2
    Range("B1").Value2 = 10
    Rows(2).Hidden = True
    Range("A4").Formula = "=SUBTOTAL(9,A1:A3)"
    Debug.Print Range("A4").Value2, wf.Subtotal(Arg2:=Range("A1:A4"), Arg1:=9)
    Debug.Print wf.Subtotal(109, Range("A1:A4"))
    Debug.Print wf.Subtotal(Arg4:=Range("B1"), Arg2:=Range("A1:A4"), Arg1:=109)
    Debug.Print IsError(Application.Subtotal(42, Range("A1")))
    On Error Resume Next
    Debug.Print wf.Subtotal(42, Range("A1"))
    Debug.Print Err.Number
    Err.Clear
    Debug.Print wf.Subtotal(9, Array(4, 5))
    Debug.Print Err.Number
    Err.Clear
    Debug.Print wf.Subtotal(Arg1:=9, Arg3:=Range("A1"))
    Debug.Print Err.Number
End Sub
"#,
            "Run",
            &[],
        )
        .unwrap();
        assert_eq!(
            result.immediate_output,
            ["6\t6", "4", "14", "True", "1004", "13", "449"]
        );
    }

    #[test]
    fn vba_worksheet_aggregates_preserve_range_and_array_semantics() {
        let mut document = Document::new(blank(Kind::Workbook));
        let sheet = document.presentation().slides[0].id;
        let result = run_workbook_macro(
            &mut document,
            sheet,
            r#"
Option Explicit
Sub Run()
    Dim wf As Excel.WorksheetFunction
    Set wf = Application.WorksheetFunction
    Range("A1:A3").Value2 = 4
    Range("A1").Formula = "="""""
    Range("A2").Value2 = 0
    Debug.Print wf.CountBlank(Arg1:=Range("A1:A4")), wf.CountBlank(Columns(1)), wf.CountBlank(Cells)
    Debug.Print wf.CountBlank(Range("XFD100:XFD1048576"))
    Range("A1").Value2 = True
    Range("A2").Value2 = "text"
    Debug.Print wf.AverageA(Range("A1:A3")), wf.MinA(Range("A1:A3")), wf.MaxA(Array(True, "text", 8))
    Debug.Print wf.Product(Arg2:="2", Arg1:=Range("A1:A3"))
    Debug.Print wf.SumProduct(Arg2:=Array(3, 5, 9), Arg1:=Array(2, "text", 4))
    Debug.Print IsError(Application.SumProduct(Array(1, 2), Array(3)))
    On Error Resume Next
    Debug.Print wf.SumProduct(Array(1, 2), Array(3))
    Debug.Print Err.Number
    Err.Clear
    Debug.Print wf.CountBlank(4)
    Debug.Print Err.Number
End Sub
"#,
            "Run",
            &[],
        )
        .unwrap();
        assert_eq!(
            result.immediate_output,
            [
                "2\t1048574\t17179869182",
                "1048477",
                "1.6666666666666667\t0\t8",
                "8",
                "42",
                "True",
                "1004",
                "13",
            ]
        );
        let error = run_workbook_macro(
            &mut document,
            sheet,
            "Sub Run()\nDebug.Print Application.SumProduct(Columns(1), Columns(2))\nEnd Sub",
            "Run",
            &[],
        )
        .unwrap_err();
        assert!(matches!(error, WorkbookMacroError::Runtime(error) if error.number == 28));
    }
}
