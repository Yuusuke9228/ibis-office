// SPDX-License-Identifier: AGPL-3.0-only

use ibis_calc::{
    eval::{Book, Stored, evaluate_cell},
    formula::{AreaRef, Corner, Expr, SheetRef},
};
use ibis_doc_model::{CellError, CellValue, sheet_calc::BookView};
use ibis_vba::{HostError, Value};

use super::{
    CELL_ERRORS, MAX_RANGE_INSPECT_CELLS, RANGE_COMBINATION_PARAMETERS, RangeView, WorksheetHost,
};

pub(super) fn function(name: &str) -> Option<&'static str> {
    Some(match name {
        "sum" => "SUM",
        "average" => "AVERAGE",
        "count" => "COUNT",
        "counta" => "COUNTA",
        "min" => "MIN",
        "max" => "MAX",
        "sumif" => "SUMIF",
        "countif" => "COUNTIF",
        "averageif" => "AVERAGEIF",
        "sumifs" => "SUMIFS",
        "countifs" => "COUNTIFS",
        "averageifs" => "AVERAGEIFS",
        _ => return None,
    })
}

pub(super) fn function_parameters(function: &str) -> &'static [&'static str] {
    match function {
        "COUNTIF" => &RANGE_COMBINATION_PARAMETERS[..2],
        "SUMIF" | "AVERAGEIF" => &RANGE_COMBINATION_PARAMETERS[..3],
        _ => &RANGE_COMBINATION_PARAMETERS,
    }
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
    let end = arguments
        .iter()
        .rposition(|value| *value != Value::Missing)
        .map_or(0, |last| last + 1);
    let arguments = &arguments[..end];
    if end < required || arguments.contains(&Value::Missing) {
        return Err(HostError::new(449, "Missing worksheet criteria argument"));
    }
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
        &self,
        function: &str,
        arguments: &[Value],
        throw_cell_errors: bool,
    ) -> Result<Option<Value>, HostError> {
        if arguments.len() > function_parameters(function).len() {
            return Err(HostError::new(450, "Too many worksheet function arguments"));
        }
        let book = BookView::new(self.staged.presentation());
        let sheet = book
            .index_of_slide(self.worksheet)
            .ok_or_else(|| HostError::new(1004, "No active worksheet"))?;
        let arguments = criterion_arguments(function, arguments)?.unwrap_or(arguments);
        let mut remaining = MAX_RANGE_INSPECT_CELLS as usize;
        let arguments = arguments
            .iter()
            .filter(|value| !matches!(value, Value::Missing))
            .map(|value| self.function_argument(value, &book, &mut remaining))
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
        match result {
            CellValue::Number(number) => Ok(Some(Value::Double(number))),
            CellValue::Error(error) if throw_cell_errors => Err(HostError::new(
                1004,
                format!("WorksheetFunction {function} returned {error}"),
            )),
            CellValue::Error(error) => {
                let code = CELL_ERRORS
                    .iter()
                    .find(|(_, _, known)| *known == error)
                    .map_or(2015, |(_, number, _)| *number);
                Ok(Some(Value::Error(code)))
            }
            _ => Err(HostError::new(1004, "Invalid worksheet function result")),
        }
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
            let mut cells = Vec::new();
            for index in array.indices() {
                *remaining = remaining.checked_sub(1).ok_or_else(|| {
                    HostError::new(
                        28,
                        "Worksheet function array argument exceeds the element limit",
                    )
                })?;
                let value = array.value_at(&index).ok_or_else(|| {
                    HostError::new(9, "Could not read the worksheet function array")
                })?;
                cells.push(scalar_argument(&value));
            }
            return Ok(if cells.is_empty() {
                Expr::Error(CellError::Value)
            } else {
                Expr::Array(vec![cells])
            });
        }
        Ok(scalar_argument(value))
    }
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
