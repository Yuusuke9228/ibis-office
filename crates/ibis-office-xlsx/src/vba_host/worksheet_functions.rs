// SPDX-License-Identifier: AGPL-3.0-only

use ibis_calc::{
    eval::{Book, Ctx, Stored, Value as CalcValue, evaluate_cell, to_number},
    formula::{AreaRef, Corner, Expr},
};
use ibis_doc_model::{CellError, CellValue, sheet_calc::BookView};
use ibis_vba::{HostError, Value, VbaArray};
use super::range_query::RangeQuery;

use super::worksheet_function_catalog as catalog;

use super::{
    CELL_ERRORS, MAX_COLUMN, MAX_RANGE_INSPECT_CELLS, MAX_ROW, RANGE_COMBINATION_PARAMETERS,
    RangeSheet, RangeView, WorksheetHost, corners, range_count,
};

pub(super) fn function(name: &str) -> Option<&'static str> {
    signature(name).map(|(function, _)| function)
}

/// XLSX calculation name and Automation return type from Excel.WorksheetFunction.
pub(super) fn signature(name: &str) -> Option<(&'static str, Option<i16>)> {
    Some(match name {
        "sum" => ("SUM", Some(5)),
        "average" => ("AVERAGE", Some(5)),
        "averagea" => ("AVERAGEA", None),
        "count" => ("COUNT", Some(5)),
        "counta" => ("COUNTA", Some(5)),
        "countblank" => ("COUNTBLANK", Some(5)),
        "min" => ("MIN", Some(5)),
        "mina" => ("MINA", None),
        "max" => ("MAX", Some(5)),
        "maxa" => ("MAXA", None),
        "product" => ("PRODUCT", Some(5)),
        "sumproduct" => ("SUMPRODUCT", Some(5)),
        "subtotal" => ("SUBTOTAL", Some(5)),
        "aggregate" => ("AGGREGATE", Some(5)),
        "sumif" => ("SUMIF", Some(5)),
        "countif" => ("COUNTIF", Some(5)),
        "averageif" => ("AVERAGEIF", Some(5)),
        "sumifs" => ("SUMIFS", Some(5)),
        "countifs" => ("COUNTIFS", Some(5)),
        "averageifs" => ("AVERAGEIFS", Some(5)),
        "match" => ("MATCH", Some(5)),
        "xmatch" => ("XMATCH", Some(5)),
        "lookup" => ("LOOKUP", Some(12)),
        "xlookup" => ("XLOOKUP", Some(12)),
        "vlookup" => ("VLOOKUP", Some(12)),
        "hlookup" => ("HLOOKUP", Some(12)),
        "round" => ("ROUND", Some(5)),
        "roundup" => ("ROUNDUP", Some(5)),
        "rounddown" => ("ROUNDDOWN", Some(5)),
        "mround" => ("MROUND", Some(5)),
        "quotient" => ("QUOTIENT", Some(5)),
        "median" => ("MEDIAN", Some(5)),
        "stdev" => ("STDEV", Some(5)),
        "stdev_s" => ("STDEV.S", Some(5)),
        "stdevp" => ("STDEVP", Some(5)),
        "stdev_p" => ("STDEV.P", Some(5)),
        "var" => ("VAR", Some(5)),
        "var_s" => ("VAR.S", Some(5)),
        "varp" => ("VARP", Some(5)),
        "var_p" => ("VAR.P", Some(5)),
        "large" => ("LARGE", Some(5)),
        "small" => ("SMALL", Some(5)),
        "index" => ("INDEX", Some(12)),
        "find" => ("FIND", Some(5)),
        "search" => ("SEARCH", Some(5)),
        "clean" => ("CLEAN", Some(8)),
        "trim" => ("TRIM", Some(8)),
        "proper" => ("PROPER", Some(8)),
        "rept" => ("REPT", Some(8)),
        "unichar" => ("UNICHAR", Some(8)),
        "unicode" => ("UNICODE", Some(5)),
        "substitute" => ("SUBSTITUTE", Some(8)),
        "replace" => ("REPLACE", Some(8)),
        "text" => ("TEXT", Some(8)),
        "base" => ("BASE", Some(8)),
        "decimal" => ("DECIMAL", Some(5)),
        "days" => ("DAYS", Some(5)),
        "edate" => ("EDATE", Some(5)),
        "eomonth" => ("EOMONTH", Some(5)),
        "workday" => ("WORKDAY", Some(5)),
        "workday_intl" => ("WORKDAY.INTL", Some(5)),
        "networkdays" => ("NETWORKDAYS", Some(5)),
        "networkdays_intl" => ("NETWORKDAYS.INTL", Some(5)),
        "isnumber" => ("ISNUMBER", Some(11)),
        "istext" => ("ISTEXT", Some(11)),
        "isnontext" => ("ISNONTEXT", Some(11)),
        "islogical" => ("ISLOGICAL", Some(11)),
        "iserror" => ("ISERROR", Some(11)),
        "iserr" => ("ISERR", Some(11)),
        "isna" => ("ISNA", Some(11)),
        "isformula" => ("ISFORMULA", Some(11)),
        "convert" => ("CONVERT", Some(5)),
        "numbervalue" => ("NUMBERVALUE", Some(5)),
        "roman" => ("ROMAN", Some(8)),
        "transpose" => ("TRANSPOSE", Some(12)),
        "webservice" => ("WEBSERVICE", Some(12)),
        "mmult" => ("MMULT", Some(12)),
        "minverse" => ("MINVERSE", Some(12)),
        "mdeterm" => ("MDETERM", Some(5)),
        "munit" => ("MUNIT", Some(12)),

        _ => {
            let (formula, kind) = catalog::method(name)?;
            (formula, Some(kind.value_type()))
        }
    })
}

pub(super) fn function_parameters(function: &str) -> &'static [&'static str] {
    match function {
        "WEBSERVICE" => &["url"],
        name if information_function(name) => &RANGE_COMBINATION_PARAMETERS[..1],
        "COUNTBLANK" | "TRANSPOSE" | "MINVERSE" | "MDETERM" | "MUNIT" | "CLEAN" | "TRIM"
        | "PROPER" | "UNICHAR" | "UNICODE" => &RANGE_COMBINATION_PARAMETERS[..1],
        "COUNTIF" | "ROUND" | "ROUNDUP" | "ROUNDDOWN" | "LARGE" | "SMALL" | "MMULT" | "TEXT"
        | "REPT" | "DECIMAL" | "ROMAN" | "DAYS" | "EDATE" | "EOMONTH" | "MROUND" | "QUOTIENT" => {
            &RANGE_COMBINATION_PARAMETERS[..2]
        }

        "SUMIF" | "AVERAGEIF" | "MATCH" | "LOOKUP" | "FIND" | "SEARCH" | "BASE" | "CONVERT"
        | "NUMBERVALUE" => &RANGE_COMBINATION_PARAMETERS[..3],
        "VLOOKUP" | "HLOOKUP" | "INDEX" | "XMATCH" | "SUBSTITUTE" | "REPLACE" => {
            &RANGE_COMBINATION_PARAMETERS[..4]
        }
        "WORKDAY" | "NETWORKDAYS" => &RANGE_COMBINATION_PARAMETERS[..3],
        "WORKDAY.INTL" | "NETWORKDAYS.INTL" => &RANGE_COMBINATION_PARAMETERS[..4],
        "XLOOKUP" => &RANGE_COMBINATION_PARAMETERS[..6],
        _ if let Some((info, _)) = catalog::function(function) => {
            &RANGE_COMBINATION_PARAMETERS[..catalog::automation_max_arity(info)]
        }
        _ => &RANGE_COMBINATION_PARAMETERS,
    }
}

fn information_function(function: &str) -> bool {
    matches!(
        function,
        "ISNUMBER"
            | "ISTEXT"
            | "ISNONTEXT"
            | "ISLOGICAL"
            | "ISERROR"
            | "ISERR"
            | "ISNA"
            | "ISFORMULA"
    )
}

fn holiday_argument(function: &str) -> Option<usize> {
    match function {
        "WORKDAY" | "NETWORKDAYS" => Some(2),
        "WORKDAY.INTL" | "NETWORKDAYS.INTL" => Some(3),
        _ => None,
    }
}

fn holiday_range_cell_count(book: &BookView<'_>, range: &RangeQuery<'_>) -> Result<u64, HostError> {
    let sheet = match range.source {
        RangeSheet::Current(id) => book.index_of_slide(id),
        RangeSheet::OpenWorkbook { .. } => book.external_reference(&range.reference()).map(|(first, _)| first),
    }
        .ok_or_else(|| HostError::new(1004, "Worksheet is unavailable"))?;
    let (used_rows, used_columns) = book.extent(sheet);
    Ok(range
        .areas
        .iter()
        .copied()
        .map(|mut area| {
            // Like the calculation engine, materialize open axes only through used cells.
            if area.last_row == MAX_ROW {
                area.last_row = area.last_row.min(used_rows.max(area.first_row + 1) - 1);
            }
            if area.last_column == MAX_COLUMN {
                area.last_column = area
                    .last_column
                    .min(used_columns.max(area.first_column + 1) - 1);
            }
            range_count(area)
        })
        .sum())
}

fn calendar_date_argument(function: &str, index: usize) -> bool {
    match function {
        "DAYS" | "DAYS360" | "NETWORKDAYS" | "NETWORKDAYS.INTL" | "YEARFRAC" => index < 2,
        "AMORDEGRC" | "AMORLINC" => (1..=2).contains(&index),
        "ACCRINTM" | "COUPDAYBS" | "COUPDAYS" | "COUPDAYSNC" | "COUPNCD" | "COUPNUM"
        | "COUPPCD" | "DISC" | "DURATION" | "INTRATE" | "MDURATION" | "PRICE" | "PRICEDISC"
        | "RECEIVED" | "TBILLEQ" | "TBILLPRICE" | "TBILLYIELD" | "YIELD" | "YIELDDISC" => index < 2,
        "ACCRINT" | "PRICEMAT" | "YIELDMAT" | "ODDLPRICE" | "ODDLYIELD" => index < 3,
        "ODDFPRICE" | "ODDFYIELD" => index < 4,
        "EDATE" | "EOMONTH" | "WORKDAY" | "WORKDAY.INTL" | "ISOWEEKNUM" | "WEEKDAY" | "WEEKNUM"
            if index == 0 => true,
        _ => holiday_argument(function) == Some(index),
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
    if information_function(function) {
        return required_arguments(arguments, 1).map(Some);
    }
    let valid_table = |value: &Value| {
        matches!(value, Value::Object(_))
            || matches!(value, Value::Array(array) if array.bounds().len() <= 2)
    };
    if matches!(function, "XLOOKUP" | "XMATCH") {
        let lookup_value_required = function == "XMATCH";
        let minimum = if lookup_value_required { 2 } else { 3 };
        let required_start = usize::from(!lookup_value_required);
        if arguments.len() < minimum || arguments[required_start..minimum].contains(&Value::Missing)
        {
            return Err(HostError::new(449, "Missing worksheet function argument"));
        }
        if !arguments[1..minimum].iter().all(valid_table) {
            return Err(HostError::new(
                13,
                "A lookup argument requires a range or array",
            ));
        }
        return Ok(Some(arguments));
    }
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
    if holiday_argument(function).is_some() {
        if arguments.len() < 2 || arguments[..2].contains(&Value::Missing) {
            return Err(HostError::new(449, "Missing worksheet function argument"));
        }
        return Ok(Some(arguments));
    }
    let minimum = match function {
        "COUNTBLANK" | "CLEAN" | "TRIM" | "PROPER" | "UNICHAR" | "UNICODE" | "ROMAN" => 1,
        "SUMPRODUCT" | "TEXT" | "REPT" | "BASE" | "DECIMAL" | "DAYS" | "EDATE" | "EOMONTH" => 2,
        "MATCH" | "LOOKUP" | "ROUND" | "ROUNDUP" | "ROUNDDOWN" | "LARGE" | "SMALL" | "FIND"
        | "SEARCH" | "MROUND" | "QUOTIENT" => 2,
        "VLOOKUP" | "HLOOKUP" | "SUBSTITUTE" | "CONVERT" | "NUMBERVALUE" => 3,
        "REPLACE" => 4,
        _ => return Ok(None),
    };
    let arguments = required_arguments(arguments, minimum)?;
    let valid = match function {
        "COUNTBLANK" => matches!(arguments[0], Value::Object(_)),
        "SUMPRODUCT" => arguments.iter().all(valid_table),
        "ROUND" | "ROUNDUP" | "ROUNDDOWN" | "FIND" | "SEARCH" | "CLEAN" | "TRIM" | "PROPER"
        | "UNICHAR" | "UNICODE" | "SUBSTITUTE" | "REPLACE" | "TEXT" | "REPT" | "BASE"
        | "DECIMAL" | "CONVERT" | "NUMBERVALUE" | "ROMAN" | "DAYS" | "EDATE" | "EOMONTH"
        | "MROUND" | "QUOTIENT" => true,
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
        let mut matrices = None;
        for (index, value) in arguments.iter().enumerate() {
            if let Some(matrix) = nested_matrix(value)? {
                matrices.get_or_insert_with(|| arguments.to_vec())[index] = matrix;
            }
        }
        let arguments = matrices.as_deref().unwrap_or(arguments);
        if function == "INDEX" {
            return self.call_index(arguments, throw_cell_errors).map(Some);
        }
        if function == "WEBSERVICE" {
            let [url] = arguments else {
                return Err(HostError::new(449, "WebService requires a URL"));
            };
            let url = match url {
                Value::Text(url) => url,
                Value::Object(range) => {
                    let range = self.range(*range)?;
                    let first = range.areas[0];
                    let model = self.sheet(range.worksheet)?;
                    match model.cell(first.first_row, first.first_column).map(|cell| &cell.value) {
                        Some(CellValue::Text(url)) => url,
                        Some(CellValue::Error(error)) =>
                            return cell_result(CellValue::Error(*error), function, throw_cell_errors).map(Some),
                        _ => return cell_result(CellValue::Error(CellError::Value), function, throw_cell_errors).map(Some),
                    }
                }
                Value::Missing => return Err(HostError::new(449, "WebService requires a URL")),
                Value::Error(code) => {
                    let error = CELL_ERRORS.iter().find(|(_, known, _)| known == code)
                        .map_or(CellError::Value, |(_, _, error)| *error);
                    return cell_result(CellValue::Error(error), function, throw_cell_errors).map(Some);
                }
                _ => return cell_result(CellValue::Error(CellError::Value), function, throw_cell_errors).map(Some),
            };
            let result = super::webservice::get(url)
                .map_or(CellValue::Error(CellError::Value), CellValue::Text);
            return cell_result(result, function, throw_cell_errors).map(Some);
        }
        let mut book = BookView::new(self.staged.presentation());
        self.ranges.opened_workbooks.attach_open_workbooks(&mut book);
        let sheet = book
            .index_of_slide(self.worksheet)
            .ok_or_else(|| HostError::new(1004, "No active worksheet"))?;
        let additional = catalog::function(function);
        let arguments = if let Some((info, _)) = additional {
            let minimum = usize::from(info.min_args);
            if arguments.len() < minimum || arguments[..minimum].contains(&Value::Missing) {
                return Err(HostError::new(449, "Missing worksheet function argument"));
            }
            let end = arguments.iter().rposition(|value| *value != Value::Missing)
                .map_or(0, |index| index + 1);
            &arguments[..end]
        } else {
            match fixed_arguments(function, arguments)? {
                Some(arguments) => arguments,
                None => criterion_arguments(function, arguments)?.unwrap_or(arguments),
            }
        };
        if function == "PHONETIC" {
            let result = match &arguments[0] {
                Value::Object(handle) => {
                    let range = self.range_query(*handle)?;
                    if let [area] = range.areas.as_ref() {
                        let sheet = range.sheet;
                        let value = sheet.cell(area.first_row, area.first_column).map_or("", |cell| {
                            cell.phonetic.as_deref().unwrap_or(&cell.text)
                        });
                        CellValue::Text(value.to_owned())
                    } else {
                        CellValue::Error(CellError::NA)
                    }
                }
                Value::Nothing => return Err(HostError::new(91, "Object variable not set")),
                _ => return Err(HostError::new(13, "Phonetic requires a Range for Arg1")),
            };
            return cell_result(result, function, throw_cell_errors).map(Some);
        }
        if function == "CHOOSE"
            && let Some((rows, columns)) = self.matrix_dimensions(&arguments[0])?
            && (rows > 1 || columns > 1)
        {
            let (rows, columns) = arguments[1..].iter().try_fold(
                (rows, columns),
                |(rows, columns), arg| -> Result<(u64, u64), HostError> {
                    let (r, c) = self.matrix_dimensions(arg)?.unwrap_or((1, 1));
                    Ok((rows.max(r), columns.max(c)))
                },
            )?;
            if rows.saturating_mul(columns) > MAX_RANGE_INSPECT_CELLS {
                return Err(HostError::new(28, "Worksheet function result exceeds the element limit"));
            }
        }
        if throw_cell_errors && (function == "ISFORMULA" || catalog::requires_database_range(function)) {
            match arguments[0] {
                Value::Object(_) => {}
                Value::Nothing => return Err(HostError::new(91, "Object variable not set")),
                _ => {
                    return Err(HostError::new(
                        13,
                        format!("WorksheetFunction {function} requires a Range for Arg1"),
                    ));
                }
            }
        }
        let holiday = holiday_argument(function);
        let matrix_input = matches!(function, "MMULT" | "MINVERSE" | "MDETERM");
        let matrix_output = matches!(function, "MMULT" | "MINVERSE" | "MUNIT")
            || additional.is_some_and(|(_, kind)| kind == catalog::ResultKind::Array);
        let array_aware = matrix_input
            || additional.is_some()
            || matches!(function, "TRANSPOSE" | "XLOOKUP" | "XMATCH");
        if matrix_input || function == "MUNIT" {
            let minimum = if function == "MMULT" { 2 } else { 1 };
            required_arguments(arguments, minimum)?;
            if matrix_input && !self.valid_matrix_dimensions(function, arguments)? {
                return cell_result(
                    CellValue::Error(CellError::Value),
                    function,
                    throw_cell_errors,
                )
                .map(Some);
            }
        }
        let mut remaining = MAX_RANGE_INSPECT_CELLS as usize;
        let arguments = arguments
            .iter()
            .enumerate()
            .filter(|(_, value)| {
                holiday.is_some()
                    || matches!(function, "AGGREGATE" | "CHOOSE" | "XLOOKUP" | "XMATCH")
                    || additional.is_some_and(|(info, _)| info.max_args < 255)
                    || !matches!(value, Value::Missing)
            })
            .map(|(index, value)| {
                if (array_aware
                    || function == "SUMPRODUCT"
                    || information_function(function)
                    || holiday == Some(index))
                    && let Value::Object(handle) = value
                {
                    let range = self.range_query(*handle)?;
                    let cells = if holiday == Some(index) {
                        holiday_range_cell_count(&book, &range)?
                    } else {
                        range.areas.iter().copied().map(range_count).sum()
                    };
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
                if array_aware && matches!(value, Value::Array(array) if array.bounds().len() > 2) {
                    return Err(HostError::new(
                        13,
                        "Worksheet function accepts at most two array dimensions",
                    ));
                }
                if function == "XLOOKUP" && index == 3 && *value == Value::Empty {
                    // An explicit VBA Empty fallback returns Empty. Keep it
                    // distinguishable from an omitted argument in the worksheet AST.
                    return Ok(Expr::Array(vec![vec![Expr::Missing]]));
                }
                let convert_date = book.date1904() && calendar_date_argument(function, index);
                let scalar = |value: &Value| {
                    if matches!(function, "DOLLAR" | "FIXED" | "USDOLLAR") && index == 1 && *value == Value::Empty {
                        Expr::Number(0.0)
                    } else if function == "TRANSPOSE" {
                        transpose_scalar_argument(value)
                    } else if convert_date && let Value::Date(serial) = value {
                        // Automation Date has its own epoch; a numeric argument already uses the workbook epoch.
                        Expr::Number(serial - 1462.)
                    } else {
                        scalar_argument(value)
                    }
                };
                self.function_argument(value, &mut remaining, scalar)
            })
            .collect::<Result<Vec<_>, _>>()?;
        if arguments.is_empty() && !additional.is_some_and(|(info, _)| info.min_args == 0) {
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
        if function == "MUNIT" {
            let mut ctx = Ctx::new(&book, &Stored, sheet, row, column);
            let dimension = ctx.eval_scalar(&arguments[0]);
            if let Ok(dimension) = to_number(&dimension, ctx.date1904()).map(f64::trunc)
                && (1.0..=10_000.0).contains(&dimension)
                && dimension * dimension > MAX_RANGE_INSPECT_CELLS as f64
            {
                return Err(HostError::new(
                    28,
                    "Worksheet function result exceeds the element limit",
                ));
            }
        }
        if function == "DOLLAR" {
            // FIXED supplies Excel's rounding and coercion with a locale-neutral decimal point.
            // Apply the VBA host's regional settings after the numeric part is complete.
            let mut arguments = arguments;
            arguments.resize(2, Expr::Missing);
            arguments.push(Expr::Bool(true));
            let call = Expr::Call { name: "FIXED".into(), args: arguments };
            let result = evaluate_cell(&book, &Stored, sheet, row, column, &call);
            let result = match result {
                CellValue::Text(number) => CellValue::Text(ibis_vba::Host::format_worksheet_currency(self, &number)),
                value => value,
            };
            return cell_result(result, function, throw_cell_errors).map(Some);
        }
        let call = Expr::Call {
            name: function.into(),
            args: arguments,
        };
        let result = if matches!(function, "FINDB" | "SEARCHB" | "REPLACEB") {
            let mut ctx = Ctx::new(&book, &Stored, sheet, row, column);
            ctx.dbcs_text = ibis_vba::Host::comparison_locale(self).map_or_else(
                || crate::shell::i18n::language() == crate::shell::i18n::Language::Japanese,
                |locale| matches!(locale.split(['-', '_']).next(), Some("ja" | "zh" | "ko")),
            );
            let result = ctx.eval(&call);
            ctx.cell_result(result)
        } else if matrix_output
            || matches!(function, "TRANSPOSE" | "XLOOKUP" | "XMATCH" | "IFERROR" | "IFNA" | "CHOOSE" | "FILTERXML")
        {
            let mut ctx = Ctx::new(&book, &Stored, sheet, row, column);
            let result = if matches!(function, "IFERROR" | "IFNA") {
                ctx.eval_array(&call)
            } else {
                ctx.eval(&call)
            };
            let result = match result {
                CalcValue::Ref(areas) => ctx.ref_to_array(&areas),
                value => value,
            };
            match result {
                CalcValue::Array(array) if matrix_output || array.data.len() > 1 => {
                    return array_result(&array, function).map(Some);
                }
                CalcValue::Array(array) => array
                    .data
                    .first()
                    .map_or(CellValue::Empty, CalcValue::to_cell),
                value => value.to_cell(),
            }
        } else {
            evaluate_cell(&book, &Stored, sheet, row, column, &call)
        };
        cell_result(result, function, throw_cell_errors).map(Some)
    }

    fn valid_matrix_dimensions(
        &self,
        function: &str,
        arguments: &[Value],
    ) -> Result<bool, HostError> {
        let Some((rows, columns)) = self.matrix_dimensions(&arguments[0])? else {
            return Ok(false);
        };
        if function == "MMULT" {
            let Some((right_rows, right_columns)) = self.matrix_dimensions(&arguments[1])? else {
                return Ok(false);
            };
            // Excel documents #VALUE! for results with 5,461 or more cells.
            return Ok(columns == right_rows && rows.saturating_mul(right_columns) < 5_461);
        }
        let limit = if function == "MINVERSE" { 52 } else { 73 };
        Ok(rows == columns && rows <= limit)
    }

    fn matrix_dimensions(&self, value: &Value) -> Result<Option<(u64, u64)>, HostError> {
        let dimensions = match value {
            Value::Object(handle) => match self.range_query(*handle)?.areas.as_ref() {
                [area] => (
                    u64::from(area.last_row - area.first_row + 1),
                    u64::from(area.last_column - area.first_column + 1),
                ),
                _ => return Ok(None),
            },
            Value::Array(array) => {
                let extent = |(first, last): (i32, i32)| {
                    (i64::from(last) - i64::from(first) + 1).max(0) as u64
                };
                match array.bounds() {
                    [column] => (1, extent(*column)),
                    [row, column] => (extent(*row), extent(*column)),
                    _ => return Ok(None),
                }
            }
            _ => (1, 1),
        };
        Ok((dimensions.0 != 0 && dimensions.1 != 0).then_some(dimensions))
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
            Value::Object(handle) => Some(self.range_query(*handle)?.source),
            Value::Array(array) if (1..=2).contains(&array.bounds().len()) && end < 4 => None,
            _ => return Err(HostError::new(13, "Invalid Index range or array")),
        };
        if end < 2 {
            return Err(HostError::new(449, "Index requires at least one position"));
        }
        for position in &arguments[1..] {
            if matches!(position, Value::Array(_))
                || matches!(position, Value::Object(handle)
                    if self.range_query(*handle)?.areas.iter().map(|area| super::range_count(*area)).sum::<u64>() != 1)
            {
                return Err(HostError::new(13, "An Index position must be scalar"));
            }
        }
        let mut book = BookView::new(self.staged.presentation());
        self.ranges.opened_workbooks.attach_open_workbooks(&mut book);
        let sheet = book
            .index_of_slide(self.worksheet)
            .ok_or_else(|| HostError::new(1004, "No active worksheet"))?;
        let mut remaining = MAX_RANGE_INSPECT_CELLS as usize;
        let args = arguments
            .iter()
            .map(|value| self.function_argument(value, &mut remaining, scalar_argument))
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
                    return self.register_combined_range(worksheet, vec![cell])?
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
            return array_result(&array, "INDEX");
        }
        cell_result(ctx.cell_result(result), "INDEX", throw_cell_errors)
    }

    pub(super) fn function_argument(
        &self,
        value: &Value,
        remaining: &mut usize,
        scalar: impl Fn(&Value) -> Expr,
    ) -> Result<Expr, HostError> {
        if let Value::Object(handle) = value {
            let range = self.range_query(*handle)?;
            if range.view == RangeView::Areas {
                return Err(HostError::new(
                    13,
                    "A Range is required, not its Areas collection",
                ));
            }
            let mut references = range.areas.iter().map(|area| {
                let corner = |row, column| Corner {
                    row,
                    column,
                    row_fixed: true,
                    column_fixed: true,
                };
                Expr::Ref(AreaRef {
                    sheet: Some(range.reference()),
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
                Ok(scalar(&value))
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
        Ok(scalar(value))
    }
}

/// Excel marshals a rectangular array of arrays before calling the worksheet
/// function. Unequal rows raise type mismatch even for Application.Index.
fn nested_matrix(value: &Value) -> Result<Option<Value>, HostError> {
    let Value::Array(outer) = value else { return Ok(None) };
    let [(first, last)] = *outer.bounds() else { return Ok(None) };
    if !matches!(outer.value_at(&[first]), Some(Value::Array(_))) {
        return Ok(None);
    }
    let mismatch = || HostError::new(13, "Type mismatch");
    let height = i64::from(last) - i64::from(first) + 1;
    let mut columns = None;
    let mut values = Vec::new();
    for index in first..=last {
        let Some(Value::Array(row)) = outer.value_at(&[index]) else { return Err(mismatch()) };
        let [(low, high)] = *row.bounds() else { return Err(mismatch()) };
        let width = i64::from(high) - i64::from(low) + 1;
        if width <= 0 || *columns.get_or_insert(width) != width {
            return Err(mismatch());
        }
        if height > MAX_RANGE_INSPECT_CELLS as i64 / width {
            return Err(HostError::new(1004, "Worksheet array exceeds the cell limit"));
        }
        for column in low..=high {
            values.push(row.value_at(&[column]).ok_or_else(mismatch)?);
        }
    }
    let matrix = VbaArray::matrix(height as i32, columns.ok_or_else(mismatch)? as i32, values)
        .ok_or_else(mismatch)?;
    Ok(Some(Value::Array(Box::new(matrix))))
}

pub(super) fn array_result(
    array: &ibis_calc::eval::Array,
    function: &str,
) -> Result<Value, HostError> {
    let bounds = if matches!(function, "TRANSPOSE" | "XMATCH") && array.rows == 1 {
        vec![(1, array.columns as i32)]
    } else {
        vec![(1, array.rows as i32), (1, array.columns as i32)]
    };
    let values = (0..array.columns)
        .flat_map(|column| {
            (0..array.rows)
                .map(move |row| cell_result(array.get(row, column).to_cell(), function, false))
        })
        .collect::<Result<Vec<_>, _>>()?;
    VbaArray::from_automation_values(bounds, values)
        .map(|array| Value::Array(Box::new(array)))
        .ok_or_else(|| HostError::new(13, format!("Invalid {function} result dimensions")))
}

pub(super) fn cell_result(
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

fn transpose_scalar_argument(value: &Value) -> Expr {
    if matches!(value, Value::Date(_)) {
        value
            .date_as_system_text()
            .map_or(Expr::Error(CellError::Value), Expr::Text)
    } else {
        scalar_argument(value)
    }
}

pub(super) fn scalar_argument(value: &Value) -> Expr {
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
    fn vba_worksheet_function_currency_and_identity_use_the_application_host() {
        use super::super::{WorkbookEventRuntime, WorkbookExecution, WorkbookMacro};
        let code = r#"
Sub Check()
    Dim wf As WorksheetFunction
    Set wf = Application.WorksheetFunction
    Debug.Print wf.Parent Is Application, wf.Application Is Application, Hex(wf.Creator)
    Range("A1").Value2 = 1234.5
    Debug.Print wf.Dollar(Arg1:=Range("A1")), wf.USDollar(Range("A1"))
    Debug.Print wf.Dollar(-125, -1), wf.USDollar(-125, -1)
    On Error Resume Next
    Debug.Print wf.Dollar("oops")
    Debug.Print Err.Number, IsError(Application.USDollar(1, 256))
End Sub
"#;
        for (locale, positive, negative) in [
            ("en-US", "$1,234.50\t$1,234.50", "($130)\t($130)"),
            ("ja-JP", "¥1,234.50\t$1,234.50", "-¥130\t($130)"),
        ] {
            let mut document = Document::new(blank(Kind::Workbook));
            let sheet = document.presentation().slides[0].id;
            let mut runner = WorkbookMacro::load(code).unwrap();
            let mut runtime = WorkbookEventRuntime::default();
            runtime.set_regional_test_profile(locale, true);
            let result = runtime.dispatch(
                &mut document, sheet,
                WorkbookExecution::Procedure { runner: &mut runner, procedure: "Check", form: None, arguments: &mut [] },
                &mut Default::default(), None, &mut false,
            ).unwrap();
            assert_eq!(result.immediate_output, ["True\tTrue\t5843454C", positive, negative, "1004\tTrue"]);
        }
    }

    #[test]
    fn vba_worksheet_byte_text_and_random_integer_methods() {
        use std::collections::BTreeMap;
        use super::super::{WorkbookEventRuntime, WorkbookExecution, WorkbookMacro};

        let source = r#"
Sub Probe()
    Dim wf As WorksheetFunction, sample As Double, i As Long
    Set wf = WorksheetFunction
    Range("A1").Value2 = "字B"
    Debug.Print wf.FindB(Arg2:=Range("A1"), Arg1:="B"), wf.SearchB("~?", "字?")
    Debug.Print wf.ReplaceB("字B", 2, 1, "X"), VarType(wf.FindB("B", "B"))
    On Error Resume Next
    Debug.Print wf.FindB("b", "字B")
    Debug.Print Err.Number, IsError(Application.SearchB("?", "字", 9))
    Err.Clear
    Debug.Print wf.RandBetween(Arg2:=-4, Arg1:=-4), VarType(wf.RandBetween(0, 0))
    For i = 1 To 50
        sample = wf.RandBetween(-2, 5)
        If sample < -2 Or sample > 5 Or Int(sample) <> sample Then Debug.Print "out of bounds"
    Next
    Debug.Print wf.RandBetween(3, 2)
    Debug.Print Err.Number, IsError(Application.RandBetween(3, 2))
End Sub
"#;
        for (locale, positions, replacement) in [("ja-JP", "3\t3", " XB\t5"), ("en-US", "2\t2", "字X\t5")] {
            let mut document = Document::new(blank(Kind::Workbook));
            let sheet = document.presentation().slides[0].id;
            let mut runner = WorkbookMacro::load(source).unwrap();
            let mut runtime = WorkbookEventRuntime::default();
            runtime.set_regional_test_profile(locale, true);
            let output = runtime.dispatch(
                &mut document,
                sheet,
                WorkbookExecution::Procedure {
                    runner: &mut runner, procedure: "Probe", form: None, arguments: &mut [],
                },
                &mut BTreeMap::new(),
                None,
                &mut false,
            ).unwrap();
            assert_eq!(output.immediate_output, [positions, replacement, "1004\tTrue", "-4\t5", "1004\tTrue"]);
        }
    }

    #[test]
    fn vba_worksheet_choose_filterxml_and_phonetic_return_typed_results() {
        use ibis_doc_model::{CellEdit, CellInput, CellValue, Command, SheetCommand};
        let mut document = Document::new(blank(Kind::Workbook));
        let sheet = document.presentation().slides[0].id;
        document.execute(vec![
            Command::Sheet(SheetCommand::SetCells {
                sheet,
                edits: vec![CellEdit {
                    row: 0, column: 0, input: CellInput::Value(CellValue::Text("東京".into())),
                }],
            }),
            Command::Sheet(SheetCommand::SetCellPhonetic {
                sheet, row: 0, column: 0, phonetic: Some("とうきょう".into()),
            }),
        ]).unwrap();
        let source = r#"
Sub Check()
    Dim wf As WorksheetFunction, a As Variant, xml As String
    Set wf = WorksheetFunction
    xml = "<book><name>A</name><name>B</name></book>"
    Debug.Print wf.Choose(3, "A", , "C"), Application.Choose(2, "A", False)
    a = wf.Choose(Array(2, 1), "A", "B")
    Debug.Print a(1, 1), a(1, 2)
    Debug.Print wf.FilterXML(xml, "count(//name)"), wf.FilterXML(xml, "//name[2]")
    a = Application.FilterXML(xml, "//name")
    Debug.Print LBound(a, 1), UBound(a, 1), a(1, 1), a(2, 1)
    Debug.Print wf.Phonetic(Range("A1:A2")), VarType(wf.Phonetic(Range("A1")))
    On Error Resume Next
    Debug.Print wf.FilterXML(xml, String(1025, "/"))
    Debug.Print Err.Number, IsError(Application.FilterXML("<unclosed>", "/"))
    Err.Clear
    Debug.Print wf.Phonetic(Range("A1,A3"))
    Debug.Print Err.Number, IsError(Application.Phonetic(Range("A1,A3")))
End Sub
"#;
        let output = run_workbook_macro(&mut document, sheet, source, "Check", &[]).unwrap();
        assert_eq!(output.immediate_output, [
            "C\tFalse", "B\tA", "2\tB", "1\t2\tA\tB", "とうきょう\t8", "1004\tTrue", "1004\tTrue",
        ]);
    }

    #[test]
    fn vba_calls_forecasting_depreciation_and_text_worksheet_functions() {
        let mut document = Document::new(blank(Kind::Workbook));
        let sheet = document.presentation().slides[0].id;
        let source = r#"
Sub Check()
    Dim wf As WorksheetFunction, historical As Variant, timeline As Variant
    Set wf = WorksheetFunction
    historical = Array(2, 4, 6, 8, 10, 12, 14, 16, 18, 20)
    timeline = Array(1, 2, 3, 4, 5, 6, 7, 8, 9, 10)
    Debug.Print Round(wf.Forecast_ETS(Arg2:=historical, Arg3:=timeline, Arg1:=11, Arg4:=0), 4)
    Debug.Print wf.Forecast_ETS_Seasonality(historical, timeline)
    Debug.Print wf.Forecast_ETS_ConfInt(11, historical, timeline, 0.95, 0) >= 0
    Debug.Print wf.Forecast_ETS_STAT(historical, timeline, 8, 0)
    Debug.Print wf.Vdb(1000, 100, 5, 0, 1), wf.ISO_Ceiling(-4.1, 2)
    Debug.Print wf.SeriesSum(2, 0, 1, Array(1, 2, 3))
    Debug.Print wf.Fixed(1234.568, Arg3:=True), wf.Fixed(1.575, Empty)
    Debug.Print wf.BahtText(21)
    Debug.Print Round(wf.YearFrac(#1/1/2024#, #1/1/2025#, 3), 10)
    Debug.Print wf.AmorLinc(1000, #1/1/2024#, #12/31/2024#, 100, 1, 0.2), wf.AmorDegrc(1000, #1/1/2024#, #12/31/2024#, 100, 0, 0.2)
    ThisWorkbook.Date1904 = True
    Debug.Print Round(wf.YearFrac(#1/1/2024#, #1/1/2025#, 3), 10), Round(wf.YearFrac(0, 366, 3), 10)
    On Error Resume Next
    Debug.Print wf.Forecast_ETS(11, historical, Array(1, 2))
    Debug.Print Err.Number, IsError(Application.Forecast_ETS(11, historical, Array(1, 2)))
    Err.Clear
    Debug.Print wf.YearFrac(#1/1/2024#, #1/1/2025#, 5)
    Debug.Print Err.Number
End Sub
"#;
        let output = run_workbook_macro(&mut document, sheet, source, "Check", &[]).unwrap();
        assert_eq!(output.immediate_output, [
            "22", "0", "True", "1", "400\t-4", "17", "1234.57\t2", "ยี่สิบเอ็ดบาทถ้วน",
            "1.002739726", "200\t400", "1.002739726\t1.002739726", "1004\tTrue", "1004",
        ]);
    }

    #[test]
    fn vba_bond_and_treasury_functions_share_date_system_and_error_handling() {
        let mut document = Document::new(blank(Kind::Workbook));
        let sheet = document.presentation().slides[0].id;
        let source = r#"
Sub ProbeBonds()
    Dim wf As WorksheetFunction, settlement As Date, maturity As Date
    Set wf = Application.WorksheetFunction
    settlement = DateSerial(2024, 7, 1)
    maturity = DateSerial(2025, 7, 1)
    Debug.Print wf.CoupDays(settlement, maturity, 2), wf.CoupNum(Arg3:=2, Arg1:=settlement, Arg2:=maturity)
    Debug.Print Round(wf.Price(settlement, maturity, 0.05, 0.05, 100, 2), 6)
    Debug.Print Round(wf.AccrInt(DateSerial(2024, 1, 1), settlement, DateSerial(2024, 4, 1), 0.06, 1000, 2), 6)
    Debug.Print Round(wf.Yield(settlement, maturity, 0.05, 100, 100, 2), 6)
    Debug.Print wf.CoupNcd(settlement, maturity, 2) = CDbl(DateSerial(2025, 1, 1))
    ThisWorkbook.Date1904 = True
    Debug.Print wf.CoupNcd(settlement, maturity, 2) = DateDiff("d", DateSerial(1904, 1, 1), DateSerial(2025, 1, 1))
    Debug.Print Round(wf.TBillPrice(settlement, settlement + 180, 0.03), 6)
    Debug.Print Round(wf.Price(settlement, maturity, 0.05, 0.05, 100, 2), 6)
    On Error Resume Next
    Debug.Print wf.CoupNum(settlement, maturity, 3)
    Debug.Print Err.Number, IsError(Application.CoupNum(settlement, maturity, 3))
    Err.Clear
    Debug.Print wf.Price(settlement, maturity, 0.05, 0.05, 100)
    Debug.Print Err.Number
End Sub
"#;
        let result = run_workbook_macro(&mut document, sheet, source, "ProbeBonds", &[]).unwrap();
        assert_eq!(result.immediate_output, [
            "180\t2", "100", "15", "0.05", "True", "True", "98.5", "100", "1004\tTrue", "449",
        ]);
    }

    #[test]
    fn vba_worksheet_functions_convert_text_and_compute_calendar_periods() {
        let mut document = Document::new(blank(Kind::Workbook));
        let sheet = document.presentation().slides[0].id;
        let source = r#"
Sub Probe()
    Dim wf As WorksheetFunction
    Dim monday As Date
    Set wf = Application.WorksheetFunction
    Range("A1").Value2 = "ＡＢＣ　ガ"
    Debug.Print wf.Asc(Arg1:=Range("A1")), wf.Dbcs("A ｶﾞ")
    Debug.Print wf.EncodeUrl(Arg1:="日本 & VBA")
    monday = DateSerial(2021, 1, 4)
    Debug.Print wf.Weekday(monday), wf.WeekNum(Arg2:=21, Arg1:=monday)
    Debug.Print wf.Days360(DateSerial(2021, 1, 15), DateSerial(2021, 2, 15), True)
    ThisWorkbook.Date1904 = True
    Debug.Print wf.Weekday(monday), wf.WeekNum(monday, 21)
    Debug.Print wf.Days360(DateSerial(2021, 1, 15), DateSerial(2021, 2, 15))
    On Error Resume Next
    Debug.Print wf.Weekday(monday, 99)
    Debug.Print Err.Number, IsError(Application.Weekday(monday, 99))
End Sub
"#;
        let result = run_workbook_macro(&mut document, sheet, source, "Probe", &[]).unwrap();
        assert_eq!(result.immediate_output, [
            "ABC ｶﾞ\tＡ　ガ", "%E6%97%A5%E6%9C%AC%20%26%20VBA", "2\t1", "30", "2\t1", "30", "1004\tTrue",
        ]);
    }

    #[test]
    fn vba_worksheet_function_catalog_contains_only_calculator_methods() {
        let mut names = std::collections::BTreeSet::new();
        for &(member, formula, returns) in super::catalog::METHODS {
            let member = member.to_ascii_lowercase();
            assert!(names.insert(member.clone()), "duplicate {member}");
            assert_eq!(super::signature(&member), Some((formula, Some(returns.value_type()))));
            assert!(ibis_calc::functions::lookup(formula).is_some(), "{formula}");
            let (info, _) = super::catalog::function(formula).unwrap();
            let automation_max = if formula == "ACCRINT" { 7 } else { usize::from(info.max_args) };
            assert_eq!(
                super::function_parameters(formula).len(),
                automation_max.min(super::RANGE_COMBINATION_PARAMETERS.len()),
                "{formula}",
            );
        }
    }

    #[test]
    fn vba_worksheet_function_declared_types_and_dispatch_values_are_distinct() {
        for method in ["hex2dec", "oct2dec", "bin2dec", "imabs", "imargument"] {
            assert_eq!(super::signature(method).unwrap().1, Some(8), "{method}");
        }
        assert_eq!(super::signature("encodeurl").unwrap().1, Some(12));
        let mut document = Document::new(blank(Kind::Workbook));
        let sheet = document.presentation().slides[0].id;
        let source = r#"
Sub Probe()
    Dim f As Object
    Set f = Application.WorksheetFunction
    Debug.Print f.Hex2Dec("10"), f.Oct2Dec("10"), f.Bin2Dec("10")
    Debug.Print VarType(f.Hex2Dec("10")), VarType(f.Oct2Dec("10")), VarType(f.Bin2Dec("10"))
    Debug.Print VarType(f.ImAbs("3+4i")), VarType(f.ImArgument("3+4i")), VarType(f.EncodeUrl("3+4i"))
    Debug.Print f.ImAbs("3+4i"), f.EncodeUrl("3+4i")
End Sub
"#;
        let report = run_workbook_macro(&mut document, sheet, source, "Probe", &[]).unwrap();
        assert_eq!(report.immediate_output, ["16\t8\t2", "5\t5\t5", "5\t5\t8", "5\t3%2B4i"]);
    }

    #[test]
    fn vba_worksheet_probability_engineering_and_array_methods_share_the_calculator() {
        let mut document = Document::new(blank(Kind::Workbook));
        let sheet = document.presentation().slides[0].id;
        let source = r#"
Sub CheckMethods()
    Dim f As WorksheetFunction, bins As Variant
    Set f = Application.WorksheetFunction
    Debug.Print f.Fact(5), f.BitLShift(Arg2:=3, Arg1:=5)
    Debug.Print f.Norm_S_Dist(Arg2:=True, Arg1:=0) = 0.5
    Debug.Print f.Binom_Dist(Arg1:=0, Arg2:=10, Arg3:=0.5, Arg4:=True) = 0.5 ^ 10
    Debug.Print f.Dec2Hex(31, 4), f.ImReal(f.Complex(3, 4)), f.ImAbs("3+4i")
    Debug.Print f.And(True, 1), VarType(f.And(True))
    bins = f.Frequency(Array(1, 2, 3, 4), Array(2, 3))
    Debug.Print LBound(bins, 1), UBound(bins, 1), LBound(bins, 2), UBound(bins, 2)
    Debug.Print bins(1, 1), bins(2, 1), bins(3, 1)
    Debug.Print IsError(Application.Fact(-1))
    On Error Resume Next
    Debug.Print f.Fact(-1)
    Debug.Print Err.Number
    Err.Clear
    Debug.Print f.Norm_S_Dist(Arg2:=True)
    Debug.Print Err.Number
End Sub
"#;
        let report = run_workbook_macro(&mut document, sheet, source, "CheckMethods", &[]).unwrap();
        assert_eq!(
            report.immediate_output,
            ["120\t40", "True", "True", "001F\t3\t5", "True\t11", "1\t3\t1\t1",
                "2\t1\t1", "True", "1004", "449"],
        );
    }

    #[test]
    fn vba_worksheet_calendar_functions_honor_named_arguments_and_date_systems() {
        let mut document = Document::new(blank(Kind::Workbook));
        let sheet = document.presentation().slides[0].id;
        let source = r#"
Sub CalendarFunctions()
    Range("A1").Value2 = CDbl(DateSerial(2024, 1, 31))
    Debug.Print WorksheetFunction.EDate(Arg2:=1.8, Arg1:=Range("A1")) = CDbl(DateSerial(2024, 2, 29))
    Debug.Print WorksheetFunction.EoMonth(DateSerial(2024, 3, 10), -1) = CDbl(DateSerial(2024, 2, 29))
    Debug.Print WorksheetFunction.Days(Arg2:=DateSerial(2024, 2, 29), Arg1:=DateSerial(2024, 3, 1))
    Debug.Print VarType(WorksheetFunction.Days(2, 1))
    ThisWorkbook.Date1904 = True
    Range("A1").Value = DateSerial(2024, 1, 31)
    Debug.Print WorksheetFunction.EDate(Range("A1"), 1) = WorksheetFunction.EDate(DateSerial(2024, 1, 31), 1)
    Debug.Print WorksheetFunction.EDate(DateSerial(2024, 1, 31), 1) = CDbl(DateSerial(2024, 2, 29)) - 1462
    Debug.Print WorksheetFunction.Days(DateSerial(2024, 3, 1), Range("A1"))
    Debug.Print IsError(Application.EDate(40000, 1E100)), IsError(Application.EoMonth(40000, -1E100))
    On Error Resume Next
    Debug.Print WorksheetFunction.EoMonth(40000, 1E100)
    Debug.Print Err.Number
    Debug.Print WorksheetFunction.Days(Arg1:=40000)
    Debug.Print Err.Number
End Sub
"#;
        let result =
            run_workbook_macro(&mut document, sheet, source, "CalendarFunctions", &[]).unwrap();
        assert_eq!(
            result.immediate_output,
            [
                "True",
                "True",
                "1",
                "5",
                "True",
                "True",
                "30",
                "True\tTrue",
                "1004",
                "449",
            ]
        );
    }

    #[test]
    fn vba_worksheet_workday_functions_apply_named_weekends_and_holidays() {
        let mut document = Document::new(blank(Kind::Workbook));
        let sheet = document.presentation().slides[0].id;
        let source = r#"
Sub Workdays()
    Dim friday As Date, monday As Date, tuesday As Date
    friday = DateSerial(2024, 1, 5)
    monday = DateSerial(2024, 1, 8)
    tuesday = DateSerial(2024, 1, 9)
    Range("A1").Value = monday
    Debug.Print WorksheetFunction.WorkDay(Arg3:=Range("A1"), Arg2:=1.8, Arg1:=friday) = CDbl(tuesday)
    Debug.Print WorksheetFunction.WorkDay_Intl(Arg4:=Range("A1"), Arg1:=friday, Arg2:=1) = CDbl(tuesday)
    Debug.Print WorksheetFunction.NetworkDays(friday, tuesday, Range("A1"))
    Debug.Print WorksheetFunction.WorkDay(friday, 1, Columns("A")) = CDbl(tuesday)
    Debug.Print WorksheetFunction.NetworkDays_Intl(friday, tuesday, "1000000")
    Debug.Print WorksheetFunction.NetworkDays(tuesday, friday, Range("A1"))
    Debug.Print WorksheetFunction.NetworkDays_Intl(friday, tuesday, "1111111")
    Debug.Print IsError(Application.WorkDay(friday, -1E100)), IsError(Application.WorkDay_Intl(friday, 1, "1111111"))
    ThisWorkbook.Date1904 = True
    Debug.Print WorksheetFunction.WorkDay(friday, 1, Array(monday)) = CDbl(tuesday) - 1462
    On Error Resume Next
    Debug.Print WorksheetFunction.NetworkDays(Arg1:=friday)
    Debug.Print Err.Number
End Sub

Sub OversizedHolidayRange()
    Debug.Print WorksheetFunction.WorkDay(DateSerial(2024, 1, 5), 1, Range("A1:A65537"))
End Sub
"#;
        let result = run_workbook_macro(&mut document, sheet, source, "Workdays", &[]).unwrap();
        assert_eq!(
            result.immediate_output,
            [
                "True",
                "True",
                "2",
                "True",
                "4",
                "-2",
                "0",
                "True\tTrue",
                "True",
                "449",
            ]
        );
        let undo = document.undo_len();
        let failure =
            run_workbook_macro(&mut document, sheet, source, "OversizedHolidayRange", &[])
                .unwrap_err();
        assert!(matches!(failure, WorkbookMacroError::Runtime(error) if error.number == 28));
        assert_eq!(document.undo_len(), undo);
    }

    #[test]
    fn vba_worksheet_information_functions_distinguish_values_and_formulas() {
        let mut document = Document::new(blank(Kind::Workbook));
        let sheet = document.presentation().slides[0].id;
        let source = r#"
Sub Information()
    Dim wf As Excel.WorksheetFunction
    Set wf = WorksheetFunction
    Range("A1").Formula = "=1/0"
    Range("B1").Value2 = CVErr(2042)
    Range("C1").Value2 = True
    Range("D1").Value2 = 19
    Range("E1").NumberFormat = "@"
    Range("E1").Value2 = "19"
    Debug.Print wf.IsNumber(Arg1:="19"), wf.IsText("19"), wf.IsNonText(19)
    Debug.Print wf.IsNumber(Range("D1")), wf.IsText(Range("E1")), wf.IsLogical(Range("C1")), wf.IsNumber(Range("C1"))
    Debug.Print wf.IsNA(Range("B1")), wf.IsErr(Range("B1")), wf.IsErr(Range("A1")), wf.IsError(Range("A1"))
    Debug.Print wf.IsFormula(Arg1:=Range("A1")), wf.IsFormula(Range("B1")), wf.IsError(Range("F1"))
    Debug.Print VarType(wf.IsNumber(Range("D1"))), IsError(Application.IsFormula(19))
    On Error Resume Next
    Debug.Print wf.IsFormula(19)
    Debug.Print Err.Number
    Debug.Print wf.IsLogical()
    Debug.Print Err.Number
End Sub
"#;
        let output = run_workbook_macro(&mut document, sheet, source, "Information", &[]).unwrap();
        assert_eq!(
            output.immediate_output,
            [
                "False\tTrue\tTrue",
                "True\tTrue\tTrue\tFalse",
                "True\tFalse\tTrue\tTrue",
                "True\tFalse\tFalse",
                "11\tTrue",
                "13",
                "449",
            ]
        );
    }

    #[test]
    fn vba_worksheet_error_fallbacks_keep_types_and_array_positions() {
        let mut document = Document::new(blank(Kind::Workbook));
        let sheet = document.presentation().slides[0].id;
        let source = r#"
Sub ErrorFallbacks()
    Dim wf As WorksheetFunction, result As Variant
    Set wf = Application.WorksheetFunction
    Debug.Print wf.Log(100), wf.Log(Arg2:=2, Arg1:=16), Log(1)
    Debug.Print wf.IfError(Arg2:="missing", Arg1:=CVErr(2007))
    Debug.Print VarType(wf.IfError(True, "missing")), IsError(Application.IfNa(CVErr(2007), 0))
    Debug.Print wf.IfNa(CVErr(2042), 9), wf.IfNa("exists", 0)
    Range("A1").Value2 = 11
    Range("A2").Formula = "=NA()"
    Range("A3").Formula = "=1/0"
    result = wf.IfNa(Range("A1:A3"), "replaced")
    Debug.Print LBound(result, 1), UBound(result, 1), LBound(result, 2), UBound(result, 2)
    Debug.Print result(1, 1), result(2, 1), CStr(result(3, 1))
    result = wf.IfError(Range("A1:A3"), 7)
    Debug.Print result(1, 1), result(2, 1), result(3, 1)
    On Error Resume Next
    Debug.Print wf.IfError(0)
    Debug.Print Err.Number
End Sub
"#;
        let output =
            run_workbook_macro(&mut document, sheet, source, "ErrorFallbacks", &[]).unwrap();
        assert_eq!(
            output.immediate_output,
            ["2\t4\t0", "missing", "11\tTrue", "9\texists", "1\t3\t1\t1",
             "11\treplaced\tError 2007", "11\t7\t7", "449"],
        );
    }

    #[test]
    fn vba_worksheet_numeric_functions_support_zero_arguments_and_iso_year_boundaries() {
        let mut document = Document::new(blank(Kind::Workbook));
        let sheet = document.presentation().slides[0].id;
        let source = r#"
Sub NumericFunctions()
    Dim wf As WorksheetFunction, monday As Date
    Set wf = Application.WorksheetFunction
    monday = DateSerial(2021, 1, 4)
    Debug.Print Round(wf.Pi(), 8), VarType(wf.Pi())
    Debug.Print Round(wf.Ln(2), 8), wf.Log10(Arg1:=1000), wf.Arabic("MMXXVI")
    Debug.Print wf.IsEven(-2.9), wf.IsOdd(-3.9), VarType(wf.IsOdd(2))
    Debug.Print wf.Permut(5, 3), wf.Permutationa(5, 3), wf.MultiNomial(2, 3)
    Debug.Print wf.Standardize(Arg3:=5, Arg1:=20, Arg2:=10)
    Debug.Print Round(wf.PDuration(0.1, 100, 110), 8), Round(wf.Rri(1, 100, 110), 8)
    Debug.Print wf.IsoWeekNum(monday - 1), wf.IsoWeekNum(monday)
    ThisWorkbook.Date1904 = True
    Debug.Print wf.IsoWeekNum(monday), wf.IsoWeekNum(CDbl(monday) - 1462)
    On Error Resume Next
    Debug.Print wf.Pi(1)
    Debug.Print Err.Number
    Err.Clear
    Debug.Print wf.Ln(0)
    Debug.Print Err.Number, CStr(Application.Ln(0))
    Err.Clear
    Debug.Print wf.Standardize(2, 1, 0)
    Debug.Print Err.Number
End Sub
"#;
        let output =
            run_workbook_macro(&mut document, sheet, source, "NumericFunctions", &[]).unwrap();
        assert_eq!(
            output.immediate_output,
            [
                "3.14159265\t5", "0.69314718\t3\t2026", "True\tTrue\t11", "60\t125\t10",
                "2", "1\t0.1", "53\t1", "1\t1", "450", "1004\tError 2036", "1004",
            ],
        );
    }

    #[test]
    fn vba_worksheet_database_functions_use_criteria_and_return_automation_types() {
        let mut document = Document::new(blank(Kind::Workbook));
        let sheet = document.presentation().slides[0].id;
        let source = r#"
Sub DatabaseFunctions()
    Dim db As Range, criteria As Range, wf As WorksheetFunction
    Set db = Range("A1:C4")
    Set criteria = Range("E1:E2")
    Set wf = Application.WorksheetFunction
    db.Cells(1, 1).Value2 = "Product"
    db.Cells(1, 2).Value2 = "Sales"
    db.Cells(1, 3).Value2 = "Label"
    db.Cells(2, 1).Value2 = "Apple"
    db(2, 2) = 10
    db.Item(RowIndex:=2, ColumnIndex:=3) = "one"
    db.Cells(3, 1).Value2 = "Apple"
    db(8) = 30
    db.Cells(4, 1).Value2 = "Pear"
    db(4, "B") = 90
    db.Cells(4, 3).Value2 = "three"
    criteria.Cells(1, 1) = "Product"
    criteria.Cells(2, 1).Value2 = "app"
    Debug.Print wf.DSum(Arg3:=criteria, Arg1:=db, Arg2:="Sales"), wf.DAverage(db, 2, criteria)
    Debug.Print wf.DCount(db, 2, criteria), wf.DCountA(db, 3, criteria)
    Debug.Print wf.DMax(db, 2, criteria), wf.DMin(db, 2, criteria), wf.DProduct(db, 2, criteria)
    Debug.Print wf.DStDev(db, 2, criteria) = Sqr(200), wf.DStDevP(db, 2, criteria)
    Debug.Print wf.DVar(db, 2, criteria), wf.DVarP(db, 2, criteria), VarType(wf.DSum(db, 2, criteria))
    On Error Resume Next
    Debug.Print wf.DGet(db, "Label", criteria)
    Debug.Print Err.Number, CStr(Application.DGet(db, "Label", criteria))
    Err.Clear
    criteria.Cells(2, 1).Value2 = "Missing"
    Debug.Print wf.DGet(db, "Label", criteria)
    Debug.Print Err.Number, CStr(Application.DGet(db, "Label", criteria))
    Err.Clear
    criteria(2) = "Pear"
    Debug.Print wf.DGet(db, "Label", criteria), VarType(wf.DGet(db, "Label", criteria))
    Debug.Print wf.DGet(db, "Sales", criteria), VarType(wf.DGet(db, "Sales", criteria))
    Debug.Print db(4, 2).Address, db(4, 2).Value2
    Dim firstColumns As Range
    Set firstColumns = db.Columns
    firstColumns(1, 1) = 999
    Debug.Print Err.Number, db(1, 1).Value2
    Err.Clear
    Debug.Print wf.DSum(0, "Sales", criteria)
    Debug.Print Err.Number
    Err.Clear
    Debug.Print wf.DSum(Arg1:=db, Arg3:=criteria)
    Debug.Print Err.Number
End Sub
"#;
        let output =
            run_workbook_macro(&mut document, sheet, source, "DatabaseFunctions", &[]).unwrap();
        assert_eq!(
            output.immediate_output,
            [
                "40\t20",
                "2\t1",
                "30\t10\t300",
                "True\t10",
                "200\t100\t5",
                "1004\tError 2036",
                "1004\tError 2015",
                "three\t8",
                "90\t5",
                "$B$4\t90",
                "1004\tProduct",
                "13",
                "449",
            ],
        );
    }

    #[test]
    fn vba_worksheet_textjoin_and_concat_preserve_range_order_and_error_modes() {
        let mut document = Document::new(ibis_formats::blank(ibis_formats::Kind::Workbook));
        let sheet = document.presentation().slides[0].id;
        let source = r#"
Option Explicit
Sub ProbeTextJoin()
    Dim wf As WorksheetFunction
    Set wf = Application.WorksheetFunction
    Range("A1").Value2 = "甲"
    Range("A3").Value2 = "乙"
    Dim data As Variant
    data = Array("丙", 40)
    Debug.Print wf.TextJoin(Arg3:=Range("A1:A3"), Arg1:="|", Arg2:=True, Arg4:=data)
    Debug.Print Application.TextJoin(":", False, Range("A1:A3"))
    Debug.Print wf.Concat(Arg1:=Range("A1:A3"), Arg2:=data), VarType(wf.Concat("plain"))
    Debug.Print wf.TextJoin(Array("+", "-"), True, Array("one", "two", "three", "four"))
    Debug.Print IsError(Application.Concat(String$(20000, "a"), String$(20000, "b")))
    On Error Resume Next
    Debug.Print wf.TextJoin("|", True, CVErr(2042))
    Debug.Print Err.Number
    Err.Clear
    Debug.Print wf.TextJoin("|", False)
    Debug.Print Err.Number
End Sub
"#;
        let result = run_workbook_macro(&mut document, sheet, source, "ProbeTextJoin", &[]).unwrap();
        assert_eq!(
            result.immediate_output,
            ["甲|乙|丙|40", "甲::乙", "甲乙丙40\t8", "one+two-three+four", "True", "1004", "449"],
        );
    }

    #[test]
    fn vba_worksheet_text_functions_bind_arguments_and_report_calculation_errors() {
        let mut document = Document::new(blank(Kind::Workbook));
        let sheet = document.presentation().slides[0].id;
        let source = r#"
Sub TextFunctions()
    Dim input As String, failed As Variant
    input = "  alpha  " & ChrW(160) & "   beta "
    Range("A1").Value2 = "log" & ChrW(9) & "line" & ChrW(10) & ChrW(127)
    Range("A2").Value2 = 12.5
    Debug.Print "[" & WorksheetFunction.Trim(Arg1:=input) & "]"
    Debug.Print "[" & Trim$(input) & "]"
    Debug.Print WorksheetFunction.Clean(Range("A1")), AscW(Right$(WorksheetFunction.Clean(Range("A1")), 1))
    Debug.Print WorksheetFunction.Substitute(Arg4:=2, Arg3:="-", Arg1:="abaaba", Arg2:="a")
    Debug.Print WorksheetFunction.Substitute("abaaba", "a", "-")
    Debug.Print WorksheetFunction.Replace(Arg4:="-", Arg2:=3, Arg1:="abcdef", Arg3:=2)
    Debug.Print WorksheetFunction.Text(Arg2:="0.00", Arg1:=Range("A2"))
    Debug.Print WorksheetFunction.Proper("jANE 2dOE"), WorksheetFunction.Rept(Arg2:=2.9, Arg1:="AB")
    Debug.Print WorksheetFunction.Unicode(WorksheetFunction.Unichar(128512) & "tail")
    failed = Application.Substitute("abc", "a", "-", 0)
    Debug.Print VarType(failed), CStr(failed)
    Debug.Print Len(WorksheetFunction.Rept("a", 32767)), CStr(Application.Rept("a", 32768))
    Debug.Print CStr(Application.Unichar(55296)), CStr(Application.Unicode(""))
    On Error Resume Next
    Debug.Print WorksheetFunction.Substitute("abc", "a", "-", 0)
    Debug.Print Err.Number
    Err.Clear
    Debug.Print WorksheetFunction.Replace("abc", 1, 1)
    Debug.Print Err.Number
End Sub
"#;
        let result =
            run_workbook_macro(&mut document, sheet, source, "TextFunctions", &[]).unwrap();
        assert_eq!(
            result.immediate_output,
            [
                "[alpha \u{a0} beta]",
                "[alpha  \u{a0}   beta]",
                "logline\u{7f}\t127",
                "ab-aba",
                "-b--b-",
                "ab-ef",
                "12.50",
                "Jane 2Doe\tABAB",
                "128512",
                "10\tError 2015",
                "32767\tError 2015",
                "Error 2042\tError 2015",
                "1004",
                "449",
            ]
        );
    }

    #[test]
    fn vba_worksheet_mround_binds_two_arguments_and_reports_calculation_errors() {
        let mut document = Document::new(blank(Kind::Workbook));
        let sheet = document.presentation().slides[0].id;
        let source = r#"
Sub RoundToMultiple()
    Dim result As Variant
    result = Application.WorksheetFunction.MRound(Arg2:=4, Arg1:=10)
    Debug.Print result, VarType(result)
    Debug.Print Application.WorksheetFunction.MRound(-10, -4)
    Debug.Print Application.MRound(10, 0)
    On Error Resume Next
    result = Application.WorksheetFunction.MRound(10, -4)
    Debug.Print Err.Number
    Err.Clear
    result = Application.WorksheetFunction.MRound(Arg2:=4)
    Debug.Print Err.Number
End Sub
"#;
        let result =
            run_workbook_macro(&mut document, sheet, source, "RoundToMultiple", &[]).unwrap();
        assert_eq!(
            result.immediate_output,
            ["12\t5", "-12", "0", "1004", "449"]
        );
    }

    #[test]
    fn vba_worksheet_quotient_truncates_toward_zero_and_distinguishes_error_paths() {
        let mut document = Document::new(blank(Kind::Workbook));
        let sheet = document.presentation().slides[0].id;
        let source = r#"
Sub DivideToInteger()
    Range("A1").Value2 = -11
    Dim result As Variant
    result = Application.WorksheetFunction.Quotient(Arg2:=4, Arg1:=Range("A1"))
    Debug.Print result, VarType(result)
    Debug.Print Application.Quotient(11, 0)
    On Error Resume Next
    result = Application.WorksheetFunction.Quotient(11, 0)
    Debug.Print Err.Number
    Err.Clear
    result = Application.WorksheetFunction.Quotient(11)
    Debug.Print Err.Number
End Sub
"#;
        let result =
            run_workbook_macro(&mut document, sheet, source, "DivideToInteger", &[]).unwrap();
        assert_eq!(
            result.immediate_output,
            ["-2\t5", "Error 2007", "1004", "449"]
        );
    }

    #[test]
    fn vba_worksheet_ranks_probabilities_trimmed_means_and_depreciation() {
        let mut document = Document::new(blank(Kind::Workbook));
        let sheet = document.presentation().slides[0].id;
        let source = r#"
Sub CalculateStatistics()
    Dim wf As WorksheetFunction, sample As Variant
    Set wf = Application.WorksheetFunction
    sample = Array(1, 3, 5, 7)
    Debug.Print wf.PercentRank(Arg2:=3, Arg1:=sample)
    Debug.Print wf.PercentRank_Inc(Arg3:=5, Arg1:=sample, Arg2:=3)
    Debug.Print wf.PercentRank_Exc(sample, 3)
    Range("A1") = 1
    Range("A2") = 2
    Range("A3") = 3
    Debug.Print wf.Prob(Arg4:=3, Arg3:=2, Arg2:=Array(0.125, 0.25, 0.625), Arg1:=Range("A1:A3"))
    Debug.Print wf.Prob(Array(1, 2, 3), Array(0.125, 0.25, 0.625), 2)
    Debug.Print wf.TrimMean(Arg2:=0.34, Arg1:=Array(1, 10, 11, 12, 13, 99))
    Debug.Print wf.Syd(Arg4:=1, Arg2:=100, Arg1:=1000, Arg3:=5), VarType(wf.Syd(1000, 100, 5, 1))
    Debug.Print CStr(Application.Prob(Array(1, 2), Array(0.1, 0.1), 1))
    On Error Resume Next
    Debug.Print wf.Syd(1000, 100, 5)
    Debug.Print Err.Number
    Err.Clear
    Debug.Print wf.TrimMean(sample, 1.1)
    Debug.Print Err.Number
End Sub
"#;
        let result = run_workbook_macro(&mut document, sheet, source, "CalculateStatistics", &[]).unwrap();
        assert_eq!(result.immediate_output, [
            "0.333", "0.33333", "0.4", "0.875", "0.25", "11.5", "300\t5", "Error 2036", "449", "1004",
        ]);
    }

    #[test]
    fn vba_worksheet_declining_balance_functions_cover_partial_and_long_lives() {
        let mut document = Document::new(blank(Kind::Workbook));
        let sheet = document.presentation().slides[0].id;
        let source = r#"
Sub AssetSchedule()
    Dim wf As WorksheetFunction, late As Double
    Set wf = Application.WorksheetFunction
    Debug.Print wf.Db(Arg5:=6, Arg4:=1, Arg3:=5, Arg2:=100, Arg1:=1000)
    Debug.Print wf.Ddb(1000, 100, 5, 1), wf.Ddb(Arg5:=1.5, Arg4:=1, Arg1:=1000, Arg2:=100, Arg3:=5)
    Debug.Print wf.Ddb(1000, 900, 5, 1), wf.Ddb(1000, 900, 5, 2)
    Debug.Print wf.Db(1000, 100, 1000000000000#, 1000000000000#)
    late = wf.Ddb(1000, 100, 1000000000000#, 1000000000000#)
    Debug.Print late > 0 And late < 0.00000001
    Debug.Print CStr(Application.Db(1000, 100, 5, 1, 13))
End Sub
"#;
        let result = run_workbook_macro(&mut document, sheet, source, "AssetSchedule", &[]).unwrap();
        assert_eq!(result.immediate_output, ["184.5", "400\t300", "100\t0", "0", "True", "Error 2036"]);
    }

    #[test]
    fn vba_worksheet_conversion_functions_bind_arguments_and_return_typed_values() {
        let mut document = Document::new(blank(Kind::Workbook));
        let sheet = document.presentation().slides[0].id;
        let source = r#"
Sub ConvertValues()
    Dim wf As Excel.WorksheetFunction, result As Variant
    Set wf = Application.WorksheetFunction
    Range("A1").Value2 = "1.234,50"
    result = wf.Base(Arg2:=16, Arg3:=4, Arg1:=255)
    Debug.Print result, VarType(result), wf.Base(5, 2)
    result = wf.Decimal(Arg2:=16, Arg1:="ff")
    Debug.Print result, VarType(result), wf.Decimal("Z", 36)
    result = wf.NumberValue(Arg3:=".", Arg1:=Range("A1"), Arg2:=",")
    Debug.Print result, VarType(result), wf.NumberValue("10%%", ".", ",")
    result = wf.Convert(Arg3:="m", Arg2:="km", Arg1:=2)
    Debug.Print result, VarType(result), wf.Convert(32, "F", "C")
    Debug.Print wf.Roman(499), wf.Roman(Arg2:=False, Arg1:=499), wf.Roman(499, True)
    Debug.Print CStr(Application.Base(1, 1)), CStr(Application.Convert(1, "km", "g"))
    On Error Resume Next
    Debug.Print wf.Roman(4000)
    Debug.Print Err.Number
    Err.Clear
    Debug.Print wf.NumberValue("1,23", ",")
    Debug.Print Err.Number
    Err.Clear
    Debug.Print wf.Base(1, 2, 3, 4)
    Debug.Print Err.Number
End Sub
"#;
        let result =
            run_workbook_macro(&mut document, sheet, source, "ConvertValues", &[]).unwrap();
        assert_eq!(
            result.immediate_output,
            [
                "00FF\t8\t101",
                "255\t5\t35",
                "1234.5\t5\t0.001",
                "2000\t5\t0",
                "CDXCIX\tID\tCDXCIX",
                "Error 2036\tError 2042",
                "1004",
                "449",
                "450",
            ]
        );
    }

    #[test]
    fn vba_worksheet_matrix_functions_return_two_dimensional_arrays() {
        let mut document = Document::new(blank(Kind::Workbook));
        let sheet = document.presentation().slides[0].id;
        let source = r#"
Sub Verify()
    Dim right(-1 To 0, 3 To 4) As Double
    Dim values As Variant
    Range("A1").Value2 = 2
    Range("B1").Value2 = 1
    Range("A2").Value2 = 0
    Range("B2").Value2 = 4
    right(-1, 3) = 1
    right(-1, 4) = 2
    right(0, 3) = 3
    right(0, 4) = 4
    Debug.Print WorksheetFunction.MDeterm(Arg1:=Range("A1:B2"))
    values = Application.MMult(Arg2:=right, Arg1:=Range("A1:B2"))
    Debug.Print LBound(values, 1), UBound(values, 1), LBound(values, 2), UBound(values, 2)
    Debug.Print values(1, 1), values(1, 2), values(2, 1), values(2, 2)
    values = WorksheetFunction.MInverse(Range("A1:B2"))
    Debug.Print values(1, 1), values(1, 2), values(2, 1), values(2, 2)
    values = Application.MUnit(Arg1:=2.9)
    Debug.Print values(1, 1), values(1, 2), values(2, 1), values(2, 2)
    values = WorksheetFunction.MMult(Array(3, 5), Range("A1:B2"))
    Debug.Print UBound(values, 1), UBound(values, 2), values(1, 1), values(1, 2)
End Sub
"#;
        let result = run_workbook_macro(&mut document, sheet, source, "Verify", &[]).unwrap();
        assert_eq!(
            result.immediate_output,
            [
                "8",
                "1\t2\t1\t2",
                "5\t8\t12\t16",
                "0.5\t-0.125\t0\t0.25",
                "1\t0\t0\t1",
                "1\t2\t6\t23"
            ]
        );
    }

    #[test]
    fn vba_worksheet_matrix_functions_check_boundaries_and_error_values() {
        let mut document = Document::new(blank(Kind::Workbook));
        let sheet = document.presentation().slides[0].id;
        let source = r#"
Sub Errors()
    Dim values As Variant
    Range("A1:B2").Value2 = 1
    Debug.Print Application.MDeterm(Range("A1:B2"))
    Debug.Print CStr(Application.MInverse(Range("A1:B2")))
    Debug.Print CStr(Application.MMult(Range("A1:B2"), Range("A1:B1")))
    Range("D1:D43").Value2 = 1
    Range("A1:DW1").Value2 = 1
    values = Application.MMult(Range("D1:D43"), Range("A1:DV1"))
    Debug.Print UBound(values, 1), UBound(values, 2), values(43, 126)
    Debug.Print CStr(Application.MMult(Range("D1:D43"), Range("A1:DW1")))
    Debug.Print CStr(Application.MDeterm(Application.MUnit(74)))
    Debug.Print CStr(Application.MInverse(Application.MUnit(53)))
    Range("A1").Value2 = 1E308
    Range("B1").Value2 = 1E308
    Range("A2").Value2 = -1E308
    Range("B2").Value2 = 1E308
    Debug.Print CStr(Application.MInverse(Range("A1:B2")))
    On Error Resume Next
    values = WorksheetFunction.MUnit(0)
    Debug.Print Err.Number
    Err.Clear
    values = WorksheetFunction.MMult(Arg2:=Range("A1:B2"))
    Debug.Print Err.Number
End Sub
Sub TooLarge()
    Dim values As Variant
    values = Application.MUnit(10000)
End Sub
"#;
        let result = run_workbook_macro(&mut document, sheet, source, "Errors", &[]).unwrap();
        assert_eq!(
            result.immediate_output,
            [
                "0",
                "Error 2036",
                "Error 2015",
                "43\t126\t1",
                "Error 2015",
                "Error 2015",
                "Error 2015",
                "Error 2036",
                "1004",
                "449"
            ]
        );
        let error = run_workbook_macro(&mut document, sheet, source, "TooLarge", &[]).unwrap_err();
        assert!(matches!(error, WorkbookMacroError::Runtime(err) if err.number == 28));
        assert_eq!(document.undo_len(), 1);
    }

    #[test]
    fn vba_worksheet_xlookup_and_xmatch_bind_named_optional_arguments_and_return_arrays() {
        let mut document = Document::new(blank(Kind::Workbook));
        let sheet = document.presentation().slides[0].id;
        let vba = r#"
Sub Verify()
    Dim found As Variant
    Dim matches As Variant
    Range("A1").Value2 = "cat"
    Range("A2").Value2 = "dog"
    Range("A3").Value2 = "cat"
    Range("B1").Value2 = 10
    Range("B2").Value2 = 20
    Range("B3").Value2 = 30
    Range("C1").Value2 = "first"
    Range("C2").Value2 = "middle"
    Range("C3").Value2 = "last"
    Range("B4").Value2 = 40
    Debug.Print WorksheetFunction.XLookup("cat", Range("A1:A3"), Range("B1:B3"))
    found = WorksheetFunction.XLookup(Arg6:=-1, Arg3:=Range("B1:C3"), Arg2:=Range("A1:A3"), Arg1:="cat")
    Debug.Print LBound(found, 1), UBound(found, 1), LBound(found, 2), UBound(found, 2), found(1, 1), found(1, 2)
    Debug.Print WorksheetFunction.XMatch(Arg4:=-1, Arg2:=Range("A1:A3"), Arg1:="cat")
    Debug.Print Application.XMatch("d?g", Range("A1:A3"), 2)
    Debug.Print WorksheetFunction.XMatch(25, Array(10, 20, 30, 40), -1, 2)
    matches = Application.XMatch(Array("dog", "cat", "missing"), Range("A1:A3"))
    Debug.Print LBound(matches), UBound(matches), matches(1), matches(2), IsError(matches(3))
    Debug.Print Application.XLookup("missing", Range("A1:A3"), Range("B1:B3"), "fallback")
    Debug.Print IsEmpty(Application.XLookup("missing", Range("A1:A3"), Range("B1:B3"), Empty))
    Range("C2").ClearContents
    Debug.Print IsEmpty(Application.XLookup("dog", Range("A1:A3"), Range("C1:C3")))
    Debug.Print Application.XLookup(, Range("A1:A4"), Range("B1:B4"))
    Debug.Print IsError(Application.XLookup("missing", Range("A1:A3"), Range("B1:B3")))
    On Error Resume Next
    found = WorksheetFunction.XLookup("missing", Range("A1:A3"), Range("B1:B3"))
    Debug.Print Err.Number
    Err.Clear
    found = WorksheetFunction.XLookup("cat", Range("A1:A3"))
    Debug.Print Err.Number
End Sub
"#;
        let result = run_workbook_macro(&mut document, sheet, vba, "Verify", &[]).unwrap();
        assert_eq!(
            result.immediate_output,
            [
                "10",
                "1\t1\t1\t2\t30\tlast",
                "3",
                "2",
                "2",
                "1\t3\t2\t1\tTrue",
                "fallback",
                "True",
                "True",
                "40",
                "True",
                "1004",
                "449",
            ]
        );
    }

    #[test]
    fn vba_rectangular_nested_arrays_pass_to_worksheet_functions_as_matrices() {
        let mut document = Document::new(blank(Kind::Workbook));
        let sheet = document.presentation().slides[0].id;
        let result = run_workbook_macro(
            &mut document,
            sheet,
            r#"Sub Main()
    Dim j, t, d
    j = Array(Array("b", 2, 5), Array("a", 1, "x"))
    t = Application.Transpose(j)
    Debug.Print UBound(t, 1), UBound(t, 2), t(1, 2), t(3, 1)
    d = Application.Transpose(Application.Transpose(j))
    Debug.Print UBound(d, 1), UBound(d, 2), d(2, 1), d(1, 2)
    Debug.Print Application.Index(j, 2, 2), Application.WorksheetFunction.Sum(Array(Array(1, 2), Array(3, 4)))
End Sub"#,
            "Main",
            &[],
        )
        .unwrap();
        assert_eq!(result.immediate_output, ["3\t2\ta\t5", "2\t3\ta\t2", "1\t10"]);
    }

    #[test]
    fn vba_worksheet_transpose_preserves_array_dimensions_and_cell_errors() {
        let mut document = Document::new(blank(Kind::Workbook));
        let sheet = document.presentation().slides[0].id;
        run_workbook_macro(
            &mut document,
            sheet,
            include_str!("../../../ibis-vba/tests/fixtures/worksheet_transpose_parity.bas"),
            "TransposeNativeProbe",
            &[],
        )
        .unwrap();
        let grid = ibis_doc_model::sheet_calc::sheet_of_slide(
            document.presentation().slide(sheet).unwrap(),
        )
        .unwrap();
        let output: Vec<_> = (0..7)
            .map(|row| grid.cell(row, 12).unwrap().text.as_str())
            .collect();
        assert_eq!(
            output,
            [
                "vec|0|1:3/1:1|:5=1:5=2:5=3",
                "column|0|1:3|:5=7:0=:5=9",
                "row|0|1:2/1:1|:5=7:5=8",
                "scalar|0|Double|5",
                "single|0|Double|5",
                "matrix|0|1:2/1:2|:5=1:8=2024-01-01:10:0=",
                "union|0|Error|10",
            ]
        );
    }

    #[test]
    fn vba_worksheet_transpose_checks_missing_arguments_and_large_ranges() {
        let mut document = Document::new(blank(Kind::Workbook));
        let sheet = document.presentation().slides[0].id;
        let source = r#"
Sub Missing()
    Dim value As Variant
    On Error Resume Next
    value = WorksheetFunction.Transpose
    Debug.Print Err.Number
End Sub
Sub TooLarge()
    Dim value As Variant
    value = WorksheetFunction.Transpose(Arg1:=Range("A1:A70000"))
End Sub
"#;
        let result = run_workbook_macro(&mut document, sheet, source, "Missing", &[]).unwrap();
        assert_eq!(result.immediate_output, ["449"]);
        let error = run_workbook_macro(&mut document, sheet, source, "TooLarge", &[]).unwrap_err();
        assert!(matches!(error, WorkbookMacroError::Runtime(err) if err.number == 28));
        assert_eq!(document.undo_len(), 0);
    }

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

    #[test]
    fn vba_worksheet_functions_calculate_sample_and_population_variance() {
        let mut document = Document::new(blank(Kind::Workbook));
        let sheet = document.presentation().slides[0].id;
        let source = r#"
Sub Run()
    Range("A1").Value2 = 2
    Range("A2").Value2 = 4
    Range("A3").Value2 = 6
    Range("A4").Value2 = "ignore"
    Range("A5").Value2 = False
    With WorksheetFunction
        Debug.Print .Var(Arg1:=Range("A1:A5")), .Var_S(Array(2, 4, 6))
        Debug.Print .VarP(Range("A1:A5")) = .Var_P(2, 4, 6)
        Debug.Print .StDev(Range("A1:A5")), .StDev_S(Array(2, 4, 6))
        Debug.Print .StDevP(Range("A1:A5")) = .StDev_P(2, 4, 6)
        Debug.Print Abs(.StDev_P(Range("A1:A5")) - Sqr(8 / 3)) < 0.00000001
        Debug.Print Abs(.StDev_S(Arg2:=4, Arg1:=Range("A1:A5")) - Sqr(8 / 3)) < 0.00000001
        Debug.Print VarType(.Var_S(2, 4, 6))
    End With
    Debug.Print IsError(Application.Var_S(2)), Application.Var_P(2)
    On Error Resume Next
    Debug.Print WorksheetFunction.Var_S(2)
    Debug.Print Err.Number
End Sub
"#;
        let result = run_workbook_macro(&mut document, sheet, source, "Run", &[]).unwrap();
        assert_eq!(
            result.immediate_output,
            [
                "4\t4", "True", "2\t2", "True", "True", "True", "5", "True\t0", "1004"
            ]
        );
    }

    #[test]
    fn vba_worksheet_finance_and_statistics_preserve_omissions_and_cell_errors() {
        let mut document = Document::new(blank(Kind::Workbook));
        let sheet = document.presentation().slides[0].id;
        let source = r#"
Sub Run()
    Range("A1:A3").Value2 = Application.Transpose(Array(1, 2, 3))
    Range("B1:B3").Value2 = Application.Transpose(Array(2, 4, 6))
    With WorksheetFunction
        Debug.Print .Pmt(Arg5:=1, Arg3:=100, Arg1:=0, Arg2:=10), VarType(.Pmt(0, 10, 100))
        Debug.Print .Percentile_Inc(Range("B1:B3"), 0.25), .Covariance_P(Range("A1:A3"), Range("B1:B3")) > 1
        Debug.Print .Forecast_Linear(4, Range("B1:B3"), Range("A1:A3")), .SumSq(Array(2, 3))
        Debug.Print Abs(.Irr(Array(-10, 11)) - 0.1) < 0.00000001
        On Error Resume Next
        Debug.Print .IPmt(0.05, 0, 3, 100)
        Debug.Print Err.Number
        Err.Clear
        Debug.Print .Pmt(Arg1:=0, Arg3:=100)
        Debug.Print Err.Number
    End With
    Debug.Print IsError(Application.IPmt(0.05, 0, 3, 100))
End Sub
"#;
        let result = run_workbook_macro(&mut document, sheet, source, "Run", &[]).unwrap();
        assert_eq!(
            result.immediate_output,
            ["-10\t5", "3\tTrue", "8\t13", "True", "1004", "449", "True",]
        );
    }
}
