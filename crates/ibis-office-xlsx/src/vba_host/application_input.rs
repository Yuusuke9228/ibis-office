// SPDX-License-Identifier: AGPL-3.0-only

use ibis_calc::formula::{Expr, parse};
use ibis_calc::input::{Typed, parse_imported, parse_input};
use ibis_vba::{InputBoxRequest, VbaArray};

use super::{CELL_ERRORS, CellValue, Host, HostError, RangeView, Value, WorksheetHost};

pub(super) const PARAMETERS: &[&str] = &[
    "prompt",
    "title",
    "default",
    "left",
    "top",
    "helpfile",
    "helpcontextid",
    "type",
];

impl WorksheetHost<'_> {
    pub(super) fn request_input_box(
        &mut self,
        request: InputBoxRequest,
        select_range: bool,
    ) -> Result<Option<String>, HostError> {
        let handler = self
            .input_box
            .as_deref_mut()
            .ok_or_else(|| HostError::new(5, "VBA InputBox is unavailable in this host"))?;
        handler(request, select_range)
    }

    pub(super) fn application_input_box(
        &mut self,
        arguments: &[Value],
    ) -> Result<Option<Value>, HostError> {
        if arguments.len() > PARAMETERS.len() {
            return Err(HostError::new(
                450,
                "Too many Application.InputBox arguments",
            ));
        }
        let optional = |index: usize| {
            arguments
                .get(index)
                .filter(|value| *value != &Value::Missing)
        };
        let prompt =
            scalar_text(optional(0).ok_or_else(|| HostError::new(449, "Prompt is required"))?)?;
        if prompt.encode_utf16().count() > 255 {
            return Ok(Some(Value::Error(2015)));
        }
        let kind = optional(7).map_or(Ok(2), integer)?;
        if kind < 0 || kind & !(1 | 2 | 4 | 8 | 16 | 64) != 0 {
            return Err(HostError::new(5, "Unsupported Application.InputBox Type"));
        }
        let default_text = match optional(2) {
            Some(Value::Object(handle)) => {
                self.range(*handle)?;
                let address = self
                    .member(*handle, "address", &[])?
                    .ok_or_else(type_mismatch)?;
                scalar_text(&address)?
            }
            Some(value) => scalar_text(value)?,
            None => String::new(),
        };
        let position = |index: usize| -> Result<Option<i32>, HostError> {
            optional(index)
                .map(|value| {
                    let points = match value {
                        Value::Empty => 0.0,
                        Value::Text(text) => text.trim().parse().map_err(|_| type_mismatch())?,
                        value => value.worksheet_number().ok_or_else(type_mismatch)?,
                    };
                    integer(&Value::Double(points * 20.0))
                })
                .transpose()
        };
        let (help_file, help_context) = match (optional(5), optional(6)) {
            (Some(file), Some(context)) => (Some(scalar_text(file)?), Some(integer(context)?)),
            _ => (None, None),
        };
        let mut request = InputBoxRequest {
            prompt: prompt.clone(),
            title: Some(optional(1).map_or_else(|| Ok("Input".into()), scalar_text)?),
            default_text,
            x_pos_twips: position(3)?,
            y_pos_twips: position(4)?,
            help_file,
            help_context,
        };
        let date1904 = self
            .staged
            .presentation()
            .workbook
            .as_ref()
            .is_some_and(|book| book.date1904);
        loop {
            let Some(answer) = self.request_input_box(request.clone(), kind & 8 != 0)? else {
                return Ok(Some(Value::Boolean(false)));
            };
            let parsed = if kind & 8 != 0 {
                self.input_box_reference(answer.trim())
                    .or_else(|| scalar_answer(&answer, kind, date1904))
            } else {
                scalar_answer(&answer, kind, date1904)
            };
            if parsed.is_some() {
                return Ok(parsed);
            }
            request.prompt = format!(
                "{}\n\n{prompt}",
                crate::shell::i18n::text("xlsx.vba-application-input-invalid")
            );
            request.default_text = answer;
        }
    }

    fn input_box_reference(&mut self, answer: &str) -> Option<Value> {
        if answer.contains('!')
            && let Ok(Expr::Ref(reference)) = parse(answer)
        {
            let (sheet, area) = self.local_reference_area(self.active_worksheet, reference)?;
            return self
                .register_range(sheet, [area].into(), RangeView::Cells)
                .ok()
                .flatten();
        }
        self.range_from_address(self.active_worksheet, None, answer)
            .ok()
            .flatten()
    }
}

fn scalar_answer(answer: &str, kind: i32, date1904: bool) -> Option<Value> {
    if kind == 0 {
        let Typed::Formula(formula) = parse_input(answer, date1904) else {
            return None;
        };
        parse(&formula).ok()?;
        return Some(Value::Text(format!("={formula}")));
    }
    if kind & 64 != 0
        && let Some(array) = array_constant(answer.trim())
    {
        return Some(Value::Array(Box::new(array)));
    }
    match parse_imported(answer, date1904) {
        Typed::Value(CellValue::Number(number), _) if kind & 1 != 0 && number.is_finite() => {
            return Some(Value::Double(number));
        }
        Typed::Value(CellValue::Bool(value), _) if kind & 4 != 0 => {
            return Some(Value::Boolean(value));
        }
        Typed::Value(CellValue::Error(error), _) if kind & 16 != 0 => {
            if let Some((_, code, _)) = CELL_ERRORS.iter().find(|(_, _, item)| *item == error) {
                return Some(Value::Error(*code));
            }
        }
        _ => {}
    }
    (kind & 2 != 0).then(|| Value::Text(answer.into()))
}

fn array_constant(answer: &str) -> Option<VbaArray> {
    let answer = answer.strip_prefix('=').unwrap_or(answer).trim_start();
    if !answer.starts_with('{') {
        return None;
    }
    let Expr::Array(rows) = parse(answer).ok()? else {
        return None;
    };
    let height = i32::try_from(rows.len()).ok()?;
    let width = i32::try_from(rows.first()?.len()).ok()?;
    let values = rows
        .into_iter()
        .flatten()
        .map(|value| match value {
            Expr::Number(value) if value.is_finite() => Some(Value::Double(value)),
            Expr::Text(value) => Some(Value::Text(value)),
            Expr::Bool(value) => Some(Value::Boolean(value)),
            Expr::Error(error) => CELL_ERRORS
                .iter()
                .find(|(_, _, item)| *item == error)
                .map(|(_, code, _)| Value::Error(*code)),
            _ => None,
        })
        .collect::<Option<Vec<_>>>()?;
    VbaArray::matrix(height, width, values)
}

fn scalar_text(value: &Value) -> Result<String, HostError> {
    match value {
        Value::Text(text) => Ok(text.clone()),
        Value::Empty => Ok(String::new()),
        Value::Null => Err(HostError::new(94, "Invalid use of Null")),
        Value::Boolean(value) => Ok(if *value { "True" } else { "False" }.into()),
        Value::Date(_) => value.date_as_system_text().ok_or_else(type_mismatch),
        _ => value
            .worksheet_number()
            .map(|number| number.to_string())
            .ok_or_else(type_mismatch),
    }
}

fn integer(value: &Value) -> Result<i32, HostError> {
    value
        .clone()
        .into_long()
        .map_err(|(code, message)| HostError::new(code, message))
}

fn type_mismatch() -> HostError {
    HostError::new(13, "Type mismatch")
}
