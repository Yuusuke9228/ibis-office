// SPDX-License-Identifier: AGPL-3.0-only

use ibis_calc::formula::{Expr, parse, shift};
use ibis_doc_model::{
    CellRange, CellValue, Command, SheetCommand, Validation, sheet_calc::BookView,
};
use ibis_vba::{HostError, ObjectHandle, Value};

use super::{
    APPLICATION_OBJECT, MAX_RANGE_COMBINATION_CHECKS, MAX_RANGE_OBJECTS, RangeObject,
    WorksheetHost, address_flag, range_geometry_argument,
};

const BASE: u64 = 1 << 54;
const TYPES: [(&str, &str); 8] = [
    ("xlvalidateinputonly", "none"),
    ("xlvalidatewholenumber", "whole"),
    ("xlvalidatedecimal", "decimal"),
    ("xlvalidatelist", "list"),
    ("xlvalidatedate", "date"),
    ("xlvalidatetime", "time"),
    ("xlvalidatetextlength", "textLength"),
    ("xlvalidatecustom", "custom"),
];
const OPERATORS: [(&str, &str); 8] = [
    ("xlbetween", "between"),
    ("xlnotbetween", "notBetween"),
    ("xlequal", "equal"),
    ("xlnotequal", "notEqual"),
    ("xlgreater", "greaterThan"),
    ("xlless", "lessThan"),
    ("xlgreaterequal", "greaterThanOrEqual"),
    ("xllessequal", "lessThanOrEqual"),
];
const ALERTS: [(&str, &str); 3] = [
    ("xlvalidalertstop", "stop"),
    ("xlvalidalertwarning", "warning"),
    ("xlvalidalertinformation", "information"),
];

pub(crate) struct ValidationSource {
    pub(crate) kind: &'static str,
    pub(crate) operator: &'static str,
    pub(crate) alert: &'static str,
    pub(crate) formula1: Option<String>,
    pub(crate) formula2: Option<String>,
}

pub(crate) fn validation_source(rule: &Validation) -> Option<ValidationSource> {
    fn name_for(value: &str, choices: &[(&'static str, &str)]) -> Option<&'static str> {
        choices
            .iter()
            .find(|entry| entry.1 == value)
            .map(|entry| entry.0)
    }
    fn source_formula(text: &str, list: bool) -> String {
        if list
            && let Some(items) = text
                .strip_prefix('"')
                .and_then(|text| text.strip_suffix('"'))
        {
            return items.replace("\"\"", "\"");
        }
        format!("={text}")
    }

    let (alert, error_message) = rule
        .error
        .as_ref()
        .map_or(("stop", None), |(style, title, error)| {
            (style.as_str(), Some((title, error)))
        });
    if rule.kind == "none" && rule.error.is_some() {
        return None;
    }
    let formulas = [
        rule.formula1
            .as_deref()
            .map(|text| source_formula(text, rule.kind == "list")),
        rule.formula2
            .as_deref()
            .map(|text| source_formula(text, false)),
    ];
    let kind = name_for(&rule.kind, &TYPES)?;
    let operator = name_for(&rule.operator, &OPERATORS)?;
    let alert = name_for(alert, &ALERTS)?;
    let arguments = [
        Value::Long(constant(kind)?),
        Value::Long(constant(alert)?),
        Value::Long(constant(operator)?),
        formulas[0]
            .as_ref()
            .map_or(Value::Missing, |text| Value::Text(text.clone())),
        formulas[1]
            .as_ref()
            .map_or(Value::Missing, |text| Value::Text(text.clone())),
    ];
    let parsed = validation_rule(&arguments).ok()?;
    if parsed.formula1 != rule.formula1 || parsed.formula2 != rule.formula2 {
        return None;
    }
    if [
        rule.prompt
            .as_ref()
            .map(|(title, message)| (title, message)),
        error_message,
    ]
    .into_iter()
    .flatten()
    .any(|(title, message)| {
        title.encode_utf16().count() > 32 || message.encode_utf16().count() > 255
    }) {
        return None;
    }
    let [formula1, formula2] = formulas;
    Some(ValidationSource {
        kind,
        operator,
        alert,
        formula1,
        formula2,
    })
}

pub(super) fn constant(name: &str) -> Option<i32> {
    [&TYPES[..], &OPERATORS, &ALERTS]
        .into_iter()
        .enumerate()
        .find_map(|(group, entries)| {
            entries
                .iter()
                .position(|entry| entry.0 == name)
                .map(|index| index as i32 + i32::from(group != 0))
        })
}

pub(super) fn object(range: ObjectHandle) -> Value {
    Value::Object(ObjectHandle(BASE + range.0))
}

pub(super) fn from_object(handle: ObjectHandle) -> Option<ObjectHandle> {
    let index = handle.0.checked_sub(BASE)?;
    (index < MAX_RANGE_OBJECTS as u64).then_some(ObjectHandle(index))
}

fn overlaps(left: CellRange, right: CellRange) -> bool {
    left.first_row <= right.last_row
        && right.first_row <= left.last_row
        && left.first_column <= right.last_column
        && right.first_column <= left.last_column
}

fn choice<'a>(
    value: Option<&Value>,
    options: &'a [(&str, &str)],
    first: i64,
    fallback: i64,
) -> Result<&'a str, HostError> {
    let code = range_geometry_argument(value)?.unwrap_or(fallback);
    code.checked_sub(first)
        .and_then(|index| usize::try_from(index).ok())
        .and_then(|idx| options.get(idx))
        .map(|entry| entry.1)
        .ok_or_else(|| HostError::new(1004, "Invalid validation option"))
}

fn uses_structured_ref(expr: &Expr) -> bool {
    match expr {
        Expr::Structured { .. } => true,
        Expr::Neg(expr)
        | Expr::Plus(expr)
        | Expr::Percent(expr)
        | Expr::Spill(expr)
        | Expr::Implicit(expr) => uses_structured_ref(expr),
        Expr::Binary(_, left, right) | Expr::Range(left, right) | Expr::Intersect(left, right) => {
            uses_structured_ref(left) || uses_structured_ref(right)
        }
        Expr::Call { args, .. } | Expr::Union(args) => args.iter().any(uses_structured_ref),
        Expr::Invoke { callee, args } => {
            uses_structured_ref(callee) || args.iter().any(uses_structured_ref)
        }
        Expr::Array(rows) => rows.iter().flatten().any(uses_structured_ref),
        _ => false,
    }
}

fn code(name: &str, entries: &[(&str, &str)], first: i32) -> i32 {
    entries
        .iter()
        .position(|entry| entry.1 == name)
        .map_or(first, |index| index as i32 + first)
}

fn formula(value: Option<&Value>, list: bool) -> Result<Option<String>, HostError> {
    let value = match value {
        None | Some(Value::Empty | Value::Missing) => return Ok(None),
        Some(Value::Text(text)) if text.is_empty() => return Ok(None),
        Some(Value::Text(text)) => text.clone(),
        Some(other) => other
            .worksheet_number()
            .map(|number| number.to_string())
            .ok_or_else(|| {
                HostError::new(13, "Validation requires a formula or a numeric bound")
            })?,
    };
    if value.encode_utf16().count() > 255 {
        return Err(HostError::new(
            1004,
            "Validation formula exceeds 255 characters",
        ));
    }
    if list && !value.starts_with('=') {
        return Ok(Some(format!("\"{}\"", value.replace('"', "\"\""))));
    }
    let text = value.strip_prefix('=').unwrap_or(&value).trim();
    let expression = parse(text).map_err(|_| HostError::new(1004, "Invalid validation formula"))?;
    if uses_structured_ref(&expression) {
        return Err(HostError::new(
            1004,
            "Validation formulas require a defined name for table references",
        ));
    }
    Ok(Some(text.to_owned()))
}

fn read_formula(rule: &Validation, text: Option<&str>, row: u32, col: u32) -> Value {
    let Some(text) = text else {
        return Value::Text(String::new());
    };
    if rule.kind == "list"
        && let Some(text) = text
            .strip_prefix('"')
            .and_then(|text| text.strip_suffix('"'))
    {
        return Value::Text(text.replace("\"\"", "\""));
    }
    if text.parse::<f64>().is_ok() {
        return Value::Text(text.to_owned());
    }
    let text = rule.base().map_or_else(
        || text.to_owned(),
        |(r, c)| {
            shift(
                text,
                i64::from(row) - i64::from(r),
                i64::from(col) - i64::from(c),
            )
        },
    );
    Value::Text(format!("={text}"))
}

fn validation_rule(args: &[Value]) -> Result<Validation, HostError> {
    let kind = choice(args.first(), &TYPES, 0, -1)?;
    let alert = choice(args.get(1), &ALERTS, 1, 1)?;
    let operator = if matches!(kind, "none" | "list" | "custom") {
        "between"
    } else {
        choice(args.get(2), &OPERATORS, 1, 1)?
    };
    let first = if kind == "none" {
        None
    } else {
        formula(args.get(3), kind == "list")?
    };
    let needs_second =
        !matches!(kind, "none" | "list" | "custom") && matches!(operator, "between" | "notBetween");
    let second = if needs_second {
        formula(args.get(4), false)?
    } else {
        None
    };
    if kind != "none" && first.is_none() || needs_second && second.is_none() {
        return Err(HostError::new(
            1004,
            "Validation is missing a required formula",
        ));
    }
    Ok(Validation {
        kind: kind.into(),
        operator: operator.into(),
        formula1: first,
        formula2: second,
        allow_blank: true,
        dropdown: kind == "list",
        prompt: Some((String::new(), String::new())),
        error: (kind != "none").then(|| (alert.into(), String::new(), String::new())),
        ..Validation::default()
    })
}

fn modify_rule(previous: Validation, args: &[Value]) -> Result<Validation, HostError> {
    let (row, col) = previous.base().unwrap_or_default();
    let old_kind = code(&previous.kind, &TYPES, 0);
    let old_alert = previous
        .error
        .as_ref()
        .map_or("stop", |(style, _, _)| style.as_str());
    let new_kind = choice(args.first(), &TYPES, 0, i64::from(old_kind))?;
    let mut merged = [
        Value::Long(old_kind),
        Value::Long(code(old_alert, &ALERTS, 1)),
        Value::Long(code(&previous.operator, &OPERATORS, 1)),
        Value::Missing,
        Value::Missing,
    ];
    if new_kind == previous.kind {
        merged[3] = read_formula(&previous, previous.formula1.as_deref(), row, col);
        merged[4] = read_formula(&previous, previous.formula2.as_deref(), row, col);
    }
    for (target, argument) in merged.iter_mut().zip(args) {
        if *argument != Value::Missing {
            *target = argument.clone();
        }
    }
    let mut rule = validation_rule(&merged)?;
    rule.allow_blank = previous.allow_blank;
    if rule.kind == previous.kind {
        rule.dropdown = previous.dropdown;
    }
    rule.prompt = previous.prompt;
    rule.hide_prompt = previous.hide_prompt;
    rule.hide_error = previous.hide_error || previous.error.is_none() && previous.kind != "none";
    if let Some((style, title, message)) = previous.error {
        let new_style = rule.error.take().map_or(style, |alert| alert.0);
        rule.error = Some((new_style, title, message));
    }
    Ok(rule)
}

fn test_value(
    book: &BookView<'_>,
    at: (usize, u32, u32),
    rule: &Validation,
    mut value: CellValue,
) -> bool {
    if rule.kind == "none" || value == CellValue::Empty && rule.allow_blank {
        return true;
    }
    let (base_row, base_col) = rule.base().unwrap_or((at.1, at.2));
    let shifted = |text: &str| {
        shift(
            text,
            i64::from(at.1) - i64::from(base_row),
            i64::from(at.2) - i64::from(base_col),
        )
    };
    if rule.kind == "list" {
        let Some(formula) = rule.formula1.as_deref() else {
            return false;
        };
        let value = value_text(value);
        if value.is_empty() {
            return false;
        }
        if let Some(literal) = formula.strip_prefix('"').and_then(|s| s.strip_suffix('"')) {
            return literal.split(',').any(|item| {
                item.replace("\"\"", "\"")
                    .trim()
                    .eq_ignore_ascii_case(&value)
            });
        }
        return ibis_calc::recalc::evaluate_list(book, at, &shifted(formula)).is_some_and(
            |items| {
                items
                    .iter()
                    .cloned()
                    .any(|item| value_text(item).eq_ignore_ascii_case(&value))
            },
        );
    }
    let eval = |formula: Option<&str>| {
        formula.map_or(CellValue::Empty, |text| {
            ibis_calc::recalc::evaluate(book, at, &shifted(text)).0
        })
    };
    let first = eval(rule.formula1.as_deref());
    if rule.kind == "custom" {
        return matches!(first, CellValue::Bool(true))
            || matches!(first, CellValue::Number(number) if number != 0.);
    }
    if rule.kind == "textLength" {
        value = CellValue::Number(value_text(value).encode_utf16().count() as f64);
    } else if value == CellValue::Empty {
        value = CellValue::Number(0.);
    }
    let (CellValue::Number(value), CellValue::Number(first)) = (value, first) else {
        return false;
    };
    if rule.kind == "whole" && value.fract() != 0. {
        return false;
    }
    match rule.operator.as_str() {
        "between" | "notBetween" => {
            let CellValue::Number(second) = eval(rule.formula2.as_deref()) else {
                return false;
            };
            let within = (first.min(second)..=first.max(second)).contains(&value);
            within == (rule.operator == "between")
        }
        "equal" => value == first,
        "notEqual" => value != first,
        "greaterThan" => value > first,
        "lessThan" => value < first,
        "greaterThanOrEqual" => value >= first,
        "lessThanOrEqual" => value <= first,
        _ => false,
    }
}

fn value_text(value: CellValue) -> String {
    match value {
        CellValue::Number(number) => ibis_calc::eval::number_to_text(number),
        CellValue::Text(text) => text,
        CellValue::Bool(value) => if value { "TRUE" } else { "FALSE" }.into(),
        CellValue::Error(error) => error.as_str().into(),
        CellValue::Empty => String::new(),
    }
}

pub(super) fn read_property(
    presentation: &ibis_doc_model::Presentation,
    sheet: &ibis_doc_model::Sheet,
    worksheet: ibis_doc_model::SlideId,
    first: CellRange,
    handle: ObjectHandle,
    name: &str,
    args: &[Value],
) -> Result<Option<Value>, HostError> {
    if !args.is_empty() {
        return Err(HostError::new(
            450,
            "Validation properties take no arguments",
        ));
    }
    if name == "parent" {
        return Ok(Some(Value::Object(handle)));
    }
    if name == "application" {
        return Ok(Some(Value::Object(APPLICATION_OBJECT)));
    }
    let row = first.first_row;
    let col = first.first_column;
    let rule = sheet.validation_at(row, col);
    if name == "value" {
        let Some(rule) = rule else {
            return Ok(Some(Value::Boolean(true)));
        };
        let book = BookView::new(presentation);
        let index = book
            .index_of_slide(worksheet)
            .ok_or_else(|| HostError::new(1004, "Worksheet unavailable"))?;
        let value = sheet
            .cell(row, col)
            .map_or(CellValue::Empty, |cell| cell.value.clone());
        return Ok(Some(Value::Boolean(test_value(
            &book,
            (index, row, col),
            rule,
            value,
        ))));
    }
    let Some(rule) = rule else {
        return Err(HostError::new(1004, "The cell has no validation rule"));
    };
    Ok(match name {
        "type" => Some(Value::Long(code(&rule.kind, &TYPES, 0))),
        "operator" => Some(Value::Long(code(&rule.operator, &OPERATORS, 1))),
        "alertstyle" => Some(Value::Long(code(
            rule.error
                .as_ref()
                .map_or("stop", |(style, _, _)| style.as_str()),
            &ALERTS,
            1,
        ))),
        "formula1" => Some(read_formula(rule, rule.formula1.as_deref(), row, col)),
        "formula2" => Some(read_formula(rule, rule.formula2.as_deref(), row, col)),
        "ignoreblank" => Some(Value::Boolean(rule.allow_blank)),
        "incelldropdown" => Some(Value::Boolean(rule.dropdown)),
        "showinput" => Some(Value::Boolean(rule.shows_prompt())),
        "showerror" => Some(Value::Boolean(rule.shows_error())),
        "inputtitle" | "inputmessage" => Some(Value::Text(
            rule.prompt
                .as_ref()
                .map(|(title, message)| if name == "inputtitle" { title } else { message })
                .cloned()
                .unwrap_or_default(),
        )),
        "errortitle" | "errormessage" => Some(Value::Text(
            rule.error
                .as_ref()
                .map(|(_, title, message)| if name == "errortitle" { title } else { message })
                .cloned()
                .unwrap_or_default(),
        )),
        _ => None,
    })
}

impl WorksheetHost<'_> {
    pub(super) fn validation_member(
        &mut self,
        handle: ObjectHandle,
        name: &str,
        args: &[Value],
    ) -> Result<Option<Value>, HostError> {
        let range = self.range(handle)?;
        let sheet = self.sheet(range.worksheet)?;
        if matches!(name, "add" | "modify" | "delete") {
            let rule = match (name, args) {
                ("add", []) | ("add", [Value::Missing, ..]) => {
                    return Err(HostError::new(449, "Validation.Add requires Type"));
                }
                ("add", args) if args.len() <= 5 => {
                    if sheet
                        .validations
                        .iter()
                        .flat_map(|rule| &rule.ranges)
                        .any(|&existing| {
                            range.areas.iter().any(|&target| overlaps(existing, target))
                        })
                    {
                        return Err(HostError::new(1004, "The range already has validation"));
                    }
                    Some(validation_rule(args)?)
                }
                ("delete", []) => None,
                ("modify", args) if args.len() <= 5 => {
                    let previous = self.validation_for_edit(&range)?;
                    Some(modify_rule(previous, args)?)
                }
                _ => return Err(HostError::new(450, "Invalid validation method arguments")),
            };
            self.write_validation(&range, rule)?;
            return Ok(Some(Value::Empty));
        }
        read_property(
            self.staged.presentation(), sheet, range.worksheet, range.areas[0], handle, name, args,
        )
    }

    pub(super) fn set_validation_member(
        &mut self,
        handle: ObjectHandle,
        name: &str,
        args: &[Value],
        value: Value,
    ) -> Result<(), HostError> {
        if !args.is_empty() {
            return Err(HostError::new(
                450,
                "Validation properties take no arguments",
            ));
        }
        let range = self.range(handle)?;
        let mut rule = self.validation_for_edit(&range)?;
        match name {
            "ignoreblank" => rule.allow_blank = address_flag(Some(&value), true)?,
            "incelldropdown" if rule.kind == "list" => {
                rule.dropdown = address_flag(Some(&value), true)?
            }
            "incelldropdown" => {
                return Err(HostError::new(1004, "Only lists have an in-cell dropdown"));
            }
            "showinput" => {
                rule.hide_prompt = !address_flag(Some(&value), true)?;
                if !rule.hide_prompt {
                    rule.prompt.get_or_insert_with(Default::default);
                }
            }
            "showerror" => {
                rule.hide_error = !address_flag(Some(&value), true)?;
                if !rule.hide_error {
                    rule.error.get_or_insert_with(default_alert);
                }
            }
            "inputtitle" | "inputmessage" | "errortitle" | "errormessage" => {
                let Value::Text(text) = value else {
                    return Err(HostError::new(
                        13,
                        "Validation message properties require text",
                    ));
                };
                let max_units = if name.ends_with("title") { 32 } else { 255 };
                if text.encode_utf16().count() > max_units {
                    return Err(HostError::new(
                        1004,
                        "Validation message exceeds its character limit",
                    ));
                }
                match name {
                    "inputtitle" | "inputmessage" => {
                        let shown = rule.shows_prompt();
                        let (title, message) = rule.prompt.get_or_insert_with(Default::default);
                        *if name == "inputtitle" { title } else { message } = text;
                        rule.hide_prompt = !shown;
                    }
                    _ => {
                        let shown = rule.shows_error();
                        let (_, title, message) = rule.error.get_or_insert_with(default_alert);
                        *if name == "errortitle" { title } else { message } = text;
                        rule.hide_error = !shown;
                    }
                }
            }
            _ => return Err(HostError::new(438, "Unknown writable Validation property")),
        }
        self.write_validation(&range, Some(rule))
    }

    fn validation_for_edit(&self, range: &RangeObject) -> Result<Validation, HostError> {
        let sheet = self.sheet(range.worksheet)?;
        let area = range.areas[0];
        let rule = sheet.validation_at(area.first_row, area.first_column)
            .ok_or_else(|| HostError::new(1004, "The cell has no validation rule"))?;
        let different = || HostError::new(1004, "The range has different validation rules");
        let exhausted = || HostError::new(28, "VBA validation inspection limit exceeded");
        let mut remaining = MAX_RANGE_COMBINATION_CHECKS;
        let mut covered = Vec::new();
        // The last validation in the XML wins. Only newer rules can obscure this one.
        for candidate in sheet.validations.iter().rev() {
            let selected = std::ptr::eq(candidate, rule);
            for part in &candidate.ranges {
                remaining = remaining.checked_sub(range.areas.len()).ok_or_else(exhausted)?;
                for target in range.areas.iter() {
                    if let Some(overlap) = target.intersection(*part) {
                        if !selected { return Err(different()); }
                        covered.push(overlap);
                    }
                }
            }
            if selected { break; }
        }
        let targets = crate::goto_special::merge_overlapping_with_budget(range.areas.to_vec(), Some(&mut remaining)).ok_or_else(exhausted)?;
        let covered = crate::goto_special::merge_overlapping_with_budget(covered, Some(&mut remaining)).ok_or_else(exhausted)?;
        if targets != covered { return Err(different()); }
        let prior_base = rule.base();
        let mut rule = rule.clone();
        rule.ranges = range.areas.to_vec();
        if let (Some((row, col)), Some((new_row, new_col))) = (prior_base, rule.base()) {
            for formula in [&mut rule.formula1, &mut rule.formula2]
                .into_iter()
                .flatten()
            {
                *formula = shift(
                    formula,
                    i64::from(new_row) - i64::from(row),
                    i64::from(new_col) - i64::from(col),
                );
            }
        }
        Ok(rule)
    }

    fn write_validation(
        &mut self,
        range: &RangeObject,
        rule: Option<Validation>,
    ) -> Result<(), HostError> {
        // SetValidation stores rectangles, including entire columns, as metadata.
        let count = range.areas.len();
        self.check_format_count(range.worksheet, count as u64)?;
        let rules = &self.sheet(range.worksheet)?.validations;
        let fragments: usize = rules.iter().map(|rule| rule.ranges.len()).sum();
        if count.saturating_mul(fragments) > MAX_RANGE_COMBINATION_CHECKS {
            return Err(HostError::new(28, "VBA validation edit limit exceeded"));
        }
        if self.sheet(range.worksheet)?.protection.is_some() {
            return Err(HostError::new(
                1004,
                "Cannot change validation on a protected worksheet",
            ));
        }
        let command = Command::Sheet(SheetCommand::SetValidation {
            sheet: range.worksheet,
            ranges: range.areas.to_vec(),
            rule,
        });
        self.write_formats(vec![command], count)
    }
}

fn default_alert() -> (String, String, String) {
    ("stop".into(), String::new(), String::new())
}
