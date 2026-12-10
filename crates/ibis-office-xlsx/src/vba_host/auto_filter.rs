// SPDX-License-Identifier: AGPL-3.0-only

use std::borrow::Cow;

use ibis_doc_model::{AutoFilter, CellRange, ColumnFilter, SheetCommand, SheetTable, SlideId};
use ibis_vba::{HostError, ObjectHandle, Value, VbaArray};

use super::{
    APPLICATION_OBJECT, MAX_COLUMN, MAX_RANGE_INSPECT_CELLS, RangeObject, RangeView,
    WORKSHEET_HANDLE_MASK, WorksheetHost, XL_CREATOR_CODE, address_flag, range_count,
    range_geometry_argument,
};
use super::list_objects::TABLE_BASE;

const FILTER_OBJECT_BASE: u64 = 1 << 47;
const FILTER_TABLE_BASE: u64 = FILTER_OBJECT_BASE + (1 << 46);
const FILTER_SHEET_SLOTS: u64 = MAX_COLUMN as u64 + 3;
pub(super) const ADVANCED_PARAMETERS: &[&str] =
    &["action", "criteriarange", "copytorange", "unique"];

#[derive(Clone, Copy, PartialEq, Eq)]
pub(super) enum FilterObject {
    AutoFilter,
    Filters,
    Field(u32),
}

#[derive(Clone, Copy)]
pub(super) enum FilterOwner {
    Worksheet(SlideId),
    Table(ObjectHandle),
}

fn table_filter_area(table: &SheetTable) -> CellRange {
    CellRange {
        last_row: table.range.last_row.saturating_sub(table.totals_rows),
        ..table.range
    }
}

pub(super) const PARAMETERS: &[&str] = &[
    "field",
    "criteria1",
    "operator",
    "criteria2",
    "subfield",
    "visibledropdown",
];

const OPERATORS: &[(&str, i32)] = &[
    ("xland", 1),
    ("xlor", 2),
    ("xltop10items", 3),
    ("xlbottom10items", 4),
    ("xltop10percent", 5),
    ("xlbottom10percent", 6),
    ("xlfiltervalues", 7),
    ("xlfiltercellcolor", 8),
    ("xlfilterfontcolor", 9),
    ("xlfilterdynamic", 11),
];

pub(crate) const DYNAMIC_CRITERIA: &[(&str, &str)] = &[
    ("xlFilterToday", "today"),
    ("xlFilterYesterday", "yesterday"),
    ("xlFilterTomorrow", "tomorrow"),
    ("xlFilterThisWeek", "thisWeek"),
    ("xlFilterLastWeek", "lastWeek"),
    ("xlFilterNextWeek", "nextWeek"),
    ("xlFilterThisMonth", "thisMonth"),
    ("xlFilterLastMonth", "lastMonth"),
    ("xlFilterNextMonth", "nextMonth"),
    ("xlFilterThisQuarter", "thisQuarter"),
    ("xlFilterLastQuarter", "lastQuarter"),
    ("xlFilterNextQuarter", "nextQuarter"),
    ("xlFilterThisYear", "thisYear"),
    ("xlFilterLastYear", "lastYear"),
    ("xlFilterNextYear", "nextYear"),
    ("xlFilterYearToDate", "yearToDate"),
    ("xlFilterAllDatesInPeriodQuarter1", "Q1"),
    ("xlFilterAllDatesInPeriodQuarter2", "Q2"),
    ("xlFilterAllDatesInPeriodQuarter3", "Q3"),
    ("xlFilterAllDatesInPeriodQuarter4", "Q4"),
    ("xlFilterAllDatesInPeriodJanuary", "M1"),
    ("xlFilterAllDatesInPeriodFebruary", "M2"),
    ("xlFilterAllDatesInPeriodMarch", "M3"),
    ("xlFilterAllDatesInPeriodApril", "M4"),
    ("xlFilterAllDatesInPeriodMay", "M5"),
    ("xlFilterAllDatesInPeriodJune", "M6"),
    ("xlFilterAllDatesInPeriodJuly", "M7"),
    ("xlFilterAllDatesInPeriodAugust", "M8"),
    ("xlFilterAllDatesInPeriodSeptember", "M9"),
    ("xlFilterAllDatesInPeriodOctober", "M10"),
    ("xlFilterAllDatesInPeriodNovember", "M11"),
    ("xlFilterAllDatesInPeriodDecember", "M12"),
    ("xlFilterAboveAverage", "aboveAverage"),
    ("xlFilterBelowAverage", "belowAverage"),
];

pub(super) fn constant(name: &str) -> Option<i32> {
    match name {
        "xlfilterinplace" => return Some(1),
        "xlfiltercopy" => return Some(2),
        _ => {}
    }
    OPERATORS
        .iter()
        .find(|(key, _)| *key == name)
        .map(|(_, value)| *value)
        .or_else(|| {
            DYNAMIC_CRITERIA
                .iter()
                .position(|(key, _)| key.eq_ignore_ascii_case(name))
                .map(|index| (index + 1) as i32)
        })
}

fn argument(arguments: &[Value], index: usize) -> Option<&Value> {
    arguments
        .get(index)
        .filter(|value| !matches!(value, Value::Missing))
}

fn criterion(value: &Value) -> Result<String, HostError> {
    match value {
        Value::Text(text) => Ok(text.clone()),
        Value::Empty => Ok(String::new()),
        Value::Boolean(flag) => Ok(if *flag { "TRUE" } else { "FALSE" }.into()),
        Value::Null => Err(HostError::new(94, "Invalid use of Null")),
        value => value
            .worksheet_number()
            .filter(|number| number.is_finite())
            .map(ibis_calc::number_to_xml)
            .ok_or_else(|| HostError::new(13, "Invalid AutoFilter criterion")),
    }
}

fn condition(value: &Value) -> Result<(String, String), HostError> {
    let text = criterion(value)?;
    if text.starts_with("><") {
        return Err(HostError::new(
            1004,
            "AutoFilter data types are unavailable",
        ));
    }
    for (prefix, operation) in [
        (">=", "greaterThanOrEqual"),
        ("<=", "lessThanOrEqual"),
        ("<>", "notEqual"),
        (">", "greaterThan"),
        ("<", "lessThan"),
        ("=", "equal"),
    ] {
        if let Some(value) = text.strip_prefix(prefix) {
            return Ok((operation.into(), value.into()));
        }
    }
    Ok(("equal".into(), text))
}

fn field_filter(arguments: &[Value]) -> Result<Option<ColumnFilter>, HostError> {
    let first = argument(arguments, 1);
    let second = argument(arguments, 3);
    let operator = range_geometry_argument(argument(arguments, 2))?.unwrap_or(1);
    match (operator, first, second) {
        (1 | 2, None, None) => Ok(None),
        (1 | 2, Some(first), second) => {
            let mut conditions = vec![condition(first)?];
            if let Some(second) = second {
                conditions.push(condition(second)?);
            }
            Ok(Some(ColumnFilter::Custom {
                and: operator == 1,
                conditions,
            }))
        }
        (3..=6, Some(first), None) => {
            let value = criterion(first)?;
            let limit = if operator >= 5 { 100 } else { 500 };
            if !value
                .parse::<u16>()
                .is_ok_and(|number| (1..=limit).contains(&number))
            {
                return Err(HostError::new(1004, "Invalid AutoFilter threshold"));
            }
            Ok(Some(ColumnFilter::Top {
                top: operator % 2 == 1,
                percent: operator >= 5,
                value,
            }))
        }
        (7, Some(Value::Array(array)), None) => {
            let &[(lower, upper)] = array.bounds() else {
                return Err(HostError::new(
                    1004,
                    "AutoFilter values require a one-dimensional array",
                ));
            };
            let length = i64::from(upper) - i64::from(lower) + 1;
            if length <= 0 || length as u64 > MAX_RANGE_INSPECT_CELLS {
                return Err(HostError::new(1004, "Invalid number of AutoFilter values"));
            }
            let items = (lower..=upper)
                .map(|index| criterion(&array.value_at(&[index]).unwrap_or(Value::Empty)))
                .collect::<Result<_, _>>()?;
            Ok(Some(ColumnFilter::Values(items)))
        }
        (7, Some(first), None) => Ok(Some(ColumnFilter::Values(vec![criterion(first)?]))),
        (8 | 9, Some(first), None) => Ok(Some(ColumnFilter::Color {
            cell: operator == 8,
            color: Some(super::range_format::from_color_long(first)?),
        })),
        (11, Some(first), None) => {
            let criterion = range_geometry_argument(Some(first))?
                .and_then(|code| usize::try_from(code).ok())
                .and_then(|code| DYNAMIC_CRITERIA.get(code.checked_sub(1)?))
                .map(|(_, criterion)| *criterion)
                .ok_or_else(|| HostError::new(1004, "Invalid dynamic AutoFilter criterion"))?;
            Ok(Some(match criterion {
                "aboveAverage" => ColumnFilter::AboveAverage(true),
                "belowAverage" => ColumnFilter::AboveAverage(false),
                period => ColumnFilter::Period(period.into()),
            }))
        }
        _ => Err(HostError::new(
            1004,
            "Unsupported AutoFilter criteria or operator",
        )),
    }
}

fn criterion_value(rule: &ColumnFilter, second: bool) -> Result<Value, HostError> {
    let unavailable = || HostError::new(1004, "Filter criterion is unavailable");
    match (rule, second) {
        (ColumnFilter::Custom { conditions, .. }, _) => {
            let (operation, text) = conditions
                .get(usize::from(second))
                .ok_or_else(unavailable)?;
            let prefix = match operation.as_str() {
                "equal" => "=",
                "notEqual" => "<>",
                "lessThan" => "<",
                "lessThanOrEqual" => "<=",
                "greaterThan" => ">",
                "greaterThanOrEqual" => ">=",
                _ => return Err(unavailable()),
            };
            Ok(Value::Text(format!("{prefix}{text}")))
        }
        (ColumnFilter::Values(values), false) => {
            let bounds = vec![(1, values.len() as i32)];
            let values = values
                .iter()
                .map(|text| Value::Text(text.clone()))
                .collect();
            let array = VbaArray::from_automation_values(bounds, values).ok_or_else(unavailable)?;
            Ok(Value::Array(Box::new(array)))
        }
        (ColumnFilter::Top { value, .. }, false) => Ok(Value::Text(value.clone())),
        (ColumnFilter::AboveAverage(above), false) => Ok(Value::Long(if *above { 33 } else { 34 })),
        (ColumnFilter::Period(period), false) => DYNAMIC_CRITERIA
            .iter()
            .position(|(_, name)| name == period)
            .map(|index| Value::Long(index as i32 + 1))
            .ok_or_else(unavailable),
        _ => Err(unavailable()),
    }
}

fn filter_operator(rule: &ColumnFilter) -> i32 {
    match rule {
        ColumnFilter::Custom { and, conditions } if conditions.len() > 1 => {
            if *and {
                1
            } else {
                2
            }
        }
        ColumnFilter::Custom { .. } => 0,
        ColumnFilter::Top { top, percent, .. } => 3 + i32::from(!top) + 2 * i32::from(*percent),
        ColumnFilter::Values(_) | ColumnFilter::Dates { .. } => 7,
        ColumnFilter::Color { cell, .. } => {
            if *cell {
                8
            } else {
                9
            }
        }
        ColumnFilter::Icon { .. } => 10,
        ColumnFilter::AboveAverage(_) | ColumnFilter::Period(_) => 11,
    }
}

impl WorksheetHost<'_> {
    pub(super) fn advanced_filter(
        &mut self,
        range: &RangeObject,
        arguments: &[Value],
    ) -> Result<Option<Value>, HostError> {
        if arguments.is_empty() || arguments.len() > ADVANCED_PARAMETERS.len() {
            return Err(HostError::new(
                450,
                "AdvancedFilter requires Action and takes up to four arguments",
            ));
        }
        let &[mut list_range] = &*range.areas else {
            return Err(HostError::new(
                1004,
                "AdvancedFilter requires a contiguous list range",
            ));
        };
        let worksheet = range.worksheet;
        if list_range.first_row == list_range.last_row
            && list_range.first_column == list_range.last_column
        {
            list_range = self
                .sheet(worksheet)?
                .current_region(list_range.first_row, list_range.first_column);
        }
        let range_at = |index| match argument(arguments, index) {
            None => Ok(None),
            Some(Value::Nothing) => Err(HostError::new(91, "AdvancedFilter range is Nothing")),
            Some(Value::Object(handle)) => {
                let range = self.range(*handle)?;
                let &[area] = &*range.areas else {
                    return Err(HostError::new(
                        1004,
                        "AdvancedFilter requires a contiguous range",
                    ));
                };
                Ok(Some((range.worksheet, area)))
            }
            _ => Err(HostError::new(13, "AdvancedFilter expected a Range")),
        };
        let criteria_range = range_at(1)?;
        let copy_to = match range_geometry_argument(argument(arguments, 0))? {
            Some(1) => {
                self.allow_filter(worksheet, false)?;
                None
            }
            Some(2) => {
                let destination = range_at(2)?.ok_or_else(|| {
                    HostError::new(1004, "AdvancedFilter copy requires a destination range")
                })?;
                if self.sheet(destination.0)?.protection.is_some() {
                    return Err(HostError::new(
                        1004,
                        "Worksheet protection restricts AdvancedFilter copy",
                    ));
                }
                Some(destination)
            }
            _ => return Err(HostError::new(1004, "Invalid AdvancedFilter action")),
        };
        let unique = address_flag(argument(arguments, 3), false)?;
        let cells = range_count(list_range);
        let criteria = criteria_range.map_or(1, |(_, range)| range_count(range).max(1));
        if cells.saturating_mul(criteria) > super::MAX_RANGE_COMBINATION_CHECKS as u64 {
            return Err(HostError::new(
                28,
                "VBA AdvancedFilter inspection limit exceeded",
            ));
        }
        self.execute_recalculating(SheetCommand::AdvancedFilter {
            sheet: worksheet,
            list_range,
            criteria_range,
            copy_to,
            unique,
        })?;
        Ok(Some(Value::Empty))
    }

    fn filter_handle(&mut self, owner: FilterOwner, kind: FilterObject) -> Value {
        let (base, index) = match owner {
            FilterOwner::Worksheet(sheet) => {
                (FILTER_OBJECT_BASE, self.worksheet_object(sheet).0 ^ WORKSHEET_HANDLE_MASK)
            }
            FilterOwner::Table(table) => (FILTER_TABLE_BASE, table.0 - TABLE_BASE),
        };
        let slot = match kind {
            FilterObject::AutoFilter => 0,
            FilterObject::Filters => 1,
            FilterObject::Field(column) => u64::from(column) + 2,
        };
        Value::Object(ObjectHandle(
            base + index * FILTER_SHEET_SLOTS + slot,
        ))
    }

    pub(super) fn filter_object(&self, object: ObjectHandle) -> Option<(FilterOwner, FilterObject)> {
        if object.0 >= FILTER_OBJECT_BASE * 2 {
            return None;
        }
        let (owner, encoded) = if let Some(encoded) = object.0.checked_sub(FILTER_TABLE_BASE) {
            let table = ObjectHandle(TABLE_BASE + encoded / FILTER_SHEET_SLOTS);
            self.ranges.tables.key(table)?;
            (FilterOwner::Table(table), encoded)
        } else {
            let encoded = object.0.checked_sub(FILTER_OBJECT_BASE)?;
            let sheet_index = encoded / FILTER_SHEET_SLOTS;
            let sheet = self.bound_worksheet(ObjectHandle(WORKSHEET_HANDLE_MASK | sheet_index))?;
            (FilterOwner::Worksheet(sheet), encoded)
        };
        let kind = match encoded % FILTER_SHEET_SLOTS {
            0 => FilterObject::AutoFilter,
            1 => FilterObject::Filters,
            field => FilterObject::Field(field as u32 - 2),
        };
        Some((owner, kind))
    }

    pub(super) fn table_auto_filter(&mut self, table: ObjectHandle) -> Value {
        self.filter_handle(FilterOwner::Table(table), FilterObject::AutoFilter)
    }

    pub(super) fn worksheet_auto_filter(
        &mut self,
        sheet: SlideId,
    ) -> Result<Option<Value>, HostError> {
        Ok(Some(if self.sheet(sheet)?.auto_filter.is_some() {
            self.filter_handle(FilterOwner::Worksheet(sheet), FilterObject::AutoFilter)
        } else {
            Value::Nothing
        }))
    }

    fn existing_filter(&self, owner: FilterOwner) -> Result<(SlideId, Option<usize>, Cow<'_, AutoFilter>), HostError> {
        let missing = || HostError::new(91, "The AutoFilter is no longer available");
        match owner {
            FilterOwner::Worksheet(sheet) => {
                let filter = self.sheet(sheet)?.auto_filter.as_ref().ok_or_else(missing)?;
                Ok((sheet, None, Cow::Borrowed(filter)))
            }
            FilterOwner::Table(object) => {
                let (sheet, index, table) = self.table_from_handle(object).map_err(|_| missing())?;
                let filter = table.filter.as_ref().map(Cow::Borrowed).unwrap_or_else(|| {
                    Cow::Owned(AutoFilter { buttons: Default::default(), range: table_filter_area(table), columns: Vec::new() })
                });
                Ok((sheet, Some(index), filter))
            }
        }
    }

    pub(super) fn enumerate_filters(
        &mut self,
        owner: FilterOwner,
    ) -> Result<Option<Vec<Value>>, HostError> {
        let range = self.existing_filter(owner)?.2.range;
        Ok(Some(
            (0..=range.last_column - range.first_column)
                .map(|column| self.filter_handle(owner, FilterObject::Field(column)))
                .collect(),
        ))
    }

    pub(super) fn filter_member(
        &mut self,
        owner: FilterOwner,
        kind: FilterObject,
        name: &str,
        arguments: &[Value],
    ) -> Result<Option<Value>, HostError> {
        let (sheet, table, filter) = self.existing_filter(owner)?;
        let value = match (kind, name, arguments) {
            (_, "application", []) => Value::Object(APPLICATION_OBJECT),
            (_, "creator", []) => Value::Long(XL_CREATOR_CODE),
            (FilterObject::AutoFilter, "parent", []) => Value::Object(match owner {
                FilterOwner::Worksheet(sheet) => self.worksheet_object(sheet),
                FilterOwner::Table(table) => table,
            }),
            (FilterObject::Filters, "parent", []) => {
                self.filter_handle(owner, FilterObject::AutoFilter)
            }
            (FilterObject::Field(_), "parent", []) => {
                self.filter_handle(owner, FilterObject::Filters)
            }
            (FilterObject::AutoFilter, "range", []) => {
                return self.register_range(
                    sheet,
                    std::sync::Arc::from([filter.range]),
                    RangeView::Cells,
                );
            }
            (FilterObject::AutoFilter, "filtermode", []) => {
                Value::Boolean(!filter.columns.is_empty())
            }
            (FilterObject::AutoFilter, "filters", []) => {
                self.filter_handle(owner, FilterObject::Filters)
            }
            (FilterObject::AutoFilter, "applyfilter", []) => {
                if !filter.columns.is_empty() {
                    self.allow_filter(sheet, true)?;
                    self.write_auto_filter(sheet, table, Some(filter.into_owned()))?;
                }
                Value::Empty
            }
            (FilterObject::AutoFilter, "showalldata", []) => {
                if filter.columns.is_empty() {
                    return Err(HostError::new(
                        1004,
                        "The AutoFilter has no active criteria",
                    ));
                }
                self.allow_filter(sheet, true)?;
                let mut filter = filter.into_owned();
                filter.columns.clear();
                self.write_auto_filter(sheet, table, Some(filter))?;
                Value::Empty
            }
            (FilterObject::AutoFilter, "filters", [index])
            | (FilterObject::Filters, "item", [index]) => {
                let area = filter.range;
                let column = if let Value::Text(title) = index {
                    let contents = self.sheet(sheet)?;
                    (area.first_column..=area.last_column)
                        .find(|&column| {
                            contents
                                .cell(area.first_row, column)
                                .is_some_and(|cell| cell.text.eq_ignore_ascii_case(title))
                        })
                        .map(|column| column - area.first_column)
                } else {
                    range_geometry_argument(Some(index))?
                        .filter(|index| {
                            (1..=i64::from(area.last_column - area.first_column + 1))
                                .contains(index)
                        })
                        .map(|i| i as u32 - 1)
                }
                .ok_or_else(|| HostError::new(1004, "Invalid filter column"))?;
                self.filter_handle(owner, FilterObject::Field(column))
            }
            (FilterObject::Filters, "count", []) => {
                Value::Long((filter.range.last_column - filter.range.first_column + 1) as i32)
            }
            (FilterObject::Field(column), "on" | "operator" | "criteria1" | "criteria2", []) => {
                if column > filter.range.last_column - filter.range.first_column {
                    return Err(HostError::new(
                        91,
                        "The filter column is no longer available",
                    ));
                }
                let active = filter
                    .columns
                    .iter()
                    .find(|(index, _)| *index == filter.range.first_column + column)
                    .map(|(_, rule)| rule);
                if name == "on" {
                    Value::Boolean(active.is_some())
                } else if name == "operator" {
                    Value::Long(active.map_or(0, filter_operator))
                } else {
                    criterion_value(
                        active.ok_or_else(|| HostError::new(1004, "Filter is not active"))?,
                        name == "criteria2",
                    )?
                }
            }
            _ => return Ok(None),
        };
        Ok(Some(value))
    }

    fn write_auto_filter(
        &mut self,
        sheet: SlideId,
        table: Option<usize>,
        filter: Option<AutoFilter>,
    ) -> Result<(), HostError> {
        let command = match table {
            Some(index) => SheetCommand::SetTableFilter {
                sheet,
                index,
                filter,
            },
            None => SheetCommand::SetAutoFilter { sheet, filter },
        };
        self.execute_recalculating(command)
    }

    fn allow_filter(&self, sheet: SlideId, existing: bool) -> Result<(), HostError> {
        if self
            .sheet(sheet)?
            .protection
            .as_ref()
            .is_some_and(|protection| !existing || !protection.allowed.auto_filter)
        {
            return Err(HostError::new(
                1004,
                "Worksheet protection restricts changing filters",
            ));
        }
        Ok(())
    }

    pub(super) fn set_auto_filter_mode(
        &mut self,
        sheet: SlideId,
        value: &Value,
    ) -> Result<(), HostError> {
        if address_flag(Some(value), false)? {
            return Err(HostError::new(
                1004,
                "Enable the arrows with Range.AutoFilter",
            ));
        }
        if self.sheet(sheet)?.auto_filter.is_some() {
            self.allow_filter(sheet, false)?;
            self.execute_recalculating(SheetCommand::SetAutoFilter {
                sheet,
                filter: None,
            })?;
        }
        Ok(())
    }

    pub(super) fn show_all_data(&mut self, sheet: SlideId) -> Result<Option<Value>, HostError> {
        let contents = self.sheet(sheet)?;
        let active = |filter: &AutoFilter| !filter.columns.is_empty();
        let mut tables = contents
            .tables
            .iter()
            .enumerate()
            .filter_map(|(index, table)| {
                Some((
                    index,
                    table.filter.as_ref().filter(|filter| active(filter))?,
                ))
            });
        let selected = self
            .selection
            .as_ref()
            .filter(|selection| selection.worksheet == sheet);
        let on_table = selected.and_then(|selection| {
            tables
                .clone()
                .find(|(_, filter)| filter.range.contains_cell(selection.row, selection.column))
        });
        let filter = if let Some((index, filter)) = on_table {
            Some((Some(index), filter))
        } else if let Some(filter) = contents
            .auto_filter
            .as_ref()
            .filter(|filter| active(filter))
        {
            Some((None, filter))
        } else {
            tables
                .next()
                .filter(|_| tables.next().is_none())
                .map(|(index, filter)| (Some(index), filter))
        };
        let Some((table, mut filter)) = filter.map(|(table, filter)| (table, filter.clone()))
        else {
            if !contents.filtered_rows.is_empty()
                && contents.tables.iter().all(|table| {
                    table
                        .filter
                        .as_ref()
                        .is_none_or(|filter| filter.columns.is_empty())
                })
            {
                let filter = contents.auto_filter.clone();
                self.allow_filter(sheet, true)?;
                self.write_auto_filter(sheet, None, filter)?;
                return Ok(Some(Value::Empty));
            }
            return Err(HostError::new(1004, "No active list filter is selected"));
        };
        self.allow_filter(sheet, true)?;
        filter.columns.clear();
        self.write_auto_filter(sheet, table, Some(filter))?;
        Ok(Some(Value::Empty))
    }

    pub(super) fn filter_range(
        &mut self,
        range: &RangeObject,
        arguments: &[Value],
    ) -> Result<Option<Value>, HostError> {
        if arguments.len() > PARAMETERS.len() {
            return Err(HostError::new(
                450,
                "Range.AutoFilter accepts at most six arguments",
            ));
        }
        if argument(arguments, 4).is_some() {
            return Err(HostError::new(
                1004,
                "AutoFilter SubField requires a linked data type",
            ));
        }
        let &[mut area] = &*range.areas else {
            return Err(HostError::new(
                1004,
                "AutoFilter requires a single contiguous range",
            ));
        };
        let sheet = range.worksheet;
        let contents = self.sheet(sheet)?;
        let is_cell = area.first_row == area.last_row && area.first_column == area.last_column;
        let table = contents
            .tables
            .iter()
            .enumerate()
            .find(|(_, table)| table.range.intersection(area).is_some());
        let (table, existing) = if let Some((index, table)) = table {
            let filter_area = table_filter_area(table);
            if table.header_rows != 1
                || filter_area.last_row < filter_area.first_row
                || (!is_cell && area != table.range && area != filter_area)
            {
                return Err(HostError::new(
                    1004,
                    "Select a full Excel table with one header row",
                ));
            }
            area = filter_area;
            (Some(index), table.filter.as_ref())
        } else {
            (None, contents.auto_filter.as_ref())
        };
        if is_cell && table.is_none() {
            area = existing
                .filter(|filter| {
                    filter
                        .range
                        .contains_cell(area.first_row, area.first_column)
                })
                .map_or_else(
                    || contents.current_region(area.first_row, area.first_column),
                    |filter| filter.range,
                );
        }
        if table.is_none()
            && contents
                .tables
                .iter()
                .any(|table| table.range.intersection(area).is_some())
        {
            return Err(HostError::new(
                1004,
                "A worksheet filter cannot overlap an Excel table",
            ));
        }
        let field = range_geometry_argument(argument(arguments, 0))?;
        let active_area = existing.filter(|filter| filter.range == area);
        if field.is_none()
            && arguments
                .iter()
                .all(|value| matches!(value, Value::Missing))
        {
            self.allow_filter(sheet, false)?;
            let filter = active_area.is_none().then(|| AutoFilter {
                buttons: Default::default(),
                range: area,
                columns: Vec::new(),
            });
            self.write_auto_filter(sheet, table, filter)?;
            return Ok(Some(Value::Empty));
        }
        self.allow_filter(sheet, active_area.is_some())?;
        let width = i64::from(area.last_column - area.first_column + 1);
        let field = field
            .filter(|field| (1..=width).contains(field))
            .ok_or_else(|| HostError::new(1004, "Invalid AutoFilter field"))?
            as u32
            - 1
            + area.first_column;
        let mut filter = active_area.cloned().unwrap_or_else(|| AutoFilter {
            buttons: Default::default(),
            range: area,
            columns: Vec::new(),
        });
        let visible_dropdown = address_flag(argument(arguments, 5), true)?;
        filter.set_button_hidden(field, !visible_dropdown);
        filter.columns.retain(|(column, _)| *column != field);
        if let Some(criteria) = field_filter(arguments)? {
            filter.columns.push((field, criteria));
            filter.columns.sort_by_key(|(column, _)| *column);
        }
        if !filter.columns.is_empty()
            && range_count(CellRange {
                first_column: area.first_column,
                last_column: area.first_column,
                ..area
            })
            .saturating_mul(filter.columns.len() as u64)
                > MAX_RANGE_INSPECT_CELLS
        {
            return Err(HostError::new(
                28,
                "VBA AutoFilter inspection limit exceeded",
            ));
        }
        self.write_auto_filter(sheet, table, Some(filter))?;
        Ok(Some(Value::Empty))
    }
}

#[cfg(test)]
mod tests {
    use ibis_doc_model::{
        CellRange, Command, Document, SheetCommand, SheetTable, sheet_calc::sheet_of_slide,
    };
    use ibis_formats::{Kind, SaveOptions, blank_file, open, read};

    use super::super::run_workbook_macro;

    #[test]
    fn vba_advanced_filter_copies_unique_matches_between_sheets_and_restores_visibility() {
        let opened = open(blank_file(Kind::Workbook).unwrap()).unwrap();
        let mut workbook = Document::new(opened.presentation);
        let sheet = workbook.presentation().slides[0].id;
        let source = r#"
Sub Run()
    Dim inputSheet As Worksheet, resultSheet As Worksheet, action As Excel.XlFilterAction
    Set inputSheet = ActiveSheet
    Range("A1") = "Product": Range("B1") = "Quantity"
    Range("A2") = "East": Range("B2") = 7
    Range("A3") = "West": Range("B3") = 10
    Range("A4") = "West": Range("B4") = 10
    Range("A5") = "West": Range("B5") = 12
    Set resultSheet = Worksheets.Add(After:=inputSheet)
    resultSheet.Name = "Report 1"
    resultSheet.Range("D1") = "Quantity"
    resultSheet.Range("D2").Value2 = ">=10"
    action = xlFilterCopy
    inputSheet.Range("A1").AdvancedFilter Unique:=True, CopyToRange:=resultSheet.Range("F1"), CriteriaRange:=resultSheet.Range("D1:D2"), Action:=action
    Debug.Print resultSheet.Range("F1"), resultSheet.Range("G1"), resultSheet.Range("G2"), resultSheet.Range("G3"), IsEmpty(resultSheet.Range("F4").Value2)
    inputSheet.Range("A1:A5").AdvancedFilter Action:=xlFilterCopy, CopyToRange:=resultSheet.Range("I1"), Unique:=True
    Debug.Print resultSheet.Range("I2"), resultSheet.Range("I3"), IsEmpty(resultSheet.Range("I4").Value2)
    inputSheet.Range("A1:B5").AdvancedFilter xlFilterInPlace, resultSheet.Range("D1:D2"), , True
    Debug.Print inputSheet.FilterMode, inputSheet.Rows(2).Hidden, inputSheet.Rows(4).Hidden
    inputSheet.ShowAllData
    Debug.Print inputSheet.FilterMode, inputSheet.Rows(2).Hidden, inputSheet.Rows(4).Hidden
End Sub
"#;
        let result = run_workbook_macro(&mut workbook, sheet, source, "Run", &[]).unwrap();
        assert_eq!(
            result.immediate_output,
            [
                "Product\tQuantity\t10\t12\tTrue",
                "East\tWest\tTrue",
                "True\tTrue\tTrue",
                "False\tFalse\tFalse"
            ]
        );
        let saved = read(
            &opened
                .source
                .save(workbook.presentation(), SaveOptions::default())
                .unwrap(),
        )
        .unwrap();
        let report = sheet_of_slide(&saved.slides[1]).unwrap();
        assert_eq!(
            report.cell(2, 6).unwrap().value,
            ibis_doc_model::CellValue::Number(12.)
        );
        assert_eq!(workbook.undo_len(), 1);
        assert!(workbook.undo());
        assert_eq!(workbook.presentation().slides.len(), 1);
    }

    #[test]
    fn vba_auto_filter_exposes_its_range_and_live_read_only_filters() {
        let mut workbook = Document::new(ibis_formats::blank(Kind::Workbook));
        let sheet = workbook.presentation().slides[0].id;
        let source = r#"
Sub Run()
    Dim active As Excel.AutoFilter, choices As Excel.Filters, choice As Excel.Filter
    Set active = ActiveSheet.AutoFilter
    Debug.Print active Is Nothing
    Range("A1") = "Cost": Range("B1") = "Color"
    Range("A2") = 12: Range("B2") = "Red"
    Range("A3") = 42: Range("B3") = "Blue"
    Range("A1:B3").AutoFilter 1, ">=40", xlAnd, "<100"
    Set active = ActiveSheet.AutoFilter
    Set choices = active.Filters
    Debug.Print active.Range.Address, choices.Count, active.FilterMode
    For Each choice In choices
        Debug.Print choice.On, choice.Operator
    Next
    Debug.Print active.Filters("Cost").Criteria1, choices.Item(Index:=1).Criteria2
    Range("A1:B3").AutoFilter 2, Array("Red", "Blue"), xlFilterValues
    Debug.Print Join(choices(2).Criteria1, ",")
    active.ShowAllData
    Debug.Print choices(1).On, active.FilterMode
    ActiveSheet.AutoFilterMode = False
    On Error Resume Next
    Debug.Print choices.Count
    Debug.Print Err.Number
End Sub
"#;
        let result = run_workbook_macro(&mut workbook, sheet, source, "Run", &[]).unwrap();
        assert_eq!(
            result.immediate_output,
            [
                "True",
                "$A$1:$B$3\t2\tTrue",
                "True\t1",
                "False\t0",
                ">=40\t<100",
                "Red,Blue",
                "False\tFalse",
                "91",
            ]
        );
    }

    #[test]
    fn vba_auto_filter_supports_dynamic_periods_averages_and_colors() {
        let opened = open(blank_file(Kind::Workbook).unwrap()).unwrap();
        let mut workbook = Document::new(opened.presentation);
        let sheet = workbook.presentation().slides[0].id;
        let source = r#"
Sub Run()
    Dim period As Excel.XlDynamicFilterCriteria
    Range("A1") = "Date": Range("B1") = "Count"
    Range("A2") = CDbl(DateSerial(2023, 1, 10)): Range("B2") = 1
    Range("A3") = CDbl(DateSerial(2024, 2, 10)): Range("B3") = 5
    Range("A4") = CDbl(DateSerial(2025, 3, 10)): Range("B4") = 9
    Range("B2").Interior.Color = RGB(20, 90, 18)
    Range("B4").Interior.Color = RGB(20, 90, 18)
    period = xlFilterAllDatesInPeriodJanuary
    Range("A1:B4").AutoFilter 1, period, xlFilterDynamic
    Debug.Print Rows(2).Hidden, Rows(3).Hidden, Rows(4).Hidden
    ActiveSheet.ShowAllData
    Range("A1:B4").AutoFilter 2, xlFilterAboveAverage, xlFilterDynamic
    Debug.Print Rows(2).Hidden, Rows(3).Hidden, Rows(4).Hidden
    Range("A1:B4").AutoFilter 2, RGB(20, 90, 18), xlFilterCellColor
    Debug.Print Rows(2).Hidden, Rows(3).Hidden, Rows(4).Hidden
End Sub
"#;
        let result = run_workbook_macro(&mut workbook, sheet, source, "Run", &[]).unwrap();
        assert_eq!(
            result.immediate_output,
            [
                "False\tTrue\tTrue",
                "True\tTrue\tFalse",
                "False\tTrue\tFalse"
            ]
        );
        let bytes = opened
            .source
            .save(workbook.presentation(), SaveOptions::default())
            .unwrap();
        let saved = read(&bytes).unwrap();
        let saved_sheet = sheet_of_slide(&saved.slides[0]).unwrap();
        assert_eq!(
            saved_sheet.auto_filter.as_ref().unwrap().columns,
            vec![(
                1,
                ibis_doc_model::ColumnFilter::Color {
                    cell: true,
                    color: Some(ibis_doc_model::Rgb(0x145A12)),
                }
            )]
        );
        assert_eq!(
            saved_sheet
                .filtered_rows
                .iter()
                .copied()
                .collect::<Vec<_>>(),
            [2]
        );
    }

    #[test]
    fn vba_auto_filter_applies_to_table_rows_and_keeps_the_totals_row() {
        let opened = open(blank_file(Kind::Workbook).unwrap()).unwrap();
        let mut workbook = Document::new(opened.presentation);
        let sheet = workbook.presentation().slides[0].id;
        let range = CellRange {
            first_row: 0,
            last_row: 4,
            first_column: 0,
            last_column: 0,
        };
        workbook
            .execute(vec![Command::Sheet(SheetCommand::SetTable {
                sheet,
                index: 0,
                table: Some(SheetTable {
                    object_name: None,
                    name: "VbaTotals".into(),
                    range,
                    header_rows: 1,
                    totals_rows: 1,
                    columns: vec!["Amount".into()],
                    style: None,
                    filter: None,
                    totals: Vec::new(),
                }),
                cells: Vec::new(),
            })])
            .unwrap();
        let source = r#"
Sub Run()
    Range("A2") = 7: Range("A3") = 14: Range("A4") = 21: Range("A5") = "Total"
    Range("A1").AutoFilter Field:=1, Criteria1:=">10"
    Debug.Print ActiveSheet.FilterMode, Rows(2).Hidden, Rows(5).Hidden
    ActiveSheet.ShowAllData
    Debug.Print ActiveSheet.FilterMode, Rows(2).Hidden
    Range("A1:A5").AutoFilter Field:=1, Criteria1:=">10"
End Sub
"#;
        let result = run_workbook_macro(&mut workbook, sheet, source, "Run", &[]).unwrap();
        assert_eq!(
            result.immediate_output,
            ["True\tTrue\tFalse", "False\tFalse"]
        );
        let saved = read(
            &opened
                .source
                .save(workbook.presentation(), SaveOptions::default())
                .unwrap(),
        )
        .unwrap();
        let loaded = sheet_of_slide(&saved.slides[0]).unwrap();
        let filter = loaded.tables[0].filter.as_ref().unwrap();
        assert_eq!(filter.range.last_row, 3);
        assert!(loaded.is_row_hidden(1));
        assert!(!loaded.is_row_hidden(4));
        assert!(loaded.auto_filter.is_none());
        let loaded_id = saved.slides[0].id;
        let result = run_workbook_macro(
            &mut Document::new(saved),
            loaded_id,
            "Sub Run()\nDebug.Print ActiveSheet.FilterMode\nActiveSheet.ShowAllData\nDebug.Print Rows(2).Hidden\nEnd Sub",
            "Run",
            &[],
        ).unwrap();
        assert_eq!(result.immediate_output, ["True", "False"]);
    }

    #[test]
    fn vba_list_object_auto_filter_keeps_table_and_worksheet_filters_separate() {
        let opened = open(blank_file(Kind::Workbook).unwrap()).unwrap();
        let mut workbook = Document::new(opened.presentation);
        let sheet = workbook.presentation().slides[0].id;
        let source = r#"
Option Explicit
Sub Setup()
    Dim first As ListObject, second As ListObject
    Dim filter As AutoFilter, other As AutoFilter, field As Filter
    Range("C1:C4").Value2 = Application.Transpose(Array("Amount", 10, 20, 30))
    Range("E7:E10").Value2 = Application.Transpose(Array("Price", 1, 2, 3))
    Range("G14:G16").Value2 = Application.Transpose(Array("Units", 100, 200))
    Set first = ActiveSheet.ListObjects.Add(xlSrcRange, Range("C1:C4"), , xlYes)
    Set second = ActiveSheet.ListObjects.Add(xlSrcRange, Range("E7:E10"), , xlYes)
    Set filter = first.AutoFilter
    Set other = second.AutoFilter
    Debug.Print filter.Parent Is first, filter Is other, filter.Range.Address, filter.Filters.Count
    For Each field In filter.Filters
        Debug.Print field.On
    Next
    first.Range.AutoFilter Field:=1, Criteria1:=">15", VisibleDropDown:=False
    second.Range.AutoFilter Field:=1, Criteria1:=">1"
    Range("G14:G16").AutoFilter Field:=1, Criteria1:=">100"
    Set field = filter.Filters.Item(Index:=1)
    Debug.Print Rows(2).Hidden, Rows(8).Hidden, Rows(15).Hidden
    Debug.Print filter Is first.AutoFilter, field.On, field.Criteria1
    first.ListColumns.Add 1
    Debug.Print filter.Filters(2).Criteria1, Rows(2).Hidden
    first.ListColumns(1).Delete
    Debug.Print filter.Filters(1).Criteria1, Rows(2).Hidden
    Range("C2").Value2 = 25
    filter.ApplyFilter
    Debug.Print Rows(2).Hidden, filter.Filters(1).Criteria1, Rows(8).Hidden
    filter.ShowAllData
    Debug.Print filter.FilterMode, field.On, other.FilterMode, ActiveSheet.AutoFilter.FilterMode
    Debug.Print Rows(2).Hidden, Rows(8).Hidden, Rows(15).Hidden
    second.Unlist
    On Error Resume Next
    Debug.Print other.FilterMode
    Debug.Print Err.Number
End Sub
"#;
        let result = run_workbook_macro(&mut workbook, sheet, source, "Setup", &[]).unwrap();
        assert_eq!(result.immediate_output, [
            "True\tFalse\t$C$1:$C$4\t1",
            "False",
            "True\tTrue\tTrue",
            "True\tTrue\t>15",
            ">15\tTrue",
            ">15\tTrue",
            "False\t>15\tTrue",
            "False\tFalse\tTrue\tTrue",
            "False\tTrue\tTrue",
            "91",
        ]);
        let bytes = opened.source.save(workbook.presentation(), SaveOptions::default()).unwrap();
        let presentation = read(&bytes).unwrap();
        let loaded = sheet_of_slide(&presentation.slides[0]).unwrap();
        assert!(loaded.auto_filter.as_ref().is_some_and(|filter| !filter.columns.is_empty()));
        assert_eq!(loaded.tables.len(), 1);
        assert!(loaded.tables[0].filter.as_ref().is_none_or(|filter| filter.columns.is_empty()));
        let table_filter = loaded.tables[0].filter.as_ref().unwrap();
        assert!(!table_filter.button_visible(2));
        assert_eq!(table_filter.buttons.len(), 1);
        assert_eq!(workbook.undo_len(), 1);
        assert!(workbook.undo());
    }

    #[test]
    fn vba_auto_filter_button_visibility_round_trips_without_creating_criteria() {
        let opened = open(blank_file(Kind::Workbook).unwrap()).unwrap();
        let mut workbook = Document::new(opened.presentation);
        let sheet = workbook.presentation().slides[0].id;
        let source = r#"
Sub Configure()
    Range("C1:C3").Value2 = Application.Transpose(Array("Item", "Otis", "Leo"))
    Range("D1:D3").Value2 = Application.Transpose(Array("Amount", 1, 2))
    Range("C1:D3").AutoFilter Field:=1, Criteria1:="Otis", VisibleDropDown:=False
    Range("C1:D3").AutoFilter Field:=2, VisibleDropDown:=False
    Debug.Print ActiveSheet.AutoFilterMode, ActiveSheet.FilterMode, Rows(3).Hidden
    Debug.Print ActiveSheet.AutoFilter.Filters(2).On
End Sub
Sub Restore()
    Range("C1:D3").AutoFilter Field:=2, VisibleDropDown:=True
    Debug.Print ActiveSheet.AutoFilter.Filters(1).Criteria1, Rows(3).Hidden
End Sub
"#;
        let result = run_workbook_macro(&mut workbook, sheet, source, "Configure", &[]).unwrap();
        assert_eq!(result.immediate_output, ["True\tTrue\tTrue", "False"]);
        let bytes = opened.source.save(workbook.presentation(), SaveOptions::default()).unwrap();
        let loaded = open(bytes).unwrap();
        let mut workbook = Document::new(loaded.presentation);
        let sheet = workbook.presentation().slides[0].id;
        let before = sheet_of_slide(&workbook.presentation().slides[0]).unwrap().auto_filter.as_ref().unwrap();
        assert!(!before.button_visible(2) && !before.button_visible(3));
        assert_eq!(before.columns.len(), 1);
        let result = run_workbook_macro(&mut workbook, sheet, source, "Restore", &[]).unwrap();
        assert_eq!(result.immediate_output, ["=Otis\tTrue"]);
        let after = sheet_of_slide(&workbook.presentation().slides[0]).unwrap().auto_filter.as_ref().unwrap();
        assert!(!after.button_visible(2) && after.button_visible(3));
        assert!(workbook.undo());
        let restored = sheet_of_slide(&workbook.presentation().slides[0]).unwrap().auto_filter.as_ref().unwrap();
        assert!(!restored.button_visible(2) && !restored.button_visible(3));
    }

    #[test]
    fn vba_auto_filter_keeps_criteria_on_other_fields_and_round_trips() {
        let opened = open(blank_file(Kind::Workbook).unwrap()).unwrap();
        let mut workbook = Document::new(opened.presentation);
        let sheet = workbook.presentation().slides[0].id;
        let result = run_workbook_macro(&mut workbook, sheet, r#"
Sub Run()
    Dim op As Excel.XlAutoFilterOperator
    Range("A1") = "Amount": Range("B1") = "Color"
    Range("A2") = 5: Range("B2") = "Red"
    Range("A3") = 10: Range("B3") = "Blue"
    Range("A4") = 15: Range("B4") = "Green"
    Range("A5") = 20: Range("B5") = "Red"
    Range("A1:B5").AutoFilter
    Debug.Print ActiveSheet.AutoFilterMode, ActiveSheet.FilterMode
    op = xlAnd
    Range("A1:B5").AutoFilter Criteria2:="<20", Operator:=op, Criteria1:=">=10", Field:=1
    Debug.Print ActiveSheet.FilterMode, Rows(2).Hidden, Rows(3).Hidden, Rows(4).Hidden, Rows(5).Hidden
    Range("A1").AutoFilter Field:=2, Criteria1:=Array("Red", "Green"), Operator:=xlFilterValues
    Debug.Print Rows(3).Hidden, Rows(4).Hidden, Rows(5).Hidden
    ActiveSheet.ShowAllData
    Debug.Print ActiveSheet.AutoFilterMode, ActiveSheet.FilterMode, Rows(5).Hidden
    On Error Resume Next
    ActiveSheet.ShowAllData
    Debug.Print Err.Number
    Err.Clear
    ActiveSheet.AutoFilterMode = True
    Debug.Print Err.Number
    Err.Clear
    Range("A1:B5").AutoFilter Field:=3, Criteria1:="Red"
    Debug.Print Err.Number
    On Error GoTo 0
    ActiveSheet.AutoFilterMode = False
    Debug.Print ActiveSheet.AutoFilterMode, ActiveSheet.FilterMode
    Range("A1:B5").AutoFilter Field:=2, Criteria1:="Red"
End Sub
"#, "Run", &[]).unwrap();
        assert_eq!(
            result.immediate_output,
            [
                "True\tFalse",
                "True\tTrue\tFalse\tFalse\tTrue",
                "True\tFalse\tTrue",
                "True\tFalse\tFalse",
                "1004",
                "1004",
                "1004",
                "False\tFalse",
            ]
        );
        let bytes = opened
            .source
            .save(workbook.presentation(), SaveOptions::default())
            .unwrap();
        let saved = read(&bytes).unwrap();
        let saved_sheet = sheet_of_slide(&saved.slides[0]).unwrap();
        let saved_filter = saved_sheet.auto_filter.as_ref().unwrap();
        assert_eq!(saved_filter.columns[0].0, 1);
        assert_eq!(
            saved_sheet
                .filtered_rows
                .iter()
                .copied()
                .collect::<Vec<_>>(),
            [2, 3]
        );
        assert_eq!(workbook.undo_len(), 1);
        assert!(workbook.undo());
        assert!(
            sheet_of_slide(workbook.presentation().slide(sheet).unwrap())
                .unwrap()
                .auto_filter
                .is_none()
        );
    }
}
