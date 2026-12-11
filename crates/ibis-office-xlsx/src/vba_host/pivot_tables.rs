// SPDX-License-Identifier: AGPL-3.0-only

use std::{collections::BTreeMap, sync::Arc};

use ibis_doc_model::{
    CellRange, CellValue, Command, PivotAxis, PivotSource, PivotTable, ShapeId, ShapeKind, SheetCommand, SlideId,
};
use ibis_vba::{HostError, ObjectHandle, Value};

use super::{
    APPLICATION_OBJECT, MAX_CELL_WRITES, MAX_RANGE_OBJECTS, RangeObject, RangeView,
    WORKBOOK_OBJECT, WorksheetHost, XL_CREATOR_CODE, address_flag, excel_index, range_count,
};

pub(super) const GET_DATA_PARAMETERS: &[&str] = &[
    "datafield",
    "field1",
    "item1",
    "field2",
    "item2",
    "field3",
    "item3",
    "field4",
    "item4",
    "field5",
    "item5",
    "field6",
    "item6",
    "field7",
    "item7",
    "field8",
    "item8",
    "field9",
    "item9",
    "field10",
    "item10",
    "field11",
    "item11",
    "field12",
    "item12",
    "field13",
    "item13",
    "field14",
    "item14",
];

const BASE: u64 = 1 << 46;
const MAX_SOURCE_CELLS: u64 = 1_000_000;

#[derive(Clone, PartialEq, Eq, PartialOrd, Ord)]
pub(super) enum Object {
    Collection(SlideId),
    Caches,
    Layout(SlideId, ShapeId),
    Cache(usize),
    Table(SlideId, String),
    Fields(SlideId, String),
    Field(SlideId, String, usize),
    Items(SlideId, String, usize),
    Item(SlideId, String, usize, u32),
    DataFields(SlideId, String),
    DataField(SlideId, String, String),
}

impl Object {
    pub(super) fn class(&self) -> &'static str {
        match self {
            Self::Collection(_) => "PivotTables",
            Self::Caches => "PivotCaches",
            Self::Layout(..) => "PivotLayout",
            Self::Cache(_) => "PivotCache",
            Self::Table(_, _) => "PivotTable",
            Self::Fields(..) | Self::DataFields(..) => "PivotFields",
            Self::Field(..) | Self::DataField(..) => "PivotField",
            Self::Items(..) => "PivotItems",
            Self::Item(..) => "PivotItem",
        }
    }

    pub(super) fn is_collection(&self) -> bool {
        matches!(
            self,
            Self::Collection(_) | Self::Caches | Self::Fields(..) | Self::DataFields(..) | Self::Items(..)
        )
    }
}

#[derive(Default)]
pub(super) struct Objects {
    objects: Vec<Object>,
    handles: BTreeMap<Object, ObjectHandle>,
    caches: Vec<Option<WorksheetCache>>,
    attached: BTreeMap<(SlideId, String), usize>,
    imported_parts: BTreeMap<String, usize>,
}

#[derive(Clone)]
struct WorksheetCache {
    worksheet: SlideId,
    area: CellRange,
    name: Option<String>,
    pending: Option<String>,
}

impl Objects {
    pub(super) fn get(&self, handle: ObjectHandle) -> Option<&Object> {
        let index = usize::try_from(handle.0.checked_sub(BASE)?).ok()?;
        self.objects.get(index)
    }

    fn register(&mut self, object: Object) -> Result<Value, HostError> {
        if let Some(handle) = self.handles.get(&object) {
            return Ok(Value::Object(*handle));
        }
        if self.objects.len() >= MAX_RANGE_OBJECTS {
            return Err(HostError::new(28, "VBA PivotTable object limit exceeded"));
        }
        let handle = ObjectHandle(BASE + self.objects.len() as u64);
        self.objects.push(object.clone());
        self.handles.insert(object, handle);
        Ok(Value::Object(handle))
    }

    fn table(&mut self, sheet: SlideId, name: &str) -> Result<Value, HostError> {
        self.register(Object::Table(sheet, name.to_lowercase()))
    }
}

fn missing_table() -> HostError {
    HostError::new(1004, "PivotTable is unavailable")
}

impl WorksheetHost<'_> {
    pub(super) fn workbook_pivot_caches(
        &mut self,
        arguments: &[Value],
    ) -> Result<Option<Value>, HostError> {
        if !arguments.is_empty() {
            return Err(HostError::new(450, "PivotCaches takes no arguments"));
        }
        self.ranges.pivots.register(Object::Caches).map(Some)
    }

    fn sync_pivot_caches(&mut self) -> Result<(), HostError> {
        let presentation = self.staged.presentation();
        let mut discovered = Vec::new();
        let worksheets: Vec<_> = presentation.workbook.iter().flat_map(|book| &book.sheets)
            .filter_map(|entry| {
                let slide = entry.worksheet_id()?;
                let sheet = ibis_doc_model::sheet_calc::worksheet_by_id(presentation, slide)?;
                Some((slide, sheet.as_ref()))
            })
            .collect();
        for &(slide, worksheet) in &worksheets {
            for pivot in &worksheet.pivots {
                let key = (slide, pivot.name.to_lowercase());
                if self.ranges.pivots.attached.contains_key(&key) {
                    continue;
                }
                if discovered.len() == MAX_RANGE_OBJECTS {
                    return Err(HostError::new(28, "Too many worksheet PivotCaches"));
                }
                let source = ibis_formats::pivot_source_range(presentation, worksheet, pivot)
                    .and_then(|(source, area)| {
                        let &(slide, _) = worksheets.iter().find(|(_, sheet)| std::ptr::eq(*sheet, source))?;
                        Some(WorksheetCache {
                            worksheet: slide,
                            area,
                            name: pivot.source.name.clone(),
                            pending: pivot.pending_cache.clone(),
                        })
                    });
                let saved_or_pending = pivot
                    .cache_part
                    .clone()
                    .or_else(|| pivot.pending_cache.clone());
                discovered.push((key, saved_or_pending, source));
            }
        }
        for (key, part, source) in discovered {
            let objects = &mut self.ranges.pivots;
            let index = if let Some(index) = part
                .as_ref()
                .and_then(|part| objects.imported_parts.get(part))
                .copied()
            {
                index
            } else {
                let index = objects.caches.len();
                if index == MAX_RANGE_OBJECTS {
                    return Err(HostError::new(28, "Too many worksheet PivotCaches"));
                }
                objects.caches.push(source);
                if let Some(part) = part {
                    objects.imported_parts.insert(part, index);
                }
                index
            };
            objects.attached.insert(key, index);
        }
        Ok(())
    }

    fn report_cache(&mut self, sheet: SlideId, key: String) -> Result<Value, HostError> {
        self.sync_pivot_caches()?;
        let index = *self
            .ranges
            .pivots
            .attached
            .get(&(sheet, key))
            .ok_or_else(missing_table)?;
        self.ranges.pivots.register(Object::Cache(index))
    }

    fn cache_source(&self, index: usize) -> Result<&WorksheetCache, HostError> {
        self.ranges
            .pivots
            .caches
            .get(index)
            .and_then(Option::as_ref)
            .ok_or_else(|| HostError::new(1004, "This PivotCache has no local worksheet source"))
    }

    fn cache_reference(
        &self,
        value: &Value,
        source: bool,
    ) -> Result<(SlideId, CellRange, Option<String>), HostError> {
        let invalid = || {
            HostError::new(
                1004,
                "PivotTable requires one contiguous area in this workbook",
            )
        };
        let start_sheet = self.active_worksheet;
        let (sheet, areas, name) = match value {
            Value::Object(handle) => {
                let range = self.range(*handle)?;
                (range.worksheet, range.areas.to_vec(), None)
            }
            Value::Text(text) => {
                if source {
                    let presentation = self.staged.presentation();
                    for slide in &presentation.slides {
                        if let Some(table) = ibis_doc_model::sheet_calc::sheet_of_slide(slide)
                            .and_then(|sheet| {
                                sheet
                                    .tables
                                    .iter()
                                    .find(|table| table.name.eq_ignore_ascii_case(text))
                            })
                        {
                            let mut area = table.range;
                            area.last_row = area.last_row.saturating_sub(table.totals_rows);
                            return Ok((slide.id, area, Some(table.name.clone())));
                        }
                    }
                }
                if let Some((sheet, areas)) = self.defined_range_on(start_sheet, text)? {
                    let name = self
                        .staged
                        .presentation()
                        .workbook
                        .as_ref()
                        .and_then(|book| {
                            book.names
                                .iter()
                                .find(|name| name.name.eq_ignore_ascii_case(text))
                                .map(|name| name.name.clone())
                        });
                    (sheet, areas, source.then_some(name).flatten())
                } else {
                    use ibis_calc::formula::{Expr, parse, r1c1_reference_to_a1};
                    let source = text.trim().trim_start_matches('=');
                    let a1 = r1c1_reference_to_a1(source, None);
                    let expr = parse(a1.as_deref().unwrap_or(source)).map_err(|_| invalid())?;
                    let Expr::Ref(reference) = expr else {
                        return Err(invalid());
                    };
                    let (sheet, area) = self
                        .local_reference_area(start_sheet, reference)
                        .ok_or_else(invalid)?;
                    (sheet, vec![area], None)
                }
            }
            Value::Missing => return Err(HostError::new(449, "PivotTable requires a range")),
            _ => return Err(HostError::new(13, "Invalid PivotTable range")),
        };
        let [area] = areas.as_slice() else {
            return Err(invalid());
        };
        Ok((sheet, *area, name))
    }

    fn pivot_cache_member(
        &mut self,
        object: Object,
        name: &str,
        arguments: &[Value],
    ) -> Result<Option<Value>, HostError> {
        if object == Object::Caches {
            self.sync_pivot_caches()?;
        }
        let value = match (object, name, arguments) {
            (_, "parent", []) => Value::Object(WORKBOOK_OBJECT),
            (_, "application", []) => Value::Object(APPLICATION_OBJECT),
            (_, "creator", []) => Value::Long(XL_CREATOR_CODE),
            (Object::Caches, "count", []) => Value::Long(self.ranges.pivots.caches.len() as i32),
            (Object::Caches, "item", [] | [Value::Missing]) => {
                return Err(HostError::new(449, "PivotCaches.Item requires Index"));
            }
            (Object::Caches, "item", [value]) => {
                let index = excel_index(value, u32::MAX)? as usize;
                if index >= self.ranges.pivots.caches.len() {
                    return Err(HostError::new(9, "PivotCache index is out of range"));
                }
                self.ranges.pivots.register(Object::Cache(index))?
            }
            (Object::Cache(index), "index", []) => Value::Long(index as i32 + 1),
            (Object::Cache(index), "sourcetype", []) => {
                self.cache_source(index)?;
                Value::Long(1)
            }
            (Object::Cache(index), "sourcedata", []) => {
                let source = self.cache_source(index)?;
                match &source.name {
                    Some(name) => Value::Text(name.clone()),
                    None => {
                        let sheet = self
                            .staged
                            .presentation()
                            .slide(source.worksheet)
                            .and_then(|slide| slide.name.as_deref())
                            .ok_or_else(missing_table)?;
                        let area = source.area;
                        Value::Text(format!(
                            "{}!R{}C{}:R{}C{}",
                            ibis_formats::quote_sheet(sheet),
                            area.first_row + 1,
                            area.first_column + 1,
                            area.last_row + 1,
                            area.last_column + 1
                        ))
                    }
                }
            }
            (Object::Caches, "create" | "add", arguments) => {
                if arguments.len() > if name == "add" { 2 } else { 3 } {
                    return Err(HostError::new(450, "Wrong number of PivotCaches arguments"));
                }
                if required_long(arguments.first())? != 1 {
                    return Err(HostError::new(
                        1004,
                        "PivotCaches requires a worksheet source (xlDatabase)",
                    ));
                }
                check_version(arguments.get(2))?;
                let (worksheet, area, name) =
                    self.cache_reference(arguments.get(1).unwrap_or(&Value::Missing), true)?;
                self.validate_pivot_source(area)?;
                let index = self.ranges.pivots.caches.len();
                let result = self.ranges.pivots.register(Object::Cache(index))?;
                self.ranges.pivots.caches.push(Some(WorksheetCache {
                    worksheet,
                    area,
                    name,
                    pending: Some(uuid::Uuid::new_v4().to_string()),
                }));
                result
            }
            (Object::Cache(index), "createpivottable", arguments) => {
                return self.create_pivot_table(index, arguments).map(Some);
            }
            _ => return unrecognized(name, &["sourcetype"]),
        };
        Ok(Some(value))
    }

    fn validate_pivot_source(&self, area: CellRange) -> Result<(), HostError> {
        if area.first_row == area.last_row {
            return Err(HostError::new(
                1004,
                "PivotTable source requires data and column headers",
            ));
        }
        if range_count(area) > MAX_SOURCE_CELLS.saturating_sub(self.pivot_source_cells) {
            return Err(HostError::new(28, "VBA PivotTable source limit exceeded"));
        }
        Ok(())
    }

    fn create_pivot_table(
        &mut self,
        cache: usize,
        arguments: &[Value],
    ) -> Result<Value, HostError> {
        if arguments.len() > 4 {
            return Err(HostError::new(
                450,
                "Wrong number of CreatePivotTable arguments",
            ));
        }
        check_version(arguments.get(3))?;
        if let Some(value) = arguments.get(2).filter(|value| **value != Value::Missing) {
            if !matches!(value, Value::Boolean(_)) {
                return Err(HostError::new(
                    13,
                    "CreatePivotTable ReadData requires a Boolean",
                ));
            }
        }
        let (sheet, destination, _) =
            self.cache_reference(arguments.first().unwrap_or(&Value::Missing), false)?;
        let mut source = self.cache_source(cache)?.clone();
        if let Some(name) = source.name.as_ref()
            && let Ok((worksheet, area, _)) = self.cache_reference(&Value::Text(name.clone()), true)
        {
            source.worksheet = worksheet;
            source.area = area;
        }
        self.validate_pivot_source(source.area)?;
        let presentation = self.staged.presentation();
        let exists = |name: &str| {
            presentation
                .slides
                .iter()
                .filter_map(ibis_doc_model::sheet_calc::sheet_of_slide)
                .flat_map(|sheet| &sheet.pivots)
                .any(|pivot| pivot.name.eq_ignore_ascii_case(name))
        };
        let name = match arguments.get(1) {
            Some(Value::Text(name)) if !name.is_empty() && !exists(name) => name.clone(),
            Some(Value::Text(name)) if !name.is_empty() => {
                return Err(HostError::new(1004, "PivotTable name already exists"));
            }
            None | Some(Value::Empty | Value::Missing | Value::Text(_)) => (1..)
                .map(|i| format!("PivotTable{i}"))
                .find(|name| !exists(name))
                .ok_or_else(missing_table)?,
            _ => {
                return Err(HostError::new(
                    13,
                    "CreatePivotTable TableName requires text",
                ));
            }
        };
        let data = ibis_doc_model::pivot::source_data(self.sheet(source.worksheet)?, source.area);
        let mut headings = std::collections::BTreeSet::new();
        if data
            .headings
            .iter()
            .any(|heading| heading.trim().is_empty() || !headings.insert(heading.to_lowercase()))
        {
            return Err(HostError::new(
                1004,
                "PivotTable source has invalid column headers",
            ));
        }
        self.pivot_source_cells += range_count(source.area);
        let sheet_name = presentation
            .slide(source.worksheet)
            .and_then(|slide| slide.name.clone())
            .ok_or_else(missing_table)?;
        let mut pivot = PivotTable::new(
            &name,
            PivotSource {
                range: Some(source.area),
                sheet: Some(sheet_name),
                name: source.name,
            },
            &data,
            destination.first_row,
            destination.first_column,
        );
        pivot.pending_cache = source.pending;
        let index = self.sheet(sheet)?.pivots.len();
        let object = Object::Table(sheet, name.to_lowercase());
        if !self.ranges.pivots.handles.contains_key(&object)
            && self.ranges.pivots.objects.len() >= MAX_RANGE_OBJECTS
        {
            return Err(HostError::new(28, "VBA PivotTable object limit exceeded"));
        }
        self.rebuild_pivot_table(sheet, index, Some(pivot))?;
        self.ranges
            .pivots
            .attached
            .insert((sheet, name.to_lowercase()), cache);
        self.ranges.pivots.register(object)
    }

    pub(super) fn worksheet_pivot_tables(
        &mut self,
        sheet: SlideId,
        arguments: &[Value],
    ) -> Result<Option<Value>, HostError> {
        if matches!(arguments, [] | [Value::Missing]) {
            self.ranges
                .pivots
                .register(Object::Collection(sheet))
                .map(Some)
        } else {
            self.pivot_member(Object::Collection(sheet), "item", arguments)
        }
    }

    pub(super) fn enumerate_pivot(
        &mut self,
        object: Object,
    ) -> Result<Option<Vec<Value>>, HostError> {
        match object {
            Object::Items(sheet, key, field) => {
                let (_, pivot) = self.table(sheet, &key)?;
                let items: Vec<_> = pivot_item_indices(pivot, field)?
                    .take(MAX_RANGE_OBJECTS + 1)
                    .collect();
                if items.len() > MAX_RANGE_OBJECTS {
                    return Err(HostError::new(28, "Too many PivotItems to enumerate"));
                }
                items
                    .into_iter()
                    .map(|shared| {
                        self.ranges
                            .pivots
                            .register(Object::Item(sheet, key.clone(), field, shared))
                    })
                    .collect::<Result<Vec<_>, _>>()
                    .map(Some)
            }
            Object::Caches => {
                self.sync_pivot_caches()?;
                (0..self.ranges.pivots.caches.len())
                    .map(|index| self.ranges.pivots.register(Object::Cache(index)))
                    .collect::<Result<Vec<_>, _>>()
                    .map(Some)
            }
            Object::Collection(sheet) => self.enumerate_pivot_tables(sheet).map(Some),
            Object::Fields(sheet, key) => {
                let count = self.table(sheet, &key)?.1.fields.len();
                if count > MAX_RANGE_OBJECTS {
                    return Err(HostError::new(28, "Too many PivotFields to enumerate"));
                }
                (0..count)
                    .map(|field| {
                        self.ranges
                            .pivots
                            .register(Object::Field(sheet, key.clone(), field))
                    })
                    .collect::<Result<Vec<_>, _>>()
                    .map(Some)
            }
            Object::DataFields(sheet, key) => {
                let fields = &self.table(sheet, &key)?.1.data_fields;
                if fields.len() > MAX_RANGE_OBJECTS {
                    return Err(HostError::new(28, "Too many data fields to enumerate"));
                }
                let captions: Vec<_> = fields
                    .iter()
                    .map(|field| field.name.to_lowercase())
                    .collect();
                captions
                    .into_iter()
                    .map(|caption| {
                        self.ranges
                            .pivots
                            .register(Object::DataField(sheet, key.clone(), caption))
                    })
                    .collect::<Result<Vec<_>, _>>()
                    .map(Some)
            }
            _ => Ok(None),
        }
    }

    fn table(&self, sheet: SlideId, key: &str) -> Result<(usize, &PivotTable), HostError> {
        self.sheet(sheet)?
            .pivots
            .iter()
            .enumerate()
            .find(|(_, pivot)| pivot.name.to_lowercase() == key)
            .ok_or_else(missing_table)
    }

    fn enumerate_pivot_tables(&mut self, sheet: SlideId) -> Result<Vec<Value>, HostError> {
        let pivots = &self.sheet(sheet)?.pivots;
        if pivots.len() > MAX_RANGE_OBJECTS {
            return Err(HostError::new(28, "Too many PivotTables to enumerate"));
        }
        let names: Vec<_> = pivots.iter().map(|pivot| pivot.name.clone()).collect();
        names
            .iter()
            .map(|name| self.ranges.pivots.table(sheet, name))
            .collect()
    }

    pub(super) fn range_pivot_table(&mut self, range: &RangeObject) -> Result<Value, HostError> {
        let top_left = range.areas.first().ok_or_else(missing_table)?;
        let contains = |area: CellRange| {
            (area.first_row..=area.last_row).contains(&top_left.first_row)
                && (area.first_column..=area.last_column).contains(&top_left.first_column)
        };
        let name = self
            .sheet(range.worksheet)?
            .pivots
            .iter()
            .find(|pivot| {
                contains(pivot.location)
                    || crate::pivot_protect::page_block(pivot).is_some_and(contains)
            })
            .ok_or_else(missing_table)?
            .name
            .clone();
        self.ranges.pivots.table(range.worksheet, &name)
    }

    pub(super) fn chart_pivot_layout(&mut self, sheet: SlideId, shape: ShapeId) -> Result<Value, HostError> {
        let chart = self.drawing_slide(sheet)?.shape(shape).and_then(|shape| match &shape.kind {
            ShapeKind::Chart(chart) => Some(chart),
            _ => None,
        }).ok_or_else(missing_table)?;
        if !chart.is_pivot_chart() {
            return Ok(Value::Nothing);
        }
        self.ranges.pivots.register(Object::Layout(sheet, shape))
    }

    fn pivot_layout_member(
        &mut self,
        chart_sheet: SlideId,
        shape: ShapeId,
        name: &str,
        arguments: &[Value],
    ) -> Result<Option<Value>, HostError> {
        let source = self.drawing_slide(chart_sheet)?.shape(shape).and_then(|shape| match &shape.kind {
            ShapeKind::Chart(chart) => chart.pivot_source.as_deref(),
            _ => None,
        }).ok_or_else(missing_table)?;
        let value = match (name, arguments) {
            ("parent", []) => self.shape_chart(chart_sheet, shape)?,
            ("application", []) => Value::Object(APPLICATION_OBJECT),
            ("creator", []) => Value::Long(XL_CREATOR_CODE),
            ("pivottable", []) | ("pivotfields", _) => {
                let presentation = self.staged.presentation();
                let workbook = presentation.workbook.as_ref().ok_or_else(missing_table)?;
                let mut matches = workbook.sheets.iter().filter_map(|tab| {
                    let sheet_id = tab.slide.or_else(|| tab.hidden.as_ref()?.detached_slide)?;
                    let sheet = ibis_doc_model::sheet_calc::worksheet_by_id(presentation, sheet_id)?;
                    let pivot = sheet.pivots.iter().find(|pivot| {
                        ibis_doc_model::pivot::pivot_source_matches(Some(source), Some(&tab.name), &pivot.name)
                    })?;
                    Some((sheet_id, &pivot.name))
                });
                let direct = matches.clone().find(|(sheet, _)| *sheet == chart_sheet);
                let (sheet, report) = direct.or_else(|| {
                    let first = matches.next()?;
                    matches.next().is_none().then_some(first)
                }).ok_or_else(missing_table)?;
                let key = report.to_lowercase();
                if name == "pivottable" {
                    self.ranges.pivots.table(sheet, &key)?
                } else if matches!(arguments, [] | [Value::Missing]) {
                    self.ranges.pivots.register(Object::Fields(sheet, key))?
                } else {
                    return self.pivot_fields_member(sheet, key, "item", arguments);
                }
            }
            _ => return unrecognized(name, &["parent", "application", "creator", "pivottable"]),
        };
        Ok(Some(value))
    }

    pub(super) fn pivot_member(
        &mut self,
        object: Object,
        name: &str,
        arguments: &[Value],
    ) -> Result<Option<Value>, HostError> {
        match object {
            Object::Layout(sheet, shape) => {
                return self.pivot_layout_member(sheet, shape, name, arguments);
            }
            Object::Caches | Object::Cache(_) => {
                return self.pivot_cache_member(object, name, arguments);
            }
            Object::Fields(sheet, key) => {
                return self.pivot_fields_member(sheet, key, name, arguments);
            }
            Object::DataFields(sheet, key) => {
                return self.data_fields_member(sheet, key, name, arguments);
            }
            Object::DataField(sheet, key, caption) => {
                return self.data_field_member(sheet, &key, &caption, name, arguments);
            }
            Object::Field(sheet, key, field) => {
                return self.pivot_field_member(sheet, &key, field, name, arguments);
            }
            Object::Items(sheet, key, field) => {
                return self.pivot_items_member(sheet, &key, field, name, arguments);
            }
            Object::Item(sheet, key, field, shared) => {
                return self.pivot_item_member(sheet, &key, field, shared, name, arguments);
            }
            _ => {}
        }
        let sheet = match &object {
            Object::Collection(sheet) | Object::Table(sheet, _) => *sheet,
            _ => unreachable!(),
        };
        let pivots = &self.sheet(sheet)?.pivots;
        let value = match (name, arguments) {
            ("parent", []) => Value::Object(self.worksheet_object(sheet)),
            ("application", []) => Value::Object(APPLICATION_OBJECT),
            ("creator", []) => Value::Long(XL_CREATOR_CODE),
            _ => match object {
                Object::Collection(_) => match (name, arguments) {
                    ("count", []) => Value::Long(pivots.len() as i32),
                    ("item", [] | [Value::Missing]) => {
                        return Err(HostError::new(449, "PivotTables.Item requires Index"));
                    }
                    ("item", [index]) => {
                        let pivot = match index {
                            Value::Text(name) => {
                                let name = name.to_lowercase();
                                pivots
                                    .iter()
                                    .find(|pivot| pivot.name.to_lowercase() == name)
                            }
                            index => pivots.get(excel_index(index, i32::MAX as u32)? as usize),
                        }
                        .ok_or_else(missing_table)?;
                        let name = pivot.name.clone();
                        self.ranges.pivots.table(sheet, &name)?
                    }
                    _ => return unrecognized(name, &["count", "item"]),
                },
                Object::Table(_, key) => {
                    let (index, pivot) = self.table(sheet, &key)?;
                    match (name, arguments) {
                        ("name", []) => Value::Text(pivot.name.clone()),
                        ("pivotcache", []) => self.report_cache(sheet, key)?,
                        ("pivotfields", [] | [Value::Missing]) => {
                            self.ranges.pivots.register(Object::Fields(sheet, key))?
                        }
                        ("pivotfields", arguments) => {
                            return self.pivot_fields_member(sheet, key, "item", arguments);
                        }
                        ("datafields", [] | [Value::Missing]) => self
                            .ranges
                            .pivots
                            .register(Object::DataFields(sheet, key))?,
                        ("datafields", arguments) => {
                            return self.data_fields_member(sheet, key, "item", arguments);
                        }
                        ("adddatafield", arguments) => {
                            self.add_pivot_data_field(sheet, key, arguments)?
                        }
                        ("getpivotdata", arguments) => {
                            let (row, column) =
                                self.get_pivot_data_address(sheet, pivot, arguments)?;
                            let area = super::corners(row, column, row, column);
                            return self.register_range(sheet, Arc::from([area]), RangeView::Cells);
                        }
                        ("refreshtable", []) => {
                            self.rebuild_pivot_table(sheet, index, None)?;
                            Value::Boolean(true)
                        }
                        ("tablerange1" | "tablerange2" | "databodyrange", []) => {
                            let mut area = pivot.location;
                            match name {
                                "tablerange2" => {
                                    if let Some(filters) = crate::pivot_protect::page_block(pivot) {
                                        area.first_row = filters.first_row;
                                        area.last_column =
                                            area.last_column.max(filters.last_column);
                                    }
                                }
                                "databodyrange" => {
                                    area.first_row += pivot.first_data_row;
                                    area.first_column += pivot.first_data_col;
                                    if area.first_row > area.last_row
                                        || area.first_column > area.last_column
                                    {
                                        return Ok(Some(Value::Nothing));
                                    }
                                }
                                _ => {}
                            }
                            return self.register_range(sheet, Arc::from([area]), RangeView::Cells);
                        }
                        _ => {
                            return unrecognized(
                                name,
                                &[
                                    "name",
                                    "pivotfields",
                                    "datafields",
                                    "refreshtable",
                                    "tablerange1",
                                    "tablerange2",
                                    "databodyrange",
                                ],
                            );
                        }
                    }
                }
                _ => unreachable!(),
            },
        };
        Ok(Some(value))
    }

    fn add_pivot_data_field(
        &mut self,
        sheet: SlideId,
        key: String,
        arguments: &[Value],
    ) -> Result<Value, HostError> {
        if arguments.len() > 3 {
            return Err(HostError::new(
                450,
                "Wrong number of AddDataField arguments",
            ));
        }
        let Some(field) = arguments.first() else {
            return Err(HostError::new(449, "AddDataField requires Field"));
        };
        let Value::Object(handle) = field else {
            return Err(HostError::new(
                if matches!(field, Value::Missing) {
                    449
                } else {
                    424
                },
                "AddDataField requires a PivotField",
            ));
        };
        let Some(Object::Field(owner, report, field)) = self.ranges.pivots.get(*handle) else {
            return Err(HostError::new(
                1004,
                "AddDataField requires a source PivotField",
            ));
        };
        if *owner != sheet || *report != key {
            return Err(missing_field());
        }
        let field = *field;
        let (index, pivot) = self.table(sheet, &key)?;
        let source = pivot.fields.get(field).ok_or_else(missing_field)?;
        let caption = match arguments.get(1) {
            None | Some(Value::Missing) => String::new(),
            Some(Value::Text(caption)) => caption.clone(),
            Some(Value::Empty) => String::new(),
            Some(Value::Null) => return Err(HostError::new(94, "Invalid use of Null")),
            Some(Value::Boolean(value)) => if *value { "True" } else { "False" }.into(),
            Some(value) => value
                .worksheet_number()
                .ok_or_else(|| HostError::new(13, "Invalid PivotField caption"))?
                .to_string(),
        };
        let function = match arguments.get(2) {
            None | Some(Value::Missing) => {
                use ibis_doc_model::CellValue;
                if source
                    .shared
                    .iter()
                    .any(|value| !matches!(value, CellValue::Number(_) | CellValue::Empty))
                {
                    "count"
                } else {
                    "sum"
                }
            }
            Some(value) => data_function(value.clone())?,
        };
        let mut replacement = pivot.clone();
        replacement.add_data_field(field, &caption, function);
        let caption = replacement.data_fields.last().unwrap().name.to_lowercase();
        if pivot
            .data_fields
            .iter()
            .any(|field| field.name.to_lowercase() == caption)
            || (0..pivot.fields.len())
                .any(|index| pivot_field_name(pivot, index).to_lowercase() == caption)
        {
            return Err(HostError::new(1004, "PivotTable field name already exists"));
        }
        let object = Object::DataField(sheet, key, caption);
        if !self.ranges.pivots.handles.contains_key(&object)
            && self.ranges.pivots.objects.len() >= MAX_RANGE_OBJECTS
        {
            return Err(HostError::new(28, "VBA PivotTable object limit exceeded"));
        }
        self.rebuild_pivot_table(sheet, index, Some(replacement))?;
        self.ranges.pivots.register(object)
    }

    fn data_fields_member(
        &mut self,
        sheet: SlideId,
        key: String,
        name: &str,
        arguments: &[Value],
    ) -> Result<Option<Value>, HostError> {
        let fields = &self.table(sheet, &key)?.1.data_fields;
        let value = match (name, arguments) {
            ("count", []) => Value::Long(fields.len() as i32),
            ("parent", []) => self.ranges.pivots.register(Object::Table(sheet, key))?,
            ("application", []) => Value::Object(APPLICATION_OBJECT),
            ("creator", []) => Value::Long(XL_CREATOR_CODE),
            ("item", [] | [Value::Missing]) => {
                return Err(HostError::new(449, "DataFields.Item requires Index"));
            }
            ("item", [index]) => {
                let field = match index {
                    Value::Text(caption) => {
                        let caption = caption.to_lowercase();
                        fields
                            .iter()
                            .find(|field| field.name.to_lowercase() == caption)
                    }
                    index => fields.get(excel_index(index, i32::MAX as u32)? as usize),
                }
                .ok_or_else(missing_field)?;
                self.ranges.pivots.register(Object::DataField(
                    sheet,
                    key,
                    field.name.to_lowercase(),
                ))?
            }
            _ => return unrecognized(name, &["count", "item"]),
        };
        Ok(Some(value))
    }

    fn data_field_member(
        &mut self,
        sheet: SlideId,
        key: &str,
        caption: &str,
        name: &str,
        arguments: &[Value],
    ) -> Result<Option<Value>, HostError> {
        let (_, pivot) = self.table(sheet, key)?;
        let (index, field) = pivot
            .data_fields
            .iter()
            .enumerate()
            .find(|(_, field)| field.name.to_lowercase() == caption)
            .ok_or_else(missing_field)?;
        let value = match (name, arguments) {
            ("name" | "caption", []) => Value::Text(field.name.clone()),
            ("sourcename", []) => Value::Text(
                pivot
                    .fields
                    .get(field.field as usize)
                    .ok_or_else(missing_field)?
                    .name
                    .clone(),
            ),
            ("orientation", []) => Value::Long(4),
            ("position", []) => Value::Long(index as i32 + 1),
            ("function", []) => Value::Long(
                DATA_FUNCTIONS
                    .iter()
                    .find(|(_, name)| *name == field.function)
                    .map_or(1000, |(number, _)| *number),
            ),
            ("parent", []) => self
                .ranges
                .pivots
                .register(Object::Table(sheet, key.to_owned()))?,
            ("application", []) => Value::Object(APPLICATION_OBJECT),
            ("creator", []) => Value::Long(XL_CREATOR_CODE),
            _ => {
                return unrecognized(
                    name,
                    &[
                        "name",
                        "caption",
                        "sourcename",
                        "orientation",
                        "position",
                        "function",
                    ],
                );
            }
        };
        Ok(Some(value))
    }

    fn get_pivot_data_address(
        &self,
        slide: SlideId,
        pivot: &PivotTable,
        arguments: &[Value],
    ) -> Result<(u32, u32), HostError> {
        let (data_field, filters) = arguments.split_first().unwrap_or((&Value::Missing, &[]));
        if filters.len() > GET_DATA_PARAMETERS.len() - 1 {
            return Err(HostError::new(450, "Too many GetPivotData arguments"));
        }
        let field = match data_field {
            Value::Missing => "",
            Value::Text(name) => name.as_str(),
            _ => return Err(HostError::new(13, "GetPivotData DataField requires text")),
        };
        let mut pairs = Vec::new();
        for pair in filters.chunks(2) {
            match pair {
                [Value::Missing] | [Value::Missing, Value::Missing] => {}
                [Value::Text(name), Value::Text(item)] => pairs.push((name.as_str(), item.clone())),
                [Value::Text(name), Value::Boolean(item)] => {
                    pairs.push((name.as_str(), if *item { "TRUE" } else { "FALSE" }.into()));
                }
                [Value::Text(name), item] if item.worksheet_number().is_some() => {
                    pairs.push((name.as_str(), item.worksheet_number().unwrap().to_string()));
                }
                _ => {
                    return Err(HostError::new(
                        1004,
                        "GetPivotData requires complete field and item pairs",
                    ));
                }
            }
        }
        let pairs: Vec<_> = pairs
            .iter()
            .map(|(name, item)| (*name, item.as_str()))
            .collect();
        pivot
            .get_pivot_data_address(self.sheet(slide)?, field, &pairs)
            .ok_or_else(|| HostError::new(1004, "GetPivotData found no matching data cell"))
    }

    fn pivot_fields_member(
        &mut self,
        sheet: SlideId,
        key: String,
        name: &str,
        arguments: &[Value],
    ) -> Result<Option<Value>, HostError> {
        let pivot = self.table(sheet, &key)?.1;
        let value = match (name, arguments) {
            ("count", []) => Value::Long(pivot.fields.len() as i32),
            ("parent", []) => self.ranges.pivots.register(Object::Table(sheet, key))?,
            ("application", []) => Value::Object(APPLICATION_OBJECT),
            ("creator", []) => Value::Long(XL_CREATOR_CODE),
            ("item", [] | [Value::Missing]) => {
                return Err(HostError::new(449, "PivotFields.Item requires Index"));
            }
            ("item", [index]) => {
                let field = match index {
                    Value::Text(name) => {
                        let name = name.to_lowercase();
                        (0..pivot.fields.len())
                            .find(|&index| pivot_field_name(pivot, index).to_lowercase() == name)
                            .ok_or_else(missing_field)?
                    }
                    index => excel_index(index, i32::MAX as u32)? as usize,
                };
                if field >= pivot.fields.len() {
                    return Err(missing_field());
                }
                self.ranges
                    .pivots
                    .register(Object::Field(sheet, key, field))?
            }
            _ => return unrecognized(name, &["count", "item"]),
        };
        Ok(Some(value))
    }

    fn pivot_field_member(
        &mut self,
        sheet: SlideId,
        key: &str,
        index: usize,
        name: &str,
        arguments: &[Value],
    ) -> Result<Option<Value>, HostError> {
        let pivot = self.table(sheet, key)?.1;
        let field = pivot.fields.get(index).ok_or_else(missing_field)?;
        let value = match (name, arguments) {
            ("name" | "caption", []) => Value::Text(pivot_field_name(pivot, index).to_string()),
            ("sourcename", []) => Value::Text(field.name.clone()),
            ("orientation", []) => Value::Long(match pivot.place_of(index).map(|(axis, _)| axis) {
                None => 0,
                Some(PivotAxis::Row) => 1,
                Some(PivotAxis::Column) => 2,
                Some(PivotAxis::Page) => 3,
                Some(PivotAxis::Values) => 4,
            }),
            ("position", []) => {
                Value::Long(pivot.place_of(index).ok_or_else(missing_field)?.1 as i32 + 1)
            }
            ("showdetail", []) => {
                check_detail_field(pivot, index)?;
                Value::Boolean(
                    !field
                        .items
                        .iter()
                        .any(|item| item.kind.is_none() && item.collapsed),
                )
            }
            ("pivotitems", [] | [Value::Missing]) => {
                self.ranges.pivots.register(Object::Items(sheet, key.to_owned(), index))?
            }
            ("pivotitems", arguments) => {
                return self.pivot_items_member(sheet, key, index, "item", arguments);
            }
            ("parent", []) => self
                .ranges
                .pivots
                .register(Object::Table(sheet, key.to_string()))?,
            ("application", []) => Value::Object(APPLICATION_OBJECT),
            ("creator", []) => Value::Long(XL_CREATOR_CODE),
            _ => {
                return unrecognized(
                    name,
                    &[
                        "name",
                        "caption",
                        "sourcename",
                        "orientation",
                        "position",
                        "showdetail",
                        "pivotitems",
                    ],
                );
            }
        };
        Ok(Some(value))
    }

    pub(super) fn set_pivot_member(
        &mut self,
        object: Object,
        name: &str,
        arguments: &[Value],
        value: Value,
    ) -> Result<(), HostError> {
        if let Object::Item(sheet, key, field, shared) = &object {
            return self.set_pivot_item(*sheet, key, (*field, *shared), name, arguments, value);
        }
        let Object::Field(sheet, key, field) = object else {
            return Err(HostError::new(
                438,
                "PivotTable property is read-only or unsupported",
            ));
        };
        if !matches!(name, "orientation" | "position" | "showdetail") {
            return Err(HostError::new(
                438,
                "PivotField property is read-only or unsupported",
            ));
        }
        if !arguments.is_empty() {
            return Err(HostError::new(450, "Wrong number of PivotField arguments"));
        }
        let (index, pivot) = self.table(sheet, &key)?;
        if field >= pivot.fields.len() {
            return Err(missing_field());
        }
        if name == "showdetail" {
            check_detail_field(pivot, field)?;
            let collapsed = !address_flag(Some(&value), false)?;
            if pivot.fields[field]
                .items
                .iter()
                .all(|item| item.kind.is_some() || item.collapsed == collapsed)
            {
                return Ok(());
            }
            let mut replacement = pivot.clone();
            replacement.set_field_collapsed(field, collapsed);
            return self.rebuild_pivot_table(sheet, index, Some(replacement));
        }
        let place = pivot.place_of(field);
        let (axis, position) = if name == "orientation" {
            let orientation = value
                .into_long()
                .map_err(|(number, message)| HostError::new(number, message))?;
            let axis = match orientation {
                0 => None,
                1 => Some(PivotAxis::Row),
                2 => Some(PivotAxis::Column),
                3 => Some(PivotAxis::Page),
                4 => Some(PivotAxis::Values),
                _ => return Err(HostError::new(1004, "Invalid PivotField orientation")),
            };
            if place.map(|(axis, _)| axis) == axis {
                return Ok(());
            }
            (axis, usize::MAX)
        } else {
            let (axis, current) = place.ok_or_else(missing_field)?;
            let position = excel_index(&value, i32::MAX as u32)? as usize;
            if position == current {
                return Ok(());
            }
            (Some(axis), position)
        };
        let mut replacement = pivot.clone();
        replacement.place(field, axis, position);
        self.rebuild_pivot_table(sheet, index, Some(replacement))
    }

    fn pivot_items_member(
        &mut self,
        sheet: SlideId,
        key: &str,
        field: usize,
        member: &str,
        arguments: &[Value],
    ) -> Result<Option<Value>, HostError> {
        let value = match (member, arguments) {
            ("count", []) => {
                Value::Long(pivot_item_indices(self.table(sheet, key)?.1, field)?.count() as i32)
            }
            ("item", [] | [Value::Missing]) => {
                return Err(HostError::new(449, "PivotItems.Item requires Index"));
            }
            ("item", [index]) => {
                let shared = {
                    let pivot = self.table(sheet, key)?.1;
                    let mut items = pivot_item_indices(pivot, field)?;
                    match index {
                        Value::Text(name) => {
                            let name = name.to_lowercase();
                            items.find(|&shared| {
                                pivot_item_name(pivot, field, shared).to_lowercase() == name
                            })
                        }
                        index => items.nth(excel_index(index, i32::MAX as u32)? as usize),
                    }
                }
                .ok_or_else(missing_pivot_item)?;
                self.ranges
                    .pivots
                    .register(Object::Item(sheet, key.to_owned(), field, shared))?
            }
            ("parent", []) => {
                self.ranges
                    .pivots
                    .register(Object::Field(sheet, key.to_owned(), field))?
            }
            ("application", []) => Value::Object(APPLICATION_OBJECT),
            ("creator", []) => Value::Long(XL_CREATOR_CODE),
            _ => {
                return unrecognized(
                    member,
                    &["count", "item", "parent", "application", "creator"],
                );
            }
        };
        Ok(Some(value))
    }

    fn pivot_item_member(
        &mut self,
        sheet: SlideId,
        key: &str,
        field: usize,
        shared: u32,
        member: &str,
        arguments: &[Value],
    ) -> Result<Option<Value>, HostError> {
        let pivot = self.table(sheet, key)?.1;
        let pos = pivot_item_position(pivot, field, shared)?;
        let item = &pivot.fields[field].items[pos];
        let value = match (member, arguments) {
            ("name" | "caption" | "value", []) => {
                Value::Text(pivot_item_name(pivot, field, shared))
            }
            ("sourcename", []) => Value::Text(pivot_item_source_name(pivot, field, shared)),
            ("visible", []) => Value::Boolean(!item.hidden),
            ("showdetail", []) => {
                check_detail_field(pivot, field)?;
                Value::Boolean(!item.collapsed)
            }
            ("position", []) => {
                let position = pivot_item_indices(pivot, field)?
                    .take_while(|&index| index != shared)
                    .count();
                Value::Long(position as i32 + 1)
            }
            ("parent", []) => {
                self.ranges
                    .pivots
                    .register(Object::Field(sheet, key.to_owned(), field))?
            }
            ("application", []) => Value::Object(APPLICATION_OBJECT),
            ("creator", []) => Value::Long(XL_CREATOR_CODE),
            _ => {
                return unrecognized(
                    member,
                    &[
                        "name",
                        "caption",
                        "value",
                        "sourcename",
                        "visible",
                        "showdetail",
                        "position",
                        "parent",
                        "application",
                        "creator",
                    ],
                );
            }
        };
        Ok(Some(value))
    }

    fn set_pivot_item(
        &mut self,
        sheet: SlideId,
        key: &str,
        (field, shared): (usize, u32),
        member: &str,
        arguments: &[Value],
        value: Value,
    ) -> Result<(), HostError> {
        if !matches!(member, "visible" | "showdetail") {
            return Err(HostError::new(
                438,
                "PivotItem property is read-only or unsupported",
            ));
        }
        if !arguments.is_empty() {
            return Err(HostError::new(450, "Wrong number of PivotItem arguments"));
        }
        let (index, pivot) = self.table(sheet, key)?;
        let pos = pivot_item_position(pivot, field, shared)?;
        check_detail_field(pivot, field)?;
        let enabled = address_flag(Some(&value), false)?;
        let items = &pivot.fields[field].items;
        let mut replacement = pivot.clone();
        if member == "visible" {
            if items[pos].hidden == !enabled {
                return Ok(());
            }
            if !enabled
                && !items.iter().enumerate().any(|(other, item)| {
                    other != pos && item.x.is_some() && item.kind.is_none() && !item.hidden
                })
            {
                return Err(HostError::new(
                    1004,
                    "At least one PivotItem must remain visible",
                ));
            }
            replacement.fields[field].items[pos].hidden = !enabled;
        } else {
            if items[pos].collapsed == !enabled {
                return Ok(());
            }
            replacement.set_item_collapsed(field, pos as u32, !enabled);
        }
        self.rebuild_pivot_table(sheet, index, Some(replacement))
    }

    fn rebuild_pivot_table(
        &mut self,
        slide: SlideId,
        index: usize,
        replacement: Option<PivotTable>,
    ) -> Result<(), HostError> {
        let sheet = self.sheet(slide)?;
        if sheet
            .protection
            .as_ref()
            .is_some_and(|protection| !protection.allowed.pivot_tables)
        {
            return Err(HostError::new(1004, "PivotTable is protected"));
        }
        let current = sheet.pivots.get(index);
        let pivot = replacement.as_ref().or(current).ok_or_else(missing_table)?;
        let presentation = self.staged.presentation();
        let (source_sheet, source) =
            ibis_formats::pivot_source_range(presentation, sheet, pivot)
                .ok_or_else(|| HostError::new(1004, "PivotTable source is unavailable"))?;
        let same_source_sheet = std::ptr::eq(sheet, source_sheet);
        let work = range_count(source);
        if work > MAX_SOURCE_CELLS.saturating_sub(self.pivot_source_cells) {
            return Err(HostError::new(28, "VBA PivotTable source limit exceeded"));
        }
        self.pivot_source_cells += work;
        let sheet = self.sheet(slide)?;
        let presentation = self.staged.presentation();
        let refreshed = ibis_formats::rebuilt_pivot_with_limit(
            presentation,
            slide,
            index,
            replacement,
            MAX_CELL_WRITES - self.writes,
        )
        .ok_or_else(|| {
            HostError::new(
                1004,
                "PivotTable cannot be rebuilt within the output budget",
            )
        })?;
        if crate::pivot::covers_others(sheet, &refreshed, index) {
            return Err(HostError::new(
                1004,
                "PivotTable output would overlap existing cells",
            ));
        }
        let new_location = refreshed.pivots[index].location;
        if same_source_sheet && new_location.intersection(source).is_some() {
            return Err(HostError::new(
                1004,
                "PivotTable output would overlap source data",
            ));
        }
        let writes = sheet
            .pivots
            .get(index)
            .map_or(0, |pivot| range_count(pivot.location))
            .max(range_count(new_location));
        if writes > (MAX_CELL_WRITES - self.writes) as u64 {
            return Err(HostError::new(28, "VBA PivotTable output limit exceeded"));
        }
        let charts = crate::pivot::pivot_chart_commands(
            presentation,
            slide,
            &refreshed,
            &refreshed.pivots[index],
        );
        let event_target = self.pivot_update_target(slide, &refreshed.pivots[index].name)?;
        let mut commands = vec![Command::Sheet(SheetCommand::ReplaceSheet {
            sheet: slide,
            replacement: Box::new(refreshed),
        })];
        commands.extend(charts);
        let (result, calculated) =
            ibis_doc_model::sheet_command::observe_sheet_calculations(|| {
                self.staged.execute(commands.clone())
            });
        result.map_err(|error| HostError::new(1004, error.to_string()))?;
        self.commands.extend(commands);
        self.writes += writes as usize;
        for sheet in calculated {
            self.queue_calculation(sheet)?;
        }
        self.queue_pivot_update(slide, event_target);
        Ok(())
    }

    pub(super) fn pivot_update_target(&mut self, slide: SlideId, name: &str) -> Result<Option<Value>, HostError> {
        if !*self.events_enabled || !(self.pivot_update_routes.contains_key(&slide)
            || self.workbook_pivot_update || self.application_events)
        {
            return Ok(None);
        }
        self.ranges.pivots.table(slide, name).map(Some)
    }

    pub(super) fn queue_pivot_update(&mut self, slide: SlideId, target: Option<Value>) {
        if let Some(target) = target {
            self.queue_sheet_event_arguments(
                slide,
                self.pivot_update_routes.get(&slide).copied(),
                self.workbook_pivot_update,
                ("Worksheet_PivotTableUpdate", "Workbook_SheetPivotTableUpdate"),
                vec![target],
                self.application_events.then_some("SheetPivotTableUpdate"),
            );
        }
    }
    pub(super) fn pivot_range_detail(
        &mut self,
        sheet: SlideId,
        area: CellRange,
        show: Option<bool>,
    ) -> Result<Option<Value>, HostError> {
        let Some((index, pivot)) = self
            .sheet(sheet)?
            .pivots
            .iter()
            .enumerate()
            .find(|(_, pivot)| pivot.location.intersection(area) == Some(area))
        else {
            return Ok(None);
        };
        if show.is_none() && range_count(area) != 1 {
            return Err(HostError::new(
                1004,
                "PivotTable ShowDetail requires a single cell",
            ));
        }
        if range_count(pivot.location) > MAX_SOURCE_CELLS {
            return Err(HostError::new(28, "VBA PivotTable label limit exceeded"));
        }
        let mut labels = pivot
            .labels()
            .into_iter()
            .filter(|label| label.has_fields_under && area.contains_cell(label.row, label.column));
        let first = labels
            .next()
            .ok_or_else(|| HostError::new(1004, "No PivotTable summary item in range"))?;
        if let Some(show) = show {
            let mut replacement = pivot.clone();
            for label in std::iter::once(first).chain(labels) {
                replacement.set_item_collapsed(label.field, label.item, !show);
            }
            if replacement != *pivot {
                self.rebuild_pivot_table(sheet, index, Some(replacement))?;
            }
            Ok(Some(Value::Empty))
        } else {
            let item = &pivot.fields[first.field].items[first.item as usize];
            Ok(Some(Value::Boolean(!item.collapsed)))
        }
    }
}

fn check_detail_field(pivot: &PivotTable, index: usize) -> Result<(), HostError> {
    match pivot.place_of(index) {
        Some((PivotAxis::Row | PivotAxis::Column, _)) => Ok(()),
        _ => Err(HostError::new(
            1004,
            "ShowDetail requires a row or column PivotField",
        )),
    }
}

fn missing_pivot_item() -> HostError {
    HostError::new(1004, "PivotItem is unavailable")
}

fn pivot_item_indices(
    pivot: &PivotTable,
    field: usize,
) -> Result<impl Iterator<Item = u32>, HostError> {
    let field = pivot.fields.get(field).ok_or_else(missing_field)?;
    Ok(field
        .items
        .iter()
        .filter(|item| item.kind.is_none())
        .filter_map(|item| {
            item.x
                .filter(|&index| (index as usize) < field.shared.len())
        }))
}

fn pivot_item_position(pivot: &PivotTable, field: usize, shared: u32) -> Result<usize, HostError> {
    let field = pivot.fields.get(field).ok_or_else(missing_field)?;
    if shared as usize >= field.shared.len() {
        return Err(missing_pivot_item());
    }
    field
        .items
        .iter()
        .position(|item| item.kind.is_none() && item.x == Some(shared))
        .ok_or_else(missing_pivot_item)
}

fn pivot_item_source_name(pivot: &PivotTable, field: usize, shared: u32) -> String {
    let value = &pivot.fields[field].shared[shared as usize];
    if *value == CellValue::Empty {
        return "(blank)".to_owned();
    }
    ibis_doc_model::pivot::item_key(value)
}

fn pivot_item_name(pivot: &PivotTable, field: usize, shared: u32) -> String {
    let name = pivot_item_source_name(pivot, field, shared);
    if let Some(alias) = pivot.aliases.item(field, &name) {
        return alias.to_owned();
    }
    name
}

fn required_long(value: Option<&Value>) -> Result<i32, HostError> {
    match value {
        None | Some(Value::Missing) => Err(HostError::new(
            449,
            "Required PivotTable argument is missing",
        )),
        Some(value) => value
            .clone()
            .into_long()
            .map_err(|(number, message)| HostError::new(number, message)),
    }
}

fn check_version(value: Option<&Value>) -> Result<(), HostError> {
    if !matches!(value, None | Some(Value::Missing)) && required_long(value)? != 3 {
        return Err(HostError::new(
            1004,
            "Only the default worksheet PivotTable version is supported",
        ));
    }
    Ok(())
}

const DATA_FUNCTIONS: &[(i32, &str)] = &[
    (-4106, "average"),
    (-4112, "count"),
    (-4113, "countNums"),
    (-4136, "max"),
    (-4139, "min"),
    (-4149, "product"),
    (-4155, "stdDev"),
    (-4156, "stdDevp"),
    (-4157, "sum"),
    (-4164, "var"),
    (-4165, "varp"),
];

fn data_function(value: Value) -> Result<&'static str, HostError> {
    let number = value
        .into_long()
        .map_err(|(number, message)| HostError::new(number, message))?;
    DATA_FUNCTIONS
        .iter()
        .find(|(candidate, _)| *candidate == number)
        .map(|(_, name)| *name)
        .ok_or_else(|| HostError::new(1004, "Unsupported PivotTable consolidation function"))
}

fn unrecognized(name: &str, members: &[&str]) -> Result<Option<Value>, HostError> {
    if members.contains(&name) || matches!(name, "parent" | "application" | "creator") {
        Err(HostError::new(450, "Wrong number of PivotTable arguments"))
    } else {
        Ok(None)
    }
}

fn missing_field() -> HostError {
    HostError::new(1004, "PivotField is unavailable")
}

fn pivot_field_name(pivot: &PivotTable, index: usize) -> &str {
    pivot
        .aliases
        .field(index)
        .unwrap_or(&pivot.fields[index].name)
}

#[cfg(test)]
mod tests {
    use ibis_doc_model::{Document, PivotSource, SheetCommand, sheet_calc::sheet_of_slide};

    use super::*;

    #[test]
    fn vba_pivot_show_detail_rebuilds_the_report_and_survives_save() {
        let book =
            ibis_formats::open(ibis_formats::blank_file(ibis_formats::Kind::Workbook).unwrap())
                .unwrap();
        let mut document = Document::new(book.presentation);
        let sheet = document.presentation().slides[0].id;
        super::super::run_workbook_macro(
            &mut document,
            sheet,
            r#"
Sub BuildReport()
    Dim cache As PivotCache, report As PivotTable
    Range("A1") = "Region"
    Range("B1") = "City"
    Range("C1") = "Sales"
    Range("A2:A4") = "East"
    Range("B2") = "Tokyo"
    Range("B3") = "Chiba"
    Range("B4") = "Urawa"
    Range("C2:C4") = 8
    Set cache = ThisWorkbook.PivotCaches.Create(xlDatabase, Range("A1:C4"))
    Set report = cache.CreatePivotTable(Range("E5"), "Revenue")
    report.PivotFields("Region").Orientation = xlRowField
    report.PivotFields("City").Orientation = xlRowField
    report.AddDataField report.PivotFields("Sales"), "Total", xlSum
End Sub"#,
            "BuildReport",
            &[],
        )
        .unwrap();
        let report = |document: &Document| {
            sheet_of_slide(&document.presentation().slides[0])
                .unwrap()
                .pivots[0]
                .clone()
        };
        let original = report(&document);
        let label = original
            .labels()
            .into_iter()
            .find(|label| label.has_fields_under)
            .unwrap();
        let row = label.row + 1;
        let column = label.column + 1;
        let source = format!(
            r#"
Sub InspectDetail()
    Debug.Print ActiveSheet.PivotTables("Revenue").PivotFields("Region").ShowDetail, Cells({row}, {column}).ShowDetail
End Sub
Sub CloseDetail()
    Dim entry As Excel.PivotItem
    Set entry = ActiveSheet.PivotTables("Revenue").PivotFields("Region").PivotItems(Index:="east")
    entry.ShowDetail = False
End Sub
Sub OpenDetail()
    ActiveSheet.PivotTables("Revenue").PivotFields("Region").ShowDetail = True
End Sub
Sub OpenLabel()
    Cells({row}, {column}).ShowDetail = True
End Sub
Sub InspectItems()
    Dim items As Excel.PivotItems, entry As Excel.PivotItem, count As Long
    Set items = ActiveSheet.PivotTables("Revenue").PivotFields("City").PivotItems
    Set entry = items.Item(Index:="Tokyo")
    Debug.Print items.Count, entry.Name, entry.SourceName, entry.Visible, entry.Parent.Name
    For Each entry In items
        count = count + 1
    Next entry
    Debug.Print count
End Sub
Sub HideItem()
    ActiveSheet.PivotTables("Revenue").PivotFields("City").PivotItems("Tokyo").Visible = False
    On Error Resume Next
    ActiveSheet.PivotTables("Revenue").PivotFields("Region").PivotItems("East").Visible = False
    Debug.Print Err.Number
End Sub
"#
        );
        let run = |document: &mut Document, procedure| {
            let sheet = document.presentation().slides[0].id;
            super::super::run_workbook_macro(document, sheet, &source, procedure, &[])
                .unwrap()
                .immediate_output
        };
        assert_eq!(run(&mut document, "InspectDetail"), ["True\tTrue"]);
        assert_eq!(
            run(&mut document, "InspectItems"),
            ["3\tTokyo\tTokyo\tTrue\tCity", "3"]
        );
        run(&mut document, "CloseDetail");
        assert!(report(&document).location.last_row < original.location.last_row);
        assert_eq!(run(&mut document, "InspectDetail"), ["False\tFalse"]);
        let bytes = book
            .source
            .save(document.presentation(), Default::default())
            .unwrap();
        let mut reopened = Document::new(ibis_formats::open(bytes).unwrap().presentation);
        assert_eq!(run(&mut reopened, "InspectDetail"), ["False\tFalse"]);
        run(&mut reopened, "OpenDetail");
        assert_eq!(report(&reopened).location, original.location);
        assert_eq!(run(&mut reopened, "InspectDetail"), ["True\tTrue"]);
        assert!(reopened.undo());
        assert_eq!(run(&mut reopened, "InspectDetail"), ["False\tFalse"]);
        assert_eq!(run(&mut reopened, "HideItem"), ["1004"]);
        let hidden = ["3\tTokyo\tTokyo\tFalse\tCity", "3"];
        assert_eq!(run(&mut reopened, "InspectItems"), hidden);
        assert!(reopened.undo());
        assert_eq!(
            run(&mut reopened, "InspectItems"),
            ["3\tTokyo\tTokyo\tTrue\tCity", "3"]
        );
        run(&mut reopened, "OpenLabel");
        assert_eq!(run(&mut reopened, "InspectDetail"), ["True\tTrue"]);
    }

    #[test]
    fn vba_pivot_cache_creates_a_report_that_survives_xlsx_save() {
        let kind = ibis_formats::Kind::Workbook;
        let opened = ibis_formats::open(ibis_formats::blank_file(kind).unwrap()).unwrap();
        let mut document = Document::new(opened.presentation);
        let sheet = document.presentation().slides[0].id;
        let evaluation = super::super::run_workbook_macro(
            &mut document,
            sheet,
            r#"Sub CreateReport()
    Dim cache As PivotCache
    Dim report As PivotTable
    Range("A1").Value = "Region"
    Range("B1").Value = "Sales"
    Range("A2").Value = "East"
    Range("B2").Value = 21
    Range("A3").Value = "West"
    Range("B3").Value = 15
    Set cache = ThisWorkbook.PivotCaches.Create(SourceData:=Range("A1:B3"), SourceType:=xlDatabase)
    Set report = cache.CreatePivotTable(TableName:="Revenue", TableDestination:=Range("E5"))
    Debug.Print ThisWorkbook.PivotCaches.Count, ThisWorkbook.PivotCaches.Item(1) Is cache, report.PivotCache Is cache
    report.PivotFields("Region").Orientation = xlRowField
    report.AddDataField report.PivotFields("Sales"), "Total", xlSum
    Debug.Print cache.SourceType, ActiveSheet.PivotTables.Count, report.Name
    Debug.Print report.GetPivotData("Total", "Region", "West").Value
    Set report = cache.CreatePivotTable(Range("J5"), "RevenueDetail")
    Debug.Print ThisWorkbook.PivotCaches.Count, ActiveSheet.PivotTables.Count, report.PivotCache Is cache
    On Error Resume Next
    Set report = cache.CreatePivotTable(Range("B3"), "Collision")
    Debug.Print Err.Number, ActiveSheet.PivotTables.Count, Range("B3").Value
End Sub"#,
            "CreateReport",
            &[],
        )
        .unwrap();
        assert_eq!(
            evaluation.immediate_output,
            [
                "1\tTrue\tTrue",
                "1\t1\tRevenue",
                "15",
                "1\t2\tTrue",
                "1004\t2\t15"
            ]
        );
        let bytes = opened
            .source
            .save(document.presentation(), Default::default())
            .unwrap();
        let reopened = ibis_formats::open(bytes).unwrap();
        let worksheet = sheet_of_slide(&reopened.presentation.slides[0]).unwrap();
        let report = &worksheet.pivots[0];
        assert_eq!(&report.name, "Revenue");
        assert!(report.cache_part.is_some());
        assert_eq!(worksheet.pivots[1].cache_part, report.cache_part);
        assert_eq!(report.data_fields[0].name, "Total");
        let (row, column) = report
            .get_pivot_data_address(worksheet, "Total", &[("Region", "West")])
            .unwrap();
        assert_eq!(
            worksheet.cell(row, column).unwrap().value,
            ibis_doc_model::CellValue::Number(15.0)
        );
        let sheet = reopened.presentation.slides[0].id;
        let mut document = Document::new(reopened.presentation);
        let evaluation = super::super::run_workbook_macro(
            &mut document,
            sheet,
            r#"Sub ReadCaches()
    Dim cache As PivotCache
    For Each cache In ThisWorkbook.PivotCaches
        Debug.Print cache.Index, ActiveSheet.PivotTables(1).PivotCache Is cache, ActiveSheet.PivotTables(2).PivotCache Is cache
    Next
End Sub"#,
            "ReadCaches",
            &[],
        )
        .unwrap();
        assert_eq!(evaluation.immediate_output, ["1\tTrue\tTrue"]);
    }

    #[test]
    fn vba_worksheet_copy_preserves_pivot_chart_and_cache_relationships() {
        use ibis_doc_model::{Command, EmuRect, Shape, ShapeKind};

        let opened = ibis_formats::open(ibis_formats::blank_file(ibis_formats::Kind::Workbook).unwrap()).unwrap();
        let mut document = Document::new(opened.presentation);
        let sheet = document.presentation().slides[0].id;
        super::super::run_workbook_macro(
            &mut document,
            sheet,
            r#"Sub CreateReport()
    Dim cache As PivotCache, report As PivotTable
    Range("A1").Value = "Region"
    Range("B1").Value = "Sales"
    Range("A2").Value = "East"
    Range("B2").Value = 21
    Range("A3").Value = "West"
    Range("B3").Value = 15
    Set cache = ThisWorkbook.PivotCaches.Create(xlDatabase, Range("A1:B3"))
    Set report = cache.CreatePivotTable(Range("E5"), "Revenue")
    report.PivotFields("Region").Orientation = xlRowField
    report.AddDataField report.PivotFields("Sales"), "Total", xlSum
End Sub"#,
            "CreateReport",
            &[],
        ).unwrap();
        let current = document.presentation();
        let worksheet = sheet_of_slide(&current.slides[0]).unwrap();
        let pivot = &worksheet.pivots[0];
        let data = ibis_formats::pivot_source(current, worksheet, pivot).unwrap();
        let chart = ibis_doc_model::chart_from_pivot(pivot, &pivot.build(&data));
        let id = document.ids().new_shape_id();
        document.execute(vec![Command::InsertShape {
            slide: sheet,
            shapes: vec![(1, Shape {
                id,
                frame: EmuRect::new(4_000_000, 0, 4_500_000, 3_000_000),
                rotation: 0,
                flip_h: false,
                flip_v: false,
                kind: ShapeKind::Chart(Box::new(chart)),
                floating: None,
            })],
        }]).unwrap();

        let bytes = opened.source.save(document.presentation(), Default::default()).unwrap();
        let mut package = ibis_ooxml::Package::open(bytes).unwrap();
        let pivot_part = "xl/pivotTables/pivotTable1.xml";
        let xml = package.xml_mut(pivot_part).unwrap();
        let root = xml.root_element().unwrap();
        xml.set_attr(root, "preserveFormatting", "0");
        let bytes = package.save(Default::default()).unwrap();

        let opened = ibis_formats::open(bytes).unwrap();
        let source = std::sync::Arc::new(opened.source);
        let mut document = Document::new(opened.presentation);
        let sheet = document.presentation().slides[0].id;
        let code = r#"Sub CopyReport()
    Dim original As Worksheet, anchor As Worksheet
    Set original = Worksheets("Sheet1")
    Set anchor = Worksheets.Add(After:=original)
    original.Visible = xlSheetVeryHidden
    original.Copy After:=anchor
    Report
End Sub
Sub Report()
    With Worksheets("Sheet1 (2)")
        Debug.Print .Visible, .PivotTables.Count, .PivotTables(1).Name, .ChartObjects.Count
        Debug.Print .PivotTables(1).PivotCache Is Worksheets("Sheet1").PivotTables(1).PivotCache
        Debug.Print .PivotTables(1).GetPivotData("Total", "Region", "West").Value
        Dim plot As Chart, layout As PivotLayout
        Set plot = .ChartObjects(1).Chart
        Set layout = plot.PivotLayout
        Debug.Print layout.Parent Is plot, layout.PivotTable Is .PivotTables(1)
        Debug.Print layout.PivotFields.Count, layout.PivotFields(Index:="Region").Name
        Debug.Print plot.PlotBy
        On Error Resume Next
        plot.PlotBy = xlRows
        Debug.Print Err.Number, plot.PlotBy
    End With
End Sub"#;
        let mut runner = super::super::WorkbookMacro::load(code).unwrap();
        runner.set_workbook_source(Some(source.clone()));
        let result = runner.invoke(&mut document, sheet, "CopyReport", &[]).unwrap();
        let expected = [
            "2\t1\tPivotTable1\t1", "True", "15", "True\tTrue", "2\tRegion", "2", "1004\t2",
        ];
        assert_eq!(result.immediate_output, expected);

        let saved = source.save(document.presentation(), Default::default()).unwrap();
        let package = ibis_ooxml::Package::open(saved.clone()).unwrap();
        let reopened = ibis_formats::open(saved).unwrap();
        let tabs = &reopened.presentation.workbook.as_ref().unwrap().sheets;
        let original = tabs.iter().find(|tab| tab.name == "Sheet1").unwrap().hidden.as_ref().unwrap();
        let duplicate = tabs.iter().find(|tab| tab.name == "Sheet1 (2)").unwrap().hidden.as_ref().unwrap();
        let (original_pivot, copied_pivot) = (&original.pivots[0], &duplicate.pivots[0]);
        assert_ne!(original_pivot.part, copied_pivot.part);
        assert_eq!(original_pivot.source, copied_pivot.source);
        assert_eq!(original_pivot.cache_part, copied_pivot.cache_part);
        for pivot in [original_pivot, copied_pivot] {
            let doc = package.xml(pivot.part.as_deref().unwrap()).unwrap();
            assert_eq!(doc.attr(doc.root_element().unwrap(), "preserveFormatting"), Some("0"));
        }
        let chart_source = |sheet: &ibis_doc_model::Sheet| {
            let canvas = &sheet.detached_worksheet.as_ref().unwrap().canvas;
            canvas.shapes.iter().find_map(|shape| match &shape.kind {
                ShapeKind::Chart(chart) => chart.pivot_source.clone(),
                _ => None,
            }).unwrap()
        };
        assert!(ibis_doc_model::pivot::pivot_source_matches(Some(&chart_source(original)), Some("Sheet1"), "Revenue"));
        assert!(ibis_doc_model::pivot::pivot_source_matches(Some(&chart_source(duplicate)), Some("Sheet1 (2)"), "PivotTable1"));

        let mut document = Document::new(reopened.presentation);
        let visible = document.presentation().slides[0].id;
        let result = super::super::run_workbook_macro(&mut document, visible, code, "Report", &[]).unwrap();
        assert_eq!(result.immediate_output, expected);
    }

    #[test]
    fn vba_pivot_tables_refresh_and_edit_existing_report() {
        let mut document = Document::new(ibis_formats::blank(ibis_formats::Kind::Workbook));
        let sheet = document.presentation().slides[0].id;
        let invoke = super::super::run_workbook_macro;
        invoke(
            &mut document,
            sheet,
            r#"Sub Seed()
    Range("A1").Value = "Category"
    Range("B1").Value = "Amount"
    Range("A2").Value = "North"
    Range("B2").Value = 5
    Range("A3").Value = "South"
    Range("B3").Value = 7
End Sub"#,
            "Seed",
            &[],
        )
        .unwrap();
        let presentation = document.presentation();
        let worksheet = sheet_of_slide(&presentation.slides[0]).unwrap();
        let source = CellRange {
            first_row: 0,
            last_row: 2,
            first_column: 0,
            last_column: 1,
        };
        let data = ibis_doc_model::pivot::source_data(worksheet, source);
        let mut pivot = PivotTable::new(
            "Sales",
            PivotSource {
                range: Some(source),
                ..Default::default()
            },
            &data,
            4,
            4,
        );
        pivot.place(0, Some(PivotAxis::Row), 0);
        pivot.place(1, Some(PivotAxis::Values), 0);
        let replacement = ibis_formats::rebuilt_pivot(presentation, sheet, 0, Some(pivot)).unwrap();
        document
            .execute(vec![Command::Sheet(SheetCommand::ReplaceSheet {
                sheet,
                replacement: Box::new(replacement),
            })])
            .unwrap();
        let evaluation = invoke(
            &mut document,
            sheet,
            r#"Sub Update()
    Dim report As PivotTable
    Dim field As PivotField
    Set report = ActiveSheet.PivotTables(Index:="sAlEs")
    Debug.Print ActiveSheet.PivotTables.Count, Range("E5").PivotTable.Name, report.TableRange1.Address
    Set field = report.PivotFields("Category")
    Debug.Print report.PivotFields.Count, field.SourceName, field.Orientation
    Debug.Print report.GetPivotData(Item1:="North", DataField:="Amount", Field1:="Category").Value
    field.Orientation = xlPageField
    Debug.Print field.Orientation, field.Position
    Range("B2").Value = 15
    Debug.Print report.RefreshTable
    Debug.Print report.DataBodyRange.Cells(1, 1).Value
End Sub"#,
            "Update",
            &[],
        ).unwrap();
        assert_eq!(
            evaluation.immediate_output,
            [
                "1\tSales\t$E$5:$F$8",
                "2\tCategory\t1",
                "5",
                "3\t1",
                "True",
                "22",
            ]
        );
        let worksheet = sheet_of_slide(&document.presentation().slides[0]).unwrap();
        assert_eq!(worksheet.pivots[0].page_fields[0].field, 0);
        assert!(document.undo());
        let worksheet = sheet_of_slide(&document.presentation().slides[0]).unwrap();
        assert_eq!(worksheet.pivots[0].row_fields, [0]);

        let evaluation = invoke(
            &mut document,
            sheet,
            r#"Sub AddMeasure()
    Dim report As PivotTable
    Dim measure As PivotField
    Set report = ActiveSheet.PivotTables("Sales")
    Set measure = report.AddDataField(Function:=xlAverage, Field:=report.PivotFields("Amount"), Caption:="Mean amount")
    Debug.Print report.DataFields.Count, measure.Name, measure.SourceName, measure.Function
    Debug.Print report.DataFields.Item("mean amount").Position
    On Error Resume Next
    Set measure = report.AddDataField(report.PivotFields("Amount"), "Mean amount", xlAverage)
    Debug.Print Err.Number, report.DataFields.Count
End Sub"#,
            "AddMeasure",
            &[],
        ).unwrap();
        assert_eq!(
            evaluation.immediate_output,
            ["2\tMean amount\tAmount\t-4106", "2", "1004\t2",]
        );
        let worksheet = sheet_of_slide(&document.presentation().slides[0]).unwrap();
        let measures = &worksheet.pivots[0].data_fields;
        assert_eq!(
            (measures[1].field, measures[1].function.as_str()),
            (1, "average")
        );
        assert!(document.undo());
        let worksheet = sheet_of_slide(&document.presentation().slides[0]).unwrap();
        assert_eq!(worksheet.pivots[0].data_fields.len(), 1);
    }
}
