// SPDX-License-Identifier: AGPL-3.0-only

use std::{collections::HashSet, sync::Arc};

use ibis_doc_model::{
    CategoryLiterals, CellRange, Chart, ChartText, ChartTitle, ChartType, Command, DispBlanksAs,
    EMU_PER_POINT, EmuRect, Legend, LegendPosition, ObjectPlacement, Presentation, Shape, ShapeId,
    ShapeKind, Side, Slide, SlideId,
};
use ibis_vba::{HostError, ObjectHandle, Value, VbaArray};

use super::{
    APPLICATION_OBJECT, MAX_CELL_TEXT_BYTES, MAX_CELL_WRITES, MAX_RANGE_INSPECT_CELLS,
    MAX_RANGE_OBJECTS, RangeView, WORKSHEET_HANDLE_MASK, WorksheetHost, XL_CREATOR_CODE,
    address_flag, excel_index, range_count, range_geometry_argument,
};

#[path = "charts/areas.rs"]
mod areas;
#[path = "charts/axes.rs"]
mod axes;
#[path = "charts/chart_type.rs"]
mod chart_type;
#[path = "charts/data_table.rs"]
mod data_table;
#[path = "charts/fonts.rs"]
mod fonts;
#[path = "charts/groups.rs"]
mod groups;
#[path = "charts/markers.rs"]
mod markers;
#[path = "charts/points.rs"]
pub(super) mod points;
#[path = "charts/labels.rs"]
pub(super) mod labels;
#[path = "charts/series_formula.rs"]
mod series_formula;

const COLLECTION_BASE: u64 = 1 << 49;
const OBJECT_BASE: u64 = 1 << 50;
// These ranges share the chart namespace below RETURN_INTEGER_BASE.
const SERIES_COLLECTION_BASE: u64 = OBJECT_BASE + (1 << 48);
const GROUP_SERIES_COLLECTION_BASE: u64 = SERIES_COLLECTION_BASE + (1 << 39);
const GROUPS_PER_CHART: u64 = 256;
const SERIES_BASE: u64 = OBJECT_BASE + (1 << 49);
const SERIES_PER_CHART: u64 = 255;

#[derive(Clone, Copy)]
pub(super) struct SeriesScope {
    chart: u64,
    group: Option<usize>,
}

impl SeriesScope {
    fn value(self) -> Value {
        let handle = match self.group {
            Some(group) => GROUP_SERIES_COLLECTION_BASE + self.chart * GROUPS_PER_CHART + group as u64,
            None => SERIES_COLLECTION_BASE + self.chart,
        };
        Value::Object(ObjectHandle(handle))
    }
}
const XL_ROWS: i32 = 1;
const XL_COLUMNS: i32 = 2;
const XL_NOT_PLOTTED: i32 = 1;
const XL_ZERO: i32 = 2;
const XL_INTERPOLATED: i32 = 3;
const PLACEMENTS: [(&str, ObjectPlacement); 3] = [
    ("xlmoveandsize", ObjectPlacement::MoveAndSize),
    ("xlmove", ObjectPlacement::MoveOnly),
    ("xlfreefloating", ObjectPlacement::Free),
];
const LEGEND_CUSTOM: i32 = -4161;
const LEGEND_POSITIONS: [(&str, i32, LegendPosition, Side); 5] = [
    (
        "xllegendpositionbottom",
        -4107,
        LegendPosition::Bottom,
        Side::Bottom,
    ),
    (
        "xllegendpositioncorner",
        2,
        LegendPosition::TopRight,
        Side::Right,
    ),
    (
        "xllegendpositionleft",
        -4131,
        LegendPosition::Left,
        Side::Left,
    ),
    (
        "xllegendpositionright",
        -4152,
        LegendPosition::Right,
        Side::Right,
    ),
    ("xllegendpositiontop", -4160, LegendPosition::Top, Side::Top),
];

#[derive(Clone, Copy)]
enum Kind {
    Embedded,
    Chart,
    Title,
    Legend,
}

pub(super) struct PendingChart(Option<(Arc<ibis_formats::Source>, ShapeId)>);

impl PendingChart {
    pub(super) fn new(source: Arc<ibis_formats::Source>, shape: ShapeId) -> Self {
        Self(Some((source, shape)))
    }

    pub(super) fn retain_if_present(&mut self, workbook: &Presentation) -> bool {
        let retained = self.0.as_ref().is_some_and(|(_, id)| {
            workbook
                .slides
                .iter()
                .any(|slide| slide.shape(*id).is_some())
                || workbook.workbook.iter().flat_map(|book| &book.sheets)
                    .filter_map(|sheet| sheet.hidden.as_ref()?.detached_worksheet.as_ref())
                    .any(|worksheet| worksheet.canvas.shape(*id).is_some())
        });
        if retained {
            self.0 = None;
        }
        retained
    }
}

impl Drop for PendingChart {
    fn drop(&mut self) {
        if let Some((source, shape)) = &self.0 {
            source.discard_new_sheet_chart(*shape);
        }
    }
}

pub(super) fn constant(name: &str) -> Option<i32> {
    if let Some(value) = axes::constant(name).or_else(|| markers::constant(name)) {
        return Some(value);
    }
    match name {
        "xlrows" => return Some(XL_ROWS),
        "xlcolumns" => return Some(XL_COLUMNS),
        "xlnotplotted" => return Some(XL_NOT_PLOTTED),
        "xlzero" => return Some(XL_ZERO),
        "xlinterpolated" => return Some(XL_INTERPOLATED),
        _ => {}
    }
    if name == "xllegendpositioncustom" {
        return Some(LEGEND_CUSTOM);
    }
    if let Some(index) = PLACEMENTS.iter().position(|(symbol, _)| *symbol == name) {
        return Some(index as i32 + 1);
    }
    LEGEND_POSITIONS
        .iter()
        .find(|(symbol, _, _, _)| *symbol == name)
        .map(|(_, code, _, _)| *code)
}

fn legend_position(legend: &Legend) -> i32 {
    if legend.layout.is_some() {
        return LEGEND_CUSTOM;
    }
    LEGEND_POSITIONS
        .iter()
        .find(|(_, _, position, side)| {
            legend.source_position.map_or(
                *side == legend.side && *position != LegendPosition::TopRight,
                |source| source == *position,
            )
        })
        .map_or(-4152, |(_, code, _, _)| *code)
}

fn chart_shapes(slide: &Slide) -> impl Iterator<Item = &Shape> {
    slide
        .shapes
        .iter()
        .filter(|shape| matches!(shape.kind, ShapeKind::Chart(_)))
}

fn chart_name(slide: &Slide, index: usize, id: ShapeId) -> String {
    slide
        .shape_names
        .get(&id)
        .cloned()
        .unwrap_or_else(|| default_chart_name(index + 1))
}

fn default_chart_name(index: usize) -> String {
    if ibis_formats::english_names() {
        format!("Chart {index}")
    } else {
        format!("グラフ {index}")
    }
}

fn missing_chart() -> HostError {
    HostError::new(1004, "The embedded chart was not found")
}

fn series_array(values: Vec<Value>) -> Result<Value, HostError> {
    let count = i32::try_from(values.len())
        .map_err(|_| HostError::new(28, "Chart series value limit exceeded"))?;
    VbaArray::from_automation_values(vec![(1, count)], values)
        .map(|array| Value::Array(Box::new(array)))
        .ok_or_else(|| HostError::new(1004, "Chart data is unavailable"))
}

fn points(length: i64) -> Value {
    Value::Double(length as f64 / EMU_PER_POINT as f64)
}

pub(super) fn worksheet_origin(slide: &Slide) -> EmuRect {
    slide
        .shapes
        .iter()
        .find(|shape| matches!(shape.kind, ShapeKind::Sheet(_)))
        .map_or(Default::default(), |shape| shape.frame)
}

pub(super) fn drawing_frame(
    name: &str,
    mut frame: EmuRect,
    origin: EmuRect,
    value: Value,
) -> Result<EmuRect, HostError> {
    let points = match value {
        Value::Null => return Err(HostError::new(94, "Invalid use of Null")),
        Value::Empty | Value::Boolean(false) => Some(0.),
        Value::Boolean(true) => Some(-1.),
        Value::Text(text) => text.trim().parse().ok(),
        value => value.worksheet_number(),
    }
    .ok_or_else(|| HostError::new(13, "Chart geometry requires points"))?;
    let emu = (points * EMU_PER_POINT as f64).round();
    let invalid = || HostError::new(1004, "Invalid chart geometry");
    if !emu.is_finite() || emu.abs() > 27_273_042_316_900.0 {
        return Err(invalid());
    }
    let emu = emu as i64;
    match name {
        "left" => frame.x = origin.x.checked_add(emu).ok_or_else(invalid)?,
        "top" => frame.y = origin.y.checked_add(emu).ok_or_else(invalid)?,
        "width" if emu > 0 => frame.width = emu,
        "height" if emu > 0 => frame.height = emu,
        _ => return Err(invalid()),
    }
    frame.x.checked_add(frame.width).ok_or_else(invalid)?;
    frame.y.checked_add(frame.height).ok_or_else(invalid)?;
    Ok(frame)
}

impl WorksheetHost<'_> {
    pub(super) fn require_drawing_edit(&self, sheet: SlideId) -> Result<(), HostError> {
        if self
            .sheet(sheet)?
            .protection
            .as_ref()
            .is_some_and(|protection| !protection.allowed.objects)
        {
            return Err(HostError::new(
                1004,
                "The worksheet's drawing objects are protected",
            ));
        }
        Ok(())
    }

    pub(super) fn chart_collection_sheet(&self, object: ObjectHandle) -> Option<SlideId> {
        let index = usize::try_from(object.0.checked_sub(COLLECTION_BASE)?).ok()?;
        self.ranges.sheets.get(index).copied()
    }

    fn chart_identity(&self, object: ObjectHandle) -> Option<((SlideId, ShapeId), Kind)> {
        let offset = object.0.checked_sub(OBJECT_BASE)?;
        let kind = match offset % 4 {
            0 => Kind::Embedded,
            1 => Kind::Chart,
            2 => Kind::Title,
            _ => Kind::Legend,
        };
        self.ranges
            .charts
            .get(usize::try_from(offset / 4).ok()?)
            .copied()
            .map(|key| (key, kind))
    }

    pub(super) fn chart_type(&self, object: ObjectHandle) -> Option<&'static str> {
        if self.chart_collection_sheet(object).is_some() {
            return Some("ChartObjects");
        }
        if self.series_collection_scope(object).is_some() {
            return Some("SeriesCollection");
        }
        if self.series_identity(object).is_some() {
            return Some("Series");
        }
        if let Some(kind) = self.point_object_type(object) {
            return Some(kind);
        }
        if self.labels_identity(object).is_some() {
            return Some("DataLabels");
        }
        if self.axis_collection(object).is_some() {
            return Some("Axes");
        }
        if let Some((_, _, part)) = self.axis_identity(object) {
            return Some(part.object_type());
        }
        if let Some((_, part)) = self.chart_area_identity(object) {
            return Some(part.object_type());
        }
        if self.chart_group_collection(object).is_some() {
            return Some("ChartGroups");
        }
        if self.chart_group_identity(object).is_some() {
            return Some("ChartGroup");
        }
        if self.chart_data_table(object).is_some() {
            return Some("DataTable");
        }
        if self.chart_font(object).is_some() {
            return Some("Font");
        }
        Some(match self.chart_identity(object)?.1 {
            Kind::Embedded => "ChartObject",
            Kind::Chart => "Chart",
            Kind::Title => "ChartTitle",
            Kind::Legend => "Legend",
        })
    }

    fn chart_at_slot(&self, slot: u64) -> Option<&Chart> {
        let (sheet, id) = *self.ranges.charts.get(usize::try_from(slot).ok()?)?;
        let shape = self.drawing_slide(sheet).ok()?.shape(id)?;
        match &shape.kind {
            ShapeKind::Chart(chart) => Some(chart),
            _ => None,
        }
    }

    pub(super) fn series_collection_scope(&self, object: ObjectHandle) -> Option<SeriesScope> {
        let scope = if let Some(offset) = object.0.checked_sub(GROUP_SERIES_COLLECTION_BASE) {
            SeriesScope {
                chart: offset / GROUPS_PER_CHART,
                group: Some((offset % GROUPS_PER_CHART) as usize),
            }
        } else {
            SeriesScope { chart: object.0.checked_sub(SERIES_COLLECTION_BASE)?, group: None }
        };
        self.ranges
            .charts
            .get(usize::try_from(scope.chart).ok()?)
            .map(|_| scope)
    }

    fn series_identity(&self, object: ObjectHandle) -> Option<(u64, usize)> {
        let offset = object.0.checked_sub(SERIES_BASE)?;
        let slot = offset / SERIES_PER_CHART;
        self.ranges.charts.get(usize::try_from(slot).ok()?)?;
        Some((slot, (offset % SERIES_PER_CHART) as usize))
    }

    fn series_object(slot: u64, index: usize) -> Value {
        Value::Object(ObjectHandle(
            SERIES_BASE + slot * SERIES_PER_CHART + index as u64,
        ))
    }

    pub(super) fn enumerate_chart_series(
        &self,
        scope: SeriesScope,
    ) -> Result<Option<Vec<Value>>, HostError> {
        let (_, range) = self.series_scope(scope)?;
        if range.end > SERIES_PER_CHART as usize {
            return Err(HostError::new(28, "Chart series limit exceeded"));
        }
        Ok(Some(
            range
                .map(|index| Self::series_object(scope.chart, index))
                .collect(),
        ))
    }

    fn series_collection_member(
        &mut self,
        scope: SeriesScope,
        name: &str,
        args: &[Value],
    ) -> Result<Option<Value>, HostError> {
        if name == "newseries" {
            self.series_scope(scope)?;
            return self.new_chart_series(scope.chart, args).map(Some);
        }
        self.series_collection_query(scope, name, args)
    }

    fn series_scope(&self, scope: SeriesScope) -> Result<(&Chart, std::ops::Range<usize>), HostError> {
        let chart = self.chart_at_slot(scope.chart).ok_or_else(missing_chart)?;
        let range = match scope.group {
            Some(group) => {
                let group = group.checked_sub(1).ok_or_else(missing_chart)?;
                let current = chart.groups.get(group).ok_or_else(missing_chart)?;
                let first = chart.groups[..group].iter().map(|group| group.series.len()).sum::<usize>();
                first..first + current.series.len()
            }
            None => 0..chart.groups.iter().map(|group| group.series.len()).sum(),
        };
        Ok((chart, range))
    }

    fn series_collection_query(
        &self,
        scope: SeriesScope,
        name: &str,
        args: &[Value],
    ) -> Result<Option<Value>, HostError> {
        let (chart, range) = self.series_scope(scope)?;
        let slot = scope.chart;
        let item = match (name, args) {
            ("parent", []) => Value::Object(ObjectHandle(OBJECT_BASE + slot * 4 + 1)),
            ("application", []) => Value::Object(APPLICATION_OBJECT),
            ("creator", []) => Value::Long(XL_CREATOR_CODE),
            ("count", []) => Value::Long(range.len() as i32),
            ("item", [] | [Value::Missing]) => {
                return Err(HostError::new(449, "SeriesCollection.Item requires Index"));
            }
            ("item", [index]) => {
                let series = chart.groups.iter().flat_map(|group| &group.series)
                    .enumerate().skip(range.start).take(range.len());
                let index = match index {
                    Value::Text(name) => {
                        let name = name.to_lowercase();
                        series.into_iter().find_map(|(index, entry)| {
                            (entry.name.to_lowercase() == name).then_some(index)
                        })
                    }
                    other => series.into_iter()
                        .nth(excel_index(other, SERIES_PER_CHART as u32 - 1)? as usize)
                        .map(|(index, _)| index),
                }
                .filter(|index| *index < SERIES_PER_CHART as usize)
                .ok_or_else(missing_chart)?;
                Self::series_object(slot, index)
            }
            ("item" | "count", _) => {
                return Err(HostError::new(450, "Invalid SeriesCollection arguments"));
            }
            _ => return Ok(None),
        };
        Ok(Some(item))
    }

    fn series_collection(&self, scope: SeriesScope, args: &[Value]) -> Result<Option<Value>, HostError> {
        if matches!(args, [] | [Value::Missing]) {
            self.series_scope(scope)?;
            Ok(Some(scope.value()))
        } else {
            self.series_collection_query(scope, "item", args)
        }
    }

    fn new_chart_series(&mut self, slot: u64, args: &[Value]) -> Result<Value, HostError> {
        if !args.is_empty() {
            return Err(HostError::new(450, "NewSeries takes no arguments"));
        }
        let (sheet, id) = self.ranges.charts[slot as usize];
        self.require_drawing_edit(sheet)?;
        let chart = self.chart_at_slot(slot).ok_or_else(missing_chart)?;
        let [group] = chart.groups.as_slice() else {
            return Err(HostError::new(
                445,
                "NewSeries requires a single chart group",
            ));
        };
        if chart.ex.is_some()
            || chart.is_pivot_chart()
            || matches!(
                group.kind,
                ChartType::Stock { .. } | ChartType::Bubble { .. }
            )
        {
            return Err(HostError::new(
                445,
                "NewSeries is unavailable for this chart type",
            ));
        }
        let index = group.series.len();
        if index >= SERIES_PER_CHART as usize {
            return Err(HostError::new(
                1004,
                "Chart cannot contain more than 255 series",
            ));
        }
        let mut updated = chart.clone();
        updated.groups[0]
            .series
            .push(ibis_formats::empty_sheet_chart_series(
                self.staged.presentation(),
                index,
                group.line_markers == Some(true),
            ));
        updated.cell_refs.resize_with(index + 1, Default::default);
        self.write_worksheet_shape_command(sheet, Command::SetShapeKind {
            slide: sheet,
            shape: id,
            kind: Box::new(ShapeKind::Chart(Box::new(updated))),
        })?;
        Ok(Self::series_object(slot, index))
    }

    fn series_member(
        &self,
        slot: u64,
        index: usize,
        name: &str,
        args: &[Value],
    ) -> Result<Option<Value>, HostError> {
        let chart = self.chart_at_slot(slot).ok_or_else(missing_chart)?;
        let (order, series, kind) = chart
            .groups
            .iter()
            .flat_map(|group| group.series.iter().enumerate().map(|(order, series)| (order, series, group.kind)))
            .nth(index)
            .ok_or_else(missing_chart)?;
        if !args.is_empty() {
            return Err(HostError::new(450, "Series properties take no arguments"));
        }
        let number = |value: &Option<ibis_doc_model::Number>| {
            value.map_or(Value::Empty, |number| Value::Double(number.0))
        };
        let value = match name {
            "parent" => Value::Object(ObjectHandle(OBJECT_BASE + slot * 4 + 1)),
            "application" => Value::Object(APPLICATION_OBJECT),
            "creator" => Value::Long(XL_CREATOR_CODE),
            "name" => Value::Text(series.name.clone()),
            "plotorder" => Value::Long(order as i32 + 1),
            "markerstyle" | "markersize" => markers::property(kind, series, name)?,
            "formula" | "formulalocal" | "formular1c1" | "formular1c1local" => {
                let r1c1 = name.contains("r1c1");
                let separators = name.ends_with("local").then(|| super::formula_local::Separators::for_host(self));
                let name = separators.map_or("SERIES", |settings| series_formula::local_name(settings.axis_letters()));
                let formula = series_formula::read(series, chart.cell_refs.get(index), kind, order + 1, name);
                let formula = if r1c1 {
                    ibis_calc::formula::formula_to_r1c1(&formula, None)
                        .ok_or_else(|| HostError::new(1004, "Series formula contains a relative reference"))?
                } else {
                    formula
                };
                Value::Text(match separators {
                    Some(settings) => settings.localize_references(formula, r1c1),
                    None => formula,
                })
            }
            "hasdatalabels" => Value::Boolean(series.labels.is_some()),
            "hasleaderlines" if matches!(kind, ChartType::Pie { .. }) => {
                Value::Boolean(series.labels.as_ref().and_then(|labels| labels.show_leader_lines).unwrap_or(false))
            }
            "hasleaderlines" => return Err(labels::pie_leader_lines_error()),
            "values" => series_array(series.values.iter().map(number).collect())?,
            "bubblesizes" if matches!(kind, ChartType::Bubble { .. }) => {
                let reference = chart.cell_refs.get(index).and_then(|references| references.sizes.as_deref());
                Value::Text(reference.map_or_else(String::new, |formula| format!("={}", formula.trim_start_matches('='))))
            }
            "bubblesizes" => return Err(HostError::new(1004, "BubbleSizes requires a bubble chart")),
            "xvalues" if !series.x_values.is_empty() => {
                series_array(series.x_values.iter().map(number).collect())?
            }
            "xvalues" => match &series.literal_categories {
                Some(CategoryLiterals::Numbers { values, .. }) => {
                    series_array(values.iter().map(number).collect())?
                }
                _ if !series.categories.is_empty() => {
                    series_array(series.categories.iter().cloned().map(Value::Text).collect())?
                }
                _ => series_array((1..=series.values.len() as i32).map(Value::Long).collect())?,
            },
            _ => return Ok(None),
        };
        Ok(Some(value))
    }

    pub(super) fn shape_chart(&mut self, slide: SlideId, shape: ShapeId) -> Result<Value, HostError> {
        let Value::Object(object) = self.embedded_chart(slide, shape)? else { unreachable!() };
        Ok(Value::Object(ObjectHandle(object.0 + 1)))
    }

    fn embedded_chart(&mut self, sheet: SlideId, shape: ShapeId) -> Result<Value, HostError> {
        let key = (sheet, shape);
        if let Some(object) = self.ranges.chart_handles.get(&key) {
            return Ok(Value::Object(*object));
        }
        if self.ranges.charts.len() == MAX_RANGE_OBJECTS {
            return Err(HostError::new(28, "VBA chart object limit exceeded"));
        }
        let object = ObjectHandle(OBJECT_BASE + self.ranges.charts.len() as u64 * 4);
        self.ranges.charts.push(key);
        self.ranges.chart_handles.insert(key, object);
        Ok(Value::Object(object))
    }

    pub(super) fn chart_objects(
        &mut self,
        sheet: SlideId,
        args: &[Value],
    ) -> Result<Option<Value>, HostError> {
        if matches!(args, [] | [Value::Missing]) {
            let index = self.worksheet_object(sheet).0 - WORKSHEET_HANDLE_MASK;
            return Ok(Some(Value::Object(ObjectHandle(COLLECTION_BASE + index))));
        }
        self.chart_collection_member(sheet, "item", args)
    }

    pub(super) fn chart_collection_member(
        &mut self,
        sheet: SlideId,
        name: &str,
        args: &[Value],
    ) -> Result<Option<Value>, HostError> {
        if name == "add" {
            return self.add_embedded_chart(sheet, args).map(Some);
        }
        if name == "delete" {
            return self.delete_embedded_charts(sheet, None, args).map(Some);
        }
        let slide = self.drawing_slide(sheet).map_err(|_| missing_chart())?;
        match (name, args) {
            ("parent", []) => Ok(Some(Value::Object(self.worksheet_object(sheet)))),
            ("application", []) => Ok(Some(Value::Object(APPLICATION_OBJECT))),
            ("creator", []) => Ok(Some(Value::Long(XL_CREATOR_CODE))),
            ("count", []) => Ok(Some(Value::Long(chart_shapes(slide).count() as i32))),
            ("shaperange", []) => {
                let ids: Vec<_> = chart_shapes(slide).take(MAX_RANGE_OBJECTS + 1)
                    .map(|shape| shape.id).collect();
                if ids.is_empty() {
                    return Err(missing_chart());
                }
                if ids.len() > MAX_RANGE_OBJECTS {
                    return Err(HostError::new(28, "VBA chart object limit exceeded"));
                }
                self.ranges.shapes.register_range(sheet, ids).map(Some)
            }
            ("item", [] | [Value::Missing]) => {
                Err(HostError::new(449, "ChartObjects.Item requires Index"))
            }
            ("item", [Value::Array(_)]) => Err(HostError::new(445, "Chart groups are unsupported")),
            ("item", [index]) => {
                let shape = match index {
                    Value::Text(name) => {
                        let name = name.to_lowercase();
                        chart_shapes(slide).enumerate().find_map(|(index, shape)| {
                            (chart_name(slide, index, shape.id).to_lowercase() == name)
                                .then_some(shape)
                        })
                    }
                    index => chart_shapes(slide)
                        .nth(excel_index(index, MAX_RANGE_OBJECTS as u32 - 1)? as usize),
                }
                .ok_or_else(missing_chart)?;
                self.embedded_chart(sheet, shape.id).map(Some)
            }
            ("item" | "count" | "shaperange", _) => Err(HostError::new(450, "Invalid ChartObjects arguments")),
            _ => Ok(None),
        }
    }

    fn add_embedded_chart(&mut self, sheet: SlideId, args: &[Value]) -> Result<Value, HostError> {
        if self.debugger.is_some() {
            return Err(HostError::new(70, "Workbook copy debugging cannot register new chart parts"));
        }
        if args.len() > 4 {
            return Err(HostError::new(
                450,
                "ChartObjects.Add requires four arguments",
            ));
        }
        if args.len() < 4 || args.contains(&Value::Missing) {
            return Err(HostError::new(
                449,
                "ChartObjects.Add requires Left, Top, Width and Height",
            ));
        }
        self.require_drawing_edit(sheet)?;
        if self.writes == MAX_CELL_WRITES || self.ranges.charts.len() == MAX_RANGE_OBJECTS {
            return Err(HostError::new(28, "VBA chart object limit exceeded"));
        }
        let slide = self
            .staged
            .presentation()
            .slide(sheet)
            .ok_or_else(missing_chart)?;
        let origin = worksheet_origin(slide);
        let frame = ["left", "top", "width", "height"]
            .into_iter()
            .zip(args)
            .try_fold(EmuRect::default(), |frame, (name, value)| {
                drawing_frame(name, frame, origin, value.clone())
            })?;
        let occupied: HashSet<_> = chart_shapes(slide)
            .enumerate()
            .map(|(index, shape)| chart_name(slide, index, shape.id).to_lowercase())
            .chain(slide.shape_names.values().map(|name| name.to_lowercase()))
            .collect();
        let name = (1..)
            .map(default_chart_name)
            .find(|name| !occupied.contains(&name.to_lowercase()))
            .expect("the worksheet has finitely many shapes");
        let index = slide.shapes.len();
        let source = self.ranges.workbook_source.clone().ok_or_else(|| {
            HostError::new(1004, "Creating a chart requires the workbook file source")
        })?;
        let id = self.document.ids().new_shape_id();
        let mut shape = source
            .new_empty_sheet_chart(self.staged.presentation(), sheet, id, frame)
            .map_err(|error| HostError::new(1004, error.to_string()))?;
        // The template is reopened against the default font metrics. Keep
        // the requested point geometry in the user's current worksheet.
        shape.frame = frame;
        let registration = PendingChart::new(source, id);
        let commands = vec![
            Command::InsertShape {
                slide: sheet,
                shapes: vec![(index, shape)],
            },
            Command::SetShapeName {
                slide: sheet,
                shape: id,
                name,
            },
        ];
        self.staged
            .execute(commands.clone())
            .map_err(|error| HostError::new(1004, error.to_string()))?;
        self.pending_charts.push(registration);
        self.commands.extend(commands);
        self.writes += 1;
        self.embedded_chart(sheet, id)
    }

    pub(super) fn enumerate_chart_objects(
        &mut self,
        sheet: SlideId,
    ) -> Result<Option<Vec<Value>>, HostError> {
        let slide = self.drawing_slide(sheet).map_err(|_| missing_chart())?;
        let shapes = chart_shapes(slide)
            .take(MAX_RANGE_OBJECTS + 1)
            .map(|shape| shape.id)
            .collect::<Vec<_>>();
        if shapes.len() > MAX_RANGE_OBJECTS {
            return Err(HostError::new(28, "VBA chart object limit exceeded"));
        }
        shapes
            .into_iter()
            .map(|shape| self.embedded_chart(sheet, shape))
            .collect::<Result<_, _>>()
            .map(Some)
    }

    fn delete_embedded_charts(
        &mut self,
        sheet: SlideId,
        id: Option<ShapeId>,
        args: &[Value],
    ) -> Result<Value, HostError> {
        if !args.is_empty() {
            return Err(HostError::new(450, "Delete takes no arguments"));
        }
        self.require_drawing_edit(sheet)?;
        let slide = self.drawing_slide(sheet).map_err(|_| missing_chart())?;
        let charts: Vec<_> = chart_shapes(slide)
            .filter(|chart| id.is_none_or(|id| chart.id == id))
            .map(|chart| chart.id)
            .collect();
        if charts.is_empty() {
            return if id.is_some() {
                Err(missing_chart())
            } else {
                Ok(Value::Empty)
            };
        }
        if slide
            .groups
            .iter()
            .any(|group| charts.iter().any(|id| group.contains_shape(*id)))
        {
            return Err(HostError::new(1004, "This chart is inside a drawing group"));
        }
        self.write_worksheet_shape_command(sheet, Command::DeleteShape {
            slide: sheet,
            shapes: charts,
            with_attached: false,
        })?;
        Ok(Value::Empty)
    }

    pub(super) fn chart_member(
        &mut self,
        object: ObjectHandle,
        name: &str,
        args: &[Value],
    ) -> Result<Option<Value>, HostError> {
        if let Some(scope) = self.series_collection_scope(object) {
            return self.series_collection_member(scope, name, args);
        }
        if let Some((slot, index)) = self.series_identity(object) {
            if name == "points" {
                return self.chart_points(slot, index, args);
            }
            if name == "datalabels" {
                return self.series_labels(slot, index, args);
            }
            if name == "applydatalabels" {
                return self.apply_series_labels(slot, Some(index), args);
            }
            return self.series_member(slot, index, name, args);
        }
        if let Some((slot, index)) = self.labels_identity(object) {
            return self.label_property(slot, index, name, args);
        }
        if self.point_object_type(object).is_some() {
            return self.chart_point_member(object, name, args);
        }
        if let Some(slot) = self.axis_collection(object) {
            return self.axis_collection_member(slot, name, args);
        }
        if let Some(axis) = self.axis_identity(object) {
            return self.axis_member(axis, name, args);
        }
        if let Some(area) = self.chart_area_identity(object) {
            return self.chart_area_member(area, name, args);
        }
        if let Some(scope) = self.chart_group_collection(object) {
            return self.chart_group_collection_member(scope, name, args);
        }
        if let Some(group) = self.chart_group_identity(object) {
            return self.chart_group_member(group, name, args);
        }
        if let Some(slot) = self.chart_data_table(object) {
            return self.chart_data_table_member(slot, name, args);
        }
        if let Some((slot, part)) = self.chart_font(object) {
            return self.chart_font_member(slot, part, name, args);
        }
        let ((sheet, id), kind) = self.chart_identity(object).ok_or_else(missing_chart)?;
        if matches!(kind, Kind::Chart) {
            if name == "applydatalabels" {
                return self.apply_series_labels((object.0 - OBJECT_BASE) / 4, None, args);
            }
            if matches!(name, "pie3dgroup" | "surfacegroup") {
                return self.chart_three_dimensional_group((object.0 - OBJECT_BASE) / 4, name, args);
            }
            let family = groups::GroupFamily::from_method(name);
            if name == "chartgroups" || family.is_some() {
                return self.chart_groups((object.0 - OBJECT_BASE) / 4, family, args);
            }
        }
        if matches!(kind, Kind::Chart) && name == "pivotlayout" && args.is_empty() {
            return self.chart_pivot_layout(sheet, id).map(Some);
        }
        if matches!(kind, Kind::Chart) && name == "axes" {
            return self.chart_axes((object.0 - OBJECT_BASE) / 4, args);
        }
        if matches!(kind, Kind::Chart) && name == "hasaxis" {
            return self.chart_has_axis((object.0 - OBJECT_BASE) / 4, args);
        }
        if matches!(kind, Kind::Embedded) && name == "delete" {
            return self.delete_embedded_charts(sheet, Some(id), args).map(Some);
        }
        if matches!(kind, Kind::Chart) && name == "seriescollection" {
            let slot = (object.0 - OBJECT_BASE) / 4;
            return self.series_collection(SeriesScope { chart: slot, group: None }, args);
        }
        if matches!(kind, Kind::Chart) && name == "evaluate" {
            if let [Value::Text(source)] = args {
                let name = source.trim().to_ascii_lowercase();
                let property = match name.as_str() {
                    "legend" => Some("legend"),
                    "chart title" => Some("charttitle"),
                    "chart area" => Some("chartarea"),
                    "plot area" => Some("plotarea"),
                    _ => None,
                };
                if let Some(property) = property {
                    return self.chart_member(object, property, &[]);
                }
                if let Some(index) = name
                    .strip_prefix("series ")
                    .and_then(|index| index.trim().parse::<i32>().ok())
                {
                    let chart = (object.0 - OBJECT_BASE) / 4;
                    return self.series_collection(
                        SeriesScope { chart, group: None },
                        &[Value::Long(index)],
                    );
                }
            }
            return self.evaluate(sheet, args);
        }
        if matches!(kind, Kind::Chart) && name == "setsourcedata" {
            return self.set_chart_source_data(sheet, id, args).map(Some);
        }
        if !args.is_empty() {
            return Err(HostError::new(450, "Chart properties take no arguments"));
        }
        let slide = self.drawing_slide(sheet).map_err(|_| missing_chart())?;
        let shape = slide.shape(id).ok_or_else(missing_chart)?;
        let ShapeKind::Chart(chart) = &shape.kind else {
            return Err(missing_chart());
        };
        if matches!(kind, Kind::Embedded) && name == "shaperange" {
            return self.ranges.shapes.register_range(sheet, vec![id]).map(Some);
        }
        let value = match (kind, name) {
            (Kind::Embedded, "parent") => Value::Object(self.worksheet_object(sheet)),
            (Kind::Embedded, "chart") => Value::Object(ObjectHandle(object.0 + 1)),
            (Kind::Embedded, "height") => points(shape.frame.height),
            (Kind::Embedded, "width") => points(shape.frame.width),
            (Kind::Embedded, "topleftcell" | "bottomrightcell") => {
                return self.drawing_corner_cell(
                    sheet, shape.frame, worksheet_origin(slide), name == "bottomrightcell",
                );
            }
            (Kind::Embedded, "left" | "top") => {
                let origin = worksheet_origin(slide);
                if name == "left" {
                    points(shape.frame.x - origin.x)
                } else {
                    points(shape.frame.y - origin.y)
                }
            }
            (Kind::Embedded, "visible") => Value::Boolean(!slide.hidden_shapes.contains(&id)),
            (Kind::Embedded, "placement") => {
                let placement = slide.shape_placements.get(&id).copied().unwrap_or_default();
                Value::Long(match placement {
                    ObjectPlacement::MoveAndSize => 1,
                    ObjectPlacement::MoveOnly => 2,
                    ObjectPlacement::Free => 3,
                })
            }
            (Kind::Embedded, "printobject") => {
                Value::Boolean(slide.shape_prints.get(&id).copied().unwrap_or(true))
            }
            (Kind::Embedded, "index" | "name") => {
                let index = chart_shapes(slide)
                    .position(|shape| shape.id == id)
                    .ok_or_else(missing_chart)?;
                if name == "index" {
                    Value::Long(index as i32 + 1)
                } else {
                    Value::Text(chart_name(slide, index, id))
                }
            }
            (Kind::Chart | Kind::Title, "parent") => Value::Object(ObjectHandle(object.0 - 1)),
            (Kind::Legend, "parent") => Value::Object(ObjectHandle(object.0 - 2)),
            (Kind::Chart, "charttype") => Value::Long(chart_type::code(chart)?),
            (Kind::Chart, "hastitle") => Value::Boolean(chart.title.is_some()),
            (Kind::Chart, "haslegend") => Value::Boolean(chart.legend.is_some()),
            (Kind::Chart, "hasdatatable") => Value::Boolean(chart.data_table.is_some()),
            (Kind::Chart, "datatable") => {
                chart.data_table.ok_or_else(data_table::missing_data_table)?;
                data_table::object((object.0 - OBJECT_BASE) / 4)
            }
            (Kind::Chart, "chartarea") => {
                areas::AreaPart::ChartArea.object((object.0 - OBJECT_BASE) / 4)
            }
            (Kind::Chart, "plotarea") => {
                areas::AreaPart::PlotArea.object((object.0 - OBJECT_BASE) / 4)
            }
            (Kind::Chart, "plotvisibleonly") => Value::Boolean(chart.plot_vis_only),
            (Kind::Chart, "plotby") => Value::Long(if chart_plots_by_columns(chart) {
                XL_COLUMNS
            } else {
                XL_ROWS
            }),
            (Kind::Chart, "displayblanksas") => {
                Value::Long(match chart.disp_blanks_as.unwrap_or_default() {
                    DispBlanksAs::Gap => XL_NOT_PLOTTED,
                    DispBlanksAs::Zero => XL_ZERO,
                    DispBlanksAs::Span => XL_INTERPOLATED,
                })
            }
            (Kind::Chart, "name") => {
                let index = chart_shapes(slide)
                    .position(|shape| shape.id == id)
                    .ok_or_else(missing_chart)?;
                let name = chart_name(slide, index, id);
                Value::Text(match &slide.name {
                    Some(sheet) => format!("{sheet} {name}"),
                    None => name,
                })
            }
            (Kind::Chart, "legend") => {
                chart.legend.as_ref().ok_or_else(missing_chart)?;
                Value::Object(ObjectHandle(object.0 + 2))
            }
            (Kind::Title | Kind::Legend, "font") => {
                let slot = (object.0 - OBJECT_BASE) / 4;
                let part = if matches!(kind, Kind::Title) {
                    fonts::TextPart::Title
                } else {
                    fonts::TextPart::Legend
                };
                part.style(chart)?;
                part.font(slot)
            }
            (Kind::Legend, "position") => Value::Long(legend_position(
                chart.legend.as_ref().ok_or_else(missing_chart)?,
            )),
            (Kind::Chart, "charttitle") => {
                chart.title.as_ref().ok_or_else(missing_chart)?;
                Value::Object(ObjectHandle(object.0 + 1))
            }
            (Kind::Title, "caption" | "text") => {
                Value::Text(chart.title.as_ref().ok_or_else(missing_chart)?.text.clone())
            }
            (_, "application") => Value::Object(APPLICATION_OBJECT),
            (_, "creator") => Value::Long(XL_CREATOR_CODE),
            _ => return Ok(None),
        };
        Ok(Some(value))
    }

    fn set_chart_source_data(
        &mut self,
        sheet: SlideId,
        id: ShapeId,
        args: &[Value],
    ) -> Result<Value, HostError> {
        if args.len() > 2 {
            return Err(HostError::new(
                450,
                "SetSourceData accepts Source and PlotBy",
            ));
        }
        let object = match args.first() {
            Some(Value::Object(object)) => *object,
            Some(Value::Missing) | None => {
                return Err(HostError::new(449, "SetSourceData requires Source"));
            }
            _ => return Err(HostError::new(13, "SetSourceData requires a Range")),
        };
        self.require_drawing_edit(sheet)?;
        let range = self.range(object)?;
        let ([area], false) = (range.areas.as_ref(), range.view == RangeView::Areas) else {
            return Err(HostError::new(
                1004,
                "Chart source data requires a contiguous range",
            ));
        };
        if range_count(*area) > MAX_RANGE_INSPECT_CELLS {
            return Err(HostError::new(28, "Chart source range exceeds the execution limit"));
        }
        let book = self.staged.presentation();
        let worksheet = ibis_doc_model::sheet_calc::worksheet_tabs(book)
            .find_map(|(sheet, name)| (sheet == Some(range.worksheet)).then_some(name))
            .ok_or_else(|| HostError::new(1004, "Chart source worksheet is unavailable"))?;
        let worksheet = ibis_formats::quote_sheet(worksheet);
        let by_columns = plot_direction(args.get(1))?
            .unwrap_or_else(|| ibis_formats::preferred_series_columns(book, &worksheet, *area));
        self.replace_chart_source_data(sheet, id, &worksheet, *area, by_columns)?;
        Ok(Value::Empty)
    }

    fn set_chart_plot_direction(
        &mut self,
        sheet: SlideId,
        id: ShapeId,
        value: &Value,
    ) -> Result<(), HostError> {
        let by_columns = plot_direction(Some(value))?
            .ok_or_else(|| HostError::new(1004, "Invalid PlotBy value"))?;
        let chart = self.chart_on_sheet(sheet, id)?;
        if chart.is_pivot_chart() {
            return Err(HostError::new(1004, "PivotChart.PlotBy is read-only"));
        }
        if chart_plots_by_columns(chart) == by_columns {
            return Ok(());
        }
        if chart.cell_refs.iter().any(|series| series.values.is_none()) {
            return Err(HostError::new(1004, "PlotBy requires linked chart series"));
        }
        let (worksheet, range, _) = ibis_formats::sheet_chart_data_range(chart)
            .ok_or_else(|| HostError::new(1004, "PlotBy requires one worksheet data range"))?;
        if range_count(range) > MAX_RANGE_INSPECT_CELLS {
            return Err(HostError::new(28, "Chart source range exceeds the execution limit"));
        }
        self.replace_chart_source_data(sheet, id, &worksheet, range, by_columns)
    }

    fn chart_on_sheet(&self, sheet: SlideId, id: ShapeId) -> Result<&Chart, HostError> {
        let shape = self.drawing_slide(sheet).map_err(|_| missing_chart())?
            .shape(id)
            .ok_or_else(missing_chart)?;
        match &shape.kind {
            ShapeKind::Chart(chart) => Ok(chart),
            _ => Err(missing_chart()),
        }
    }

    fn replace_chart_source_data(
        &mut self,
        sheet: SlideId,
        id: ShapeId,
        worksheet: &str,
        range: CellRange,
        by_columns: bool,
    ) -> Result<(), HostError> {
        let book = self.staged.presentation();
        let chart = self.chart_on_sheet(sheet, id)?;
        if chart.ex.is_some()
            || chart.is_pivot_chart()
            || chart.groups.iter().any(|group| matches!(group.kind, ChartType::Stock { .. }))
        {
            return Err(HostError::new(
                445,
                "Changing the chart data range is unavailable for this chart type",
            ));
        }
        let references = if chart
            .groups
            .iter()
            .any(|group| matches!(group.kind, ChartType::Bubble { .. }))
        {
            ibis_formats::bubble_refs_for_range(book, worksheet, range, by_columns)
        } else if chart
            .groups
            .iter()
            .any(|group| matches!(group.kind, ChartType::Scatter { .. }))
        {
            ibis_formats::scatter_refs_for_range(book, worksheet, range, by_columns)
        } else {
            ibis_formats::refs_for_range(book, worksheet, range, by_columns)
        }
        .filter(|refs| refs.len() <= SERIES_PER_CHART as usize)
        .ok_or_else(|| HostError::new(1004, "The range cannot supply chart series"))?;
        let mut updated = Chart::clone(chart);
        for (series, source) in updated
            .groups
            .iter_mut()
            .flat_map(|group| group.series.iter_mut())
            .zip(&references)
        {
            if source.name.is_none() {
                series.name.clear();
            }
        }
        let updated = ibis_formats::sheet_chart_from_data(&updated, book, &references);
        if updated
            .groups
            .iter()
            .map(|group| group.series.len())
            .sum::<usize>()
            != references.len()
        {
            return Err(HostError::new(
                1004,
                "The chart cannot hold the selected series",
            ));
        }
        if updated != *chart {
            self.write_worksheet_shape_command(sheet, Command::SetShapeKind {
                slide: sheet,
                shape: id,
                kind: Box::new(ShapeKind::Chart(Box::new(updated))),
            })?;
        }
        Ok(())
    }

    pub(super) fn set_chart_member(
        &mut self,
        object: ObjectHandle,
        name: &str,
        args: &[Value],
        value: Value,
    ) -> Result<(), HostError> {
        if let Some((slot, index)) = self.series_identity(object) {
            if args.is_empty() {
                match name {
                    "hasdatalabels" => return self.set_series_has_labels(slot, index, value),
                    "hasleaderlines" => return self.set_pie_leader_lines(slot, index, value),
                    _ => {}
                }
            }
            return self.set_chart_series_member(slot, index, name, args, value);
        }
        if let Some((slot, index)) = self.labels_identity(object) {
            return self.set_label_property(slot, index, name, args, value);
        }
        if self.point_object_type(object).is_some() {
            return self.set_chart_point_member(object, name, args, value);
        }
        if let Some(axis) = self.axis_identity(object) {
            return self.set_axis_member(axis, name, args, value);
        }
        if let Some(area) = self.chart_area_identity(object) {
            return self.set_chart_area_member(area, name, args, value);
        }
        if let Some(group) = self.chart_group_identity(object) {
            return self.set_chart_group_member(group, name, args, value);
        }
        if let Some(slot) = self.chart_data_table(object) {
            return self.set_chart_data_table_member(slot, name, args, value);
        }
        if let Some((slot, part)) = self.chart_font(object) {
            return self.set_chart_font_member(slot, part, name, args, value);
        }
        let ((sheet, id), kind) = self.chart_identity(object).ok_or_else(missing_chart)?;
        if matches!(kind, Kind::Chart) && name == "hasaxis" {
            return self.set_chart_has_axis((object.0 - OBJECT_BASE) / 4, args, value);
        }
        if matches!(kind, Kind::Chart) && name == "hasdatatable" {
            data_table::check_args(args)?;
            let shown = address_flag(Some(&value), true)?;
            return self.set_chart_data_table_shown((object.0 - OBJECT_BASE) / 4, shown);
        }
        if !args.is_empty() {
            return Err(HostError::new(450, "Chart properties take no arguments"));
        }
        self.require_drawing_edit(sheet)?;
        let slide = self.drawing_slide(sheet).map_err(|_| missing_chart())?;
        let shape = slide.shape(id).ok_or_else(missing_chart)?;
        let ShapeKind::Chart(chart) = &shape.kind else {
            return Err(missing_chart());
        };
        let command = match (kind, name) {
            (Kind::Embedded, "left" | "top" | "width" | "height") => {
                let frame = drawing_frame(name, shape.frame, worksheet_origin(slide), value)?;
                if frame == shape.frame {
                    return Ok(());
                }
                Command::SetFrame {
                    slide: sheet,
                    frames: vec![(id, frame)],
                    with_attached: true,
                }
            }
            (Kind::Embedded, "visible") => {
                let hidden = !address_flag(Some(&value), true)?;
                if hidden == slide.hidden_shapes.contains(&id) {
                    return Ok(());
                }
                Command::SetShapeHidden {
                    slide: sheet,
                    shape: id,
                    hidden,
                }
            }
            (Kind::Embedded, "printobject") => {
                let print = address_flag(Some(&value), true)?;
                if print == slide.shape_prints.get(&id).copied().unwrap_or(true) {
                    return Ok(());
                }
                Command::SetShapePrint {
                    slide: sheet,
                    shape: id,
                    print,
                }
            }
            (Kind::Embedded, "placement") => {
                let position = range_geometry_argument(Some(&value))?;
                let placement = position
                    .and_then(|value| usize::try_from(value).ok())
                    .and_then(|index| index.checked_sub(1))
                    .and_then(|index| PLACEMENTS.get(index))
                    .map(|(_, placement)| *placement)
                    .ok_or_else(|| HostError::new(1004, "Invalid chart placement"))?;
                if placement == slide.shape_placements.get(&id).copied().unwrap_or_default() {
                    return Ok(());
                }
                Command::SetShapePlacement {
                    slide: sheet,
                    shape: id,
                    placement,
                }
            }
            (Kind::Chart, "charttype") => {
                let Some(updated) = chart_type::set(chart, &value)? else { return Ok(()); };
                Command::SetShapeKind {
                    slide: sheet,
                    shape: id,
                    kind: Box::new(ShapeKind::Chart(Box::new(updated))),
                }
            }
            (Kind::Chart, "plotby") => return self.set_chart_plot_direction(sheet, id, &value),
            (Kind::Chart, "plotvisibleonly" | "displayblanksas") => {
                if chart.ex.is_some() {
                    return Err(HostError::new(
                        445,
                        "This chart type does not support the plot setting",
                    ));
                }
                let updated = if name == "plotvisibleonly" {
                    let visible_only = address_flag(Some(&value), true)?;
                    if visible_only == chart.plot_vis_only {
                        return Ok(());
                    }
                    let mut updated = Chart::clone(chart);
                    updated.plot_vis_only = visible_only;
                    ibis_doc_model::chart_refresh::rebuilt_linked(
                        self.staged.presentation(),
                        updated,
                    )
                } else {
                    let display = match range_geometry_argument(Some(&value))?
                        .and_then(|number| i32::try_from(number).ok())
                    {
                        Some(XL_NOT_PLOTTED) => DispBlanksAs::Gap,
                        Some(XL_ZERO) => DispBlanksAs::Zero,
                        Some(XL_INTERPOLATED) => DispBlanksAs::Span,
                        _ => return Err(HostError::new(1004, "Invalid DisplayBlanksAs value")),
                    };
                    if display == chart.disp_blanks_as.unwrap_or_default() {
                        return Ok(());
                    }
                    let mut updated = Chart::clone(chart);
                    updated.disp_blanks_as = Some(display);
                    updated
                };
                Command::SetShapeKind {
                    slide: sheet,
                    shape: id,
                    kind: Box::new(ShapeKind::Chart(Box::new(updated))),
                }
            }
            (Kind::Chart, "hastitle" | "haslegend")
            | (Kind::Title, "caption" | "text")
            | (Kind::Legend, "position") => {
                let mut updated = Chart::clone(chart);
                if name == "haslegend" {
                    if address_flag(Some(&value), false)? {
                        updated.legend.get_or_insert_with(|| Legend {
                            source_position: Some(LegendPosition::Right),
                            side: Side::Right,
                            overlay: Some(false),
                            layout: None,
                            text: ChartText {
                                size: 900,
                                ..Default::default()
                            },
                            hidden: Vec::new(),
                        });
                    } else {
                        updated.legend = None;
                    }
                } else if name == "position" {
                    let legend = updated.legend.as_mut().ok_or_else(missing_chart)?;
                    let position = range_geometry_argument(Some(&value))?;
                    if position == Some(i64::from(LEGEND_CUSTOM)) && legend.layout.is_some() {
                        return Ok(());
                    }
                    let (_, _, source, side) = LEGEND_POSITIONS
                        .iter()
                        .find(|(_, code, _, _)| position == Some(i64::from(*code)))
                        .ok_or_else(|| HostError::new(1004, "Invalid chart legend position"))?;
                    legend.source_position = Some(*source);
                    legend.side = *side;
                    legend.layout = None;
                } else if name == "hastitle" {
                    if address_flag(Some(&value), false)? {
                        updated.title.get_or_insert_with(|| ChartTitle {
                            text: "Chart Title".into(),
                            style: ChartText {
                                size: 1400,
                                ..Default::default()
                            },
                            at: None,
                        });
                    } else {
                        updated.title = None;
                    }
                } else {
                    let Value::Text(text) = value else {
                        return Err(HostError::new(13, "ChartTitle requires text"));
                    };
                    updated.title.as_mut().ok_or_else(missing_chart)?.text = text;
                }
                if updated == **chart {
                    return Ok(());
                }
                Command::SetShapeKind {
                    slide: sheet,
                    shape: id,
                    kind: Box::new(ShapeKind::Chart(Box::new(updated))),
                }
            }
            _ => {
                return Err(HostError::new(
                    438,
                    "Chart property is unavailable for assignment",
                ));
            }
        };
        self.write_worksheet_shape_command(sheet, command)
    }

    fn set_chart_series_member(
        &mut self,
        slot: u64,
        index: usize,
        name: &str,
        args: &[Value],
        value: Value,
    ) -> Result<(), HostError> {
        if !args.is_empty() {
            return Err(HostError::new(450, "Series properties take no arguments"));
        }
        let (sheet, id) = self.ranges.charts[slot as usize];
        self.require_drawing_edit(sheet)?;
        let chart = self.chart_at_slot(slot).ok_or_else(missing_chart)?;
        if chart.ex.is_some()
            || chart.is_pivot_chart()
            || chart
                .groups
                .iter()
                .any(|group| matches!(group.kind, ChartType::Stock { .. }))
        {
            return Err(HostError::new(
                445,
                "Series edits are unavailable for this chart type",
            ));
        }
        let mut updated = chart.clone();
        let series_count = chart
            .groups
            .iter()
            .map(|group| group.series.len())
            .sum::<usize>();
        updated
            .cell_refs
            .resize_with(series_count, Default::default);
        let reference = updated.cell_refs.get_mut(index).ok_or_else(missing_chart)?;
        let (order, kind, series) = updated
            .groups
            .iter_mut()
            .flat_map(|group| {
                let kind = group.kind;
                group.series.iter_mut().enumerate().map(move |(order, series)| (order, kind, series))
            })
            .nth(index)
            .ok_or_else(missing_chart)?;
        let relink = match (name, value) {
            ("markerstyle" | "markersize", value) => {
                markers::set(kind, series, name, &value)?;
                false
            }
            ("formula" | "formulalocal" | "formular1c1" | "formular1c1local", Value::Text(formula)) => {
                let r1c1 = name.contains("r1c1");
                let (formula, local) = if name.ends_with("local") {
                    let settings = super::formula_local::Separators::for_host(self);
                    (settings.invariant_references(formula, r1c1), series_formula::local_name(settings.axis_letters()))
                } else {
                    (formula, "SERIES")
                };
                let formula = if r1c1 {
                    ibis_calc::formula::absolute_formula_from_r1c1(&formula)
                        .ok_or_else(|| HostError::new(1004, "Series formula requires absolute references"))?
                } else {
                    formula
                };
                series_formula::write(
                    self.staged.presentation(), sheet, &formula, local, series, reference,
                    series_formula::Plot {
                        kind,
                        order: order + 1,
                        multi_level_axis: chart.axes.iter().any(|axis| !axis.category_levels.is_empty()),
                    },
                )?;
                true
            }
            ("name", Value::Text(label)) => {
                if let Some(formula) = label.strip_prefix('=') {
                    let (title, reference_text) =
                        series_title_reference(self.staged.presentation(), formula)?;
                    series.name = title;
                    reference.name = Some(reference_text);
                } else {
                    series.name = label;
                    reference.name = None;
                }
                false
            }
            ("values" | "xvalues", Value::Object(range)) => {
                let formula = Some(self.chart_series_range_reference(range)?);
                if name == "values" {
                    reference.values = formula;
                } else {
                    reference.categories = formula;
                    series.literal_categories = None;
                }
                true
            }
            ("bubblesizes", Value::Text(formula)) if matches!(kind, ChartType::Bubble { .. }) => {
                let invalid = || HostError::new(1004, "BubbleSizes requires an R1C1 reference to one worksheet row or column");
                let r1c1 = formula.strip_prefix('=').unwrap_or(&formula);
                let absolute = ibis_calc::formula::r1c1_reference_to_a1(r1c1, None).ok_or_else(invalid)?;
                let (source, area) = ibis_formats::parse_ref(&absolute).ok_or_else(invalid)?;
                if (area.first_row != area.last_row && area.first_column != area.last_column)
                    || range_count(area) > MAX_RANGE_INSPECT_CELLS
                    || ibis_formats::sheet_of(self.staged.presentation(), &source).is_none()
                {
                    return Err(invalid());
                }
                reference.sizes = Some(ibis_formats::format_ref(&source, area));
                true
            }
            ("bubblesizes", _) if !matches!(kind, ChartType::Bubble { .. }) => {
                return Err(HostError::new(1004, "BubbleSizes requires a bubble chart"));
            }
            ("values", Value::Array(values)) => {
                series.values = numeric_points(&values)?;
                reference.values = None;
                false
            }
            ("xvalues", Value::Array(values)) => {
                if matches!(kind, ChartType::Scatter { .. } | ChartType::Bubble { .. }) {
                    series.x_values = numeric_points(&values)?;
                } else {
                    if chart
                        .axes
                        .iter()
                        .any(|axis| !axis.category_levels.is_empty())
                    {
                        return Err(HostError::new(
                            445,
                            "Literal XValues cannot replace a multi-level category axis",
                        ));
                    }
                    let (labels, literals) = literal_category_points(&values)?;
                    series.categories = labels;
                    series.literal_categories = Some(literals);
                }
                reference.categories = None;
                false
            }
            ("formula" | "formulalocal" | "formular1c1" | "formular1c1local" | "name" | "values" | "xvalues" | "bubblesizes", _) => {
                return Err(HostError::new(13, "Invalid series property value"));
            }
            _ => return Err(HostError::new(438, "Unsupported series property")),
        };
        if relink {
            updated =
                ibis_doc_model::chart_refresh::rebuilt_linked(self.staged.presentation(), updated);
        }
        if updated == *chart {
            return Ok(());
        }
        self.write_worksheet_shape_command(sheet, Command::SetShapeKind {
            slide: sheet,
            shape: id,
            kind: Box::new(ShapeKind::Chart(Box::new(updated))),
        })
    }

    fn chart_series_range_reference(&self, object: ObjectHandle) -> Result<String, HostError> {
        let range = self.range(object)?;
        let ([area], false) = (range.areas.as_ref(), range.view == RangeView::Areas) else {
            return Err(HostError::new(
                1004,
                "A series requires a single worksheet range",
            ));
        };
        if (area.first_row != area.last_row && area.first_column != area.last_column)
            || range_count(*area) > MAX_RANGE_INSPECT_CELLS
        {
            return Err(HostError::new(
                1004,
                "A series requires a bounded row or column",
            ));
        }
        let worksheet = ibis_doc_model::sheet_calc::worksheet_tabs(self.staged.presentation())
            .find_map(|(sheet, name)| (sheet == Some(range.worksheet)).then_some(name))
            .ok_or_else(|| HostError::new(1004, "Series source worksheet is unavailable"))?;
        Ok(ibis_formats::format_ref(
            &ibis_formats::quote_sheet(worksheet),
            *area,
        ))
    }

    pub(super) fn write_drawing_command(&mut self, command: Command) -> Result<(), HostError> {
        if self.writes == MAX_CELL_WRITES {
            return Err(HostError::new(28, "VBA write limit exceeded"));
        }
        self.staged
            .execute(vec![command.clone()])
            .map_err(|error| HostError::new(1004, error.to_string()))?;
        self.commands.push(command);
        self.writes += 1;
        Ok(())
    }
}

fn plot_direction(value: Option<&Value>) -> Result<Option<bool>, HostError> {
    match range_geometry_argument(value)? {
        None => Ok(None),
        Some(value) if value == i64::from(XL_ROWS) => Ok(Some(false)),
        Some(value) if value == i64::from(XL_COLUMNS) => Ok(Some(true)),
        _ => Err(HostError::new(1004, "Invalid PlotBy value")),
    }
}

fn chart_plots_by_columns(chart: &Chart) -> bool {
    chart.is_pivot_chart()
        || ibis_formats::sheet_chart_data_range(chart).is_none_or(|(_, _, by_columns)| by_columns)
}

fn chart_array_elements(array: &VbaArray) -> Result<impl Iterator<Item = Value> + '_, HostError> {
    let [(start, end)] = array.bounds() else {
        return Err(HostError::new(
            1004,
            "A series requires a one-dimensional array",
        ));
    };
    if start > end || i64::from(*end) - i64::from(*start) >= MAX_RANGE_INSPECT_CELLS as i64 {
        return Err(HostError::new(1004, "Invalid series array length"));
    }
    Ok((*start..=*end).map(|index| array.value_at(&[index]).unwrap_or(Value::Empty)))
}

fn numeric_points(array: &VbaArray) -> Result<Vec<Option<ibis_doc_model::Number>>, HostError> {
    chart_array_elements(array)?
        .map(|value| match value {
            Value::Empty => Ok(None),
            value => value
                .worksheet_number()
                .map(|number| Some(ibis_doc_model::Number(number)))
                .ok_or_else(|| HostError::new(13, "The series requires numeric points")),
        })
        .collect()
}

fn literal_category_points(array: &VbaArray) -> Result<(Vec<String>, CategoryLiterals), HostError> {
    let numeric = chart_array_elements(array)?
        .find(|value| !matches!(value, Value::Empty))
        .is_some_and(|value| value.worksheet_number().is_some());
    if numeric {
        let values = numeric_points(array)?;
        let format = "General".to_owned();
        let labels = values
            .iter()
            .map(|point| {
                point.map_or_else(String::new, |number| {
                    ibis_doc_model::format_number(number.0, &format)
                })
            })
            .collect();
        return Ok((labels, CategoryLiterals::Numbers { values, format }));
    }
    let mut bytes = 0;
    let labels = chart_array_elements(array)?
        .map(|value| {
            let text = match value {
                Value::Text(text) => text,
                Value::Empty => String::new(),
                _ => {
                    return Err(HostError::new(
                        13,
                        "Series category labels must use one data type",
                    ));
                }
            };
            bytes += text.len();
            if bytes > MAX_CELL_TEXT_BYTES {
                return Err(HostError::new(28, "Chart category text limit exceeded"));
            }
            Ok(text)
        })
        .collect::<Result<_, _>>()?;
    Ok((labels, CategoryLiterals::Text))
}

fn series_title_reference(
    book: &Presentation,
    reference: &str,
) -> Result<(String, String), HostError> {
    let invalid = || {
        HostError::new(
            1004,
            "The series name must refer to one cell in this workbook",
        )
    };
    let a1 = ibis_calc::formula::r1c1_reference_to_a1(reference, None);
    let (sheet, address) = a1
        .as_deref()
        .unwrap_or(reference)
        .rsplit_once('!')
        .ok_or_else(invalid)?;
    let cell = super::parse_cell(address).ok_or_else(invalid)?;
    let name = sheet
        .strip_prefix('\'')
        .and_then(|name| name.strip_suffix('\''))
        .map_or_else(|| sheet.to_owned(), |name| name.replace("''", "'"))
        .to_lowercase();
    let actual = ibis_doc_model::sheet_calc::worksheet_tabs(book)
        .find_map(|(sheet, candidate)| (sheet.is_some() && candidate.to_lowercase() == name).then_some(candidate))
        .ok_or_else(invalid)?;
    let quoted = ibis_formats::quote_sheet(actual);
    let worksheet = ibis_formats::sheet_of(book, &quoted).ok_or_else(invalid)?;
    let label = worksheet
        .cell(cell.row, cell.column)
        .map(|cell| cell.text.clone())
        .unwrap_or_default();
    let area = super::corners(cell.row, cell.column, cell.row, cell.column);
    Ok((label, ibis_formats::format_ref(&quoted, area)))
}

#[cfg(test)]
mod tests {
    use std::sync::Arc;

    use ibis_doc_model::{Command, Document, EMU_PER_POINT, EmuRect, ShapeKind};
    use ibis_formats::{Kind, NewChartKind, SeriesRefs, blank_file, open};

    use super::super::{WorkbookMacro, run_workbook_macro};

    fn chart_workbook_bytes() -> Vec<u8> {
        chart_workbook_bytes_with_kind(NewChartKind::ClusteredColumn)
    }

    fn chart_workbook_bytes_with_kind(kind: NewChartKind) -> Vec<u8> {
        // Match desktop startup before deriving cell anchors. Otherwise the first
        // renderer in another test can change digit widths between save and reopen.
        crate::render::font_metrics::install_missing_face_metrics();
        let opened = open(blank_file(Kind::Workbook).unwrap()).unwrap();
        let mut workbook = Document::new(opened.presentation);
        let sheet = workbook.presentation().slides[0].id;
        let labels = matches!(kind, NewChartKind::Waterfall | NewChartKind::Pareto | NewChartKind::Funnel);
        if kind == NewChartKind::Histogram || labels {
            run_workbook_macro(&mut workbook, sheet, r#"
Sub Seed()
    Range("A1").Value2 = 4
    Range("A2").Value2 = 9
    Range("B1").Value2 = "First"
    Range("B2").Value2 = "Second"
End Sub
"#, "Seed", &[]).unwrap();
        }
        if kind == NewChartKind::Bubble {
            run_workbook_macro(&mut workbook, sheet, r#"Sub Seed()
    Range("A1:C1").Value2 = Array(4, 1, 15)
    Range("A2:C2").Value2 = Array(9, 2, 30)
End Sub"#, "Seed", &[]).unwrap();
        }
        let origin = workbook.presentation().slides[0].shapes[0].frame;
        let id = workbook.ids().new_shape_id();
        let frame = EmuRect::new(
            origin.x + 72 * EMU_PER_POINT,
            origin.y + 36 * EMU_PER_POINT,
            288 * EMU_PER_POINT,
            144 * EMU_PER_POINT,
        );
        let mut shape = opened
            .source
            .new_sheet_chart(
                workbook.presentation(),
                sheet,
                id,
                frame,
                kind,
                vec![SeriesRefs {
                    values: Some("Sheet1!$A$1:$A$2".into()),
                    categories: (labels || kind == NewChartKind::Bubble).then(|| "Sheet1!$B$1:$B$2".into()),
                    sizes: (kind == NewChartKind::Bubble).then(|| "Sheet1!$C$1:$C$2".into()),
                    ..Default::default()
                }],
            )
            .unwrap();
        if let ShapeKind::Chart(chart) = &mut shape.kind {
            chart.title = None;
            chart.legend = None;
        }
        workbook
            .execute(vec![
                Command::InsertShape {
                    slide: sheet,
                    shapes: vec![(1, shape)],
                },
                Command::SetShapeName {
                    slide: sheet,
                    shape: id,
                    name: "Revenue chart".into(),
                },
            ])
            .unwrap();
        opened
            .source
            .save(workbook.presentation(), Default::default())
            .unwrap()
    }

    #[test]
    fn vba_hidden_chart_resaves_updated_sources_and_keeps_its_identity() {
        let opened = open(chart_workbook_bytes()).unwrap();
        let mut workbook = Document::new(opened.presentation);
        let sheet = workbook.presentation().slides[0].id;
        let code = r#"
Sub HideChart()
    Dim hiddenSheet As Worksheet, plot As ChartObject
    Set hiddenSheet = Worksheets("Sheet1")
    Set plot = hiddenSheet.ChartObjects(1)
    Worksheets.Add After:=hiddenSheet
    hiddenSheet.Visible = False
    plot.Left = 27
    plot.Width = 110
    plot.Chart.HasTitle = True
    plot.Chart.ChartTitle.Text = "Hidden chart title"
    plot.Chart.SeriesCollection(1).Name = "Hidden series"
    hiddenSheet.Range("A1") = 44
    hiddenSheet.Range("A2") = 72
    hiddenSheet.Name = "Hidden chart"
    Debug.Print hiddenSheet.ChartObjects(1) Is plot
    ReadChart
End Sub
Sub ReadChart()
    Dim hiddenSheet As Worksheet, plot As ChartObject, points As Variant
    Set hiddenSheet = Worksheets("Hidden chart")
    Set plot = hiddenSheet.ChartObjects(1)
    points = plot.Chart.SeriesCollection(1).Values
    Debug.Print hiddenSheet.Visible, points(1), points(2)
    Debug.Print plot.Left, plot.Width, plot.Chart.ChartTitle.Text, plot.Chart.SeriesCollection(1).Name
End Sub
"#;
        let output = run_workbook_macro(&mut workbook, sheet, code, "HideChart", &[]).unwrap();
        let formatted = "27\t110\tHidden chart title\tHidden series";
        assert_eq!(output.immediate_output, ["True", "0\t44\t72", formatted]);
        let saved = opened.source.save(workbook.presentation(), Default::default()).unwrap();
        let mut reopened = Document::new(open(saved).unwrap().presentation);
        let visible = reopened.presentation().slides[0].id;
        let output = run_workbook_macro(&mut reopened, visible, code, "ReadChart", &[]).unwrap();
        assert_eq!(output.immediate_output, ["0\t44\t72", formatted]);
    }

    #[test]
    fn vba_hidden_chart_runs_the_shared_copy_probe() {
        let opened = open(blank_file(Kind::Workbook).unwrap()).unwrap();
        let source = Arc::new(opened.source);
        let mut workbook = Document::new(opened.presentation);
        let sheet = workbook.presentation().slides[0].id;
        let code = include_str!("../../../ibis-vba/tests/fixtures/hidden_worksheet_drawings.bas");
        let mut runner = WorkbookMacro::load(code).unwrap();
        runner.set_workbook_source(Some(source.clone()));
        let result = runner.invoke(&mut workbook, sheet, "TraceHiddenWorksheetChartCopy", &[]).unwrap();
        assert_eq!(result.immediate_output, ["Original chart\t7\t9", "Copied chart\t2\tProbeChart\t42\t9"]);
        let saved = source.save(workbook.presentation(), Default::default()).unwrap();
        let mut reopened = Document::new(open(saved).unwrap().presentation);
        let visible = reopened.presentation().slides[0].id;
        let result = run_workbook_macro(&mut reopened, visible, code, "InspectHiddenWorksheetChartCopy", &[]).unwrap();
        assert_eq!(result.immediate_output, ["Copied chart\t2\tProbeChart\t42\t9"]);
    }

    #[test]
    fn vba_hidden_chart_copies_its_series_and_original_chart_xml() {
        let mut package = ibis_ooxml::Package::open(chart_workbook_bytes()).unwrap();
        let original_part = "xl/charts/chart1.xml";
        let doc = package.xml_mut(original_part).unwrap();
        let root = doc.root_element().unwrap();
        let list = doc.append_element(root, "c:extLst");
        let ext = doc.append_element(list, "c:ext");
        doc.set_attr(ext, "uri", "{B063AAB8-FDC1-4B1D-95C9-F03D13B94F62}");
        let payload = doc.append_element(ext, "probe:payload");
        doc.set_attr(payload, "xmlns:probe", "urn:ibis:chart-copy-test");
        doc.set_text(payload, "Keep on copy");
        let style_part = "xl/charts/style1.xml";
        let style = b"<cs:chartStyle xmlns:cs=\"http://schemas.microsoft.com/office/drawing/2012/chartStyle\" id=\"201\"/>";
        package.set_bytes(style_part, style.to_vec());
        package.set_override(style_part, "application/vnd.ms-office.chartstyle+xml").unwrap();
        package.add_relationship(
            original_part,
            "http://schemas.microsoft.com/office/2011/relationships/chartStyle",
            "style1.xml",
            false,
        ).unwrap();

        let opened = open(package.save(Default::default()).unwrap()).unwrap();
        let source = Arc::new(opened.source);
        let mut workbook = Document::new(opened.presentation);
        let sheet = workbook.presentation().slides[0].id;
        let code = r#"
Sub CopySheet()
    Dim original As Worksheet, duplicate As Worksheet, anchor As Worksheet
    Set original = Worksheets("Sheet1")
    Set anchor = Worksheets.Add(After:=original)
    original.Range("A1") = 7
    original.Range("A2") = 9
    original.Visible = xlSheetVeryHidden
    original.Copy After:=anchor
    Set duplicate = Worksheets("Sheet1 (2)")
    duplicate.Range("A1") = 42
    duplicate.ChartObjects(1).Chart.HasTitle = True
    duplicate.ChartObjects(1).Chart.ChartTitle.Text = "Only the copy"
    Debug.Print original.ChartObjects(1) Is duplicate.ChartObjects(1)
    Debug.Print original.ChartObjects(1).Chart.HasTitle
    Report
End Sub
Sub Report()
    Dim duplicate As Worksheet, points As Variant
    Set duplicate = Worksheets("Sheet1 (2)")
    points = duplicate.ChartObjects(1).Chart.SeriesCollection(1).Values
    Debug.Print duplicate.Visible, duplicate.ChartObjects(1).Name, points(1), points(2)
    Debug.Print duplicate.ChartObjects(1).Chart.ChartTitle.Text
End Sub
Sub DeleteOriginal()
    Application.DisplayAlerts = False
    Worksheets("Sheet1").Delete
    Report
End Sub
"#;
        let mut runner = WorkbookMacro::load(code).unwrap();
        runner.set_workbook_source(Some(source.clone()));
        let result = runner.invoke(&mut workbook, sheet, "CopySheet", &[]).unwrap();
        let report = ["2\tRevenue chart\t42\t9", "Only the copy"];
        assert_eq!(result.immediate_output, ["False", "False", report[0], report[1]]);
        let visible = workbook.presentation().slides[0].id;
        assert_eq!(
            runner.invoke(&mut workbook, visible, "DeleteOriginal", &[]).unwrap().immediate_output,
            report,
        );
        let saved = source.save(workbook.presentation(), Default::default()).unwrap();
        let saved_package = ibis_ooxml::Package::open(saved.clone()).unwrap();
        let copied_part = saved_package.names()
            .find(|name| name.starts_with("xl/charts/chart") && name.ends_with(".xml") && *name != original_part)
            .unwrap();
        let xml = saved_package.read(copied_part).unwrap();
        assert!(String::from_utf8_lossy(&xml).contains("Keep on copy"));
        let copied_style = saved_package.relationships(copied_part).unwrap().into_iter()
            .find(|relationship| relationship.kind.ends_with("/chartStyle"))
            .and_then(|relationship| relationship.target_part(copied_part))
            .unwrap();
        assert_ne!(copied_style, style_part);
        assert_eq!(&*saved_package.read(&copied_style).unwrap(), style);
        assert_eq!(saved_package.content_type(&copied_style).unwrap().as_deref(), Some("application/vnd.ms-office.chartstyle+xml"));

        let mut reopened = Document::new(open(saved).unwrap().presentation);
        let visible = reopened.presentation().slides[0].id;
        let result = run_workbook_macro(&mut reopened, visible, code, "Report", &[]).unwrap();
        assert_eq!(result.immediate_output, report);
    }

    #[test]
    fn vba_hidden_chart_ex_copy_rebinds_its_data_and_preserves_the_chart_ex_part() {
        let opened = open(chart_workbook_bytes_with_kind(NewChartKind::Histogram)).unwrap();
        let source = Arc::new(opened.source);
        let mut workbook = Document::new(opened.presentation);
        let sheet = workbook.presentation().slides[0].id;
        let code = r#"
Sub CopyChartEx()
    Dim original As Worksheet, duplicate As Worksheet, anchor As Worksheet
    Set original = Worksheets("Sheet1")
    original.Range("A1") = 4
    original.Range("A2") = 9
    Set anchor = Worksheets.Add(After:=original)
    original.Visible = xlSheetVeryHidden
    original.Copy After:=anchor
    Set duplicate = Worksheets("Sheet1 (2)")
    duplicate.Range("A1") = 81
    Debug.Print original.ChartObjects(1) Is duplicate.ChartObjects(1)
    ReportChartEx
End Sub
Sub ReportChartEx()
    With Worksheets("Sheet1 (2)")
        Debug.Print .Visible, .ChartObjects.Count, .ChartObjects(1).Name
    End With
End Sub
"#;
        let mut runner = WorkbookMacro::load(code).unwrap();
        runner.set_workbook_source(Some(source.clone()));
        let result = runner.invoke(&mut workbook, sheet, "CopyChartEx", &[]).unwrap();
        assert_eq!(result.immediate_output, ["False", "2\t1\tRevenue chart"]);
        let saved = source.save(workbook.presentation(), Default::default()).unwrap();
        let package = ibis_ooxml::Package::open(saved.clone()).unwrap();
        let original = package.read("xl/charts/chartEx1.xml").unwrap();
        let duplicate = package.read("xl/charts/chartEx2.xml").unwrap();
        assert!(String::from_utf8_lossy(&original).contains("Sheet1!$A$1:$A$2"));
        assert!(String::from_utf8_lossy(&duplicate).contains("Sheet1 (2)"));
        assert_eq!(
            package.content_type("xl/charts/chartEx2.xml").unwrap(),
            package.content_type("xl/charts/chartEx1.xml").unwrap(),
        );
        let mut reopened = Document::new(open(saved).unwrap().presentation);
        let visible = reopened.presentation().slides[0].id;
        let result = run_workbook_macro(&mut reopened, visible, code, "ReportChartEx", &[]).unwrap();
        assert_eq!(result.immediate_output, ["2\t1\tRevenue chart"]);
    }

    #[test]
    fn vba_hidden_chart_and_shape_corner_cells_use_the_owning_worksheet() {
        let opened = open(blank_file(Kind::Workbook).unwrap()).unwrap();
        let source = Arc::new(opened.source);
        let mut workbook = Document::new(opened.presentation);
        let sheet = workbook.presentation().slides[0].id;
        let code = include_str!("../../../ibis-vba/tests/fixtures/hidden_worksheet_drawings.bas");
        let expected = ["$B$2\t$C$3", "$D$4\t$E$5", "True\tTrue"];
        let mut runner = WorkbookMacro::load(code).unwrap();
        runner.set_workbook_source(Some(source.clone()));
        let result = runner.invoke(&mut workbook, sheet, "PlaceHiddenDrawingCorners", &[]).unwrap();
        assert_eq!(result.immediate_output, expected);
        let saved = source.save(workbook.presentation(), Default::default()).unwrap();
        let mut reopened = Document::new(open(saved).unwrap().presentation);
        let visible = reopened.presentation().slides[0].id;
        let result = run_workbook_macro(&mut reopened, visible, code, "InspectHiddenDrawingCorners", &[]).unwrap();
        assert_eq!(result.immediate_output, expected);
    }

    #[test]
    fn vba_chart_shape_range_excludes_other_drawings_and_updates_hidden_charts() {
        let opened = open(chart_workbook_bytes()).unwrap();
        let source = Arc::new(opened.source);
        let mut workbook = Document::new(opened.presentation);
        let sheet = workbook.presentation().slides[0].id;
        let code = r#"
Sub HideCharts()
    Dim fixture As Worksheet, chartsOnly As ShapeRange, oneChart As ShapeRange, box As Shape, plot As ChartObject
    Set fixture = Worksheets(1)
    Set plot = fixture.ChartObjects.Add(20, 30, 40, 50)
    Set box = fixture.Shapes.AddShape(msoShapeRectangle, 5, 5, 20, 20)
    Worksheets.Add After:=fixture
    fixture.Visible = xlSheetVeryHidden
    Set chartsOnly = fixture.ChartObjects.ShapeRange
    Set oneChart = plot.ShapeRange
    Debug.Print chartsOnly.Count, oneChart.Count, oneChart(1) Is chartsOnly(2)
    chartsOnly.Visible = msoFalse
    Debug.Print box.Visible
    Report
End Sub
Sub Report()
    Dim fixture As Worksheet
    Set fixture = Worksheets("Sheet1")
    Debug.Print fixture.ChartObjects(1).Visible, fixture.ChartObjects(2).Visible
    Debug.Print fixture.ChartObjects.ShapeRange.Visible
End Sub
"#;
        let mut runner = WorkbookMacro::load(code).unwrap();
        runner.set_workbook_source(Some(source.clone()));
        let result = runner.invoke(&mut workbook, sheet, "HideCharts", &[]).unwrap();
        assert_eq!(result.immediate_output, ["2\t1\tTrue", "-1", "False\tFalse", "0"]);
        let saved = source.save(workbook.presentation(), Default::default()).unwrap();
        let mut reopened = Document::new(open(saved).unwrap().presentation);
        let visible = reopened.presentation().slides[0].id;
        assert_eq!(
            run_workbook_macro(&mut reopened, visible, code, "Report", &[]).unwrap().immediate_output,
            ["False\tFalse", "0"],
        );
    }

    #[test]
    fn vba_chart_points_style_changes_persist_and_do_not_restyle_the_series() {
        let opened = open(chart_workbook_bytes()).unwrap();
        let mut workbook = Document::new(opened.presentation);
        let sheet = workbook.presentation().slides[0].id;
        let code = r#"
Sub Highlight()
    Dim item As Series, points As Points, target As Point
    Range("A1") = 5
    Range("A2") = 12
    Set item = ActiveSheet.ChartObjects(1).Chart.SeriesCollection(1)
    Set points = item.Points
    Set target = points.Item(Index:=2)
    Debug.Print points.Count, target Is item.Points(2), target.Parent Is item
    target.Format.Fill.Solid
    target.Format.Fill.ForeColor.RGB = RGB(12, 34, 56)
    target.Format.Fill.Transparency = 0.25
    On Error Resume Next
    Set target = points(3)
    Debug.Print Err.Number
End Sub
Sub CheckHighlight()
    Dim item As Series
    Set item = ActiveSheet.ChartObjects(1).Chart.SeriesCollection(1)
    Debug.Print item.Points(2).Format.Fill.ForeColor.RGB = RGB(12, 34, 56)
    Debug.Print Abs(item.Points(2).Format.Fill.Transparency - 0.25) < 0.01
    Debug.Print item.Points(1).Format.Fill.ForeColor.RGB <> RGB(12, 34, 56)
End Sub
"#;
        let run = crate::vba_host::run_workbook_macro(&mut workbook, sheet, code, "Highlight", &[]).unwrap();
        assert_eq!(run.immediate_output, ["2\tTrue\tTrue", "1004"]);
        assert_eq!(workbook.undo_len(), 1);
        let bytes = opened.source.save(workbook.presentation(), Default::default()).unwrap();
        let mut document = Document::new(open(bytes).unwrap().presentation);
        let sheet = document.presentation().slides[0].id;
        let result = crate::vba_host::run_workbook_macro(&mut document, sheet, code, "CheckHighlight", &[]).unwrap();
        assert_eq!(result.immediate_output, ["True", "True", "True"]);
    }

    #[test]
    fn vba_individual_chart_data_labels_share_identity_and_round_trip() {
        let opened = open(chart_workbook_bytes()).unwrap();
        let mut workbook = Document::new(opened.presentation);
        let sheet = workbook.presentation().slides[0].id;
        let code = r#"
Sub Edit()
    Dim ser As Series, labels As DataLabels, label As DataLabel
    Range("A1").Value2 = 5
    Range("A2").Value2 = 12
    Set ser = ActiveSheet.ChartObjects(1).Chart.SeriesCollection(1)
    ser.Points(2).HasDataLabel = True
    Set labels = ser.DataLabels
    Set label = labels.Item(Index:=1)
    Debug.Print labels.Count, label Is ser.Points(2).DataLabel
    Debug.Print label Is ser.DataLabels(Index:=1), label.Parent Is ser.Points(2)
    label.Text = "調整済み"
    label.Position = xlLabelPositionCenter
    On Error Resume Next
    Set label = labels(2)
    Debug.Print Err.Number
End Sub
Sub ReadBack()
    Dim ser As Series, label As DataLabel, count As Long
    Set ser = ActiveSheet.ChartObjects(1).Chart.SeriesCollection(1)
    For Each label In ser.DataLabels
        Debug.Print label.Caption, label.AutoText, label.Position
        count = count + 1
    Next
    Debug.Print count, ser.Points(1).HasDataLabel
    ser.Points(2).DataLabel.Delete
    Debug.Print ser.Points(2).HasDataLabel, ser.DataLabels.Count
End Sub
"#;
        let result = crate::vba_host::run_workbook_macro(&mut workbook, sheet, code, "Edit", &[]).unwrap();
        assert_eq!(result.immediate_output, ["1\tTrue", "True\tTrue", "1004"]);
        let bytes = opened.source.save(workbook.presentation(), Default::default()).unwrap();
        let mut restored = Document::new(open(bytes).unwrap().presentation);
        let sheet = restored.presentation().slides[0].id;
        let read = crate::vba_host::run_workbook_macro(&mut restored, sheet, code, "ReadBack", &[]).unwrap();
        assert_eq!(read.immediate_output, ["調整済み\tFalse\t-4108", "1\tFalse", "False\t0"]);
        assert!(restored.undo());
    }

    #[test]
    fn vba_bubble_data_labels_store_series_flags_and_point_overrides() {
        let opened = open(chart_workbook_bytes_with_kind(NewChartKind::Bubble)).unwrap();
        let mut workbook = Document::new(opened.presentation);
        let sheet = workbook.presentation().slides[0].id;
        let code = r#"
Sub Edit()
    Dim ser As Series
    Set ser = ActiveSheet.ChartObjects(1).Chart.SeriesCollection(1)
    ser.ApplyDataLabels Type:=xlDataLabelsShowBubbleSizes
    Debug.Print ser.DataLabels(1).Text, ser.DataLabels(2).Text
    Range("D1:D2").Value2 = Array(25, 50)
    ser.BubbleSizes = "=Sheet1!R1C4:R2C4"
    ser.Points(2).DataLabel.ShowValue = True
    ser.Points(2).DataLabel.ShowBubbleSize = False
    Inspect
End Sub
Sub Inspect()
    Dim ser As Series
    Set ser = ActiveSheet.ChartObjects(1).Chart.SeriesCollection(1)
    Debug.Print ser.DataLabels.ShowBubbleSize, ser.DataLabels.Count, ser.BubbleSizes
    Debug.Print ser.Points(1).DataLabel.ShowBubbleSize, ser.Points(1).DataLabel.Text
    Debug.Print ser.Points(2).DataLabel.ShowBubbleSize, ser.Points(2).DataLabel.Text
End Sub
Sub RejectDimensions()
    Dim ser As Series
    Set ser = ActiveSheet.ChartObjects(1).Chart.SeriesCollection(1)
    On Error Resume Next
    ser.BubbleSizes = "=Sheet1!R1C1:R2C2"
    Debug.Print Err.Number, ser.BubbleSizes
End Sub
"#;
        let result = run_workbook_macro(&mut workbook, sheet, code, "Edit", &[]).unwrap();
        let expected = ["True\t2\t=Sheet1!$D$1:$D$2", "True\t25", "False\t9"];
        assert_eq!(result.immediate_output, ["15\t30", expected[0], expected[1], expected[2]]);
        let bytes = opened.source.save(workbook.presentation(), Default::default()).unwrap();
        let mut reopened = Document::new(open(bytes).unwrap().presentation);
        let sheet = reopened.presentation().slides[0].id;
        let result = run_workbook_macro(&mut reopened, sheet, code, "Inspect", &[]).unwrap();
        assert_eq!(result.immediate_output, expected);
        let rejected = run_workbook_macro(&mut reopened, sheet, code, "RejectDimensions", &[]).unwrap();
        assert_eq!(rejected.immediate_output, ["1004\t=Sheet1!$D$1:$D$2"]);
    }

    #[test]
    fn vba_series_data_labels_persist_flags_separator_and_unlinked_number_format() {
        let opened = open(chart_workbook_bytes()).unwrap();
        let mut workbook = Document::new(opened.presentation);
        let sheet = workbook.presentation().slides[0].id;
        let code = r#"
Sub Edit()
    Dim ser As Series, labels As DataLabels
    Range("A1") = 5
    Range("A2") = 12
    Set ser = ActiveSheet.ChartObjects(1).Chart.SeriesCollection(1)
    ser.ApplyDataLabels Type:=xlDataLabelsShowValue, ShowCategoryName:=True, Separator:=" / "
    Set labels = ser.DataLabels
    labels.ShowSeriesName = True
    labels.NumberFormat = "0.00"
    labels.Position = xlLabelPositionCenter
    Debug.Print labels.Count, labels.Parent Is ser
End Sub
Sub ReadBack()
    Dim ser As Series, labels As DataLabels
    Set ser = ActiveSheet.ChartObjects(1).Chart.SeriesCollection(1)
    Set labels = ser.DataLabels
    Debug.Print ser.HasDataLabels, labels.ShowValue, labels.ShowCategoryName, labels.ShowSeriesName
    Debug.Print Len(labels.Separator), labels.NumberFormat, labels.NumberFormatIsLinked, labels.Position
    labels.Delete
    Debug.Print ser.HasDataLabels
End Sub
"#;
        let edited = crate::vba_host::run_workbook_macro(&mut workbook, sheet, code, "Edit", &[]).unwrap();
        assert_eq!(edited.immediate_output, ["2\tTrue"]);
        let bytes = opened.source.save(workbook.presentation(), Default::default()).unwrap();
        let mut restored = Document::new(open(bytes).unwrap().presentation);
        let sheet = restored.presentation().slides[0].id;
        let read = crate::vba_host::run_workbook_macro(&mut restored, sheet, code, "ReadBack", &[]).unwrap();
        assert_eq!(read.immediate_output, ["True\tTrue\tTrue\tTrue", "3\t0.00\tFalse\t-4108", "False"]);
        assert!(restored.undo());
    }

    #[test]
    fn vba_embedded_chart_objects_keep_identity_and_save_title_changes() {
        let source = r#"
Sub UpdateTitle()
    Dim collection As ChartObjects, first As ChartObject, nextChart As ChartObject
    Set collection = Worksheets(1).ChartObjects
    Set first = collection.Item(Index:="REVENUE CHART")
    Debug.Print collection.Count, first.Index, first Is Worksheets(1).ChartObjects(1)
    Debug.Print first.Parent.Name, first.Name, first.Visible
    Debug.Print first.Left, first.Top, first.Width, first.Height
    For Each nextChart In collection
        Debug.Print nextChart Is first
    Next
    Debug.Print first.Chart.HasTitle
    first.Chart.HasTitle = True
    first.Chart.ChartTitle.Caption = "売上高 – 第1四半期"
    Debug.Print first.Chart.ChartTitle.Parent Is first.Chart
    first.Left = 40.5
    first.Top = 30
    first.Width = 320
    first.Height = 190
    first.Visible = False
    On Error Resume Next
    Set nextChart = collection.Item(2)
    Debug.Print Err.Number
End Sub
Sub ReadTitle()
    Debug.Print Worksheets(1).ChartObjects("Revenue chart").Chart.ChartTitle.Text
End Sub
Sub ReadTitleState()
    Debug.Print Worksheets(1).ChartObjects(1).Chart.HasTitle
End Sub
Sub ReadGeometry()
    With Worksheets(1).ChartObjects(1)
        Debug.Print .Left, .Top, .Width, .Height, .Visible
    End With
End Sub
Sub CheckProtection()
    Dim first As ChartObject
    Set first = ActiveSheet.ChartObjects(1)
    ActiveSheet.Protect DrawingObjects:=True
    On Error Resume Next
    first.Chart.ChartTitle.Text = "Blocked"
    Debug.Print Err.Number, first.Chart.ChartTitle.Text
End Sub
Sub ConfigureLegend()
    Dim first As ChartObject, key As Legend, anchor As Excel.XlLegendPosition
    Set first = ActiveSheet.ChartObjects(1)
    ActiveSheet.Unprotect
    Debug.Print first.Chart.Name, first.Chart.HasLegend, first.PrintObject
    first.Chart.HasLegend = True
    Set key = first.Chart.Legend
    anchor = Excel.xlLegendPositionBottom
    key.Position = anchor
    first.PrintObject = False
    Debug.Print key.Position, key.Parent Is first.Chart
    On Error Resume Next
    key.Position = 0
    Debug.Print Err.Number, key.Position
End Sub
Sub ReadLegend()
    With ActiveSheet.ChartObjects(1)
        Debug.Print .Chart.HasLegend, .PrintObject
        If .Chart.HasLegend Then Debug.Print .Chart.Legend.Position
    End With
End Sub
Sub MoveLegend()
    ActiveSheet.ChartObjects(1).Chart.Legend.Position = xlLegendPositionCorner
End Sub
Sub RemoveLegend()
    ActiveSheet.ChartObjects(1).Chart.HasLegend = False
    On Error Resume Next
    Debug.Print ActiveSheet.ChartObjects(1).Chart.Legend.Position
    Debug.Print Err.Number
End Sub
"#;
        let invoke = |workbook: &mut Document, procedure| {
            let sheet = workbook.presentation().slides[0].id;
            run_workbook_macro(workbook, sheet, source, procedure, &[])
                .unwrap()
                .immediate_output
        };
        let opened = open(chart_workbook_bytes()).unwrap();
        let mut workbook = Document::new(opened.presentation);
        assert_eq!(
            invoke(&mut workbook, "UpdateTitle"),
            [
                "1\t1\tTrue",
                "Sheet1\tRevenue chart\tTrue",
                "72\t36\t288\t144",
                "True",
                "False",
                "True",
                "1004",
            ]
        );
        assert_eq!(workbook.undo_len(), 1);
        assert!(workbook.undo());
        assert_eq!(invoke(&mut workbook, "ReadTitleState"), ["False"]);
        assert_eq!(
            invoke(&mut workbook, "ReadGeometry"),
            ["72\t36\t288\t144\tTrue"]
        );
        assert!(workbook.redo());
        assert_eq!(invoke(&mut workbook, "ReadTitle"), ["売上高 – 第1四半期"]);
        assert_eq!(
            invoke(&mut workbook, "ReadGeometry"),
            ["40.5\t30\t320\t190\tFalse"]
        );
        assert_eq!(
            invoke(&mut workbook, "CheckProtection"),
            ["1004\t売上高 – 第1四半期"]
        );
        let bytes = opened
            .source
            .save(workbook.presentation(), Default::default())
            .unwrap();
        let reopened = open(bytes).unwrap();
        let mut reloaded = Document::new(reopened.presentation);
        assert_eq!(invoke(&mut reloaded, "ReadTitle"), ["売上高 – 第1四半期"]);
        assert_eq!(
            invoke(&mut reloaded, "ReadGeometry"),
            ["40.5\t30\t320\t190\tFalse"]
        );
        assert_eq!(
            invoke(&mut reloaded, "ConfigureLegend"),
            [
                "Sheet1 Revenue chart\tFalse\tTrue",
                "-4107\tTrue",
                "1004\t-4107",
            ]
        );
        let bytes = reopened
            .source
            .save(reloaded.presentation(), Default::default())
            .unwrap();
        let reopened = open(bytes).unwrap();
        let mut reloaded = Document::new(reopened.presentation);
        assert_eq!(
            invoke(&mut reloaded, "ReadLegend"),
            ["True\tFalse", "-4107"]
        );
        invoke(&mut reloaded, "MoveLegend");
        let bytes = reopened
            .source
            .save(reloaded.presentation(), Default::default())
            .unwrap();
        let reopened = open(bytes).unwrap();
        let mut reloaded = Document::new(reopened.presentation);
        assert_eq!(invoke(&mut reloaded, "ReadLegend"), ["True\tFalse", "2"]);
        assert_eq!(invoke(&mut reloaded, "RemoveLegend"), ["1004"]);
        let bytes = reopened
            .source
            .save(reloaded.presentation(), Default::default())
            .unwrap();
        let mut reloaded = Document::new(open(bytes).unwrap().presentation);
        assert_eq!(invoke(&mut reloaded, "ReadLegend"), ["False\tFalse"]);
    }

    #[test]
    fn vba_embedded_chart_placement_converts_imported_anchor_without_moving_chart() {
        let original = chart_workbook_bytes();
        let source = r#"
Sub ReadPlacement()
    Dim mode As Excel.XlPlacement
    With ActiveSheet.ChartObjects(1)
        mode = .Placement
        Debug.Print mode, .Left, .Top, .Width, .Height, .Name
    End With
End Sub
Sub ChangePlacement()
    With ActiveSheet.ChartObjects(1)
        .Placement = Excel.xlMoveAndSize
        On Error Resume Next
        .Placement = -1
        Debug.Print Err.Number, .Placement
    End With
End Sub
Sub MakeFreeFloating()
    ActiveSheet.ChartObjects(1).Placement = xlFreeFloating
End Sub
"#;
        for (initial, initial_mode) in [("oneCellAnchor", "2"), ("absoluteAnchor", "3")] {
            let mut package = ibis_ooxml::Package::open(original.clone()).unwrap();
            let drawing = package
                .names()
                .find(|name| name.starts_with("xl/drawings/drawing") && name.ends_with(".xml"))
                .unwrap()
                .to_owned();
            let xml = package.xml_mut(&drawing).unwrap();
            let root = xml.root_element().unwrap();
            let anchor = xml.elements(root).next().unwrap();
            let name = xml.name(anchor);
            let prefix = name
                .split_once(':')
                .map_or_else(String::new, |(prefix, _)| format!("{prefix}:"));
            xml.rename(anchor, &format!("{prefix}{initial}"));
            xml.remove_attr(anchor, "editAs");
            if let Some(node) = xml.child(anchor, "to") {
                xml.detach(node);
            }
            if initial == "absoluteAnchor" {
                if let Some(node) = xml.child(anchor, "from") {
                    xml.detach(node);
                }
                let position = xml.insert_element(anchor, 0, &format!("{prefix}pos"));
                xml.set_attr(position, "x", &(72 * EMU_PER_POINT).to_string());
                xml.set_attr(position, "y", &(36 * EMU_PER_POINT).to_string());
            }
            let extent = xml
                .child(anchor, "ext")
                .unwrap_or_else(|| xml.insert_element(anchor, 1, &format!("{prefix}ext")));
            xml.set_attr(extent, "cx", &(288 * EMU_PER_POINT).to_string());
            xml.set_attr(extent, "cy", &(144 * EMU_PER_POINT).to_string());
            let properties = xml
                .path(anchor, &["graphicFrame", "nvGraphicFramePr", "cNvPr"])
                .unwrap();
            xml.set_attr(properties, "descr", "Existing chart description");

            let opened = open(package.save(Default::default()).unwrap()).unwrap();
            let mut workbook = Document::new(opened.presentation);
            let invoke = |workbook: &mut Document, procedure| {
                let sheet = workbook.presentation().slides[0].id;
                run_workbook_macro(workbook, sheet, source, procedure, &[])
                    .unwrap()
                    .immediate_output
            };
            let expected = |mode: &str| format!("{mode}\t72\t36\t288\t144\tRevenue chart");
            assert_eq!(
                invoke(&mut workbook, "ReadPlacement"),
                [expected(initial_mode)]
            );
            assert_eq!(invoke(&mut workbook, "ChangePlacement"), ["1004\t1"]);
            assert!(workbook.undo());
            assert_eq!(
                invoke(&mut workbook, "ReadPlacement"),
                [expected(initial_mode)]
            );
            assert!(workbook.redo());
            let bytes = opened
                .source
                .save(workbook.presentation(), Default::default())
                .unwrap();
            let saved = ibis_ooxml::Package::open(bytes.clone()).unwrap();
            let xml = saved.xml(&drawing).unwrap();
            let anchor = xml
                .child(xml.root_element().unwrap(), "twoCellAnchor")
                .unwrap();
            assert_eq!(xml.attr(anchor, "editAs"), Some("twoCell"));
            let properties = xml
                .path(anchor, &["graphicFrame", "nvGraphicFramePr", "cNvPr"])
                .unwrap();
            assert_eq!(
                xml.attr(properties, "descr"),
                Some("Existing chart description")
            );
            let reopened = open(bytes).unwrap();
            let mut workbook = Document::new(reopened.presentation);
            assert_eq!(invoke(&mut workbook, "ReadPlacement"), [expected("1")]);
            invoke(&mut workbook, "MakeFreeFloating");
            let bytes = reopened
                .source
                .save(workbook.presentation(), Default::default())
                .unwrap();
            let mut reloaded = Document::new(open(bytes).unwrap().presentation);
            assert_eq!(invoke(&mut reloaded, "ReadPlacement"), [expected("3")]);
        }
    }

    #[test]
    fn vba_embedded_chart_add_creates_a_blank_chart_and_groups_its_edits() {
        let opened = open(blank_file(Kind::Workbook).unwrap()).unwrap();
        let mut workbook = Document::new(opened.presentation);
        let source = Arc::new(opened.source);
        let sheet = workbook.presentation().slides[0].id;
        let mut runtime = WorkbookMacro::load(r#"
Sub CreateEmptyChart()
    Dim plot As ChartObject
    Set plot = ActiveSheet.ChartObjects.Add(Height:=144, Left:=72.5, Top:=36, Width:=288)
    Debug.Print plot.Left, plot.Top, plot.Width, plot.Height
    Debug.Print plot.Chart.HasTitle, plot.Chart.HasLegend, plot Is ActiveSheet.ChartObjects(plot.Name)
    plot.Chart.HasTitle = True
    plot.Chart.ChartTitle.Text = "New chart"
    plot.Visible = False
    plot.PrintObject = False
    On Error Resume Next
    Set plot = ActiveSheet.ChartObjects.Add(0, 0, 0, 20)
    Debug.Print Err.Number, ActiveSheet.ChartObjects.Count
End Sub
Sub RollbackChart()
    Dim plot As ChartObject
    Set plot = ActiveSheet.ChartObjects.Add(0, 0, 180, 100)
    Err.Raise 5
End Sub
Sub CheckChart()
    With ActiveSheet.ChartObjects(1)
        Debug.Print .Name, .Chart.ChartTitle.Text, .Visible, .PrintObject
    End With
End Sub
"#).unwrap();
        runtime.set_workbook_source(Some(source.clone()));
        assert!(
            runtime
                .invoke(&mut workbook, sheet, "RollbackChart", &[])
                .is_err()
        );
        assert_eq!(workbook.presentation().slides[0].shapes.len(), 1);
        assert_eq!(workbook.undo_len(), 0);

        let created = runtime
            .invoke(&mut workbook, sheet, "CreateEmptyChart", &[])
            .unwrap();
        assert_eq!(
            created.immediate_output,
            ["72.5\t36\t288\t144", "False\tFalse\tTrue", "1004\t1"]
        );
        assert_eq!(workbook.undo_len(), 1);
        assert!(workbook.undo());
        assert_eq!(workbook.presentation().slides[0].shapes.len(), 1);
        assert!(workbook.redo());
        let check = runtime
            .invoke(&mut workbook, sheet, "CheckChart", &[])
            .unwrap();
        let bytes = source
            .save(workbook.presentation(), Default::default())
            .unwrap();
        let mut reopened = Document::new(open(bytes).unwrap().presentation);
        let chart = reopened.presentation().slides[0]
            .shapes
            .iter()
            .find_map(|shape| match &shape.kind {
                ShapeKind::Chart(chart) => Some(chart),
                _ => None,
            })
            .unwrap();
        assert!(chart.groups.iter().all(|group| group.series.is_empty()));
        assert!(chart.cell_refs.is_empty());
        let reopened_sheet = reopened.presentation().slides[0].id;
        assert_eq!(
            runtime
                .invoke(&mut reopened, reopened_sheet, "CheckChart", &[])
                .unwrap()
                .immediate_output,
            check.immediate_output
        );
    }

    #[test]
    fn vba_embedded_chart_set_source_data_binds_empty_charts_and_persists_cell_references() {
        let opened = open(blank_file(Kind::Workbook).unwrap()).unwrap();
        let mut workbook = Document::new(opened.presentation);
        let source = Arc::new(opened.source);
        let sheet = workbook.presentation().slides[0].id;
        let macro_source = r#"
Sub CreateAndBind()
    Dim dataSheet As Worksheet, box As ChartObject, direction As Excel.XlRowCol
    Set dataSheet = Worksheets.Add(After:=Worksheets(1))
    dataSheet.Name = "Quarter data"
    With dataSheet
        .Range("A2") = "Jan"
        .Range("A3") = "Feb"
        .Range("A4") = "Mar"
        .Range("B1") = "Net"
        .Range("C1") = "Gross"
        .Range("B2") = 10
        .Range("B3") = 20
        .Range("B4") = 30
        .Range("C2") = 11
        .Range("C3") = 21
        .Range("C4") = 31
    End With
    Set box = Worksheets(1).ChartObjects.Add(50, 20, 288, 160)
    direction = Excel.xlColumns
    box.Chart.SetSourceData PlotBy:=direction, Source:=dataSheet.Range("A1:C4")
    Debug.Print box.Chart.PlotBy
    dataSheet.Range("B2") = 99
    On Error Resume Next
    box.Chart.SetSourceData dataSheet.Range("B1:C4"), 7
    Debug.Print Err.Number
End Sub
Sub BindRows()
    With Worksheets(1).ChartObjects(1).Chart
        .PlotBy = xlRows
        Debug.Print .PlotBy
        On Error Resume Next
        .PlotBy = 7
        Debug.Print Err.Number, .PlotBy
    End With
End Sub

Sub ReadDirection()
    Debug.Print Worksheets(1).ChartObjects(1).Chart.PlotBy
End Sub
Sub ReadSeries()
    Dim plot As Excel.Chart, entries As Excel.SeriesCollection, entry As Excel.Series
    Dim values As Variant, categories As Variant, alias As Excel.Series
    Set plot = Worksheets(1).ChartObjects(1).Chart
    Set entries = plot.SeriesCollection
    Set alias = entries("net")
    Debug.Print entries.Count, entries.Parent Is plot, entries.Application Is Application
    Debug.Print entries.Item(Index:=1) Is alias, plot.SeriesCollection(Index:=1) Is alias
    For Each entry In entries
        values = entry.Values
        categories = entry.XValues
        Debug.Print entry.Name, entry.PlotOrder, entry.Parent Is plot
        Debug.Print LBound(values), UBound(values), values(1), categories(2)
    Next
    On Error Resume Next
    Set alias = entries(3)
    Debug.Print Err.Number
End Sub
Sub EditSeries()
    Dim plot As Chart, dataSheet As Worksheet, item As Series, updated As Variant
    Dim points(-1 To 1) As Double
    Set plot = Worksheets(1).ChartObjects(1).Chart
    Set dataSheet = Worksheets("Quarter data")
    Set item = plot.SeriesCollection("Net")
    item.Name = "Net revenue"
    points(-1) = 10
    points(0) = 42
    points(1) = 72
    item.Values = points
    plot.SeriesCollection("Gross").Name = "='Quarter data'!R1C4"
    dataSheet.Range("B2") = 700
    dataSheet.Range("D1") = "Gross revenue"
    updated = item.Values
    Debug.Print item.Name, updated(1), updated(2), plot.SeriesCollection("Gross revenue").Name
    On Error Resume Next
    item.Values = Array("invalid")
    Debug.Print Err.Number
    Err.Clear
    item.Name = "='Quarter data'!R1C1:R1C2"
    Debug.Print Err.Number, item.Name
End Sub
"#;
        let mut runtime = WorkbookMacro::load(macro_source).unwrap();
        runtime.set_workbook_source(Some(source.clone()));
        assert_eq!(
            runtime
                .invoke(&mut workbook, sheet, "CreateAndBind", &[])
                .unwrap()
                .immediate_output,
            ["2", "1004"]
        );
        fn chart_from_workbook(workbook: &Document) -> &ibis_doc_model::Chart {
            workbook.presentation().slides[0]
                .shapes
                .iter()
                .find_map(|shape| match &shape.kind {
                    ShapeKind::Chart(chart) => Some(chart.as_ref()),
                    _ => None,
                })
                .unwrap()
        }
        let verify_columns = |workbook: &Document| {
            let chart = chart_from_workbook(workbook);
            let series = &chart.groups[0].series;
            assert_eq!(series.len(), 2);
            assert_eq!(series[0].name, "Net");
            assert_eq!(series[1].name, "Gross");
            assert_eq!(series[0].categories, ["Jan", "Feb", "Mar"]);
            assert_eq!(series[0].values[0], Some(ibis_doc_model::Number(99.)));
            assert_eq!(
                chart.cell_refs[0].values.as_deref(),
                Some("'Quarter data'!$B$2:$B$4")
            );
        };
        verify_columns(&workbook);
        let bytes = source
            .save(workbook.presentation(), Default::default())
            .unwrap();
        let reopened = open(bytes).unwrap();
        let source = reopened.source;
        let mut workbook = Document::new(reopened.presentation);
        verify_columns(&workbook);
        let sheet = workbook.presentation().slides[0].id;
        assert_eq!(
            runtime
                .invoke(&mut workbook, sheet, "ReadSeries", &[])
                .unwrap()
                .immediate_output,
            [
                "2\tTrue\tTrue",
                "True\tTrue",
                "Net\t1\tTrue",
                "1\t3\t99\tFeb",
                "Gross\t2\tTrue",
                "1\t3\t11\tFeb",
                "1004",
            ]
        );
        assert_eq!(
            runtime.invoke(&mut workbook, sheet, "BindRows", &[]).unwrap().immediate_output,
            ["1", "1004\t1"]
        );
        assert!(workbook.undo());
        verify_columns(&workbook);
        assert!(workbook.redo());
        let bytes = source
            .save(workbook.presentation(), Default::default())
            .unwrap();
        let mut reloaded = Document::new(open(bytes).unwrap().presentation);
        assert_eq!(
            runtime.invoke(&mut reloaded, sheet, "ReadDirection", &[]).unwrap().immediate_output,
            ["1"]
        );
        let chart = chart_from_workbook(&reloaded);
        assert_eq!(chart.groups[0].series.len(), 3);
        assert_eq!(chart.groups[0].series[0].name, "Jan");
        assert_eq!(chart.groups[0].series[0].categories, ["Net", "Gross"]);
        assert_eq!(
            chart.cell_refs[0].values.as_deref(),
            Some("'Quarter data'!$B$2:$C$2")
        );
        assert!(workbook.undo());
        verify_columns(&workbook);
        assert_eq!(
            runtime
                .invoke(&mut workbook, sheet, "EditSeries", &[])
                .unwrap()
                .immediate_output,
            [
                "Net revenue\t10\t42\tGross revenue",
                "13",
                "1004\tNet revenue"
            ]
        );
        let chart = chart_from_workbook(&workbook);
        assert_eq!(chart.cell_refs[0].name, None);
        assert_eq!(chart.cell_refs[0].values, None);
        assert_eq!(
            chart.cell_refs[1].name.as_deref(),
            Some("'Quarter data'!$D$1")
        );
        assert!(workbook.undo());
        verify_columns(&workbook);
        assert!(workbook.redo());
        let bytes = source
            .save(workbook.presentation(), Default::default())
            .unwrap();
        let reloaded = Document::new(open(bytes).unwrap().presentation);
        let chart = chart_from_workbook(&reloaded);
        assert_eq!(chart.groups[0].series[0].name, "Net revenue");
        assert_eq!(
            chart.groups[0].series[0].values[1],
            Some(ibis_doc_model::Number(42.))
        );
        assert_eq!(chart.groups[0].series[0].categories, ["Jan", "Feb", "Mar"]);
        assert_eq!(chart.cell_refs[0].values, None);
        assert_eq!(chart.groups[0].series[1].name, "Gross revenue");
    }

    #[test]
    fn vba_embedded_chart_delete_keeps_other_shapes_and_round_trips() {
        let opened = open(chart_workbook_bytes()).unwrap();
        let mut workbook = Document::new(opened.presentation);
        let source = Arc::new(opened.source);
        let sheet = workbook.presentation().slides[0].id;
        let note = ibis_doc_model::Shape::text_box(
            workbook.ids().new_shape_id(),
            EmuRect::new(100, 100, 720_000, 360_000),
            "Drawing kept after deleting the charts",
        );
        workbook
            .execute(vec![Command::InsertShape {
                slide: sheet,
                shapes: vec![(2, note)],
            }])
            .unwrap();
        let macro_source = r#"
Sub AddAnother()
    Dim box As ChartObject
    Set box = ActiveSheet.ChartObjects.Add(0, 20, 288, 120)
End Sub
Sub ProtectedDelete()
    ActiveSheet.Protect DrawingObjects:=True, Contents:=True
    On Error Resume Next
    ActiveSheet.ChartObjects.Delete
    Debug.Print Err.Number, ActiveSheet.ChartObjects.Count
    ActiveSheet.Unprotect
End Sub
Sub FailAfterDelete()
    ActiveSheet.ChartObjects.Delete
    Err.Raise 5
End Sub
Sub DeleteOne()
    Dim box As ChartObject
    Set box = ActiveSheet.ChartObjects("Revenue chart")
    box.Delete
    Debug.Print ActiveSheet.ChartObjects.Count
    On Error Resume Next
    Debug.Print box.Width
    Debug.Print Err.Number
End Sub
Sub DeleteAll()
    ActiveSheet.ChartObjects.Delete
    Debug.Print ActiveSheet.ChartObjects.Count
End Sub
Sub AddAndDelete()
    Dim box As ChartObject
    Set box = ActiveSheet.ChartObjects.Add(0, 0, 180, 100)
    box.Delete
End Sub
"#;
        let mut runtime = WorkbookMacro::load(macro_source).unwrap();
        runtime.set_workbook_source(Some(source.clone()));
        runtime
            .invoke(&mut workbook, sheet, "AddAnother", &[])
            .unwrap();
        let bytes = source
            .save(workbook.presentation(), Default::default())
            .unwrap();
        let count_parts = |bytes: Vec<u8>| {
            let package = ibis_ooxml::Package::open(bytes).unwrap();
            package
                .names()
                .filter(|name| name.starts_with("xl/charts/chart") && name.ends_with(".xml"))
                .count()
        };
        assert_eq!(count_parts(bytes.clone()), 2);
        let opened = open(bytes).unwrap();
        let source = Arc::new(opened.source);
        let mut workbook = Document::new(opened.presentation);
        let sheet = workbook.presentation().slides[0].id;
        let mut runtime = WorkbookMacro::load(macro_source).unwrap();
        runtime.set_workbook_source(Some(source.clone()));
        assert_eq!(
            runtime
                .invoke(&mut workbook, sheet, "ProtectedDelete", &[])
                .unwrap()
                .immediate_output,
            ["1004\t2"]
        );
        let unchanged = workbook.presentation().clone();
        assert!(
            runtime
                .invoke(&mut workbook, sheet, "FailAfterDelete", &[])
                .is_err()
        );
        assert_eq!(workbook.presentation(), &unchanged);
        assert_eq!(
            runtime
                .invoke(&mut workbook, sheet, "DeleteOne", &[])
                .unwrap()
                .immediate_output,
            ["1", "1004"]
        );
        let bytes = source
            .save(workbook.presentation(), Default::default())
            .unwrap();
        assert_eq!(count_parts(bytes.clone()), 1);
        assert_eq!(
            super::chart_shapes(&open(bytes).unwrap().presentation.slides[0]).count(),
            1
        );
        assert!(workbook.undo());
        assert_eq!(workbook.presentation(), &unchanged);
        assert!(workbook.redo());
        assert_eq!(
            runtime
                .invoke(&mut workbook, sheet, "DeleteAll", &[])
                .unwrap()
                .immediate_output,
            ["0"]
        );
        runtime
            .invoke(&mut workbook, sheet, "AddAndDelete", &[])
            .unwrap();
        assert!(!runtime.created_chart());
        let bytes = source
            .save(workbook.presentation(), Default::default())
            .unwrap();
        assert_eq!(count_parts(bytes.clone()), 0);
        let reopened = open(bytes).unwrap();
        assert_eq!(
            super::chart_shapes(&reopened.presentation.slides[0]).count(),
            0
        );
        assert!(
            reopened.presentation.slides[0]
                .shapes
                .iter()
                .any(|shape| matches!(shape.kind, ShapeKind::Auto(_) | ShapeKind::TextBox(_)))
        );
    }

    #[test]
    fn vba_embedded_chart_delete_keeps_a_chart_part_shared_by_another_anchor() {
        let mut package = ibis_ooxml::Package::open(chart_workbook_bytes()).unwrap();
        let drawing = package
            .names()
            .find(|name| name.starts_with("xl/drawings/drawing") && name.ends_with(".xml"))
            .unwrap()
            .to_owned();
        let xml = package.xml_mut(&drawing).unwrap();
        let root = xml.root_element().unwrap();
        let anchor = xml.elements(root).next().unwrap();
        let shared = xml.deep_clone(anchor);
        let props = xml
            .path(shared, &["graphicFrame", "nvGraphicFramePr", "cNvPr"])
            .unwrap();
        xml.set_attr(props, "id", "199");
        xml.set_attr(props, "name", "Still here");
        xml.insert(root, xml.children(root).len(), shared);

        let opened = open(package.save(Default::default()).unwrap()).unwrap();
        let mut workbook = Document::new(opened.presentation);
        let sheet = workbook.presentation().slides[0].id;
        assert_eq!(
            super::chart_shapes(&workbook.presentation().slides[0]).count(),
            2
        );
        run_workbook_macro(
            &mut workbook,
            sheet,
            r#"
Sub DeleteFirst()
    ActiveSheet.ChartObjects("Revenue chart").Delete
End Sub
"#,
            "DeleteFirst",
            &[],
        )
        .unwrap();
        let saved = opened
            .source
            .save(workbook.presentation(), Default::default())
            .unwrap();
        let reopened = open(saved).unwrap();
        let slide = &reopened.presentation.slides[0];
        let charts: Vec<_> = super::chart_shapes(slide).collect();
        assert_eq!(charts.len(), 1);
        assert_eq!(super::chart_name(slide, 0, charts[0].id), "Still here");
    }

    #[test]
    fn vba_chart_groups_change_bar_layout_and_round_trip() {
        let opened = open(chart_workbook_bytes_with_kind(NewChartKind::ClusteredColumn)).unwrap();
        let mut workbook = Document::new(opened.presentation);
        let sheet = workbook.presentation().slides[0].id;
        let source = r#"
Sub FormatGroup()
    Dim plot As Excel.Chart, collection As Excel.ChartGroups, item As Excel.ChartGroup
    Set plot = ActiveSheet.ChartObjects(1).Chart
    Set collection = plot.ChartGroups
    Set item = plot.ChartGroups(Index:=1)
    Debug.Print collection.Count, collection.Item(Index:=1) Is item, collection(1) Is item, item.Parent Is plot
    item.GapWidth = 72
    item.Overlap = -33
    For Each item In collection
        Debug.Print VarType(item.GapWidth), item.GapWidth, item.Overlap
    Next
    Set item = collection(1)
    On Error Resume Next
    item.GapWidth = 501
    Debug.Print Err.Number, item.GapWidth
    Err.Clear
    Set item = collection.Item(2)
    Debug.Print Err.Number
End Sub
"#;
        let result = run_workbook_macro(&mut workbook, sheet, source, "FormatGroup", &[]).unwrap();
        assert_eq!(result.immediate_output, ["1\tTrue\tTrue\tTrue", "3\t72\t-33", "1004\t72", "1004"]);
        let saved = opened.source.save(workbook.presentation(), Default::default()).unwrap();
        let reopened = open(saved).unwrap();
        let shape = super::chart_shapes(&reopened.presentation.slides[0]).next().unwrap();
        let ShapeKind::Chart(chart) = &shape.kind else { panic!("chart") };
        assert!(matches!(chart.groups[0].kind, ibis_doc_model::ChartType::Bar {
            horizontal: false, gap_width: 72, overlap: -33,
        }));
        assert_eq!(chart.groups[0].series.len(), 1);
        assert!(workbook.undo());
        let shape = super::chart_shapes(&workbook.presentation().slides[0]).next().unwrap();
        let ShapeKind::Chart(chart) = &shape.kind else { panic!("chart") };
        assert!(!matches!(chart.groups[0].kind, ibis_doc_model::ChartType::Bar { gap_width: 72, .. }));
    }

    #[test]
    fn vba_chart_groups_persist_of_pie_gap_and_reject_overlap() {
        let opened = open(chart_workbook_bytes_with_kind(NewChartKind::PieOfPie)).unwrap();
        let mut workbook = Document::new(opened.presentation);
        let sheet = workbook.presentation().slides[0].id;
        let result = run_workbook_macro(&mut workbook, sheet, r#"
Sub UpdateGap()
    With ActiveSheet.ChartObjects(1).Chart.ChartGroups(1)
        .GapWidth = 500
        .SecondPlotSize = 5
        Debug.Print .GapWidth, .SecondPlotSize
        On Error Resume Next
        .Overlap = 10
        Debug.Print Err.Number
        Err.Clear
        .SecondPlotSize = 4
        Debug.Print Err.Number, .SecondPlotSize
    End With
End Sub
"#, "UpdateGap", &[]).unwrap();
        assert_eq!(result.immediate_output, ["500\t5", "1004", "1004\t5"]);
        let saved = opened.source.save(workbook.presentation(), Default::default()).unwrap();
        let reopened = open(saved).unwrap();
        let shape = super::chart_shapes(&reopened.presentation.slides[0]).next().unwrap();
        let ShapeKind::Chart(chart) = &shape.kind else { panic!("chart") };
        assert_eq!(chart.groups[0].of_pie.as_ref().unwrap().gap_width, Some(500));
        assert_eq!(chart.groups[0].of_pie.as_ref().unwrap().second_size, Some(5));
    }

    #[test]
    fn vba_chart_groups_round_trip_flat_pie_and_doughnut_layout() {
        for (kind, has_hole) in [(NewChartKind::Pie, false), (NewChartKind::Doughnut, true)] {
            let opened = open(chart_workbook_bytes_with_kind(kind)).unwrap();
            let mut workbook = Document::new(opened.presentation);
            let sheet = workbook.presentation().slides[0].id;
            let result = run_workbook_macro(&mut workbook, sheet, r#"
Sub Layout()
    With ActiveSheet.ChartObjects(1).Chart.ChartGroups(1)
        .FirstSliceAngle = 235
        Debug.Print VarType(.FirstSliceAngle), .FirstSliceAngle
        On Error Resume Next
        .FirstSliceAngle = 361
        Debug.Print Err.Number, .FirstSliceAngle
        Err.Clear
        .DoughnutHoleSize = 90
        Debug.Print Err.Number
    End With
End Sub
"#, "Layout", &[]).unwrap();
            assert_eq!(result.immediate_output, ["3\t235", "1004\t235", if has_hole { "0" } else { "1004" }]);
            let saved = opened.source.save(workbook.presentation(), Default::default()).unwrap();
            let reopened = open(saved).unwrap();
            let shape = super::chart_shapes(&reopened.presentation.slides[0]).next().unwrap();
            let ShapeKind::Chart(chart) = &shape.kind else { panic!("chart") };
            use ibis_doc_model::ChartType::{Doughnut, Pie};
            let expected = if has_hole {
                Doughnut { first_angle: 235, hole: 90 }
            } else {
                Pie { first_angle: 235 }
            };
            assert_eq!(chart.groups[0].kind, expected);
            assert_eq!(chart.groups[0].series.len(), 1);
        }
    }

    #[test]
    fn vba_chart_group_series_collection_exposes_only_its_own_series() {
        let opened = open(chart_workbook_bytes_with_kind(NewChartKind::ClusteredColumn)).unwrap();
        let mut workbook = Document::new(opened.presentation);
        let slide = &workbook.presentation().slides[0];
        let sheet = slide.id;
        let shape = super::chart_shapes(slide).next().unwrap();
        let ShapeKind::Chart(chart) = &shape.kind else { panic!("chart") };
        let mut chart = chart.clone();
        chart.groups[0].series[0].name = "Left".into();
        let mut second = chart.groups[0].clone();
        second.kind = ibis_doc_model::ChartType::Line;
        second.series[0].name = "Right".into();
        chart.groups.push(second);
        workbook.execute(vec![Command::SetShapeKind {
            slide: sheet,
            shape: shape.id,
            kind: Box::new(ShapeKind::Chart(chart)),
        }]).unwrap();
        let result = run_workbook_macro(&mut workbook, sheet, r#"
Sub InspectGroups()
    Dim plot As Chart, grp As ChartGroup, seriesInGroup As SeriesCollection, item As Series
    Set plot = ActiveSheet.ChartObjects(1).Chart
    Set grp = plot.ChartGroups(2)
    Set seriesInGroup = grp.SeriesCollection
    Debug.Print plot.SeriesCollection.Count, seriesInGroup.Count
    Debug.Print plot.ColumnGroups.Count, plot.LineGroups.Count, plot.BarGroups.Count
    Debug.Print plot.LineGroups(Index:=1) Is grp, plot.ColumnGroups(1) Is plot.ChartGroups(1)
    Dim member As ChartGroup
    For Each member In plot.LineGroups
        Debug.Print member Is grp
    Next
    Set item = grp.SeriesCollection(Index:="Right")
    Debug.Print item.Name, item Is plot.SeriesCollection(2), item Is seriesInGroup(1)
    For Each item In seriesInGroup
        Debug.Print item.Name
    Next
    On Error Resume Next
    Set item = grp.SeriesCollection("Left")
    Debug.Print Err.Number
End Sub
"#, "InspectGroups", &[]).unwrap();
        assert_eq!(result.immediate_output, [
            "2\t1", "1\t1\t0", "True\tTrue", "True", "Right\tTrue\tTrue", "Right", "1004",
        ]);
    }

    #[test]
    fn vba_chart_groups_find_radar_scatter_and_three_dimensional_groups() {
        use ibis_doc_model::ChartType;

        let opened = open(chart_workbook_bytes_with_kind(NewChartKind::Pie3D)).unwrap();
        let mut workbook = Document::new(opened.presentation);
        let slide = &workbook.presentation().slides[0];
        let sheet = slide.id;
        let shape = super::chart_shapes(slide).next().unwrap();
        let ShapeKind::Chart(chart) = &shape.kind else { panic!("chart") };
        let mut chart = chart.clone();
        for kind in [
            ChartType::Scatter { smooth: false },
            ChartType::Radar { style: None },
            ChartType::Bubble { scale: 100 },
            ChartType::Surface { is_3d: true, wireframe: false },
        ] {
            let mut group = chart.groups[0].clone();
            group.kind = kind;
            group.three_d = None;
            chart.groups.push(group);
        }
        workbook.execute(vec![Command::SetShapeKind {
            slide: sheet,
            shape: shape.id,
            kind: Box::new(ShapeKind::Chart(chart)),
        }]).unwrap();
        let result = run_workbook_macro(&mut workbook, sheet, r#"
Sub InspectGroups()
    Dim plot As Chart, member As ChartGroup
    Set plot = ActiveSheet.ChartObjects(1).Chart
    Debug.Print plot.XYGroups.Count, plot.RadarGroups.Count
    Set member = plot.XYGroups(Index:=1)
    Debug.Print member Is plot.ChartGroups(2)
    For Each member In plot.RadarGroups
        Debug.Print member Is plot.ChartGroups(3)
    Next
    Debug.Print plot.Pie3DGroup Is plot.ChartGroups(1), plot.SurfaceGroup Is plot.ChartGroups(5)
    On Error Resume Next
    Set member = plot.RadarGroups(2)
    Debug.Print Err.Number
End Sub
"#, "InspectGroups", &[]).unwrap();
        assert_eq!(result.immediate_output, ["1\t1", "True", "True", "True\tTrue", "1004"]);
    }

    #[test]
    fn vba_pivot_layout_returns_nothing_for_a_regular_chart() {
        let opened = open(chart_workbook_bytes_with_kind(NewChartKind::ClusteredColumn)).unwrap();
        let mut workbook = Document::new(opened.presentation);
        let sheet = workbook.presentation().slides[0].id;
        let result = run_workbook_macro(&mut workbook, sheet, r#"
Sub InspectLayout()
    Dim layout As PivotLayout
    Set layout = ActiveSheet.ChartObjects(1).Chart.PivotLayout
    Debug.Print layout Is Nothing
End Sub
"#, "InspectLayout", &[]).unwrap();
        assert_eq!(result.immediate_output, ["True"]);
    }

    #[test]
    fn vba_chart_labels_freeze_custom_and_generated_text_and_restore_automatic_values() {
        let opened = open(chart_workbook_bytes()).unwrap();
        let mut book = Document::new(opened.presentation);
        let sheet = book.presentation().slides[0].id;
        let code = r#"
Sub Configure()
    Dim item As Series
    Range("A1").Value2 = 5
    Range("A2").Value2 = 12
    Set item = ActiveSheet.ChartObjects(1).Chart.SeriesCollection(1)
    item.ApplyDataLabels AutoText:=True
    Debug.Print item.DataLabels.AutoText
    item.DataLabels(1).Text = "Fixed"
    Debug.Print item.DataLabels.AutoText, item.DataLabels(2).AutoText
    item.ApplyDataLabels AutoText:=False
    Range("A2").Value2 = 20
    Call ReadBack
End Sub
Sub ReadBack()
    Dim item As Series
    Set item = ActiveSheet.ChartObjects(1).Chart.SeriesCollection(1)
    Debug.Print item.DataLabels.AutoText, item.DataLabels(1).Text, item.DataLabels(2).Text
End Sub
Sub RestoreLabels()
    ActiveSheet.ChartObjects(1).Chart.SeriesCollection(1).DataLabels.AutoText = True
    Call ReadBack
End Sub
"#;
        let output = run_workbook_macro(&mut book, sheet, code, "Configure", &[]).unwrap();
        assert_eq!(output.immediate_output, ["True", "False\tTrue", "False\tFixed\t12"]);
        let saved = opened.source.save(book.presentation(), Default::default()).unwrap();
        let mut book = Document::new(open(saved).unwrap().presentation);
        let sheet = book.presentation().slides[0].id;
        for (name, expected) in [("ReadBack", "False\tFixed\t12"), ("RestoreLabels", "True\t5\t20")] {
            assert_eq!(run_workbook_macro(&mut book, sheet, code, name, &[]).unwrap().immediate_output, [expected]);
        }
    }

    #[test]
    fn vba_chart_legend_keys_round_trip_point_overrides_and_series_defaults() {
        let opened = open(chart_workbook_bytes_with_kind(NewChartKind::ClusteredColumn)).unwrap();
        let mut book = Document::new(opened.presentation);
        let sheet = book.presentation().slides[0].id;
        let code = r#"
Sub Configure()
    Dim item As Series
    Range("A1").Value2 = 5
    Range("A2").Value2 = 12
    Set item = ActiveSheet.ChartObjects(1).Chart.SeriesCollection(1)
    item.ApplyDataLabels LegendKey:=True
    Debug.Print item.DataLabels(1).ShowLegendKey
    item.DataLabels(1).ShowLegendKey = False
    Call ReadBack
End Sub
Sub ReadBack()
    Dim item As Series
    Set item = ActiveSheet.ChartObjects(1).Chart.SeriesCollection(1)
    Debug.Print item.DataLabels.ShowLegendKey, item.DataLabels(1).ShowLegendKey, item.DataLabels(2).ShowLegendKey
End Sub
Sub Disable()
    ActiveSheet.ChartObjects(1).Chart.SeriesCollection(1).DataLabels.ShowLegendKey = False
    Call ReadBack
End Sub
"#;
        let output = run_workbook_macro(&mut book, sheet, code, "Configure", &[]).unwrap();
        assert_eq!(output.immediate_output, ["True", "True\tFalse\tTrue"]);
        let saved = opened.source.save(book.presentation(), Default::default()).unwrap();
        let mut book = Document::new(open(saved).unwrap().presentation);
        let sheet = book.presentation().slides[0].id;
        for (name, expected) in [("ReadBack", "True\tFalse\tTrue"), ("Disable", "False\tFalse\tFalse")] {
            assert_eq!(run_workbook_macro(&mut book, sheet, code, name, &[]).unwrap().immediate_output, [expected]);
        }
    }

    #[test]
    fn vba_apply_data_labels_handles_chart_scope_leader_lines_and_undo() {
        let code = r#"
Sub Configure()
    Dim ch As Chart, item As Series
    Set ch = ActiveSheet.ChartObjects(1).Chart
    Set item = ch.SeriesCollection(1)
    ch.ApplyDataLabels ShowCategoryName:=True, HasLeaderLines:=True
    Debug.Print item.HasLeaderLines, item.DataLabels.ShowCategoryName
End Sub
Sub Disable()
    Dim item As Series
    Set item = ActiveSheet.ChartObjects(1).Chart.SeriesCollection(1)
    item.ApplyDataLabels HasLeaderLines:=False
    Debug.Print item.HasLeaderLines
End Sub
Sub Check()
    Debug.Print ActiveSheet.ChartObjects(1).Chart.SeriesCollection(1).HasLeaderLines
End Sub
Sub Invalid()
    Dim ch As Chart
    Set ch = ActiveSheet.ChartObjects(1).Chart
    On Error Resume Next
    ch.ApplyDataLabels HasLeaderLines:=True
    Debug.Print Err.Number, ch.SeriesCollection(1).HasDataLabels
End Sub
"#;
        let opened = open(chart_workbook_bytes_with_kind(NewChartKind::Pie)).unwrap();
        let mut book = Document::new(opened.presentation);
        let sheet = book.presentation().slides[0].id;
        let run = |book: &mut Document, name| run_workbook_macro(book, sheet, code, name, &[]).unwrap().immediate_output;
        assert_eq!(run(&mut book, "Configure"), ["True\tTrue"]);
        assert_eq!(run(&mut book, "Disable"), ["False"]);
        assert!(book.undo());
        assert_eq!(run(&mut book, "Check"), ["True"]);
        let saved = opened.source.save(book.presentation(), Default::default()).unwrap();
        let mut book = Document::new(open(saved).unwrap().presentation);
        let sheet = book.presentation().slides[0].id;
        assert_eq!(run_workbook_macro(&mut book, sheet, code, "Check", &[]).unwrap().immediate_output, ["True"]);
        let opened = open(chart_workbook_bytes_with_kind(NewChartKind::ClusteredColumn)).unwrap();
        let mut book = Document::new(opened.presentation);
        let sheet = book.presentation().slides[0].id;
        assert_eq!(run_workbook_macro(&mut book, sheet, code, "Invalid", &[]).unwrap().immediate_output, ["1004\tFalse"]);
    }

    #[test]
    fn vba_pie_leader_lines_persist_without_affecting_label_contents() {
        let opened = open(chart_workbook_bytes_with_kind(NewChartKind::Pie)).unwrap();
        let mut workbook = Document::new(opened.presentation);
        let sheet = workbook.presentation().slides[0].id;
        let code = r#"
Sub Configure()
    Dim item As Series
    Set item = ActiveSheet.ChartObjects(1).Chart.SeriesCollection(1)
    Debug.Print item.HasLeaderLines
    item.HasDataLabels = True
    item.DataLabels.ShowCategoryName = True
    item.HasLeaderLines = True
    Call ReadBack
End Sub
Sub Disable()
    ActiveSheet.ChartObjects(1).Chart.SeriesCollection(1).HasLeaderLines = False
    Call ReadBack
End Sub
Sub ReadBack()
    Dim item As Series
    Set item = ActiveSheet.ChartObjects(1).Chart.SeriesCollection(1)
    Debug.Print item.HasLeaderLines, item.DataLabels.ShowValue, item.DataLabels.ShowCategoryName
End Sub
"#;
        let result = run_workbook_macro(&mut workbook, sheet, code, "Configure", &[]).unwrap();
        assert_eq!(result.immediate_output, ["False", "True\tTrue\tTrue"]);
        let saved = opened.source.save(workbook.presentation(), Default::default()).unwrap();
        let opened = open(saved).unwrap();
        let mut reopened = Document::new(opened.presentation);
        let sheet = reopened.presentation().slides[0].id;
        let result = run_workbook_macro(&mut reopened, sheet, code, "ReadBack", &[]).unwrap();
        assert_eq!(result.immediate_output, ["True\tTrue\tTrue"]);
        let result = run_workbook_macro(&mut reopened, sheet, code, "Disable", &[]).unwrap();
        assert_eq!(result.immediate_output, ["False\tTrue\tTrue"]);
        let saved = opened.source.save(reopened.presentation(), Default::default()).unwrap();
        let mut reopened = Document::new(open(saved).unwrap().presentation);
        let sheet = reopened.presentation().slides[0].id;
        assert_eq!(
            run_workbook_macro(&mut reopened, sheet, code, "ReadBack", &[]).unwrap().immediate_output,
            ["False\tTrue\tTrue"],
        );
    }

    #[test]
    fn vba_chart_series_formula_updates_linked_and_literal_points_atomically() {
        let opened = open(chart_workbook_bytes_with_kind(NewChartKind::ClusteredColumn)).unwrap();
        let mut workbook = Document::new(opened.presentation);
        let sheet = workbook.presentation().slides[0].id;
        let code = r#"
Sub Configure()
    Dim data As Series
    Range("H1:H3").Value2 = Application.Transpose(Array("Amount", 12, 15))
    Set data = ActiveSheet.ChartObjects(1).Chart.SeriesCollection(1)
    data.Formula = "=SERIES(Sheet1!$H$1,{""North, East"",""South""},Sheet1!$H$2:$H$3,1)"
    Call ReadBack
    On Error Resume Next
    data.Formula = "=SERIES(""Bad"",{1,2},Sheet1!$H$2:$I$3,1)"
    Debug.Print Err.Number, data.Name
End Sub
Sub ReadBack()
    Dim data As Series, points As Variant
    Set data = ActiveSheet.ChartObjects(1).Chart.SeriesCollection(1)
    Debug.Print data.Formula
    points = data.Values
    Debug.Print data.Name, points(1), points(2)
End Sub
"#;
        let linked = r#"=SERIES(Sheet1!$H$1,{"North, East","South"},Sheet1!$H$2:$H$3,1)"#;
        let result = run_workbook_macro(&mut workbook, sheet, code, "Configure", &[]).unwrap();
        assert_eq!(result.immediate_output, [linked, "Amount\t12\t15", "1004\tAmount"]);
        assert_eq!(workbook.undo_len(), 1);
        let saved = opened.source.save(workbook.presentation(), Default::default()).unwrap();
        let mut workbook = Document::new(open(saved).unwrap().presentation);
        let sheet = workbook.presentation().slides[0].id;
        let result = run_workbook_macro(&mut workbook, sheet, code, "ReadBack", &[]).unwrap();
        assert_eq!(result.immediate_output, [linked, "Amount\t12\t15"]);
    }

    #[test]
    fn vba_chart_series_formula_keeps_worksheet_qualified_names_live() {
        let opened = open(chart_workbook_bytes_with_kind(NewChartKind::ClusteredColumn)).unwrap();
        let mut workbook = Document::new(opened.presentation);
        let sheet = workbook.presentation().slides[0].id;
        let code = r#"
Sub Configure()
    Dim data As Series
    Range("H1:I3").Value2 = Array("Revenue", "Month")
    Range("H2:H3").Value2 = Application.Transpose(Array(12, 15))
    Range("I2:I3").Value2 = Application.Transpose(Array("Jan", "Feb"))
    Names.Add Name:="MetricTitle", RefersTo:="=Sheet1!$H$1"
    Names.Add Name:="MetricData", RefersTo:="=Sheet1!$H$2:$H$3"
    Names.Add Name:="MetricLabels", RefersTo:="=Sheet1!$I$2:$I$3"
    Set data = ActiveSheet.ChartObjects(1).Chart.SeriesCollection(1)
    data.Formula = "=SERIES(Sheet1!MetricTitle,Sheet1!MetricLabels,Sheet1!MetricData,1)"
    Call ReadBack
    Range("H2:H3").Value2 = Application.Transpose(Array(18, 20))
    Names("MetricData").Name = "RenamedMetric"
    Call ReadBack
    On Error Resume Next
    data.Formula = "=SERIES(Sheet1!MetricTitle,Sheet1!MetricLabels,[Other.xlsx]Sheet1!MetricData,1)"
    Debug.Print Err.Number
End Sub

Sub ReadBack()
    Dim data As Series, points As Variant, labels As Variant
    Set data = ActiveSheet.ChartObjects(1).Chart.SeriesCollection(1)
    Debug.Print data.Formula
    points = data.Values
    labels = data.XValues
    Debug.Print data.Name, labels(2), points(1), points(2)
End Sub
"#;
        let linked = "=SERIES(Sheet1!MetricTitle,Sheet1!MetricLabels,Sheet1!MetricData,1)";
        let renamed = "=SERIES(Sheet1!MetricTitle,Sheet1!MetricLabels,Sheet1!RenamedMetric,1)";
        let result = run_workbook_macro(&mut workbook, sheet, code, "Configure", &[]).unwrap();
        assert_eq!(result.immediate_output, [
            linked, "Revenue\tFeb\t12\t15", renamed, "Revenue\tFeb\t18\t20", "1004",
        ]);
        let saved = opened.source.save(workbook.presentation(), Default::default()).unwrap();
        let mut workbook = Document::new(open(saved).unwrap().presentation);
        let sheet = workbook.presentation().slides[0].id;
        let result = run_workbook_macro(&mut workbook, sheet, code, "ReadBack", &[]).unwrap();
        assert_eq!(result.immediate_output, [renamed, "Revenue\tFeb\t18\t20"]);
    }

    #[test]
    fn vba_chart_series_formula_tracks_dynamic_named_ranges() {
        let opened = open(chart_workbook_bytes_with_kind(NewChartKind::ClusteredColumn)).unwrap();
        let mut workbook = Document::new(opened.presentation);
        let sheet = workbook.presentation().slides[0].id;
        let code = r#"
Sub Configure()
    Dim data As Series
    Range("H2:H3").Value2 = Application.Transpose(Array(12, 15))
    Names.Add Name:="MetricData", RefersTo:="=OFFSET(Sheet1!$H$2,0,0,COUNTA(Sheet1!$H$2:$H$4),1)"
    Set data = ActiveSheet.ChartObjects(1).Chart.SeriesCollection(1)
    data.Formula = "=SERIES(""Revenue"",,Sheet1!MetricData,1)"
    Call ReadBack
    Range("H4").Value2 = 25
    Call ReadBack
End Sub

Sub ReadBack()
    Dim data As Series, points As Variant
    Set data = ActiveSheet.ChartObjects(1).Chart.SeriesCollection(1)
    points = data.Values
    Debug.Print data.Formula
    Debug.Print UBound(points), points(UBound(points))
End Sub
"#;
        let linked = r#"=SERIES("Revenue",,Sheet1!MetricData,1)"#;
        let result = run_workbook_macro(&mut workbook, sheet, code, "Configure", &[]).unwrap();
        assert_eq!(result.immediate_output, [linked, "2\t15", linked, "3\t25"]);
        let saved = opened.source.save(workbook.presentation(), Default::default()).unwrap();
        let mut workbook = Document::new(open(saved).unwrap().presentation);
        let sheet = workbook.presentation().slides[0].id;
        let result = run_workbook_macro(&mut workbook, sheet, code, "ReadBack", &[]).unwrap();
        assert_eq!(result.immediate_output, [linked, "3\t25"]);
    }

    #[test]
    fn vba_chart_series_formula_local_uses_absolute_r1c1_and_bubble_sizes() {
        use super::super::{WorkbookEventRuntime, WorkbookExecution};

        let opened = open(chart_workbook_bytes_with_kind(NewChartKind::Bubble)).unwrap();
        let mut workbook = Document::new(opened.presentation);
        let sheet = workbook.presentation().slides[0].id;
        let code = r#"
Sub Configure()
    Dim data As Series, points As Variant
    Range("H1:H3").Value2 = Application.Transpose(Array("Amount", 12, 15))
    Set data = ActiveSheet.ChartObjects(1).Chart.SeriesCollection(1)
    data.FormulaR1C1Local = "=SERIE(Sheet1!L1C8;{1,5\2};Sheet1!L2C8:L3C8;1;{10\20})"
    Debug.Print data.FormulaR1C1Local
    Debug.Print data.FormulaR1C1
    points = data.XValues
    Debug.Print points(1) = 1.5, points(2) = 2
    On Error Resume Next
    data.FormulaR1C1 = "=SERIES(Sheet1!R[1]C8,{1,2},Sheet1!R2C8:R3C8,1,{10,20})"
    Debug.Print Err.Number, data.Name
End Sub
"#;
        let mut runtime = WorkbookEventRuntime::default();
        runtime.set_regional_test_profile("fr-CA", true);
        let mut runner = WorkbookMacro::load(code).unwrap();
        let result = runtime.dispatch(
            &mut workbook, sheet,
            WorkbookExecution::Procedure {
                runner: &mut runner, procedure: "Configure", form: None, arguments: &mut [],
            },
            &mut Default::default(), None, &mut true,
        ).unwrap();
        assert_eq!(result.immediate_output, [
            r#"=SERIE(Sheet1!L1C8;{1,5\2};Sheet1!L2C8:L3C8;1;{10\20})"#,
            "=SERIES(Sheet1!R1C8,{1.5,2},Sheet1!R2C8:R3C8,1,{10,20})",
            "True\tTrue",
            "1004\tAmount",
        ]);
        let slide = &workbook.presentation().slides[0];
        let shape = super::chart_shapes(slide).next().unwrap();
        let ShapeKind::Chart(chart) = &shape.kind else { panic!("chart") };
        assert_eq!(chart.groups[0].series[0].bubble_sizes.iter().flatten().map(|n| n.0).collect::<Vec<_>>(), [10., 20.]);
    }

    #[test]
    fn vba_chart_groups_persist_bubble_scale_and_keep_source_values() {
        let opened = open(chart_workbook_bytes_with_kind(NewChartKind::Bubble)).unwrap();
        let mut workbook = Document::new(opened.presentation);
        let sheet = workbook.presentation().slides[0].id;
        let shape = super::chart_shapes(&workbook.presentation().slides[0]).next().unwrap();
        let ShapeKind::Chart(chart) = &shape.kind else { panic!("chart") };
        let before = chart.groups[0].series[0].bubble_sizes.clone();
        assert!(!before.is_empty());
        let result = run_workbook_macro(&mut workbook, sheet, r#"
Sub Layout()
    With ActiveSheet.ChartObjects(1).Chart.ChartGroups(1)
        Debug.Print VarType(.BubbleScale), .BubbleScale
        .BubbleScale = 0
        Debug.Print .BubbleScale
        .BubbleScale = 300
        On Error Resume Next
        .BubbleScale = 301
        Debug.Print Err.Number, .BubbleScale
    End With
End Sub
"#, "Layout", &[]).unwrap();
        assert_eq!(result.immediate_output, ["3\t100", "0", "1004\t300"]);
        let saved = opened.source.save(workbook.presentation(), Default::default()).unwrap();
        let reopened = open(saved).unwrap();
        let shape = super::chart_shapes(&reopened.presentation.slides[0]).next().unwrap();
        let ShapeKind::Chart(chart) = &shape.kind else { panic!("chart") };
        assert_eq!(chart.groups[0].kind, ibis_doc_model::ChartType::Bubble { scale: 300 });
        assert_eq!(chart.groups[0].series[0].bubble_sizes, before);
    }

    #[test]
    fn vba_chart_groups_round_trip_three_dimensional_pie_rotation() {
        let opened = open(chart_workbook_bytes_with_kind(NewChartKind::Pie3D)).unwrap();
        let mut workbook = Document::new(opened.presentation);
        let slide = &workbook.presentation().slides[0];
        let sheet = slide.id;
        let shape = super::chart_shapes(slide).next().unwrap();
        let ShapeKind::Chart(chart) = &shape.kind else { panic!("chart") };
        let mut expected_view = chart.groups[0].three_d.unwrap();
        let result = run_workbook_macro(&mut workbook, sheet, r#"
Sub Layout()
    With ActiveSheet.ChartObjects(1).Chart.ChartGroups(1)
        Debug.Print .FirstSliceAngle
        .FirstSliceAngle = 360
        Debug.Print .FirstSliceAngle
    End With
End Sub
"#, "Layout", &[]).unwrap();
        assert_eq!(result.immediate_output, [expected_view.rot_y.to_string(), "360".into()]);
        expected_view.rot_y = 360;
        let saved = opened.source.save(workbook.presentation(), Default::default()).unwrap();
        let reopened = open(saved).unwrap();
        let shape = super::chart_shapes(&reopened.presentation.slides[0]).next().unwrap();
        let ShapeKind::Chart(chart) = &shape.kind else { panic!("chart") };
        assert_eq!(chart.groups[0].three_d, Some(expected_view));
        assert!(matches!(chart.groups[0].kind, ibis_doc_model::ChartType::Pie { first_angle: 0 }));
    }

    #[test]
    fn vba_embedded_chart_plot_options_refresh_hidden_data_and_round_trip() {
        let opened = open(chart_workbook_bytes()).unwrap();
        let mut workbook = Document::new(opened.presentation);
        let sheet = workbook.presentation().slides[0].id;
        let source = r#"
Sub Prepare()
    ActiveSheet.Range("A1") = 10
    ActiveSheet.Range("A2") = 25
    ActiveSheet.Rows(2).Hidden = True
End Sub
Sub ShowHidden()
    Dim plot As Chart, display As Excel.XlDisplayBlanksAs
    Set plot = ActiveSheet.ChartObjects(1).Chart
    Debug.Print VarType(plot.PlotVisibleOnly), plot.PlotVisibleOnly, plot.DisplayBlanksAs
    display = Excel.xlZero
    plot.PlotVisibleOnly = False
    plot.DisplayBlanksAs = display
    On Error Resume Next
    plot.DisplayBlanksAs = 4
    Debug.Print Err.Number, plot.PlotVisibleOnly, plot.DisplayBlanksAs
End Sub
Sub InterpolateVisible()
    With ActiveSheet.ChartObjects(1).Chart
        .PlotVisibleOnly = True
        .DisplayBlanksAs = xlInterpolated
        Debug.Print .PlotVisibleOnly, .DisplayBlanksAs
        .DisplayBlanksAs = xlNotPlotted
        Debug.Print .DisplayBlanksAs
    End With
End Sub
"#;
        let mut runtime = WorkbookMacro::load(source).unwrap();
        runtime
            .invoke(&mut workbook, sheet, "Prepare", &[])
            .unwrap();
        let verify = |workbook: &Document, visible_only, blanks, values: &[f64]| {
            let shape = super::chart_shapes(&workbook.presentation().slides[0])
                .next()
                .unwrap();
            let ShapeKind::Chart(chart) = &shape.kind else {
                panic!("chart")
            };
            assert_eq!(chart.plot_vis_only, visible_only);
            assert_eq!(chart.disp_blanks_as.unwrap_or_default(), blanks);
            assert_eq!(
                chart.groups[0].series[0]
                    .values
                    .iter()
                    .map(|value| value.unwrap().0)
                    .collect::<Vec<_>>(),
                values,
            );
        };
        use ibis_doc_model::DispBlanksAs::{Gap, Zero};
        verify(&workbook, true, Gap, &[10.]);
        assert_eq!(
            runtime
                .invoke(&mut workbook, sheet, "ShowHidden", &[])
                .unwrap()
                .immediate_output,
            ["11\tTrue\t1", "1004\tFalse\t2"],
        );
        verify(&workbook, false, Zero, &[10., 25.]);
        assert!(workbook.undo());
        verify(&workbook, true, Gap, &[10.]);
        assert!(workbook.redo());
        let bytes = opened
            .source
            .save(workbook.presentation(), Default::default())
            .unwrap();
        let reopened = open(bytes).unwrap();
        let mut workbook = Document::new(reopened.presentation);
        verify(&workbook, false, Zero, &[10., 25.]);
        let sheet = workbook.presentation().slides[0].id;
        assert_eq!(
            runtime
                .invoke(&mut workbook, sheet, "InterpolateVisible", &[])
                .unwrap()
                .immediate_output,
            ["True\t3", "1"],
        );
        verify(&workbook, true, Gap, &[10.]);
    }

    #[test]
    fn vba_embedded_chart_series_accept_cross_sheet_range_assignments() {
        let opened = open(chart_workbook_bytes()).unwrap();
        let mut workbook = Document::new(opened.presentation);
        let sheet = workbook.presentation().slides[0].id;
        let source = r#"
Sub LinkSeries()
    Dim data As Worksheet, item As Series, points As Variant
    Set data = Worksheets.Add(After:=Worksheets(1))
    data.Name = "Monthly data"
    data.Range("A1") = "Jan"
    data.Range("A2") = "Feb"
    data.Range("A3") = "Mar"
    data.Range("B1") = 100
    data.Range("B2") = 200
    data.Range("B3") = 300
    data.Range("C1") = 11
    data.Range("D1") = 21
    data.Range("E1") = 31
    Set item = Worksheets(1).ChartObjects(1).Chart.SeriesCollection(1)
    With item
        .Values = data.Range("B1:B3")
        .XValues = data.Range("A1:A3")
        points = .Values
        Debug.Print points(2)
    End With
    CallByName item, "Values", vbLet, data.Range("C1:E1")
    data.Range("D1") = 121
    On Error Resume Next
    item.Values = data.Range("B1:C2")
    Debug.Print Err.Number
    Err.Clear
    item.XValues = data.Range("A1,A3")
    Debug.Print Err.Number
End Sub
Sub ReadAndEditSource()
    Dim item As Series, points As Variant, labels As Variant
    Set item = Worksheets(1).ChartObjects(1).Chart.SeriesCollection(1)
    points = item.Values
    labels = item.XValues
    Debug.Print points(2), labels(2)
    Worksheets("Monthly data").Range("E1") = 94
    Worksheets("Monthly data").Range("A3") = "March"
    points = item.Values
    labels = item.XValues
    Debug.Print points(3), labels(3)
End Sub
"#;
        let mut runtime = WorkbookMacro::load(source).unwrap();
        assert_eq!(
            runtime
                .invoke(&mut workbook, sheet, "LinkSeries", &[])
                .unwrap()
                .immediate_output,
            ["200", "1004", "1004"],
        );
        let verify = |workbook: &Document| {
            let shape = super::chart_shapes(&workbook.presentation().slides[0])
                .next()
                .unwrap();
            let ShapeKind::Chart(chart) = &shape.kind else {
                panic!("chart")
            };
            assert_eq!(
                chart.cell_refs[0].values.as_deref(),
                Some("'Monthly data'!$C$1:$E$1")
            );
            assert_eq!(
                chart.cell_refs[0].categories.as_deref(),
                Some("'Monthly data'!$A$1:$A$3")
            );
        };
        verify(&workbook);
        assert!(workbook.undo());
        assert_eq!(workbook.presentation().slides.len(), 1);
        assert!(workbook.redo());
        let bytes = opened
            .source
            .save(workbook.presentation(), Default::default())
            .unwrap();
        let reopened = open(bytes).unwrap();
        let mut workbook = Document::new(reopened.presentation);
        let sheet = workbook.presentation().slides[0].id;
        verify(&workbook);
        assert_eq!(
            runtime
                .invoke(&mut workbook, sheet, "ReadAndEditSource", &[])
                .unwrap()
                .immediate_output,
            ["121\tFeb", "94\tMarch"],
        );
    }

    #[test]
    fn vba_embedded_chart_new_series_adds_linked_and_blank_series_without_copying_data() {
        let opened = open(chart_workbook_bytes()).unwrap();
        let mut workbook = Document::new(opened.presentation);
        let sheet = workbook.presentation().slides[0].id;
        let source = Arc::new(opened.source);
        let macros = r#"
Sub AddSeries()
    Dim frame As ChartObject, collection As SeriesCollection
    Dim linked As Series, blank As Series, seed As Series
    ActiveSheet.Range("A1") = 10
    ActiveSheet.Range("A2") = 20
    ActiveSheet.Range("C1") = 42
    ActiveSheet.Range("C2") = 99
    Set collection = ActiveSheet.ChartObjects(1).Chart.SeriesCollection
    Set linked = collection.NewSeries
    linked.Name = "Forecast"
    linked.Values = ActiveSheet.Range("C1:C2")
    Set blank = collection.NewSeries
    blank.Name = "Ready for input"
    Debug.Print collection.Count, collection(2) Is linked, collection(3) Is blank
    Set frame = ActiveSheet.ChartObjects.Add(10, 220, 200, 125)
    Set seed = frame.Chart.SeriesCollection.NewSeries
    seed.Name = "Seed"
    seed.Values = Array(17, 23)
    Debug.Print frame.Chart.SeriesCollection.Count, seed.PlotOrder
    On Error Resume Next
    Set seed = collection.NewSeries(1)
    Debug.Print Err.Number, collection.Count
End Sub
"#;
        let mut runtime = WorkbookMacro::load(macros).unwrap();
        runtime.set_workbook_source(Some(source.clone()));
        assert_eq!(
            runtime
                .invoke(&mut workbook, sheet, "AddSeries", &[])
                .unwrap()
                .immediate_output,
            ["3\tTrue\tTrue", "1\t1", "450\t3"],
        );
        assert!(workbook.undo());
        assert_eq!(
            super::chart_shapes(&workbook.presentation().slides[0]).count(),
            1
        );
        assert!(workbook.redo());
        let bytes = source
            .save(workbook.presentation(), Default::default())
            .unwrap();
        let reopened = open(bytes).unwrap();
        let charts: Vec<_> = super::chart_shapes(&reopened.presentation.slides[0])
            .filter_map(|shape| match &shape.kind {
                ShapeKind::Chart(chart) => Some(chart.as_ref()),
                _ => None,
            })
            .collect();
        assert_eq!(charts.len(), 2);
        let original = &charts[0].groups[0].series;
        assert_eq!(original.len(), 3);
        assert_eq!(original[0].values[1], Some(ibis_doc_model::Number(20.)));
        assert_eq!(original[1].name, "Forecast");
        assert_eq!(original[1].values[1], Some(ibis_doc_model::Number(99.)));
        assert_eq!(
            charts[0].cell_refs[1].values.as_deref(),
            Some("Sheet1!$C$1:$C$2")
        );
        assert_eq!(original[2].name, "Ready for input");
        assert!(original[2].values.is_empty());
        let seeded = &charts[1].groups[0].series;
        assert_eq!(seeded.len(), 1);
        assert_eq!(seeded[0].name, "Seed");
        assert_eq!(seeded[0].values[1], Some(ibis_doc_model::Number(23.)));
    }

    #[test]
    fn vba_embedded_chart_axes_use_existing_axis_identity_and_persist_style_edits() {
        let opened = open(chart_workbook_bytes()).unwrap();
        let mut workbook = Document::new(opened.presentation);
        let sheet = workbook.presentation().slides[0].id;
        let before = workbook.presentation().clone();
        let source = r#"
Sub EditAxes()
    Dim plot As Chart, collection As Excel.Axes, x As Excel.Axis, y As Axis, entry As Axis
    Dim axisKind As Excel.XlAxisType, axisGroup As Excel.XlAxisGroup
    Dim caption As Excel.AxisTitle
    Dim lines As Excel.Gridlines, line As Excel.Border
    Set plot = ActiveSheet.ChartObjects(1).Chart
    Set collection = plot.Axes
    axisKind = Excel.xlValue
    axisGroup = Excel.xlPrimary
    Set x = collection(xlCategory)
    Set y = collection.Item(AxisGroup:=axisGroup, Type:=axisKind)
    Debug.Print collection.Count, x Is plot.Axes(xlCategory), y.Parent Is plot
    For Each entry In collection
        Debug.Print entry.Type, entry.AxisGroup
    Next
    x.ReversePlotOrder = True
    y.HasMajorGridlines = True
    y.HasMinorGridlines = True
    Set lines = y.MajorGridlines
    Set line = lines.Border
    line.Color = RGB(20, 30, 40)
    line.LineStyle = xlDash
    y.MinorGridlines.Border.Color = RGB(130, 140, 160)
    y.MinorGridlines.Border.LineStyle = xlDot
    Debug.Print line.Color, line.Parent Is lines, lines.Parent Is y
    x.HasTitle = True
    Set caption = x.AxisTitle
    caption.Text = "Month"
    y.HasTitle = True
    y.AxisTitle.Caption = "Actual sales"
    Debug.Print caption.Caption, caption.Parent Is x
    On Error Resume Next
    Set entry = plot.Axes(xlValue, xlSecondary)
    Debug.Print Err.Number
End Sub
Sub ReadAxes()
    Dim plot As Chart
    Set plot = ActiveSheet.ChartObjects(1).Chart
    With plot.Axes(xlCategory)
        Debug.Print .ReversePlotOrder, .AxisTitle.Text
    End With
    With plot.Axes(xlValue)
        Debug.Print .HasMajorGridlines, .HasMinorGridlines, .AxisTitle.Text
        Debug.Print .MajorGridlines.Border.Color, .MinorGridlines.Border.Color, .MajorGridlines.Border.LineStyle, .MinorGridlines.Border.LineStyle
    End With
End Sub
Sub DeleteMinorGridlines()
    Dim axis As Axis, lines As Gridlines
    Set axis = ActiveSheet.ChartObjects(1).Chart.Axes(xlValue)
    Set lines = axis.MinorGridlines
    lines.Delete
    Debug.Print axis.HasMajorGridlines, axis.HasMinorGridlines
    On Error Resume Next
    Debug.Print lines.Border.Color
    Debug.Print Err.Number
End Sub
Sub DeleteTitle()
    Dim axis As Axis, caption As AxisTitle
    Set axis = ActiveSheet.ChartObjects(1).Chart.Axes(xlValue)
    Set caption = axis.AxisTitle
    caption.Delete
    Debug.Print axis.HasTitle
    On Error Resume Next
    Debug.Print caption.Text
    Debug.Print Err.Number
End Sub
"#;
        let mut runtime = WorkbookMacro::load(source).unwrap();
        assert_eq!(
            runtime
                .invoke(&mut workbook, sheet, "EditAxes", &[])
                .unwrap()
                .immediate_output,
            [
                "2\tTrue\tTrue",
                "1\t1",
                "2\t1",
                "2629140\tTrue\tTrue",
                "Month\tTrue",
                "1004"
            ],
        );
        assert!(workbook.undo());
        assert_eq!(workbook.presentation(), &before);
        assert!(workbook.redo());
        let bytes = opened
            .source
            .save(workbook.presentation(), Default::default())
            .unwrap();
        let reopened = open(bytes).unwrap();
        let mut workbook = Document::new(reopened.presentation);
        let sheet = workbook.presentation().slides[0].id;
        assert_eq!(
            runtime
                .invoke(&mut workbook, sheet, "ReadAxes", &[])
                .unwrap()
                .immediate_output,
            [
                "True\tMonth",
                "True\tTrue\tActual sales",
                "2629140\t10521730\t-4115\t-4118"
            ],
        );
        assert_eq!(
            runtime
                .invoke(&mut workbook, sheet, "DeleteTitle", &[])
                .unwrap()
                .immediate_output,
            ["False", "1004"],
        );
        assert_eq!(
            runtime
                .invoke(&mut workbook, sheet, "DeleteMinorGridlines", &[])
                .unwrap()
                .immediate_output,
            ["True\tFalse", "1004"],
        );
        let bytes = reopened
            .source
            .save(workbook.presentation(), Default::default())
            .unwrap();
        let reopened = open(bytes).unwrap();
        let shape = super::chart_shapes(&reopened.presentation.slides[0])
            .next()
            .unwrap();
        let ShapeKind::Chart(chart) = &shape.kind else {
            panic!("chart")
        };
        let category = crate::chart_edit::category_axis(chart).unwrap();
        let value = crate::chart_edit::value_axis(chart).unwrap();
        assert_eq!(chart.axes[category].title.as_ref().unwrap().text, "Month");
        assert!(chart.axes[value].title.is_none());
        assert_eq!(
            chart.axes[value].gridlines.as_ref().unwrap().color.rgb,
            ibis_doc_model::Rgb(0x141e28),
        );
        assert!(chart.axes[value].minor_gridlines.is_none());
    }

    #[test]
    fn vba_embedded_chart_series_literal_x_values_detach_and_save_text_or_numeric_points() {
        for (kind, source_values, array, expected, xml_literal, precise_category) in [
            (
                NewChartKind::ClusteredColumn,
                ["\"Jan\"", "\"Feb\""],
                "Array(\"Jan\", \"Feb\")",
                "Jan\tFeb\t8",
                "strLit",
                None,
            ),
            (
                NewChartKind::ClusteredColumn,
                ["-2.5", "12.25"],
                "Array(-2.5000000000000004#, 12.25#)",
                "-2.5000000000000004\t12.25\t5",
                "numLit",
                Some(-2.500_000_000_000_000_4),
            ),
            (
                NewChartKind::Scatter,
                ["-2.5", "12.25"],
                "Array(-2.5, 12.25)",
                "-2.5\t12.25\t5",
                "numLit",
                None,
            ),
        ] {
            let opened = open(chart_workbook_bytes_with_kind(kind)).unwrap();
            let mut workbook = Document::new(opened.presentation);
            let sheet = workbook.presentation().slides[0].id;
            let before = workbook.presentation().clone();
            let code = format!(
                r#"
Sub SetPoints()
    Dim item As Series
    ActiveSheet.Range("C1") = {}
    ActiveSheet.Range("C2") = {}
    Set item = ActiveSheet.ChartObjects(1).Chart.SeriesCollection(1)
    item.XValues = ActiveSheet.Range("C1:C2")
    item.XValues = {}
    ActiveSheet.Range("C2") = "Won't change the stored labels"
End Sub
Sub ReadPoints()
    Dim points As Variant
    points = ActiveSheet.ChartObjects(1).Chart.SeriesCollection(1).XValues
    Debug.Print points(1), points(2), VarType(points(2))
End Sub
Sub RejectMixedPoints()
    Dim item As Series
    Set item = ActiveSheet.ChartObjects(1).Chart.SeriesCollection(1)
    On Error Resume Next
    item.XValues = Array(120, "not numeric")
    Debug.Print Err.Number
End Sub
"#,
                source_values[0], source_values[1], array
            );
            let mut runtime = WorkbookMacro::load(&code).unwrap();
            runtime
                .invoke(&mut workbook, sheet, "SetPoints", &[])
                .unwrap();
            assert_eq!(
                runtime
                    .invoke(&mut workbook, sheet, "RejectMixedPoints", &[])
                    .unwrap()
                    .immediate_output,
                ["13"],
            );
            assert_eq!(
                runtime
                    .invoke(&mut workbook, sheet, "ReadPoints", &[])
                    .unwrap()
                    .immediate_output,
                [expected]
            );
            assert!(workbook.undo());
            assert_eq!(workbook.presentation(), &before);
            assert!(workbook.redo());
            let bytes = opened
                .source
                .save(workbook.presentation(), Default::default())
                .unwrap();
            let package = ibis_ooxml::Package::open(bytes.clone()).unwrap();
            let part = package
                .names()
                .find(|name| name.starts_with("xl/charts/chart") && name.ends_with(".xml"))
                .unwrap();
            let doc = package.xml(part).unwrap();
            assert!(
                doc.descendants(doc.root_element().unwrap())
                    .into_iter()
                    .any(|node| doc.local_name(node) == xml_literal)
            );
            let reopened = open(bytes).unwrap();
            let mut workbook = Document::new(reopened.presentation);
            if let Some(expected) = precise_category {
                let shape = super::chart_shapes(&workbook.presentation().slides[0])
                    .next()
                    .unwrap();
                let ShapeKind::Chart(chart) = &shape.kind else {
                    panic!("chart")
                };
                let Some(ibis_doc_model::CategoryLiterals::Numbers { values, .. }) =
                    &chart.groups[0].series[0].literal_categories
                else {
                    panic!("expected numeric category literals");
                };
                assert_eq!(values[0].unwrap().0.to_bits(), f64::to_bits(expected));
            }
            let sheet = workbook.presentation().slides[0].id;
            assert_eq!(
                runtime
                    .invoke(&mut workbook, sheet, "ReadPoints", &[])
                    .unwrap()
                    .immediate_output,
                [expected]
            );
        }
    }

    #[test]
    fn vba_chart_evaluate_resolves_chart_objects_and_owning_sheet_cells() {
        let opened = open(chart_workbook_bytes_with_kind(NewChartKind::ClusteredColumn)).unwrap();
        let mut workbook = Document::new(opened.presentation);
        let sheet = workbook.presentation().slides[0].id;
        let source = r#"
Sub EvaluateChart()
    Dim c As Chart
    Set c = ActiveSheet.ChartObjects(1).Chart
    c.HasLegend = True
    c.HasTitle = True
    Debug.Print c.Evaluate(Name:="Legend") Is c.Legend, c.[Plot Area] Is c.PlotArea
    Debug.Print c.Evaluate("Chart Area") Is c.ChartArea, c.[Chart Title] Is c.ChartTitle
    Debug.Print c.[Series 1] Is c.SeriesCollection(1)
    Range("A10").Value = 37
    Debug.Print c.[A10].Value, c.Evaluate("SUM(A10,5)")
    On Error Resume Next
    Debug.Print c.Evaluate()
    Debug.Print Err.Number
End Sub
"#;
        let result = run_workbook_macro(&mut workbook, sheet, source, "EvaluateChart", &[]).unwrap();
        assert_eq!(
            result.immediate_output,
            ["True\tTrue", "True\tTrue", "True", "37\t42", "449"]
        );
    }

    #[test]
    fn vba_chart_title_and_legend_fonts_round_trip() {
        let opened = open(chart_workbook_bytes_with_kind(NewChartKind::ClusteredColumn)).unwrap();
        let mut workbook = Document::new(opened.presentation);
        let sheet = workbook.presentation().slides[0].id;
        let source = r#"
Sub SetFonts()
    Dim c As Chart, textFont As Font
    Set c = ActiveSheet.ChartObjects(1).Chart
    c.HasLegend = True
    c.HasTitle = True
    c.ChartTitle.Text = "Revenue"
    Set textFont = c.[Legend].Font
    Debug.Print textFont Is c.Legend.Font, textFont.Parent Is c.Legend
    textFont.Name = "Arial"
    textFont.Color = RGB(12, 34, 56)
    textFont.Size = 13.5
    textFont.Bold = True
    c.ChartTitle.Font.Name = "Verdana"
    c.ChartTitle.Font.Size = 24
    On Error Resume Next
    c.ChartTitle.Font.Size = 0
    Debug.Print Err.Number
End Sub

Sub ReadFonts()
    With ActiveSheet.ChartObjects(1).Chart
        Debug.Print .Legend.Font.Name, .Legend.Font.Size, .Legend.Font.Bold, .Legend.Font.Color
        Debug.Print .ChartTitle.Text, .ChartTitle.Font.Name, .ChartTitle.Font.Size
    End With
End Sub

Sub ResizeTitle()
    ActiveSheet.ChartObjects(1).Chart.ChartTitle.Font.Size = 25
End Sub
"#;
        let result = run_workbook_macro(&mut workbook, sheet, source, "SetFonts", &[]).unwrap();
        assert_eq!(result.immediate_output, ["True\tTrue", "1004"]);
        let bytes = opened.source.save(workbook.presentation(), Default::default()).unwrap();
        let reopened = open(bytes).unwrap();
        let mut workbook = Document::new(reopened.presentation);
        let sheet = workbook.presentation().slides[0].id;
        let result = run_workbook_macro(&mut workbook, sheet, source, "ReadFonts", &[]).unwrap();
        assert_eq!(result.immediate_output, ["Arial\t13.5\tTrue\t3678732", "Revenue\tVerdana\t24"]);
        run_workbook_macro(&mut workbook, sheet, source, "ResizeTitle", &[]).unwrap();
        let bytes = reopened.source.save(workbook.presentation(), Default::default()).unwrap();
        let mut workbook = Document::new(open(bytes).unwrap().presentation);
        let sheet = workbook.presentation().slides[0].id;
        let result = run_workbook_macro(&mut workbook, sheet, source, "ReadFonts", &[]).unwrap();
        assert_eq!(result.immediate_output, ["Arial\t13.5\tTrue\t3678732", "Revenue\tVerdana\t25"]);
    }

    #[test]
    fn vba_chart_has_axis_removes_and_restores_classified_axes_across_xlsx_saves() {
        let opened = open(chart_workbook_bytes_with_kind(NewChartKind::ClusteredColumn)).unwrap();
        let mut workbook = Document::new(opened.presentation);
        let sheet = workbook.presentation().slides[0].id;
        let source = r#"
Sub HideAxes()
    Dim c As Chart
    Set c = ActiveSheet.ChartObjects(1).Chart
    Debug.Print c.HasAxis(xlCategory), c.HasAxis(Index2:=xlPrimary, Index1:=xlValue)
    c.HasAxis(xlCategory, xlPrimary) = False
    Debug.Print c.HasAxis(xlCategory), c.HasAxis(xlValue), c.Axes.Count
    c.Axes(xlValue).Delete
    Debug.Print c.Axes.Count
    On Error Resume Next
    Debug.Print c.Axes(xlValue).Type
    Debug.Print Err.Number
End Sub

Sub RestoreAxes()
    With ActiveSheet.ChartObjects(1).Chart
        Debug.Print .HasAxis(xlCategory), .HasAxis(xlValue), .Axes.Count
        .HasAxis(xlValue, xlPrimary) = True
        Debug.Print .HasAxis(xlCategory), .HasAxis(xlValue), .Axes.Count
        .HasAxis(xlCategory) = True
        Debug.Print .HasAxis(xlCategory), .HasAxis(xlValue), .Axes.Count
    End With
End Sub
"#;
        let result = run_workbook_macro(&mut workbook, sheet, source, "HideAxes", &[]).unwrap();
        assert_eq!(result.immediate_output, ["True\tTrue", "False\tTrue\t1", "0", "1004"]);
        let saved = opened.source.save(workbook.presentation(), Default::default()).unwrap();
        let opened = open(saved).unwrap();
        let mut workbook = Document::new(opened.presentation);
        let sheet = workbook.presentation().slides[0].id;
        let result = run_workbook_macro(&mut workbook, sheet, source, "RestoreAxes", &[]).unwrap();
        assert_eq!(result.immediate_output, ["False\tFalse\t0", "False\tTrue\t1", "True\tTrue\t2"]);
        let saved = opened.source.save(workbook.presentation(), Default::default()).unwrap();
        let reopened = open(saved).unwrap();
        let chart = super::chart_shapes(&reopened.presentation.slides[0]).next().unwrap();
        let ShapeKind::Chart(chart) = &chart.kind else { panic!("expected worksheet chart") };
        assert_eq!(chart.axes.iter().filter(|axis| !axis.deleted).count(), 2);
    }

    #[test]
    fn vba_chart_data_table_edits_flags_and_round_trips() {
        let opened = open(chart_workbook_bytes_with_kind(NewChartKind::ClusteredColumn)).unwrap();
        let mut workbook = Document::new(opened.presentation);
        let sheet = workbook.presentation().slides[0].id;
        let source = r#"
Sub AddTable()
    Dim c As Excel.Chart, table As Excel.DataTable
    Set c = ActiveSheet.ChartObjects(1).Chart
    Debug.Print c.HasDataTable
    On Error Resume Next
    Set table = c.DataTable
    Debug.Print Err.Number
    On Error GoTo 0

    c.HasDataTable = True
    Set table = c.DataTable
    Debug.Print TypeName(table), table.Parent Is c, table.Application Is Application
    table.HasBorderHorizontal = False
    table.HasBorderVertical = False
    table.HasBorderOutline = False
    table.ShowLegendKey = True
    c.HasDataTable = True
End Sub

Sub ReadTable()
    With ActiveSheet.ChartObjects(1).Chart
        Debug.Print .HasDataTable
        With .DataTable
            Debug.Print .HasBorderHorizontal, .HasBorderVertical, .HasBorderOutline, .ShowLegendKey
        End With
    End With
End Sub

Sub RemoveTable()
    With ActiveSheet.ChartObjects(1).Chart
        .DataTable.Delete
        Debug.Print .HasDataTable
    End With
End Sub
"#;
        let result = run_workbook_macro(&mut workbook, sheet, source, "AddTable", &[]).unwrap();
        assert_eq!(result.immediate_output, ["False", "1004", "DataTable\tTrue\tTrue"]);
        let saved = opened.source.save(workbook.presentation(), Default::default()).unwrap();
        let reopened = open(saved).unwrap();
        let mut workbook = Document::new(reopened.presentation);
        let sheet = workbook.presentation().slides[0].id;
        let result = run_workbook_macro(&mut workbook, sheet, source, "ReadTable", &[]).unwrap();
        assert_eq!(result.immediate_output, ["True", "False\tFalse\tFalse\tTrue"]);
        let result = run_workbook_macro(&mut workbook, sheet, source, "RemoveTable", &[]).unwrap();
        assert_eq!(result.immediate_output, ["False"]);
        let saved = reopened.source.save(workbook.presentation(), Default::default()).unwrap();
        let reopened = open(saved).unwrap();
        let chart = super::chart_shapes(&reopened.presentation.slides[0]).next().unwrap();
        let ShapeKind::Chart(chart) = &chart.kind else { panic!("expected worksheet chart") };
        assert!(chart.data_table.is_none());
    }

    #[test]
    fn vba_chart_line_marker_defaults_survive_empty_chart_and_new_series() {
        let opened = open(blank_file(Kind::Workbook).unwrap()).unwrap();
        let mut workbook = Document::new(opened.presentation);
        let sheet = workbook.presentation().slides[0].id;
        let source = Arc::new(opened.source);
        let code = r#"
Sub CreateEmpty()
    With ActiveSheet.ChartObjects.Add(20, 25, 240, 150).Chart
        .ChartType = xlLineMarkers
        Debug.Print .ChartType, .SeriesCollection.Count
    End With
End Sub

Sub ReadType()
    With ActiveSheet.ChartObjects(1).Chart
        Debug.Print .ChartType, .SeriesCollection.Count
    End With
End Sub

Sub AddSeries()
    Dim plot As Chart, points As Series
    Set plot = ActiveSheet.ChartObjects(1).Chart
    Set points = plot.SeriesCollection.NewSeries
    points.Values = Array(1, 2, 3)
    Debug.Print plot.ChartType, points.MarkerStyle, points.MarkerSize
    Range("A1:A3").Value2 = 12
    plot.SetSourceData Range("A1:A3")
End Sub

Sub ReadSeries()
    With ActiveSheet.ChartObjects(1).Chart.SeriesCollection(1)
        Debug.Print .MarkerStyle, .MarkerSize
    End With
End Sub
"#;
        let mut runtime = WorkbookMacro::load(code).unwrap();
        runtime.set_workbook_source(Some(source.clone()));
        let result = runtime.invoke(&mut workbook, sheet, "CreateEmpty", &[]).unwrap();
        assert_eq!(result.immediate_output, ["65\t0"]);
        let saved = source.save(workbook.presentation(), Default::default()).unwrap();
        let opened = open(saved).unwrap();
        let mut workbook = Document::new(opened.presentation);
        let sheet = workbook.presentation().slides[0].id;
        let result = runtime.invoke(&mut workbook, sheet, "ReadType", &[]).unwrap();
        assert_eq!(result.immediate_output, ["65\t0"]);
        let result = runtime.invoke(&mut workbook, sheet, "AddSeries", &[]).unwrap();
        assert_eq!(result.immediate_output, ["65\t-4105\t5"]);
        let saved = opened.source.save(workbook.presentation(), Default::default()).unwrap();
        let reopened = open(saved).unwrap();
        let mut workbook = Document::new(reopened.presentation);
        let sheet = workbook.presentation().slides[0].id;
        let result = runtime.invoke(&mut workbook, sheet, "ReadSeries", &[]).unwrap();
        assert_eq!(result.immediate_output, ["-4105\t5"]);
    }

    #[test]
    fn vba_chart_series_marker_styles_and_sizes_round_trip() {
        let opened = open(chart_workbook_bytes_with_kind(NewChartKind::Line)).unwrap();
        let mut workbook = Document::new(opened.presentation);
        let sheet = workbook.presentation().slides[0].id;
        let macro_source = r#"
Sub SetMarkers()
    Dim dates As Series, style As Excel.XlMarkerStyle
    Set dates = ActiveSheet.ChartObjects(1).Chart.SeriesCollection(1)
    style = Excel.XlMarkerStyle.xlMarkerStyleStar
    dates.MarkerStyle = style
    dates.MarkerSize = 72
    Debug.Print dates.MarkerStyle, dates.MarkerSize
    On Error Resume Next
    dates.MarkerSize = 73
    Debug.Print Err.Number, dates.MarkerSize
    Err.Clear
    dates.MarkerStyle = xlMarkerStylePicture
    Debug.Print Err.Number, dates.MarkerStyle
    Err.Clear
    dates.MarkerStyle = 999
    Debug.Print Err.Number, dates.MarkerStyle
End Sub

Sub ReadMarkers()
    With ActiveSheet.ChartObjects(1).Chart.SeriesCollection(1)
        Debug.Print .MarkerStyle, .MarkerSize
    End With
End Sub

Sub HideMarkers()
    With ActiveSheet.ChartObjects(1).Chart.SeriesCollection(1)
        .MarkerStyle = xlMarkerStyleNone
        .MarkerSize = 2
    End With
End Sub

Sub AutoMarkers()
    ActiveSheet.ChartObjects(1).Chart.SeriesCollection(1).MarkerStyle = xlMarkerStyleAutomatic
End Sub
"#;
        let run = |book: &mut Document, name| {
            run_workbook_macro(book, sheet, macro_source, name, &[]).unwrap().immediate_output
        };
        let reopen = |book: &Document, source: &ibis_formats::Source| {
            let saved = source.save(book.presentation(), Default::default()).unwrap();
            let opened = open(saved).unwrap();
            (Document::new(opened.presentation), opened.source)
        };
        assert_eq!(
            run(&mut workbook, "SetMarkers"),
            ["5\t72", "1004\t72", "1004\t5", "1004\t5"]
        );
        let (mut workbook, source) = reopen(&workbook, &opened.source);
        assert_eq!(run(&mut workbook, "ReadMarkers"), ["5\t72"]);
        run(&mut workbook, "HideMarkers");
        let (mut workbook, source) = reopen(&workbook, &source);
        assert_eq!(run(&mut workbook, "ReadMarkers"), ["-4142\t2"]);
        run(&mut workbook, "AutoMarkers");
        let (mut workbook, _) = reopen(&workbook, &source);
        assert_eq!(run(&mut workbook, "ReadMarkers"), ["-4105\t2"]);
    }

    #[test]
    fn vba_chart_type_reads_extended_worksheet_chart_layouts() {
        let source = r#"
Sub ReadChartType()
    Debug.Print ActiveSheet.ChartObjects(1).Chart.ChartType
End Sub
"#;
        for (kind, expected) in [
            (NewChartKind::Histogram, "118"),
            (NewChartKind::Waterfall, "119"),
            (NewChartKind::Pareto, "122"),
            (NewChartKind::Funnel, "123"),
        ] {
            let opened = open(chart_workbook_bytes_with_kind(kind)).unwrap();
            let mut workbook = Document::new(opened.presentation);
            let sheet = workbook.presentation().slides[0].id;
            let result = run_workbook_macro(&mut workbook, sheet, source, "ReadChartType", &[]).unwrap();
            assert_eq!(result.immediate_output, [expected]);
        }
    }

    #[test]
    fn vba_chart_type_converts_column_to_line_and_preserves_data() {
        let opened = open(chart_workbook_bytes_with_kind(NewChartKind::ClusteredColumn)).unwrap();
        let mut workbook = Document::new(opened.presentation);
        let sheet = workbook.presentation().slides[0].id;
        let code = r#"
Sub ChangeChart()
    Dim c As Chart, kind As Excel.XlChartType
    Set c = ActiveSheet.ChartObjects(1).Chart
    Dim initial As Variant
    initial = c.SeriesCollection(1).Values
    Debug.Print c.ChartType
    kind = Excel.XlChartType.xlColumnStacked
    c.ChartType = kind
    Debug.Print c.ChartType
    c.ChartType = xlLineMarkersStacked
    Debug.Print c.ChartType
    c.ChartType = xlAreaStacked100
    Debug.Print c.ChartType
    c.ChartType = xlLine
    Dim current As Variant
    current = c.SeriesCollection(1).Values
    Debug.Print c.ChartType, initial(1) = current(1)
    On Error Resume Next
    c.ChartType = xlPie
    Debug.Print Err.Number, c.ChartType
End Sub

Sub ReadChart()
    Debug.Print ActiveSheet.ChartObjects(1).Chart.ChartType
End Sub
"#;
        let result = run_workbook_macro(&mut workbook, sheet, code, "ChangeChart", &[]).unwrap();
        assert_eq!(result.immediate_output, ["51", "52", "66", "77", "4	True", "1004	4"]);
        let bytes = opened.source.save(workbook.presentation(), Default::default()).unwrap();
        let mut reopened = Document::new(open(bytes).unwrap().presentation);
        let sheet = reopened.presentation().slides[0].id;
        let result = run_workbook_macro(&mut reopened, sheet, code, "ReadChart", &[]).unwrap();
        assert_eq!(result.immediate_output, ["4"]);
    }

    #[test]
    fn vba_axis_scale_type_and_log_base_update_chart_rendering_model_and_round_trip() {
        let opened = open(chart_workbook_bytes_with_kind(NewChartKind::ClusteredColumn)).unwrap();
        let mut workbook = Document::new(opened.presentation);
        let sheet = workbook.presentation().slides[0].id;
        let macro_source = r#"
Sub Configure()
    Dim a As Axis, scale As Excel.XlScaleType
    Set a = ActiveSheet.ChartObjects(1).Chart.Axes(xlValue)
    scale = Excel.XlScaleType.xlScaleLogarithmic
    Debug.Print a.ScaleType
    a.ScaleType = scale
    Debug.Print a.LogBase
    a.LogBase = 2.5
    On Error Resume Next
    a.LogBase = 1
    Debug.Print Err.Number
    On Error GoTo 0
    ReadBack
End Sub

Sub ResetScale()
    ActiveSheet.ChartObjects(1).Chart.Axes(xlValue).ScaleType = xlScaleLinear
    ReadBack
End Sub

Sub ReadBack()
    Dim a As Axis
    Set a = ActiveSheet.ChartObjects(1).Chart.Axes(xlValue)
    Debug.Print a.ScaleType, a.LogBase
End Sub
"#;
        let expected = "-4133	2.5";
        let result = run_workbook_macro(&mut workbook, sheet, macro_source, "Configure", &[]).unwrap();
        assert_eq!(result.immediate_output, ["-4132", "10", "1004", expected]);
        let saved = opened.source.save(workbook.presentation(), Default::default()).unwrap();
        assert!(workbook.undo());
        let result = run_workbook_macro(&mut workbook, sheet, macro_source, "ReadBack", &[]).unwrap();
        assert_eq!(result.immediate_output, ["-4132	10"]);
        let mut reopened = Document::new(open(saved).unwrap().presentation);
        let sheet = reopened.presentation().slides[0].id;
        let result = run_workbook_macro(&mut reopened, sheet, macro_source, "ReadBack", &[]).unwrap();
        assert_eq!(result.immediate_output, [expected]);
        let result = run_workbook_macro(&mut reopened, sheet, macro_source, "ResetScale", &[]).unwrap();
        assert_eq!(result.immediate_output, ["-4132	10"]);
    }

    #[test]
    fn vba_axis_crossing_updates_the_intersecting_axis_and_round_trips() {
        let opened = open(chart_workbook_bytes_with_kind(NewChartKind::ClusteredColumn)).unwrap();
        let mut workbook = Document::new(opened.presentation);
        let sheet = workbook.presentation().slides[0].id;
        let macro_source = r#"
Sub Configure()
    Dim chart As Chart, values As Axis, categories As Axis
    Set chart = ActiveSheet.ChartObjects(1).Chart
    Set values = chart.Axes(xlValue)
    Set categories = chart.Axes(xlCategory)
    categories.Crosses = xlAxisCrossesMaximum
    values.Crosses = xlAxisCrossesMinimum
    Debug.Print categories.Crosses, values.Crosses
    values.CrossesAt = 3.5
    Debug.Print values.Crosses, VarType(values.CrossesAt)
    On Error Resume Next
    categories.CrossesAt = 2
    Debug.Print Err.Number
    Err.Clear
    values.Crosses = 999
    Debug.Print Err.Number
    On Error GoTo 0
    Call ReadBack
End Sub

Sub ReadBack()
    Dim chart As Chart
    Set chart = ActiveSheet.ChartObjects(1).Chart
    Debug.Print chart.Axes(xlValue).CrossesAt
    Debug.Print chart.Axes(xlCategory).Crosses
End Sub
"#;
        let result = run_workbook_macro(&mut workbook, sheet, macro_source, "Configure", &[]).unwrap();
        assert_eq!(result.immediate_output, ["2\t4", "-4114\t5", "1004", "1004", "3.5", "2"]);
        let saved = opened.source.save(workbook.presentation(), Default::default()).unwrap();
        let mut reopened = Document::new(open(saved).unwrap().presentation);
        let sheet = reopened.presentation().slides[0].id;
        let result = run_workbook_macro(&mut reopened, sheet, macro_source, "ReadBack", &[]).unwrap();
        assert_eq!(result.immediate_output, ["3.5", "2"]);
    }

    #[test]
    fn vba_embedded_chart_tick_label_number_format_unlinks_only_the_edited_axis() {
        let mut package = ibis_ooxml::Package::open(chart_workbook_bytes()).unwrap();
        let part = package
            .names()
            .find(|name| name.starts_with("xl/charts/chart") && name.ends_with(".xml"))
            .unwrap()
            .to_owned();
        let chart = package.xml_mut(&part).unwrap();
        let plot = chart
            .path(chart.root_element().unwrap(), &["chart", "plotArea"])
            .unwrap();
        for (element, format) in [("valAx", "0.00"), ("catAx", "yyyy-mm-dd")] {
            let axis = chart.child(plot, element).unwrap();
            let tag = chart.child(axis, "numFmt").unwrap_or_else(|| {
                let before = chart.elements(axis).find(|&node| {
                    matches!(
                        chart.local_name(node),
                        "majorTickMark"
                            | "minorTickMark"
                            | "tickLblPos"
                            | "spPr"
                            | "txPr"
                            | "crossAx"
                            | "extLst"
                    )
                });
                let tag = chart.append_element(axis, "c:numFmt");
                if let Some(before) = before {
                    chart.detach(tag);
                    chart.insert_before(before, tag);
                }
                tag
            });
            chart.set_attr(tag, "formatCode", format);
            chart.set_attr(tag, "sourceLinked", "true");
        }
        let opened = open(package.save(Default::default()).unwrap()).unwrap();
        let mut workbook = Document::new(opened.presentation);
        let sheet = workbook.presentation().slides[0].id;
        let code = r##"
Sub UnlinkWithTheSameFormat()
    Dim amount As Axis, labels As Excel.TickLabels
    Set amount = ActiveSheet.ChartObjects(1).Chart.Axes(xlValue)
    Set labels = amount.TickLabels
    Debug.Print labels.NumberFormat, labels.Parent Is amount
    labels.NumberFormat = labels.NumberFormat
End Sub
Sub SetAndReadFormat()
    Dim labels As TickLabels
    Set labels = ActiveSheet.ChartObjects(1).Chart.Axes(xlValue).TickLabels
    labels.NumberFormat = "#,##0.00;[Red](#,##0.00)"
    On Error Resume Next
    labels.NumberFormat = ChrW(0)
    Debug.Print Err.Number, labels.NumberFormat
End Sub
Sub ReadFormat()
    Debug.Print ActiveSheet.ChartObjects(1).Chart.Axes(xlValue).TickLabels.NumberFormat
End Sub
"##;
        let mut runtime = WorkbookMacro::load(code).unwrap();
        let before = workbook.presentation().clone();
        assert_eq!(
            runtime
                .invoke(&mut workbook, sheet, "UnlinkWithTheSameFormat", &[])
                .unwrap()
                .immediate_output,
            ["0.00\tTrue"],
        );
        assert_ne!(workbook.presentation(), &before);
        assert!(workbook.undo());
        assert_eq!(workbook.presentation(), &before);
        assert!(workbook.redo());
        assert_eq!(
            runtime
                .invoke(&mut workbook, sheet, "SetAndReadFormat", &[])
                .unwrap()
                .immediate_output,
            ["1004\t#,##0.00;[Red](#,##0.00)"],
        );
        let bytes = opened
            .source
            .save(workbook.presentation(), Default::default())
            .unwrap();
        let package = ibis_ooxml::Package::open(bytes.clone()).unwrap();
        let chart = package.xml(&part).unwrap();
        let plot = chart
            .path(chart.root_element().unwrap(), &["chart", "plotArea"])
            .unwrap();
        let value = chart.path(plot, &["valAx", "numFmt"]).unwrap();
        let category = chart.path(plot, &["catAx", "numFmt"]).unwrap();
        assert_eq!(chart.attr(value, "sourceLinked"), Some("0"));
        assert_eq!(
            chart.attr(value, "formatCode"),
            Some("#,##0.00;[Red](#,##0.00)")
        );
        assert_eq!(chart.attr(category, "sourceLinked"), Some("true"));
        assert_eq!(chart.attr(category, "formatCode"), Some("yyyy-mm-dd"));
        let reopened = open(bytes).unwrap();
        let mut workbook = Document::new(reopened.presentation);
        let sheet = workbook.presentation().slides[0].id;
        assert_eq!(
            runtime
                .invoke(&mut workbook, sheet, "ReadFormat", &[])
                .unwrap()
                .immediate_output,
            ["#,##0.00;[Red](#,##0.00)"],
        );
    }

    #[test]
    fn vba_embedded_chart_tick_label_font_preserves_unedited_text_formatting() {
        let mut package = ibis_ooxml::Package::open(chart_workbook_bytes()).unwrap();
        let part = package
            .names()
            .find(|name| name.starts_with("xl/charts/chart") && name.ends_with(".xml"))
            .unwrap()
            .to_owned();
        let chart = package.xml_mut(&part).unwrap();
        let axis = chart
            .path(
                chart.root_element().unwrap(),
                &["chart", "plotArea", "valAx"],
            )
            .unwrap();
        if let Some(existing) = chart.child(axis, "txPr") {
            chart.detach(existing);
        }
        let finish = chart.child(axis, "crossAx").unwrap();
        let text = chart.append_element(axis, "c:txPr");
        chart.detach(text);
        chart.insert_before(finish, text);
        chart.append_element(text, "a:bodyPr");
        chart.append_element(text, "a:lstStyle");
        let p = chart.append_element(text, "a:p");
        let pp = chart.append_element(p, "a:pPr");
        let defaults = chart.append_element(pp, "a:defRPr");
        chart.set_attr(defaults, "sz", "1200");
        chart.set_attr(defaults, "b", "0");
        chart.set_attr(defaults, "i", "1");
        chart.set_attr(defaults, "spc", "35");
        let fill = chart.append_element(defaults, "a:solidFill");
        let theme = chart.append_element(fill, "a:schemeClr");
        chart.set_attr(theme, "val", "accent2");
        let font = chart.append_element(defaults, "a:latin");
        chart.set_attr(font, "typeface", "Aptos");

        let opened = open(package.save(Default::default()).unwrap()).unwrap();
        let mut workbook = Document::new(opened.presentation);
        let sheet = workbook.presentation().slides[0].id;
        let before = workbook.presentation().clone();
        let code = r#"
Sub EditFont()
    Dim labels As TickLabels, textFont As Font
    Set labels = ActiveSheet.ChartObjects(1).Chart.Axes(xlValue).TickLabels
    Set textFont = labels.Font
    textFont.Bold = True
    textFont.Size = 12.75
    Debug.Print textFont.Parent Is labels, textFont.Bold, textFont.Size
    On Error Resume Next
    textFont.Size = 0
    Debug.Print Err.Number, textFont.Size
End Sub
Sub Recolor()
    With ActiveSheet.ChartObjects(1).Chart.Axes(xlValue).TickLabels.Font
        .Color = RGB(0, 255, 0)
        Debug.Print .Color, .Bold, .Size
    End With
End Sub
"#;
        let mut runtime = WorkbookMacro::load(code).unwrap();
        assert_eq!(
            runtime
                .invoke(&mut workbook, sheet, "EditFont", &[])
                .unwrap()
                .immediate_output,
            ["True\tTrue\t12.75", "1004\t12.75"],
        );
        assert!(workbook.undo());
        assert_eq!(workbook.presentation(), &before);
        assert!(workbook.redo());

        let verify_font = |bytes: &[u8], explicit_color: bool| {
            let archive = ibis_ooxml::Package::open(bytes.to_vec()).unwrap();
            let chart = archive.xml(&part).unwrap();
            let defaults = chart
                .path(
                    chart.root_element().unwrap(),
                    &["chart", "plotArea", "valAx", "txPr", "p", "pPr", "defRPr"],
                )
                .unwrap();
            assert_eq!(chart.attr(defaults, "sz"), Some("1275"));
            assert_eq!(chart.attr(defaults, "b"), Some("1"));
            assert_eq!(chart.attr(defaults, "i"), Some("1"));
            assert_eq!(chart.attr(defaults, "spc"), Some("35"));
            let face = chart.child(defaults, "latin").unwrap();
            assert_eq!(chart.attr(face, "typeface"), Some("Aptos"));
            let color = if explicit_color {
                ("srgbClr", "00FF00")
            } else {
                ("schemeClr", "accent2")
            };
            let fill = chart.path(defaults, &["solidFill", color.0]).unwrap();
            assert_eq!(chart.attr(fill, "val"), Some(color.1));
        };
        let bytes = opened
            .source
            .save(workbook.presentation(), Default::default())
            .unwrap();
        verify_font(&bytes, false);
        let reopened = open(bytes).unwrap();
        let mut workbook = Document::new(reopened.presentation);
        let sheet = workbook.presentation().slides[0].id;
        assert_eq!(
            runtime
                .invoke(&mut workbook, sheet, "Recolor", &[])
                .unwrap()
                .immediate_output,
            ["65280\tTrue\t12.75"],
        );
        let bytes = reopened
            .source
            .save(workbook.presentation(), Default::default())
            .unwrap();
        verify_font(&bytes, true);
    }
}
