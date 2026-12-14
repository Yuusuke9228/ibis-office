// SPDX-License-Identifier: AGPL-3.0-only

use ibis_doc_model::{
    ChartType, Command, DataLabels, LabelPiece, PointLabel, ShapeKind,
    chart::{LabelPosition, Series},
};
use ibis_vba::{HostError, ObjectHandle, Value};

use super::{
    APPLICATION_OBJECT, SERIES_PER_CHART, WorksheetHost, XL_CREATOR_CODE, address_flag,
    missing_chart,
};

const BASE: u64 = super::OBJECT_BASE + (1 << 48) + (1 << 41);
const NONE: i32 = -4142;
const VALUE: i32 = 2;
const PERCENT: i32 = 3;
const CATEGORY: i32 = 4;
const CATEGORY_AND_PERCENT: i32 = 5;
const BUBBLE_SIZES: i32 = 6;
const POSITIONS: &[(&str, i32, LabelPosition)] = &[
    ("xllabelpositionabove", 0, LabelPosition::Above),
    ("xllabelpositionbelow", 1, LabelPosition::Below),
    ("xllabelpositionoutsideend", 2, LabelPosition::OutsideEnd),
    ("xllabelpositioninsideend", 3, LabelPosition::InsideEnd),
    ("xllabelpositioninsidebase", 4, LabelPosition::InsideBase),
    ("xllabelpositionbestfit", 5, LabelPosition::BestFit),
    ("xllabelpositioncenter", -4108, LabelPosition::Center),
    ("xllabelpositionleft", -4131, LabelPosition::Left),
    ("xllabelpositionright", -4152, LabelPosition::Right),
];

pub(in crate::vba_host) const APPLY_PARAMETERS: &[&str] = &[
    "type",
    "legendkey",
    "autotext",
    "hasleaderlines",
    "showseriesname",
    "showcategoryname",
    "showvalue",
    "showpercentage",
    "showbubblesize",
    "separator",
];

pub(in crate::vba_host) fn constant(name: &str) -> Option<i32> {
    Some(match name {
        "xldatalabelsshownone" => NONE,
        "xldatalabelsshowvalue" => VALUE,
        "xldatalabelsshowpercent" => PERCENT,
        "xldatalabelsshowlabel" => CATEGORY,
        "xldatalabelsshowlabelandpercent" => CATEGORY_AND_PERCENT,
        "xldatalabelsshowbubblesizes" => BUBBLE_SIZES,
        _ => POSITIONS
            .iter()
            .find_map(|&(symbol, value, _)| (symbol == name).then_some(value))?,
    })
}

fn unavailable() -> HostError {
    HostError::new(1004, "The chart series has no data labels")
}

pub(super) fn pie_leader_lines_error() -> HostError {
    HostError::new(1004, "Leader lines require a pie chart")
}

impl WorksheetHost<'_> {
    pub(in crate::vba_host) fn labels_identity(
        &self,
        object: ObjectHandle,
    ) -> Option<(u64, usize)> {
        let offset = object.0.checked_sub(BASE)?;
        let slot = offset / SERIES_PER_CHART;
        self.ranges.charts.get(usize::try_from(slot).ok()?)?;
        Some((slot, (offset % SERIES_PER_CHART) as usize))
    }

    pub(super) fn series_labels(
        &mut self,
        slot: u64,
        index: usize,
        arguments: &[Value],
    ) -> Result<Option<Value>, HostError> {
        let group = self.chart_at_slot(slot).ok_or_else(missing_chart)?;
        let series = group
            .groups
            .iter()
            .flat_map(|group| &group.series)
            .nth(index)
            .ok_or_else(missing_chart)?;
        if series.labels.is_none() {
            return Err(unavailable());
        }
        match arguments {
            [] | [Value::Missing] => Ok(Some(Value::Object(ObjectHandle(
                BASE + slot * SERIES_PER_CHART + index as u64,
            )))),
            [argument] => {
                let position = argument
                    .clone()
                    .into_long()
                    .map_err(|(number, message)| HostError::new(number, message))?;
                let point = usize::try_from(position)
                    .ok()
                    .and_then(|position| position.checked_sub(1))
                    .and_then(|position| label_indexes(series).nth(position))
                    .ok_or_else(|| {
                        HostError::new(1004, "Chart data label index is out of range")
                    })?;
                self.point_label_object(slot, index, point).map(Some)
            }
            _ => Err(HostError::new(450, "DataLabels takes at most one index")),
        }
    }

    pub(super) fn label_property(
        &mut self,
        slot: u64,
        index: usize,
        member: &str,
        arguments: &[Value],
    ) -> Result<Option<Value>, HostError> {
        if member == "item" {
            if matches!(arguments, [] | [Value::Missing]) {
                return Err(HostError::new(449, "DataLabels.Item requires an index"));
            }
            return self.series_labels(slot, index, arguments);
        }
        if !arguments.is_empty() {
            return Err(HostError::new(450, "DataLabels members take no arguments"));
        }
        if member == "delete" {
            self.update_labels(slot, index, |_, labels| {
                *labels = None;
                Ok(())
            })?;
            return Ok(Some(Value::Empty));
        }
        let chart = self.chart_at_slot(slot).ok_or_else(missing_chart)?;
        let series = chart
            .groups
            .iter()
            .flat_map(|group| &group.series)
            .nth(index)
            .ok_or_else(missing_chart)?;
        let labels = series.labels.as_ref().ok_or_else(unavailable)?;
        Ok(Some(match member {
            "parent" => Self::series_object(slot, index),
            "application" => Value::Object(APPLICATION_OBJECT),
            "creator" => Value::Long(XL_CREATOR_CODE),
            "showvalue" => Value::Boolean(labels.show_value),
            "showpercentage" => Value::Boolean(labels.show_percent),
            "showcategoryname" => Value::Boolean(labels.show_category),
            "showseriesname" => Value::Boolean(labels.show_series_name),
            "autotext" => Value::Boolean(labels.points.iter().all(|p| {
                p.deleted || p.text.is_none() || !series.values.get(p.index).is_some_and(Option::is_some)
            })),
            "showlegendkey" => Value::Boolean(labels.show_legend_key),
            "showbubblesize" => Value::Boolean(labels.show_bubble_size),
            "separator" => Value::Text(labels.separator.clone().unwrap_or_else(|| ", ".into())),
            "numberformat" => {
                Value::Text(labels.format.clone().unwrap_or_else(|| "General".into()))
            }
            "numberformatlinked" | "numberformatislinked" => {
                Value::Boolean(labels.format.is_none())
            }
            "position" => Value::Long(position_code(labels.position)),
            "count" => Value::Long(label_indexes(series).count() as i32),
            _ => return Ok(None),
        }))
    }

    pub(in crate::vba_host) fn enumerate_data_labels(
        &mut self,
        object: ObjectHandle,
    ) -> Result<Option<Vec<Value>>, HostError> {
        let Some((slot, index)) = self.labels_identity(object) else {
            return Ok(None);
        };
        let chart = self.chart_at_slot(slot).ok_or_else(missing_chart)?;
        let series = chart
            .groups
            .iter()
            .flat_map(|group| &group.series)
            .nth(index)
            .ok_or_else(missing_chart)?;
        let points: Vec<_> = label_indexes(series)
            .take(super::MAX_RANGE_OBJECTS + 1)
            .collect();
        if points.len() > super::MAX_RANGE_OBJECTS {
            return Err(HostError::new(
                28,
                "Too many chart data labels to enumerate",
            ));
        }
        points
            .into_iter()
            .map(|point| self.point_label_object(slot, index, point))
            .collect::<Result<Vec<_>, _>>()
            .map(Some)
    }

    pub(super) fn point_label_member(
        &mut self,
        slot: u64,
        index: usize,
        point: usize,
        parent: Value,
        member: &str,
    ) -> Result<Option<Value>, HostError> {
        let chart = self.chart_at_slot(slot).ok_or_else(missing_chart)?;
        let series = chart
            .groups
            .iter()
            .flat_map(|group| &group.series)
            .nth(index)
            .ok_or_else(missing_chart)?;
        if !point_has_label(series, point) {
            return Err(HostError::new(1004, "The chart point has no data label"));
        }
        let labels = series.labels.as_ref().ok_or_else(unavailable)?;
        let settings = labels.points.iter().find(|label| label.index == point);
        let position = settings.and_then(|p| p.position).or(labels.position);
        let flags = label_flags(labels, settings);
        Ok(Some(match member {
            "parent" => parent,
            "application" => Value::Object(APPLICATION_OBJECT),
            "creator" => Value::Long(XL_CREATOR_CODE),
            "showseriesname" => Value::Boolean(flags[0]),
            "showcategoryname" => Value::Boolean(flags[1]),
            "showvalue" => Value::Boolean(flags[2]),
            "showpercentage" => Value::Boolean(flags[3]),
            "showlegendkey" => Value::Boolean(flags[5]),
            "showbubblesize" => Value::Boolean(flags[4]),
            "position" => Value::Long(position_code(position)),
            "autotext" => Value::Boolean(settings.is_none_or(|p| p.text.is_none())),
            "text" | "caption" => {
                Value::Text(display_label(series, labels, settings, point, flags))
            }
            "delete" => {
                self.set_point_label_member(
                    slot,
                    index,
                    point,
                    "hasdatalabel",
                    Value::Boolean(false),
                )?;
                Value::Empty
            }
            _ => return Ok(None),
        }))
    }

    pub(super) fn set_point_label_member(
        &mut self,
        slot: u64,
        index: usize,
        point: usize,
        member: &str,
        value: Value,
    ) -> Result<(), HostError> {
        let chart = self.chart_at_slot(slot).ok_or_else(missing_chart)?;
        let series = chart
            .groups
            .iter()
            .flat_map(|group| &group.series)
            .nth(index)
            .ok_or_else(missing_chart)?;
        if series.values.get(point).is_none_or(Option::is_none) {
            return Err(HostError::new(1004, "The chart point has no data"));
        }
        let enabled = point_has_label(series, point);
        if member == "hasdatalabel" && address_flag(Some(&value), false)? == enabled {
            return Ok(());
        }
        if member != "hasdatalabel" && !enabled {
            return Err(HostError::new(1004, "The chart point has no data label"));
        }
        let retained_text = if member == "autotext" && !address_flag(Some(&value), false)? {
            let labels = series.labels.as_ref().ok_or_else(unavailable)?;
            let settings = labels.points.iter().find(|entry| entry.index == point);
            Some(vec![LabelPiece::Text(display_label(
                series,
                labels,
                settings,
                point,
                label_flags(labels, settings),
            ))])
        } else {
            None
        };
        self.update_labels(slot, index, |kind, labels| {
            let labels = labels.get_or_insert_with(DataLabels::default);
            let offset =
                if let Some(offset) = labels.points.iter().position(|entry| entry.index == point) {
                    offset
                } else {
                    labels.points.push(PointLabel {
                        index: point,
                        ..Default::default()
                    });
                    labels.points.len() - 1
                };
            let point = &mut labels.points[offset];
            match member {
                "hasdatalabel" => {
                    point.deleted = !address_flag(Some(&value), false)?;
                    if !point.deleted
                        && !labels.show_value
                        && !labels.show_category
                        && !labels.show_series_name
                        && !labels.show_percent
                        && !labels.show_legend_key
                        && !labels.show_bubble_size
                        && point.text.is_none()
                    {
                        point.show_value = Some(true);
                    }
                }
                "showvalue" => point.show_value = Some(address_flag(Some(&value), false)?),
                "showcategoryname" => {
                    point.show_category = Some(address_flag(Some(&value), false)?)
                }
                "showseriesname" => {
                    point.show_series_name = Some(address_flag(Some(&value), false)?)
                }
                "showlegendkey" => point.show_legend_key = Some(address_flag(Some(&value), false)?),
                "showbubblesize" => {
                    point.show_bubble_size =
                        Some(bubble_size_flag(kind, address_flag(Some(&value), false)?)?)
                }
                "showpercentage" => {
                    let mut show = false;
                    update_percentage(kind, &mut show, address_flag(Some(&value), false)?)?;
                    point.show_percent = Some(show);
                }
                "position" => point.position = Some(parse_position(&value)?),
                "text" | "caption" => point.text = Some(vec![LabelPiece::Text(label_text(value)?)]),
                "autotext" => point.text = retained_text,
                _ => {
                    return Err(HostError::new(
                        438,
                        "The chart data label property is unavailable or read-only",
                    ));
                }
            }
            Ok(())
        })
    }

    pub(super) fn set_label_property(
        &mut self,
        slot: u64,
        index: usize,
        member: &str,
        arguments: &[Value],
        value: Value,
    ) -> Result<(), HostError> {
        if !arguments.is_empty() {
            return Err(HostError::new(
                450,
                "DataLabels properties take no arguments",
            ));
        }
        if member == "autotext" {
            let enabled = address_flag(Some(&value), false)?;
            return self.edit_label_series(slot, Some(index), |_, series| set_auto_text(series, enabled));
        }
        self.update_labels(slot, index, |kind, labels| {
            let labels = labels.as_mut().ok_or_else(unavailable)?;
            let flag = || address_flag(Some(&value), false);
            match member {
                "showvalue" => labels.show_value = flag()?,
                "showseriesname" => labels.show_series_name = flag()?,
                "showcategoryname" => labels.show_category = flag()?,
                "showlegendkey" => labels.show_legend_key = flag()?,
                "showbubblesize" => labels.show_bubble_size = bubble_size_flag(kind, flag()?)?,
                "showpercentage" => update_percentage(kind, &mut labels.show_percent, flag()?)?,
                "separator" => labels.separator = Some(label_text(value)?),
                "numberformat" => labels.format = Some(label_text(value)?),
                "numberformatlinked" | "numberformatislinked" => {
                    if flag()? {
                        labels.format = None;
                    } else {
                        labels.format.get_or_insert_with(|| "General".into());
                    }
                }
                "position" => labels.position = Some(parse_position(&value)?),
                _ => {
                    return Err(HostError::new(
                        438,
                        "The data label property is unavailable or read-only",
                    ));
                }
            }
            Ok(())
        })
    }

    pub(super) fn set_series_has_labels(
        &mut self,
        slot: u64,
        index: usize,
        value: Value,
    ) -> Result<(), HostError> {
        let show = address_flag(Some(&value), false)?;
        self.update_labels(slot, index, |_, labels| {
            if show {
                labels.get_or_insert_with(|| DataLabels {
                    show_value: true,
                    ..DataLabels::default()
                });
            } else {
                *labels = None;
            }
            Ok(())
        })
    }

    pub(super) fn set_pie_leader_lines(
        &mut self,
        slot: u64,
        index: usize,
        value: Value,
    ) -> Result<(), HostError> {
        let enabled = address_flag(Some(&value), false)?;
        self.update_labels(slot, index, |kind, labels| {
            if !matches!(kind, ChartType::Pie { .. }) {
                return Err(pie_leader_lines_error());
            }
            if let Some(labels) = labels.as_mut() {
                labels.show_leader_lines = Some(enabled);
            } else if enabled {
                return Err(HostError::new(1004, "Add pie data labels before enabling leader lines"));
            }
            Ok(())
        })
    }

    pub(super) fn apply_series_labels(
        &mut self,
        slot: u64,
        index: Option<usize>,
        args: &[Value],
    ) -> Result<Option<Value>, HostError> {
        if args.len() > APPLY_PARAMETERS.len() {
            return Err(HostError::new(450, "Too many ApplyDataLabels arguments"));
        }
        let automatic = args.get(2).filter(|v| **v != Value::Missing)
            .map(|v| address_flag(Some(v), false)).transpose()?;
        let ty = super::super::range_geometry_argument(args.first())?.unwrap_or(i64::from(VALUE));
        let apply = |kind, labels: &mut Option<DataLabels>| {
            if ty == i64::from(NONE) {
                *labels = None;
                return Ok(());
            }
            let labels = labels.get_or_insert_with(DataLabels::default);
            let flag = |position, default| address_flag(args.get(position), default);
            let (show_value, show_category, show_percent, bubble_size) =
                match i32::try_from(ty).ok() {
                    Some(VALUE) => (true, false, false, false),
                    Some(PERCENT) => (false, false, true, false),
                    Some(CATEGORY) => (false, true, false, false),
                    Some(CATEGORY_AND_PERCENT) => (false, true, true, false),
                    Some(BUBBLE_SIZES) => (false, false, false, true),
                    _ => {
                        return Err(HostError::new(
                            1004,
                            "Invalid or unavailable data label type",
                        ));
                    }
                };
            if let Some(value) = args.get(3).filter(|arg| **arg != Value::Missing) {
                let enabled = address_flag(Some(value), false)?;
                if matches!(kind, ChartType::Pie { .. }) {
                    labels.show_leader_lines = Some(enabled);
                } else if enabled {
                    return Err(pie_leader_lines_error());
                }
            }
            labels.show_legend_key = flag(1, labels.show_legend_key)?;
            labels.show_value = flag(6, show_value)?;
            labels.show_category = flag(5, show_category)?;
            labels.show_series_name = flag(4, false)?;
            update_percentage(kind, &mut labels.show_percent, flag(7, show_percent)?)?;
            labels.show_bubble_size = bubble_size_flag(kind, flag(8, bubble_size)?)?;
            if let Some(value) = args.get(9).filter(|value| **value != Value::Missing) {
                labels.separator = Some(label_text(value.clone())?);
            }
            Ok(())
        };
        self.edit_label_series(slot, index, |kind, series| {
            apply(kind, &mut series.labels)?;
            if let Some(enabled) = automatic && series.labels.is_some() {
                set_auto_text(series, enabled)?;
            }
            Ok(())
        })?;
        Ok(Some(Value::Empty))
    }

    fn edit_label_series(
        &mut self, slot: u64, index: Option<usize>,
        edit: impl Fn(ChartType, &mut Series) -> Result<(), HostError>,
    ) -> Result<(), HostError> {
        // Validate every group on the copy before writing a single undoable edit.
        let (slide, shape) = *self.ranges.charts.get(slot as usize).ok_or_else(missing_chart)?;
        self.require_drawing_edit(slide)?;
        let original = self.chart_at_slot(slot).ok_or_else(missing_chart)?;
        let mut chart = original.clone();
        let mut found = false;
        let series = chart.groups.iter_mut().flat_map(|group| {
            let kind = group.kind;
            group.series.iter_mut().map(move |s| (kind, s))
        });
        for (i, (kind, series)) in series.enumerate() {
            if index.is_none_or(|selected| selected == i) {
                found = true;
                edit(kind, series)?;
            }
        }
        if !found {
            return Err(missing_chart());
        }
        if &chart != original {
            self.write_drawing_command(Command::SetShapeKind {
                slide, shape, kind: Box::new(ShapeKind::Chart(Box::new(chart))),
            })?;
        }
        Ok(())
    }

    fn update_labels(
        &mut self,
        slot: u64,
        index: usize,
        edit: impl FnOnce(ChartType, &mut Option<DataLabels>) -> Result<(), HostError>,
    ) -> Result<(), HostError> {
        let (slide, shape) = *self
            .ranges
            .charts
            .get(slot as usize)
            .ok_or_else(missing_chart)?;
        self.require_drawing_edit(slide)?;
        let mut chart = self.chart_at_slot(slot).ok_or_else(missing_chart)?.clone();
        let (kind, series) = chart
            .groups
            .iter_mut()
            .flat_map(|group| {
                let kind = group.kind;
                group.series.iter_mut().map(move |series| (kind, series))
            })
            .nth(index)
            .ok_or_else(missing_chart)?;
        let original = series.labels.clone();
        edit(kind, &mut series.labels)?;
        if series.labels == original {
            return Ok(());
        }
        self.write_drawing_command(Command::SetShapeKind {
            slide,
            shape,
            kind: Box::new(ShapeKind::Chart(Box::new(chart))),
        })
    }
}

fn set_auto_text(series: &mut Series, enabled: bool) -> Result<(), HostError> {
    let labels = series.labels.as_ref().ok_or_else(unavailable)?;
    let mut positions: std::collections::BTreeMap<_, _> = labels.points.iter().enumerate()
        .map(|(slot, point)| (point.index, slot)).collect();
    let mut changes = Vec::new();
    let mut bytes = 0usize;
    for index in label_indexes(series) {
        let existing = positions.get(&index).map(|&slot| &labels.points[slot]);
        if existing.is_some_and(|p| p.text.is_some()) != enabled {
            continue;
        }
        if changes.len() >= super::super::MAX_CELL_WRITES {
            return Err(HostError::new(7, "Data label edit limit exceeded"));
        }
        let text = if enabled {
            None
        } else {
            let text = display_label(series, labels, existing, index, label_flags(labels, existing));
            bytes = bytes.saturating_add(text.len());
            if bytes > super::super::MAX_CELL_TEXT_BYTES {
                return Err(HostError::new(14, "Data label text limit exceeded"));
            }
            Some(vec![LabelPiece::Text(text)])
        };
        changes.push((index, text));
    }
    let labels = series.labels.as_mut().ok_or_else(unavailable)?;
    for (index, text) in changes {
        if let Some(slot) = positions.remove(&index) {
            labels.points[slot].text = text;
        } else {
            labels.points.push(PointLabel { index, text, ..Default::default() });
        }
    }
    Ok(())
}

fn label_indexes(series: &Series) -> impl Iterator<Item = usize> + '_ {
    let labels = series.labels.as_ref();
    let points: std::collections::BTreeMap<_, _> = labels
        .into_iter()
        .flat_map(|labels| labels.points.iter().map(|point| (point.index, point)))
        .collect();
    series
        .values
        .iter()
        .enumerate()
        .filter_map(move |(index, value)| {
            labels
                .filter(|labels| {
                    value.is_some() && label_exists(labels, points.get(&index).copied())
                })
                .map(|_| index)
        })
}

pub(super) fn point_has_label(series: &Series, point: usize) -> bool {
    series.values.get(point).is_some_and(Option::is_some)
        && series.labels.as_ref().is_some_and(|labels| {
            label_exists(
                labels,
                labels.points.iter().find(|label| label.index == point),
            )
        })
}

fn label_exists(labels: &DataLabels, point: Option<&PointLabel>) -> bool {
    point.is_none_or(|point| !point.deleted)
        && (point.is_some_and(|point| point.text.is_some())
            || label_flags(labels, point).contains(&true))
}

fn label_flags(labels: &DataLabels, point: Option<&PointLabel>) -> [bool; 6] {
    [
        point
            .and_then(|p| p.show_series_name)
            .unwrap_or(labels.show_series_name),
        point
            .and_then(|p| p.show_category)
            .unwrap_or(labels.show_category),
        point
            .and_then(|p| p.show_value)
            .unwrap_or(labels.show_value),
        point
            .and_then(|p| p.show_percent)
            .unwrap_or(labels.show_percent),
        point
            .and_then(|p| p.show_bubble_size)
            .unwrap_or(labels.show_bubble_size),
        point.and_then(|p| p.show_legend_key).unwrap_or(labels.show_legend_key),
    ]
}

fn position_code(position: Option<LabelPosition>) -> i32 {
    position
        .and_then(|position| {
            POSITIONS
                .iter()
                .find_map(|&(_, code, candidate)| (candidate == position).then_some(code))
        })
        .unwrap_or(5)
}

fn parse_position(value: &Value) -> Result<LabelPosition, HostError> {
    let requested = super::super::range_geometry_argument(Some(value))?
        .ok_or_else(|| HostError::new(449, "The label position is required"))?;
    POSITIONS
        .iter()
        .find_map(|&(_, code, position)| (i64::from(code) == requested).then_some(position))
        .ok_or_else(|| HostError::new(1004, "Invalid data label position"))
}

fn display_label(
    series: &Series,
    labels: &DataLabels,
    point: Option<&PointLabel>,
    index: usize,
    flags: [bool; 6],
) -> String {
    let value = series.values[index].map_or(0.0, |number| number.0);
    let display = |piece: &LabelPiece| match piece {
        LabelPiece::Text(text) => text.clone(),
        LabelPiece::SeriesName => series.name.clone(),
        LabelPiece::Category => series.categories.get(index).cloned().unwrap_or_default(),
        LabelPiece::Value => ibis_doc_model::format_number(
            value,
            labels
                .format
                .as_deref()
                .filter(|code| !flags[3] || !code.contains('%'))
                .unwrap_or(&series.format),
        ),
        LabelPiece::Percent => {
            let sum: f64 = series.values.iter().flatten().map(|number| number.0).sum();
            let ratio = if sum == 0.0 { 0.0 } else { value / sum };
            ibis_doc_model::format_number(
                ratio,
                labels
                    .format
                    .as_deref()
                    .filter(|code| code.contains('%'))
                    .unwrap_or("0%"),
            )
        }
    };
    if let Some(pieces) = point.and_then(|point| point.text.as_ref()) {
        return pieces.iter().map(display).collect();
    }
    [
        LabelPiece::SeriesName,
        LabelPiece::Category,
        LabelPiece::Value,
        LabelPiece::Percent,
    ]
    .iter()
    .zip(flags)
    .filter(|(_, show)| *show)
    .map(|(piece, _)| display(piece))
    .chain(
        flags[4]
            .then(|| {
                series
                    .bubble_sizes
                    .get(index)
                    .copied()
                    .flatten()
                    .map(|size| {
                        ibis_doc_model::format_number(
                            size.0,
                            labels.format.as_deref().unwrap_or("General"),
                        )
                    })
            })
            .flatten(),
    )
    .collect::<Vec<_>>()
    .join(labels.separator.as_deref().unwrap_or(", "))
}

fn label_text(value: Value) -> Result<String, HostError> {
    match value {
        Value::Text(text) if text.encode_utf16().count() <= 255 => Ok(text),
        Value::Text(_) => Err(HostError::new(1004, "The data label text is too long")),
        _ => Err(HostError::new(13, "Expected a data label string")),
    }
}

fn bubble_size_flag(kind: ChartType, show: bool) -> Result<bool, HostError> {
    if show && !matches!(kind, ChartType::Bubble { .. }) {
        return Err(HostError::new(
            1004,
            "Bubble size data labels require a bubble chart",
        ));
    }
    Ok(show)
}

fn update_percentage(kind: ChartType, current: &mut bool, next: bool) -> Result<(), HostError> {
    if next
        && !matches!(
            kind,
            ChartType::Pie { .. } | ChartType::Doughnut { .. } | ChartType::OfPie { .. }
        )
    {
        return Err(HostError::new(
            1004,
            "Percent data labels require a pie or doughnut chart",
        ));
    }
    *current = next;
    Ok(())
}
