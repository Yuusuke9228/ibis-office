// SPDX-License-Identifier: AGPL-3.0-only

use ibis_doc_model::{
    Axis, AxisCrosses, AxisKind, Chart, ChartText, ChartTitle, ChartType, Color, Command, LineDash,
    Number, Rgb, ShapeKind, Stroke,
};
use ibis_vba::{HostError, ObjectHandle, Value};

use crate::chart_edit::{
    category_axis_slot, secondary_value_axis_slot, series_axis_slot, value_axis_slot,
};

use super::super::range_format::{color_long, font_size, from_color_long};
use super::super::{APPLICATION_OBJECT, XL_CREATOR_CODE, address_flag, range_geometry_argument};
use super::{OBJECT_BASE, WorksheetHost, missing_chart};

const COLLECTION_BASE: u64 = OBJECT_BASE + (1 << 46);
const AXIS_BASE: u64 = OBJECT_BASE + (1 << 47);
const AXES_PER_CHART: u64 = 16;
const OBJECTS_PER_AXIS: u64 = 8;
const OBJECTS_PER_CHART: u64 = AXES_PER_CHART * OBJECTS_PER_AXIS;
const XL_CATEGORY: i32 = 1;
const XL_VALUE: i32 = 2;
const XL_SERIES_AXIS: i32 = 3;
const XL_PRIMARY: i32 = 1;
const XL_SECONDARY: i32 = 2;
const XL_CONTINUOUS: i32 = 1;
const XL_DASH: i32 = -4115;
const XL_DASH_DOT: i32 = 4;
const XL_DASH_DOT_DOT: i32 = 5;
const XL_DOT: i32 = -4118;
const XL_CROSSES_AUTOMATIC: i32 = -4105;
const XL_CROSSES_CUSTOM: i32 = -4114;
const XL_CROSSES_MAXIMUM: i32 = 2;
const XL_CROSSES_MINIMUM: i32 = 4;
const XL_SCALE_LINEAR: i32 = -4132;
const XL_SCALE_LOGARITHMIC: i32 = -4133;
const DEFAULT_LOG_BASE: Number = Number(10.);


#[derive(Clone, Copy, PartialEq, Eq)]
pub(super) enum AxisPart {
    Axis,
    Title,
    MajorGridlines,
    MinorGridlines,
    MajorBorder,
    MinorBorder,
    TickLabels,
    TickLabelFont,
}

impl AxisPart {
    const ALL: [Self; 8] = [
        Self::Axis,
        Self::Title,
        Self::MajorGridlines,
        Self::MinorGridlines,
        Self::MajorBorder,
        Self::MinorBorder,
        Self::TickLabels,
        Self::TickLabelFont,
    ];

    pub(super) fn object_type(self) -> &'static str {
        match self {
            Self::Axis => "Axis",
            Self::Title => "AxisTitle",
            Self::MajorGridlines | Self::MinorGridlines => "Gridlines",
            Self::MajorBorder | Self::MinorBorder => "Border",
            Self::TickLabels => "TickLabels",
            Self::TickLabelFont => "Font",
        }
    }
}

pub(super) fn constant(name: &str) -> Option<i32> {
    Some(match name {
        "xlcategory" => XL_CATEGORY,
        "xlvalue" => XL_VALUE,
        "xlseriesaxis" => XL_SERIES_AXIS,
        "xlprimary" => XL_PRIMARY,
        "xlsecondary" => XL_SECONDARY,
        "xlaxiscrossesautomatic" => XL_CROSSES_AUTOMATIC,
        "xlaxiscrossescustom" => XL_CROSSES_CUSTOM,
        "xlaxiscrossesmaximum" | "xlmaximum" => XL_CROSSES_MAXIMUM,
        "xlaxiscrossesminimum" | "xlminimum" => XL_CROSSES_MINIMUM,
        "xlscalelinear" => XL_SCALE_LINEAR,
        "xlscalelogarithmic" => XL_SCALE_LOGARITHMIC,
        _ => return None,
    })
}

fn axis_slots(chart: &Chart) -> impl Iterator<Item = (usize, i32, i32)> + '_ {
    let primary_category = category_axis_slot(chart, true);
    let primary_value = value_axis_slot(chart, true);
    let secondary_value = secondary_value_axis_slot(chart, true);
    let secondary_category = secondary_value.and_then(|value_index| {
        let value = &chart.axes[value_index];
        chart.axes.iter().enumerate().find_map(|(index, axis)| {
            (Some(index) != primary_category
                && Some(index) != primary_value
                && index != value_index
                && (axis.cross_axis_id == Some(value.id) || value.cross_axis_id == Some(axis.id))
                && matches!(axis.kind, AxisKind::Category | AxisKind::Value))
            .then_some(index)
        })
    });
    [
        (primary_category, XL_CATEGORY, XL_PRIMARY),
        (primary_value, XL_VALUE, XL_PRIMARY),
        (series_axis_slot(chart, true), XL_SERIES_AXIS, XL_PRIMARY),
        (secondary_category, XL_CATEGORY, XL_SECONDARY),
        (secondary_value, XL_VALUE, XL_SECONDARY),
    ]
    .into_iter()
    .filter_map(|(index, kind, group)| Some((index?, kind, group)))
}

fn axes(chart: &Chart) -> impl Iterator<Item = (usize, i32, i32)> + '_ {
    axis_slots(chart).filter(|&(index, _, _)| !chart.axes[index].deleted)
}

fn axis_slot(chart: &Chart, arguments: &[Value]) -> Result<Option<usize>, HostError> {
    if arguments.len() > 2 {
        return Err(HostError::new(450, "HasAxis takes up to two arguments"));
    }
    let Some(kind) = range_geometry_argument(arguments.first())? else {
        return Err(HostError::new(449, "HasAxis requires Index1"));
    };
    let group = range_geometry_argument(arguments.get(1))?.unwrap_or(i64::from(XL_PRIMARY));
    if !(1..=3).contains(&kind) || !(1..=2).contains(&group) {
        return Err(axis_error());
    }
    Ok(axis_slots(chart)
        .find(|&(_, actual_kind, actual_group)| {
            i64::from(actual_kind) == kind && i64::from(actual_group) == group
        })
        .map(|(index, _, _)| index))
}

fn axis_error() -> HostError {
    HostError::new(1004, "The requested chart axis is unavailable")
}

fn require_value_scale(chart: &Chart, axis: &Axis) -> Result<(), HostError> {
    if axis.kind != AxisKind::Value || chart.ex.is_some()
        || chart.groups.iter().any(|group| matches!(group.kind, ChartType::Radar { .. }))
    {
        return Err(axis_error());
    }
    Ok(())
}

fn crossing_axis(chart: &Chart, index: usize, kind: i32, custom_position: bool) -> Result<usize, HostError> {
    if chart.ex.is_some() || kind == XL_SERIES_AXIS
        || (kind != XL_VALUE && (custom_position || chart.groups.iter().any(|group| group.three_d.is_some())))
        || chart.groups.iter().any(|group| matches!(group.kind, ChartType::Radar { .. }))
    {
        return Err(axis_error());
    }
    let axis = &chart.axes[index];
    // The file stores a crossing on the intersecting axis, while VBA exposes it on this axis's scale.
    let id = axis.cross_axis_id.ok_or_else(axis_error)?;
    chart.axes.iter().position(|axis| axis.id == id || axis.source_id == Some(id))
        .filter(|&other| other != index)
        .ok_or_else(axis_error)
}

fn crossing_position(scale: &Axis, other: &Axis) -> Result<Number, HostError> {
    if let Some(position) = other.crosses_at {
        return Ok(position);
    }
    match other.crosses {
        Some(AxisCrosses::Maximum) => scale.max.ok_or_else(axis_error),
        Some(AxisCrosses::Minimum) => scale.min.ok_or_else(axis_error),
        _ => Ok(Number(
            0_f64.max(scale.min.map_or(f64::NEG_INFINITY, |min| min.0))
                .min(scale.max.map_or(f64::INFINITY, |max| max.0))
        )),
    }
}

fn axis_object(slot: u64, index: usize, part: AxisPart) -> Result<Value, HostError> {
    if index >= AXES_PER_CHART as usize {
        return Err(axis_error());
    }
    Ok(Value::Object(ObjectHandle(
        AXIS_BASE + slot * OBJECTS_PER_CHART + index as u64 * OBJECTS_PER_AXIS + part as u64,
    )))
}

impl WorksheetHost<'_> {
    pub(super) fn chart_has_axis(&self, slot: u64, arguments: &[Value]) -> Result<Option<Value>, HostError> {
        let chart = self.chart_at_slot(slot).ok_or_else(missing_chart)?;
        let visible = axis_slot(chart, arguments)?.is_some_and(|index| !chart.axes[index].deleted);
        Ok(Some(Value::Boolean(visible)))
    }

    pub(super) fn set_chart_has_axis(
        &mut self,
        slot: u64,
        arguments: &[Value],
        value: Value,
    ) -> Result<(), HostError> {
        let enabled = address_flag(Some(&value), false)?;
        let chart = self.chart_at_slot(slot).ok_or_else(missing_chart)?;
        match axis_slot(chart, arguments)? {
            Some(index) => self.set_chart_axis_visibility(slot, index, enabled),
            None if !enabled => Ok(()),
            None => Err(axis_error()),
        }
    }

    fn set_chart_axis_visibility(&mut self, slot: u64, index: usize, visible: bool) -> Result<(), HostError> {
        let (sheet, id) = self.ranges.charts[slot as usize];
        self.require_drawing_edit(sheet)?;
        let chart = self.chart_at_slot(slot).ok_or_else(missing_chart)?;
        if chart.ex.is_some() {
            return Err(HostError::new(445, "Axis visibility is unavailable for this chart type"));
        }
        let deleted = !visible;
        if chart.axes[index].deleted == deleted {
            return Ok(());
        }
        let mut updated = chart.clone();
        updated.axes[index].deleted = deleted;
        self.write_drawing_command(Command::SetShapeKind {
            slide: sheet,
            shape: id,
            kind: Box::new(ShapeKind::Chart(Box::new(updated))),
        })
    }

    pub(in crate::vba_host) fn axis_collection(&self, object: ObjectHandle) -> Option<u64> {
        let slot = object.0.checked_sub(COLLECTION_BASE)?;
        self.ranges
            .charts
            .get(usize::try_from(slot).ok()?)
            .map(|_| slot)
    }

    pub(super) fn axis_identity(&self, object: ObjectHandle) -> Option<(u64, usize, AxisPart)> {
        let offset = object.0.checked_sub(AXIS_BASE)?;
        let slot = offset / OBJECTS_PER_CHART;
        self.ranges.charts.get(usize::try_from(slot).ok()?)?;
        let index = ((offset % OBJECTS_PER_CHART) / OBJECTS_PER_AXIS) as usize;
        let part = *AxisPart::ALL.get((offset % OBJECTS_PER_AXIS) as usize)?;
        Some((slot, index, part))
    }

    pub(super) fn chart_axes(&self, slot: u64, args: &[Value]) -> Result<Option<Value>, HostError> {
        if matches!(
            args,
            [] | [Value::Missing] | [Value::Missing, Value::Missing]
        ) {
            self.chart_at_slot(slot).ok_or_else(missing_chart)?;
            return Ok(Some(Value::Object(ObjectHandle(COLLECTION_BASE + slot))));
        }
        self.axis_collection_member(slot, "item", args)
    }

    pub(in crate::vba_host) fn enumerate_chart_axes(
        &self,
        slot: u64,
    ) -> Result<Option<Vec<Value>>, HostError> {
        let chart = self.chart_at_slot(slot).ok_or_else(missing_chart)?;
        axes(chart)
            .map(|(index, _, _)| axis_object(slot, index, AxisPart::Axis))
            .collect::<Result<Vec<_>, _>>()
            .map(Some)
    }

    pub(super) fn axis_collection_member(
        &self,
        slot: u64,
        name: &str,
        args: &[Value],
    ) -> Result<Option<Value>, HostError> {
        let chart = self.chart_at_slot(slot).ok_or_else(missing_chart)?;
        let value = match (name, args) {
            ("application", []) => Value::Object(APPLICATION_OBJECT),
            ("creator", []) => Value::Long(XL_CREATOR_CODE),
            ("parent", []) => Value::Object(ObjectHandle(OBJECT_BASE + slot * 4 + 1)),
            ("count", []) => Value::Long(axes(chart).count() as i32),
            ("item", [] | [Value::Missing] | [Value::Missing, _]) => {
                return Err(HostError::new(449, "Axes.Item requires Type"));
            }
            ("item", [kind] | [kind, _]) => {
                let kind = range_geometry_argument(Some(kind))?.ok_or_else(axis_error)?;
                let group = range_geometry_argument(args.get(1))?.unwrap_or(i64::from(XL_PRIMARY));
                let (index, _, _) = axes(chart)
                    .find(|&(_, actual_kind, actual_group)| {
                        i64::from(actual_kind) == kind && i64::from(actual_group) == group
                    })
                    .ok_or_else(axis_error)?;
                axis_object(slot, index, AxisPart::Axis)?
            }
            ("item" | "count", _) => return Err(HostError::new(450, "Invalid Axes arguments")),
            _ => return Ok(None),
        };
        Ok(Some(value))
    }

    pub(super) fn axis_member(
        &mut self,
        (slot, index, part): (u64, usize, AxisPart),
        name: &str,
        args: &[Value],
    ) -> Result<Option<Value>, HostError> {
        let chart = self.chart_at_slot(slot).ok_or_else(missing_chart)?;
        let (_, kind, group) = axes(chart)
            .find(|&(axis, _, _)| axis == index)
            .ok_or_else(axis_error)?;
        let axis = &chart.axes[index];
        if !args.is_empty() {
            return Err(HostError::new(450, "Axis properties take no arguments"));
        }
        if part == AxisPart::Axis && name == "delete" {
            self.set_chart_axis_visibility(slot, index, false)?;
            return Ok(Some(Value::Empty));
        }
        if part == AxisPart::Title {
            let heading = axis.title.as_ref().ok_or_else(axis_error)?;
            let value = match name {
                "application" => Value::Object(APPLICATION_OBJECT),
                "creator" => Value::Long(XL_CREATOR_CODE),
                "parent" => axis_object(slot, index, AxisPart::Axis)?,
                "caption" | "text" => Value::Text(heading.text.clone()),
                "delete" => {
                    self.set_axis_member(
                        (slot, index, AxisPart::Axis),
                        "hastitle",
                        args,
                        Value::Boolean(false),
                    )?;
                    Value::Empty
                }
                _ => return Ok(None),
            };
            return Ok(Some(value));
        }
        if part == AxisPart::TickLabels {
            let value = match name {
                "application" => Value::Object(APPLICATION_OBJECT),
                "creator" => Value::Long(XL_CREATOR_CODE),
                "parent" => axis_object(slot, index, AxisPart::Axis)?,
                "numberformat" => Value::Text(axis.format.clone()),
                "font" => axis_object(slot, index, AxisPart::TickLabelFont)?,
                _ => return Ok(None),
            };
            return Ok(Some(value));
        }
        if part == AxisPart::TickLabelFont {
            let value = match name {
                "application" => Value::Object(APPLICATION_OBJECT),
                "creator" => Value::Long(XL_CREATOR_CODE),
                "parent" => axis_object(slot, index, AxisPart::TickLabels)?,
                "bold" => Value::Boolean(axis.text.bold),
                "size" => Value::Double(f64::from(axis.text.size) / 100.0),
                "color" => axis
                    .text
                    .color
                    .map_or(Value::Null, |color| color_long(color.rgb)),
                _ => return Ok(None),
            };
            return Ok(Some(value));
        }
        if part != AxisPart::Axis {
            let minor = matches!(part, AxisPart::MinorGridlines | AxisPart::MinorBorder);
            let stroke = if minor {
                axis.minor_gridlines.as_ref()
            } else {
                axis.gridlines.as_ref()
            }
            .filter(|_| group == XL_PRIMARY)
            .ok_or_else(axis_error)?;
            let value = match (part, name) {
                (_, "application") => Value::Object(APPLICATION_OBJECT),
                (_, "creator") => Value::Long(XL_CREATOR_CODE),
                (AxisPart::MajorBorder, "parent") => {
                    axis_object(slot, index, AxisPart::MajorGridlines)?
                }
                (AxisPart::MinorBorder, "parent") => {
                    axis_object(slot, index, AxisPart::MinorGridlines)?
                }
                (_, "parent") => axis_object(slot, index, AxisPart::Axis)?,
                (AxisPart::MajorGridlines, "border") => {
                    axis_object(slot, index, AxisPart::MajorBorder)?
                }
                (AxisPart::MinorGridlines, "border") => {
                    axis_object(slot, index, AxisPart::MinorBorder)?
                }
                (AxisPart::MajorBorder | AxisPart::MinorBorder, "color") => {
                    color_long(stroke.color.rgb)
                }
                (AxisPart::MajorBorder | AxisPart::MinorBorder, "linestyle") => {
                    Value::Long(match stroke.dash {
                        LineDash::Solid => XL_CONTINUOUS,
                        LineDash::Dash | LineDash::LgDash | LineDash::SysDash => XL_DASH,
                        LineDash::Dot | LineDash::SysDot => XL_DOT,
                        LineDash::DashDot | LineDash::LgDashDot | LineDash::SysDashDot => {
                            XL_DASH_DOT
                        }
                        LineDash::LgDashDotDot | LineDash::SysDashDotDot => XL_DASH_DOT_DOT,
                    })
                }
                (AxisPart::MajorGridlines | AxisPart::MinorGridlines, "delete") => {
                    let property = if minor {
                        "hasminorgridlines"
                    } else {
                        "hasmajorgridlines"
                    };
                    self.set_axis_member(
                        (slot, index, AxisPart::Axis),
                        property,
                        args,
                        Value::Boolean(false),
                    )?;
                    Value::Empty
                }
                _ => return Ok(None),
            };
            return Ok(Some(value));
        }
        if name == "reverseplotorder"
            && chart
                .groups
                .iter()
                .any(|group| matches!(group.kind, ChartType::Radar { .. }))
        {
            return Err(axis_error());
        }
        let value = match name {
            "application" => Value::Object(APPLICATION_OBJECT),
            "creator" => Value::Long(XL_CREATOR_CODE),
            "parent" => Value::Object(ObjectHandle(OBJECT_BASE + slot * 4 + 1)),
            "type" => Value::Long(kind),
            "axisgroup" => Value::Long(group),
            "crosses" | "crossesat" => {
                let position = name == "crossesat";
                let other = &chart.axes[crossing_axis(chart, index, kind, position)?];
                if position {
                    Value::Double(crossing_position(axis, other)?.0)
                } else {
                    Value::Long(match (other.crosses_at, other.crosses) {
                        (Some(_), _) => XL_CROSSES_CUSTOM,
                        (None, Some(AxisCrosses::Maximum)) => XL_CROSSES_MAXIMUM,
                        (None, Some(AxisCrosses::Minimum)) => XL_CROSSES_MINIMUM,
                        _ => XL_CROSSES_AUTOMATIC,
                    })
                }
            }
            "scaletype" | "logbase" => {
                require_value_scale(chart, axis)?;
                if name == "logbase" {
                    Value::Double(axis.log_base.unwrap_or(DEFAULT_LOG_BASE).0)
                } else {
                    Value::Long(if axis.log_base.is_some() { XL_SCALE_LOGARITHMIC } else { XL_SCALE_LINEAR })
                }
            }
            "reverseplotorder" => Value::Boolean(axis.reversed),
            "hasmajorgridlines" => Value::Boolean(axis.gridlines.is_some()),
            "hasminorgridlines" => Value::Boolean(axis.minor_gridlines.is_some()),
            "ticklabels" => axis_object(slot, index, AxisPart::TickLabels)?,
            "hastitle" => Value::Boolean(axis.title.is_some()),
            "axistitle" => {
                axis.title.as_ref().ok_or_else(axis_error)?;
                axis_object(slot, index, AxisPart::Title)?
            }
            "majorgridlines" | "minorgridlines" => {
                if group != XL_PRIMARY {
                    return Err(axis_error());
                }
                let (stroke, part) = if name == "majorgridlines" {
                    (&axis.gridlines, AxisPart::MajorGridlines)
                } else {
                    (&axis.minor_gridlines, AxisPart::MinorGridlines)
                };
                stroke.as_ref().ok_or_else(axis_error)?;
                axis_object(slot, index, part)?
            }
            _ => return Ok(None),
        };
        Ok(Some(value))
    }

    pub(super) fn set_axis_member(
        &mut self,
        (slot, index, part): (u64, usize, AxisPart),
        name: &str,
        args: &[Value],
        value: Value,
    ) -> Result<(), HostError> {
        if !args.is_empty() {
            return Err(HostError::new(450, "Axis properties take no arguments"));
        }
        let (sheet, id) = self.ranges.charts[slot as usize];
        self.require_drawing_edit(sheet)?;
        let chart = self.chart_at_slot(slot).ok_or_else(missing_chart)?;
        let (_, kind, group) = axes(chart)
            .find(|&(axis, _, _)| axis == index)
            .ok_or_else(axis_error)?;
        if chart.ex.is_some() {
            return Err(HostError::new(
                445,
                "Axis settings are unavailable for this chart type",
            ));
        }
        if name == "reverseplotorder"
            && chart
                .groups
                .iter()
                .any(|group| matches!(group.kind, ChartType::Radar { .. }))
        {
            return Err(axis_error());
        }
        let mut updated = chart.clone();
        let axis = &mut updated.axes[index];
        match (part, name) {
            (AxisPart::TickLabelFont, "bold") => {
                axis.text.bold = address_flag(Some(&value), false)?
            }
            (AxisPart::TickLabelFont, "size") => axis.text.size = font_size(&value)?,
            (AxisPart::TickLabelFont, "color") => {
                let rgb = from_color_long(&value)?;
                axis.text.color = Some(Color {
                    rgb,
                    theme: None, alpha: axis.text.color.map_or(ibis_doc_model::Alpha::OPAQUE, |color| color.alpha),
                });
            }
            (AxisPart::TickLabels, "numberformat") => {
                let Value::Text(format) = value else {
                    return Err(HostError::new(
                        13,
                        "Axis label number format requires a string",
                    ));
                };
                if format.is_empty()
                    || format.chars().any(|character| {
                        (character < '\u{20}' && !matches!(character, '\t' | '\r' | '\n'))
                            || matches!(character, '\u{fffe}' | '\u{ffff}')
                    })
                {
                    return Err(HostError::new(1004, "Invalid axis label number format"));
                }
                axis.format = format;
                axis.format_source_linked = Some(false);
            }
            (AxisPart::Title, "text" | "caption") => {
                let heading = axis.title.as_mut().ok_or_else(axis_error)?;
                let Value::Text(text) = value else {
                    return Err(HostError::new(13, "Axis title text requires a string"));
                };
                heading.text = text;
            }
            (AxisPart::Axis, "hastitle") => {
                if address_flag(Some(&value), false)? {
                    axis.title.get_or_insert_with(|| ChartTitle {
                        text: crate::shell::i18n::text("_xlsx.axis-title").into(),
                        style: ChartText {
                            size: 1000,
                            ..axis.text.clone()
                        },
                        at: None,
                    });
                } else {
                    axis.title = None;
                }
            }
            (AxisPart::MajorBorder | AxisPart::MinorBorder, "color" | "linestyle") => {
                let stroke = if part == AxisPart::MajorBorder {
                    axis.gridlines.as_mut()
                } else {
                    axis.minor_gridlines.as_mut()
                }
                .filter(|_| group == XL_PRIMARY)
                .ok_or_else(axis_error)?;
                if name == "color" {
                    stroke.color.rgb = from_color_long(&value)?;
                    stroke.fill = None;
                } else {
                    stroke.dash = match range_geometry_argument(Some(&value))?
                        .and_then(|number| i32::try_from(number).ok())
                    {
                        Some(XL_CONTINUOUS) => LineDash::Solid,
                        Some(XL_DASH) => LineDash::Dash,
                        Some(XL_DOT) => LineDash::Dot,
                        Some(XL_DASH_DOT) => LineDash::DashDot,
                        Some(XL_DASH_DOT_DOT) => LineDash::LgDashDotDot,
                        _ => {
                            return Err(HostError::new(
                                1004,
                                "Unsupported gridline Border.LineStyle",
                            ));
                        }
                    };
                    stroke.dashed = stroke.dash != LineDash::Solid;
                }
            }
            (AxisPart::Axis, "crosses" | "crossesat") => {
                let position = name == "crossesat";
                let other = crossing_axis(chart, index, kind, position)?;
                let scale = &chart.axes[index];
                let prior = &chart.axes[other];
                let (crosses, crosses_at) = if position {
                    let point = value.worksheet_number()
                        .ok_or_else(|| HostError::new(13, "CrossesAt requires a number"))?;
                    if !point.is_finite() || scale.log_base.is_some() && point <= 0. {
                        return Err(axis_error());
                    }
                    (None, Some(Number(point)))
                } else {
                    match range_geometry_argument(Some(&value))? {
                        Some(n) if n == i64::from(XL_CROSSES_AUTOMATIC) => (Some(AxisCrosses::AutoZero), None),
                        Some(n) if n == i64::from(XL_CROSSES_MAXIMUM) => (Some(AxisCrosses::Maximum), None),
                        Some(n) if n == i64::from(XL_CROSSES_MINIMUM) => (Some(AxisCrosses::Minimum), None),
                        Some(n) if n == i64::from(XL_CROSSES_CUSTOM) => {
                            (None, Some(crossing_position(scale, prior)?))
                        }
                        _ => return Err(axis_error()),
                    }
                };
                updated.axes[other].crosses = crosses;
                updated.axes[other].crosses_at = crosses_at;
            }
            (AxisPart::Axis, "scaletype" | "logbase") => {
                require_value_scale(chart, axis)?;
                let scale = if name == "logbase" {
                    let base = value.worksheet_number()
                        .ok_or_else(|| HostError::new(13, "LogBase requires a number"))?;
                    if axis.log_base.is_none() || !(2. ..=1000.).contains(&base) {
                        return Err(HostError::new(1004, "LogBase requires an active log scale and a base from 2 to 1000"));
                    }
                    Some(Number(base))
                } else {
                    match range_geometry_argument(Some(&value))? {
                        Some(n) if n == i64::from(XL_SCALE_LINEAR) => None,
                        Some(n) if n == i64::from(XL_SCALE_LOGARITHMIC) => {
                            Some(axis.log_base.unwrap_or(DEFAULT_LOG_BASE))
                        }
                        _ => return Err(axis_error()),
                    }
                };
                if scale.is_some() && axis.min.into_iter().chain(axis.max).any(|limit| limit.0 <= 0.) {
                    return Err(HostError::new(1004, "A logarithmic axis requires positive scale bounds"));
                }
                axis.log_base = scale;
            }
            (AxisPart::Axis, "reverseplotorder") => {
                axis.reversed = address_flag(Some(&value), false)?
            }
            (AxisPart::Axis, "hasmajorgridlines" | "hasminorgridlines") => {
                let enabled = address_flag(Some(&value), false)?;
                if enabled && group == XL_SECONDARY {
                    return Err(HostError::new(1004, "Gridlines require a primary axis"));
                }
                let (setting, color, width) = if name == "hasmajorgridlines" {
                    (&mut axis.gridlines, 0xD9D9D9, Stroke::DEFAULT_WIDTH)
                } else {
                    (
                        &mut axis.minor_gridlines,
                        0xEBEBEB,
                        Stroke::DEFAULT_WIDTH * 3 / 4,
                    )
                };
                if enabled {
                    setting.get_or_insert_with(|| Stroke::solid(Color::opaque(Rgb(color)), width));
                } else {
                    *setting = None;
                }
            }
            _ => return Err(HostError::new(438, "Unsupported chart axis property")),
        }
        if updated == *chart {
            return Ok(());
        }
        self.write_drawing_command(Command::SetShapeKind {
            slide: sheet,
            shape: id,
            kind: Box::new(ShapeKind::Chart(Box::new(updated))),
        })
    }
}
