// SPDX-License-Identifier: AGPL-3.0-only

use std::collections::BTreeMap;

use ibis_doc_model::{Color, Command, Fill, Rgb, ShapeKind, chart::Series};
use ibis_vba::{HostError, ObjectHandle, Value};

use super::{
    APPLICATION_OBJECT, MAX_RANGE_OBJECTS, WorksheetHost, XL_CREATOR_CODE, excel_index,
    missing_chart,
};
use crate::vba_host::{
    address_flag,
    range_format::{color_long, from_color_long},
};

const BASE: u64 = super::OBJECT_BASE + (1 << 48) + (1 << 40);

#[derive(Clone, Copy, Debug, PartialEq, Eq, PartialOrd, Ord)]
pub(super) struct Identity(u64, usize, Option<usize>);

#[derive(Clone, Copy)]
pub(super) enum Part {
    Object,
    Format,
    Fill,
    Color,
    Label,
}

#[derive(Default)]
pub(crate) struct Registry {
    handles: BTreeMap<Identity, usize>,
    objects: Vec<Identity>,
}

impl Registry {
    fn register(&mut self, identity: Identity) -> Result<Value, HostError> {
        let index = if let Some(index) = self.handles.get(&identity) {
            *index
        } else {
            if self.objects.len() == MAX_RANGE_OBJECTS {
                return Err(HostError::new(28, "VBA chart point object limit exceeded"));
            }
            let index = self.objects.len();
            self.objects.push(identity);
            self.handles.insert(identity, index);
            index
        };
        Ok(Value::Object(ObjectHandle(BASE + index as u64 * 8)))
    }

    fn decode(&self, handle: ObjectHandle) -> Option<(Identity, Part)> {
        let offset = handle.0.checked_sub(BASE)?;
        let identity = *self.objects.get(usize::try_from(offset / 8).ok()?)?;
        let part = match offset % 8 {
            0 => Part::Object,
            1 if identity.2.is_some() => Part::Format,
            2 if identity.2.is_some() => Part::Fill,
            3 if identity.2.is_some() => Part::Color,
            4 if identity.2.is_some() => Part::Label,
            _ => return None,
        };
        Some((identity, part))
    }
}

fn series_at(chart: &ibis_doc_model::Chart, index: usize) -> Result<&Series, HostError> {
    chart
        .groups
        .iter()
        .flat_map(|group| &group.series)
        .nth(index)
        .ok_or_else(missing_chart)
}

impl WorksheetHost<'_> {
    pub(in crate::vba_host) fn point_object_type(
        &self,
        object: ObjectHandle,
    ) -> Option<&'static str> {
        let (id, part) = self.ranges.chart_points.decode(object)?;
        Some(match part {
            Part::Object if id.2.is_none() => "Points",
            Part::Object => "Point",
            Part::Format => "ChartFormat",
            Part::Fill => "FillFormat",
            Part::Color => "ColorFormat",
            Part::Label => "DataLabel",
        })
    }

    pub(super) fn point_label_object(
        &mut self,
        slot: u64,
        series: usize,
        point: usize,
    ) -> Result<Value, HostError> {
        match self
            .ranges
            .chart_points
            .register(Identity(slot, series, Some(point)))?
        {
            Value::Object(handle) => Ok(Value::Object(ObjectHandle(handle.0 + 4))),
            _ => unreachable!("register returns an object"),
        }
    }

    pub(super) fn chart_points(
        &mut self,
        slot: u64,
        series_index: usize,
        arguments: &[Value],
    ) -> Result<Option<Value>, HostError> {
        let chart = self.chart_at_slot(slot).ok_or_else(missing_chart)?;
        let series = series_at(chart, series_index)?;
        let point = match arguments {
            [] | [Value::Missing] => None,
            [value] => {
                let index = if let Value::Text(name) = value {
                    let name = name.to_lowercase();
                    series
                        .categories
                        .iter()
                        .take(series.values.len())
                        .position(|label| label.to_lowercase() == name)
                } else {
                    let last = series
                        .values
                        .len()
                        .saturating_sub(1)
                        .min(u32::MAX as usize - 1) as u32;
                    Some(excel_index(value, last)? as usize)
                }
                .filter(|&point| point < series.values.len())
                .ok_or_else(|| HostError::new(1004, "Chart point index is out of range"))?;
                Some(index)
            }
            _ => return Err(HostError::new(450, "Points takes at most one index")),
        };
        self.ranges
            .chart_points
            .register(Identity(slot, series_index, point))
            .map(Some)
    }

    pub(in crate::vba_host) fn enumerate_chart_points(
        &mut self,
        object: ObjectHandle,
    ) -> Result<Option<Vec<Value>>, HostError> {
        let Some((Identity(slot, series, None), Part::Object)) =
            self.ranges.chart_points.decode(object)
        else {
            return Ok(None);
        };
        let chart = self.chart_at_slot(slot).ok_or_else(missing_chart)?;
        let count = series_at(chart, series)?.values.len();
        if count > MAX_RANGE_OBJECTS {
            return Err(HostError::new(28, "Too many chart points to enumerate"));
        }
        (0..count)
            .map(|point| {
                self.ranges
                    .chart_points
                    .register(Identity(slot, series, Some(point)))
            })
            .collect::<Result<Vec<_>, _>>()
            .map(Some)
    }

    pub(super) fn chart_point_member(
        &mut self,
        object: ObjectHandle,
        name: &str,
        arguments: &[Value],
    ) -> Result<Option<Value>, HostError> {
        let (Identity(slot, series_index, point), part) = self
            .ranges
            .chart_points
            .decode(object)
            .ok_or_else(missing_chart)?;
        if point.is_none() && name == "item" {
            if matches!(arguments, [] | [Value::Missing]) {
                return Err(HostError::new(449, "Points.Item requires an index"));
            }
            return self.chart_points(slot, series_index, arguments);
        }
        if !arguments.is_empty() {
            return Err(HostError::new(
                450,
                "Chart point properties take no arguments",
            ));
        }
        let chart = self.chart_at_slot(slot).ok_or_else(missing_chart)?;
        let series = series_at(chart, series_index)?;
        if name == "application" {
            return Ok(Some(Value::Object(APPLICATION_OBJECT)));
        }
        if name == "creator" {
            return Ok(Some(Value::Long(XL_CREATOR_CODE)));
        }
        let Some(point) = point else {
            return Ok(match name {
                "count" => Some(Value::Long(series.values.len() as i32)),
                "parent" => Some(Self::series_object(slot, series_index)),
                _ => None,
            });
        };
        if point >= series.values.len() {
            return Err(missing_chart());
        }
        let fill = series
            .point_fills
            .iter()
            .find(|(index, _)| *index == point)
            .map_or(&series.fill, |(_, fill)| fill);
        let base = object.0 - (object.0 - BASE) % 8;
        let child = |offset| Value::Object(ObjectHandle(base + offset));
        if matches!(part, Part::Label) {
            return self.point_label_member(slot, series_index, point, child(0), name);
        }
        Ok(match (part, name) {
            (Part::Object, "hasdatalabel") => Some(Value::Boolean(super::labels::point_has_label(
                series, point,
            ))),
            (Part::Object, "datalabel") if super::labels::point_has_label(series, point) => {
                Some(child(4))
            }
            (Part::Object, "datalabel") => {
                return Err(HostError::new(1004, "The chart point has no data label"));
            }
            (Part::Object, "parent") => Some(Self::series_object(slot, series_index)),
            (Part::Object, "format") => Some(child(1)),
            (Part::Format, "parent") => Some(child(0)),
            (Part::Format, "fill") => Some(child(2)),
            (Part::Fill, "parent") => Some(child(1)),
            (Part::Fill, "forecolor") => Some(child(3)),
            (Part::Fill, "visible") => {
                Some(Value::Long(if matches!(fill, Fill::None) { 0 } else { -1 }))
            }
            (Part::Fill, "transparency") if let Fill::Solid(color) = fill => {
                Some(Value::Single(1. - color.alpha.ooxml() as f32 / 100_000.))
            }
            (Part::Fill, "solid") => {
                self.set_chart_point_member(object, "solid", &[], Value::Empty)?;
                Some(Value::Empty)
            }
            (Part::Color, "parent") => Some(child(2)),
            (Part::Color, "rgb") if let Fill::Solid(color) = fill => Some(color_long(color.rgb)),
            _ => None,
        })
    }

    pub(super) fn set_chart_point_member(
        &mut self,
        object: ObjectHandle,
        name: &str,
        arguments: &[Value],
        value: Value,
    ) -> Result<(), HostError> {
        let (Identity(slot, series_index, Some(point)), part) = self
            .ranges
            .chart_points
            .decode(object)
            .ok_or_else(missing_chart)?
        else {
            return Err(HostError::new(
                438,
                "The chart point collection is read-only",
            ));
        };
        if !arguments.is_empty() {
            return Err(HostError::new(
                450,
                "Chart point properties take no arguments",
            ));
        }
        if matches!(part, Part::Label) || matches!(part, Part::Object) && name == "hasdatalabel" {
            return self.set_point_label_member(slot, series_index, point, name, value);
        }
        let (sheet, shape) = self.ranges.charts[slot as usize];
        self.require_drawing_edit(sheet)?;
        let mut chart = self.chart_at_slot(slot).ok_or_else(missing_chart)?.clone();
        if chart.ex.is_some() || chart.is_pivot_chart() {
            return Err(HostError::new(
                445,
                "Point formatting is unavailable for this chart type",
            ));
        }
        let series = chart
            .groups
            .iter_mut()
            .flat_map(|group| &mut group.series)
            .nth(series_index)
            .ok_or_else(missing_chart)?;
        if point >= series.values.len() {
            return Err(missing_chart());
        }
        let at = series
            .point_fills
            .iter()
            .position(|(index, _)| *index == point);
        let original = at.map_or(&series.fill, |at| &series.point_fills[at].1);
        let color = match original {
            Fill::Solid(color) => *color,
            _ => Color::opaque(Rgb(0x4472c4)),
        };
        let fill = match (part, name) {
            (Part::Color, "rgb") => Fill::Solid(Color {
                rgb: from_color_long(&value)?,
                ..color
            }),
            (Part::Fill, "transparency") => {
                let fraction = value
                    .worksheet_number()
                    .filter(|fraction| (0. ..=1.).contains(fraction))
                    .ok_or_else(|| {
                        HostError::new(1004, "Point transparency must be between 0 and 1")
                    })?;
                Fill::Solid(Color {
                    alpha: ibis_doc_model::Alpha::from_ooxml(((1. - fraction) * 100_000.).round() as i64),
                    ..color
                })
            }
            (Part::Fill, "visible") => {
                if address_flag(Some(&value), true)? {
                    Fill::Solid(color)
                } else {
                    Fill::None
                }
            }
            (Part::Fill, "solid") => Fill::Solid(color),
            _ => return Err(HostError::new(438, "Unsupported chart point property")),
        };
        if let Some(at) = at {
            series.point_fills[at].1 = fill;
        } else {
            series.point_fills.push((point, fill));
        }
        self.write_drawing_command(Command::SetShapeKind {
            slide: sheet,
            shape,
            kind: Box::new(ShapeKind::Chart(Box::new(chart))),
        })
    }
}
