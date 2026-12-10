// SPDX-License-Identifier: AGPL-3.0-only

use std::ops::RangeInclusive;

use ibis_doc_model::{ChartGroup, ChartType, Command, ShapeKind};
use ibis_vba::{HostError, ObjectHandle, Value};

use super::super::{APPLICATION_OBJECT, XL_CREATOR_CODE};
use super::{GROUPS_PER_CHART, OBJECT_BASE, SeriesScope, WorksheetHost, missing_chart};

const BASE: u64 = OBJECT_BASE + (1 << 44);
const SLOTS: u64 = GROUPS_PER_CHART;

fn object(slot: u64, group: usize) -> Value {
    Value::Object(ObjectHandle(BASE + slot * SLOTS + group as u64))
}

impl WorksheetHost<'_> {
    /// Group zero identifies the collection. Individual groups are one-based.
    pub(super) fn chart_group_identity(&self, handle: ObjectHandle) -> Option<(u64, usize)> {
        let offset = handle.0.checked_sub(BASE)?;
        let slot = offset / SLOTS;
        self.ranges.charts.get(usize::try_from(slot).ok()?)?;
        Some((slot, (offset % SLOTS) as usize))
    }

    pub(super) fn chart_groups(
        &self,
        slot: u64,
        args: &[Value],
    ) -> Result<Option<Value>, HostError> {
        if matches!(args, [] | [Value::Missing]) {
            self.chart_at_slot(slot).ok_or_else(missing_chart)?;
            return Ok(Some(object(slot, 0)));
        }
        self.chart_group_member((slot, 0), "item", args)
    }

    pub(in crate::vba_host) fn chart_group_collection(&self, handle: ObjectHandle) -> Option<u64> {
        let (slot, group) = self.chart_group_identity(handle)?;
        (group == 0).then_some(slot)
    }

    pub(in crate::vba_host) fn enumerate_chart_groups(
        &self,
        slot: u64,
    ) -> Result<Option<Vec<Value>>, HostError> {
        let count = self
            .chart_at_slot(slot)
            .ok_or_else(missing_chart)?
            .groups
            .len();
        if count as u64 >= SLOTS {
            return Err(HostError::new(28, "Chart group limit exceeded"));
        }
        Ok(Some((1..=count).map(|index| object(slot, index)).collect()))
    }

    pub(super) fn chart_group_member(
        &self,
        (slot, index): (u64, usize),
        name: &str,
        args: &[Value],
    ) -> Result<Option<Value>, HostError> {
        let chart = self.chart_at_slot(slot).ok_or_else(missing_chart)?;
        if index > 0 && name == "seriescollection" {
            return self.series_collection(SeriesScope { chart: slot, group: Some(index) }, args);
        }
        if index == 0 && name == "item" {
            let key = match args {
                [] | [Value::Missing] => {
                    return Err(HostError::new(449, "ChartGroups.Item requires Index"));
                }
                [key] => key
                    .clone()
                    .into_long()
                    .map_err(|(number, message)| HostError::new(number, message))?,
                _ => return Err(HostError::new(450, "ChartGroups.Item takes one argument")),
            };
            let index = usize::try_from(key)
                .ok()
                .filter(|&index| index > 0 && index <= chart.groups.len() && (index as u64) < SLOTS)
                .ok_or_else(missing_group)?;
            return Ok(Some(object(slot, index)));
        }
        if !args.is_empty() {
            return Err(HostError::new(
                450,
                "Chart group properties take no arguments",
            ));
        }
        let value = match (index, name) {
            (_, "parent") => Value::Object(ObjectHandle(OBJECT_BASE + slot * 4 + 1)),
            (_, "application") => Value::Object(APPLICATION_OBJECT),
            (_, "creator") => Value::Long(XL_CREATOR_CODE),
            (0, "count") => Value::Long(chart.groups.len() as i32),
            (1.., name) if layout_limits(name).is_some() => {
                let group = chart.groups.get(index - 1).ok_or_else(missing_group)?;
                Value::Long(layout_property(group, name)?)
            }
            _ => return Ok(None),
        };
        Ok(Some(value))
    }

    pub(super) fn set_chart_group_member(
        &mut self,
        (slot, index): (u64, usize),
        name: &str,
        args: &[Value],
        value: Value,
    ) -> Result<(), HostError> {
        if !args.is_empty() {
            return Err(HostError::new(
                450,
                "Chart group properties take no arguments",
            ));
        }
        let limits = layout_limits(name)
            .filter(|_| index != 0)
            .ok_or_else(|| HostError::new(438, "Unknown writable chart group property"))?;
        let (sheet, id) = self.ranges.charts[slot as usize];
        self.require_drawing_edit(sheet)?;
        let mut chart = self.chart_at_slot(slot).ok_or_else(missing_chart)?.clone();
        let group = chart.groups.get_mut(index - 1).ok_or_else(missing_group)?;
        let previous = layout_property(group, name)?;
        let value = value
            .into_long()
            .map_err(|(number, message)| HostError::new(number, message))?;
        if !limits.contains(&value) {
            return Err(HostError::new(
                1004,
                "Chart group layout value is out of range",
            ));
        }
        if previous == value {
            return Ok(());
        }
        match (&mut group.kind, name) {
            (ChartType::Bar { gap_width, .. }, "gapwidth") => *gap_width = value as u32,
            (ChartType::Bar { overlap, .. }, "overlap") => *overlap = value,
            (ChartType::Pie { first_angle }, "firstsliceangle") => match group.three_d.as_mut() {
                Some(view) => view.rot_y = value,
                None => *first_angle = value as u32,
            },
            (ChartType::Doughnut { first_angle, .. }, "firstsliceangle") => *first_angle = value as u32,
            (ChartType::Doughnut { hole, .. }, "doughnutholesize") => *hole = value as u32,
            (ChartType::Bubble { scale }, "bubblescale") => *scale = value as u32,
            (ChartType::OfPie { .. }, "gapwidth") => {
                group.of_pie.get_or_insert_with(Default::default).gap_width = Some(value as u16);
            }
            (ChartType::OfPie { .. }, "secondplotsize") => {
                group.of_pie.get_or_insert_with(Default::default).second_size = Some(value as u16);
            }
            _ => unreachable!("layout property already validated"),
        }
        self.write_worksheet_shape_command(
            sheet,
            Command::SetShapeKind {
                slide: sheet,
                shape: id,
                kind: Box::new(ShapeKind::Chart(Box::new(chart))),
            },
        )
    }
}

fn layout_limits(name: &str) -> Option<RangeInclusive<i32>> {
    Some(match name {
        "gapwidth" => 0..=500,
        "overlap" => -100..=100,
        "firstsliceangle" => 0..=360,
        "doughnutholesize" => 10..=90,
        "bubblescale" => 0..=300,
        "secondplotsize" => 5..=200,
        _ => return None,
    })
}

fn layout_property(group: &ChartGroup, name: &str) -> Result<i32, HostError> {
    match (group.kind, name) {
        (ChartType::Bar { gap_width, .. }, "gapwidth") => Ok(gap_width as i32),
        (ChartType::Bar { overlap, .. }, "overlap") if group.three_d.is_none() => Ok(overlap),
        (ChartType::Pie { first_angle }, "firstsliceangle") => {
            Ok(group.three_d.map_or(first_angle as i32, |view| view.rot_y))
        }
        (ChartType::Doughnut { first_angle, .. }, "firstsliceangle") => Ok(first_angle as i32),
        (ChartType::Doughnut { hole, .. }, "doughnutholesize") => Ok(hole as i32),
        (ChartType::Bubble { scale }, "bubblescale") => Ok(scale as i32),
        (ChartType::OfPie { .. }, "gapwidth") => Ok(group
            .of_pie
            .as_ref()
            .and_then(|group| group.gap_width)
            .unwrap_or(150) as i32),
        (ChartType::OfPie { .. }, "secondplotsize") => Ok(group
            .of_pie
            .as_ref()
            .and_then(|group| group.second_size)
            .unwrap_or(75) as i32),
        _ => Err(HostError::new(
            1004,
            "This chart type does not expose that layout property",
        )),
    }
}

fn missing_group() -> HostError {
    HostError::new(1004, "Chart group is out of range")
}
