// SPDX-License-Identifier: AGPL-3.0-only

use std::ops::RangeInclusive;

use ibis_doc_model::{ChartGroup, ChartType, Command, ShapeKind};
use ibis_vba::{HostError, ObjectHandle, Value};

use super::super::{APPLICATION_OBJECT, XL_CREATOR_CODE};
use super::{GROUPS_PER_CHART, OBJECT_BASE, SeriesScope, WorksheetHost, missing_chart};

const BASE: u64 = OBJECT_BASE + (1 << 44);
const SHORTCUT_BASE: u64 = BASE + (1 << 40);
const SLOTS: u64 = GROUPS_PER_CHART;

#[derive(Clone, Copy)]
pub(super) enum GroupFamily {
    Area,
    Bar,
    Column,
    Doughnut,
    Line,
    Pie,
    Radar,
    Scatter,
}

impl GroupFamily {
    const SHORTCUTS: [(&'static str, Self); 8] = [
        ("areagroups", Self::Area),
        ("bargroups", Self::Bar),
        ("columngroups", Self::Column),
        ("doughnutgroups", Self::Doughnut),
        ("linegroups", Self::Line),
        ("piegroups", Self::Pie),
        ("radargroups", Self::Radar),
        ("xygroups", Self::Scatter),
    ];

    pub(super) fn from_method(name: &str) -> Option<Self> {
        Self::SHORTCUTS.iter().find_map(|&(method, family)| (method == name).then_some(family))
    }

    fn matches(self, kind: ChartType) -> bool {
        matches!(
            (self, kind),
            (Self::Area, ChartType::Area)
                | (Self::Bar, ChartType::Bar { horizontal: true, .. })
                | (Self::Column, ChartType::Bar { horizontal: false, .. })
                | (Self::Doughnut, ChartType::Doughnut { .. })
                | (Self::Line, ChartType::Line)
                | (Self::Pie, ChartType::Pie { .. } | ChartType::OfPie { .. })
                | (Self::Radar, ChartType::Radar { .. })
                | (Self::Scatter, ChartType::Scatter { .. })
        )
    }
}

#[derive(Clone, Copy)]
pub(in crate::vba_host) struct GroupScope {
    chart: u64,
    family: Option<GroupFamily>,
}

impl GroupScope {
    fn value(self) -> Value {
        match self.family {
            None => object(self.chart, 0),
            Some(family) => Value::Object(ObjectHandle(
                SHORTCUT_BASE + self.chart * GroupFamily::SHORTCUTS.len() as u64 + family as u64,
            )),
        }
    }

    fn matching(self, groups: &[ChartGroup]) -> impl Iterator<Item = usize> {
        groups.iter().enumerate().filter_map(move |(index, group)| {
            self.family.is_none_or(|family| family.matches(group.kind)).then_some(index + 1)
        })
    }
}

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
        family: Option<GroupFamily>,
        args: &[Value],
    ) -> Result<Option<Value>, HostError> {
        let scope = GroupScope { chart: slot, family };
        if matches!(args, [] | [Value::Missing]) {
            self.chart_at_slot(slot).ok_or_else(missing_chart)?;
            return Ok(Some(scope.value()));
        }
        self.chart_group_collection_member(scope, "item", args)
    }

    pub(super) fn chart_three_dimensional_group(
        &self,
        slot: u64,
        name: &str,
        args: &[Value],
    ) -> Result<Option<Value>, HostError> {
        if !args.is_empty() {
            return Err(HostError::new(450, "Chart group properties take no arguments"));
        }
        let chart = self.chart_at_slot(slot).ok_or_else(missing_chart)?;
        let index = chart.groups.iter().position(|group| match name {
            "pie3dgroup" => matches!(group.kind, ChartType::Pie { .. }) && group.three_d.is_some(),
            "surfacegroup" => matches!(group.kind, ChartType::Surface { is_3d: true, .. }),
            _ => false,
        }).ok_or_else(|| HostError::new(1004, "Chart group is unavailable for this chart type"))?;
        if index as u64 + 1 >= SLOTS {
            return Err(HostError::new(28, "Chart group limit exceeded"));
        }
        Ok(Some(object(slot, index + 1)))
    }

    pub(in crate::vba_host) fn chart_group_collection(&self, handle: ObjectHandle) -> Option<GroupScope> {
        if let Some(offset) = handle.0.checked_sub(SHORTCUT_BASE) {
            let count = GroupFamily::SHORTCUTS.len() as u64;
            let chart = offset / count;
            self.ranges.charts.get(usize::try_from(chart).ok()?)?;
            return Some(GroupScope {
                chart,
                family: Some(GroupFamily::SHORTCUTS[(offset % count) as usize].1),
            });
        }
        let (slot, group) = self.chart_group_identity(handle)?;
        (group == 0).then_some(GroupScope { chart: slot, family: None })
    }

    pub(in crate::vba_host) fn enumerate_chart_groups(
        &self,
        scope: GroupScope,
    ) -> Result<Option<Vec<Value>>, HostError> {
        let chart = self.chart_at_slot(scope.chart).ok_or_else(missing_chart)?;
        if chart.groups.len() as u64 >= SLOTS {
            return Err(HostError::new(28, "Chart group limit exceeded"));
        }
        Ok(Some(scope.matching(&chart.groups).map(|index| object(scope.chart, index)).collect()))
    }

    pub(super) fn chart_group_collection_member(
        &self,
        scope: GroupScope,
        name: &str,
        args: &[Value],
    ) -> Result<Option<Value>, HostError> {
        let chart = self.chart_at_slot(scope.chart).ok_or_else(missing_chart)?;
        if name == "item" {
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
            let index = key.checked_sub(1)
                .and_then(|key| usize::try_from(key).ok())
                .and_then(|index| scope.matching(&chart.groups).nth(index))
                .filter(|&index| (index as u64) < SLOTS)
                .ok_or_else(missing_group)?;
            return Ok(Some(object(scope.chart, index)));
        }
        match (name, args) {
            ("count", []) => Ok(Some(Value::Long(scope.matching(&chart.groups).count() as i32))),
            _ => self.chart_group_member((scope.chart, 0), name, args),
        }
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
