// SPDX-License-Identifier: AGPL-3.0-only

use ibis_doc_model::{ChartDataTable, Command, ShapeKind};
use ibis_vba::{HostError, ObjectHandle, Value};

use super::{
    APPLICATION_OBJECT, OBJECT_BASE, WorksheetHost, XL_CREATOR_CODE, address_flag, missing_chart,
};

const BASE: u64 = OBJECT_BASE + (1 << 42);

pub(super) fn object(slot: u64) -> Value {
    Value::Object(ObjectHandle(BASE + slot))
}

pub(super) fn missing_data_table() -> HostError {
    HostError::new(1004, "The chart has no data table")
}

pub(super) fn check_args(args: &[Value]) -> Result<(), HostError> {
    if args.is_empty() {
        Ok(())
    } else {
        Err(HostError::new(
            450,
            "Chart data table members take no arguments",
        ))
    }
}

impl WorksheetHost<'_> {
    pub(super) fn chart_data_table(&self, object: ObjectHandle) -> Option<u64> {
        let slot = object.0.checked_sub(BASE)?;
        self.ranges.charts.get(usize::try_from(slot).ok()?)?;
        Some(slot)
    }

    pub(super) fn chart_data_table_member(
        &mut self,
        slot: u64,
        name: &str,
        args: &[Value],
    ) -> Result<Option<Value>, HostError> {
        check_args(args)?;
        let chart = self.chart_at_slot(slot).ok_or_else(missing_chart)?;
        let mut table = chart.data_table.ok_or_else(missing_data_table)?;
        let value = match name {
            "application" => Value::Object(APPLICATION_OBJECT),
            "creator" => Value::Long(XL_CREATOR_CODE),
            "parent" => Value::Object(ObjectHandle(OBJECT_BASE + slot * 4 + 1)),
            "delete" => {
                self.write_chart_data_table(slot, None)?;
                Value::Empty
            }
            _ => {
                let Some(flag) = flag(&mut table, name) else {
                    return Ok(None);
                };
                Value::Boolean(*flag)
            }
        };
        Ok(Some(value))
    }

    pub(super) fn set_chart_data_table_shown(
        &mut self,
        slot: u64,
        shown: bool,
    ) -> Result<(), HostError> {
        let chart = self.chart_at_slot(slot).ok_or_else(missing_chart)?;
        if shown && chart.ex.is_some() {
            return Err(HostError::new(
                1004,
                "This chart type does not support a data table",
            ));
        }
        let updated = shown.then(|| chart.data_table.unwrap_or_default());
        self.write_chart_data_table(slot, updated)
    }

    pub(super) fn set_chart_data_table_member(
        &mut self,
        slot: u64,
        name: &str,
        args: &[Value],
        value: Value,
    ) -> Result<(), HostError> {
        check_args(args)?;
        let chart = self.chart_at_slot(slot).ok_or_else(missing_chart)?;
        let mut table = chart.data_table.ok_or_else(missing_data_table)?;
        let target = flag(&mut table, name)
            .ok_or_else(|| HostError::new(438, "Unknown or read-only data table property"))?;
        *target = address_flag(Some(&value), true)?;
        self.write_chart_data_table(slot, Some(table))
    }

    fn write_chart_data_table(
        &mut self,
        slot: u64,
        table: Option<ChartDataTable>,
    ) -> Result<(), HostError> {
        let (sheet, shape) = self.ranges.charts[slot as usize];
        self.require_drawing_edit(sheet)?;
        let chart = self.chart_at_slot(slot).ok_or_else(missing_chart)?;
        if table == chart.data_table {
            return Ok(());
        }
        let mut chart = chart.clone();
        chart.data_table = table;
        self.write_worksheet_shape_command(
            sheet,
            Command::SetShapeKind {
                slide: sheet,
                shape,
                kind: Box::new(ShapeKind::Chart(Box::new(chart))),
            },
        )
    }
}

fn flag<'a>(table: &'a mut ChartDataTable, name: &str) -> Option<&'a mut bool> {
    Some(match name {
        "hasborderhorizontal" => &mut table.show_horz_border,
        "hasbordervertical" => &mut table.show_vert_border,
        "hasborderoutline" => &mut table.show_outline,
        "showlegendkey" => &mut table.show_keys,
        _ => return None,
    })
}
