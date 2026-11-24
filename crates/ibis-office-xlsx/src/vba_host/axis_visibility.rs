// SPDX-License-Identifier: AGPL-3.0-only

use ibis_doc_model::{CellRange, Command, Sheet, SheetCommand, SlideId};
use ibis_vba::{HostError, Value};

use super::{
    Axis, MAX_COLUMN, MAX_RANGE_INSPECT_CELLS, MAX_ROW, RangeObject, RangeView, WorksheetHost,
    visible_intervals,
};

fn whole_axis(view: RangeView, areas: &[CellRange]) -> Result<Axis, HostError> {
    let all_rows = areas
        .iter()
        .all(|area| area.first_column == 0 && area.last_column == MAX_COLUMN);
    let all_columns = areas
        .iter()
        .all(|area| area.first_row == 0 && area.last_row == MAX_ROW);
    match (all_rows, all_columns, view) {
        (true, false, _) | (true, true, RangeView::Rows) => Ok(Axis::Rows),
        (false, true, _) | (true, true, RangeView::Columns) => Ok(Axis::Columns),
        _ => Err(HostError::new(
            1004,
            "Range.Hidden requires entire rows or columns",
        )),
    }
}

fn axis_intervals(areas: &[CellRange], axis: Axis) -> Vec<(u32, u32)> {
    let mut endpoints: Vec<_> = areas
        .iter()
        .map(|area| match axis {
            Axis::Rows => (area.first_row, area.last_row),
            Axis::Columns => (area.first_column, area.last_column),
        })
        .collect();
    endpoints.sort_unstable();
    let mut intervals: Vec<(u32, u32)> = Vec::new();
    for (first, last) in endpoints {
        if let Some((_, end)) = intervals.last_mut().filter(|(_, end)| first <= *end + 1) {
            *end = (*end).max(last);
        } else {
            intervals.push((first, last));
        }
    }
    intervals
}

fn index_is_hidden(sheet: &Sheet, axis: Axis, index: u32) -> bool {
    match axis {
        Axis::Rows => sheet.is_row_hidden(index),
        Axis::Columns => sheet.is_col_hidden(index),
    }
}

fn checked_geometry_work(current: usize, additional: usize) -> Result<usize, HostError> {
    let work = current + additional;
    if work > 4 * (MAX_ROW as usize + 1) {
        return Err(HostError::new(
            28,
            "VBA Range geometry inspection limit exceeded",
        ));
    }
    Ok(work)
}

fn span_points(
    sizes: &[ibis_doc_model::Emu],
    default: ibis_doc_model::Emu,
    first: u32,
    end: u32,
) -> f64 {
    let explicit_end = end.min(sizes.len() as u32);
    let implicit = end.saturating_sub(first.max(explicit_end));
    let explicit: i128 = sizes
        .get(first as usize..explicit_end as usize)
        .unwrap_or_default()
        .iter()
        .copied()
        .map(i128::from)
        .sum();
    let total = explicit + i128::from(implicit) * i128::from(default);
    total as f64 / ibis_doc_model::EMU_PER_POINT as f64
}

impl WorksheetHost<'_> {
    pub(super) fn geometry_points(
        &mut self,
        sheet: SlideId,
        area: CellRange,
        axis: Axis,
        offset: bool,
    ) -> Result<Value, HostError> {
        let sheet = self.sheet(sheet)?;
        let (sizes, default, first, last) = match axis {
            Axis::Rows => (
                &sheet.rows,
                sheet.default_row,
                area.first_row,
                area.last_row,
            ),
            Axis::Columns => (
                &sheet.columns,
                sheet.default_column,
                area.first_column,
                area.last_column,
            ),
        };
        let (first, end) = if offset {
            (0, first)
        } else {
            (first, last + 1)
        };
        let explicit = (end as usize)
            .min(sizes.len())
            .saturating_sub(first as usize);
        let work = checked_geometry_work(self.geometry_work, explicit)?;
        let points = span_points(sizes, default, first, end);
        self.geometry_work = work;
        Ok(Value::Double(points))
    }

    pub(super) fn row_height(
        &mut self,
        worksheet: SlideId,
        areas: &[CellRange],
    ) -> Result<Value, HostError> {
        let sheet = self.sheet(worksheet)?;
        let intervals = axis_intervals(areas, Axis::Rows);
        let height = |row: u32| {
            sheet
                .rows
                .get(row as usize)
                .copied()
                .unwrap_or(sheet.default_row)
        };
        let first_height = height(intervals[0].0);
        let explicit = intervals
            .iter()
            .map(|&(first, last)| {
                (last as usize + 1)
                    .min(sheet.rows.len())
                    .saturating_sub(first as usize)
            })
            .sum();
        let work = checked_geometry_work(self.geometry_work, explicit)?;
        let uniform = intervals.iter().all(|&(first, last)| {
            let end = (last as usize + 1).min(sheet.rows.len());
            (last < sheet.rows.len() as u32 || first_height == sheet.default_row)
                && sheet
                    .rows
                    .get(first as usize..end)
                    .unwrap_or_default()
                    .iter()
                    .all(|&size| size == first_height)
        });
        self.geometry_work = work;
        Ok(if uniform {
            Value::Double(first_height as f64 / ibis_doc_model::EMU_PER_POINT as f64)
        } else {
            Value::Null
        })
    }

    pub(super) fn set_row_height(
        &mut self,
        range: &RangeObject,
        value: &Value,
    ) -> Result<(), HostError> {
        let sheet = self.sheet(range.worksheet)?;
        if sheet
            .protection
            .as_ref()
            .is_some_and(|protection| !protection.allowed.format_rows)
        {
            return Err(HostError::new(
                1004,
                "Worksheet protection restricts changing row height",
            ));
        }
        let points = match value {
            Value::Null => return Err(HostError::new(94, "Invalid use of Null")),
            Value::Empty => Some(0.),
            Value::Boolean(flag) => Some(if *flag { -1. } else { 0. }),
            Value::Text(text) => text.trim().parse().ok(),
            _ => value.worksheet_number(),
        }
        .ok_or_else(|| HostError::new(13, "RowHeight requires a number"))?;
        if !(0. ..=409.).contains(&points) {
            return Err(HostError::new(1004, "Invalid row height"));
        }
        let size = (points * ibis_doc_model::EMU_PER_POINT as f64).round() as ibis_doc_model::Emu;
        let intervals = axis_intervals(&range.areas, Axis::Rows);
        let count: usize = intervals
            .iter()
            .map(|&(first, last)| (last - first + 1) as usize)
            .sum();
        if count > super::MAX_CELL_WRITES - self.writes {
            return Err(HostError::new(28, "VBA row write limit exceeded"));
        }
        let commands: Vec<_> = intervals
            .into_iter()
            .map(|(first, last)| {
                Command::Sheet(SheetCommand::SetSize {
                    sheet: range.worksheet,
                    axis: Axis::Rows,
                    first,
                    last,
                    size,
                })
            })
            .collect();
        let (result, recalculated) =
            ibis_doc_model::sheet_command::observe_sheet_calculations(|| {
                self.staged.execute(commands.clone())
            });
        result.map_err(|error| HostError::new(1004, error.to_string()))?;
        self.commands.extend(commands);
        self.writes += count;
        for worksheet in recalculated {
            self.queue_calculation(worksheet)?;
        }
        Ok(())
    }

    pub(super) fn axis_visibility(
        &self,
        sheet: SlideId,
        view: RangeView,
        areas: &[CellRange],
    ) -> Result<Value, HostError> {
        let axis = whole_axis(view, areas)?;
        let sheet = self.sheet(sheet)?;
        let intervals = axis_intervals(areas, axis);
        if intervals
            .iter()
            .map(|&(first, last)| u64::from(last - first + 1))
            .sum::<u64>()
            > MAX_RANGE_INSPECT_CELLS
        {
            return Err(HostError::new(
                28,
                "VBA row or column inspection limit exceeded",
            ));
        }
        let first_hidden = index_is_hidden(sheet, axis, intervals[0].0);
        let uniform = intervals
            .into_iter()
            .flat_map(|(first, last)| first..=last)
            .all(|index| index_is_hidden(sheet, axis, index) == first_hidden);
        Ok(if uniform {
            Value::Boolean(first_hidden)
        } else {
            Value::Null
        })
    }

    pub(super) fn set_axis_visibility(
        &mut self,
        range: &RangeObject,
        hidden: bool,
    ) -> Result<(), HostError> {
        let axis = whole_axis(range.view, &range.areas)?;
        let sheet = self.sheet(range.worksheet)?;
        if sheet
            .protection
            .as_ref()
            .is_some_and(|protection| match axis {
                Axis::Rows => !protection.allowed.format_rows,
                Axis::Columns => !protection.allowed.format_columns,
            })
        {
            return Err(HostError::new(
                1004,
                "Worksheet protection restricts hiding or showing rows and columns",
            ));
        }
        let intervals = axis_intervals(&range.areas, axis);
        let count: u64 = intervals
            .iter()
            .map(|&(first, last)| u64::from(last - first + 1))
            .sum();
        if count > (super::MAX_CELL_WRITES - self.writes) as u64 {
            return Err(HostError::new(28, "VBA row or column write limit exceeded"));
        }
        let mut commands = Vec::new();
        for (first, last) in intervals {
            for (first, last) in visible_intervals(first, last, |index| {
                index_is_hidden(sheet, axis, index) == hidden
            }) {
                commands.push(Command::Sheet(SheetCommand::SetHidden {
                    sheet: range.worksheet,
                    axis,
                    first,
                    last,
                    hidden,
                }));
            }
        }
        if commands.is_empty() {
            return Ok(());
        }
        let (result, recalculated) =
            ibis_doc_model::sheet_command::observe_sheet_calculations(|| {
                self.staged.execute(commands.clone())
            });
        result.map_err(|error| HostError::new(1004, error.to_string()))?;
        self.commands.extend(commands);
        self.writes += count as usize;
        for worksheet in recalculated {
            self.queue_calculation(worksheet)?;
        }
        Ok(())
    }
}
