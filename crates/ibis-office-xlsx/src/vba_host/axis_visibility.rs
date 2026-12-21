// SPDX-License-Identifier: AGPL-3.0-only

use ibis_doc_model::{
    CellRange, Command, EMU_PER_POINT, Emu, Presentation, Sheet, SheetCommand, SlideId,
};
use ibis_formats::EXCEL_METRICS;
use ibis_vba::{HostError, Value};

use super::{
    Axis, MAX_COLUMN, MAX_RANGE_INSPECT_CELLS, MAX_ROW, RangeObject, RangeView, WorksheetHost,
    visible_intervals,
};

fn column_digit_pixels(book: &Presentation) -> f64 {
    let style = book
        .workbook
        .as_ref()
        .and_then(|workbook| workbook.default_style.as_ref());
    let font = style.and_then(|style| style.font.as_deref());
    let points = style
        .filter(|style| style.font_size > 0)
        .map_or(11., |style| f64::from(style.font_size) / 100.);
    EXCEL_METRICS.digit_pt(font, points) / EXCEL_METRICS.pixel_pt()
}

pub(crate) fn column_width_characters(book: &Presentation, size: Emu) -> f64 {
    let pixels = size as f64 / (EMU_PER_POINT as f64 * EXCEL_METRICS.pixel_pt());
    let digit = column_digit_pixels(book);
    if pixels < digit + 5. {
        pixels / (digit + 5.)
    } else {
        (pixels - 5.) / digit
    }
}

fn column_width_emu(book: &Presentation, characters: f64) -> Emu {
    let digit = column_digit_pixels(book);
    // A full character width adds cell padding. Below one character,
    // the padding scales with the width down to zero.
    let pixels = (characters * digit + characters.min(1.) * 5.).round();
    (pixels * EXCEL_METRICS.pixel_pt() * EMU_PER_POINT as f64).round() as Emu
}

pub(super) fn whole_axis(
    view: RangeView,
    areas: &[CellRange],
    member: &str,
) -> Result<Axis, HostError> {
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
            format!("{member} requires entire rows or columns"),
        )),
    }
}

pub(super) fn axis_intervals(areas: &[CellRange], axis: Axis) -> Vec<(u32, u32)> {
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

pub(super) fn index_is_hidden(sheet: &Sheet, axis: Axis, index: u32) -> bool {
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

pub(super) fn measure_axis_points(
    sheet: &Sheet,
    area: CellRange,
    axis: Axis,
    offset: bool,
    current_work: usize,
) -> Result<(Value, usize), HostError> {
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
    let work = checked_geometry_work(current_work, explicit)?;
    let points = span_points(sizes, default, first, end);
    Ok((Value::Double(points), work))
}

pub(super) fn measure_axis_size(
    presentation: &Presentation,
    sheet: &Sheet,
    areas: &[CellRange],
    axis: Axis,
    standard: bool,
    current_work: usize,
) -> Result<(Value, usize), HostError> {
    let (sizes, default) = match axis {
        Axis::Rows => (&sheet.rows, sheet.default_row),
        Axis::Columns => (&sheet.columns, sheet.default_column),
    };
    let intervals = axis_intervals(areas, axis);
    let first_size = sizes
        .get(intervals[0].0 as usize)
        .copied()
        .unwrap_or(default);
    let explicit = intervals
        .iter()
        .map(|&(first, last)| {
            (last as usize + 1)
                .min(sizes.len())
                .saturating_sub(first as usize)
        })
        .sum();
    let work = checked_geometry_work(current_work, explicit)?;
    let uniform = intervals.iter().all(|&(first, last)| {
        let end = (last as usize + 1).min(sizes.len());
        (last < sizes.len() as u32 || first_size == default)
            && sizes
                .get(first as usize..end)
                .unwrap_or_default()
                .iter()
                .all(|&size| size == first_size)
    });
    if !uniform {
        return Ok((Value::Null, work));
    }
    if standard {
        return Ok((Value::Boolean(first_size == default), work));
    }
    let points = first_size as f64 / EMU_PER_POINT as f64;
    Ok((
        Value::Double(match axis {
            Axis::Rows => points,
            Axis::Columns => {
                let characters = column_width_characters(presentation, first_size);
                (characters * 100.).round() / 100.
            }
        }),
        work,
    ))
}

pub(super) fn axis_visibility(
    sheet: &Sheet,
    view: RangeView,
    areas: &[CellRange],
) -> Result<Value, HostError> {
    let axis = whole_axis(view, areas, "Range.Hidden")?;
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

impl WorksheetHost<'_> {
    pub(super) fn geometry_points(
        &mut self,
        sheet: SlideId,
        area: CellRange,
        axis: Axis,
        offset: bool,
    ) -> Result<Value, HostError> {
        let (value, work) =
            measure_axis_points(self.sheet(sheet)?, area, axis, offset, self.geometry_work)?;
        self.geometry_work = work;
        Ok(value)
    }

    pub(super) fn axis_size(
        &mut self,
        worksheet: SlideId,
        areas: &[CellRange],
        axis: Axis,
        standard: bool,
    ) -> Result<Value, HostError> {
        let (value, work) = measure_axis_size(
            self.staged.presentation(),
            self.sheet(worksheet)?,
            areas,
            axis,
            standard,
            self.geometry_work,
        )?;
        self.geometry_work = work;
        Ok(value)
    }

    pub(super) fn set_axis_size(
        &mut self,
        range: &RangeObject,
        axis: Axis,
        value: &Value,
    ) -> Result<(), HostError> {
        self.require_axis_formatting(range.worksheet, axis)?;
        let size = Self::axis_size_input(self.staged.presentation(), axis, value)?;
        let intervals = axis_intervals(&range.areas, axis);
        self.apply_axis_sizes(range.worksheet, axis, size, intervals, false)
    }

    fn axis_size_input(model: &Presentation, axis: Axis, value: &Value) -> Result<Emu, HostError> {
        let units = match value {
            Value::Null => return Err(HostError::new(94, "Invalid use of Null")),
            Value::Empty => Some(0.),
            Value::Boolean(flag) => Some(if *flag { -1. } else { 0. }),
            Value::Text(text) => text.trim().parse().ok(),
            _ => value.worksheet_number(),
        }
        .ok_or_else(|| HostError::new(13, "Range size requires a number"))?;
        let limit = match axis {
            Axis::Rows => 409.,
            Axis::Columns => 255.,
        };
        if !(0. ..=limit).contains(&units) {
            return Err(HostError::new(1004, "Invalid row or column size"));
        }
        let size = match axis {
            Axis::Rows => (units * EMU_PER_POINT as f64).round() as Emu,
            Axis::Columns => column_width_emu(model, units),
        };
        Ok(size)
    }

    fn require_axis_formatting(&self, worksheet: SlideId, axis: Axis) -> Result<(), HostError> {
        let sheet = self.sheet(worksheet)?;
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
                "Worksheet protection restricts changing row or column sizes",
            ));
        }
        Ok(())
    }

    pub(super) fn reset_axis_size(
        &mut self,
        range: &RangeObject,
        axis: Axis,
    ) -> Result<(), HostError> {
        self.require_axis_formatting(range.worksheet, axis)?;
        let sheet = self.sheet(range.worksheet)?;
        let (size, intervals) = Self::standard_intervals(sheet, range, axis);
        self.apply_axis_sizes(range.worksheet, axis, size, intervals, true)
    }

    fn standard_intervals(sheet: &Sheet, range: &RangeObject, axis: Axis) -> (Emu, Vec<(u32, u32)>) {
        let (size, length) = match axis {
            Axis::Rows => (sheet.default_row, sheet.rows.len() as u32),
            Axis::Columns => (sheet.default_column, sheet.columns.len() as u32),
        };
        let intervals = axis_intervals(&range.areas, axis)
            .into_iter()
            .filter(|&(first, _)| first < length)
            .map(|(first, last)| (first, last.min(length - 1)))
            .collect();
        (size, intervals)
    }

    fn plan_axis_sizes(
        &self,
        worksheet: SlideId,
        axis: Axis,
        size: Emu,
        intervals: Vec<(u32, u32)>,
        standard: bool,
    ) -> Result<(Vec<Command>, usize), HostError> {
        if intervals.is_empty() {
            return Ok((Vec::new(), 0));
        }
        let count: usize = intervals
            .iter()
            .map(|&(first, last)| (last - first + 1) as usize)
            .sum();
        if count > super::MAX_CELL_WRITES - self.writes {
            return Err(HostError::new(28, "VBA row or column write limit exceeded"));
        }
        let commands: Vec<_> = intervals
            .into_iter()
            .map(|(first, last)| {
                Command::Sheet(match (standard, axis) {
                    (true, Axis::Rows) => SheetCommand::SetRowHeightFitted {
                        sheet: worksheet,
                        first,
                        last,
                        size,
                    },
                    (true, Axis::Columns) => SheetCommand::SetColumnWidthFitted {
                        sheet: worksheet,
                        first,
                        last,
                        size,
                    },
                    (false, _) => SheetCommand::SetSize {
                        sheet: worksheet,
                        axis,
                        first,
                        last,
                        size,
                    },
                })
            })
            .collect();
        Ok((commands, count))
    }

    fn apply_axis_sizes(
        &mut self,
        worksheet: SlideId,
        axis: Axis,
        size: Emu,
        intervals: Vec<(u32, u32)>,
        standard: bool,
    ) -> Result<(), HostError> {
        if intervals.is_empty() {
            return Ok(());
        }
        let (commands, count) = self.plan_axis_sizes(worksheet, axis, size, intervals, standard)?;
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

    pub(super) fn set_standard_width(
        &mut self,
        sheet: SlideId,
        value: &Value,
    ) -> Result<(), HostError> {
        if self
            .sheet(sheet)?
            .protection
            .as_ref()
            .is_some_and(|protection| !protection.allowed.format_columns)
        {
            return Err(HostError::new(
                1004,
                "Worksheet protection restricts changing column widths",
            ));
        }
        let units = match value {
            Value::Null => return Err(HostError::new(94, "Invalid use of Null")),
            Value::Text(text) => text.trim().parse().ok(),
            Value::Empty => Some(0.),
            Value::Boolean(flag) => Some(if *flag { -1. } else { 0. }),
            _ => value.worksheet_number(),
        }
        .ok_or_else(|| HostError::new(13, "Worksheet.StandardWidth requires a number"))?;
        if !(0. ..=255.).contains(&units) {
            return Err(HostError::new(1004, "Invalid default column width"));
        }
        let width = column_width_emu(self.staged.presentation(), units);
        if width == 0 {
            return Err(HostError::new(1004, "Invalid default column width"));
        }
        self.execute_recalculating(SheetCommand::SetDefaultColumnWidth { sheet, width })
    }

    pub(super) fn set_axis_visibility(
        &mut self,
        range: &RangeObject,
        hidden: bool,
    ) -> Result<(), HostError> {
        let axis = whole_axis(range.view, &range.areas, "Range.Hidden")?;
        self.set_axis_interval_visibility(
            range.worksheet,
            axis,
            axis_intervals(&range.areas, axis),
            hidden,
        )
    }

    fn plan_axis_visibility(
        &self,
        sheet: &Sheet,
        worksheet: SlideId,
        axis: Axis,
        intervals: Vec<(u32, u32)>,
        hidden: bool,
    ) -> Result<(Vec<Command>, usize), HostError> {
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
                    sheet: worksheet,
                    axis,
                    first,
                    last,
                    hidden,
                }));
            }
        }
        Ok((commands, count as usize))
    }

    pub(super) fn added_axis_commands(
        &self, model: &Presentation, sheet: &Sheet, range: &RangeObject, name: &str, value: &Value,
    ) -> Result<(Vec<Command>, usize), HostError> {
        if name == "hidden" {
            let axis = whole_axis(range.view, &range.areas, "Range.Hidden")?;
            return self.plan_axis_visibility(
                sheet, range.worksheet, axis, axis_intervals(&range.areas, axis),
                super::address_flag(Some(value), false)?,
            );
        }
        let axis = match name {
            "rowheight" | "usestandardheight" => Axis::Rows,
            "columnwidth" | "usestandardwidth" => Axis::Columns,
            _ => return Err(HostError::new(438, "Unsupported axis property")),
        };
        if sheet.protection.as_ref().is_some_and(|p| match axis {
            Axis::Rows => !p.allowed.format_rows,
            Axis::Columns => !p.allowed.format_columns,
        }) {
            return Err(HostError::new(1004, "Worksheet protection restricts changing row or column sizes"));
        }
        if matches!(name, "usestandardheight" | "usestandardwidth") {
            if !super::address_flag(Some(value), false)? {
                return Ok((Vec::new(), 0));
            }
            let (size, intervals) = Self::standard_intervals(sheet, range, axis);
            return self.plan_axis_sizes(range.worksheet, axis, size, intervals, true);
        }
        let size = Self::axis_size_input(model, axis, value)?;
        self.plan_axis_sizes(range.worksheet, axis, size, axis_intervals(&range.areas, axis), false)
    }

    pub(super) fn set_axis_interval_visibility(
        &mut self,
        worksheet: SlideId,
        axis: Axis,
        intervals: Vec<(u32, u32)>,
        hidden: bool,
    ) -> Result<(), HostError> {
        let (commands, count) = self.plan_axis_visibility(
            self.sheet(worksheet)?, worksheet, axis, intervals, hidden,
        )?;
        if commands.is_empty() {
            return Ok(());
        }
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
}
