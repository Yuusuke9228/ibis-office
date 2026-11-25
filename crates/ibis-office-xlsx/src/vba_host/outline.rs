// SPDX-License-Identifier: AGPL-3.0-only

use std::collections::BTreeMap;

use ibis_doc_model::{Command, Sheet, SheetCommand};
use ibis_vba::{HostError, Value};

use super::{
    Axis, MAX_CELL_WRITES, RangeObject, WorksheetHost,
    axis_visibility::{axis_intervals, whole_axis},
    range_geometry_argument,
};

const MAX_DEPTH: u8 = 7;

#[derive(Clone, Copy)]
pub(super) enum Change {
    Set(u8),
    Group,
    Ungroup,
}

impl WorksheetHost<'_> {
    pub(super) fn outline_level(&self, range: &RangeObject) -> Result<Value, HostError> {
        let axis = whole_axis(range.view, &range.areas, "Range.OutlineLevel")?;
        let sheet = self.sheet(range.worksheet)?;
        let levels = outline_levels(sheet, axis);
        let intervals = axis_intervals(&range.areas, axis);
        let level = levels.get(&intervals[0].0).copied().unwrap_or_default();
        Ok(
            if intervals
                .into_iter()
                .all(|(first, last)| uniform_level(levels, first, last, level))
            {
                Value::Long(i32::from(level) + 1)
            } else {
                Value::Null
            },
        )
    }

    pub(super) fn set_outline_level(
        &mut self,
        range: &RangeObject,
        value: &Value,
    ) -> Result<(), HostError> {
        let Some(level @ 1..=8) = range_geometry_argument(Some(value))? else {
            return Err(HostError::new(1004, "OutlineLevel must be between 1 and 8"));
        };
        self.change_outline(range, Change::Set(level as u8 - 1))
    }

    pub(super) fn change_outline(
        &mut self,
        range: &RangeObject,
        change: Change,
    ) -> Result<(), HostError> {
        let member = match change {
            Change::Set(_) => "Range.OutlineLevel",
            Change::Group => "Range.Group",
            Change::Ungroup => "Range.Ungroup",
        };
        let axis = whole_axis(range.view, &range.areas, member)?;
        let sheet = self.sheet(range.worksheet)?;
        if sheet.protection.is_some() {
            return Err(HostError::new(
                1004,
                "Worksheet protection restricts the outline",
            ));
        }
        let intervals = axis_intervals(&range.areas, axis);
        let count: usize = intervals
            .iter()
            .map(|&(first, last)| (last - first + 1) as usize)
            .sum();
        if count > MAX_CELL_WRITES - self.writes {
            return Err(HostError::new(28, "VBA row or column write limit exceeded"));
        }
        let levels = outline_levels(sheet, axis);
        let unchanged = match change {
            Change::Set(level) => level,
            Change::Group => MAX_DEPTH,
            Change::Ungroup => 0,
        };
        let sheet = range.worksheet;
        let commands = intervals
            .into_iter()
            .filter(|&(first, last)| !uniform_level(levels, first, last, unchanged))
            .map(|(first, last)| {
                Command::Sheet(match change {
                    Change::Set(level) => SheetCommand::SetOutlineLevel {
                        sheet,
                        axis,
                        first,
                        last,
                        level,
                    },
                    Change::Group => SheetCommand::Group {
                        sheet,
                        axis,
                        first,
                        last,
                    },
                    Change::Ungroup => SheetCommand::Ungroup {
                        sheet,
                        axis,
                        first,
                        last,
                    },
                })
            })
            .collect::<Vec<_>>();
        if commands.is_empty() {
            return if matches!(change, Change::Set(_)) {
                Ok(())
            } else {
                Err(HostError::new(
                    1004,
                    "The selected outline level cannot be changed",
                ))
            };
        }
        self.staged
            .execute(commands.clone())
            .map_err(|error| HostError::new(1004, error.to_string()))?;
        self.commands.extend(commands);
        self.writes += count;
        Ok(())
    }
}

fn outline_levels(sheet: &Sheet, axis: Axis) -> &BTreeMap<u32, u8> {
    match axis {
        Axis::Rows => &sheet.outline_rows,
        Axis::Columns => &sheet.outline_columns,
    }
}

fn uniform_level(levels: &BTreeMap<u32, u8>, first: u32, last: u32, level: u8) -> bool {
    let mut count = 0;
    for (_, &value) in levels.range(first..=last) {
        if value != level {
            return false;
        }
        count += 1;
    }
    level == 0 || count == last - first + 1
}

#[cfg(test)]
mod tests {
    use crate::vba_host::run_workbook_macro;
    use ibis_doc_model::Document;
    use ibis_formats::{Kind, SaveOptions, blank_file, open};

    #[test]
    fn vba_range_outline_persists_depths_without_changing_values_or_visibility() {
        let workbook = open(blank_file(Kind::Workbook).unwrap()).unwrap();
        let mut document = Document::new(workbook.presentation);
        let sheet = document.presentation().slides[0].id;
        let source = r#"
Sub Setup()
    Range("B3").Value2 = 9
End Sub
Sub EditOutline()
    Rows("2:4").Group
    Rows(3).Group
    Debug.Print Rows(2).OutlineLevel, Rows(3).OutlineLevel, IsNull(Rows("2:4").OutlineLevel)
    Rows("2:4").OutlineLevel = 4
    Rows(3).Ungroup
    Columns("B:C").OutlineLevel = 8
    Columns("C:C").Ungroup
    On Error Resume Next
    Rows(1).OutlineLevel = 0
    Debug.Print Err.Number
    Err.Clear
    Range("A1:B2").Group
    Debug.Print Err.Number
End Sub
Sub ReadOutline()
    Debug.Print Rows(1).OutlineLevel, Rows(2).OutlineLevel, Rows(3).OutlineLevel, Rows(4).OutlineLevel
    Debug.Print Columns("B:B").OutlineLevel, Columns("C:C").OutlineLevel, Range("B3").Value2, Rows(3).Hidden
End Sub
"#;
        let run = |doc: &mut Document, sheet, name: &str| {
            run_workbook_macro(doc, sheet, source, name, &[]).unwrap()
        };
        run(&mut document, sheet, "Setup");
        let baseline = document.undo_len();
        assert_eq!(
            run(&mut document, sheet, "EditOutline").immediate_output,
            ["2\t3\tTrue", "1004", "1004"]
        );
        assert_eq!(document.undo_len(), baseline + 1);
        let expected = ["1\t4\t3\t4", "8\t7\t9\tFalse"];
        assert_eq!(
            run(&mut document, sheet, "ReadOutline").immediate_output,
            expected
        );
        let bytes = workbook
            .source
            .save(document.presentation(), SaveOptions::default())
            .unwrap();
        let mut reopened = Document::new(open(bytes).unwrap().presentation);
        let reopened_sheet = reopened.presentation().slides[0].id;
        assert_eq!(
            run(&mut reopened, reopened_sheet, "ReadOutline").immediate_output,
            expected
        );
        assert!(document.undo());
        assert_eq!(
            run(&mut document, sheet, "ReadOutline").immediate_output,
            ["1\t1\t1\t1", "1\t1\t9\tFalse"]
        );
        assert!(document.redo());
        assert_eq!(
            run(&mut document, sheet, "ReadOutline").immediate_output,
            expected
        );
    }
}
