// SPDX-License-Identifier: AGPL-3.0-only

use std::collections::BTreeMap;

use ibis_doc_model::{Command, Sheet, SheetCommand, SlideId};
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

    pub(super) fn clear_outline(&mut self, worksheet: SlideId) -> Result<Value, HostError> {
        let sheet = self.sheet(worksheet)?;
        if sheet.protection.is_some() {
            return Err(HostError::new(
                1004,
                "Worksheet protection restricts the outline",
            ));
        }

        // Excel clears the worksheet outline even when the receiver is one cell.
        let count = sheet.outline_rows.len() + sheet.outline_columns.len();
        if count > MAX_CELL_WRITES - self.writes {
            return Err(HostError::new(28, "VBA row or column write limit exceeded"));
        }
        if count == 0 {
            return Ok(Value::Boolean(true));
        }

        let mut commands = Vec::new();
        for axis in [Axis::Rows, Axis::Columns] {
            let grouped = outline_levels(sheet, axis)
                .iter()
                .filter_map(|(&index, &level)| (level != 0).then_some(index));
            let hidden = grouped.clone().filter(|&index| match axis {
                Axis::Rows => sheet.is_row_hidden(index),
                Axis::Columns => sheet.is_col_hidden(index),
            });
            commands.extend(consecutive_spans(grouped).into_iter().map(|(first, last)| {
                Command::Sheet(SheetCommand::SetOutlineLevel {
                    sheet: worksheet,
                    axis,
                    first,
                    last,
                    level: 0,
                })
            }));
            commands.extend(consecutive_spans(hidden).into_iter().map(|(first, last)| {
                Command::Sheet(SheetCommand::SetHidden {
                    sheet: worksheet,
                    axis,
                    first,
                    last,
                    hidden: false,
                })
            }));
        }
        if !commands.is_empty() {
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
        }
        Ok(Value::Boolean(true))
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

fn consecutive_spans(indices: impl Iterator<Item = u32>) -> Vec<(u32, u32)> {
    let mut spans: Vec<(u32, u32)> = Vec::new();
    for index in indices {
        if let Some((_, last)) = spans.last_mut().filter(|(_, last)| *last + 1 == index) {
            *last = index;
        } else {
            spans.push((index, index));
        }
    }
    spans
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

    const CLEAR_OUTLINE_PROBE: &str = r#"
Sub ProbeClearOutline()
    Rows("2:4").Group
    Rows(3).Group
    Columns("B:D").Group
    Columns("C:C").Group
    Rows("8:10").Group
    Columns("H:J").Group
    Rows(9).Hidden = True
    Rows(15).Hidden = True
    Rows(3).Hidden = True
    Columns("C:C").Hidden = True
    Range("C3").Value2 = 9
    Dim result As Variant
    result = Range("C3").ClearOutline
    Range("X1").Value2 = TypeName(result)
    Range("X2").Value2 = Rows(2).OutlineLevel
    Range("X3").Value2 = Rows(3).OutlineLevel
    Range("X4").Value2 = Rows(4).OutlineLevel
    Range("X5").Value2 = Columns("B:B").OutlineLevel
    Range("X6").Value2 = Columns("C:C").OutlineLevel
    Range("X7").Value2 = Columns("D:D").OutlineLevel
    Range("X8").Value2 = Rows(3).Hidden
    Range("X9").Value2 = Columns("C:C").Hidden
    Range("X10").Value2 = Range("C3").Value2
    Range("X15").Value2 = Rows(9).OutlineLevel
    Range("X16").Value2 = Columns("I:I").OutlineLevel
    Range("X17").Value2 = Rows(9).Hidden
    Range("X18").Value2 = Rows(15).Hidden
    Rows("2:4").Group
    Columns("B:D").Group
    Rows(2).ClearOutline
    Range("X11").Value2 = Rows(2).OutlineLevel
    Range("X12").Value2 = Columns("B:B").OutlineLevel
    Columns("D:D").ClearOutline
    Range("X13").Value2 = Columns("D:D").OutlineLevel
    Range("X14").Value2 = Rows(4).OutlineLevel
    Range("X19").Value2 = result
End Sub
"#;

    #[test]
    fn vba_range_clear_outline_matches_excel() {
        let workbook = open(blank_file(Kind::Workbook).unwrap()).unwrap();
        if let Some(path) = std::env::var_os("IBIS_VBA_CLEAR_OUTLINE_PROBE_PATH") {
            let source = format!(
                "{CLEAR_OUTLINE_PROBE}\nSub Auto_Open()\n    ProbeClearOutline\n    ThisWorkbook.Save\nEnd Sub"
            );
            crate::vba_inspector::save_new_project_copy(
                &workbook.source,
                &workbook.presentation,
                &source,
                std::path::Path::new(&path),
            )
            .unwrap();
        }
        let mut document = Document::new(workbook.presentation);
        let worksheet = document.presentation().slides[0].id;
        run_workbook_macro(
            &mut document,
            worksheet,
            CLEAR_OUTLINE_PROBE,
            "ProbeClearOutline",
            &[],
        )
        .unwrap();
        let sheet = ibis_doc_model::sheet_calc::sheet_of_slide(
            document.presentation().slide(worksheet).unwrap(),
        )
        .unwrap();
        use ibis_doc_model::CellValue;
        let cell = |sheet: &ibis_doc_model::Sheet, row| sheet.cell(row, 23).unwrap().value.clone();
        assert_eq!(cell(sheet, 0), CellValue::Text("Boolean".into()));
        for row in [1, 2, 3, 4, 5, 6, 10, 11, 12, 13, 14, 15] {
            assert_eq!(cell(sheet, row), CellValue::Number(1.));
        }
        for row in [7, 8, 16] {
            assert_eq!(cell(sheet, row), CellValue::Bool(false));
        }
        assert_eq!(cell(sheet, 9), CellValue::Number(9.));
        assert_eq!(cell(sheet, 17), CellValue::Bool(true));
        assert_eq!(cell(sheet, 18), CellValue::Bool(true));

        if let Some(path) = std::env::var_os("IBIS_VBA_CLEAR_OUTLINE_EXCEL_RESULT") {
            let native = open(std::fs::read(path).unwrap()).unwrap();
            let native_sheet =
                ibis_doc_model::sheet_calc::sheet_of_slide(&native.presentation.slides[0]).unwrap();
            for row in 0..19 {
                assert_eq!(
                    cell(sheet, row),
                    cell(native_sheet, row),
                    "Excel X{}",
                    row + 1
                );
            }
        }
        assert_eq!(document.undo_len(), 1);
        assert!(document.undo());
        assert!(document.redo());
    }

    #[test]
    fn vba_clear_outline_validates_arguments_and_protection() {
        let workbook = open(blank_file(Kind::Workbook).unwrap()).unwrap();
        let mut document = Document::new(workbook.presentation);
        let worksheet = document.presentation().slides[0].id;
        let source = r#"
Sub ClearEmpty()
    Debug.Print Range("A1").ClearOutline
    On Error Resume Next
    Range("A1").ClearOutline 1
    Debug.Print Err.Number
End Sub
Sub ClearProtected()
    Rows(2).Group
    ActiveSheet.Protect
    On Error Resume Next
    Range("A1").ClearOutline
    Debug.Print Err.Number, Rows(2).OutlineLevel
End Sub
"#;
        let empty =
            run_workbook_macro(&mut document, worksheet, source, "ClearEmpty", &[]).unwrap();
        assert_eq!(empty.immediate_output, ["True", "450"]);
        assert_eq!(document.undo_len(), 0);
        let protected =
            run_workbook_macro(&mut document, worksheet, source, "ClearProtected", &[]).unwrap();
        assert_eq!(protected.immediate_output, ["1004\t2"]);
    }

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
