// SPDX-License-Identifier: AGPL-3.0-only

use std::collections::BTreeMap;

use ibis_doc_model::{Command, Sheet, SheetCommand, SlideId};
use ibis_vba::{HostError, ObjectHandle, Value};

use super::{
    APPLICATION_OBJECT, Axis, MAX_CELL_WRITES, RangeObject, RangeView, WORKSHEET_HANDLE_MASK,
    WorksheetHost, XL_CREATOR_CODE,
    axis_visibility::{axis_intervals, index_is_hidden, whole_axis},
    range_geometry_argument,
};

const MAX_DEPTH: u8 = 7;
const BASE: u64 = (1 << 43) + (1 << 32);

#[derive(Clone, Copy)]
pub(super) enum Change {
    Set(u8),
    Group,
    Ungroup,
}

impl WorksheetHost<'_> {
    pub(super) fn worksheet_outline(&mut self, sheet: SlideId) -> Value {
        let index = self.worksheet_object(sheet).0 ^ WORKSHEET_HANDLE_MASK;
        Value::Object(ObjectHandle(BASE | index))
    }

    pub(super) fn outline_worksheet(&self, object: ObjectHandle) -> Option<SlideId> {
        let index = object
            .0
            .checked_sub(BASE)
            .filter(|&index| u32::try_from(index).is_ok())?;
        self.bound_worksheet(ObjectHandle(WORKSHEET_HANDLE_MASK | index))
    }

    pub(super) fn outline_member(
        &mut self,
        worksheet: SlideId,
        name: &str,
        args: &[Value],
    ) -> Result<Option<Value>, HostError> {
        match (name, args) {
            ("application", []) => Ok(Some(Value::Object(APPLICATION_OBJECT))),
            ("creator", []) => Ok(Some(Value::Long(XL_CREATOR_CODE))),
            ("parent", []) => Ok(Some(Value::Object(self.worksheet_object(worksheet)))),
            ("showlevels", args) => self.show_outline_levels(worksheet, args).map(Some),
            _ => Ok(None),
        }
    }

    fn show_outline_levels(
        &mut self,
        worksheet: SlideId,
        args: &[Value],
    ) -> Result<Value, HostError> {
        if args.len() > 2 {
            return Err(HostError::new(
                450,
                "Outline.ShowLevels takes at most two arguments",
            ));
        }
        if args.iter().all(|argument| *argument == Value::Missing) {
            return Err(HostError::new(
                1004,
                "Outline.ShowLevels requires RowLevels or ColumnLevels",
            ));
        }
        let sheet = self.sheet(worksheet)?;
        if sheet.protection.is_some() {
            return Err(HostError::new(
                1004,
                "Worksheet protection restricts the outline",
            ));
        }
        let mut commands = Vec::new();
        let mut affected = 0;
        for (axis, argument) in [Axis::Rows, Axis::Columns].into_iter().zip(args) {
            let level = range_geometry_argument(Some(argument))?.unwrap_or(0);
            if level < 0 {
                return Err(HostError::new(1004, "Outline levels cannot be negative"));
            }
            if level == 0 {
                continue;
            }
            let sizes = match axis {
                Axis::Rows => &sheet.rows,
                Axis::Columns => &sheet.columns,
            };
            for hide in [true, false] {
                let changed = outline_levels(sheet, axis)
                    .iter()
                    .filter_map(|(&index, &depth)| {
                        if depth == 0 || (i64::from(depth) >= level) != hide {
                            return None;
                        }
                        let hidden = sizes.get(index as usize) == Some(&0);
                        (hidden != hide
                            && (axis != Axis::Rows
                                || hide
                                || !sheet.filtered_rows.contains(&index)))
                        .then_some(index)
                    });
                for (first, last) in consecutive_spans(changed) {
                    affected += (last - first + 1) as usize;
                    commands.push(Command::Sheet(SheetCommand::SetHidden {
                        sheet: worksheet,
                        axis,
                        first,
                        last,
                        hidden: hide,
                    }));
                }
            }
        }
        if affected > MAX_CELL_WRITES - self.writes {
            return Err(HostError::new(28, "VBA row or column write limit exceeded"));
        }
        if commands.is_empty() {
            return Ok(Value::Empty);
        }
        let (result, calculated) =
            ibis_doc_model::sheet_command::observe_sheet_calculations(|| {
                self.staged.execute(commands.clone())
            });
        result.map_err(|error| HostError::new(1004, error.to_string()))?;
        self.commands.extend(commands);
        self.writes += affected;
        for sheet in calculated {
            self.queue_calculation(sheet)?;
        }
        Ok(Value::Empty)
    }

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

    pub(super) fn outline_detail(
        &mut self,
        range: &RangeObject,
        show: Option<bool>,
    ) -> Result<Value, HostError> {
        let [area] = range.areas.as_ref() else {
            return Err(HostError::new(
                1004,
                "ShowDetail requires a single summary row or column",
            ));
        };
        let sheet = self.sheet(range.worksheet)?;
        if sheet.pivots.iter().any(|pivot| {
            let location = pivot.location;
            location.first_row <= area.last_row
                && area.first_row <= location.last_row
                && location.first_column <= area.last_column
                && area.first_column <= location.last_column
        }) && area.first_row == area.last_row
            && area.first_column == area.last_column
        {
            return Err(HostError::new(1004, "PivotTable ShowDetail is unavailable"));
        }
        let detail = [Axis::Rows, Axis::Columns].into_iter().find_map(|axis| {
            let (summary, last, after) = match axis {
                Axis::Rows if range.view != RangeView::Columns => {
                    (area.first_row, area.last_row, sheet.outline_summary_below)
                }
                Axis::Columns if range.view != RangeView::Rows => (
                    area.first_column,
                    area.last_column,
                    sheet.outline_summary_right,
                ),
                _ => return None,
            };
            if summary != last {
                return None;
            }
            outline_children(outline_levels(sheet, axis), summary, after)
                .map(|(first, last)| (axis, first, last))
        });
        let Some((axis, first, last)) = detail else {
            return Err(HostError::new(
                1004,
                "ShowDetail requires a single summary row or column",
            ));
        };
        if let Some(show) = show {
            self.set_axis_interval_visibility(range.worksheet, axis, vec![(first, last)], !show)?;
            Ok(Value::Empty)
        } else {
            Ok(Value::Boolean(
                !(first..=last).any(|index| index_is_hidden(sheet, axis, index)),
            ))
        }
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

fn outline_children(
    levels: &BTreeMap<u32, u8>,
    summary: u32,
    summary_after: bool,
) -> Option<(u32, u32)> {
    let depth = levels.get(&summary).copied().unwrap_or(0);
    let step = |index: u32| {
        if summary_after {
            index.checked_sub(1)
        } else {
            index.checked_add(1)
        }
    };
    let first = step(summary)?;
    if levels.get(&first).copied().unwrap_or(0) <= depth {
        return None;
    }
    let mut last = first;
    while let Some(next) = step(last).filter(|next| levels.get(next).copied().unwrap_or(0) > depth)
    {
        last = next;
    }
    Some((first.min(last), first.max(last)))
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

    #[test]
    fn vba_show_detail_reopens_nested_and_reverse_outline_ranges() {
        let mut package = ibis_ooxml::Package::open(blank_file(Kind::Workbook).unwrap()).unwrap();
        let part = package.xml_mut("xl/worksheets/sheet1.xml").unwrap();
        let root = part.root_element().unwrap();
        let properties = part.child(root, "sheetPr").unwrap_or_else(|| {
            let data = part.child(root, "sheetData").unwrap();
            let properties = part.append_element(root, "sheetPr");
            part.insert_before(data, properties);
            properties
        });
        let outline = part.append_element(properties, "outlinePr");
        part.set_attr(outline, "summaryBelow", "0");
        part.set_attr(outline, "summaryRight", "0");
        let opened = open(package.save(Default::default()).unwrap()).unwrap();
        let mut document = Document::new(opened.presentation);
        let source = r#"
Sub Setup()
    Rows("2:4").Group
    Rows("3:4").Group
    Columns("B:C").Group
    Rows(6).Hidden = True
    Range("A2:C2").ShowDetail = False
    Range("A10:A12").ShowDetail = False
End Sub
Sub InspectDetail()
    Debug.Print Rows(1).ShowDetail, Rows(2).ShowDetail, Columns(1).ShowDetail
    Debug.Print Rows(3).Hidden, Rows(4).Hidden, Rows(6).Hidden, Columns(2).Hidden
End Sub
Sub ExpandDetail()
    Range("B1:D1").ShowDetail = True
    Columns(1).ShowDetail = True
End Sub
Sub RejectDetail()
    On Error Resume Next
    Rows(6).ShowDetail = False
    Debug.Print Err.Number
    Err.Clear
    Rows("1:2").ShowDetail = True
    Debug.Print Err.Number
End Sub
"#;
        let run = |document: &mut Document, procedure| {
            let sheet = document.presentation().slides[0].id;
            run_workbook_macro(document, sheet, source, procedure, &[])
                .unwrap()
                .immediate_output
        };
        run(&mut document, "Setup");
        let collapsed = ["False\tFalse\tFalse", "True\tTrue\tTrue\tTrue"];
        assert_eq!(run(&mut document, "InspectDetail"), collapsed);
        assert_eq!(run(&mut document, "RejectDetail"), ["1004", "1004"]);
        let bytes = opened
            .source
            .save(document.presentation(), SaveOptions::default())
            .unwrap();
        let mut reopened = Document::new(open(bytes).unwrap().presentation);
        assert_eq!(run(&mut reopened, "InspectDetail"), collapsed);
        run(&mut reopened, "ExpandDetail");
        assert_eq!(
            run(&mut reopened, "InspectDetail"),
            ["True\tTrue\tTrue", "False\tFalse\tTrue\tFalse"]
        );
        assert!(reopened.undo());
        assert_eq!(run(&mut reopened, "InspectDetail"), collapsed);
    }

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
    fn vba_outline_show_levels_controls_both_axes_without_hiding_ungrouped_cells() {
        let mut document =
            ibis_doc_model::Document::new(ibis_formats::blank(ibis_formats::Kind::Workbook));
        let sheet = document.presentation().slides[0].id;
        let source = r#"Sub Exercise()
    Dim layout As Outline
    Set layout = ActiveSheet.Outline
    Rows("2:4").Group
    Rows("3:3").Group
    Columns("B:C").Group
    layout.ShowLevels ColumnLevels:=1, RowLevels:=2
    Debug.Print layout.Parent Is ActiveSheet, Rows(2).Hidden, Rows(3).Hidden, Rows(4).Hidden, Rows(5).Hidden
    Debug.Print Columns(1).Hidden, Columns(2).Hidden, Columns(3).Hidden
    layout.ShowLevels RowLevels:=20
    Debug.Print Rows(3).Hidden, Columns(2).Hidden
    layout.ShowLevels ColumnLevels:=2
    Debug.Print Columns(2).Hidden
    On Error Resume Next
    layout.ShowLevels RowLevels:=-1
    Debug.Print Err.Number
End Sub"#;
        let result =
            super::super::run_workbook_macro(&mut document, sheet, source, "Exercise", &[])
                .unwrap();
        assert_eq!(
            result.immediate_output,
            [
                "True\tFalse\tTrue\tFalse\tFalse",
                "False\tTrue\tTrue",
                "False\tTrue",
                "False",
                "1004",
            ]
        );
    }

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
