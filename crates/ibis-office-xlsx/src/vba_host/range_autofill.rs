// SPDX-License-Identifier: AGPL-3.0-only

use ibis_doc_model::{CellError, CellInput, CellRange, CellValue, Command, PutCell, SheetCommand};
use ibis_vba::{HostError, Value};

use crate::fill::{FillMode, Filled, Source, fill_positions};

use super::{
    MAX_CELL_TEXT_BYTES, MAX_CELL_WRITES, MAX_RANGE_INSPECT_CELLS, RangeObject, RangeView,
    WorksheetHost, ensure_writable, range_cells, range_count, range_geometry_argument,
};

const FILL_TYPES: &[(&str, i32)] = &[
    ("xlfilldefault", 0),
    ("xlfillcopy", 1),
    ("xlfillseries", 2),
    ("xlfillformats", 3),
    ("xlfillvalues", 4),
    ("xlfilldays", 5),
    ("xlfillweekdays", 6),
    ("xlfillmonths", 7),
    ("xlfillyears", 8),
    ("xllineartrend", 9),
    ("xlgrowthtrend", 10),
    ("xlflashfill", 11),
];

pub(super) fn constant(name: &str) -> Option<i32> {
    FILL_TYPES
        .iter()
        .find_map(|&(candidate, number)| (candidate == name).then_some(number))
}

fn extension(source: CellRange, destination: CellRange) -> Option<(CellRange, bool, bool, bool)> {
    if destination.intersection(source) != Some(source) {
        return None;
    }
    let side = |first, last, destination_first, destination_last| {
        if first == destination_first && last < destination_last {
            Some((last + 1, destination_last, false))
        } else if last == destination_last && first > destination_first {
            Some((destination_first, first - 1, true))
        } else {
            None
        }
    };
    let rows = side(
        source.first_row,
        source.last_row,
        destination.first_row,
        destination.last_row,
    );
    let columns = side(
        source.first_column,
        source.last_column,
        destination.first_column,
        destination.last_column,
    );
    match (rows, columns) {
        (Some((first_row, last_row, backward)), None)
            if source.first_column == destination.first_column
                && source.last_column == destination.last_column =>
        {
            Some((
                CellRange {
                    first_row,
                    last_row,
                    ..destination
                },
                true,
                backward,
                false,
            ))
        }
        (None, Some((first_column, last_column, backward)))
            if source.first_row == destination.first_row
                && source.last_row == destination.last_row =>
        {
            Some((
                CellRange {
                    first_column,
                    last_column,
                    ..destination
                },
                false,
                backward,
                false,
            ))
        }
        (Some((first_row, last_row, _)), Some((first_column, last_column, _))) => Some((
            CellRange {
                first_row,
                last_row,
                first_column,
                last_column,
            },
            source.last_row - source.first_row >= source.last_column - source.first_column,
            false,
            true,
        )),
        _ => None,
    }
}

fn cell_input(cell: Option<&ibis_doc_model::SheetCell>) -> CellInput {
    cell.map_or(CellInput::Clear, |cell| {
        if let Some(formula) = &cell.formula {
            CellInput::Formula(formula.clone())
        } else if cell.value.is_empty() {
            CellInput::Clear
        } else {
            CellInput::Value(cell.value.clone())
        }
    })
}

#[cfg(test)]
mod tests {
    use std::collections::BTreeMap;

    use ibis_doc_model::Document;
    use ibis_formats::{Kind, blank};

    use super::super::{
        WorkbookEventRuntime, WorkbookExecution, WorkbookMacro, run_workbook_macro,
    };

    #[test]
    fn vba_range_autofill_validates_geometry_and_arguments_before_writing() {
        let mut document = Document::new(blank(Kind::Workbook));
        let sheet = document.presentation().slides[0].id;
        let vba = r#"
Sub Verify()
    Range("B2:B3").Value2 = 4
    Range("B4").Value2 = 19
    On Error Resume Next
    Range("B2:B3").AutoFill Range("B1:C4")
    Debug.Print Err.Number
    Err.Clear
    Range("B2:B3").AutoFill Range("B3:B4")
    Debug.Print Err.Number
    Err.Clear
    Range("B2:B3").AutoFill Range("B2:B3,B5")
    Debug.Print Err.Number
    Err.Clear
    Range("B2:B3").AutoFill Type:=xlFillCopy
    Debug.Print Err.Number
    Err.Clear
    Range("B2:B3").AutoFill Range("B2:B4"), Type:=99
    Debug.Print Err.Number, Range("B4").Value2
End Sub
"#;
        let output = run_workbook_macro(&mut document, sheet, vba, "Verify", &[]).unwrap();
        assert_eq!(
            output.immediate_output,
            ["1004", "1004", "1004", "449", "1004\t19"]
        );
    }

    #[test]
    fn vba_range_autofill_fills_series_formulas_and_formats_and_delivers_change_events() {
        let mut document = Document::new(blank(Kind::Workbook));
        let sheet = document.presentation().slides[0].id;
        let vba = r#"
Option Explicit
Sub Seed()
    Range("A3").Value2 = 2
    Range("A4").Value2 = 4
    Range("A3:A4").NumberFormat = "0.0"
    Range("B1").Formula = "=A1+1"
    Range("C1:D1").NumberFormat = "0.00"
    Range("F1").NumberFormat = "0.00"
    Range("F2").Formula = "=2+3"
    Range("G1").Value2 = "Jan"
    Range("H1").Value2 = 2
    Range("H2").Value2 = 4
    Range("I1").Value2 = 9
    Range("J1").Value2 = CDbl(DateSerial(2024, 1, 31))
    Range("J1").NumberFormat = "yyyy-mm-dd"
    Range("K1").Value2 = "Monday"
    Range("L1").Value2 = 0
    Range("L2").Value2 = -1
End Sub
Sub Verify()
    Dim outcome As Variant
    outcome = Range("A3:A4").AutoFill(Type:=xlFillDefault, Destination:=Range("A1:A4"))
    Debug.Print VarType(outcome), outcome, Range("A1").Value2, Range("A2").Value2, Range("A1").NumberFormat
    Range("B1").AutoFill Destination:=Range("B1:D1"), Type:=xlFillValues
    Debug.Print Range("D1").Formula, Range("D1").NumberFormat
    Range("F1").AutoFill Destination:=Range("F1:F2"), Type:=xlFillFormats
    Debug.Print Range("F2").Formula, Range("F2").NumberFormat
    Range("G1").AutoFill Destination:=Range("G1:G3"), Type:=xlFillSeries
    Debug.Print Range("G3").Value2
    Range("H1:H2").AutoFill Range("H1:H5"), xlGrowthTrend
    Debug.Print Range("H3").Value2, Range("H5").Value2
    Range("I1").AutoFill Range("I1:I3"), xlFillSeries
    Debug.Print Range("I3").Value2
    Range("H1:H2").AutoFill Range("H1:H5"), xlFillDays
    Debug.Print Range("H3").Value2, Range("H5").Value2
    Range("J1").AutoFill Range("J1:J3"), xlFillMonths
    Debug.Print Range("J2").Value2 = CDbl(DateSerial(2024, 2, 29)), Range("J3").Value2 = CDbl(DateSerial(2024, 3, 31)), Range("J3").NumberFormat
    Range("K1").AutoFill Range("K1:K6"), xlFillWeekdays
    Debug.Print Range("K2").Value2, Range("K5").Value2, Range("K6").Value2
    Range("L1:L2").AutoFill Range("L1:L5"), xlGrowthTrend
    Debug.Print Range("L3").Value2
End Sub
Sub ReadBack()
    Debug.Print IsEmpty(Range("A1").Value2), IsEmpty(Range("G3").Value2), Range("F2").NumberFormat
End Sub
"#;
        run_workbook_macro(&mut document, sheet, vba, "Seed", &[]).unwrap();
        let baseline = document.undo_len();
        let mut runner = WorkbookMacro::load(vba).unwrap();
        let mut handlers = BTreeMap::from([(
            sheet,
            WorkbookMacro::load(
                "Sub Worksheet_Change(ByVal Target As Range)\nDebug.Print Target.Address\nEnd Sub",
            )
            .unwrap(),
        )]);
        let output = WorkbookEventRuntime::default()
            .dispatch(
                &mut document,
                sheet,
                WorkbookExecution::Procedure {
                    runner: &mut runner,
                    procedure: "Verify",
                    form: None,
                    arguments: &mut [],
                },
                &mut handlers,
                None,
                &mut true,
            )
            .unwrap();
        assert_eq!(
            output.immediate_output,
            [
                "$A$1:$A$2",
                "11\tTrue\t-2\t0\t0.0",
                "$C$1:$D$1",
                "=C1+1\t0.00",
                "$F$2",
                "=2+3\t0.00",
                "$G$2:$G$3",
                "Mar",
                "$H$3:$H$5",
                "8\t32",
                "$I$2:$I$3",
                "11",
                "$H$3:$H$5",
                "2\t2",
                "$J$2:$J$3",
                "True\tTrue\tyyyy-mm-dd",
                "$K$2:$K$6",
                "Tuesday\tFriday\tMonday",
                "$L$3:$L$5",
                "0",
            ]
        );
        assert_eq!(document.undo_len(), baseline + 1);
        assert!(document.undo());
        let after = run_workbook_macro(&mut document, sheet, vba, "ReadBack", &[]).unwrap();
        assert_eq!(after.immediate_output, ["True\tTrue\tGeneral"]);
    }

    #[test]
    fn vba_range_autofill_diagonal_writes_the_corner_only_and_shifts_both_formula_axes() {
        let mut document = Document::new(blank(Kind::Workbook));
        let sheet = document.presentation().slides[0].id;
        let vba = r#"
Sub Seed()
    Range("B4").Value2 = 5
    Range("B5").Value2 = 10
    Range("B6:B9").Value2 = 777
    Range("C4:D9").Value2 = 999
    Range("G4").Value2 = 2
    Range("H4").Value2 = 4
    Range("G5").Value2 = 5
    Range("H5").Value2 = 10
    Range("E2:H3").Value2 = 999
    Range("E4:F5").Value2 = 999
    Range("G10").Formula2 = "=O10"
End Sub
Sub Verify()
    Range("B4:B5").AutoFill Range("B4:D9")
    Debug.Print Range("B6").Value2, Range("C4").Value2, Range("C6").Value2, Range("C9").Value2, Range("D6").Value2, Range("D9").Value2
    Range("G4:H5").AutoFill Range("E2:H5")
    Debug.Print Range("E2").Value2, Range("F2").Value2, Range("E3").Value2, Range("F3").Value2, Range("G2").Value2, Range("F4").Value2
    Range("G10").AutoFill Range("G10:I11")
    Debug.Print Range("H11").Formula2, Range("I11").Formula2
End Sub
"#;
        run_workbook_macro(&mut document, sheet, vba, "Seed", &[]).unwrap();
        let mut runner = WorkbookMacro::load(vba).unwrap();
        let mut handlers = BTreeMap::from([(
            sheet,
            WorkbookMacro::load(
                "Sub Worksheet_Change(ByVal Target As Range)\nDebug.Print Target.Address\nEnd Sub",
            )
            .unwrap(),
        )]);
        let output = WorkbookEventRuntime::default()
            .dispatch(
                &mut document,
                sheet,
                WorkbookExecution::Procedure {
                    runner: &mut runner,
                    procedure: "Verify",
                    form: None,
                    arguments: &mut [],
                },
                &mut handlers,
                None,
                &mut true,
            )
            .unwrap();
        assert_eq!(
            output.immediate_output,
            [
                "$C$6:$D$9",
                "777\t999\t5\t20\t15\t30",
                "$E$2:$F$3",
                "2\t4\t5\t10\t999\t999",
                "$H$11:$I$11",
                "=P11\t=Q11",
            ]
        );
    }
}

impl WorksheetHost<'_> {
    pub(super) fn autofill_range(
        &mut self,
        source: &RangeObject,
        arguments: &[Value],
    ) -> Result<Option<Value>, HostError> {
        let destination = match arguments {
            [] | [Value::Missing, ..] => {
                return Err(HostError::new(449, "Range.AutoFill requires Destination"));
            }
            [Value::Object(destination)] | [Value::Object(destination), _] => {
                self.range(*destination)?
            }
            [_] | [_, _] => {
                return Err(HostError::new(
                    13,
                    "Range.AutoFill requires a destination Range",
                ));
            }
            _ => {
                return Err(HostError::new(
                    450,
                    "Range.AutoFill takes at most two arguments",
                ));
            }
        };
        let mode = match range_geometry_argument(arguments.get(1))?.unwrap_or(0) {
            0 | 9 => FillMode::Series,
            1 => FillMode::Copy,
            2 => FillMode::Increment,
            3 => FillMode::FormatsOnly,
            4 => FillMode::WithoutFormats,
            5 => FillMode::Days,
            6 => FillMode::Weekdays,
            7 => FillMode::Months,
            8 => FillMode::Years,
            10 => FillMode::Growth,
            11 => return Err(HostError::new(1004, "Flash Fill is unsupported")),
            _ => return Err(HostError::new(1004, "Invalid AutoFill type")),
        };
        let ([source_area], [destination_area]) =
            (source.areas.as_ref(), destination.areas.as_ref())
        else {
            return Err(HostError::new(
                1004,
                "Range.AutoFill requires contiguous ranges",
            ));
        };
        if destination.view == RangeView::Areas || source.worksheet != destination.worksheet {
            return Err(HostError::new(
                1004,
                "Range.AutoFill requires ranges in the same worksheet",
            ));
        }
        let (filled, vertical, backward, diagonal) = extension(*source_area, *destination_area)
            .ok_or_else(|| {
                HostError::new(
                    1004,
                    "Destination must extend at least one side of the source",
                )
            })?;
        let count = range_count(filled);
        if count > (MAX_CELL_WRITES - self.writes) as u64
            || range_count(*source_area) > MAX_RANGE_INSPECT_CELLS
        {
            return Err(HostError::new(28, "VBA AutoFill range limit exceeded"));
        }
        let worksheet = source.worksheet;
        let sheet = self.sheet(worksheet)?;
        if sheet.pivots.iter().any(|pivot| {
            filled.intersection(pivot.location).is_some()
                || crate::pivot_protect::page_block(pivot)
                    .is_some_and(|page| page.intersection(filled).is_some())
        }) {
            return Err(HostError::new(1004, "AutoFill would change a PivotTable"));
        }
        for (row, column) in range_cells(&[filled]) {
            ensure_writable(sheet, row, column)?;
        }
        let (lanes, sources, target_lanes, targets) = if vertical {
            (
                source_area.first_column..=source_area.last_column,
                source_area.first_row..=source_area.last_row,
                filled.first_column..=filled.last_column,
                filled.first_row..=filled.last_row,
            )
        } else {
            (
                source_area.first_row..=source_area.last_row,
                source_area.first_column..=source_area.last_column,
                filled.first_row..=filled.last_row,
                filled.first_column..=filled.last_column,
            )
        };
        let position = |lane, along| {
            if vertical {
                (along, lane)
            } else {
                (lane, along)
            }
        };
        let mut cells = Vec::with_capacity(count as usize);
        let mut text_bytes = 0;
        let mut source_bytes = 0;
        let lane_count = lanes.size_hint().0;
        let seed_length = sources.size_hint().0;
        if seed_length * target_lanes.size_hint().0 > MAX_RANGE_INSPECT_CELLS as usize {
            return Err(HostError::new(28, "VBA AutoFill range limit exceeded"));
        }
        for (lane_index, target_lane) in target_lanes.enumerate() {
            let source_lane = *lanes.start() + (lane_index % lane_count) as u32;
            let mut values = Vec::new();
            let mut styles = Vec::new();
            for along in sources.clone() {
                let (row, column) = position(source_lane, along);
                let cell = sheet.cell(row, column);
                let style = cell.and_then(|cell| sheet.styles.get(cell.style as usize));
                let value = cell.filter(|_| {
                    !crate::clipboard::is_spill_ghost_within(sheet, *source_area, row, column)
                });
                source_bytes += value.map_or(0, |cell| {
                    cell.formula.as_ref().map_or_else(
                        || {
                            if let CellValue::Text(text) = &cell.value {
                                text.len()
                            } else {
                                0
                            }
                        },
                        String::len,
                    )
                });
                if source_bytes > MAX_CELL_TEXT_BYTES {
                    return Err(HostError::new(
                        14,
                        "VBA AutoFill source text budget exceeded",
                    ));
                }
                styles.push(style);
                values.push(Source {
                    value: value.map_or(CellValue::Empty, |cell| cell.value.clone()),
                    formula: value.and_then(|cell| cell.formula.clone()),
                    date: style.is_some_and(|style| {
                        ibis_calc::numfmt::is_date_format(&style.number_format)
                    }),
                });
            }
            let series_mode = if matches!(
                mode,
                FillMode::Days | FillMode::Weekdays | FillMode::Months | FillMode::Years
            ) && !values
                .iter()
                .any(|source| source.date || matches!(source.value, CellValue::Text(_)))
            {
                FillMode::Copy
            } else {
                mode
            };
            // With two extended axes Excel fills only the outside corner.
            // The first source-sized block starts with the original data.
            let start = if diagonal {
                (lane_index / lane_count * seed_length) as i64
            } else if backward {
                -1
            } else {
                seed_length as i64
            };
            let series = fill_positions(
                &values,
                start,
                targets.size_hint().0,
                backward,
                series_mode,
                sheet.book_context.date1904,
            );
            for (offset, (value, style_index)) in series.into_iter().enumerate() {
                let along = if backward {
                    *targets.end() - offset as u32
                } else {
                    *targets.start() + offset as u32
                };
                let (row, column) = position(target_lane, along);
                let input = if mode == FillMode::FormatsOnly {
                    cell_input(sheet.cell(row, column))
                } else {
                    match value {
                        Filled::Value(CellValue::Number(value)) if !value.is_finite() => {
                            CellInput::Value(CellValue::Error(CellError::Num))
                        }
                        Filled::Value(value) => CellInput::Value(value),
                        Filled::Clear => CellInput::Clear,
                        Filled::Formula { source, .. } => {
                            let (source_row, source_column) =
                                position(source_lane, *sources.start() + style_index as u32);
                            let dr = i64::from(row) - i64::from(source_row);
                            let dc = i64::from(column) - i64::from(source_column);
                            CellInput::Formula(ibis_calc::formula::shift(&source, dr, dc))
                        }
                    }
                };
                text_bytes += match &input {
                    CellInput::Value(CellValue::Text(text)) | CellInput::Formula(text) => {
                        text.len()
                    }
                    _ => 0,
                };
                if text_bytes > MAX_CELL_TEXT_BYTES - self.text_bytes {
                    return Err(HostError::new(14, "VBA cell text budget exceeded"));
                }
                let style = (mode != FillMode::WithoutFormats)
                    .then(|| styles[style_index].cloned().unwrap_or_default());
                cells.push(PutCell {
                    row,
                    column,
                    input,
                    style,
                });
            }
        }
        let commands = vec![Command::Sheet(SheetCommand::PasteCells {
            sheet: worksheet,
            cells,
        })];
        self.apply_cell_edits(worksheet, Some(&[filled]), Vec::new(), text_bytes, commands)?;
        self.writes += count as usize;
        Ok(Some(Value::Boolean(true)))
    }
}
