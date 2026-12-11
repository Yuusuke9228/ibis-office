// SPDX-License-Identifier: AGPL-3.0-only

use ibis_doc_model::{
    CellRange, Command, ConsolidateFunction, SheetCommand, SlideId, sheet::SubtotalParams,
    sheet_command::subtotal_summary_rows,
};
use ibis_vba::{HostError, Value};

use super::{
    MAX_CELL_WRITES, MAX_RANGE_INSPECT_CELLS, MAX_ROW, WorksheetHost, address_flag,
    range_consolidate::function_from_code, range_count, range_geometry_argument,
};

pub(super) const PARAMETERS: &[&str] = &[
    "groupby",
    "function",
    "totallist",
    "replace",
    "pagebreaks",
    "summarybelowdata",
];

impl WorksheetHost<'_> {
    pub(super) fn range_subtotal(
        &mut self,
        worksheet: SlideId,
        areas: &[CellRange],
        remove: bool,
        args: &[Value],
    ) -> Result<Value, HostError> {
        let [area] = areas else {
            return Err(HostError::new(
                1004,
                "Subtotal requires one contiguous range",
            ));
        };
        let sheet = self.sheet(worksheet)?;
        if sheet.protection.is_some() {
            return Err(HostError::new(
                1004,
                "Subtotal requires an unprotected worksheet",
            ));
        }
        let range = if range_count(*area) == 1 {
            sheet.current_region(area.first_row, area.first_column)
        } else {
            *area
        };
        if range_count(range) > MAX_RANGE_INSPECT_CELLS {
            return Err(limit());
        }
        if sheet
            .tables
            .iter()
            .any(|table| table.range.intersection(range).is_some())
        {
            return Err(HostError::new(
                1004,
                "Subtotal cannot modify a worksheet table",
            ));
        }
        let summaries = subtotal_summary_rows(sheet, range);
        let existing = summaries.len() as u32;
        let (inserted, command) = if remove {
            if !args.is_empty() {
                return Err(HostError::new(450, "RemoveSubtotal takes no arguments"));
            }
            if existing == 0 {
                return Ok(Value::Empty);
            }
            (
                0,
                SheetCommand::RemoveSubtotal {
                    sheet: worksheet,
                    range,
                },
            )
        } else {
            let params = subtotal_parameters(range, args)?;
            if existing > 0 && !params.replace_existing {
                return Err(HostError::new(
                    1004,
                    "Creating additional levels in a subtotaled list is unavailable",
                ));
            }
            let mut labels = (range.first_row + 1..=range.last_row)
                .filter(|row| summaries.binary_search(row).is_err())
                .map(|row| {
                    sheet
                        .cell(row, params.group_by_column)
                        .map_or("", |cell| cell.text.as_str())
                });
            let Some(mut previous) = labels.next() else {
                return Err(HostError::new(1004, "Subtotal requires data rows"));
            };
            let mut additions = 2;
            for label in labels {
                additions += u32::from(label != previous);
                previous = label;
            }
            if range
                .last_row
                .saturating_sub(existing)
                .saturating_add(additions)
                > MAX_ROW
            {
                return Err(HostError::new(
                    1004,
                    "Subtotal rows would extend outside the worksheet",
                ));
            }
            (
                additions,
                SheetCommand::ApplySubtotal {
                    sheet: worksheet,
                    params,
                },
            )
        };
        let changed = inserted + existing;
        let budget = MAX_CELL_WRITES.checked_sub(self.writes).ok_or_else(limit)?;
        let moved = sheet.cells_in_rows(range.first_row + 1, MAX_ROW).len();
        let cost = moved.saturating_add(changed as usize * columns(range) as usize);
        if cost > budget
            || moved.saturating_mul(changed as usize) > MAX_RANGE_INSPECT_CELLS as usize
        {
            return Err(limit());
        }
        let target = CellRange {
            first_row: range.first_row + 1,
            last_row: range.last_row.max(range.last_row - existing + inserted),
            ..range
        };
        self.apply_cell_edits(
            worksheet,
            Some(&[target]),
            Vec::new(),
            0,
            vec![Command::Sheet(command)],
        )?;
        self.writes += cost;
        Ok(Value::Empty)
    }
}

fn subtotal_parameters(range: CellRange, args: &[Value]) -> Result<SubtotalParams, HostError> {
    if args.len() > PARAMETERS.len() {
        return Err(HostError::new(450, "Subtotal takes up to six arguments"));
    }
    if range.first_row == range.last_row {
        return Err(HostError::new(1004, "Subtotal requires a header and data"));
    }
    let group = field(range, args.first())?;
    let code = range_geometry_argument(args.get(1))?
        .ok_or_else(|| HostError::new(449, "Subtotal requires Function"))?;
    let function = function_from_code(code)
        .ok_or_else(|| HostError::new(1004, "Invalid subtotal function"))?;
    let Some(value) = args.get(2).filter(|value| !matches!(value, Value::Missing)) else {
        return Err(HostError::new(449, "Subtotal requires TotalList"));
    };
    let Value::Array(values) = value else {
        return Err(HostError::new(13, "Subtotal requires an array of fields"));
    };
    let [(first, last)] = values.bounds() else {
        return Err(HostError::new(
            1004,
            "Subtotal requires a one-dimensional field array",
        ));
    };
    if first > last || i64::from(*last) - i64::from(*first) >= i64::from(columns(range)) {
        return Err(HostError::new(1004, "Invalid subtotal field count"));
    }
    let mut subtotal_columns = (*first..=*last)
        .map(|index| {
            let value = values.value_at(&[index]);
            field(range, value.as_ref())
        })
        .collect::<Result<Vec<_>, _>>()?;
    subtotal_columns.sort_unstable();
    subtotal_columns.dedup();
    let summary_below = match args.get(5) {
        Some(Value::Boolean(value)) => *value,
        value => match range_geometry_argument(value)? {
            None | Some(1) => true,
            Some(0) => false,
            _ => return Err(HostError::new(1004, "Invalid subtotal summary position")),
        },
    };
    Ok(SubtotalParams {
        range,
        group_by_column: group,
        function_code: match function {
            ConsolidateFunction::Average => 1,
            ConsolidateFunction::CountNums => 2,
            ConsolidateFunction::Count => 3,
            ConsolidateFunction::Max => 4,
            ConsolidateFunction::Min => 5,
            ConsolidateFunction::Product => 6,
            ConsolidateFunction::StdDev => 7,
            ConsolidateFunction::StdDevp => 8,
            ConsolidateFunction::Sum => 9,
            ConsolidateFunction::Var => 10,
            ConsolidateFunction::Varp => 11,
        },
        subtotal_columns,
        replace_existing: address_flag(args.get(3), true)?,
        page_breaks: address_flag(args.get(4), false)?,
        summary_below,
    })
}

fn field(range: CellRange, value: Option<&Value>) -> Result<u32, HostError> {
    let field = range_geometry_argument(value)?
        .ok_or_else(|| HostError::new(449, "A subtotal field is required"))?;
    if (1..=i64::from(columns(range))).contains(&field) {
        Ok(range.first_column + field as u32 - 1)
    } else {
        Err(HostError::new(1004, "Invalid subtotal field number"))
    }
}

fn columns(range: CellRange) -> u32 {
    range.last_column - range.first_column + 1
}

fn limit() -> HostError {
    HostError::new(28, "VBA subtotal exceeds the execution limit")
}

#[cfg(test)]
mod tests {
    use ibis_doc_model::{Document, sheet_calc::sheet_of_slide};
    use ibis_formats::{Kind, blank_file, open};

    use super::super::run_workbook_macro;

    #[test]
    fn vba_range_subtotal_creates_replaces_and_removes_outlined_totals() {
        let opened = open(blank_file(Kind::Workbook).unwrap()).unwrap();
        let mut workbook = Document::new(opened.presentation);
        let sheet = workbook.presentation().slides[0].id;
        let source = r#"
Option Explicit
Sub Seed()
    Range("A1:C1").Value2 = Array("Group", "Amount", "Extra")
    Range("A2:A3").Value2 = "North"
    Range("A4:A5").Value2 = "South"
    Range("B2").Value2 = 1
    Range("B3").Value2 = 2
    Range("B4").Value2 = 3
    Range("B5").Value2 = 4
    Range("C3").Formula = "=SUBTOTAL(9,B2:B3)"
End Sub

Sub AddTotals()
    Range("B2").Subtotal PageBreaks:=True, TotalList:=Array(2), GroupBy:=1, Function:=xlSum
    Debug.Print Range("B4").Value2, Range("B7").Value2, Range("B8").Value2
    Debug.Print ActiveSheet.Outline.SummaryRow
    On Error Resume Next
    Range("A1:C8").Subtotal GroupBy:=1, Function:=xlSum, TotalList:=Array(4)
    Debug.Print Err.Number, Range("B8").Value2
End Sub

Sub ReplaceTotals()
    Range("A1:C8").Subtotal 1, xlMax, Array(2), SummaryBelowData:=xlSummaryAbove
    Debug.Print Range("B2").Value2, Range("B3").Value2, Range("B6").Value2
    Debug.Print ActiveSheet.Outline.SummaryRow
End Sub

Sub RemoveTotals()
    Range("A1:C8").RemoveSubtotal
    Debug.Print Range("B3").Value2, Range("B5").Value2, Range("C3").Formula
End Sub
"#;
        let run = |workbook: &mut Document, name| {
            run_workbook_macro(workbook, sheet, source, name, &[])
                .unwrap()
                .immediate_output
        };
        run(&mut workbook, "Seed");
        assert_eq!(
            run(&mut workbook, "AddTotals"),
            ["3\t7\t10", "1", "1004\t10"]
        );
        let settings = &sheet_of_slide(&workbook.presentation().slides[0])
            .unwrap()
            .print;
        assert_eq!(settings.row_breaks.len(), 1);
        let saved = opened
            .source
            .save(workbook.presentation(), Default::default())
            .unwrap();
        let reopened = open(saved).unwrap();
        let mut workbook = Document::new(reopened.presentation);
        assert_eq!(run(&mut workbook, "ReplaceTotals"), ["4\t2\t4", "0"]);
        assert_eq!(
            run(&mut workbook, "RemoveTotals"),
            ["2\t4\t=SUBTOTAL(9,B2:B3)"]
        );
        assert!(workbook.undo());
        assert_eq!(
            sheet_of_slide(&workbook.presentation().slides[0])
                .unwrap()
                .cell(1, 1)
                .unwrap()
                .text,
            "4"
        );
    }
}
