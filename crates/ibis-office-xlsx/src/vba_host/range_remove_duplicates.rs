// SPDX-License-Identifier: AGPL-3.0-only

use ibis_doc_model::sheet_command::duplicate_rows;
use ibis_doc_model::{CellRange, Command, Sheet, SheetCommand};
use ibis_vba::{HostError, Value};

use super::{MAX_CELL_WRITES, RangeObject, WorksheetHost, range_count, range_geometry_argument};

pub(super) const PARAMETERS: &[&str] = &["columns", "header"];

impl WorksheetHost<'_> {
    pub(super) fn remove_range_duplicates(
        &mut self,
        range: &RangeObject,
        destination: Option<ibis_vba::ObjectHandle>,
        arguments: &[Value],
    ) -> Result<Option<Value>, HostError> {
        if arguments.len() > PARAMETERS.len() {
            return Err(HostError::new(
                450,
                "Too many Range.RemoveDuplicates arguments",
            ));
        }
        let &[area] = range.areas.as_ref() else {
            return Err(HostError::new(
                1004,
                "Range.RemoveDuplicates requires a contiguous range",
            ));
        };
        let columns = key_columns(area, arguments.first())?;
        let header = match range_geometry_argument(arguments.get(1))? {
            None | Some(2) => false,
            Some(1) => true,
            _ => {
                return Err(HostError::new(
                    1004,
                    "Range.RemoveDuplicates requires xlYes or xlNo for Header",
                ));
            }
        };
        if columns.is_empty() {
            return Ok(Some(Value::Empty));
        }
        let (book, sheet, date1904) = if let Some(object) = destination {
            let opened = &self.ranges.opened_workbooks;
            let (book, _, sheet, _) = opened.paste_target(object)?;
            let model = opened.copy_source(object)?.model;
            (Some(book), sheet, model.workbook.as_ref().is_some_and(|book| book.date1904))
        } else {
            let date1904 = self.staged.presentation().workbook.as_ref().is_some_and(|book| book.date1904);
            (None, self.sheet(range.worksheet)?, date1904)
        };
        if sheet.protection.is_some() {
            return Err(HostError::new(
                1004,
                "Worksheet protection restricts deleting duplicate rows",
            ));
        }
        let writes = range_count(area);
        if writes > (MAX_CELL_WRITES - self.writes) as u64 {
            return Err(HostError::new(28, "VBA cell write limit exceeded"));
        }
        let removed = duplicate_rows(sheet, area, &columns, header, date1904);
        let Some(&first_row) = removed.first() else {
            return Ok(Some(Value::Empty));
        };
        let affected = CellRange { first_row, ..area };
        if has_unmovable_content(sheet, affected) {
            return Err(HostError::new(
                1004,
                "Range.RemoveDuplicates cannot move this worksheet content",
            ));
        }
        let command = Command::Sheet(SheetCommand::RemoveDuplicates {
            sheet: range.worksheet,
            range: area,
            columns,
            header,
        });
        if let Some(owner) = book {
            self.edit_added_workbook(owner, vec![command], writes as usize, self.text_bytes)?;
            return Ok(Some(Value::Empty));
        }
        let target = change_target(sheet, area, header);
        self.apply_cell_edits(
            range.worksheet,
            target.as_ref().map(std::slice::from_ref),
            Vec::new(),
            0,
            vec![command],
        )?;
        self.writes += writes as usize;
        Ok(Some(Value::Empty))
    }
}

pub(crate) fn change_target(sheet: &Sheet, range: CellRange, header: bool) -> Option<CellRange> {
    let first_row = range.first_row + u32::from(header);
    if first_row > range.last_row { return None; }
    CellRange { first_row, ..range }.intersection(sheet.used_range())
}

fn key_columns(area: CellRange, columns: Option<&Value>) -> Result<Vec<u32>, HostError> {
    let width = area.last_column - area.first_column + 1;
    let invalid = || HostError::new(1004, "Invalid Range.RemoveDuplicates column index");
    let Some(columns) = columns.filter(|value| **value != Value::Missing) else {
        return Err(HostError::new(
            449,
            "Range.RemoveDuplicates requires Columns",
        ));
    };
    let Value::Array(columns) = columns else {
        let index = match columns {
            Value::Empty | Value::Boolean(false) => 0.0,
            Value::Boolean(true) => -1.0,
            Value::Text(text) => text.trim().parse::<f64>()
                .map_err(|_| HostError::new(13, "Invalid Range.RemoveDuplicates column"))?,
            value => value.worksheet_number()
                .ok_or_else(|| HostError::new(13, "Invalid Range.RemoveDuplicates column"))?,
        }.round_ties_even();
        if index == 0.0 { return Ok(Vec::new()); }
        if !(1.0..=f64::from(width)).contains(&index) { return Err(invalid()); }
        return Ok(vec![area.first_column + index as u32 - 1]);
    };
    let &[(lower, upper)] = columns.bounds() else {
        return Err(invalid());
    };
    if !(1..=i64::from(width)).contains(&(i64::from(upper) - i64::from(lower) + 1)) {
        return Err(invalid());
    }
    let mut result = Vec::new();
    for index in lower..=upper {
        let column = columns
            .value_at(&[index])
            .and_then(|value| value.worksheet_number());
        let Some(column) = column
            .filter(|&column| column.fract() == 0.0 && (1.0..=f64::from(width)).contains(&column))
        else {
            return Err(invalid());
        };
        result.push(area.first_column + column as u32 - 1);
    }
    result.sort_unstable();
    result.dedup();
    Ok(result)
}

pub(super) fn has_unmovable_content(sheet: &Sheet, area: CellRange) -> bool {
    has_unmovable_content_except_table(sheet, area, None)
}

pub(super) fn has_unmovable_content_except_table(sheet: &Sheet, area: CellRange, table: Option<usize>) -> bool {
    let overlaps = |other: CellRange| area.intersection(other).is_some();
    sheet.merges.iter().copied().any(overlaps)
        || sheet.legacy_array_regions.values().copied().any(overlaps)
        || sheet
            .spills
            .values()
            .any(|&range| range_count(range) > 1 && overlaps(range))
        || sheet
            .auto_filter
            .as_ref()
            .is_some_and(|filter| overlaps(filter.range))
        || sheet.tables.iter().enumerate().any(|(index, entry)| Some(index) != table && overlaps(entry.range))
        || sheet.pivots.iter().any(|pivot| {
            overlaps(pivot.location)
                || crate::pivot_protect::page_block(pivot).is_some_and(overlaps)
        })
        || sheet.data_tables.iter().any(|table| overlaps(table.range))
        || sheet
            .outline_rows
            .range(area.first_row..=area.last_row)
            .next()
            .is_some()
        || sheet
            .comments
            .iter()
            .any(|note| area.contains_cell(note.row, note.column))
        || sheet
            .threads
            .iter()
            .any(|thread| area.contains_cell(thread.row, thread.column))
        || sheet.hyperlinks.iter().any(|link| overlaps(link.range))
        || sheet
            .validations
            .iter()
            .flat_map(|rule| &rule.ranges)
            .copied()
            .any(overlaps)
        || sheet
            .conditional
            .iter()
            .chain(&sheet.conditional_x14)
            .flat_map(|rule| &rule.ranges)
            .copied()
            .any(overlaps)
        || sheet
            .sparklines
            .iter()
            .flat_map(|group| &group.sparklines)
            .any(|sparkline| area.contains_cell(sparkline.row, sparkline.column))
}

#[cfg(test)]
mod tests {
    use crate::vba_host::{
        WorkbookEventRuntime, WorkbookExecution, WorkbookMacro, run_workbook_macro,
    };
    use ibis_doc_model::Document;
    use ibis_formats::{Kind, blank};
    use std::collections::BTreeMap;

    #[test]
    fn vba_added_workbook_remove_duplicates_keeps_header_and_owner_and_checks_columns() {
        let mut document = Document::new(blank(Kind::Workbook));
        let worksheet = document.presentation().slides[0].id;
        let source = r#"
Sub Probe()
    Dim book As Workbook, ws As Worksheet, items As Range
    Range("B2").Value2 = "caller"
    Set book = Workbooks.Add
    Set ws = book.Worksheets(1)
    Set items = ws.Range("B2:C5")
    ws.Range("B2:C2").Value2 = Array("Key", "Price")
    ws.Range("B3:C3").Value2 = Array("Key", 5)
    ws.Range("B4:C4").Value2 = Array("KEY", 6)
    ws.Range("B5:C5").Value2 = Array("Next", 7)
    ThisWorkbook.Activate
    On Error Resume Next
    items.RemoveDuplicates Columns:=3, Header:=xlYes
    Debug.Print Err.Number, ws.Range("C4").Value2
    On Error GoTo 0
    items.RemoveDuplicates Header:=xlYes, Columns:=Array(1)
    Debug.Print ws.Range("C2").Value2, ws.Range("C3").Value2, ws.Range("C4").Value2
    Debug.Print IsEmpty(ws.Range("C5").Value2), Range("B2").Value2
    book.Close False
End Sub
"#;
        let output = run_workbook_macro(&mut document, worksheet, source, "Probe", &[]).unwrap();
        assert_eq!(output.immediate_output, ["1004\t6", "Price\t5\t7", "True\tcaller"]);
    }

    #[test]
    fn vba_range_remove_duplicates_compacts_formulas_and_compares_displayed_keys() {
        let mut document = Document::new(blank(Kind::Workbook));
        let worksheet = document.presentation().slides[0].id;
        let source = r#"
Option Explicit
Sub Seed()
    Range("B2:D2").Value2 = Array("Key", "Amount", "Qty")
    Range("B3:D3").Value2 = Array("Alpha", 1, 4)
    Range("B4:D4").Value2 = Array("alpha", 1, 9)
    Range("B5:D5").Value2 = Array("Alpha", 1, 10)
    Range("C5").NumberFormat = "0.00"
    Range("B6:D6").Value2 = Array("Alpha", 1.004, 11)
    Range("C6").NumberFormat = "0.00"
    Range("B7:D7").Value2 = Array("beta", 1, 12)
    Range("E3:E7").FormulaR1C1 = "=RC[-1]*2"
    Range("A4").Value2 = "outside"
End Sub
Sub Dedupe()
    Dim keys(-2 To -1) As Long
    keys(-2) = 1
    keys(-1) = 2
    Range("B2:E7").RemoveDuplicates Header:=xlYes, Columns:=keys
End Sub
Sub ReadBack()
    Debug.Print Range("B2").Value2, Range("B3").Value2, Range("C3").Text, Range("D3").Value2
    Debug.Print Range("B4").Value2, Range("C4").Text, Range("D4").Value2, Range("E4").Formula, Range("E4").Value2
    Debug.Print Range("B5").Value2, Range("D5").Value2, Range("E5").Formula, Range("A4").Value2
    Debug.Print IsEmpty(Range("B6").Value2), IsEmpty(Range("E7").Value2)
End Sub
"#;
        let run = |doc: &mut Document, name: &str| {
            run_workbook_macro(doc, worksheet, source, name, &[]).unwrap()
        };
        run(&mut document, "Seed");
        let initial = run(&mut document, "ReadBack").immediate_output;
        let baseline = document.undo_len();
        run(&mut document, "Dedupe");
        let compacted = run(&mut document, "ReadBack").immediate_output;
        assert_eq!(
            compacted,
            [
                "Key	Alpha	1	4",
                "Alpha	1.00	10	=D4*2	20",
                "beta	12	=D5*2	outside",
                "True	True",
            ]
        );
        assert_eq!(document.undo_len(), baseline + 1);
        assert!(document.undo());
        assert_eq!(run(&mut document, "ReadBack").immediate_output, initial);
        assert!(document.redo());
        assert_eq!(run(&mut document, "ReadBack").immediate_output, compacted);
    }

    #[test]
    fn vba_range_remove_duplicates_rejects_invalid_or_unmovable_targets_atomically() {
        let mut document = Document::new(blank(Kind::Workbook));
        let worksheet = document.presentation().slides[0].id;
        let source = r#"
Sub Seed()
    Range("A1:A3").Value2 = "duplicate"
    Range("B2:C2").Merge
End Sub
Sub InvalidCalls()
    On Error Resume Next
    Range("A1:A3").RemoveDuplicates
    Debug.Print Err.Number
    Err.Clear
    Range("A1:A3").RemoveDuplicates Array(2)
    Debug.Print Err.Number
    Err.Clear
    Range("A1,A3").RemoveDuplicates Array(1)
    Debug.Print Err.Number
    Err.Clear
    Range("A1:A3").RemoveDuplicates Array(1.25)
    Debug.Print Err.Number
    Err.Clear
    Range("A1:C3").RemoveDuplicates Array(1)
    Debug.Print Err.Number, Range("A1").Value2, Range("A2").Value2, Range("A3").Value2
End Sub
"#;
        run_workbook_macro(&mut document, worksheet, source, "Seed", &[]).unwrap();
        let baseline = document.undo_len();
        let output = run_workbook_macro(&mut document, worksheet, source, "InvalidCalls", &[])
            .unwrap()
            .immediate_output;
        assert_eq!(
            output,
            [
                "449",
                "1004",
                "1004",
                "1004",
                "1004	duplicate	duplicate	duplicate"
            ],
        );
        assert_eq!(document.undo_len(), baseline);
    }

    #[test]
    fn vba_range_remove_duplicates_reports_compaction_only_when_a_row_changes() {
        let mut document = Document::new(blank(Kind::Workbook));
        let worksheet = document.presentation().slides[0].id;
        let source = r#"
Sub Seed()
    Range("A2:B2").Value2 = Array("repeat", 1)
    Range("A3:B3").Value2 = Array("repeat", 2)
    Range("A4:B4").Value2 = Array("keep", 3)
End Sub
Sub Dedupe()
    Range("A2:B4").RemoveDuplicates Array(1)
End Sub
Sub UniqueOnly()
    Range("A2:B3").RemoveDuplicates Array(1)
End Sub
"#;
        run_workbook_macro(&mut document, worksheet, source, "Seed", &[]).unwrap();
        let baseline = document.undo_len();
        let mut runner = WorkbookMacro::load(source).unwrap();
        let mut sheets = BTreeMap::from([(
            worksheet,
            WorkbookMacro::load(
                "Private Sub Worksheet_Change(ByVal Target As Range)\nDebug.Print Target.Address, Range(\"B3\").Value2\nEnd Sub",
            )
            .unwrap(),
        )]);
        let mut runtime = WorkbookEventRuntime::default();
        let mut execute = |document: &mut Document, procedure| {
            runtime
                .dispatch(
                    document,
                    worksheet,
                    WorkbookExecution::Procedure {
                        runner: &mut runner,
                        procedure,
                        form: None,
                        arguments: &mut [],
                    },
                    &mut sheets,
                    None,
                    &mut true,
                )
                .unwrap()
                .immediate_output
        };
        assert_eq!(execute(&mut document, "Dedupe"), ["$A$2:$B$4	3"]);
        assert!(execute(&mut document, "UniqueOnly").is_empty());
        assert_eq!(document.undo_len(), baseline + 1);
    }
}
