// SPDX-License-Identifier: AGPL-3.0-only

use ibis_doc_model::sheet_command::SortBy;
use ibis_doc_model::{CellRange, SheetCommand, SlideId};
use ibis_vba::{HostError, ObjectHandle, Value};

use super::{
    MAX_CELL_WRITES, MAX_COLUMN, MAX_ROW, RangeObject, RangeView, WorksheetHost, address_flag,
    ensure_writable, parse_range_at, range_cells, range_count, range_geometry_argument,
};

pub(super) const PARAMETERS: &[&str] = &[
    "key1",
    "order1",
    "key2",
    "type",
    "order2",
    "key3",
    "order3",
    "header",
    "ordercustom",
    "matchcase",
    "orientation",
    "sortmethod",
    "dataoption1",
    "dataoption2",
    "dataoption3",
];

impl WorksheetHost<'_> {
    pub(super) fn sort_range(
        &mut self,
        range: &RangeObject,
        target: Option<ObjectHandle>,
        arguments: &[Value],
    ) -> Result<Option<Value>, HostError> {
        if arguments.len() > PARAMETERS.len() {
            return Err(HostError::new(450, "Too many Range.Sort arguments"));
        }
        let &[mut area] = range.areas.as_ref() else {
            return Err(HostError::new(
                1004,
                "Range.Sort requires a contiguous range",
            ));
        };
        let workbook_sort = |argument, expected| {
            range_geometry_argument(arguments.get(argument))
                .map(|value| value.is_none_or(|value| value == expected))
        };
        if arguments
            .get(3)
            .is_some_and(|value| *value != Value::Missing)
            || !workbook_sort(8, 1)?
            || arguments
                .get(11)
                .is_some_and(|value| *value != Value::Missing)
        {
            return Err(HostError::new(1004, "Unsupported Range.Sort options"));
        }
        let by_column = match range_geometry_argument(arguments.get(10))? {
            // Orientation names refer to the key axis. A row key reorders columns.
            Some(2) => true,
            None | Some(1) => false,
            _ => return Err(HostError::new(1004, "Invalid Range.Sort orientation")),
        };
        let header = match range_geometry_argument(arguments.get(7))? {
            None | Some(2) => false,
            Some(1) => true,
            _ => {
                return Err(HostError::new(
                    1004,
                    "Range.Sort requires xlYes or xlNo for Header",
                ));
            }
        };
        // Excel only applies Header when it reorders rows.
        let header = header && !by_column;
        let match_case = address_flag(arguments.get(9), false)?;
        let sheet = match target {
            Some(handle) => self.ranges.opened_workbooks.paste_target(handle)?.2,
            None => self.sheet(range.worksheet)?,
        };
        if area.first_row == area.last_row && area.first_column == area.last_column {
            area = sheet.current_region(area.first_row, area.first_column);
        }
        let requested = area;
        if area.last_row == MAX_ROW || area.last_column == MAX_COLUMN {
            let mut last_row = area.first_row;
            let mut last_column = area.first_column;
            for cell in sheet.cells_in_rows(area.first_row, area.last_row) {
                if requested.contains_cell(cell.row, cell.column) {
                    last_row = last_row.max(cell.row);
                    last_column = last_column.max(cell.column);
                }
            }
            if area.last_row == MAX_ROW {
                area.last_row = last_row;
            }
            if area.last_column == MAX_COLUMN {
                area.last_column = last_column;
            }
        }
        let first_key = if by_column {
            area.first_row
        } else {
            area.first_column
        };
        let mut keys = Vec::with_capacity(3);
        for (key_index, order_index, data_index) in [(0, 1, 12), (2, 4, 13), (5, 6, 14)] {
            let order = match range_geometry_argument(arguments.get(order_index))? {
                None | Some(1) => true,
                Some(2) => false,
                _ => return Err(HostError::new(1004, "Invalid Range.Sort order")),
            };
            let key_axis = match arguments.get(key_index) {
                None | Some(Value::Missing) if key_index == 0 => first_key,
                None | Some(Value::Missing) => continue,
                Some(key) => {
                    self.sort_key_for(target, range.worksheet, requested, key, by_column)?
                }
            };
            if keys.iter().any(|&(other, _)| other == key_axis) {
                return Err(HostError::new(1004, "Duplicate Range.Sort key"));
            }
            let by = match range_geometry_argument(arguments.get(data_index))? {
                None | Some(0) => SortBy::Value(order),
                Some(1) => SortBy::ValueTextAsNumbers(order),
                _ => return Err(HostError::new(1004, "Invalid Range.Sort data option")),
            };
            keys.push((key_axis, by));
        }
        self.apply_sort_to(
            target,
            range.worksheet,
            area,
            keys,
            header,
            by_column,
            match_case,
        )?;
        Ok(Some(Value::Boolean(true)))
    }

    pub(super) fn apply_sort_keys(
        &mut self,
        worksheet: SlideId,
        area: CellRange,
        keys: Vec<(u32, SortBy)>,
        header: bool,
        by_column: bool,
        match_case: bool,
    ) -> Result<(), HostError> {
        self.apply_sort_to(None, worksheet, area, keys, header, by_column, match_case)
    }

    fn apply_sort_to(
        &mut self,
        target: Option<ObjectHandle>,
        worksheet: SlideId,
        area: CellRange,
        keys: Vec<(u32, SortBy)>,
        header: bool,
        by_column: bool,
        match_case: bool,
    ) -> Result<(), HostError> {
        let (first, last) = if by_column {
            (area.first_column, area.last_column)
        } else {
            (area.first_row, area.last_row)
        };
        if first + u32::from(header) >= last {
            return Ok(());
        }
        let sheet = match target {
            Some(handle) => self.ranges.opened_workbooks.paste_target(handle)?.2,
            None => self.sheet(worksheet)?,
        };
        let writes = range_count(area);
        if writes > (MAX_CELL_WRITES - self.writes) as u64 {
            return Err(HostError::new(28, "VBA cell write limit exceeded"));
        }
        let overlaps = |other: CellRange| area.intersection(other).is_some();
        if sheet.merges.iter().copied().any(overlaps)
            || sheet.legacy_array_regions.values().copied().any(overlaps)
            || sheet
                .spills
                .values()
                .any(|&spill| range_count(spill) > 1 && overlaps(spill))
            || sheet.pivots.iter().any(|pivot| {
                overlaps(pivot.location)
                    || crate::pivot_protect::page_block(pivot).is_some_and(overlaps)
            })
            || sheet
                .threads
                .iter()
                .any(|thread| area.contains_cell(thread.row, thread.column))
        {
            return Err(HostError::new(
                1004,
                "Range.Sort cannot move this worksheet content",
            ));
        }
        if let Some(protection) = &sheet.protection {
            if !protection.allowed.sort {
                return Err(HostError::new(
                    1004,
                    "Worksheet protection restricts sorting",
                ));
            }
            for (row, column) in range_cells(&[area]) {
                ensure_writable(sheet, row, column)?;
            }
        }
        let command = if by_column {
            SheetCommand::SortColumnsByKeys {
                sheet: worksheet,
                range: area,
                keys,
                header,
                match_case,
            }
        } else {
            SheetCommand::SortByKeys {
                sheet: worksheet,
                range: area,
                keys,
                header,
                match_case,
            }
        };
        if let Some(handle) = target {
            let (book, _, _, _) = self.ranges.opened_workbooks.paste_target(handle)?;
            return self.edit_added_workbook(
                book,
                vec![super::Command::Sheet(command)],
                writes as usize,
                self.text_bytes,
            );
        }
        // Excel's Range.Sort can recalculate dependents without raising Worksheet_Change.
        self.execute_recalculating(command)?;
        self.writes += writes as usize;
        Ok(())
    }

    pub(super) fn sort_key_axis(
        &self,
        worksheet: SlideId,
        area: CellRange,
        key: &Value,
        by_column: bool,
    ) -> Result<u32, HostError> {
        self.sort_key_for(None, worksheet, area, key, by_column)
    }

    fn sort_key_for(
        &self,
        target: Option<ObjectHandle>,
        worksheet: SlideId,
        area: CellRange,
        key: &Value,
        by_column: bool,
    ) -> Result<u32, HostError> {
        let invalid = || {
            HostError::new(
                1004,
                "Range.Sort key must identify one row or column along the selected axis",
            )
        };
        let key = match key {
            Value::Object(handle) if target.is_some() => {
                let books = &self.ranges.opened_workbooks;
                let (book, _, _, _) = books.paste_target(target.unwrap())?;
                let (owner, sheet, _, areas) =
                    books.paste_target(*handle).map_err(|_| invalid())?;
                if book != owner || sheet != worksheet || areas.len() != 1 {
                    return Err(invalid());
                }
                areas[0]
            }
            Value::Object(handle) => {
                let key = self.range(*handle)?;
                if key.worksheet != worksheet
                    || key.view == RangeView::Areas
                    || key.areas.len() != 1
                {
                    return Err(invalid());
                }
                key.areas[0]
            }
            Value::Text(text) => match parse_range_at(text, None) {
                Ok(address) => address,
                Err(_) if target.is_some() => return Err(invalid()),
                Err(_) => match self.defined_range_on(worksheet, text)? {
                    Some((target, areas)) if target == worksheet && areas.len() == 1 => areas[0],
                    _ => return Err(invalid()),
                },
            },
            Value::Nothing => return Err(HostError::new(91, "Object variable not set")),
            _ => {
                return Err(HostError::new(
                    13,
                    "Expected a Range or range name for the sort key",
                ));
            }
        };
        let (first, last) = if by_column {
            (key.first_row, key.last_row)
        } else {
            (key.first_column, key.last_column)
        };
        let axis = if by_column {
            area.first_row..=area.last_row
        } else {
            area.first_column..=area.last_column
        };
        if first != last || !axis.contains(&first) {
            return Err(invalid());
        }
        Ok(first)
    }
}

#[cfg(test)]
mod tests {
    use crate::vba_host::run_workbook_macro;
    use ibis_doc_model::Document;
    use ibis_formats::{Kind, blank, blank_file, open};

    #[test]
    fn vba_added_workbook_sort_preserves_ownership_and_rejects_foreign_keys() {
        let mut document = Document::new(blank(Kind::Workbook));
        let sheet = document.presentation().slides[0].id;
        let code = r#"
Sub Probe()
    Dim book As Workbook, ws As Worksheet, items As Range, foreign As Range
    Set foreign = Range("A1")
    foreign.Value2 = "untouched"
    Set book = Workbooks.Add
    Set ws = book.Worksheets(1)
    Set items = ws.Range("A1:B3")
    ws.Range("A1").Value2 = "header"
    ws.Range("A2").Value2 = 9
    ws.Range("A3").Value2 = 3
    ws.Range("B2").Value2 = "nine"
    ws.Range("B3").Value2 = "three"
    ThisWorkbook.Activate
    On Error Resume Next
    items.Sort Key1:=foreign, Header:=xlYes
    Debug.Print Err.Number, ws.Range("A2").Value2
    On Error GoTo 0
    Debug.Print items.Sort(Header:=xlYes, Key1:=ws.Range("A2"), Order1:=xlAscending)
    Debug.Print ws.Range("A1").Value2, ws.Range("A2").Value2, ws.Range("B2").Value2, foreign.Value2
    book.Close False
End Sub
"#;
        let output = run_workbook_macro(&mut document, sheet, code, "Probe", &[]).unwrap();
        assert_eq!(
            output.immediate_output,
            ["1004\t9", "True", "header\t3\tthree\tuntouched"]
        );
    }

    #[test]
    fn vba_range_sort_reorders_columns_and_relocates_formulas() {
        let mut document = Document::new(blank(Kind::Workbook));
        let worksheet = document.presentation().slides[0].id;
        let source = r#"
Option Explicit
Sub Check()
    Dim sorted As Variant, axis As XlSortOrientation
    axis = Excel.xlSortRows
    Range("A1:E1").Value2 = Array("Header", 2, 1, 2, 3)
    Range("A2:E2").Value2 = Array("Label", "first", "second", "third", "outside")
    Range("B3").Formula = "=B1*10"
    Range("C3").Formula = "=C1*20"
    Range("D3").Formula = "=D1*30"
    sorted = Range("A1:D3").Sort(Key1:=Range("B1:D1"), Key2:=Range("B2:D2"), Order2:=xlDescending, Header:=xlYes, Orientation:=axis)
    Debug.Print sorted, Range("A1").Value2, Range("B2").Value2, Range("C2").Value2, Range("D2").Value2, Range("E2").Value2
    Debug.Print Range("B3").Formula, Range("C3").Formula, Range("D3").Formula
    Range("G1").Value2 = sorted
    Range("G2").Value2 = Range("B2").Value2 & "/" & Range("C2").Value2 & "/" & Range("D2").Value2
    Range("G3").Value2 = "Formula: " & Range("B3").Formula & "/" & Range("C3").Formula & "/" & Range("D3").Formula
    On Error Resume Next
    Range("A1:D3").Sort Key1:="UndefinedSortKey", Orientation:=xlSortRows
    Debug.Print Err.Number
    Range("G4").Value2 = Err.Number
End Sub
"#;
        if let Some(path) = std::env::var_os("IBIS_VBA_SORT_COLUMNS_PROBE_PATH") {
            let blank = open(blank_file(Kind::Workbook).unwrap()).unwrap();
            crate::vba_inspector::save_new_project_copy(
                &blank.source,
                &blank.presentation,
                &format!("{source}\nPublic Sub Auto_Open()\n    Check\nEnd Sub"),
                std::path::Path::new(&path),
            )
            .unwrap();
        }
        let result = run_workbook_macro(&mut document, worksheet, source, "Check", &[]).unwrap();
        assert_eq!(
            result.immediate_output,
            [
                "True\t1\tthird\tfirst\tLabel\toutside",
                "=B1*30\t=C1*10\t",
                "1004"
            ]
        );
        if let Some(path) = std::env::var_os("IBIS_VBA_SORT_COLUMNS_EXCEL_RESULT") {
            let native = open(std::fs::read(path).unwrap()).unwrap();
            let read = |document: &ibis_doc_model::Presentation| {
                let sheet =
                    ibis_doc_model::sheet_calc::sheet_of_slide(&document.slides[0]).unwrap();
                std::array::from_fn::<_, 4, _>(|r| sheet.cell(r as u32, 6).unwrap().value.clone())
            };
            assert_eq!(read(&native.presentation), read(document.presentation()));
        }
        assert_eq!(document.undo_len(), 1);
        assert!(document.undo());
        let sheet =
            ibis_doc_model::sheet_calc::sheet_of_slide(&document.presentation().slides[0]).unwrap();
        assert!(sheet.cell(0, 0).is_none());
    }

    #[test]
    fn vba_range_sort_rebuilds_moved_formula_dependencies() {
        let source = r#"
Sub CheckMovedFormula()
    Range("B1").Value2 = 10
    Range("A1").Value2 = 1
    Range("A2").Value2 = 2
    Range("A3").Value2 = 3
    Range("A4").Formula = "=$B$1"
    Range("A1:A4").Sort Key1:=Range("A1"), Order1:=xlDescending, Header:=xlNo
    Debug.Print Range("A1").Formula, Range("A1").Value2, Range("A4").Value2
    Range("B1").Value2 = 9
    Debug.Print Range("A1").Value2, Range("A2").Value2, Range("A3").Value2, Range("A4").Value2
End Sub
"#;
        let workbook = open(blank_file(Kind::Workbook).unwrap()).unwrap();
        if let Some(path) = std::env::var_os("IBIS_VBA_SORT_MOVED_PROBE_PATH") {
            crate::vba_inspector::save_new_project_copy(
                &workbook.source,
                &workbook.presentation,
                source,
                std::path::Path::new(&path),
            )
            .unwrap();
        }
        let mut document = Document::new(workbook.presentation);
        let worksheet = document.presentation().slides[0].id;
        let result =
            run_workbook_macro(&mut document, worksheet, source, "CheckMovedFormula", &[]).unwrap();
        assert_eq!(result.immediate_output, ["=$B$1\t10\t1", "9\t3\t2\t1"]);
        if let Some(path) = std::env::var_os("IBIS_VBA_SORT_MOVED_EXCEL_RESULT") {
            let native = open(std::fs::read(path).unwrap()).unwrap();
            let cells = |book: &ibis_doc_model::Presentation| {
                let sheet = ibis_doc_model::sheet_calc::sheet_of_slide(&book.slides[0]).unwrap();
                std::array::from_fn::<_, 4, _>(|row| {
                    let cell = sheet.cell(row as u32, 0).unwrap();
                    (cell.formula.clone(), cell.value.clone())
                })
            };
            assert_eq!(cells(document.presentation()), cells(&native.presentation));
        }
        assert_eq!(document.undo_len(), 1);
        assert!(document.undo());
        let sheet =
            ibis_doc_model::sheet_calc::sheet_of_slide(&document.presentation().slides[0]).unwrap();
        assert!(sheet.cell(0, 0).is_none());
    }

    #[test]
    fn vba_range_sort_returns_a_boolean_variant() {
        let mut document = Document::new(blank(Kind::Workbook));
        let worksheet = document.presentation().slides[0].id;
        let result = run_workbook_macro(
            &mut document,
            worksheet,
            r#"
Sub Check()
    Dim sorted As Variant
    Range("A1").Value2 = 2
    Range("A2").Value2 = 1
    sorted = Range("A1:A2").Sort(Key1:=Range("A1"), Orientation:=xlSortColumns)
    Debug.Print VarType(sorted), sorted, Range("A1").Value2
End Sub
"#,
            "Check",
            &[],
        )
        .unwrap();
        assert_eq!(result.immediate_output, ["11\tTrue\t1"]);
    }
}
