// SPDX-License-Identifier: AGPL-3.0-only

use std::collections::HashSet;

use ibis_doc_model::{
    AutoFilter, CellEdit, CellInput, CellRange, CellValue, Command, ObjectPlacement, Presentation,
    ShapeKind, Sheet, SheetCommand, SheetTable, Slide, SlideId, TableStyleInfo,
};
use ibis_vba::{HostError, Value};

use super::table_conflicts;
use crate::vba_host::{
    MAX_CELL_TEXT_BYTES, MAX_CELL_WRITES, MAX_ROW, RangeView, WorksheetHost,
    range_geometry_argument,
};

pub(crate) const PARAMETERS: &[&str] = &[
    "sourcetype",
    "source",
    "linksource",
    "xllistobjecthasheaders",
    "destination",
    "tablestylename",
];

impl WorksheetHost<'_> {
    pub(super) fn add_list_object(
        &mut self,
        worksheet: SlideId,
        arguments: &[Value],
    ) -> Result<Option<Value>, HostError> {
        if arguments.len() > PARAMETERS.len() {
            return Err(HostError::new(450, "Too many ListObjects.Add arguments"));
        }
        if range_geometry_argument(arguments.first())?.unwrap_or(1) != 1 {
            return Err(HostError::new(
                1004,
                "ListObjects.Add currently requires xlSrcRange",
            ));
        }
        let source = match arguments.get(1) {
            Some(Value::Object(object)) => self.range(*object)?,
            Some(Value::Nothing) => return Err(HostError::new(91, "Object variable not set")),
            None | Some(Value::Missing) => {
                return Err(HostError::new(449, "ListObjects.Add requires Source"));
            }
            _ => {
                return Err(HostError::new(
                    13,
                    "ListObjects.Add requires a Range source",
                ));
            }
        };
        if arguments
            .get(2)
            .is_some_and(|value| *value != Value::Missing)
        {
            return Err(HostError::new(1004, "LinkSource is invalid for xlSrcRange"));
        }
        let existing_headers = match range_geometry_argument(arguments.get(3))? {
            Some(1) => true,
            Some(2) => false,
            _ => {
                return Err(HostError::new(
                    1004,
                    "ListObjects.Add requires xlYes or xlNo",
                ));
            }
        };
        let &[mut range] = source.areas.as_ref() else {
            return Err(HostError::new(
                1004,
                "ListObjects.Add requires a contiguous source",
            ));
        };
        if source.worksheet != worksheet
            || source.view != RangeView::Cells
            || existing_headers && range.first_row == range.last_row
        {
            return Err(HostError::new(
                1004,
                "ListObjects.Add requires a source on this worksheet with headers and data rows",
            ));
        }
        if !existing_headers {
            range.last_row = range
                .last_row
                .checked_add(1)
                .filter(|&row| row <= MAX_ROW)
                .ok_or_else(|| HostError::new(1004, "The table needs room for a header row"))?;
        }
        let width = (range.last_column - range.first_column + 1) as usize;
        if width > MAX_CELL_WRITES - self.writes {
            return Err(HostError::new(28, "VBA table column limit exceeded"));
        }
        let style = table_style(arguments.get(5))?;
        let sheet = self.sheet(worksheet)?;
        if sheet.protection.is_some() || table_conflicts(sheet, range, None) {
            return Err(HostError::new(
                1004,
                "ListObjects.Add conflicts with existing worksheet content or protection",
            ));
        }
        let index = sheet.tables.len();
        let header_row = CellRange {
            last_row: range.first_row,
            ..range
        };
        let (mut insert_commands, insert_writes) = if existing_headers {
            (Vec::new(), 0)
        } else {
            if self
                .staged
                .presentation()
                .slide(worksheet)
                .is_some_and(|slide| contains_movable_shape(slide, sheet, header_row))
            {
                return Err(HostError::new(
                    1004,
                    "ListObjects.Add cannot move anchored worksheet drawings",
                ));
            }
            self.prepare_partial_insert(worksheet, header_row, true, false, None)?
        };
        let mut text_bytes = 0;
        let headings = (range.first_column..=range.last_column)
            .map(|column| {
                let text = if existing_headers {
                    sheet
                        .cell(range.first_row, column)
                        .map_or("", |cell| cell.text.as_str())
                } else {
                    ""
                };
                text_bytes += text.len();
                if text_bytes > MAX_CELL_TEXT_BYTES - self.text_bytes {
                    return Err(HostError::new(28, "VBA table header text limit exceeded"));
                }
                Ok(text.to_owned())
            })
            .collect::<Result<Vec<_>, _>>()?;
        let columns = crate::table_edit::headings(&headings);
        if columns.iter().any(|heading| {
            heading.chars().any(char::is_control) || heading.contains(['\u{FFFE}', '\u{FFFF}'])
        }) {
            return Err(HostError::new(
                1004,
                "The source contains an unsupported table header",
            ));
        }
        let edits = columns
            .iter()
            .enumerate()
            .filter_map(|(offset, heading)| {
                let column = range.first_column + offset as u32;
                let row = range.first_row;
                if existing_headers
                    && sheet.cell(row, column).is_some_and(|cell| {
                        cell.formula.is_none()
                            && matches!(&cell.value, CellValue::Text(value) if value == heading)
                    })
                {
                    return None;
                }
                Some(CellEdit {
                    row,
                    column,
                    input: CellInput::Value(CellValue::Text(heading.clone())),
                })
            })
            .collect::<Vec<_>>();
        let bytes = columns.iter().map(String::len).sum::<usize>();
        if bytes > MAX_CELL_TEXT_BYTES - self.text_bytes {
            return Err(HostError::new(28, "VBA table header text limit exceeded"));
        }
        let name = next_table_name(self.staged.presentation())?;
        let object = self.ranges.tables.object(worksheet, name.clone())?;
        let table = SheetTable {
            name,
            object_name: None,
            range,
            header_rows: 1,
            totals_rows: 0,
            columns,
            style: Some(TableStyleInfo {
                name: style,
                row_stripes: true,
                ..Default::default()
            }),
            filter: Some(AutoFilter {
                buttons: Default::default(),
                range,
                columns: Vec::new(),
            }),
            totals: Vec::new(),
        };
        let command = SheetCommand::SetTable {
            sheet: worksheet,
            index,
            table: Some(table),
            cells: Vec::new(),
        };
        if !existing_headers {
            insert_commands.push(Command::Sheet(SheetCommand::SetCells {
                sheet: worksheet,
                edits,
            }));
            insert_commands.push(Command::Sheet(command));
            self.apply_cell_edits(
                worksheet,
                Some(&[header_row]),
                Vec::new(),
                bytes,
                insert_commands,
            )?;
            self.writes += insert_writes;
        } else if edits.is_empty() {
            self.execute_recalculating(command)?;
            self.text_bytes += bytes;
            self.writes += 1;
        } else {
            let targets = ibis_doc_model::sheet::ranges_from_cells(
                edits.iter().map(|edit| (edit.row, edit.column)).collect(),
            );
            self.apply_cell_edits(
                worksheet,
                Some(&targets),
                edits,
                bytes,
                vec![Command::Sheet(command)],
            )?;
        }
        Ok(Some(object))
    }
}

fn contains_movable_shape(slide: &Slide, sheet: &Sheet, header: CellRange) -> bool {
    let start = |lengths: &[i64], index: u32| lengths.iter().take(index as usize).sum::<i64>();
    let left = start(&sheet.columns, header.first_column);
    let right = if header.last_column as usize + 1 >= sheet.columns.len() {
        i64::MAX
    } else {
        start(&sheet.columns, header.last_column + 1)
    };
    let top = start(&sheet.rows, header.first_row);
    slide.shapes.iter().any(|shape| {
        !matches!(shape.kind, ShapeKind::Sheet(_))
            && slide.shape_placements.get(&shape.id) != Some(&ObjectPlacement::Free)
            && shape.frame.x < right
            && shape.frame.right() > left
            && shape.frame.bottom() > top
    })
}

fn next_table_name(book: &Presentation) -> Result<String, HostError> {
    let workbook = book
        .workbook
        .as_ref()
        .ok_or_else(|| HostError::new(1004, "Workbook is unavailable"))?;
    let mut used = workbook
        .names
        .iter()
        .map(|name| name.name.to_lowercase())
        .collect::<HashSet<_>>();
    used.extend(
        book.slides
            .iter()
            .filter_map(ibis_doc_model::sheet_calc::sheet_of_slide)
            .map(|sheet| sheet.as_ref())
            .chain(
                workbook
                    .sheets
                    .iter()
                    .filter_map(|sheet| sheet.hidden.as_deref()),
            )
            .flat_map(|sheet| sheet.tables.iter().map(|table| table.name.to_lowercase())),
    );
    for number in 1..=used.len() + 1 {
        let name = format!("Table{number}");
        if !used.contains(&name.to_lowercase()) {
            return Ok(name);
        }
    }
    Err(HostError::new(1004, "No worksheet table name is available"))
}

fn table_style(value: Option<&Value>) -> Result<String, HostError> {
    let requested = match value {
        None | Some(Value::Missing) => return Ok("TableStyleMedium2".into()),
        Some(Value::Text(text)) => text.to_ascii_lowercase(),
        _ => return Err(HostError::new(13, "TableStyleName requires a string")),
    };
    for (canonical, prefix, max) in [
        ("TableStyleLight", "tablestylelight", 21),
        ("TableStyleMedium", "tablestylemedium", 28),
        ("TableStyleDark", "tablestyledark", 11),
    ] {
        if let Some(index) = requested
            .strip_prefix(prefix)
            .and_then(|index| index.parse::<u32>().ok())
            && (1..=max).contains(&index)
        {
            return Ok(format!("{canonical}{index}"));
        }
    }
    Err(HostError::new(
        1004,
        "TableStyleName is not a supported built-in table style",
    ))
}

#[cfg(test)]
mod tests {
    use crate::vba_host::run_workbook_macro;
    use ibis_doc_model::{Document, sheet_calc::sheet_of_slide};
    use ibis_formats::{Kind, SaveOptions, blank_file, open};

    #[test]
    fn vba_list_objects_add_writes_an_actual_xlsx_table_and_converts_only_headings() {
        let workbook = open(blank_file(Kind::Workbook).unwrap()).unwrap();
        let mut document = Document::new(workbook.presentation);
        let worksheet = document.presentation().slides[0].id;
        let source = r#"
Option Explicit
Sub Seed()
    Range("B2:D2").Value2 = Array("Amount", "amount", 7)
    Range("D2").NumberFormat = "0.00"
    Range("B3").Value2 = 2
    Range("B4").Value2 = 3
    Range("C3").Formula = "=B3*2"
    Names.Add "Table1", "=Sheet1!$A$1"
End Sub
Sub CreateTable()
    Dim sourceType As Excel.XlListObjectSourceType, table As Excel.ListObject
    sourceType = xlSrcRange
    Set table = ActiveSheet.ListObjects.Add(XlListObjectHasHeaders:=xlYes, Source:=Range("B2:D4"), SourceType:=sourceType, TableStyleName:="TableStyleDark2")
    Debug.Print TypeName(table), table.Name, table.Range.Address, table.ListRows.Count
    Range("F2").Formula = "=SUM(Table2[Amount])"
    On Error Resume Next
    ActiveSheet.ListObjects.Add xlSrcRange, Range("B2:D3"), , xlYes
    Debug.Print Err.Number
    Err.Clear
    ActiveSheet.ListObjects.Add xlSrcRange, Range("G2:H3"), True, xlYes
    Debug.Print Err.Number, ActiveSheet.ListObjects.Count
End Sub
Sub ReadTable()
    Dim table As ListObject
    Set table = ActiveSheet.ListObjects(1)
    Debug.Print table.Name, table.ListColumns(1).Name, table.ListColumns(2).Name, table.ListColumns(3).Name
    Debug.Print Range("C3").Formula, Range("C3").Value2, Range("F2").Value2, VarType(Range("D2").Value2)
End Sub
"#;
        let run = |doc: &mut Document, sheet, name: &str| {
            run_workbook_macro(doc, sheet, source, name, &[]).unwrap()
        };
        run(&mut document, worksheet, "Seed");
        let undo = document.undo_len();
        assert_eq!(
            run(&mut document, worksheet, "CreateTable").immediate_output,
            ["ListObject\tTable2\t$B$2:$D$4\t2", "1004", "1004\t1",]
        );
        let expected = ["Table2\tAmount\tamount2\t7.00", "=B3*2\t4\t5\t8"];
        assert_eq!(
            run(&mut document, worksheet, "ReadTable").immediate_output,
            expected
        );
        let bytes = workbook
            .source
            .save(document.presentation(), SaveOptions::default())
            .unwrap();
        let mut reopened = Document::new(open(bytes).unwrap().presentation);
        let entry = &reopened.presentation().slides[0];
        let sheet = entry.id;
        let table = &sheet_of_slide(entry).unwrap().tables[0];
        assert_eq!(table.style.as_ref().unwrap().name, "TableStyleDark2");
        assert!(table.filter.is_some());
        assert_eq!(
            run(&mut reopened, sheet, "ReadTable").immediate_output,
            expected
        );
        assert_eq!(document.undo_len(), undo + 1);
        assert!(document.undo());
        let original = sheet_of_slide(&document.presentation().slides[0]).unwrap();
        assert!(original.tables.is_empty());
        assert_eq!(original.cell(1, 2).unwrap().text, "amount");
    }

    #[test]
    fn vba_table_header_probe_covers_empty_and_occupied_cells_above_the_source() {
        let source =
            include_str!("../../../../ibis-vba/tests/fixtures/worksheet_table_headers_parity.bas");
        for occupied in [false, true] {
            let workbook = open(blank_file(Kind::Workbook).unwrap()).unwrap();
            let mut document = Document::new(workbook.presentation);
            let sheet = document.presentation().slides[0].id;
            let result = run_workbook_macro(
                &mut document,
                sheet,
                source,
                "WorksheetTableHeadersParity",
                &[ibis_vba::Value::Boolean(occupied)],
            )
            .unwrap();
            let above = if occupied { "above\tabove" } else { "above\t" };
            assert_eq!(
                result.immediate_output,
                [
                    "ranges\t$B$2:$C$4\t$B$2:$C$2\t$B$3:$C$4",
                    above,
                    "source\t5\t=B3+1\t7",
                    "adjacent\tbelow\toutside",
                ]
            );
        }
    }

    #[test]
    fn vba_list_objects_add_inserts_missing_headers_with_undo_and_xlsx_round_trip() {
        let workbook = open(blank_file(Kind::Workbook).unwrap()).unwrap();
        let mut document = Document::new(workbook.presentation);
        let worksheet = document.presentation().slides[0].id;
        let source = r#"
Option Explicit
Sub Seed()
    Range("A1").Value2 = 1
    Range("B2").Value2 = 5
    Range("B2").NumberFormat = "0.00"
    Range("C2").Formula = "=B2+$A$1"
    Range("B3").Value2 = 7
    Range("B4").Value2 = "Below"
    Range("D2").Value2 = "Outside"
    Range("F2").Formula = "=SUM(B2:B3)"
    Names.Add "OriginalData", "=Sheet1!$B$2:$B$3"
End Sub
Sub CreateTable()
    Dim table As ListObject
    Set table = ActiveSheet.ListObjects.Add(xlSrcRange, Range("B2:C3"), , xlNo)
    Debug.Print table.HeaderRowRange.Address, table.DataBodyRange.Address
End Sub
Sub CheckShift()
    Debug.Print Range("B2").Value2, Range("C2").Value2, Range("B3").Value2, Range("B3").NumberFormat
    Debug.Print Range("C3").Formula, Range("C3").Value2, Range("B4").Value2, Range("B5").Value2, Range("D2").Value2
    Debug.Print Range("F2").Formula, Range("F2").Value2, Range("OriginalData").Address
End Sub
Sub AddObstacle()
    Range("B6").NoteText Text:="Preserve"
End Sub
Sub CatchFailure()
    On Error Resume Next
    ActiveSheet.ListObjects.Add xlSrcRange, Range("B2:C3"), , xlNo
    Debug.Print Err.Number, ActiveSheet.ListObjects.Count, Range("B2").Value2, Range("B4").Value2
    Debug.Print Range("B6").NoteText, Range("F2").Formula
End Sub
Sub Abort()
    ActiveSheet.ListObjects.Add xlSrcRange, Range("B2:C3"), , xlNo
    Err.Raise 5
End Sub
"#;
        let run = |doc: &mut Document, sheet, name: &str| {
            run_workbook_macro(doc, sheet, source, name, &[])
                .unwrap()
                .immediate_output
        };
        run(&mut document, worksheet, "Seed");
        let undo = document.undo_len();
        assert!(run_workbook_macro(&mut document, worksheet, source, "Abort", &[]).is_err());
        assert_eq!(document.undo_len(), undo);
        assert_eq!(
            run(&mut document, worksheet, "CreateTable"),
            ["$B$2:$C$2\t$B$3:$C$4"]
        );
        let output = run(&mut document, worksheet, "CheckShift");
        assert_eq!(
            output[0].split('\t').skip(2).collect::<Vec<_>>(),
            ["5", "0.00"]
        );
        assert_eq!(output[1], "=B3+$A$1\t6\t7\tBelow\tOutside");
        assert_eq!(output[2], "=SUM(B3:B4)\t12\t$B$3:$B$4");
        let bytes = workbook
            .source
            .save(document.presentation(), SaveOptions::default())
            .unwrap();
        let mut reopened = Document::new(open(bytes).unwrap().presentation);
        let reopened_sheet = reopened.presentation().slides[0].id;
        assert_eq!(run(&mut reopened, reopened_sheet, "CheckShift"), output);
        assert_eq!(document.undo_len(), undo + 1);
        assert!(document.undo());
        run(&mut document, worksheet, "AddObstacle");
        let undo = document.undo_len();
        assert_eq!(
            run(&mut document, worksheet, "CatchFailure"),
            ["1004\t0\t5\tBelow", "Preserve\t=SUM(B2:B3)"]
        );
        assert_eq!(document.undo_len(), undo);
    }
}
