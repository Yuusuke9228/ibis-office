// SPDX-License-Identifier: AGPL-3.0-only

//! The built-in VBA engine's worksheet host.

use ibis_calc::formula::parser::{MAX_COLUMN, MAX_ROW, parse_cell};
use ibis_doc_model::sheet_calc::sheet_of_slide;
use ibis_doc_model::{
    CellEdit, CellInput, CellRange, CellValue, Command, Document, Sheet, SheetCommand, SlideId,
    cell_name,
};
use ibis_vba::{
    Evaluation, Host, HostError, Module, ObjectHandle, RuntimeError, Session, SourceError, Value,
    parse_module,
};
use std::{collections::BTreeMap, fmt};

const APPLICATION_OBJECT: ObjectHandle = ObjectHandle(u64::MAX);
const MAX_RANGE_OBJECTS: usize = 65_536;
const MAX_CELL_WRITES: usize = 4096;
const MAX_CELL_TEXT_BYTES: usize = 8 * 1024 * 1024;

#[derive(Debug)]
pub enum WorkbookMacroError {
    Source(SourceError),
    Runtime(RuntimeError),
    WorksheetUnavailable,
    Commit(String),
}

impl fmt::Display for WorkbookMacroError {
    fn fmt(&self, f: &mut fmt::Formatter<'_>) -> fmt::Result {
        match self {
            Self::Source(error) => error.fmt(f),
            Self::Runtime(error) => error.fmt(f),
            Self::WorksheetUnavailable => f.write_str("The macro requires an active worksheet"),
            Self::Commit(error) => f.write_str(error),
        }
    }
}

impl std::error::Error for WorkbookMacroError {}

/// Run caller-authorized source against the selected worksheet. Workbook edits
/// become visible together and use one undo step when the procedure succeeds.
pub fn run_workbook_macro(
    document: &mut Document,
    worksheet: SlideId,
    source: &str,
    name: &str,
    arguments: &[Value],
) -> Result<Evaluation, WorkbookMacroError> {
    WorkbookMacro::load(source)?.invoke(document, worksheet, name, arguments)
}

pub(crate) struct WorkbookMacro {
    session: Session,
    ranges: RangeObjects,
}

impl WorkbookMacro {
    pub(crate) fn load(source: &str) -> Result<Self, WorkbookMacroError> {
        Self::load_with_classes(source, &[])
    }

    pub(crate) fn load_with_classes(
        source: &str,
        classes: &[(&str, Module)],
    ) -> Result<Self, WorkbookMacroError> {
        let module = parse_module(source).map_err(WorkbookMacroError::Source)?;
        let session = module
            .load_with_classes(classes)
            .map_err(WorkbookMacroError::Runtime)?;
        Ok(Self {
            session,
            ranges: RangeObjects::default(),
        })
    }

    pub(crate) fn has_procedure(&self, name: &str) -> bool {
        self.session.has_procedure(name)
    }

    pub(crate) fn invoke(
        &mut self,
        document: &mut Document,
        worksheet: SlideId,
        name: &str,
        arguments: &[Value],
    ) -> Result<Evaluation, WorkbookMacroError> {
        self.invoke_entry(document, worksheet, name, arguments, None, &mut true, false)
    }

    pub(crate) fn invoke_event(
        &mut self,
        document: &mut Document,
        worksheet: SlideId,
        name: &str,
        target: Option<CellRange>,
        events_enabled: &mut bool,
        amend: bool,
    ) -> Result<Evaluation, WorkbookMacroError> {
        self.invoke_entry(
            document,
            worksheet,
            name,
            &[],
            target,
            events_enabled,
            amend,
        )
    }

    #[allow(clippy::too_many_arguments)]
    fn invoke_entry(
        &mut self,
        document: &mut Document,
        worksheet: SlideId,
        name: &str,
        arguments: &[Value],
        target: Option<CellRange>,
        events_enabled: &mut bool,
        amend: bool,
    ) -> Result<Evaluation, WorkbookMacroError> {
        let mut host = WorksheetHost {
            staged: Document::new(document.presentation().clone()),
            worksheet,
            commands: Vec::new(),
            ranges: &mut self.ranges,
            writes: 0,
            text_bytes: 0,
            events_enabled,
        };
        if host.sheet(worksheet).is_err() {
            return Err(WorkbookMacroError::WorksheetUnavailable);
        }
        let target = target
            .map(|range| host.range_object(range))
            .transpose()
            .map_err(|error| {
                WorkbookMacroError::Runtime(RuntimeError {
                    number: error.number,
                    range: None,
                    message: error.message,
                })
            })?
            .flatten();
        let result = self
            .session
            .invoke_with_host(
                name,
                target.as_ref().map_or(arguments, std::slice::from_ref),
                &mut host,
            )
            .map_err(WorkbookMacroError::Runtime)?;
        if !host.commands.is_empty() {
            let result = if amend {
                document.amend_last(host.commands)
            } else {
                document.execute(host.commands)
            };
            result.map_err(|error| WorkbookMacroError::Commit(error.to_string()))?;
        }
        Ok(result)
    }
}

#[derive(Default)]
struct RangeObjects {
    entries: Vec<(SlideId, CellRange)>,
    by_address: BTreeMap<(SlideId, u32, u32, u32, u32), ObjectHandle>,
}

struct WorksheetHost<'a> {
    staged: Document,
    worksheet: SlideId,
    commands: Vec<Command>,
    ranges: &'a mut RangeObjects,
    writes: usize,
    text_bytes: usize,
    events_enabled: &'a mut bool,
}

impl WorksheetHost<'_> {
    fn sheet(&self, worksheet: SlideId) -> Result<&Sheet, HostError> {
        self.staged
            .presentation()
            .slide(worksheet)
            .and_then(sheet_of_slide)
            .map(std::sync::Arc::as_ref)
            .ok_or_else(|| HostError::new(1004, "Worksheet is unavailable"))
    }

    fn range_object(&mut self, range: CellRange) -> Result<Option<Value>, HostError> {
        let key = (
            self.worksheet,
            range.first_row,
            range.first_column,
            range.last_row,
            range.last_column,
        );
        if let Some(handle) = self.ranges.by_address.get(&key) {
            return Ok(Some(Value::Object(*handle)));
        }
        if self.ranges.entries.len() >= MAX_RANGE_OBJECTS {
            return Err(HostError::new(
                28,
                "VBA worksheet range object limit exceeded",
            ));
        }
        let handle = ObjectHandle(self.ranges.entries.len() as u64);
        self.ranges.entries.push((self.worksheet, range));
        self.ranges.by_address.insert(key, handle);
        Ok(Some(Value::Object(handle)))
    }

    fn range(&self, handle: ObjectHandle) -> Result<(SlideId, CellRange), HostError> {
        let (sheet, range) = usize::try_from(handle.0)
            .ok()
            .and_then(|index| self.ranges.entries.get(index).copied())
            .ok_or_else(|| HostError::new(91, "The worksheet range is unavailable"))?;
        self.sheet(sheet)?;
        Ok((sheet, range))
    }

    fn range_endpoint(&self, value: &Value) -> Result<CellRange, HostError> {
        match value {
            Value::Text(address) => parse_range(address),
            Value::Object(handle) => {
                let (sheet, range) = self.range(*handle)?;
                if sheet != self.worksheet {
                    return Err(HostError::new(
                        1004,
                        "Range endpoints must be on the active worksheet",
                    ));
                }
                Ok(range)
            }
            _ => Err(HostError::new(
                13,
                "Expected a range address or a Range object",
            )),
        }
    }

    fn write_range(
        &mut self,
        worksheet: SlideId,
        range: CellRange,
        input: CellInput,
    ) -> Result<(), HostError> {
        let count = range_count(range);
        if count > (MAX_CELL_WRITES - self.writes) as u64 {
            return Err(HostError::new(28, "VBA cell write limit exceeded"));
        }
        let text_bytes = match &input {
            CellInput::Value(CellValue::Text(text)) => text.len().saturating_mul(count as usize),
            _ => 0,
        };
        if text_bytes > MAX_CELL_TEXT_BYTES - self.text_bytes {
            return Err(HostError::new(14, "VBA cell text budget exceeded"));
        }
        let sheet = self.sheet(worksheet)?;
        let mut edits = Vec::with_capacity(count as usize);
        for row in range.first_row..=range.last_row {
            for column in range.first_column..=range.last_column {
                ensure_writable(sheet, row, column)?;
                edits.push(CellEdit {
                    row,
                    column,
                    input: input.clone(),
                });
            }
        }
        let command = Command::Sheet(SheetCommand::SetCells {
            sheet: worksheet,
            edits,
        });
        self.staged
            .execute(vec![command.clone()])
            .map_err(|error| HostError::new(1004, error.to_string()))?;
        self.commands.push(command);
        self.writes += count as usize;
        self.text_bytes += text_bytes;
        Ok(())
    }
}

fn corners(row: u32, column: u32, end_row: u32, end_column: u32) -> CellRange {
    CellRange {
        first_row: row.min(end_row),
        first_column: column.min(end_column),
        last_row: row.max(end_row),
        last_column: column.max(end_column),
    }
}

fn parse_range(address: &str) -> Result<CellRange, HostError> {
    let address = address.trim();
    let (first, last) = address.split_once(':').unwrap_or((address, address));
    let first = parse_cell(first);
    let last = parse_cell(last);
    match (first, last) {
        (Some(first), Some(last)) => Ok(corners(first.row, first.column, last.row, last.column)),
        _ => Err(HostError::new(
            1004,
            "Expected an A1 cell or rectangular address",
        )),
    }
}

fn range_count(range: CellRange) -> u64 {
    u64::from(range.last_row - range.first_row + 1)
        * u64::from(range.last_column - range.first_column + 1)
}

fn absolute_address(row: u32, column: u32) -> String {
    let address = cell_name(column, row);
    let number = address
        .find(|character: char| character.is_ascii_digit())
        .expect("a formatted cell name contains a row number");
    let (letters, digits) = address.split_at(number);
    format!("${letters}${digits}")
}

fn ensure_writable(sheet: &Sheet, row: u32, column: u32) -> Result<(), HostError> {
    let style = sheet
        .cell(row, column)
        .and_then(|cell| sheet.styles.get(cell.style as usize));
    if sheet.protection.is_some() && style.is_none_or(|style| !style.unlocked) {
        return Err(HostError::new(1004, "The worksheet cell is locked"));
    }
    if sheet.merge_at(row, column).is_some()
        || sheet.spills.values().any(|range| {
            (range.first_column != range.last_column || range.first_row != range.last_row)
                && (range.first_row..=range.last_row).contains(&row)
                && (range.first_column..=range.last_column).contains(&column)
        })
    {
        return Err(HostError::new(
            1004,
            "The write intersects merged or spilled cells",
        ));
    }
    Ok(())
}

fn excel_index(value: &Value, maximum: u32) -> Result<u32, HostError> {
    let value = match *value {
        Value::Integer(value) => f64::from(value),
        Value::Long(value) => f64::from(value),
        Value::Double(value) => value,
        _ => return Err(HostError::new(13, "Expected a worksheet index")),
    };
    let value = value.round_ties_even();
    if (1.0..=f64::from(maximum + 1)).contains(&value) {
        Ok(value as u32 - 1)
    } else {
        Err(HostError::new(1004, "Cell index is outside the worksheet"))
    }
}

impl Host for WorksheetHost<'_> {
    fn object_type(&self, object: ObjectHandle) -> Option<&'static str> {
        if object == APPLICATION_OBJECT {
            Some("Application")
        } else {
            self.range(object).ok().map(|_| "Range")
        }
    }

    fn global(&mut self, name: &str, arguments: &[Value]) -> Result<Option<Value>, HostError> {
        match (name, arguments) {
            ("application", []) => Ok(Some(Value::Object(APPLICATION_OBJECT))),
            ("range", [Value::Text(address)]) => self.range_object(parse_range(address)?),
            ("range", [start, end]) => {
                let start = self.range_endpoint(start)?;
                let end = self.range_endpoint(end)?;
                let range = CellRange {
                    first_row: start.first_row.min(end.first_row),
                    first_column: start.first_column.min(end.first_column),
                    last_row: start.last_row.max(end.last_row),
                    last_column: start.last_column.max(end.last_column),
                };
                self.range_object(range)
            }
            ("cells", [row, column]) => {
                let row = excel_index(row, MAX_ROW)?;
                let column = excel_index(column, MAX_COLUMN)?;
                self.range_object(corners(row, column, row, column))
            }
            ("range" | "cells", _) => Err(HostError::new(450, "Invalid worksheet arguments")),
            _ => Ok(None),
        }
    }

    fn member(
        &mut self,
        object: ObjectHandle,
        name: &str,
        arguments: &[Value],
    ) -> Result<Option<Value>, HostError> {
        if object == APPLICATION_OBJECT {
            return Ok((name == "enableevents" && arguments.is_empty())
                .then(|| Value::Boolean(*self.events_enabled)));
        }
        let (worksheet, range) = self.range(object)?;
        if !arguments.is_empty() {
            return Err(HostError::new(450, "These Range members take no arguments"));
        }
        let cell_count = range_count(range);
        let (row, column) = (range.first_row, range.first_column);
        match name {
            "address" => {
                let mut address = absolute_address(row, column);
                if cell_count > 1 {
                    address.push(':');
                    address.push_str(&absolute_address(range.last_row, range.last_column));
                }
                return Ok(Some(Value::Text(address)));
            }
            "count" => {
                let count = i32::try_from(cell_count)
                    .map_err(|_| HostError::new(6, "Range.Count overflow"))?;
                return Ok(Some(Value::Long(count)));
            }
            "countlarge" => return Ok(Some(Value::Double(cell_count as f64))),
            "clearcontents" => {
                self.write_range(worksheet, range, CellInput::Clear)?;
                return Ok(Some(Value::Empty));
            }
            "value" | "value2" => {}
            _ => return Ok(None),
        }
        if cell_count != 1 {
            return Err(HostError::new(
                1004,
                "Reading a multi-cell value requires a VBA array",
            ));
        }
        let sheet = self.sheet(worksheet)?;
        let value = sheet.cell(row, column).map(|cell| cell.value.clone());
        Ok(Some(match value {
            None | Some(CellValue::Empty) => Value::Empty,
            Some(CellValue::Bool(value)) => Value::Boolean(value),
            Some(CellValue::Number(value)) => Value::Double(value),
            Some(CellValue::Text(value)) => Value::Text(value),
            Some(CellValue::Error(_)) => {
                return Err(HostError::new(
                    13,
                    "Cell error values are unavailable in this runtime",
                ));
            }
        }))
    }

    fn set_member(
        &mut self,
        object: ObjectHandle,
        name: &str,
        arguments: &[Value],
        value: Value,
    ) -> Result<(), HostError> {
        if object == APPLICATION_OBJECT {
            if name != "enableevents" || !arguments.is_empty() {
                return Err(HostError::new(
                    438,
                    "Application property unavailable for assignment",
                ));
            }
            *self.events_enabled = match value {
                Value::Boolean(value) => value,
                Value::Integer(value) => value != 0,
                Value::Long(value) => value != 0,
                Value::Double(value) => value != 0.,
                _ => {
                    return Err(HostError::new(
                        13,
                        "Application.EnableEvents requires a Boolean value",
                    ));
                }
            };
            return Ok(());
        }
        if !matches!(name, "value" | "value2") || !arguments.is_empty() {
            return Err(HostError::new(
                438,
                "Cell property is unavailable for assignment",
            ));
        }
        let (worksheet, range) = self.range(object)?;
        let input = match value {
            Value::Empty => CellInput::Clear,
            Value::Integer(number) => CellInput::Value(CellValue::Number(f64::from(number))),
            Value::Long(number) => CellInput::Value(CellValue::Number(f64::from(number))),
            Value::Double(number) if number.is_finite() => {
                CellInput::Value(CellValue::Number(number))
            }
            Value::Boolean(value) => CellInput::Value(CellValue::Bool(value)),
            Value::Text(text) => CellInput::Value(CellValue::Text(text)),
            _ => return Err(HostError::new(13, "Unsupported worksheet value")),
        };
        self.write_range(worksheet, range, input)
    }
}

#[cfg(test)]
mod tests {
    use super::{WorkbookMacro, WorkbookMacroError, run_workbook_macro};
    use ibis_doc_model::{Document, sheet_calc::sheet_of_slide};
    use ibis_formats::{Kind, blank};

    #[test]
    fn independent_vba_worksheet_reads_pending_edits_and_undoes_one_macro() {
        let mut workbook = Document::new(blank(Kind::Workbook));
        let id = workbook.presentation().slides[0].id;
        let source = r#"
Option Explicit
Sub Run()
    Range("A1").Value2 = 7
    Cells(1, 2) = Range("A1") + 2
    Debug.Print Range("B1").Address, Cells(1, 2).Value2
End Sub
"#;
        let result = run_workbook_macro(&mut workbook, id, source, "Run", &[]).unwrap();
        assert_eq!(result.immediate_output, ["$B$1\t9"]);
        assert!(workbook.undo());
        let sheet = sheet_of_slide(workbook.presentation().slide(id).unwrap()).unwrap();
        assert!(sheet.cell(0, 0).is_none() && sheet.cell(0, 1).is_none());
    }

    #[test]
    fn independent_vba_worksheet_writes_and_clears_rectangles_in_one_undo_step() {
        let mut document = Document::new(blank(Kind::Workbook));
        let worksheet = document.presentation().slides[0].id;
        let source = r#"
Sub Main()
    Range(Cells(2, 2), Cells(1, 1)).Value2 = 9
    Range("A2:B2").ClearContents
    Debug.Print Range("$b$2:a1").Address, Range("A1:B2").Count, Cells(1, 2), Cells(2, 2)
    Debug.Print Range("A1:XFD1048576").CountLarge
End Sub
"#;
        let output = run_workbook_macro(&mut document, worksheet, source, "Main", &[]).unwrap();
        assert_eq!(
            output.immediate_output,
            ["$A$1:$B$2\t4\t9\t", "17179869184"]
        );
        let sheet = sheet_of_slide(document.presentation().slide(worksheet).unwrap()).unwrap();
        assert_eq!(
            sheet.cell(0, 0).unwrap().value,
            ibis_doc_model::CellValue::Number(9.0)
        );
        assert!(
            sheet
                .cell(1, 1)
                .is_none_or(|cell| cell.value == ibis_doc_model::CellValue::Empty)
        );
        assert_eq!(document.undo_len(), 1);
        assert!(document.undo());
        let sheet = sheet_of_slide(document.presentation().slide(worksheet).unwrap()).unwrap();
        assert!(sheet.cell(0, 0).is_none());
    }

    #[test]
    fn independent_vba_worksheet_refuses_overflow_and_range_writes_over_budget() {
        let mut document = Document::new(blank(Kind::Workbook));
        let worksheet = document.presentation().slides[0].id;
        for (statement, expected) in [
            ("Debug.Print Range(\"A1:XFD1048576\").Count", 6),
            ("Range(\"A1:A4097\") = 1", 28),
            ("Range(\"A1:B0\") = 1", 1004),
        ] {
            let source = format!("Sub Main()\nRange(\"B1\") = 2\n{statement}\nEnd Sub");
            let error =
                run_workbook_macro(&mut document, worksheet, &source, "Main", &[]).unwrap_err();
            assert!(
                matches!(error, WorkbookMacroError::Runtime(error) if error.number == expected)
            );
            assert_eq!(document.undo_len(), 0);
        }
        let text = "x".repeat(3000);
        let source = format!("Sub Main()\nRange(\"A1:A4096\") = \"{text}\"\nEnd Sub");
        let error = run_workbook_macro(&mut document, worksheet, &source, "Main", &[]).unwrap_err();
        assert!(matches!(error, WorkbookMacroError::Runtime(error) if error.number == 14));
        assert_eq!(document.undo_len(), 0);
    }

    #[test]
    fn independent_vba_worksheet_saved_range_remains_on_original_sheet() {
        let mut presentation = blank(Kind::Workbook);
        let first = presentation.slides[0].id;
        let mut other = presentation.slides[0].clone();
        let second = ibis_doc_model::SlideId(first.0 + 400);
        other.id = second;
        presentation.slides.push(other);
        let mut document = Document::new(presentation);
        let mut macro_session = WorkbookMacro::load(
            r#"
Option Explicit
Private retained As Object
Sub Remember()
    Set retained = Range("A1")
End Sub
Sub UseReference()
    Dim aliasRef As Object
    Set aliasRef = retained
    Debug.Print aliasRef Is retained
    Set retained = Nothing
    Debug.Print retained Is Nothing
    aliasRef.Value2 = 7
    Debug.Print aliasRef.Value2
End Sub
Sub BadReference()
    Debug.Print retained.Address
End Sub
"#,
        )
        .unwrap();
        macro_session
            .invoke(&mut document, first, "Remember", &[])
            .unwrap();
        let result = macro_session
            .invoke(&mut document, second, "UseReference", &[])
            .unwrap();
        assert_eq!(result.immediate_output, ["True", "True", "7"]);
        let first_sheet = sheet_of_slide(document.presentation().slide(first).unwrap()).unwrap();
        let second_sheet = sheet_of_slide(document.presentation().slide(second).unwrap()).unwrap();
        assert_eq!(
            first_sheet.cell(0, 0).unwrap().value,
            ibis_doc_model::CellValue::Number(7.0)
        );
        assert!(second_sheet.cell(0, 0).is_none());
        let error = macro_session
            .invoke(&mut document, second, "BadReference", &[])
            .unwrap_err();
        assert!(matches!(error, WorkbookMacroError::Runtime(error) if error.number == 91));
    }

    #[test]
    fn independent_vba_worksheet_retains_state_for_one_loaded_project() {
        let mut document = Document::new(blank(Kind::Workbook));
        let worksheet = document.presentation().slides[0].id;
        let source = r#"
Option Explicit
Private total As Long
Sub Main()
    total = total + 1
    Range("A1") = total
    Debug.Print total
End Sub
"#;
        let mut session = WorkbookMacro::load(source).unwrap();
        let mut isolated = WorkbookMacro::load(source).unwrap();
        for expected in ["1", "2"] {
            assert_eq!(
                session
                    .invoke(&mut document, worksheet, "Main", &[])
                    .unwrap()
                    .immediate_output,
                [expected]
            );
        }
        assert_eq!(
            isolated
                .invoke(&mut document, worksheet, "Main", &[])
                .unwrap()
                .immediate_output,
            ["1"]
        );
    }

    #[test]
    fn independent_vba_worksheet_discards_pending_edits_on_error() {
        let mut workbook = Document::new(blank(Kind::Workbook));
        let id = workbook.presentation().slides[0].id;
        let source = "Sub Run()\nRange(\"A1\").Value2 = 7\nRange(\"A2\").Value2 = 1 / 0\nEnd Sub";
        let error = run_workbook_macro(&mut workbook, id, source, "Run", &[]).unwrap_err();
        assert!(matches!(error, WorkbookMacroError::Runtime(error) if error.number == 11));
        let sheet = sheet_of_slide(workbook.presentation().slide(id).unwrap()).unwrap();
        assert!(sheet.cell(0, 0).is_none());
    }
}
