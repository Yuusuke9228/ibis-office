// SPDX-License-Identifier: AGPL-3.0-only

//! The built-in VBA engine's worksheet host.

use ibis_calc::formula::parser::{MAX_COLUMN, MAX_ROW, parse_cell};
use ibis_doc_model::sheet_calc::sheet_of_slide;
use ibis_doc_model::{
    CellEdit, CellInput, CellValue, Command, Document, Sheet, SheetCommand, SlideId, cell_name,
};
use ibis_vba::{
    Evaluation, Host, HostError, ObjectHandle, RuntimeError, Session, SourceError, Value,
    parse_module,
};
use std::fmt;

const MAX_CELL_WRITES: usize = 4096;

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
}

impl WorkbookMacro {
    pub(crate) fn load(source: &str) -> Result<Self, WorkbookMacroError> {
        let module = parse_module(source).map_err(WorkbookMacroError::Source)?;
        let session = module.load().map_err(WorkbookMacroError::Runtime)?;
        Ok(Self { session })
    }

    pub(crate) fn invoke(
        &mut self,
        document: &mut Document,
        worksheet: SlideId,
        name: &str,
        arguments: &[Value],
    ) -> Result<Evaluation, WorkbookMacroError> {
        let mut host = WorksheetHost {
            staged: Document::new(document.presentation().clone()),
            worksheet,
            commands: Vec::new(),
        };
        if host.sheet().is_err() {
            return Err(WorkbookMacroError::WorksheetUnavailable);
        }
        let result = self
            .session
            .invoke_with_host(name, arguments, &mut host)
            .map_err(WorkbookMacroError::Runtime)?;
        if !host.commands.is_empty() {
            document
                .execute(host.commands)
                .map_err(|error| WorkbookMacroError::Commit(error.to_string()))?;
        }
        Ok(result)
    }
}

struct WorksheetHost {
    staged: Document,
    worksheet: SlideId,
    commands: Vec<Command>,
}

impl WorksheetHost {
    fn sheet(&self) -> Result<&Sheet, HostError> {
        self.staged
            .presentation()
            .slide(self.worksheet)
            .and_then(sheet_of_slide)
            .map(std::sync::Arc::as_ref)
            .ok_or_else(|| HostError::new(1004, "Worksheet is unavailable"))
    }

    fn cell_object(row: u32, column: u32) -> Value {
        Value::Object(ObjectHandle((u64::from(row) << 32) | u64::from(column)))
    }

    fn coordinates(handle: ObjectHandle) -> Result<(u32, u32), HostError> {
        let row = (handle.0 >> 32) as u32;
        let column = handle.0 as u32;
        if row > MAX_ROW || column > MAX_COLUMN {
            return Err(HostError::new(
                1004,
                "Cell address is outside the worksheet",
            ));
        }
        Ok((row, column))
    }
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

impl Host for WorksheetHost {
    fn global(&mut self, name: &str, arguments: &[Value]) -> Result<Option<Value>, HostError> {
        match (name, arguments) {
            ("range", [Value::Text(address)]) => {
                let cell = parse_cell(address.trim())
                    .ok_or_else(|| HostError::new(1004, "Expected a single A1 cell address"))?;
                Ok(Some(Self::cell_object(cell.row, cell.column)))
            }
            ("cells", [row, column]) => Ok(Some(Self::cell_object(
                excel_index(row, MAX_ROW)?,
                excel_index(column, MAX_COLUMN)?,
            ))),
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
        let (row, column) = Self::coordinates(object)?;
        if !arguments.is_empty() {
            return Err(HostError::new(450, "Cell properties take no arguments"));
        }
        if name == "address" {
            let address = cell_name(column, row);
            let number = address
                .find(|character: char| character.is_ascii_digit())
                .ok_or_else(|| HostError::new(1004, "Invalid cell address"))?;
            let (letters, digits) = address.split_at(number);
            return Ok(Some(Value::Text(format!("${letters}${digits}"))));
        }
        if !matches!(name, "value" | "value2") {
            return Ok(None);
        }
        let sheet = self.sheet()?;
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
        if !matches!(name, "value" | "value2") || !arguments.is_empty() {
            return Err(HostError::new(
                438,
                "Cell property is unavailable for assignment",
            ));
        }
        if self.commands.len() >= MAX_CELL_WRITES {
            return Err(HostError::new(28, "VBA cell write limit exceeded"));
        }
        let (row, column) = Self::coordinates(object)?;
        let sheet = self.sheet()?;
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
        let command = Command::Sheet(SheetCommand::SetCells {
            sheet: self.worksheet,
            edits: vec![CellEdit { row, column, input }],
        });
        self.staged
            .execute(vec![command.clone()])
            .map_err(|error| HostError::new(1004, error.to_string()))?;
        self.commands.push(command);
        Ok(())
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
