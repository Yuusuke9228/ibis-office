// SPDX-License-Identifier: AGPL-3.0-only

//! `Workbook.PrintOut`, `Worksheet.PrintOut` and `PrintPreview`.
//!
//! Like Save, a macro does not print by itself: it records a request that the
//! editor carries out through ファイル > 印刷 once the macro returns, so the
//! sheet's page setup, BeforePrint and the system print dialog apply as for
//! ⌘P. `PrintToFile:=True, PrToFileName:="x.pdf"` writes the PDF at once,
//! through the same path and folder policy as ExportAsFixedFormat.

use ibis_doc_model::SlideId;

use super::{HostError, Value, WorksheetHost};

pub(super) const PARAMETERS: &[&str] = &[
    "from",
    "to",
    "copies",
    "preview",
    "activeprinter",
    "printtofile",
    "collate",
    "prtofilename",
    "ignoreprintareas",
];

/// What the editor prints when the macro returns.
#[derive(Clone, Copy, Debug, PartialEq, Eq)]
pub(crate) struct VbaPrintRequest {
    /// `None`: the whole workbook.
    pub(crate) sheet: Option<SlideId>,
    /// Show the print settings first (`Preview:=True` / `PrintPreview`).
    pub(crate) preview: bool,
}

fn present(arguments: &[Value], index: usize) -> Option<&Value> {
    arguments
        .get(index)
        .filter(|value| !matches!(value, Value::Missing))
}

fn flag(value: Option<&Value>) -> Result<bool, HostError> {
    value.map_or(Ok(false), |value| {
        super::application_environment::boolean(value, "PrintOut")
    })
}

impl WorksheetHost<'_> {
    /// `PrintOut([From], [To], [Copies], [Preview], [ActivePrinter], [PrintToFile], [Collate], [PrToFileName], [IgnorePrintAreas])`.
    pub(super) fn print_out(
        &mut self,
        sheet: Option<SlideId>,
        arguments: &[Value],
    ) -> Result<Option<Value>, HostError> {
        if arguments.len() > PARAMETERS.len() {
            return Err(HostError::new(450, "Too many PrintOut arguments"));
        }
        let copies = present(arguments, 2)
            .map(|value| {
                value
                    .worksheet_number()
                    .ok_or_else(|| HostError::new(13, "Copies requires a number"))
            })
            .transpose()?;
        if copies.is_some_and(|copies| !copies.is_finite() || copies.round_ties_even() != 1.0) {
            return Err(HostError::new(1004, "Only one copy is supported"));
        }
        if present(arguments, 4).is_some() {
            return Err(HostError::new(
                1004,
                "Choose the printer in the print dialog; ActivePrinter is not supported",
            ));
        }
        let preview = flag(present(arguments, 3))?;
        let _collate = flag(present(arguments, 6))?;
        if flag(present(arguments, 5))? {
            if preview {
                return Err(HostError::new(1004, "Cannot preview a file export"));
            }
            #[cfg(not(target_family = "wasm"))]
            {
                let name = present(arguments, 7)
                    .ok_or_else(|| HostError::new(1004, "PrintToFile requires PrToFileName"))?
                    .clone();
                let missing = Value::Missing;
                let export = [
                    Value::Long(0),
                    name,
                    missing.clone(),
                    missing.clone(),
                    present(arguments, 8).cloned().unwrap_or(missing.clone()),
                    present(arguments, 0).cloned().unwrap_or(missing.clone()),
                    present(arguments, 1).cloned().unwrap_or(missing),
                ];
                self.export_as_fixed_format(sheet, None, &export)?;
                return Ok(Some(Value::Empty));
            }
            #[cfg(target_family = "wasm")]
            return Err(HostError::new(
                70,
                "Printing to a file is unavailable in the browser",
            ));
        }
        if present(arguments, 0).is_some()
            || present(arguments, 1).is_some()
            || flag(present(arguments, 8))?
        {
            return Err(HostError::new(
                1004,
                "Choose pages and print areas in the print dialog",
            ));
        }
        self.request_print(VbaPrintRequest { sheet, preview })
    }

    /// `PrintPreview([EnableChanges])`.
    pub(super) fn print_preview(
        &mut self,
        sheet: Option<SlideId>,
        arguments: &[Value],
    ) -> Result<Option<Value>, HostError> {
        if arguments.len() > 1 {
            return Err(HostError::new(450, "Too many PrintPreview arguments"));
        }
        if present(arguments, 0).is_some() && !flag(present(arguments, 0))? {
            return Err(HostError::new(1004, "Read-only preview is unavailable"));
        }
        self.request_print(VbaPrintRequest {
            sheet,
            preview: true,
        })
    }

    fn request_print(&mut self, request: VbaPrintRequest) -> Result<Option<Value>, HostError> {
        if !crate::shell::host::print_allowed() {
            return Err(HostError::new(70, "Printing is disabled"));
        }
        if self.debugger.is_some() {
            return Err(HostError::new(70, "Workbook copy debugging does not print"));
        }
        if self.caller.is_some() || self.calculating_project.is_some() || self.ranges.isolated_addin
        {
            return Err(HostError::new(
                1004,
                "PrintOut is unavailable in this execution context",
            ));
        }
        self.ranges.save_requests.request_print(request)?;
        Ok(Some(Value::Empty))
    }
}

#[cfg(test)]
mod tests {
    use super::super::workbook_save::VbaSaveRequests;
    use super::VbaPrintRequest;
    use ibis_doc_model::Document;
    use ibis_formats::{Kind, blank};

    fn run(
        document: &mut Document,
        source: Option<ibis_formats::Source>,
        requests: Option<&VbaSaveRequests>,
        code: &str,
    ) -> Vec<String> {
        let sheet = document.presentation().slides[0].id;
        let runner = super::super::WorkbookMacro::load(code).unwrap();
        let mut runner = runner;
        runner.set_workbook_source(source.map(Into::into));
        if let Some(requests) = requests {
            runner.share_save_requests(requests.clone());
            requests.begin();
        }
        runner
            .invoke(document, sheet, "Main", &[])
            .unwrap()
            .immediate_output
    }

    #[test]
    fn print_out_records_the_sheet_or_workbook_for_the_editor() {
        let folder = tempfile::tempdir().unwrap();
        let bytes = ibis_formats::blank_file(Kind::Workbook).unwrap();
        std::fs::write(folder.path().join("Book.xlsx"), &bytes).unwrap();
        let existing = folder.path().join("Direct.pdf");
        std::fs::write(&existing, b"original").unwrap();
        let opened = ibis_formats::open(bytes).unwrap();
        let mut document = Document::new(opened.presentation);
        document.set_file(Some(
            folder
                .path()
                .join("Book.xlsx")
                .to_string_lossy()
                .into_owned(),
        ));
        let sheet = document.presentation().slides[0].id;
        let requests = VbaSaveRequests::default();
        let output = run(
            &mut document,
            Some(opened.source),
            Some(&requests),
            r#"
Sub Main()
    ActiveSheet.PrintOut Copies:=1
    On Error Resume Next
    ActiveSheet.PrintOut ActivePrinter:="Office"
    Debug.Print Err.Number
    Err.Clear
    ActiveSheet.PrintOut PrintToFile:=True
    Debug.Print Err.Number
    Err.Clear
    ActiveSheet.ExportAsFixedFormat Type:=xlTypePDF, FileName:="Direct.pdf"
    Debug.Print Err.Number
    Err.Clear
    ActiveSheet.PrintOut PrintToFile:=True, PrToFileName:="Direct.pdf"
    Debug.Print Err.Number
End Sub
"#,
        );
        // PrintToFile publishes through ExportAsFixedFormat (the PDF writer is the app binary).
        assert_eq!(output, ["1004", "1004", "58", "58"]);
        assert_eq!(std::fs::read(existing).unwrap(), b"original");
        requests.finish();
        assert_eq!(
            requests.take_print(),
            Some(VbaPrintRequest {
                sheet: Some(sheet),
                preview: false
            })
        );

        let output = run(
            &mut document,
            None,
            Some(&requests),
            r#"Sub Main()
On Error Resume Next
ActiveSheet.PrintOut Copies:=2
Debug.Print Err.Number
Err.Clear
ActiveSheet.PrintOut From:=2
Debug.Print Err.Number
Err.Clear
ActiveSheet.PrintPreview
Debug.Print Err.Number
ThisWorkbook.PrintOut
Debug.Print Err.Number
End Sub"#,
        );
        assert_eq!(output, ["1004", "1004", "0", "1004"]);
        requests.finish();
        assert_eq!(
            requests.take_print(),
            Some(VbaPrintRequest {
                sheet: Some(sheet),
                preview: true
            })
        );
        run(
            &mut document,
            None,
            Some(&requests),
            "Sub Main()\nThisWorkbook.PrintOut Preview:=True\nEnd Sub",
        );
        requests.finish();
        assert_eq!(
            requests.take_print(),
            Some(VbaPrintRequest {
                sheet: None,
                preview: true
            })
        );
    }

    #[test]
    fn print_out_outside_an_editor_run_raises() {
        let mut document = Document::new(blank(Kind::Workbook));
        let output = run(
            &mut document,
            None,
            None,
            "Sub Main()\nOn Error Resume Next\nActiveSheet.PrintOut\nDebug.Print Err.Number\nEnd Sub",
        );
        assert_eq!(output, ["1004"]);
    }
}
