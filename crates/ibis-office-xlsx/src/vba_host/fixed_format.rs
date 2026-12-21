// SPDX-License-Identifier: AGPL-3.0-only

use std::{
    path::{Path, PathBuf},
    process::{Command as Process, Stdio},
    time::{Duration, Instant},
};

use ibis_doc_model::{
    CellRange, Command, Document, SheetCommand, SlideId, sheet_calc::worksheet_by_id,
};
use ibis_vba::{HostError, Value};

use super::{WorksheetHost, address_flag, range_geometry_argument, workbook_input};

pub(super) const PARAMETERS: &[&str] = &[
    "type",
    "filename",
    "quality",
    "includedocproperties",
    "ignoreprintareas",
    "from",
    "to",
    "openafterpublish",
    "fixedformatextclassptr",
];

impl WorksheetHost<'_> {
    pub(super) fn export_as_fixed_format(
        &self,
        sheet: Option<SlideId>,
        area: Option<CellRange>,
        arguments: &[Value],
    ) -> Result<Option<Value>, HostError> {
        if arguments.len() > PARAMETERS.len() {
            return Err(HostError::new(
                450,
                "Too many ExportAsFixedFormat arguments",
            ));
        }
        let requested_type = range_geometry_argument(arguments.first())?
            .ok_or_else(|| HostError::new(449, "ExportAsFixedFormat requires Type"))?;
        if requested_type != 0 {
            return Err(HostError::new(
                438,
                "Only PDF fixed-format export is available",
            ));
        }
        if self.debugger.is_some() || !crate::shell::host::export_allowed("pdf") {
            return Err(HostError::new(
                70,
                "PDF export is disabled in this workbook",
            ));
        }
        if range_geometry_argument(arguments.get(2))?.is_some_and(|quality| quality != 0)
            || address_flag(arguments.get(7), false)?
            || arguments
                .get(8)
                .is_some_and(|value| *value != Value::Missing)
        {
            return Err(HostError::new(
                438,
                "The requested PDF publication option is unavailable",
            ));
        }
        let from = range_geometry_argument(arguments.get(5))?;
        let to = range_geometry_argument(arguments.get(6))?;
        if from.unwrap_or(1) < 1 || to.is_some_and(|page| page < from.unwrap_or(1)) {
            return Err(HostError::new(1004, "The PDF page range is invalid"));
        }
        let include_properties = address_flag(arguments.get(3), true)?;
        let ignore_print_areas = address_flag(arguments.get(4), false)?;
        let path = self.book_path.as_deref();
        let default_name = || {
            Path::new(&self.book_name)
                .with_extension("pdf")
                .to_string_lossy()
                .into_owned()
        };
        let mut destination = match arguments.get(1) {
            None | Some(Value::Missing | Value::Empty) => PathBuf::from(default_name()),
            Some(Value::Text(name)) if !name.is_empty() => PathBuf::from(name),
            _ => return Err(HostError::new(13, "PDF FileName must be a string")),
        };
        if destination.extension().is_none() {
            destination.set_extension("pdf");
        }
        if !destination
            .extension()
            .is_some_and(|extension| extension.eq_ignore_ascii_case("pdf"))
        {
            return Err(HostError::new(1004, "The output name must end in .pdf"));
        }
        let destination = destination
            .to_str()
            .ok_or_else(|| HostError::new(1004, "The PDF filename is invalid"))?;
        let target = workbook_input::prepare_copy_target(path, destination)?;
        let presentation = self.staged.presentation();
        let selected = sheet
            .map(|id| {
                presentation
                    .slide_index(id)
                    .map(|index| index + 1)
                    .ok_or_else(|| HostError::new(1004, "Only visible worksheets can be published"))
            })
            .transpose()?;
        let mut file = Document::new(presentation.clone());
        if !include_properties {
            file.presentation_mut().properties = Default::default();
        }
        let commands = presentation
            .slides
            .iter()
            .filter(|slide| sheet.is_none_or(|id| id == slide.id))
            .filter_map(|slide| {
                let contents = worksheet_by_id(presentation, slide.id)?;
                let requested_area = if let Some(area) = area {
                    Some(Some(area))
                } else if ignore_print_areas {
                    Some(None)
                } else {
                    return None;
                };
                Some(Command::Sheet(SheetCommand::SetPrint {
                    sheet: slide.id,
                    print: contents.print.clone(),
                    area: requested_area,
                }))
            })
            .collect();
        file.execute(commands).map_err(pdf_error)?;
        let source = self
            .ranges
            .workbook_source
            .as_ref()
            .ok_or_else(|| HostError::new(1004, "Save the workbook before publishing a PDF"))?;
        let original = source
            .save_without_macros(file.presentation(), Default::default())
            .map_err(pdf_error)?;
        let pdf = render_pdf(
            original,
            &self.book_name,
            selected,
            from,
            to,
            include_properties,
        )?;
        workbook_input::publish_copy(target, &pdf)?;
        Ok(Some(Value::Empty))
    }
}

fn pdf_error(error: impl std::fmt::Display) -> HostError {
    HostError::new(1004, format!("PDF export failed: {error}"))
}

fn render_pdf(
    workbook: Vec<u8>,
    workbook_name: &str,
    sheet: Option<usize>,
    from: Option<i64>,
    to: Option<i64>,
    properties: bool,
) -> Result<Vec<u8>, HostError> {
    let directory = tempfile::tempdir().map_err(pdf_error)?;
    let input_name = Path::new(workbook_name)
        .file_name()
        .unwrap_or_else(|| std::ffi::OsStr::new("Workbook.xlsx"));
    let input = directory.path().join(input_name);
    std::fs::write(&input, workbook).map_err(pdf_error)?;
    let program = crate::shell::file_actions::export_program().map_err(pdf_error)?;
    let mut process = Process::new(program);
    process
        .args(["--export", "pdf", "--out-dir"])
        .arg(directory.path());
    if let Some(sheet) = sheet {
        process.arg("--range").arg(sheet.to_string());
    }
    if let Some(page) = from {
        process.arg("--sheet-pdf-from").arg(page.to_string());
    }
    if let Some(page) = to {
        process.arg("--sheet-pdf-to").arg(page.to_string());
    }
    if properties {
        process.arg("--sheet-pdf-properties");
    }
    let mut child = process
        .arg(&input)
        .stdin(Stdio::null())
        .stdout(Stdio::null())
        .stderr(Stdio::null())
        .spawn()
        .map_err(pdf_error)?;
    let started = Instant::now();
    let status = loop {
        match child.try_wait() {
            Ok(Some(status)) => break status,
            Ok(None) if started.elapsed() < Duration::from_secs(45) => {
                std::thread::sleep(Duration::from_millis(25));
            }
            result => {
                let _ = child.kill();
                let _ = child.wait();
                return Err(match result {
                    Err(error) => pdf_error(error),
                    _ => pdf_error("the renderer exceeded its time limit"),
                });
            }
        }
    };
    if !status.success() {
        return Err(pdf_error(format!("renderer exited with {status}")));
    }
    let output = input.with_extension("pdf");
    let limit = 128 * 1024 * 1024;
    if output.metadata().map_err(pdf_error)?.len() > limit {
        return Err(pdf_error("the published document exceeds the size limit"));
    }
    let bytes = std::fs::read(output).map_err(pdf_error)?;
    if !bytes.starts_with(b"%PDF-") {
        return Err(pdf_error("the renderer did not produce a PDF"));
    }
    Ok(bytes)
}

#[cfg(test)]
mod tests {
    use super::*;
    use ibis_formats::{Kind, blank_file, open};

    #[test]
    fn vba_fixed_format_validates_pages_and_does_not_overwrite_output_files() {
        let directory = tempfile::tempdir().unwrap();
        let file = directory.path().join("Workbook.xlsx");
        let bytes = blank_file(Kind::Workbook).unwrap();
        std::fs::write(&file, &bytes).unwrap();
        let output = directory.path().join("Protected.pdf");
        std::fs::write(&output, b"existing user content").unwrap();
        let opened = open(bytes).unwrap();
        let mut document = Document::new(opened.presentation);
        document.set_file(Some(file.to_string_lossy().into_owned()));
        let sheet = document.presentation().slides[0].id;
        let mut runner = super::super::WorkbookMacro::load(
            r#"
Sub Main()
    On Error Resume Next
    ActiveSheet.ExportAsFixedFormat Type:=xlTypePDF, FileName:="Protected"
    Debug.Print Err.Number
    Err.Clear
    Range("A1").ExportAsFixedFormat Type:=xlTypePDF, From:=3, To:=1
    Debug.Print Err.Number
    Err.Clear
    ThisWorkbook.ExportAsFixedFormat Type:=xlTypeXPS, FileName:="Unexpected.xps"
    Debug.Print Err.Number
End Sub
"#,
        )
        .unwrap();
        runner.set_workbook_source(Some(opened.source.into()));
        let result = runner.invoke(&mut document, sheet, "Main", &[]).unwrap();
        assert_eq!(result.immediate_output, ["58", "1004", "438"]);
        assert_eq!(std::fs::read(output).unwrap(), b"existing user content");
        assert_eq!(document.undo_len(), 0);
    }
}
