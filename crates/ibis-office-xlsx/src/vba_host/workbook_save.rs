// SPDX-License-Identifier: AGPL-3.0-only

//! `ThisWorkbook.Save` and `ThisWorkbook.SaveAs` for the open workbook.
//!
//! A macro does not write the open workbook itself. It records a request and
//! the editor carries it out through its own ファイル > 保存 path once the
//! macro returns, so BeforeSave/AfterSave, signed files, passwords, backups
//! and the atomic replacement apply exactly as for ⌘S. Requests are accepted
//! only while the editor runs a macro the user started; elsewhere (events,
//! worksheet functions, add-ins, debugging copies) Save raises an error
//! instead of doing nothing.

use std::cell::RefCell;
use std::path::{Path, PathBuf};
use std::rc::Rc;

use super::{HostError, Value, WorksheetHost};

/// What the editor is asked to do when the macro returns.
#[derive(Clone, Debug, PartialEq, Eq)]
pub(crate) enum VbaSaveRequest {
    /// Save to the workbook's own file (⌘S).
    Save,
    /// Save under another name and make it the workbook's file.
    SaveAs(PathBuf),
}

/// Shared between the editor and the macro projects it runs.
#[derive(Clone, Default)]
pub(crate) struct VbaSaveRequests(
    Rc<RefCell<(bool, Option<VbaSaveRequest>)>>,
    Rc<RefCell<Option<super::print_out::VbaPrintRequest>>>,
);

impl VbaSaveRequests {
    /// A macro the user started begins: requests are accepted until `finish`.
    pub(crate) fn begin(&self) {
        *self.0.borrow_mut() = (true, None);
        self.1.borrow_mut().take();
    }

    /// The print the macro asked for (taken after `finish`).
    pub(crate) fn take_print(&self) -> Option<super::print_out::VbaPrintRequest> {
        self.1.borrow_mut().take()
    }

    pub(super) fn request_print(&self, request: super::print_out::VbaPrintRequest) -> Result<(), HostError> {
        if !self.0.borrow().0 {
            return Err(HostError::new(1004, "PrintOut is available only in a macro run from the editor"));
        }
        let mut print = self.1.borrow_mut();
        // One editor dialog can represent just one job. Never expand the
        // requested sheets to the entire workbook or discard a second job.
        if print.is_some() {
            return Err(HostError::new(1004, "A print dialog is already pending"));
        }
        *print = Some(request);
        Ok(())
    }

    /// The macro returned: the request it left, if any.
    pub(crate) fn finish(&self) -> Option<VbaSaveRequest> {
        let mut state = self.0.borrow_mut();
        state.0 = false;
        state.1.take()
    }

    fn request(&self, request: VbaSaveRequest) -> Result<(), HostError> {
        let mut state = self.0.borrow_mut();
        if !state.0 {
            return Err(HostError::new(
                1004,
                "Workbook.Save is available only in a macro run from the editor",
            ));
        }
        if let (Some(VbaSaveRequest::SaveAs(previous)), VbaSaveRequest::SaveAs(next)) =
            (&state.1, &request)
            && previous != next
        {
            return Err(HostError::new(
                1004,
                "Only one SaveAs destination is supported per macro",
            ));
        }
        // A later Save keeps the name an earlier SaveAs chose.
        if !(request == VbaSaveRequest::Save && matches!(state.1, Some(VbaSaveRequest::SaveAs(_))))
        {
            state.1 = Some(request);
        }
        Ok(())
    }
}

const XL_CSV: i32 = 6;
const XL_OPEN_XML_WORKBOOK: i32 = 51;
const XL_OPEN_XML_WORKBOOK_MACRO_ENABLED: i32 = 52;
const XL_OPEN_XML_TEMPLATE_MACRO_ENABLED: i32 = 53;
const XL_OPEN_XML_TEMPLATE: i32 = 54;
const XL_CSV_UTF8: i32 = 62;

fn extension_for(format: i32) -> Option<&'static str> {
    Some(match format {
        XL_CSV | XL_CSV_UTF8 => "csv",
        XL_OPEN_XML_WORKBOOK => "xlsx",
        XL_OPEN_XML_WORKBOOK_MACRO_ENABLED => "xlsm",
        XL_OPEN_XML_TEMPLATE_MACRO_ENABLED => "xltm",
        XL_OPEN_XML_TEMPLATE => "xltx",
        _ => return None,
    })
}

const SAVE_EXTENSIONS: &[&str] = &["xlsx", "xlsm", "xltx", "xltm", "csv"];

impl WorksheetHost<'_> {
    fn guard_workbook_save(&self, member: &str) -> Result<(), HostError> {
        if self.debugger.is_some() {
            return Err(HostError::new(
                70,
                "Workbook copy debugging does not save the workbook",
            ));
        }
        if self.caller.is_some() || self.calculating_project.is_some() || self.ranges.isolated_addin
        {
            return Err(HostError::new(
                1004,
                format!("Workbook.{member} is unavailable in this execution context"),
            ));
        }
        Ok(())
    }

    fn mark_saved(&mut self) {
        self.saved_override = Some((self.commands.len(), true));
    }

    /// `ThisWorkbook.Save`.
    pub(super) fn workbook_save(
        &mut self,
        arguments: &[Value],
    ) -> Result<Option<Value>, HostError> {
        if !arguments.is_empty() {
            return Err(HostError::new(450, "Workbook.Save takes no arguments"));
        }
        self.guard_workbook_save("Save")?;
        self.ranges.save_requests.request(VbaSaveRequest::Save)?;
        self.mark_saved();
        Ok(Some(Value::Empty))
    }

    /// `ThisWorkbook.SaveAs [Filename], [FileFormat]`.
    pub(super) fn workbook_save_as(
        &mut self,
        arguments: &[Value],
    ) -> Result<Option<Value>, HostError> {
        self.guard_workbook_save("SaveAs")?;
        let present = |index: usize| {
            arguments
                .get(index)
                .filter(|value| !matches!(value, Value::Missing))
        };
        if arguments.len() > 2 {
            return Err(HostError::new(
                1004,
                "Only Filename and FileFormat are supported by Workbook.SaveAs",
            ));
        }
        let format = match present(1) {
            None => None,
            Some(Value::Null) => return Err(HostError::new(94, "Invalid use of Null")),
            Some(value) => {
                let number = value
                    .worksheet_number()
                    .ok_or_else(|| HostError::new(13, "FileFormat requires a number"))?;
                Some(number.round() as i32)
            }
        };
        let own = self
            .book_path
            .as_deref()
            .map(Path::new)
            .filter(|path| path.is_absolute())
            .map(Path::to_path_buf);
        let Some(own) = own else {
            return Err(HostError::new(
                1004,
                "Save the workbook before using Workbook.SaveAs",
            ));
        };
        let folder = own
            .parent()
            .ok_or_else(|| HostError::new(1004, "The workbook folder is unavailable"))?;
        let name = match present(0) {
            None => own
                .file_name()
                .map(|name| name.to_string_lossy().into_owned())
                .unwrap_or_default(),
            Some(Value::Text(text)) => text.clone(),
            Some(Value::Null) => return Err(HostError::new(94, "Invalid use of Null")),
            Some(_) => return Err(HostError::new(13, "Filename must be a string")),
        };
        let target = resolve_target(folder, &name, format, &own)?;
        let extension = target
            .extension()
            .and_then(|e| e.to_str())
            .unwrap_or_default();
        if !extension.eq_ignore_ascii_case("csv") {
            let package =
                super::workbook_input::file_format(self.ranges.workbook_source.as_deref())?;
            check_package(package, extension)?;
        }
        let same = same_path(&target, &own);
        if !same {
            match std::fs::symlink_metadata(&target) {
                Err(e) if e.kind() == std::io::ErrorKind::NotFound => {}
                Ok(_) => return Err(HostError::new(1004, "SaveAs destination already exists")),
                Err(_) => return Err(HostError::new(70, "Cannot check SaveAs destination")),
            }
        }
        self.ranges.save_requests.request(if same {
            VbaSaveRequest::Save
        } else {
            VbaSaveRequest::SaveAs(target)
        })?;
        self.mark_saved();
        Ok(Some(Value::Empty))
    }
}

// The editor can turn a workbook into a template. It cannot safely add or
// strip a VBA project by changing the extension of an existing package.
fn check_package(package: i32, extension: &str) -> Result<(), HostError> {
    let compatible = match package {
        XL_OPEN_XML_WORKBOOK | XL_OPEN_XML_TEMPLATE => ["xlsx", "xltx"],
        XL_OPEN_XML_WORKBOOK_MACRO_ENABLED | XL_OPEN_XML_TEMPLATE_MACRO_ENABLED => ["xlsm", "xltm"],
        _ => return Err(HostError::new(1004, "Unsupported source workbook package")),
    };
    if compatible
        .iter()
        .any(|ext| extension.eq_ignore_ascii_case(ext))
    {
        Ok(())
    } else {
        Err(HostError::new(
            1004,
            "SaveAs cannot change the VBA package type",
        ))
    }
}

/// The SaveAs destination: inside the workbook's folder, with an extension
/// that matches FileFormat.
fn resolve_target(
    folder: &Path,
    name: &str,
    format: Option<i32>,
    own: &Path,
) -> Result<PathBuf, HostError> {
    let denied = || HostError::new(70, "Workbook.SaveAs writes only into the workbook's folder");
    if name.trim().is_empty() {
        return Err(HostError::new(1004, "Filename is empty"));
    }
    if name.ends_with(['/', '\\', '.', ' ']) || name.contains('\0') {
        return Err(HostError::new(1004, "Invalid SaveAs filename"));
    }
    let requested = Path::new(name);
    let file_name = requested
        .file_name()
        .ok_or_else(denied)?
        .to_string_lossy()
        .into_owned();
    if file_name.contains([':', '*', '?', '"', '<', '>', '|']) {
        return Err(HostError::new(
            1004,
            "Filename contains characters that are not allowed",
        ));
    }
    let in_folder = if requested.is_absolute() {
        requested
            .parent()
            .and_then(|parent| std::fs::canonicalize(parent).ok())
            .zip(std::fs::canonicalize(folder).ok())
            .is_some_and(|(parent, folder)| parent == folder)
            && !requested
                .components()
                .any(|part| part == std::path::Component::ParentDir)
    } else {
        requested
            .components()
            .filter(|part| *part != std::path::Component::CurDir)
            .count()
            == 1
    };
    if !in_folder {
        return Err(denied());
    }
    let mut target = folder.join(&file_name);
    let extension = target
        .extension()
        .map(|extension| extension.to_string_lossy().to_ascii_lowercase());
    match (extension, format) {
        (None, format) => {
            let extension = match format {
                Some(format) => extension_for(format)
                    .ok_or_else(|| HostError::new(1004, "Unsupported FileFormat"))?,
                None => own
                    .extension()
                    .and_then(|extension| extension.to_str())
                    .unwrap_or("xlsx"),
            };
            target.set_extension(extension);
        }
        (Some(extension), Some(format)) => {
            let expected = extension_for(format)
                .ok_or_else(|| HostError::new(1004, "Unsupported FileFormat"))?;
            if extension != expected {
                return Err(HostError::new(
                    1004,
                    "The file extension does not match FileFormat",
                ));
            }
        }
        (Some(extension), None) => {
            if !SAVE_EXTENSIONS.contains(&extension.as_str()) {
                return Err(HostError::new(
                    1004,
                    "Unsupported file extension for Workbook.SaveAs",
                ));
            }
        }
    }
    Ok(target)
}

fn same_path(first: &Path, second: &Path) -> bool {
    // Do not infer filesystem case sensitivity from the host OS.
    first == second
        || matches!(
            (std::fs::canonicalize(first), std::fs::canonicalize(second)),
            (Ok(a), Ok(b)) if a == b && std::fs::symlink_metadata(first).is_ok_and(|m| m.is_file())
        )
}

#[cfg(test)]
mod tests {
    use super::*;
    use ibis_doc_model::Document;
    use ibis_formats::{Kind, blank};

    fn run(
        document: &mut Document,
        requests: Option<&VbaSaveRequests>,
        source: &str,
    ) -> Vec<String> {
        let sheet = document.presentation().slides[0].id;
        let mut runner = super::super::WorkbookMacro::load(source).unwrap();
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
    fn vba_save_rejects_directory_names_and_parent_components() {
        let folder = tempfile::tempdir().unwrap();
        let own = folder.path().join("Book.xlsx");
        for name in [
            "folder/",
            "report.",
            "report.xlsx ",
            "../Outside.xlsx",
            "sub/Book.xlsx",
        ] {
            assert!(
                resolve_target(folder.path(), name, Some(51), &own).is_err(),
                "{name}"
            );
        }
        assert_eq!(
            resolve_target(folder.path(), "集計", Some(51), &own).unwrap(),
            folder.path().join("集計.xlsx")
        );
    }

    #[test]
    fn vba_save_rejects_mislabeled_packages_and_conflicting_destinations() {
        assert!(check_package(52, "XLSM").is_ok());
        assert!(check_package(52, "xltm").is_ok());
        assert!(check_package(51, "xlsm").is_err());
        assert!(check_package(52, "xlsx").is_err());
        let requests = VbaSaveRequests::default();
        requests.begin();
        let first = VbaSaveRequest::SaveAs("one.xlsx".into());
        requests.request(first.clone()).unwrap();
        requests.request(VbaSaveRequest::Save).unwrap();
        let conflict = requests
            .request(VbaSaveRequest::SaveAs("two.xlsx".into()))
            .unwrap_err();
        assert_eq!(conflict.number, 1004);
        assert_eq!(requests.finish(), Some(first));
    }

    #[test]
    fn save_and_save_as_record_requests_for_the_editor() {
        let folder = tempfile::tempdir().unwrap();
        let book = folder.path().join("Book.xlsm");
        std::fs::write(&book, b"original").unwrap();
        std::fs::write(folder.path().join("Taken.xlsx"), b"other").unwrap();
        let mut document = Document::new(blank(Kind::Workbook));
        document.set_file(Some(book.to_string_lossy().into_owned()));
        let requests = VbaSaveRequests::default();
        let output = run(
            &mut document,
            Some(&requests),
            r#"
Sub Main()
    Range("A1").Value = 1
    Debug.Print ThisWorkbook.Saved
    ThisWorkbook.Save
    Debug.Print ThisWorkbook.Saved
    On Error Resume Next
    ThisWorkbook.SaveAs "Copy.xlsx", xlOpenXMLWorkbookMacroEnabled
    Debug.Print Err.Number
    Err.Clear
    ThisWorkbook.SaveAs "../Outside.xlsm"
    Debug.Print Err.Number
    Err.Clear
    ThisWorkbook.SaveAs "Taken.xlsx"
    Debug.Print Err.Number
    Err.Clear
    Application.DisplayAlerts = False
    ThisWorkbook.SaveAs "Taken.xlsx"
    Debug.Print Err.Number
    Err.Clear
    ThisWorkbook.SaveAs "Report", xlOpenXMLWorkbook
    Debug.Print Err.Number
End Sub
"#,
        );
        assert_eq!(output, ["False", "True", "1004", "70", "1004", "1004", "0"]);
        assert_eq!(
            requests.finish(),
            Some(VbaSaveRequest::SaveAs(folder.path().join("Report.xlsx"))),
        );
        assert_eq!(std::fs::read(&book).unwrap(), b"original");
        assert_eq!(
            std::fs::read(folder.path().join("Taken.xlsx")).unwrap(),
            b"other"
        );
        assert_eq!(requests.finish(), None);
    }

    #[test]
    fn save_outside_an_editor_run_raises_instead_of_doing_nothing() {
        let folder = tempfile::tempdir().unwrap();
        let mut document = Document::new(blank(Kind::Workbook));
        document.set_file(Some(
            folder
                .path()
                .join("Book.xlsm")
                .to_string_lossy()
                .into_owned(),
        ));
        let output = run(
            &mut document,
            None,
            r#"
Sub Main()
    On Error Resume Next
    ThisWorkbook.Save
    Debug.Print Err.Number, ThisWorkbook.Saved
End Sub
"#,
        );
        assert_eq!(output, ["1004\tTrue"]);
    }
}
