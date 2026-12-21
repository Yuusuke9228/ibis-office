// SPDX-License-Identifier: AGPL-3.0-only

use std::fs::{self, File};
use std::io::{self, Read, Write};
use std::path::{Path, PathBuf};

use ibis_formats::Source;
use sha2::{Digest, Sha256};

fn record_path(directory: &Path, path: &Path) -> Option<PathBuf> {
    if !path.is_absolute() {
        return None;
    }
    let path = Sha256::digest(path.as_os_str().as_encoded_bytes());
    Some(directory.join(format!("{path:x}")))
}

fn user_record(path: &Path) -> Option<PathBuf> {
    let directory = ibis_office_base::app_data::base()?
        .join("ibisOffice")
        .join("vba-trust-v1");
    record_path(&directory, path)
}

fn source_digest(source: &Source) -> Option<String> {
    Some(source.source_sha256()?
        .iter()
        .map(|byte| format!("{byte:02x}"))
        .collect())
}

pub(crate) fn recognizes(path: &Path, source: &Source) -> bool {
    user_record(path).is_some_and(|record| recognizes_record(&record, source))
}

fn recognizes_record(record: &Path, source: &Source) -> bool {
    let mut stored = String::with_capacity(64);
    File::open(record)
        .and_then(|file| file.take(65).read_to_string(&mut stored))
        .is_ok_and(|length| length == 64 && source_digest(source).as_deref() == Some(stored.as_str()))
}

pub(super) fn remember(path: &Path, source: &Source) -> bool {
    user_record(path).is_some_and(|record| remember_record(&record, source).is_ok())
}

fn remember_record(record: &Path, source: &Source) -> io::Result<()> {
    let directory = record.parent().ok_or(io::ErrorKind::InvalidInput)?;
    fs::create_dir_all(directory)?;
    let mut temporary = tempfile::NamedTempFile::new_in(directory)?;
    temporary.write_all(source_digest(source).ok_or(io::ErrorKind::InvalidData)?.as_bytes())?;
    temporary.as_file().sync_all()?;
    temporary.persist(record).map_err(|error| error.error)?;
    Ok(())
}

pub(super) fn forget(path: &Path) -> bool {
    user_record(path).is_some_and(|record| forget_record(&record))
}

fn forget_record(record: &Path) -> bool {
    fs::remove_file(record)
        .or_else(|error| {
            if error.kind() == io::ErrorKind::NotFound {
                Ok(())
            } else {
                Err(error)
            }
        })
        .is_ok()
}

#[cfg(test)]
mod tests {
    use super::*;

    #[test]
    fn vba_auto_open_ignores_ineligible_procedures_and_rejects_ambiguous_modules() {
        use super::super::WorkbookEventRuntime;
        let resolve = |sources: &[(&str, &str)]| {
            let modules = sources
                .iter()
                .map(|&(name, source)| (name, source, ibis_vba::parse_module(source).unwrap()))
                .collect();
            WorkbookEventRuntime::with_standard_modules(modules, &[], &[])
                .unwrap()
                .auto_open_module()
        };
        let ineligible = [
            ("Hidden", "Private Sub Auto_Open()\nEnd Sub"),
            ("NeedsArgs", "Sub Auto_Open(ByVal value As Long)\nEnd Sub"),
            ("HasReturn", "Function Auto_Open() As Long\nEnd Function"),
        ];
        assert_eq!(resolve(&ineligible).unwrap(), None);
        let mut modules = ineligible.to_vec();
        modules.push(("Start", "Sub aUtO_oPeN()\nEnd Sub"));
        assert_eq!(resolve(&modules).unwrap().as_deref(), Some("start"));
        modules.push(("Other", "Public Sub Auto_Open()\nEnd Sub"));
        assert!(
            resolve(&modules)
                .unwrap_err()
                .to_string()
                .contains("Ambiguous")
        );
    }

    #[test]
    fn vba_trust_requires_the_same_path_and_exact_imported_package() {
        let folder = tempfile::tempdir().unwrap();
        let first = folder.path().join("Book.xlsm");
        let second = folder.path().join("Copy.xlsm");
        let directory = folder.path().join("trusted");
        let first_record = record_path(&directory, &first).unwrap();
        let second_record = record_path(&directory, &second).unwrap();
        assert_ne!(first_record, second_record);
        assert!(record_path(&directory, Path::new("Book.xlsm")).is_none());

        let original =
            ibis_formats::open(ibis_formats::blank_file(ibis_formats::Kind::Workbook).unwrap())
                .unwrap();
        let script_a = "Sub Main()\n    Debug.Print 1\nEnd Sub";
        let script_b = "Sub Main()\n    Debug.Print 2\nEnd Sub";
        super::super::save_new_project_copy(
            &original.source,
            &original.presentation,
            script_a,
            &first,
        )
        .unwrap();
        super::super::save_new_project_copy(
            &original.source,
            &original.presentation,
            script_b,
            &second,
        )
        .unwrap();
        let a = ibis_formats::open(std::fs::read(&first).unwrap()).unwrap();
        let a_again = ibis_formats::open(std::fs::read(&first).unwrap()).unwrap();
        let b = ibis_formats::open(std::fs::read(&second).unwrap()).unwrap();
        assert!(!recognizes_record(&first_record, &a.source));
        remember_record(&first_record, &a.source).unwrap();
        assert!(recognizes_record(&first_record, &a_again.source));
        assert!(!recognizes_record(&second_record, &a_again.source));
        assert!(!recognizes_record(&first_record, &b.source));
        assert!(!recognizes_record(&first_record, &original.source));
        assert!(forget_record(&first_record));
        assert!(forget_record(&first_record));
        assert!(!recognizes_record(&first_record, &a.source));
    }

    #[test]
    fn vba_trust_keeps_code_and_data_edits_outside_the_approved_saved_version() {
        use super::super::{
            MAX_PROJECT_BYTES, ProjectCopyEdit, inspect_project, save_new_project_copy,
            save_project_copy, saved_workbook_events,
        };
        use ibis_doc_model::{CellEdit, CellInput, CellValue, Command, Document, SheetCommand};

        let directory = tempfile::tempdir().unwrap();
        let approval = directory.path().join("trusted-version");
        let draft = directory.path().join("BlankMacro.xlsm");
        let saved_path = directory.path().join("WorkbookOpen.xlsm");
        let scratch =
            ibis_formats::open(ibis_formats::blank_file(ibis_formats::Kind::Workbook).unwrap())
                .unwrap();
        save_new_project_copy(
            &scratch.source,
            &scratch.presentation,
            "Public Sub Auto_Open()\n    Range(\"B1\").Value2 = Range(\"A1\").Value2 + 10\n    Debug.Print \"Auto_Open\"\nEnd Sub",
            &draft,
        )
        .unwrap();
        let base = ibis_formats::open(fs::read(draft).unwrap()).unwrap();
        let project = base
            .source
            .workbook_vba_project(MAX_PROJECT_BYTES)
            .unwrap()
            .unwrap();
        let modules = inspect_project(project).unwrap();
        let this_book = modules
            .iter()
            .find(|module| module.name == "ThisWorkbook")
            .unwrap();
        let open_handler = format!(
            "{}\r\nPrivate Sub Workbook_Open()\r\n    Range(\"A1\").Value2 = 77\r\n    Application.EnableEvents = False\r\n    Debug.Print \"Workbook_Open\"\r\nEnd Sub\r\n",
            this_book.source.trim_end()
        );
        save_project_copy(
            &base.source,
            &base.presentation,
            &[(this_book.name.clone(), open_handler)],
            &[],
            &saved_path,
            ProjectCopyEdit::Existing,
        )
        .unwrap();
        let saved = ibis_formats::open(fs::read(saved_path).unwrap()).unwrap();
        assert!(!scratch.source.workbook_has_vba_project().unwrap());
        assert!(saved.source.workbook_has_vba_project().unwrap());
        let sheet = saved.presentation.slides[0].id;
        let mut loaded = Document::new(saved.presentation.clone());
        let read_cell = |book: &Document, column| {
            ibis_doc_model::sheet_calc::sheet_of_slide(book.presentation().slide(sheet).unwrap())
                .unwrap()
                .cell(0, column)
                .map(|cell| cell.value.clone())
        };
        assert!(!recognizes_record(&approval, &saved.source));
        assert_eq!(read_cell(&loaded, 0), None);
        assert_eq!(read_cell(&loaded, 1), None);
        remember_record(&approval, &saved.source).unwrap();
        assert!(recognizes_record(&approval, &saved.source));
        let mut events = saved_workbook_events(&saved.source).unwrap();
        let result = events.run_open(&mut loaded, sheet).unwrap();
        assert_eq!(result.immediate_output, ["Workbook_Open", "Auto_Open"]);
        assert!(!events.enabled);
        assert_eq!(read_cell(&loaded, 0), Some(CellValue::Number(77.)));
        assert_eq!(read_cell(&loaded, 1), Some(CellValue::Number(87.)));

        let mut changed = Document::new(saved.presentation);
        changed
            .execute(vec![Command::Sheet(SheetCommand::SetCells {
                sheet,
                edits: vec![CellEdit {
                    row: 0,
                    column: 1,
                    input: CellInput::Value(CellValue::Number(12.)),
                }],
            })])
            .unwrap();
        let new_package = saved
            .source
            .save(changed.presentation(), Default::default())
            .unwrap();
        let changed = ibis_formats::open(new_package).unwrap();
        assert!(!recognizes_record(&approval, &changed.source));
        assert_eq!(
            changed
                .source
                .workbook_vba_project(MAX_PROJECT_BYTES)
                .unwrap(),
            saved
                .source
                .workbook_vba_project(MAX_PROJECT_BYTES)
                .unwrap()
        );
        assert_eq!(read_cell(&Document::new(changed.presentation), 0), None);
    }
}
