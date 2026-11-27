// SPDX-License-Identifier: AGPL-3.0-only

#[cfg(test)]
mod tests {
    use super::super::{
        MAX_PROJECT_BYTES, ProjectCopyEdit, inspect_project, save_new_project_copy,
        save_project_copy,
    };
    use ibis_doc_model::{CellValue, Document, sheet_calc::sheet_of_slide};
    use ibis_formats::{Kind, blank_file, open};
    use std::path::Path;

    const PROBE: &str =
        include_str!("../../../ibis-vba/tests/fixtures/workbook_run_auto_macros_parity.bas");

    const FORMAT_PROBE: &str =
        include_str!("../../../ibis-vba/tests/fixtures/format_picture_parity.bas");

    #[test]
    fn vba_format_picture_native_probe() {
        let blank = open(blank_file(Kind::Workbook).unwrap()).unwrap();
        if let Some(path) = std::env::var_os("IBIS_VBA_FORMAT_PROBE_PATH") {
            let (_, body) = FORMAT_PROBE.split_once('\n').unwrap();
            let source = format!("{body}\nPublic Sub Auto_Open()\n    ProbeFormatPictures\nEnd Sub\n");
            save_new_project_copy(
                &blank.source,
                &blank.presentation,
                &source,
                Path::new(&path),
            )
            .unwrap();
        }
        let mut document = Document::new(blank.presentation);
        let sheet = document.presentation().slides[0].id;
        crate::vba_host::run_workbook_macro(
            &mut document,
            sheet,
            FORMAT_PROBE,
            "ProbeFormatPictures",
            &[],
        )
        .unwrap();
        let read_results = |model: &ibis_doc_model::Sheet| -> Vec<String> {
            (0..7)
                .map(|row| {
                    let CellValue::Text(text) = &model.cell(row, 1).unwrap().value else {
                        panic!("Formatting probe did not return text in B{}", row + 1);
                    };
                    text.clone()
                })
                .collect()
        };
        let values = read_results(sheet_of_slide(&document.presentation().slides[0]).unwrap());
        assert_eq!(values[5], "[zero]");
        assert!(values[6].ends_with("%%]"));
        if let Some(path) = std::env::var_os("IBIS_VBA_FORMAT_EXCEL_RESULT") {
            let native = open(std::fs::read(path).unwrap()).unwrap();
            let native = read_results(sheet_of_slide(&native.presentation.slides[0]).unwrap());
            assert_eq!(values, native);
        }
    }

    fn prepare_probe(path: &Path) {
        let scratch = open(blank_file(Kind::Workbook).unwrap()).unwrap();
        let temporary = tempfile::tempdir().unwrap();
        let empty = temporary.path().join("MacroProject.xlsm");
        save_new_project_copy(&scratch.source, &scratch.presentation, PROBE, &empty).unwrap();
        let base = open(std::fs::read(&empty).unwrap()).unwrap();
        let project = base
            .source
            .workbook_vba_project(MAX_PROJECT_BYTES)
            .unwrap()
            .unwrap();
        let modules = inspect_project(project).unwrap();
        let drafts: Vec<_> = [("ThisWorkbook", "D1"), ("Sheet1", "D2")].into_iter().map(|(name, cell)| {
            let module = modules.iter().find(|module| module.name == name).unwrap();
            let text = format!("{}\r\nPublic Sub Auto_Deactivate()\r\n    Range(\"{cell}\").Value2 = 1\r\nEnd Sub\r\n", module.source.trim_end());
            (name.into(), text)
        }).collect();
        save_project_copy(
            &base.source,
            &base.presentation,
            &drafts,
            &[],
            path,
            ProjectCopyEdit::Existing,
        )
        .unwrap();
    }

    #[test]
    fn vba_run_auto_macros_native_probe() {
        let temporary = tempfile::tempdir().unwrap();
        let path = temporary.path().join("RunAutoMacros.xlsm");
        prepare_probe(&path);
        if let Some(path) = std::env::var_os("IBIS_VBA_RUN_AUTO_MACROS_PROBE_PATH") {
            prepare_probe(Path::new(&path));
        }
        let book = open(std::fs::read(path).unwrap()).unwrap();
        let mut document = Document::new(book.presentation);
        let mut events = super::super::saved_workbook_events(&book.source).unwrap();
        let sheet = document.presentation().slides[0].id;
        events.run_open(&mut document, sheet).unwrap();
        let model = sheet_of_slide(&document.presentation().slides[0]).unwrap();
        let results = [(0, 1), (1, 1), (2, 1), (3, 1), (3, 2), (4, 1)];
        let read = |sheet: &ibis_doc_model::Sheet| {
            results.map(|(row, column)| sheet.cell(row, column).unwrap().value.clone())
        };
        assert_eq!(
            read(model),
            [1., 1., 1., 0., 0., 1004.].map(CellValue::Number)
        );
        if let Some(path) = std::env::var_os("IBIS_VBA_RUN_AUTO_MACROS_EXCEL_RESULT") {
            let native = open(std::fs::read(path).unwrap()).unwrap();
            let native = read(sheet_of_slide(&native.presentation.slides[0]).unwrap());
            assert_eq!(native, [1., 0., 0., 0., 0., 1004.].map(CellValue::Number));
            for index in [0, 3, 4, 5] {
                assert_eq!(native[index], read(model)[index]);
            }
        }
    }

    #[test]
    fn vba_run_auto_macros_executes_four_selectors_and_shares_workbook_transaction() {
        let book = open(blank_file(Kind::Workbook).unwrap()).unwrap();
        let mut document = Document::new(book.presentation);
        let sheet = document.presentation().slides[0].id;
        let code = r#"
Option Explicit
Sub Main()
    Application.EnableEvents = False
    With ThisWorkbook
        .RunAutoMacros Excel.xlAutoOpen
        .RunAutoMacros Which:=xlAutoClose
        CallByName ThisWorkbook, "RunAutoMacros", vbMethod, xlAutoActivate
        .RunAutoMacros xlAutoDeactivate
    End With
    Debug.Print Range("A1").Value2
    On Error Resume Next
    CallByName ThisWorkbook, "RunAutoMacros", vbMethod
    Debug.Print Err.Number
    Err.Clear
    CallByName ThisWorkbook, "RunAutoMacros", vbMethod, xlAutoOpen, 2
    Debug.Print Err.Number
End Sub
Sub Auto_Open()
    Range("A1").Value2 = "O"
End Sub
Sub Auto_Close()
    Range("A1").Value2 = Range("A1").Value2 & "C"
End Sub
Sub Auto_Activate()
    Range("A1").Value2 = Range("A1").Value2 & "A"
End Sub
Sub Auto_Deactivate()
    Range("A1").Value2 = Range("A1").Value2 & "D"
End Sub
"#;
        let result =
            crate::vba_host::run_workbook_macro(&mut document, sheet, code, "Main", &[]).unwrap();
        assert_eq!(result.immediate_output, ["OCAD", "449", "450"]);
        assert_eq!(document.undo_len(), 1);
        assert!(document.undo());
        assert!(
            sheet_of_slide(&document.presentation().slides[0])
                .unwrap()
                .cell(0, 0)
                .is_none()
        );
    }
}
