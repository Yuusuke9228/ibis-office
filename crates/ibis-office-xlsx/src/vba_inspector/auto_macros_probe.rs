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
    fn vba_desktop_close_fixture() {
        use super::super::{persist_vba_copy, writer};

        let blank = open(blank_file(Kind::Workbook).unwrap()).unwrap();
        let handlers = include_str!("../../../ibis-vba/tests/fixtures/desktop_close_events.cls");
        let bytes = blank.source.save_with_new_workbook_vba_project(&blank.presentation, |book, sheets| {
            let assemble = || -> Result<Vec<u8>, String> {
                let project = writer::create_workbook_project("Option Explicit", book, sheets)?;
                let modules = inspect_project(project.clone())?;
                let module = modules.iter().find(|module| module.name == book).unwrap();
                writer::replace_source(project, book, &format!("{}\n{handlers}", module.source.trim_end()))
            };
            assemble().map_err(ibis_formats::Error::new)
        }).unwrap();
        let reopened = open(bytes.clone()).unwrap();
        let modules = inspect_project(reopened.source.workbook_vba_project(MAX_PROJECT_BYTES).unwrap().unwrap()).unwrap();
        assert!(modules.iter().any(|module| module.source.replace("\r\n", "\n").contains(handlers.trim())));
        if let Some(path) = std::env::var_os("IBIS_VBA_DESKTOP_CLOSE_PROBE_PATH") {
            persist_vba_copy(Path::new(&path), &bytes, "xlsm").unwrap();
        }
    }

    fn scoped_handlers(source: &str, case: &str) -> String {
        let mut handlers = String::new();
        for line in source.lines() {
            handlers.push_str(line);
            handlers.push('\n');
            if line.starts_with("Private Sub ") {
                handlers.push_str(&format!(
                    "    If ExcelParitySuite.ParityEventCase() <> \"{case}\" Then Exit Sub\n"
                ));
            }
        }
        handlers
    }

    fn integrated_probe(path: &Path, startup: &str) {
        use super::super::{ModuleKind, persist_vba_copy, writer};
        macro_rules! fixture {
            ($file:literal) => {
                include_bytes!(concat!("../../../ibis-vba/tests/fixtures/", $file)).as_slice()
            };
        }
        let companions = [
            fixture!("windows_excel_parity_suite.bas"),
            fixture!("collection_parity.bas"),
            fixture!("language_parity.bas"),
            fixture!("error_line_parity.bas"),
            fixture!("byref_array_element.bas"),
            fixture!("worksheet_array_parity.bas"),
            fixture!("worksheet_formula_array_parity.bas"),
            fixture!("format_picture_parity.bas"),
            fixture!("worksheet_value_text_parity.bas"),
            fixture!("worksheet_dates_parity.bas"),
            fixture!("fixed_point_parity.bas"),
            fixture!("financial_parity.bas"),
            fixture!("hijri_parity.bas"),
            fixture!("worksheet_range_parity.bas"),
            fixture!("worksheet_union_parity.bas"),
            fixture!("worksheet_find_parity.bas"),
            fixture!("worksheet_structure_parity.bas"),
            fixture!("worksheet_calculate_range_parity.bas"),
            fixture!("worksheet_events_parity.bas"),
        ];
        let blank = open(blank_file(Kind::Workbook).unwrap()).unwrap();
        let bytes = blank
            .source
            .save_with_new_workbook_vba_project(&blank.presentation, |workbook, sheets| {
                let assemble = || -> Result<Vec<u8>, String> {
                    let mut project = writer::create_workbook_project(startup, workbook, sheets)?;
                    for source in companions {
                        project =
                            writer::append_module_file(project, ModuleKind::Standard, source)?;
                    }
                    let event_sources = [
                        (
                            workbook,
                            include_str!(
                                "../../../ibis-vba/tests/fixtures/workbook_selection_parity.txt"
                            ),
                            include_str!(
                                "../../../ibis-vba/tests/fixtures/workbook_calculation_parity.txt"
                            ),
                        ),
                        (
                            sheets.first().ok_or("Missing probe worksheet")?.as_str(),
                            include_str!(
                                "../../../ibis-vba/tests/fixtures/worksheet_selection_parity.txt"
                            ),
                            include_str!(
                                "../../../ibis-vba/tests/fixtures/worksheet_calculation_parity.txt"
                            ),
                        ),
                    ];
                    let modules = inspect_project(project.clone())?;
                    for (name, selection, calculation) in event_sources {
                        let module = modules
                            .iter()
                            .find(|module| module.name == name)
                            .ok_or("Missing probe document module")?;
                        let draft = format!(
                            "{}\n{}\n{}",
                            module.source.trim_end(),
                            scoped_handlers(selection, "selection"),
                            scoped_handlers(calculation, "calculation"),
                        );
                        project = writer::replace_source(project, name, &draft)?;
                    }
                    Ok(project)
                };
                assemble().map_err(ibis_formats::Error::new)
            })
            .unwrap();
        persist_vba_copy(path, &bytes, "xlsm").unwrap();
    }

    fn compare_native_probe<const N: usize>(
        prefix: &str,
        source: &str,
        procedure: &str,
        workbook_path: Option<String>,
        read: impl Fn(&ibis_doc_model::Sheet) -> [CellValue; N],
    ) -> [CellValue; N] {
        let blank = open(blank_file(Kind::Workbook).unwrap()).unwrap();
        if let Some(path) = std::env::var_os(format!("{prefix}_PROBE_PATH")) {
            let source = format!("{source}\nPublic Sub Auto_Open()\n    {procedure}\n    ThisWorkbook.Save\nEnd Sub");
            save_new_project_copy(
                &blank.source,
                &blank.presentation,
                &source,
                Path::new(&path),
            )
            .unwrap();
        }
        let mut document = Document::new(blank.presentation);
        document.set_file(workbook_path);
        let worksheet = document.presentation().slides[0].id;
        crate::vba_host::run_workbook_macro(&mut document, worksheet, source, procedure, &[])
            .unwrap();
        let rust = read(sheet_of_slide(&document.presentation().slides[0]).unwrap());
        if let Some(path) = std::env::var_os(format!("{prefix}_EXCEL_RESULT")) {
            let native = open(std::fs::read(path).unwrap()).unwrap();
            let sheet = sheet_of_slide(&native.presentation.slides[0]).unwrap();
            assert_eq!(read(sheet), rust);
        }
        rust
    }

    // Execute only the checked-in source. Excel result books supply cells, never code.
    fn compare_saved_profiles<const N: usize>(
        source: &str,
        procedure: &str,
        prefix: &str,
    ) -> [[CellValue; N]; 2] {
        let blank = open(blank_file(Kind::Workbook).unwrap()).unwrap();
        let directory = tempfile::tempdir().unwrap();
        let path = directory.path().join("Profile.xlsm");
        save_new_project_copy(
            &blank.source,
            &blank.presentation,
            &format!("{source}\nPublic Sub Auto_Open()\n    {procedure}\nEnd Sub\n"),
            &path,
        ).unwrap();
        let bytes = std::fs::read(path).unwrap();
        ["WIN", "MAC"].map(|profile| {
            let book = open(bytes.clone()).unwrap();
            let mut events = super::super::saved_workbook_events(&book.source).unwrap();
            events.runtime.set_regional_test_profile("ja-JP", profile == "WIN");
            let mut doc = Document::new(book.presentation);
            let id = doc.presentation().slides[0].id;
            events.run_open(&mut doc, id).unwrap();
            let read = |sheet: &ibis_doc_model::Sheet| {
                std::array::from_fn::<_, N, _>(|i| sheet.cell(i as u32, 0).unwrap().value.clone())
            };
            let actual = read(sheet_of_slide(&doc.presentation().slides[0]).unwrap());
            let variable = format!("{prefix}_{profile}_RESULT");
            if let Some(native) = std::env::var_os(&variable) {
                let saved = open(std::fs::read(native).unwrap()).unwrap();
                let expected = read(sheet_of_slide(&saved.presentation.slides[0]).unwrap());
                for (index, (left, right)) in expected.iter().zip(&actual).enumerate() {
                    assert_eq!(left, right, "{variable} A{}", index + 1);
                }
            }
            actual
        })
    }

    #[test]
    fn vba_project_constants_select_the_same_branch_in_native_excel() {
        use super::super::{
            MAX_DIRECTORY_BYTES, compile_workbook_module, decompress, directory_record_header,
            read_stream, writer,
        };
        use std::io::{Cursor, Write};

        let source = r#"
#Const LocalFlag = 4
Sub CaptureConstants()
#If Feature = -32768 And Other = 32767 And LocalFlag = 4 Then
    Range("A1").Value2 = "project and module constants"
#Else
    Range("A1").Value2 = "unexpected branch"
#End If
End Sub
Sub Auto_Open()
    CaptureConstants
    ThisWorkbook.Save
End Sub"#;
        let blank = open(blank_file(Kind::Workbook).unwrap()).unwrap();
        let bytes = blank
            .source
            .save_with_new_workbook_vba_project(&blank.presentation, |book, sheets| {
                let project = writer::create_workbook_project(source, book, sheets)
                    .map_err(ibis_formats::Error::new)?;
                let mut compound = cfb::CompoundFile::open(Cursor::new(project)).unwrap();
                let compressed =
                    read_stream(&mut compound, "/VBA/dir", MAX_DIRECTORY_BYTES).unwrap();
                let mut directory = decompress(&compressed, MAX_DIRECTORY_BYTES).unwrap();
                let mut rest = directory.as_slice();
                while let Some((id, len, data)) = directory_record_header(rest) {
                    if id == 9 {
                        rest = &data[6..];
                        break;
                    }
                    rest = &data[len..];
                }
                let offset = directory.len() - rest.len();
                assert_eq!(&rest[..12], &[12, 0, 0, 0, 0, 0, 60, 0, 0, 0, 0, 0]);
                let constants = "Feature = -32768 : Other = 32767";
                let wide: Vec<_> = constants
                    .encode_utf16()
                    .flat_map(u16::to_le_bytes)
                    .collect();
                let mut replacement = Vec::new();
                for (id, data) in [(12u16, constants.as_bytes()), (60, wide.as_slice())] {
                    replacement.extend(id.to_le_bytes());
                    replacement.extend((data.len() as u32).to_le_bytes());
                    replacement.extend(data);
                }
                directory.splice(offset..offset + 12, replacement);
                compound
                    .create_stream("/VBA/dir")
                    .unwrap()
                    .write_all(&writer::compress(&directory))
                    .unwrap();
                compound.flush().unwrap();
                Ok(compound.into_inner().into_inner())
            })
            .unwrap();
        if let Some(path) = std::env::var_os("IBIS_VBA_PROJECT_CONSTANTS_PROBE_PATH") {
            std::fs::write(path, &bytes).unwrap();
        }
        let package = open(bytes).unwrap();
        let modules = inspect_project(
            package
                .source
                .workbook_vba_project(MAX_PROJECT_BYTES)
                .unwrap()
                .unwrap(),
        )
        .unwrap();
        let index = modules
            .iter()
            .position(|module| module.name == "Module1")
            .unwrap();
        let mut compiled = compile_workbook_module(&modules, index, &[]).unwrap();
        let worksheet = package.presentation.slides[0].id;
        let mut document = Document::new(package.presentation);
        compiled
            .invoke(&mut document, worksheet, "CaptureConstants", &[])
            .unwrap();
        let result = |sheet: &ibis_doc_model::Sheet| sheet.cell(0, 0).unwrap().value.clone();
        let rust = result(sheet_of_slide(&document.presentation().slides[0]).unwrap());
        assert_eq!(rust, CellValue::Text("project and module constants".into()));
        if let Some(path) = std::env::var_os("IBIS_VBA_PROJECT_CONSTANTS_EXCEL_RESULT") {
            let saved = open(std::fs::read(path).unwrap()).unwrap();
            assert_eq!(
                result(sheet_of_slide(&saved.presentation.slides[0]).unwrap()),
                rust
            );
        }
    }

    #[test]
    fn vba_hijri_calendar_numeric_and_month_name_native_probe() {
        let values = compare_native_probe(
            "IBIS_VBA_HIJRI_CALENDAR",
            r#"Sub CaptureHijri()
    Dim previous As Integer, first As Date, shifted As Date, i As Integer
    previous = Calendar
    On Error GoTo Restore
    Calendar = vbCalHijri
    first = DateSerial(1445, 1, 1)
    Range("A1").Value2 = Format$(first, "yyyy-mm-dd")
    Range("A2").Value2 = CLng(first)
    shifted = DateAdd("m", 1, DateSerial(1445, 1, 30))
    Range("A3").Value2 = Format$(shifted, "yyyy-mm-dd")
    Range("A4").Value2 = DateDiff("m", first, shifted)
    For i = 1 To 12
        Cells(4 + i, 1).Value2 = "month=" & Format$(DateSerial(1445, i, 1), "mmmm")
        Cells(17 + i, 1).Value2 = CLng(DateAdd("m", 1, DateSerial(1445, i, 15))) - CLng(DateSerial(1445, i, 15))
        Cells(29 + i, 1).Value2 = "short=" & Format$(DateSerial(1445, i, 1), "mmm")
    Next
Restore:
    Range("A17").Value2 = Err.Number
    Calendar = previous
End Sub"#,
            "CaptureHijri",
            None,
            |sheet| {
                std::array::from_fn::<_, 41, _>(|i| {
                    sheet
                        .cell(i as u32, 0)
                        .map_or(CellValue::Empty, |cell| cell.value.clone())
                })
            },
        );
        assert_eq!(values[16], CellValue::Number(0.));
    }

    #[test]
    fn vba_optional_conversion_overflow_diagnostic_native_probe() {
        let source = "Public Sub Probe(Optional n As Long = CLng(CSng(1E40)))\nEnd Sub\nPublic Sub Auto_Open()\n    Probe\nEnd Sub";
        let diagnostic = ibis_vba::parse_module(source).err().unwrap();
        assert!(diagnostic.message.contains("Overflow"));
        if let Some(path) = std::env::var_os("IBIS_VBA_OPTIONAL_OVERFLOW_PROBE_PATH") {
            prepare_probe(Path::new(&path), source, false);
        }
    }

    #[test]
    fn vba_fixed_string_suffix_native_probe() {
        let result = compare_native_probe(
            "IBIS_VBA_FIXED_SUFFIX",
            r#"Sub CheckFixedSuffix()
    Dim fixed As String * 4
    On Error Resume Next
    fixed$ = "ab"
    Range("A1") = Err.Number
    Range("A2") = "[" & fixed$ & "]"
End Sub"#,
            "CheckFixedSuffix", None,
            |sheet| std::array::from_fn::<_, 2, _>(|i| sheet.cell(i as u32, 0).map(|cell| cell.value.clone()).unwrap_or_default()),
        );
        assert_eq!(result, [CellValue::Number(0.), CellValue::Text("[ab  ]".into())]);
    }

    #[test]
    fn vba_identifier_suffix_compile_diagnostic_native_probe() {
        let source = "Sub Auto_Open()\n    Dim small As Integer\n    On Error Resume Next\n    small& = 1\n    ThisWorkbook.Save\nEnd Sub";
        let diagnostic = ibis_vba::parse_module(source).unwrap_err();
        assert_eq!(&source[diagnostic.range.start..diagnostic.range.end], "small&");
        if let Some(path) = std::env::var_os("IBIS_VBA_SUFFIX_DIAGNOSTIC_PATH") {
            prepare_probe(Path::new(&path), source, false);
        }
    }

    #[test]
    fn vba_windows_fixed_point_values_match_runtime() {
        for (source, entry, result_path, rows) in [
            (
                include_str!("../../../ibis-vba/tests/fixtures/fixed_point_boundaries_parity.bas"),
                "FixedPointBoundaryProbe",
                "IBIS_VBA_WINDOWS_FIXED_BOUNDARIES",
                19,
            ),
            (
                include_str!("../../../ibis-vba/tests/fixtures/fixed_point_native_conversion_probe.bas"),
                "CaptureFixedPointConversions",
                "IBIS_VBA_WINDOWS_FIXED_CONVERSIONS",
                18,
            ),
        ] {
            let project = ibis_vba::parse_module(source).unwrap();
            let rust = project.load().unwrap().invoke(entry, &[]).unwrap();
            assert_eq!(rust.immediate_output.len(), rows);
            if let Some(path) = std::env::var_os(result_path) {
                let native = open(std::fs::read(path).unwrap()).unwrap();
                let sheet = sheet_of_slide(&native.presentation.slides[0]).unwrap();
                assert_eq!(sheet.cell(0, 25).unwrap().value, CellValue::Text("Windows".into()));
                for (row, line) in rust.immediate_output.into_iter().enumerate() {
                    assert_eq!(sheet.cell(row as u32, 0).unwrap().value, CellValue::Text(line.into()));
                }
            }
        }
    }

    #[test]
    fn vba_decimal_currency_division_native_probe() {
        let values = compare_native_probe(
            "IBIS_VBA_DECIMAL_DIVISION",
            r#"Sub CaptureDivision()
    Dim cash As Currency, dec As Variant
    cash = 1.25@
    dec = CDec(2)
    Range("A1") = TypeName(dec / cash)
    Range("A2") = TypeName(cash / dec)
    On Error Resume Next
    dec = CDec(0) / CCur(0)
    Range("A3") = Err.Number
End Sub"#,
            "CaptureDivision",
            None,
            |sheet| std::array::from_fn::<_, 3, _>(|i| sheet.cell(i as u32, 0).unwrap().value.clone()),
        );
        assert_eq!(values, [
            CellValue::Text("Decimal".into()),
            CellValue::Text("Decimal".into()),
            CellValue::Number(11.),
        ]);
    }

    #[test]
    fn vba_general_number_exponent_boundaries_native_probe() {
        let source = r#"Sub CaptureExponent()
    Dim n As Variant, row As Integer
    For Each n In Array(1E-14, 1E-15, 1E-16, 1.23E-12, 1.23E-13, 1.23E-14, CSng(1E-6), CSng(1E-7), CSng(1E-8), CSng(0.01234567), CSng(0.0123456), CSng(-0.0123456))
        row = row + 1
        Cells(row, 1).Value2 = "v:" & Format$(n, "General Number")
    Next
End Sub"#;
        let result = compare_native_probe(
            "IBIS_VBA_GENERAL_EXPONENT",
            source,
            "CaptureExponent",
            None,
            |sheet| std::array::from_fn::<_, 12, _>(|i| sheet.cell(i as u32, 0).unwrap().value.clone()),
        );
        let [windows, mac] = compare_saved_profiles::<12>(
            source, "CaptureExponent", "IBIS_VBA_GENERAL_EXPONENT",
        );
        assert_eq!(result, if cfg!(windows) { windows } else { mac });
        assert_eq!(result[2], CellValue::Text("v:1E-16".into()));
    }

    #[test]
    fn vba_workbook_close_class_lifecycle_native_probe() {
        use super::super::{ModuleKind, WorkbookExecution, compile_workbook_module, persist_vba_copy, saved_workbook_events, writer};
        let source = r#"Public tango As Class1, echoVar As Class1
Public Sub AppendTrace(ByVal token As String)
    Dim target As Range
    If ThisWorkbook.Worksheets(1).Range("B1").Value2 = "local" Then
        Set target = ThisWorkbook.Worksheets(1).Range("A1")
    Else
        Set target = Application.Workbooks("CloseDriver.xlsm").Worksheets(1).Range("A1")
    End If
    target.Value2 = target.Value2 & "/" & token
End Sub
Public Sub Prime()
    Set tango = New Class1
    tango.LabelText = "tango"
    Set echoVar = New Class1
    echoVar.LabelText = "echoVar"
    HoldStatic
    AppendTrace "prime"
End Sub
Sub HoldStatic()
    Static held As Class1
    Set held = New Class1
    held.LabelText = "static"
End Sub
Public Sub Auto_Close()
    AppendTrace "auto"
End Sub"#;
        let class = br#"VERSION 1.0 CLASS
BEGIN
  MultiUse = -1
END
Attribute VB_Name = "Class1"
Public LabelText As String
Private Sub Class_Terminate()
    Module1.AppendTrace LabelText
End Sub"#;
        let driver = r#"Sub Auto_Open()
    Dim subject As Workbook
    ThisWorkbook.Worksheets(1).Range("A1").Value2 = "start"
    Set subject = Workbooks.Open(ThisWorkbook.Path & Application.PathSeparator & "CloseSubject.xlsm")
    Application.Run "'CloseSubject.xlsm'!Prime"
    subject.Close SaveChanges:=False
    With ThisWorkbook.Worksheets(1).Range("A1")
        .Value2 = .Value2 & "/closed"
    End With
    ThisWorkbook.Save
End Sub"#;
        let blank = open(blank_file(Kind::Workbook).unwrap()).unwrap();
        let subject = blank.source.save_with_new_workbook_vba_project(&blank.presentation, |book, sheets| {
            let assemble = || -> Result<Vec<u8>, String> {
                let p = writer::create_workbook_project(source, book, sheets)?;
                let p = writer::append_module_file(p, ModuleKind::Class, class)?;
                let modules = inspect_project(p.clone())?;
                let book_module = modules.iter().find(|m| m.name == book).unwrap();
                let events = "Private Sub Workbook_BeforeClose(Cancel As Boolean)\nModule1.AppendTrace \"before\"\nIf ThisWorkbook.Worksheets(1).Range(\"D1\").Value2 = \"veto\" Then\nCancel = True\nModule1.AppendTrace \"cancel\"\nEnd If\nEnd Sub\nPrivate Sub Workbook_Deactivate()\nModule1.AppendTrace \"deactivate\"\nEnd Sub";
                writer::replace_source(p, book, &format!("{}\n{events}", book_module.source.trim_end()))
            };
            assemble().map_err(ibis_formats::Error::new)
        }).unwrap();
        if let Some(dir) = std::env::var_os("IBIS_VBA_CLOSE_LIFETIME_PROBE_DIR") {
            let dir = Path::new(&dir);
            persist_vba_copy(&dir.join("CloseSubject.xlsm"), &subject, "xlsm").unwrap();
            save_new_project_copy(&blank.source, &blank.presentation, driver, &dir.join("CloseDriver.xlsm")).unwrap();
        }
        if let Some(dir) = std::env::var_os("IBIS_VBA_CLOSE_CANCEL_PROBE_DIR") {
            let dir = Path::new(&dir);
            let driver = driver.replace("    subject.Close SaveChanges:=False", r#"    subject.Worksheets(1).Range("D1").Value2 = "veto"
    subject.Close SaveChanges:=False
    subject.Worksheets(1).Range("D1").Value2 = "allow"
    subject.Close SaveChanges:=False"#);
            persist_vba_copy(&dir.join("CloseSubject.xlsm"), &subject, "xlsm").unwrap();
            save_new_project_copy(&blank.source, &blank.presentation, &driver, &dir.join("CloseDriver.xlsm")).unwrap();
        }
        let reopened = open(subject).unwrap();
        let modules = inspect_project(reopened.source.workbook_vba_project(MAX_PROJECT_BYTES).unwrap().unwrap()).unwrap();
        assert!(modules.iter().any(|m| m.name == "Class1"));
        let events = modules.iter().find(|m| m.source.contains("Sub Workbook_BeforeClose")).unwrap();
        assert!(events.source.contains("Sub Workbook_Deactivate"));
        let index = modules.iter().position(|m| m.name == "Module1").unwrap();
        let native_trace = std::env::var_os("IBIS_VBA_CLOSE_LIFETIME_EXCEL_RESULT").map(|path| {
            let saved = open(std::fs::read(path).unwrap()).unwrap();
            let observer = sheet_of_slide(&saved.presentation.slides[0]).unwrap();
            let trace = &observer.cell(0, 0).unwrap().text;
            trace.strip_prefix("start").unwrap().strip_suffix("/closed").unwrap().to_string()
        });
        for (active, enabled, veto, expected) in [
            (true, true, false, "/prime/before/deactivate"),
            (false, true, false, "/prime/before"),
            (true, false, false, "/prime"),
            (true, true, true, "/prime/before/cancel/before/deactivate"),
        ] {
            let mut doc = Document::new(reopened.presentation.clone());
            let sheet = doc.presentation().slides[0].id;
            crate::vba_host::run_workbook_macro(&mut doc, sheet,
                "Sub SetObserver()\nRange(\"B1\").Value2 = \"local\"\nEnd Sub", "SetObserver", &[]).unwrap();
            let mut events = saved_workbook_events(&reopened.source).unwrap();
            let mut runner = compile_workbook_module(&modules, index, &[]).unwrap();
            events.runtime.dispatch(&mut doc, sheet, WorkbookExecution::Procedure {
                runner: &mut runner, procedure: "Prime", form: None, arguments: &mut [],
            }, &mut events.sheets, events.workbook.as_mut(), &mut events.enabled).unwrap();
            events.enabled = enabled;
            if veto {
                let set_flag = |doc: &mut Document, flag| {
                    let source = format!("Sub Flag()\nRange(\"D1\").Value2 = \"{flag}\"\nEnd Sub");
                    crate::vba_host::run_workbook_macro(doc, sheet, &source, "Flag", &[]).unwrap();
                };
                set_flag(&mut doc, "veto");
                let mut cancel = false;
                events.workbook_callback(&mut doc, sheet, "Workbook_BeforeClose", None, Some(&mut cancel)).unwrap();
                assert!(cancel);
                set_flag(&mut doc, "allow");
            }
            let mut cancel = false;
            events.workbook_callback(&mut doc, sheet, "Workbook_BeforeClose", None, Some(&mut cancel)).unwrap();
            assert!(!cancel);
            events.close(&mut doc, sheet, None, active, None).unwrap();
            let actual = &sheet_of_slide(&doc.presentation().slides[0]).unwrap().cell(0, 0).unwrap().text;
            assert_eq!(actual, expected);
            if veto && let Some(path) = std::env::var_os("IBIS_VBA_CLOSE_CANCEL_EXCEL_RESULT") {
                let saved = open(std::fs::read(path).unwrap()).unwrap();
                let observer = sheet_of_slide(&saved.presentation.slides[0]).unwrap();
                assert_eq!(observer.cell(0, 0).unwrap().text, format!("start{actual}/closed"));
            }
            if active && enabled && !veto && let Some(native) = &native_trace {
                assert_eq!(actual, native);
            }
        }
    }

    #[test]
    fn vba_local_release_layout_native_probe() {
        use super::super::{ModuleKind, compile_workbook_module, persist_vba_copy, writer};
        let names = ["tango", "echoVar", "bravo", "zulu", "alpha", "foxtrot", "midpoint", "charlie",
            "deltaVar", "hotel", "indiaVar", "juliet", "kilo", "lima", "mango", "november",
            "orange", "papa", "quebec", "romeo", "sierra", "uniformVar", "victor", "whiskey"];
        let mut source = String::from("Public journal As String\nPublic Sub Collect()\n");
        let mut helpers = String::new();
        for (row, (count, reverse, stride)) in [(2, false, 1), (3, false, 1), (4, false, 1),
            (8, false, 1), (8, true, 1), (24, false, 1), (24, true, 1), (24, false, 5)].into_iter().enumerate() {
            source.push_str(&format!("journal = \"\"\nRun{row}\nCells({}, 1) = journal\n", row + 1));
            helpers.push_str(&format!("Sub Run{row}()\n"));
            for n in 0..count {
                let at = if reverse { count-1-n } else { n };
                helpers.push_str(&format!("Dim {} As Class1\n", names[(at*stride)%count]));
            }
            for name in &names[..count] {
                helpers.push_str(&format!("Set {name} = New Class1\n{name}.labelText = \"{name}\"\n"));
            }
            helpers.push_str("End Sub\n");
        }
        let symbols: Vec<String> = ('a'..='z').map(|ch| format!("slot{ch}"))
            .chain(["担当", "取引先", "受注", "時刻", "集計", "住所", "単価", "備考"].map(String::from))
            .collect();
        source.push_str("journal = \"\"\nSymbols\nCells(9, 1) = journal\n");
        helpers.push_str("Sub Symbols()\n");
        for name in &symbols {
            helpers.push_str(&format!("Dim {name} As Class1\nSet {name} = New Class1\n{name}.labelText = \"{name}\"\n"));
        }
        helpers.push_str("End Sub\n");
        for (row, call) in [
            "ByValue MakeOne(\"t\"), MakeOne(\"e\"), MakeOne(\"b\"), MakeOne(\"z\")",
            "ImplicitObjects", "MixedLocals MakeOne(\"param\")",
        ].iter().enumerate() {
            source.push_str(&format!("journal = \"\"\n{call}\nCells({}, 1) = journal\n", row+10));
        }
        helpers.push_str(r#"
Function MakeOne(ByVal text As String) As Class1
    Set MakeOne = New Class1
    MakeOne.labelText = text
End Function
Sub ByValue(ByVal tango As Class1, ByVal echoVar As Class1, ByVal bravo As Class1, ByVal zulu As Class1)
End Sub
Sub ImplicitObjects()
    Set tango = MakeOne("t")
    Set echoVar = MakeOne("e")
    Set bravo = MakeOne("b")
    Set zulu = MakeOne("z")
End Sub
Sub MixedLocals(ByVal bravo As Class1)
    Dim tango As Class1, echoVar As Class1
    Set tango = MakeOne("t")
    Set echoVar = MakeOne("e")
    Set zulu = MakeOne("z")
End Sub
"#);
        source.push_str("End Sub\nSub Auto_Open()\nCollect\nThisWorkbook.Save\nEnd Sub\n");
        source.push_str(&helpers);
        let class = br#"VERSION 1.0 CLASS
BEGIN
  MultiUse = -1
END
Attribute VB_Name = "Class1"
Public labelText As String
Private Sub Class_Terminate()
    Module1.journal = Module1.journal & "/" & labelText
End Sub"#;
        let blank = open(blank_file(Kind::Workbook).unwrap()).unwrap();
        let bytes = blank.source.save_with_new_workbook_vba_project(&blank.presentation, |book, sheets| {
            writer::create_workbook_project(&source, book, sheets)
                .and_then(|p| writer::append_module_file(p, ModuleKind::Class, class))
                .map_err(ibis_formats::Error::new)
        }).unwrap();
        if let Some(path) = std::env::var_os("IBIS_VBA_RELEASE_LAYOUT_PROBE_PATH") {
            persist_vba_copy(Path::new(&path), &bytes, "xlsm").unwrap();
        }
        let book = open(bytes).unwrap();
        let modules = inspect_project(book.source.workbook_vba_project(MAX_PROJECT_BYTES).unwrap().unwrap()).unwrap();
        let index = modules.iter().position(|m| m.name == "Module1").unwrap();
        let mut document = Document::new(book.presentation);
        let sheet = document.presentation().slides[0].id;
        compile_workbook_module(&modules, index, &[]).unwrap().invoke(&mut document, sheet, "Collect", &[]).unwrap();
        let read = |s: &ibis_doc_model::Sheet| std::array::from_fn::<_, 12, _>(|i| s.cell(i as u32, 0).unwrap().text.clone());
        let values = read(sheet_of_slide(&document.presentation().slides[0]).unwrap());
        assert_eq!(&values[3..5], [
            "/midpoint/zulu/charlie/foxtrot/bravo/alpha/echoVar/tango",
            "/midpoint/zulu/charlie/bravo/foxtrot/alpha/echoVar/tango",
        ]);
        assert_eq!(&values[9..], ["/t/e/b/z", "/z/b/e/t", "/z/e/t/param"]);
        for (value, count) in values.iter().zip([2, 3, 4, 8, 8, 24, 24, 24]) {
            let mut released = value[1..].split('/').collect::<Vec<_>>();
            released.sort_unstable();
            let mut expected = names[..count].to_vec();
            expected.sort_unstable();
            assert_eq!(released, expected);
        }
        if let Some(path) = std::env::var_os("IBIS_VBA_RELEASE_LAYOUT_EXCEL_RESULT") {
            let native = open(std::fs::read(path).unwrap()).unwrap();
            assert_eq!(values, read(sheet_of_slide(&native.presentation.slides[0]).unwrap()));
        }
    }

    #[test]
    fn vba_cross_module_class_termination_native_probe() {
        use super::super::{compile_workbook_module, persist_vba_copy, writer, ModuleKind};
        let standard = r#"Public journal As String
Public rescue As Class1
Public Sub ProbeRelease()
    Dim primary As Class1, aliasRef As Class1
    journal = ""
    Set primary = New Class1
    primary.LabelText = "held"
    Set aliasRef = primary
    Helpers.DropRef primary
    Range("A1").Value2 = "one" & journal
    Helpers.DropRef aliasRef
    Range("A2").Value2 = "last" & journal
    Helpers.LeaveLocals
    Range("A3").Value2 = "return" & journal
    On Error Resume Next
    Helpers.FailLocal
    Range("A4").Value2 = CStr(Err.Number) & journal
    journal = ""
    Helpers.ForwardLocals
    Range("A5").Value2 = "forward" & journal
    journal = ""
    Helpers.ReverseLocals
    Range("A6").Value2 = "reverse" & journal
    journal = ""
    Helpers.MoreLocals
    Range("A7").Value2 = "many" & journal
    journal = ""
    Set primary = New Class1
    primary.LabelText = "rescue"
    Set primary = Nothing
    Range("A8").Value2 = "first" & journal
    Range("A9").Value2 = "alive=" & rescue.LabelText
    Set rescue = Nothing
    Range("A10").Value2 = "last" & journal
End Sub
Public Sub Auto_Open()
    ProbeRelease
    ThisWorkbook.Save
End Sub"#;
        let helpers = br#"Attribute VB_Name = "Helpers"
Public Sub DropRef(ByRef item As Class1)
    Set item = Nothing
    Module1.journal = Module1.journal & "/drop"
End Sub
Public Sub LeaveLocals()
    Dim first As Class1, second As Class1
    Set second = New Class1
    second.LabelText = "second"
    Set first = New Class1
    first.LabelText = "first"
End Sub
Public Sub ForwardLocals()
    Dim zebra As Class1, alpha As Class1, middle As Class1
    Set zebra = New Class1
    zebra.LabelText = "z"
    Set alpha = New Class1
    alpha.LabelText = "a"
    Set middle = New Class1
    middle.LabelText = "m"
End Sub
Public Sub ReverseLocals()
    Dim zebra As Class1, alpha As Class1, middle As Class1
    Set middle = New Class1
    middle.LabelText = "m"
    Set alpha = New Class1
    alpha.LabelText = "a"
    Set zebra = New Class1
    zebra.LabelText = "z"
End Sub
Public Sub MoreLocals()
    Dim tango As Class1
    Dim echoVar As Class1
    Dim bravo As Class1
    Dim zulu As Class1
    Dim alpha As Class1
    Dim foxtrot As Class1
    Dim midpoint As Class1
    Dim charlie As Class1
    Set tango = New Class1
    tango.LabelText = "tango"
    Set echoVar = New Class1
    echoVar.LabelText = "echoVar"
    Set bravo = New Class1
    bravo.LabelText = "bravo"
    Set zulu = New Class1
    zulu.LabelText = "zulu"
    Set alpha = New Class1
    alpha.LabelText = "alpha"
    Set foxtrot = New Class1
    foxtrot.LabelText = "foxtrot"
    Set midpoint = New Class1
    midpoint.LabelText = "midpoint"
    Set charlie = New Class1
    charlie.LabelText = "charlie"
End Sub
Public Sub FailLocal()
    Dim fault As Class1
    Set fault = New Class1
    fault.LabelText = "fault"
    Err.Raise 17
End Sub"#;
        let class = br#"VERSION 1.0 CLASS
BEGIN
  MultiUse = -1
END
Attribute VB_Name = "Class1"
Public LabelText As String
Private Sub Class_Terminate()
    Module1.journal = Module1.journal & "/" & LabelText
    If LabelText = "rescue" Then
        LabelText = "restored"
        Set Module1.rescue = Me
    End If
End Sub"#;
        let blank = open(blank_file(Kind::Workbook).unwrap()).unwrap();
        let bytes = blank.source.save_with_new_workbook_vba_project(&blank.presentation, |book, sheets| {
            writer::create_workbook_project(standard, book, sheets)
                .and_then(|project| writer::append_module_file(project, ModuleKind::Class, class))
                .and_then(|project| writer::append_module_file(project, ModuleKind::Standard, helpers))
                .map_err(ibis_formats::Error::new)
        }).unwrap();
        if let Some(path) = std::env::var_os("IBIS_VBA_CROSS_RELEASE_PROBE_PATH") {
            persist_vba_copy(Path::new(&path), &bytes, "xlsm").unwrap();
        }
        let book = open(bytes).unwrap();
        let modules = inspect_project(book.source.workbook_vba_project(MAX_PROJECT_BYTES).unwrap().unwrap()).unwrap();
        let mut runner = compile_workbook_module(&modules, modules.iter().position(|m| m.name == "Module1").unwrap(), &[]).unwrap();
        let mut doc = Document::new(book.presentation);
        let active = doc.presentation().slides[0].id;
        runner.invoke(&mut doc, active, "ProbeRelease", &[]).unwrap();
        let read = |s: &ibis_doc_model::Sheet| std::array::from_fn::<_, 10, _>(|i| s.cell(i as u32, 0).unwrap().text.clone());
        let actual = read(sheet_of_slide(&doc.presentation().slides[0]).unwrap());
        assert_eq!(actual[0], "one/drop");
        assert_eq!(actual[1], "last/drop/held/drop");
        assert_eq!(&actual[7..], ["first/rescue", "alive=restored", "last/rescue"]);
        assert_eq!(actual[3], format!("17{}/fault", actual[2].strip_prefix("return").unwrap()));
        if let Some(path) = std::env::var_os("IBIS_VBA_CROSS_RELEASE_EXCEL_RESULT") {
            let saved = open(std::fs::read(path).unwrap()).unwrap();
            assert_eq!(read(sheet_of_slide(&saved.presentation.slides[0]).unwrap()), actual);
        }
    }

    #[test]
    fn vba_with_binding_matches_excel_for_class_object_and_variant() {
        use super::super::{ModuleKind, compile_workbook_module, writer};

        let source = r#"Option Explicit
Public Sub WithBindings()
    Dim root As Class1, late As Object, boxed As Variant, n As Variant
    Set root = New Class1
    root.Entry = 1
    Set root.Child = New Class1
    root.Child.Entry = 2
    Set late = root
    Set boxed = root
    On Error Resume Next
    With root
        n = 32767 + .Entry
        Range("A1").Value2 = Err.Number
        Err.Clear
        With .Child
            n = 32767 + .Entry
            Range("A2").Value2 = Err.Number
            Err.Clear
        End With
    End With
    With late
        n = 32767 + .Entry
        Range("A3").Value2 = n
        Range("A4").Value2 = VarType(n)
    End With
    With boxed
        n = 32767 + .Child.Entry
        Range("A5").Value2 = n
        Range("A6").Value2 = VarType(n)
    End With
End Sub
Public Sub Auto_Open()
    WithBindings
    ThisWorkbook.Save
End Sub"#;
        if let Some(path) = std::env::var_os("IBIS_VBA_WITH_NATIVE_GENERATOR") {
            let mut generator = String::from(
                r#"Sub Auto_Open()
    Dim book As Workbook, component As Object, code As String, dest As String
    On Error GoTo Failed
    dest = ThisWorkbook.Path & Application.PathSeparator & "ExcelClassBindings.xlsm"
    If Len(Dir$(dest)) <> 0 Then Exit Sub
    Set book = Workbooks.Add(xlWBATWorksheet)
    Set component = book.VBProject.VBComponents.Add(2)
    component.CodeModule.AddFromString "Public Entry As Integer" & vbCrLf & "Public Child As Class1"
    Set component = book.VBProject.VBComponents.Add(1)
"#,
            );
            for line in source
                .lines()
                .take_while(|line| *line != "Public Sub Auto_Open()")
            {
                if line == "Option Explicit" {
                    continue;
                }
                generator.push_str(&format!(
                    "    code = code & \"{}\" & vbCrLf\n",
                    line.replace('"', "\"\"")
                ));
            }
            generator.push_str(
                r#"    component.CodeModule.AddFromString code
    book.SaveAs dest, xlOpenXMLWorkbookMacroEnabled
    Application.Run "'" & book.Name & "'!WithBindings"
    book.Save
    book.Close False
    Exit Sub
Failed:
    ThisWorkbook.Worksheets(1).Range("A1").Value2 = CStr(Err.Number) & " " & Err.Description
    ThisWorkbook.Save
End Sub"#,
            );
            prepare_probe(Path::new(&path), &generator, false);
        }
        let blank = open(blank_file(Kind::Workbook).unwrap()).unwrap();
        for (prefix, imported) in [
            ("IBIS_VBA_WITH_BINDINGS", false),
            ("IBIS_VBA_WITH_IMPORTED", true),
        ] {
            let bytes = blank.source.save_with_new_workbook_vba_project(&blank.presentation, |book, sheets| {
            let project = writer::create_workbook_project(source, book, sheets)
                .map_err(ibis_formats::Error::new)?;
            if imported {
                let class = b"VERSION 1.0 CLASS\r\nBEGIN\r\n  MultiUse = -1\r\nEND\r\nAttribute VB_Name = \"Class1\"\r\nAttribute VB_PredeclaredId = False\r\nOption Explicit\r\nPublic Entry As Integer\r\nPublic Child As Class1\r\n";
                return writer::append_module_file(project, ModuleKind::Class, class).map_err(ibis_formats::Error::new);
            }
            let project = writer::append_component(project, ModuleKind::Class).map_err(ibis_formats::Error::new)?;
            let modules = inspect_project(project.clone()).map_err(ibis_formats::Error::new)?;
            let class = modules.iter().find(|module| module.name == "Class1").unwrap();
            let body = format!("{}\nPublic Entry As Integer\nPublic Child As Class1\n", class.source.trim_end());
            writer::replace_source(project, "Class1", &body).map_err(ibis_formats::Error::new)
        }).unwrap();
            if let Some(path) = std::env::var_os(format!("{prefix}_PROBE_PATH")) {
                std::fs::write(path, &bytes).unwrap();
            }
            let package = open(bytes).unwrap();
            let modules = inspect_project(
                package
                    .source
                    .workbook_vba_project(MAX_PROJECT_BYTES)
                    .unwrap()
                    .unwrap(),
            )
            .unwrap();
            let index = modules
                .iter()
                .position(|module| module.name == "Module1")
                .unwrap();
            let mut compiled = compile_workbook_module(&modules, index, &[]).unwrap();
            let sheet = package.presentation.slides[0].id;
            let mut doc = Document::new(package.presentation);
            compiled
                .invoke(&mut doc, sheet, "WithBindings", &[])
                .unwrap();
            let values = |sheet: &ibis_doc_model::Sheet| {
                std::array::from_fn::<_, 6, _>(|i| {
                    sheet.cell(i as u32, 0).map(|cell| cell.value.clone())
                })
            };
            let actual = values(sheet_of_slide(&doc.presentation().slides[0]).unwrap());
            assert_eq!(
                actual,
                [6., 6., 32768., 3., 32769., 3.].map(|n| Some(CellValue::Number(n)))
            );
            if let Some(path) = std::env::var_os(format!("{prefix}_EXCEL_RESULT")) {
                let saved = open(std::fs::read(path).unwrap()).unwrap();
                assert_eq!(
                    values(sheet_of_slide(&saved.presentation.slides[0]).unwrap()),
                    actual
                );
            }
        }
    }

    #[test]
    fn vba_selection_and_active_cell_preserve_excel_binding_types() {
        let values = compare_native_probe(
            "IBIS_VBA_ACTIVE_TYPES",
            r#"Sub ActiveTypes()
    Dim target As Range, late As Object, text As Variant
    Set target = Range("A1")
    target.Select
    Set late = target
    text = "1"
    Range("B1") = target.Row = text
    Range("B2") = late.Row = text
    Range("B3") = Application.Selection.Row = text
    Range("B4") = Selection.Row = text
    Range("B5") = Application.ActiveCell.Row = text
    Range("B6") = ActiveCell.Row = text
    Range("B7") = ActiveSheet.Cells(1, 1).Row = text
    Range("B8") = Worksheets(1).Cells(1, 1).Row = text
    Range("B9") = target.Parent.Range("A1").Row = text
    Range("B10") = target.Worksheet.Range("A1").Row = text
    Range("B11") = ActiveWorkbook.Worksheets.Item(1).Range("A1").Row = text
    Range("B12") = ActiveWorkbook.ActiveSheet.Range("A1").Row = text
    Range("B13") = target.Cells.Item(1, 1).Row = text
    Range("B14") = target.Offset(0, 0).Row = text
    Range("B15") = target(1, 1).Row = text
    Range("B16") = target.Item(1, 1).Row = text
End Sub"#,
            "ActiveTypes",
            None,
            |sheet| std::array::from_fn::<_, 16, _>(|i| sheet.cell(i as u32, 1).unwrap().value.clone()),
        );
        assert_eq!(values, [
            true, false, false, false, true, true, false, false, false, true,
            false, false, false, true, false, false,
        ].map(CellValue::Bool));
    }

    #[test]
    fn vba_fill_palette_distance_native_probe() {
        let values = compare_native_probe(
            "IBIS_VBA_PALETTE_DISTANCE",
            r#"Sub ProbePaletteDistance()
    Dim n As Long
    For n = 0 To 255
        Range("C1").Interior.Color = RGB((n * 47) Mod 256, (n * 103) Mod 256, (n * 173) Mod 256)
        Cells(n + 1, 1).Value2 = Range("C1").Interior.ColorIndex
        Range("C1").Interior.Color = RGB(n, n, n)
        Cells(n + 257, 1).Value2 = Range("C1").Interior.ColorIndex
    Next
End Sub"#,
            "ProbePaletteDistance", None,
            |sheet| std::array::from_fn::<_, 512, _>(|i| sheet.cell(i as u32, 0).unwrap().value.clone()),
        );
        let grays = [(0..26, 1), (26..90, 56), (90..140, 16), (140..171, 48),
            (171..224, 15), (224..256, 2)];
        for (levels, index) in grays {
            for level in levels {
                assert_eq!(values[256 + level], CellValue::Number(f64::from(index)), "gray {level}");
            }
        }
        assert_eq!(values[..8], [1, 47, 50, 53, 15, 3, 10, 42].map(|i| CellValue::Number(f64::from(i))));
    }

    #[test]
    fn vba_tab_color_index_native_probe() {
        let values = compare_native_probe(
            "IBIS_VBA_TAB_PALETTE",
            r#"Sub ProbeTab()
    Dim t As Excel.Tab, n As Long, v As Variant
    Set t = ActiveSheet.Tab
    On Error Resume Next
    For Each v In Array(3, 32, 0, -1, -4105, -4142, 57)
        n = n + 1
        Err.Clear
        t.ColorIndex = v
        Cells(n, 1).Value2 = "v" & Err.Number & ":" & t.ColorIndex & ":" & t.Color
    Next
    For Each v In Array(RGB(100, 100, 100), RGB(120, 180, 200), RGB(1, 2, 3))
        n = n + 1
        t.Color = v
        Cells(n, 1).Value2 = "idx:" & t.ColorIndex
    Next
    For n = 0 To 255
        t.Color = RGB((n * 47) Mod 256, (n * 103) Mod 256, (n * 173) Mod 256)
        Cells(n + 11, 1).Value2 = t.ColorIndex
    Next
    t.ColorIndex = 32
End Sub"#,
            "ProbeTab", None,
            |sheet| std::array::from_fn::<_, 266, _>(|i| sheet.cell(i as u32, 0).map_or(CellValue::Text(String::new()), |c| c.value.clone())),
        );
        assert_eq!(values[..10], [
            "v0:3:255", "v0:32:16711680", "v9:32:16711680", "v9:32:16711680", "v9:32:16711680",
            "v0:-4142:False", "v9:-4142:False", "idx:16", "idx:42", "idx:1",
        ].map(|v| CellValue::Text(v.into())));
    }

    #[test]
    fn vba_interior_color_index_native_probe() {
        let values = compare_native_probe(
            "IBIS_VBA_FILL_INDEX",
            r#"Sub ProbeFillIndex()
    Dim fill As Interior, idx As Variant, i As Long
    Set fill = Range("C1").Interior
    On Error Resume Next
    For Each idx In Array(-4142, 3, 4, 56, -4105, 0, -1, 57, "3", 3.5)
        i = i + 1
        Err.Clear
        fill.ColorIndex = idx
        Cells(i, 1).Value2 = "e" & Err.Number & ":" & fill.ColorIndex & ":" & fill.Color
        Cells(i, 4).Interior.ColorIndex = idx
    Next
    fill.Color = RGB(1, 2, 3)
    Cells(11, 1).Value2 = "idx:" & fill.ColorIndex
    Cells(12, 1).Value2 = TypeName(Range("C1:C2").Interior.ColorIndex)
    fill.ColorIndex = 32
    Cells(13, 1).Value2 = "idx:" & fill.ColorIndex
    For Each idx In Array(RGB(100, 100, 100), RGB(200, 20, 30), RGB(60, 60, 180), RGB(120, 180, 200), RGB(240, 230, 220))
        i = i + 1
        fill.Color = idx
        Cells(3 + i, 1).Value2 = "idx:" & fill.ColorIndex
    Next
End Sub"#,
            "ProbeFillIndex",
            None,
            |sheet| std::array::from_fn::<_, 18, _>(|i| sheet.cell(i as u32, 0).map_or(CellValue::Text(String::new()), |c| c.value.clone())),
        );
        assert_eq!(values, [
            "e0:-4142:16777215", "e0:3:255", "e0:4:65280", "e0:56:3355443",
            "e0:-4105:16777215", "e0:-4142:16777215", "e0:-4105:16777215",
            "e9:-4105:16777215", "e0:3:255", "e0:4:65280", "idx:1", "Null", "idx:32", "idx:16", "idx:3", "idx:55", "idx:15", "idx:19",
        ].map(|value| CellValue::Text(value.into())));
    }

    #[test]
    fn vba_font_palette_index_matches_excel() {
        let results = compare_native_probe("IBIS_VBA_FONT_INDEX", r#"Sub ProbeFontIndex()
    Dim key As Variant, f As Font, i As Long, v As Variant, n As Long
    Set f = Range("A1").Font
    Range("E1") = "default:" & f.ColorIndex
    On Error Resume Next
    For Each key In Array(1, 2, 3, 32, 56, 57, -4105, -4142, 0, -1)
        f.ColorIndex = 3
        Err.Clear
        f.ColorIndex = key
        n = Err.Number
        i = i + 1
        Cells(i + 1, 5) = "v:" & n & ":" & f.ColorIndex & ":" & f.Color
    Next
    Range("A1").Font.ColorIndex = 3
    Range("A2").Font.ColorIndex = 4
    v = Range("A1:A2").Font.ColorIndex
    Range("E12") = TypeName(v)
End Sub"#, "ProbeFontIndex", None, |sheet| std::array::from_fn::<_, 12, _>(|i| {
            sheet.cell(i as u32, 4).map(|cell| cell.value.clone()).unwrap_or(CellValue::Empty)
        }));
        assert_eq!(results, [
            "default:1", "v:0:1:0", "v:0:2:16777215", "v:0:3:255", "v:0:32:16711680",
            "v:0:56:3355443", "v:9:3:255", "v:0:-4105:0", "v:0:3:255", "v:0:-4105:0",
            "v:0:3:255", "Null",
        ].map(|s| CellValue::Text(s.into())));
    }

    #[test]
    fn vba_range_text_compares_font_size_and_column_width() {
        let source = r#"Sub Probe()
    Dim w As Variant, font As Variant, size As Variant, r As Long
    Range("A1").Value2 = 1234.5
    Range("A2").Value2 = 1234.5
    Range("A2").NumberFormat = "0.00"
    For Each font In Array("Arial", "Courier New")
        Range("A1:A2").Font.Name = font
        For Each size In Array(10, 18)
            Range("A1:A2").Font.Size = size
            For Each w In Array(3, 5, 8, 14)
                Columns("A").ColumnWidth = w
                r = r + 1
                Cells(r, 6).Value2 = Columns("A").Width
                Cells(r, 4).Value2 = "[" & Range("A1").Text & "]"
                Cells(r, 5).Value2 = "[" & Range("A2").Text & "]"
            Next
        Next
    Next
End Sub"#;
        if std::env::var_os("IBIS_VBA_FONT_SWEEP_PROBE_PATH").is_some()
            || std::env::var_os("IBIS_VBA_FONT_SWEEP_EXCEL_RESULT").is_some() {
            let sweep = source.replace("For Each w In Array(3, 5, 8, 14)", "For w = 1 To 12 Step 0.25");
            compare_native_probe("IBIS_VBA_FONT_SWEEP", &sweep, "Probe", None, |sheet|
                std::array::from_fn::<_, 360, _>(|i| sheet.cell((i % 180) as u32, (3 + i / 180) as u32).unwrap().value.clone()));
        }
        let values = compare_native_probe("IBIS_VBA_FONT_WIDTH", source, "Probe", None, |sheet|
            std::array::from_fn::<_, 32, _>(|i| sheet.cell((i % 16) as u32, (3 + i / 16) as u32).unwrap().value.clone()));
        assert_eq!(values[3], CellValue::Text("[1234.5]".into()));
        assert_eq!(values[19], CellValue::Text("[1234.50]".into()));
    }

    #[test]
    fn vba_hidden_column_text_matches_excel() {
        let result = compare_native_probe("IBIS_VBA_HIDDEN_TEXT", r#"Sub Capture(ByVal dest As Long)
    Dim i As Long
    For i = 1 To 19
        Cells(i, dest).Value2 = "[" & Cells(i, 1).Text & "]"
    Next
End Sub
Sub Probe()
    Columns("A").ColumnWidth = 18
    Range("A1").Value2 = 1234.5
    Range("A2").Value2 = 1234.5
    Range("A2").NumberFormat = "0.00"
    Range("A3").Value2 = 45293
    Range("A3").NumberFormat = "yyyy-mm-dd"
    Range("A4").Value2 = True
    Range("A5").Value2 = "sample text"
    Range("A7").Value2 = 0
    Range("A8").Value2 = -1
    Range("A9").Value2 = 1
    Range("A10").Formula = "=1/0"
    Range("A11").Value2 = 12
    Range("A11").ShrinkToFit = True
    Range("A12").Value2 = 12
    Range("A12").NumberFormat = "0.00"
    Range("A12").ShrinkToFit = True
    Range("A13").Value2 = 0.12
    Range("A14").Value2 = 0.51
    Range("A15").Value2 = 9.01
    Range("A16").Value2 = 12
    Range("A17").Value2 = -0.01
    Range("A18").Value2 = 9.51
    Range("A19").Value2 = 0.5
    Capture 3
    Columns("A").Hidden = True
    Capture 4
    Columns("A").Hidden = False
    Capture 5
End Sub"#, "Probe", None, |sheet| std::array::from_fn::<_, 57, _>(|i| {
            sheet.cell((i % 19) as u32, (2 + i / 19) as u32).unwrap().value.clone()
        }));
        assert_eq!(result[19..38], [
            "[#]", "[]", "[]", "[]", "[sample text]", "[]", "[0]", "[#]", "[1]", "[]",
            "[12]", "[12.00]", "[0]", "[1]", "[9]", "[#]", "[#]", "[#]", "[1]",
        ].map(|text| CellValue::Text(text.into())));
        assert_eq!(result[..19], result[38..]);
    }

    #[test]
    fn vba_axis_and_relative_range_addresses_match_excel() {
        let fixture = include_str!("../../../ibis-vba/tests/fixtures/worksheet_relative_range_parity.bas");
        let source = format!(r#"{}
Sub ProbeAxes()
    On Error Resume Next
    ProbeRelativeRange
    Err.Clear
    Cells(12, 1) = Range("$D:$B").Address
    Cells(12, 2) = Err.Number
    Err.Clear
    Cells(13, 1) = Range("2:$3").Address
    Cells(13, 2) = Err.Number
    Err.Clear
    Cells(14, 1) = Range("A:C").Rows(1048576).Address
    Cells(14, 2) = Err.Number
    Err.Clear
    Cells(15, 1) = Range("1:3").Columns(16384).Address
    Cells(15, 2) = Err.Number
    Err.Clear
    Cells(16, 1) = Range("B:D 2:3").Address
    Cells(16, 2) = Err.Number
    Err.Clear
    Cells(17, 1) = Range("C3").Range("$1:$2").Address
    Cells(17, 2) = Err.Number
    Err.Clear
    Cells(18, 1) = Range("C3").Range("$A:$B").Address
    Cells(18, 2) = Err.Number
    Err.Clear
    Cells(19, 1) = Range("C3").Range("A:B 2:3").Address
    Cells(19, 2) = Err.Number
    Dim invalid As Variant, target As Range, n As Long
    On Error Resume Next
    For Each invalid In Array("XFE:XFE", "1048577:1048577", "A1 B1")
        n = n + 1
        Err.Clear
        Set target = Range(invalid)
        Cells(19 + n, 2) = Err.Number
    Next
End Sub"#, fixture.split_once('\n').unwrap().1);
        let results = compare_native_probe("IBIS_VBA_RELATIVE_AXES", &source, "ProbeAxes", None, |sheet| {
            std::array::from_fn::<_, 44, _>(|i| sheet.cell((i / 2) as u32, (i % 2) as u32)
                .map_or(CellValue::Empty, |cell| cell.value.clone()))
        });
        assert_eq!(results[36], CellValue::Text("$C$4:$D$5".into()));
        assert_eq!(results[43], CellValue::Number(1004.));
    }

    #[test]
    fn vba_range_geometry_variant_types_native_probe() {
        let values = compare_native_probe(
            "IBIS_VBA_GEOMETRY_TYPES",
            r#"Sub GeometryTypes()
    Dim target As Range, text As Variant
    Set target = Range("A1")
    text = "0"
    Range("B1") = TypeName(target.CountLarge)
    Range("B2") = TypeName(Cells.CountLarge)
    Range("B3") = target.CountLarge > text
    Range("B4") = target.Width > text
    Range("B5") = target.Height > text
    Range("B6") = target.Left = text
    Range("B7") = target.Top = text
    Range("B8") = Cells.CountLarge
End Sub"#,
            "GeometryTypes",
            None,
            |sheet| std::array::from_fn::<_, 8, _>(|i| sheet.cell(i as u32, 1).unwrap().value.clone()),
        );
        #[cfg(target_pointer_width = "64")]
        assert!(values[..2].iter().all(|value| *value == CellValue::Text("LongLong".into())));
        assert!(values[2..7].iter().all(|value| *value == CellValue::Bool(false)));
        assert_eq!(values[7], CellValue::Number(17179869184.));
    }

    #[test]
    fn vba_current_region_native_probe() {
        let source = r#"
Option Explicit
Public Sub ProbeCurrentRegion()
    Range("B2").Value2 = 1
    Range("C3").Value2 = 2
    Range("G2:H2").Merge
    Range("G2").Value2 = 3
    Range("I2").Value2 = 4
    Range("M2:N3").Value2 = 5
    Range("M8:N9").Value2 = 6
    Range("M15:N15").Merge
    Range("O15").Value2 = 7
    Range("Q1").Value2 = Range("B2").CurrentRegion.Address
    Range("Q2").Value2 = Range("C3").CurrentRegion.Address
    Range("Q3").Value2 = Range("B3").CurrentRegion.Address
    Range("Q4").Value2 = Range("G2").CurrentRegion.Address
    Range("Q5").Value2 = Range("H2").CurrentRegion.Address
    Range("Q6").Value2 = Range("I2").CurrentRegion.Address
    Range("Q7").Value2 = Range("M2:N8").CurrentRegion.Address
    Range("Q8").Value2 = Union(Range("M2"), Range("M8")).CurrentRegion.Address
    Range("Q9").Value2 = Range("A1").CurrentRegion.Address
    Range("Q10").Value2 = Range("F2").CurrentRegion.Address
    Range("Q11").Value2 = Range("M15").CurrentRegion.Address
    Range("Q12").Value2 = Range("N15").CurrentRegion.Address
    Range("Q13").Value2 = Range("O15").CurrentRegion.Address
End Sub
"#;
        let rust = compare_native_probe(
            "IBIS_VBA_CURRENT_REGION",
            source,
            "ProbeCurrentRegion",
            None,
            |sheet| {
                std::array::from_fn::<_, 13, _>(|row| {
                    sheet.cell(row as u32, 16).unwrap().value.clone()
                })
            },
        );
        assert_eq!(
            rust,
            [
                "$B$2:$C$3",
                "$B$2:$C$3",
                "$B$2:$C$3",
                "$G$2:$I$2",
                "$G$2:$I$2",
                "$G$2:$I$2",
                "$M$2:$N$3",
                "$M$2:$N$3",
                "$A$1:$C$3",
                "$F$2:$I$2",
                "$M$15:$N$15",
                "$M$15:$O$15",
                "$O$15",
            ]
            .map(|address| CellValue::Text(address.into()))
        );
    }

    #[test]
    fn vba_range_end_native_probe() {
        let source = r#"
Option Explicit
Public Sub ProbeRangeEnd()
    Range("B2:B5").Value2 = 1
    Range("B7").Value2 = 2
    Rows("3:3").Hidden = True
    Rows("5:5").Hidden = True
    Range("E10:F11").Merge
    Range("E10").Value2 = 3
    Range("G10").Value2 = 4
    Range("E12").Value2 = 5
    Range("E14").Value2 = 6
    Range("Q1").Value2 = Range("B2").End(xlDown).Address
    Range("Q2").Value2 = Range("B3").End(xlDown).Address
    Range("Q3").Value2 = Range("B7").End(xlUp).Address
    Range("Q4").Value2 = Range("E10").End(xlToRight).Address
    Range("Q5").Value2 = Range("G10").End(xlToLeft).Address
    Range("Q6").Value2 = Range("E10").End(xlDown).Address
    Range("Q7").Value2 = Range("F11").End(xlToLeft).Address
    Range("Q8").Value2 = Range("E12").End(xlUp).Address
    Range("Q9").Value2 = Union(Range("E10"), Range("B2")).End(xlDown).Address
    Range("Q10").Value2 = Range("E10:F14").End(xlDown).Address
End Sub
"#;
        let rust = compare_native_probe(
            "IBIS_VBA_RANGE_END",
            source,
            "ProbeRangeEnd",
            None,
            |sheet| {
                std::array::from_fn::<_, 10, _>(|row| {
                    sheet.cell(row as u32, 16).unwrap().value.clone()
                })
            },
        );
        assert_eq!(
            rust,
            [
                "$B$4", "$B$4", "$B$4", "$G$10", "$E$10", "$E$12", "$A$11", "$E$10", "$E$12",
                "$E$12",
            ]
            .map(|address| CellValue::Text(address.into()))
        );
    }

    #[test]
    fn vba_external_range_address_native_probe() {
        let source = r#"
Option Explicit
Public Sub ProbeExternalAddress()
    ActiveSheet.Name = "Site's data"
    Range("Q1").Value2 = Range("B2:C3").Address(External:=True)
    Range("Q2").Value2 = Range("A1,C3").Address(External:=True)
    Range("Q3").Value2 = Range("A1,C3").Address(External:=True, ReferenceStyle:=xlR1C1)
    Range("Q4").Value2 = Range("B2:C3").Address(False, False, xlR1C1, True, Range("C4"))
    Range("Q5").Value2 = Range("2:4").Address(External:=True, ReferenceStyle:=xlR1C1)
    Range("Q6").Value2 = Range("D:F").AddressLocal(External:=True)
End Sub
"#;
        let workbook_path = std::env::var("IBIS_VBA_EXTERNAL_ADDRESS_EXCEL_RESULT")
            .unwrap_or_else(|_| "Sales' Review.xlsm".into());
        let workbook = Path::new(&workbook_path)
            .file_name()
            .unwrap()
            .to_string_lossy()
            .replace('\'', "''");
        let rust = compare_native_probe(
            "IBIS_VBA_EXTERNAL_ADDRESS",
            source,
            "ProbeExternalAddress",
            Some(workbook_path.clone()),
            |sheet| {
                std::array::from_fn::<_, 6, _>(|row| {
                    sheet.cell(row as u32, 16).unwrap().value.clone()
                })
            },
        );
        assert_eq!(
            rust,
            [
                "$B$2:$C$3",
                "$A$1,$C$3",
                "R1C1,R3C3",
                "R[-2]C[-1]:R[-1]C",
                "R2:R4",
                "$D:$F",
            ]
            .map(|address| CellValue::Text(format!("[{workbook}]Site''s data'!{address}").into()))
        );
    }

    #[test]
    fn vba_type_of_variant_native_probe() {
        let source = r#"
Option Explicit
Public Sub CheckTypeOf()
    Dim item As Object, value As Variant, result As Boolean
    value = 42
    On Error Resume Next
    result = TypeOf value Is Object
    Range("A1").Value2 = result
    Range("A2").Value2 = Err.Number
    Err.Clear
    result = TypeOf item Is Object
    Range("B1").Value2 = result
    Range("B2").Value2 = Err.Number
    Err.Clear
    Set item = New Collection
    result = TypeOf item Is Object
    Range("C1").Value2 = result
    Range("C2").Value2 = Err.Number
End Sub
"#;
        let rust = compare_native_probe("IBIS_VBA_TYPE_OF", source, "CheckTypeOf", None, |sheet| {
            std::array::from_fn::<_, 6, _>(|row| {
                sheet
                    .cell((row % 2) as u32, (row / 2) as u32)
                    .unwrap()
                    .value
                    .clone()
            })
        });
        assert_eq!(
            rust,
            [
                CellValue::Bool(false),
                CellValue::Number(0.),
                CellValue::Bool(false),
                CellValue::Number(91.),
                CellValue::Bool(true),
                CellValue::Number(0.),
            ]
        );
    }

    #[test]
    fn vba_nested_control_flow_native_probe() {
        let source = r#"
Option Explicit
Public Sub ProbeControlFlow()
    Dim trace As String
    On 1 GoTo start
    If FailingSelector() Then
start:
        trace = trace & "start/"
        On 2 GoSub other, chosen
        trace = trace & "returned/"
        GoTo done
    End If
    Select Case FailingSelector()
        Case 1
other:
            trace = trace & "wrong/"
            Return
        Case 2
            If FailingSelector() Then
chosen:
                trace = trace & "chosen/"
                GoSub leaf
                Return
            End If
    End Select
    If FailingSelector() Then
leaf:
        trace = trace & "leaf/"
        Return
    Else
done:
        trace = trace & "done"
    End If
    Range("A1").Value2 = trace
    ProbeErrorResume
End Sub

Private Sub ProbeErrorResume()
    On Error GoTo handler
    Err.Raise 5
    Exit Sub
    If False Then
handler:
        Range("A2").Value2 = Err.Number
        Resume recovered
    End If
    Select Case FailingSelector()
        Case 1
recovered:
            Range("A3").Value2 = Err.Number
    End Select
    Range("A4").Value2 = "finished"
End Sub

Private Function FailingSelector() As Long
    Err.Raise 53
End Function
"#;
        let rust = compare_native_probe(
            "IBIS_VBA_CONTROL_FLOW",
            source,
            "ProbeControlFlow",
            None,
            |sheet| {
                std::array::from_fn::<_, 4, _>(|row| {
                    sheet.cell(row as u32, 0).unwrap().value.clone()
                })
            },
        );
        assert_eq!(
            rust,
            [
                CellValue::Text("start/chosen/leaf/returned/done".into()),
                CellValue::Number(5.),
                CellValue::Number(0.),
                CellValue::Text("finished".into()),
            ]
        );
    }

    #[test]
    fn vba_negative_dates_native_probe() {
        let source = r#"
Option Explicit
Public Sub ProbeNumericParity()
    Dim historic As Date
    historic = CDate(-1.75)
    Range("A1").Value2 = CDbl(historic + 0.25)
    Range("A2").Value2 = historic - CDate(-1.25)
    Range("A3").Value2 = VarType(historic - CDate(-1.25))
    Range("A4").Value2 = historic > -1.25
    Range("A5").Value2 = CDate(-0.25) = CDate(0.25)
    Range("A6").Value2 = CDbl(DateAdd("h", 6, historic))
    Range("A7").Value2 = CDbl(DateAdd("h", 12, historic))
End Sub
"#;
        let rust = compare_native_probe(
            "IBIS_VBA_NEGATIVE_DATE",
            source,
            "ProbeNumericParity",
            None,
            |sheet| {
                std::array::from_fn::<_, 7, _>(|row| {
                    sheet.cell(row as u32, 0).unwrap().value.clone()
                })
            },
        );
        assert_eq!(
            rust,
            [
                CellValue::Number(-1.5),
                CellValue::Number(-0.5),
                CellValue::Number(5.),
                CellValue::Bool(false),
                CellValue::Bool(false),
                CellValue::Number(0.),
                CellValue::Number(0.25),
            ]
        );
    }

    #[test]
    fn vba_general_number_native_probe() {
        let source = r#"
Option Explicit
Public Sub ProbeGeneralNumber()
    Range("A1").Value2 = "v:" & Format$(1.2345678901234567#, "General Number")
    Range("A2").Value2 = "v:" & Format$(0.00000000012345678901234567#, "General Number")
    Range("A3").Value2 = "v:" & Format$(1000000000000000#, "General Number")
    Range("A4").Value2 = "v:" & Format$(CSng(12345678), "General Number")
    Range("A5").Value2 = "v:" & Format$(1.2345678901234567#)
    Range("A6").Value2 = "v:" & Format$(0.00000000012345678901234567#)
    Range("A7").Value2 = "v:" & Format$(2.5, "0")
    Range("A8").Value2 = "v:" & Format$(-2.5, "0")
    On Error Resume Next
    Range("A9").Value2 = "v:" & Format$("abc", "Fixed")
    Range("A10").Value2 = Err.Number
    Err.Clear
    Range("A11").Value2 = "v:" & Format$(0.00001#, "General Number")
    Range("A12").Value2 = "v:" & Format$(0.0001#, "General Number")
    Range("A13").Value2 = "v:" & Format$(0.000001#, "General Number")
    Range("A14").Value2 = "v:" & Format$(CSng(0.012345678), "General Number")
    Range("A15").Value2 = "v:" & Format$("12", "Fixed")
    Range("A16").Value2 = "v:" & Format$(True)
    Range("A17").Value2 = "v:" & Format$(True, "General Number")
    Range("A18").Value2 = "v:" & Format$("abc", "0.00")
    Range("A19").Value2 = Err.Number
End Sub
"#;
        let rust = compare_native_probe(
            "IBIS_VBA_GENERAL_NUMBER",
            source,
            "ProbeGeneralNumber",
            None,
            |sheet| {
                std::array::from_fn::<_, 19, _>(|row| {
                    sheet
                        .cell(row as u32, 0)
                        .map_or(CellValue::Empty, |cell| cell.value.clone())
                })
            },
        );
        let [windows, mac] = compare_saved_profiles::<19>(
            source, "ProbeGeneralNumber", "IBIS_VBA_GENERAL_NUMBER",
        );
        assert_eq!(rust, if cfg!(windows) { windows } else { mac });
        assert_eq!(
            rust,
            [
                Some("v:1.23456789012346"),
                Some("v:1.23456789012346E-10"),
                Some("v:1E+15"),
                Some("v:1.234568E+07"),
                Some("v:1.23456789012346"),
                Some("v:1.23456789012346E-10"),
                Some("v:3"),
                Some("v:-3"),
                Some("v:abc"),
                None,
                Some(if cfg!(windows) { "v:0.00001" } else { "v:1E-05" }),
                Some("v:0.0001"),
                Some(if cfg!(windows) { "v:0.000001" } else { "v:1E-06" }),
                Some(if cfg!(windows) { "v:1.234568E-02" } else { "v:0.01234568" }),
                Some("v:12.00"),
                Some("v:True"),
                Some("v:-1"),
                Some("v:abc"),
                None,
            ]
            .map(|text| text.map_or(CellValue::Number(0.), |text| CellValue::Text(text.into())))
        );
    }

    fn append_probe_form_events(
        project: Vec<u8>,
        activated: &str,
        terminated: &str,
    ) -> Result<Vec<u8>, String> {
        let modules = inspect_project(project.clone())?;
        let form = modules
            .iter()
            .find(|module| module.name == "UserForm1")
            .ok_or("Missing UserForm1")?;
        let source = format!(
            "{}\nPrivate Sub UserForm_Activate()\n    Range(\"{activated}\").Value2 = \"shown\"\n    Me.Hide\nEnd Sub\nPrivate Sub UserForm_Terminate()\n    Range(\"{terminated}\").Value2 = \"unloaded\"\nEnd Sub\n",
            form.source.trim_end()
        );
        super::super::writer::replace_source(project, "UserForm1", &source)
    }

    #[test]
    fn vba_form_text_properties_native_probe() {
        use super::super::{compile_workbook_module, form::{ControlEdit, NewControl}, persist_vba_copy, writer};
        let initialize = r#"Private Sub UserForm_Initialize()
    Dim v As Variant, i As Long
    Cells(7, 1).Value2 = "design:" & Me.Tag
    On Error Resume Next
    For Each v In Array(42, True, 3.5, "", Empty, Null)
        i = i + 1
        Err.Clear
        Me.Tag = v
        Cells(i, 1).Value2 = "e" & Err.Number & ":" & Me.Tag
        Err.Clear
        Me.Caption = v
        Cells(i, 2).Value2 = "e" & Err.Number & ":" & Me.Caption
        Err.Clear
        Me.CommandButton1.Tag = v
        Cells(i, 3).Value2 = "e" & Err.Number & ":" & Me.CommandButton1.Tag
        Err.Clear
        Me.CommandButton1.ControlTipText = v
        Cells(i, 4).Value2 = "e" & Err.Number & ":" & Me.CommandButton1.ControlTipText
    Next
End Sub"#;
        let blank = open(blank_file(Kind::Workbook).unwrap()).unwrap();
        let bytes = blank.source.save_with_new_workbook_vba_project(&blank.presentation, |book, sheets| {
            let assemble = || -> Result<Vec<u8>, String> {
                let startup = "Sub Auto_Open()\nLoad UserForm1\nUnload UserForm1\nThisWorkbook.Save\nEnd Sub";
                let project = writer::append_blank_form(writer::create_workbook_project(startup, book, sheets)?)?;
                let project = writer::edit_form_controls(project, "UserForm1", &ControlEdit::Append(NewControl::CommandButton))?;
                let modules = inspect_project(project.clone())?;
                let form = modules.iter().find(|m| m.name == "UserForm1").unwrap();
                let source = format!("{}\n{initialize}", form.source.trim_end());
                let bytes = writer::replace_source(project, "UserForm1", &source)?;
                use std::io::{Cursor, Read, Write};
                let mut file = cfb::CompoundFile::open(Cursor::new(bytes)).map_err(|e| e.to_string())?;
                let path = Path::new("/UserForm1/\u{3}VBFrame");
                let mut frame = String::new();
                file.open_stream(path).map_err(|e| e.to_string())?.read_to_string(&mut frame).map_err(|e| e.to_string())?;
                let (head, end) = frame.rsplit_once("End\r\n").ok_or("Missing form declaration")?;
                let frame = format!("{head}   Tag = \"seed: \"\"A\"\"\"\r\nEnd\r\n{end}");
                file.create_stream(path).map_err(|e| e.to_string())?.write_all(frame.as_bytes()).map_err(|e| e.to_string())?;
                file.flush().map_err(|e| e.to_string())?;
                Ok(file.into_inner().into_inner())
            };
            assemble().map_err(ibis_formats::Error::new)
        }).unwrap();
        if let Some(path) = std::env::var_os("IBIS_VBA_FORM_TEXT_PROBE_PATH") {
            persist_vba_copy(Path::new(&path), &bytes, "xlsm").unwrap();
        }
        let book = open(bytes).unwrap();
        let modules = inspect_project(book.source.workbook_vba_project(MAX_PROJECT_BYTES).unwrap().unwrap()).unwrap();
        let index = modules.iter().position(|m| m.name == "UserForm1").unwrap();
        let module = &modules[index];
        let mut instance = module.design.as_ref().unwrap().as_ref().unwrap()
            .instantiate(&module.name, module.form_objects.as_deref().unwrap()).unwrap();
        let mut document = Document::new(book.presentation);
        let sheet = document.presentation().slides[0].id;
        compile_workbook_module(&modules, index, &[]).unwrap()
            .invoke_form(&mut document, sheet, "UserForm_Initialize", &mut instance, &mut true).unwrap();
        let read = |s: &ibis_doc_model::Sheet| std::array::from_fn::<_, 25, _>(|i| s.cell((i/4) as u32, (i%4) as u32).map(|c| c.text.clone()));
        let values = read(sheet_of_slide(&document.presentation().slides[0]).unwrap());
        // The first captures predate the design-time Tag check. Require the original
        // coercion loop in the saved module as well as all 24 output cells.
        if let Some(path) = std::env::var_os("IBIS_VBA_FORM_TEXT_COERCION_RESULT") {
            let native = open(std::fs::read(path).unwrap()).unwrap();
            let modules = inspect_project(native.source.workbook_vba_project(MAX_PROJECT_BYTES).unwrap().unwrap()).unwrap();
            let form = modules.iter().find(|module| module.name == "UserForm1").unwrap();
            let body = |source: &str| source.lines().map(str::trim).skip_while(|line| *line != "On Error Resume Next")
                .take_while(|line| *line != "End Sub").collect::<Vec<_>>().join("\n").to_lowercase();
            assert_eq!(body(&form.source), body(initialize));
            let saved = read(sheet_of_slide(&native.presentation.slides[0]).unwrap());
            assert_eq!(values[..24], saved[..24]);
            assert!(saved[24].is_none());
        }
        if let Some(path) = std::env::var_os("IBIS_VBA_FORM_TEXT_EXCEL_RESULT") {
            let native = open(std::fs::read(path).unwrap()).unwrap();
            assert_eq!(values, read(sheet_of_slide(&native.presentation.slides[0]).unwrap()));
        }
        for (row, expected) in ["e0:42", "e0:True", "e0:3.5", "e0:", "e0:", "e94:"].iter().enumerate() {
            assert!(values[row*4..row*4+4].iter().all(|v| v.as_deref() == Some(*expected)));
        }
        assert_eq!(values[24].as_deref(), Some("design:seed: \"A\""));
    }

    #[test]
    fn vba_excel_loads_each_new_standard_form_control() {
        use super::super::{form::{ControlEdit, NewControl}, persist_vba_copy, writer};
        use NewControl::*;
        let controls = [
            (CommandButton, "CommandButton"), (Label, "Label"), (TextBox, "TextBox"),
            (CheckBox, "CheckBox"), (OptionButton, "OptionButton"), (ToggleButton, "ToggleButton"),
            (ComboBox, "ComboBox"), (ListBox, "ListBox"), (Frame, "Frame"),
            (Image, "Image"), (TabStrip, "TabStrip"), (SpinButton, "SpinButton"),
            (ScrollBar, "ScrollBar"), (MultiPage, "MultiPage"),
        ];
        let startup = "Public Sub Auto_Open()\nLoad UserForm1\nUnload UserForm1\nThisWorkbook.Save\nEnd Sub";
        let mut initialize = String::from("Private Sub UserForm_Initialize()\n");
        for (index, (_, name)) in controls.iter().enumerate() {
            initialize.push_str(&format!("Range(\"A{}\").Value2 = TypeName(Me.Controls(\"{name}1\"))\n", index + 1));
        }
        initialize.push_str(r#"Range("A15").Value2 = TypeName(Me)
    Dim typedForm As UserForm1
    Set typedForm = Me
    Range("A16").Value2 = TypeOf typedForm Is UserForm1
    Range("A17").Value2 = TypeOf typedForm Is MSForms.UserForm
    Range("A18").Value2 = TypeOf typedForm Is MSForms.Control
End Sub"#);
        let blank = open(blank_file(Kind::Workbook).unwrap()).unwrap();
        let bytes = blank.source.save_with_new_workbook_vba_project(&blank.presentation, |book, sheets| {
            let assemble = || -> Result<Vec<u8>, String> {
                let mut project = writer::append_blank_form(writer::create_workbook_project(startup, book, sheets)?)?;
                for &(control, _) in &controls {
                    project = writer::edit_form_controls(project, "UserForm1", &ControlEdit::Append(control))?;
                }
                let modules = inspect_project(project.clone())?;
                let form = modules.iter().find(|module| module.name == "UserForm1").unwrap();
                let source = format!("{}\n{initialize}", form.source.trim_end());
                writer::replace_source(project, "UserForm1", &source)
            };
            assemble().map_err(ibis_formats::Error::new)
        }).unwrap();
        if let Some(path) = std::env::var_os("IBIS_VBA_STANDARD_CONTROLS_PROBE_PATH") {
            persist_vba_copy(Path::new(&path), &bytes, "xlsm").unwrap();
        }
        let validate = |bytes, native, check_form_type| {
            let book = open(bytes).unwrap();
            let project = book.source.workbook_vba_project(MAX_PROJECT_BYTES).unwrap().unwrap();
            let modules = inspect_project(project).unwrap();
            let module = modules.iter().find(|m| m.name == "UserForm1").unwrap();
            let design = module.design.as_ref().unwrap().as_ref().unwrap();
            let mut instance = design.instantiate(&module.name, module.form_objects.as_deref().unwrap()).unwrap();
            let saved = sheet_of_slide(&book.presentation.slides[0]).unwrap();
            let mut document = Document::new(book.presentation.clone());
            let worksheet = document.presentation().slides[0].id;
            let index = modules.iter().position(|m| m.name == "UserForm1").unwrap();
            let mut runner = super::super::compile_workbook_module(&modules, index, &[]).unwrap();
            runner.invoke_form(&mut document, worksheet, "UserForm_Initialize", &mut instance, &mut true).unwrap();
            let executed = sheet_of_slide(&document.presentation().slides[0]).unwrap();
            assert_eq!(executed.cell(14, 0).unwrap().text, "UserForm1");
            if native { assert_eq!(saved.cell(14, 0).unwrap().text, "UserForm1"); }
            if check_form_type {
                for (i, value) in [true, true, false].into_iter().enumerate() {
                    assert_eq!(executed.cell(15 + i as u32, 0).unwrap().value, CellValue::Bool(value));
                    if native { assert_eq!(saved.cell(15 + i as u32, 0).unwrap().value, CellValue::Bool(value)); }
                }
            }
            for (i, (_, name)) in controls.iter().enumerate() {
                assert!(instance.controls.iter().any(|c| c.name == format!("{name}1")), "{name}");
                assert_eq!(executed.cell(i as u32, 0).unwrap().text, *name);
                if native {
                    assert_eq!(saved.cell(i as u32, 0).map(|c| c.text.as_str()), Some(*name));
                }
            }
        };
        validate(bytes, false, true);
        if let Some(path) = std::env::var_os("IBIS_VBA_STANDARD_CONTROLS_EXCEL_RESULT") {
            validate(std::fs::read(path).unwrap(), true, false);
        }
        if let Some(path) = std::env::var_os("IBIS_VBA_NAMED_FORM_TYPE_EXCEL_RESULT") {
            validate(std::fs::read(path).unwrap(), true, true);
        }
    }

    #[test]
    fn vba_nested_worksheet_array_parity() {
        let source = r#"
Public Sub MatrixProbe()
    Dim j, t, k
    On Error Resume Next
    j = Array(Array("b", 2), Array("a", 1, "x"))
    k = Array(Array(1, 2), Array(3, 4))
    t = Application.Transpose(j)
    Range("A1") = Err.Number
    Range("A2") = TypeName(t)
    Range("A3") = t
    Err.Clear
    t = Application.Transpose(k)
    Range("A4") = Err.Number
    Range("A5") = TypeName(t)
    Range("A6") = t
    Err.Clear
    Range("A7") = Application.Index(j, 2, 2)
    Range("A8") = Err.Number
    Err.Clear
    Range("A9") = Application.Index(k, 2, 2)
    Range("A10") = Err.Number
    Err.Clear
    Range("A11") = Application.WorksheetFunction.Sum(k)
    Range("A12") = Err.Number
    Err.Clear
    Range("A13") = Application.Sum(k)
    Range("A14") = Err.Number
End Sub
"#;
        let result = compare_native_probe("IBIS_VBA_MATRIX", source, "MatrixProbe", None, |sheet| {
            std::array::from_fn::<_, 14, _>(|row| sheet.cell(row as u32, 0)
                .map_or(CellValue::Empty, |cell| cell.value.clone()))
        });
        use CellValue::{Empty, Number, Text};
        assert_eq!(result, [
            Number(13.), Text("Empty".into()), Empty, Number(0.), Text("Variant()".into()),
            Number(1.), Empty, Number(13.), Number(4.), Number(0.), Number(10.), Number(0.),
            Number(10.), Number(0.),
        ]);
    }

    #[test]
    fn vba_refedit_control_source_parity() {
        use super::super::{persist_vba_copy, writer};
        let blank = open(blank_file(Kind::Workbook).unwrap()).unwrap();
        let startup = r#"
Public Sub RefEditParity()
    Dim picker As Object
    On Error GoTo Failed
    Load UserForm1
    Set picker = UserForm1.Controls.Add("RefEdit.Ctrl", "RangePicker")
    Range("D1").Value2 = "A2:A3"
    picker.ControlSource = "D1"
    Range("A1").Value2 = picker.Value
    On Error Resume Next
    Range("B1").Value2 = picker.ControlSource
    Range("C1").Value2 = Err.Number
    On Error GoTo Failed
    picker.Text = "A2:A4"
    Range("A2").Value2 = Range("D1").Value2
    Range("B2").Value2 = picker.Text
    picker.Value = "A2:A5"
    Range("A3").Value2 = Range("D1").Value2
    Range("B3").Value2 = picker.Value
    Range("D1").Value2 = "A2:A7"
    Range("A4").Value2 = picker.Value
    On Error Resume Next
    picker.ControlSource = ""
    Range("A5").Value2 = Err.Number
    Err.Clear
    picker.ControlSource = "D1"
    Range("B5").Value2 = Err.Number
    Err.Clear
    picker.ControlSource = "D2:D3"
    Range("A6").Value2 = Err.Number
    Err.Clear
    Range("B6").Value2 = picker.ControlSource
    Range("C6").Value2 = Err.Number
    On Error GoTo Failed
    Unload UserForm1
    Exit Sub
Failed:
    Range("A7").Value2 = Err.Number
    Range("A8").Value2 = Err.Description
End Sub
"#;
        let bytes = blank
            .source
            .save_with_new_workbook_vba_project(&blank.presentation, |book, sheets| {
                writer::create_workbook_project(startup, book, sheets)
                    .and_then(writer::append_blank_form)
                    .map_err(ibis_formats::Error::new)
            })
            .unwrap();
        if let Some(path) = std::env::var_os("IBIS_VBA_REFEDIT_PROBE_PATH") {
            persist_vba_copy(Path::new(&path), &bytes, "xlsm").unwrap();
        }
        let book = open(bytes).unwrap();
        let modules = inspect_project(book.source.workbook_vba_project(MAX_PROJECT_BYTES).unwrap().unwrap()).unwrap();
        let module = modules.iter().find(|module| module.name == "UserForm1").unwrap();
        let mut form = module.design.as_ref().unwrap().as_ref().unwrap()
            .instantiate(&module.name, module.form_objects.as_deref().unwrap()).unwrap();
        let mut document = Document::new(book.presentation);
        let worksheet = document.presentation().slides[0].id;
        // Run the same statements inside the instantiated form in the headless host.
        let source = startup.replace("Load UserForm1", "").replace("Unload UserForm1", "")
            .replace("UserForm1.Controls", "Me.Controls");
        let mut runner = crate::vba_host::WorkbookMacro::load(&source).unwrap();
        runner.invoke_form(&mut document, worksheet, "RefEditParity", &mut form, &mut true).unwrap();
        let read = |sheet: &ibis_doc_model::Sheet| {
            (0..8).flat_map(|row| (0..3).map(move |column| {
                sheet.cell(row, column).map_or(CellValue::Empty, |cell| cell.value.clone())
            })).collect::<Vec<_>>()
        };
        let values = read(sheet_of_slide(&document.presentation().slides[0]).unwrap());
        assert_eq!(values[18], CellValue::Empty, "{values:?}");
        assert_eq!(values[2], CellValue::Number(-2147352573.));
        assert_eq!(values[3], CellValue::Text("A2:A3".into()));
        assert_eq!(values[4], CellValue::Text("A2:A4".into()));
        assert_eq!(values[9], CellValue::Text("A2:A7".into()));
        assert_eq!(values[15], CellValue::Number(380.));
        if let Some(path) = std::env::var_os("IBIS_VBA_REFEDIT_EXCEL_RESULT") {
            let native = open(std::fs::read(path).unwrap()).unwrap();
            assert_eq!(values, read(sheet_of_slide(&native.presentation.slides[0]).unwrap()));
        }

        use super::super::references;
        let project = book.source.workbook_vba_project(MAX_PROJECT_BYTES).unwrap().unwrap();
        let bound = writer::edit_references(project, &references::Edit::AddRegistered {
            name: "RangeTools".into(),
            libid: r"*\G{00024517-0000-0000-C000-000000000046}#1.2#0#C:\Office\REFEDIT.DLL#RefEdit".into(),
        }).unwrap();
        let classes = references::automation_classes(&bound);
        let typed = r#"Sub TypedPicker()
    Dim picker As RangeTools.RefEdit
    Set picker = Me.Controls("RangePicker")
    Debug.Print TypeName(picker), picker.Text
End Sub"#;
        let mut runner = crate::vba_host::WorkbookMacro::load_with_bindings(typed, &[], &classes).unwrap();
        let output = runner.invoke_form(&mut document, worksheet, "TypedPicker", &mut form, &mut true).unwrap();
        assert_eq!(output.immediate_output, ["RefEdit\tA2:A7"]);
    }

    #[test]
    fn vba_multipage_form_native_probe() {
        use super::super::{
            form::{ControlEdit, NewControl},
            persist_vba_copy, writer,
        };
        let startup = "Public Sub Auto_Open()\n    Load UserForm1\n    UserForm1.Show\n    Unload UserForm1\n    ThisWorkbook.Save\nEnd Sub";
        let form_code = r#"
Private Sub UserForm_Initialize()
    Dim pages As Object, firstPage As Object
    Set pages = Me.MultiPage1.Pages
    Set firstPage = pages(0)
    Range("A1").Value2 = pages.Count
    Range("A2").Value2 = firstPage.Name
    Range("A3").Value2 = pages(1).Name
    Range("A4").Value2 = firstPage.Controls(0).Caption
    Range("A5").Value2 = pages(1).Controls.Count
End Sub
"#;
        let blank = open(blank_file(Kind::Workbook).unwrap()).unwrap();
        if let Some(path) = std::env::var_os("IBIS_VBA_BLANK_FORM_PROBE_PATH") {
            let startup = r#"
Public Sub Auto_Open()
    On Error Resume Next
    Load UserForm1
    Range("A1").Value2 = Err.Number
    Err.Clear
    Range("A2").Value2 = UserForm1.Caption
    Range("A3").Value2 = Err.Number
    Unload UserForm1
End Sub
"#;
            let bytes = blank
                .source
                .save_with_new_workbook_vba_project(&blank.presentation, |book, sheets| {
                    writer::create_workbook_project(startup, book, sheets)
                        .and_then(writer::append_blank_form)
                        .map_err(ibis_formats::Error::new)
                })
                .unwrap();
            persist_vba_copy(Path::new(&path), &bytes, "xlsm").unwrap();
        }
        if let Some(path) = std::env::var_os("IBIS_VBA_FORM_LOAD_DIAGNOSTIC_PATH") {
            let startup = r#"
Public Sub Auto_Open()
    Range("A1").Value2 = "started"
    ThisWorkbook.Save
    Application.Run "TryUserForm"
End Sub
"#;
            let attempt = br#"Attribute VB_Name = "FormAttempt"
Public Sub TryUserForm()
    Range("A2").Value2 = "attempted"
    ThisWorkbook.Save
    On Error Resume Next
    Load UserForm1
    Range("A3").Value2 = Err.Number
    Range("A4").Value2 = Err.Description
    Err.Clear
    Range("A5").Value2 = UserForm1.Caption
    Range("A6").Value2 = Err.Number
    Err.Clear
    UserForm1.Show
    Range("A7").Value2 = Err.Number
    Unload UserForm1
    ThisWorkbook.Save
End Sub
"#;
            let bytes = blank
                .source
                .save_with_new_workbook_vba_project(&blank.presentation, |book, sheets| {
                    writer::create_workbook_project(startup, book, sheets)
                        .and_then(writer::append_blank_form)
                        .and_then(|project| append_probe_form_events(project, "A8", "A9"))
                        .and_then(|project| {
                            writer::append_module_file(
                                project,
                                super::super::ModuleKind::Standard,
                                attempt,
                            )
                        })
                        .map_err(ibis_formats::Error::new)
                })
                .unwrap();
            persist_vba_copy(Path::new(&path), &bytes, "xlsm").unwrap();
        }
        if let Some(path) = std::env::var_os("IBIS_VBA_BLANK_FORM_SHOW_PROBE_PATH") {
            let startup = r#"
Public Sub Auto_Open()
    Load UserForm1
    Range("A1").Value2 = UserForm1.Caption
    ThisWorkbook.Save
    UserForm1.Show
    Unload UserForm1
    ThisWorkbook.Save
End Sub
"#;
            let bytes = blank
                .source
                .save_with_new_workbook_vba_project(&blank.presentation, |book, sheets| {
                    writer::create_workbook_project(startup, book, sheets)
                        .and_then(writer::append_blank_form)
                        .and_then(|project| append_probe_form_events(project, "A2", "A3"))
                        .map_err(ibis_formats::Error::new)
                })
                .unwrap();
            persist_vba_copy(Path::new(&path), &bytes, "xlsm").unwrap();
        }
        if let Some(path) = std::env::var_os("IBIS_VBA_BLANK_FORM_SHOW_EXCEL_RESULT") {
            let native = open(std::fs::read(path).unwrap()).unwrap();
            let model = sheet_of_slide(&native.presentation.slides[0]).unwrap();
            for (row, expected) in ["UserForm1", "shown", "unloaded"].into_iter().enumerate() {
                assert_eq!(model.cell(row as u32, 0).unwrap().value, CellValue::Text(expected.into()));
            }
            let project = native.source.workbook_vba_project(MAX_PROJECT_BYTES).unwrap().unwrap();
            let modules = inspect_project(project).unwrap();
            let form = modules.iter().find(|module| module.name == "UserForm1").unwrap();
            assert!(form.design.as_ref().unwrap().as_ref().unwrap().sites.is_empty());
            assert!(modules.iter().any(|module| module.source.contains("Public Sub Auto_Open()")));
        }
        let bytes = blank
            .source
            .save_with_new_workbook_vba_project(&blank.presentation, |book, sheets| {
                let assemble = || -> Result<Vec<u8>, String> {
                    let project = writer::create_workbook_project(startup, book, sheets)?;
                    let project = writer::append_blank_form(project)?;
                    let project = writer::edit_form_controls(
                        project,
                        "UserForm1",
                        &ControlEdit::Append(NewControl::MultiPage),
                    )?;
                    let modules = inspect_project(project.clone())?;
                    let form = modules
                        .iter()
                        .find(|module| module.name == "UserForm1")
                        .unwrap();
                    let design = form.design.as_ref().unwrap().as_ref().unwrap();
                    let page = design.page_choices(0)[0].0;
                    let project = writer::edit_form_controls(
                        project,
                        "UserForm1",
                        &ControlEdit::AppendInPage {
                            multi_page: "MultiPage1".into(),
                            page_id: page,
                            control: NewControl::Label,
                        },
                    )?;
                    let source = format!("{}\n{form_code}", form.source.trim_end());
                    let project = writer::replace_source(project, "UserForm1", &source)?;
                    append_probe_form_events(project, "A6", "A7")
                };
                assemble().map_err(ibis_formats::Error::new)
            })
            .unwrap();
        if let Some(path) = std::env::var_os("IBIS_VBA_MULTIPAGE_FORM_PROBE_PATH") {
            persist_vba_copy(Path::new(&path), &bytes, "xlsm").unwrap();
        }
        let workbook = open(bytes).unwrap();
        let read = |sheet: &ibis_doc_model::Sheet| {
            std::array::from_fn::<_, 5, _>(|row| sheet.cell(row as u32, 0).unwrap().value.clone())
        };
        let mut document = Document::new(workbook.presentation);
        let worksheet = document.presentation().slides[0].id;
        let project = workbook
            .source
            .workbook_vba_project(MAX_PROJECT_BYTES)
            .unwrap()
            .unwrap();
        let modules = inspect_project(project).unwrap();
        let index = modules
            .iter()
            .position(|module| module.name == "UserForm1")
            .unwrap();
        let module = &modules[index];
        let design = module.design.as_ref().unwrap().as_ref().unwrap();
        let mut form = design
            .instantiate(&module.name, module.form_objects.as_deref().unwrap())
            .unwrap();
        let mut runner = super::super::compile_workbook_module(&modules, index, &[]).unwrap();
        runner
            .invoke_form(
                &mut document,
                worksheet,
                "UserForm_Initialize",
                &mut form,
                &mut true,
            )
            .unwrap();
        let values = read(sheet_of_slide(&document.presentation().slides[0]).unwrap());
        assert_eq!(
            values,
            [
                CellValue::Number(2.),
                CellValue::Text("Page1".into()),
                CellValue::Text("Page2".into()),
                CellValue::Text("Label1".into()),
                CellValue::Number(0.),
            ]
        );
        if let Some(path) = std::env::var_os("IBIS_VBA_MULTIPAGE_DESIGNER_EDIT_RESULT") {
            let saved = open(std::fs::read(path).unwrap()).unwrap();
            let sheet = sheet_of_slide(&saved.presentation.slides[0]).unwrap();
            assert_eq!(sheet.cell(0, 6).unwrap().value, CellValue::Bool(true));
            let bytes = saved.source.workbook_vba_project(MAX_PROJECT_BYTES).unwrap().unwrap();
            let modules = inspect_project(bytes).unwrap();
            let module = modules.iter().find(|module| module.name == "UserForm1").unwrap();
            assert!(module.source.contains("UserForm_Initialize"));
            let design = module.design.as_ref().unwrap().as_ref().unwrap();
            let instance = design.instantiate(&module.name, module.form_objects.as_deref().unwrap()).unwrap();
            let label = instance.controls.iter().find(|control| control.name == "Label1").unwrap();
            assert_eq!(label.caption, "Edited in Windows VBE");
        }
        if let Some(path) = std::env::var_os("IBIS_VBA_MULTIPAGE_FORM_EXCEL_RESULT") {
            let native = open(std::fs::read(path).unwrap()).unwrap();
            assert_eq!(
                read(sheet_of_slide(&native.presentation.slides[0]).unwrap()),
                values
            );
            let model = sheet_of_slide(&native.presentation.slides[0]).unwrap();
            assert_eq!(model.cell(5, 0).unwrap().value, CellValue::Text("shown".into()));
            assert_eq!(model.cell(6, 0).unwrap().value, CellValue::Text("unloaded".into()));
            let project = native
                .source
                .workbook_vba_project(MAX_PROJECT_BYTES)
                .unwrap()
                .unwrap();
            let modules = inspect_project(project).unwrap();
            let form = modules
                .iter()
                .find(|module| module.name == "UserForm1")
                .unwrap();
            let design = form.design.as_ref().unwrap().as_ref().unwrap();
            let form = design
                .instantiate(&form.name, form.form_objects.as_deref().unwrap())
                .unwrap();
            assert!(form.controls.iter().any(|control| control.name == "Label1"));
        }
    }

    #[test]
    fn vba_multi_area_array_probe() {
        let blank = open(blank_file(Kind::Workbook).unwrap()).unwrap();
        let source = include_str!("../../../ibis-vba/tests/fixtures/worksheet_array_parity.bas");
        if let Some(path) = std::env::var_os("IBIS_VBA_MULTI_AREA_ARRAY_PROBE_PATH") {
            let (_, body) = source.split_once('\n').unwrap();
            let source =
                format!("{body}\nPublic Sub Auto_Open()\n    CaptureMultiAreaArray\n    ThisWorkbook.Save\nEnd Sub\n");
            save_new_project_copy(
                &blank.source,
                &blank.presentation,
                &source,
                Path::new(&path),
            )
            .unwrap();
        }
        let mut document = Document::new(blank.presentation);
        let worksheet = document.presentation().slides[0].id;
        crate::vba_host::run_workbook_macro(
            &mut document,
            worksheet,
            source,
            "CaptureMultiAreaArray",
            &[],
        )
        .unwrap();
        let read = |model: &ibis_doc_model::Sheet| {
            std::array::from_fn::<_, 7, _>(|row| model.cell(row as u32, 12).unwrap().value.clone())
        };
        let rust = read(sheet_of_slide(&document.presentation().slides[0]).unwrap());
        assert_eq!(rust, [0., 2., 2., 4., 0., 22., 22.].map(CellValue::Number));
        if let Some(path) = std::env::var_os("IBIS_VBA_MULTI_AREA_ARRAY_EXCEL_RESULT") {
            let native = open(std::fs::read(path).unwrap()).unwrap();
            let sheet = sheet_of_slide(&native.presentation.slides[0]).unwrap();
            assert_eq!(read(sheet), rust);
        }
    }

    #[test]
    fn vba_integrated_native_probe_compares_captured_cells() {
        let directory = tempfile::tempdir().unwrap();
        let path = directory.path().join("ExcelCellParity.xlsm");
        integrated_probe(&path, "Option Explicit");
        if let Some(path) = std::env::var_os("IBIS_VBA_INTEGRATED_CELL_PROBE_PATH") {
            integrated_probe(
                Path::new(&path),
                "Option Explicit\nPublic Sub Auto_Open()\n    ExcelParitySuite.CaptureExcelCellParity\nEnd Sub",
            );
        }
        let book = open(std::fs::read(path).unwrap()).unwrap();
        let project = book
            .source
            .workbook_vba_project(MAX_PROJECT_BYTES)
            .unwrap()
            .unwrap();
        let modules = inspect_project(project).unwrap();
        let index = modules
            .iter()
            .position(|module| module.name == "ExcelParitySuite")
            .unwrap();
        let mut runner = super::super::compile_workbook_module(&modules, index, &[]).unwrap();
        let mut document = Document::new(book.presentation);
        let worksheet = document.presentation().slides[0].id;
        runner
            .invoke(&mut document, worksheet, "CaptureExcelCellParity", &[])
            .unwrap();
        let read = |sheet: &ibis_doc_model::Sheet, column| {
            std::array::from_fn::<_, 7, _>(|row| {
                sheet
                    .cell(row as u32, column)
                    .expect("Missing captured result")
                    .value
                    .clone()
            })
        };
        let sheet = sheet_of_slide(&document.presentation().slides[0]).unwrap();
        let cse = read(sheet, 11);
        let format = read(sheet, 12);
        assert_eq!(
            cse,
            [
                CellValue::Text("20,31".into()),
                CellValue::Text("36,37".into()),
                CellValue::Text("$E$1:$F$2".into()),
                CellValue::Number(3.),
                CellValue::Bool(true),
                CellValue::Number(1004.),
                CellValue::Bool(false),
            ]
        );
        assert_eq!(format[5], CellValue::Text("[zero]".into()));
        if let Some(path) = std::env::var_os("IBIS_VBA_INTEGRATED_CELL_EXCEL_RESULT") {
            let native = open(std::fs::read(path).unwrap()).unwrap();
            let sheet = sheet_of_slide(&native.presentation.slides[0]).unwrap();
            assert_eq!(read(sheet, 11), cse, "Legacy array output");
            assert_eq!(read(sheet, 12), format, "Format output");
        }
    }

    #[test]
    fn vba_integrated_native_probe_compares_captured_language_results() {
        let directory = tempfile::tempdir().unwrap();
        let path = directory.path().join("ExcelLanguageParity.xlsm");
        let startup = "Option Explicit\nPublic Sub Auto_Open()\n    ExcelParitySuite.CaptureExcelLanguageParity\nEnd Sub";
        integrated_probe(&path, startup);
        if let Some(output) = std::env::var_os("IBIS_VBA_INTEGRATED_LANGUAGE_PROBE_PATH") {
            integrated_probe(Path::new(&output), startup);
        }
        let book = open(std::fs::read(path).unwrap()).unwrap();
        let mut events = super::super::saved_workbook_events(&book.source).unwrap();
        let mut document = Document::new(book.presentation);
        let sheet = document.presentation().slides[0].id;
        events.run_open(&mut document, sheet).unwrap();
        let read = |sheet: &ibis_doc_model::Sheet| {
            std::array::from_fn::<_, 19, _>(|row| sheet.cell(row as u32, 13).unwrap().value.clone())
        };
        let rust = read(sheet_of_slide(&document.presentation().slides[0]).unwrap());
        use CellValue::{Bool, Number, Text};
        assert_eq!(
            rust,
            [
                Number(8195.),
                Number(1.),
                Number(2.),
                Number(57.),
                Number(0.),
                Number(3.),
                Number(23.),
                Text("[AZ  ]".into()),
                Number(1.),
                Number(2.),
                Number(10.),
                Bool(true),
                Number(2042.),
                Bool(false),
                Text("Exc".into()),
                Text("second".into()),
                Number(1.5),
                Number(2.),
                Text("finished".into()),
            ]
        );
        if let Some(path) = std::env::var_os("IBIS_VBA_INTEGRATED_LANGUAGE_EXCEL_RESULT") {
            let native = open(std::fs::read(path).unwrap()).unwrap();
            assert_eq!(
                read(sheet_of_slide(&native.presentation.slides[0]).unwrap()),
                rust
            );
        }
    }

    #[test]
    fn vba_windows_integrated_capture_native_probe() {
        let startup = r#"
Option Explicit

Public Sub Auto_Open()
    ExcelParitySuite.CaptureExcelLanguageParity
    ExcelParitySuite.CaptureExcelCellParity
    ExcelParitySuite.CaptureExcelEventParity
End Sub
"#;
        let directory = tempfile::tempdir().unwrap();
        let path = directory.path().join("WindowsIntegrated.xlsm");
        integrated_probe(&path, startup);
        if let Some(path) = std::env::var_os("IBIS_VBA_WINDOWS_INTEGRATED_PROBE_PATH") {
            let native_startup = startup.replace(
                "End Sub",
                r#"#If Mac Then
    Range("P1").Value2 = "macOS"
#Else
    Range("P1").Value2 = "Windows"
#End If
    ThisWorkbook.Save
End Sub"#,
            );
            integrated_probe(Path::new(&path), &native_startup);
        }
        let book = open(std::fs::read(path).unwrap()).unwrap();
        let mut events = super::super::saved_workbook_events(&book.source).unwrap();
        events.runtime.set_regional_test_profile("ja-JP", true);
        let mut document = Document::new(book.presentation);
        let worksheet = document.presentation().slides[0].id;
        events.run_open(&mut document, worksheet).unwrap();
        let collect = |sheet: &ibis_doc_model::Sheet, column, count| {
            (0..count)
                .map(|row| sheet.cell(row, column).unwrap().value.clone())
                .collect::<Vec<_>>()
        };
        let rust = sheet_of_slide(&document.presentation().slides[0]).unwrap();
        assert_eq!(
            collect(rust, 13, 19).last(),
            Some(&CellValue::Text("finished".into()))
        );
        assert_eq!(
            collect(rust, 9, 5),
            [
                CellValue::Number(14.),
                CellValue::Number(6.),
                CellValue::Text("$F$8".into()),
                CellValue::Text("$F$8".into()),
                CellValue::Text("$F$8:1".into()),
            ]
        );
        if let Some(path) = std::env::var_os("IBIS_VBA_WINDOWS_INTEGRATED_EXCEL_RESULT") {
            let native = open(std::fs::read(path).unwrap()).unwrap();
            let native = sheet_of_slide(&native.presentation.slides[0]).unwrap();
            assert_eq!(collect(native, 15, 1), [CellValue::Text("Windows".into())]);
            for (column, count) in [(9, 5), (11, 7), (12, 7), (13, 19)] {
                assert_eq!(collect(native, column, count), collect(rust, column, count));
            }
        }
    }

    #[test]
    fn vba_integrated_native_probe_packages_all_companion_modules() {
        let temporary = tempfile::tempdir().unwrap();
        let path = temporary.path().join("ExcelParitySuite.xlsm");
        integrated_probe(&path, "Option Explicit");
        if let Some(path) = std::env::var_os("IBIS_VBA_INTEGRATED_PROBE_PATH") {
            integrated_probe(Path::new(&path), "Option Explicit");
        }
        let book = open(std::fs::read(path).unwrap()).unwrap();
        let project = book
            .source
            .workbook_vba_project(MAX_PROJECT_BYTES)
            .unwrap()
            .unwrap();
        let modules = inspect_project(project).unwrap();
        let standard = modules
            .iter()
            .filter(|module| module.kind == super::super::ModuleKind::Standard);
        let mut module_names: Vec<_> = standard.map(|module| module.name.as_str()).collect();
        module_names.sort_unstable();
        assert_eq!(
            module_names,
            [
                "ByRefArrayElementProbe",
                "CollectionParityProbe",
                "ErrorLineProbe",
                "ExcelParitySuite",
                "FinancialParityProbe",
                "FixedPointProbe",
                "FormatPictureParityProbe",
                "FormulaArrayParityProbe",
                "HijriParityProbe",
                "LanguageParityProbe",
                "Module1",
                "WorksheetArrayParityProbe",
                "WorksheetCalculateRangeProbe",
                "WorksheetDatesParityProbe",
                "WorksheetEventsParityProbe",
                "WorksheetFindParityProbe",
                "WorksheetRangeParityProbe",
                "WorksheetStructureProbe",
                "WorksheetUnionParityProbe",
                "WorksheetValueTextProbe",
            ]
        );
        for (name, selected, calculated) in [
            (
                "ThisWorkbook",
                "Workbook_SheetSelectionChange",
                "Workbook_SheetCalculate",
            ),
            ("Sheet1", "Worksheet_SelectionChange", "Worksheet_Calculate"),
        ] {
            let document = modules.iter().find(|module| module.name == name).unwrap();
            assert!(document.source.contains(selected));
            assert!(document.source.contains(calculated));
            assert!(
                document
                    .source
                    .contains("ExcelParitySuite.ParityEventCase()")
            );
        }
        let index = modules
            .iter()
            .position(|module| module.name == "ExcelParitySuite")
            .unwrap();
        let mut runtime_results = Vec::new();
        for (case, expected, result_cells) in [
            (
                "calculation",
                vec!["begin\tcalculation", "6", "14\t6", "end\tcalculation"],
                &[(0, 1), (0, 3)][..],
            ),
            (
                "selection",
                vec![
                    "begin\tselection",
                    "selection\t$B$3,$D$5\t$B$3,$D$5\t$B$3,$D$5:2",
                    "selection-single\t$F$8\tFalse",
                    "selection-suppressed\t$F$8",
                    "end\tselection",
                ],
                &[(0, 0), (1, 0), (2, 0)],
            ),
        ] {
            use crate::vba_host::WorkbookExecution;
            let mut document = Document::new(book.presentation.clone());
            let sheet = document.presentation().slides[0].id;
            let mut runner = super::super::compile_workbook_module(&modules, index, &[]).unwrap();
            let mut events = super::super::saved_workbook_events(&book.source).unwrap();
            let result = events
                .runtime
                .dispatch(
                    &mut document,
                    sheet,
                    WorkbookExecution::Procedure {
                        runner: &mut runner,
                        procedure: "RunExcelParity",
                        form: None,
                        arguments: &mut [ibis_vba::Value::Text(case.into())],
                    },
                    &mut events.sheets,
                    events.workbook.as_mut(),
                    &mut events.enabled,
                )
                .unwrap();
            assert_eq!(result.immediate_output, expected);
            let model = sheet_of_slide(&document.presentation().slides[0]).unwrap();
            runtime_results.extend(
                result_cells
                    .iter()
                    .map(|&(row, column)| model.cell(row, column).unwrap().value.clone()),
            );
        }
        if let Some(path) = std::env::var_os("IBIS_VBA_INTEGRATED_EXCEL_RESULT") {
            let native = open(std::fs::read(path).unwrap()).unwrap();
            let model = sheet_of_slide(&native.presentation.slides[0]).unwrap();
            let native_results: Vec<_> = (0..5)
                .map(|row| {
                    model
                        .cell(row, 9)
                        .expect("Native event result in column J")
                        .value
                        .clone()
                })
                .collect();
            assert_eq!(runtime_results, native_results);
        }
    }

    #[test]
    fn vba_numeric_controls_build_a_hold_probe() {
        use super::super::{
            form::{ControlEdit, NewControl},
            persist_vba_copy, writer,
        };
        let blank = open(blank_file(Kind::Workbook).unwrap()).unwrap();
        let bytes = blank
            .source
            .save_with_new_workbook_vba_project(&blank.presentation, |book, sheets| {
                let build = || -> Result<Vec<u8>, String> {
                    let project = writer::create_workbook_project(
                        "Option Explicit\nPublic Sub Auto_Open()\nUserForm1.Show\nThisWorkbook.Save\nEnd Sub",
                        book, sheets,
                    )?;
                    let project = writer::append_blank_form(project)?;
                    let project = writer::edit_form_controls(
                        project,
                        "UserForm1",
                        &ControlEdit::Append(NewControl::SpinButton),
                    )?;
                    let project = writer::edit_form_controls(
                        project,
                        "UserForm1",
                        &ControlEdit::Append(NewControl::ScrollBar),
                    )?;
                    let modules = inspect_project(project.clone())?;
                    let form = modules
                        .iter()
                        .find(|module| module.name == "UserForm1")
                        .unwrap();
                    let draft = format!(
                        "{}\n{}",
                        form.source.trim_end(),
                        r#"
Private Sub UserForm_Initialize()
    Me.Caption = "Numeric event comparison"
    Me.Width = 180
    Me.Height = 170
    Me.SpinButton1.Move 12, 12, 36, 60
    Me.ScrollBar1.Move 64, 12, 36, 100
    Me.SpinButton1.Max = 1000
    Me.ScrollBar1.Max = 1000
    Me.SpinButton1.Delay = 100
    Me.ScrollBar1.Delay = 100
End Sub
Private Sub RecordEvent(ByVal token As String, ByVal current As Long)
    Dim row As Long
    row = Val(Range("C1").Value2 & "") + 1
    Range("C1").Value2 = row
    Cells(row, 4).Value2 = token
    Cells(row, 5).Value2 = current
End Sub
Private Sub SpinButton1_SpinUp()
    RecordEvent "up", Me.SpinButton1.Value
End Sub
Private Sub SpinButton1_SpinDown()
    RecordEvent "down", Me.SpinButton1.Value
End Sub
Private Sub ScrollBar1_Scroll()
    RecordEvent "scroll", Me.ScrollBar1.Value
End Sub
Private Sub SpinButton1_Change()
    RecordEvent "spin-change", Me.SpinButton1.Value
    Range("A1").Value2 = Me.SpinButton1.Value
End Sub
Private Sub ScrollBar1_Change()
    RecordEvent "scroll-change", Me.ScrollBar1.Value
    Range("A2").Value2 = Me.ScrollBar1.Value
End Sub
"#
                    );
                    writer::replace_source(project, "UserForm1", &draft)
                };
                build().map_err(ibis_formats::Error::new)
            })
            .unwrap();
        let workbook = open(bytes.clone()).unwrap();
        let project = workbook
            .source
            .workbook_vba_project(MAX_PROJECT_BYTES)
            .unwrap()
            .unwrap();
        let modules = inspect_project(project).unwrap();
        let form = modules
            .iter()
            .find(|module| module.name == "UserForm1")
            .unwrap();
        assert!(form.source.contains("Private Sub ScrollBar1_Change()"));
        assert!(form.source.contains("Private Sub SpinButton1_Change()"));
        if let Some(path) = std::env::var_os("IBIS_VBA_NUMERIC_HOLD_PROBE_PATH") {
            persist_vba_copy(Path::new(&path), &bytes, "xlsm").unwrap();
        }
        if let Some(path) = std::env::var_os("IBIS_VBA_NUMERIC_HOLD_EXCEL_RESULT") {
            let saved = open(std::fs::read(path).unwrap()).unwrap();
            let sheet = sheet_of_slide(&saved.presentation.slides[0]).unwrap();
            let Some(CellValue::Number(count)) = sheet.cell(0, 2).map(|cell| &cell.value) else {
                panic!("expected saved native event count");
            };
            let mut events = Vec::new();
            for row in 0..*count as u32 {
                let CellValue::Text(name) = &sheet.cell(row, 3).unwrap().value else {
                    panic!("expected native event name");
                };
                let CellValue::Number(value) = sheet.cell(row, 4).unwrap().value else {
                    panic!("expected native control value");
                };
                events.push((name.as_str(), value as i32));
            }
            let mut up_count = 0;
            let mut down_count = 0;
            for (i, &(name, value)) in events.iter().enumerate() {
                if matches!(name, "up" | "down") {
                    assert!(i > 0);
                    assert_eq!(events[i - 1], ("spin-change", value));
                    if name == "up" { up_count += 1 } else { down_count += 1 }
                }
            }
            assert!(up_count >= 2 && down_count >= 1);
            let &(name, last_value) = events.last().unwrap();
            assert_eq!(name, "scroll-change");
            assert_eq!(events[events.len() - 2], ("scroll", last_value));
            assert_eq!(sheet.cell(1, 0).unwrap().value, CellValue::Number(last_value as f64));
        }
    }

    #[test]
    fn vba_round_native_probe() {
        let blank = open(blank_file(Kind::Workbook).unwrap()).unwrap();
        let source = include_str!("../../../ibis-vba/tests/fixtures/round_subtypes.bas");
        if let Some(path) = std::env::var_os("IBIS_VBA_ROUND_PROBE_PATH") {
            let (_, body) = source.split_once('\n').unwrap();
            let draft =
                format!("{body}\nPublic Sub Auto_Open()\n    ProbeRoundSubtypes\n    ThisWorkbook.Save\nEnd Sub\n");
            save_new_project_copy(&blank.source, &blank.presentation, &draft, Path::new(&path))
                .unwrap();
        }
        let mut document = Document::new(blank.presentation);
        let sheet = document.presentation().slides[0].id;
        crate::vba_host::run_workbook_macro(
            &mut document,
            sheet,
            source,
            "ProbeRoundSubtypes",
            &[],
        )
        .unwrap();
        let read = |model: &ibis_doc_model::Sheet| {
            std::array::from_fn::<_, 3, _>(|column| {
                std::array::from_fn::<_, 8, _>(|row| {
                    model
                        .cell(row as u32, column as u32)
                        .map_or(CellValue::Empty, |cell| cell.value.clone())
                })
            })
        };
        let rust = read(sheet_of_slide(&document.presentation().slides[0]).unwrap());
        assert_eq!(
            rust[0],
            [
                CellValue::Text("Integer".into()),
                CellValue::Text("Single".into()),
                CellValue::Text("Currency".into()),
                CellValue::Empty,
                CellValue::Text("Date".into()),
                CellValue::Text("Integer".into()),
                CellValue::Text("Integer".into()),
                CellValue::Text("Null".into()),
            ]
        );
        assert_eq!(
            rust[1],
            [
                CellValue::Empty,
                CellValue::Number(5.),
                CellValue::Empty,
                CellValue::Number(5.),
                CellValue::Empty,
                CellValue::Number(5.),
                CellValue::Empty,
                CellValue::Empty,
            ]
        );
        assert_eq!(
            rust[2][..7],
            [23., 23., -1., 23., -1., -1., -1.].map(CellValue::Number)
        );
        if let Some(path) = std::env::var_os("IBIS_VBA_ROUND_EXCEL_RESULT") {
            let native = open(std::fs::read(path).unwrap()).unwrap();
            assert_eq!(
                read(sheet_of_slide(&native.presentation.slides[0]).unwrap()),
                rust
            );
        }
    }

    #[test]
    fn vba_find_areas_native_probe() {
        let blank = open(blank_file(Kind::Workbook).unwrap()).unwrap();
        let source = include_str!("../../../ibis-vba/tests/fixtures/worksheet_find_parity.bas");
        if let Some(path) = std::env::var_os("IBIS_VBA_FIND_AREAS_PROBE_PATH") {
            let (_, body) = source.split_once('\n').unwrap();
            let draft = format!("{body}\nPublic Sub Auto_Open()\n    ProbeFindAreas\n    ThisWorkbook.Save\nEnd Sub\n");
            save_new_project_copy(&blank.source, &blank.presentation, &draft, Path::new(&path))
                .unwrap();
        }
        let mut document = Document::new(blank.presentation);
        let sheet = document.presentation().slides[0].id;
        crate::vba_host::run_workbook_macro(&mut document, sheet, source, "ProbeFindAreas", &[])
            .unwrap();
        let read = |model: &ibis_doc_model::Sheet| {
            std::array::from_fn::<_, 6, _>(|row| {
                model.cell((row + 9) as u32, 0).unwrap().value.clone()
            })
        };
        let rust = read(sheet_of_slide(&document.presentation().slides[0]).unwrap());
        assert_eq!(
            rust,
            [
                CellValue::Text("$A$2".into()),
                CellValue::Text("$D$1".into()),
                CellValue::Text("$A$2".into()),
                CellValue::Number(13.),
                CellValue::Text("$D$2".into()),
                CellValue::Text("$D$2".into()),
            ]
        );
        if let Some(path) = std::env::var_os("IBIS_VBA_FIND_AREAS_EXCEL_RESULT") {
            let native = open(std::fs::read(path).unwrap()).unwrap();
            assert_eq!(
                read(sheet_of_slide(&native.presentation.slides[0]).unwrap()),
                rust
            );
        }
    }

    #[test]
    fn vba_named_axis_dispatch_native_probe() {
        let blank = open(blank_file(Kind::Workbook).unwrap()).unwrap();
        let source = r#"Sub ProbeAxes()
    Dim obj As Object, rowResult As String, colResult As String
    Set obj = Range("B3:D6")
    On Error Resume Next
    rowResult = obj.Rows(RowIndex:=2).Address
    Range("A1").Value2 = rowResult & "/" & Err.Number
    Err.Clear
    colResult = obj.Columns(RowIndex:=3).Address
    Range("A2").Value2 = colResult & "/" & Err.Number
    On Error GoTo 0
    Range("A3").Value2 = obj.Rows.Item(RowIndex:=2).Address
    Range("A4").Value2 = obj.Columns.Item(RowIndex:=3).Address
End Sub"#;
        if let Some(path) = std::env::var_os("IBIS_VBA_AXIS_PATH") {
            save_new_project_copy(&blank.source, &blank.presentation, source, Path::new(&path)).unwrap();
        }
        let mut document = Document::new(blank.presentation);
        let sheet = document.presentation().slides[0].id;
        crate::vba_host::run_workbook_macro(&mut document, sheet, source, "ProbeAxes", &[]).unwrap();
        let read = |sheet: &ibis_doc_model::Sheet| {
            [0, 1, 2, 3].map(|row| sheet.cell(row, 0).unwrap().text.clone())
        };
        let rust = read(sheet_of_slide(&document.presentation().slides[0]).unwrap());
        if let Some(path) = std::env::var_os("IBIS_VBA_AXIS_RESULT") {
            let saved = open(std::fs::read(path).unwrap()).unwrap();
            assert_eq!(rust, read(sheet_of_slide(&saved.presentation.slides[0]).unwrap()));
        }
        assert_eq!(rust, ["$B$4:$D$4/0", "$D$3:$D$6/0", "$B$4:$D$4", "$D$3:$D$6"]);
    }

    #[test]
    fn vba_find_overlapping_areas_native_probe() {
        let blank = open(blank_file(Kind::Workbook).unwrap()).unwrap();
        let source = include_str!("../../../ibis-vba/tests/fixtures/worksheet_find_parity.bas");
        if let Some(path) = std::env::var_os("IBIS_VBA_FIND_OVERLAP_PROBE_PATH") {
            let (_, body) = source.split_once('\n').unwrap();
            let draft = format!("{body}\nSub Auto_Open()\nProbeOverlappingFind\nThisWorkbook.Save\nEnd Sub");
            save_new_project_copy(&blank.source, &blank.presentation, &draft, Path::new(&path)).unwrap();
        }
        let mut document = Document::new(blank.presentation);
        let sheet = document.presentation().slides[0].id;
        crate::vba_host::run_workbook_macro(&mut document, sheet, source, "ProbeOverlappingFind", &[]).unwrap();
        let read = |sheet: &ibis_doc_model::Sheet| {
            (0..7).flat_map(|r| (4..7).filter_map(move |c| sheet.cell(r,c).map(|cell| cell.text.clone()))).collect::<Vec<_>>()
        };
        let rust = read(sheet_of_slide(&document.presentation().slides[0]).unwrap());
        assert_eq!(rust, [
            "$A$1:$B$2,$B$2:$C$3", "$B$1", "$C$3", "$A$2",
            "$B$2", "$B$1", "$B$1", "$A$2", "$A$1", "$B$2",
            "$C$2", "$B$2", "$B$3", "$B$3", "$B$2", "$C$3",
            "$A$1", "$B$3", "$A$1",
        ]);
        if let Some(path) = std::env::var_os("IBIS_VBA_FIND_OVERLAP_EXCEL_RESULT") {
            let native = open(std::fs::read(path).unwrap()).unwrap();
            assert_eq!(read(sheet_of_slide(&native.presentation.slides[0]).unwrap()), rust);
        }
    }

    #[test]
    fn vba_hidden_worksheet_access_survives_native_save() {
        use ibis_doc_model::{Command, SheetCommand};
        let blank = open(blank_file(Kind::Workbook).unwrap()).unwrap();
        let mut document = Document::new(blank.presentation);
        let active = document.presentation().slides[0].id;
        let hidden = document.ids().new_slide_id();
        let shape = document.ids().new_shape_id();
        document.execute(vec![
            Command::Sheet(SheetCommand::AddSheet { index: 1, name: "Ledger".into(), sheet: hidden, shape }),
            Command::Sheet(SheetCommand::HideSheet { sheet: hidden, index: 1, hidden: true, shape }),
        ]).unwrap();
        let source = r#"Sub CheckHidden()
    Dim item As Worksheet, target As Worksheet, names As String
    Set target = Worksheets(2)
    For Each item In Worksheets
        names = names & "/" & item.Name
    Next
    target.Cells(1, 1).Value2 = 41
    target.Cells(2, 1).Formula = "=A1+1"
    With Worksheets(1)
        .Cells(1, 1).Value2 = names
        .Cells(2, 1).Value2 = target.Visible
        .Cells(3, 1).Value2 = VarType(target.Visible)
        .Cells(4, 1).Value2 = Worksheets("Ledger").Cells(2, 1).Value2
        On Error Resume Next
        target.Activate
        .Cells(5, 1).Value2 = Err.Number
        Err.Clear
        .Cells(6, 1).Value2 = ActiveSheet.Name
        target.Select
        .Cells(7, 1).Value2 = Err.Number
        Err.Clear
        target.Range("A1").Select
        .Cells(8, 1).Value2 = Err.Number
        On Error GoTo 0
    End With
End Sub
Sub Auto_Open()
    CheckHidden
    ThisWorkbook.Save
End Sub"#;
        if let Some(path) = std::env::var_os("IBIS_VBA_HIDDEN_SHEET_PROBE_PATH") {
            save_new_project_copy(&blank.source, document.presentation(), source, Path::new(&path)).unwrap();
        }
        crate::vba_host::run_workbook_macro(&mut document, active, source, "CheckHidden", &[]).unwrap();
        let read = |sheet: &ibis_doc_model::Sheet| std::array::from_fn::<_, 8, _>(|row| sheet.cell(row as u32, 0).unwrap().value.clone());
        let values = read(sheet_of_slide(document.presentation().slide(active).unwrap()).unwrap());
        assert_eq!(values, [
            CellValue::Text("/Sheet1/Ledger".into()), CellValue::Number(0.0),
            CellValue::Number(3.0), CellValue::Number(42.0), CellValue::Number(0.0),
            CellValue::Text("Ledger".into()), CellValue::Number(1004.0), CellValue::Number(0.0),
        ]);
        let reopened = open(blank.source.save(document.presentation(), Default::default()).unwrap()).unwrap();
        let ledger = reopened.presentation.workbook.as_ref().unwrap().sheets[1].hidden.as_ref().unwrap();
        assert_eq!(ledger.cell(0, 0).unwrap().value, CellValue::Number(41.0));
        assert_eq!(ledger.cell(1, 0).unwrap().value, CellValue::Number(42.0));
        if let Some(path) = std::env::var_os("IBIS_VBA_HIDDEN_SHEET_EXCEL_RESULT") {
            let saved = open(std::fs::read(path).unwrap()).unwrap();
            assert_eq!(read(sheet_of_slide(&saved.presentation.slides[0]).unwrap()), values);
            let book = saved.presentation.workbook.as_ref().unwrap();
            let ledger = book.sheets[1].hidden.as_ref().unwrap();
            assert_eq!(ledger.cell(1, 0).unwrap().value, CellValue::Number(42.0));
            assert!(book.sheets[1].worksheet_id().is_some());
        }
    }

    fn event_probe_project(
        source: &ibis_formats::Source,
        presentation: &ibis_doc_model::Presentation,
        standard: &str,
        book_handler: &str,
        sheet_index: usize,
        sheet_handler: &str,
    ) -> Vec<u8> {
        source.save_with_new_workbook_vba_project(presentation, |book, sheets| {
            let mut project = super::super::writer::create_workbook_project(standard, book, sheets)
                .map_err(ibis_formats::Error::new)?;
            let modules = inspect_project(project.clone()).map_err(ibis_formats::Error::new)?;
            for (name, handler) in [(book, book_handler), (sheets[sheet_index].as_str(), sheet_handler)] {
                let module = modules.iter().find(|m| m.name == name).unwrap();
                let source = format!("{}\n{handler}", module.source.trim_end());
                project = super::super::writer::replace_source(project, name, &source)
                    .map_err(ibis_formats::Error::new)?;
            }
            Ok(project)
        }).unwrap()
    }

    #[test]
    fn vba_document_code_names_preserve_declared_types_during_events() {
        use super::super::{persist_vba_copy, saved_workbook_events};
        let blank = open(blank_file(Kind::Workbook).unwrap()).unwrap();
        let book = r#"Private Sub Workbook_Open()
    Sheet1.Range("A1").WrapText = True
    Sheet1.Range("C1").Value2 = VarType(32767 - Sheet1.Range("A1").WrapText)
    Sheet1.Range("C2").Value2 = VarType(32767 - Me.Worksheets(1).Range("A1").WrapText)
    Sheet1.Range("C3").Value2 = VarType(32767 - Sheet1.Range("A2").WrapText)
    Sheet1.Range("C4").Value2 = 32767 - Sheet1.Range("A1").WrapText
    Sheet1.Range("B1").Value2 = 1
End Sub"#;
        let sheet = r#"Private Sub Worksheet_Change(ByVal Target As Range)
    If Target.Address = "$B$1" Then
        Me.Range("C5").Value2 = VarType(32767 - Me.Range("A1").WrapText)
        Me.Range("C6").Value2 = IsNull(32767 - Me.Range("A1:A2").WrapText)
    End If
End Sub"#;
        let bytes = event_probe_project(&blank.source, &blank.presentation,
            "Public Sub Auto_Open()\nThisWorkbook.Save\nEnd Sub", book, 0, sheet);
        if let Some(path) = std::env::var_os("IBIS_VBA_CODENAME_TYPES_PROBE_PATH") {
            persist_vba_copy(Path::new(&path), &bytes, "xlsm").unwrap();
        }
        let opened = open(bytes).unwrap();
        let mut events = saved_workbook_events(&opened.source).unwrap();
        let mut document = Document::new(opened.presentation);
        let id = document.presentation().slides[0].id;
        events.workbook_callback(&mut document, id, "Workbook_Open", None, None).unwrap();
        let read = |book: &ibis_doc_model::Presentation| {
            let sheet = sheet_of_slide(&book.slides[0]).unwrap();
            std::array::from_fn::<_, 6, _>(|row| sheet.cell(row as u32, 2).unwrap().value.clone())
        };
        let actual = read(document.presentation());
        assert_eq!(actual, [CellValue::Number(3.), CellValue::Number(3.), CellValue::Number(2.),
            CellValue::Number(32768.), CellValue::Number(3.), CellValue::Bool(true)]);
        if let Some(path) = std::env::var_os("IBIS_VBA_CODENAME_TYPES_EXCEL_RESULT") {
            assert_eq!(actual, read(&open(std::fs::read(path).unwrap()).unwrap().presentation));
        }
    }

    #[test]
    fn vba_hidden_worksheet_events_follow_excel_reentry_order() {
        check_sheet_event_order(true, "IBIS_VBA_HIDDEN_EVENTS");
    }

    #[test]
    fn vba_visible_worksheet_events_follow_excel_reentry_order() {
        check_sheet_event_order(false, "IBIS_VBA_VISIBLE_EVENTS");
    }

    fn check_sheet_event_order(hide_ledger: bool, prefix: &str) {
        use super::super::{WorkbookExecution, saved_workbook_events};
        use ibis_doc_model::{Command, SheetCommand};
        let blank = open(blank_file(Kind::Workbook).unwrap()).unwrap();
        let mut setup = Document::new(blank.presentation);
        let hidden = setup.ids().new_slide_id();
        let shape = setup.ids().new_shape_id();
        setup.execute(vec![
            Command::Sheet(SheetCommand::AddSheet { index: 1, name: "Ledger".into(), sheet: hidden, shape }),
        ]).unwrap();
        if hide_ledger {
            setup.execute(vec![Command::Sheet(SheetCommand::HideSheet {
                sheet: hidden, index: 1, hidden: true, shape,
            })]).unwrap();
        }
        let standard = r#"Public traceLog As String
Public Sub Note(ByVal piece As String)
    traceLog = traceLog & "/" & piece
End Sub
Public Sub Probe()
    Application.EnableEvents = False
    Worksheets("Ledger").Range("B1").Formula = "=A1*10"
    traceLog = ""
    Application.EnableEvents = True
    Worksheets("Ledger").Range("A1").Value2 = 4
    Application.EnableEvents = False
    Worksheets(1).Range("A1").Value2 = traceLog
    Worksheets(1).Range("A2").Value2 = Worksheets("Ledger").Range("B1").Value2
    Application.EnableEvents = True
End Sub
Sub Auto_Open()
    ThisWorkbook.Save
End Sub"#;
        let ledger = r#"Private Sub Worksheet_Change(ByVal Target As Range)
    Module1.Note "s" & Target.Address
    If Target.Address = "$A$1" Then Me.Range("C1").Value2 = 7
End Sub
Private Sub Worksheet_Calculate()
    Module1.Note "calc"
End Sub"#;
        let workbook = r#"Private Sub Workbook_Open()
    Module1.Probe
End Sub
Private Sub Workbook_SheetChange(ByVal Sh As Object, ByVal Target As Range)
    Module1.Note Sh.Name & Target.Address
End Sub
Private Sub Workbook_SheetCalculate(ByVal Sh As Object)
    Module1.Note "calc" & Sh.Name
End Sub"#;
        let bytes = event_probe_project(&blank.source, setup.presentation(), standard, workbook, 1, ledger);
        if let Some(path) = std::env::var_os(format!("{prefix}_PROBE_PATH")) {
            super::super::persist_vba_copy(Path::new(&path), &bytes, "xlsm").unwrap();
        }
        let opened = open(bytes).unwrap();
        let mut events = saved_workbook_events(&opened.source).unwrap();
        let active = opened.presentation.slides[0].id;
        let mut document = Document::new(opened.presentation);
        events.runtime.dispatch(&mut document, active, WorkbookExecution::Event {
            procedures: ("", "Workbook_Open"), target: Vec::new(), amend: false,
        }, &mut events.sheets, events.workbook.as_mut(), &mut events.enabled).unwrap();
        let values = |sheet: &ibis_doc_model::Sheet| std::array::from_fn::<_, 2, _>(|r| sheet.cell(r as u32, 0).unwrap().value.clone());
        let observed = values(sheet_of_slide(document.presentation().slide(active).unwrap()).unwrap());
        assert_eq!(observed, [
            CellValue::Text("/calc/calcLedger/s$A$1/s$C$1/Ledger$C$1/Ledger$A$1".into()),
            CellValue::Number(40.0),
        ]);
        if let Some(path) = std::env::var_os(format!("{prefix}_EXCEL_RESULT")) {
            let native = open(std::fs::read(path).unwrap()).unwrap();
            assert_eq!(values(sheet_of_slide(&native.presentation.slides[0]).unwrap()), observed);
        }
    }

    #[test]
    fn vba_grid_entry_reports_change_and_dependent_calculation() {
        use super::super::{persist_vba_copy, saved_workbook_events};
        use ibis_doc_model::{CellEdit, CellInput, Command, SheetCommand, sheet_command::observe_sheet_calculations};
        let blank = open(blank_file(Kind::Workbook).unwrap()).unwrap();
        let standard = r#"Public eventTrace As String
Sub AppendEvent(ByVal label As String)
    eventTrace = eventTrace & "/" & label
End Sub"#;
        let events = r#"Private Sub Worksheet_Change(ByVal Target As Range)
    Module1.AppendEvent "changed" & Target.Address
End Sub
Private Sub Worksheet_Calculate()
    Module1.AppendEvent "calculated"
End Sub"#;
        let lifecycle = r#"Private Sub Workbook_Open()
    Application.EnableEvents = False
    Worksheets(1).Range("B1").Formula = "=A1*10"
    Application.EnableEvents = True
    Module1.eventTrace = ""
End Sub
Private Sub Workbook_SheetChange(ByVal Sh As Object, ByVal Target As Range)
    Module1.AppendEvent "bookchange"
End Sub
Private Sub Workbook_SheetCalculate(ByVal Sh As Object)
    Module1.AppendEvent "bookcalculate"
End Sub
Private Sub Workbook_BeforeSave(ByVal SaveAsUI As Boolean, Cancel As Boolean)
    Application.EnableEvents = False
    Worksheets(1).Range("A2").Value2 = Module1.eventTrace
    Application.EnableEvents = True
End Sub"#;
        let bytes = event_probe_project(&blank.source, &blank.presentation, standard, lifecycle, 0, events);
        if let Some(path) = std::env::var_os("IBIS_VBA_ENTRY_EVENTS_PROBE_PATH") {
            persist_vba_copy(Path::new(&path), &bytes, "xlsm").unwrap();
        }
        let opened = open(bytes).unwrap();
        let active = opened.presentation.slides[0].id;
        let mut events = saved_workbook_events(&opened.source).unwrap();
        let mut document = Document::new(opened.presentation);
        events.run_open(&mut document, active).unwrap();
        let edit = vec![Command::Sheet(SheetCommand::SetCells {
            sheet: active, edits: vec![CellEdit { row: 0, column: 0, input: CellInput::Value(CellValue::Number(5.0)) }],
        })];
        let targets = super::super::sheet_change_targets(&edit);
        let (result, calculated) = observe_sheet_calculations(|| document.execute(edit));
        result.unwrap();
        for sheet in calculated { events.calculation(&mut document, sheet).unwrap(); }
        for (sheet, areas) in targets { events.change(&mut document, sheet, areas).unwrap(); }
        let mut cancelled = false;
        events.workbook_callback(&mut document, active, "Workbook_BeforeSave", Some(false), Some(&mut cancelled)).unwrap();
        assert!(!cancelled);
        let values = |sheet: &ibis_doc_model::Sheet| [(0,0),(0,1),(1,0)].map(|(r,c)| sheet.cell(r,c).unwrap().value.clone());
        let actual = values(sheet_of_slide(document.presentation().slide(active).unwrap()).unwrap());
        assert_eq!(actual, [
            CellValue::Number(5.0), CellValue::Number(50.0),
            CellValue::Text("/calculated/bookcalculate/changed$A$1/bookchange".into()),
        ]);
        if let Some(path) = std::env::var_os("IBIS_VBA_ENTRY_EVENTS_EXCEL_RESULT") {
            let native = open(std::fs::read(path).unwrap()).unwrap();
            assert_eq!(values(sheet_of_slide(&native.presentation.slides[0]).unwrap()), actual);
        }
    }

    #[test]
    fn vba_range_sort_change_targets_match_excel_with_headers_and_unchanged_order() {
        let blank = open(blank_file(Kind::Workbook).unwrap()).unwrap();
        let standard = r#"Public sortTrace As String
Public Sub Sorted(ByVal area As String)
    sortTrace = sortTrace & "/" & area
End Sub
Public Sub Auto_Open()
    ThisWorkbook.Save
End Sub"#;
        let book = r#"Private Sub Workbook_Open()
    Application.EnableEvents = False
    Range("A1").Value2 = "Header"
    Range("A2").Value2 = 2
    Range("A3").Value2 = 1
    Application.EnableEvents = True
    Range("A1:B3").Sort Key1:=Range("A1"), Header:=xlYes
    Application.EnableEvents = False
    Range("E1").Value2 = "sorted" & Module1.sortTrace
    Application.EnableEvents = True
    Module1.sortTrace = ""
    Range("A1:B3").Sort Key1:=Range("A1"), Header:=xlYes
    Application.EnableEvents = False
    Range("E2").Value2 = "same" & Module1.sortTrace
    Application.EnableEvents = True
End Sub"#;
        let handlers = "Private Sub Worksheet_Change(ByVal Target As Range)\nModule1.Sorted Target.Address\nEnd Sub";
        let bytes = event_probe_project(&blank.source, &blank.presentation, standard, book, 0, handlers);
        if let Some(path) = std::env::var_os("IBIS_VBA_SORT_EVENTS_PROBE_PATH") {
            super::super::persist_vba_copy(Path::new(&path), &bytes, "xlsm").unwrap();
        }
        let opened = open(bytes).unwrap();
        let active = opened.presentation.slides[0].id;
        let mut events = super::super::saved_workbook_events(&opened.source).unwrap();
        let mut document = Document::new(opened.presentation);
        events.runtime.dispatch(&mut document, active, super::super::WorkbookExecution::Event {
            procedures: ("", "Workbook_Open"), target: Vec::new(), amend: false,
        }, &mut events.sheets, events.workbook.as_mut(), &mut events.enabled).unwrap();
        let values = |s: &ibis_doc_model::Sheet| [(1,0),(2,0),(0,4),(1,4)].map(|(r,c)| s.cell(r,c).unwrap().value.clone());
        let actual = values(sheet_of_slide(document.presentation().slide(active).unwrap()).unwrap());
        assert_eq!(actual, [
            CellValue::Number(1.0), CellValue::Number(2.0),
            CellValue::Text("sorted".into()), CellValue::Text("same".into()),
        ]);
        if let Some(path) = std::env::var_os("IBIS_VBA_SORT_EVENTS_EXCEL_RESULT") {
            let saved = open(std::fs::read(path).unwrap()).unwrap();
            assert_eq!(values(sheet_of_slide(&saved.presentation.slides[0]).unwrap()), actual);
        }
    }

    #[test]
    fn vba_remove_duplicates_scalar_column_coercion() {
        let source = r#"Sub ProbeKeys()
    Dim key As Variant, i As Long
    On Error Resume Next
    For Each key In Array(1, 2, 0, 3, 1.25, 1.75, "1", "x", True, False, Empty, Null)
        Range("A1:A2").Value2 = 3
        Range("B1").Value2 = 1
        Range("B2").Value2 = 2
        Err.Clear
        Range("A1:B2").RemoveDuplicates Columns:=key, Header:=xlNo
        i = i + 1
        Cells(i, 5).Value2 = "v" & CStr(Err.Number) & ":" & CStr(Range("B2").Value2)
        Range("A1:B2").Value2 = 3
        Err.Clear
        Range("A1:B2").RemoveDuplicates Columns:=key, Header:=xlNo
        Cells(i, 6).Value2 = "v" & CStr(Err.Number) & ":" & CStr(Range("B2").Value2)
    Next
End Sub"#;
        if let Some(path) = std::env::var_os("IBIS_VBA_DEDUP_CHECKPOINT_PATH") {
            let blank = open(blank_file(Kind::Workbook).unwrap()).unwrap();
            let native = source.replace("    Next", "        ThisWorkbook.Save\n    Next");
            let native = format!("{native}\nPublic Sub Auto_Open()\nThisWorkbook.Save\nProbeKeys\nEnd Sub");
            save_new_project_copy(&blank.source, &blank.presentation, &native, Path::new(&path)).unwrap();
        }
        let results = compare_native_probe("IBIS_VBA_DEDUP_COLUMNS", source, "ProbeKeys", None, |sheet| {
            std::array::from_fn::<_, 24, _>(|i| {
                let row = (i / 2) as u32;
                let column = (4 + i % 2) as u32;
                sheet.cell(row, column).unwrap_or_else(|| panic!("missing probe result at row {} column {}", row + 1, column + 1)).value.clone()
            })
        });
        // Isolate the other conversions when a native run stops on the zero index.
        let subset_source = source.replace(
            "Array(1, 2, 0, 3, 1.25, 1.75, \"1\", \"x\", True, False, Empty, Null)",
            "Array(1, 2, 3, 1.25, 1.75, \"1\", \"x\", Null)",
        );
        let subset = compare_native_probe("IBIS_VBA_DEDUP_NONZERO", &subset_source, "ProbeKeys", None, |sheet| {
            std::array::from_fn::<_, 16, _>(|i| sheet.cell((i / 2) as u32, (4 + i % 2) as u32).unwrap().value.clone())
        });
        for (index, row) in [0, 1, 3, 4, 5, 6, 7, 11].into_iter().enumerate() {
            assert_eq!(subset[index * 2..index * 2 + 2], results[row * 2..row * 2 + 2]);
        }
        assert_eq!(results, [
            "v0:", "v0:", "v0:2", "v0:", "v0:2", "v0:3", "v1004:2", "v1004:3",
            "v0:", "v0:", "v0:2", "v0:", "v0:", "v0:", "v13:2", "v13:3",
            "v1004:2", "v1004:3", "v0:2", "v0:3", "v0:2", "v0:3", "v13:2", "v13:3",
        ].map(|text| CellValue::Text(text.into())));
    }

    #[test]
    fn vba_remove_duplicates_events_match_excel() {
        let blank = open(blank_file(Kind::Workbook).unwrap()).unwrap();
        let standard = r#"Public changeTrace As String
Public Sub Observed(ByVal area As String)
    changeTrace = changeTrace & "/" & area
End Sub
Public Sub Auto_Open()
    ThisWorkbook.Save
End Sub"#;
        let book = r#"Private Sub Workbook_Open()
    Application.EnableEvents = False
    Range("A1").Value2 = "Header"
    Range("A2").Value2 = 2
    Range("A3").Value2 = 2
    Range("A4").Value2 = 1
    Range("F1").Formula = "=SUM(A2:A4)"
    Application.EnableEvents = True
    Range("A1:B4").RemoveDuplicates Columns:=1, Header:=xlYes
    Application.EnableEvents = False
    Range("E1").Value2 = "first" & Module1.changeTrace
    Application.EnableEvents = True
    Module1.changeTrace = ""
    Range("A1:B3").RemoveDuplicates Columns:=1, Header:=xlYes
    Application.EnableEvents = False
    Range("E2").Value2 = "same" & Module1.changeTrace
    Range("H2:H3").Value2 = "repeat"
    Range("H4").Value2 = "keep"
    Module1.changeTrace = ""
    Application.EnableEvents = True
    Range("H2:I4").RemoveDuplicates Columns:=Array(1), Header:=xlNo
    Application.EnableEvents = False
    Range("E3").Value2 = "noheader" & Module1.changeTrace
    Application.EnableEvents = True
End Sub"#;
        let handlers = "Private Sub Worksheet_Change(ByVal Target As Range)\nModule1.Observed Target.Address\nEnd Sub\nPrivate Sub Worksheet_Calculate()\nModule1.Observed \"calc\"\nEnd Sub";
        let bytes = event_probe_project(&blank.source, &blank.presentation, standard, book, 0, handlers);
        if let Some(path) = std::env::var_os("IBIS_VBA_DEDUP_EVENTS_PROBE_PATH") {
            super::super::persist_vba_copy(Path::new(&path), &bytes, "xlsm").unwrap();
        }
        let opened = open(bytes).unwrap();
        let active = opened.presentation.slides[0].id;
        let mut events = super::super::saved_workbook_events(&opened.source).unwrap();
        let mut document = Document::new(opened.presentation);
        events.runtime.dispatch(&mut document, active, super::super::WorkbookExecution::Event {
            procedures: ("", "Workbook_Open"), target: Vec::new(), amend: false,
        }, &mut events.sheets, events.workbook.as_mut(), &mut events.enabled).unwrap();
        let values = |s: &ibis_doc_model::Sheet| [(1,0),(2,0),(0,4),(1,4),(0,5),(2,4)].map(|(r,c)| s.cell(r,c).unwrap().value.clone());
        let actual = values(sheet_of_slide(document.presentation().slide(active).unwrap()).unwrap());
        assert_eq!(actual[0], CellValue::Number(2.0));
        assert_eq!(actual[1], CellValue::Number(1.0));
        assert_eq!(actual[4], CellValue::Number(3.0));
        assert_eq!(actual[2], CellValue::Text("first/$A$2:$B$4/calc".into()));
        assert_eq!(actual[5], CellValue::Text("noheader/$H$2:$H$4".into()));
        assert_eq!(actual[3], CellValue::Text("same".into()));
        if let Some(path) = std::env::var_os("IBIS_VBA_DEDUP_EVENTS_EXCEL_RESULT") {
            let saved = open(std::fs::read(path).unwrap()).unwrap();
            assert_eq!(values(sheet_of_slide(&saved.presentation.slides[0]).unwrap()), actual);
        }
    }

    #[test]
    fn vba_worksheet_link_paste_matches_excel() {
        let results = compare_native_probe("IBIS_VBA_PASTE_LINK", r#"Sub ProbeLink()
    Dim n As Long, f As String, g As String, original As Worksheet, dest As Worksheet
    Set original = ActiveSheet
    Range("A1").Value2 = 13
    Range("B1").Value2 = 24
    Range("A1:B1").Copy
    Range("D2").Select
    On Error Resume Next
    ActiveSheet.Paste Link:=True
    n = Err.Number
    f = Range("D2").Formula
    g = Range("E2").Formula
    Application.CutCopyMode = False
    Range("A1").Value2 = 42
    Range("A5").Value2 = "e" & CStr(n)
    Range("A6").Value2 = "f" & f
    Range("A7").Value2 = "f" & g
    Range("A8").Value2 = "v" & CStr(Range("D2").Value2)
    Range("A1").Copy
    Range("D3").Select
    ActiveSheet.Paste Link:=True
    f = Range("D3").Formula
    Application.CutCopyMode = False
    Range("A9").Value2 = "f" & f
    original.Name = "Link's source"
    Set dest = Worksheets.Add(After:=original)
    original.Range("A1:B1").Copy
    dest.Range("C2").Select
    dest.Paste Link:=True
    original.Range("A10").Value2 = "f" & dest.Range("C2").Formula
    original.Activate
    original.Range("A1").Copy
    original.Range("G2:H3").Select
    ActiveSheet.Paste Link:=True
    f = Range("H3").Formula
    Application.CutCopyMode = False
    Range("A11").Value2 = "f" & f
End Sub"#, "ProbeLink", None, |s| std::array::from_fn::<_, 7, _>(|i| s.cell(i as u32+4,0).unwrap().value.clone()));
        assert_eq!(results, [
            "e0", "f=A1", "f=B1", "v42", "f=$A$1", "f='Link''s source'!A1",
            "f='Link''s source'!$A$1",
        ].map(|s| CellValue::Text(s.into())));
    }

    #[test]
    fn vba_activation_and_selection_callbacks_observe_native_active_sheet() {
        use ibis_doc_model::{Command, SheetCommand};
        let blank = open(blank_file(Kind::Workbook).unwrap()).unwrap();
        let mut setup = Document::new(blank.presentation);
        let other = setup.ids().new_slide_id();
        let shape = setup.ids().new_shape_id();
        setup.execute(vec![Command::Sheet(SheetCommand::AddSheet {
            index: 1, name: "Other".into(), sheet: other, shape,
        })]).unwrap();
        let standard = r#"Public eventTrace As String
Public Sub Note(ByVal piece As String)
    eventTrace = eventTrace & "/" & piece & ":" & ActiveSheet.Name
End Sub
Public Sub Auto_Open()
    ThisWorkbook.Save
End Sub"#;
        let book = r#"Private Sub Workbook_Open()
    Worksheets(1).Range("D3").Select
    Module1.eventTrace = ""
    Worksheets(2).Activate
    Worksheets(2).Activate
    Worksheets(2).Range("C6").Select
    Worksheets(1).Activate
    Module1.Note ActiveCell.Address
    Application.EnableEvents = False
    Worksheets(1).Range("A1").Value2 = Module1.eventTrace
    Application.EnableEvents = True
End Sub
Private Sub Workbook_SheetActivate(ByVal Sh As Object)
    Module1.Note "BA" & Sh.Name
End Sub
Private Sub Workbook_SheetDeactivate(ByVal Sh As Object)
    Module1.Note "BD" & Sh.Name
End Sub
Private Sub Workbook_SheetSelectionChange(ByVal Sh As Object, ByVal Target As Range)
    Module1.Note "BS" & Target.Address
End Sub"#;
        let sheet = r#"Private Sub Worksheet_Activate()
    Module1.Note "A"
End Sub
Private Sub Worksheet_Deactivate()
    Module1.Note "D"
End Sub
Private Sub Worksheet_SelectionChange(ByVal Target As Range)
    Module1.Note "S" & Target.Address
End Sub"#;
        let bytes = event_probe_project(&blank.source, setup.presentation(), standard, book, 1, sheet);
        if let Some(path) = std::env::var_os("IBIS_VBA_ACTIVATE_ORDER_PROBE_PATH") {
            super::super::persist_vba_copy(Path::new(&path), &bytes, "xlsm").unwrap();
        }
        let opened = open(bytes).unwrap();
        let active = opened.presentation.slides[0].id;
        let mut events = super::super::saved_workbook_events(&opened.source).unwrap();
        let mut document = Document::new(opened.presentation);
        events.runtime.dispatch(&mut document, active, super::super::WorkbookExecution::Event {
            procedures: ("", "Workbook_Open"), target: Vec::new(), amend: false,
        }, &mut events.sheets, events.workbook.as_mut(), &mut events.enabled).unwrap();
        let value = |s: &ibis_doc_model::Sheet| s.cell(0,0).unwrap().value.clone();
        let actual = value(sheet_of_slide(document.presentation().slide(active).unwrap()).unwrap());
        assert_eq!(actual, CellValue::Text(concat!(
            "/BDSheet1:Other/A:Other/BAOther:Other/S$C$6:Other/BS$C$6:Other",
            "/D:Sheet1/BDOther:Sheet1/BASheet1:Sheet1/$D$3:Sheet1",
        ).into()));
        if let Some(path) = std::env::var_os("IBIS_VBA_ACTIVATE_ORDER_EXCEL_RESULT") {
            let saved = open(std::fs::read(path).unwrap()).unwrap();
            assert_eq!(value(sheet_of_slide(&saved.presentation.slides[0]).unwrap()), actual);
        }
    }

    #[test]
    fn vba_disjoint_validation_selection_matches_excel() {
        let values = compare_native_probe(
            "IBIS_VBA_VALIDATION_AREAS",
            r#"Sub ProbeValidationAreas()
    Dim matches As Range
    Range("I2:I3").Validation.Add Type:=xlValidateWholeNumber, Operator:=xlBetween, Formula1:="1", Formula2:="100"
    Range("I5").Validation.Add Type:=xlValidateWholeNumber, Operator:=xlBetween, Formula1:="1", Formula2:="100"
    Set matches = Range("I2:I5").SpecialCells(xlCellTypeAllValidation)
    matches.Select
    Range("A1").Value2 = Selection.Areas.Count
    Range("A2").Value2 = Selection.Areas(1).Address
    Range("A3").Value2 = Selection.Areas(2).Address
End Sub"#,
            "ProbeValidationAreas",
            None,
            |sheet| std::array::from_fn::<_, 3, _>(|row| sheet.cell(row as u32, 0).unwrap().value.clone()),
        );
        assert_eq!(values, [
            CellValue::Number(2.0), CellValue::Text("$I$2:$I$3".into()), CellValue::Text("$I$5".into()),
        ]);
    }

    #[test]
    fn vba_special_cells_validation_rule_anchor_matches_excel() {
        let results = compare_native_probe("IBIS_VBA_VALIDATION_ANCHOR", r#"Sub Observe(ByVal row As Long, ByVal selected As String, ByVal search As String)
    Dim found As Range, code As Long
    Range(selected).Select
    On Error Resume Next
    Set found = Range(search).SpecialCells(xlCellTypeSameValidation)
    code = Err.Number
    On Error GoTo 0
    If found Is Nothing Then
        Cells(row, 6) = "error:" & code
    Else
        Cells(row, 6) = found.Address
    End If
End Sub
Sub ProbeRules()
    Range("B2:B3").Validation.Add Type:=xlValidateWholeNumber, Operator:=xlBetween, Formula1:="1", Formula2:="10"
    Range("B4").Validation.Add Type:=xlValidateWholeNumber, Operator:=xlBetween, Formula1:="1", Formula2:="12"
    Range("B6").Validation.Add Type:=xlValidateWholeNumber, Operator:=xlBetween, Formula1:="1", Formula2:="10"
    Observe 1, "A1", "B2:B6"
    Observe 2, "B4", "B2:B6"
    Observe 3, "B4", "B2"
    Observe 4, "B2", "B4"
    Observe 5, "B2", "B1:B6"
    Observe 6, "B2", "B4:B6"
    Observe 7, "B4", "B2:B3,B6"
    Observe 8, "B2", "B6,B4"
    Columns("H").Validation.Add Type:=xlValidateWholeNumber, Operator:=xlBetween, Formula1:="1", Formula2:="10"
    Columns("I").Validation.Add Type:=xlValidateWholeNumber, Operator:=xlBetween, Formula1:="1", Formula2:="10"
    Observe 9, "A1", "H:I"
End Sub"#, "ProbeRules", None, |sheet| std::array::from_fn::<_, 9, _>(|i| {
            sheet.cell(i as u32, 5).unwrap().value.clone()
        }));
        assert_eq!(results, [
            "$B$2:$B$3,$B$6", "$B$2:$B$3,$B$6", "$B$2:$B$3,$B$6", "$B$4",
            "error:1004", "$B$4", "$B$2:$B$3,$B$6", "$B$6", "$H:$I",
        ].map(|address| CellValue::Text(address.into())));
    }

    #[test]
    fn vba_special_cells_conditional_format_anchor_matches_excel() {
        use ibis_doc_model::sheet::{CellRange, CfKind, CfRule, ConditionalFormat};
        let mut blank = open(blank_file(Kind::Workbook).unwrap()).unwrap();
        let worksheet = blank.presentation.slides[0].id;
        let sheet = ibis_doc_model::sheet_command::sheet_mut(&mut blank.presentation, worksheet).unwrap();
        let row = |n| CellRange { first_row: n, last_row: n, first_column: 1, last_column: 1 };
        for (rows, priority, bound) in [(vec![1, 2, 5], 1, "10"), (vec![3], 2, "12"), (vec![4], 3, "10"), (vec![2, 3, 6], 4, "15")] {
            sheet.conditional.push(ConditionalFormat {
                ranges: rows.into_iter().map(row).collect(),
                rules: vec![CfRule {
                    kind: CfKind::CellIs { operator: "greaterThan".into(), formulas: vec![bound.into()] },
                    priority, stop: false, style: None,
                }],
                ..Default::default()
            });
        }
        let source = r#"Sub Observe(ByVal n As Long, ByVal cells As String, Optional ByVal mode As Long = xlCellTypeSameFormatConditions)
    Dim found As Range
    On Error Resume Next
    Set found = Range(cells).SpecialCells(mode)
    If found Is Nothing Then
        Range("G" & n) = "error:" & Err.Number
    Else
        Range("G" & n) = found.Address
    End If
End Sub
Sub Probe()
    Range("B1:B8") = 1
    Range("B4").Select
    Observe 1, "B2:B6"
    Observe 2, "B3:B6"
    Observe 3, "B4:B6"
    Observe 4, "B5"
    Observe 5, "B3"
    Observe 6, "B1:B6"
    Observe 7, "B6,B4"
    Observe 8, "B2:B3"
    Observe 9, "B2:B4"
    Observe 10, "B3:B4,B6"
    Observe 11, "B4:B5,B2"
    Observe 12, "B2:B3,B4:B5"
    Observe 13, "B2"
    Observe 14, "B7"
    Observe 15, "B2:B3", xlCellTypeAllFormatConditions
    Observe 16, "B1", xlCellTypeAllFormatConditions
    Observe 17, "B1:B3", xlCellTypeAllFormatConditions
    Observe 18, "B6,B4", xlCellTypeAllFormatConditions
End Sub"#;
        if let Some(path) = std::env::var_os("IBIS_VBA_CF_ANCHOR_PROBE_PATH") {
            let native = format!("{source}\nSub Auto_Open()\nProbe\nThisWorkbook.Save\nEnd Sub");
            save_new_project_copy(&blank.source, &blank.presentation, &native, Path::new(&path)).unwrap();
        }
        let mut doc = Document::new(blank.presentation);
        crate::vba_host::run_workbook_macro(&mut doc, worksheet, source, "Probe", &[]).unwrap();
        let results = |s: &ibis_doc_model::Sheet| std::array::from_fn::<_, 18, _>(|i| s.cell(i as u32, 6).unwrap().value.clone());
        let actual = results(sheet_of_slide(&doc.presentation().slides[0]).unwrap());
        if let Some(path) = std::env::var_os("IBIS_VBA_CF_ANCHOR_EXCEL_RESULT") {
            let native = open(std::fs::read(path).unwrap()).unwrap();
            assert_eq!(actual, results(sheet_of_slide(&native.presentation.slides[0]).unwrap()));
        }
        let first = "$B$2:$B$3,$B$6";
        let shared = "$B$3:$B$4,$B$7";
        assert_eq!(actual, [
            first, shared, "$B$4", "$B$5", shared, "error:1004", first, first, first, shared,
            "$B$4", first, first, shared, "$B$2:$B$3", "$B$2:$B$7", "$B$2:$B$3", "$B$6,$B$4",
        ].map(|address| CellValue::Text(address.into())));
    }

    #[test]
    fn vba_special_cells_native_probe() {
        let blank = open(blank_file(Kind::Workbook).unwrap()).unwrap();
        let source =
            include_str!("../../../ibis-vba/tests/fixtures/worksheet_special_cells_parity.bas");
        if let Some(path) = std::env::var_os("IBIS_VBA_SPECIAL_CELLS_PROBE_PATH") {
            let (_, body) = source.split_once('\n').unwrap();
            let draft =
                format!("{body}\nPublic Sub Auto_Open()\n    ProbeSpecialCellExtent\n    ThisWorkbook.Save\nEnd Sub\n");
            save_new_project_copy(&blank.source, &blank.presentation, &draft, Path::new(&path))
                .unwrap();
        }
        let mut document = Document::new(blank.presentation);
        let sheet = document.presentation().slides[0].id;
        crate::vba_host::run_workbook_macro(
            &mut document,
            sheet,
            source,
            "ProbeSpecialCellExtent",
            &[],
        )
        .unwrap();
        let read = |model: &ibis_doc_model::Sheet| {
            std::array::from_fn::<_, 7, _>(|row| {
                model.cell((row + 20) as u32, 0).unwrap().value.clone()
            })
        };
        let rust = read(sheet_of_slide(&document.presentation().slides[0]).unwrap());
        let CellValue::Text(blanks) = &rust[2] else {
            panic!("Expected the blank-cell addresses");
        };
        let blank_cells = |address: &str| -> std::collections::BTreeSet<_> {
            address
                .split(',')
                .flat_map(|area| {
                    let (first, last) = area.split_once(':').unwrap_or((area, area));
                    let parse = |cell: &str| {
                        let (column, row) = cell.trim_start_matches('$').split_once('$').unwrap();
                        (row.parse::<u8>().unwrap(), column.as_bytes()[0])
                    };
                    let ((first_row, first_column), (last_row, last_column)) =
                        (parse(first), parse(last));
                    (first_row..=last_row).flat_map(move |row| {
                        (first_column..=last_column).map(move |column| (row, column))
                    })
                })
                .collect()
        };
        let expected_cells: std::collections::BTreeSet<_> = (1..=5)
            .flat_map(|row| (b'A'..=b'E').map(move |column| (row, column)))
            .filter(|&cell| cell != (4, b'D'))
            .collect();
        assert_eq!(blank_cells(blanks), expected_cells);
        for (index, expected) in [
            (0, "$D$4:$E$5"),
            (1, "$E$5"),
            (3, "$F$7:$F$8"),
            (4, "$F$7:$F$8"),
            (5, "$F$7"),
            (6, "$F$8"),
        ] {
            assert_eq!(rust[index], CellValue::Text(expected.into()));
        }
        if let Some(path) = std::env::var_os("IBIS_VBA_SPECIAL_CELLS_EXCEL_RESULT") {
            let native = open(std::fs::read(path).unwrap()).unwrap();
            let native = read(sheet_of_slide(&native.presentation.slides[0]).unwrap());
            assert_eq!(native[..2], rust[..2]);
            assert_eq!(native[3..], rust[3..]);
            let CellValue::Text(native_blanks) = &native[2] else {
                panic!("Expected native Excel blank-cell addresses");
            };
            assert_eq!(blank_cells(native_blanks), expected_cells);
        }
    }

    #[test]
    fn vba_range_default_member_native_probe() {
        let blank = open(blank_file(Kind::Workbook).unwrap()).unwrap();
        let source =
            include_str!("../../../ibis-vba/tests/fixtures/worksheet_value_text_parity.bas");
        if let Some(path) = std::env::var_os("IBIS_VBA_RANGE_DEFAULT_PROBE_PATH") {
            let (_, body) = source.split_once('\n').unwrap();
            let draft =
                format!("{body}\nPublic Sub Auto_Open()\n    ProbeRangeDefaultValue\nEnd Sub\n");
            save_new_project_copy(&blank.source, &blank.presentation, &draft, Path::new(&path))
                .unwrap();
        }
        let mut document = Document::new(blank.presentation);
        let sheet = document.presentation().slides[0].id;
        crate::vba_host::run_workbook_macro(
            &mut document,
            sheet,
            source,
            "ProbeRangeDefaultValue",
            &[],
        )
        .unwrap();
        let read = |model: &ibis_doc_model::Sheet| {
            std::array::from_fn::<_, 4, _>(|row| {
                model.cell((row + 1) as u32, 0).unwrap().value.clone()
            })
        };
        let rust = read(sheet_of_slide(&document.presentation().slides[0]).unwrap());
        assert_eq!(
            rust,
            [
                CellValue::Number(3.),
                CellValue::Number(3.),
                CellValue::Bool(false),
                CellValue::Bool(false)
            ]
        );
        if let Some(path) = std::env::var_os("IBIS_VBA_RANGE_DEFAULT_EXCEL_RESULT") {
            let native = open(std::fs::read(path).unwrap()).unwrap();
            assert_eq!(
                read(sheet_of_slide(&native.presentation.slides[0]).unwrap()),
                rust
            );
        }
    }

    #[test]
    fn vba_format_optional_placeholders_native_probe() {
        let source = include_str!(
            "../../../ibis-vba/tests/fixtures/format_optional_placeholders_parity.bas"
        );
        let (_, body) = source.split_once('\n').unwrap();
        let values = compare_native_probe(
            "IBIS_VBA_FORMAT_OPTIONAL",
            body,
            "ProbeFormatOptionalPlaceholders",
            None,
            |sheet| {
                std::array::from_fn::<_, 20, _>(|row| {
                    sheet
                        .cell(row as u32, 0)
                        .map_or(CellValue::Empty, |cell| cell.value.clone())
                })
            },
        );
        assert!(
            values
                .iter()
                .all(|value| matches!(value, CellValue::Text(text) if text.ends_with("|0")))
        );
    }

    #[test]
    fn vba_numeric_picture_literal_characters_native_probe() {
        let values = compare_native_probe(
            "IBIS_VBA_LITERAL_PICTURES",
            r#"Sub LiteralPictures()
    Dim i As Long, picture As Variant, result As String
    On Error Resume Next
    For Each picture In Array("0_0", "[0]", "0=0", "0~0", "0^0", "0*0", "0|0", "0。0", "0円", "0" & ChrW(&H20AC), "0\#0", "0(0)", "0E", "0 0")
        i = i + 1
        Err.Clear
        result = Format$(12, picture)
        Cells(i, 1).Value2 = "v" & CStr(Err.Number) & ":" & result
    Next
    For Each picture In Array("[0]", "[Red]000", "0[abc]0", "000*0", "000*x0", "0E", "000E", "000E+", "000E+0", "0。0")
        i = i + 1
        Err.Clear
        result = Format$(1.25, picture)
        Cells(i, 1).Value2 = "v" & CStr(Err.Number) & ":" & result
    Next
    Err.Clear
    result = Format$(12, "0.0E+")
    Cells(25, 1).Value2 = "v" & CStr(Err.Number) & ":" & result
End Sub"#,
            "LiteralPictures", None,
            |sheet| std::array::from_fn::<_, 25, _>(|i| sheet.cell(i as u32, 0).unwrap().value.clone()),
        );
        assert_eq!(values[10], CellValue::Text("v0:1#2".into()));
    }

    #[test]
    fn vba_dictionary_key_rules_native_probe() {
        let source = r#"Public Sub DictionaryParity()
    Dim dict As Object, key As Variant, keys As String
    Set dict = CreateObject("Scripting.Dictionary")
    On Error Resume Next
    dict.CompareMode = vbTextCompare
    dict.Add "A", 1
    dict.Add "B", 2
    dict.Add "a", 3
    Cells(1, 1).Value2 = "dup=" & Err.Number
    Err.Clear
    dict.Key("a") = "C"
    For Each key In dict
        keys = keys & key
    Next
    Cells(2, 1).Value2 = "keys=" & keys
    dict.Key("B") = "c"
    Cells(3, 1).Value2 = "conflict=" & Err.Number
    Err.Clear
    dict.Key("missing") = "D"
    Cells(4, 1).Value2 = "missing=" & Err.Number & "|" & dict.Count
    Err.Clear
    dict.Remove "missing"
    Cells(5, 1).Value2 = "remove=" & Err.Number
    Err.Clear
    dict.RemoveAll
    dict.Add 0, 1
    Cells(6, 1).Value2 = "zero=" & dict.Exists(False) & "|" & dict.Exists(Empty) & "|" & dict.Exists(CDate(0)) & "|" & dict.Exists("0")
    dict.Add -1, 2
    Cells(7, 1).Value2 = "true=" & dict.Exists(True)
    dict.Add 2, 3
    Cells(8, 1).Value2 = "two=" & dict.Exists(CDate(2)) & "|" & dict.Exists(CCur(2)) & "|" & dict.Exists(CDbl(2))
    Err.Clear
    dict.Add Null, 4
    Cells(9, 1).Value2 = "null=" & Err.Number & "|" & dict.Count
    Err.Clear
    dict.Add Array(1), 5
    Cells(10, 1).Value2 = "array=" & Err.Number
    Err.Clear
    dict.RemoveAll
    dict.Add "A", 1
    dict.Key("A") = "a"
    Cells(11, 1).Value2 = "same=" & Err.Number & "|" & dict.Count
    Err.Clear
    dict.CompareMode = vbTextCompare
    Cells(12, 1).Value2 = "mode=" & Err.Number
End Sub"#;
        let cells = compare_native_probe("IBIS_VBA_DICTIONARY_RULES", source, "DictionaryParity", None,
            |sheet| std::array::from_fn::<_, 12, _>(|i| sheet.cell(i as u32, 0).unwrap().value.clone()));
        assert_eq!(cells, [
            "dup=457", "keys=CB", "conflict=457", "missing=32811|2", "remove=32811",
            "zero=True|True|True|False", "true=True", "two=True|True|True",
            "null=0|4", "array=5", "same=0|1", "mode=0",
        ].map(|s| CellValue::Text(s.into())));
    }

    #[test]
    fn vba_dictionary_typed_object_array_preserves_bounds_identity_and_nothing() {
        let source = r#"Sub ObjectArrayProbe()
    Dim holder As Object, child As Object, back As Variant, obj As Object
    Dim refs(-1 To 1) As Object
    Set holder = CreateObject("Scripting.Dictionary")
    Set child = CreateObject("Scripting.Dictionary")
    Set refs(-1) = child
    Set refs(1) = child
    holder.Add "objects", refs
    back = holder.Item("objects")
    Range("A1").Value2 = VarType(back)
    Range("A2").Value2 = LBound(back)
    Range("A3").Value2 = UBound(back)
    Set obj = back(-1)
    Range("A4").Value2 = (obj Is child)
    Set obj = back(0)
    Range("A5").Value2 = (obj Is Nothing)
    Set obj = back(1)
    Range("A6").Value2 = (obj Is child)
End Sub"#;
        let blank = open(blank_file(Kind::Workbook).unwrap()).unwrap();
        if let Some(path) = std::env::var_os("IBIS_VBA_COM_OBJECT_ARRAY_PROBE_PATH") {
            let macro_code = format!("{source}\nSub Auto_Open()\nObjectArrayProbe\nThisWorkbook.Save\nEnd Sub");
            save_new_project_copy(&blank.source, &blank.presentation, &macro_code, Path::new(&path)).unwrap();
        }
        let mut document = Document::new(blank.presentation);
        let sheet = document.presentation().slides[0].id;
        let result = crate::vba_host::run_workbook_macro(&mut document, sheet, source, "ObjectArrayProbe", &[]);
        let expected = [CellValue::Number(8201.0), CellValue::Number(-1.0), CellValue::Number(1.0),
            CellValue::Bool(true), CellValue::Bool(true), CellValue::Bool(true)];
        let read = |sheet: &ibis_doc_model::Sheet| std::array::from_fn::<_, 6, _>(|r| sheet.cell(r as u32,0).unwrap().value.clone());
        result.unwrap();
        assert_eq!(read(sheet_of_slide(document.presentation().slide(sheet).unwrap()).unwrap()), expected);
        if let Some(path) = std::env::var_os("IBIS_VBA_COM_OBJECT_ARRAY_EXCEL_RESULT") {
            let saved = open(std::fs::read(path).unwrap()).unwrap();
            assert_eq!(read(sheet_of_slide(&saved.presentation.slides[0]).unwrap()), expected);
        }
    }

    #[test]
    fn vba_dictionary_reference_assignment_native_probe() {
        let source = r#"Sub ProbeReferences()
    Dim parent As Object, child As Object, item As Object
    Set parent = CreateObject("Scripting.Dictionary")
    Set child = CreateObject("Scripting.Dictionary")
    Set parent.Item(Key:="child") = child
    Set item = parent.Item("child")
    Cells(1, 1).Value2 = (item Is child)
    Set parent("child") = Nothing
    Set item = parent.Item("child")
    Cells(2, 1).Value2 = (item Is Nothing)
    Cells(3, 1).Value2 = parent.Count
End Sub"#;
        let blank = open(blank_file(Kind::Workbook).unwrap()).unwrap();
        if let Some(path) = std::env::var_os("IBIS_VBA_COM_REFERENCE_PROBE_PATH") {
            let macro_code = format!("{source}\nSub Auto_Open()\nProbeReferences\nThisWorkbook.Save\nEnd Sub");
            save_new_project_copy(&blank.source, &blank.presentation, &macro_code, Path::new(&path)).unwrap();
        }
        let mut document = Document::new(blank.presentation);
        let sheet = document.presentation().slides[0].id;
        let result = crate::vba_host::run_workbook_macro(&mut document, sheet, source, "ProbeReferences", &[]);
        let expected = [CellValue::Bool(true), CellValue::Bool(true), CellValue::Number(1.0)];
        let read = |sheet: &ibis_doc_model::Sheet| std::array::from_fn::<_, 3, _>(|row| sheet.cell(row as u32, 0).unwrap().value.clone());
        result.unwrap();
        assert_eq!(read(sheet_of_slide(&document.presentation().slides[0]).unwrap()), expected);
        if let Some(path) = std::env::var_os("IBIS_VBA_COM_REFERENCE_EXCEL_RESULT") {
            let saved = open(std::fs::read(path).unwrap()).unwrap();
            assert_eq!(read(sheet_of_slide(&saved.presentation.slides[0]).unwrap()), expected);
        }
    }

    #[test]
    fn vba_text_mask_case_native_probe() {
        let source = r#"Sub ProbeMaskCase()
    Dim sample As Variant, mask As Variant, n As Long, j As Long, text As String, units As String
    For Each sample In Array("aBcD", ChrW(&HDF) & "i", ChrW(&H130), ChrW(&H39F) & ChrW(&H3A3), ChrW(&HD800) & "a", ChrW(&HFB03))
        For Each mask In Array(">", "<", "><", "<>", ">@<@@", "<@>@@", ">!@", ">""xyz""@")
            text = Format$(sample, mask)
            units = ""
            For j = 1 To Len(text)
                units = units & ":" & CStr(AscW(Mid$(text, j, 1)))
            Next
            n = n + 1
            Cells(n, 1).Value2 = "u" & units
        Next
    Next
End Sub"#;
        let [windows, mac] = compare_saved_profiles::<48>(source, "ProbeMaskCase", "IBIS_VBA_TEXT_CASE");
        assert_eq!(windows[8], CellValue::Text("u:223:73".into()));
        assert_eq!(mac[8], CellValue::Text("u:83:83".into()));
        let values = compare_native_probe("IBIS_VBA_TEXT_CASE", source,
            "ProbeMaskCase", None,
            |sheet| std::array::from_fn::<_, 48, _>(|i| sheet.cell(i as u32, 0).unwrap().value.clone()),
        );
        assert_eq!(values[..8], [
            "u:65:66:67:68", "u:97:98:99:100", "u:97:66:99:68", "u:97:66:99:68",
            "u:97:66:99:68", "u:97:66:99:68", "u:68", "u:120:121:122:65:66:67:68",
        ].map(|text| CellValue::Text(text.into())));
        let sharp_s = if cfg!(windows) { "u:223:73" } else { "u:83:83" };
        assert_eq!(values[8], CellValue::Text(sharp_s.into()));
    }

    #[test]
    fn vba_text_picture_literals_native_probe() {
        let values = compare_native_probe(
            "IBIS_VBA_TEXT_MASKS",
            r#"Sub ProbeTextMasks()
    Dim mask As Variant, i As Integer, result As String
    On Error Resume Next
    For Each mask In Array("@@-@@", "!@@-@@", "@@.@@", "(@@) @@", "@@/@@", "@@ : @@", "@@,@@", "@@_@@", "@@|@@", ">@@-@@", "@@!@@", "@@&-&&", "@@@@")
        i = i + 1
        Err.Clear
        result = ""
        result = Format$("abcdef", mask)
        Cells(i, 1).Value2 = "v" & Err.Number & ":" & result
    Next
    For Each mask In Array("@@@", "!@@@", "@@-@@", "!@@-@@", "!", "!>", "@Z@", "@日@", "@0@", "@#@", "@;""empty""")
        i = i + 1
        Err.Clear
        result = ""
        result = Format$("ab", mask)
        Cells(i, 1).Value2 = "v" & Err.Number & ":" & result
    Next
End Sub"#,
            "ProbeTextMasks",
            None,
            |sheet| std::array::from_fn::<_, 24, _>(|i| sheet.cell(i as u32, 0).unwrap().value.clone()),
        );
        assert_eq!(values, [
            "ab-cdef", "cd-ef", "ab.cdef", "(ab) cdef", "ab/cdef", "ab : cdef", "ab,cdef",
            "ab_cdef", "ab|cdef", "AB-CDEF", "cdef", "abc-def", "abcdef", " ab", "ab ",
            "  -ab", "ab-  ", "", "", "aZb", "a日b", "a0b", "a#b", "ab",
        ].map(|text| CellValue::Text(format!("v0:{text}"))));
    }

    #[test]
    fn vba_windows_regexp_native_probe() {
        let source = include_str!("../../../ibis-vba/tests/fixtures/regexp_windows.bas");
        if let Some(path) = std::env::var_os("IBIS_VBA_REGEXP_PROBE_PATH") {
            let blank = open(blank_file(Kind::Workbook).unwrap()).unwrap();
            let macro_text = format!("{source}\nSub Auto_Open()\n    ProbeRegExp\n    ThisWorkbook.Save\nEnd Sub");
            save_new_project_copy(&blank.source,&blank.presentation,&macro_text,Path::new(&path)).unwrap();
        }
        let results = compare_native_probe("IBIS_VBA_REGEXP_ORACLE", source, "ProbeRegExp", None,
            |sheet| std::array::from_fn::<_, 8, _>(|i| sheet.cell(i as u32, 0).unwrap().value.clone()));
        assert_eq!(results[7], CellValue::Text("/Ab12/cd3".into()));
    }

    #[test]
    fn vba_regexp_project_reference_binds_its_early_bound_class() {
        use super::super::{persist_vba_copy, references, writer};
        let blank = open(blank_file(Kind::Workbook).unwrap()).unwrap();
        let source = r#"Sub ProbeTyped()
    Dim re As New VBScript_RegExp_55.RegExp
    re.Pattern = "[A-Z]+"
    Range("A1").Value2 = TypeName(re) & "/" & CStr(re.Test(sourceString:="ABC"))
    Range("A2").Value2 = re.Replace(replaceVar:="!", sourceString:="abcABC")
End Sub"#;
        let text = format!("{source}\nSub Auto_Open()\nProbeTyped\nThisWorkbook.Save\nEnd Sub");
        let bytes = blank.source.save_with_new_workbook_vba_project(&blank.presentation, |book,sheets| {
            let p = writer::create_workbook_project(&text, book, sheets).map_err(ibis_formats::Error::new)?;
            writer::edit_references(p, &references::Edit::AddRegistered {
                name:"VBScript_RegExp_55".into(), libid: r"*\G{3F4DACA7-160D-11D2-A8E9-00104B365C9F}#5.5#0##Microsoft VBScript Regular Expressions 5.5".into(),
            }).map_err(ibis_formats::Error::new)
        }).unwrap();
        if let Some(path) = std::env::var_os("IBIS_VBA_REGEXP_TYPED_PROBE_PATH") {
            persist_vba_copy(Path::new(&path), &bytes,"xlsm").unwrap();
        }
        let saved = open(bytes).unwrap();
        let project = saved.source.workbook_vba_project(super::super::MAX_PROJECT_BYTES).unwrap().unwrap();
        let bindings = references::automation_classes(&project);
        assert!(bindings.iter().any(|b| b.name == "VBScript_RegExp_55.RegExp" && b.program_id == "VBScript.RegExp"));
        let mut document = Document::new(saved.presentation);
        let sheet = document.presentation().slides[0].id;
        let mut runner = crate::vba_host::WorkbookMacro::load_with_bindings(source,&[],&bindings).unwrap();
        runner.invoke(&mut document,sheet,"ProbeTyped",&[]).unwrap();
        let expected = [CellValue::Text("RegExp/True".into()), CellValue::Text("abc!".into())];
        let read = |sheet: &ibis_doc_model::Sheet| std::array::from_fn::<_,2,_>(|i| sheet.cell(i as u32,0).unwrap().value.clone());
        assert_eq!(read(sheet_of_slide(&document.presentation().slides[0]).unwrap()), expected);
        if let Some(path) = std::env::var_os("IBIS_VBA_REGEXP_TYPED_ORACLE") {
            let native = open(std::fs::read(path).unwrap()).unwrap();
            assert_eq!(read(sheet_of_slide(&native.presentation.slides[0]).unwrap()), expected);
        }
    }

    #[test]
    fn vba_long_scientific_placeholders_native_probe() {
        let values = compare_native_probe(
            "IBIS_VBA_LONG_SCIENTIFIC",
            r#"Sub ProbeScientificWidth()
    Dim size As Variant, result As String, mask As Variant, n As Long
    On Error Resume Next
    For Each size In Array(1, 2, 3, 4, 5, 98, 99, 100, 101, 125, 240)
        For Each mask In Array("0E+" & String$(size, "0"), String$(size, "0") & "E-0")
            n = n + 1
            result = ""
            Err.Clear
            result = Format$(12.5, mask)
            Cells(n, 1).Value2 = "e" & Err.Number & ":" & Len(result) & ":" & Left$(result, 6) & ":" & Right$(result, 6)
        Next
    Next
End Sub"#,
            "ProbeScientificWidth",
            None,
            |sheet| std::array::from_fn::<_, 22, _>(|i| sheet.cell(i as u32, 0).unwrap().value.clone()),
        );
        assert_eq!(values, [
            "e0:4:1E+1:1E+1", "e0:3:1E1:1E1", "e0:5:1E+01:1E+01",
            "e0:4:13E0:13E0", "e0:6:1E+001:1E+001", "e0:6:125E-1:125E-1",
            "e0:6:1E+001:1E+001", "e0:7:1250E-:250E-2", "e0:6:1E+001:1E+001",
            "e0:8:12500E:500E-3", "e0:6:1E+001:1E+001", "e0:102:125000:00E-96",
            "e0:6:1E+001:1E+001", "e0:103:125000:00E-97", "e0:6:1E+001:1E+001",
            "e0:104:125000:00E-98", "e0:6:1E+001:1E+001", "e0:105:125000:00E-99",
            "e0:6:1E+001:1E+001", "e0:130:125000:0E-123", "e0:6:1E+001:1E+001",
            "e0:245:125000:0E-238",
        ].map(|text| CellValue::Text(text.into())));
    }

    #[test]
    fn vba_scientific_format_grouping_native_probe() {
        let values = compare_native_probe(
            "IBIS_VBA_SCIENTIFIC_GROUPS",
            r###"Sub ProbeGrouped()
    Dim p As Variant, n As Integer, result As String
    On Error Resume Next
    For Each p In Array("#,##0.00E+00", "0,000E-0", "0,,0.0E+0", ".00E+00", "#.##E+00", "0,.00E+00", "00.00E+00", "000.00E+00", "#,##0.00E+00%", "0.00E+00")
        n = n + 1
        Err.Clear
        result = ""
        result = Format$(12345.6789, p)
        Cells(n, 1).Value2 = "v" & CStr(Err.Number) & ":" & result
    Next
End Sub"###,
            "ProbeGrouped",
            None,
            |sheet| std::array::from_fn::<_, 10, _>(|i| sheet.cell(i as u32, 0).unwrap().value.clone()),
        );
        assert_eq!(values, [
            "1,234.57E+01", "1,235E1", "12.3E+3", ".12E+05", "1.23E+04",
            "1.23E+01", "12.35E+03", "123.46E+02", "1,234.57E+03%", "1.23E+04",
        ].map(|text| CellValue::Text(format!("v0:{text}"))));
    }

    #[test]
    fn vba_numeric_picture_separators_match_excel() {
        let values = compare_native_probe(
            "IBIS_VBA_PICTURE_SEPARATORS",
            r###"Sub ProbeSeparators()
    Dim p As Variant, n As Integer, result As String
    On Error Resume Next
    For Each p In Array("0..00", "0.0.0", "0.00.", "0.0,0", "0.00,", "0.,00", "#,##0,.00", "0,,.00", "0,,0.00", "0.##,##", "0.00%%", "0.0E+0E+0", "0.0E+0.0", ".##.##", "0\.0.0", "0.0\.0")
        n = n + 1
        result = ""
        Err.Clear
        result = Format$(1234.56789, p)
        Cells(n, 1).Value2 = "v" & CStr(Err.Number) & ":" & result
    Next
End Sub"###,
            "ProbeSeparators",
            None,
            |sheet| std::array::from_fn::<_, 16, _>(|i| sheet.cell(i as u32, 0).unwrap().value.clone()),
        );
        assert_eq!(values, [
            "1234..57", "1234.5.7", "1234.57.", "1234.57", "1234.57", "1234.57",
            "1.23", "0.00", "1,234.57", "1234.5679", "12345678.90%%", "1.2E+3E+3",
            "1.2E+3.3", "1234.56.79", "123.4.6", "1234.5.7",
        ].map(|text| CellValue::Text(format!("v0:{text}"))));
    }

    #[test]
    fn vba_hijri_named_date_pictures_native_probe() {
        let source = r#"Sub CheckDates()
    Dim previous As Integer, sample As Date, masks As Variant, i As Integer
    previous = Calendar
    On Error GoTo Restore
    Calendar = vbCalHijri
    sample = DateSerial(1445, 7, 9) + TimeSerial(16, 5, 6)
    masks = Array("General Date", "Short Date", "Medium Date", "Long Date", "dddd", "yyyy/mm/dd", "dd mmm yyyy", "dd mmmm yyyy")
    For i = 0 To UBound(masks)
        Cells(i + 1, 1).Value2 = "[" & Format$(sample, masks(i)) & "]"
    Next
Restore:
    Range("A9").Value2 = Err.Number
    Calendar = previous
End Sub"#;
        let result = compare_native_probe("IBIS_VBA_HIJRI_NAMED", source, "CheckDates", None,
            |sheet| std::array::from_fn::<_, 9, _>(|i| sheet.cell(i as u32, 0)
                .map_or(CellValue::Empty, |cell| cell.value.clone())));
        assert_eq!(result[8], CellValue::Number(0.));
        let [windows, mac] = compare_saved_profiles::<9>(source, "CheckDates", "IBIS_VBA_HIJRI_NAMED");
        assert_eq!(windows[2], CellValue::Text("[45-07-09]".into()));
        assert_eq!(windows[3], CellValue::Text("[1445年7月9日]".into()));
        assert_eq!(mac[2], CellValue::Text("[09-رجب-45]".into()));
        assert_eq!(mac[3], CellValue::Text("[1445年7月9日 金曜日]".into()));
        assert_eq!(windows[8], CellValue::Number(0.));
        assert_eq!(mac[8], CellValue::Number(0.));
    }

    #[test]
    fn vba_compound_defined_name_range_native_probe() {
        let source = r#"Sub CheckNames()
    Dim addr As Variant, r As Range, i As Integer, j As Integer, host As Object
    ThisWorkbook.Names.Add Name:="WorkBlock", RefersTo:="=Sheet1!$C$3:$E$5"
    ThisWorkbook.Names.Add Name:="BottomCell", RefersTo:="=Sheet1!$D$7"
    ThisWorkbook.Names.Add Name:="TwoAreas", RefersTo:="=Sheet1!$B$3,Sheet1!$F$8"
    addr = Array("WorkBlock", "WorkBlock:BottomCell", "A1:WorkBlock", "WorkBlock:F6", "D4:F7 WorkBlock", _
        "WorkBlock A1", "WorkBlock,BottomCell", "A1:MissingName", "WorkBlock D4:F7,E9", "D4:F7 WorkBlock C5:F8", _
        "TwoAreas:BottomCell", "TwoAreas:WorkBlock", "TwoAreas A1:D5", "TwoAreas A1:G9", "A1:TwoAreas")
    On Error Resume Next
    For j = 0 To 1
        If j = 0 Then
            Set host = ActiveSheet
        Else
            Set host = ActiveSheet.Range("B2:C3")
        End If
        For i = 0 To UBound(addr)
            Set r = Nothing
            Err.Clear
            Set r = host.Range(addr(i))
            If r Is Nothing Then
                Cells(i + 1, j + 1).Value2 = "e" & Err.Number
            Else
                Cells(i + 1, j + 1).Value2 = r.Address
            End If
        Next
        Set r = Nothing
        Err.Clear
        Set r = host.Range(Cell1:="WorkBlock", Cell2:="BottomCell")
        If r Is Nothing Then
            Cells(16, j + 1).Value2 = "e" & Err.Number
        Else
            Cells(16, j + 1).Value2 = r.Address
        End If
        Set r = Nothing
        Err.Clear
        Set r = host.Range("TwoAreas", "D4")
        If r Is Nothing Then
            Cells(17, j + 1).Value2 = "e" & Err.Number
        Else
            Cells(17, j + 1).Value2 = r.Address
        End If
    Next
End Sub"#;
        let values = compare_native_probe("IBIS_VBA_NAMED_COMPOUND", source, "CheckNames", None,
            |sheet| std::array::from_fn::<_, 34, _>(|i| sheet.cell((i % 17) as u32,
                (i / 17) as u32).unwrap().value.clone()));
        assert_eq!(values, [
            "$C$3:$E$5", "$C$3:$E$7", "$A$1:$E$5", "$C$3:$F$6",
            "$D$4:$E$5", "e1004", "$C$3:$E$5,$D$7", "e1004",
            "$D$4:$E$5,$E$9", "$D$5:$E$5", "$B$3:$F$8", "$B$3:$F$8",
            "$B$3", "$B$3,$F$8", "$A$1:$F$8", "$C$3:$E$7",
            "e1004", "$D$4:$F$6", "$D$4:$F$8", "$B$2:$F$6",
            "$D$4:$G$7", "$E$5:$F$6", "e1004", "$D$4:$F$6,$E$8",
            "e1004", "$E$5:$F$6,$F$10", "$E$6:$F$6", "$C$4:$G$9",
            "$C$4:$G$9", "$C$4", "$C$4,$G$9", "$B$2:$G$9",
            "$D$4:$F$8", "e1004",
        ].map(|s| CellValue::Text(s.into())));
    }

    #[test]
    fn vba_declared_worksheet_function_results_handle_assignment_faults() {
        let source = r#"Sub ProbeTypedCalls()
    Dim y As Double, fault As Long
    On Error Resume Next
    y = 7
    y = Application.WorksheetFunction.Sum(1) / CDbl(0)
    fault = Err.Number
    Cells(1, 1) = "e" & fault & ":" & CStr(y = 7)
    Err.Clear
    y = 7
    y = Application.Sum(1) / CDbl(0)
    fault = Err.Number
    Cells(2, 1) = "e" & fault & ":" & CStr(y = 7)
    Err.Clear
    y = 7
    With Application.WorksheetFunction
        y = .Average(6, 4) / CDbl(0)
    End With
    fault = Err.Number
    Cells(3, 1) = "e" & fault & ":" & CStr(y = 7)
End Sub"#;
        let values = compare_native_probe("IBIS_VBA_TYPED_CALL", source, "ProbeTypedCalls", None, |sheet|
            std::array::from_fn::<_, 3, _>(|i| sheet.cell(i as u32, 0).unwrap().value.clone()));
        assert_eq!(values[0], CellValue::Text("e11:False".into()));
        assert_eq!(values[1], CellValue::Text("e11:True".into()));
        assert_eq!(values[2], values[0]);
    }

    #[test]
    fn vba_numeric_format_precision_boundaries_match_excel() {
        let source = r#"Sub ProbePrecision()
    Dim places As Variant, row As Long, result As String, fault As Long, mask As String
    For Each places In Array(15, 28, 31, 32, 64, 95, 99, 100, 126, 127, 128, 129, 200, 254, 255, 256, 257)
        mask = "0." & String$(places, "0")
        On Error Resume Next
        Err.Clear
        result = Format$(CCur(12.5), mask)
        fault = Err.Number
        On Error GoTo 0
        row = row + 1
        Cells(row, 1) = "e" & fault & ":" & Len(result) & ":" & Left$(result, 7) & ":" & Right$(result, 2)
        result = ""
    Next
End Sub"#;
        let actual = compare_native_probe("IBIS_VBA_NUMERIC_PRECISION", source, "ProbePrecision", None, |sheet|
            std::array::from_fn::<_, 17, _>(|i| sheet.cell(i as u32, 0).unwrap().value.clone()));
        assert_eq!(actual[0], CellValue::Text("e0:18:12.5000:00".into()));
    }

    #[test]
    fn vba_long_format_picture_boundaries_native_probe() {
        let source = r###"Sub CheckMasks()
    Dim mark As String, rendered As String, masks As Variant, i As Integer, unit As Long
    mark = ChrW(&HD83D) & ChrW(&HDE03)
    masks = Array(String$(254, "@"), String$(255, "@"), String$(256, "@"), String$(257, "@"), String$(258, "@"), String$(510, "@"), _
        String$(250, "@") & mark & "##", String$(253, "@") & mark & "X", String$(254, "@") & mark & "X", _
        String$(255, "@") & mark & "X", String$(256, "@") & mark & "X", String$(257, "@") & mark & "X", _
        String$(511, "@"), String$(512, "@"), String$(513, "@"), String$(254, "@") & "X", _
        String$(255, "@") & "X", String$(256, "@") & "X", "X" & String$(257, "@"), _
        String$(253, "@") & "XYZ123", String$(254, "@") & "XYZ123", _
        "!" & String$(256, "@"), String$(257, "&"), String$(256, "@") & "!", String$(511, "&") & "@")
    For i = 0 To UBound(masks)
        On Error Resume Next
        Err.Clear
        rendered = Format$("A", masks(i))
        unit = Err.Number
        If Len(rendered) > 0 Then
            Cells(i + 1, 1).Value2 = "e" & unit & ":" & Len(rendered) & ":" & AscW(Right$(rendered, 1)) & ":" & InStr(rendered, "A")
        Else
            Cells(i + 1, 1).Value2 = "e" & unit & ":0"
        End If
        rendered = ""
    Next
End Sub"###;
        let results = compare_native_probe("IBIS_VBA_FORMAT_LENGTH", source, "CheckMasks", None,
            |sheet| std::array::from_fn::<_, 25, _>(|i| sheet.cell(i as u32, 0).unwrap().value.clone()));
        assert_eq!(results, [
            "e0:254:65:254", "e0:255:65:255", "e0:256:32:1", "e0:257:32:1",
            "e0:258:32:2", "e0:510:32:254", "e0:254:35:250", "e0:256:88:253",
            "e0:257:88:254", "e5:0", "e5:0", "e5:0",
            "e0:511:32:255", "e0:512:32:1", "e0:513:32:1", "e0:255:88:254",
            "e5:0", "e5:0", "e0:258:32:2", "e0:259:51:253",
            "e0:260:51:254", "e0:256:32:0", "e0:1:65:1", "e0:256:32:0",
            "e0:2:32:1",
        ].map(|s| CellValue::Text(s.into())));
    }

    #[test]
    fn vba_saved_office_enum_bindings_apply_on_open_without_browsing() {
        let source = r#"Option Explicit
Public Const Setting As Long = Office.MsoAutomationSecurity.msoAutomationSecurityByUI
Sub Auto_Open()
    Dim state As Office.MsoTriState
    state = msoTriStateMixed
    Cells(1, 1).Value2 = state
    Cells(2, 1).Value2 = VarType(state)
    Cells(3, 1).Value2 = Setting
    Cells(4, 1).Value2 = Office.msoTrue
    Cells(5, 1).Value2 = MsoTriState.msoCTrue
End Sub"#;
        let dir = tempfile::tempdir().unwrap();
        let path = dir.path().join("OfficeEnums.xlsm");
        let blank = open(blank_file(Kind::Workbook).unwrap()).unwrap();
        save_new_project_copy(&blank.source, &blank.presentation, source, &path).unwrap();
        if let Some(destination) = std::env::var_os("IBIS_VBA_OFFICE_ENUM_PROBE_PATH") {
            let native = source.replace("End Sub", "ThisWorkbook.Save\nEnd Sub");
            save_new_project_copy(&blank.source, &blank.presentation, &native, Path::new(&destination)).unwrap();
        }
        let book = open(std::fs::read(path).unwrap()).unwrap();
        let mut events = super::super::saved_workbook_events(&book.source).unwrap();
        let mut document = Document::new(book.presentation);
        let id = document.presentation().slides[0].id;
        events.run_open(&mut document, id).unwrap();
        let read = |sheet: &ibis_doc_model::Sheet| std::array::from_fn::<_, 5, _>(|i|
            sheet.cell(i as u32, 0).unwrap().value.clone());
        let result = read(sheet_of_slide(&document.presentation().slides[0]).unwrap());
        assert_eq!(result, [-2., 3., 2., -1., 1.].map(CellValue::Number));
        if let Some(path) = std::env::var_os("IBIS_VBA_OFFICE_ENUM_EXCEL_RESULT") {
            let native = open(std::fs::read(path).unwrap()).unwrap();
            assert_eq!(read(sheet_of_slide(&native.presentation.slides[0]).unwrap()), result);
        }
    }

    #[test]
    fn vba_medium_dates_compare_all_months_in_excel_locales() {
        let source = r#"Sub Months()
    Dim m As Long, d As Date
    For m = 1 To 12
        d = DateSerial(2024, m, 9)
        Cells(m, 1).Value2 = "[" & Format$(d, "Medium Date") & "]"
        Cells(m, 2).Value2 = "[" & Format$(d, "Long Date") & "]"
    Next
End Sub"#;
        let values = compare_native_probe("IBIS_VBA_REGIONAL_MONTHS", source, "Months", None, |sheet|
            std::array::from_fn::<_, 12, _>(|i| sheet.cell(i as u32, 0).unwrap().value.clone()));
        assert!(values.windows(2).all(|pair| pair[0] != pair[1]));
        struct MacLocale(&'static str);
        impl ibis_vba::Host for MacLocale {
            fn comparison_locale(&self) -> Option<&str> { Some(self.0) }
            fn windows_format_conventions(&self) -> bool { false }
        }

        let program = ibis_vba::parse_module(r#"Sub Months()
    Dim m As Long, d As Date
    For m = 1 To 12
        d = DateSerial(2024, m, 9)
        Debug.Print "[" & Format$(d, "Medium Date") & "]"
        Debug.Print "[" & Format$(d, "Long Date") & "]"
    Next
End Sub"#).unwrap();
        for (locale, names) in [
            ("en-US", "Jan Feb Mar Apr May Jun Jul Aug Sep Oct Nov Dec"),
            ("de-DE", "Jan Feb Mär Apr Mai Jun Jul Aug Sep Okt Nov Dez"),
            ("fr-FR", "janv févr mars avr mai juin juil août sept oct nov déc"),
            ("pt-BR", "jan fev mar abr mai jun jul ago set out nov dez"),
        ] {
            let actual = program.load().unwrap().invoke_with_host("Months", &[], &mut MacLocale(locale))
                .unwrap().immediate_output;
            let expected: Vec<_> = names.split_whitespace().map(|month| format!("[09-{month}-24]")).collect();
            assert_eq!(actual.len(), 24, "{locale}");
            assert_eq!(actual.iter().step_by(2).collect::<Vec<_>>(), expected.iter().collect::<Vec<_>>(), "{locale}");
            if let Some(folder) = std::env::var_os("IBIS_VBA_MAC_MONTHS_DIR") {
                let file = Path::new(&folder).join(format!("Months{}.xlsm", locale.replace('-', "_")));
                let native = open(std::fs::read(file).unwrap()).unwrap();
                let sheet = sheet_of_slide(&native.presentation.slides[0]).unwrap();
                for (i, value) in actual.iter().enumerate() {
                    let (row, column) = (i as u32 / 2, i as u32 % 2);
                    assert_eq!(
                        sheet.cell(row, column).unwrap().value,
                        CellValue::Text(value.clone()),
                        "{locale} row {} column {}", row + 1, column + 1,
                    );
                }
            }
        }
    }

    #[test]
    fn vba_cell_characters_native_probe() {
        let source = r#"Public Sub CheckCharacters()
    Dim r As Range, part As Characters, i As Long, pos As Variant, result As Variant
    Set r = Range("B1")
    r.Value2 = "abcde"
    On Error Resume Next
    For Each pos In Array(-1, 0, 1, 2, 2.5, 3, 5, 6, 7)
        i = i + 1
        Err.Clear
        Set part = Nothing
        Set part = r.Characters(pos, 2)
        Cells(i, 1).Value2 = "E" & Err.Number
        Cells(i, 1).Value2 = CStr(pos) & "|" & part.Text & "|" & part.Count & "|" & part.Parent.Address
    Next
    Set part = r.Characters(2, 2)
    result = part.Insert("Q")
    Cells(10, 1).Value2 = TypeName(result) & "|" & CStr(result) & "|" & r.Value2
    Err.Clear
    result = r.Characters(1, 1).Delete
    Cells(11, 1).Value2 = TypeName(result) & "|" & Err.Number & "|" & r.Value2
    Cells(12, 1).Value2 = "Count=" & r.Characters.Count
    i = 12
    For Each pos In Array(-2, -1, 0, 1, 4)
        i = i + 1
        Err.Clear
        Set part = Nothing
        Set part = r.Characters(2, pos)
        Cells(i, 1).Value2 = "E" & Err.Number
        Cells(i, 1).Value2 = CStr(pos) & "|" & part.Text & "|" & part.Count
    Next
    Cells(18, 1).Value2 = "End=" & r.Characters(2).Count
    Cells(19, 1).Value2 = "Length=" & r.Characters(Length:=2).Count
End Sub"#;
        let cells = compare_native_probe("IBIS_VBA_RICH_CELL", source, "CheckCharacters", None,
            |sheet| std::array::from_fn::<_, 19, _>(|i| sheet.cell(i as u32, 0).unwrap().value.clone()));
        assert_eq!(cells, [
            "-1|ab|-1|$B$1", "0|ab|0|$B$1", "1|ab|1|$B$1", "2|bc|2|$B$1",
            "2.5|bc|2|$B$1", "3|cd|3|$B$1", "5|e|5|$B$1", "6||5|$B$1", "7||5|$B$1",
            "String|Q|aQde", "Null|0|Qde", "Count=3", "-2|de|3", "-1|de|3",
            "0||3", "1|d|2", "4|de|2", "End=3", "Length=-1",
        ].map(|s| CellValue::Text(s.into())));
    }

    #[test]
    fn vba_format_clock_context_native_probe() {
        let source = r#"Public Sub CheckPictures()
    Dim sample As Date, mask As Variant, i As Long, rendered As String
    sample = DateSerial(2024, 1, 9) + TimeSerial(16, 5, 6)
    On Error Resume Next
    For Each mask In Array("yyyy/mm/dd hh:mm:ss", "yyyy\/mm\/dd hh\:nn\:ss", "h:mm AMPM", "hh:mm AM/PM", "hh:mm am/pm", "h:mm A/P", "h:mm a/p", "h:mm Am/Pm", "h-mm", "h mm", "h.mm", "h""h""mm", "h:mm:ss mm", "hhmmss", "yyyy-mm-dd""T""hh:nn:ss", "d mmm yyyy", "yyyy mmmmm", "ww w q y", "h:mm:ss ttttt", "hh/nn/ss", "d"" ""mmmm", "hh:mm AMPM AM/PM", "hh:mm:ss ampm", "hh:mm:ss a/P")
        i = i + 1
        rendered = ""
        Err.Clear
        rendered = Format$(sample, mask)
        Cells(i, 1).Value2 = "[" & rendered & "]|" & CStr(Err.Number)
    Next
    For Each mask In Array("h/mm", "h mm mm", "h:mm AM/PM AM/PM", "h:mm A/P A/P A/P", "AMPM h:mm", "AMPM h:mm AMPM", "hh:mm:ss AM/PM h:mm:ss AM/PM", "h:mm aM/Pm", "h:mm A/p", "h:mm a/P", "h:mm Am/pM", "ddd dddd", "mmm mmmm", "mmmmmm", "h:nn:ss mm", "h:mm mm", "h-m-s", "h:m mmm", "h:m m", "hh:mm AMPM ttttt", "h:mm AM/PM AMPM", "yyyy/mm/dd hh:mm:ss AM/PM", "dddddd", "ddddd")
        i = i + 1
        rendered = ""
        Err.Clear
        rendered = Format$(sample, mask)
        Cells(i, 1).Value2 = "[" & rendered & "]|" & CStr(Err.Number)
    Next
    For Each mask In Array("h h AM/PM", "h AM/PM h", "AM/PM h h", "h AM/PM h AM/PM", "h A/P h A/P h A/P", "h A/P A/P A/P", "hh A/P A/P A/P", "hh A/P A/P A/P A/P", "h A/P A/P A/P A/P", "h A/P A/P A/P A/P A/P", "hh AMPM AMPM AMPM", "AM/PM h AM/PM", "h h h AMPM", "h:mm AM/PM h:mm", "AM/PM h:mm AM/PM hh:mm", "h:mm AM/PM h:mm AM/PM h:mm", "h A/P A/P h", "h h A/P A/P", "hh hh AMPM AMPM", "hh h A/P A/P A/P", "h h h", "h:mm H:MM", "hh:mm A/P hh:mm A/P", "hh:mm aM/pM")
        i = i + 1
        rendered = ""
        Err.Clear
        rendered = Format$(sample, mask)
        Cells(i, 1).Value2 = "[" & rendered & "]|" & CStr(Err.Number)
    Next
End Sub"#;
        let values = compare_native_probe("IBIS_VBA_CLOCK_CONTEXT", source, "CheckPictures", None,
            |sheet| std::array::from_fn::<_, 72, _>(|i| sheet.cell(i as u32, 0).unwrap().value.clone()));
        assert!(values.iter().all(|v| matches!(v, CellValue::Text(_))));
        let [win, mac] = compare_saved_profiles::<72>(source, "CheckPictures", "IBIS_VBA_CLOCK_CONTEXT");
        // A1:A72 from the same procedure saved by both Excel editions.
        let captures = include_str!("../../../ibis-vba/tests/fixtures/format_clock_context.tsv");
        let rows = captures.lines().skip(1);
        assert_eq!(rows.clone().count(), win.len());
        for (i, row) in rows.enumerate() {
            let (windows, macos) = row.split_once('\t').unwrap();
            assert_eq!(win[i], CellValue::Text(windows.into()), "Windows A{}", i + 1);
            assert_eq!(mac[i], CellValue::Text(macos.into()), "Mac A{}", i + 1);
        }
        for profile in [&win, &mac] {
            for (row, expected) in [
                (8, "4:05 PM"), (9, "16-05"), (12, "16h05"), (16, "9 Jan 2024"),
                (24, "04:05:06 p"), (25, "16/05"), (36, "Tue Tuesday"),
                (49, "16 4 PM"), (52, "4 PM 16 PM"), (55, "火曜日 P P P"),
                (72, "04:05 pm"),
            ] {
                assert_eq!(profile[row - 1], CellValue::Text(format!("[{expected}]|0")), "A{row}");
            }
        }
    }

    #[test]
    fn vba_format_date_styles_native_probe() {
        let source = r#"
Public Sub ProbeDateStyles()
    Dim sample As Date
    sample = #1/9/2024 4:05:06 PM#
    Range("A1").Value2 = "[" & Format$(sample, "Medium Date") & "]"
    Range("A2").Value2 = "[" & Format$(sample, "Medium Time") & "]"
    Range("A3").Value2 = "[" & Format$(sample, "Short Date") & "]"
    Range("A4").Value2 = "[" & Format$(sample, "Long Date") & "]"
    Range("A5").Value2 = "[" & Format$(sample, "General Date") & "]"
    Range("A6").Value2 = "[" & Format$(sample, "Short Time") & "]"
    Range("A7").Value2 = "[" & Format$(sample, "Long Time") & "]"
End Sub
"#;
        let read = |sheet: &ibis_doc_model::Sheet| {
            std::array::from_fn::<_, 7, _>(|row| sheet.cell(row as u32, 0).unwrap().value.clone())
        };
        let values = compare_native_probe(
            "IBIS_VBA_FORMAT_DATE_STYLES",
            source,
            "ProbeDateStyles",
            None,
            read,
        );
        assert!(values.iter().all(|value| matches!(value, CellValue::Text(_))));
        let [windows, mac] = compare_saved_profiles::<7>(
            source, "ProbeDateStyles", "IBIS_VBA_FORMAT_DATE_STYLES",
        );
        assert_eq!(windows[3], CellValue::Text("[2024年1月9日]".into()));
        assert_eq!(mac[3], CellValue::Text("[2024年1月9日 火曜日]".into()));
    }

    #[test]
    fn vba_range_chart_native_probe() {
        use std::path::Path;

        use ibis_doc_model::sheet_calc::sheet_of_slide;

        let source = include_str!(
            "../../../ibis-vba/tests/fixtures/workbook_object_model_parity.bas"
        );
        let (_, source) = source.split_once('\n').unwrap();
        let startup = format!(
            "{source}\nPublic Sub Auto_Open()\n    ProbeWorkbookObjectModel\n"
        );
        let blank = open(blank_file(Kind::Workbook).unwrap()).unwrap();
        let temporary = tempfile::tempdir().unwrap();
        let path = temporary.path().join("WorkbookObjectModelParity.xlsm");
        let save = |path: &Path, save_statement: &str| {
            crate::vba_inspector::save_new_project_copy(
                &blank.source,
                &blank.presentation,
                &format!("{startup}{save_statement}End Sub\n"),
                path,
            )
            .unwrap();
        };
        save(&path, "");
        if let Some(path) = std::env::var_os("IBIS_VBA_OBJECT_MODEL_PROBE_PATH") {
            save(Path::new(&path), "    ThisWorkbook.Save\n");
        }

        let workbook = open(std::fs::read(path).unwrap()).unwrap();
        let mut events = crate::vba_inspector::saved_workbook_events(&workbook.source).unwrap();
        events.runtime.set_workbook_source(Some(std::sync::Arc::new(workbook.source)));
        let mut document = Document::new(workbook.presentation);
        let worksheet = document.presentation().slides[0].id;
        events.run_open(&mut document, worksheet).unwrap();
        let read = |document: &Document| {
            let sheet = sheet_of_slide(&document.presentation().slides[0]).unwrap();
            std::array::from_fn::<_, 10, _>(|row| sheet.cell(row as u32, 7).unwrap().value.clone())
        };
        let rust = read(&document);
        assert_eq!(
            rust,
            [
                CellValue::Text("Complete".into()),
                CellValue::Number(1.),
                CellValue::Number(15.),
                CellValue::Number(6.),
                CellValue::Number(1004.),
                CellValue::Text("ParityGlobal".into()),
                CellValue::Text("ref:=42".into()),
                CellValue::Bool(true),
                CellValue::Number(-4133.),
                CellValue::Number(2.5),
            ]
        );
        if let Some(path) = std::env::var_os("IBIS_VBA_OBJECT_MODEL_EXCEL_RESULT") {
            let workbook = open(std::fs::read(path).unwrap()).unwrap();
            assert_eq!(read(&Document::new(workbook.presentation)), rust);
        }
    }

    #[test]
    fn vba_chart_api_native_probe() {
        use std::path::Path;

        let source = include_str!("../../../ibis-vba/tests/fixtures/workbook_chart_api_parity.bas")
            .split_once('\n').unwrap().1;
        let startup = format!("{source}\nPublic Sub Auto_Open()\n    ProbeWorkbookChartApi\n");
        let blank = open(blank_file(Kind::Workbook).unwrap()).unwrap();
        let temporary = tempfile::tempdir().unwrap();
        let path = temporary.path().join("WorkbookChartApiParityV2.xlsm");
        let save = |path: &Path, save_statement: &str| {
            save_new_project_copy(
                &blank.source,
                &blank.presentation,
                &format!("{startup}{save_statement}End Sub\n"),
                path,
            ).unwrap();
        };
        save(&path, "");
        if let Some(path) = std::env::var_os("IBIS_VBA_CHART_API_V2_PROBE_PATH") {
            save(Path::new(&path), "    ThisWorkbook.Save\n");
        }

        let workbook = open(std::fs::read(path).unwrap()).unwrap();
        let mut events = crate::vba_inspector::saved_workbook_events(&workbook.source).unwrap();
        events.runtime.set_workbook_source(Some(std::sync::Arc::new(workbook.source)));
        let mut document = Document::new(workbook.presentation);
        let worksheet = document.presentation().slides[0].id;
        events.run_open(&mut document, worksheet).unwrap();
        let read = |document: &Document| {
            let sheet = ibis_doc_model::sheet_calc::sheet_of_slide(&document.presentation().slides[0]).unwrap();
            std::array::from_fn::<_, 27, _>(|row| sheet.cell(row as u32, 7).unwrap().value.clone())
        };
        let rust = read(&document);
        assert_eq!(rust, [
            CellValue::Text("Complete".into()),
            CellValue::Bool(true),
            CellValue::Bool(true),
            CellValue::Bool(true),
            CellValue::Text("Arial".into()),
            CellValue::Number(13.),
            CellValue::Bool(true),
            CellValue::Bool(false),
            CellValue::Bool(true),
            CellValue::Bool(true),
            CellValue::Text("Parity check".into()),
            CellValue::Bool(false),
            CellValue::Bool(true),
            CellValue::Bool(false),
            CellValue::Bool(false),
            CellValue::Bool(true),
            CellValue::Bool(true),
            CellValue::Bool(false),
            CellValue::Number(2.),
            CellValue::Number(1.),
            CellValue::Number(3.),
            CellValue::Text("Jan".into()),
            CellValue::Number(5.),
            CellValue::Number(9.),
            CellValue::Number(-4142.),
            CellValue::Text("Jan|Feb|Mar".into()),
            CellValue::Text("JanFebMar".into()),
        ]);
        if let Some(path) = std::env::var_os("IBIS_VBA_CHART_API_V2_EXCEL_RESULT") {
            let workbook = open(std::fs::read(path).unwrap()).unwrap();
            assert_eq!(read(&Document::new(workbook.presentation)), rust);
        }
    }

    #[test]
    fn vba_japanese_date_pictures_native_probe() {
        let source =
            include_str!("../../../ibis-vba/tests/fixtures/japanese_date_picture_parity.bas");
        let (_, source) = source.split_once('\n').unwrap();
        let startup = format!("{source}\nPublic Sub Auto_Open()\n    WriteJapaneseDatePictures\n");
        let blank = open(blank_file(Kind::Workbook).unwrap()).unwrap();
        let directory = tempfile::tempdir().unwrap();
        let path = directory.path().join("JapaneseDatePictures.xlsm");
        save_new_project_copy(
            &blank.source,
            &blank.presentation,
            &format!("{startup}End Sub\n"),
            &path,
        )
        .unwrap();
        if let Some(path) = std::env::var_os("IBIS_VBA_JAPANESE_PICTURES_PROBE_PATH") {
            save_new_project_copy(
                &blank.source,
                &blank.presentation,
                &format!("{startup}    ThisWorkbook.Save\nEnd Sub\n"),
                Path::new(&path),
            )
            .unwrap();
        }

        let book = open(std::fs::read(path).unwrap()).unwrap();
        let mut events = super::super::saved_workbook_events(&book.source).unwrap();
        events
            .runtime
            .set_regional_test_profile("ja-JP", cfg!(windows));
        let mut document = Document::new(book.presentation);
        let worksheet = document.presentation().slides[0].id;
        events.run_open(&mut document, worksheet).unwrap();
        let read = |model: &ibis_doc_model::Sheet| {
            std::array::from_fn::<_, 7, _>(|row| model.cell(row as u32, 0).unwrap().value.clone())
        };
        let rust = read(sheet_of_slide(&document.presentation().slides[0]).unwrap());
        assert_eq!(
            rust,
            [
                "平成31|令和01",
                "S64|H1",
                if cfg!(windows) { "大15|昭1" } else { "㍽15|㍼1" },
                "明治45|大正1",
                "日 日曜日 4月|R4 (2022)",
                "g e a o",
                "Sun Sunday Apr April",
            ]
            .map(|text| CellValue::Text(text.into()))
        );
        if let Some(path) = std::env::var_os("IBIS_VBA_JAPANESE_PICTURES_EXCEL_RESULT") {
            let native = open(std::fs::read(path).unwrap()).unwrap();
            assert_eq!(
                read(sheet_of_slide(&native.presentation.slides[0]).unwrap()),
                rust
            );
        }
    }

    #[test]
    fn vba_format_picture_native_probe() {
        let blank = open(blank_file(Kind::Workbook).unwrap()).unwrap();
        if let Some(path) = std::env::var_os("IBIS_VBA_FORMAT_PROBE_PATH") {
            let (_, body) = FORMAT_PROBE.split_once('\n').unwrap();
            let source =
                format!("{body}\nPublic Sub Auto_Open()\n    ProbeFormatPictures\nEnd Sub\n");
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

    fn prepare_probe(path: &Path, source: &str, document_candidates: bool) {
        let scratch = open(blank_file(Kind::Workbook).unwrap()).unwrap();
        if !document_candidates {
            save_new_project_copy(&scratch.source, &scratch.presentation, source, path).unwrap();
            return;
        }
        let temporary = tempfile::tempdir().unwrap();
        let empty = temporary.path().join("MacroProject.xlsm");
        save_new_project_copy(&scratch.source, &scratch.presentation, source, &empty).unwrap();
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
        prepare_probe(&path, PROBE, true);
        if let Some(path) = std::env::var_os("IBIS_VBA_RUN_AUTO_MACROS_PROBE_PATH") {
            prepare_probe(Path::new(&path), PROBE, true);
        }
        if let Some(path) = std::env::var_os("IBIS_VBA_AUTO_MACRO_DISCOVERY_PROBE_PATH") {
            let blank = open(blank_file(Kind::Workbook).unwrap()).unwrap();
            let code = PROBE.replace("    ProbeRunAutoMacros\n", "    ProbeAutoMacroDiscovery\n");
            save_new_project_copy(&blank.source, &blank.presentation, &code, Path::new(&path))
                .unwrap();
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
            [1., 0., 0., 0., 0., 1004.].map(CellValue::Number)
        );
        if let Some(path) = std::env::var_os("IBIS_VBA_RUN_AUTO_MACROS_EXCEL_RESULT") {
            let native = open(std::fs::read(path).unwrap()).unwrap();
            let native = read(sheet_of_slide(&native.presentation.slides[0]).unwrap());
            assert_eq!(native, read(model));
        }
    }

    #[test]
    fn vba_clear_comments_native_probe() {
        let source = r#"
Option Explicit

Public Sub Auto_Open()
    Dim thread As CommentThreaded
    Range("A1").AddComment "legacy"
    Set thread = Range("A2").AddCommentThreaded("thread")
    Range("B1").Value2 = Not Range("A1").Comment Is Nothing
    Range("B2").Value2 = Not Range("A2").CommentThreaded Is Nothing
    Range("A1,A2").ClearComments
    Range("B3").Value2 = Range("A1").Comment Is Nothing
    Range("B4").Value2 = Range("A2").CommentThreaded Is Nothing
End Sub
"#;
        if let Some(path) = std::env::var_os("IBIS_VBA_CLEAR_COMMENTS_PROBE_PATH") {
            prepare_probe(Path::new(&path), source, false);
        }
        if let Some(path) = std::env::var_os("IBIS_VBA_CLEAR_COMMENTS_EXCEL_RESULT") {
            let workbook = open(std::fs::read(path).unwrap()).unwrap();
            let sheet = sheet_of_slide(&workbook.presentation.slides[0]).unwrap();
            let observed: [CellValue; 4] =
                std::array::from_fn(|row| sheet.cell(row as u32, 1).unwrap().value.clone());
            assert_eq!(observed, [true; 4].map(CellValue::Bool));
        }
    }

    #[test]
    fn vba_find_inherited_formula_scope_native_probe() {
        let actual = compare_native_probe("IBIS_VBA_FIND_SCOPE", r#"Sub Probe()
    Range("A1").Formula = "=2+3"
    Range("D1").Value2 = Range("A1").Find(What:="2+3", LookIn:=xlValues, LookAt:=xlPart) Is Nothing
    Capture 5
    Range("B1").Replace What:="absent", Replacement:="text"
    Capture 2
    Range("D3").Value2 = Range("A1").Find(What:="2+3", LookIn:=xlFormulas) Is Nothing
    Capture 4
End Sub
Sub Capture(ByVal row As Long)
    Cells(row, 4).Value2 = Range("A1").Find("2+3") Is Nothing
End Sub"#, "Probe", None, |sheet| std::array::from_fn::<_, 5, _>(|row| {
            sheet.cell(row as u32, 3).unwrap().value.clone()
        }));
        assert_eq!(actual, [true, false, false, false, true].map(CellValue::Bool));
    }

    #[test]
    fn vba_find_replace_options_native_probe() {
        let source = r#"
Public Sub ProbeSharedFindReplace()
    Range("B2").Value2 = "anchor"
    Range("C2").Value2 = "needle suffix"
    Range("B3").Value2 = "needle suffix"
    Range("C3").Value2 = "needle"
    Dim hit As Range
    Set hit = Range("B2:C3").Find("needle", After:=Range("B2"), LookIn:=xlValues, LookAt:=xlWhole, SearchOrder:=xlByColumns, MatchCase:=False, MatchByte:=False)
    Range("B2:C3").Replace What:="needle", Replacement:="exact"
    Range("H1").Value2 = Range("C2").Value2
    Range("H2").Value2 = Range("C3").Value2
    Range("B2:C3").Replace What:="anchor", Replacement:="start", LookAt:=xlPart, SearchOrder:=xlByRows, MatchByte:=False
    Set hit = Range("B2:C3").Find("needle", After:=Range("B2"), LookIn:=xlValues)
    If hit Is Nothing Then
        Range("H3").Value2 = "None"
    Else
        Range("H3").Value2 = hit.Address
    End If
End Sub
"#;
        if let Some(path) = std::env::var_os("IBIS_VBA_FIND_REPLACE_OPTIONS_PROBE_PATH") {
            let scheduled = format!(
                "{source}\nPublic Sub Auto_Open()\n    ProbeSharedFindReplace\n    ThisWorkbook.Save\nEnd Sub"
            );
            prepare_probe(Path::new(&path), &scheduled, false);
        }
        let workbook = open(blank_file(Kind::Workbook).unwrap()).unwrap();
        let mut document = Document::new(workbook.presentation);
        let sheet = document.presentation().slides[0].id;
        crate::vba_host::run_workbook_macro(
            &mut document,
            sheet,
            source,
            "ProbeSharedFindReplace",
            &[],
        )
        .unwrap();
        let read = |sheet: &ibis_doc_model::Sheet| {
            std::array::from_fn::<_, 3, _>(|row| sheet.cell(row as u32, 7).unwrap().value.clone())
        };
        let rust = read(sheet_of_slide(&document.presentation().slides[0]).unwrap());
        assert_eq!(
            rust,
            ["needle suffix", "exact", "$C$2"].map(|text| CellValue::Text(text.into()))
        );
        if let Some(path) = std::env::var_os("IBIS_VBA_FIND_REPLACE_OPTIONS_EXCEL_RESULT") {
            let workbook = open(std::fs::read(path).unwrap()).unwrap();
            assert_eq!(
                read(sheet_of_slide(&workbook.presentation.slides[0]).unwrap()),
                rust
            );
        }
    }

    #[test]
    fn vba_five_item_native_probe_batch() {
        let Some(target) = std::env::var_os("IBIS_VBA_FIVE_ITEM_PROBE_DIR") else {
            return;
        };
        let marker = r#"#If Mac Then
    Range("Z1").Value2 = "macOS"
#Else
    Range("Z1").Value2 = "Windows"
#End If"#;
        let fixed = include_str!(
            "../../../ibis-vba/tests/fixtures/fixed_point_boundaries_parity.bas"
        )
        .split_once('\n')
        .unwrap()
        .1;
        let dates = include_str!("../../../ibis-vba/tests/fixtures/worksheet_dates_cells.bas");
        let control = r#"
Public Sub ProbeConversionOrder()
    Dim value As Long
    On Error Resume Next
    value = CLng(CSng(2147483647#))
    Range("A1").Value2 = Err.Number
    Err.Clear
    value = CLng(2147483647#)
    Range("A2").Value2 = value
    Range("A3").Value2 = Err.Number
    Err.Clear
    value = CLng(CSng(1E40))
    Range("A4").Value2 = Err.Number
End Sub
"#;
        for (name, source, entry) in [
            ("FixedPoint", fixed, "FixedPointBoundaryProbe True"),
            (
                "FixedPointConversions",
                include_str!("../../../ibis-vba/tests/fixtures/fixed_point_native_conversion_probe.bas")
                    .split_once('\n').unwrap().1,
                "CaptureFixedPointConversions True",
            ),
            (
                "JapaneseErrors",
                r#"Sub CaptureErrors()
    Dim code As Variant, n As Long
    For Each code In Array(3,5,6,9,10,11,13,14,20,28,35,91,92,93,94,424,429,438,449,450)
        n = n + 1
        Cells(n, 1).Value2 = code
        Cells(n, 2).Value2 = Error$(code)
    Next
End Sub"#,
                "CaptureErrors",
            ),
            (
                "NativeFormDesigner",
                include_str!("../../../ibis-vba/tests/fixtures/native_form_designer.bas")
                    .split_once('\n').unwrap().1,
                "BuildNativeDesignerFixture",
            ),
            (
                "ResaveEditedForm",
                r#"Sub SaveEditedFixture()
    Dim edited As Workbook
    On Error GoTo Failed
    Set edited = Workbooks.Open(ThisWorkbook.Path & Application.PathSeparator & "DesignRoundTrip.xlsm", UpdateLinks:=0)
    edited.Save
    edited.Close False
    ThisWorkbook.Worksheets(1).Range("A1").Value2 = "saved"
    Exit Sub
Failed:
    ThisWorkbook.Worksheets(1).Range("A1").Value2 = CStr(Err.Number) & " " & Err.Description
End Sub"#,
                "SaveEditedFixture",
            ),
            (
                "RangeBatch",
                r#"Sub RunRangeFixtures()
    Dim file As Variant, target As Workbook, row As Long
    For Each file In Array("ArrayAreasWindows.xlsm", "FindAreasWindows.xlsm", "SpecialCellsWindows.xlsm", "PicturesWindows.xlsm", "ReplaceWindows.xlsm", "Sheet's Address.xlsm")
        row = row + 1
        On Error GoTo Failed
        Set target = Workbooks.Open(ThisWorkbook.Path & Application.PathSeparator & file, UpdateLinks:=0)
        If target.ReadOnly Then Err.Raise 70
        Application.Run "'" & Replace(target.Name, "'", "''") & "'!Auto_Open"
        target.Save
        ThisWorkbook.Worksheets(1).Cells(row, 1).Value2 = file & " saved"
CloseFixture:
        If Not target Is Nothing Then target.Close False
        Set target = Nothing
    Next
    Exit Sub
Failed:
    ThisWorkbook.Worksheets(1).Cells(row, 1).Value2 = file & ": " & Err.Number & " " & Err.Description
    Resume CloseFixture
End Sub"#,
                "RunRangeFixtures",
            ),
            (
                "EditNativeMultiPage",
                r#"Sub EditDesigner()
    Dim book As Workbook, component As Object, designer As Object, surface As Object, visible As Boolean
    On Error GoTo Failed
    Set book = Workbooks.Open(ThisWorkbook.Path & Application.PathSeparator & "DesignerEditTarget.xlsm", UpdateLinks:=0)
    If book.ReadOnly Then Err.Raise 70
    Set component = book.VBProject.VBComponents("UserForm1")
    book.Application.VBE.MainWindow.Visible = True
    Set designer = component.Designer
    Set surface = component.DesignerWindow
    surface.Visible = True
    surface.SetFocus
    DoEvents
    visible = surface.Visible
    With designer.Controls("MultiPage1").Pages(0)
        .Controls("Label1").Caption = "Edited in Windows VBE"
    End With
    book.Worksheets(1).Range("G1").Value2 = visible
    book.Save
    book.Close False
    ThisWorkbook.Worksheets(1).Range("A1").Value2 = "saved"
    Exit Sub
Failed:
    ThisWorkbook.Worksheets(1).Range("A1").Value2 = CStr(Err.Number) & " " & Err.Description
    If Not book Is Nothing Then book.Close False
End Sub"#,
                "EditDesigner",
            ),
            (
                "ModuleRename",
                r#"Sub CaptureRename()
    Dim book As Workbook, module As Object, caller As Object, where As String, candidate As Variant, i As Integer
    where = ThisWorkbook.Path & Application.PathSeparator & "NativeRenamed.xlsm"
    If Len(Dir$(where)) <> 0 Then Exit Sub
    On Error GoTo Failed
    Set book = Workbooks.Add(xlWBATWorksheet)
    Set module = book.VBProject.VBComponents.Add(1)
    module.Name = "OldLedger"
    module.CodeModule.AddFromString "Public Function Total() As Long" & vbCrLf & "Total = 42" & vbCrLf & "End Function"
    Set caller = book.VBProject.VBComponents.Add(1)
    caller.Name = "Caller"
    caller.CodeModule.AddFromString "Public Function ReadTotal() As Long" & vbCrLf & "ReadTotal = OldLedger.Total" & vbCrLf & "End Function"
    module.Name = "NewLedger"
    ThisWorkbook.Worksheets(1).Range("A1").Value2 = caller.CodeModule.Lines(1, caller.CodeModule.CountOfLines)
    For Each candidate In Array("Sub", "Me", "Foo_Bar", "A1", "History", "VBA", "Sheet1", "123bad", "a.b", "NewLedger", "newledger")
        i = i + 1
        On Error Resume Next
        Err.Clear
        module.Name = candidate
        ThisWorkbook.Worksheets(1).Cells(i, 2).Value2 = Err.Number
        ThisWorkbook.Worksheets(1).Cells(i, 3).Value2 = candidate
        On Error GoTo Failed
    Next
    module.Name = "NewLedger"
    book.SaveAs where, xlOpenXMLWorkbookMacroEnabled
    book.Close False
    Exit Sub
Failed:
    ThisWorkbook.Worksheets(1).Range("A1").Value2 = CStr(Err.Number) & " " & Err.Description
    If Not book Is Nothing Then book.Close False
End Sub"#,
                "CaptureRename",
            ),
            (
                "VerifyRenamed",
                r#"Sub VerifyRenamed()
    Dim book As Workbook, component As Object
    On Error GoTo Failed
    Set book = Workbooks.Open(ThisWorkbook.Path & Application.PathSeparator & "TargetRename.xlsm", UpdateLinks:=0)
    Set component = book.VBProject.VBComponents("Ledger")
    book.Worksheets(1).Range("G1").Value2 = component.Name
    Application.Run "'" & book.Name & "'!Ledger.TestEntry"
    book.Save
    book.Close False
    ThisWorkbook.Worksheets(1).Range("A1").Value2 = "saved"
    Exit Sub
Failed:
    ThisWorkbook.Worksheets(1).Range("A1").Value2 = CStr(Err.Number) & " " & Err.Description
    If Not book Is Nothing Then book.Close False
End Sub"#,
                "VerifyRenamed",
            ),
            ("WorksheetDates", dates, "CaptureWorksheetDates"),
            ("ConversionOrder", control, "ProbeConversionOrder"),
        ] {
            let source = format!(
                "{source}\nPublic Sub Auto_Open()\n{marker}\n    {entry}\n    ThisWorkbook.Save\nEnd Sub"
            );
            prepare_probe(&Path::new(&target).join(format!("{name}.xlsm")), &source, false);
        }
        let for_resume = r#"
Option Explicit
Private headers As Long

Public Sub ProbeForResume()
    Dim counter As Integer, visits As Long
    On Error GoTo Repair
    For counter = StartAt() To 32767
        visits = visits + 1
        If visits = 2 Then Exit For
    Next
    Range("A1").Value2 = headers
    Range("A2").Value2 = visits
    Range("A3").Value2 = Err.Number
    Exit Sub
Repair:
    Range("A4").Value2 = Err.Number
    counter = 32766
    Resume
End Sub

Private Function StartAt() As Integer
    headers = headers + 1
    StartAt = 32767
End Function
"#;
        let source = format!(
            "{for_resume}\nPublic Sub Auto_Open()\n{marker}\n    ProbeForResume\n    ThisWorkbook.Save\nEnd Sub"
        );
        prepare_probe(&Path::new(&target).join("ForResume.xlsm"), &source, false);

        let auto = r#"
Option Explicit
Private opened As Long, closed As Long, activated As Long, deactivated As Long

Public Sub Auto_Open()
    opened = opened + 1
    If opened = 1 Then Application.OnTime Now + TimeSerial(0, 0, 1), "ProbeLegacyOrder"
End Sub

Private Sub Auto_Close()
    closed = closed + 1
End Sub

Public Sub Auto_Activate()
    activated = activated + 1
End Sub

Public Sub Auto_Deactivate()
    deactivated = deactivated + 1
End Sub

Public Sub ProbeLegacyOrder()
    ThisWorkbook.RunAutoMacros xlAutoClose
    Range("A1").Value2 = closed
    ThisWorkbook.RunAutoMacros xlAutoClose
    Range("A2").Value2 = closed
    ThisWorkbook.RunAutoMacros xlAutoOpen
    Range("A3").Value2 = opened
    ThisWorkbook.RunAutoMacros xlAutoClose
    Range("A4").Value2 = closed
    ThisWorkbook.RunAutoMacros xlAutoClose
    Range("A5").Value2 = closed
    Auto_Open
    Range("A6").Value2 = opened
    ThisWorkbook.RunAutoMacros xlAutoClose
    Range("A7").Value2 = closed
    ThisWorkbook.RunAutoMacros xlAutoActivate
    ThisWorkbook.RunAutoMacros xlAutoDeactivate
    Range("A8").Value2 = activated
    Range("A9").Value2 = deactivated
    Auto_Activate
    Auto_Deactivate
    Range("A10").Value2 = activated
    Range("A11").Value2 = deactivated
    ThisWorkbook.Save
End Sub
"#;
        prepare_probe(&Path::new(&target).join("LegacyOrder.xlsm"), auto, false);
        let repeats = auto.split_once("Public Sub ProbeLegacyOrder()").unwrap().0.to_owned()
            + r#"
Public Sub ProbeLegacyOrder()
    Dim result(1 To 10) As Long, pass As Long
    For pass = 1 To 5
        ThisWorkbook.RunAutoMacros xlAutoClose
        result(pass) = closed
    Next
    Auto_Close
    result(6) = closed
    For pass = 7 To 10
        ThisWorkbook.RunAutoMacros xlAutoClose
        result(pass) = closed
    Next
    For pass = 1 To 10
        Cells(pass, 1).Value2 = result(pass)
    Next
    ThisWorkbook.Save
End Sub
"#;
        prepare_probe(&Path::new(&target).join("LegacyRepeatedClose.xlsm"), &repeats, false);
        let selectors = auto.split_once("Public Sub ProbeLegacyOrder()").unwrap().0.to_owned()
            + r#"
Public Sub ProbeLegacyOrder()
    ThisWorkbook.RunAutoMacros xlAutoClose
    Range("A1").Value2 = closed
    ThisWorkbook.RunAutoMacros xlAutoActivate
    ThisWorkbook.RunAutoMacros xlAutoClose
    Range("A2").Value2 = closed
    ThisWorkbook.RunAutoMacros xlAutoClose
    Range("A3").Value2 = closed
    ThisWorkbook.RunAutoMacros xlAutoDeactivate
    ThisWorkbook.RunAutoMacros xlAutoClose
    Range("A4").Value2 = closed
    ThisWorkbook.RunAutoMacros xlAutoOpen
    ThisWorkbook.RunAutoMacros xlAutoOpen
    ThisWorkbook.RunAutoMacros xlAutoClose
    Range("A5").Value2 = closed
    ThisWorkbook.RunAutoMacros xlAutoOpen
    ThisWorkbook.RunAutoMacros xlAutoClose
    Range("A6").Value2 = closed
    ThisWorkbook.RunAutoMacros xlAutoClose
    Range("A7").Value2 = closed
    ThisWorkbook.Save
End Sub
"#;
        prepare_probe(&Path::new(&target).join("LegacySelectors.xlsm"), &selectors, false);
    }

    #[test]
    fn vba_run_auto_macros_handles_rearmed_and_recursive_close() {
        let code = r#"
Option Explicit
Private closed As Long

Public Sub Main()
    ThisWorkbook.RunAutoMacros xlAutoClose
    Debug.Print closed
    ThisWorkbook.RunAutoMacros xlAutoClose
    Debug.Print closed
    ThisWorkbook.RunAutoMacros xlAutoOpen
    ThisWorkbook.RunAutoMacros xlAutoClose
    Debug.Print closed
    ThisWorkbook.RunAutoMacros xlAutoClose
    Debug.Print closed
    ThisWorkbook.RunAutoMacros xlAutoDeactivate
    ThisWorkbook.RunAutoMacros xlAutoClose
    Debug.Print closed
    Auto_Deactivate
End Sub

Public Sub Auto_Open()
End Sub

Private Sub Auto_Close()
    closed = closed + 1
    ThisWorkbook.RunAutoMacros xlAutoClose
End Sub

Public Sub Auto_Deactivate()
    Debug.Print "ordinary VBA sub"
End Sub
"#;
        let workbook = open(blank_file(Kind::Workbook).unwrap()).unwrap();
        let mut document = Document::new(workbook.presentation);
        let sheet = document.presentation().slides[0].id;
        let result = crate::vba_host::run_workbook_macro(
            &mut document,
            sheet,
            code,
            "Main",
            &[],
        )
        .unwrap();
        assert_eq!(result.immediate_output, ["1", "2", "2", "3", "4", "ordinary VBA sub"]);
    }

    #[test]
    fn vba_auto_macro_manual_dispatch_native_probe() {
        let source = r#"
Option Explicit
Private opened As Long, closed As Long, activated As Long, deactivated As Long

Public Sub Auto_Open()
    opened = opened + 1
End Sub

Private Sub Auto_Close()
    closed = closed + 1
End Sub

Public Sub Auto_Activate()
    activated = activated + 1
End Sub

Public Sub Auto_Deactivate()
    deactivated = deactivated + 1
End Sub

Public Sub ProbeAutoMacroDispatch()
    Dim pass As Long, before As Long
    For pass = 1 To 2
        before = closed
        ThisWorkbook.RunAutoMacros xlAutoClose
        Cells(1, pass).Value2 = closed - before
        before = activated
        ThisWorkbook.RunAutoMacros xlAutoActivate
        Cells(2, pass).Value2 = activated - before
        before = deactivated
        ThisWorkbook.RunAutoMacros xlAutoDeactivate
        Cells(3, pass).Value2 = deactivated - before
        before = opened
        ThisWorkbook.RunAutoMacros xlAutoOpen
        Cells(4, pass).Value2 = opened - before
    Next
End Sub
"#;
        if let Some(path) = std::env::var_os("IBIS_VBA_MANUAL_AUTO_MACRO_PROBE_PATH") {
            let scheduled = source.replacen(
                "    opened = opened + 1",
                "    opened = opened + 1\n    If opened = 1 Then Application.OnTime Now + TimeSerial(0, 0, 1), \"ProbeAutoMacroDispatch\"",
                1,
            );
            let scheduled = scheduled.replace(
                "    Next\nEnd Sub",
                "    Next\n    ThisWorkbook.Save\nEnd Sub",
            );
            prepare_probe(Path::new(&path), &scheduled, false);
        }
        let workbook = open(blank_file(Kind::Workbook).unwrap()).unwrap();
        let mut document = Document::new(workbook.presentation);
        let sheet = document.presentation().slides[0].id;
        crate::vba_host::run_workbook_macro(
            &mut document,
            sheet,
            source,
            "ProbeAutoMacroDispatch",
            &[],
        )
        .unwrap();
        let read = |model: &ibis_doc_model::Sheet| {
            std::array::from_fn::<_, 8, _>(|index| {
                model
                    .cell((index / 2) as u32, (index % 2) as u32)
                    .unwrap()
                    .value
                    .clone()
            })
        };
        let rust = read(sheet_of_slide(&document.presentation().slides[0]).unwrap());
        assert_eq!(rust, [1., 0., 0., 0., 0., 0., 1., 1.].map(CellValue::Number));
        if let Some(path) = std::env::var_os("IBIS_VBA_MANUAL_AUTO_MACRO_EXCEL_RESULT") {
            let native = open(std::fs::read(path).unwrap()).unwrap();
            let native = read(sheet_of_slide(&native.presentation.slides[0]).unwrap());
            assert_eq!(native, rust);
        }
    }

    #[test]
    fn vba_auto_macro_signature_native_probe() {
        let source = r#"
Option Explicit
Private closes As Long
Private activates As Long
Private deactivates As Long

Public Sub Auto_Open()
    ThisWorkbook.RunAutoMacros xlAutoClose
    ThisWorkbook.RunAutoMacros xlAutoActivate
    ThisWorkbook.RunAutoMacros xlAutoDeactivate
    Range("A1").Value2 = closes
    Range("A2").Value2 = activates
    Range("A3").Value2 = deactivates

    On Error Resume Next
    ThisWorkbook.RunAutoMacros "2"
    Range("B1").Value2 = Err.Number
    Err.Clear
    ThisWorkbook.RunAutoMacros 2.1
    Range("B2").Value2 = Err.Number
End Sub

Private Sub Auto_Close()
    closes = closes + 1
End Sub

Public Sub Auto_Activate(Optional ByVal increment As Long = 1)
    activates = activates + increment
End Sub

Public Sub Auto_Deactivate()
    deactivates = deactivates + 1
End Sub
"#;
        let temporary = tempfile::tempdir().unwrap();
        let path = temporary.path().join("AutoMacroSignatures.xlsm");
        prepare_probe(&path, source, false);
        if let Some(path) = std::env::var_os("IBIS_VBA_AUTO_MACRO_SIGNATURE_PROBE_PATH") {
            prepare_probe(Path::new(&path), source, false);
        }
        let book = open(std::fs::read(path).unwrap()).unwrap();
        let mut document = Document::new(book.presentation);
        let mut events = super::super::saved_workbook_events(&book.source).unwrap();
        let sheet = document.presentation().slides[0].id;
        events.run_open(&mut document, sheet).unwrap();
        let read = |model: &ibis_doc_model::Sheet| {
            [(0, 0), (1, 0), (2, 0), (0, 1), (1, 1)]
                .map(|(row, column)| model.cell(row, column).unwrap().value.clone())
        };
        let rust = read(sheet_of_slide(&document.presentation().slides[0]).unwrap());
        assert_eq!(rust, [1., 0., 0., 0., 0.].map(CellValue::Number));
        if let Some(path) = std::env::var_os("IBIS_VBA_AUTO_MACRO_SIGNATURE_EXCEL_RESULT") {
            let native = open(std::fs::read(path).unwrap()).unwrap();
            let native = read(sheet_of_slide(&native.presentation.slides[0]).unwrap());
            assert_eq!(native, rust);
        }
    }

    #[test]
    fn vba_auto_macro_cold_discovery_probe() {
        let source = PROBE.replace("    ProbeRunAutoMacros\n", "    ColdAutoMacroDiscovery\n")
            + r#"
Public Sub ColdAutoMacroDiscovery()
    Dim beforeClose As Long, beforeActivate As Long
    beforeClose = closes
    beforeActivate = activates
    ThisWorkbook.RunAutoMacros xlAutoClose
    ThisWorkbook.RunAutoMacros xlAutoActivate
    Range("J1").Value2 = closes - beforeClose
    Range("J2").Value2 = activates - beforeActivate
    ProbeAutoMacroDiscovery
End Sub
"#;
        let temporary = tempfile::tempdir().unwrap();
        let path = temporary.path().join("ColdAutoMacros.xlsm");
        prepare_probe(&path, &source, false);
        if let Some(path) = std::env::var_os("IBIS_VBA_COLD_AUTO_MACRO_PROBE_PATH") {
            prepare_probe(Path::new(&path), &source, false);
        }
        let workbook = open(std::fs::read(path).unwrap()).unwrap();
        let mut events = super::super::saved_workbook_events(&workbook.source).unwrap();
        let mut document = Document::new(workbook.presentation);
        let sheet = document.presentation().slides[0].id;
        events.run_open(&mut document, sheet).unwrap();
        let read = |model: &ibis_doc_model::Sheet, column, count| {
            (0..count)
                .map(|row| model.cell(row, column).unwrap().value.clone())
                .collect::<Vec<_>>()
        };
        let model = sheet_of_slide(&document.presentation().slides[0]).unwrap();
        assert_eq!(read(model, 9, 2), [1., 0.].map(CellValue::Number));
        assert_eq!(read(model, 7, 4), [1., 1., 1., 0.].map(CellValue::Number));
        if let Some(path) = std::env::var_os("IBIS_VBA_COLD_AUTO_MACRO_EXCEL_RESULT") {
            let native = open(std::fs::read(path).unwrap()).unwrap();
            let sheet = sheet_of_slide(&native.presentation.slides[0]).unwrap();
            assert_eq!(read(sheet, 9, 2), [1., 0.].map(CellValue::Number));
            assert_eq!(read(sheet, 7, 4), [1., 1., 1., 0.].map(CellValue::Number));
        }
    }

    #[test]
    fn vba_auto_macro_discovery_matrix() {
        let temporary = tempfile::tempdir().unwrap();
        let output = std::env::var_os("IBIS_VBA_AUTO_MACRO_MATRIX_DIR");
        let native_output = std::env::var_os("IBIS_VBA_AUTO_MACRO_MATRIX_EXCEL_DIR");
        for (name, documents, nested) in [
            ("Standard", false, false),
            ("Documents", true, false),
            ("Nested", false, true),
            ("DocumentsNested", true, true),
        ] {
            let source = PROBE.replace(
                "    ProbeRunAutoMacros\n",
                if nested {
                    "    ProbeRunAutoMacros\n    ProbeAutoMacroDiscovery\n"
                } else {
                    "    ProbeAutoMacroDiscovery\n"
                },
            );
            let filename = format!("{name}.xlsm");
            let path = temporary.path().join(&filename);
            prepare_probe(&path, &source, documents);
            if let Some(directory) = &output {
                prepare_probe(&Path::new(directory).join(&filename), &source, documents);
            }
            let book = open(std::fs::read(path).unwrap()).unwrap();
            let mut document = Document::new(book.presentation);
            let mut events = super::super::saved_workbook_events(&book.source).unwrap();
            let sheet = document.presentation().slides[0].id;
            events.run_open(&mut document, sheet).unwrap();
            let model = sheet_of_slide(&document.presentation().slides[0]).unwrap();
            for row in 0..4 {
                assert_eq!(
                    model.cell(row, 7).unwrap().value,
                    CellValue::Number(if row == 3 { 0. } else { 1. }),
                    "{name} H{}",
                    row + 1
                );
            }
            if let Some(directory) = &native_output {
                let path = Path::new(directory).join(&filename);
                let native = open(std::fs::read(&path).unwrap()).unwrap();
                let sheet = sheet_of_slide(&native.presentation.slides[0]).unwrap();
                let observed = |row, column| sheet.cell(row, column).unwrap().value.clone();
                assert_eq!(
                    std::array::from_fn(|row| observed(row as u32, 7)),
                    [1., 1., 1., 0.].map(CellValue::Number),
                    "{name} discovery"
                );
                if nested {
                    assert_eq!(
                        std::array::from_fn(|row| observed(row as u32, 1)),
                        [1., 0., 0.].map(CellValue::Number),
                        "{name} nested invocation"
                    );
                }
            }
        }
    }

    #[test]
    fn vba_run_auto_macros_distinguishes_discovery_from_procedure_calls() {
        let book = open(blank_file(Kind::Workbook).unwrap()).unwrap();
        let mut document = Document::new(book.presentation);
        let sheet = document.presentation().slides[0].id;
        crate::vba_host::run_workbook_macro(
            &mut document,
            sheet,
            PROBE,
            "ProbeAutoMacroDiscovery",
            &[],
        )
        .unwrap();
        let read = |model: &ibis_doc_model::Sheet| {
            std::array::from_fn::<_, 4, _>(|row| model.cell(row as u32, 7).unwrap().value.clone())
        };
        let rust = read(sheet_of_slide(&document.presentation().slides[0]).unwrap());
        assert_eq!(rust, [1., 1., 1., 0.].map(CellValue::Number));
        if let Some(path) = std::env::var_os("IBIS_VBA_AUTO_MACRO_DISCOVERY_EXCEL_RESULT") {
            let native = open(std::fs::read(path).unwrap()).unwrap();
            let native = read(sheet_of_slide(&native.presentation.slides[0]).unwrap());
            assert_eq!(native, rust);
        }
    }

    #[test]
    fn vba_run_auto_macros_dispatches_within_the_workbook_transaction() {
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
        assert_eq!(result.immediate_output, ["O", "449", "450"]);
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
