# ibis-vba

ibisOffice's independent Rust implementation of VBA. The runtime is based on the [VBA Language Specification (MS-VBAL)](https://learn.microsoft.com/en-us/openspecs/microsoft_general_purpose_programming_languages/ms-vbal/d5418146-0bd2-45eb-9c7a-fd9502722c74) and compatibility probes.

The runtime supports procedural modules, module variables, `Static` locals, ByVal and ByRef, positional Optional arguments, scalar conversions, loops, `Select Case`, nested object `With` blocks, and a subset of the standard library. It can instantiate class modules with per-instance state, lifecycle handlers, and indexed Property Get, Let and Set procedures. The workbook host supports sheet-bound Range objects, rectangular scalar writes and clears, disjoint `Range.Areas`, `Rows`, `Columns`, `Offset`, contiguous `Resize`, and `Application.Intersect`. Draft modules and embedded VBA can be run explicitly from the spreadsheet Developer menu. The inspector lists persisted project references in file order, including identifiers and paths.

Embedded workbook events start disabled in each window. Opting in can run `Workbook_Open` and enable worksheet and workbook change handlers and sheet activation handlers. The workbook inspector can save an unsigned, unlocked project to a new XLSM copy, including source changes and supported edits to a persisted UserForm caption, size, or control position. Imported forms with supported Label, TextBox, CommandButton, CheckBox, OptionButton and ToggleButton controls can run from the inspector. Imported Frame containers retain their control hierarchy and scope OptionButton groups by parent. Assignments to supported control values dispatch Change handlers before the calling procedure continues.

## Verification

Run `cargo test --locked -p ibis-vba` for the language tests. Run `cargo test --locked -p ibis-office-xlsx --lib vba_` for workbook integration. For the real-file tests, set `IBIS_VBA_INSPECT_FIXTURE` to an unlocked Excel-authored XLSM with a VBA project and `IBIS_VBA_FORM_FIXTURE` to an unlocked XLSM containing a UserForm with Label, TextBox and CommandButton controls. Add `-- --include-ignored` to the integration command.

The development checkpoint passed 26 runtime tests and 32 workbook VBA tests, including six opt-in Excel fixture cases. The full XLSX library run still requires `test/editing/xlsx-sales.xlsx` for the existing row-fit test.

With a disposable Excel-authored workbook on macOS, a TextBox change updated its Label and a CommandButton copied the entered value to A1 and closed the form. Windows Excel executed the form's initialization and TextBox change handlers. Windows VBE also displayed a separate copy with an edited caption, size, and control position. After Windows Excel saved that copy with the number 42 in A1, the importer verified the cell, form source, dimensions and controls. Set `IBIS_VBA_WINDOWS_RESAVE` to that Windows-resaved design probe to rerun the import assertion. The Windows button handler's cell result still needs comparison.

## Remaining compatibility work

- Extend `vba_inspector.rs::compile_workbook_module` and procedure lookup in `execute.rs` for project-wide name resolution and state. Inline `On Error Resume Next` and `On Error GoTo 0` are supported. Label-based handlers and the remaining `Err` members are open.
- Extend `vba_inspector/form.rs` and `live_form.rs` for MultiPage, remaining controls, container editing, form authoring, and VBA-driven modal and modeless instances. The blank-UserForm authoring probe listed the new module in Windows VBE but opening its designer produced automation error 0x80010108. Reproduce with an isolated Excel session and compare the generated designer streams with an Excel-authored blank form before exposing the command.
- Extend `vba_inspector.rs::dispatch_vba_sheet_changes` and `vba_host.rs` for synchronous re-entry and additional workbook and worksheet events, including selection and calculation.
- Extend `vba_inspector/references.rs` for editing and binding references, and implement Windows COM activation and marshaling.
- Extend `vba_inspector/writer.rs` for new VBA projects and check Windows execution and re-save with disposable workbooks.
