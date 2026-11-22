# ibis-vba

ibisOffice's independent Rust implementation of VBA. The runtime is based on the [VBA Language Specification (MS-VBAL)](https://learn.microsoft.com/en-us/openspecs/microsoft_general_purpose_programming_languages/ms-vbal/d5418146-0bd2-45eb-9c7a-fd9502722c74) and compatibility probes.

The runtime supports procedural modules, module variables, `Static` locals, ByVal and ByRef, scalar conversions, loops, nested object `With` blocks, and a subset of the standard library. It can instantiate class modules with per-instance state, lifecycle handlers, and indexed Property Get, Let and Set procedures. The workbook host supports sheet-bound Range objects, rectangular scalar writes and clears, and disjoint `Range.Areas`. Draft modules and embedded VBA can be run explicitly from the spreadsheet Developer menu.

Embedded workbook events start disabled in each window. Opting in can run `Workbook_Open` and enable worksheet and workbook change handlers. The workbook inspector can save an unsigned, unlocked project to a new XLSM copy, including source changes and supported edits to a persisted UserForm caption, size, or control position. Imported forms with supported Label, TextBox and CommandButton controls can run from the inspector.

## Verification

Run `cargo test --locked -p ibis-vba` for the language tests. Run `cargo test --locked -p ibis-office-xlsx --lib vba_` for workbook integration. For the real-file tests, set `IBIS_VBA_INSPECT_FIXTURE` to an unlocked Excel-authored XLSM with a VBA project and `IBIS_VBA_FORM_FIXTURE` to an unlocked XLSM containing a UserForm with Label, TextBox and CommandButton controls. Add `-- --include-ignored` to the integration command.

The development checkpoint passed 20 runtime tests and 19 workbook VBA tests, including three opt-in Excel fixture cases. The full XLSX library run had 168 passes, 3 ignored cases and one pre-existing row-fit failure because `test/editing/xlsx-sales.xlsx` is missing.

With a disposable Excel-authored workbook on macOS, a TextBox change updated its Label and a CommandButton copied the entered value to A1 and closed the form. Windows Excel opened a copy with an edited control position. VBE inspection, handler execution and Excel re-save remain to be checked on Windows.

## Remaining compatibility work

- Extend `vba_inspector.rs::compile_workbook_module` and procedure lookup in `execute.rs` for project-wide name resolution, state, and error handlers.
- Extend `vba_inspector/form.rs` and `live_form.rs` for nested containers, remaining controls, form authoring, and VBA-driven modal and modeless instances.
- Extend `vba_inspector.rs::dispatch_vba_sheet_changes` and `vba_host.rs` for synchronous re-entry and additional workbook and worksheet events.
- Extend `vba_inspector/writer.rs` for new VBA projects and check Windows execution and re-save with disposable workbooks.
