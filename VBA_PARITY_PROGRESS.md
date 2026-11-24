# VBA parity progress

## Phase 1 — Language runtime

- [x] **1-1. Nested array elements and member targets.** Implement writable nested array elements and ReDim / Erase on class and standard-module members. Rust tests cover qualified and With targets, nested scalar and object writes, array copy isolation, and failure on invalid indexes.
- [x] **1-2. ByRef binding and locks.** Rust tests cover later-argument resize, early ByVal capture, binding-time ByRef resolution, failed binding, and lock release after success and errors. ArrayElementRefs is ready for Windows Excel comparison in Phase 5.
- [x] **1-3. ParamArray property setters.** Verify Property Let / Set binding, including a trailing value parameter separated from indexed arguments. Existing Rust tests cover Let and Set, zero and multiple indices, forwarding live arguments, and rejecting invalid signatures. Excel comparison belongs to Phase 5.
- [x] **1-4. UTF-16 and Mid.** Preserve isolated code units for ChrW, AscW, fixed strings, slicing, byte arrays and BSTR. Rust regression tests exercise Mid, Mid$, MidB and MidB$ on variables, class fields and arrays. Native BSTR regression cross-builds; Windows comparison is part of Phase 5.
- [ ] **1-5. Control flow and conditional compilation.** GoTo, GoSub and their computed forms can enter nested If and Select Case branches at a label without evaluating their selectors. Rust coverage exercises nested Return and branch continuation. Entering Do and While bodies bypasses the initial condition while preserving later checks, with regressions for GoSub and On Error Resume Next. Entry and resumption of For, For Each and With blocks and Windows Excel comparison remain open. Add numeric subtypes, locale comparisons and project PROJECTCONSTANTS coverage. A host hook localizes built-in Err descriptions without changing custom or Automation error descriptions. The Rust regression also checks the order of CSng overflow and subsequent CLng; the Excel result is pending. Diagnose CSng(1E40) followed by CLng against Excel. Conditional compiler constants now use Variant promotion and the system text collator, including when Option Compare Binary controls executable code.

## Phase 2 — Types and regional behavior

- [ ] **2-1. Declared types.** Class chains, indexed arrays and Variant-valued members of typed Range variables participate in promotion. The declared type also follows supported worksheet host call chains and qualified or unqualified functions returning Range from another module. Additional host expression signatures and Excel comparisons remain open.
- [ ] **2-2. Fixed-point and negative dates.** Currency and Decimal convert to integral types using their original precision and ties-to-even rounding. Mixed fixed-point integer division and Mod retain exact rounding and return a Long. Other operator combinations, negative Automation dates and native comparison remain open.
- [ ] **2-3. Regional conversion and Hijri calendars.** French (France) accepts narrow and ordinary no-break digit groups, comma decimals, euro currency, and localized month names in date input. German month names also parse. Additional locales, Hijri conversion and native comparisons remain open.
- [ ] **2-4. Worksheet dates and currency.** Compare Range.Value classification for early 1900, special serials and negative dates. Verify Currency writes.

## Phase 3 — Workbook host and Automation

- [ ] **3-1. Project and reference binding.** Add cross-module diagnostics, follow draft changes during live events, resolve library priority and project type/member references, and extend COM class/value coverage. Direct class fields and indexed class elements have ByRef tests.
- [ ] **3-2. Named arguments and Range.** Worksheet.Range and unqualified Range accept named endpoints. Intersect accepts reordered or sparse named arguments through Arg30, and Worksheets.Item accepts Index. Range.Item supports named indices, first-area indexing, row and column views, and positional default-member reads. Range.Address formats an external qualifier from the source sheet and current workbook filename, with R1C1 and multi-area support. Native comparison of external address strings, remaining host and intrinsic argument binding, one-dimensional and multi-area array assignment, and width-aware Range.Text.
- [ ] **3-3. Workbook and sheet events.** Grid clicks and drag completion, arrow navigation and range extension dispatch Worksheet_SelectionChange then Workbook_SheetSelectionChange with the selected areas. Rust covers same-target suppression, EnableEvents, re-entry into Change, and undo. Explicit F9 and Shift+F9 calculations dispatch sheet and workbook Calculate handlers, and Worksheet.Calculate dispatches them synchronously inside VBA. Rust verifies updated formula values, handler ordering, EnableEvents and grouped undo. Automatic recalculation, further selection entry points and Windows comparison remain open.
- [ ] **3-4. Windows Automation.** Extend ProgID activation, PowerShell probes, named and output-only parameters, and nested SAFEARRAY coverage. Nested Variant SAFEARRAY marshaling uses shared depth, element and text bounds. The nested and BSTR tests cross-built for Windows ARM64; the guest terminal timed out on the rerun.

## Phase 4 — Forms, projects and editor

- [ ] **4-1. UserForm.** Add MultiPage, remaining standard controls, container editing, form creation without a designer package, and VBA-driven modal and modeless instances.
- [ ] **4-2. New VBA projects.** Write a project into a workbook without VBA and validate the round trip.
- [ ] **4-3. Editor and debugger.** Add cross-module definition navigation, SQL dialect and schema completion, breakpoints, stepping, and variable inspection.

## Phase 5 — Excel comparison and final verification

- [ ] **5-1. Integrated Windows Excel probe.** Cover typed array returns, ParamArray, constants, Enum, fixed strings, Static, CVErr, Eqv, Left, computed branches, IIf, TimeSerial across midnight, early/negative worksheet dates, Currency writes, one-dimensional and multi-area writes, locale searches, Mid assignment, external addresses, SelectionChange and Calculate. `language_parity.bas` now covers the standalone language cases. The read-only worksheet_range_parity.bas probe covers named endpoints, Range.Item, multi-area indexing, R1C1 and external addresses, named Intersect arguments and worksheet boundary errors. Rust verifies both probes. Worksheet dates, array writes and event probes remain open.
- [x] **5-2. Existing test and lint issues.** The XLSX row-fit test uses a checked-in minimal XLSX fixture with the same border and merged-font assertions. Named approximation coefficients no longer stop Clippy in ibis-calc. The ibis-vba Clippy run has no warnings; XLSX Clippy reaches a separate existing min_max error in ibis-odf.
- [ ] **5-3. Final suite and instructions.** Run all required commands successfully, compare on Windows Excel, and record evidence and probe instructions.

## Verification and resumption

- Runtime tests: 111 passed. XLSX VBA tests with Excel-authored fixtures: 76 passed within the full XLSX library suite of 231 tests. Calc library suite: 148 passed. Runtime Clippy completed without warnings.

- Branch: `feature/vba-independent-runtime`. The last native Windows ARM64 Automation run passed 37 tests at the previous checkpoint `55dfebb`. The disposable Windows Excel ArrayElementRefs comparison reached Application.Run and returned HRESULT 0x800A9C68. That output is not a parity pass. Rerun the fixture through the VBE Immediate window before claiming native Excel equivalence. The Windows guest is running and displays PowerShell. Start, Search and keyboard tests did not open any guest UI. `prlctl exec` reports that it requires Parallels Pro or Business.
- Run `cargo test --locked -p ibis-vba`, `cargo test --locked -p ibis-office-xlsx --lib vba_`, and `cargo clippy --locked -p ibis-vba --all-targets`. Existing Excel-authored workbook fixtures can be enabled as described in `crates/ibis-vba/README.md`.
- In a new disposable Windows Excel workbook, import `crates/ibis-vba/tests/fixtures/language_parity.bas` and `byref_array_element.bas` through the VBE File menu. Also import `worksheet_range_parity.bas`. Run `LanguageParity`, `ArrayElementRefs` and `WorksheetRangeParity` in the Immediate window. The corresponding Rust tests assert the ordered output while preserving each probe's original VBA source.
- The first unfinished item is 1-5. The nested jump validation is in `crates/ibis-vba/src/syntax.rs::validate_labels`; execution belongs to `crates/ibis-vba/src/execute.rs::execute_block`. Extend entry into For, For Each and With blocks, including state retained when a jump leaves a previously initialized block.
- The original `test/editing/xlsx-sales.xlsx` is still absent for broader scenario tests. The XLSX library row-fit regression is self-contained.
