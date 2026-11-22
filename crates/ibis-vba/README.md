# ibis-vba

ibisOffice's Rust implementation of the VBA language. This crate uses the Rust standard library and is developed on top of ibisOffice upstream. The implementation is based on Microsoft's [VBA Language Specification (MS-VBAL)](https://learn.microsoft.com/en-us/openspecs/microsoft_general_purpose_programming_languages/ms-vbal/d5418146-0bd2-45eb-9c7a-fd9502722c74) and compatibility probes.

The current API tokenizes and parses a standard module. Load it into a session to invoke procedures and retain module variables and locals declared with `Static` across calls. Supported operations include scalar values, typed variables, ByVal and ByRef calls, assignment, arithmetic, comparisons, If…ElseIf, For, Do…Loop, While…Wend, and Debug.Print. The standard-library subset includes scalar conversions, IsEmpty, IsNull, VarType, and LTrim/RTrim/Trim. The host interface enables member calls and assignments. The XLSX adapter provides single-cell reads, rectangular Range scalar writes, ClearContents, and address and count properties with atomic edits and one Undo step. Reading an array from a range remains open. The spreadsheet Developer menu opens a draft editor where the user explicitly runs a procedure against the active worksheet. Draft code and its loaded module state live in the workbook window. Classes, forms, VBA error handlers, VBA project persistence, and loading workbook macros remain open.

Run \`cargo test -p ibis-vba\`. The tests cover source ranges, expression precedence, typed calls, shared state, control flow, syntax errors and the execution limit.

Run the worksheet tests with \`cargo test -p ibis-office-xlsx --lib independent_vba_worksheet\`. Excel for Mac 16.115 and the core tests agreed on \`CInt(2.5) = 2\`, \`2 ^ 3 + 1 = 9\`, and \`5 Mod 2 = 1\`.


## Verification

The macOS desktop build was exercised with disposable workbooks. Typing Return in the editor inserted a line without running the code. Two explicit runs of the same draft printed `STATE 10:1` and `STATE 20:2`, and workbook Undo restored the first run's cell contents. A separate draft filled `A1:B2`, cleared the second row, then printed `RANGE $A$1:$B$2` and `315:314:True`.

The independent engine's 14 tests and all 5 VBA worksheet tests passed. The full XLSX library suite had 157 passes and one failure because `test/editing/xlsx-sales.xlsx` is missing. Windows Excel comparison remains open.
