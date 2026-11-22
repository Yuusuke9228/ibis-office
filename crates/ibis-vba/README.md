# ibis-vba

ibisOffice's Rust implementation of the VBA language. This crate uses the Rust standard library and is developed on top of ibisOffice upstream. The implementation is based on Microsoft's [VBA Language Specification (MS-VBAL)](https://learn.microsoft.com/en-us/openspecs/microsoft_general_purpose_programming_languages/ms-vbal/d5418146-0bd2-45eb-9c7a-fd9502722c74) and compatibility probes.

The current API tokenizes and parses a standard module. Load it into a session to invoke procedures and retain module variables across calls. Supported operations include scalar values, typed variables, ByVal and ByRef calls, assignment, arithmetic, comparisons, If, For, and Debug.Print. The host interface enables member calls and assignments. The XLSX adapter provides single-cell Range and Cells access with atomic edits and one Undo step. Editor integration, classes, forms, VBA error handlers and file formats remain open.

Run \`cargo test -p ibis-vba\`. The tests cover source ranges, expression precedence, typed calls, shared state, control flow, syntax errors and the execution limit.

Run the worksheet tests with \`cargo test -p ibis-office-xlsx --lib independent_vba_worksheet\`. Excel for Mac 16.115 and the core tests agreed on \`CInt(2.5) = 2\`, \`2 ^ 3 + 1 = 9\`, and \`5 Mod 2 = 1\`.
