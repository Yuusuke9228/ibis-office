# ibis-vba

ibisOffice's Rust implementation of the VBA language. This crate uses the Rust standard library and is developed on top of ibisOffice upstream. The implementation is based on Microsoft's [VBA Language Specification (MS-VBAL)](https://learn.microsoft.com/en-us/openspecs/microsoft_general_purpose_programming_languages/ms-vbal/d5418146-0bd2-45eb-9c7a-fd9502722c74) and compatibility probes.

The current API tokenizes and parses a standard module. Load it into a session to invoke procedures and retain module variables across calls. Supported operations include scalar values, typed variables, ByVal and ByRef calls, assignment, arithmetic, comparisons, If, For, and Debug.Print. The native host, objects, classes, forms, error handlers and file formats are further integration work.

Run \`cargo test -p ibis-vba\`. The tests cover source ranges, expression precedence, typed calls, shared state, control flow, syntax errors and the execution limit.
