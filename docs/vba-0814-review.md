# Issue 252 · Desktop VBA review

Base: upstream `b500bf0f` (0.8.14). Build the host and runtime together. The host now accepts optional callback 105 for XLSX bytes. An older host that refuses that callback cannot open the second workbook. The runtime still loads on demand. No user trust settings, process execution rights or startup registrations are added.

## Reproduce on macOS

Use a clean checkout with the upstream submodules, the project's desktop build prerequisites, Python with openpyxl, and Rust 1.100.0. Run from the repository root.

```sh
python3 scripts/create-vba-range-fixtures.py
export RUST_MIN_STACK=33554432
cargo +1.100.0 build --locked -p ibis-vba-runtime
export IBIS_VBA_DLL_PATH="$PWD/target/debug/libibis_vba.dylib"
cargo +1.100.0 test --locked -p ibis-office-app --test scenarios -- issue252_ranges
cargo +1.100.0 test --locked -p ibis-vba -p ibis-vba-runtime
cargo +1.100.0 test --locked -p ibis-office-xlsx --lib vba_
```

The generator creates independent inputs only where absent. Check the scenario runner's skipped-file count. A skip is not a comparison. For a Windows or Linux build, point the variable at the matching DLL or shared object.

## Manual check on disposable copies

Save a macro workbook beside the generated `hidden-first.xlsx`, with a visible sheet named Data. Start with macros disabled and enable them only for this test workbook. Run the following procedure. Data!C1 should contain Secret. The second workbook should not acquire a tab, execute code or be modified. Undo should restore the original cell.

```vb
Public Sub ReadSibling()
    Dim source As Object
    Set source = Workbooks.Open(Filename:="hidden-first.xlsx", UpdateLinks:=0, ReadOnly:=True)
    ThisWorkbook.Worksheets("Data").Range("C1").Value = source.Worksheets("Secret").Range("A1").Value
    source.Close False
End Sub
```

- J1–J4 exercise formula moves and fills, replacement, formula matrices, tiled paste and cell locks. Check relative and absolute references and values separately. Formatting, wildcards, transpose of relative formulas, and every PasteSpecial option have not been validated.
- J5, J7 and N2 exercise normal hidden worksheets. Check the active sheet, undo, save and reopen. Very-hidden writes, hidden structural edits and protected-sheet changes are outside this path.
- J6 requires explicit read-only mode. The runtime accepts a sibling XLSX of at most 16 MiB and the host limits the decoded snapshot to 65,536 stored cells. This is a read-only snapshot, not Excel's full workbook lifecycle. No link refresh, editing or saving of the second workbook. The limit on cells applies after the normal package reader has decoded the file.
- The macro range scenarios are not native Excel results. Compare separately on Windows and Linux. The public tree lacks the Windows Excel oracle `test/fixtures/issue252-vba/excel.windows.tsv` for the separate OpenText origin test. Do not generate its expected data from ibisOffice.
