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

## Excel round trip for arrays, shifts, charts and pivot refresh

Build the matching shared library and host. Optional callback 106 lets the runtime
read the result of a pivot refresh before committing the macro's edits. Older
hosts cannot provide this preview. The tests exercise the desktop boundary.

1. In Windows PowerShell with Excel installed, use an empty directory and run
   `./scripts/compare-vba-252.ps1 -OutputDirectory C:\temp\ibis252`. Keep both
   XLSX files together. The script uses its own Excel instance and refuses to
   overwrite existing outputs.
2. Generate the ordinary range fixtures above. Set `IBIS_NATIVE_252` to the
   absolute directory containing the two Excel files on the machine being tested.
   Set `IBIS_VBA_DLL_PATH` to the built runtime. Run
   `cargo test --locked -p ibis-office-app --test scenarios -- issue252_native252`.
   Require one case with no skips. It compares the worksheet snapshot with the
   Excel result, checks undo and reopens the saved output. The shift sequence
   runs separately on a plain sheet to avoid shifting through a pivot.
3. Copy the scenario's `ibis252.xlsx` to Windows and run
   `./scripts/compare-vba-252.ps1 -Reopen C:\temp\ibis252\ibis252.xlsx`.
   This checks the array group, chart and named pivot in Excel, both before and
   after refreshing the pivot. Editing B3 in memory must recalculate C3 to 18.
   The read-only copy closes without saving.

The tested scope is rectangular legacy CSE formulas (up to 65,536 cells and
255 formula characters), directional cell shifts, embedded charts and a
worksheet-backed pivot. The shift path rejects intersections with merged
ranges, tables, arrays or pivots. It does not implement every CopyOrigin mode.
Do not infer dynamic-array support, arbitrary chart types, pivot layout
editing or external data refresh from these checks. The native oracle uses
Excel Automation. It does not exercise the Windows ibisOffice GUI.
