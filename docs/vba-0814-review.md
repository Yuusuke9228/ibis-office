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

## Workbook links, merged cells and chart tests

Run `scripts/compare-vba-links-252.ps1 -OutputDirectory C:\temp\links252` in
Windows PowerShell with an empty directory. Copy both files to a test directory.
Set `IBIS_LINK_252` to its absolute path. With the matching runtime selected as
above, run the scenarios filtered by `issue252_links252`, `issue252_native252`
and `issue252_ranges_b`. The links case checks 6 → 22, including the value
immediately after UpdateLink, undo, RefreshAll, save and reopen.

UpdateLink and RefreshAll support an existing workbook link to a sibling
XLSX. Only the file name is used. The runtime applies the same sandbox as the
read-only workbook importer and limits the total source bytes per call to
16 MiB. No network or database credentials are requested. These methods do
not refresh ODBC queries, Power Query or web connections. For direct ADO
queries see below.
Host callback 106 now also previews the link recalculation. Build the two
components together. Merged cells entirely inside the moved band may move;
a shift cutting a merge boundary or intersecting a table, array or pivot
is still refused. This supersedes the earlier blanket merge restriction.

For Windows ARM64 debug builds cross-linked with LLVM-MinGW, the test binary
was linked with `-C link-arg=-Wl,--stack,33554432`. GPUI debug builds
compile HLSL from the compile-time source directory. Provide the three HLSL
files from the matching gpui-pre-windows checkout at that location on the
test machine. This procedure does not test release packaging.

Run `issue252_chart_catalog` with the ordinary range fixtures. Copy its saved
`catalog.xlsx` into a disposable directory and run
`./scripts/compare-vba-charts-252.ps1 -Workbook C:\temp\catalog.xlsx`
in Windows PowerShell. It checks the Excel type of each of the 49 single
chart examples and the series and axis groups of the three combinations.
Use the collection order because some ChartEx objects return zero for Index.
The test covers new embedded charts with suitable source data. Pareto and
hierarchy charts use named categories. There are 52 creation templates here,
not every XlChartType value. Conversion of existing charts uses the 14 editor
presets. VBA type readback for combined, extended and some 3D variants is
incomplete. These tests do not validate every series format or visual style.

## ADO data access

The runtime implements read-only Connection.Execute and Recordset.Open.
Use a sibling SQLite database or a sibling XLSX with unique headers on row
one. XLSX worksheets are projected into an in-memory database as [Sheet$].
SQL is evaluated by Turso, not the Microsoft Access SQL engine. Only use
the documented subset. Fields, EOF, MoveNext, static cursor navigation,
GetRows and Range.CopyFromRecordset are covered by the sales scenario.
Local files cannot be selected through a driver path.

The Windows runtime includes ODBC. On macOS and Linux, build the runtime
with `--features odbc` and an installed ODBC driver manager. For example,
use `LIBRARY_PATH=/opt/homebrew/lib` when linking against Homebrew unixODBC.
Use a dedicated DSN with **only SELECT privileges** on explicitly shared
views. A DSN grants access to any enabled macro in the approved workbook.
Leave `IBIS_VBA_READONLY_DSNS` unset to deny all DSNs. An operator may
supply a comma-separated list of permitted names before starting the app.
The workbook must also have external ADO permission. The accepted connection
string is `DSN=name`. Keep credentials in the system profile. Arbitrary
drivers, inline credentials, updates and stored procedures are outside the
supported interface.

### Excel comparison

1. Compile `scripts/SalesProbe.cs` with the x64 .NET Framework compiler
   (`csc /platform:x64 SalesProbe.cs`). Run SalesProbe.exe with a new,
   empty directory as its argument. Requires Excel and the matching ACE
   provider. This creates sales252.xlsx and salesOut252.xlsx. The second
   file is the result of Excel Range.CopyFromRecordset using real ADO.
2. Create sales252.sqlite beside them with SQLite using
   `CREATE TABLE Data(Team TEXT, Amount INTEGER)` and
   `INSERT INTO Data VALUES ('North',6),('South',9),('North',10)`.
3. Generate the ordinary fixtures and set IBIS_VBA_DLL_PATH as above.
   Set IBIS_ADO_252 to the absolute directory with the three files and
   run the scenarios filtered by issue252_ado252. Require one pass and
   zero skips. The test compares the four output cells and checks undo.
4. For the separate opt-in ODBC check use a disposable read-only DSN
   named IBIS252 containing the same Data table. Set
   `IBIS_VBA_READONLY_DSNS=IBIS252` and run
   `cargo test --locked -p ibis-vba-runtime --features odbc -- --ignored approved_database`.

### Checked configurations

- Windows Excel 16.0 build 20625, x64 ACE. The grouped sales query returned
  North 16 and South 9. CopyFromRecordset returned 2 and advanced to EOF.
- Windows ARM64 and macOS Apple Silicon app scenarios using the runtime
  library matched all four Excel cells for the XLSX and SQLite inputs.
  Static cursor navigation, GetRows and undo were app-side checks.
- macOS unixODBC and a local MariaDB 10.11 test database with a SELECT-only
  grant returned the same totals. This was a separate driver test, not a
  Windows ODBC comparison. Direct server strings, database writes and
  arbitrary provider-specific SQL remain unsupported.
