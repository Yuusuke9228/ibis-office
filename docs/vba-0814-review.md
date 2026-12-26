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
worksheet-backed pivot. For intersections with merged ranges, tables, arrays or pivots, see
the movement rules and table examples below. It does not implement every CopyOrigin mode.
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
whole unfiltered tables and pivots without page fields can move inside the band.
Partial shifts through merged ranges, pivots and arrays are rejected.
Tables also support the row and column edits documented below.

For Windows ARM64 debug builds cross-linked with LLVM-MinGW, the test binary
was linked with `-C link-arg=-Wl,--stack,33554432`. GPUI debug builds
compile HLSL from the compile-time source directory. Provide the three HLSL
files from the matching gpui-pre-windows checkout at that location on the
test machine. This procedure does not test release packaging.

Run `issue252_chart_catalog` with the ordinary range fixtures. Copy its saved
`catalog.xlsx` into a disposable directory and run
`./scripts/compare-vba-charts-252.ps1 -Workbook C:\temp\catalog.xlsx`
in Windows PowerShell. It checks the Excel type of each of the 81 single
chart examples and the series and axis groups of the three combinations.
Use the collection order because some ChartEx objects return zero for Index.
The test covers new embedded charts with suitable source data. Pareto and
hierarchy charts use named categories. There are 84 creation examples here,
not every XlChartType value. Conversion of existing charts uses the 14 editor
presets. VBA type readback for combined, extended and some 3D variants is
incomplete. These tests do not validate every series format or visual style.

## ADO data access

By default Connection.Execute and Recordset.Open are read-only.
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
drivers, inline credentials and stored procedures are outside the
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
  Windows ODBC comparison. Direct server strings and
  arbitrary provider-specific SQL remain unsupported.

### Reproducing the additional Windows checks

Use disposable directories. Keep macros disabled on untrusted documents.

1. Run SalesProbe as above. Build scripts/OdbcSalesProbe.cs with the same
   x64 compiler and run it against the directory containing sales252.xlsx.
   This creates sales.accdb, sales.dbf and sales.csv. The Rust probe reads all four formats.
2. Use a Windows x64 test binary of ibis-vba-runtime matching the installed
   Microsoft Office ODBC drivers. Set IBIS_ODBC_SALES to the directory and
   IBIS_ODBC_TEST_DRIVER to excel, text, dbase or access. Run the test executable
   with `--ignored excel_odbc_sales` once per driver. The Access test copies
   the fixture, changes the copy inside a transaction, rolls it back and
   checks both group totals. No user DSN registration is necessary.
3. The Microsoft file drivers tested on Windows 11 report HYC00 with native
   code 106 on SQLSetStmtAttr. IBIS_VBA_ACE_FILE_DRIVER=1 explicitly allows
   a retry without the timeout only on that pre-execution failure. Leave it
   unset on remote connections.
4. Run scripts/compare-vba-table-252.ps1 -Directory with a fresh directory.
   Set IBIS_TABLE_252 to its path and run issue252_table_shift. The native
   table moves from C3:D5 through C4:D6 to D4:E6. Check the filter and
   SUM of 25 after reopening shift-table.xlsx. For issue252_native252
   compare the moved pivot at K1:L4 with 9 in L4 in shift-pivot.xlsx.
5. issue252_queries252 covers Queries.Add, Item, Count, Name, Formula,
   Refresh, RefreshAll, Delete and undo. The table test also opens the
   Excel-generated queryOracle252.xlsx and exports query252.xlsx.
   Check the ByTeam query through Excel's Workbook.Queries collection.

### Power Query boundaries

The VBA entry point uses the workbook's M parser and evaluator. By default only local
tables, ranges and blank sources are allowed in the refresh graph. A
connection-only refresh evaluates the query without creating a worksheet.
Existing worksheet output uses the same load command as the query editor.
New connection-only blank and table queries that round trip exactly through
the parser can use a native MS-QDEFF DataMashup part. Other ibis queries
continue to use the application format. Unknown native packages are kept
unchanged. Rewriting foreign connection metadata, data models and credentials
is unsupported. No external M connector is activated when opening a workbook.

### Optional ODBC write grants

Writes are off by default. For isolated testing only, use a dedicated
transactional database with a restricted account. Set IBIS_VBA_WRITE_BOOK
to the exact absolute canonical path of a single trusted workbook and
IBIS_VBA_WRITE_DSN to a dedicated DSN. Never put it in the read-only list.
The workbook must be writable and the external ADO permission must be granted.
The path grant applies to any enabled code in that file. Protect it against
replacement. Clear the environment variables after the test.
By default only literal INSERT, single-column UPDATE and DELETE with simple equality
predicates are supported inside BeginTrans. CommitTrans persists changes
independently of workbook Undo. RollbackTrans or closing an active connection
discards pending changes. Do not use nontransactional tables.

The opt-in write_transaction test expects WRITE252 with an empty InnoDB
table Changes (Id INT PRIMARY KEY, Amount INT, Team VARCHAR(40)) and
SELECT, INSERT, UPDATE, DELETE on this table only. Point IBIS_VBA_WRITE_BOOK
to a disposable workbook. Run the runtime tests with --features odbc and
-- --include-ignored after also configuring IBIS252 as above.

### Additional verification on Windows 11 ARM64 under Parallels

Excel 16.0 build 20625 opened the exported workbook with 84 embedded chart
cases. These are 81 chart selections plus three series/axis combinations.
This checks the chart objects and types, not pixel-level rendering or every
template. Some Excel constants are selectors rather than settable chart
types. Excel itself rejected direct assignment of the additional 19 IDs
tested. AddChart2 with xlCombo produced a clustered column in the test.

The x64 runtime probes exercised eight installed 64-bit Windows drivers.
Excel, Access, text, dBASE, SQL Server, ODBC Driver 17 for SQL Server,
MySQL ODBC 8.0 ANSI and Unicode all returned North 16 and South 9, matching
the Excel ADO baseline. SQL Server used an isolated LocalDB instance. The
MySQL drivers used a disposable MariaDB 10.11 server, not Oracle MySQL.
These are driver tests, not Windows GUI or deployment tests. Transaction
rollback was tested with Access and both SQL Server drivers. The macOS
unixODBC run used MariaDB to test both commit and rollback.

For the final reopen check, copy shift-table.xlsx, shift-pivot.xlsx and
query252.xlsx from the scenario outputs to the same disposable directory.
Run scripts/verify-vba-roundtrip-252.ps1 -Directory with that directory.
This checks the table and filter addresses, SUM, pivot extent and value,
and the query count, name and M expression. It does not contact external
data providers. Partial shifts that would split a table or pivot are
rejected. A successful reopen does not establish general M compatibility.

This reopen check passed on Excel 16.0 build 20625. Saving the exported
ByTeam book as another XLSX in Excel and reopening it preserved the query
count and M formula. Using that saved copy as queryOracle252.xlsx in
issue252_table_shift also passed the ibisOffice import and Refresh check.

### External input and SQL comparison

Use only private, disposable fixture directories. No grants are needed to
open the workbook. Grants apply to any enabled VBA in the selected file,
so keep both it and the input directory protected from replacement.

- IBIS_VBA_QUERY_BOOK is the canonical absolute path of the calling book.
  IBIS_VBA_QUERY_FILES is an OS path list of canonical input paths (colon on
  macOS, semicolon on Windows). The bridge permits UTF-8 Csv.Document and
  Excel.Workbook for explicitly selected CSV and XLSX files up to 16 MiB.
  Source validation runs on Add, Formula and Refresh. A scoped input list
  restricts file reads in nested code during macro evaluation. Web grants are independent and described below.
- For the issue252_table_shift scenario set the book grant to the scenario
  output directory's query252.xlsx, since the scenario has already saved as
  that name. Supply data253.csv and ado252-final/sales252.xlsx as inputs.
  Use the same rows as SalesProbe with Team,Amount as column headers. Run
  scripts/compare-vba-external-m-252.ps1 -Directory on the parent directory.
  The CSV and Excel sources both returned the heading and all three records
  in Windows Excel 16.0 build 20625 and the macOS app. The scenario also
  tests rejection of an unapproved path.
- IBIS_VBA_NATIVE_DML and IBIS_VBA_NATIVE_QUERY are optional literal SQL
  grants for Connection.Execute inside the write transaction described
  above. Each permits one exact, operator-reviewed statement up to 32768
  bytes without NUL or semicolons. Use the first for commands without
  results and the second for a recordset. Treat both as write privileges.
  Do not put secrets, DDL, transaction control or non-rollbackable calls
  in these grants. There is no interpolation or wildcard matching.
  The MariaDB write_transaction test additionally exercises these grants
  when set to the exact expression and CTE in sandbox.rs. Unset them after
  testing. This does not enable arbitrary SQL supplied by an untrusted book.
- Run scripts/compare-vba-sqlserver-252.ps1 -RuntimeTest with the x64
  ibis-vba-runtime test executable. The probe creates a temporary LocalDB
  2019 instance. The Rust driver and Excel ADO paths each use a transaction.
  For SQL Server and ODBC Driver 17, updating 6 and 10 to 8 and 12 and
  doubling their sum via a CTE returned 40 in both paths. The x64 C# probe
  avoids the ARM64 PowerShell provider mismatch (Windows error 193).
- Copy body-insert.xlsx, body-delete.xlsx and body-empty.xlsx to the directory
  holding tableSource252.xlsx and pass that directory to
  scripts/compare-vba-table-body-252.ps1 -Directory. Excel and the exported
  books agreed on C3:D6 and 25 after inserting C4:D4 down, and C3:D4 and
  9 after deleting C4 up. The latter expands to the table width. Inserting
  C4 down alone is rejected by Excel and the runtime. These original
  fixtures have headers and no totals or active filter criteria. Deleting
  C4:D5 left C3:D4 with a blank data row and zero in H2 on both sides.
  See below for column shifts. Splitting pivots remains restricted.

### Refreshing query-editor inputs from VBA

Existing desktop queries for JSON arrays, JSON Lines, delimited text,
Avro, Arrow IPC, SQLite tables and Parquet files can be refreshed from
WorkbookQuery.Refresh. They retain the application's source definitions,
not arbitrary M connector expressions. The user must grant a unique file
for each stored display name using IBIS_VBA_QUERY_FILES as described above.
Missing or ambiguous names are rejected. A single Parquet source may list
up to 16 selected files. Folder discovery, joins between these file-backed
queries and general SQL data acquisition are not covered.

Run scripts/vba-query-inputs-252.py with a new directory as its argument
using Python with fastavro and pyarrow installed. Add the seven generated
file paths to the CSV and XLSX paths for issue252_table_shift. The app
scenario checks both headers, all three rows, and Undo for each source.
The amount comparison permits text and numeric representations.

Run scripts/compare-vba-query-inputs-252.ps1 -Directory on that directory.
Excel 16.0 build 20625 agreed on the headers and data for JSON, JSON Lines
and TSV using Excel M expressions. With -IncludeParquet it returned an
Expression.Error for Parquet.Document. Avro, Arrow IPC, SQLite and Parquet
were checked in the app only. This comparison tests results, not importing
the native Excel M syntax for these additional sources.

### Table column shifts

Also copy col-insert.xlsx, col-delete.xlsx and col-error.xlsx to the
table-body test directory. With Windows Excel 16.0 build 20625 the
comparison covered the filter address, table range, C3:E6, the formula and
the value in H2. Inserting D3:D5 right created 列1 and retained SUM 25.
Deleting C4 left removed Team but preserved Amount and SUM 25. Deleting
D4 left removed Amount and produced SUM(#REF!). Inserting D4 alone was
rejected by both. The writer now removes deleted column nodes and reuses
surviving named nodes rather than assigning their IDs by ordinal position.
These cases cover headed tables without a totals row or active filter
criteria. Column deletion must leave at least one column. Formula rewriting
covers direct named references to the deleted column.

### Native SQL mode

The default remains restricted. To delegate SQL policy to a database role,
set IBIS_VBA_NATIVE_SQL_DSN to the exact same DSN as IBIS_VBA_WRITE_DSN.
All existing workbook, external ADO and BeginTrans checks still apply.
Connection.Execute with one SQL argument sends native text to the ODBC
driver. This grants the workbook the full authority of that database
account, including any DDL, procedure calls and implicit commits allowed
by the driver. Use an isolated DSN, least privilege, and a trusted immutable
workbook. Do not expose this setting to general-purpose workbooks.
Use Set rs = rs.NextRecordset(affected)
to consume additional results. This closes the previous cursor. An empty
rowset has EOF true. The end of the chain returns Nothing. The native
path buffers up to 64 results with shared limits of 65536 cells and
4194304 UTF-16 units. SQL text is limited to 32768 bytes. Connection.Execute and
NextRecordset write RecordsAffected back to a VBA variable. A DML result
has a closed Recordset, distinct from an open empty rowset. Both SQL
Server drivers on Windows returned two affected rows, then 22, 33 and
Nothing. Both also returned 40, 32, an empty result and Nothing. See the typed result and parameter checks below for binary values.

For stored procedures create ADODB.Command, Set its ActiveConnection
to the open connection, set CommandType to adCmdStoredProc (4) and
CommandText to the procedure name. Use CreateParameter and Parameters.Append
in driver order, with the return value first if present. adInteger,
adBigInt, adDouble, adSmallInt, adSingle, adBoolean, adDBDate, adVarBinary
and adVarWChar use bound parameters. Supply Size in
UTF-16 units for adVarWChar. Directions 1 through 4 correspond to input,
output, input/output and return value. Non-ODBC connections and calls
without a granted native transaction are rejected. Results are buffered
before outputs are exposed. No procedure discovery or Parameters.Refresh.

The Windows LocalDB test sqlserver_odbc_sales_output and SqlExcelProbe.cs
compare the first row (7), return code (17), updated integer (42) and
Unicode output (North) on both SQL Server drivers. The Windows comparison
uses Excel CopyFromRecordset and ADO automation. The desktop VBA scenario
checks parameter collection operations and denial on a local connection.

Test native_sql_transaction separately with a dedicated NATIVE252 DSN and
the same Changes schema as WRITE252. Use --ignored native_sql_transaction.
The two DSNs intentionally require different environment settings. For the
classic grant suite use --include-ignored --skip native_sql_transaction.
The MariaDB native test used multi-row INSERT, an expression UPDATE, a CTE
returning 40 and rollback. Both Windows SQL Server drivers and the Excel
ADO probe returned 40 for the equivalent arithmetic and CTE. The Windows
probe tests SQL execution directly, not the registration of a user DSN.

### Web and hosted JSON queries

No network access is granted by opening a workbook. For a trusted book
set IBIS_VBA_QUERY_BOOK as above and IBIS_VBA_WEB_URL to one exact
canonical HTTPS URL. An optional IBIS_VBA_WEB_BEARER token is sent only
on HTTPS. Never place secrets in an M expression, URL, log or workbook.
There are no redirects, cookies or ambient proxy credentials. Plain HTTP
is accepted only for literal 127.0.0.1 without a token. A request has
a 10-second timeout and a 4 MiB response limit. During an editor macro
session the preview and the final workbook update reuse each response.
At most four responses are retained per macro session, including pages.
IBIS_VBA_WEB_PAGES can list exact allowed continuation URLs, one per line.
Only same-origin continuations are followed. Cycles, missing grants and
excess pages fail the refresh without returning a partial table.

Supported sources are Table.FromRecords(Json.Document(Web.Contents(url)))
and OData.Feed(url) JSON value arrays. The OData adapter uses
the returned fields. Excel may add columns from service metadata. Compare
the explicit ID and Name projection in scripts/compare-vba-odata-252.ps1.
Use the public URL from that script for issue252_table_shift, without a
bearer token. For loopback, serve only the generated sales.json at /sales,
grant that exact URL and check there is one GET, none for /sales/other.
Compile scripts/WebExcelProbe.cs with the x64 .NET Framework csc.exe to
perform the equivalent Excel check. It runs a private loopback listener.
The loopback probe also tests the files field of a JSON object, using
Table.FromRecords(Json.Document(Web.Contents(url))[files]).

### OAuth grants for approved desktop sources

The existing exact workbook and resource grants remain mandatory. Never
set IBIS_VBA_WEB_BEARER together with OAuth. Provision secrets externally
for one isolated process. Do not store them in a workbook or shell history.

- IBIS_VBA_OAUTH_PROVIDER=microsoft-graph uses an Entra application with
  admin-approved minimal permissions. Set IBIS_VBA_OAUTH_TENANT to the tenant
  GUID and IBIS_VBA_OAUTH_CLIENT_ID and IBIS_VBA_OAUTH_CLIENT_SECRET.
  Only graph.microsoft.com is accepted. The application requests the Graph
  .default scope from the fixed Microsoft v2 token endpoint.
- IBIS_VBA_OAUTH_PROVIDER=google uses the client ID and secret above plus
  IBIS_VBA_OAUTH_REFRESH_TOKEN from a prior consent grant. It exchanges
  the grant at oauth2.googleapis.com. Use a read-only scope and a query
  selecting scalar fields, for example files(id,name) on the Drive API.
  The API host allowlist is in vba_web_query.rs. For nextPageToken the
  exact next URL with pageToken also needs IBIS_VBA_WEB_PAGES permission.

Each uncached fetch acquires a fresh access token. Desktop Google and Microsoft
delegated sessions serialize refresh requests and retain a rotated refresh token
only in process memory for the same issuer, provider, client and initial grant.
No replacement is written to disk. After restart, sign in again if the provider
has invalidated the original grant. Client registration is external.
For interactive consent, use a trusted desktop client with a loopback
redirect and a private test account. Set IBIS_VBA_QUERY_BOOK and
IBIS_VBA_WEB_URL as above, plus IBIS_VBA_OAUTH_CLIENT_ID. Choose one:

- IBIS_VBA_OAUTH_PROVIDER=google, a desktop client secret supplied via
  IBIS_VBA_OAUTH_CLIENT_SECRET and a Drive v3 files metadata URL.
- IBIS_VBA_OAUTH_PROVIDER=microsoft-delegated and a Graph /v1.0/me/drive/
  URL. For a work account set IBIS_VBA_OAUTH_TENANT to the tenant GUID.
  For personal OneDrive use IBIS_VBA_OAUTH_TENANT=consumers and a desktop
  client registered to accept personal Microsoft accounts. Set
  IBIS_VBA_OAUTH_CLIENT_ID to that application's ID, never the portal's ID.
  The choice applies to both PKCE and refresh. There is no automatic
  fallback between accounts. App-only grants still require a tenant GUID.
  Register the desktop app in a directory where you have permission to
  create applications. Signing in to OneDrive alone does not register it.

Run `cargo run --locked -p ibis-office-xlsx --example vba_oauth -- /absolute/path/to/ibisOffice`
(use ibisOffice.exe on Windows). Verify the executable path before use.
This separate helper uses S256 PKCE and a temporary loopback listener.
The launched process inherits the refresh grant via its environment.
Do not collect process dumps or environment logs. No token store is installed.

The token endpoint and resource must use HTTPS and redirects are disabled. Tests cover grant
encoding, rejection, token responses and continuation policy. Excel and
ibisOffice used anonymous loopback JSON for the payload comparison.
To verify a login without opening a workbook use
`cargo run --locked -p ibis-office-xlsx --example vba_oauth -- --verify`.
Only the provider and client settings above are needed. This mode checks
the authorization code, refreshes the grant, requests only the root ID
and prints no identifier or credentials. Tested with a Google desktop
client in testing mode against Google Drive. Microsoft Entra still needs
a separate registered application and interactive sign-in.

### Totals and saved table filters

Use scripts/compare-vba-filtered-tables-252.ps1 -Directory <scratch> -Prepare
with tableSource252.xlsx in that folder. Set IBIS_TABLE_252 to the folder
and IBIS_TOTALS_252=1, run issue252_table_shift and copy totals-*.xlsx,
live-filter.xlsx and multi-filter.xlsx back
to the scratch folder. Run the same script without -Prepare. Both native
and exported cases start from reopened files. Excel 16.0 build 20625
accepted eight operations and returned 1004 on filtered row shifts both
ways. The comparisons include row visibility, criteria, cell values,
table and filter ranges, and H2 formula and result. Immediately after
applying the filter in Excel, before saving, right insertion was also
rejected. The saved file allowed full-height right insertion.

The live case checks the immediate 1004 and the saved state. The second
case checks N* and a second field restricted to [10, 20), including
Criteria2. Both matched Excel 16.0 build 20625.

### Pivot row items

Run issue252_native252 with IBIS_NATIVE_252 pointing to the prepared
workbooks. Copy the four pivot-item-*.xlsx exports into that directory,
then run scripts/compare-vba-pivot-items-252.ps1 -Directory <scratch>.
In Excel 16.0 build 20625 deleting J2 or J3 hides an item. Inserting
creates a calculated item. All four comparisons passed. The fixture has
one row field and one data field.

For the additional layouts, run scripts/compare-vba-pivot-layouts-252.ps1
-Directory <scratch> -Prepare in a new directory. Set IBIS_DEEP_PIVOT_252
to that directory alongside IBIS_NATIVE_252. Run issue252_native252, then
copy the 14 deep-*.xlsx exports to the scratch directory. Repeat the script
without -Prepare. On Japanese Excel 16.0 build 20625, the 14 reopened
TableRange2 addresses and all displayed cell values matched. The two
selections spanning labels and data returned 1004. Cases cover compact
and tabular hierarchies, cross tabs and multiple measures. This compares
deletion of labels, not arbitrary relocation of value cells. For OLAP reads, see below.

### Review checks

Excel 16.0 build 20625 on Windows 11 ARM64 returned the same three sales
records as the macOS desktop app via Web.Contents. The loopback server
saw one request from the app, including preview and apply. On the public
OData sample both returned 0 Bread and 1 Milk when selecting ID and Name.
Without Table.SelectColumns, Excel used all seven schema fields even
when the URL selected only ID and Name. To reproduce, grant the exact
sibling schema with
`IBIS_VBA_ODATA_METADATA=https://services.odata.org/V4/OData/OData.svc/$metadata`
(quote the dollar sign literally). Set IBIS_FULL_FEED_252=1 for the
issue252_table_shift scenario. Compare scripts/compare-vba-odata-252.ps1
-FullFeed against the URL ending in `?$select=ID,Name&$top=2`, then
-AllFields against `?$top=2`. Both seven-column cases match, including
empty cells, numeric defaults and dates 33604 and 34973. Without this
grant only fields returned by the server are available. This handles
direct entity sets, local BaseType inheritance, namespace aliases, primitive
type definitions, enum text, Date and TimeOfDay. Empty feeds with approved
metadata retain their columns. Complex records and collections are kept as
JSON for explicit Table.ExpandRecordColumn and Table.ExpandListColumn steps.
Nested member types are not recursively coerced. Remote metadata references
are not followed. Rust tests cover inheritance, cycles and missing base types.

Run scripts/compare-vba-odata-252.ps1 separately with -Records and
-NestedTables for offline Excel probes. Both inputs produced A1:C5 in
Windows Excel 16.0 build 20625. Excel preserved sibling columns on empty
lists and empty nested tables. The M tests use the same expressions and
expected rows, including missing fields, nulls and renamed columns.
The desktop query step tests also cover serialized step and M round trips.
UTC dates use the 1900 date system. Continuation grants and cycle checks
use simulated responses.
No private tenant credentials were used.

The XLSX row-fit suite uses the public shared-border reproduction from
the 0.8.13 integration branch and the original Excel height measurements.
The additional check on test/editing/xlsx-sales.xlsx only runs where the
original workbook exists. It was not available in this checkout.


### Cached Excel Data Model pivots

Use an empty, private scratch directory shared by Windows Excel and the Rust
build. With Excel installed, run `scripts/compare-vba-cube-252.ps1 -Directory <scratch>`
in Windows PowerShell. Set IBIS_CUBE_252 to the local path to that directory.
Run the following commands in order (the runtime consumes the first export):

```sh
cargo test --locked -p ibis-office-xlsx --lib excel_cube_snapshot_roundtrip -- --ignored
cargo test --locked -p ibis-vba-runtime --lib excel_cube_vba -- --ignored
```

Run the PowerShell probe again with -Reopen. Set IBIS_CUBE_RESAVED to the
full path to cube-excel.xlsx and repeat both Rust commands. The export test
writes cube-host.json and cube-out.xlsx in the scratch directory.

The Windows 11 ARM64 comparison used Excel 16.0 build 20625. A worksheet
cache reported OLAP false and the linked model true. After editing A10 to
252, exporting, reopening and saving in Excel, and reimporting, all five
cube fields survived. GetPivotData returned 16 overall, 7 for East and 9
for West. An attempted partial deletion at E2 raised 1004. GetPivotData resolves visible cached members. Ambiguous coordinates fail.
For an explicit XMLA refresh, see below.

### Typed result and parameter checks

Use the disposable LocalDB procedure and scripts/SqlExcelProbe.cs with each
driver as above. The legacy SQL Server driver exposes DATE as text and
ODBC Driver 17 exposes a date. Compare field types as well as Excel cells.
Binary reads distinguish NULL, an empty byte array and embedded zeroes.
The per-value read limit is 65,536 bytes subject to the recordset budget.
Variable binary parameters have a declared size of 1 through 65,535 bytes.
Oversized or truncated results are errors. The procedure checks 00-80-00-FF,
Boolean true, SmallInt -10 and Single 6.5 alongside the existing scalar
outputs. The leap-day input 2024-02-29 returns 2024-03-01. The legacy
driver refused the native DATE binding. The Rust adapter binds ISO text
and returns a VBA Date. ADO used adVarWChar on that driver and adDBDate
on Driver 17. These checks do not cover all vendor-specific SQL types.

### Five opt-in checks

* Build scripts/AccessOpenProbe252.cs with the .NET Framework x64 C# compiler
  and /platform:x64 on a Windows machine with ACE DAO. Run the executable
  with a new writable .accdb path. After OPEN, point IBIS_ACCESS_OPEN_FILE and
  IBIS_ACCESS_BIG_FILE at the shared file and run
  `cargo test --locked -p ibis-doc-model --lib query::tests_access -- --ignored`.
  The DAO process holds the database for up to five minutes or until a sibling
  file with .close appended appears. Both checks passed with 1,000,000 rows
  and sum 499999500000.
* `IBIS_TOUCH_PROFILE=platform cargo test --locked -p ibis-office-base --lib touch_mode -- --ignored`
  exercises the three alternative policy checks (target size, timing, hover).
  Run the ordinary suite without the variable for product defaults. These
  Rust policy checks do not exercise physical phone hardware.


### XMLA refresh and external provider comparison

RefreshTable and PivotCache.Refresh can request XMLA Execute for an existing
two-axis numeric pivot. This is opt-in. Set IBIS_VBA_QUERY_BOOK to the
canonical absolute file path, IBIS_VBA_WEB_URL to the exact XMLA endpoint,
and IBIS_VBA_XMLA_BINDING to the JSON object illustrated by CONFIG in
scripts/compare-vba-xmla-252.py. Use only an operator-reviewed read-only MDX
statement and a dedicated least-privilege identity. The binding includes
the sheet, pivot, catalog, statement, ordered unique names for both tuple
axes and expected worksheet labels. Never put secrets in the binding.
No connection string or statement is taken from a workbook. The HTTP client
uses the web grant, disables redirects, caps the response at 4 MiB and
only accepts cleartext HTTP on literal IPv4 loopback. Remove all grants
afterward. A preview and final application share one response.

Run the Python probe from the scratch directory containing the Japanese
Excel cube321.xlsx fixture, with Windows 11 running in Parallels. The
single-use loopback adapter runs a fixed MDX query against the private
Windows Excel Data Model and wraps the values in an XMLA test response.
The doubled amounts were East 14, West 18 and total 32. The preview and
saved workbook matched. This tests the transport and local MDX engine,
not a production SSAS endpoint, server authentication or refresh of the
embedded model itself. Refresh refuses changes in layout, missing target
cells, overlapping formulas, non-numeric results and ambiguous coordinates.
It does not rebuild the underlying model. A subsequent Excel refresh may
therefore replace displayed values.

### Pivot selection, range search and scalar comparison

1. Generate cross.xlsx with scripts/compare-vba-pivot-layouts-252.ps1
   -Prepare. Set IBIS_CROSS_252 to the fixture directory. Run
   `cargo test --locked -p ibis-office-xlsx --lib excel_cross_axis_deletions -- --ignored`.
   Repeat the PowerShell probe with -AxisOnly. Excel and the exported
   sheets matched at K2, L2 and J3:L3 (totals 22, 8, 24). K2:L2, K3,
   K3:L3, K2:K3 and K2:L4 were rejected. Removing a label filters the
   corresponding axis. It does not physically split a cache or pivot.
2. Windows Excel 16.0 build 20625 was the oracle for seven Find results,
   eight wildcard replacements, A1/R1C1 and external addresses, CountLarge
   and Intersect. The tests are in range_find.rs and
   range_address.rs. Search state is local to one host. Searches use
   populated snapshot cells, not rendered text or formatting criteria.
3. The LocalDB procedure now tests GUID and decimal(19,4) in/out including
   1234.5678 + 0.0001. Field tests distinguish money from decimal, and
   check GUID, time, datetimeoffset, XML and datetime2. SQL Server's legacy
   driver returned text for the last four. Driver 17 returned byte arrays
   for time, datetimeoffset and XML, and a Date for datetime2. These
   results are driver-specific. Unknown provider types are not guaranteed
   lossless. Numeric parameter precision/scale overflow is rejected.


### Noncontiguous ranges and SpecialCells

The Windows Excel comparison included eight Union pairs. A1:B2 with B2:C3
kept two areas and counted eight cells. A1:B2 with C1:C2 became A1:C2.
The Area enumeration and cell enumeration are distinct. A 2-by-2 array
assigned to A1:B2,D2:E3 repeated in both rectangles, including in Excel.
The host validates all targets, and restores the preview and pending edits
if a later value assignment fails. Tests also cover cross-area Intersect,
constants, formulas, blanks (within used bounds), visible cells and 1004
when no cells match. Run the runtime library tests filtered by
`excel_host::areas`. Noncontiguous ranges do not implement every member
of a single rectangle. The implementation limits area count to 1,024,
multi-area writes to 65,536 cells and blank scans to one million cells.

The new Windows driver comparisons used disposable SQL Server LocalDB
instances, ACE file fixtures and MySQL ANSI / Unicode drivers connected
to a private MariaDB instance. Three additional ODBC permission and
transaction tests ran on macOS with an isolated socket-only MariaDB.
Windows PowerShell file execution was restricted. The pivot script parsed
successfully and the operations were compared using Excel COM directly.

### Host-scoped current directory

`CurDir` and `CurDir$` return the canonical folder of the authorized workbook.
This deliberately differs from Excel's process working directory. No folder
is exposed without authorization (70), and another drive is unavailable (68).
The Windows tests cover both the default call and a matching drive letter.

### Signed and unsigned ODBC integers

Use a disposable MariaDB schema and a read-only DSN named UNSIGNED252 with
SELECT permission on the following fixture. Set IBIS_VBA_READONLY_DSNS to
UNSIGNED252 for this test process only.

```sql
CREATE TABLE Widths(Id INT PRIMARY KEY, A TINYINT, B TINYINT UNSIGNED,
    C SMALLINT UNSIGNED, D INT UNSIGNED, E BIGINT UNSIGNED);
INSERT INTO Widths VALUES (1,-128,255,65535,4294967295,18446744073709551615),
    (2,NULL,NULL,NULL,NULL,NULL);
```

Run `cargo test --locked -p ibis-vba-runtime --features odbc --lib -- --ignored unsigned_odbc_metadata_and_values`.
The test checks ADO field types 16–19 and 21, exact values and SQL NULLs.
Unsigned 64-bit results use VBA Decimal to preserve values above i64::MAX.
Tested with MariaDB 12.3.2 and MariaDB Connector/ODBC 3.2.10 on macOS.
The Windows run covered conversion boundaries without this MariaDB DSN.
This change concerns result columns, not parameter binding.

### Pivot range and deletion comparisons

On Windows 11 ARM64, Excel 16.0 build 20625, the 21 AxisOnly cases gave
10 matching saved reports (extent and every cell) and 11 matching refusals.
Excel rejects disjoint deletions such as J3,J5. Deleting J3:K4 hides the
first two row items even though the selection stops inside the data band.
K1 and K1:L1 remove the column field. Neither operation creates a second cache.

The runtime test native_excel_pivot_ranges checks seven range properties for
each of eight Excel layouts, including the compact and tabular fixtures, both
orientations of the values axis, an empty axis and a single report filter.
The layout travels with the sheet snapshot. Wrapped report filters and
arbitrary provider-managed OLAP axes have not been compared.

The eight previously omitted Windows tests ran on 491bab42. excel_odbc_sales
passed on Excel, Access, Text and dBASE. sqlserver_odbc_sales and
sqlserver_odbc_sales_output each passed with SQL Server and Driver 17.
approved_database, write_transaction and native_sql_transaction passed
on isolated LocalDB. mysql_odbc_sales and unsigned_odbc_metadata_and_values
passed on both MySQL ODBC 8.0 ANSI and Unicode against MariaDB 10.11.20.

### Binary file updates and parameter regression

Open for Binary and Random must preserve untouched bytes. For explicit access
and default access, Excel returned 8:1:7:8 and 07-00-2A-00-3F-00-0A-00 after
updating two records. See scripts/compare-vba-file-update-252.ps1 and
binary_and_random_updates_preserve_untouched_bytes. COM ran the VBA in
disposable workbooks. Both PowerShell files passed the Windows parser.
No execution policy was changed. Filesystem checks still apply. A host
without update permission may provide read access for implicit opens.

The Windows runtime suite passed all 36 distinct tests (27 default, 9
explicit fixture tests). Both SQL Server drivers passed #IbisWidths and
#IbisTimes. The server used decimal(20,0) to transport the unsigned 64-bit
boundary. The two MySQL drivers queried actual MariaDB unsigned columns.
These do not establish universal driver support. Temporary user DSNs were
removed. macOS passed 435 ibis-vba tests, 32 runtime tests including ODBC
and 232 XLSX library tests (229 default plus three explicit fixtures).
The XMLA proxy obtained 14, 18 and 32 from the private Windows Excel model.
No independent SSAS server was involved.

### Field metadata, file sharing and rectangular pivot edits

On Windows 11 ARM64, the 64-bit SQL Server and ODBC Driver 17 tests checked
DefinedSize, ActualSize, Precision and NumericScale against MSDASQL.
SQL XML includes its UTF-16 BOM in the byte array but excludes it from
ActualSize. A non-XML BLOB beginning with the same bytes is unchanged.
Unknown variable widths return -1. For narrow text whose code page cannot
be established, ActualSize also returns -1 instead of counting UTF-8 bytes.

Windows Excel returned 70:0, 0:70, 70:70 and 0:0 for a second binary
reader and writer under Lock Read, Lock Write, Lock Read Write and Shared.
A sequential input followed by a binary open yielded 55. Tests cover
project-level contention, Close and Windows sharing flags. Non-Windows
systems do not enforce those flags against other processes.

Generate the isolated fixtures with compare-vba-pivot-layouts-252.ps1
-Prepare. Set IBIS_CROSS_252 to that directory and run the ignored
excel_cross_all_rectangles and excel_multiple_measure_deletions tests.
Compare the results with -AllRectangles and -MeasuresOnly respectively,
each from a clean test directory. The Windows comparison used private Excel
COM workbooks with the equivalent operations, without changing PowerShell
policy. Of 210 rectangular ShiftUp deletions in J1:M6, 170 were refused and
39 retained the report with matching extents and every cell after reopening.
The last case removed the report. Re-query the sheet's PivotTables.Count
after removal instead of using the stale COM object. The source cells
remained present. A second fixture with Sum and Count matched all 11
tested selections, including removal of just the first measure.

The whole-report path preserves workbook caches and refuses OLAP, report
filters and PivotChart workbooks. Arbitrary independent cache splitting,
unseen layouts and external providers are not covered by these comparisons.

### Multi-area rows, columns and offsets

Run the ibis-vba-runtime library test excel_area_projections_and_offset_bounds.
In a disposable Windows Excel workbook, Range("E6:F7,B2:C4").Rows
enumerated E6:F6, E7:F7, B2:C2, B3:C3 and B4:C4 in that order. For
B2:C4,E6:F7 the Rows and Columns addresses retained both areas while
their counts were 3 and 2. Columns.Item("B") is relative to the first
area. EntireRow on B2:C4,E4:F6 retained both 2:4 and 4:6, including
the shared row. Offset(-1,0) on B2,A1 raised 1004. Multi-area Resize
also raised 1004 and remains rejected.

The macOS runtime suite passed 36 tests across two isolated ODBC runs.
The Windows x64 runtime on Windows 11 ARM64 passed 31 default tests and
the separately enabled cube test. The other eight database fixture
tests were not rerun on Windows for this range change.
