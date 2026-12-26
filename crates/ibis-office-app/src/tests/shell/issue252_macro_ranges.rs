// SPDX-License-Identifier: AGPL-3.0-only
// Copyright (c) ibis inc.
// Additional terms under AGPL-3.0 section 7(b): see NOTICE.

//! GitHub issue #252: a macro changes the sheet and the cells it names, and nothing else
//! (`tasks/doc/test-design/issue252-0814-macro-ranges.md`). Every scenario compares all the cells of all the sheets, the hidden ones too.

use std::collections::BTreeMap;

use ibis_doc_model::{CellEdit, CellInput, CellRange, CellValue, Command, ShapeId, ShapeKind, Sheet, SheetCommand, SlideId, StyleChange};
use ibis_office_xlsx::ext::*;
use ibis_office_xlsx::vba_bridge::{self, VbaRunError};
use ibis_office_xlsx::vba_loader::{self, VbaCallError, VbaRuntime};
use ibis_office_xlsx::vba_ui::VbaUserFormControl;
use serde_json::json;

use super::Scenario;

const DIR: &str = "test/fixtures/issue252-macro-ranges";
/// The books whose shown worksheets are Data and Summary, whatever is before, between and after them.
const BOOKS: [&str; 7] = ["plain", "hidden-first", "hidden-middle", "hidden-last", "hidden-two", "very-hidden-first", "chart-first"];
const SHOWN: [&str; 2] = ["Data", "Summary"];

pub(crate) fn all() -> Vec<(&'static str, fn())> {
    let mut cases: Vec<(&'static str, fn())> = vec![
        (
            "shell::issue252_ranges_a1_a_sheet_is_read_and_written_by_its_name",
            a1_by_name,
        ),
        (
            "shell::issue252_ranges_a2_the_active_sheet_is_the_one_shown",
            a2_active_sheet,
        ),
        (
            "shell::issue252_ranges_a3_rows_names_and_deletion_reach_the_named_sheet",
            a3_structure,
        ),
        (
            "shell::issue252_ranges_a4_an_added_sheet_takes_its_own_cells",
            a4_added_sheet,
        ),
        (
            "shell::issue252_ranges_a5_the_first_sheet_by_number",
            a5_by_number,
        ),
        (
            "shell::issue252_ranges_b1_partial_cell_shifts",
            b1_cell_shifts,
        ),
        (
            "shell::issue252_ranges_b2_nothing_moves_when_the_macro_goes_on_after_the_error",
            b2_resume_next,
        ),
        ("shell::issue252_ranges_b5_chart", b5_chart),
        ("shell::issue252_ranges_b4_legacy_array", b4_legacy_array),
        ("shell::issue252_ranges_b3_whole_rows_and_columns_are_inserted_and_deleted", b3_whole_lines),
        ("shell::issue252_ranges_c1_clearing_reaches_every_used_cell", c1_clear_all),
        ("shell::issue252_ranges_c2_clearing_keeps_or_takes_the_format", c2_formats),
        ("shell::issue252_ranges_c3_cells_written_by_the_same_macro_are_cleared", c3_same_macro),
        ("shell::issue252_ranges_n1_a_number_counts_the_hidden_sheets", n1_number_counts_hidden),
        ("shell::issue252_ranges_n2_hidden_cell_edits_and_atomic_refusal", n2_hidden_cells),
        ("shell::issue252_ranges_n3_a_sheet_is_added_before_the_active_one_with_a_free_name", n3_added_place_and_name),
        ("shell::issue252_ranges_n4_a_sheet_is_added_beside_the_one_named", n4_added_beside),
        ("shell::issue252_ranges_h1_what_the_book_cannot_take_is_refused", h1_refused),
        ("shell::issue252_ranges_h2_a_threaded_comment_is_never_lost_silently", h2_threaded_comment),
        ("shell::issue252_ranges_h3_activate_and_select_are_followed", h3_activate),
        ("shell::issue252_ranges_r1_a_recorded_macro_names_the_edited_sheet", r1_recorder),
        ("shell::issue252_ranges_f1_a_form_that_cannot_write_says_so", f1_form),
        ("shell::issue252_ranges_w1_a_held_sheet_stays_the_same_sheet", w1_held_sheet),
        ("shell::issue252_ranges_w2_a_held_deleted_sheet_is_an_error", w2_held_deleted),
        ("shell::issue252_ranges_k1_a_code_name_is_the_files", k1_code_name),
        ("shell::issue252_ranges_k2_code_names_follow_structural_edits", k2_code_name_after_change),
        ("shell::issue252_ranges_k3_a_sheet_without_a_code_name_has_none", k3_no_code_name),
        ("shell::issue252_ranges_w3_a_name_of_a_deleted_sheet_is_an_error", w3_name_of_deleted),
        ("shell::issue252_ranges_v1_a_text_given_to_value_is_read_as_excel_does", v1_value_text),
        ("shell::issue252_ranges_p1_a_held_range_follows_its_cells", p1_held_ranges),
        ("shell::issue252_ranges_p2_for_each_over_rows_deleted_on_the_way", p2_for_each_deleting),
        ("shell::issue252_ranges_j1_sort_and_autofill_preserve_formulas", j1_sort_autofill),
        ("shell::issue252_ranges_j7_hidden_save", j7_hidden_save),
        ("shell::issue252_ranges_j6_readonly_xlsx", j6_readonly_xlsx),
        ("shell::issue252_ranges_j5_visibility", j5_visibility),
        ("shell::issue252_ranges_j4_locked", j4_locked),
        ("shell::issue252_ranges_j3_matrix_and_paste", j3_matrix_and_paste),
        ("shell::issue252_ranges_j2_a_formula_never_becomes_its_value_silently", j2_formulas_kept),
    ];
    if std::env::var_os("IBIS_NATIVE_252").is_some() {
        cases.push(("shell::issue252_native252", native252));
    }
    if std::env::var_os("IBIS_LINK_252").is_some() {
        cases.push(("shell::issue252_links252", links252));
    }
    cases.push(("shell::issue252_chart_catalog", chart_catalog));
    if std::env::var_os("IBIS_ADO_252").is_some() {
        cases.push(("shell::issue252_ado252", ado252));
    }
    if std::env::var_os("IBIS_TABLE_252").is_some() {
        cases.push(("shell::issue252_table_shift", table_shift));
    }
    cases.push(("shell::issue252_queries252", queries252));
    cases
}

// Query-editor sources store display names. Refresh the selected fixture
// through the runtime and check the resulting cells and both undo steps.
fn selected_source(s: &mut Scenario, rt: &VbaRuntime, path: &std::path::Path) {
    use ibis_doc_model::query::{Query, Source};
    let name = path.file_name().unwrap().to_str().unwrap().to_owned();
    let source = match path.extension().unwrap().to_str().unwrap() {
        "json" => Source::JsonArray { name, key: None },
        "jsonl" => Source::JsonLines { name },
        "avro" => Source::Avro { name },
        "arrow" => Source::ArrowIpc { name },
        "sqlite" => Source::Sqlite { name, table: "Data".into() },
        "parquet" => Source::Parquet { names: vec![name], columns: vec![] },
        "tsv" => Source::Delimited { name, encoding: "UTF-8".into(), delimiter: Some('\t'), start_row: 1, headers: true },
        other => panic!("Unknown fixture {other}"),
    };
    let mut q = Query::new("External", source);
    q.output = Some("Data".into());
    let before = book(s);
    s.update(|e, _, cx| {
        e.document.execute(vec![Command::Sheet(SheetCommand::SetQueries {
            queries: vec![q],
            parameters: vec![],
        })]).unwrap();
        cx.notify();
    });
    s.settle();
    run(s, rt, "    ThisWorkbook.Queries(1).Refresh").unwrap_or_else(|e| panic!("{}: {e:?}", path.display()));
    let output = book(s);
    let cells = &output["Data"];
    let column = |header: &str| {
        cells.iter().find_map(|(&(r, c), v)| (r == 0 && v == &text(header)).then_some(c))
            .unwrap_or_else(|| panic!("{}: {cells:?}", path.display()))
    };
    let (teams, amounts) = (column("Team"), column("Amount"));
    assert_eq!(cells.len(), 8, "{}: {cells:?}", path.display());
    for (row, team, amount) in [(1, "North", 6), (2, "South", 9), (3, "North", 10)] {
        assert_eq!(cells[&(row, teams)], text(team));
        let value = &cells[&(row, amounts)];
        assert!(value == &number(amount as f64) || value == &text(&amount.to_string()), "{}: {cells:?}", path.display());
    }
    undo(s);
    undo(s);
    assert_eq!(book(s), before);
}

fn table_shift() {
    let dir = std::path::PathBuf::from(std::env::var_os("IBIS_TABLE_252").unwrap());
    if std::env::var_os("IBIS_TOTALS_252").is_some() {
        let rt = runtime();
        for kind in ["plain", "filter"] {
            let mut test = Scenario::open(dir.join(format!("sales267{kind}.xlsx")).to_str().unwrap());
            test.settle();
            let initial = book(&mut test);
            if kind == "plain" {
                run(&mut test, &rt, r#"    Range("C3:D6").AutoFilter Field:=1, Criteria1:="North"
    If Not Rows(5).Hidden Then Err.Raise 9
    On Error Resume Next
    Range("D3:D6").Insert Shift:=xlToRight
    Dim e As Long
    e = Err.Number
    On Error GoTo 0
    If e <> 1004 Then Err.Raise 5"#).unwrap();
                test.save_as("live-filter.xlsx");
                undo(&mut test);
                assert_eq!(book(&mut test), initial);
                run(&mut test, &rt, r#"    Range("C3:D6").AutoFilter Field:=1, Criteria1:=Array("South"), Operator:=xlFilterValues
    If Not Rows(4).Hidden Then Err.Raise 11
    Range("C3:D6").AutoFilter Field:=1, Criteria1:="N*"
    Range("C3:D6").AutoFilter Field:=2, Criteria1:=">=10", Operator:=xlAnd, Criteria2:="<20"
    If Not Rows(5).Hidden Then Err.Raise 12
    If Rows(4).Hidden Then Err.Raise 13"#).unwrap();
                test.save_as("multi-filter.xlsx");
                undo(&mut test);
                assert_eq!(book(&mut test), initial);
            }
            for (action, op) in [
                ("insert", r#"Range("D3:D6").Insert Shift:=xlToRight"#),
                ("drop", r#"Range("C4").Delete Shift:=xlToLeft"#),
                ("ref", r#"Range("D4").Delete Shift:=xlToLeft"#),
                ("down", r#"Range("C4:D4").Insert Shift:=xlDown"#),
                ("up", r#"Range("C4:D4").Delete Shift:=xlUp"#),
            ] {
                let result = run(&mut test, &rt, &format!("    {op}"));
                if kind == "filter" && matches!(action, "down" | "up") {
                    assert!(result.is_err(), "{kind} {action}");
                } else {
                    result.unwrap();
                    test.save_as(&format!("totals-{kind}-{action}.xlsx"));
                    undo(&mut test);
                }
                assert_eq!(book(&mut test), initial);
            }
        }
    }
    let mut oracle = Scenario::open(dir.join("tableAfter252.xlsx").to_str().unwrap());
    oracle.settle();
    let expected = book(&mut oracle);
    drop(oracle);
    let rt = runtime();
    let mut excel = Scenario::open(dir.join("queryOracle252.xlsx").to_str().unwrap());
    excel.settle();
    run(
        &mut excel,
        &rt,
        r#"    If ThisWorkbook.Queries(1).Name <> "ByTeam" Then Err.Raise 15
    ThisWorkbook.Queries(1).Refresh"#,
    )
    .unwrap();
    drop(excel);
    let mut s = Scenario::open(dir.join("tableSource252.xlsx").to_str().unwrap());
    s.settle();
    let before = book(&mut s);
    run(
        &mut s,
        &rt,
        r#"    Dim q As Object
    Set q = ThisWorkbook.Queries.Add("ByTeam", "let Source = Excel.CurrentWorkbook(){[Name=""SalesTable""]}[Content], Pick = Table.FirstN(Source, 1) in Pick")
    q.Refresh"#,
    )
    .unwrap();
    s.save_as("query252.xlsx");
    let native = ibis_ooxml::Package::open(std::fs::read(s.dir().join("query252.xlsx")).unwrap()).unwrap();
    assert!(
        native
            .names()
            .any(|n| n.starts_with("customXml/item") && String::from_utf8_lossy(&native.read(n).unwrap()).contains("DataMashup"))
    );
    undo(&mut s);
    if let Some(file) = std::env::var_os("IBIS_VBA_QUERY_FILES") {
        for path in std::env::split_paths(&file) {
            let path = path.to_str().unwrap();
            if !path.ends_with(".csv") && !path.ends_with(".xlsx") {
                selected_source(&mut s, &rt, std::path::Path::new(path));
                continue;
            }
            let m = if path.ends_with(".csv") {
                format!(r#"let Source = Csv.Document(File.Contents("{path}"),[Delimiter=",", Columns=2, Encoding=65001, QuoteStyle=QuoteStyle.Csv]) in Source"#)
            } else {
                format!(r#"let Source = Excel.Workbook(File.Contents("{path}"), null, true), Data = Source{{[Item="Data",Kind="Sheet"]}}[Data] in Data"#)
            };
            let code = format!("    ThisWorkbook.Queries.Add \"External\", \"{}\"\n    ThisWorkbook.Queries(1).Refresh", m.replace('"', "\"\""));
            assert!(run(&mut s, &rt, &code.replace(path, "not-approved.csv")).is_err());
            run(&mut s, &rt, &code).unwrap();
            s.with(|editor, _| {
                let pres = editor.presentation();
                let wb = pres.workbook.as_ref().unwrap();
                let result = ibis_doc_model::query::result_of(pres, &wb.queries[0], &wb.queries, &wb.query_parameters, 0).unwrap();
                assert_eq!(result.rows.len(), 4);
                assert_eq!(result.columns.len(), 2);
                for (row, (team, amount)) in result.rows[1..].iter().zip([("North", 6), ("South", 9), ("North", 10)]) {
                    assert_eq!(row[0], CellValue::Text(team.into()));
                    assert_eq!(row[1], if path.ends_with(".csv") { CellValue::Text(amount.to_string()) } else { CellValue::Number(amount as f64) });
                }
            });
            undo(&mut s);
        }
    }
    if let Ok(url) = std::env::var("IBIS_VBA_WEB_URL") {
        let odata = url.starts_with("https://services.odata.org/");
        let expr = if odata {
            format!(r#"OData.Feed(""{url}"")"#)
        } else if url.ends_with("/files") {
            format!(r#"Table.FromRecords(Json.Document(Web.Contents(""{url}""))[files])"#)
        } else {
            format!(r#"Table.FromRecords(Json.Document(Web.Contents(""{url}"")))"#)
        };
        let full_feed = odata && std::env::var_os("IBIS_FULL_FEED_252").is_some();
        let step = if odata && !full_feed { r#", Pick = Table.SelectColumns(Source,{""ID"",""Name""}) in Pick"# } else { " in Source" };
        let code = format!(r#"    ThisWorkbook.Queries.Add "Remote", "let Source = {expr}{step}""#);
        assert!(run(&mut s, &rt, &code.replace(&url, &format!("{url}/other"))).is_err());
        run(&mut s, &rt, &code).unwrap();
        s.update(|e, _, cx| {
            let mut queries = e.presentation().workbook.as_ref().unwrap().queries.clone();
            queries[0].output = Some("Data".into());
            e.document.execute(vec![Command::Sheet(SheetCommand::SetQueries {queries, parameters: vec![]})]).unwrap();
            cx.notify();
        });
        s.settle();
        run(&mut s, &rt, "    ThisWorkbook.Queries(1).Refresh").unwrap();
        let data = book(&mut s);
        let cells = &data["Data"];
        if full_feed {
            for (i, header) in ["ID","Name","Description","ReleaseDate","DiscontinuedDate","Rating","Price"].iter().enumerate() {
                assert_eq!(cells[&(0, i as u32)], text(header));
            }
            for (row, name, description, date, rating, price) in [(1,"Bread","Whole grain bread",33604.,4.,2.5),(2,"Milk","Low fat milk",34973.,3.,3.5)] {
                assert_eq!(cells[&(row, 0)], number((row-1) as f64));
                assert_eq!(cells[&(row, 1)], text(name));
                assert!(!cells.contains_key(&(row,4)));
                if url.contains("$select=") {
                    assert!(!cells.contains_key(&(row,2)) && !cells.contains_key(&(row,3)));
                    assert_eq!(cells[&(row,5)], number(0.));
                    assert_eq!(cells[&(row,6)], number(0.));
                } else {
                    assert_eq!(cells[&(row,2)], text(description));
                    assert_eq!(cells[&(row,3)], number(date));
                    assert_eq!(cells[&(row,5)], number(rating));
                    assert_eq!(cells[&(row,6)], number(price));
                }
            }
        } else if odata {
            assert_eq!(cells.len(), 6);
            assert_eq!(cells[&(0, 0)], text("ID"));
            assert_eq!(cells[&(0, 1)], text("Name"));
            assert_eq!(cells[&(1, 0)], number(0.0));
            assert_eq!(cells[&(2, 0)], number(1.0));
            assert_eq!(cells[&(1, 1)], text("Bread"));
            assert_eq!(cells[&(2, 1)], text("Milk"));
        } else {
            assert_eq!(cells.len(), 8);
            for (row, team, amount) in [(1, "North", 6.0), (2, "South", 9.0), (3, "North", 10.0)] {
                assert_eq!(cells[&(row, 0)], text(team));
                assert_eq!(cells[&(row, 1)], number(amount));
            }
        }
        undo(&mut s);
        undo(&mut s);
        undo(&mut s);
        assert_eq!(book(&mut s), before);
    }
    assert!(run(&mut s, &rt, r#"    Range("D4").Insert Shift:=xlToRight"#).is_err());
    assert!(run(&mut s, &rt, r#"    Range("C4").Insert Shift:=xlDown"#).is_err());
    for (op, file) in [
        (r#"Range("C4:D4").Insert Shift:=xlDown"#, "body-insert.xlsx"),
        (r#"Range("C4").Delete Shift:=xlUp"#, "body-delete.xlsx"),
        (r#"Range("C4:D5").Delete Shift:=xlUp"#, "body-empty.xlsx"),
        (r#"Range("D3:D5").Insert Shift:=xlToRight"#, "col-insert.xlsx"),
        (r#"Range("C4").Delete Shift:=xlToLeft"#, "col-delete.xlsx"),
        (r#"Range("D4").Delete Shift:=xlToLeft"#, "col-error.xlsx"),
    ] {
        run(&mut s, &rt, &format!("    {op}")).unwrap();
        s.save_as(file);
        undo(&mut s);
        assert_eq!(book(&mut s), before);
    }
    assert!(run(&mut s, &rt, r#"    Range("C1").Insert Shift:=xlDown"#).is_err());
    assert_eq!(book(&mut s), before);
    run(
        &mut s,
        &rt,
        r#"    Range("C1:D1").Insert Shift:=xlDown
    Range("B4:B6").Insert Shift:=xlToRight
    If Range("E5").Value <> 16 Then Err.Raise 5"#,
    )
    .unwrap();
    assert_eq!(book(&mut s), expected);
    undo(&mut s);
    assert_eq!(book(&mut s), before);
    run(
        &mut s,
        &rt,
        r#"    Range("C1:D1").Insert Shift:=xlDown
    Range("B4:B6").Insert Shift:=xlToRight"#,
    )
    .unwrap();
    s.save_as("shift-table.xlsx");
    let xml = ibis_ooxml::Package::open(std::fs::read(s.dir().join("shift-table.xlsx")).unwrap())
        .unwrap()
        .read("xl/tables/table1.xml")
        .unwrap();
    assert!(String::from_utf8_lossy(&xml).matches("D4:E6").count() >= 2);
    s.reload_saved();
    s.settle();
    assert_eq!(book(&mut s), expected);
}

fn queries252() {
    let rt = runtime();
    let mut s = open("plain");
    run(
        &mut s,
        &rt,
        r#"    Dim q As Object
    Set q = ThisWorkbook.Queries.Add("Sales", "let Source = #table({}, {}) in Source")
    If q.Name <> "Sales" Then Err.Raise 9
    If ThisWorkbook.Queries.Count <> 1 Then Err.Raise 10
    q.Refresh"#,
    )
    .unwrap();
    run(
        &mut s,
        &rt,
        r#"    Dim q As Object
    Set q = ThisWorkbook.Queries("Sales")
    If Len(q.Formula) = 0 Then Err.Raise 11
    q.Formula = "let Data = #table({}, {}) in Data"
    ThisWorkbook.RefreshAll
    q.Delete
    If ThisWorkbook.Queries.Count <> 0 Then Err.Raise 12"#,
    )
    .unwrap();
    undo(&mut s);
    run(&mut s, &rt, r#"    If ThisWorkbook.Queries(1).Name <> "Sales" Then Err.Raise 13"#).unwrap();
    assert!(run(&mut s, &rt, r#"    ThisWorkbook.Queries.Add "Sales", "invalid""#).is_err());
    assert!(run(&mut s, &rt, r#"    ThisWorkbook.Queries.Add "Invalid", "not a query""#).is_err());
}

fn ado252() {
    let dir = std::path::PathBuf::from(std::env::var_os("IBIS_ADO_252").unwrap());
    let mut oracle = Scenario::open(dir.join("salesOut252.xlsx").to_str().unwrap());
    oracle.settle();
    let expected = book(&mut oracle);
    drop(oracle);
    let rt = runtime();
    let mut s = open("plain");
    let before = book(&mut s);
    std::fs::copy(dir.join("sales252.xlsx"), s.dir().join("sales252.xlsx")).unwrap();
    std::fs::copy(dir.join("sales252.sqlite"), s.dir().join("sales252.sqlite")).unwrap();
    for (source, table) in [
        (
            r#"Provider=Microsoft.ACE.OLEDB.12.0;Data Source=sales252.xlsx;Extended Properties=""Excel 12.0 Xml;HDR=YES;IMEX=1"";"#,
            "[Data$]",
        ),
        ("Data Source=sales252.sqlite", "Data"),
    ] {
        run(
            &mut s,
            &rt,
            &format!(
                r#"    Dim c As Object, rs As Object, n As Long
    Set c = CreateObject("ADODB.Connection")
    c.Open "{source}"
    Dim cmd As Object, par As Object
    Set cmd = CreateObject("ADODB.Command")
    Set cmd.ActiveConnection = c
    cmd.CommandType = adCmdStoredProc
    cmd.CommandText = "dbo.Total"
    Set par = cmd.CreateParameter("amount", adInteger, adParamInputOutput, 4, 35)
    cmd.Parameters.Append par
    cmd.Parameters.Append cmd.CreateParameter("label", adVarWChar, adParamOutput, 32)
    If cmd.Parameters.Count <> 2 Then Err.Raise 20
    If cmd.Parameters("AMOUNT").Value <> 35 Then Err.Raise 21
    par.Value = 42
    If cmd.Parameters.Item(0).Value <> 42 Then Err.Raise 22
    If cmd.Parameters(1).Size <> 32 Then Err.Raise 23
    On Error Resume Next
    cmd.Execute
    n = Err.Number
    On Error GoTo 0
    If n <> 70 Then Err.Raise 24
    cmd.Parameters.Delete "amount"
    If cmd.Parameters.Count <> 1 Then Err.Raise 25
    n = 42
    Set rs = c.Execute("SELECT Team, SUM(Amount) AS Total FROM {table} GROUP BY Team ORDER BY Team", n, adCmdText)
    If n <> -1 Then Err.Raise 19
    If rs.Fields.Count <> 2 Then Err.Raise 5
    If rs.Fields(0).Value <> "North" Then Err.Raise 6
    If rs.Fields("Total").Value <> 16 Then Err.Raise 7
    n = Range("B2").CopyFromRecordset(rs)
    If n <> 2 Then Err.Raise 8
    If Not rs.EOF Then Err.Raise 9
    rs.Close
    rs.Open "SELECT Team FROM {table} ORDER BY Team", c, 3, 1
    If rs.RecordCount <> 3 Then Err.Raise 10
    Dim result As Variant
    result = rs.GetRows(2)
    If LBound(result, 1) <> 0 Then Err.Raise 15
    If UBound(result, 2) <> 1 Then Err.Raise 16
    If result(0, 0) <> "North" Then Err.Raise 17
    rs.MoveLast
    If rs.Fields(0).Value <> "South" Then Err.Raise 11
    c.Close
    If rs.State <> 0 Then Err.Raise 12"#
            ),
        )
        .unwrap();
        let actual = book(&mut s);
        for key in [(1, 1), (1, 2), (2, 1), (2, 2)] {
            assert_eq!(
                actual["Data"][&key],
                expected
                    .values()
                    .find_map(|cells| cells.get(&key))
                    .unwrap()
                    .clone()
            );
        }
        undo(&mut s);
        assert_eq!(book(&mut s), before);
    }
}

fn chart_catalog() {
    let rt = runtime();
    let mut s = open("plain");
    for kind in ["xlSuggestedChart","xlOtherCombinations","xlColumnClusteredEx","xlBubbleEx"] {
        assert!(run(&mut s,&rt,&format!("    ActiveSheet.Shapes.AddChart2 -1, {kind}")).is_err());
    }
    run(&mut s,&rt,r#"    Dim co As Object
    Set co = ActiveSheet.Shapes.AddChart2(-1, xlCombo)
    If co.Chart.ChartType <> xlColumnClustered Then Err.Raise 5"#).unwrap();
    undo(&mut s);
    let mut body = String::from("    Dim co As Object\n");
    for row in 1..=5 {
        for (col, value) in [('A', row), ('B', 10), ('C', 16), ('D', 8), ('E', 12), ('F', 10)] {
            body.push_str(&format!("    Range(\"{col}{row}\").Value = {value}\n"));
        }
    }
    for row in 1..=5 {
        body.push_str(&format!("    Range(\"G{row}\").Value = \"Item{row}\"\n    Range(\"H{row}\").Value = {row} * {row}\n"));
    }
    let kinds = [
        51,52,53,54,55,56,-4100,57,58,59,60,61,62,4,63,64,-4101,1,76,77,
        -4098,78,79,5,-4102,-4120,-4169,72,74,15,-4151,82,68,71,88,89,90,91,
        83,84,85,86,113,114,115,119,118,122,123,121,117,120,
        65,66,67,69,70,73,75,80,81,87,92,93,94,95,96,97,98,99,100,101,102,103,104,105,106,107,108,109,110,111,112,
    ];
    for (n, kind) in kinds.iter().enumerate() {
        let end = match kind {
            88 => 'D',
            89 | 90 => 'E',
            91 => 'F',
            15 | 83..=87 | 113..=115 => 'C',
            _ => 'B',
        };
        let range = if matches!(kind, 117 | 120 | 123 | 119 | 122 | 121) { "G1:H5".to_string() } else { format!("A1:{end}5") };
        body.push_str(&format!(
            "    Set co = ActiveSheet.ChartObjects.Add(10,{},260,160)\n    co.Chart.ChartType = {kind}\n    co.Chart.SetSourceData Range(\"{range}\")\n",
            20 + n * 180
        ));
    }
    body.push_str(
        r#"    Range("I1").Value = "Japan"
    Range("I2").Value = "France"
    Range("J1").Value = 16
    Range("J2").Value = 9
    Set co = ActiveSheet.Shapes.AddChart2(-1, xlRegionMap, 10, 15000, 260, 160)
    co.Chart.SetSourceData Range("I1:J2")
"#,
    );
    run(&mut s, &rt, &body).unwrap();
    s.save_as("catalog.xlsx");
    s.reload_saved();
    s.settle();
    run(&mut s, &rt, "    If ActiveSheet.ChartObjects.Count <> 84 Then Err.Raise 51").unwrap();
}

fn links252() {
    let dir = std::path::PathBuf::from(std::env::var_os("IBIS_LINK_252").unwrap());
    let rt = runtime();
    let mut s = Scenario::open(dir.join("linked252.xlsx").to_str().unwrap());
    std::fs::copy(dir.join("peer252.xlsx"), s.dir().join("peer252.xlsx")).unwrap();
    s.settle();
    s.with(|e, _| {
        let wb = e.presentation().workbook.as_ref().unwrap();
        assert_eq!(wb.external_books.len(), 1);
        assert_eq!(wb.external_books[0].name, "peer252.xlsx");
    });
    let before = book(&mut s);
    run(&mut s, &rt, r#"    ThisWorkbook.UpdateLink "peer252.xlsx", 1
    If Range("A1").Value <> 22 Then Err.Raise 14"#).unwrap();
    let after = book(&mut s);
    assert_ne!(before, after);
    run(&mut s, &rt, "    If Range(\"A1\").Value <> 22 Then Err.Raise 13").unwrap();
    undo(&mut s);
    assert_eq!(book(&mut s), before);
    run(&mut s, &rt, "    ThisWorkbook.RefreshAll").unwrap();
    assert_eq!(book(&mut s), after);
    s.save_as("link-result.xlsx");
    s.reload_saved();
    s.settle();
    assert_eq!(book(&mut s), after);
}

type Cells = BTreeMap<(u32, u32), String>;
type Book = BTreeMap<String, Cells>;

fn runtime() -> VbaRuntime {
    vba_loader::load_from_path(&crate::scenario_list::vba_dll::path()).expect("load ibis_vba")
}

fn open(book: &str) -> Scenario {
    let mut s = Scenario::open(&format!("{DIR}/{book}.xlsx"));
    s.settle();
    s
}

fn text(t: &str) -> String {
    format!("{:?}", CellValue::Text(t.into()))
}

fn number(n: f64) -> String {
    format!("{:?}", CellValue::Number(n))
}

/// A formula's cell has the formula after its value, so that one turned into its value is seen.
fn cells_of(sheet: &Sheet) -> Cells {
    sheet
        .cells
        .iter()
        .filter(|c| c.value != CellValue::Empty || c.formula.is_some())
        .map(|c| ((c.row, c.column), c.formula.as_ref().map_or_else(|| format!("{:?}", c.value), |f| formula_cell(&c.value, f))))
        .collect()
}

fn formula_cell(value: &CellValue, formula: &str) -> String {
    format!("{value:?} ={}", formula.trim_start_matches('='))
}

/// The filled cells of every worksheet by the sheet's name, the hidden sheets' too. The page of a sheet is found by its id.
fn book(s: &mut Scenario) -> Book {
    s.with(|e, _| {
        let pres = e.presentation();
        let wb = pres.workbook.as_deref().expect("a workbook");
        wb.sheets
            .iter()
            .filter(|w| !w.other)
            .map(|w| {
                let cells = match w.slide {
                    Some(id) => {
                        let slide = pres.slides.iter().find(|p| p.id == id).expect("the sheet's page");
                        slide.shapes.iter().find_map(|sh| if let ShapeKind::Sheet(sheet) = &sh.kind { Some(cells_of(sheet)) } else { None }).expect("the page's cells")
                    }
                    None => cells_of(w.hidden.as_deref().expect("a hidden sheet's cells")),
                };
                (w.name.clone(), cells)
            })
            .collect()
    })
}

fn slide_named(s: &mut Scenario, name: &str) -> SlideId {
    s.with(|e, _| e.presentation().workbook.as_deref().and_then(|wb| wb.sheets.iter().find(|w| w.name == name)).and_then(|w| w.slide)).expect("a shown sheet")
}

fn show(s: &mut Scenario, name: &str) {
    let id = slide_named(s, name);
    s.update(move |e, window, cx| e.select_slide(id, window, cx));
    s.settle();
}

/// Runs `body` as a macro.
fn run(s: &mut Scenario, rt: &VbaRuntime, body: &str) -> Result<(), VbaRunError> {
    let mods = json!({ "modules": [{ "name": "M", "kind": "standard", "source": format!("Public Sub Main()\n{body}\nEnd Sub\n") }] });
    let result = s.update(|e, _, cx| vba_bridge::run_macro_in_editor(e, rt, None, Some(&mods), "proc", "Main", cx)).map(|_| ());
    s.settle();
    result
}

fn undo(s: &mut Scenario) {
    let undone = s.update(|e, _, cx| {
        let ok = e.document.undo();
        cx.notify();
        ok
    });
    assert!(undone, "there is a step to undo");
    s.settle();
}

fn undo_steps(s: &mut Scenario) -> usize {
    s.with(|e, _| e.document.undo_steps())
}

fn put(s: &mut Scenario, sheet: &str, cells: impl Iterator<Item = (u32, u32, f64)>) {
    let sheet = slide_named(s, sheet);
    let edits = cells.map(|(row, column, n)| CellEdit { row, column, input: CellInput::Value(CellValue::Number(n)) }).collect();
    s.update(|e, _, cx| {
        e.document.execute(vec![Command::Sheet(SheetCommand::SetCells { sheet, edits })]).expect("the cells are set");
        cx.notify();
    });
    s.settle();
}

/// A1: read and written by name, in the same run too. Only the named sheet changes, and one undo takes it back.
fn a1_by_name() {
    let rt = runtime();
    for file in BOOKS {
        for name in SHOWN {
            let mut s = open(file);
            let before = book(&mut s);
            run(
                &mut s,
                &rt,
                &format!(
                    "    Worksheets(\"{name}\").Range(\"C1\").Value = Worksheets(\"{name}\").Range(\"A1\").Value & \"!\"\n    Worksheets(\"{name}\").Range(\"C3\").Value = Worksheets(\"{name}\").Range(\"C1\").Value & \"?\"\n    Worksheets(\"{name}\").Range(\"C4\").Value = Worksheets(\"{name}\").Name"
                ),
            )
            .unwrap_or_else(|e| panic!("A1 {file} {name}: {e}"));
            let mut expected = before.clone();
            let cells = expected.get_mut(name).unwrap();
            cells.insert((0, 2), text(&format!("{name}!")));
            cells.insert((2, 2), text(&format!("{name}!?")));
            cells.insert((3, 2), text(name));
            assert_eq!(book(&mut s), expected, "A1 {file} {name}");
            undo(&mut s);
            assert_eq!(book(&mut s), before, "A1 {file} {name}: undone");
        }
    }
}

/// A2: `ActiveSheet` and a range of no sheet are the sheet on the screen.
fn a2_active_sheet() {
    let rt = runtime();
    for file in BOOKS {
        for name in SHOWN {
            let mut s = open(file);
            show(&mut s, name);
            let mut expected = book(&mut s);
            run(&mut s, &rt, "    ActiveSheet.Range(\"C1\").Value = ActiveSheet.Name\n    Range(\"C2\").Value = Range(\"A1\").Value").unwrap_or_else(|e| panic!("A2 {file} {name}: {e}"));
            let cells = expected.get_mut(name).unwrap();
            cells.insert((0, 2), text(name));
            cells.insert((1, 2), text(name));
            assert_eq!(book(&mut s), expected, "A2 {file} {name}");
        }
    }
}

/// A3: a row inserted, a sheet renamed, a sheet deleted.
fn a3_structure() {
    let rt = runtime();
    for file in BOOKS {
        for name in SHOWN {
            let mut s = open(file);
            let before = book(&mut s);

            run(&mut s, &rt, &format!("    Worksheets(\"{name}\").Rows(1).Insert")).unwrap_or_else(|e| panic!("A3 {file} {name} insert: {e}"));
            let mut expected = before.clone();
            expected.insert(name.into(), before[name].iter().map(|(&(r, c), v)| ((r + 1, c), v.clone())).collect());
            assert_eq!(book(&mut s), expected, "A3 {file} {name}: a row inserted");
            undo(&mut s);

            run(&mut s, &rt, &format!("    Worksheets(\"{name}\").Name = \"Renamed\"\n    Worksheets(\"Renamed\").Range(\"C1\").Value = 1")).unwrap_or_else(|e| panic!("A3 {file} {name} rename: {e}"));
            let mut expected = before.clone();
            let mut cells = expected.remove(name).unwrap();
            cells.insert((0, 2), number(1.0));
            expected.insert("Renamed".into(), cells);
            assert_eq!(book(&mut s), expected, "A3 {file} {name}: renamed");
            undo(&mut s);

            run(&mut s, &rt, &format!("    Worksheets(\"{name}\").Delete")).unwrap_or_else(|e| panic!("A3 {file} {name} delete: {e}"));
            let mut expected = before.clone();
            expected.remove(name);
            assert_eq!(book(&mut s), expected, "A3 {file} {name}: deleted");
            undo(&mut s);
            assert_eq!(book(&mut s), before, "A3 {file} {name}: undone");
        }
    }
}

/// A4: a sheet the macro adds, and the sheets that were there, in one run.
fn a4_added_sheet() {
    let rt = runtime();
    for file in BOOKS {
        let mut s = open(file);
        let before = book(&mut s);
        run(
            &mut s,
            &rt,
            "    Dim w As Object\n    Set w = Worksheets.Add\n    w.Name = \"Made\"\n    w.Range(\"A1\").Value = \"new\"\n    Worksheets(\"Data\").Range(\"C1\").Value = 1\n    Worksheets(\"Summary\").Range(\"C1\").Value = 2\n    Worksheets(\"Made\").Range(\"A2\").Value = Worksheets(\"Summary\").Range(\"A1\").Value",
        )
        .unwrap_or_else(|e| panic!("A4 {file}: {e}"));
        let mut expected = before.clone();
        expected.insert("Made".into(), Cells::from([((0, 0), text("new")), ((1, 0), text("Summary"))]));
        expected.get_mut("Data").unwrap().insert((0, 2), number(1.0));
        expected.get_mut("Summary").unwrap().insert((0, 2), number(2.0));
        assert_eq!(book(&mut s), expected, "A4 {file}");
        undo(&mut s);
        assert_eq!(book(&mut s), before, "A4 {file}: one undo");
    }
}

/// A5: `Worksheets(1)` where no hidden worksheet is before the first shown one (a chart sheet is not one of `Worksheets`).
fn a5_by_number() {
    let rt = runtime();
    for file in ["plain", "hidden-middle", "hidden-last", "chart-first"] {
        let mut s = open(file);
        let mut expected = book(&mut s);
        run(&mut s, &rt, "    Worksheets(1).Range(\"C1\").Value = Worksheets(1).Name").unwrap_or_else(|e| panic!("A5 {file}: {e}"));
        expected.get_mut("Data").unwrap().insert((0, 2), text("Data"));
        assert_eq!(book(&mut s), expected, "A5 {file}");
    }
}

/// Data with 6 × 6 numbers, each its own.
fn grid() -> Scenario {
    let mut s = open("plain");
    put(&mut s, "Data", (0..6).flat_map(|r| (0..6).map(move |c| (r, c, f64::from(r * 10 + c)))));
    s
}

/// B1: compare all six columns and every row, including holes and the displaced edge.
fn b1_cell_shifts() {
    let rt = runtime();
    for (area, op, down, insert) in [
        ("A2:C2", "Insert", true, true),
        ("A2:C2", "Delete", true, false),
        ("B2:B4", "Insert", false, true),
        ("B2:B4", "Delete", false, false),
        ("A2:C2", "Insert Shift:=xlShiftDown", true, true),
        ("A2:C2", "Delete Shift:=xlShiftUp", true, false),
        ("B2:B4", "Insert Shift:=xlShiftToRight", false, true),
        ("B2:B4", "Delete Shift:=xlShiftToLeft", false, false),
    ] {
        let mut s = grid();
        let before = book(&mut s);
        run(&mut s, &rt, &format!("    Range(\"{area}\").{op}")).expect(op);
        let mut expected = before.clone();
        let data = expected.get_mut("Data").unwrap();
        data.clear();
        for (&(mut r, mut c), v) in &before["Data"] {
            if (down && c <= 2 && r >= 1) || (!down && (1..=3).contains(&r) && c >= 1) {
                let pos = if down { &mut r } else { &mut c };
                if insert {
                    *pos += 1;
                } else if *pos == 1 {
                    continue;
                } else {
                    *pos -= 1;
                }
            }
            data.insert((r, c), v.clone());
        }
        assert_eq!(book(&mut s), expected, "{op}");
        undo(&mut s);
        assert_eq!(book(&mut s), before);
    }
}

/// B2: an invalid shift must leave everything unchanged, with and without error handling.
fn b2_resume_next() {
    let rt = runtime();
    for op in [
        "Delete Shift:=xlDown",
        "Insert Shift:=xlUp",
        "Delete Shift:=xlToRight",
        "Insert Shift:=xlToLeft",
    ] {
        let mut s = grid();
        let mut expected = book(&mut s);
        let statement = format!("    Range(\"A2:C2\").{op}");
        assert!(is_1004(&run(
            &mut s,
            &rt,
            &format!("    Range(\"H9\")=1\n{statement}")
        )));
        assert_eq!(book(&mut s), expected);
        run(
            &mut s,
            &rt,
            &format!("    On Error Resume Next\n{statement}\n    Range(\"H1\").Value=Err.Number"),
        )
        .unwrap();
        expected
            .get_mut("Data")
            .unwrap()
            .insert((0, 7), number(1004.));
        assert_eq!(book(&mut s), expected);
    }
}

fn b4_legacy_array() {
    let rt = runtime();
    let mut s = open("plain");
    run(
        &mut s,
        &rt,
        r#"    Range("B2").Value = 2
    Range("B3").Value = 3
    Range("C2:C3").FormulaArray = "=B2:B3*2"
    If Range("C2").Value <> 4 Then Err.Raise 5
    If Range("C3").Value <> 6 Then Err.Raise 6
    Range("B3").Value = 7
    If Range("C3").Value <> 14 Then Err.Raise 7"#,
    )
    .unwrap();
    let expected = book(&mut s);
    assert_eq!(expected["Data"][&(2, 2)], number(14.));
    s.save_as("fixed-array.xlsx");
    s.reload_saved();
    s.settle();
    assert_eq!(book(&mut s), expected);
    assert!(is_1004(&run(&mut s, &rt, r#"    Range("C3").Value = 0"#)));
    run(
        &mut s,
        &rt,
        r#"    If Not Range("C3").HasArray Then Err.Raise 8
    If Range("C3").FormulaArray <> "=B2:B3*2" Then Err.Raise 9
    Range("B2").Value = 5"#,
    )
    .unwrap();
    assert_eq!(
        book(&mut s)["Data"][&(1, 2)],
        formula_cell(&CellValue::Number(10.), "B2:B3*2")
    );
}

/// B3: whole rows and whole columns go on as before.
fn b3_whole_lines() {
    let rt = runtime();
    // (the statement, of rows, the first line, the count, inserted)
    let cases = [
        ("Rows(2).Delete", true, 1, 1, false),
        ("Rows(2).Delete Shift:=xlUp", true, 1, 1, false),
        ("Rows(2).Insert", true, 1, 1, true),
        ("Rows(2).Insert Shift:=xlDown", true, 1, 1, true),
        ("Range(\"B2\").EntireRow.Delete", true, 1, 1, false),
        ("Range(\"B2:C3\").EntireRow.Insert", true, 1, 2, true),
        ("Range(\"2:3\").Delete", true, 1, 2, false),
        ("Range(\"A2:XFD2\").Delete", true, 1, 1, false),
        ("Columns(\"B\").Delete", false, 1, 1, false),
        ("Columns(2).Delete Shift:=xlToLeft", false, 1, 1, false),
        ("Columns(\"B\").Insert", false, 1, 1, true),
        ("Columns(\"B\").Insert Shift:=xlToRight", false, 1, 1, true),
        ("Range(\"B2\").EntireColumn.Insert", false, 1, 1, true),
        ("Range(\"B2:C3\").EntireColumn.Delete", false, 1, 2, false),
        ("Range(\"B:C\").Delete", false, 1, 2, false),
        ("Range(\"B1:B1048576\").Delete", false, 1, 1, false),
    ];
    for (statement, rows, first, count, insert) in cases {
        let mut s = grid();
        let before = book(&mut s);
        run(&mut s, &rt, &format!("    Worksheets(\"Data\").{statement}")).unwrap_or_else(|e| panic!("B3 {statement}: {e}"));
        let moved = |line: u32| -> Option<u32> {
            match (insert, line) {
                (_, l) if l < first => Some(l),
                (true, l) => Some(l + count),
                (false, l) if l < first + count => None,
                (false, l) => Some(l - count),
            }
        };
        let mut expected = before.clone();
        expected.insert(
            "Data".into(),
            before["Data"].iter().filter_map(|(&(r, c), v)| Some((if rows { (moved(r)?, c) } else { (r, moved(c)?) }, v.clone()))).collect(),
        );
        assert_eq!(book(&mut s), expected, "B3 {statement}");
        undo(&mut s);
        assert_eq!(book(&mut s), before, "B3 {statement}: undone");
    }
}

/// Data with A1:A5000 and A1:KN1 (300 columns) filled, and the cells on both sides of the 4,097th row and the 257th column.
fn long() -> Scenario {
    let mut s = open("plain");
    let column = (0..5000).map(|r| (r, 0, f64::from(r)));
    let row = (1..300).map(|c| (0, c, f64::from(c)));
    let edges = [(4096, 1), (4097, 1), (4999, 299), (1, 256), (1, 257)].into_iter().map(|(r, c)| (r, c, 7.0));
    put(&mut s, "Data", column.chain(row).chain(edges));
    s
}

/// C1: the used cells of the range are cleared to the last one, those outside it stay, and one undo brings all back.
fn c1_clear_all() {
    let rt = runtime();
    // (the range, its first and last row and column)
    let ranges: [(&str, u32, u32, u32, u32); 7] = [
        ("Columns(\"A\")", 0, 1_048_575, 0, 0),
        ("Columns(1)", 0, 1_048_575, 0, 0),
        ("Rows(1)", 0, 0, 0, 16_383),
        ("Range(\"A2:A5000\")", 1, 4999, 0, 0),
        ("Range(\"A1:KN5000\")", 0, 4999, 0, 299),
        ("UsedRange", 0, 1_048_575, 0, 16_383),
        ("Cells", 0, 1_048_575, 0, 16_383),
    ];
    let mut s = long();
    let before = book(&mut s);
    for (range, r1, r2, c1, c2) in ranges {
        for op in ["ClearContents", "Clear"] {
            run(&mut s, &rt, &format!("    Worksheets(\"Data\").{range}.{op}")).unwrap_or_else(|e| panic!("C1 {range}.{op}: {e}"));
            let mut expected = before.clone();
            expected.get_mut("Data").unwrap().retain(|&(r, c), _| !((r1..=r2).contains(&r) && (c1..=c2).contains(&c)));
            // Not `assert_eq`: thousands of cells would be printed.
            let after = book(&mut s);
            let left: Vec<_> = after["Data"].keys().filter(|k| !expected["Data"].contains_key(k)).take(5).collect();
            let lost: Vec<_> = expected["Data"].keys().filter(|k| !after["Data"].contains_key(k)).take(5).collect();
            assert!(after == expected, "C1 {range}.{op}: not cleared {left:?}, cleared outside {lost:?}");
            undo(&mut s);
            assert!(book(&mut s) == before, "C1 {range}.{op}: one undo brings every cell back");
        }
    }
}

/// C2: `ClearContents` keeps the format of the last rows, `Clear` takes it with the value, `ClearFormats` leaves the value.
fn c2_formats() {
    let rt = runtime();
    let bold = |s: &mut Scenario, row: u32| {
        let id = slide_named(s, "Data");
        s.with(|e, _| {
            let slide = e.presentation().slides.iter().find(|p| p.id == id).unwrap();
            slide.shapes.iter().any(|sh| matches!(&sh.kind, ShapeKind::Sheet(sheet) if sheet.cell(row, 0).and_then(|c| sheet.styles.get(c.style as usize)).is_some_and(|st| st.bold)))
        })
    };
    const ROWS: [u32; 4] = [0, 4096, 4097, 4999];
    for (op, value_stays, bold_stays) in [("ClearContents", false, true), ("Clear", false, false), ("ClearFormats", true, false)] {
        let mut s = long();
        let sheet = slide_named(&mut s, "Data");
        s.update(|e, _, cx| {
            let ranges = vec![CellRange { first_row: 0, first_column: 0, last_row: 4999, last_column: 0 }];
            e.document.execute(vec![Command::Sheet(SheetCommand::SetFormat { sheet, ranges, change: StyleChange::Bold(true) })]).expect("bold");
            cx.notify();
        });
        s.settle();
        run(&mut s, &rt, &format!("    Worksheets(\"Data\").Columns(\"A\").{op}")).unwrap_or_else(|e| panic!("C2 {op}: {e}"));
        let cells = book(&mut s).remove("Data").unwrap();
        for row in ROWS {
            assert_eq!(cells.contains_key(&(row, 0)), value_stays, "C2 {op}: the value of row {}", row + 1);
            assert_eq!(bold(&mut s, row), bold_stays, "C2 {op}: the format of row {}", row + 1);
        }
        undo(&mut s);
        for row in ROWS {
            assert!(bold(&mut s, row), "C2 {op}: undone, row {} is bold", row + 1);
        }
    }
}

/// C3: cells the same macro has just written are cleared too, those it writes after the clearing stay.
fn c3_same_macro() {
    let rt = runtime();
    for op in ["ClearContents", "Clear"] {
        let mut s = open("plain");
        let before = book(&mut s);
        run(
            &mut s,
            &rt,
            &format!(
                "    Dim w As Object\n    Set w = Worksheets(\"Data\")\n    w.Range(\"A3\").Value = 3\n    w.Range(\"A6000\").Value = 1\n    w.Range(\"KZ9\").Value = 2\n    w.Range(\"A7000\").Formula = \"=1+1\"\n    w.Cells.{op}\n    w.Range(\"A6500\").Value = 9\n    w.Range(\"B1\").Value = w.Range(\"A6000\").Value & \"|\" & w.Range(\"A6500\").Value"
            ),
        )
        .unwrap_or_else(|e| panic!("C3 {op}: {e}"));
        let mut expected = before.clone();
        expected.insert("Data".into(), Cells::from([((0, 1), text("|9")), ((6499, 0), number(9.0))]));
        assert_eq!(book(&mut s), expected, "C3 {op}");
        undo(&mut s);
        assert_eq!(book(&mut s), before, "C3 {op}: undone");
    }
}

/// The error 1004 of the runtime.
fn is_1004(result: &Result<(), VbaRunError>) -> bool {
    matches!(result, Err(VbaRunError::Call(VbaCallError::Runtime { number: 1004, .. })))
}

/// Every sheet's name in the workbook's order, the hidden and the chart sheets' too.
fn order(s: &mut Scenario) -> Vec<String> {
    s.with(|e, _| e.presentation().workbook.as_deref().expect("a workbook").sheets.iter().map(|w| w.name.clone()).collect())
}

/// N1: `Worksheets(n)` and `Count` count the hidden sheets, as Excel does; a chart sheet is not one of them.
fn n1_number_counts_hidden() {
    let rt = runtime();
    let cases: [(&str, &[&str]); 7] = [
        ("plain", &["Data", "Summary"]),
        ("hidden-first", &["Secret", "Data", "Summary"]),
        ("hidden-middle", &["Data", "Secret", "Summary"]),
        ("hidden-last", &["Data", "Summary", "Secret"]),
        ("hidden-two", &["Secret", "Secret2", "Data", "Summary"]),
        ("very-hidden-first", &["Secret", "Data", "Summary"]),
        ("chart-first", &["Data", "Summary"]),
    ];
    for (file, names) in cases {
        let mut s = open(file);
        let mut expected = book(&mut s);
        let mut body = String::from("    Worksheets(\"Data\").Range(\"D1\").Value = Worksheets.Count");
        let cells = expected.get_mut("Data").unwrap();
        cells.insert((0, 3), number(names.len() as f64));
        for (i, name) in names.iter().enumerate() {
            // The name of the sheet, and its A1 (the same text), read by number.
            body += &format!("\n    Worksheets(\"Data\").Cells({n}, 5).Value = Worksheets({n}).Name\n    Worksheets(\"Data\").Cells({n}, 6).Value = Worksheets({n}).Range(\"A1\").Value", n = i + 1);
            cells.insert((i as u32, 4), text(name));
            cells.insert((i as u32, 5), text(name));
        }
        // Written by number.
        let summary = names.iter().position(|n| *n == "Summary").unwrap() + 1;
        body += &format!("\n    Worksheets({summary}).Range(\"C1\").Value = 1");
        expected.get_mut("Summary").unwrap().insert((0, 2), number(1.0));
        run(&mut s, &rt, &body).unwrap_or_else(|e| panic!("N1 {file}: {e}"));
        assert_eq!(book(&mut s), expected, "N1 {file}");
    }
}

/// N2: hidden cell edits persist without exposing the sheet. Unsupported changes roll back the whole batch.
fn n2_hidden_cells() {
    let rt = runtime();
    let changes = [
        "Range(\"C1\").Value = 1",
        "Range(\"C1\").Formula = \"=1+1\"",
        "Range(\"A1\").Font.Bold = True",
        "Range(\"A1\").ClearContents",
        "Rows(1).Delete",
        "Columns(1).Insert",
        "Rows(2).Hidden = True",
        "Range(\"A1:B1\").Merge",
        "Range(\"A1\").AddComment \"note\"",
        "Protect",
        "Name = \"Other\"",
        "Delete",
    ];
    for file in ["hidden-first", "hidden-middle", "hidden-last", "very-hidden-first"] {
        let mut s = open(file);
        let before = book(&mut s);
        let sheets = order(&mut s);
        let steps = undo_steps(&mut s);
        let by_number = sheets.iter().position(|n| n == "Secret").unwrap() + 1;
        for sheet in ["\"Secret\"".to_owned(), by_number.to_string()] {
            for change in changes {
                let result = run(&mut s, &rt, &format!("    Worksheets(\"Data\").Range(\"C1\").Value = Worksheets({sheet}).Range(\"A1\").Value\n    Worksheets({sheet}).{change}"));
                if file != "very-hidden-first" && matches!(change, "Range(\"C1\").Value = 1" | "Range(\"C1\").Formula = \"=1+1\"" | "Range(\"A1\").ClearContents") {
                    result.expect(change);
                    let mut expected = before.clone();
                    expected.get_mut("Data").unwrap().insert((0, 2), text("Secret"));
                    let secret = expected.get_mut("Secret").unwrap();
                    if change.ends_with("ClearContents") {
                        secret.remove(&(0, 0));
                    } else if change.contains("Formula") {
                        secret.insert((0, 2), formula_cell(&CellValue::Number(2.), "1+1"));
                    } else {
                        secret.insert((0, 2), number(1.));
                    }
                    assert_eq!(book(&mut s), expected);
                    assert_eq!(order(&mut s), sheets);
                    assert_eq!(undo_steps(&mut s), steps + 1);
                    undo(&mut s);
                    assert_eq!(book(&mut s), before);
                    continue;
                }
                assert!(result.is_err(), "N2 {file} Worksheets({sheet}).{change}: refused");
                assert_eq!(book(&mut s), before, "N2 {file} Worksheets({sheet}).{change}: nothing changes");
                assert_eq!(order(&mut s), sheets, "N2 {file} Worksheets({sheet}).{change}: the sheets stay");
                assert_eq!(undo_steps(&mut s), steps, "N2 {file} Worksheets({sheet}).{change}: no step to undo");
            }
        }
        run(&mut s, &rt, "    Worksheets(\"Data\").Range(\"C1\").Value = Worksheets(\"Secret\").Range(\"A1\").Value").unwrap_or_else(|e| panic!("N2 {file}: reading a hidden sheet: {e}"));
        let mut expected = before;
        expected.get_mut("Data").unwrap().insert((0, 2), text("Secret"));
        assert_eq!(book(&mut s), expected, "N2 {file}: read");
    }
}

/// N3: `Worksheets.Add` puts the sheet at the end of the book, under a name no sheet has, also after a deletion in the same run.
fn n3_added_place_and_name() {
    let rt = runtime();
    for file in BOOKS.into_iter().chain(["hidden-sheet3"]) {
        for delete in [false, true] {
            let mut s = open(file);
            let before = book(&mut s);
            let sheets = order(&mut s);
            show(&mut s, "Summary");
            let first = if delete { "    Worksheets(\"Data\").Delete\n" } else { "" };
            run(&mut s, &rt, &format!("{first}    Dim a As Object, b As Object\n    Set a = Worksheets.Add\n    a.Range(\"A1\").Value = \"first\"\n    Set b = Worksheets.Add\n    b.Range(\"A1\").Value = \"second\"\n    Worksheets(\"Summary\").Range(\"C1\").Value = 1"))
                .unwrap_or_else(|e| panic!("N3 {file} delete={delete}: {e}"));
            let kept: Vec<String> = sheets.iter().filter(|n| !delete || *n != "Data").cloned().collect();
            let now = order(&mut s);
            assert_eq!(now.len(), kept.len() + 2, "N3 {file} delete={delete}: {now:?}");
            // Excel puts a sheet before the active one, and it is the active one then: the second is before the first.
            let at = kept.iter().position(|n| n == "Summary").unwrap();
            assert_eq!([&now[..at], &now[at + 2..]].concat(), kept, "N3 {file} delete={delete}: the added sheets are before Summary");
            let mut names: Vec<String> = now.iter().map(|n| n.to_lowercase()).collect();
            names.sort();
            names.dedup();
            assert_eq!(names.len(), now.len(), "N3 {file} delete={delete}: every name is one sheet's: {now:?}");
            let mut expected = before.clone();
            if delete {
                expected.remove("Data");
            }
            expected.get_mut("Summary").unwrap().insert((0, 2), number(1.0));
            for (name, value) in now[at..at + 2].iter().zip(["second", "first"]) {
                expected.insert(name.clone(), Cells::from([((0, 0), text(value))]));
            }
            assert_eq!(book(&mut s), expected, "N3 {file} delete={delete}");
            undo(&mut s);
            assert_eq!(book(&mut s), before, "N3 {file} delete={delete}: one undo");
            assert_eq!(order(&mut s), sheets, "N3 {file} delete={delete}: the order is back");
        }
    }
}

/// N4: `Before`, `After` and `Count` (measured with Excel, build 20625): the sheets are there in the book, the one answered is the first of them, a sheet held
/// stays the same sheet, and a number counts the new ones. What Excel refuses is refused.
fn n4_added_beside() {
    let rt = runtime();
    // (arguments, how many, where, among the sheets there were)
    let cases = [
        ("", 1, "Summary", 0),
        ("Before:=Worksheets(\"Data\")", 1, "Data", 0),
        ("After:=Worksheets(\"Data\")", 1, "Data", 1),
        ("After:=Worksheets(Worksheets.Count)", 1, "", 0),
        ("Worksheets(\"Data\"), , 2", 2, "Data", 0),
        ("Count:=2", 2, "Summary", 0),
        ("After:=Worksheets(\"Data\"), Count:=3", 3, "Data", 1),
    ];
    for file in BOOKS {
        for (arguments, count, beside, behind) in cases {
            let mut s = open(file);
            show(&mut s, "Summary");
            let (before, sheets) = (book(&mut s), order(&mut s));
            run(&mut s, &rt, &format!("    Dim held As Object, w As Object\n    Set held = Worksheets(\"Summary\")\n    Set w = Worksheets.Add({arguments})\n    w.Range(\"A1\").Value = \"new\"\n    held.Range(\"C1\").Value = held.Index - w.Index\n    Sheets(w.Index).Range(\"A2\").Value = ActiveSheet.Name = w.Name"))
                .unwrap_or_else(|e| panic!("N4 {file} {arguments}: {e}"));
            let now = order(&mut s);
            let at = if beside.is_empty() { sheets.len() } else { sheets.iter().position(|n| n == beside).unwrap() + behind };
            assert_eq!(now.len(), sheets.len() + count, "N4 {file} {arguments}");
            assert_eq!([&now[..at], &now[at + count..]].concat(), sheets, "N4 {file} {arguments}: {now:?}");
            let mut expected = before.clone();
            let summary = now.iter().position(|n| n == "Summary").unwrap() as f64;
            expected.get_mut("Summary").unwrap().insert((0, 2), number(summary - at as f64));
            for (i, name) in now[at..at + count].iter().enumerate() {
                let cells = if i == 0 { Cells::from([((0, 0), text("new")), ((1, 0), format!("{:?}", CellValue::Bool(true)))]) } else { Cells::new() };
                expected.insert(name.clone(), cells);
            }
            assert_eq!(book(&mut s), expected, "N4 {file} {arguments}");
            undo(&mut s);
            assert_eq!((book(&mut s), order(&mut s)), (before, sheets), "N4 {file} {arguments}: one undo");
        }
    }
    let mut s = open("plain");
    let before = book(&mut s);
    for arguments in ["Worksheets(1), Worksheets(2)", "Count:=0", "Before:=1", "Type:=-4109"] {
        let result = run(&mut s, &rt, &format!("    Worksheets.Add {arguments}"));
        assert!(is_1004(&result), "N4 {arguments}: 1004 expected, got {result:?}");
        assert_eq!(book(&mut s), before, "N4 {arguments}: nothing changes");
    }
}

/// H1: what has no way into the book is refused with 1004 when the macro runs in the editor. Run on a snapshot alone (the runtime's own tests, T13) it
/// goes on as before.
fn h1_refused() {
    let rt = runtime();
    let statements = [
        "ListObjects.Add 1, Worksheets(\"Data\").Range(\"A1:B2\"), , 1",
        "Shapes.AddShape 1, 10, 10, 50, 50",
        "Range(\"A1:B2\").AutoFilter",
        "Range(\"A1:B2\").AutoFilter Field:=2, Criteria1:=\">=1\"",
        "PageSetup.Orientation = 2",
        "PageSetup.PrintArea = \"$A$1:$B$2\"",
    ];
    let mut s = open("plain");
    let before = book(&mut s);
    let steps = undo_steps(&mut s);
    for statement in statements {
        let body = format!("    Worksheets(\"Data\").Range(\"C1\").Value = 1\n    Worksheets(\"Data\").{statement}");
        let result = run(&mut s, &rt, &body);
        assert!(is_1004(&result), "H1 {statement}: 1004 expected, got {result:?}");
        assert_eq!(book(&mut s), before, "H1 {statement}: nothing changes");
        assert_eq!(undo_steps(&mut s), steps, "H1 {statement}: no step to undo");

        let mut session = rt.new_session().expect("a session");
        session
            .load_modules_json(&json!({ "modules": [{ "name": "M", "kind": "standard", "source": format!("Public Sub Main()\n{body}\nEnd Sub\n") }] }))
            .expect("the module");
        let snapshot = json!({ "name": "Book1.xlsx", "sheets": [{ "name": "Data", "code_name": "Sheet1", "cells": [] }], "defined_names": [] });
        let alone = session.run_workbook_macro_json(&json!({ "mode": "proc", "proc_name": "Main", "snapshot": snapshot, "return_snapshot": true }));
        assert!(
            alone.is_ok(),
            "H1 {statement}: on a snapshot alone it runs: {alone:?}"
        );
    }
    assert!(is_1004(&run(
        &mut s,
        &rt,
        "    ActiveSheet.ChartObjects.Add 10, 10, -300, 200"
    )));
    assert_eq!(undo_steps(&mut s), steps);
    // The book has no pivot table and no shape to name: an error too, of any number.
    for statement in ["PivotTables(1).RefreshTable", "Shapes(1).Delete"] {
        assert!(run(&mut s, &rt, &format!("    Worksheets(\"Data\").{statement}")).is_err(), "H1 {statement}: an error");
        assert_eq!(book(&mut s), before, "H1 {statement}: nothing changes");
    }
}

/// H2: a threaded comment is put on the sheet or refused with 1004; a note goes on the sheet.
fn h2_threaded_comment() {
    let rt = runtime();
    let comments = |s: &mut Scenario| {
        let id = slide_named(s, "Data");
        s.with(|e, _| {
            let slide = e.presentation().slides.iter().find(|p| p.id == id).unwrap();
            slide.shapes.iter().find_map(|sh| if let ShapeKind::Sheet(sheet) = &sh.kind { Some((sheet.comments.len(), sheet.threads.len())) } else { None }).unwrap()
        })
    };
    let mut s = open("plain");
    let result = run(&mut s, &rt, "    Worksheets(\"Data\").Range(\"A1\").AddCommentThreaded \"thread\"");
    if result.is_ok() {
        assert_eq!(comments(&mut s).1, 1, "H2: it said it was done, and the comment is on the sheet");
    } else {
        assert!(is_1004(&result), "H2: 1004 expected, got {result:?}");
        assert_eq!(comments(&mut s), (0, 0), "H2: refused, nothing is on the sheet");
    }
    drop(s);
    let mut s = open("plain");
    run(&mut s, &rt, "    Worksheets(\"Data\").Range(\"A1\").AddComment \"note\"").expect("H2: a note");
    assert_eq!(comments(&mut s).0, 1, "H2: the note is on the sheet");
}

/// H3: `Activate` and `Select` are not refused, and the lines after them are on the sheet they show.
fn h3_activate() {
    let rt = runtime();
    for file in BOOKS {
        for verb in ["Activate", "Select"] {
            let mut s = open(file);
            show(&mut s, "Data");
            let mut expected = book(&mut s);
            let target = slide_named(&mut s, "Summary");
            let steps = undo_steps(&mut s);
            run(&mut s, &rt, &format!("    Worksheets(\"Summary\").{verb}\n    Range(\"D3:E5\").Select")).unwrap();
            assert_eq!(s.with(|e, _| e.current_slide), target);
            assert_eq!(s.with(|e, _| e.sheet_state().unwrap().cells[&target]), (3, 2));
            assert_eq!(s.with(|e, _| e.sheet_state().unwrap().cell_ends[&target]), (4, 4));
            assert_eq!(undo_steps(&mut s), steps);
            assert!(run(&mut s, &rt, "    Worksheets(\"Data\").Activate\n    Err.Raise 5").is_err());
            assert_eq!(s.with(|e, _| e.current_slide), target);
            run(&mut s, &rt, &format!("    Worksheets(\"Summary\").{verb}\n    Range(\"C1\").Value = ActiveSheet.Name\n    Range(\"C2\").Select\n    Worksheets(\"Data\").{verb}\n    Range(\"C3\").Value = ActiveSheet.Name")).unwrap_or_else(|e| panic!("H3 {file} {verb}: {e}"));
            expected.get_mut("Summary").unwrap().insert((0, 2), text("Summary"));
            expected.get_mut("Data").unwrap().insert((2, 2), text("Data"));
            assert_eq!(book(&mut s), expected, "H3 {file} {verb}");
        }
    }
}

/// R1: what is recorded on a sheet names that sheet, and played again with the other sheet shown changes that sheet.
fn r1_recorder() {
    let rt = runtime();
    let dll = crate::scenario_list::vba_dll::path();
    for file in BOOKS {
        for name in SHOWN {
            let mut s = open(file);
            show(&mut s, name);
            let before = book(&mut s);
            s.update(|e, w, cx| e.toggle_vba_macro_recording_with_dll(Some(dll.clone()), w, cx));
            let sheet = slide_named(&mut s, name);
            s.update(|e, _, cx| {
                let edits = vec![CellEdit { row: 4, column: 4, input: CellInput::Value(CellValue::Number(55.0)) }];
                e.run_sheet(vec![Command::Sheet(SheetCommand::SetCells { sheet, edits })], cx);
            });
            s.update(|e, w, cx| e.toggle_vba_macro_recording_with_dll(Some(dll.clone()), w, cx));
            let module = s.with(|e, _| e.wb().vba_project_modules.last().cloned()).expect("a recorded module");
            undo(&mut s);
            assert_eq!(book(&mut s), before, "R1 {file} {name}: the edit undone");

            show(&mut s, if name == "Data" { "Summary" } else { "Data" });
            let mods = json!({ "modules": [{ "name": module.name, "kind": "standard", "source": module.source }] });
            s.update(|e, _, cx| vba_bridge::run_macro_in_editor(e, &rt, None, Some(&mods), "proc", "RecordedMacro1", cx)).unwrap_or_else(|e| panic!("R1 {file} {name}: {e}\n{}", module.source));
            s.settle();
            let mut expected = before.clone();
            expected.get_mut(name).unwrap().insert((4, 4), number(55.0));
            assert_eq!(book(&mut s), expected, "R1 {file} {name}\n{}", module.source);
        }
    }
}

/// F1: a control of a form writes the cell of its `ControlSource`; where the book does not take it (a hidden sheet), an alert says so.
fn f1_form() {
    let dll = crate::scenario_list::vba_dll::path();
    for (source, target) in [("Summary!H1", Some("Summary")), ("Secret!H1", None)] {
        let mut s = open("hidden-first");
        let mut expected = book(&mut s);
        let control = VbaUserFormControl {
            name: "txtName".into(),
            kind: "TextBox".into(),
            caption: "Name".into(),
            value: String::new(),
            checked: false,
            numeric_value: 0,
            min: 0,
            max: 100,
            items: Vec::new(),
            selected_index: -1,
            control_source: Some(source.into()),
            group_name: None,
            text_input: None,
        };
        s.update(|e, w, cx| e.open_vba_userform_panel("UserForm1".into(), true, false, vec![control], Some(dll.clone()), w, cx));
        assert!(s.with(|e, _| e.alert.is_none()), "F1 {source}: opening the form says nothing");
        s.update(|e, _, cx| e.vba_userform_dispatch_action(json!({ "action": "set_value", "control": "txtName", "value": "typed" }), cx));
        if let Some(name) = target {
            expected.get_mut(name).unwrap().insert((0, 7), text("typed"));
        }
        assert_eq!(book(&mut s), expected, "F1 {source}");
        assert_eq!(s.with(|e, _| e.alert.is_some()), target.is_none(), "F1 {source}: an alert if, and only if, the cell was not written");
    }
}

/// W1: a sheet and its ranges held in variables stay the same sheet's when the sheets before it are deleted or others are added.
fn w1_held_sheet() {
    let rt = runtime();
    let steps = ["Worksheets(\"Data\").Delete", "Worksheets.Add", "Worksheets(\"Data\").Delete\n    Worksheets.Add", "Worksheets.Add\n    Worksheets(\"Data\").Delete"];
    for file in BOOKS {
        let mut s = open(file);
        let before = book(&mut s);
        for step in steps {
            run(
                &mut s,
                &rt,
                &format!(
                    "    Dim ws As Object, r As Object, f As Object\n    Set ws = Worksheets(\"Summary\")\n    Set r = ws.Range(\"C2\")\n    Set f = ws.Range(\"A1\").Font\n    {step}\n    ws.Range(\"C1\").Value = ws.Name\n    r.Value = 2\n    ws.Range(\"C3\").Value = r.Value\n    f.Bold = True\n    Worksheets(\"Summary\").Range(\"C4\").Value = 4"
                ),
            )
            .unwrap_or_else(|e| panic!("W1 {file} {step:?}: {e}"));
            let after = book(&mut s);
            let mut summary = before["Summary"].clone();
            summary.extend([((0, 2), text("Summary")), ((1, 2), number(2.0)), ((2, 2), number(2.0)), ((3, 2), number(4.0))]);
            assert_eq!(after["Summary"], summary, "W1 {file} {step:?}");
            for (name, cells) in &after {
                match before.get(name) {
                    Some(old) if name != "Summary" => assert_eq!(cells, old, "W1 {file} {step:?}: {name} is as it was"),
                    None => assert!(cells.is_empty(), "W1 {file} {step:?}: the added {name} is empty"),
                    _ => {}
                }
            }
            assert_eq!(after.contains_key("Data"), !step.contains("Delete"), "W1 {file} {step:?}");
            let id = slide_named(&mut s, "Summary");
            let bold = s.with(|e, _| {
                let slide = e.presentation().slides.iter().find(|p| p.id == id).unwrap();
                slide.shapes.iter().any(|sh| matches!(&sh.kind, ShapeKind::Sheet(sheet) if sheet.cell(0, 0).and_then(|c| sheet.styles.get(c.style as usize)).is_some_and(|st| st.bold)))
            });
            assert!(bold, "W1 {file} {step:?}: the held font is Summary's");
            undo(&mut s);
            assert_eq!(book(&mut s), before, "W1 {file} {step:?}: undone");
        }
    }
    // `Move`: done, or an error; never a success that moves nothing or writes on another sheet.
    let mut s = open("plain");
    let sheets = order(&mut s);
    let moved = run(&mut s, &rt, "    Dim ws As Object\n    Set ws = Worksheets(\"Summary\")\n    ws.Move Worksheets(\"Data\")\n    ws.Range(\"C1\").Value = 1");
    if moved.is_ok() {
        assert_ne!(order(&mut s), sheets, "W1 Move: it said it was done, and the sheet is moved");
        assert_eq!(book(&mut s)["Summary"].get(&(0, 2)), Some(&number(1.0)), "W1 Move: the held sheet is Summary");
    } else {
        assert_eq!(order(&mut s), sheets, "W1 Move: refused, the sheets stay");
        assert!(!book(&mut s)["Summary"].contains_key(&(0, 2)), "W1 Move: refused, nothing is written");
    }
}

/// W2: what holds a deleted sheet is an error; no other sheet is read or written in its place.
fn w2_held_deleted() {
    let rt = runtime();
    for file in BOOKS {
        for name in SHOWN {
            let mut s = open(file);
            let before = book(&mut s);
            for statement in ["d.Range(\"C1\").Value = 1", "r.Value = 1", "f.Bold = True", "x = r.Value", "x = d.Name", "d.Rows(1).Insert", "d.Delete"] {
                let head = format!(
                    "    Dim d As Object, r As Object, f As Object, x As Variant\n    Set d = Worksheets(\"{name}\")\n    Set r = d.Range(\"C2\")\n    Set f = r.Font\n    Worksheets.Add\n    d.Delete\n"
                );
                let result = run(&mut s, &rt, &format!("{head}    {statement}"));
                assert!(matches!(result, Err(VbaRunError::Call(VbaCallError::Runtime { .. }))), "W2 {file} {name} {statement}: a runtime error, got {result:?}");
                assert_eq!(book(&mut s), before, "W2 {file} {name} {statement}: nothing changes");

                // Going on after the error: the addition and the deletion alone are done.
                run(&mut s, &rt, &format!("{head}    On Error Resume Next\n    {statement}")).unwrap_or_else(|e| panic!("W2 {file} {name} {statement} resumed: {e}"));
                let after = book(&mut s);
                assert!(!after.contains_key(name), "W2 {file} {name} {statement}: deleted");
                assert_eq!(after.len(), before.len(), "W2 {file} {name} {statement}: one deleted, one added");
                for (other, cells) in &after {
                    assert_eq!(cells, before.get(other).unwrap_or(&Cells::new()), "W2 {file} {name} {statement}: {other} is as it was");
                }
                undo(&mut s);
            }
        }
    }
}

/// W3: a defined name is the cells of its own sheet, and an error once that sheet is deleted: not the same cells of the active sheet.
fn w3_name_of_deleted() {
    let rt = runtime();
    let mut s = open("plain");
    show(&mut s, "Data");
    let before = book(&mut s);
    let add = "    ActiveWorkbook.Names.Add \"Total\", \"=Summary!$C$1\"\n";
    let result = run(&mut s, &rt, &format!("{add}    Worksheets(\"Summary\").Delete\n    Range(\"Total\").Value = 1"));
    assert!(is_1004(&result), "W3: 1004 expected, got {result:?}");
    assert_eq!(book(&mut s), before, "W3: nothing changes");
    run(&mut s, &rt, &format!("{add}    Range(\"Total\").Value = 1")).expect("W3: the sheet is there");
    let mut expected = before;
    expected.get_mut("Summary").unwrap().insert((0, 2), number(1.0));
    assert_eq!(book(&mut s), expected, "W3: written on the name's sheet");
}

/// V1: a text given to `Range.Value` is what Excel makes of it (measured with build 20625, `Range.Value2 = text`): a formula, a number, a date, with the
/// format it brings to a cell of General; text in a cell of the text format or after an apostrophe. The same from an array.
fn v1_value_text() {
    let rt = runtime();
    let date = 46024.0; // 2026/1/2
    // (what is given, the cell, its number format)
    let cases: [(&str, String, &str); 20] = [
        ("\"=1+2\"", formula_cell(&CellValue::Number(3.0), "1+2"), "General"),
        ("\"123\"", number(123.0), "General"),
        ("\"0123\"", number(123.0), "General"),
        ("\" 5 \"", number(5.0), "General"),
        ("\"+1\"", number(1.0), "General"),
        ("\"1,234\"", number(1234.0), "#,##0"),
        ("\"50%\"", number(0.5), "0%"),
        ("\"1/2/2026\"", number(date), "yyyy/m/d"),
        ("\"2026-01-02\"", number(date), "yyyy/m/d"),
        ("\"2026/1/2 12:00\"", number(date + 0.5), "yyyy/m/d h:mm"),
        ("\"TRUE\"", format!("{:?}", CellValue::Bool(true)), "General"),
        ("\"'0123\"", text("0123"), "General"),
        ("\"-x\"", text("-x"), "General"),
        ("\"+A2\"", text("+A2"), "General"),
        ("\"=\"", text("="), "General"),
        ("\"13/1/2026\"", text("13/1/2026"), "General"),
        ("\"abc\"", text("abc"), "General"),
        ("DateSerial(2026, 1, 2)", number(date), "yyyy/m/d"),
        ("TimeSerial(12, 0, 0)", number(0.5), "h:mm:ss AM/PM"),
        ("DateSerial(2026, 1, 2) + TimeSerial(12, 0, 0)", number(date + 0.5), "yyyy/m/d h:mm"),
    ];
    let mut s = open("plain");
    let mut expected = book(&mut s);
    // Column H one by one, column I from an array.
    let mut body = format!("    Dim a(1 To {}, 1 To 1)\n    With Worksheets(\"Data\")", cases.len());
    for (i, (given, cell, _)) in cases.iter().enumerate() {
        body += &format!("\n    .Cells({n}, 8).Value = {given}\n    a({n}, 1) = {given}", n = i + 1);
        for column in [7, 8] {
            expected.get_mut("Data").unwrap().insert((i as u32, column), cell.clone());
        }
    }
    // A cell of the text format keeps the text, one of another format keeps its format, and a formula given to a range moves with its cells.
    body += &format!(
        "\n    .Range(\"I1:I{}\").Value = a\n    .Range(\"K1:K2\").NumberFormat = \"@\"\n    .Range(\"K1\").Value = \"=1+2\"\n    .Range(\"K2\").Value = \"0123\"\n    .Range(\"K3\").NumberFormat = \"0.00\"\n    .Range(\"K3\").Value = \"1/2/2026\"\n    .Range(\"L1:L2\").Value = \"=H2\"\n    .Range(\"L3\").Value = 1\n    .Range(\"L3\").Value = \"\"\n    End With",
        cases.len()
    );
    let data = expected.get_mut("Data").unwrap();
    data.extend([
        ((0, 10), text("=1+2")),
        ((1, 10), text("0123")),
        ((2, 10), number(date)),
        ((0, 11), formula_cell(&CellValue::Number(123.0), "H2")),
        ((1, 11), formula_cell(&CellValue::Number(123.0), "H3")),
    ]);
    let before = book(&mut s);
    run(&mut s, &rt, &body).expect("V1");
    assert_eq!(book(&mut s), expected, "V1");
    let id = slide_named(&mut s, "Data");
    let format = |s: &mut Scenario, row: u32, column: u32| {
        s.with(|e, _| {
            let slide = e.presentation().slides.iter().find(|p| p.id == id).unwrap();
            let sheet = slide.shapes.iter().find_map(|sh| if let ShapeKind::Sheet(sheet) = &sh.kind { Some(sheet) } else { None }).unwrap();
            sheet.styles[sheet.cell(row, column).unwrap().style as usize].number_format.clone()
        })
    };
    for (i, (given, _, wanted)) in cases.iter().enumerate() {
        for column in [7, 8] {
            assert_eq!(format(&mut s, i as u32, column), *wanted, "V1 {given}: the format of column {column}");
        }
    }
    assert_eq!(format(&mut s, 2, 10), "0.00", "V1: a cell's own format stays");
    undo(&mut s);
    assert_eq!(book(&mut s), before, "V1: one undo");
    let result = run(&mut s, &rt, "    Range(\"H1\").Value = \"=A1+\"");
    assert!(is_1004(&result), "V1: a formula that cannot be read: 1004 expected, got {result:?}");
    assert_eq!(book(&mut s), before, "V1: nothing changes");
}

/// P1: a range the macro holds stays the same cells when rows and columns are put in or taken out (measured with Excel, build 20625), and is an error to
/// use when all of its cells are gone. Another sheet's do not move.
fn p1_held_ranges() {
    let rt = runtime();
    const HELD: [&str; 8] = ["A5", "A1:A3", "A3:B8", "5:5", "A:A", "A4", "A6", "B5"];
    let cases: [(&str, [&str; 8]); 9] = [
        ("Rows(3).Insert", ["A6", "A1:A4", "A4:B9", "6:6", "A:A", "A5", "A7", "B6"]),
        ("Range(\"5:6\").Insert", ["A7", "A1:A3", "A3:B10", "7:7", "A:A", "A4", "A8", "B7"]),
        ("Rows(3).Delete", ["A4", "A1:A2", "A3:B7", "4:4", "A:A", "A3", "A5", "B4"]),
        ("Rows(5).Delete", ["", "A1:A3", "A3:B7", "", "A:A", "A4", "A5", ""]),
        ("Range(\"1:3\").Delete", ["A2", "", "A1:B5", "2:2", "A:A", "A1", "A3", "B2"]),
        ("Range(\"4:9\").Delete", ["", "A1:A3", "A3:B3", "", "A:A", "", "", ""]),
        ("Columns(1).Insert", ["B5", "B1:B3", "B3:C8", "5:5", "B:B", "B4", "B6", "C5"]),
        ("Columns(1).Delete", ["", "", "A3:A8", "5:5", "", "", "", "A5"]),
        ("Range(\"A5\").EntireRow.Insert", ["A6", "A1:A3", "A3:B9", "6:6", "A:A", "A4", "A7", "B6"]),
    ];
    for (change, wanted) in cases {
        let mut s = open("plain");
        let mut body = String::from("    Dim i As Long\n");
        for (i, held) in HELD.iter().enumerate() {
            body += &format!("    Dim h{i} As Object, o{i} As Object\n    Set h{i} = Worksheets(\"Data\").Range(\"{held}\")\n    Set o{i} = Worksheets(\"Summary\").Range(\"{held}\")\n");
        }
        // (The address of whole rows is written as `A5:XFD5` for now: compared with that of the range wanted.)
        for (i, wanted) in wanted.iter().enumerate().filter(|(_, wanted)| !wanted.is_empty()) {
            body += &format!("    Worksheets(\"Summary\").Cells({}, 10).Value = \"'\" & Worksheets(\"Summary\").Range(\"{wanted}\").Address(False, False)\n    Worksheets(\"Summary\").Cells({}, 11).Value = \"'\" & Worksheets(\"Summary\").Range(\"{}\").Address(False, False)\n", i + 1, i + 1, HELD[i]);
        }
        body += &format!("    Worksheets(\"Data\").{change}\n    On Error Resume Next\n");
        for i in 0..HELD.len() {
            let n = i + 1;
            body += &format!("    Worksheets(\"Summary\").Cells({n}, 8).Value = \"'gone\"\n    Worksheets(\"Summary\").Cells({n}, 8).Value = \"'\" & h{i}.Address(False, False)\n    Worksheets(\"Summary\").Cells({n}, 9).Value = \"'\" & o{i}.Address(False, False)\n");
        }
        run(&mut s, &rt, &body).unwrap_or_else(|e| panic!("P1 {change}: {e}"));
        let now = book(&mut s);
        for (i, (held, wanted)) in HELD.iter().zip(wanted).enumerate() {
            let at = |column: u32| now["Summary"].get(&(i as u32, column)).cloned().unwrap_or_default();
            if wanted.is_empty() {
                assert_eq!(at(7), text("gone"), "P1 {change}: {held}");
            } else {
                assert_eq!(at(7), at(9), "P1 {change}: {held}");
                assert_eq!(at(8), at(10), "P1 {change}: {held} of the other sheet");
            }
        }
    }
    // Written through what is held, and through its font.
    let mut s = open("plain");
    let mut expected = book(&mut s);
    run(&mut s, &rt, "    Dim r As Object, f As Object\n    Set r = Range(\"H5\")\n    Set f = r.Font\n    Rows(1).Insert\n    r.Value = 7\n    f.Bold = True").expect("P1: written");
    let moved: Cells = expected["Data"].iter().map(|(&(r, c), v)| ((r + 1, c), v.clone())).chain([((5, 7), number(7.0))]).collect();
    expected.insert("Data".into(), moved);
    assert_eq!(book(&mut s), expected, "P1: written where the cell went");
    let result = run(&mut s, &rt, "    Dim r As Object\n    Set r = Range(\"H6\")\n    r.EntireRow.Delete\n    r.Value = 1");
    assert!(matches!(&result, Err(e) if e.to_string().contains("424")), "P1: 424 expected, got {result:?}");
    assert_eq!(book(&mut s), expected, "P1: nothing changes");
}

/// P2: `For Each` over a range whose rows are deleted on the way meets the cells Excel meets (measured, build 20625).
fn p2_for_each_deleting() {
    let rt = runtime();
    let cases = [("H1:H6", "c.Value = 2 Or c.Value = 3", "c.EntireRow.Delete", "1,2,4,5,6,"), ("H3:H6", "c.Value = 4", "Rows(1).Delete", "3,4,5,6,")];
    for (range, when, change, met) in cases {
        let mut s = open("plain");
        put(&mut s, "Data", (0..8).map(|r| (r, 7, f64::from(r) + 1.0)));
        run(&mut s, &rt, &format!("    Dim c As Object, met As String\n    For Each c In Range(\"{range}\")\n        met = met & c.Value & \",\"\n        If {when} Then {change}\n    Next\n    Worksheets(\"Summary\").Range(\"H1\").Value = \"'\" & met")).unwrap_or_else(|e| panic!("P2 {range}: {e}"));
        assert_eq!(book(&mut s)["Summary"][&(0, 7)], text(met), "P2 {range}: {change}");
    }
}

/// K1: a code name is the one of the file (`sheetPr@codeName`), whatever the place of the sheet; a hidden sheet's is read and not written; an edit of cells
/// leaves the code names, and a new book has Sheet1.
fn k1_code_name() {
    let rt = runtime();
    let mut s = open("code-names");
    put(&mut s, "Data", [(8, 8, 8.0)].into_iter());
    let mut expected = book(&mut s);
    run(&mut s, &rt, "    Sheet3.Range(\"C1\").Value = Sheet3.Name\n    Sheet1.Range(\"C1\").Value = Sheet1.Range(\"A1\").Value").expect("K1 code-names");
    expected.get_mut("Data").unwrap().insert((0, 2), text("Data"));
    expected.get_mut("Summary").unwrap().insert((0, 2), text("Summary"));
    assert_eq!(book(&mut s), expected, "K1 code-names");
    // Sheet2 is by place only: no sheet has it.
    assert!(run(&mut s, &rt, "    Sheet2.Range(\"C2\").Value = 1").is_err(), "K1: no sheet is Sheet2");
    assert_eq!(book(&mut s), expected, "K1: nothing changes");

    drop(s);
    let mut s = open("code-names-hidden");
    let mut expected = book(&mut s);
    run(&mut s, &rt, "    Sheet3.Range(\"C1\").Value = Sheet1.Range(\"A1\").Value\n    Sheet2.Range(\"C1\").Value = 2").expect("K1 code-names-hidden");
    expected.get_mut("Data").unwrap().insert((0, 2), text("Secret"));
    expected.get_mut("Summary").unwrap().insert((0, 2), number(2.0));
    assert_eq!(book(&mut s), expected, "K1 code-names-hidden");
    run(&mut s, &rt, r#"    Sheet3.Range("C2").Value = 1
    Sheet1.Range("C1").Value = 1
    If Sheet1.Visible <> 0 Then Err.Raise 5"#).expect("K1 hidden worksheet by code name");
    let mut changed = expected.clone();
    changed.get_mut("Data").unwrap().insert((1, 2), number(1.));
    changed.get_mut("Secret").unwrap().insert((0, 2), number(1.));
    assert_eq!(book(&mut s), changed);
    undo(&mut s);
    assert_eq!(book(&mut s), expected);
    let failed = run(&mut s, &rt, r#"    Sheet1.Range("C1").Value = 3
    Sheet1.Activate"#);
    assert!(is_1004(&failed));
    assert_eq!(book(&mut s), expected, "K1 failed activation rolls back the hidden edit");

    drop(s);
    let mut s = Scenario::new_document(ibis_formats::Kind::Workbook);
    s.settle();
    run(&mut s, &rt, "    Sheet1.Range(\"C1\").Value = 1").expect("K1: a new book has Sheet1");
    let cells = book(&mut s);
    let first = order(&mut s).remove(0);
    assert_eq!(cells[&first], Cells::from([((0, 2), number(1.0))]), "K1: a new book");
}

/// K2: use the original sheet identities both before saving and after reopening.
fn k2_code_name_after_change() {
    let rt = runtime();
    for change in ["move", "add", "rename"] {
        let mut s = open("code-names");
        let data = slide_named(&mut s, "Data");
        s.update(|e, _, cx| {
            let id = e.presentation().next_free_id();
            let command = match change {
                "move" => SheetCommand::MoveSheet { sheet: data, to: 1 },
                "add" => SheetCommand::AddSheet { index: 0, name: "Made".into(), sheet: SlideId(id), shape: ShapeId(id + 1) },
                _ => SheetCommand::RenameSheet { sheet: data, name: "Renamed".into() },
            };
            e.run_sheet(vec![Command::Sheet(command)], cx);
        });
        s.settle();
        let before = book(&mut s);
        assert_ne!(order(&mut s), ["Data", "Summary"], "K2 {change}: the sheets are changed");
        let mut expected = before;
        run(&mut s, &rt, "    Sheet1.Range(\"C1\").Value = Sheet1.Name\n    Sheet3.Range(\"C1\").Value = Sheet3.Name").unwrap();
        for name in [if change == "rename" { "Renamed" } else { "Data" }, "Summary"] {
            expected.get_mut(name).unwrap().insert((0, 2), text(name));
        }
        assert_eq!(book(&mut s), expected, "K2 {change}: before saving");
        let result = run(&mut s, &rt, "    Worksheets(\"Summary\").Range(\"D1\").Value = 1\n    Sheet2.Range(\"C1\").Value = 1");
        assert!(is_1004(&result), "K2 {change}: missing code name: {result:?}");
        assert_eq!(book(&mut s), expected, "K2 {change}: failure is atomic");
        run(&mut s, &rt, "    Worksheets(\"Summary\").Range(\"D1\").Value = 1").unwrap();
        s.save_as("k2-saved.xlsx");
        s.reload_saved();
        s.settle();
        let mut expected = book(&mut s);
        run(&mut s, &rt, "    Sheet3.Range(\"H9\").Value = Sheet3.Name\n    Sheet1.Range(\"H9\").Value = Sheet1.Name").unwrap_or_else(|e| panic!("K2 {change}: opened again: {e}"));
        for name in [if change == "rename" { "Renamed" } else { "Data" }, "Summary"] {
            expected.get_mut(name).unwrap().insert((8, 7), text(name));
        }
        assert_eq!(book(&mut s), expected, "K2 {change}: opened again");
    }
}

/// K3: an opened sheet with no code name is not found by one, nor by its own name written as one.
fn k3_no_code_name() {
    let rt = runtime();
    for file in ["plain", "hidden-first", "hidden-sheet3", "code-names"] {
        let mut s = open(file);
        let before = book(&mut s);
        let words: &[&str] = if file == "code-names" { &["Data", "Summary"] } else { &["Sheet1", "Sheet2", "Sheet3", "Data", "Summary"] };
        for word in words {
            let result = run(&mut s, &rt, &format!("    {word}.Range(\"C1\").Value = 1"));
            assert!(result.is_err(), "K3 {file}: {word} is no sheet");
            assert_eq!(book(&mut s), before, "K3 {file} {word}: nothing changes");
        }
    }
}

/// Data with numbers in A1:A6 (3, 1, 2, 3, 1, 2), other numbers in D1:E6 and `=A1*2` … `=A6*2` in B1:B6.
fn with_formulas() -> Scenario {
    let mut s = open("plain");
    let a = [3.0, 1.0, 2.0, 3.0, 1.0, 2.0];
    put(&mut s, "Data", (0..6).flat_map(|r| [(r, 0, a[r as usize]), (r, 3, f64::from(6 - r)), (r, 4, f64::from(r))]));
    let sheet = slide_named(&mut s, "Data");
    s.update(|e, _, cx| {
        let edits = (0..6).map(|r| CellEdit { row: r, column: 1, input: CellInput::Formula(format!("A{}*2", r + 1)) }).collect();
        e.document.execute(vec![Command::Sheet(SheetCommand::SetCells { sheet, edits })]).expect("the formulas are set");
        cx.notify();
    });
    s.settle();
    s
}

/// J1: sort the cached values but move the formulas, keeping their references relative.
fn j1_sort_autofill() {
    let rt = runtime();
    for (statement, order) in [
        ("Range(\"A1:B6\").Sort Key1:=w.Range(\"A1\"), Order1:=1, Header:=2", [1,1,2,2,3,3]),
        ("Range(\"A1:B6\").Sort Key1:=w.Range(\"B1\"), Order1:=2, Header:=2", [3,3,2,2,1,1]),
        ("Range(\"A1:E6\").Sort Key1:=w.Range(\"A1\"), Key2:=w.Range(\"D1\"), Order2:=1, Header:=2", [1,1,2,2,3,3]),
        ("Range(\"A1:E6\").Sort Key1:=w.Range(\"A1\"), Key2:=w.Range(\"B1\"), Key3:=w.Range(\"D1\"), Order3:=1, Header:=2", [1,1,2,2,3,3]),
    ] {
        let mut s = with_formulas();
        let before = book(&mut s);
        run(&mut s, &rt, &format!("    Dim w As Object\n    Set w = Worksheets(\"Data\")\n    w.{statement}")).expect(statement);
        let mut expected = before.clone();
        let cells = expected.get_mut("Data").unwrap();
        for (i, value) in order.into_iter().enumerate() {
            let row = i as u32;
            cells.insert((row, 0), number(f64::from(value)));
            cells.insert((row, 1), formula_cell(&CellValue::Number(f64::from(value * 2)), &format!("A{}*2", i + 1)));
            if statement.contains("Key2") {
                let d = [2,5,1,4,3,6][i];
                cells.insert((row, 3), number(f64::from(d)));
                cells.insert((row, 4), number(f64::from(6 - d)));
            }
        }
        assert_eq!(book(&mut s), expected, "{statement}");
        undo(&mut s);
        assert_eq!(book(&mut s), before);
    }
    for statement in [
        "Range(\"B1\").AutoFill w.Range(\"B1:B9\")",
        "Range(\"B1:B2\").AutoFill Destination:=w.Range(\"B1:B9\"), Type:=1",
        "Range(\"A1:B1\").AutoFill w.Range(\"A1:B9\")",
        "Range(\"B1\").AutoFill w.Range(\"B1:C1\")",
    ] {
        let mut s = with_formulas();
        let before = book(&mut s);
        run(&mut s, &rt, &format!("    Dim w As Object\n    Set w = Worksheets(\"Data\")\n    w.{statement}")).expect(statement);
        let after = book(&mut s);
        if statement.contains("C1") {
            assert!(after["Data"][&(0, 2)].ends_with(" =B1*2"));
        } else {
            for row in 0..9 {
                assert!(after["Data"][&(row, 1)].ends_with(&format!(" =A{}*2", row+1)));
            }
        }
        undo(&mut s);
        assert_eq!(book(&mut s), before);
    }
    let mut s = with_formulas();
    let before = book(&mut s);
    for statement in [
        "Range(\"D1:E6\").Sort Key1:=w.Range(\"D1\"), Order1:=1, Key2:=w.Range(\"E1\"), Order2:=1, Key3:=w.Range(\"D1\"), Order3:=1, Header:=2",
        "Range(\"A1:B6\").Sort Key1:=w.Range(\"A1\"), Key2:=w.Range(\"E1\")",
        "Range(\"B1\").AutoFill w.Range(\"C1:C9\")",
    ] {
        let result = run(&mut s, &rt, &format!("    Dim w As Object\n    Set w = Worksheets(\"Data\")\n    w.Range(\"H1\").Value = 1\n    w.{statement}"));
        assert!(is_1004(&result), "J1 {statement}: 1004 expected, got {result:?}");
        assert_eq!(book(&mut s), before, "J1 {statement}: nothing changes");
    }
    run(
        &mut s,
        &rt,
        "    Dim w As Object\n    Set w = Worksheets(\"Data\")\n    w.Range(\"D1:E6\").Sort Key1:=w.Range(\"D1\"), Order1:=1, Header:=2\n    w.Range(\"G1\").Value = 10\n    w.Range(\"G2\").Value = 20\n    w.Range(\"G1:G2\").AutoFill Destination:=w.Range(\"G1:G4\")",
    )
    .expect("J1: values");
    let mut expected = before;
    let cells = expected.get_mut("Data").unwrap();
    for r in 0..6 {
        cells.insert((r, 3), number(f64::from(r + 1)));
        cells.insert((r, 4), number(f64::from(5 - r)));
    }
    for r in 0..4 {
        cells.insert((r, 6), number(f64::from(10 * (r + 1))));
    }
    assert_eq!(book(&mut s), expected, "J1: values are sorted and filled");
}

/// J2: a command that reads values and writes them does not leave the value of a formula in its place. Each is done as Excel does it (the formula stays, a
/// copied one has its references moved), or is an error and nothing changes.
fn j2_formulas_kept() {
    let rt = runtime();
    // (the statements, the cell a formula is copied to and that formula)
    let cases: [(&str, Option<((u32, u32), &str)>); 10] = [
        // The results 6, 2 and 4 are found in B; none is written in a formula but `2`.
        ("w.Range(\"B1:B6\").Replace What:=\"6\", Replacement:=\"9\", LookAt:=1", None),
        ("w.Range(\"B1:B6\").Replace What:=\"4\", Replacement:=\"9\", LookAt:=2", None),
        ("w.Range(\"A1:B6\").RemoveDuplicates Columns:=1, Header:=2", None),
        ("w.Range(\"B1\").Copy w.Range(\"H3\")", Some(((2, 7), "G3*2"))),
        ("w.Range(\"B1\").Copy\n    w.Range(\"H3\").PasteSpecial", Some(((2, 7), "G3*2"))),
        ("w.Range(\"B1\").Copy\n    w.Range(\"H3\").PasteSpecial -4123", Some(((2, 7), "G3*2"))),
        ("w.Range(\"B1\").Cut w.Range(\"H3\")", Some(((2, 7), "A1*2"))),
        ("w.Range(\"B6:B7\").FillDown", Some(((6, 1), "A7*2"))),
        ("w.Range(\"B1:C1\").FillRight", Some(((0, 2), "B1*2"))),
        ("w.Range(\"A1:B6\").TextToColumns", None),
    ];
    for (statement, target) in cases {
        let mut s = with_formulas();
        let before = book(&mut s);
        let result = run(&mut s, &rt, &format!("    Dim w As Object\n    Set w = Worksheets(\"Data\")\n    {statement}"));
        let after = book(&mut s);
        if result.is_err() {
            assert_eq!(after, before, "J2 {statement}: an error ({result:?}), and nothing changes");
            continue;
        }
        let duplicates = statement.contains("RemoveDuplicates");
        for r in 0..6 {
            let cell = after["Data"].get(&(r, 1));
            // Three rows stay without the duplicates; a cut cell is empty.
            if (duplicates && r >= 3) || (statement.contains(".Cut") && r == 0) {
                assert_eq!(cell, None, "J2 {statement}: B{} is empty", r + 1);
            } else {
                assert!(cell.is_some_and(|c| c.contains(" =")), "J2 {statement}: B{} is a formula still: {cell:?}", r + 1);
            }
        }
        if let Some((at, formula)) = target {
            let cell = after["Data"].get(&at);
            assert!(cell.is_some_and(|c| c.ends_with(&format!(" ={formula}"))), "J2 {statement}: ={formula} expected at {at:?}, got {cell:?}");
        }
    }
}

fn j3_matrix_and_paste() {
    let mut s = with_formulas();
    let rt = runtime();
    let before = book(&mut s);
    run(&mut s, &rt, r#"    Dim a As Variant
    a = Range("A1:B2").Formula
    Range("G1:H2").Formula = a
    Range("B1:B2").Copy
    Range("J1:K4").PasteSpecial Paste:=xlPasteFormulas
    Range("L1:O1").PasteSpecial Paste:=xlPasteValues, Transpose:=True
    Range("A1:B1").Copy Range("Q1:T2")
    Range("B1:B2").Replace What:="A1", Replacement:="A2", LookAt:=2
"#).unwrap();
    let after = book(&mut s);
    let cells = &after["Data"];
    assert!(cells[&(0, 1)].ends_with(" =A2*2"));
    for r in 0..2 {
        assert_eq!(cells[&(r, 6)], before["Data"][&(r, 0)]);
        assert_eq!(cells[&(r, 7)], before["Data"][&(r, 1)]);
        assert!(cells[&(r, 19)].ends_with(&format!(" =S{}*2", r+1)));
    }
    for r in 0..4 {
        assert!(cells[&(r, 9)].ends_with(&format!(" =I{}*2", r+1)));
        assert!(cells[&(r, 10)].ends_with(&format!(" =J{}*2", r+1)));
        assert_eq!(cells[&(0, 11+r)], number(if r%2 == 0 {6.} else {2.}));
    }
    undo(&mut s);
    assert_eq!(book(&mut s), before);
    let result = run(&mut s, &rt, "    Range(\"A1:B2\").Copy Range(\"G1:I2\")");
    assert!(is_1004(&result));
    assert_eq!(book(&mut s), before);
}

fn j4_locked() {
    let mut s = open("plain");
    let rt = runtime();
    let before = book(&mut s);
    run(&mut s, &rt, r#"    Range("A1:B2").Locked = False
    If Range("A1:B2").Locked Then Err.Raise 5
    If Not IsNull(Range("A1:C2").Locked) Then Err.Raise 5"#).unwrap();
    assert_eq!(book(&mut s), before);
    run(&mut s, &rt, r#"    If Range("A1").Locked Then Err.Raise 5"#).unwrap();
    undo(&mut s);
    run(&mut s, &rt, r#"    If Not Range("A1").Locked Then Err.Raise 5"#).unwrap();
    assert_eq!(book(&mut s), before);
}

fn j5_visibility() {
    let mut s = open("hidden-first");
    let rt = runtime();
    let before = book(&mut s);
    let summary = slide_named(&mut s, "Summary");
    run(&mut s, &rt, r#"    Worksheets("Data").Visible = xlSheetHidden
    Worksheets("Secret").Visible = True
    Worksheets("Secret").Range("B2").ClearContents
    Worksheets("Secret").Range("D4").Value = ActiveSheet.Name"#).unwrap();
    assert_eq!(s.with(|e, _| e.current_slide), summary);
    let mut expected = before.clone();
    let cells = expected.get_mut("Secret").unwrap();
    cells.remove(&(1, 1));
    cells.insert((3, 3), text("Summary"));
    assert_eq!(book(&mut s), expected);
    undo(&mut s);
    assert_eq!(book(&mut s), before);
    let failed = run(&mut s, &rt, r#"    Worksheets("Data").Visible = False
    Worksheets("Summary").Visible = False"#);
    assert!(is_1004(&failed));
    assert_eq!(book(&mut s), before);
    run(&mut s, &rt, r#"    Worksheets("Data").Visible = False
    Worksheets("Data").Visible = xlSheetVisible
    Worksheets("Data").Range("C2").Value = 7"#).unwrap();
    assert_eq!(book(&mut s)["Data"][&(1, 2)], number(7.));
    s.save_as("visibility.xlsx");
    s.reload_saved();
    s.settle();
    assert_eq!(book(&mut s)["Data"][&(1, 2)], number(7.));
}

fn j6_readonly_xlsx() {
    let mut s = open("plain");
    let sibling = ibis_office_shell::scenario::repo_root().join(DIR).join("hidden-first.xlsx");
    std::fs::copy(sibling, s.dir().join("hidden-first.xlsx")).unwrap();
    std::fs::write(s.dir().join("broken.xlsx"), b"PK\x03\x04invalid").unwrap();
    let rt = runtime();
    let before = book(&mut s);
    run(&mut s, &rt, r#"    Dim other As Object
    Set other = Workbooks.Open(Filename:="hidden-first.xlsx", ReadOnly:=True, UpdateLinks:=0)
    If Not other.ReadOnly Then Err.Raise 5
    If Workbooks.Count <> 2 Then Err.Raise 5
    If ActiveWorkbook.Name <> "hidden-first.xlsx" Then Err.Raise 5
    ThisWorkbook.Worksheets("Data").Range("C1").Value = other.Worksheets("Secret").Range("A1").Value
    On Error Resume Next
    other.Worksheets("Summary").Range("A1").Value = 7
    ThisWorkbook.Worksheets("Data").Range("C2").Value = Err.Number
    On Error GoTo 0
    other.Close False
    If Workbooks.Count <> 1 Then Err.Raise 5"#).unwrap();
    let mut expected = before.clone();
    expected.get_mut("Data").unwrap().insert((0, 2), text("Secret"));
    expected.get_mut("Data").unwrap().insert((1, 2), number(1004.));
    assert_eq!(book(&mut s), expected);
    undo(&mut s);
    assert_eq!(book(&mut s), before);
    for file in ["../plain.xlsx", "missing.xlsx", "broken.xlsx", "plain.xlsx"] {
        let result = run(&mut s, &rt, &format!("    Range(\"A1\").Value = 0\n    Workbooks.Open \"{file}\", , True"));
        assert!(result.is_err());
        assert_eq!(book(&mut s), before);
    }
}

fn j7_hidden_save() {
    let mut s = open("hidden-middle");
    let rt = runtime();
    let before = book(&mut s);
    let check = r#"    If Worksheets("Secret").Visible <> 0 Then Err.Raise 5
    If ActiveSheet.Name <> "Data" Then Err.Raise 5"#;
    run(&mut s, &rt, &format!(r#"    Worksheets("Secret").Range("D1").Value2 = 12
    Worksheets("Secret").Range("E1").Formula = "=D1+1"
    Worksheets("Secret").Range("B2").ClearContents
{check}"#)).unwrap();
    let mut expected = before;
    let cells = expected.get_mut("Secret").unwrap();
    cells.insert((0, 3), number(12.));
    cells.insert((0, 4), formula_cell(&CellValue::Number(13.), "D1+1"));
    cells.remove(&(1, 1));
    assert_eq!(book(&mut s), expected);
    s.save_as("hidden-cells.xlsx");
    s.reload_saved();
    s.settle();
    run(&mut s, &rt, check).unwrap();
    assert_eq!(book(&mut s), expected);
}

fn b5_chart() {
    let rt = runtime();
    let mut s = open("plain");
    let before = book(&mut s);
    run(
        &mut s,
        &rt,
        r#"    Dim co As Object
    Set co = ActiveSheet.ChartObjects.Add(100,100,300,180)
    co.Chart.SetSourceData Range("A1:B2")
    co.Chart.HasTitle = True
    co.Chart.ChartTitle.Text = "After"
    co.Chart.ChartType = xlLine"#,
    )
    .unwrap();
    let verify = r#"    If ActiveSheet.ChartObjects.Count <> 1 Then Err.Raise 5
    If ActiveSheet.ChartObjects(1).Chart.ChartTitle.Text <> "After" Then Err.Raise 6
    If ActiveSheet.ChartObjects(1).Chart.ChartType <> xlLine Then Err.Raise 7"#;
    run(&mut s, &rt, verify).unwrap();
    assert_eq!(book(&mut s), before);
    s.save_as("chart252.xlsx");
    s.reload_saved();
    s.settle();
    run(&mut s, &rt, verify).unwrap();
    drop(s);
    let mut extra = open("plain");
    run(&mut extra, &rt, r#"    Dim co As Object
    Set co = ActiveSheet.ChartObjects.Add(20,20,300,180)
    co.Chart.SetSourceData Range("A1:B2")
    co.Chart.ChartType = xlColumnStacked"#).unwrap();
    extra.save_as("stacked.xlsx");
    extra.reload_saved();
    extra.settle();
    run(&mut extra, &rt, "    If ActiveSheet.ChartObjects(1).Chart.ChartType <> 52 Then Err.Raise 19").unwrap();
}

/// Run with the two files created by scripts/compare-vba-252.ps1 in IBIS_NATIVE_252.
fn native252() {
    let dir = std::path::PathBuf::from(std::env::var_os("IBIS_NATIVE_252").unwrap());
    let open_file = |file: &str| Scenario::open(dir.join(file).to_str().unwrap());
    let rt = runtime();
    let mut shifts = open("plain");
    run(
        &mut shifts,
        &rt,
        r#"    Range("F2").Value = 42
    Range("G2").Value = 99
    Range("F2").Insert Shift:=xlDown
    If Range("F3").Value <> 42 Then Err.Raise 7
    Range("F2").Delete Shift:=xlUp
    Range("F2").Insert Shift:=xlToRight
    If Range("H2").Value <> 99 Then Err.Raise 8
    Range("F2").Delete Shift:=xlToLeft
    If Range("F2").Value <> 42 Then Err.Raise 11
    If Range("G2").Value <> 99 Then Err.Raise 12"#,
    )
    .unwrap();
    run(&mut shifts, &rt, r#"    Range("A8:B8").Merge
    Range("A6:B6").Insert Shift:=xlDown
    If Not Range("A9").MergeCells Then Err.Raise 13
    Range("A6:B6").Delete Shift:=xlUp
    If Not Range("A8").MergeCells Then Err.Raise 14"#).unwrap();
    drop(shifts);
    for (address, direction, expected, row) in [
        ("J2","Delete Shift:=xlUp",7,3), ("J3","Delete Shift:=xlToLeft",2,3),
        ("J2","Insert Shift:=xlDown",9,5), ("J3","Insert Shift:=xlToRight",9,5),
    ] {
        let mut test = open_file("source252b.xlsx");
        let before = book(&mut test);
        let code = format!(r#"    Range("{address}").{direction}
    If Range("K{row}").Value <> {expected} Then Err.Raise 17"#);
        run(&mut test, &rt, &code).unwrap();
        if row == 5 {
            run(&mut test, &rt, &format!(r#"    If Range("{address}").Value <> "数式1" Then Err.Raise 18"#)).unwrap();
        }
        test.save_as(&format!("pivot-item-{address}-{row}.xlsx"));
        undo(&mut test);
        assert_eq!(book(&mut test), before);
    }
    if let Some(root) = std::env::var_os("IBIS_DEEP_PIVOT_252") {
        for kind in ["compact","tabular","cross","multi"] {
            for address in ["J2","J3","J2:J3","J2:K2"] {
                let path=std::path::Path::new(&root).join(format!("{kind}.xlsx"));
                let mut test=Scenario::open(path.to_str().unwrap());
                test.settle();
                let before=book(&mut test);
                let code=format!(r#"    Range("{address}").Delete Shift:=xlUp"#);
                let result=run(&mut test,&rt,&code);
                if address=="J2:K2" && matches!(kind,"compact"|"cross") {
                    assert!(format!("{result:?}").contains("1004"),"{kind} {result:?}");
                }else{
                    result.unwrap_or_else(|e|panic!("{kind} {address} {e:?}"));
                    test.save_as(&format!("deep-{kind}-{}.xlsx",address.replace(':',"_")));
                    undo(&mut test);
                }
                assert_eq!(book(&mut test),before);
            }
        }
    }
    let mut reference = open_file("result252b.xlsx");
    let expected = book(&mut reference);
    drop(reference);
    let mut s = open_file("source252b.xlsx");
    let before = book(&mut s);
    run(
        &mut s,
        &rt,
        r#"    Range("I1:I4").Insert Shift:=xlToRight
    If Range("L4").Value <> 9 Then Err.Raise 5"#,
    )
    .unwrap();
    s.save_as("shift-pivot.xlsx");
    let xml = ibis_ooxml::Package::open(std::fs::read(s.dir().join("shift-pivot.xlsx")).unwrap())
        .unwrap()
        .read("xl/pivotTables/pivotTable1.xml")
        .unwrap();
    assert!(String::from_utf8_lossy(&xml).contains("K1:L4"));
    run(
        &mut s,
        &rt,
        r#"    Range("I1:I4").Delete Shift:=xlToLeft
    If Range("K4").Value <> 9 Then Err.Raise 6"#,
    )
    .unwrap();
    assert_eq!(book(&mut s), before);
    let body = r#"    If Range("C3").Value <> 14 Then Err.Raise 5
    If Not Range("C3").HasArray Then Err.Raise 6
    ActiveSheet.ChartObjects(1).Chart.ChartTitle.Text = "After"
    Range("B2").Value = 5
    If Not ActiveSheet.PivotTables("Totals").RefreshTable Then Err.Raise 9
    ThisWorkbook.RefreshAll
    If Range("K4").Value <> 12 Then Err.Raise 12"#;
    run(&mut s, &rt, body).unwrap();
    assert_eq!(book(&mut s), expected);
    undo(&mut s);
    assert_eq!(book(&mut s), before);
    run(&mut s, &rt, body).unwrap();
    s.save_as("ibis252.xlsx");
    // The measure changed, but the layout did not. Keep Excel's extension records.
    let definition = |path| {
        ibis_ooxml::Package::open(std::fs::read(path).unwrap())
            .unwrap()
            .read("xl/pivotTables/pivotTable1.xml")
            .unwrap()
    };
    assert_eq!(
        definition(dir.join("source252b.xlsx")),
        definition(s.dir().join("ibis252.xlsx"))
    );
    s.reload_saved();
    s.settle();
    assert_eq!(book(&mut s), expected);
    run(
        &mut s,
        &rt,
        r#"    If ActiveSheet.ChartObjects(1).Chart.ChartTitle.Text <> "After" Then Err.Raise 10"#,
    )
    .unwrap();
}
