// SPDX-License-Identifier: AGPL-3.0-only

//! Regressions for idioms that ordinary recorded and hand-written macros use.

use ibis_doc_model::Document;
use ibis_formats::{Kind, blank};

fn run(source: &str) -> Vec<String> {
    let mut document = Document::new(blank(Kind::Workbook));
    let sheet = document.presentation().slides[0].id;
    super::run_workbook_macro(&mut document, sheet, source, "Main", &[])
        .unwrap()
        .immediate_output
}

#[test]
fn clearing_requires_whole_merged_areas_like_excel() {
    let output = run(r#"
Sub Main()
    Range("A1:B1").Merge
    Range("A1").Value = "head"
    Range("C1").Value = 3
    On Error Resume Next
    Range("A1").ClearContents
    Debug.Print Err.Number, Range("A1").Value
    Err.Clear
    Range("B1:C1").ClearContents
    Debug.Print Err.Number
    Err.Clear
    Range("A1:C3").ClearContents
    Debug.Print Err.Number, IsEmpty(Range("A1").Value), IsEmpty(Range("C1").Value), Range("A1").MergeCells
    Range("A1").Value = "again"
    Range("A1").MergeArea.ClearContents
    Debug.Print Err.Number, IsEmpty(Range("A1").Value)
    Range("A1").Value = "sheet"
    Cells.ClearContents
    Debug.Print Err.Number, IsEmpty(Range("A1").Value)
End Sub
"#);
    assert_eq!(
        output,
        [
            "1004\thead",
            "1004",
            "0\tTrue\tTrue\tTrue",
            "0\tTrue",
            "0\tTrue",
        ]
    );
}

#[test]
fn vba_clear_partial_merge_rejects_sparse_ranges_before_editing_other_cells() {
    let output = run(r#"
Sub Main()
    Range("B2:C3").Merge
    Range("B2").Value = "kept"
    Range("A1").Value = 99
    On Error Resume Next
    Columns("A:B").ClearContents
    Debug.Print Err.Number, Range("A1").Value, Range("B2").Value
    Err.Clear
    Columns("A:C").ClearContents
    Debug.Print Err.Number, IsEmpty(Range("A1").Value), IsEmpty(Range("B2").Value), Range("B2:C3").MergeCells
End Sub
"#);
    assert_eq!(output, ["1004\t99\tkept", "0\tTrue\tTrue\tTrue"]);
}
