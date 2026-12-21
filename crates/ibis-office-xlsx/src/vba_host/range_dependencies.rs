// SPDX-License-Identifier: AGPL-3.0-only

use ibis_doc_model::{CellRange, sheet_calc::BookView};
use ibis_vba::{HostError, Value};

use crate::trace::ReferenceContext;

use super::{
    MAX_CELL_TEXT_BYTES, MAX_RANGE_COMBINATION_CHECKS, MAX_ROW, RangeObject, RangeView,
    WorksheetHost, corners,
};

impl WorksheetHost<'_> {
    pub(super) fn range_dependencies(
        &mut self,
        range: &RangeObject,
        precedents: bool,
        transitive: bool,
    ) -> Result<Option<Value>, HostError> {
        if range.worksheet != self.active_worksheet {
            return Err(HostError::new(
                1004,
                "Dependency tracing requires the active worksheet",
            ));
        }
        let budget_error =
            || HostError::new(28, "VBA worksheet dependency inspection limit exceeded");
        let sheet = self.sheet(range.worksheet)?;
        let book = self
            .staged
            .presentation()
            .workbook
            .as_deref()
            .ok_or_else(|| HostError::new(1004, "Workbook unavailable"))?;
        let sheet_index = self.workbook_sheet_index(range.worksheet)?;
        let sheet_name = &book.sheets[sheet_index].name;
        let view = BookView::new(self.staged.presentation());
        let sheet_names: Vec<_> = book.sheets.iter().map(|sheet| sheet.name.clone()).collect();
        let candidates = if precedents && !transitive {
            let first = range.areas.iter().map(|area| area.first_row).min().unwrap();
            let last = range.areas.iter().map(|area| area.last_row).max().unwrap();
            sheet.cells_in_rows(first, last)
        } else {
            sheet.cells_in_rows(0, MAX_ROW)
        };
        let intersects = |areas: &[CellRange], target| {
            areas.iter().any(|area| area.intersection(target).is_some())
        };
        let mut dependencies = Vec::new();
        let mut checks = self.range_combination_checks;
        let mut inspected_bytes = 0usize;
        let mut trace_budget = MAX_RANGE_COMBINATION_CHECKS;
        for cell in candidates {
            let Some(formula) = cell.formula.as_deref() else {
                continue;
            };
            let cell = corners(cell.row, cell.column, cell.row, cell.column);
            if precedents && !transitive {
                checks += range.areas.len();
                if checks > MAX_RANGE_COMBINATION_CHECKS {
                    return Err(budget_error());
                }
                if !intersects(&range.areas, cell) {
                    continue;
                }
            }
            inspected_bytes = inspected_bytes.saturating_add(formula.len());
            if inspected_bytes > MAX_CELL_TEXT_BYTES {
                return Err(budget_error());
            }
            let Ok(expression) = ibis_calc::formula::parse(formula.trim_start_matches('=')) else {
                continue;
            };
            let mut references = Vec::new();
            crate::trace::collect_references_with_budget(
                &expression,
                &ReferenceContext {
                    names: &book.names,
                    sheet_names: &sheet_names,
                    table_cell: Some((&view, cell.first_row, cell.first_column)),
                },
                Some(sheet_index),
                0,
                &mut references,
                &mut trace_budget,
            );
            if trace_budget == 0 {
                return Err(budget_error());
            }
            let local: Vec<_> = references
                .into_iter()
                .filter_map(|reference| {
                    (!reference.workbook_or_sheet_span
                        && reference
                            .sheet
                            .as_ref()
                            .is_none_or(|name| name.eq_ignore_ascii_case(sheet_name)))
                    .then_some(corners(
                        reference.min_row,
                        reference.min_col,
                        reference.max_row,
                        reference.max_col,
                    ))
                })
                .collect();
            if !local.is_empty() {
                dependencies.push((cell, local));
            }
        }
        let mut visited = vec![false; dependencies.len()];
        let mut frontier = range.areas.to_vec();
        let mut results = Vec::new();
        while !frontier.is_empty() {
            let mut next = Vec::new();
            for ((cell, references), visited) in dependencies.iter().zip(&mut visited) {
                checks += 1;
                if checks > MAX_RANGE_COMBINATION_CHECKS {
                    return Err(budget_error());
                }
                if *visited {
                    continue;
                }
                let compared = if precedents {
                    std::slice::from_ref(cell)
                } else {
                    references.as_slice()
                };
                checks = checks.saturating_add(compared.len().saturating_mul(frontier.len()));
                if checks > MAX_RANGE_COMBINATION_CHECKS {
                    return Err(budget_error());
                }
                if compared
                    .iter()
                    .any(|&candidate| intersects(&frontier, candidate))
                {
                    *visited = true;
                    if precedents {
                        next.extend(references.iter().copied());
                    } else {
                        next.push(*cell);
                    }
                }
            }
            results.extend(next.iter().copied());
            if !transitive {
                break;
            }
            frontier = next;
        }
        self.range_combination_checks = checks;
        if results.is_empty() {
            return Err(HostError::new(1004, "No cells were found"));
        }
        let areas = self.combine_range_union(results)?;
        self.register_range(range.worksheet, areas.into(), RangeView::Cells)
    }
}

#[cfg(test)]
mod tests {
    use ibis_doc_model::Document;
    use ibis_formats::{Kind, blank};

    use super::super::run_workbook_macro;

    #[test]
    fn vba_range_dependencies_follow_tables_data_headers_and_current_row() {
        let mut document = Document::new(blank(Kind::Workbook));
        let sheet = document.presentation().slides[0].id;
        let result = run_workbook_macro(
            &mut document,
            sheet,
            r#"
Option Explicit
Sub Run()
    Dim sales As ListObject, other As Worksheet, remote As ListObject
    Range("A1:C1").Value2 = Array("Qty", "Price", "Amount")
    Range("A2:A4").Value2 = 4
    Range("B2:B4").Value2 = 7
    Set sales = ActiveSheet.ListObjects.Add(xlSrcRange, Range("A1:C4"), , xlYes)
    sales.Name = "Sales"
    Set other = Worksheets.Add(After:=ActiveSheet)
    other.Range("A1:A2").Value2 = 2
    other.Range("A1").Value2 = "Qty"
    Set remote = other.ListObjects.Add(xlSrcRange, other.Range("A1:A2"), , xlYes)
    remote.Name = "RemoteSales"
    Worksheets(1).Activate
    Range("C3").Formula = "=[@Qty]*[@Price]"
    Range("E1").Formula = "=SUM(Sales[Qty],RemoteSales[Qty])"
    Range("E2").Formula = "=COUNTA(Sales[[#Headers],[Price]])"
    Names.Add "TableQty", "=Sales[Qty]"
    Range("F3").Formula = "=SUM(TableQty)"
    Debug.Print Range("C3").DirectPrecedents.Address
    Debug.Print Range("E1").DirectPrecedents.Address
    Debug.Print Range("E2").DirectPrecedents.Address
    Debug.Print Range("F3").DirectPrecedents.Address
    Debug.Print Range("A3").DirectDependents.Address
    Debug.Print Range("A4").DirectDependents.Address
    Debug.Print Range("B1").DirectDependents.Address
End Sub
"#,
            "Run",
            &[],
        )
        .unwrap();
        assert_eq!(
            result.immediate_output,
            [
                "$A$3:$B$3",
                "$A$2:$A$4",
                "$B$1",
                "$A$2:$A$4",
                "$E$1,$C$3,$F$3",
                "$E$1,$F$3",
                "$E$2",
            ]
        );
    }

    #[test]
    fn vba_direct_dependencies_return_only_local_ranges_on_the_active_sheet() {
        let mut document = Document::new(blank(Kind::Workbook));
        let sheet = document.presentation().slides[0].id;
        let result = run_workbook_macro(
            &mut document,
            sheet,
            r#"
Option Explicit
Sub Run()
    Dim other As Worksheet
    Set other = Worksheets.Add(After:=ActiveSheet)
    other.Name = "Other"
    other.Range("A1").Formula = "=Sheet1!A1"
    Worksheets(1).Activate
    Names.Add "LocalCell", "=Sheet1!$C$2"
    Range("A1").Value2 = 3
    Range("B2").Formula = "=SUM(A1:A2,LocalCell)+Other!A1"
    Range("D4").Formula = "=B2"
    Range("F6").Formula = "=SUM(A:A)"
    Debug.Print Range("B2").DirectPrecedents.Address
    Debug.Print Range("A1").DirectDependents.Address
    Debug.Print Range("B2").DirectDependents.Address
    Debug.Print Range("D4").Precedents.Address
    Debug.Print Range("A1").Dependents.Address
    Debug.Print Range("F6").DirectPrecedents.CountLarge, Range("F6").DirectPrecedents.Column
    Range("H1").Formula = "=H2"
    Range("H2").Formula = "=H1"
    Debug.Print Range("H1").Precedents.CountLarge, Range("H1").Dependents.CountLarge
    On Error Resume Next
    Debug.Print Range("A1").DirectPrecedents.Address
    Debug.Print Err.Number
    Err.Clear
    Debug.Print other.Range("A1").DirectPrecedents.Address
    Debug.Print Err.Number
End Sub
"#,
            "Run",
            &[],
        )
        .unwrap();
        assert_eq!(
            result.immediate_output,
            [
                "$A$1:$A$2,$C$2",
                "$B$2,$F$6",
                "$D$4",
                "$A$1:$A$2,$B$2:$C$2",
                "$B$2,$F$6,$D$4",
                "1048576\t1",
                "2\t2",
                "1004",
                "1004"
            ]
        );
    }
}
