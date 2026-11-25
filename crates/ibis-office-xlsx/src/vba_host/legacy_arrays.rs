// SPDX-License-Identifier: AGPL-3.0-only

use std::sync::Arc;

use ibis_doc_model::{CellRange, Sheet};
use ibis_vba::{HostError, Value};

use super::{MAX_RANGE_COMBINATION_CHECKS, RangeObject, RangeView, WorksheetHost, range_count};

impl WorksheetHost<'_> {
    pub(super) fn legacy_array_member(
        &mut self,
        range: &RangeObject,
        name: &str,
        arguments: &[Value],
    ) -> Result<Option<Value>, HostError> {
        if !arguments.is_empty() {
            return Err(HostError::new(
                450,
                "Array formula properties take no arguments",
            ));
        }
        let sheet = self.sheet(range.worksheet)?;
        let first = range.areas[0];
        let group = legacy_group_at(sheet, first.first_row, first.first_column);
        if name == "hasarray" {
            if group.is_some() {
                return Ok(Some(Value::Boolean(true)));
            }
            check_array_inspection_budget(sheet, range.areas.len())?;
            return Ok(Some(
                if sheet.legacy_array_regions.values().any(|&array| {
                    range
                        .areas
                        .iter()
                        .any(|area| area.intersection(array).is_some())
                }) {
                    Value::Null
                } else {
                    Value::Boolean(false)
                },
            ));
        }
        let Some(((row, column), array)) = group else {
            return if name == "formulaarray" {
                Ok(Some(Value::Null))
            } else {
                Err(HostError::new(
                    1004,
                    "The first cell is outside a legacy array formula",
                ))
            };
        };
        if name == "currentarray" {
            return self.register_range(range.worksheet, Arc::from([array]), RangeView::Cells);
        }
        let formula = sheet
            .cell(row, column)
            .and_then(|cell| cell.formula.as_deref())
            .ok_or_else(|| HostError::new(1004, "The legacy array formula is unavailable"))?;
        Ok(Some(Value::Text(format!(
            "={}",
            formula.trim_start_matches('=')
        ))))
    }
}

pub(super) fn legacy_group_at(
    sheet: &Sheet,
    row: u32,
    column: u32,
) -> Option<((u32, u32), CellRange)> {
    sheet
        .legacy_array_regions
        .range(..=(row, u32::MAX))
        .rev()
        .find(|&(_, &area)| area.contains_cell(row, column))
        .map(|(&anchor, &area)| (anchor, area))
}

pub(super) fn legacy_formula_at(
    sheet: &Sheet,
    row: u32,
    column: u32,
) -> Option<(&str, (u32, u32))> {
    let (anchor, _) = legacy_group_at(sheet, row, column)?;
    let formula = sheet.cell(anchor.0, anchor.1)?.formula.as_deref()?;
    Some((formula, anchor))
}

pub(super) fn check_array_inspection_budget(sheet: &Sheet, cells: usize) -> Result<(), HostError> {
    if cells.saturating_mul(sheet.legacy_array_regions.len()) > MAX_RANGE_COMBINATION_CHECKS {
        Err(HostError::new(
            28,
            "VBA legacy array inspection limit exceeded",
        ))
    } else {
        Ok(())
    }
}

pub(super) fn selected_legacy_cells(
    sheet: &Sheet,
    areas: &[CellRange],
) -> Result<std::collections::HashSet<(u32, u32)>, HostError> {
    check_array_inspection_budget(sheet, areas.len())?;
    let intersecting: Vec<_> = sheet
        .legacy_array_regions
        .values()
        .flat_map(|&region| {
            areas
                .iter()
                .filter_map(move |area| area.intersection(region))
        })
        .collect();
    if intersecting.iter().copied().map(range_count).sum::<u64>() > super::MAX_RANGE_INSPECT_CELLS {
        return Err(HostError::new(
            28,
            "VBA legacy array inspection limit exceeded",
        ));
    }
    Ok(super::range_cells(&intersecting).collect())
}

pub(super) fn guard_legacy_array_edit(sheet: &Sheet, areas: &[CellRange]) -> Result<(), HostError> {
    if areas.len().saturating_mul(sheet.legacy_array_regions.len()) > MAX_RANGE_COMBINATION_CHECKS {
        return Err(HostError::new(
            28,
            "VBA legacy array inspection limit exceeded",
        ));
    }
    if sheet
        .legacy_array_regions
        .values()
        .any(|&array| areas.iter().any(|area| area.intersection(array).is_some()))
    {
        return Err(HostError::new(
            1004,
            "The write intersects a legacy array formula",
        ));
    }
    Ok(())
}

#[cfg(test)]
mod tests {
    use ibis_doc_model::Document;
    use ibis_formats::{Kind, blank_file, open};

    use crate::vba_host::run_workbook_macro;

    #[test]
    fn vba_legacy_array_properties_read_excel_storage_and_protect_all_members() {
        let workbook = open(blank_file(Kind::Workbook).unwrap()).unwrap();
        let mut document = Document::new(workbook.presentation);
        let sheet = document.presentation().slides[0].id;
        let seed = r#"
Sub Seed()
    Range("D4").Value2 = 99
    Range("B2:C3").Value2 = 33
    Range("B2").Formula = "=ROW(B2:C3)*10+COLUMN(B2:C3)"
    Range("A1").Formula2 = "=SEQUENCE(2,1)"
End Sub
"#;
        run_workbook_macro(&mut document, sheet, seed, "Seed", &[]).unwrap();
        let seed = workbook
            .source
            .save(document.presentation(), Default::default())
            .unwrap();
        let mut package = ibis_ooxml::Package::open(seed).unwrap();
        let part = package
            .names()
            .find(|name| name.starts_with("xl/worksheets/sheet"))
            .unwrap()
            .to_owned();
        let xml = package.xml_mut(&part).unwrap();
        let root = xml.root_element().unwrap();
        let anchor = xml
            .descendants(root)
            .into_iter()
            .find(|&node| xml.local_name(node) == "c" && xml.attr(node, "r") == Some("B2"))
            .unwrap();
        let formula = xml.child(anchor, "f").unwrap();
        xml.remove_attr(anchor, "cm");
        xml.set_attr(formula, "t", "array");
        xml.set_attr(formula, "ref", "B2:C3");
        let workbook = open(package.save(Default::default()).unwrap()).unwrap();
        let mut document = Document::new(workbook.presentation);
        let sheet = document.presentation().slides[0].id;
        let code = r#"
Sub ReadAndEdit()
    Debug.Print Range("B2").HasArray, Range("C3").HasArray, Range("I1").HasArray
    Debug.Print Range("C3").CurrentArray.Address, Range("C3").FormulaArray, IsNull(Range("I1").FormulaArray)
    Debug.Print Range("B2:C3").HasArray, Range("B2:D3").HasArray, Range("B2:D3").CurrentArray.Address
    Debug.Print Range("C3").Value2, Range("C3").Formula, Range("C3").FormulaR1C1
    Debug.Print Range("C3").HasFormula, Range("B2:C3").HasFormula, Range("B2:D3").HasFormula
    Debug.Print IsNull(Range("B1:D3").HasArray), IsNull(Range("B1:D3").FormulaArray)
    Debug.Print Range("B2:D3").FormulaArray
    Debug.Print Range("B1:D4").SpecialCells(xlCellTypeFormulas).Address
    Debug.Print Range("B1:D4").SpecialCells(xlCellTypeConstants).Address
    Debug.Print Range("A1").HasSpill, Range("B2").HasSpill
    On Error Resume Next
    Range("C3").Value2 = 55
    Debug.Print Err.Number, Range("C3").Value2
    Range("B2").Formula = "=6"
    Debug.Print Err.Number, Range("B2").FormulaArray
    Err.Clear
    Range("B1").Insert Shift:=xlShiftDown
    Debug.Print Err.Number, Range("C3").CurrentArray.Address
    Err.Clear
    Columns("A").Delete
    Debug.Print Err.Number, Range("B2").CurrentArray.Address
    Err.Clear
    Range("B2:C3").Sort Key1:=Range("B2"), Header:=xlNo
    Debug.Print Err.Number, Range("B2").FormulaArray
    Err.Clear
    Range("C2").Delete Shift:=xlShiftToLeft
    Debug.Print Err.Number, Range("B2").CurrentArray.Address
    Err.Clear
    Range("B2:C3").RemoveDuplicates Columns:=Array(2), Header:=xlNo
    Debug.Print Err.Number, Range("C3").Value2
    Err.Clear
    Columns("C").ClearContents
    Debug.Print Err.Number, Range("C3").Value2
    Err.Clear
    Application.DisplayAlerts = False
    Range("C2:D2").Merge
    Debug.Print Err.Number, Range("C2").MergeCells, Range("C2").FormulaArray
    Application.DisplayAlerts = True
    Err.Clear
    Range("I5").Value2 = 42
    Range("I4").Insert Shift:=xlShiftDown
    Debug.Print Err.Number, Range("I6").Value2
End Sub
"#;
        let result = run_workbook_macro(&mut document, sheet, code, "ReadAndEdit", &[]).unwrap();
        assert_eq!(
            result.immediate_output,
            [
                "True\tTrue\tFalse",
                "$B$2:$C$3\t=ROW(B2:C3)*10+COLUMN(B2:C3)\tTrue",
                "True\tTrue\t$B$2:$C$3",
                "33\t=ROW(B2:C3)*10+COLUMN(B2:C3)\t=ROW(RC:R[1]C[1])*10+COLUMN(RC:R[1]C[1])",
                "True\tTrue\tTrue",
                "True\tTrue",
                "=ROW(B2:C3)*10+COLUMN(B2:C3)",
                "$B$2:$C$3",
                "$D$4",
                "True\tFalse",
                "1004\t33",
                "1004\t=ROW(B2:C3)*10+COLUMN(B2:C3)",
                "1004\t$B$2:$C$3",
                "1004\t$B$2:$C$3",
                "1004\t=ROW(B2:C3)*10+COLUMN(B2:C3)",
                "1004\t$B$2:$C$3",
                "1004\t33",
                "1004\t33",
                "1004\tFalse\t=ROW(B2:C3)*10+COLUMN(B2:C3)",
                "0\t42",
            ]
        );
        let saved = workbook
            .source
            .save(document.presentation(), Default::default())
            .unwrap();
        let hydrated_package = ibis_ooxml::Package::open(saved.clone()).unwrap();
        let xml = hydrated_package.xml(&part).unwrap();
        let anchor = xml
            .descendants(xml.root_element().unwrap())
            .into_iter()
            .find(|&node| xml.local_name(node) == "c" && xml.attr(node, "r") == Some("B2"))
            .unwrap();
        let formula = xml.child(anchor, "f").unwrap();
        assert_eq!(xml.attr(anchor, "cm"), None);
        assert_eq!(xml.attr(formula, "t"), Some("array"));
        assert_eq!(xml.attr(formula, "ref"), Some("B2:C3"));
        let reopened = open(saved).unwrap();
        let model =
            ibis_doc_model::sheet_calc::sheet_of_slide(&reopened.presentation.slides[0]).unwrap();
        assert_eq!(model.legacy_array_regions.len(), 1);
        assert!(!model.spills.contains_key(&(1, 1)));
        assert_eq!(
            model.cell(5, 8).unwrap().value,
            ibis_doc_model::CellValue::Number(42.)
        );
        assert_eq!(document.undo_len(), 1);
        assert!(document.undo());
    }
}
