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
        let arrays = &sheet.legacy_array_regions;
        if range.areas.len().saturating_mul(arrays.len()) > MAX_RANGE_COMBINATION_CHECKS {
            return Err(HostError::new(
                28,
                "VBA legacy array inspection limit exceeded",
            ));
        }
        if name == "hasarray" {
            let covered: u64 = arrays
                .values()
                .flat_map(|&array| {
                    range
                        .areas
                        .iter()
                        .filter_map(move |area| area.intersection(array))
                })
                .map(range_count)
                .sum();
            let total: u64 = range.areas.iter().copied().map(range_count).sum();
            return Ok(Some(match covered {
                0 => Value::Boolean(false),
                covered if covered == total => Value::Boolean(true),
                _ => Value::Null,
            }));
        }
        let mut containing = arrays.iter().filter(|&(_, &array)| {
            range
                .areas
                .iter()
                .all(|&area| area.intersection(array) == Some(area))
        });
        let Some((&(row, column), &array)) = containing.next() else {
            return if name == "formulaarray" {
                Ok(Some(Value::Null))
            } else {
                Err(HostError::new(
                    1004,
                    "The range is not in one legacy array formula",
                ))
            };
        };
        if containing.next().is_some() {
            return Err(HostError::new(
                1004,
                "The range has overlapping legacy array formulas",
            ));
        }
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
    Range("B2:C3").Value2 = 3
    Range("B2").Formula = "=3"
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
    Debug.Print Range("B2:C3").HasArray, IsNull(Range("B2:D3").HasArray)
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
    Range("B2:C3").RemoveDuplicates Columns:=Array(1), Header:=xlNo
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
                "$B$2:$C$3\t=3\tTrue",
                "True\tTrue",
                "True\tFalse",
                "1004\t3",
                "1004\t=3",
                "1004\t$B$2:$C$3",
                "1004\t$B$2:$C$3",
                "1004\t=3",
                "1004\t$B$2:$C$3",
                "1004\t3",
                "1004\t3",
                "1004\tFalse\t=3",
                "0\t42",
            ]
        );
        let saved = workbook
            .source
            .save(document.presentation(), Default::default())
            .unwrap();
        let reopened = open(saved).unwrap();
        let model =
            ibis_doc_model::sheet_calc::sheet_of_slide(&reopened.presentation.slides[0]).unwrap();
        assert_eq!(model.legacy_array_regions.len(), 1);
        assert_eq!(
            model.cell(5, 8).unwrap().value,
            ibis_doc_model::CellValue::Number(42.)
        );
        assert_eq!(document.undo_len(), 1);
        assert!(document.undo());
    }
}
