// SPDX-License-Identifier: AGPL-3.0-only

use std::sync::Arc;

use ibis_doc_model::{CellRange, Command, Sheet, sheet_command::SheetCommand};
use ibis_vba::{HostError, Value};

use super::{
    MAX_CELL_TEXT_BYTES, MAX_CELL_WRITES, MAX_RANGE_COMBINATION_CHECKS, RangeObject, RangeView,
    WorksheetHost, active_spill, ensure_unlocked, range_cells, range_count,
};

impl WorksheetHost<'_> {
    pub(super) fn set_legacy_array_formula(
        &mut self,
        range: &RangeObject,
        formula: String,
        source_length: usize,
    ) -> Result<(), HostError> {
        let formula_bytes = formula.len();
        let (command, count) = self.legacy_array_command(
            self.sheet(range.worksheet)?, range, formula, source_length,
        )?;
        self.apply_cell_edits(
            range.worksheet,
            Some(&range.areas),
            Vec::new(),
            formula_bytes,
            vec![command],
        )?;
        self.writes += count;
        Ok(())
    }

    pub(super) fn legacy_array_command(
        &self,
        worksheet: &Sheet,
        range: &RangeObject,
        formula: String,
        source_length: usize,
    ) -> Result<(Command, usize), HostError> {
        let [area] = range.areas.as_ref() else {
            return Err(HostError::new(
                1004,
                "An array formula needs one contiguous range",
            ));
        };
        if source_length > 255 {
            return Err(HostError::new(
                1004,
                "An array formula cannot exceed 255 characters",
            ));
        }
        ibis_calc::formula::parse(&formula)
            .map_err(|_| HostError::new(1004, "Invalid worksheet array formula"))?;
        let count = range_count(*area);
        if count > (MAX_CELL_WRITES - self.writes) as u64 {
            return Err(HostError::new(28, "VBA cell write limit exceeded"));
        }
        if formula.len() > MAX_CELL_TEXT_BYTES - self.text_bytes {
            return Err(HostError::new(14, "VBA cell text budget exceeded"));
        }
        guard_legacy_array_replacement(worksheet, &range.areas)?;
        if worksheet
            .merges
            .iter()
            .any(|&merge| area.intersection(merge).is_some())
            || worksheet
                .tables
                .iter()
                .any(|table| area.intersection(table.range).is_some())
            || worksheet.spills.iter().any(|(&anchor, &spill)| {
                area.intersection(spill).is_some() && active_spill(worksheet, anchor, spill)
            })
        {
            return Err(HostError::new(
                1004,
                "The array formula intersects merged, table or spilled cells",
            ));
        }
        for (row, column) in range_cells(&range.areas) {
            ensure_unlocked(worksheet, row, column)?;
        }
        let command = Command::Sheet(SheetCommand::SetLegacyArray {
            sheet: range.worksheet,
            range: *area,
            formula,
        });
        Ok((command, count as usize))
    }

    pub(super) fn legacy_array_member(
        &mut self,
        range: &RangeObject,
        name: &str,
        arguments: &[Value],
    ) -> Result<Option<Value>, HostError> {
        match read_property(self.sheet(range.worksheet)?, &range.areas, name, arguments)? {
            LegacyRead::Area(array) => {
                self.register_range(range.worksheet, Arc::from([array]), RangeView::Cells)
            }
            LegacyRead::Scalar(value) => Ok(Some(value)),
        }
    }
}

pub(super) enum LegacyRead {
    Area(CellRange),
    Scalar(Value),
}

pub(super) fn read_property(
    sheet: &Sheet,
    areas: &[CellRange],
    name: &str,
    arguments: &[Value],
) -> Result<LegacyRead, HostError> {
    if !arguments.is_empty() {
        return Err(HostError::new(
            450,
            "Array formula properties take no arguments",
        ));
    }
    let first = areas[0];
    let group = legacy_group_at(sheet, first.first_row, first.first_column);
    if name == "hasarray" {
        if group.is_some() {
            return Ok(LegacyRead::Scalar(Value::Boolean(true)));
        }
        check_array_inspection_budget(sheet, areas.len())?;
        return Ok(LegacyRead::Scalar(
            if sheet.legacy_array_regions.values().any(|&array| {
                areas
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
            Ok(LegacyRead::Scalar(Value::Null))
        } else {
            Err(HostError::new(
                1004,
                "The first cell is outside a legacy array formula",
            ))
        };
    };
    if name == "currentarray" {
        return Ok(LegacyRead::Area(array));
    }
    let formula = sheet
        .cell(row, column)
        .and_then(|cell| cell.formula.as_deref())
        .ok_or_else(|| HostError::new(1004, "The legacy array formula is unavailable"))?;
    Ok(LegacyRead::Scalar(Value::Text(format!(
        "={}",
        formula.trim_start_matches('=')
    ))))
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

pub(super) fn guard_legacy_array_replacement(
    sheet: &Sheet,
    areas: &[CellRange],
) -> Result<(), HostError> {
    check_array_inspection_budget(sheet, areas.len())?;
    for &group in sheet.legacy_array_regions.values() {
        if areas.iter().any(|area| area.intersection(group).is_some())
            && !areas
                .iter()
                .any(|area| area.intersection(group) == Some(group))
        {
            return Err(HostError::new(
                1004,
                "Part of an array formula cannot be changed",
            ));
        }
    }
    Ok(())
}

#[cfg(test)]
mod tests {
    use ibis_doc_model::Document;
    use ibis_formats::{Kind, blank_file, open};

    use crate::vba_host::run_workbook_macro;

    #[test]
    fn vba_legacy_array_native_probe_records_comparable_results() {
        let workbook = open(blank_file(Kind::Workbook).unwrap()).unwrap();
        let source =
            include_str!("../../../ibis-vba/tests/fixtures/worksheet_formula_array_parity.bas");
        for (variable, procedure) in [
            ("IBIS_VBA_FORMULA_ARRAY_PROBE_PATH", "ProbeFormulaArray"),
            (
                "IBIS_VBA_FORMULA_ARRAY_ASSIGNMENTS_PROBE_PATH",
                "ProbeFormulaArrayAssignments",
            ),
        ] {
            if let Some(path) = std::env::var_os(variable) {
                let (_, body) = source.split_once('\n').unwrap();
                let auto_open =
                    format!("{body}\nPublic Sub Auto_Open()\n    {procedure}\nEnd Sub\n");
                crate::vba_inspector::save_new_project_copy(
                    &workbook.source,
                    &workbook.presentation,
                    &auto_open,
                    std::path::Path::new(&path),
                )
                .unwrap();
            }
        }
        let mut document = Document::new(workbook.presentation);
        let sheet = document.presentation().slides[0].id;
        run_workbook_macro(&mut document, sheet, source, "ProbeFormulaArray", &[]).unwrap();
        let model =
            ibis_doc_model::sheet_calc::sheet_of_slide(&document.presentation().slides[0]).unwrap();
        use ibis_doc_model::CellValue;
        let read_results = |model: &ibis_doc_model::Sheet| -> Vec<_> {
            (0..7)
                .map(|row| model.cell(row, 1).unwrap().value.clone())
                .collect()
        };
        let actual = read_results(model);
        assert_eq!(
            actual,
            [
                CellValue::Text("20,31".into()),
                CellValue::Text("36,37".into()),
                CellValue::Text("$E$1:$F$2".into()),
                CellValue::Number(3.),
                CellValue::Bool(true),
                CellValue::Number(1004.),
                CellValue::Bool(false),
            ]
        );
        if let Some(path) = std::env::var_os("IBIS_VBA_FORMULA_ARRAY_EXCEL_RESULT") {
            let native = open(std::fs::read(path).unwrap()).unwrap();
            let native_sheet =
                ibis_doc_model::sheet_calc::sheet_of_slide(&native.presentation.slides[0]).unwrap();
            assert_eq!(read_results(native_sheet), actual);
            assert_eq!(
                native_sheet.legacy_array_regions,
                model.legacy_array_regions
            );
        }
    }

    #[test]
    fn vba_legacy_array_accepts_variant_and_literal_assignments() {
        use ibis_doc_model::{CellValue, sheet_calc::sheet_of_slide};

        let workbook = open(blank_file(Kind::Workbook).unwrap()).unwrap();
        let source =
            include_str!("../../../ibis-vba/tests/fixtures/worksheet_formula_array_parity.bas");
        let mut document = Document::new(workbook.presentation);
        let sheet = document.presentation().slides[0].id;
        run_workbook_macro(
            &mut document,
            sheet,
            source,
            "ProbeFormulaArrayAssignments",
            &[],
        )
        .unwrap();
        let read = |model: &ibis_doc_model::Sheet| {
            std::array::from_fn::<_, 9, _>(|row| {
                std::array::from_fn::<_, 3, _>(|column| {
                    model.cell(row as u32, column as u32).unwrap().value.clone()
                })
            })
        };
        let rust = read(sheet_of_slide(&document.presentation().slides[0]).unwrap());
        for (row, value) in [
            CellValue::Number(1.),
            CellValue::Number(42.),
            CellValue::Text("plain text".into()),
            CellValue::Bool(true),
            CellValue::Number(8.),
            CellValue::Number(10.),
            CellValue::Bool(true),
        ]
        .into_iter()
        .enumerate()
        {
            assert_eq!(
                rust[row],
                [CellValue::Number(0.), CellValue::Bool(false), value]
            );
        }
        assert_eq!(
            rust[7],
            [
                CellValue::Number(0.),
                CellValue::Bool(true),
                CellValue::Number(255.)
            ]
        );
        assert_eq!(
            rust[8],
            [
                CellValue::Number(1004.),
                CellValue::Bool(true),
                CellValue::Number(255.)
            ]
        );
        if let Some(path) = std::env::var_os("IBIS_VBA_FORMULA_ARRAY_ASSIGNMENTS_EXCEL_RESULT") {
            let native = open(std::fs::read(path).unwrap()).unwrap();
            assert_eq!(
                read(sheet_of_slide(&native.presentation.slides[0]).unwrap()),
                rust
            );
        }
    }

    #[test]
    fn vba_legacy_array_replacement_and_whole_column_clear_require_every_member() {
        let book = open(blank_file(Kind::Workbook).unwrap()).unwrap();
        let mut document = Document::new(book.presentation);
        let sheet = document.presentation().slides[0].id;
        let source = r#"
Sub ChangeArray()
    Range("C1:C2").FormulaArray = "=6"
    Range("A1").Value2 = "unchanged"
    On Error Resume Next
    Range("A1:C1").Value2 = 8
    Debug.Print Err.Number, Range("A1").Value2, Range("C2").Value2
    On Error GoTo 0
    Range("C1:C2").Value2 = 8
    Debug.Print Range("C1").HasArray, Range("C1").Value2, Range("C2").Value2
    Range("D1:D2").FormulaArray = "=7"
    Columns("D").ClearContents
    Debug.Print Range("D1").HasArray, IsEmpty(Range("D2").Value2)
End Sub
"#;
        let result = run_workbook_macro(&mut document, sheet, source, "ChangeArray", &[]).unwrap();
        assert_eq!(
            result.immediate_output,
            ["1004\tunchanged\t6", "False\t8\t8", "False\tTrue"]
        );
    }

    #[test]
    fn vba_legacy_array_creation_recalculates_preserves_styles_and_round_trips() {
        let workbook = open(blank_file(Kind::Workbook).unwrap()).unwrap();
        let mut document = Document::new(workbook.presentation);
        let sheet = document.presentation().slides[0].id;
        let source = r#"
Sub CreateAndUpdate()
    Range("A1").Value2 = 5
    Range("C2").NumberFormat = "0.00"
    Range("B1:C2").FormulaArray = "=A1+ROW(B1:C2)*10+COLUMN(B1:C2)"
    Range("E1").Formula = "=C2+1"
    Debug.Print Range("B1").Value2, Range("C1").Value2, Range("B2").Value2, Range("C2").Value2
    Debug.Print Range("C2").CurrentArray.Address, Range("C2").HasSpill
    Range("A1").Value2 = 10
    Debug.Print Range("C2").Value2, Range("E1").Value2, Range("C2").NumberFormat
    Range("H1:I2").FormulaArray = "=3"
    Range("H4").FormulaArray = "=SUM(A1:A2)"
    Debug.Print Range("I2").Value2, Range("H4").Value2, Range("H4").HasArray
    On Error Resume Next
    Range("C2").FormulaArray = "=99"
    Debug.Print Err.Number
    Err.Clear
    Range("C2").ClearContents
    Debug.Print Err.Number, Range("C2").Value2
    Err.Clear
    Range("J1").FormulaArray = "=1+" & String(253, "1")
    Debug.Print Err.Number, Range("J1").HasArray
End Sub
Sub Remove()
    Range("B1:C2").ClearContents
    Range("H4").ClearContents
    Debug.Print Range("B1").HasArray, Range("H4").HasArray, Range("C2").NumberFormat
End Sub
"#;
        let result =
            run_workbook_macro(&mut document, sheet, source, "CreateAndUpdate", &[]).unwrap();
        assert_eq!(
            result.immediate_output,
            [
                "17\t18\t27\t28",
                "$B$1:$C$2\tFalse",
                "33\t34\t0.00",
                "3\t10\tTrue",
                "1004",
                "1004\t33",
                "1004\tFalse",
            ]
        );
        assert!(document.undo());
        assert!(document.redo());

        let saved = workbook
            .source
            .save(document.presentation(), Default::default())
            .unwrap();
        let reopened = open(saved).unwrap();
        let mut document = Document::new(reopened.presentation);
        let sheet = document.presentation().slides[0].id;
        let model =
            ibis_doc_model::sheet_calc::sheet_of_slide(&document.presentation().slides[0]).unwrap();
        assert_eq!(model.legacy_array_regions.len(), 3);
        assert_eq!(
            model.cell(1, 2).unwrap().value,
            ibis_doc_model::CellValue::Number(33.)
        );
        assert!(!model.spills.contains_key(&(0, 1)));
        let result = run_workbook_macro(&mut document, sheet, source, "Remove", &[]).unwrap();
        assert_eq!(result.immediate_output, ["False\tFalse\t0.00"]);
        let saved = reopened
            .source
            .save(document.presentation(), Default::default())
            .unwrap();
        let reopened = open(saved).unwrap();
        let model =
            ibis_doc_model::sheet_calc::sheet_of_slide(&reopened.presentation.slides[0]).unwrap();
        assert_eq!(model.legacy_array_regions.len(), 1);
        assert_eq!(
            model.cell(1, 2).unwrap().value,
            ibis_doc_model::CellValue::Empty
        );
    }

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
