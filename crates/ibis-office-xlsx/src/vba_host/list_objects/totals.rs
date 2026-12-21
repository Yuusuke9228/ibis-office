// SPDX-License-Identifier: AGPL-3.0-only

use ibis_doc_model::{
    CellInput, CellRange, Command, PutCell, SheetCommand, SheetTable, TableTotal,
};
use ibis_vba::{HostError, ObjectHandle, Value};

use super::super::{MAX_CELL_WRITES, WorksheetHost};
use crate::table_design::{change_table_totals_visibility, table_total_input};

const CALCULATIONS: &[(&str, &str)] = &[
    ("xltotalscalculationnone", "none"),
    ("xltotalscalculationsum", "sum"),
    ("xltotalscalculationaverage", "average"),
    ("xltotalscalculationcount", "count"),
    ("xltotalscalculationcountnums", "countNums"),
    ("xltotalscalculationmin", "min"),
    ("xltotalscalculationmax", "max"),
    ("xltotalscalculationstddev", "stdDev"),
    ("xltotalscalculationvar", "var"),
    ("xltotalscalculationcustom", "custom"),
];

pub(in crate::vba_host) fn constant(name: &str) -> Option<i32> {
    CALCULATIONS
        .iter()
        .position(|&(symbol, _)| symbol == name)
        .map(|index| index as i32)
}

pub(crate) fn calculation_symbol(function: Option<&str>) -> Option<&'static str> {
    let function = function.unwrap_or("none");
    CALCULATIONS
        .iter()
        .find_map(|&(symbol, name)| (name == function && name != "custom").then_some(symbol))
}

pub(super) fn calculation(table: &SheetTable, index: u32) -> i32 {
    let Some(function) = table
        .totals
        .get(index as usize)
        .and_then(|total| total.function.as_deref())
    else {
        return 0;
    };
    CALCULATIONS
        .iter()
        .position(|&(_, name)| name == function)
        .unwrap_or(0) as i32
}

impl WorksheetHost<'_> {
    pub(super) fn set_list_totals_visible(
        &mut self,
        object: ObjectHandle,
        show: bool,
    ) -> Result<(), HostError> {
        let (id, index, original) = self.table_from_handle(object)?;
        if show == (original.totals_rows != 0) {
            return Ok(());
        }
        let sheet = self.sheet(id)?;
        if sheet.protection.is_some() {
            return Err(HostError::new(
                1004,
                "Worksheet protection restricts totals row editing",
            ));
        }
        let mut table = original.clone();
        let edited = change_table_totals_visibility(sheet, index, &mut table, show)
            .map_err(|error| HostError::new(1004, error))?;
        let area = CellRange {
            first_row: original.range.last_row.min(table.range.last_row) + 1,
            last_row: original.range.last_row.max(table.range.last_row),
            ..table.range
        };
        let cells = edited
            .into_iter()
            .map(|(row, column, input)| PutCell {
                row,
                column,
                input,
                style: None,
            })
            .collect();
        self.write_list_totals(id, index, table, cells, Some(area))
    }

    pub(super) fn set_list_column_total(
        &mut self,
        object: ObjectHandle,
        ordinal: u32,
        value: Value,
    ) -> Result<(), HostError> {
        let (id, index, original) = self.table_from_handle(object)?;
        let sheet = self.sheet(id)?;
        if sheet.protection.is_some() {
            return Err(HostError::new(
                1004,
                "Worksheet protection restricts totals row editing",
            ));
        }
        let number = value
            .into_long()
            .map_err(|(number, message)| HostError::new(number, message))?;
        let &(_, function) = CALCULATIONS
            .get(number as usize)
            .ok_or_else(|| HostError::new(1004, "The totals calculation is invalid"))?;
        if ordinal as usize >= original.columns.len() {
            return Err(HostError::new(1004, "The table column is unavailable"));
        }
        let mut table = original.clone();
        table
            .totals
            .resize(table.columns.len(), TableTotal::default());
        let row = table.range.last_row;
        let column = table.range.first_column + ordinal;
        let displayed = table.totals_rows != 0;
        let formula = if function == "custom" {
            let existing = if displayed {
                sheet
                    .cell(row, column)
                    .and_then(|cell| cell.formula.as_ref())
            } else {
                None
            };
            Some(
                existing
                    .or(table.totals[ordinal as usize].formula.as_ref())
                    .ok_or_else(|| {
                        HostError::new(1004, "A custom totals calculation requires a formula")
                    })?
                    .trim_start_matches('=')
                    .to_owned(),
            )
        } else {
            None
        };
        table.totals[ordinal as usize] = TableTotal {
            function: Some(function.into()),
            label: None,
            formula,
        };
        if table == *original {
            return Ok(());
        }
        let cells = if displayed {
            vec![PutCell {
                row,
                column,
                input: table_total_input(&table, ordinal as usize),
                style: None,
            }]
        } else {
            Vec::new()
        };
        let area = displayed.then_some(super::super::corners(row, column, row, column));
        self.write_list_totals(id, index, table, cells, area)
    }

    fn write_list_totals(
        &mut self,
        sheet: ibis_doc_model::SlideId,
        index: usize,
        table: SheetTable,
        cells: Vec<PutCell>,
        target: Option<CellRange>,
    ) -> Result<(), HostError> {
        let count = cells.len().max(1);
        if count > MAX_CELL_WRITES - self.writes {
            return Err(HostError::new(28, "VBA write limit exceeded"));
        }
        let bytes = cells
            .iter()
            .map(|edit| match &edit.input {
                CellInput::Formula(text)
                | CellInput::Value(ibis_doc_model::CellValue::Text(text)) => text.len(),
                _ => 0,
            })
            .sum::<usize>();
        if bytes > super::super::MAX_CELL_TEXT_BYTES - self.text_bytes {
            return Err(HostError::new(28, "VBA text write limit exceeded"));
        }
        let command = SheetCommand::SetTable {
            sheet,
            index,
            table: Some(table),
            cells,
        };
        if let Some(target) = target {
            self.apply_cell_edits(
                sheet,
                Some(&[target]),
                Vec::new(),
                bytes,
                vec![Command::Sheet(command)],
            )?;
        } else {
            self.execute_recalculating(command)?;
        }
        self.writes += count;
        Ok(())
    }
}

#[cfg(test)]
mod tests {
    use ibis_doc_model::Document;
    use ibis_formats::{Kind, blank_file, open};

    use crate::vba_host::run_workbook_macro;

    #[test]
    fn vba_table_totals_keep_hidden_calculations_and_custom_formulas_through_xlsx() {
        let opened = open(blank_file(Kind::Workbook).unwrap()).unwrap();
        let mut document = Document::new(opened.presentation);
        let sheet = document.presentation().slides[0].id;
        let code = r#"
Sub Prepare()
    Dim t As ListObject, amounts As ListColumn
    Range("A1").Value2 = "Item"
    Range("B1").Value2 = "Units"
    Range("A2").Value2 = "A"
    Range("A3").Value2 = "B"
    Range("B2").Value2 = 5
    Range("B3").Value2 = 7
    Set t = ActiveSheet.ListObjects.Add(xlSrcRange, Range("A1:B3"), , xlYes)
    Set amounts = t.ListColumns("Units")
    amounts.TotalsCalculation = xlTotalsCalculationSum
    Debug.Print t.ShowTotals, amounts.TotalsCalculation, amounts.Total Is Nothing
    t.ShowTotals = True
    Debug.Print t.TotalsRowRange.Address, amounts.Total.Value2
    amounts.TotalsCalculation = xlTotalsCalculationAverage
    Debug.Print amounts.Total.Value2
    amounts.Total.Formula = "=SUM(Table1[Units])*2"
    amounts.TotalsCalculation = xlTotalsCalculationCustom
    t.ShowTotals = False
    Debug.Print amounts.TotalsCalculation, IsEmpty(Range("B4").Value2)
    amounts.Name = "Quantity"
End Sub
Sub ReadBack()
    Dim t As ListObject, amounts As ListColumn
    Set t = ActiveSheet.ListObjects(1)
    Set amounts = t.ListColumns("Quantity")
    Debug.Print amounts.TotalsCalculation, t.ShowTotals
    t.ShowTotals = True
    Debug.Print amounts.Total.Value2, t.ListRows.Count
    t.ShowTotals = False
    Range("B4").Value2 = "keep"
    On Error Resume Next
    t.ShowTotals = True
    Debug.Print Err.Number, t.ShowTotals, Range("B4").Value2
End Sub
"#;
        let result = run_workbook_macro(&mut document, sheet, code, "Prepare", &[]).unwrap();
        assert_eq!(
            result.immediate_output,
            ["False\t1\tTrue", "$A$4:$B$4\t12", "6", "9\tTrue"]
        );
        let bytes = opened
            .source
            .save(document.presentation(), Default::default())
            .unwrap();
        let mut document = Document::new(open(bytes).unwrap().presentation);
        let sheet = document.presentation().slides[0].id;
        let result = run_workbook_macro(&mut document, sheet, code, "ReadBack", &[]).unwrap();
        assert_eq!(
            result.immediate_output,
            ["9\tFalse", "24\t2", "1004\tFalse\tkeep"]
        );
        assert_eq!(document.undo_len(), 1);
        assert!(document.undo());
    }
}
