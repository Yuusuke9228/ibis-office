// SPDX-License-Identifier: AGPL-3.0-only

use std::collections::BTreeMap;

use ibis_doc_model::{CellStyle, Command, EMU_PER_POINT, SheetCommand, sheet_command::Axis};
use ibis_vba::{HostError, Value};

use super::{
    MAX_CELL_WRITES, MAX_RANGE_INSPECT_CELLS, RangeObject, RangeView, WorksheetHost,
    axis_visibility::whole_axis,
};

pub(super) fn measure_text_pt(text: &str, style: &CellStyle, default: &CellStyle) -> f32 {
    let font = style
        .font
        .as_deref()
        .or(default.font.as_deref())
        .unwrap_or("Calibri");
    let size = f64::from(style.font_size.max(100)) / 100.0;
    ibis_formats::font_digit::text_width_pt(font, size, style.bold, text).unwrap_or_else(|| {
        text.chars()
            .map(|character| size * if character.is_ascii() { 0.55 } else { 1.0 })
            .sum()
    }) as f32
}

impl WorksheetHost<'_> {
    pub(super) fn autofit_range(
        &mut self,
        range: &RangeObject,
        args: &[Value],
    ) -> Result<Option<Value>, HostError> {
        if !args.is_empty() {
            return Err(HostError::new(450, "Range.AutoFit takes no arguments"));
        }
        let axis = match range.view {
            RangeView::Columns => Axis::Columns,
            RangeView::Rows => Axis::Rows,
            _ => whole_axis(range.view, &range.areas, "AutoFit")?,
        };
        if axis == Axis::Rows {
            return Err(HostError::new(1004, "Automatic row height is unavailable"));
        }
        let worksheet = range.worksheet;
        let sheet = self.sheet(worksheet)?;
        if sheet
            .protection
            .as_ref()
            .is_some_and(|protection| !protection.allowed.format_columns)
        {
            return Err(HostError::new(
                1004,
                "Worksheet protection restricts column formatting",
            ));
        }
        let fallback = CellStyle::default();
        let default = self
            .staged
            .presentation()
            .workbook
            .as_ref()
            .and_then(|book| book.default_style.as_ref())
            .unwrap_or(&fallback);
        let mut remaining = MAX_RANGE_INSPECT_CELLS as usize;
        let mut widest = BTreeMap::<u32, f32>::new();
        for area in range.areas.iter() {
            let cells = sheet.cells_in_rows(area.first_row, area.last_row);
            remaining = remaining
                .checked_sub(cells.len())
                .ok_or_else(|| HostError::new(28, "VBA column sizing inspection limit exceeded"))?;
            for cell in cells.iter().filter(|cell| {
                (area.first_column..=area.last_column).contains(&cell.column)
                    && !cell.text.is_empty()
                    && !sheet.is_col_hidden(cell.column)
                    && sheet.merge_at(cell.row, cell.column).is_none()
            }) {
                let style = sheet.styles.get(cell.style as usize).unwrap_or(default);
                let width = cell
                    .text
                    .split('\n')
                    .map(|line| measure_text_pt(line.trim_end_matches('\r'), style, default))
                    .fold(0.0, f32::max);
                let points = f64::from(style.font_size.max(100)) / 100.0;
                let digit = ibis_formats::EXCEL_METRICS
                    .digit_pt(style.font.as_deref().or(default.font.as_deref()), points)
                    as f32;
                let italic = if style.italic {
                    2.0 * points as f32 / 12.0
                } else {
                    0.0
                };
                let width = width + italic + style.indent as f32 * 3.0 * digit;
                let prior = widest.entry(cell.column).or_default();
                *prior = prior.max(width);
            }
        }
        let maximum = (crate::headers::max_column_width_pt(default.font_size as f32 / 100.0)
            * EMU_PER_POINT as f32) as i64;
        let commands: Vec<_> = widest
            .into_iter()
            .filter_map(|(column, width)| {
                if width <= 0.0 {
                    return None;
                }
                let size = crate::headers::fitted_width(width).min(maximum);
                if sheet.columns.get(column as usize) == Some(&size)
                    && !sheet.custom_columns.contains(&column)
                    && !sheet.widened_columns.contains(&column)
                {
                    return None;
                }
                Some(Command::Sheet(SheetCommand::SetColumnWidthFitted {
                    sheet: worksheet,
                    first: column,
                    last: column,
                    size,
                }))
            })
            .collect();
        if commands.len() > MAX_CELL_WRITES - self.writes {
            return Err(HostError::new(28, "VBA column sizing write limit exceeded"));
        }
        if !commands.is_empty() {
            let count = commands.len();
            self.write_formats(commands, count)?;
        }
        Ok(Some(Value::Empty))
    }
}

#[cfg(test)]
mod tests {
    use crate::vba_host::run_workbook_macro;
    use ibis_doc_model::Document;
    use ibis_formats::{Kind, blank_file, open};

    #[test]
    fn vba_column_autofit_uses_the_requested_rows_and_persists_widths() {
        let opened = open(blank_file(Kind::Workbook).unwrap()).unwrap();
        let mut document = Document::new(opened.presentation);
        let worksheet = document.presentation().slides[0].id;
        let source = r#"
Option Explicit
Sub Seed()
    Columns("A:D").ColumnWidth = 40
    Range("A1").Value2 = "abc"
    Range("A2").Value2 = String(60, "W")
    Range("B1").Value2 = "BB"
    Range("B2").Value2 = String(70, "W")
    Range("B2:C2").Merge
    Range("D1").Value2 = "keep hidden"
    Columns("D").Hidden = True
End Sub
Sub FitPartial()
    Range("A1:B1").Columns.AutoFit
    Debug.Print Columns("A").ColumnWidth < 12, Columns("B").ColumnWidth < 12
End Sub
Sub FitWhole()
    Columns("A:D").AutoFit
End Sub
Sub Inspect()
    Debug.Print Columns("A").ColumnWidth > 40, Columns("B").ColumnWidth < 12, Columns("D").Hidden
    Debug.Print Range("A2").Value2 = String(60, "W"), Range("B2:C2").MergeCells
End Sub
Sub Invalid()
    On Error Resume Next
    Range("A1:B1").AutoFit
    Debug.Print Err.Number
    Err.Clear
    Columns("A").AutoFit 1
    Debug.Print Err.Number
End Sub
"#;
        let run = |doc: &mut Document, sheet, name: &str| {
            run_workbook_macro(doc, sheet, source, name, &[])
                .unwrap()
                .immediate_output
        };
        run(&mut document, worksheet, "Seed");
        let undo = document.undo_len();
        assert_eq!(run(&mut document, worksheet, "Invalid"), ["1004", "450"]);
        assert_eq!(document.undo_len(), undo);
        assert_eq!(run(&mut document, worksheet, "FitPartial"), ["True\tTrue"]);
        run(&mut document, worksheet, "FitWhole");
        let expected = ["True\tTrue\tTrue", "True\tTrue"];
        assert_eq!(run(&mut document, worksheet, "Inspect"), expected);
        let bytes = opened
            .source
            .save(document.presentation(), Default::default())
            .unwrap();
        let mut reopened = Document::new(open(bytes).unwrap().presentation);
        let reopened_sheet = reopened.presentation().slides[0].id;
        assert_eq!(run(&mut reopened, reopened_sheet, "Inspect"), expected);
        assert_eq!(document.undo_len(), undo + 2);
        assert!(document.undo());
        assert_eq!(
            run(&mut document, worksheet, "Inspect"),
            ["False\tTrue\tTrue", "True\tTrue"]
        );
    }
}
