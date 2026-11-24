// SPDX-License-Identifier: AGPL-3.0-only

use std::borrow::Cow;
use std::collections::{BTreeMap, BTreeSet};

use ibis_calc::functions::WorksheetSearchPattern;
use ibis_doc_model::{CellEdit, CellInput, CellValue, Command, SheetCommand, StyleChange};
use ibis_vba::{HostError, Value};

use super::{
    CellChangeTargets, MAX_CELL_TEXT_BYTES, MAX_CELL_WRITES, RangeObject, WorksheetHost,
    address_flag, corners, ensure_writable, parse_range_value_text, range_geometry_argument,
    range_value_text_for_format,
};

pub(super) const PARAMETERS: &[&str] = &[
    "what",
    "replacement",
    "lookat",
    "searchorder",
    "matchcase",
    "matchbyte",
    "searchformat",
    "replaceformat",
    "formulaversion",
];

#[derive(Clone, Copy, Default)]
pub(super) struct ReplaceOptions {
    whole: bool,
    by_columns: bool,
    match_case: bool,
    match_byte: bool,
}

fn replace_text_argument(value: Option<&Value>, name: &str) -> Result<String, HostError> {
    match value {
        None | Some(Value::Missing) => Err(HostError::new(449, format!("{name} is required"))),
        Some(Value::Empty) => Ok(String::new()),
        Some(Value::Text(text)) => Ok(text.clone()),
        Some(Value::Boolean(value)) => Ok(if *value { "TRUE" } else { "FALSE" }.into()),
        Some(value) => value
            .worksheet_number()
            .map(|number| number.to_string())
            .ok_or_else(|| HostError::new(13, format!("Invalid Range.Replace {name}"))),
    }
}

impl WorksheetHost<'_> {
    pub(super) fn replace_in_range(
        &mut self,
        range: &RangeObject,
        arguments: &[Value],
    ) -> Result<Option<Value>, HostError> {
        if arguments.len() > PARAMETERS.len() {
            return Err(HostError::new(450, "Too many Range.Replace arguments"));
        }
        let what = replace_text_argument(arguments.first(), "What")?;
        let replacement = replace_text_argument(arguments.get(1), "Replacement")?;
        if what.encode_utf16().count() > 255 || replacement.encode_utf16().count() > 255 {
            return Err(HostError::new(1004, "Range.Replace text is too long"));
        }
        let previous = self.ranges.replace_options;
        let options = ReplaceOptions {
            whole: match range_geometry_argument(arguments.get(2))? {
                None => previous.whole,
                Some(1) => true,
                Some(2) => false,
                _ => return Err(HostError::new(1004, "Invalid Range.Replace LookAt")),
            },
            by_columns: match range_geometry_argument(arguments.get(3))? {
                None => previous.by_columns,
                Some(1) => false,
                Some(2) => true,
                _ => return Err(HostError::new(1004, "Invalid Range.Replace SearchOrder")),
            },
            match_case: address_flag(arguments.get(4), previous.match_case)?,
            match_byte: address_flag(arguments.get(5), previous.match_byte)?,
        };
        if address_flag(arguments.get(6), false)? || address_flag(arguments.get(7), false)? {
            return Err(HostError::new(
                1004,
                "Format-specific Range.Replace is unsupported",
            ));
        }
        if !matches!(
            range_geometry_argument(arguments.get(8))?,
            None | Some(0 | 1)
        ) {
            return Err(HostError::new(1004, "Invalid Range.Replace FormulaVersion"));
        }
        self.ranges.replace_options = options;
        if what.is_empty() {
            return Ok(Some(Value::Boolean(true)));
        }
        let pattern = if options.match_byte {
            WorksheetSearchPattern::new(&what, options.whole, options.match_case)
        } else {
            WorksheetSearchPattern::new_ignoring_width(&what, options.whole, options.match_case)
        };
        let worksheet = range.worksheet;
        let sheet = self.sheet(worksheet)?;
        let date1904 = sheet.book_context.date1904;
        let remaining_writes = MAX_CELL_WRITES - self.writes;
        let remaining_text = MAX_CELL_TEXT_BYTES - self.text_bytes;
        let mut seen = BTreeSet::new();
        let mut work = self.find_work;
        let mut text_bytes = 0;
        let mut formats: BTreeMap<&str, Vec<(u32, u32)>> = BTreeMap::new();
        let mut edits = Vec::new();
        for area in range.areas.iter() {
            for cell in sheet.cells_in_rows(area.first_row, area.last_row) {
                work = work.saturating_sub(1);
                if work == 0 {
                    return Err(HostError::new(28, "VBA Replace inspection limit exceeded"));
                }
                let (row, column) = (cell.row, cell.column);
                if !area.contains_cell(row, column) || seen.contains(&(row, column)) {
                    continue;
                }
                let content = match (&cell.formula, &cell.value) {
                    (Some(formula), _) => Cow::Owned(format!("={formula}")),
                    (None, CellValue::Empty) => continue,
                    (None, CellValue::Text(text)) => Cow::Borrowed(text.as_str()),
                    (None, CellValue::Number(number)) => Cow::Owned(number.to_string()),
                    (None, CellValue::Bool(value)) => {
                        Cow::Borrowed(if *value { "TRUE" } else { "FALSE" })
                    }
                    (None, CellValue::Error(error)) => Cow::Borrowed(error.as_str()),
                };
                work = work.saturating_sub(content.len().saturating_mul(what.len()));
                if work == 0 {
                    return Err(HostError::new(28, "VBA Replace inspection limit exceeded"));
                }
                let Some(output) = pattern
                    .replace(&content, &replacement, remaining_text - text_bytes)
                    .map_err(|_| HostError::new(14, "VBA cell text budget exceeded"))?
                else {
                    continue;
                };
                let format = sheet
                    .styles
                    .get(cell.style as usize)
                    .map_or("General", |style| style.number_format.as_str());
                let parse = || parse_range_value_text(&output, date1904, 1004);
                // Excel retains the original cell when the substituted
                // formula cannot be parsed and continues replacing other cells.
                let parsed = if output.is_empty() || cell.formula.is_some() {
                    parse()
                } else {
                    range_value_text_for_format(&output, format, parse)
                };
                let Ok((input, auto_format)) = parsed else {
                    continue;
                };
                if edits.len() == remaining_writes {
                    return Err(HostError::new(28, "VBA cell write limit exceeded"));
                }
                if sheet.pivots.iter().any(|pivot| {
                    pivot.location.contains_cell(row, column)
                        || crate::pivot_protect::page_block(pivot)
                            .is_some_and(|page| page.contains_cell(row, column))
                }) {
                    return Err(HostError::new(
                        1004,
                        "Range.Replace would change a PivotTable",
                    ));
                }
                ensure_writable(sheet, row, column)?;
                text_bytes += match &input {
                    CellInput::Value(CellValue::Text(text)) | CellInput::Formula(text) => {
                        text.len()
                    }
                    _ => 0,
                };
                if let Some(format) = auto_format {
                    formats.entry(format).or_default().push((row, column));
                }
                seen.insert((row, column));
                edits.push(CellEdit { row, column, input });
            }
        }
        self.find_work = work;
        if edits.is_empty() {
            return Ok(Some(Value::Boolean(true)));
        }
        if options.by_columns {
            edits.sort_unstable_by_key(|edit| (edit.column, edit.row));
        }
        let targets: Vec<_> = edits
            .iter()
            .map(|edit| corners(edit.row, edit.column, edit.row, edit.column))
            .collect();
        let formatting = formats
            .into_iter()
            .map(|(format, coordinates)| {
                Command::Sheet(SheetCommand::SetFormat {
                    sheet: worksheet,
                    ranges: ibis_doc_model::sheet::ranges_from_cells(coordinates),
                    change: StyleChange::NumberFormat(format.into()),
                })
            })
            .collect();
        self.apply_cell_edits_with_targets(
            worksheet,
            Some(CellChangeTargets::Separate(&targets)),
            edits,
            text_bytes,
            formatting,
        )?;
        Ok(Some(Value::Boolean(true)))
    }
}

#[cfg(test)]
mod tests {
    use ibis_doc_model::Document;
    use ibis_formats::{Kind, blank};

    use super::super::run_workbook_macro;

    #[test]
    fn vba_range_replace_preserves_boundaries_and_writes_only_matched_cells() {
        let mut document = Document::new(blank(Kind::Workbook));
        let sheet = document.presentation().slides[0].id;
        let vba = r#"
Sub Seed()
    Range("A1").Value2 = "alpha Alpha ALPHA"
    Range("A3").Formula2 = "=SIN(0)"
    Range("C1").Value2 = "a1b a2b"
    Range("C2").Value2 = "a*b ab"
    Range("C3").Value2 = "in between"
    Range("C4").Value2 = "ｶﾞ Ｇ ガ"
    Range("D1").Value2 = "target"
End Sub
Sub ReplaceCells()
    Debug.Print Range("A:A").Replace(What:="alpha", Replacement:="z", LookAt:=xlPart)
    Debug.Print Range("A1").Value2
    Debug.Print Range("A:A").Replace(What:="sin", Replacement:="COS", FormulaVersion:=xlReplaceFormula2)
    Debug.Print Range("A3").Value2, Range("A3").Formula2
    Debug.Print Range("C1,C2").Replace(What:="a?b", Replacement:="X")
    Debug.Print Range("C1").Value2, Range("C2").Value2, Range("C3").Value2
    Debug.Print Range("C4").Replace(What:="ガ", Replacement:="x", MatchByte:=True), Range("C4").Value2
    Debug.Print Range("C4").Replace(What:="ガ", Replacement:="y", MatchByte:=False), Range("C4").Value2
    Debug.Print Range("D1").Replace(What:="TARGET", Replacement:="change", MatchCase:=True)
    Debug.Print Range("D1").Replace(What:="TARGET", Replacement:="change")
    Debug.Print Range("D1").Replace(What:="TARGET", Replacement:="", MatchCase:=False)
    Debug.Print IsEmpty(Range("D1").Value2)
End Sub
Sub ReadBack()
    Debug.Print Range("A1").Value2, Range("D1").Value2
End Sub
"#;
        run_workbook_macro(&mut document, sheet, vba, "Seed", &[]).unwrap();
        let baseline = document.undo_len();
        let output = run_workbook_macro(&mut document, sheet, vba, "ReplaceCells", &[]).unwrap();
        assert_eq!(
            output.immediate_output,
            [
                "True",
                "z z z",
                "True",
                "1\t=COS(0)",
                "True",
                "X X\tX ab\tin between",
                "True\tｶﾞ Ｇ x",
                "True\ty Ｇ x",
                "True",
                "True",
                "True",
                "True",
            ]
        );
        assert_eq!(document.undo_len(), baseline + 1);
        assert!(document.undo());
        let output = run_workbook_macro(&mut document, sheet, vba, "ReadBack", &[]).unwrap();
        assert_eq!(output.immediate_output, ["alpha Alpha ALPHA\ttarget"]);
    }

    #[test]
    fn vba_range_replace_skips_invalid_formulas_and_delivers_each_cell_event() {
        let mut document = Document::new(blank(Kind::Workbook));
        let sheet = document.presentation().slides[0].id;
        let vba = r#"
Sub Seed()
    Range("A1").Value2 = "1"
    Range("A2").Formula2 = "=1+2"
    Range("A3").Value2 = "1"
End Sub
Sub Verify()
    Dim replaced As Boolean
    On Error Resume Next
    replaced = Range("A1:A3").Replace("1", ")")
    Debug.Print replaced
    Debug.Print Err.Number, Range("A1").Value2, Range("A2").Value2
End Sub
"#;
        run_workbook_macro(&mut document, sheet, vba, "Seed", &[]).unwrap();
        let mut runner = super::super::WorkbookMacro::load(vba).unwrap();
        let mut handlers = std::collections::BTreeMap::from([(
            sheet,
            super::super::WorkbookMacro::load(
                "Sub Worksheet_Change(ByVal Target As Range)\nDebug.Print Target.Address\nEnd Sub",
            )
            .unwrap(),
        )]);
        let output = super::super::WorkbookEventRuntime::default()
            .dispatch(
                &mut document,
                sheet,
                super::super::WorkbookExecution::Procedure {
                    runner: &mut runner,
                    procedure: "Verify",
                    form: None,
                    arguments: &mut [],
                },
                &mut handlers,
                None,
                &mut true,
            )
            .unwrap();
        assert_eq!(output.immediate_output, ["$A$1", "$A$3", "True", "0\t)\t3"]);
    }
}
