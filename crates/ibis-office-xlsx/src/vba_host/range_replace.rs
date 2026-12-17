// SPDX-License-Identifier: AGPL-3.0-only

use std::borrow::Cow;
use std::collections::{BTreeMap, BTreeSet};

use ibis_calc::functions::WorksheetSearchPattern;
use ibis_doc_model::{
    CellEdit, CellInput, CellStyle, CellValue, Command, SheetCommand, StyleChange,
};
use ibis_vba::{HostError, Value};

use super::{
    CellChangeTargets, FindLookIn, MAX_CELL_TEXT_BYTES, MAX_CELL_WRITES, RangeSheet, RangeSearchOptions,
    WorksheetHost, address_flag, corners, ensure_writable, parse_range_value_text,
    range_geometry_argument, range_value_text_for_format,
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
        object: ibis_vba::ObjectHandle,
        arguments: &[Value],
    ) -> Result<Option<Value>, HostError> {
        if arguments.len() > PARAMETERS.len() {
            return Err(HostError::new(450, "Too many Range.Replace arguments"));
        }
        // Reject read-only snapshots before changing saved search settings.
        let target = if self.ranges.opened_workbooks.class(object).is_some() {
            let (book, id, _, _) = self.ranges.opened_workbooks.paste_target(object)?;
            Some((book, id))
        } else {
            None
        };
        let what = replace_text_argument(arguments.first(), "What")?;
        let replacement = replace_text_argument(arguments.get(1), "Replacement")?;
        if what.encode_utf16().count() > 255 || replacement.encode_utf16().count() > 255 {
            return Err(HostError::new(1004, "Range.Replace text is too long"));
        }
        let previous = self.ranges.search_options.get();
        let options = RangeSearchOptions {
            look_in: Some(FindLookIn::Formulas),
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
            match_byte: address_flag(arguments.get(5), previous.match_byte)?,
        };
        let match_case = address_flag(arguments.get(4), self.ranges.replace_match_case)?;
        let search_format = address_flag(arguments.get(6), false)?
            .then_some(&self.ranges.find_format)
            .filter(|format| !format.is_empty());
        let format_cost = search_format.map_or(0, |format| format.inspection_cost());
        let replace_styles = if address_flag(arguments.get(7), false)? {
            self.ranges.replace_format.style_changes()?
        } else {
            Vec::new()
        };
        if !matches!(
            range_geometry_argument(arguments.get(8))?,
            None | Some(0 | 1)
        ) {
            return Err(HostError::new(1004, "Invalid Range.Replace FormulaVersion"));
        }
        self.ranges.search_options.set(options);
        self.ranges.replace_match_case = match_case;
        if what.is_empty()
            && !replacement.is_empty()
            && (search_format.is_some() || !replace_styles.is_empty())
        {
            return Err(HostError::new(
                1004,
                "Format-specific search with an empty What requires an empty Replacement",
            ));
        }
        if what.is_empty() && replace_styles.is_empty() {
            return Ok(Some(Value::Boolean(true)));
        }
        let pattern = (!what.is_empty()).then(|| {
            if options.match_byte {
                WorksheetSearchPattern::new(&what, options.whole, match_case)
            } else {
                WorksheetSearchPattern::new_ignoring_width(&what, options.whole, match_case)
            }
        });
        let range = self.range_query(object)?;
        let worksheet = match (range.source, target) {
            (RangeSheet::Current(id), None) => id,
            (RangeSheet::OpenWorkbook { book, .. }, Some((owner, id))) if book == owner => id,
            _ => return Err(HostError::new(1004, "Range owner changed during replacement")),
        };
        let sheet = range.sheet;
        let date1904 = sheet.book_context.date1904;
        let numbers = self.ranges.number_separators.input(self);
        let fallback_style = CellStyle::default();
        let default_style = range.default_style.unwrap_or(&fallback_style);
        let default_font = default_style
            .font
            .as_deref()
            .or_else(|| sheet.styles.first().and_then(|style| style.font.as_deref()))
            .unwrap_or("游ゴシック");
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
                let style = sheet.styles.get(cell.style as usize);
                if let Some(format) = search_format {
                    work = work.saturating_sub(format_cost);
                    if work == 0 {
                        return Err(HostError::new(28, "VBA Replace inspection limit exceeded"));
                    }
                    if !format.matches(style.unwrap_or(default_style), default_font) {
                        continue;
                    }
                }
                let parsed = if let Some(pattern) = &pattern {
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
                    let format = style.map_or("General", |style| style.number_format.as_str());
                    let parse = || parse_range_value_text(&output, date1904, 1004, numbers);
                    // Excel retains the original cell if the substituted formula
                    // cannot be parsed and continues with the other cells.
                    let parsed = if output.is_empty() || cell.formula.is_some() {
                        parse()
                    } else {
                        range_value_text_for_format(&output, format, parse)
                    };
                    let Ok(parsed) = parsed else { continue };
                    Some(parsed)
                } else {
                    None
                };
                if seen.len() == remaining_writes {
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
                if let Some((input, auto_format)) = parsed {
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
                    edits.push(CellEdit { row, column, input });
                }
                seen.insert((row, column));
            }
        }
        let protected = sheet.protection.is_some();
        let blocks_formatting = sheet.protection.as_ref().is_some_and(|p| !p.allowed.format_cells);
        self.find_work = work;
        if seen.is_empty() {
            return Ok(Some(Value::Boolean(true)));
        }
        if options.by_columns {
            edits.sort_unstable_by_key(|edit| (edit.column, edit.row));
        }
        let targets: Vec<_> = edits
            .iter()
            .map(|edit| corners(edit.row, edit.column, edit.row, edit.column))
            .collect();
        let mut formatting: Vec<_> = formats
            .into_iter()
            .map(|(format, coordinates)| {
                Command::Sheet(SheetCommand::SetFormat {
                    sheet: worksheet,
                    ranges: ibis_doc_model::sheet::ranges_from_cells(coordinates),
                    change: StyleChange::NumberFormat(format.into()),
                })
            })
            .collect();
        let changed = seen.len();
        if !replace_styles.is_empty() {
            if protected
                && replace_styles.iter().any(|change| {
                    matches!(
                        change,
                        StyleChange::Locked(_) | StyleChange::FormulaHidden(_)
                    )
                })
            {
                return Err(HostError::new(
                    1004,
                    "Cell protection cannot be changed on a protected worksheet",
                ));
            }
            if blocks_formatting {
                return Err(HostError::new(1004, "Cell formatting is disabled on the protected worksheet"));
            }
            let ranges = ibis_doc_model::sheet::ranges_from_cells(seen.into_iter().collect());
            formatting.extend(replace_styles.into_iter().map(|change| {
                Command::Sheet(SheetCommand::SetFormat {
                    sheet: worksheet,
                    ranges: ranges.clone(),
                    change,
                })
            }));
            if edits.is_empty() && target.is_none() {
                self.write_formats(formatting, changed)?;
                return Ok(Some(Value::Boolean(true)));
            }
        }
        if let Some((book, _)) = target {
            let mut commands = Vec::with_capacity(1 + formatting.len());
            if !edits.is_empty() {
                commands.push(Command::Sheet(SheetCommand::SetCells { sheet: worksheet, edits }));
            }
            commands.extend(formatting);
            self.edit_added_workbook(book, commands, changed, self.text_bytes + text_bytes)?;
            return Ok(Some(Value::Boolean(true)));
        }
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
    fn vba_added_workbook_replace_binds_named_arguments_and_keeps_owner_and_atomicity() {
        let mut document = Document::new(blank(Kind::Workbook));
        let sheet = document.presentation().slides[0].id;
        let code = r#"
Sub Probe()
    Dim book As Workbook, ws As Worksheet, items As Range
    Range("A1").Value2 = "alpha"
    Set book = Workbooks.Add
    Set ws = book.Worksheets(1)
    Set items = ws.Range("A1:A2,C1")
    ThisWorkbook.Activate
    ws.Range("A1").Value2 = "Alpha text"
    ws.Range("A2").Value2 = "ALPHA"
    ws.Range("C1").Formula = "=1+2"
    Application.ReplaceFormat.Font.Bold = True
    Debug.Print items.Replace(Replacement:="new", What:="alpha", LookAt:=xlPart, ReplaceFormat:=True)
    Debug.Print ws.Range("A1").Value2, ws.Range("A2").Value2, ws.Range("A2").Font.Bold, Range("A1").Value2
    Debug.Print items.Replace("1+2", "3+4"), ws.Range("C1").Value2
    ws.Range("A1").Value2 = "keep"
    ws.Range("B1:B2").FormulaArray = "=1+2"
    On Error Resume Next
    ws.Range("A1:B2").Replace What:="*", Replacement:="changed"
    Debug.Print Err.Number, ws.Range("A1").Value2, ws.Range("B1").FormulaArray
    book.Close False
End Sub
"#;
        let output = run_workbook_macro(&mut document, sheet, code, "Probe", &[]).unwrap();
        assert_eq!(output.immediate_output, ["True", "new text\tnew\tTrue\talpha", "True\t7", "1004\tkeep\t=1+2"]);
    }

    #[test]
    fn vba_range_find_and_replace_share_saved_options_without_losing_the_find_query() {
        let mut document = Document::new(blank(Kind::Workbook));
        let sheet = document.presentation().slides[0].id;
        let source = r#"
Sub ProbeSharedFindReplace()
    Range("B2").Value2 = "anchor"
    Range("C2").Value2 = "needle suffix"
    Range("B3").Value2 = "needle suffix"
    Range("C3").Value2 = "needle"
    Dim hit As Range
    Set hit = Range("B2:C3").Find("needle", After:=Range("B2"), LookIn:=xlValues, LookAt:=xlWhole, SearchOrder:=xlByColumns, MatchCase:=False, MatchByte:=False)
    Debug.Print hit.Address
    Range("B2:C3").Replace What:="needle", Replacement:="exact"
    Debug.Print Range("C2").Value2, Range("C3").Value2
    Range("B2:C3").Replace What:="anchor", Replacement:="start", LookAt:=xlPart, SearchOrder:=xlByRows, MatchByte:=False
    Set hit = Range("B2:C3").FindNext(Range("B2"))
    Debug.Print hit Is Nothing
    Set hit = Range("B2:C3").Find("needle", After:=Range("B2"), LookIn:=xlValues)
    Debug.Print hit.Address

    Range("A12").Value2 = ChrW(&HFF21)
    Range("B12").Value2 = "A"
    Set hit = Range("A12:B12").Find("A", After:=Range("B12"), LookAt:=xlWhole, MatchByte:=True)
    Debug.Print hit.Address
    Range("A12:B12").Replace "A", "done"
    Debug.Print Range("A12").Value2, Range("B12").Value2
    Range("A12:B12").Replace "no match", "", MatchByte:=False
    Set hit = Range("A12:B12").Find("A", After:=Range("B12"))
    Debug.Print hit.Address
End Sub
"#;
        let result =
            run_workbook_macro(&mut document, sheet, source, "ProbeSharedFindReplace", &[])
                .unwrap();
        assert_eq!(
            result.immediate_output,
            [
                "$C$3",
                "needle suffix\texact",
                "True",
                "$C$2",
                "$B$12",
                "Ａ\tdone",
                "$A$12"
            ]
        );
    }

    #[test]
    fn vba_range_replace_format_only_preserves_values_and_formulas_without_cell_events() {
        let mut document = Document::new(blank(Kind::Workbook));
        let sheet = document.presentation().slides[0].id;
        let vba = r#"
Sub Seed()
    Range("A1").Value2 = "text"
    Range("A2").Value2 = "keep"
    Range("A3").Formula2 = "=1+2"
    Range("A1:A4").Font.Name = "Arial"
    Range("A1:A4").Font.Size = 10
    Range("A2").Font.Bold = True
End Sub
Sub ReplaceFormatting()
    With Application.FindFormat.Font
        .Name = "Arial"
        .FontStyle = "Regular"
        .Size = 10
    End With
    Dim nextFormat As Excel.CellFormat
    Set nextFormat = Application.ReplaceFormat
    With nextFormat.Font
        .Name = "Arial"
        .FontStyle = "Bold"
        .Size = 8
    End With
    Debug.Print Cells.Replace(What:="", Replacement:="", SearchFormat:=True, ReplaceFormat:=True)
    Debug.Print TypeName(nextFormat), TypeName(nextFormat.Font.Parent), Application.FindFormat.Font.FontStyle, nextFormat.Font.FontStyle
    nextFormat.Clear
    Debug.Print Application.FindFormat.Font.Size, IsNull(nextFormat.Font.Size)
    Call Verify
End Sub
Sub Verify()
    Debug.Print Range("A1").Value2, Range("A2").Value2, Range("A3").Formula2, IsEmpty(Range("A4").Value2)
    Debug.Print Range("A1").Font.Size, Range("A2").Font.Size, Range("A3").Font.Size, Range("A4").Font.Size
End Sub
"#;
        run_workbook_macro(&mut document, sheet, vba, "Seed", &[]).unwrap();
        let baseline = document.undo_len();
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
                    procedure: "ReplaceFormatting",
                    form: None,
                    arguments: &mut [],
                },
                &mut handlers,
                None,
                &mut true,
            )
            .unwrap();
        assert_eq!(
            output.immediate_output,
            [
                "True",
                "CellFormat\tCellFormat\tRegular\tBold",
                "10\tTrue",
                "text\tkeep\t=1+2\tTrue",
                "8\t10\t8\t8"
            ]
        );
        assert_eq!(document.undo_len(), baseline + 1);
        assert!(document.undo());
        let result = run_workbook_macro(&mut document, sheet, vba, "Verify", &[]).unwrap();
        assert_eq!(
            result.immediate_output,
            ["text\tkeep\t=1+2\tTrue", "10\t10\t10\t10"]
        );
    }

    #[test]
    fn vba_range_replace_format_filters_text_and_does_not_format_skipped_formulas() {
        let mut document = Document::new(blank(Kind::Workbook));
        let sheet = document.presentation().slides[0].id;
        let vba = r#"
Sub Seed()
    Range("B1:B2").Value2 = "1"
    Range("B3").Formula2 = "=1+2"
    Range("B1,B3").Font.Bold = True
End Sub
Sub Verify()
    Dim replaced As Boolean
    Application.FindFormat.Font.Bold = True
    With Application.ReplaceFormat
        .Font.Bold = False
        .NumberFormat = "0.00"
        .Interior.Color = RGB(255, 42, 0)
    End With
    replaced = Range("B1:B3").Replace("1", ")", LookAt:=xlPart, SearchFormat:=True, ReplaceFormat:=True)
    Debug.Print replaced
    Debug.Print Range("B1").Value2, Range("B1").Font.Bold, Range("B1").NumberFormat, Range("B1").Interior.Color
    Debug.Print Range("B2").Value2, Range("B3").Formula2, Range("B3").Font.Bold, Range("B3").NumberFormat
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
        assert_eq!(
            output.immediate_output,
            [
                "$B$1",
                "True",
                ")\tFalse\t0.00\t11007",
                "1\t=1+2\tTrue\tGeneral"
            ]
        );
    }

    #[test]
    fn vba_range_replace_format_rolls_back_text_when_protection_blocks_formatting() {
        let mut document = Document::new(blank(Kind::Workbook));
        let sheet = document.presentation().slides[0].id;
        let source = r#"
Sub Seed()
    Range("B1").Value2 = "needle"
    Range("B1").Locked = False
    ActiveSheet.Protect
End Sub
Sub Verify()
    Application.FindFormat.Font.Bold = False
    Application.ReplaceFormat.Font.Bold = True
    On Error Resume Next
    Range("B1").Replace "needle", "wrong", SearchFormat:=True, ReplaceFormat:=True
    Debug.Print Err.Number, Range("B1").Value2, Range("B1").Font.Bold
    Err.Clear
    Range("B1").Replace "needle", "new", SearchFormat:=True, ReplaceFormat:=False
    Debug.Print Err.Number, Range("B1").Value2, Range("B1").Font.Bold
End Sub
"#;
        run_workbook_macro(&mut document, sheet, source, "Seed", &[]).unwrap();
        let baseline = document.undo_len();
        let output = run_workbook_macro(&mut document, sheet, source, "Verify", &[]).unwrap();
        assert_eq!(
            output.immediate_output,
            ["1004\tneedle\tFalse", "0\tnew\tFalse"]
        );
        assert_eq!(document.undo_len(), baseline + 1);
    }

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
