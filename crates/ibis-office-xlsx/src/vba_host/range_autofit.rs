// SPDX-License-Identifier: AGPL-3.0-only

use std::collections::{BTreeMap, BTreeSet};

use ibis_doc_model::{CellStyle, Command, EMU_PER_POINT, SheetCommand, sheet_command::Axis};
use ibis_vba::{HostError, Value};

use super::{
    MAX_CELL_WRITES, MAX_RANGE_INSPECT_CELLS, RangeObject, RangeView, WorksheetHost,
    axis_visibility::{axis_intervals, whole_axis},
};

pub(super) fn measure_text_pt(text: &str, style: &CellStyle, default: &CellStyle) -> f32 {
    let font = style
        .font
        .as_deref()
        .or(default.font.as_deref())
        .unwrap_or("Calibri");
    let size = f64::from(style.font_size.max(100)) / 100.0;
    #[cfg(target_os = "macos")]
    if let Some(width) = screen_font(style, default).and_then(|font| shaped_text_width(&font, text)) {
        return width;
    }
    ibis_formats::font_digit::text_width_pt(font, size, style.bold, text).unwrap_or_else(|| {
        text.chars()
            .map(|character| size * if character.is_ascii() { 0.55 } else { 1.0 })
            .sum()
    }) as f32
}

#[cfg(target_os = "macos")]
pub(super) fn screen_font(style: &CellStyle, default: &CellStyle) -> Option<core_text::font::CTFont> {
    use core_text::font_descriptor::{kCTFontBoldTrait, kCTFontItalicTrait};
    let family = style.font.as_deref().or(default.font.as_deref()).unwrap_or("Calibri");
    let font = core_text::font::new_from_name(family, f64::from(style.font_size.max(100)) / 100.).ok()?;
    let traits = u32::from(style.bold) * kCTFontBoldTrait | u32::from(style.italic) * kCTFontItalicTrait;
    Some(font.clone_with_symbolic_traits(traits, kCTFontBoldTrait | kCTFontItalicTrait).unwrap_or(font))
}

#[cfg(target_os = "macos")]
fn attributed_text(
    font: &core_text::font::CTFont,
    text: &str,
) -> core_foundation::attributed_string::CFMutableAttributedString {
    use core_foundation::{
        attributed_string::CFMutableAttributedString,
        base::CFRange,
        string::CFString,
    };
    use core_text::string_attributes::kCTFontAttributeName;

    let mut line = CFMutableAttributedString::new();
    line.replace_str(&CFString::new(text), CFRange::init(0, 0));
    // Core Text supplies a process-lifetime attribute name.
    line.set_attribute(CFRange::init(0, line.char_len()), unsafe { kCTFontAttributeName }, font);
    line
}

#[cfg(target_os = "macos")]
fn shaped_text_width(font: &core_text::font::CTFont, text: &str) -> Option<f32> {
    use core_foundation::base::TCFType;
    use core_text::line::CTLine;

    if text.is_empty() {
        return Some(0.);
    }
    let text = attributed_text(font, text);
    let line = CTLine::new_with_attributed_string(text.as_concrete_TypeRef());
    let width = line.get_typographic_bounds().width;
    (width.is_finite() && width >= 0.).then_some(width as f32)
}

fn wrapped_lines(text: &str, style: &CellStyle, default: &CellStyle, room: f32) -> usize {
    #[cfg(target_os = "macos")]
    {
        use core_foundation::base::{CFRange, TCFType};
        use core_graphics::{
            geometry::{CGPoint, CGRect, CGSize},
            path::CGPath,
        };
        use core_text::framesetter::CTFramesetter;

        if text.is_empty() {
            return 1;
        }
        if let Some(font) = screen_font(style, default) {
            let shaped = attributed_text(&font, text);
            let typesetter = CTFramesetter::new_with_attributed_string(shaped.as_concrete_TypeRef());
            // A grid row caps at 409.5 pt. The shaping frame only needs to measure past that cap.
            let path = CGPath::from_rect(
                CGRect::new(&CGPoint::new(0., 0.), &CGSize::new(f64::from(room), 1024.)),
                None,
            );
            let frame = typesetter.create_frame(CFRange::init(0, 0), &path);
            let lines = frame.get_lines().len();
            if lines != 0 {
                return lines;
            }
        }
    }
    (measure_text_pt(text, style, default) / room).ceil().max(1.) as usize
}

#[cfg(target_os = "macos")]
pub(super) fn numeric_screen_width(font: &core_text::font::CTFont, text: &str) -> Option<f32> {
    // These display strings contain individual ASCII numerals and punctuation.
    // Other scripts can require shaping or additional fonts.
    if !text.is_ascii() {
        return None;
    }
    if text.is_empty() { return Some(0.); }
    let units: Vec<_> = text.encode_utf16().collect();
    let mut glyphs = vec![0; units.len()];
    let mut advances = vec![Default::default(); units.len()];
    // The input and both write buffers contain one slot for every UTF-16 unit.
    unsafe {
        if !font.get_glyphs_for_characters(units.as_ptr(), glyphs.as_mut_ptr(), units.len() as _) {
            return None;
        }
        font.get_advances_for_glyphs(core_text::font_descriptor::kCTFontOrientationHorizontal,
            glyphs.as_ptr(), advances.as_mut_ptr(), units.len() as _);
    }
    Some(advances.iter().map(|advance| advance.width.round() as f32).sum())
}

impl WorksheetHost<'_> {
    pub(super) fn autofit_range(
        &mut self,
        range: &RangeObject,
        args: &[Value],
    ) -> Result<Option<Value>, HostError> {
        let commands = self.autofit_commands(
            self.staged.presentation(), self.sheet(range.worksheet)?, range, args,
        )?;
        if !commands.is_empty() {
            let count = commands.len();
            self.write_formats(commands, count)?;
        }
        Ok(Some(Value::Empty))
    }

    pub(super) fn autofit_commands(
        &self,
        model: &ibis_doc_model::Presentation,
        sheet: &ibis_doc_model::Sheet,
        range: &RangeObject,
        args: &[Value],
    ) -> Result<Vec<Command>, HostError> {
        if !args.is_empty() {
            return Err(HostError::new(450, "Range.AutoFit takes no arguments"));
        }
        let axis = match range.view {
            RangeView::Columns => Axis::Columns,
            RangeView::Rows => Axis::Rows,
            _ => whole_axis(range.view, &range.areas, "AutoFit")?,
        };
        if axis == Axis::Rows {
            return self.autofit_rows(model, sheet, range);
        }
        let worksheet = range.worksheet;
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
        let default = model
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
        Ok(commands)
    }

    fn autofit_rows(
        &self,
        model: &ibis_doc_model::Presentation,
        sheet: &ibis_doc_model::Sheet,
        range: &RangeObject,
    ) -> Result<Vec<Command>, HostError> {
        let worksheet = range.worksheet;
        if sheet.protection.as_ref().is_some_and(|protection| !protection.allowed.format_rows) {
            return Err(HostError::new(1004, "Worksheet protection restricts row formatting"));
        }
        let default_style = model.workbook.as_ref()
            .and_then(|book| book.default_style.clone()).unwrap_or_default();
        let default_height = sheet.default_row as f32 / EMU_PER_POINT as f32;
        let normal_size = default_style.font_size.max(100);
        let line = |_: Option<&str>, size: u32| {
            let size = if size == 0 { normal_size } else { size };
            Some(default_height * size as f32 / normal_size as f32)
        };
        let data_floor = sheet.column_fonts.iter().filter_map(|(_, _, font, size)| line(font.as_deref(), *size))
            .fold(default_height, f32::max);
        let mut remaining = MAX_RANGE_INSPECT_CELLS as usize;
        let mut rows = BTreeSet::new();
        for (first, last) in axis_intervals(&range.areas, Axis::Rows) {
            let cells = sheet.cells_in_rows(first, last);
            remaining = remaining.checked_sub(cells.len())
                .ok_or_else(|| HostError::new(28, "VBA row sizing inspection limit exceeded"))?;
            for cell in cells {
                rows.insert(cell.row);
                if cell.row > first {
                    rows.insert(cell.row - 1);
                }
            }
            if last < super::MAX_ROW && !sheet.cells_in_rows(last + 1, last + 1).is_empty() {
                rows.insert(last);
            }
            rows.extend(sheet.row_fonts.range(first..=last).map(|(&row, _)| row));
            rows.extend(sheet.written_fonts.range(first..=last).map(|(&row, _)| row));
            rows.extend(sheet.custom_rows.range(first..=last).copied());
        }
        let mut commands = Vec::new();
        for row in rows {
            if sheet.is_row_hidden(row) {
                continue;
            }
            let ruby = sheet.phonetic_info.rows.get(&row).map_or(0., |(_, _, estimate)| *estimate as f32 / 100.);
            let height = crate::row_fit::fitted_height_with(None, sheet, row, true, Some(data_floor), line, ruby, |cell, style| {
                let physical_width = sheet.columns.get(cell.column as usize).copied().unwrap_or(sheet.default_column)
                    as f32 / EMU_PER_POINT as f32;
                let room = (physical_width - 4. - style.indent as f32 * 9.).max(1.);
                cell.text.split('\n').map(|part| {
                    if style.wrap {
                        wrapped_lines(part.trim_end_matches('\r'), style, &default_style, room)
                    } else {
                        1
                    }
                }).sum()
            }).unwrap_or(default_height);
            let size = ((height.min(409.5) * 4.).round() / 4. * EMU_PER_POINT as f32) as i64;
            let current = sheet.rows.get(row as usize).copied().unwrap_or(sheet.default_row);
            if size > 0 && (current != size || sheet.custom_rows.contains(&row)) {
                if commands.len() == MAX_CELL_WRITES - self.writes {
                    return Err(HostError::new(28, "VBA row sizing write limit exceeded"));
                }
                commands.push(Command::Sheet(SheetCommand::SetRowHeightFitted {
                    sheet: worksheet, first: row, last: row, size,
                }));
            }
        }
        Ok(commands)
    }

}

#[cfg(test)]
mod tests {
    use crate::vba_host::run_workbook_macro;
    use ibis_doc_model::Document;
    use ibis_formats::{Kind, blank_file, open};

    #[cfg(target_os = "macos")]
    #[test]
    fn vba_autofit_measures_shaped_text_with_proportional_and_fallback_fonts() {
        let style = ibis_doc_model::CellStyle {
            font: Some("Helvetica".into()),
            font_size: 1200,
            ..Default::default()
        };
        let measure = |text: &str| super::measure_text_pt(text, &style, &style);
        assert_eq!(measure(""), 0.);
        assert!(measure("WWWW") > 2. * measure("iiii"));
        assert!(measure("日本語") > measure("iii"));
        assert!((measure("é") - measure("é")).abs() < 0.01);
    }

    #[cfg(target_os = "macos")]
    #[test]
    fn vba_row_autofit_breaks_at_word_boundaries() {
        let style = ibis_doc_model::CellStyle {
            font: Some("Helvetica".into()),
            font_size: 1200,
            ..Default::default()
        };
        let word = super::measure_text_pt("WWWW", &style, &style);
        let room = word * 1.75;
        let phrase = "WWWW WWWW WWWW";
        assert_eq!((super::measure_text_pt(phrase, &style, &style) / room).ceil(), 2.);
        assert_eq!(super::wrapped_lines(phrase, &style, &style, room), 3);
        assert_eq!(super::wrapped_lines("", &style, &style, room), 1);
    }

    #[test]
    fn vba_row_autofit_handles_disjoint_rows_hidden_rows_and_undo() {
        let opened = open(blank_file(Kind::Workbook).unwrap()).unwrap();
        let mut document = Document::new(opened.presentation);
        let id = document.presentation().slides[0].id;
        let source = r#"
Sub Seed()
    Rows("1:4").RowHeight = 55
    Range("A1").Value2 = "one" & vbLf & "two"
    Range("A4").Value2 = "large"
    Range("A4").Font.Size = 25
    Rows(2).Hidden = True
End Sub
Sub Fit()
    Range("A1,A2,A4").EntireRow.AutoFit
End Sub
Sub Measure()
    Debug.Print Rows(1).RowHeight > ActiveSheet.StandardHeight, Rows(1).RowHeight < 55
    Debug.Print Rows(2).Hidden, Rows(3).RowHeight
    Debug.Print Rows(4).RowHeight > ActiveSheet.StandardHeight
End Sub
"#;
        let run = |document: &mut Document, procedure| {
            run_workbook_macro(document, id, source, procedure, &[]).unwrap().immediate_output
        };
        run(&mut document, "Seed");
        run(&mut document, "Fit");
        assert_eq!(run(&mut document, "Measure"), ["True\tTrue", "True\t55", "True"]);
        assert!(document.undo());
        assert_eq!(run(&mut document, "Measure")[0], "True\tFalse");
    }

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
