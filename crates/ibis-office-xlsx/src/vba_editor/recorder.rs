// SPDX-License-Identifier: AGPL-3.0-only
// Additional terms under AGPL-3.0 section 7(b): see NOTICE.

use std::borrow::Cow;
use std::fmt::Write as _;

use ibis_calc::CellValue;
use ibis_doc_model::{
    CellInput, CellRange, CellUnderline, Command, Presentation, Rgb, SheetCommand, SlideId,
    StyleChange,
};

use crate::vba_host::MAX_CELL_WRITES;

const MAX_SOURCE_BYTES: usize = 48 * 1024;

#[derive(Default)]
pub(crate) struct Recording {
    body: String,
    skipped: usize,
    overflowed: bool,
    cell_writes: usize,
}

impl Recording {
    pub(super) fn capture(commands: &[Command], book: &Presentation) -> Self {
        let mut capture = Self::default();
        let mut current_sheet = None;
        for command in commands {
            let (sheet, cells) = match command {
                Command::Sheet(SheetCommand::SetCells { sheet, edits }) => (
                    *sheet,
                    edits
                        .iter()
                        .map(|cell| (cell.row, cell.column, &cell.input)),
                ),
                Command::Sheet(SheetCommand::PasteCells { sheet, cells }) => {
                    if cells.iter().any(|cell| cell.style.is_some()) {
                        capture.skipped += 1;
                    }
                    for cell in cells {
                        capture.record_cell(
                            book,
                            *sheet,
                            &mut current_sheet,
                            cell.row,
                            cell.column,
                            &cell.input,
                        );
                        if capture.overflowed {
                            return capture;
                        }
                    }
                    continue;
                }
                Command::Sheet(SheetCommand::SetFormat {
                    sheet,
                    ranges,
                    change,
                }) => {
                    capture.record_format(book, *sheet, &mut current_sheet, ranges, change);
                    if capture.overflowed {
                        return capture;
                    }
                    continue;
                }
                _ => {
                    capture.skipped += 1;
                    continue;
                }
            };
            for (row, column, input) in cells {
                capture.record_cell(book, sheet, &mut current_sheet, row, column, input);
                if capture.overflowed {
                    return capture;
                }
            }
        }
        capture
    }

    fn record_cell(
        &mut self,
        book: &Presentation,
        sheet: SlideId,
        current_sheet: &mut Option<SlideId>,
        row: u32,
        column: u32,
        input: &CellInput,
    ) {
        let text = match input {
            CellInput::Formula(formula) => Some(Cow::Owned(format!("={formula}"))),
            CellInput::Value(CellValue::Text(text)) => Some(Cow::Borrowed(text.as_str())),
            CellInput::Value(CellValue::Number(value)) if !value.is_finite() => {
                self.skipped += 1;
                return;
            }
            CellInput::Value(CellValue::Error(error))
                if !crate::vba_host::CELL_ERRORS
                    .iter()
                    .any(|(_, _, candidate)| error == candidate) =>
            {
                self.skipped += 1;
                return;
            }
            _ => None,
        };
        if !self.select_sheet(book, sheet, current_sheet) || !self.reserve_writes(1) {
            return;
        }
        if let Some(text) = text {
            self.write_text(&text);
        }
        let address = ibis_doc_model::cell_name(column, row);
        let receiver = format!("    recordedSheet.Range(\"{address}\")");
        match input {
            CellInput::Clear | CellInput::Value(CellValue::Empty) => {
                writeln!(self.body, "{receiver}.ClearContents").unwrap();
            }
            CellInput::Formula(_) => {
                writeln!(self.body, "{receiver}.Formula2 = recordedText").unwrap();
            }
            CellInput::Value(CellValue::Text(_)) => {
                writeln!(self.body, "{receiver}.Value2 = recordedText").unwrap();
            }
            CellInput::Value(CellValue::Number(value)) => {
                writeln!(self.body, "{receiver}.Value2 = {value:e}").unwrap();
            }
            CellInput::Value(CellValue::Bool(value)) => {
                let literal = boolean(*value);
                writeln!(self.body, "{receiver}.Value2 = {literal}").unwrap();
            }
            CellInput::Value(CellValue::Error(error)) => {
                let (_, code, _) = crate::vba_host::CELL_ERRORS
                    .iter()
                    .find(|(_, _, candidate)| error == candidate)
                    .unwrap();
                writeln!(self.body, "{receiver}.Value2 = CVErr({code})").unwrap();
            }
        }
        self.overflowed |= self.body.len() > MAX_SOURCE_BYTES;
    }

    fn record_format(
        &mut self,
        book: &Presentation,
        sheet: SlideId,
        current_sheet: &mut Option<SlideId>,
        ranges: &[CellRange],
        change: &StyleChange,
    ) {
        let (property, value): (&str, Cow<'_, str>) = match change {
            StyleChange::Font(Some(name))
                if !name.trim().is_empty() && name.len() <= 255 && !name.contains('\0') =>
            {
                ("Font.Name", "recordedText".into())
            }
            StyleChange::FontSize(size @ 100..=40900) => {
                ("Font.Size", (f64::from(*size) / 100.).to_string().into())
            }
            StyleChange::Bold(flag) => ("Font.Bold", boolean(*flag).into()),
            StyleChange::Italic(flag) => ("Font.Italic", boolean(*flag).into()),
            StyleChange::Strikethrough(flag) => ("Font.Strikethrough", boolean(*flag).into()),
            StyleChange::Underline(flag) => (
                "Font.Underline",
                underline(if *flag {
                    CellUnderline::Single
                } else {
                    CellUnderline::None
                })
                .into(),
            ),
            StyleChange::UnderlineKind(kind) => ("Font.Underline", underline(*kind).into()),
            StyleChange::Color(color) => ("Font.Color", rgb(*color).into()),
            StyleChange::Fill(Some(color)) => ("Interior.Color", rgb(*color).into()),
            StyleChange::Fill(None) => ("Interior.ColorIndex", "xlColorIndexNone".into()),
            StyleChange::NumberFormat(_) => ("NumberFormat", "recordedText".into()),
            StyleChange::Locked(flag) => ("Locked", boolean(*flag).into()),
            StyleChange::FormulaHidden(flag) => ("FormulaHidden", boolean(*flag).into()),
            _ => {
                self.skipped += 1;
                return;
            }
        };
        if ranges.is_empty() || !self.select_sheet(book, sheet, current_sheet) {
            return;
        }
        if let StyleChange::Font(Some(text)) | StyleChange::NumberFormat(text) = change {
            self.write_text(text);
        }
        for range in ranges {
            let rows = range.last_row.saturating_sub(range.first_row) as usize + 1;
            let columns = range.last_column.saturating_sub(range.first_column) as usize + 1;
            if self.overflowed || !self.reserve_writes(rows.saturating_mul(columns)) {
                return;
            }
            let first = ibis_doc_model::cell_name(range.first_column, range.first_row);
            let last = ibis_doc_model::cell_name(range.last_column, range.last_row);
            let address = if first == last {
                first
            } else {
                format!("{first}:{last}")
            };
            writeln!(
                self.body,
                "    recordedSheet.Range(\"{address}\").{property} = {value}"
            )
            .unwrap();
            if self.body.len() > MAX_SOURCE_BYTES {
                self.overflowed = true;
                return;
            }
        }
    }

    fn select_sheet(
        &mut self,
        book: &Presentation,
        sheet: SlideId,
        current: &mut Option<SlideId>,
    ) -> bool {
        if *current == Some(sheet) {
            return true;
        }
        let Some(name) = book.slide(sheet).and_then(|slide| slide.name.as_deref()) else {
            self.skipped += 1;
            return false;
        };
        self.write_text(name);
        self.body
            .push_str("    Set recordedSheet = ThisWorkbook.Worksheets(recordedText)\n");
        *current = Some(sheet);
        true
    }

    fn reserve_writes(&mut self, count: usize) -> bool {
        self.cell_writes = self.cell_writes.saturating_add(count);
        self.overflowed |= self.cell_writes > MAX_CELL_WRITES;
        !self.overflowed
    }

    fn write_text(&mut self, text: &str) {
        self.body.push_str("    recordedText = \"\"\n");
        let mut ascii = String::new();
        for character in text.chars() {
            if character.is_ascii_graphic() || character == ' ' {
                if character == '"' {
                    ascii.push('"');
                }
                ascii.push(character);
                if ascii.len() >= 220 {
                    self.flush_ascii(&mut ascii);
                }
            } else {
                self.flush_ascii(&mut ascii);
                for &mut unit in character.encode_utf16(&mut [0; 2]) {
                    writeln!(
                        self.body,
                        "    recordedText = recordedText & ChrW({})",
                        unit as i16
                    )
                    .unwrap();
                }
            }
            if self.body.len() > MAX_SOURCE_BYTES {
                self.overflowed = true;
                return;
            }
        }
        self.flush_ascii(&mut ascii);
    }

    fn flush_ascii(&mut self, ascii: &mut String) {
        if !ascii.is_empty() {
            writeln!(self.body, "    recordedText = recordedText & \"{ascii}\"").unwrap();
            ascii.clear();
        }
    }

    pub(super) fn append(&mut self, accepted: Self) {
        self.skipped = self.skipped.saturating_add(accepted.skipped);
        self.reserve_writes(accepted.cell_writes);
        self.overflowed |=
            accepted.overflowed || self.body.len() + accepted.body.len() > MAX_SOURCE_BYTES;
        if self.overflowed {
            self.body.clear();
        } else {
            self.body.push_str(&accepted.body);
        }
    }

    pub(super) fn overflowed(&self) -> bool {
        self.overflowed
    }

    pub(super) fn skipped(&self) -> usize {
        self.skipped
    }

    pub(super) fn draft(&self, previous: &str) -> Option<(String, String)> {
        if self.body.is_empty() || self.overflowed {
            return None;
        }
        let identifiers: std::collections::HashSet<_> = previous
            .split(|character: char| !character.is_alphanumeric() && character != '_')
            .map(str::to_ascii_lowercase)
            .collect();
        let name = (1..)
            .map(|index| format!("RecordedMacro{index}"))
            .find(|candidate| !identifiers.contains(&candidate.to_ascii_lowercase()))?;
        let source = format!(
            "{previous}\n\nPublic Sub {name}()\n    Dim recordedSheet As Worksheet\n    Dim recordedText As String\n{}End Sub\n",
            self.body
        );
        Some((name, source))
    }
}

fn boolean(value: bool) -> &'static str {
    if value { "True" } else { "False" }
}

fn underline(kind: CellUnderline) -> &'static str {
    match kind {
        CellUnderline::None => "xlUnderlineStyleNone",
        CellUnderline::Single => "xlUnderlineStyleSingle",
        CellUnderline::Double => "xlUnderlineStyleDouble",
        CellUnderline::SingleAccounting => "xlUnderlineStyleSingleAccounting",
        CellUnderline::DoubleAccounting => "xlUnderlineStyleDoubleAccounting",
    }
}

fn rgb(color: Rgb) -> String {
    let [_, red, green, blue] = color.0.to_be_bytes();
    format!("RGB({red}, {green}, {blue})")
}

#[cfg(test)]
mod tests {
    use ibis_calc::CellError;
    use ibis_doc_model::{CellEdit, CellStyle, Document, PutCell};
    use ibis_formats::{Kind, blank};

    use super::*;

    #[test]
    fn vba_recorded_cell_edits_replay_in_order_without_replacing_the_draft() {
        let mut expected = Document::new(blank(Kind::Workbook));
        let first = expected.presentation().slides[0].id;
        let second = expected.ids().new_slide_id();
        let shape = expected.ids().new_shape_id();
        expected
            .execute(vec![Command::Sheet(SheetCommand::AddSheet {
                index: 1,
                name: "記録 \"2026\"".into(),
                sheet: second,
                shape,
            })])
            .unwrap();
        let mut actual = Document::new(expected.presentation().clone());
        let multiline = format!("First\r\nTab\t\"東京🥝\"{}", "a".repeat(300));
        let commands = vec![
            Command::Sheet(SheetCommand::SetCells {
                sheet: first,
                edits: vec![
                    CellEdit {
                        row: 0,
                        column: 0,
                        input: CellInput::Value(CellValue::Number(0.25)),
                    },
                    CellEdit {
                        row: 0,
                        column: 1,
                        input: CellInput::Formula("A1*4".into()),
                    },
                    CellEdit {
                        row: 0,
                        column: 2,
                        input: CellInput::Value(CellValue::Bool(true)),
                    },
                    CellEdit {
                        row: 0,
                        column: 3,
                        input: CellInput::Value(CellValue::Error(CellError::NA)),
                    },
                    CellEdit {
                        row: 0,
                        column: 4,
                        input: CellInput::Value(CellValue::Number(8.0)),
                    },
                ],
            }),
            Command::Sheet(SheetCommand::PasteCells {
                sheet: second,
                cells: vec![PutCell {
                    row: 1,
                    column: 30,
                    input: CellInput::Value(CellValue::Text(multiline.clone())),
                    style: Some(CellStyle::default()),
                }],
            }),
            Command::Sheet(SheetCommand::SetCells {
                sheet: first,
                edits: vec![CellEdit {
                    row: 0,
                    column: 4,
                    input: CellInput::Clear,
                }],
            }),
        ];

        let capture = Recording::capture(&commands, expected.presentation());
        expected.execute(commands).unwrap();
        let mut recording = Recording::default();
        recording.append(capture);
        assert_eq!(recording.skipped(), 1);
        let previous = "Option Explicit\nPublic Sub recordedmacro1()\n    Debug.Print 7\nEnd Sub\n";
        let (name, source) = recording.draft(previous).unwrap();
        assert_eq!(name, "RecordedMacro2");
        assert!(source.starts_with(previous));
        assert!(source.is_ascii());
        assert!(source.lines().all(|line| line.len() < 1024));

        let result = crate::vba_host::run_workbook_macro(&mut actual, second, &source, &name, &[]);
        assert!(result.is_ok(), "{result:?}\n{source}");
        assert_eq!(actual.undo_len(), 1);
        for (id, positions) in [
            (first, &[(0, 0), (0, 1), (0, 2), (0, 3), (0, 4)][..]),
            (second, &[(1, 30)][..]),
        ] {
            let sheet = |book: &Document| {
                ibis_doc_model::sheet_calc::sheet_of_slide(book.presentation().slide(id).unwrap())
                    .unwrap()
                    .clone()
            };
            let (expected, actual) = (sheet(&expected), sheet(&actual));
            for &(row, column) in positions {
                let read = |sheet: &ibis_doc_model::Sheet| {
                    sheet
                        .cell(row, column)
                        .map(|cell| (cell.value.clone(), cell.formula.clone()))
                };
                assert_eq!(read(&actual), read(&expected), "{row}, {column}");
            }
        }
    }

    #[test]
    fn vba_recording_refuses_empty_and_truncated_macros() {
        let mut recording = Recording::default();
        assert!(recording.draft("Sub Draft()\nEnd Sub").is_none());
        let expected = Document::new(blank(Kind::Workbook));
        let id = expected.presentation().slides[0].id;
        let capture = |text: String| {
            Recording::capture(
                &[Command::Sheet(SheetCommand::SetCells {
                    sheet: id,
                    edits: vec![CellEdit {
                        row: 0,
                        column: 0,
                        input: CellInput::Value(CellValue::Text(text)),
                    }],
                })],
                expected.presentation(),
            )
        };
        recording.append(capture("valid".into()));
        assert!(recording.draft("").is_some());
        recording.append(capture("x".repeat(MAX_SOURCE_BYTES)));
        assert!(recording.overflowed());
        assert!(recording.draft("Sub Draft()\nEnd Sub").is_none());
    }

    #[test]
    fn vba_recorded_formats_replay_ranges_and_preserve_their_cell_values() {
        let mut expected = Document::new(blank(Kind::Workbook));
        let sheet = expected.presentation().slides[0].id;
        let pair = CellRange {
            first_row: 1,
            last_row: 1,
            first_column: 1,
            last_column: 2,
        };
        let single = CellRange {
            last_column: 1,
            ..pair
        };
        let mut actual = Document::new(expected.presentation().clone());
        let format = |ranges, change| {
            Command::Sheet(SheetCommand::SetFormat {
                sheet,
                ranges,
                change,
            })
        };
        let commands = vec![
            Command::Sheet(SheetCommand::SetCells {
                sheet,
                edits: vec![CellEdit {
                    row: 1,
                    column: 1,
                    input: CellInput::Value(CellValue::Number(12.5)),
                }],
            }),
            format(vec![pair], StyleChange::Font(Some("游ゴシック".into()))),
            format(vec![pair], StyleChange::FontSize(1535)),
            format(vec![pair], StyleChange::Bold(true)),
            format(vec![pair], StyleChange::Italic(true)),
            format(vec![pair], StyleChange::Strikethrough(true)),
            format(
                vec![pair],
                StyleChange::UnderlineKind(CellUnderline::DoubleAccounting),
            ),
            format(vec![pair], StyleChange::Color(Rgb(0x123456))),
            format(vec![pair], StyleChange::Fill(Some(Rgb(0xabcdef)))),
            format(vec![single], StyleChange::Fill(None)),
            format(vec![single], StyleChange::NumberFormat("0.00\"円\"".into())),
            format(vec![pair], StyleChange::Locked(false)),
            format(vec![pair], StyleChange::FormulaHidden(true)),
        ];
        let recording = Recording::capture(&commands, expected.presentation());
        assert_eq!(recording.skipped(), 0);
        let (name, source) = recording.draft("Option Explicit").unwrap();
        expected.execute(commands).unwrap();
        crate::vba_host::run_workbook_macro(&mut actual, sheet, &source, &name, &[])
            .unwrap_or_else(|error| panic!("{error:?}\n{source}"));
        let states = [expected, actual].map(|book| {
            let data = ibis_doc_model::sheet_calc::sheet_of_slide(
                book.presentation().slide(sheet).unwrap(),
            )
            .unwrap();
            [1, 2].map(|column| {
                data.cell(1, column)
                    .map(|cell| (cell.value.clone(), cell.style.clone()))
            })
        });
        assert_eq!(states[0], states[1]);
    }

    #[test]
    fn vba_format_recording_tracks_skips_and_the_combined_write_limit() {
        let book = blank(Kind::Workbook);
        let sheet = book.slides[0].id;
        let span = CellRange {
            first_row: 0,
            last_row: MAX_CELL_WRITES as u32 / 2,
            first_column: 0,
            last_column: 0,
        };
        let format = |change| {
            Command::Sheet(SheetCommand::SetFormat {
                sheet,
                ranges: vec![span],
                change,
            })
        };
        let mut recording = Recording::capture(&[format(StyleChange::WrapText(true))], &book);
        assert_eq!(recording.skipped(), 1);
        assert!(recording.draft("").is_none());
        for change in [StyleChange::Italic(true), StyleChange::Italic(false)] {
            recording.append(Recording::capture(&[format(change)], &book));
        }
        assert!(recording.overflowed());
        assert!(recording.draft("").is_none());
    }
}
