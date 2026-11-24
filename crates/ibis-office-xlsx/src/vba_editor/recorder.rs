// SPDX-License-Identifier: AGPL-3.0-only
// Additional terms under AGPL-3.0 section 7(b): see NOTICE.

use std::borrow::Cow;
use std::fmt::Write as _;

use ibis_calc::CellValue;
use ibis_doc_model::{CellInput, Command, Presentation, SheetCommand, SlideId};

const MAX_SOURCE_BYTES: usize = 48 * 1024;

#[derive(Default)]
pub(crate) struct Recording {
    body: String,
    skipped: usize,
    overflowed: bool,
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
        let Some(name) = book.slide(sheet).and_then(|slide| slide.name.as_deref()) else {
            self.skipped += 1;
            return;
        };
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
        if *current_sheet != Some(sheet) {
            self.write_text(name);
            self.body
                .push_str("    Set recordedSheet = ThisWorkbook.Worksheets(recordedText)\n");
            *current_sheet = Some(sheet);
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
                let literal = if *value { "True" } else { "False" };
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
}
