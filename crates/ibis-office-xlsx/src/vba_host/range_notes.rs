// SPDX-License-Identifier: AGPL-3.0-only

use std::ops::Range;

use ibis_doc_model::{CellRange, CellRun, Command, SheetCommand, SheetComment, SlideId};
use ibis_vba::{HostError, Value};

use super::{MAX_CELL_TEXT_BYTES, MAX_CELL_WRITES, WorksheetHost, range_geometry_argument};

pub(super) const PARAMETERS: &[&str] = &["text", "start", "length"];
const NOTE_CHUNK: usize = 255;

impl WorksheetHost<'_> {
    pub(super) fn range_note_text(
        &mut self,
        worksheet: SlideId,
        area: CellRange,
        arguments: &[Value],
    ) -> Result<Option<Value>, HostError> {
        if arguments.len() > PARAMETERS.len() {
            return Err(HostError::new(450, "Too many Range.NoteText arguments"));
        }
        let start = range_geometry_argument(arguments.get(1))?.unwrap_or(1);
        let length = range_geometry_argument(arguments.get(2))?.unwrap_or(NOTE_CHUNK as i64);
        if start < 1 || length < 0 {
            return Err(HostError::new(1004, "Invalid Range.NoteText text bounds"));
        }
        let (row, column) = (area.first_row, area.first_column);
        let sheet = self.sheet(worksheet)?;
        let existing = sheet.comment_at(row, column);
        let old_text = existing.map_or("", |note| note.text.as_str());
        let units = old_text.encode_utf16().collect::<Vec<_>>();
        let start = (start as usize - 1).min(units.len());
        let length = length as usize;
        let replacement = match arguments.first() {
            None | Some(Value::Missing) => {
                let end = (start + length.min(NOTE_CHUNK)).min(units.len());
                return Ok(Some(Value::from_utf16(units[start..end].to_vec())));
            }
            Some(Value::Text(text)) => text.as_str(),
            Some(Value::Empty) => "",
            Some(Value::Utf16(_) | Value::ByteString(_)) => return Err(invalid_note_encoding()),
            Some(Value::Null) => return Err(HostError::new(94, "Invalid use of Null")),
            _ => return Err(HostError::new(13, "Range.NoteText requires a string")),
        };
        if replacement.encode_utf16().count() > NOTE_CHUNK {
            return Err(HostError::new(
                1004,
                "Range.NoteText can write at most 255 characters",
            ));
        }
        if replacement.chars().any(|ch| {
            matches!(ch, '\u{0}'..='\u{8}' | '\u{B}'..='\u{C}' | '\u{E}'..='\u{1F}' | '\u{FFFE}' | '\u{FFFF}')
        }) {
            return Err(invalid_note_encoding());
        }
        if sheet
            .protection
            .as_ref()
            .is_some_and(|protection| !protection.allowed.objects)
        {
            return Err(HostError::new(
                1004,
                "Worksheet protection restricts note editing",
            ));
        }
        if sheet
            .threads
            .iter()
            .any(|thread| (thread.row, thread.column) == (row, column))
        {
            return Err(HostError::new(1004, "The cell contains a threaded comment"));
        }
        let end = (start + length).min(units.len());
        let bytes = utf16_byte_offset(old_text, start)?..utf16_byte_offset(old_text, end)?;
        let result = Value::Text(replacement.to_owned());
        if &old_text[bytes.clone()] == replacement {
            return Ok(Some(result));
        }
        let new_size = old_text.len() - bytes.len() + replacement.len();
        if self.writes >= MAX_CELL_WRITES || new_size > MAX_CELL_TEXT_BYTES - self.text_bytes {
            return Err(HostError::new(28, "VBA note write limit exceeded"));
        }
        let mut note = existing.cloned().unwrap_or_else(|| SheetComment {
            row,
            column,
            author: crate::shell::user_name::user_name(),
            ..Default::default()
        });
        if !note.runs.is_empty() {
            if !note
                .runs
                .iter()
                .flat_map(|run| run.text.bytes())
                .eq(old_text.bytes())
            {
                return Err(HostError::new(
                    1004,
                    "The existing note formatting is inconsistent",
                ));
            }
            note.runs = replace_runs(&note.runs, bytes.clone(), replacement);
        }
        note.text.replace_range(bytes, replacement);
        let command = Command::Sheet(SheetCommand::SetComment {
            sheet: worksheet,
            row,
            column,
            comment: Some(note),
        });
        self.staged
            .execute(vec![command.clone()])
            .map_err(|error| HostError::new(1004, error.to_string()))?;
        self.commands.push(command);
        self.writes += 1;
        self.text_bytes += new_size;
        Ok(Some(result))
    }
}

fn invalid_note_encoding() -> HostError {
    HostError::new(1004, "Range.NoteText cannot save invalid XML text")
}

fn utf16_byte_offset(text: &str, offset: usize) -> Result<usize, HostError> {
    let mut remaining = offset;
    for (byte, ch) in text.char_indices() {
        if remaining == 0 {
            return Ok(byte);
        }
        remaining = remaining
            .checked_sub(ch.len_utf16())
            .ok_or_else(invalid_note_encoding)?;
    }
    Ok(text.len())
}

fn replace_runs(runs: &[CellRun], bytes: Range<usize>, replacement: &str) -> Vec<CellRun> {
    let mut prefix = Vec::new();
    let mut suffix = Vec::new();
    let mut replacement_run = None;
    let mut offset = 0;
    for run in runs {
        let end = offset + run.text.len();
        if offset < bytes.start {
            let text = run.text[..bytes.start.min(end) - offset].to_owned();
            prefix.push(CellRun {
                text,
                ..run.clone()
            });
        }
        if end > bytes.end {
            let text = run.text[bytes.end.saturating_sub(offset)..].to_owned();
            suffix.push(CellRun {
                text,
                ..run.clone()
            });
        }
        if offset <= bytes.start && bytes.start < end {
            replacement_run = Some(run);
        }
        offset = end;
    }
    if !replacement.is_empty() {
        let mut run = replacement_run
            .or_else(|| runs.last())
            .cloned()
            .unwrap_or_default();
        run.text = replacement.to_owned();
        prefix.push(run);
    }
    prefix.extend(suffix);
    prefix
}

#[cfg(test)]
mod tests {
    use super::{CellRun, Command, SheetCommand, SheetComment};
    use crate::vba_host::run_workbook_macro;
    use ibis_doc_model::{
        Document, Presentation, Sheet, sheet::NoteRect, sheet_calc::sheet_of_slide,
    };
    use ibis_formats::{Kind, SaveOptions, blank, blank_file, open};

    fn first_sheet(document: &Presentation) -> &Sheet {
        sheet_of_slide(&document.slides[0]).unwrap()
    }

    #[test]
    fn vba_range_note_text_preserves_rich_spans_and_round_trips_through_xlsx() {
        let workbook = open(blank_file(Kind::Workbook).unwrap()).unwrap();
        let mut document = Document::new(workbook.presentation);
        let worksheet = document.presentation().slides[0].id;
        let note = SheetComment {
            row: 1,
            column: 1,
            author: "Original author".into(),
            text: "ab😀cd".into(),
            runs: vec![
                CellRun {
                    text: "ab😀".into(),
                    bold: Some(true),
                    ..Default::default()
                },
                CellRun {
                    text: "cd".into(),
                    italic: Some(true),
                    ..Default::default()
                },
            ],
            rect: Some(NoteRect {
                dx: 254_000,
                dy: 127_000,
                width: 1_270_000,
                height: 635_000,
            }),
        };
        document
            .execute(vec![Command::Sheet(SheetCommand::SetComment {
                sheet: worksheet,
                row: 1,
                column: 1,
                comment: Some(note.clone()),
            })])
            .unwrap();
        let seed = workbook
            .source
            .save(document.presentation(), SaveOptions::default())
            .unwrap();
        let workbook = open(seed).unwrap();
        let mut document = Document::new(workbook.presentation);
        let worksheet = document.presentation().slides[0].id;
        let note = first_sheet(document.presentation())
            .comment_at(1, 1)
            .unwrap()
            .clone();
        let undo = document.undo_len();
        let output = run_workbook_macro(
            &mut document,
            worksheet,
            r#"
Sub Main()
    Debug.Print Range("B2:D4").NoteText
    Debug.Print AscW(Range("B2").NoteText(Length:=1, Start:=3))
    Range("B2:D4").NoteText Length:=4, Text:="Ω", Start:=2
    Debug.Print Range("B2").NoteText, Len(Range("C2").NoteText)
    Range("C2").NoteText "neighbor"
    Debug.Print Range("B2").NoteText(Start:=2, Length:=1), Range("C2").NoteText
End Sub
"#,
            "Main",
            &[],
        )
        .unwrap();
        assert_eq!(
            output.immediate_output,
            ["ab😀cd", "-10179", "aΩd	0", "Ω	neighbor"]
        );
        let sheet = first_sheet(document.presentation());
        let changed = sheet.comment_at(1, 1).unwrap();
        assert_eq!(changed.author, note.author);
        assert_eq!(changed.rect, note.rect);
        assert_eq!(
            changed
                .runs
                .iter()
                .map(|run| (
                    run.text.as_str(),
                    run.bold.unwrap_or(false),
                    run.italic.unwrap_or(false)
                ))
                .collect::<Vec<_>>(),
            [("a", true, false), ("Ω", true, false), ("d", false, true)],
        );
        let saved = workbook
            .source
            .save(document.presentation(), SaveOptions::default())
            .unwrap();
        let reopened = open(saved).unwrap();
        let restored = first_sheet(&reopened.presentation)
            .comment_at(1, 1)
            .unwrap();
        assert_eq!(
            (restored.text.as_str(), restored.author.as_str()),
            ("aΩd", "Original author")
        );
        assert_eq!(restored.runs, changed.runs);
        assert_eq!(restored.rect, changed.rect);
        assert_eq!(document.undo_len(), undo + 1);
        assert!(document.undo());
        assert_eq!(first_sheet(document.presentation()).comments, [note]);
    }

    #[test]
    fn vba_range_note_text_bounds_and_protected_edits_keep_existing_notes() {
        let mut document = Document::new(blank(Kind::Workbook));
        let worksheet = document.presentation().slides[0].id;
        let result = run_workbook_macro(
            &mut document,
            worksheet,
            r#"
Sub Main()
    Dim v As String
    v = String(255, "x")
    Range("A1").NoteText v
    Range("A1").NoteText Text:="😀end", Start:=300
    Debug.Print Len(Range("A1").NoteText), Range("A1").NoteText(Start:=256)
    On Error Resume Next
    Range("A1").NoteText String(256, "y")
    Debug.Print Err.Number
    Err.Clear
    Range("A1").NoteText "z", 257, 1
    Debug.Print Err.Number
    Err.Clear
    Range("A1").NoteText "z", 0
    Debug.Print Err.Number
    Err.Clear
    Range("A1").NoteText ChrW(0), 256, 0
    Debug.Print Err.Number
    Err.Clear
    ActiveSheet.Protect
    Range("A1").NoteText "blocked"
    Debug.Print Err.Number, Range("A1").NoteText(Start:=256)
End Sub
"#,
            "Main",
            &[],
        )
        .unwrap();
        assert_eq!(
            result.immediate_output,
            ["255	😀end", "1004", "1004", "1004", "1004", "1004	😀end"],
        );
        let note = first_sheet(document.presentation())
            .comment_at(0, 0)
            .unwrap();
        assert_eq!(note.text, format!("{}😀end", "x".repeat(255)));
        assert_eq!(document.undo_len(), 1);
    }
}
