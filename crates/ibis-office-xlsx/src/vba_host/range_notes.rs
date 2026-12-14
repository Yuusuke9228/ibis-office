// SPDX-License-Identifier: AGPL-3.0-only

use std::{
    collections::{BTreeMap, BTreeSet},
    ops::Range,
};

use ibis_doc_model::{CellRange, CellRun, Command, Sheet, SheetCommand, SheetComment, SlideId};
use ibis_vba::{HostError, ObjectHandle, Value};

use super::{
    APPLICATION_OBJECT, MAX_CELL_TEXT_BYTES, MAX_CELL_WRITES, MAX_RANGE_OBJECTS, RangeView,
    WORKSHEET_HANDLE_MASK, WorksheetHost, XL_CREATOR_CODE, address_flag, corners, excel_index,
    range_geometry_argument,
};

pub(super) const PARAMETERS: &[&str] = &["text", "start", "length"];
pub(super) const COMMENT_TEXT_PARAMETERS: &[&str] = &["text", "start", "overwrite"];
const NOTE_CHUNK: usize = 255;
const COMMENT_BASE: u64 = 1 << 48;
const COLLECTION_BASE: u64 = COMMENT_BASE + MAX_RANGE_OBJECTS as u64;

#[derive(Clone, Copy, PartialEq, Eq, PartialOrd, Ord)]
pub(super) struct NoteKey {
    sheet: SlideId,
    row: u32,
    column: u32,
}

impl NoteKey {
    pub(super) fn at(sheet: SlideId, area: CellRange) -> Self {
        Self {
            sheet,
            row: area.first_row,
            column: area.first_column,
        }
    }

    pub(super) fn note(self, sheet: &Sheet) -> Option<&SheetComment> {
        sheet
            .comment_at(self.row, self.column)
            .filter(|_| !self.has_thread(sheet))
    }

    pub(super) fn area(self) -> CellRange {
        corners(self.row, self.column, self.row, self.column)
    }

    fn has_thread(self, sheet: &Sheet) -> bool {
        sheet
            .threads
            .iter()
            .any(|thread| (thread.row, thread.column) == (self.row, self.column))
    }
}

#[derive(Default)]
pub(super) struct NoteObjects {
    keys: Vec<NoteKey>,
    active: BTreeMap<NoteKey, ObjectHandle>,
}

impl NoteObjects {
    pub(super) fn key(&self, object: ObjectHandle) -> Option<NoteKey> {
        let index = usize::try_from(object.0.checked_sub(COMMENT_BASE)?).ok()?;
        self.keys.get(index).copied()
    }

    pub(super) fn commit(&mut self, changes: BTreeMap<NoteKey, Option<ObjectHandle>>) {
        for (key, handle) in changes {
            if let Some(handle) = handle {
                self.active.insert(key, handle);
            } else {
                self.active.remove(&key);
            }
        }
    }
}

impl WorksheetHost<'_> {
    pub(super) fn comments_worksheet(&self, object: ObjectHandle) -> Option<SlideId> {
        let index = usize::try_from(object.0.checked_sub(COLLECTION_BASE)?).ok()?;
        self.ranges.sheets.get(index).copied()
    }

    pub(super) fn worksheet_comments(
        &mut self,
        sheet: SlideId,
        arguments: &[Value],
    ) -> Result<Option<Value>, HostError> {
        if arguments.is_empty() {
            let index = self.worksheet_object(sheet).0 - WORKSHEET_HANDLE_MASK;
            Ok(Some(Value::Object(ObjectHandle(COLLECTION_BASE + index))))
        } else {
            self.comments_member(sheet, "item", arguments)
        }
    }

    pub(super) fn comments_member(
        &mut self,
        worksheet: SlideId,
        name: &str,
        arguments: &[Value],
    ) -> Result<Option<Value>, HostError> {
        let sheet = self.sheet(worksheet)?;
        match (name, arguments) {
            ("count", []) => Ok(Some(Value::Long(legacy_notes(sheet).count() as i32))),
            ("parent", []) => Ok(Some(Value::Object(self.worksheet_object(worksheet)))),
            ("application", []) => Ok(Some(Value::Object(APPLICATION_OBJECT))),
            ("creator", []) => Ok(Some(Value::Long(XL_CREATOR_CODE))),
            ("item", [] | [Value::Missing]) => {
                Err(HostError::new(449, "Comments.Item requires Index"))
            }
            ("item", [index]) => {
                let index = excel_index(index, i32::MAX as u32)?;
                let keys = self.comment_keys(worksheet)?;
                let key = keys
                    .get(index as usize)
                    .ok_or_else(|| HostError::new(1004, "Comments index is out of range"))?;
                self.register_note(*key).map(Some)
            }
            ("count" | "parent" | "application" | "creator" | "item", _) => {
                Err(HostError::new(450, "Wrong number of Comments arguments"))
            }
            _ => Ok(None),
        }
    }

    pub(super) fn enumerate_comments(
        &mut self,
        worksheet: SlideId,
    ) -> Result<Option<Vec<Value>>, HostError> {
        let keys = self.comment_keys(worksheet)?;
        keys.into_iter()
            .map(|key| self.register_note(key))
            .collect::<Result<Vec<_>, _>>()
            .map(Some)
    }

    fn comment_keys(&self, worksheet: SlideId) -> Result<Vec<NoteKey>, HostError> {
        sorted_note_keys(self.sheet(worksheet)?, worksheet)
    }

    fn bound_note(&self, key: NoteKey) -> Option<ObjectHandle> {
        self.note_changes
            .get(&key)
            .copied()
            .unwrap_or_else(|| self.ranges.notes.active.get(&key).copied())
    }

    fn register_note(&mut self, key: NoteKey) -> Result<Value, HostError> {
        if let Some(object) = self.bound_note(key) {
            return Ok(Value::Object(object));
        }
        if self.ranges.notes.keys.len() >= MAX_RANGE_OBJECTS {
            return Err(HostError::new(28, "VBA Comment object limit exceeded"));
        }
        let object = ObjectHandle(COMMENT_BASE + self.ranges.notes.keys.len() as u64);
        self.ranges.notes.keys.push(key);
        self.note_changes.insert(key, Some(object));
        Ok(Value::Object(object))
    }

    pub(super) fn invalidate_range_notes(&mut self, sheet: SlideId, areas: &[CellRange]) {
        let affected = |key: &NoteKey| {
            key.sheet == sheet
                && areas
                    .iter()
                    .any(|area| area.contains_cell(key.row, key.column))
        };
        for (_, handle) in self
            .note_changes
            .iter_mut()
            .filter(|(key, _)| affected(key))
        {
            *handle = None;
        }
        for &key in self.ranges.notes.active.keys().filter(|key| affected(key)) {
            self.note_changes.insert(key, None);
        }
    }

    pub(super) fn range_comment(
        &mut self,
        sheet: SlideId,
        area: CellRange,
    ) -> Result<Option<Value>, HostError> {
        let key = NoteKey::at(sheet, area);
        if key.note(self.sheet(sheet)?).is_none() {
            if self.bound_note(key).is_some() {
                self.note_changes.insert(key, None);
            }
            return Ok(Some(Value::Nothing));
        }
        self.register_note(key).map(Some)
    }

    pub(super) fn range_add_comment(
        &mut self,
        sheet: SlideId,
        area: CellRange,
        arguments: &[Value],
    ) -> Result<Option<Value>, HostError> {
        if arguments.len() > 1 {
            return Err(HostError::new(450, "Range.AddComment takes one argument"));
        }
        let key = NoteKey::at(sheet, area);
        let worksheet = self.sheet(sheet)?;
        if key.note(worksheet).is_some() {
            return Err(HostError::new(1004, "The cell already contains a note"));
        }
        if self.ranges.notes.keys.len() >= MAX_RANGE_OBJECTS {
            return Err(HostError::new(28, "VBA Comment object limit exceeded"));
        }
        ensure_note_editable(worksheet, key)?;
        let text = note_string(arguments.first())?.unwrap_or_default();
        let note = new_note(key, text);
        self.stage_note(key, Some(note))?;
        self.note_changes.insert(key, None);
        self.register_note(key).map(Some)
    }

    pub(super) fn comment_member(
        &mut self,
        object: ObjectHandle,
        key: NoteKey,
        name: &str,
        arguments: &[Value],
    ) -> Result<Option<Value>, HostError> {
        let unavailable = || HostError::new(1004, "The worksheet note is unavailable");
        if self.bound_note(key) != Some(object) {
            return Err(unavailable());
        }
        let sheet = self.sheet(key.sheet)?;
        let note = key.note(sheet).ok_or_else(unavailable)?;
        match (name, arguments) {
            ("parent", []) => {
                let area = key.area();
                self.register_range(key.sheet, [area].into(), RangeView::Cells)
            }
            ("application", []) => Ok(Some(Value::Object(APPLICATION_OBJECT))),
            ("creator", []) => Ok(Some(Value::Long(XL_CREATOR_CODE))),
            ("author", []) => Ok(Some(Value::Text(note.author.clone()))),
            ("delete", []) => {
                ensure_note_editable(sheet, key)?;
                self.stage_note(key, None)?;
                self.note_changes.insert(key, None);
                Ok(Some(Value::Empty))
            }
            ("text", args) if args.len() <= 3 => {
                let Some(replacement) = note_string(args.first())? else {
                    return Ok(Some(Value::Text(note.text.clone())));
                };
                ensure_note_editable(sheet, key)?;
                let bytes = if let Some(start) = range_geometry_argument(args.get(1))? {
                    if start < 1 {
                        return Err(HostError::new(1004, "Invalid Comment.Text start"));
                    }
                    let units = note.text.encode_utf16().count();
                    let start = (start as usize - 1).min(units);
                    let end = if address_flag(args.get(2), true)? {
                        start
                            .saturating_add(replacement.encode_utf16().count())
                            .min(units)
                    } else {
                        start
                    };
                    utf16_byte_offset(&note.text, start)?..utf16_byte_offset(&note.text, end)?
                } else {
                    0..note.text.len()
                };
                if &note.text[bytes.clone()] == replacement {
                    return Ok(Some(Value::Text(note.text.clone())));
                }
                let edited = replace_note_text(note.clone(), bytes, replacement)?;
                let result = Value::Text(edited.text.clone());
                self.stage_note(key, Some(edited))?;
                Ok(Some(result))
            }
            ("parent" | "application" | "creator" | "author" | "delete" | "text", _) => {
                Err(HostError::new(450, "Wrong number of Comment arguments"))
            }
            _ => Ok(None),
        }
    }

    pub(super) fn range_note_text(
        &mut self,
        worksheet: SlideId,
        area: CellRange,
        arguments: &[Value],
    ) -> Result<Option<Value>, HostError> {
        let (start, length) = note_bounds(arguments)?;
        let key = NoteKey::at(worksheet, area);
        let sheet = self.sheet(worksheet)?;
        let existing = key.note(sheet);
        let old_text = existing.map_or("", |note| note.text.as_str());
        let Some(replacement) = note_string(arguments.first())? else {
            return read_note_text(existing, arguments).map(Some);
        };
        let units = old_text.encode_utf16().count();
        let start = start.min(units);
        if replacement.encode_utf16().count() > NOTE_CHUNK {
            return Err(HostError::new(
                1004,
                "Range.NoteText can write at most 255 characters",
            ));
        }
        ensure_note_editable(sheet, key)?;
        let end = start.saturating_add(length).min(units);
        let bytes = utf16_byte_offset(old_text, start)?..utf16_byte_offset(old_text, end)?;
        let result = Value::Text(replacement.to_owned());
        if &old_text[bytes.clone()] == replacement {
            return Ok(Some(result));
        }
        let created = existing.is_none();
        let note = existing.cloned().unwrap_or_else(|| new_note(key, ""));
        let note = replace_note_text(note, bytes, replacement)?;
        self.stage_note(key, Some(note))?;
        if created {
            self.note_changes.insert(key, None);
        }
        Ok(Some(result))
    }

    fn stage_note(&mut self, key: NoteKey, note: Option<SheetComment>) -> Result<(), HostError> {
        let new_size = note.as_ref().map_or(0, |note| note.text.len());
        if self.writes >= MAX_CELL_WRITES || new_size > MAX_CELL_TEXT_BYTES - self.text_bytes {
            return Err(HostError::new(28, "VBA note write limit exceeded"));
        }
        let command = Command::Sheet(SheetCommand::SetComment {
            sheet: key.sheet,
            row: key.row,
            column: key.column,
            comment: note,
        });
        self.staged
            .execute(vec![command.clone()])
            .map_err(|error| HostError::new(1004, error.to_string()))?;
        self.commands.push(command);
        self.writes += 1;
        self.text_bytes += new_size;
        Ok(())
    }
}

fn note_bounds(arguments: &[Value]) -> Result<(usize, usize), HostError> {
    if arguments.len() > PARAMETERS.len() {
        return Err(HostError::new(450, "Too many Range.NoteText arguments"));
    }
    let start = range_geometry_argument(arguments.get(1))?.unwrap_or(1);
    let length = range_geometry_argument(arguments.get(2))?.unwrap_or(NOTE_CHUNK as i64);
    if start < 1 || length < 0 {
        return Err(HostError::new(1004, "Invalid Range.NoteText text bounds"));
    }
    Ok((start as usize - 1, length as usize))
}

pub(super) fn read_note_text(
    note: Option<&SheetComment>,
    args: &[Value],
) -> Result<Value, HostError> {
    let (start, length) = note_bounds(args)?;
    let text = note.map_or("", |note| note.text.as_str());
    Ok(Value::from_utf16(
        text.encode_utf16()
            .skip(start)
            .take(length.min(NOTE_CHUNK))
            .collect(),
    ))
}

pub(super) fn sorted_note_keys(
    sheet: &Sheet,
    worksheet: SlideId,
) -> Result<Vec<NoteKey>, HostError> {
    let mut keys = legacy_notes(sheet)
        .take(MAX_RANGE_OBJECTS + 1)
        .map(|note| NoteKey {
            sheet: worksheet,
            row: note.row,
            column: note.column,
        })
        .collect::<Vec<_>>();
    if keys.len() > MAX_RANGE_OBJECTS {
        return Err(HostError::new(28, "Too many worksheet notes to enumerate"));
    }
    keys.sort_unstable();
    Ok(keys)
}

pub(super) fn legacy_notes(sheet: &Sheet) -> impl Iterator<Item = &SheetComment> {
    let threaded = sheet
        .threads
        .iter()
        .map(|thread| (thread.row, thread.column))
        .collect::<BTreeSet<_>>();
    sheet
        .comments
        .iter()
        .filter(move |note| !threaded.contains(&(note.row, note.column)))
}

fn new_note(key: NoteKey, text: &str) -> SheetComment {
    SheetComment {
        row: key.row,
        column: key.column,
        author: crate::shell::user_name::user_name(),
        text: text.to_owned(),
        ..Default::default()
    }
}

pub(super) fn note_string(input: Option<&Value>) -> Result<Option<&str>, HostError> {
    let text = match input {
        None | Some(Value::Missing) => return Ok(None),
        Some(Value::Text(text)) => text.as_str(),
        Some(Value::Empty) => "",
        Some(Value::Utf16(_) | Value::ByteString(_)) => return Err(invalid_note_encoding()),
        Some(Value::Null) => return Err(HostError::new(94, "Invalid use of Null")),
        _ => return Err(HostError::new(13, "Expected note text")),
    };
    if text.chars().any(|ch| {
        matches!(ch, '\u{0}'..='\u{8}' | '\u{B}'..='\u{C}' | '\u{E}'..='\u{1F}' | '\u{FFFE}' | '\u{FFFF}')
    }) {
        return Err(invalid_note_encoding());
    }
    Ok(Some(text))
}

fn ensure_note_editable(sheet: &Sheet, key: NoteKey) -> Result<(), HostError> {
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
    if key.has_thread(sheet) {
        return Err(HostError::new(1004, "The cell contains a threaded comment"));
    }
    Ok(())
}

fn replace_note_text(
    mut note: SheetComment,
    bytes: Range<usize>,
    replacement: &str,
) -> Result<SheetComment, HostError> {
    if !note.runs.is_empty() {
        if !note
            .runs
            .iter()
            .flat_map(|run| run.text.bytes())
            .eq(note.text.bytes())
        {
            return Err(HostError::new(
                1004,
                "The existing note formatting is inconsistent",
            ));
        }
        note.runs = replace_runs(&note.runs, bytes.clone(), replacement);
    }
    note.text.replace_range(bytes, replacement);
    Ok(note)
}

fn invalid_note_encoding() -> HostError {
    HostError::new(1004, "Worksheet notes cannot save invalid XML text")
}

pub(super) fn utf16_byte_offset(text: &str, offset: usize) -> Result<usize, HostError> {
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
    use crate::vba_host::{WorkbookMacro, WorkbookMacroError, run_workbook_macro};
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

    #[test]
    fn vba_range_comment_identity_survives_reads_and_rollbacks_but_not_deletion() {
        let mut document = Document::new(blank(Kind::Workbook));
        let worksheet = document.presentation().slides[0].id;
        let mut macro_runner = WorkbookMacro::load(
            r#"
Option Explicit
Private held As Excel.Comment
Sub Add()
    Debug.Print Range("A1").Comment Is Nothing
    Set held = Range("A1").AddComment(Text:="first")
    Debug.Print TypeName(held), held.Parent.Address
    Dim again As Comment
    Set again = Range("A1:B2").Comment
    Debug.Print held Is again, again.Text
    held.Text Overwrite:=False, Start:=2, Text:="X"
    held.Text Start:=3, Text:="Y"
    Debug.Print Range("A1").NoteText, Len(held.Author) > 0
End Sub
Sub Fail()
    held.Delete
    Err.Raise 9
End Sub
Sub ReadBack()
    Debug.Print held.Text, held.Parent.Address
End Sub
Sub Remove()
    held.Delete
    Debug.Print Range("A1").Comment Is Nothing
    Range("A1").AddComment "second"
    On Error Resume Next
    Debug.Print held.Text
    Debug.Print Err.Number
    On Error GoTo 0
    Debug.Print Range("A1").Comment.Text
End Sub
"#,
        )
        .unwrap();
        let result = macro_runner
            .invoke(&mut document, worksheet, "Add", &[])
            .unwrap();
        assert_eq!(
            result.immediate_output,
            ["True", "Comment\t$A$1", "True\tfirst", "fXYrst\tTrue",]
        );
        let undo = document.undo_len();
        let error = macro_runner
            .invoke(&mut document, worksheet, "Fail", &[])
            .unwrap_err();
        assert!(matches!(error, WorkbookMacroError::Runtime(error) if error.number == 9));
        let result = macro_runner
            .invoke(&mut document, worksheet, "ReadBack", &[])
            .unwrap();
        assert_eq!(result.immediate_output, ["fXYrst\t$A$1"]);
        assert_eq!(document.undo_len(), undo);
        let result = macro_runner
            .invoke(&mut document, worksheet, "Remove", &[])
            .unwrap();
        assert_eq!(result.immediate_output, ["True", "1004", "second"]);
        assert_eq!(document.undo_len(), undo + 1);
        assert!(document.undo());
        assert_eq!(
            first_sheet(document.presentation())
                .comment_at(0, 0)
                .unwrap()
                .text,
            "fXYrst"
        );
    }

    #[test]
    fn vba_range_comment_clear_retires_handles_and_preserves_threads() {
        let mut document = Document::new(blank(Kind::Workbook));
        let worksheet = document.presentation().slides[0].id;
        let threaded = ibis_doc_model::ThreadedComment {
            id: "existing-thread".into(),
            row: 0,
            column: 1,
            ..Default::default()
        };
        document
            .execute(vec![Command::Sheet(SheetCommand::SetThreadedComment {
                sheet: worksheet,
                row: 0,
                column: 1,
                thread: Some(threaded.clone()),
            })])
            .unwrap();
        let source = r#"
Sub Main()
    Dim held As Comment
    Set held = Range("A1").AddComment("old")
    Range("A1").ClearNotes
    Range("A1").AddComment "new"
    On Error Resume Next
    Debug.Print held.Text
    Debug.Print Err.Number
    Err.Clear
    Range("A1").AddComment "duplicate"
    Debug.Print Err.Number, Range("A1").Comment.Text
    Err.Clear
    Range("B1").AddComment "will not replace modern comment"
    Debug.Print Err.Number, Range("B1").Comment Is Nothing
End Sub
"#;
        let result = run_workbook_macro(&mut document, worksheet, source, "Main", &[]).unwrap();
        assert_eq!(result.immediate_output, ["1004", "1004\tnew", "1004\tTrue"]);
        let sheet = first_sheet(document.presentation());
        assert_eq!(sheet.threads, [threaded]);
        assert_eq!(sheet.comments.len(), 1);
    }

    #[test]
    fn vba_worksheet_comments_are_live_and_enumeration_can_delete_current_notes() {
        let mut document = Document::new(blank(Kind::Workbook));
        let worksheet = document.presentation().slides[0].id;
        let threaded = ibis_doc_model::ThreadedComment {
            id: "thread".into(),
            row: 0,
            column: 2,
            ..Default::default()
        };
        let placeholder = SheetComment {
            row: 0,
            column: 2,
            text: "Modern comment fallback".into(),
            ..Default::default()
        };
        document
            .execute(vec![
                Command::Sheet(SheetCommand::SetThreadedComment {
                    sheet: worksheet,
                    row: 0,
                    column: 2,
                    thread: Some(threaded.clone()),
                }),
                Command::Sheet(SheetCommand::SetComment {
                    sheet: worksheet,
                    row: 0,
                    column: 2,
                    comment: Some(placeholder.clone()),
                }),
            ])
            .unwrap();
        let source = r#"
Option Explicit
Sub Main()
    Dim notes As Excel.Comments, first As Excel.Comment, current As Comment
    Set notes = ActiveSheet.Comments
    Debug.Print notes.Count, VarType(notes.Count), notes.Parent.Name, Hex(notes.Creator)
    Debug.Print Range("C1").Comment Is Nothing, Len(Range("C1").NoteText)
    Range("B3").AddComment "last"
    Range("A1").AddComment "first"
    Range("A2").AddComment "next"
    Set first = notes.Item(Index:=1)
    Debug.Print notes.Count, TypeName(notes), first.Parent.Address, notes(2).Text
    Debug.Print ActiveSheet.Comments(Index:=3).Text, first Is Range("A1").Comment, Hex(first.Creator)
    For Each current In notes
        Debug.Print current.Parent.Address, current.Text, notes.Count
        current.Delete
    Next current
    Debug.Print notes.Count
    On Error Resume Next
    Set first = notes.Item(1)
    Debug.Print Err.Number
End Sub
"#;
        let result = run_workbook_macro(&mut document, worksheet, source, "Main", &[]).unwrap();
        assert_eq!(
            result.immediate_output,
            [
                "0\t3\tSheet1\t5843454C",
                "True\t0",
                "3\tComments\t$A$1\tnext",
                "last\tTrue\t5843454C",
                "$A$1\tfirst\t3",
                "$A$2\tnext\t2",
                "$B$3\tlast\t1",
                "0",
                "1004",
            ],
        );
        let sheet = first_sheet(document.presentation());
        assert_eq!(sheet.threads, [threaded]);
        assert_eq!(sheet.comments, [placeholder]);
    }
}
