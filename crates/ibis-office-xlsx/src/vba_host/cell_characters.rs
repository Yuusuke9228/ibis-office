// SPDX-License-Identifier: AGPL-3.0-only

//! `Range.Characters([Start], [Length])` of a text cell: Text, Count, Caption,
//! Insert, Delete and a Font whose Bold, Italic, Size, Name, Color,
//! Underline and Strikethrough apply to those characters only (the cell's
//! rich-text runs). Positions count UTF-16 units, as VBA strings do.

use std::sync::Arc;

use ibis_doc_model::{CellRun, CellUnderline, CellValue, Command, SheetCommand, SlideId};
use ibis_vba::ObjectHandle;

use super::range_format::{color_long, font_size, from_color_long};
use super::{HostError, Value, WorksheetHost};

pub(super) const PARAMETERS: &[&str] = &["start", "length"];
const MAX_OBJECTS: u64 = 4096;
const BASE: u64 = u64::MAX - 0x10_0000;
const XL_UNDERLINE_NONE: i32 = -4142;
const XL_UNDERLINE_SINGLE: i32 = 2;
const XL_UNDERLINE_DOUBLE: i32 = -4119;

#[derive(Clone, Copy, Debug, PartialEq, Eq)]
pub(super) struct Characters {
    sheet: SlideId,
    row: u32,
    column: u32,
    /// 0-based UTF-16 start.
    start: usize,
    requested_start: i32,
    length: Option<usize>,
}

/// A cell's text, its runs, and whether it is a text constant.
type CellText = (String, Option<Arc<Vec<CellRun>>>, bool);

#[derive(Default)]
pub(super) struct CharacterObjects(Vec<Characters>);

#[derive(Clone, Copy, PartialEq, Eq)]
enum Part {
    Characters,
    Font,
}

fn decode(object: ObjectHandle) -> Option<(usize, Part)> {
    let offset = BASE.checked_sub(object.0)?;
    (offset < MAX_OBJECTS * 2).then_some((
        (offset / 2) as usize,
        if offset % 2 == 0 {
            Part::Characters
        } else {
            Part::Font
        },
    ))
}

fn handle(index: usize, part: Part) -> ObjectHandle {
    ObjectHandle(BASE - index as u64 * 2 - u64::from(part == Part::Font))
}

impl CharacterObjects {
    pub(super) fn object_type(&self, object: ObjectHandle) -> Option<&'static str> {
        let (index, part) = decode(object)?;
        (index < self.0.len()).then_some(match part {
            Part::Characters => "Characters",
            Part::Font => "Font",
        })
    }

    fn register(&mut self, characters: Characters) -> Result<ObjectHandle, HostError> {
        let index = match self.0.iter().position(|known| *known == characters) {
            Some(index) => index,
            None => {
                if self.0.len() as u64 >= MAX_OBJECTS {
                    return Err(HostError::new(7, "Too many Characters objects"));
                }
                self.0.push(characters);
                self.0.len() - 1
            }
        };
        Ok(handle(index, Part::Characters))
    }
}

/// One UTF-16 unit's formatting, from the run it is in.
#[derive(Clone, Default, PartialEq, Eq)]
struct Format {
    font: Option<String>,
    size: Option<u32>,
    bold: Option<bool>,
    italic: Option<bool>,
    underline: Option<CellUnderline>,
    strike: Option<bool>,
    color: Option<ibis_doc_model::Rgb>,
}

impl Format {
    fn of(run: &CellRun) -> Self {
        Self {
            font: run.font.clone(),
            size: run.size,
            bold: run.bold,
            italic: run.italic,
            underline: run.underline,
            strike: run.strike,
            color: run.color,
        }
    }

    fn run(&self, text: String) -> CellRun {
        CellRun {
            text,
            font: self.font.clone(),
            size: self.size,
            bold: self.bold,
            italic: self.italic,
            underline: self.underline,
            strike: self.strike,
            color: self.color,
        }
    }
}

/// The cell's characters (as chars) with each one's format.
fn split(text: &str, runs: Option<&[CellRun]>) -> Vec<(char, Format)> {
    match runs {
        Some(runs) if runs.iter().map(|run| run.text.as_str()).collect::<String>() == text => runs
            .iter()
            .flat_map(|run| {
                let format = Format::of(run);
                run.text.chars().map(move |c| (c, format.clone()))
            })
            .collect(),
        _ => text.chars().map(|c| (c, Format::default())).collect(),
    }
}

fn join(chars: &[(char, Format)]) -> Vec<CellRun> {
    let mut runs: Vec<(String, Format)> = Vec::new();
    for (c, format) in chars {
        match runs.last_mut() {
            Some((text, last)) if last == format => text.push(*c),
            _ => runs.push((c.to_string(), format.clone())),
        }
    }
    if runs.len() == 1 && runs[0].1 == Format::default() {
        return Vec::new();
    }
    runs.into_iter()
        .map(|(text, format)| format.run(text))
        .collect()
}

/// The chars `[first, end)` covered by UTF-16 `start` and `length`.
fn char_range(
    chars: &[(char, Format)],
    start: usize,
    length: Option<usize>,
) -> Result<(usize, usize), HostError> {
    let mut unit = 0;
    let mut first = None;
    let end_unit = length.map(|length| start + length);
    let mut end = chars.len();
    for (index, (c, _)) in chars.iter().enumerate() {
        if first.is_none() && unit >= start {
            if unit != start {
                return Err(HostError::new(
                    1004,
                    "Characters cannot split a UTF-16 surrogate pair",
                ));
            }
            first = Some(index);
        }
        if let Some(end_unit) = end_unit
            && unit >= end_unit
        {
            if unit != end_unit {
                return Err(HostError::new(
                    1004,
                    "Characters cannot split a UTF-16 surrogate pair",
                ));
            }
            end = index;
            break;
        }
        unit += c.len_utf16();
    }
    if (first.is_none() && start < unit)
        || (end == chars.len() && end_unit.is_some_and(|limit| limit < unit))
    {
        return Err(HostError::new(
            1004,
            "Characters cannot split a UTF-16 surrogate pair",
        ));
    }
    let first = first.unwrap_or(chars.len());
    Ok((first, end.max(first)))
}

fn argument(arguments: &[Value], index: usize) -> Option<&Value> {
    arguments
        .get(index)
        .filter(|value| !matches!(value, Value::Missing))
}

fn long(value: &Value) -> Result<i64, HostError> {
    let number = value
        .worksheet_number()
        .ok_or_else(|| HostError::new(13, "Type mismatch"))?
        .round_ties_even();
    if !(f64::from(i32::MIN)..=f64::from(i32::MAX)).contains(&number) {
        return Err(HostError::new(6, "Overflow"));
    }
    Ok(number as i64)
}

impl WorksheetHost<'_> {
    /// `Range.Characters([Start], [Length])`.
    pub(super) fn range_characters(
        &mut self,
        sheet: SlideId,
        row: u32,
        column: u32,
        arguments: &[Value],
    ) -> Result<Option<Value>, HostError> {
        if arguments.len() > 2 {
            return Err(HostError::new(450, "Characters takes Start and Length"));
        }
        let start = argument(arguments, 0).map(long).transpose()?.unwrap_or(-1);
        let length = argument(arguments, 1).map(long).transpose()?;
        let characters = Characters {
            sheet,
            row,
            column,
            start: (start.max(1) - 1) as usize,
            requested_start: start as i32,
            length: length.filter(|n| *n >= 0).map(|length| length as usize),
        };
        self.ranges
            .characters
            .register(characters)
            .map(|handle| Some(Value::Object(handle)))
    }

    fn characters_target(&self, object: ObjectHandle) -> Option<(Characters, Part)> {
        let (index, part) = decode(object)?;
        Some((*self.ranges.characters.0.get(index)?, part))
    }

    /// The cell's text and runs.
    fn cell_text(&self, target: &Characters) -> Result<CellText, HostError> {
        let sheet = self.sheet(target.sheet)?;
        let Some(cell) = sheet.cell(target.row, target.column) else {
            return Ok((String::new(), None, true));
        };
        if cell.text.len() > super::MAX_CELL_TEXT_BYTES {
            return Err(HostError::new(14, "VBA cell text budget exceeded"));
        }
        let text = match &cell.value {
            CellValue::Text(text) => text.to_string(),
            CellValue::Empty => String::new(),
            _ => cell.text.clone(),
        };
        if text.encode_utf16().count() > 32_767 {
            return Err(HostError::new(1004, "Cell text exceeds 32767 characters"));
        }
        let editable =
            cell.formula.is_none() && matches!(cell.value, CellValue::Text(_) | CellValue::Empty);
        Ok((text, cell.runs.clone(), editable))
    }

    pub(super) fn characters_member(
        &mut self,
        object: ObjectHandle,
        name: &str,
        arguments: &[Value],
    ) -> Result<Option<Value>, HostError> {
        let Some((target, part)) = self.characters_target(object) else {
            return Ok(None);
        };
        let (text, runs, _) = self.cell_text(&target)?;
        let chars = split(&text, runs.as_deref().map(Vec::as_slice));
        let (first, end) = char_range(&chars, target.start, target.length)?;
        let selected = &chars[first..end];
        if part == Part::Font {
            let same = |value: &dyn Fn(&Format) -> Value| -> Value {
                let mut values = selected.iter().map(|(_, format)| value(format));
                match values.next() {
                    None => Value::Null,
                    Some(first) => {
                        if values.all(|value| value == first) {
                            first
                        } else {
                            Value::Null
                        }
                    }
                }
            };
            let style = self
                .sheet(target.sheet)?
                .cell(target.row, target.column)
                .and_then(|cell| {
                    self.sheet(target.sheet)
                        .ok()?
                        .styles
                        .get(cell.style as usize)
                        .cloned()
                })
                .unwrap_or_default();
            let value = match (name, arguments) {
                ("bold", []) => same(&|f| Value::Boolean(f.bold.unwrap_or(style.bold))),
                ("italic", []) => same(&|f| Value::Boolean(f.italic.unwrap_or(style.italic))),
                ("strikethrough", []) => {
                    same(&|f| Value::Boolean(f.strike.unwrap_or(style.strike)))
                }
                ("size", []) => {
                    same(&|f| Value::Double(f64::from(f.size.unwrap_or(style.font_size)) / 100.))
                }
                ("name", []) => same(&|f| {
                    Value::Text(
                        f.font
                            .clone()
                            .or_else(|| style.font.clone())
                            .unwrap_or_else(|| "Calibri".into()),
                    )
                }),
                ("color", []) => same(&|f| color_long(f.color.unwrap_or(style.color))),
                ("underline", []) => same(&|f| {
                    Value::Long(match f.underline.unwrap_or(style.underline) {
                        CellUnderline::None => XL_UNDERLINE_NONE,
                        CellUnderline::Double | CellUnderline::DoubleAccounting => {
                            XL_UNDERLINE_DOUBLE
                        }
                        _ => XL_UNDERLINE_SINGLE,
                    })
                }),
                ("parent", []) => {
                    Value::Object(handle(decode(object).unwrap().0, Part::Characters))
                }
                _ => {
                    return Err(HostError::new(
                        438,
                        "Object doesn't support this property or method",
                    ));
                }
            };
            return Ok(Some(value));
        }
        let value = match (name, arguments) {
            ("parent", []) => {
                let area = ibis_doc_model::CellRange {
                    first_row: target.row,
                    last_row: target.row,
                    first_column: target.column,
                    last_column: target.column,
                };
                return self.register_range(
                    target.sheet,
                    Arc::from([area]),
                    super::RangeView::Cells,
                );
            }
            ("text" | "caption", []) => Value::Text(selected.iter().map(|(c, _)| *c).collect()),
            ("count", []) => {
                // Native Excel exposes Start capped at the cell length when
                // Length is positive, and the whole cell length otherwise.
                let total = text.encode_utf16().count() as i32;
                Value::Long(if target.length.is_some_and(|n| n > 0) {
                    target.requested_start.min(total)
                } else {
                    total
                })
            }
            ("font", []) => Value::Object(handle(decode(object).unwrap().0, Part::Font)),
            ("insert", [value]) => {
                let inserted = super::application_environment::text(value, "Characters.Insert")?;
                self.replace_characters(target, &inserted)?;
                Value::Text(inserted)
            }
            ("delete", []) => {
                self.replace_characters(target, "")?;
                Value::Null
            }
            _ => {
                return Err(HostError::new(
                    438,
                    "Object doesn't support this property or method",
                ));
            }
        };
        Ok(Some(value))
    }

    pub(super) fn set_characters_member(
        &mut self,
        object: ObjectHandle,
        name: &str,
        arguments: &[Value],
        value: &Value,
    ) -> Result<bool, HostError> {
        let Some((target, part)) = self.characters_target(object) else {
            return Ok(false);
        };
        if !arguments.is_empty() {
            return Err(HostError::new(
                450,
                "Wrong number of arguments or invalid property assignment",
            ));
        }
        if part == Part::Characters {
            return match name {
                "text" | "caption" => {
                    self.replace_characters(
                        target,
                        &super::application_environment::text(value, "Characters.Text")?,
                    )?;
                    Ok(true)
                }
                _ => Err(HostError::new(
                    438,
                    "Object doesn't support this property or method",
                )),
            };
        }
        let flag = |value: &Value| super::application_environment::boolean(value, "Font");
        let change: Box<dyn Fn(&mut Format)> = match name {
            "bold" => {
                let v = flag(value)?;
                Box::new(move |f| f.bold = Some(v))
            }
            "italic" => {
                let v = flag(value)?;
                Box::new(move |f| f.italic = Some(v))
            }
            "strikethrough" => {
                let v = flag(value)?;
                Box::new(move |f| f.strike = Some(v))
            }
            "size" => {
                let v = font_size(value)?;
                Box::new(move |f| f.size = Some(v))
            }
            "name" => {
                let v = super::application_environment::text(value, "Font.Name")?;
                if v.trim().is_empty() || v.encode_utf16().count() > 255 {
                    return Err(HostError::new(1004, "Invalid font name"));
                }
                Box::new(move |f| f.font = Some(v.clone()))
            }
            "color" => {
                let v = from_color_long(value)?;
                Box::new(move |f| f.color = Some(v))
            }
            "underline" => {
                let v = match long(value)? {
                    v if v == i64::from(XL_UNDERLINE_NONE) => CellUnderline::None,
                    v if v == i64::from(XL_UNDERLINE_SINGLE) => CellUnderline::Single,
                    v if v == i64::from(XL_UNDERLINE_DOUBLE) => CellUnderline::Double,
                    _ => return Err(HostError::new(1004, "Unsupported underline style")),
                };
                Box::new(move |f| f.underline = Some(v))
            }
            _ => {
                return Err(HostError::new(
                    438,
                    "Object doesn't support this property or method",
                ));
            }
        };
        let (text, runs, editable) = self.cell_text(&target)?;
        if !editable {
            return Err(HostError::new(
                1004,
                "Only the characters of a text constant can be formatted",
            ));
        }
        let mut chars = split(&text, runs.as_deref().map(Vec::as_slice));
        let (first, end) = char_range(&chars, target.start, target.length)?;
        for (_, format) in &mut chars[first..end] {
            change(format);
        }
        self.write_runs(target, join(&chars))?;
        Ok(true)
    }

    fn replace_characters(
        &mut self,
        target: Characters,
        replacement: &str,
    ) -> Result<(), HostError> {
        let (text, runs, editable) = self.cell_text(&target)?;
        if !editable {
            return Err(HostError::new(
                1004,
                "Only the characters of a text constant can be changed",
            ));
        }
        let mut chars = split(&text, runs.as_deref().map(Vec::as_slice));
        let (first, end) = char_range(&chars, target.start, target.length)?;
        let retained = chars[..first]
            .iter()
            .chain(&chars[end..])
            .map(|(ch, _)| ch.len_utf16())
            .sum::<usize>();
        if replacement.encode_utf16().take(32768).count() + retained > 32767 {
            return Err(HostError::new(1004, "Cell text exceeds 32767 characters"));
        }
        let format = chars
            .get(first)
            .or_else(|| first.checked_sub(1).and_then(|i| chars.get(i)))
            .map(|(_, format)| format.clone())
            .unwrap_or_default();
        chars.splice(first..end, replacement.chars().map(|c| (c, format.clone())));
        let new_text: String = chars.iter().map(|(c, _)| *c).collect();
        let bytes = new_text.len();
        super::ensure_writable(self.sheet(target.sheet)?, target.row, target.column)?;
        if self.writes >= super::MAX_CELL_WRITES {
            return Err(HostError::new(28, "VBA cell write limit exceeded"));
        }
        if bytes > super::MAX_CELL_TEXT_BYTES - self.text_bytes {
            return Err(HostError::new(14, "VBA cell text budget exceeded"));
        }
        let edit = ibis_doc_model::CellEdit {
            row: target.row,
            column: target.column,
            input: ibis_doc_model::CellInput::Value(CellValue::Text(new_text)),
        };
        // Apply the text and its runs together before firing Worksheet_Change.
        let area = ibis_doc_model::CellRange {
            first_row: target.row,
            last_row: target.row,
            first_column: target.column,
            last_column: target.column,
        };
        let rich = Command::Sheet(SheetCommand::SetRuns {
            sheet: target.sheet,
            row: target.row,
            column: target.column,
            runs: join(&chars),
        });
        self.apply_cell_edits(target.sheet, Some(&[area]), vec![edit], bytes, vec![rich])
    }

    fn write_runs(&mut self, target: Characters, runs: Vec<CellRun>) -> Result<(), HostError> {
        self.execute_cell_command(
            target,
            Command::Sheet(SheetCommand::SetRuns {
                sheet: target.sheet,
                row: target.row,
                column: target.column,
                runs,
            }),
        )
    }

    fn execute_cell_command(
        &mut self,
        target: Characters,
        command: Command,
    ) -> Result<(), HostError> {
        super::ensure_writable(self.sheet(target.sheet)?, target.row, target.column)?;
        if self.writes >= super::MAX_CELL_WRITES {
            return Err(HostError::new(28, "VBA cell write limit exceeded"));
        }
        self.staged
            .execute(vec![command.clone()])
            .map_err(|error| HostError::new(1004, error.to_string()))?;
        self.commands.push(command);
        self.writes += 1;
        Ok(())
    }
}

#[cfg(test)]
mod tests {
    #[test]
    fn vba_characters_preserve_final_surrogates_and_empty_formula_cells() {
        let mut document =
            ibis_doc_model::Document::new(ibis_formats::blank(ibis_formats::Kind::Workbook));
        let sheet = document.presentation().slides[0].id;
        let mut runner = super::super::WorkbookMacro::load(
            r#"
Sub Main()
    Range("A1").Value2 = "a😀"
    Debug.Print Range("A1").Characters(Length:=2, Start:=2).Text
    On Error Resume Next
    Range("A1").Characters(2, 1).Text = "b"
    Debug.Print Err.Number, Range("A1").Value2
    Err.Clear
    Range("B1").Formula = "=" & Chr(34) & Chr(34)
    Range("B1").Characters.Text = "x"
    Debug.Print Err.Number, Range("B1").HasFormula
End Sub
"#,
        )
        .unwrap();
        let output = runner
            .invoke(&mut document, sheet, "Main", &[])
            .unwrap()
            .immediate_output;
        assert_eq!(output, ["😀", "1004\ta😀", "1004\tTrue"]);
    }

    #[test]
    fn characters_format_part_of_a_cell_and_edit_its_text() {
        let mut document =
            ibis_doc_model::Document::new(ibis_formats::blank(ibis_formats::Kind::Workbook));
        let sheet = document.presentation().slides[0].id;
        let mut runner = super::super::WorkbookMacro::load(r#"
Sub Main()
    Range("A1").Value = "Hello World"
    With Range("A1").Characters(7, 5)
        Debug.Print .Text, .Count
        .Font.Bold = True
        .Font.Color = RGB(255, 0, 0)
        .Font.Size = 14
    End With
    Debug.Print Range("A1").Characters(1, 5).Font.Bold, Range("A1").Characters(7, 5).Font.Bold, IsNull(Range("A1").Characters.Font.Bold)
    Debug.Print Range("A1").Characters(7, 5).Font.Color = RGB(255, 0, 0), Range("A1").Characters(7).Font.Size
    Range("A1").Characters(1, 5).Text = "Goodbye"
    Debug.Print Range("A1").Value, Range("A1").Characters(9, 5).Font.Bold
    Range("A1").Characters(8, 1).Delete
    Range("A1").Characters(1, 0).Insert ">"
    Debug.Print Range("A1").Value
    Range("B1").Formula = "=1+1"
    On Error Resume Next
    Range("B1").Characters(1, 1).Font.Bold = True
    Debug.Print Err.Number
End Sub
"#).unwrap();
        let output = runner
            .invoke(&mut document, sheet, "Main", &[])
            .unwrap()
            .immediate_output;
        assert_eq!(
            output,
            [
                "World\t7",
                "False\tTrue\tTrue",
                "True\t14",
                "Goodbye World\tTrue",
                ">GoodbyeWorld",
                "1004",
            ]
        );
        let cell = ibis_doc_model::sheet_calc::sheet_of_slide(&document.presentation().slides[0])
            .unwrap()
            .cell(0, 0)
            .unwrap()
            .clone();
        let runs = cell.runs.unwrap();
        assert_eq!(
            runs.iter().map(|run| run.text.as_str()).collect::<Vec<_>>(),
            [">Goodbye", "World"]
        );
        assert_eq!(runs[1].bold, Some(true));
        assert_eq!(runs[1].size, Some(1400));
    }
}
