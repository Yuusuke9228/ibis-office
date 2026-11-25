// SPDX-License-Identifier: AGPL-3.0-only

use std::collections::BTreeMap;

use ibis_doc_model::{CellStyle, StyleChange};
use ibis_vba::{HostError, ObjectHandle, Value};

use super::{
    APPLICATION_OBJECT, WorksheetHost, XL_CREATOR_CODE, address_flag,
    range_format::{RangeAlignment, XL_UNDERLINES, color_long, format_number, from_color_long},
    range_geometry_argument,
};

pub(super) const OBJECT: ObjectHandle = ObjectHandle(u64::MAX - 6);
const FONT: ObjectHandle = ObjectHandle(u64::MAX - 7);
const INTERIOR: ObjectHandle = ObjectHandle(u64::MAX - 8);
pub(super) const REPLACE_OBJECT: ObjectHandle = ObjectHandle(u64::MAX - 9);
const REPLACE_FONT: ObjectHandle = ObjectHandle(u64::MAX - 10);
const REPLACE_INTERIOR: ObjectHandle = ObjectHandle(u64::MAX - 11);

pub(super) fn object_type(object: ObjectHandle) -> Option<&'static str> {
    match object {
        OBJECT | REPLACE_OBJECT => Some("CellFormat"),
        FONT | REPLACE_FONT => Some("Font"),
        INTERIOR | REPLACE_INTERIOR => Some("Interior"),
        _ => None,
    }
}

fn base_handle(object: ObjectHandle) -> ObjectHandle {
    match object {
        REPLACE_OBJECT => OBJECT,
        REPLACE_FONT => FONT,
        REPLACE_INTERIOR => INTERIOR,
        object => object,
    }
}

#[derive(Clone, Copy, PartialEq, Eq, PartialOrd, Ord)]
enum Criterion {
    NumberFormat,
    Horizontal,
    Vertical,
    WrapText,
    ShrinkToFit,
    Locked,
    FormulaHidden,
    FontName,
    FontSize,
    Bold,
    Italic,
    Underline,
    Strike,
    FontColor,
    FillColor,
}

impl Criterion {
    fn from_member(object: ObjectHandle, name: &str) -> Option<Self> {
        Some(match (object, name) {
            (OBJECT, "numberformat") => Self::NumberFormat,
            (OBJECT, "horizontalalignment") => Self::Horizontal,
            (OBJECT, "verticalalignment") => Self::Vertical,
            (OBJECT, "wraptext") => Self::WrapText,
            (OBJECT, "shrinktofit") => Self::ShrinkToFit,
            (OBJECT, "locked") => Self::Locked,
            (OBJECT, "formulahidden") => Self::FormulaHidden,
            (FONT, "name") => Self::FontName,
            (FONT, "size") => Self::FontSize,
            (FONT, "bold") => Self::Bold,
            (FONT, "italic") => Self::Italic,
            (FONT, "underline") => Self::Underline,
            (FONT, "strikethrough") => Self::Strike,
            (FONT, "color") => Self::FontColor,
            (INTERIOR, "color") => Self::FillColor,
            _ => return None,
        })
    }

    fn scalar_value(self, style: &CellStyle) -> Value {
        match self {
            Self::Horizontal => Value::Long(RangeAlignment::Horizontal.code(style)),
            Self::Vertical => Value::Long(RangeAlignment::Vertical.code(style)),
            Self::WrapText => Value::Boolean(style.wrap),
            Self::ShrinkToFit => Value::Boolean(style.shrink),
            Self::Locked => Value::Boolean(!style.unlocked),
            Self::FormulaHidden => Value::Boolean(style.formula_hidden),
            Self::FontSize => Value::Double(f64::from(style.font_size) / 100.0),
            Self::Bold => Value::Boolean(style.bold),
            Self::Italic => Value::Boolean(style.italic),
            Self::Strike => Value::Boolean(style.strike),
            Self::Underline => Value::Long(
                XL_UNDERLINES
                    .iter()
                    .find(|entry| entry.2 == style.underline)
                    .unwrap()
                    .1,
            ),
            Self::FontColor => color_long(style.color),
            Self::FillColor => style.fill.map_or(Value::Null, color_long),
            Self::NumberFormat | Self::FontName => {
                unreachable!("text criteria compare by reference")
            }
        }
    }

    fn normalized(self, value: Value) -> Result<Value, HostError> {
        match self {
            Self::NumberFormat | Self::FontName => match value {
                Value::Text(text)
                    if !text.is_empty()
                        && text.len() <= if self == Self::FontName { 255 } else { 1024 }
                        && !text.contains('\0') =>
                {
                    Ok(Value::Text(text))
                }
                Value::Text(_) => Err(HostError::new(1004, "Invalid text format criterion")),
                Value::Null => Err(HostError::new(94, "Invalid use of Null")),
                _ => Err(HostError::new(13, "Expected a text format criterion")),
            },
            Self::Horizontal | Self::Vertical => {
                let alignment = if self == Self::Horizontal {
                    RangeAlignment::Horizontal
                } else {
                    RangeAlignment::Vertical
                };
                let mut style = CellStyle::default();
                alignment.change(&value)?.apply(&mut style);
                Ok(self.scalar_value(&style))
            }
            Self::FontSize => {
                let points = format_number(&value)?;
                if !(1.0..=409.0).contains(&points) {
                    return Err(HostError::new(1004, "Invalid font size"));
                }
                Ok(Value::Double((points * 100.0).round() / 100.0))
            }
            Self::Underline => {
                let code = range_geometry_argument(Some(&value))?;
                XL_UNDERLINES
                    .iter()
                    .find(|entry| Some(i64::from(entry.1)) == code)
                    .map(|entry| Value::Long(entry.1))
                    .ok_or_else(|| HostError::new(1004, "Invalid font underline"))
            }
            Self::FontColor | Self::FillColor => from_color_long(&value).map(color_long),
            _ => address_flag(Some(&value), false).map(Value::Boolean),
        }
    }

    fn style_change(self, value: &Value) -> Result<StyleChange, HostError> {
        Ok(match (self, value) {
            (Self::NumberFormat, Value::Text(text)) => StyleChange::NumberFormat(text.clone()),
            (Self::FontName, Value::Text(text)) => StyleChange::Font(Some(text.clone())),
            (Self::Horizontal, _) => return RangeAlignment::Horizontal.change(value),
            (Self::Vertical, _) => return RangeAlignment::Vertical.change(value),
            (Self::WrapText, Value::Boolean(flag)) => StyleChange::WrapText(*flag),
            (Self::ShrinkToFit, Value::Boolean(flag)) => StyleChange::ShrinkToFit(*flag),
            (Self::Locked, Value::Boolean(flag)) => StyleChange::Locked(*flag),
            (Self::FormulaHidden, Value::Boolean(flag)) => StyleChange::FormulaHidden(*flag),
            (Self::FontSize, Value::Double(points)) => {
                StyleChange::FontSize((points * 100.0).round() as u32)
            }
            (Self::Bold, Value::Boolean(flag)) => StyleChange::Bold(*flag),
            (Self::Italic, Value::Boolean(flag)) => StyleChange::Italic(*flag),
            (Self::Strike, Value::Boolean(flag)) => StyleChange::Strikethrough(*flag),
            (Self::Underline, Value::Long(code)) => StyleChange::UnderlineKind(
                XL_UNDERLINES
                    .iter()
                    .find(|entry| entry.1 == *code)
                    .ok_or_else(|| HostError::new(1004, "Invalid font underline"))?
                    .2,
            ),
            (Self::FontColor, _) => StyleChange::Color(from_color_long(value)?),
            (Self::FillColor, _) => StyleChange::Fill(Some(from_color_long(value)?)),
            _ => return Err(HostError::new(1004, "Invalid replacement format criterion")),
        })
    }
}

#[derive(Clone, Default)]
pub(super) struct CellFormat(BTreeMap<Criterion, Value>);

impl CellFormat {
    pub(super) fn is_empty(&self) -> bool {
        self.0.is_empty()
    }

    pub(super) fn inspection_cost(&self) -> usize {
        self.0
            .values()
            .map(|value| match value {
                Value::Text(text) => text.len().max(1),
                _ => 1,
            })
            .sum()
    }

    pub(super) fn matches(&self, style: &CellStyle, default_font: &str) -> bool {
        self.0
            .iter()
            .all(|(&criterion, expected)| match (criterion, expected) {
                (Criterion::NumberFormat, Value::Text(expected)) => {
                    style.number_format == *expected
                }
                (Criterion::FontName, Value::Text(expected)) => style
                    .font
                    .as_deref()
                    .unwrap_or(default_font)
                    .eq_ignore_ascii_case(expected),
                _ => criterion.scalar_value(style) == *expected,
            })
    }

    pub(super) fn style_changes(&self) -> Result<Vec<StyleChange>, HostError> {
        self.0
            .iter()
            .map(|(&criterion, value)| criterion.style_change(value))
            .collect()
    }
}

impl WorksheetHost<'_> {
    pub(super) fn cell_format_member(
        &mut self,
        object: ObjectHandle,
        name: &str,
        arguments: &[Value],
    ) -> Result<Option<Value>, HostError> {
        if !arguments.is_empty() {
            return Err(HostError::new(450, "CellFormat members take no arguments"));
        }
        let base = base_handle(object);
        let replacement = object != base;
        let criteria = if replacement {
            &mut self.ranges.replace_format.0
        } else {
            &mut self.ranges.find_format.0
        };
        let root = if replacement { REPLACE_OBJECT } else { OBJECT };
        let value = match (base, name) {
            (OBJECT, "clear") => {
                criteria.clear();
                Value::Empty
            }
            (OBJECT, "font") => Value::Object(if replacement { REPLACE_FONT } else { FONT }),
            (OBJECT, "interior") => Value::Object(if replacement {
                REPLACE_INTERIOR
            } else {
                INTERIOR
            }),
            (_, "application") | (OBJECT, "parent") => Value::Object(APPLICATION_OBJECT),
            (_, "parent") => Value::Object(root),
            (_, "creator") => Value::Long(XL_CREATOR_CODE),
            (FONT, "fontstyle") => match (
                criteria.get(&Criterion::Bold),
                criteria.get(&Criterion::Italic),
            ) {
                (Some(Value::Boolean(bold)), Some(Value::Boolean(italic))) => Value::Text(
                    match (*bold, *italic) {
                        (false, false) => "Regular",
                        (true, false) => "Bold",
                        (false, true) => "Italic",
                        (true, true) => "Bold Italic",
                    }
                    .into(),
                ),
                _ => Value::Null,
            },
            _ => match Criterion::from_member(base, name) {
                Some(member) => criteria.get(&member).cloned().unwrap_or(Value::Null),
                None => return Ok(None),
            },
        };
        Ok(Some(value))
    }

    pub(super) fn set_cell_format_member(
        &mut self,
        object: ObjectHandle,
        name: &str,
        arguments: &[Value],
        value: Value,
    ) -> Result<(), HostError> {
        if !arguments.is_empty() {
            return Err(HostError::new(
                450,
                "CellFormat properties take no arguments",
            ));
        }
        let base = base_handle(object);
        let criteria = if object != base {
            &mut self.ranges.replace_format.0
        } else {
            &mut self.ranges.find_format.0
        };
        if base == FONT && name == "fontstyle" {
            let Value::Text(text) = value else {
                return Err(HostError::new(13, "CellFormat.FontStyle requires text"));
            };
            let (bold, italic) = match text.trim().to_ascii_lowercase().as_str() {
                "regular" => (false, false),
                "bold" => (true, false),
                "italic" => (false, true),
                "bold italic" => (true, true),
                _ => return Err(HostError::new(1004, "Unsupported CellFormat font style")),
            };
            criteria.insert(Criterion::Bold, Value::Boolean(bold));
            criteria.insert(Criterion::Italic, Value::Boolean(italic));
        } else {
            let criterion = Criterion::from_member(base, name)
                .ok_or_else(|| HostError::new(438, "Unsupported CellFormat property"))?;
            criteria.insert(criterion, criterion.normalized(value)?);
        }
        Ok(())
    }
}

#[cfg(test)]
mod tests {
    use ibis_doc_model::Document;
    use ibis_formats::{Kind, blank};

    use super::super::run_workbook_macro;

    #[test]
    fn vba_find_format_combines_criteria_and_reuses_them_only_for_continuation() {
        let mut document = Document::new(blank(Kind::Workbook));
        let sheet = document.presentation().slides[0].id;
        let source = r#"
Sub Verify()
    Dim fmt As Excel.CellFormat, hit As Range
    Set fmt = Application.FindFormat
    Debug.Print TypeName(fmt), TypeName(fmt.Font), TypeName(fmt.Interior)
    Range("A1:A4").Value2 = "needle"
    Range("A1:A4").Font.Name = "Arial"
    Range("A1:A4").Font.Size = 10
    Range("A2").Font.Bold = True
    Range("A3").Font.Name = "Calibri"
    With fmt.Font
        .Name = "arial"
        .FontStyle = "Regular"
        .Size = 10
        Debug.Print .Name, .FontStyle, .Size
    End With
    With Range("A1:A4")
        Set hit = .Find(What:="needle", LookAt:=xlWhole, SearchFormat:=True)
        Debug.Print hit.Address
        Set hit = .FindNext(hit)
        Debug.Print hit.Address
        Set hit = .FindPrevious(hit)
        Debug.Print hit.Address
        Set hit = .Find(What:="needle", SearchFormat:=False)
        Debug.Print hit.Address
        Set hit = .Find(What:="absent", SearchFormat:=True)
        Debug.Print hit Is Nothing
        fmt.Clear
        Debug.Print IsNull(fmt.Font.Size)
        Set hit = .Find(What:="needle", SearchFormat:=True)
        Debug.Print hit.Address
    End With
End Sub
"#;
        let result = run_workbook_macro(&mut document, sheet, source, "Verify", &[]).unwrap();
        assert_eq!(
            result.immediate_output,
            [
                "CellFormat\tFont\tInterior",
                "arial\tRegular\t10",
                "$A$4",
                "$A$1",
                "$A$4",
                "$A$2",
                "True",
                "True",
                "$A$2"
            ]
        );
    }

    #[test]
    fn vba_find_format_finds_explicitly_formatted_blank_cells_without_editing() {
        let mut document = Document::new(blank(Kind::Workbook));
        let sheet = document.presentation().slides[0].id;
        let source = r#"
Sub Prepare()
    Range("C1:C3").Interior.Color = RGB(255, 42, 0)
    Range("C2").Value2 = 123.25
    Range("C1:C2").NumberFormat = "0.00"
    Range("C1:C2").HorizontalAlignment = xlCenter
End Sub
Sub FindOnly()
    Dim fmt As CellFormat, hit As Range
    Set fmt = Application.FindFormat
    fmt.Clear
    fmt.Interior.Color = RGB(255, 42, 0)
    fmt.NumberFormat = "0.00"
    fmt.HorizontalAlignment = xlCenter
    With Range("C1:C3")
        Set hit = .Find(What:="", LookIn:=xlValues, LookAt:=xlWhole, SearchFormat:=True)
        Debug.Print hit.Address, hit.Value2
        Set hit = .FindNext(hit)
        Debug.Print hit.Address, IsEmpty(hit.Value2)
        Set hit = .FindPrevious(hit)
        Debug.Print hit.Address
    End With
    On Error Resume Next
    fmt.Font.FontStyle = "unknown"
    Debug.Print Err.Number, IsNull(fmt.Font.FontStyle)
End Sub
"#;
        run_workbook_macro(&mut document, sheet, source, "Prepare", &[]).unwrap();
        assert_eq!(document.undo_len(), 1);
        let result = run_workbook_macro(&mut document, sheet, source, "FindOnly", &[]).unwrap();
        assert_eq!(
            result.immediate_output,
            ["$C$2\t123.25", "$C$1\tTrue", "$C$2", "1004\tTrue"]
        );
        assert_eq!(document.undo_len(), 1);
    }
}
