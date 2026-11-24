// SPDX-License-Identifier: AGPL-3.0-only

use ibis_doc_model::{CellStyle, CellUnderline, Command, Rgb, SheetCommand, StyleChange};
use ibis_vba::{HostError, ObjectHandle, Value};

use super::{
    APPLICATION_OBJECT, MAX_CELL_WRITES, MAX_RANGE_INSPECT_CELLS, MAX_RANGE_OBJECTS, RangeObject,
    WorksheetHost, address_flag, range_cells, range_count, range_geometry_argument,
};

const FONT_BASE: u64 = 1 << 57;
const INTERIOR_BASE: u64 = 1 << 56;
pub(super) const XL_COLOR_INDEX_NONE: i32 = -4142;
pub(super) const XL_UNDERLINES: [(&str, i32, CellUnderline); 5] = [
    ("xlunderlinestylenone", -4142, CellUnderline::None),
    ("xlunderlinestylesingle", 2, CellUnderline::Single),
    ("xlunderlinestyledouble", -4119, CellUnderline::Double),
    (
        "xlunderlinestylesingleaccounting",
        4,
        CellUnderline::SingleAccounting,
    ),
    (
        "xlunderlinestyledoubleaccounting",
        5,
        CellUnderline::DoubleAccounting,
    ),
];

#[derive(Clone, Copy)]
pub(super) enum RangeFormat {
    Font,
    Interior,
}

impl RangeFormat {
    fn base(self) -> u64 {
        match self {
            Self::Font => FONT_BASE,
            Self::Interior => INTERIOR_BASE,
        }
    }

    pub(super) fn name(self) -> &'static str {
        match self {
            Self::Font => "Font",
            Self::Interior => "Interior",
        }
    }

    pub(super) fn object(self, range: ObjectHandle) -> Value {
        Value::Object(ObjectHandle(self.base() + range.0))
    }

    pub(super) fn from_object(object: ObjectHandle) -> Option<(Self, ObjectHandle)> {
        let kind = if object.0 >= FONT_BASE {
            Self::Font
        } else {
            Self::Interior
        };
        let index = object.0.checked_sub(kind.base())?;
        (index < MAX_RANGE_OBJECTS as u64).then_some((kind, ObjectHandle(index)))
    }
}

fn color_long(color: Rgb) -> Value {
    let [_, red, green, blue] = color.0.to_be_bytes();
    Value::Long(i32::from_le_bytes([red, green, blue, 0]))
}

fn from_color_long(value: &Value) -> Result<Rgb, HostError> {
    let Some(number @ 0..=0xff_ffff) = range_geometry_argument(Some(value))? else {
        return Err(HostError::new(1004, "Expected an RGB color value"));
    };
    let [red, green, blue, _] = (number as i32).to_le_bytes();
    Ok(Rgb(u32::from_be_bytes([0, red, green, blue])))
}

fn read_style(
    kind: RangeFormat,
    name: &str,
    style: &CellStyle,
    default_font: &str,
) -> Option<Value> {
    Some(match (kind, name) {
        (RangeFormat::Font, "name") => {
            Value::Text(style.font.as_deref().unwrap_or(default_font).into())
        }
        (RangeFormat::Font, "size") => Value::Double(f64::from(style.font_size) / 100.),
        (RangeFormat::Font, "bold") => Value::Boolean(style.bold),
        (RangeFormat::Font, "italic") => Value::Boolean(style.italic),
        (RangeFormat::Font, "strikethrough") => Value::Boolean(style.strike),
        (RangeFormat::Font, "color") => color_long(style.color),
        (RangeFormat::Font, "underline") => Value::Long(
            XL_UNDERLINES
                .iter()
                .find(|entry| entry.2 == style.underline)?
                .1,
        ),
        (RangeFormat::Interior, "color") => color_long(style.fill.unwrap_or(Rgb(0xff_ffff))),
        _ => return None,
    })
}

impl WorksheetHost<'_> {
    pub(super) fn range_format_member(
        &self,
        kind: RangeFormat,
        handle: ObjectHandle,
        name: &str,
        args: &[Value],
    ) -> Result<Option<Value>, HostError> {
        if !args.is_empty() {
            return Err(HostError::new(
                450,
                "Cell format properties take no arguments",
            ));
        }
        let range = self.range(handle)?;
        match name {
            "parent" => return Ok(Some(Value::Object(handle))),
            "application" => return Ok(Some(Value::Object(APPLICATION_OBJECT))),
            _ => {}
        }
        if range.areas.iter().copied().map(range_count).sum::<u64>() > MAX_RANGE_INSPECT_CELLS {
            return Err(HostError::new(28, "VBA range inspection limit exceeded"));
        }
        let sheet = self.sheet(range.worksheet)?;
        let builtin = CellStyle::default();
        let default = self
            .staged
            .presentation()
            .workbook
            .as_ref()
            .and_then(|book| book.default_style.as_ref())
            .unwrap_or(&builtin);
        let default_font = default
            .font
            .as_deref()
            .or_else(|| sheet.styles.first().and_then(|style| style.font.as_deref()))
            .unwrap_or("游ゴシック");
        let mut values = range_cells(&range.areas).map(|(row, column)| {
            let style = sheet
                .cell(row, column)
                .and_then(|cell| sheet.styles.get(cell.style as usize))
                .unwrap_or(default);
            read_style(kind, name, style, default_font)
        });
        let first = values.next().flatten();
        Ok(if values.any(|value| value != first) {
            Some(Value::Null)
        } else {
            first
        })
    }

    pub(super) fn set_range_format_member(
        &mut self,
        kind: RangeFormat,
        handle: ObjectHandle,
        name: &str,
        args: &[Value],
        value: Value,
    ) -> Result<(), HostError> {
        if !args.is_empty() {
            return Err(HostError::new(
                450,
                "Cell format properties take no arguments",
            ));
        }
        let change = match (kind, name) {
            (RangeFormat::Font, "name") => match value {
                Value::Text(font)
                    if !font.trim().is_empty() && font.len() <= 255 && !font.contains('\0') =>
                {
                    StyleChange::Font(Some(font))
                }
                Value::Text(_) => return Err(HostError::new(1004, "Invalid font name")),
                _ => return Err(HostError::new(13, "Font.Name requires text")),
            },
            (RangeFormat::Font, "size") => {
                let size = value
                    .worksheet_number()
                    .or_else(|| match &value {
                        Value::Text(text) => text.trim().parse().ok(),
                        _ => None,
                    })
                    .ok_or_else(|| HostError::new(13, "Font.Size requires a number"))?;
                if !(1. ..=409.).contains(&size) {
                    return Err(HostError::new(
                        1004,
                        "Font size is outside the supported range",
                    ));
                }
                StyleChange::FontSize((size * 100.).round() as u32)
            }
            (RangeFormat::Font, "bold") => StyleChange::Bold(address_flag(Some(&value), false)?),
            (RangeFormat::Font, "italic") => {
                StyleChange::Italic(address_flag(Some(&value), false)?)
            }
            (RangeFormat::Font, "strikethrough") => {
                StyleChange::Strikethrough(address_flag(Some(&value), false)?)
            }
            (RangeFormat::Font, "color") => StyleChange::Color(from_color_long(&value)?),
            (RangeFormat::Font, "underline") => {
                let value = range_geometry_argument(Some(&value))?;
                let underline = XL_UNDERLINES
                    .iter()
                    .find(|entry| value == Some(i64::from(entry.1)))
                    .ok_or_else(|| HostError::new(1004, "Invalid font underline"))?
                    .2;
                StyleChange::UnderlineKind(underline)
            }
            (RangeFormat::Interior, "color") => StyleChange::Fill(Some(from_color_long(&value)?)),
            (RangeFormat::Interior, "colorindex")
                if range_geometry_argument(Some(&value))?
                    == Some(i64::from(XL_COLOR_INDEX_NONE)) =>
            {
                StyleChange::Fill(None)
            }
            _ => {
                return Err(HostError::new(
                    438,
                    "Cell format property is unavailable for assignment",
                ));
            }
        };
        let range = self.range(handle)?;
        self.apply_range_format(&range, Some(change))
    }

    pub(super) fn apply_range_format(
        &mut self,
        range: &RangeObject,
        change: Option<StyleChange>,
    ) -> Result<(), HostError> {
        let count = range.areas.iter().copied().map(range_count).sum::<u64>();
        if count > (MAX_CELL_WRITES - self.writes) as u64 {
            return Err(HostError::new(28, "VBA cell write limit exceeded"));
        }
        let sheet = self.sheet(range.worksheet)?;
        if sheet
            .protection
            .as_ref()
            .is_some_and(|protection| !protection.allowed.format_cells)
        {
            return Err(HostError::new(
                1004,
                "Cell formatting is disabled on the protected worksheet",
            ));
        }
        let ranges = range.areas.to_vec();
        let sheet = range.worksheet;
        let command = Command::Sheet(match change {
            Some(change) => SheetCommand::SetFormat {
                sheet,
                ranges,
                change,
            },
            None => SheetCommand::ClearFormats { sheet, ranges },
        });
        self.staged
            .execute(vec![command.clone()])
            .map_err(|error| HostError::new(1004, error.to_string()))?;
        self.commands.push(command);
        self.writes += count as usize;
        Ok(())
    }
}
