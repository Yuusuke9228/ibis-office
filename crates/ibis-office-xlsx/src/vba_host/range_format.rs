// SPDX-License-Identifier: AGPL-3.0-only

use std::collections::BTreeMap;

use ibis_doc_model::{
    CellStyle, CellUnderline, Command, Rgb, SheetCommand, StyleChange, ThemeColor,
    sheet::ranges_from_cells,
};
use ibis_vba::{HostError, ObjectHandle, Value};

use super::{
    APPLICATION_OBJECT, MAX_CELL_WRITES, MAX_RANGE_INSPECT_CELLS, MAX_RANGE_OBJECTS, RangeObject,
    WorksheetHost, address_flag, range_cells, range_count, range_geometry_argument,
};

const FONT_BASE: u64 = 1 << 57;
const INTERIOR_BASE: u64 = 1 << 56;
pub(super) const XL_COLOR_INDEX_NONE: i32 = -4142;
const TINT_SCALE: f64 = 1_000_000.;
pub(super) const XL_THEME_COLORS: [(&str, u8, u8); 10] = [
    ("xlthemecolordark1", 1, 1),
    ("xlthemecolorlight1", 2, 0),
    ("xlthemecolordark2", 3, 3),
    ("xlthemecolorlight2", 4, 2),
    ("xlthemecoloraccent1", 5, 4),
    ("xlthemecoloraccent2", 6, 5),
    ("xlthemecoloraccent3", 7, 6),
    ("xlthemecoloraccent4", 8, 7),
    ("xlthemecoloraccent5", 9, 8),
    ("xlthemecoloraccent6", 10, 9),
];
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

    fn theme(self, style: &CellStyle) -> Option<ThemeColor> {
        match self {
            Self::Font => style.color_theme,
            Self::Interior => style.fill_theme,
        }
    }
}

enum ThemeEdit {
    Color(u8),
    Tint(i32),
}

fn format_number(value: &Value) -> Result<f64, HostError> {
    value
        .worksheet_number()
        .or_else(|| match value {
            Value::Text(text) => text.trim().parse().ok(),
            _ => None,
        })
        .ok_or_else(|| HostError::new(13, "The format requires a numeric value"))
}

pub(super) fn color_long(color: Rgb) -> Value {
    let [_, red, green, blue] = color.0.to_be_bytes();
    Value::Long(i32::from_le_bytes([red, green, blue, 0]))
}

pub(super) fn from_color_long(value: &Value) -> Result<Rgb, HostError> {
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
        (_, "themecolor") => kind
            .theme(style)
            .and_then(|theme| XL_THEME_COLORS.iter().find(|entry| entry.2 == theme.index))
            .map_or(Value::Null, |entry| Value::Long(i32::from(entry.1))),
        (_, "tintandshade") => Value::Double(
            kind.theme(style)
                .map_or(0., |theme| f64::from(theme.tint) / TINT_SCALE),
        ),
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
        } else if name == "themecolor" && first == Some(Value::Null) {
            return Err(HostError::new(
                1004,
                "The range has no readable theme color",
            ));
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
        let range = self.range(handle)?;
        if name == "themecolor" {
            let number = range_geometry_argument(Some(&value))?;
            let index = XL_THEME_COLORS
                .iter()
                .find(|entry| number == Some(i64::from(entry.1)))
                .ok_or_else(|| HostError::new(1004, "Unsupported theme color"))?
                .2;
            return self.apply_theme(&range, kind, ThemeEdit::Color(index));
        }
        if name == "tintandshade" {
            let amount = format_number(&value)?;
            if !(-1.0..=1.0).contains(&amount) {
                return Err(HostError::new(
                    1004,
                    "TintAndShade must be between -1 and 1",
                ));
            }
            return self.apply_theme(
                &range,
                kind,
                ThemeEdit::Tint((amount * TINT_SCALE).round() as i32),
            );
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
                let size = format_number(&value)?;
                if !(1.0..=409.0).contains(&size) {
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
        self.apply_range_format(&range, Some(change))
    }

    fn format_count(&self, range: &RangeObject) -> Result<usize, HostError> {
        let count = range.areas.iter().copied().map(range_count).sum::<u64>();
        self.check_format_count(range.worksheet, count)?;
        Ok(count as usize)
    }

    pub(super) fn check_format_count(
        &self,
        worksheet: ibis_doc_model::SlideId,
        count: u64,
    ) -> Result<(), HostError> {
        if count > (MAX_CELL_WRITES - self.writes) as u64 {
            return Err(HostError::new(28, "VBA cell write limit exceeded"));
        }
        let sheet = self.sheet(worksheet)?;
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
        Ok(())
    }

    fn apply_theme(
        &mut self,
        range: &RangeObject,
        kind: RangeFormat,
        edit: ThemeEdit,
    ) -> Result<(), HostError> {
        let count = self.format_count(range)?;
        let sheet = self.sheet(range.worksheet)?;
        let book = self.staged.presentation().workbook.as_deref();
        let palette = ibis_formats::workbook_theme_colors_from_slice(
            book.map_or(&[][..], |book| &book.theme_colors),
        );
        let default = book.and_then(|book| book.default_style.as_ref());
        let mut groups = BTreeMap::<_, Vec<_>>::new();
        for (row, col) in range_cells(&range.areas) {
            let prior = sheet
                .cell(row, col)
                .and_then(|cell| sheet.styles.get(cell.style as usize))
                .or(default)
                .and_then(|style| kind.theme(style));
            let (index, tint) = match edit {
                ThemeEdit::Color(index) => (index, prior.map_or(0, |theme| theme.tint)),
                ThemeEdit::Tint(tint) => (
                    prior
                        .ok_or_else(|| {
                            HostError::new(1004, "A theme color is required to set TintAndShade")
                        })?
                        .index,
                    tint,
                ),
            };
            groups.entry((index, tint)).or_default().push((row, col));
        }
        let commands = groups
            .into_iter()
            .map(|((index, tint), cells)| {
                let base = palette
                    .get(usize::from(index))
                    .ok_or_else(|| HostError::new(1004, "Unsupported theme color"))?;
                let rgb = ibis_formats::tinted(*base, tint);
                let theme = ThemeColor { index, tint };
                let change = match kind {
                    RangeFormat::Font => StyleChange::ColorTheme(rgb, theme),
                    RangeFormat::Interior => StyleChange::FillTheme(rgb, theme),
                };
                Ok(Command::Sheet(SheetCommand::SetFormat {
                    sheet: range.worksheet,
                    ranges: ranges_from_cells(cells),
                    change,
                }))
            })
            .collect::<Result<Vec<_>, HostError>>()?;
        self.write_formats(commands, count)
    }

    pub(super) fn apply_range_format(
        &mut self,
        range: &RangeObject,
        change: Option<StyleChange>,
    ) -> Result<(), HostError> {
        let count = self.format_count(range)?;
        let ranges = range.areas.to_vec();
        let sheet = range.worksheet;
        let commands = match change {
            Some(change) => vec![Command::Sheet(SheetCommand::SetFormat {
                sheet,
                ranges,
                change,
            })],
            None => self.clear_format_commands(sheet, &ranges)?,
        };
        self.write_formats(commands, count)
    }

    pub(super) fn clear_format_commands(
        &self,
        sheet: ibis_doc_model::SlideId,
        ranges: &[ibis_doc_model::CellRange],
    ) -> Result<Vec<Command>, HostError> {
        let worksheet = self.sheet(sheet)?;
        let mut commands = vec![Command::Sheet(SheetCommand::ClearFormats {
            sheet,
            ranges: ranges.to_vec(),
        })];
        let mut remaining_checks = super::MAX_RANGE_COMBINATION_CHECKS;
        let mut intersects_rule = false;
        for source in worksheet.conditional.iter().flat_map(|group| &group.ranges) {
            remaining_checks = remaining_checks.checked_sub(ranges.len()).ok_or_else(|| {
                HostError::new(28, "Conditional format inspection limit exceeded")
            })?;
            intersects_rule |= ranges
                .iter()
                .any(|target| source.intersection(*target).is_some());
        }
        if intersects_rule {
            commands.push(Command::Sheet(SheetCommand::ClearConditionalInRanges {
                sheet,
                ranges: ranges.to_vec(),
            }));
        }
        Ok(commands)
    }

    pub(super) fn write_formats(
        &mut self,
        commands: Vec<Command>,
        count: usize,
    ) -> Result<(), HostError> {
        self.staged
            .execute(commands.clone())
            .map_err(|error| HostError::new(1004, error.to_string()))?;
        self.commands.extend(commands);
        self.writes += count;
        Ok(())
    }
}
