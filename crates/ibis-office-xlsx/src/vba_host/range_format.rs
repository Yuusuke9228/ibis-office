// SPDX-License-Identifier: AGPL-3.0-only

use std::collections::BTreeMap;

use ibis_doc_model::{
    CellAlign, CellRange, CellStyle, CellUnderline, CellVerticalAlign, Command, Rgb, SheetCommand,
    SlideId, StyleChange, ThemeColor, sheet::ranges_from_cells,
};
use ibis_vba::{HostError, ObjectHandle, Value};

use super::{
    APPLICATION_OBJECT, MAX_CELL_WRITES, MAX_RANGE_INSPECT_CELLS, MAX_RANGE_OBJECTS,
    MAX_SPARSE_RANGE_INSPECT_CELLS, RangeObject, WorksheetHost, address_flag, range_cells,
    range_count, range_geometry_argument,
};

const FONT_BASE: u64 = 1 << 57;
const INTERIOR_BASE: u64 = 1 << 56;
const DISPLAY_OFFSET: u64 = MAX_RANGE_OBJECTS as u64;
const DISPLAY_OBJECT_BASE: u64 = FONT_BASE + 2 * DISPLAY_OFFSET;

pub(super) fn effective_format(sheet: &ibis_doc_model::Sheet) -> Result<Option<(ibis_doc_model::Sheet, crate::conditional::Overlay)>, HostError> {
    let mut remaining = MAX_RANGE_INSPECT_CELLS;
    let grid = CellRange {
        first_row: 0,
        first_column: 0,
        last_row: sheet.rows.len().saturating_sub(1) as u32,
        last_column: sheet.columns.len().saturating_sub(1) as u32,
    };
    for format in sheet.conditional.iter().chain(&sheet.conditional_x14) {
        let work = format.ranges.iter()
            .filter_map(|area| area.intersection(grid))
            .map(range_count)
            .sum::<u64>()
            .saturating_mul(format.rules.len() as u64);
        remaining = remaining.checked_sub(work)
            .ok_or_else(|| HostError::new(28, "VBA display format inspection limit exceeded"))?;
    }
    Ok(crate::conditional::apply(sheet))
}

pub(super) fn read_display_property(
    base: &ibis_doc_model::Sheet,
    workbook: Option<&ibis_doc_model::Workbook>,
    areas: &[CellRange],
    name: &str,
) -> Result<Option<Value>, HostError> {
    let style_property = RangeStyleProperty::from_member(name);
    if style_property.is_none() && !matches!(name, "numberformat" | "formulahidden" | "locked" | "mergecells") {
        return Ok(None);
    }
    if areas.iter().copied().map(range_count).sum::<u64>() > MAX_RANGE_INSPECT_CELLS {
        return Err(HostError::new(28, "VBA display format inspection limit exceeded"));
    }
    let display = effective_format(base)?;
    let sheet = display.as_ref().map_or(base, |(sheet, _)| sheet);
    let builtin = CellStyle::default();
    let default = workbook.and_then(|book| book.default_style.as_ref()).unwrap_or(&builtin);
    let mut values = range_cells(areas).map(|(row, column)| {
        let style = sheet.cell(row, column).and_then(|cell| sheet.styles.get(cell.style as usize)).unwrap_or(default);
        match (name, &style_property) {
            ("numberformat", _) => Value::Text(style.number_format.clone()),
            ("formulahidden", _) => Value::Boolean(style.formula_hidden),
            ("locked", _) => Value::Boolean(!style.unlocked),
            ("mergecells", _) => Value::Boolean(sheet.merge_at(row, column).is_some()),
            (_, Some(property)) => property.value(style),
            _ => unreachable!(),
        }
    });
    let first = values.next();
    Ok(if values.any(|next| first.as_ref() != Some(&next)) { Some(Value::Null) } else { first })
}

pub(super) fn display_format_object(range: ObjectHandle) -> Value {
    Value::Object(ObjectHandle(DISPLAY_OBJECT_BASE + range.0))
}

pub(super) fn display_format_range(object: ObjectHandle) -> Option<ObjectHandle> {
    let offset = object.0.checked_sub(DISPLAY_OBJECT_BASE)?;
    (offset < DISPLAY_OFFSET).then_some(ObjectHandle(offset))
}

pub(super) const XL_COLOR_INDEX_NONE: i32 = -4142;
const HORIZONTAL_ALIGNMENT: [(&str, i32, CellAlign); 8] = [
    ("general", 1, CellAlign::General),
    ("left", -4131, CellAlign::Left),
    ("center", -4108, CellAlign::Center),
    ("right", -4152, CellAlign::Right),
    ("fill", 5, CellAlign::Fill),
    ("justify", -4130, CellAlign::Justify),
    ("centeracrossselection", 7, CellAlign::CenterAcross),
    ("distributed", -4117, CellAlign::Distributed),
];
const VERTICAL_ALIGNMENT: [(&str, i32, CellVerticalAlign); 5] = [
    ("top", -4160, CellVerticalAlign::Top),
    ("center", -4108, CellVerticalAlign::Center),
    ("bottom", -4107, CellVerticalAlign::Bottom),
    ("justify", -4130, CellVerticalAlign::Justify),
    ("distributed", -4117, CellVerticalAlign::Distributed),
];
const TEXT_ORIENTATIONS: [(&str, i32, u8); 4] = [
    ("horizontal", -4128, 0),
    ("upward", -4171, 90),
    ("downward", -4170, 180),
    ("vertical", VERTICAL_TEXT, 255),
];
const VERTICAL_TEXT: i32 = -4166;

pub(super) fn format_constant(name: &str) -> Option<i32> {
    let horizontal = |name| {
        HORIZONTAL_ALIGNMENT
            .iter()
            .find_map(|&(member, code, _)| (member == name).then_some(code))
    };
    let vertical = |name| {
        VERTICAL_ALIGNMENT
            .iter()
            .find_map(|&(member, code, _)| (member == name).then_some(code))
    };
    if let Some(member) = name.strip_prefix("xlhalign") {
        horizontal(member)
    } else if let Some(member) = name.strip_prefix("xlvalign") {
        vertical(member)
    } else {
        let member = name.strip_prefix("xl")?;
        horizontal(member).or_else(|| vertical(member)).or_else(|| {
            TEXT_ORIENTATIONS
                .iter()
                .find_map(|&(name, code, _)| (member == name).then_some(code))
        })
    }
}

pub(super) enum RangeAlignment {
    Horizontal,
    Vertical,
}

impl RangeAlignment {
    pub(super) fn code(&self, style: &CellStyle) -> i32 {
        match self {
            Self::Horizontal => {
                HORIZONTAL_ALIGNMENT
                    .iter()
                    .find(|entry| entry.2 == style.align)
                    .unwrap()
                    .1
            }
            Self::Vertical => {
                VERTICAL_ALIGNMENT
                    .iter()
                    .find(|entry| entry.2 == style.vertical)
                    .unwrap()
                    .1
            }
        }
    }

    pub(super) fn change(&self, value: &Value) -> Result<StyleChange, HostError> {
        let code = range_geometry_argument(Some(value))?;
        match self {
            Self::Horizontal => HORIZONTAL_ALIGNMENT
                .iter()
                .find(|entry| Some(i64::from(entry.1)) == code)
                .map(|entry| StyleChange::HorizontalAlignment(entry.2)),
            Self::Vertical => VERTICAL_ALIGNMENT
                .iter()
                .find(|entry| Some(i64::from(entry.1)) == code)
                .map(|entry| StyleChange::VerticalAlignment(entry.2)),
        }
        .ok_or_else(|| HostError::new(1004, "Invalid range alignment"))
    }
}

pub(super) enum RangeStyleProperty {
    Alignment(RangeAlignment),
    WrapText,
    ShrinkToFit,
    IndentLevel,
    Orientation,
}

impl RangeStyleProperty {
    pub(super) fn from_member(name: &str) -> Option<Self> {
        Some(match name {
            "horizontalalignment" => Self::Alignment(RangeAlignment::Horizontal),
            "verticalalignment" => Self::Alignment(RangeAlignment::Vertical),
            "wraptext" => Self::WrapText,
            "shrinktofit" => Self::ShrinkToFit,
            "indentlevel" => Self::IndentLevel,
            "orientation" => Self::Orientation,
            _ => return None,
        })
    }

    fn value(&self, style: &CellStyle) -> Value {
        match self {
            Self::Alignment(alignment) => Value::Long(alignment.code(style)),
            Self::WrapText => Value::Boolean(style.wrap),
            Self::ShrinkToFit => Value::Boolean(style.shrink),
            Self::IndentLevel => Value::Long(style.indent as i32),
            Self::Orientation => Value::Long(match style.rotation {
                0..=90 => i32::from(style.rotation),
                91..=180 => 90 - i32::from(style.rotation),
                255 => VERTICAL_TEXT,
                _ => 0,
            }),
        }
    }

    pub(super) fn change(&self, value: &Value) -> Result<StyleChange, HostError> {
        match self {
            Self::Alignment(alignment) => alignment.change(value),
            Self::WrapText => address_flag(Some(value), false).map(StyleChange::WrapText),
            Self::ShrinkToFit => address_flag(Some(value), false).map(StyleChange::ShrinkToFit),
            Self::IndentLevel => match range_geometry_argument(Some(value))? {
                Some(level @ 0..=15) => Ok(StyleChange::IndentLevel(level as u32)),
                _ => Err(HostError::new(
                    1004,
                    "Range.IndentLevel requires a value from 0 to 15",
                )),
            },
            Self::Orientation => match range_geometry_argument(Some(value))? {
                Some(degrees @ 0..=90) => Ok(StyleChange::Rotation(degrees as u8)),
                Some(degrees @ -90..=-1) => Ok(StyleChange::Rotation((90 - degrees) as u8)),
                Some(code) => TEXT_ORIENTATIONS
                    .iter()
                    .find(|entry| i64::from(entry.1) == code)
                    .map(|entry| StyleChange::Rotation(entry.2))
                    .ok_or_else(|| HostError::new(1004, "Invalid Range.Orientation")),
                None => Err(HostError::new(1004, "Invalid Range.Orientation")),
            },
        }
    }
}
const TINT_SCALE: f64 = 1_000_000.;
pub(super) const XL_THEME_COLORS: [(&str, u8, u8); 12] = [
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
    ("xlthemecolorhyperlink", 11, 10),
    ("xlthemecolorfollowedhyperlink", 12, 11),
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

#[derive(Clone, Copy, PartialEq, Eq)]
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

    pub(super) fn display_object(self, range: ObjectHandle) -> Value {
        Value::Object(ObjectHandle(self.base() + DISPLAY_OFFSET + range.0))
    }

    pub(super) fn from_object(object: ObjectHandle) -> Option<(Self, ObjectHandle, bool)> {
        let kind = if object.0 >= FONT_BASE { Self::Font } else { Self::Interior };
        let offset = object.0.checked_sub(kind.base())?;
        (offset < 2 * DISPLAY_OFFSET).then_some((
            kind, ObjectHandle(offset % DISPLAY_OFFSET), offset >= DISPLAY_OFFSET,
        ))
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

pub(super) fn format_number(value: &Value) -> Result<f64, HostError> {
    value
        .worksheet_number()
        .or_else(|| match value {
            Value::Text(text) => text.trim().parse().ok(),
            _ => None,
        })
        .ok_or_else(|| HostError::new(13, "The format requires a numeric value"))
}

pub(super) fn font_size(value: &Value) -> Result<u32, HostError> {
    let size = format_number(value)?;
    if !(1.0..=409.0).contains(&size) {
        return Err(HostError::new(1004, "Font size is outside the supported range"));
    }
    Ok((size * 100.).round() as u32)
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

pub(super) fn read_range_style(
    sheet: &ibis_doc_model::Sheet,
    areas: &[CellRange],
    default: &CellStyle,
    property: RangeStyleProperty,
) -> Result<Value, HostError> {
    let default_value = property.value(default);
    let mut common = None;
    let mut remaining = MAX_SPARSE_RANGE_INSPECT_CELLS;
    for &area in areas {
        let cells = sheet.cells_in_rows(area.first_row, area.last_row);
        remaining = remaining
            .checked_sub(cells.len())
            .ok_or_else(|| HostError::new(28, "VBA format inspection limit exceeded"))?;
        let mut stored = 0;
        for cell in cells
            .iter()
            .filter(|cell| (area.first_column..=area.last_column).contains(&cell.column))
        {
            let value =
                property.value(sheet.styles.get(cell.style as usize).unwrap_or(default));
            if common.as_ref().is_some_and(|prior| *prior != value) {
                return Ok(Value::Null);
            }
            common = Some(value);
            stored += 1;
        }
        if stored < range_count(area) {
            if common.as_ref().is_some_and(|prior| *prior != default_value) {
                return Ok(Value::Null);
            }
            common = Some(default_value.clone());
        }
    }
    Ok(common.unwrap_or(default_value))
}

pub(super) fn read_range_format(
    sheet: &ibis_doc_model::Sheet,
    workbook: Option<&ibis_doc_model::Workbook>,
    areas: &[CellRange],
    kind: RangeFormat,
    name: &str,
) -> Result<Option<Value>, HostError> {
    if areas.iter().copied().map(range_count).sum::<u64>() > MAX_RANGE_INSPECT_CELLS {
        return Err(HostError::new(28, "VBA range inspection limit exceeded"));
    }
    let builtin = CellStyle::default();
    let default = workbook.and_then(|book| book.default_style.as_ref()).unwrap_or(&builtin);
    let default_font = default
        .font
        .as_deref()
        .or_else(|| sheet.styles.first().and_then(|style| style.font.as_deref()))
        .unwrap_or("游ゴシック");
    let mut values = range_cells(areas).map(|(row, column)| {
        let style = sheet
            .cell(row, column)
            .and_then(|cell| sheet.styles.get(cell.style as usize))
            .unwrap_or(default);
        if matches!(kind, RangeFormat::Font) && name == "colorindex" {
            let index = match style.font_color_index {
                Some(64) => -4105,
                Some(index @ 8..=63) => i32::from(index) - 7,
                _ => workbook?.nearest_legacy_color(style.color)? as i32,
            };
            return Some(Value::Long(index));
        }
        if matches!(kind, RangeFormat::Interior) && name == "colorindex" {
            let index = match (style.fill_index, style.fill) {
                (Some(65), _) => -4105,
                (Some(index @ 8..=63), _) => i32::from(index) - 7,
                (_, None) => XL_COLOR_INDEX_NONE,
                (_, Some(color)) => {
                    let book = workbook?;
                    book.nearest_legacy_color(color)? as i32
                }
            };
            return Some(Value::Long(index));
        }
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

impl WorksheetHost<'_> {
    pub(super) fn range_style_property(
        &self,
        worksheet: SlideId,
        areas: &[CellRange],
        property: RangeStyleProperty,
    ) -> Result<Value, HostError> {
        let sheet = self.sheet(worksheet)?;
        let fallback = CellStyle::default();
        let default = self
            .staged
            .presentation()
            .workbook
            .as_ref()
            .and_then(|book| book.default_style.as_ref())
            .unwrap_or(&fallback);
        read_range_style(sheet, areas, default, property)
    }

    pub(super) fn set_range_style_property(
        &mut self,
        range: &RangeObject,
        property: RangeStyleProperty,
        value: &Value,
    ) -> Result<(), HostError> {
        self.apply_range_format(range, Some(property.change(value)?))
    }

    pub(super) fn insert_range_indent(
        &mut self,
        range: &RangeObject,
        arguments: &[Value],
    ) -> Result<(), HostError> {
        let (commands, count) = self.indent_commands(
            self.staged.presentation(), self.sheet(range.worksheet)?, range, arguments,
        )?;
        if commands.is_empty() { return Ok(()); }
        self.write_formats(commands, count)
    }

    pub(super) fn indent_commands(
        &self,
        model: &ibis_doc_model::Presentation,
        sheet: &ibis_doc_model::Sheet,
        range: &RangeObject,
        arguments: &[Value],
    ) -> Result<(Vec<Command>, usize), HostError> {
        let value = match arguments {
            [] | [Value::Missing] => return Err(HostError::new(449, "InsertAmount is required")),
            [value] => value,
            _ => return Err(HostError::new(450, "Range.InsertIndent takes one argument")),
        };
        let amount = range_geometry_argument(Some(value))?
            .ok_or_else(|| HostError::new(449, "InsertAmount is required"))?;
        let count = range.areas.iter().copied().map(range_count).sum::<u64>();
        if count > (MAX_CELL_WRITES - self.writes) as u64 {
            return Err(HostError::new(28, "VBA cell write limit exceeded"));
        }
        if sheet.protection.as_ref().is_some_and(|p| !p.allowed.format_cells) {
            return Err(HostError::new(1004, "Cell formatting is disabled on the protected worksheet"));
        }
        if amount == 0 {
            return Ok((Vec::new(), 0));
        }
        let default_indent = model.workbook.as_ref()
            .and_then(|book| book.default_style.as_ref()).map_or(0, |style| style.indent);
        let mut groups: BTreeMap<u32, Vec<_>> = BTreeMap::new();
        for (row, column) in range_cells(&range.areas) {
            let indent = sheet.cell(row, column).and_then(|cell| sheet.styles.get(cell.style as usize))
                .map_or(default_indent, |style| style.indent);
            let result = i64::from(indent).checked_add(amount)
                .filter(|value| (0..=15).contains(value))
                .ok_or_else(|| HostError::new(1004, "Range.InsertIndent would exceed the range 0 to 15"))?;
            groups.entry(result as u32).or_default().push((row, column));
        }
        let commands = groups.into_iter().map(|(level, cells)| {
            Command::Sheet(SheetCommand::SetFormat {
                sheet: range.worksheet,
                ranges: ranges_from_cells(cells),
                change: StyleChange::IndentLevel(level),
            })
        }).collect();
        Ok((commands, count as usize))
    }

    pub(super) fn display_format_member(
        &self,
        handle: ObjectHandle,
        name: &str,
        args: &[Value],
    ) -> Result<Option<Value>, HostError> {
        let range = self.range(handle)?;
        if name == "borders" {
            return super::Borders::display(handle).indexed(args).map(Some);
        }
        if !args.is_empty() {
            return Err(HostError::new(450, "DisplayFormat properties take no arguments"));
        }
        let found = match name {
            "parent" => Some(Value::Object(handle)),
            "application" => Some(Value::Object(APPLICATION_OBJECT)),
            "creator" => Some(Value::Long(super::XL_CREATOR_CODE)),
            "font" => Some(RangeFormat::Font.display_object(handle)),
            "interior" => Some(RangeFormat::Interior.display_object(handle)),
            _ => None,
        };
        if found.is_some() {
            return Ok(found);
        }
        read_display_property(
            self.sheet(range.worksheet)?, self.staged.presentation().workbook.as_deref(),
            &range.areas, name,
        )
    }

    pub(super) fn range_format_member(
        &self,
        kind: RangeFormat,
        handle: ObjectHandle,
        name: &str,
        display: bool,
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
            "parent" if display => return Ok(Some(display_format_object(handle))),
            "parent" => return Ok(Some(Value::Object(handle))),
            "application" => return Ok(Some(Value::Object(APPLICATION_OBJECT))),
            _ => {}
        }
        if range.areas.iter().copied().map(range_count).sum::<u64>() > MAX_RANGE_INSPECT_CELLS {
            return Err(HostError::new(28, "VBA range inspection limit exceeded"));
        }
        let base = self.sheet(range.worksheet)?;
        let applied = if display { effective_format(base)? } else { None };
        let sheet = applied.as_ref().map_or(base, |(sheet, _)| sheet);
        read_range_format(sheet, self.staged.presentation().workbook.as_deref(), &range.areas, kind, name)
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
        let count = self.format_count(&range)?;
        let commands = Self::format_member_commands(
            self.staged.presentation(), self.sheet(range.worksheet)?, &range, kind, name, value,
        )?;
        if commands.is_empty() {
            return Ok(());
        }
        self.write_formats(commands, count)
    }

    pub(super) fn format_member_commands(
        model: &ibis_doc_model::Presentation,
        sheet: &ibis_doc_model::Sheet,
        range: &RangeObject,
        kind: RangeFormat,
        name: &str,
        value: Value,
    ) -> Result<Vec<Command>, HostError> {
        let palette_color = |index| {
            model.workbook.as_ref().and_then(|book| book.legacy_color(index))
                .ok_or_else(|| HostError::new(1004, "Workbook palette index is unavailable"))
        };
        if name == "themecolor" {
            let number = range_geometry_argument(Some(&value))?;
            let index = XL_THEME_COLORS
                .iter()
                .find(|entry| number == Some(i64::from(entry.1)))
                .ok_or_else(|| HostError::new(1004, "Unsupported theme color"))?
                .2;
            return Self::theme_commands(model, sheet, range, kind, ThemeEdit::Color(index));
        }
        if name == "tintandshade" {
            let amount = format_number(&value)?;
            if !(-1.0..=1.0).contains(&amount) {
                return Err(HostError::new(
                    1004,
                    "TintAndShade must be between -1 and 1",
                ));
            }
            return Self::theme_commands(
                model, sheet, range,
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
            (RangeFormat::Font, "size") => StyleChange::FontSize(font_size(&value)?),
            (RangeFormat::Font, "bold") => StyleChange::Bold(address_flag(Some(&value), false)?),
            (RangeFormat::Font, "italic") => {
                StyleChange::Italic(address_flag(Some(&value), false)?)
            }
            (RangeFormat::Font, "strikethrough") => {
                StyleChange::Strikethrough(address_flag(Some(&value), false)?)
            }
            (RangeFormat::Font, "color") => StyleChange::Color(from_color_long(&value)?),
            (RangeFormat::Font, "colorindex") => match range_geometry_argument(Some(&value))? {
                Some(-4142 | -1) => return Ok(Vec::new()),
                Some(-4105 | 0) => StyleChange::ColorIndexed(Rgb::BLACK, 64),
                Some(index @ 1..=56) => StyleChange::ColorIndexed(
                    palette_color(index as usize)?, index as u8 + 7,
                ),
                _ => return Err(HostError::new(9, "Color index is outside the workbook palette")),
            },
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
            (RangeFormat::Interior, "colorindex") => match range_geometry_argument(Some(&value))? {
                Some(-4142 | 0) => StyleChange::Fill(None),
                Some(-4105 | -1) => StyleChange::FillIndexed(Rgb(0xffffff), 65),
                Some(index @ 1..=56) => StyleChange::FillIndexed(
                    palette_color(index as usize)?, index as u8 + 7,
                ),
                _ => return Err(HostError::new(9, "Color index is outside the workbook palette")),
            },
            _ => {
                return Err(HostError::new(
                    438,
                    "Cell format property is unavailable for assignment",
                ));
            }
        };
        Ok(vec![Command::Sheet(SheetCommand::SetFormat {
            sheet: range.worksheet,
            ranges: range.areas.to_vec(),
            change,
        })])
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

    fn theme_commands(
        model: &ibis_doc_model::Presentation,
        sheet: &ibis_doc_model::Sheet,
        range: &RangeObject,
        kind: RangeFormat,
        edit: ThemeEdit,
    ) -> Result<Vec<Command>, HostError> {
        let book = model.workbook.as_deref();
        let palette = ibis_formats::workbook_theme_palette(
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
        Ok(commands)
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
        Self::clear_formats_for_sheet(self.sheet(sheet)?, sheet, ranges)
    }

    pub(super) fn clear_formats_for_sheet(
        worksheet: &ibis_doc_model::Sheet,
        sheet: SlideId,
        ranges: &[ibis_doc_model::CellRange],
    ) -> Result<Vec<Command>, HostError> {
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

#[cfg(test)]
mod tests {
    use ibis_doc_model::Document;
    use ibis_formats::{Kind, blank_file, open};

    use super::super::{WorkbookMacroError, run_workbook_macro};

    #[test]
    fn vba_range_insert_indent_offsets_each_cell_atomically_and_round_trips() {
        let opened = open(blank_file(Kind::Workbook).unwrap()).unwrap();
        let source = r#"
Sub IndentCells()
    Range("A1").IndentLevel = 2
    Range("B1").IndentLevel = 15
    Range("C1").IndentLevel = 4
    Range("A1,C1").InsertIndent InsertAmount:=2
    On Error Resume Next
    Range("A1:B1").InsertIndent 1
    Debug.Print Err.Number
    Err.Clear
    Range("A1").InsertIndent -5
    Debug.Print Err.Number
    On Error GoTo 0
    Range("C1").InsertIndent -6
    ReadIndent
End Sub
Sub ReadIndent()
    Debug.Print Range("A1").IndentLevel, Range("B1").IndentLevel, Range("C1").IndentLevel
End Sub
"#;
        let mut document = Document::new(opened.presentation);
        let sheet = document.presentation().slides[0].id;
        let result = run_workbook_macro(&mut document, sheet, source, "IndentCells", &[]).unwrap();
        assert_eq!(result.immediate_output, ["1004", "1004", "4	15	0"]);
        let bytes = opened.source.save(document.presentation(), Default::default()).unwrap();
        assert_eq!(document.undo_len(), 1);
        assert!(document.undo());
        let result = run_workbook_macro(&mut document, sheet, source, "ReadIndent", &[]).unwrap();
        assert_eq!(result.immediate_output, ["0	0	0"]);
        let mut reopened = Document::new(open(bytes).unwrap().presentation);
        let sheet = reopened.presentation().slides[0].id;
        let result = run_workbook_macro(&mut reopened, sheet, source, "ReadIndent", &[]).unwrap();
        assert_eq!(result.immediate_output, ["4	15	0"]);
    }

    #[test]
    fn vba_display_format_reads_live_conditional_styles_and_rejects_assignment() {
        use ibis_doc_model::{CellRange, CfKind, CfRule, CfStyle, Command, ConditionalFormat, Document, Rgb, SheetCommand};
        let mut document = Document::new(ibis_formats::blank(ibis_formats::Kind::Workbook));
        let sheet = document.presentation().slides[0].id;
        document.execute(vec![Command::Sheet(SheetCommand::AddConditional {
            sheet,
            format: ConditionalFormat {
                source_index: None,
                ranges: vec![CellRange { first_row: 0, last_row: 1, first_column: 0, last_column: 0 }],
                rules: vec![CfRule {
                    priority: 1,
                    kind: CfKind::Expression("A1=5".into()),
                    stop: false,
                    style: Some(CfStyle { bold: Some(true), fill: Some(Rgb(0xff0000)), ..Default::default() }),
                }],
            },
        })]).unwrap();
        let source = r#"
Sub Probe()
    Dim df As DisplayFormat
    Set df = Range("A1").DisplayFormat
    Range("A1").Value2 = 5
    Debug.Print df.Font.Bold, df.Interior.Color, Range("A1").Font.Bold
    Debug.Print IsNull(Range("A1:A2").DisplayFormat.Font.Bold)
    Range("A1").Value2 = 0
    Debug.Print df.Font.Bold
    On Error Resume Next
    df.Font.Bold = True
    Debug.Print Err.Number, Range("A1").Font.Bold
End Sub
"#;
        let result = super::super::run_workbook_macro(&mut document, sheet, source, "Probe", &[]).unwrap();
        assert_eq!(result.immediate_output, ["True\t255\tFalse", "True", "False", "438\tFalse"]);
    }

    #[test]
    fn vba_indexed_font_roundtrips_duplicate_slots_automatic_and_rgb() {
        let opened = open(blank_file(Kind::Workbook).unwrap()).unwrap();
        let mut doc = Document::new(opened.presentation);
        let sheet = doc.presentation().slides[0].id;
        let source = r#"Sub Paint()
    Range("A1").Font.ColorIndex = 32
    Range("A2").Font.ColorIndex = 5
    Range("A3").Font.ColorIndex = 0
    Range("A4").Font.ColorIndex = 32
    Range("A4").Font.Color = RGB(255,0,0)
End Sub
Sub ReadFont()
    Debug.Print Range("A1").Font.ColorIndex, Range("A2").Font.ColorIndex, Range("A3").Font.ColorIndex, Range("A4").Font.ColorIndex
End Sub"#;
        run_workbook_macro(&mut doc, sheet, source, "Paint", &[]).unwrap();
        let bytes = opened.source.save(doc.presentation(), Default::default()).unwrap();
        let mut reloaded = Document::new(open(bytes).unwrap().presentation);
        let sheet = reloaded.presentation().slides[0].id;
        let result = run_workbook_macro(&mut reloaded, sheet, source, "ReadFont", &[]).unwrap();
        assert_eq!(result.immediate_output, ["32\t5\t-4105\t3"]);
    }

    #[test]
    fn vba_indexed_fill_roundtrips_duplicate_slots_and_automatic() {
        let opened = open(blank_file(Kind::Workbook).unwrap()).unwrap();
        let mut doc = Document::new(opened.presentation);
        let sheet = doc.presentation().slides[0].id;
        let source = r#"Sub Paint()
    Range("A1").Interior.ColorIndex = 32
    Range("A2").Interior.ColorIndex = -4105
    Range("A3").Interior.ColorIndex = 5
End Sub
Sub ReadFill()
    Debug.Print Range("A1").Interior.ColorIndex, Range("A2").Interior.ColorIndex, Range("A3").Interior.ColorIndex
End Sub"#;
        run_workbook_macro(&mut doc, sheet, source, "Paint", &[]).unwrap();
        let bytes = opened.source.save(doc.presentation(), Default::default()).unwrap();
        let mut reloaded = Document::new(open(bytes).unwrap().presentation);
        let sheet = reloaded.presentation().slides[0].id;
        let result = run_workbook_macro(&mut reloaded, sheet, source, "ReadFill", &[]).unwrap();
        assert_eq!(result.immediate_output, ["32\t-4105\t5"]);
    }

    #[test]
    fn vba_range_text_style_settings_preserve_values_mixed_ranges_and_xlsx_roundtrip() {
        let opened = open(blank_file(Kind::Workbook).unwrap()).unwrap();
        let mut document = Document::new(opened.presentation);
        let sheet = document.presentation().slides[0].id;
        let source = r##"
Sub ConfigureText()
    Dim orient As Excel.XlOrientation
    Columns("A").ColumnWidth = 2
    Range("A1").Value2 = 123456.78
    Range("A1").NumberFormat = "0.00"
    Debug.Print InStr(Range("A1").Text, "#") > 0
    Range("A1").ShrinkToFit = True
    Range("A1").Orientation = -45
    orient = xlVertical
    Range("B1").Orientation = orient
    Range("A2,A4").IndentLevel = 15
    Range("A2,A4").WrapText = True
    Range("C4").Orientation = xlUpward
    Range("D4").Orientation = xlDownward
    Range("E4").Orientation = xlHorizontal
    Call ReadText
End Sub
Sub ReadText()
    Debug.Print Range("A1").ShrinkToFit, Range("A1").Text, Range("A1").Value2
    Debug.Print Range("A1").Orientation, Range("B1").Orientation, IsNull(Range("A1:B1").Orientation)
    Debug.Print Range("A2,A4").IndentLevel, IsNull(Range("A2:A4").IndentLevel), IsNull(Range("A1:B1").ShrinkToFit)
    Debug.Print Range("C4").Orientation, Range("D4").Orientation, Range("E4").Orientation
    Debug.Print Range("A2,A4").WrapText, IsNull(Range("A2:A4").WrapText), Range("A3").WrapText
End Sub
"##;
        let expected = [
            "True\t123456.78\t123456.78",
            "-45\t-4166\tTrue",
            "15\tTrue\tTrue",
            "90\t-90\t0",
            "True\tTrue\tFalse",
        ];
        let result =
            run_workbook_macro(&mut document, sheet, source, "ConfigureText", &[]).unwrap();
        assert_eq!(result.immediate_output[0], "True");
        assert_eq!(result.immediate_output[1..], expected);
        assert_eq!(document.undo_len(), 1);
        assert!(document.undo());
        let result = run_workbook_macro(&mut document, sheet, source, "ReadText", &[]).unwrap();
        assert_eq!(
            result.immediate_output[1..],
            [
                "0\t0\tFalse",
                "0\tFalse\tFalse",
                "0\t0\t0",
                "False\tFalse\tFalse"
            ]
        );
        assert!(document.redo());

        let bytes = opened
            .source
            .save(document.presentation(), Default::default())
            .unwrap();
        let mut reopened = Document::new(open(bytes).unwrap().presentation);
        let sheet = reopened.presentation().slides[0].id;
        let result = run_workbook_macro(&mut reopened, sheet, source, "ReadText", &[]).unwrap();
        assert_eq!(result.immediate_output, expected);
    }

    #[test]
    fn vba_range_text_style_settings_reject_out_of_range_and_protected_changes() {
        let opened = open(blank_file(Kind::Workbook).unwrap()).unwrap();
        let mut document = Document::new(opened.presentation);
        let sheet = document.presentation().slides[0].id;
        let source = r#"
Sub Seed()
    Range("B1").IndentLevel = 3
    Range("B1").Orientation = 45
    ActiveSheet.Protect
End Sub
Sub Check()
    On Error Resume Next
    With Range("B1")
        .ShrinkToFit = True
        Debug.Print Err.Number, .ShrinkToFit
        Err.Clear
        .WrapText = True
        Debug.Print Err.Number, .WrapText
    End With
    ActiveSheet.Unprotect
    Err.Clear
    With Range("B1")
        .IndentLevel = 16
        Debug.Print Err.Number, .IndentLevel
        Err.Clear
        .IndentLevel = -1
        Debug.Print Err.Number, .IndentLevel
        Err.Clear
        .Orientation = 91
        Debug.Print Err.Number, .Orientation
        Err.Clear
        .Orientation = -91
        Debug.Print Err.Number, .Orientation
        Err.Clear
        .ShrinkToFit = Null
        Debug.Print Err.Number, .ShrinkToFit
    End With
End Sub
"#;
        run_workbook_macro(&mut document, sheet, source, "Seed", &[]).unwrap();
        let result = run_workbook_macro(&mut document, sheet, source, "Check", &[]).unwrap();
        assert_eq!(
            result.immediate_output,
            [
                "1004\tFalse",
                "1004\tFalse",
                "1004\t3",
                "1004\t3",
                "1004\t45",
                "1004\t45",
                "94\tFalse"
            ]
        );
    }

    #[test]
    fn vba_range_alignment_supports_xl_enums_and_roundtrips_mixed_formats() {
        let opened = open(blank_file(Kind::Workbook).unwrap()).unwrap();
        let mut document = Document::new(opened.presentation);
        let sheet = document.presentation().slides[0].id;
        let source = r#"
Sub ConfigureAlignment()
    Dim h As Excel.XlHAlign, v As Excel.XlVAlign, preset As Variant
    Range("A1").Value2 = 1.25
    Range("A1").NumberFormat = "0.00"
    For Each preset In Array(xlHAlignGeneral, xlHAlignLeft, xlHAlignCenter, xlHAlignRight, xlHAlignFill, xlHAlignJustify, xlHAlignCenterAcrossSelection, xlHAlignDistributed)
        h = preset
        Range("A1").HorizontalAlignment = h
        If Range("A1").HorizontalAlignment <> h Then Err.Raise 5
    Next preset
    For Each preset In Array(xlVAlignTop, xlVAlignCenter, xlVAlignBottom, xlVAlignJustify, xlVAlignDistributed)
        v = preset
        Range("A1").VerticalAlignment = v
        If Range("A1").VerticalAlignment <> v Then Err.Raise 5
    Next preset
    With Range("B1:C2")
        .HorizontalAlignment = xlCenterAcrossSelection
        .VerticalAlignment = xlTop
    End With
    Range("C2").VerticalAlignment = xlBottom
    Range("A7,C7").HorizontalAlignment = xlRight
    Call ReadAlignment
End Sub
Sub ReadAlignment()
    Debug.Print Range("A1").HorizontalAlignment, Range("A1").VerticalAlignment, Range("A1").NumberFormat
    Debug.Print Range("B1:C2").HorizontalAlignment, IsNull(Range("B1:C2").VerticalAlignment)
    Debug.Print Range("A7,C7").HorizontalAlignment, IsNull(Range("A7:C7").HorizontalAlignment)
    Debug.Print IsNull(Range("A:A").HorizontalAlignment), Range("XFD:XFD").HorizontalAlignment, Range("XFD:XFD").VerticalAlignment
End Sub
"#;
        let expected = [
            "-4117\t-4117\t0.00",
            "7\tTrue",
            "-4152\tTrue",
            "True\t1\t-4108",
        ];
        let result =
            run_workbook_macro(&mut document, sheet, source, "ConfigureAlignment", &[]).unwrap();
        assert_eq!(result.immediate_output, expected);
        assert_eq!(document.undo_len(), 1);
        assert!(document.undo());
        let result =
            run_workbook_macro(&mut document, sheet, source, "ReadAlignment", &[]).unwrap();
        assert_eq!(
            result.immediate_output,
            [
                "1\t-4108\tGeneral",
                "1\tFalse",
                "1\tFalse",
                "False\t1\t-4108"
            ]
        );
        assert!(document.redo());
        let bytes = opened
            .source
            .save(document.presentation(), Default::default())
            .unwrap();
        let mut document = Document::new(open(bytes).unwrap().presentation);
        let sheet = document.presentation().slides[0].id;
        let result =
            run_workbook_macro(&mut document, sheet, source, "ReadAlignment", &[]).unwrap();
        assert_eq!(result.immediate_output, expected);
    }

    #[test]
    fn vba_range_alignment_validates_members_and_respects_protection_and_write_limits() {
        let opened = open(blank_file(Kind::Workbook).unwrap()).unwrap();
        let mut document = Document::new(opened.presentation);
        let sheet = document.presentation().slides[0].id;
        let source = r#"
Sub CheckProtection()
    ActiveSheet.Protect
    On Error Resume Next
    Range("A1").HorizontalAlignment = xlLeft
    Debug.Print Err.Number, Range("A1").HorizontalAlignment
    Err.Clear
    ActiveSheet.Unprotect
    ActiveSheet.Protect AllowFormattingCells:=True
    Range("A1").HorizontalAlignment = xlLeft
    Debug.Print Err.Number, Range("A1").HorizontalAlignment
    Err.Clear
    Range("A1").VerticalAlignment = xlLeft
    Debug.Print Err.Number, Range("A1").VerticalAlignment
    Err.Clear
    Range("A1").HorizontalAlignment = Null
    Debug.Print Err.Number, Range("A1").HorizontalAlignment
End Sub
Sub TooLarge()
    Range("A:A").HorizontalAlignment = xlRight
End Sub
"#;
        let result =
            run_workbook_macro(&mut document, sheet, source, "CheckProtection", &[]).unwrap();
        assert_eq!(
            result.immediate_output,
            ["1004\t1", "0\t-4131", "1004\t-4108", "94\t-4131"]
        );
        let error = run_workbook_macro(&mut document, sheet, source, "TooLarge", &[]).unwrap_err();
        assert!(matches!(error, WorkbookMacroError::Runtime(error) if error.number == 28));
        assert_eq!(document.undo_len(), 1);
    }
}
