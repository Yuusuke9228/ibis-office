// SPDX-License-Identifier: AGPL-3.0-only

use std::collections::{BTreeMap, BTreeSet};

use ibis_doc_model::{
    Border, BorderColor, BorderLine, CellRange, CellStyle, Command, Edge, Rgb, Sheet, SheetCommand,
    StyleChange, ThemeColor, sheet::ranges_from_cells,
};
use ibis_vba::{HostError, ObjectHandle, Value, VbaArray};

use super::{
    APPLICATION_OBJECT, MAX_COLUMN, MAX_RANGE_INSPECT_CELLS, MAX_RANGE_OBJECTS, MAX_ROW,
    RangeObject, WorksheetHost, range_cells, range_count,
    range_format::{XL_THEME_COLORS, color_long, format_number, from_color_long},
    range_geometry_argument,
};

const BASE: u64 = 1 << 55;
const SLOTS: u64 = 9;
const DISPLAY_OFFSET: u64 = MAX_RANGE_OBJECTS as u64 * SLOTS;
const NONE: i32 = -4142;
const AUTOMATIC: i32 = -4105;
const MEDIUM: i32 = -4138;
pub(super) const AROUND_PARAMETERS: &[&str] =
    &["linestyle", "weight", "colorindex", "color", "themecolor"];
const INDEX_NAMES: [&str; 8] = [
    "xldiagonaldown",
    "xldiagonalup",
    "xledgeleft",
    "xledgetop",
    "xledgebottom",
    "xledgeright",
    "xlinsidevertical",
    "xlinsidehorizontal",
];
const STYLE_NAMES: [(&str, i32); 12] = [
    ("xlcontinuous", 1),
    ("xldash", -4115),
    ("xldashdot", 4),
    ("xldashdotdot", 5),
    ("xldot", -4118),
    ("xldouble", -4119),
    ("xllinestylenone", NONE),
    ("xlslantdashdot", 13),
    ("xlhairline", 1),
    ("xlmedium", MEDIUM),
    ("xlthick", 4),
    ("xlthin", 2),
];

pub(super) fn constant(name: &str) -> Option<i32> {
    match name {
        "xlcolorindexautomatic" => return Some(AUTOMATIC),
        "xlcolorindexnone" | "xlnone" => return Some(NONE),
        _ => {}
    }
    INDEX_NAMES
        .iter()
        .position(|entry| *entry == name)
        .map(|index| index as i32 + 5)
        .or_else(|| {
            STYLE_NAMES
                .iter()
                .find(|entry| entry.0 == name)
                .map(|entry| entry.1)
        })
}

#[derive(Clone, Copy, PartialEq, Eq)]
pub(super) struct Borders {
    pub range: ObjectHandle,
    index: Option<i32>,
    pub display: bool,
}

impl Borders {
    pub(super) fn new(range: ObjectHandle) -> Self {
        Self {
            range,
            index: None,
            display: false,
        }
    }

    pub(super) fn display(range: ObjectHandle) -> Self {
        Self {
            display: true,
            ..Self::new(range)
        }
    }

    pub(super) fn from_object(object: ObjectHandle) -> Option<Self> {
        let absolute = object.0.checked_sub(BASE)?;
        let offset = absolute % DISPLAY_OFFSET;
        (absolute < 2 * DISPLAY_OFFSET).then_some(Self {
            range: ObjectHandle(offset / SLOTS),
            index: (offset % SLOTS != 0).then_some((offset % SLOTS) as i32 + 4),
            display: absolute >= DISPLAY_OFFSET,
        })
    }

    pub(super) fn name(self) -> &'static str {
        if self.index.is_some() {
            "Border"
        } else {
            "Borders"
        }
    }

    pub(super) fn is_collection(self) -> bool {
        self.index.is_none()
    }

    fn value(self) -> Value {
        let slot = self.index.map_or(0, |index| (index - 4) as u64);
        Value::Object(ObjectHandle(
            BASE + u64::from(self.display) * DISPLAY_OFFSET + self.range.0 * SLOTS + slot,
        ))
    }

    pub(super) fn indexed(self, args: &[Value]) -> Result<Value, HostError> {
        self.selection(args).map(Self::value)
    }

    pub(super) fn selection(self, args: &[Value]) -> Result<Self, HostError> {
        match args {
            [] => Ok(self),
            [value] if let Some(index @ 5..=12) = range_geometry_argument(Some(value))? => {
                Ok(Self {
                    index: Some(index as i32),
                    ..self
                })
            }
            [_] => Err(HostError::new(1004, "Invalid Excel border index")),
            _ => Err(HostError::new(450, "Borders takes one index")),
        }
    }

    pub(super) fn read_external(
        self,
        sheet: &Sheet,
        workbook: &ibis_doc_model::Workbook,
        areas: &[CellRange],
        name: &str,
    ) -> Result<Option<Value>, HostError> {
        if !matches!(
            name,
            "linestyle" | "color" | "colorindex" | "weight" | "themecolor" | "tintandshade"
        ) {
            return Ok(None);
        }
        let targets = self.targets(areas);
        if targets
            .iter()
            .map(|&(_, area)| range_count(area))
            .sum::<u64>()
            > MAX_RANGE_INSPECT_CELLS
        {
            return Err(HostError::new(28, "VBA border inspection limit exceeded"));
        }
        self.read_targets(sheet, Some(workbook), targets, name)
    }

    fn read_targets(
        self,
        sheet: &Sheet,
        workbook: Option<&ibis_doc_model::Workbook>,
        targets: Vec<(Edge, CellRange)>,
        name: &str,
    ) -> Result<Option<Value>, HostError> {
        let property = |border: Option<Border>| match name {
            "linestyle" => Value::Long(border.map_or(NONE, |border| line_style(border.line))),
            "weight" => Value::Long(border.map_or(2, |border| line_weight(border.line))),
            "colorindex" => Value::Long(border.map_or(NONE, |border| {
                match border.color_source {
                    Some(BorderColor::Indexed {
                        index: index @ 0..=7,
                        ..
                    }) => i32::from(index) + 1,
                    Some(BorderColor::Indexed {
                        index: index @ 8..=63,
                        ..
                    }) => i32::from(index) - 7,
                    Some(BorderColor::Indexed { .. }) => AUTOMATIC,
                    _ => workbook
                        .and_then(|book| book.nearest_legacy_color(border.color))
                        .map_or(AUTOMATIC, |index| index as i32),
                }
            })),
            "themecolor" => match border.and_then(|border| border.color_source) {
                Some(BorderColor::Theme(theme)) => XL_THEME_COLORS
                    .iter()
                    .find(|entry| entry.2 == theme.index)
                    .map_or(Value::Null, |entry| Value::Long(i32::from(entry.1))),
                _ => Value::Null,
            },
            "tintandshade" => Value::Single(
                border
                    .and_then(|border| border.color_source)
                    .map_or(0., |source| source.tint() as f32 / 1_000_000.),
            ),
            _ => color_long(border.map_or(Rgb(0), |border| border.color)),
        };
        let mut common = None;
        for (edge, area) in targets {
            for (row, col) in range_cells(&[area]) {
                let value = property(cell_border(sheet, row, col, edge).or_else(|| {
                    let (row, col, edge) = opposite_cell(row, col, edge)?;
                    cell_border(sheet, row, col, edge)
                }));
                if common.as_ref().is_some_and(|prior| *prior != value) {
                    return Ok(Some(if name == "color" && self.is_collection() {
                        Value::Long(0)
                    } else {
                        Value::Null
                    }));
                }
                common = Some(value);
            }
        }
        let value = common.unwrap_or_else(|| property(None));
        if name == "themecolor" && value == Value::Null {
            return Err(HostError::new(1004, "The border has no theme color"));
        }
        Ok(Some(value))
    }

    fn targets(self, areas: &[CellRange]) -> Vec<(Edge, CellRange)> {
        let mut targets = Vec::new();
        for &area in areas {
            for index in self.index.map_or(7..=12, |index| index..=index) {
                targets.extend(edge_range(area, index));
            }
        }
        targets
    }
}

fn edge_range(range: CellRange, index: i32) -> Option<(Edge, CellRange)> {
    let mut area = range;
    let edge = match index {
        5 => Edge::DiagonalDown,
        6 => Edge::DiagonalUp,
        7 => {
            area.last_column = area.first_column;
            Edge::Left
        }
        8 => {
            area.last_row = area.first_row;
            Edge::Top
        }
        9 => {
            area.first_row = area.last_row;
            Edge::Bottom
        }
        10 => {
            area.first_column = area.last_column;
            Edge::Right
        }
        11 if area.first_column < area.last_column => {
            area.last_column -= 1;
            Edge::Right
        }
        12 if area.first_row < area.last_row => {
            area.last_row -= 1;
            Edge::Bottom
        }
        _ => return None,
    };
    Some((edge, area))
}

fn border(style: &CellStyle, edge: Edge) -> Option<Border> {
    match edge {
        Edge::Left => style.left,
        Edge::Right => style.right,
        Edge::Top => style.top,
        Edge::Bottom => style.bottom,
        Edge::DiagonalUp => style.diagonal_up,
        Edge::DiagonalDown => style.diagonal_down,
    }
}

fn cell_border(sheet: &Sheet, row: u32, col: u32, edge: Edge) -> Option<Border> {
    sheet
        .cell(row, col)
        .and_then(|cell| sheet.styles.get(cell.style as usize))
        .and_then(|style| border(style, edge))
}

fn opposite_cell(row: u32, col: u32, edge: Edge) -> Option<(u32, u32, Edge)> {
    match edge {
        Edge::Left if col > 0 => Some((row, col - 1, Edge::Right)),
        Edge::Right if col < MAX_COLUMN => Some((row, col + 1, Edge::Left)),
        Edge::Top if row > 0 => Some((row - 1, col, Edge::Bottom)),
        Edge::Bottom if row < MAX_ROW => Some((row + 1, col, Edge::Top)),
        _ => None,
    }
}

fn line_style(line: BorderLine) -> i32 {
    match line {
        BorderLine::Thin | BorderLine::Medium | BorderLine::Thick | BorderLine::Hair => 1,
        BorderLine::Dashed | BorderLine::MediumDashed => -4115,
        BorderLine::DashDot | BorderLine::MediumDashDot => 4,
        BorderLine::DashDotDot | BorderLine::MediumDashDotDot => 5,
        BorderLine::Dotted => -4118,
        BorderLine::Double => -4119,
        BorderLine::SlantDashDot => 13,
    }
}

fn line_weight(line: BorderLine) -> i32 {
    match line {
        BorderLine::Hair => 1,
        BorderLine::Medium
        | BorderLine::MediumDashed
        | BorderLine::MediumDashDot
        | BorderLine::MediumDashDotDot
        | BorderLine::SlantDashDot => MEDIUM,
        BorderLine::Thick | BorderLine::Double => 4,
        _ => 2,
    }
}

fn border_line(style: i32, weight: i32) -> Option<BorderLine> {
    Some(match (style, weight) {
        (1, 1) => BorderLine::Hair,
        (1, MEDIUM) => BorderLine::Medium,
        (1, 4) => BorderLine::Thick,
        (1, _) => BorderLine::Thin,
        (-4115, MEDIUM) => BorderLine::MediumDashed,
        (-4115, _) => BorderLine::Dashed,
        (4, MEDIUM) => BorderLine::MediumDashDot,
        (4, _) => BorderLine::DashDot,
        (5, MEDIUM) => BorderLine::MediumDashDotDot,
        (5, _) => BorderLine::DashDotDot,
        (-4118, _) => BorderLine::Dotted,
        (-4119, _) => BorderLine::Double,
        (13, _) => BorderLine::SlantDashDot,
        _ => return None,
    })
}

enum BorderEdit {
    Remove,
    Set(Border),
    Color(Rgb),
    Indexed(u8, Rgb),
    Theme(u8),
    Tint(i32),
    Style(i32),
    Weight(i32),
}

impl BorderEdit {
    fn from_property(name: &str, value: &Value) -> Result<Self, HostError> {
        match name {
            "color" => Ok(Self::Color(from_color_long(value)?)),
            "themecolor" => Ok(Self::Theme(theme_index(value)?)),
            "tintandshade" => {
                let value = format_number(value)?;
                if !(-1.0..=1.0).contains(&value) {
                    return Err(HostError::new(
                        1004,
                        "TintAndShade must be between -1 and 1",
                    ));
                }
                Ok(Self::Tint((value * 1_000_000.).round() as i32))
            }
            "linestyle" | "weight" => {
                let number = range_geometry_argument(Some(value))?
                    .and_then(|value| i32::try_from(value).ok())
                    .ok_or_else(|| HostError::new(1004, "Invalid border property value"))?;
                match name {
                    "linestyle" if number == NONE => Ok(Self::Remove),
                    "linestyle" if border_line(number, 2).is_some() => Ok(Self::Style(number)),
                    "weight" if matches!(number, 1 | 2 | MEDIUM | 4) => Ok(Self::Weight(number)),
                    _ => Err(HostError::new(1004, "Invalid border line style or weight")),
                }
            }
            _ => Err(HostError::new(438, "Unknown writable border property")),
        }
    }

    fn apply(&self, old: Option<Border>, palette: &[Rgb]) -> Option<Border> {
        let mut border = old.unwrap_or(Border {
            line: BorderLine::Thin,
            color: Rgb(0),
            color_source: None,
        });
        match *self {
            Self::Remove => return None,
            Self::Set(value) => return Some(value),
            Self::Color(color) => {
                border.color = color;
                border.color_source = None;
            }
            Self::Indexed(index, base) => {
                border.color = base;
                border.color_source = Some(BorderColor::Indexed {
                    index,
                    base,
                    tint: 0,
                });
            }
            Self::Theme(index) => {
                let tint = border.color_source.map_or(0, BorderColor::tint);
                border.color = ibis_formats::tinted(*palette.get(usize::from(index))?, tint);
                border.color_source = Some(BorderColor::Theme(ThemeColor { index, tint }));
            }
            Self::Tint(tint) => match border.color_source {
                Some(BorderColor::Theme(mut source)) => {
                    source.tint = tint;
                    border.color =
                        ibis_formats::tinted(*palette.get(usize::from(source.index))?, tint);
                    border.color_source = Some(BorderColor::Theme(source));
                }
                Some(BorderColor::Indexed { index, base, .. }) => {
                    border.color = ibis_formats::tinted(base, tint);
                    border.color_source = Some(BorderColor::Indexed { index, base, tint });
                }
                source => {
                    let base = match source {
                        Some(BorderColor::TintedRgb { base, .. }) => base,
                        _ => border.color,
                    };
                    border.color = ibis_formats::tinted(base, tint);
                    border.color_source =
                        (tint != 0).then_some(BorderColor::TintedRgb { base, tint });
                }
            },
            Self::Style(style) => border.line = border_line(style, line_weight(border.line))?,
            Self::Weight(weight) => {
                border.line = border_line(line_style(border.line), weight)
                    .filter(|line| line_weight(*line) == weight)
                    .or_else(|| border_line(1, weight))?;
            }
        }
        Some(border)
    }
}

fn theme_index(value: &Value) -> Result<u8, HostError> {
    let number = range_geometry_argument(Some(value))?;
    XL_THEME_COLORS
        .iter()
        .find(|entry| Some(i64::from(entry.1)) == number)
        .map(|entry| entry.2)
        .ok_or_else(|| HostError::new(1004, "Unsupported border theme color"))
}

impl WorksheetHost<'_> {
    pub(super) fn workbook_palette_colors(
        &self,
        args: &[Value],
    ) -> Result<Option<Value>, HostError> {
        let value = match args {
            [] | [Value::Missing] => {
                let colors = (1..=56)
                    .map(|index| self.workbook_palette_color(index).map(color_long))
                    .collect::<Result<Vec<_>, _>>()?;
                Value::Array(Box::new(
                    VbaArray::from_automation_values(vec![(1, 56)], colors)
                        .ok_or_else(|| HostError::new(1004, "Workbook palette is invalid"))?,
                ))
            }
            [index] => color_long(self.workbook_palette_color(palette_index(index)?)?),
            _ => return Err(HostError::new(450, "Workbook.Colors takes one index")),
        };
        Ok(Some(value))
    }

    pub(super) fn workbook_palette_color(&self, index: usize) -> Result<Rgb, HostError> {
        self.staged
            .presentation()
            .workbook
            .as_ref()
            .and_then(|book| book.legacy_color(index))
            .ok_or_else(|| HostError::new(1004, "Workbook palette index is unavailable"))
    }

    pub(super) fn outline_range_border(
        &mut self,
        range: &RangeObject,
        args: &[Value],
    ) -> Result<Option<Value>, HostError> {
        let (commands, count) = self.outline_commands(
            self.staged.presentation(),
            self.sheet(range.worksheet)?,
            range,
            args,
        )?;
        if !commands.is_empty() {
            self.write_formats(commands, count)?;
        }
        Ok(Some(Value::Empty))
    }

    pub(super) fn outline_commands(
        &self,
        model: &ibis_doc_model::Presentation,
        sheet: &Sheet,
        range: &RangeObject,
        args: &[Value],
    ) -> Result<(Vec<Command>, usize), HostError> {
        if args.len() > AROUND_PARAMETERS.len() {
            return Err(HostError::new(450, "Too many Range.BorderAround arguments"));
        }
        let [area] = range.areas.as_ref() else {
            return Err(HostError::new(
                1004,
                "BorderAround requires a contiguous range",
            ));
        };
        let argument = |index| args.get(index).filter(|&value| *value != Value::Missing);
        if argument(0).is_some() && argument(1).is_some() {
            return Err(HostError::new(1004, "Specify LineStyle or Weight"));
        }
        if (2..=4).filter(|&index| argument(index).is_some()).count() > 1 {
            return Err(HostError::new(1004, "Specify one border color argument"));
        }
        let line = match (argument(0), argument(1)) {
            (Some(value), _) => BorderEdit::from_property("linestyle", value)?,
            (None, Some(value)) => BorderEdit::from_property("weight", value)?,
            _ => BorderEdit::Style(1),
        }
        .apply(None, &[])
        .ok_or_else(|| HostError::new(1004, "BorderAround requires a visible line style"))?
        .line;
        let palette = ibis_formats::workbook_theme_palette(
            model
                .workbook
                .as_ref()
                .map_or(&[][..], |book| book.theme_colors.as_slice()),
        );
        let mut border = Border {
            line,
            color: Rgb(0),
            color_source: None,
        };
        if let Some(theme) = argument(4) {
            border = BorderEdit::Theme(theme_index(theme)?)
                .apply(Some(border), &palette)
                .ok_or_else(|| HostError::new(1004, "Unsupported border theme color"))?;
        } else if let Some(index) = argument(2) {
            border = Self::palette_edit(model, index)?
                .apply(Some(border), &palette)
                .ok_or_else(|| HostError::new(1004, "BorderAround requires a visible border"))?;
        } else if let Some(rgb) = argument(3) {
            border.color = from_color_long(rgb)?;
        }
        let targets = (7..=10)
            .filter_map(|index| edge_range(*area, index))
            .collect();
        self.border_commands(
            model,
            sheet,
            range.worksheet,
            targets,
            BorderEdit::Set(border),
        )
    }

    pub(super) fn border_member(
        &self,
        borders: Borders,
        name: &str,
        args: &[Value],
    ) -> Result<Option<Value>, HostError> {
        match (name, args) {
            ("item", [index]) if borders.is_collection() => {
                return borders.indexed(std::slice::from_ref(index)).map(Some);
            }
            ("item", []) if borders.is_collection() => {
                return Err(HostError::new(449, "Borders.Item requires an index"));
            }
            ("count", []) if borders.is_collection() => return Ok(Some(Value::Long(4))),
            ("parent", []) if borders.display => {
                return Ok(Some(super::range_format::display_format_object(
                    borders.range,
                )));
            }
            ("parent", []) => return Ok(Some(Value::Object(borders.range))),
            ("application", []) => return Ok(Some(Value::Object(APPLICATION_OBJECT))),
            (
                "linestyle" | "color" | "colorindex" | "weight" | "themecolor" | "tintandshade",
                [],
            ) => {}
            (_, []) => return Ok(None),
            _ => return Err(HostError::new(450, "Invalid Borders arguments")),
        }
        let range = self.range(borders.range)?;
        let targets = borders.targets(&range.areas);
        let count: u64 = targets.iter().map(|&(_, area)| range_count(area)).sum();
        if count > MAX_RANGE_INSPECT_CELLS {
            return Err(HostError::new(28, "VBA border inspection limit exceeded"));
        }
        let base = self.sheet(range.worksheet)?;
        let formatted = if borders.display {
            super::range_format::effective_format(base)?
        } else {
            None
        };
        let sheet = formatted.as_ref().map_or(base, |(sheet, _)| sheet);
        borders.read_targets(
            sheet,
            self.staged.presentation().workbook.as_deref(),
            targets,
            name,
        )
    }

    fn border_palette_edit(&self, value: &Value) -> Result<BorderEdit, HostError> {
        Self::palette_edit(self.staged.presentation(), value)
    }

    fn palette_edit(
        model: &ibis_doc_model::Presentation,
        value: &Value,
    ) -> Result<BorderEdit, HostError> {
        match range_geometry_argument(Some(value))? {
            Some(number) if number == i64::from(NONE) => Ok(BorderEdit::Remove),
            Some(number) if number == i64::from(AUTOMATIC) => {
                Ok(BorderEdit::Indexed(64, Rgb::BLACK))
            }
            Some(index @ 1..=56) => Ok(BorderEdit::Indexed(
                index as u8 + 7,
                model
                    .workbook
                    .as_ref()
                    .and_then(|book| book.legacy_color(index as usize))
                    .ok_or_else(|| HostError::new(1004, "Workbook palette index is unavailable"))?,
            )),
            _ => Err(HostError::new(1004, "Invalid border ColorIndex")),
        }
    }

    pub(super) fn set_border_member(
        &mut self,
        borders: Borders,
        name: &str,
        args: &[Value],
        value: Value,
    ) -> Result<(), HostError> {
        if !args.is_empty() {
            return Err(HostError::new(450, "Border properties take no arguments"));
        }
        let edit = if name == "colorindex" {
            self.border_palette_edit(&value)?
        } else {
            BorderEdit::from_property(name, &value)?
        };
        let range = self.range(borders.range)?;
        let targets = borders.targets(&range.areas);
        self.write_border_targets(range.worksheet, targets, edit)
    }

    fn write_border_targets(
        &mut self,
        worksheet: ibis_doc_model::SlideId,
        targets: Vec<(Edge, CellRange)>,
        edit: BorderEdit,
    ) -> Result<(), HostError> {
        let (commands, count) = self.border_commands(
            self.staged.presentation(),
            self.sheet(worksheet)?,
            worksheet,
            targets,
            edit,
        )?;
        if commands.is_empty() {
            return Ok(());
        }
        self.write_formats(commands, count)
    }

    pub(super) fn added_border_commands(
        &self,
        model: &ibis_doc_model::Presentation,
        sheet: &Sheet,
        range: &RangeObject,
        borders: Borders,
        name: &str,
        value: &Value,
    ) -> Result<(Vec<Command>, usize), HostError> {
        let edit = if name == "colorindex" {
            Self::palette_edit(model, value)?
        } else {
            BorderEdit::from_property(name, value)?
        };
        self.border_commands(
            model,
            sheet,
            range.worksheet,
            borders.targets(&range.areas),
            edit,
        )
    }

    fn border_commands(
        &self,
        model: &ibis_doc_model::Presentation,
        sheet: &Sheet,
        worksheet: ibis_doc_model::SlideId,
        targets: Vec<(Edge, CellRange)>,
        edit: BorderEdit,
    ) -> Result<(Vec<Command>, usize), HostError> {
        let mut count: u64 = targets.iter().map(|&(_, area)| range_count(area)).sum();
        let available = (super::MAX_CELL_WRITES - self.writes) as u64;
        if count > available {
            return Err(HostError::new(28, "VBA cell write limit exceeded"));
        }
        if sheet
            .protection
            .as_ref()
            .is_some_and(|p| !p.allowed.format_cells)
        {
            return Err(HostError::new(
                1004,
                "Cell formatting is disabled on the protected worksheet",
            ));
        }
        let palette = ibis_formats::workbook_theme_palette(
            model
                .workbook
                .as_ref()
                .map_or(&[][..], |book| book.theme_colors.as_slice()),
        );
        let selected: BTreeSet<_> = targets
            .iter()
            .flat_map(|(edge, area)| {
                range_cells(std::slice::from_ref(area))
                    .map(move |(row, col)| (row, col, *edge as u8))
            })
            .collect();
        let mut commands = Vec::new();
        for (edge, area) in targets {
            let mut groups = BTreeMap::<_, (Option<Border>, Vec<_>)>::new();
            let mut opposite = None;
            for (row, col) in range_cells(&[area]) {
                let old = cell_border(sheet, row, col, edge);
                let neighboring = opposite_cell(row, col, edge).and_then(|(r, c, e)| {
                    cell_border(sheet, r, c, e).map(|border| ((r, c, e), border))
                });
                let new = edit.apply(
                    old.or_else(|| neighboring.map(|(_, value)| value)),
                    &palette,
                );
                if let Some(((r, c, e), prior)) = neighboring
                    && Some(prior) != new
                    && !selected.contains(&(r, c, e as u8))
                {
                    // A visible edge can be stored on either of its adjoining cells.
                    let (_, cells) = opposite.get_or_insert_with(|| (e, Vec::new()));
                    cells.push((r, c));
                    count += 1;
                }
                if old != new {
                    let key = new.map(|border| {
                        let source = match border.color_source {
                            Some(BorderColor::Theme(theme)) => {
                                (1, u32::from(theme.index), theme.tint)
                            }
                            Some(BorderColor::TintedRgb { base, tint }) => (2, base.0, tint),
                            Some(BorderColor::Indexed { index, tint, .. }) => {
                                (3, u32::from(index), tint)
                            }
                            None => (0, 0, 0),
                        };
                        (border.line as u8, border.color.0, source)
                    });
                    groups
                        .entry(key)
                        .or_insert_with(|| (new, Vec::new()))
                        .1
                        .push((row, col));
                }
            }
            if let Some((edge, cells)) = opposite {
                commands.push(Command::Sheet(SheetCommand::SetFormat {
                    sheet: worksheet,
                    ranges: ranges_from_cells(cells),
                    change: StyleChange::Border(edge, None),
                }));
            }
            commands.extend(groups.into_values().map(|(border, cells)| {
                Command::Sheet(SheetCommand::SetFormat {
                    sheet: worksheet,
                    ranges: ranges_from_cells(cells),
                    change: StyleChange::Border(edge, border),
                })
            }));
        }
        if count > available {
            return Err(HostError::new(28, "VBA cell write limit exceeded"));
        }
        Ok((commands, count as usize))
    }
}

fn palette_index(value: &Value) -> Result<usize, HostError> {
    range_geometry_argument(Some(value))?
        .filter(|&index| (1..=56).contains(&index))
        .map(|index| index as usize)
        .ok_or_else(|| HostError::new(1004, "Invalid workbook palette index"))
}

#[cfg(test)]
mod tests {
    use crate::vba_host::run_workbook_macro;
    use ibis_doc_model::{Document, sheet::DEFAULT_LEGACY_PALETTE};
    use ibis_formats::{Kind, SaveOptions, blank_file, open};

    #[test]
    fn vba_multi_area_borders_edit_disjoint_and_adjoining_cells() {
        let workbook = open(blank_file(Kind::Workbook).unwrap()).unwrap();
        let mut document = Document::new(workbook.presentation);
        let worksheet = document.presentation().slides[0].id;
        let source = r#"
Sub Seed()
    Range("A1").Borders(xlEdgeRight).LineStyle = xlContinuous
    Range("A1").Borders(xlEdgeRight).Color = RGB(255, 0, 0)
    Range("B1").Borders(xlEdgeLeft).LineStyle = xlDash
    Range("C1").Borders(xlEdgeTop).LineStyle = xlDouble
End Sub
Sub EditBorders()
    With Range("A1,B1,H3:I3")
        .Borders.LineStyle = xlContinuous
        .Borders.Color = RGB(0, 255, 0)
    End With
End Sub
Sub ReadBorders()
    Debug.Print Range("A1,B1,H3:I3").Borders.Color
    Debug.Print Range("A1").Borders(xlEdgeRight).Color, Range("B1").Borders(xlEdgeLeft).Color
    Debug.Print Range("H3:I3").Borders(xlInsideVertical).Color, Range("C1").Borders(xlEdgeTop).LineStyle
    Debug.Print Range("D1").Borders(xlEdgeTop).LineStyle
End Sub
"#;
        let run = |document: &mut Document, procedure| {
            run_workbook_macro(document, worksheet, source, procedure, &[])
                .unwrap()
                .immediate_output
        };
        run(&mut document, "Seed");
        let before = run(&mut document, "ReadBorders");
        run(&mut document, "EditBorders");
        let expected = ["65280", "65280\t65280", "65280\t-4119", "-4142"];
        assert_eq!(run(&mut document, "ReadBorders"), expected);
        let bytes = workbook
            .source
            .save(document.presentation(), SaveOptions::default())
            .unwrap();
        let mut reopened = Document::new(open(bytes).unwrap().presentation);
        assert_eq!(run(&mut reopened, "ReadBorders"), expected);
        assert!(document.undo());
        assert_eq!(run(&mut document, "ReadBorders"), before);
    }

    #[test]
    fn vba_hyperlink_theme_border_survives_a_workbook_without_a_theme_part() {
        let mut package = ibis_ooxml::Package::open(blank_file(Kind::Workbook).unwrap()).unwrap();
        // Check an explicit Office 2013 colour as well as the Excel 365
        // fallback for a missing theme part (upstream #290).
        let xml = package.xml_mut("xl/theme/theme1.xml").unwrap();
        let color = xml
            .path(
                xml.root_element().unwrap(),
                &["themeElements", "clrScheme", "folHlink", "srgbClr"],
            )
            .unwrap();
        xml.set_attr(color, "val", "954F72");
        let themed = package.save(Default::default()).unwrap();
        for rel in package.relationships("xl/workbook.xml").unwrap() {
            if rel.kind.ends_with("/theme") {
                package
                    .remove_relationship("xl/workbook.xml", &rel.id)
                    .unwrap();
            }
        }
        package.remove("xl/theme/theme1.xml");
        package.remove_override("xl/theme/theme1.xml").unwrap();
        for (bytes, expected) in [
            (themed, "12\t7491477"),
            (package.save(Default::default()).unwrap(), "12\t8216726"),
        ] {
            let opened = open(bytes).unwrap();
            let mut workbook = Document::new(opened.presentation);
            let sheet = workbook.presentation().slides[0].id;
            let source = r#"
Sub ApplyColor()
    Range("A1").BorderAround ThemeColor:=xlThemeColorFollowedHyperlink
End Sub
Sub ReadColor()
    With Range("A1").Borders(xlEdgeTop)
        Debug.Print .ThemeColor, .Color
    End With
End Sub"#;
            run_workbook_macro(&mut workbook, sheet, source, "ApplyColor", &[]).unwrap();
            let bytes = opened
                .source
                .save(workbook.presentation(), Default::default())
                .unwrap();
            let mut workbook = Document::new(open(bytes).unwrap().presentation);
            let sheet = workbook.presentation().slides[0].id;
            let result =
                run_workbook_macro(&mut workbook, sheet, source, "ReadColor", &[]).unwrap();
            assert_eq!(result.immediate_output, [expected]);
        }
    }

    #[test]
    fn vba_border_theme_and_rgb_tints_round_trip_and_follow_palette_changes() {
        use ibis_doc_model::{Command, Rgb};
        let opened = open(blank_file(Kind::Workbook).unwrap()).unwrap();
        let mut book = Document::new(opened.presentation);
        let sheet = book.presentation().slides[0].id;
        let source = r#"
Sub ApplyBorders()
    Range("B2:D4").BorderAround ThemeColor:=xlThemeColorAccent2
    With Range("B2:D4").Borders(xlEdgeTop)
        .TintAndShade = -0.25
        Debug.Print .ThemeColor, .TintAndShade
    End With
    With Range("F2").Borders(xlEdgeTop)
        .Color = RGB(80, 100, 120)
        .TintAndShade = 0.5
        Debug.Print .TintAndShade, .Color <> RGB(80, 100, 120)
    End With
End Sub
Sub ReadBorders()
    With Range("B2:D4").Borders(xlEdgeTop)
        Debug.Print .ThemeColor, Abs(.TintAndShade + 0.25) < 0.0001, .Color
    End With
    With Range("F2").Borders(xlEdgeTop)
        Debug.Print .TintAndShade, .Color <> RGB(80, 100, 120)
        .TintAndShade = 0
        Debug.Print .Color = RGB(80, 100, 120)
        On Error Resume Next
        Debug.Print .ThemeColor
        Debug.Print Err.Number
    End With
End Sub"#;
        let result = run_workbook_macro(&mut book, sheet, source, "ApplyBorders", &[]).unwrap();
        assert_eq!(result.immediate_output, ["6\t-0.25", "0.5\tTrue"]);
        let colors = vec![("accent2".to_owned(), Rgb(0x00afff))];
        let fonts = book.presentation().theme_fonts.clone();
        book.execute(vec![Command::SetTheme { colors, fonts }])
            .unwrap();
        let bytes = opened
            .source
            .save(book.presentation(), Default::default())
            .unwrap();
        let package = ibis_ooxml::Package::open(bytes.clone()).unwrap();
        let xml = String::from_utf8(package.read("xl/styles.xml").unwrap()).unwrap();
        assert!(xml.contains("theme=\"5\"") && xml.contains("rgb=\"FF506478\" tint=\"0.5\""));

        let mut reopened = Document::new(open(bytes).unwrap().presentation);
        let sheet = reopened.presentation().slides[0].id;
        let result = run_workbook_macro(&mut reopened, sheet, source, "ReadBorders", &[]).unwrap();
        let tinted = ibis_formats::tinted(Rgb(0x00afff), -250_000);
        let expected = format!(
            "6\tTrue\t{}",
            (u32::from(tinted.b()) << 16) | (u32::from(tinted.g()) << 8) | u32::from(tinted.r())
        );
        assert_eq!(
            result.immediate_output,
            [expected, "0.5\tTrue".into(), "True".into(), "1004".into()]
        );
    }

    #[test]
    fn vba_range_border_around_preserves_inner_grid_and_updates_perimeter_atomically() {
        let workbook = open(blank_file(Kind::Workbook).unwrap()).unwrap();
        let mut document = Document::new(workbook.presentation);
        let worksheet = document.presentation().slides[0].id;
        let source = r#"
Option Explicit
Sub Seed()
    Range("C3").Value2 = 17
    Range("B2:D4").Borders(xlInsideVertical).LineStyle = xlDashDot
    Range("B2:D4").Borders(xlInsideVertical).Color = RGB(0, 0, 255)
End Sub
Sub Outline()
    Range("B2:D4").BorderAround Color:=RGB(255, 0, 0), Weight:=xlThick
    Range("F2:G3").BorderAround LineStyle:=xlDash
    Range("I2").BorderAround
End Sub
Sub ReadOutline()
    With Range("B2:D4")
        Debug.Print .Borders(xlEdgeLeft).Weight, .Borders(xlEdgeTop).Weight, .Borders(xlEdgeBottom).Weight, .Borders(xlEdgeRight).Weight
        Debug.Print .Borders(xlEdgeTop).Color, .Borders(xlInsideVertical).LineStyle, .Borders(xlInsideVertical).Color, .Borders(xlInsideHorizontal).LineStyle
    End With
    Debug.Print Range("F2:G3").Borders(xlEdgeRight).LineStyle, Range("I2").Borders(xlEdgeBottom).LineStyle, Range("C3").Value2
End Sub
Sub Reject()
    On Error Resume Next
    Range("B2:D4").BorderAround LineStyle:=xlDash, Weight:=xlThick
    Debug.Print Err.Number
    Err.Clear
    Range("B2:D4").BorderAround Color:=RGB(255, 0, 0), ColorIndex:=3
    Debug.Print Err.Number
    Err.Clear
    Range("B2,D4").BorderAround
    Debug.Print Err.Number
    Err.Clear
    Range("B2:D4").BorderAround ColorIndex:=57
    Debug.Print Err.Number
End Sub
"#;
        let run = |document: &mut Document, worksheet, procedure| {
            run_workbook_macro(document, worksheet, source, procedure, &[])
                .unwrap()
                .immediate_output
        };
        run(&mut document, worksheet, "Seed");
        let before = run(&mut document, worksheet, "ReadOutline");
        let undo = document.undo_len();
        assert_eq!(
            run(&mut document, worksheet, "Reject"),
            ["1004", "1004", "1004", "1004"]
        );
        assert_eq!(document.undo_len(), undo);
        run(&mut document, worksheet, "Outline");
        let expected = ["4\t4\t4\t4", "255\t4\t16711680\t-4142", "-4115\t1\t17"];
        assert_eq!(run(&mut document, worksheet, "ReadOutline"), expected);
        let bytes = workbook
            .source
            .save(document.presentation(), SaveOptions::default())
            .unwrap();
        let mut reopened = Document::new(open(bytes).unwrap().presentation);
        let reopened_worksheet = reopened.presentation().slides[0].id;
        assert_eq!(
            run(&mut reopened, reopened_worksheet, "ReadOutline"),
            expected
        );
        assert_eq!(document.undo_len(), undo + 1);
        assert!(document.undo());
        assert_eq!(run(&mut document, worksheet, "ReadOutline"), before);
    }

    #[test]
    fn vba_workbook_legacy_palette_reads_custom_slots_and_colors_border_around() {
        let mut package = ibis_ooxml::Package::open(blank_file(Kind::Workbook).unwrap()).unwrap();
        let styles = package.xml_mut("xl/styles.xml").unwrap();
        let root = styles.root_element().unwrap();
        let colors = styles
            .child(root, "colors")
            .unwrap_or_else(|| styles.append_element(root, "colors"));
        if let Some(indices) = styles.child(colors, "indexedColors") {
            styles.detach(indices);
        }
        let indices = styles.append_element(colors, "indexedColors");
        for (index, color) in DEFAULT_LEGACY_PALETTE[..8]
            .iter()
            .chain(&DEFAULT_LEGACY_PALETTE)
            .enumerate()
        {
            let entry = styles.append_element(indices, "rgbColor");
            let color = if index == 10 { 0x204060 } else { *color };
            styles.set_attr(entry, "rgb", &format!("FF{color:06X}"));
        }
        let workbook = open(package.save(Default::default()).unwrap()).unwrap();
        let mut document = Document::new(workbook.presentation);
        let worksheet = document.presentation().slides[0].id;
        let source = r#"
Option Explicit
Sub Palette()
    Dim colors As Variant
    colors = ThisWorkbook.Colors
    Debug.Print LBound(colors), UBound(colors), colors(3), ThisWorkbook.Colors(Index:=3), colors(56)
End Sub
Sub Draw()
    Range("B2:C3").BorderAround ColorIndex:=3, Weight:=xlThick
    Range("D4").Borders(xlEdgeLeft).ColorIndex = xlColorIndexAutomatic
    Range("E5").Borders(xlEdgeTop).ColorIndex = 3
    Range("E5").Borders(xlEdgeTop).ColorIndex = xlColorIndexNone
End Sub
Sub Inspect()
    Debug.Print Range("B2:C3").Borders(xlEdgeTop).Color, Range("B2:C3").Borders(xlEdgeLeft).Weight, Range("B2:C3").Borders(xlEdgeTop).ColorIndex
    Debug.Print Range("D4").Borders(xlEdgeLeft).ColorIndex, Range("E5").Borders(xlEdgeTop).ColorIndex
End Sub
"#;
        let run = |doc: &mut Document, sheet, name: &str| {
            run_workbook_macro(doc, sheet, source, name, &[])
                .unwrap()
                .immediate_output
        };
        let mut without_custom = Document::new(ibis_formats::blank(Kind::Workbook));
        let blank_worksheet = without_custom.presentation().slides[0].id;
        assert_eq!(
            run(&mut without_custom, blank_worksheet, "Palette"),
            ["1\t56\t255\t255\t3355443"]
        );
        let expected = ["1\t56\t6307872\t6307872\t3355443"];
        assert_eq!(run(&mut document, worksheet, "Palette"), expected);
        run(&mut document, worksheet, "Draw");
        assert_eq!(
            run(&mut document, worksheet, "Inspect"),
            ["6307872\t4\t3", "-4105\t-4142"]
        );
        let bytes = workbook
            .source
            .save(document.presentation(), SaveOptions::default())
            .unwrap();
        let saved_package = ibis_ooxml::Package::open(bytes.clone()).unwrap();
        let styles = saved_package.xml("xl/styles.xml").unwrap();
        let indices = styles
            .path(styles.root_element().unwrap(), &["colors", "indexedColors"])
            .unwrap();
        let entries = styles.elements(indices).collect::<Vec<_>>();
        assert_eq!(entries.len(), 64);
        assert_eq!(styles.attr(entries[10], "rgb"), Some("FF204060"));
        let mut reopened = Document::new(open(bytes).unwrap().presentation);
        let worksheet = reopened.presentation().slides[0].id;
        assert_eq!(run(&mut reopened, worksheet, "Palette"), expected);
        assert_eq!(
            run(&mut reopened, worksheet, "Inspect"),
            ["6307872\t4\t3", "-4105\t-4142"]
        );

        let legacy = ibis_formats::write_xls(reopened.presentation()).unwrap();
        let mut imported = Document::new(open(legacy).unwrap().presentation);
        let worksheet = imported.presentation().slides[0].id;
        assert_eq!(run(&mut imported, worksheet, "Palette"), expected);
        assert_eq!(
            run(&mut imported, worksheet, "Inspect"),
            ["6307872\t4\t3", "-4105\t-4142"]
        );
    }
}
