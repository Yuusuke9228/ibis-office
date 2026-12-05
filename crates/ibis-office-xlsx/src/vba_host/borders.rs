// SPDX-License-Identifier: AGPL-3.0-only

use std::collections::BTreeMap;

use ibis_doc_model::{
    Border, BorderLine, CellRange, CellStyle, Command, Edge, Rgb, Sheet, SheetCommand, StyleChange,
    sheet::ranges_from_cells,
};
use ibis_vba::{HostError, ObjectHandle, Value, VbaArray};

use super::{
    APPLICATION_OBJECT, MAX_COLUMN, MAX_RANGE_INSPECT_CELLS, MAX_RANGE_OBJECTS, MAX_ROW,
    RangeObject, WorksheetHost, range_cells, range_count,
    range_format::{color_long, from_color_long},
    range_geometry_argument,
};

const BASE: u64 = 1 << 55;
const SLOTS: u64 = 9;
const DISPLAY_OFFSET: u64 = MAX_RANGE_OBJECTS as u64 * SLOTS;
const NONE: i32 = -4142;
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

#[derive(Clone, Copy)]
pub(super) struct Borders {
    pub range: ObjectHandle,
    index: Option<i32>,
    pub display: bool,
}

impl Borders {
    pub(super) fn new(range: ObjectHandle) -> Self {
        Self { range, index: None, display: false }
    }

    pub(super) fn display(range: ObjectHandle) -> Self {
        Self { display: true, ..Self::new(range) }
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
        Value::Object(ObjectHandle(BASE + u64::from(self.display) * DISPLAY_OFFSET + self.range.0 * SLOTS + slot))
    }

    pub(super) fn indexed(self, args: &[Value]) -> Result<Value, HostError> {
        match args {
            [] => Ok(self.value()),
            [value] if let Some(index @ 5..=12) = range_geometry_argument(Some(value))? => {
                Ok(Self {
                    index: Some(index as i32),
                    ..self
                }
                .value())
            }
            [_] => Err(HostError::new(1004, "Invalid Excel border index")),
            _ => Err(HostError::new(450, "Borders takes one index")),
        }
    }

    fn targets(self, range: &RangeObject) -> Result<Vec<(Edge, CellRange)>, HostError> {
        let [area] = range.areas.as_ref() else {
            return Err(HostError::new(1004, "Borders requires a contiguous range"));
        };
        let mut targets = Vec::new();
        for index in self.index.map_or(7..=12, |index| index..=index) {
            targets.extend(edge_range(*area, index));
        }
        Ok(targets)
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
    Style(i32),
    Weight(i32),
}

impl BorderEdit {
    fn from_property(name: &str, value: &Value) -> Result<Self, HostError> {
        match name {
            "color" => Ok(Self::Color(from_color_long(value)?)),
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

    fn apply(&self, old: Option<Border>) -> Option<Border> {
        let mut border = old.unwrap_or(Border {
            line: BorderLine::Thin,
            color: Rgb(0),
        });
        match *self {
            Self::Remove => return None,
            Self::Set(value) => return Some(value),
            Self::Color(color) => border.color = color,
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
        if argument(4).is_some() {
            return Err(HostError::new(
                1004,
                "ThemeColor border references are unavailable",
            ));
        }
        let line = match (argument(0), argument(1)) {
            (Some(value), _) => BorderEdit::from_property("linestyle", value)?,
            (None, Some(value)) => BorderEdit::from_property("weight", value)?,
            _ => BorderEdit::Style(1),
        }
        .apply(None)
        .ok_or_else(|| HostError::new(1004, "BorderAround requires a visible line style"))?
        .line;
        let color = match (argument(2), argument(3)) {
            (Some(index), _) => self.workbook_palette_color(palette_index(index)?)?,
            (_, Some(rgb)) => from_color_long(rgb)?,
            _ => Rgb(0),
        };
        let targets = (7..=10)
            .filter_map(|index| edge_range(*area, index))
            .collect();
        self.write_border_targets(
            range.worksheet,
            targets,
            BorderEdit::Set(Border { line, color }),
        )?;
        Ok(Some(Value::Empty))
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
            ("parent", []) if borders.display => return Ok(Some(super::range_format::display_format_object(borders.range))),
            ("parent", []) => return Ok(Some(Value::Object(borders.range))),
            ("application", []) => return Ok(Some(Value::Object(APPLICATION_OBJECT))),
            ("linestyle" | "color" | "weight", []) => {}
            (_, []) => return Ok(None),
            _ => return Err(HostError::new(450, "Invalid Borders arguments")),
        }
        let range = self.range(borders.range)?;
        let targets = borders.targets(&range)?;
        let count: u64 = targets.iter().map(|&(_, area)| range_count(area)).sum();
        if count > MAX_RANGE_INSPECT_CELLS {
            return Err(HostError::new(28, "VBA border inspection limit exceeded"));
        }
        let base = self.sheet(range.worksheet)?;
        let formatted = if borders.display { self.effective_format(base)? } else { None };
        let sheet = formatted.as_ref().map_or(base, |(sheet, _)| sheet);
        let property = |border: Option<Border>| match name {
            "linestyle" => Value::Long(border.map_or(NONE, |border| line_style(border.line))),
            "weight" => Value::Long(border.map_or(2, |border| line_weight(border.line))),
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
                    return Ok(Some(if name == "color" && borders.is_collection() {
                        Value::Long(0)
                    } else {
                        Value::Null
                    }));
                }
                common = Some(value);
            }
        }
        Ok(Some(common.unwrap_or_else(|| property(None))))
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
        let edit = BorderEdit::from_property(name, &value)?;
        let range = self.range(borders.range)?;
        let targets = borders.targets(&range)?;
        self.write_border_targets(range.worksheet, targets, edit)
    }

    fn write_border_targets(
        &mut self,
        worksheet: ibis_doc_model::SlideId,
        targets: Vec<(Edge, CellRange)>,
        edit: BorderEdit,
    ) -> Result<(), HostError> {
        let mut count: u64 = targets.iter().map(|&(_, area)| range_count(area)).sum();
        self.check_format_count(worksheet, count)?;
        let sheet = self.sheet(worksheet)?;
        let mut commands = Vec::new();
        for (edge, area) in targets {
            let mut groups = BTreeMap::<_, (Option<Border>, Vec<_>)>::new();
            let mut opposite = None;
            for (row, col) in range_cells(&[area]) {
                let old = cell_border(sheet, row, col, edge);
                let neighboring = opposite_cell(row, col, edge).and_then(|(r, c, e)| {
                    cell_border(sheet, r, c, e).map(|border| ((r, c, e), border))
                });
                let new = edit.apply(old.or_else(|| neighboring.map(|(_, value)| value)));
                if let Some(((r, c, e), prior)) = neighboring
                    && Some(prior) != new
                {
                    // A visible edge can be stored on either of its adjoining cells.
                    let (_, cells) = opposite.get_or_insert_with(|| (e, Vec::new()));
                    cells.push((r, c));
                    count += 1;
                }
                if old != new {
                    let key = new.map(|border| (border.line as u8, border.color.0));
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
        if commands.is_empty() {
            return Ok(());
        }
        self.check_format_count(worksheet, count)?;
        self.write_formats(commands, count as usize)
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
End Sub
Sub Inspect()
    Debug.Print Range("B2:C3").Borders(xlEdgeTop).Color, Range("B2:C3").Borders(xlEdgeLeft).Weight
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
        assert_eq!(run(&mut document, worksheet, "Inspect"), ["6307872\t4"]);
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
        assert_eq!(run(&mut reopened, worksheet, "Inspect"), ["6307872\t4"]);

        let legacy = ibis_formats::write_xls(reopened.presentation()).unwrap();
        let mut imported = Document::new(open(legacy).unwrap().presentation);
        let worksheet = imported.presentation().slides[0].id;
        assert_eq!(run(&mut imported, worksheet, "Palette"), expected);
        assert_eq!(run(&mut imported, worksheet, "Inspect"), ["6307872\t4"]);
    }
}
