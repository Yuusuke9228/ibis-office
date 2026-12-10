// SPDX-License-Identifier: AGPL-3.0-only

use std::collections::BTreeMap;
use std::io::Read as _;

use ibis_doc_model::{
    Color, Command, EMU_PER_POINT, EmuRect, Fill, LineCap, LineDash, Media, MediaFormat,
    ObjectPlacement, Picture, Shape, ShapeId, ShapeKind, Slide, SlideId, Stroke,
};
use ibis_vba::{HostError, ObjectHandle, Value};

use super::{
    APPLICATION_OBJECT, MAX_CELL_TEXT_BYTES, MAX_CELL_WRITES, MAX_RANGE_OBJECTS, WorksheetHost, XL_CREATOR_CODE,
    address_flag,
    charts::{drawing_frame, worksheet_origin},
    excel_index,
    range_format::{color_long, format_number, from_color_long},
    workbook_input,
};

// The type follows the host's other workbook-local object handles. Its
// identity stays independent of name, size, and position in the collection.
const BASE: u64 = (1 << 46) + 2 * MAX_RANGE_OBJECTS as u64;
const PRESETS: &[(&str, i32, &str, &str)] = &[
    ("msoshaperectangle", 1, "rect", "Rectangle"),
    ("msoshapeparallelogram", 2, "parallelogram", "Parallelogram"),
    ("msoshapetrapezoid", 3, "trapezoid", "Trapezoid"),
    ("msoshapediamond", 4, "diamond", "Diamond"),
    (
        "msoshaperoundedrectangle",
        5,
        "roundRect",
        "Rounded Rectangle",
    ),
    ("msoshapeoctagon", 6, "octagon", "Octagon"),
    (
        "msoshapeisoscelestriangle",
        7,
        "triangle",
        "Isosceles Triangle",
    ),
    ("msoshaperighttriangle", 8, "rtTriangle", "Right Triangle"),
    ("msoshapeoval", 9, "ellipse", "Oval"),
    ("msoshapehexagon", 10, "hexagon", "Hexagon"),
    ("msoshapeheart", 21, "heart", "Heart"),
    ("msoshaperightarrow", 33, "rightArrow", "Right Arrow"),
    ("msoshapeleftarrow", 34, "leftArrow", "Left Arrow"),
    ("msoshapeuparrow", 35, "upArrow", "Up Arrow"),
    ("msoshapedownarrow", 36, "downArrow", "Down Arrow"),
    (
        "msoshapeflowchartprocess",
        61,
        "flowChartProcess",
        "Process",
    ),
    (
        "msoshapeflowchartdecision",
        63,
        "flowChartDecision",
        "Decision",
    ),
];

const DASHES: &[(&str, LineDash, Option<LineCap>)] = &[
    ("msolinesolid", LineDash::Solid, None),
    ("msolinesquaredot", LineDash::SysDot, Some(LineCap::Square)),
    ("msolinerounddot", LineDash::SysDot, Some(LineCap::Round)),
    ("msolinedash", LineDash::Dash, None),
    ("msolinedashdot", LineDash::DashDot, None),
    ("msolinedashdotdot", LineDash::LgDashDotDot, None),
    ("msolinelongdash", LineDash::LgDash, None),
    ("msolinelongdashdot", LineDash::LgDashDot, None),
];

pub(super) fn constant(name: &str) -> Option<i32> {
    match name {
        "msotrue" => Some(-1),
        "msofalse" => Some(0),
        "msoctrue" => Some(1),
        "msopictureautomatic" => Some(1),
        "msopicturegrayscale" => Some(2),
        "msopictureblackandwhite" => Some(3),
        "msopicturewatermark" => Some(4),
        "msopicturemixed" => Some(-2),
        "msotristatemixed" => Some(-2),
        "msotristatetoggle" => Some(-3),
        "msoautoshape" => Some(1),
        "msochart" => Some(3),
        "msofreeform" => Some(5),
        "msoformcontrol" => Some(8),
        "msoline" => Some(9),
        "msopicture" => Some(13),
        "msotextbox" => Some(17),
        "msotextorientationhorizontal" => Some(1),
        "msotextorientationverticalfareast" => Some(4),
        "msoslicer" => Some(25),
        "msofliphorizontal" => Some(0),
        "msoflipvertical" => Some(1),
        "msobringtofront" => Some(0),
        "msosendtoback" => Some(1),
        "msobringforward" => Some(2),
        "msosendbackward" => Some(3),
        "msofillmixed" | "msolinedashstylemixed" => Some(-2),
        "msofillsolid" => Some(1),
        _ => PRESETS
            .iter()
            .find_map(|&(symbol, number, ..)| (symbol == name).then_some(number))
            .or_else(|| {
                DASHES
                    .iter()
                    .position(|&(symbol, _, _)| symbol == name)
                    .map(|index| index as i32 + 1)
            }),
    }
}

#[derive(Clone, Copy, PartialEq, Eq, PartialOrd, Ord)]
pub(super) enum Object {
    Collection(SlideId),
    Shape(SlideId, ShapeId),
    Range(SlideId, usize),
    TextFrame(SlideId, ShapeId),
    Characters(SlideId, ShapeId, usize, Option<usize>),
    Format(SlideId, ShapeId, DrawingFormat, bool),
}

#[derive(Clone, Copy, PartialEq, Eq, PartialOrd, Ord)]
pub(super) enum DrawingFormat {
    Fill,
    Line,
}

impl Object {
    pub(super) fn is_collection(self) -> bool {
        matches!(self, Self::Collection(_) | Self::Range(..))
    }

    pub(super) fn class(self) -> &'static str {
        match self {
            Self::Collection(_) => "Shapes",
            Self::Shape(..) => "Shape",
            Self::Range(..) => "ShapeRange",
            Self::TextFrame(..) => "TextFrame",
            Self::Characters(..) => "Characters",
            Self::Format(_, _, _, true) => "ColorFormat",
            Self::Format(_, _, DrawingFormat::Fill, false) => "FillFormat",
            Self::Format(_, _, DrawingFormat::Line, false) => "LineFormat",
        }
    }
}

#[derive(Default)]
pub(super) struct Objects {
    values: Vec<Object>,
    handles: BTreeMap<Object, ObjectHandle>,
    groups: Vec<Vec<ShapeId>>,
    range_elements: usize,
}

impl Objects {
    pub(super) fn get(&self, handle: ObjectHandle) -> Option<Object> {
        let index = usize::try_from(handle.0.checked_sub(BASE)?).ok()?;
        self.values.get(index).copied()
    }

    pub(super) fn register_range(&mut self, sheet: SlideId, ids: Vec<ShapeId>) -> Result<Value, HostError> {
        const MAX_SHAPE_RANGE_ELEMENTS: usize = 262_144;
        let count = self.range_elements + ids.len();
        if count > MAX_SHAPE_RANGE_ELEMENTS {
            return Err(HostError::new(28, "VBA ShapeRange element limit exceeded"));
        }
        let index = self.groups.len();
        let result = self.register(Object::Range(sheet, index))?;
        self.range_elements = count;
        self.groups.push(ids);
        Ok(result)
    }

    fn register(&mut self, object: Object) -> Result<Value, HostError> {
        if let Some(&handle) = self.handles.get(&object) {
            return Ok(Value::Object(handle));
        }
        if self.values.len() >= MAX_RANGE_OBJECTS {
            return Err(HostError::new(28, "VBA Shape object limit exceeded"));
        }
        let handle = ObjectHandle(BASE + self.values.len() as u64);
        self.values.push(object);
        self.handles.insert(object, handle);
        Ok(Value::Object(handle))
    }
}

fn missing_shape() -> HostError {
    HostError::new(1004, "Worksheet drawing object is unavailable")
}

fn not_grid(shape: &Shape) -> bool {
    !matches!(shape.kind, ShapeKind::Sheet(_))
}

fn drawing_shapes(slide: &Slide) -> impl Iterator<Item = &Shape> {
    slide.shapes.iter().filter(|shape| not_grid(shape))
}

fn drawing_fill(shape: &Shape) -> Result<&Fill, HostError> {
    match &shape.kind {
        ShapeKind::Auto(auto) => Ok(&auto.fill),
        ShapeKind::TextBox(_) => Ok(&Fill::None),
        _ => Err(HostError::new(438, "This Shape has no fill")),
    }
}

fn drawing_stroke(shape: &Shape) -> Result<Option<&Stroke>, HostError> {
    match &shape.kind {
        ShapeKind::Auto(auto) => Ok(auto.stroke.as_ref()),
        ShapeKind::Line(stroke) => Ok(Some(stroke)),
        ShapeKind::Picture(picture) => Ok(picture.stroke.as_ref()),
        ShapeKind::TextBox(_) => Ok(None),
        _ => Err(HostError::new(438, "This Shape has no line")),
    }
}

fn solid_fill_color(fill: &Fill) -> Result<Color, HostError> {
    match fill {
        Fill::Solid(color) => Ok(*color),
        Fill::None => Ok(Color::WHITE),
        _ => Err(HostError::new(
            438,
            "This FillFormat has no editable solid color",
        )),
    }
}

fn drawing_name(slide: &Slide, shape: &Shape) -> String {
    slide
        .shape_names
        .get(&shape.id)
        .filter(|name| !name.is_empty())
        .cloned()
        .unwrap_or_else(|| format!("Shape {}", shape.id.0))
}

fn shape_index<'a>(
    slide: &'a Slide,
    mut shapes: impl Iterator<Item = &'a Shape>,
    argument: &Value,
) -> Result<ShapeId, HostError> {
    let found = match argument {
        Value::Text(name) => {
            shapes.find(|shape| drawing_name(slide, shape).eq_ignore_ascii_case(name))
        }
        _ => shapes.nth(excel_index(argument, u32::MAX)? as usize),
    };
    found.map(|shape| shape.id).ok_or_else(missing_shape)
}

fn shape_code(shape: &Shape) -> Option<i32> {
    Some(match &shape.kind {
        ShapeKind::Auto(auto) if auto.geometry.preset_name().is_none() => 5,
        ShapeKind::Auto(_) => 1,
        ShapeKind::Chart(_) => 3,
        ShapeKind::Control(_) => 8,
        ShapeKind::Line(_) => 9,
        ShapeKind::Picture(_) => 13,
        ShapeKind::TextBox(_) => 17,
        ShapeKind::Slicer(_) | ShapeKind::Timeline(_) => 25,
        _ => return None,
    })
}

fn required_long(argument: &Value) -> Result<i32, HostError> {
    if *argument == Value::Missing {
        return Err(HostError::new(
            449,
            "A required drawing argument is missing",
        ));
    }
    argument
        .clone()
        .into_long()
        .map_err(|(number, message)| HostError::new(number, message))
}

fn preset(argument: &Value) -> Result<(&'static str, &'static str), HostError> {
    let number = required_long(argument)?;
    PRESETS
        .iter()
        .find(|&&(_, code, ..)| code == number)
        .map(|&(_, _, preset, label)| (preset, label))
        .filter(|(preset, _)| ibis_formats::preset_geometry(preset).is_some())
        .ok_or_else(|| HostError::new(1004, "AutoShape preset is unavailable"))
}

fn text(value: Value) -> Result<String, HostError> {
    match value {
        Value::Text(text) if text.len() <= MAX_CELL_TEXT_BYTES => Ok(text),
        Value::Empty => Ok(String::new()),
        Value::Null => Err(HostError::new(94, "Invalid use of Null")),
        _ => Err(HostError::new(13, "Drawing property requires text")),
    }
}

fn text_character_bounds(
    text: &str,
    start: usize,
    length: Option<usize>,
) -> Result<(usize, usize), HostError> {
    let end = length.map(|length| start.saturating_add(length));
    let mut unit = 0;
    let mut first = None;
    for (index, character) in text.chars().enumerate() {
        if unit == start {
            first = Some(index);
        }
        if end == Some(unit)
            && let Some(first) = first
        {
            return Ok((first, index));
        }
        unit += character.len_utf16();
    }
    let count = text.chars().count();
    if unit == start {
        first = Some(count);
    }
    if end.is_some_and(|end| end < unit) {
        return Err(HostError::new(
            1004,
            "Characters cannot split a UTF-16 surrogate pair",
        ));
    }
    Ok((
        first.ok_or_else(|| HostError::new(1004, "Characters start is out of range"))?,
        count,
    ))
}

impl WorksheetHost<'_> {
    pub(super) fn worksheet_shapes(
        &mut self,
        sheet: SlideId,
        arguments: &[Value],
    ) -> Result<Option<Value>, HostError> {
        if arguments.is_empty() {
            self.ranges
                .shapes
                .register(Object::Collection(sheet))
                .map(Some)
        } else {
            self.shape_member(Object::Collection(sheet), "item", arguments)
        }
    }

    pub(super) fn drawing_slide(&self, sheet: SlideId) -> Result<&Slide, HostError> {
        let presentation = self.staged.presentation();
        presentation.slide(sheet)
            .or_else(|| {
                let grid = ibis_doc_model::sheet_calc::worksheet_by_id(presentation, sheet)?;
                Some(&grid.detached_worksheet.as_ref()?.canvas)
            })
            .ok_or_else(missing_shape)
    }

    pub(super) fn write_worksheet_shape_command(&mut self, sheet: SlideId, command: Command) -> Result<(), HostError> {
        let command = if self.staged.presentation().slide(sheet).is_none() {
            Command::EditHiddenWorksheetDrawings { sheet, command: Box::new(command) }
        } else {
            command
        };
        self.write_drawing_command(command)
    }

    pub(super) fn enumerate_shapes(&mut self, sheet: SlideId) -> Result<Vec<Value>, HostError> {
        let ids: Vec<_> = drawing_shapes(self.drawing_slide(sheet)?)
            .take(MAX_RANGE_OBJECTS + 1)
            .map(|shape| shape.id)
            .collect();
        if ids.len() > MAX_RANGE_OBJECTS {
            return Err(HostError::new(28, "Too many worksheet drawings"));
        }
        ids.into_iter()
            .map(|id| self.ranges.shapes.register(Object::Shape(sheet, id)))
            .collect()
    }

    pub(super) fn enumerate_shape_range(
        &mut self,
        sheet: SlideId,
        index: usize,
    ) -> Result<Vec<Value>, HostError> {
        let ids = self.shape_range_ids(sheet, index)?;
        ids.into_iter()
            .map(|id| self.ranges.shapes.register(Object::Shape(sheet, id)))
            .collect()
    }

    fn shape_range_ids(&self, sheet: SlideId, index: usize) -> Result<Vec<ShapeId>, HostError> {
        let slide = self.drawing_slide(sheet)?;
        let ids = self
            .ranges
            .shapes
            .groups
            .get(index)
            .ok_or_else(missing_shape)?;
        if ids.iter().any(|&id| slide.shape(id).is_none()) {
            return Err(missing_shape());
        }
        Ok(ids.clone())
    }

    fn shape_range(&mut self, sheet: SlideId, args: &[Value]) -> Result<Option<Value>, HostError> {
        let index = match args {
            [] | [Value::Missing] => {
                return Err(HostError::new(449, "Shapes.Range requires Index"));
            }
            [index] => index,
            _ => return Err(HostError::new(450, "Shapes.Range takes one argument")),
        };
        let slide = self.drawing_slide(sheet)?;
        let mut ids = Vec::new();
        if let Value::Array(array) = index {
            let [(first, last)] = array.bounds() else {
                return Err(HostError::new(
                    13,
                    "Shapes.Range requires a one-dimensional array",
                ));
            };
            if first > last || i64::from(*last) - i64::from(*first) >= MAX_RANGE_OBJECTS as i64 {
                return Err(HostError::new(1004, "Invalid ShapeRange size"));
            }
            let available: Vec<_> = drawing_shapes(slide).take(MAX_RANGE_OBJECTS + 1).collect();
            if available.len() > MAX_RANGE_OBJECTS {
                return Err(HostError::new(28, "Too many worksheet drawings"));
            }
            let mut names = BTreeMap::new();
            for shape in &available {
                names
                    .entry(drawing_name(slide, shape).to_ascii_lowercase())
                    .or_insert(shape.id);
            }
            let mut selected = std::collections::BTreeSet::new();
            for index in *first..=*last {
                let value = array.value_at(&[index]).ok_or_else(missing_shape)?;
                let id = match &value {
                    Value::Text(name) => names.get(&name.to_ascii_lowercase()).copied(),
                    _ => available
                        .get(excel_index(&value, u32::MAX)? as usize)
                        .map(|shape| shape.id),
                }
                .ok_or_else(missing_shape)?;
                if selected.insert(id) {
                    ids.push(id);
                }
            }
        } else {
            ids.push(shape_index(slide, drawing_shapes(slide), index)?);
        }
        self.ranges.shapes.register_range(sheet, ids).map(Some)
    }

    fn shape_range_member(
        &mut self,
        sheet: SlideId,
        index: usize,
        name: &str,
        args: &[Value],
    ) -> Result<Option<Value>, HostError> {
        let ids = self.shape_range_ids(sheet, index)?;
        let slide = self.drawing_slide(sheet)?;
        let value = match (name, args) {
            ("visible" | "lockaspectratio", []) => {
                let enabled = ids.iter().filter(|id| {
                    if name == "visible" {
                        !slide.hidden_shapes.contains(id)
                    } else {
                        slide.aspect_locked.contains(id)
                    }
                }).count();
                let state = if enabled == ids.len() {
                    -1
                } else if enabled == 0 {
                    0
                } else {
                    -2
                };
                Value::Long(state)
            }
            ("visible" | "lockaspectratio", _) => {
                return Err(HostError::new(450, "ShapeRange property takes no arguments"));
            }
            ("count", []) => Value::Long(ids.len() as i32),
            ("parent", []) => Value::Object(self.worksheet_object(sheet)),
            ("application", []) => Value::Object(APPLICATION_OBJECT),
            ("creator", []) => Value::Long(XL_CREATOR_CODE),
            ("item", [value]) if *value != Value::Missing => {
                let id = shape_index(slide, ids.iter().filter_map(|&id| slide.shape(id)), value)?;
                self.ranges.shapes.register(Object::Shape(sheet, id))?
            }
            ("item", [] | [Value::Missing]) => {
                return Err(HostError::new(449, "ShapeRange.Item requires Index"));
            }
            ("delete", []) => {
                self.require_drawing_edit(sheet)?;
                self.write_worksheet_shape_command(sheet, Command::DeleteShape {
                    slide: sheet,
                    shapes: ids,
                    with_attached: true,
                })?;
                Value::Empty
            }
            ("left" | "top" | "width" | "height", []) => {
                let frame = ids
                    .iter()
                    .filter_map(|&id| slide.shape(id))
                    .map(|shape| shape.frame)
                    .reduce(|a, b| {
                        let left = a.x.min(b.x);
                        let top = a.y.min(b.y);
                        EmuRect::new(
                            left,
                            top,
                            (a.x + a.width).max(b.x + b.width) - left,
                            (a.y + a.height).max(b.y + b.height) - top,
                        )
                    })
                    .ok_or_else(missing_shape)?;
                let origin = worksheet_origin(slide);
                let length = match name {
                    "left" => frame.x - origin.x,
                    "top" => frame.y - origin.y,
                    "width" => frame.width,
                    _ => frame.height,
                };
                Value::Single((length as f64 / EMU_PER_POINT as f64) as f32)
            }
            _ => return Ok(None),
        };
        Ok(Some(value))
    }

    pub(super) fn drawing_corner_cell(
        &mut self,
        sheet: SlideId,
        frame: EmuRect,
        origin: EmuRect,
        bottom_right: bool,
    ) -> Result<Option<Value>, HostError> {
        let mut x = frame.x.saturating_sub(origin.x);
        let mut y = frame.y.saturating_sub(origin.y);
        if bottom_right {
            x = x.saturating_add(frame.width);
            y = y.saturating_add(frame.height);
        }
        let (column, row) = self.sheet(sheet)?
            .cell_at(x.max(0), y.max(0))
            .ok_or_else(missing_shape)?;
        let area = super::corners(row, column, row, column);
        self.register_range(sheet, [area].into(), super::RangeView::Cells)
    }

    pub(super) fn shape_member(
        &mut self,
        object: Object,
        name: &str,
        args: &[Value],
    ) -> Result<Option<Value>, HostError> {
        let (sheet, id) = match object {
            Object::Collection(sheet) => (sheet, None),
            Object::Shape(sheet, id) => (sheet, Some(id)),
            Object::Range(sheet, index) => {
                return self.shape_range_member(sheet, index, name, args);
            }
            Object::Format(sheet, id, format, color) => {
                return self.drawing_format_member(sheet, id, format, color, name, args);
            }
            _ => return self.drawing_text_member(object, name, args),
        };
        let slide = self.drawing_slide(sheet)?;
        let value = match (id, name, args) {
            (_, "parent", []) => Value::Object(self.worksheet_object(sheet)),
            (_, "application", []) => Value::Object(APPLICATION_OBJECT),
            (_, "creator", []) => Value::Long(XL_CREATOR_CODE),
            (None, "count", []) => Value::Long(drawing_shapes(slide).count() as i32),
            (None, "range", args) => return self.shape_range(sheet, args),
            (None, "addline", args) => return self.add_drawing_line(sheet, args).map(Some),
            (None, "addpicture", args) => return self.add_drawing_picture(sheet, args).map(Some),
            (None, "addshape" | "addtextbox", args) => {
                return self
                    .add_drawing_shape(sheet, name == "addtextbox", args)
                    .map(Some);
            }
            (None, "item", [] | [Value::Missing]) => {
                return Err(HostError::new(449, "Shapes.Item requires Index"));
            }
            (None, "item", [argument]) => {
                let id = shape_index(slide, drawing_shapes(slide), argument)?;
                self.ranges.shapes.register(Object::Shape(sheet, id))?
            }
            (Some(id), name, args) => {
                let shape = slide
                    .shape(id)
                    .filter(|shape| not_grid(shape))
                    .ok_or_else(missing_shape)?;
                let origin = worksheet_origin(slide);
                let points =
                    |value: i64| Value::Single((value as f64 / EMU_PER_POINT as f64) as f32);
                match (name, args) {
                    ("fill", []) => {
                        drawing_fill(shape)?;
                        self.ranges.shapes.register(Object::Format(
                            sheet,
                            id,
                            DrawingFormat::Fill,
                            false,
                        ))?
                    }
                    ("line", []) => {
                        drawing_stroke(shape)?;
                        self.ranges.shapes.register(Object::Format(
                            sheet,
                            id,
                            DrawingFormat::Line,
                            false,
                        ))?
                    }
                    ("textframe", []) if shape.text_body().is_some() => {
                        self.ranges.shapes.register(Object::TextFrame(sheet, id))?
                    }
                    ("name", []) => Value::Text(drawing_name(slide, shape)),
                    ("alternativetext", []) => Value::Text(
                        slide
                            .shape_alt_texts
                            .get(&id)
                            .map(|alt| alt.description.clone())
                            .unwrap_or_default(),
                    ),
                    ("title", []) => Value::Text(
                        slide
                            .shape_alt_texts
                            .get(&id)
                            .map(|alt| alt.title.clone())
                            .unwrap_or_default(),
                    ),
                    ("lockaspectratio", []) => {
                        Value::Long(-i32::from(slide.aspect_locked.contains(&id)))
                    }
                    ("type", []) => Value::Long(shape_code(shape).ok_or_else(missing_shape)?),
                    ("autoshapetype", []) if let ShapeKind::Auto(auto) = &shape.kind => {
                        Value::Long(
                            PRESETS
                                .iter()
                                .find_map(|&(_, code, preset, _)| {
                                    (auto.geometry.preset_name() == Some(preset)).then_some(code)
                                })
                                .unwrap_or(138),
                        )
                    }
                    ("id", []) => Value::Long(
                        i32::try_from(id.0).map_err(|_| HostError::new(6, "Shape ID overflow"))?,
                    ),
                    ("topleftcell" | "bottomrightcell", []) => {
                        return self.drawing_corner_cell(sheet, shape.frame, origin, name == "bottomrightcell");
                    }
                    ("topleftcell" | "bottomrightcell", _) => {
                        return Err(HostError::new(450, "Shape corner properties take no arguments"));
                    }
                    ("left", []) => points(shape.frame.x - origin.x),
                    ("top", []) => points(shape.frame.y - origin.y),
                    ("width", []) => points(shape.frame.width),
                    ("height", []) => points(shape.frame.height),
                    ("rotation", []) => Value::Single(shape.rotation as f32 / 60_000.),
                    ("horizontalflip", []) => Value::Long(-i32::from(shape.flip_h)),
                    ("verticalflip", []) => Value::Long(-i32::from(shape.flip_v)),
                    ("visible", []) => Value::Long(-i32::from(!slide.hidden_shapes.contains(&id))),
                    ("haschart", []) => {
                        Value::Long(-i32::from(matches!(shape.kind, ShapeKind::Chart(_))))
                    }
                    ("chart", []) if matches!(shape.kind, ShapeKind::Chart(_)) => {
                        return self.shape_chart(sheet, id).map(Some);
                    }
                    ("placement", []) => Value::Long(
                        match slide.shape_placements.get(&id).copied().unwrap_or_default() {
                            ObjectPlacement::MoveAndSize => 1,
                            ObjectPlacement::MoveOnly => 2,
                            ObjectPlacement::Free => 3,
                        },
                    ),
                    ("zorderposition", []) => Value::Long(
                        drawing_shapes(slide)
                            .position(|shape| shape.id == id)
                            .ok_or_else(missing_shape)? as i32
                            + 1,
                    ),
                    ("zorder", [direction]) => {
                        self.order_drawing(sheet, id, required_long(direction)?)?;
                        Value::Empty
                    }
                    ("zorder", []) => {
                        return Err(HostError::new(449, "Shape.ZOrder requires ZOrderCmd"));
                    }
                    ("zorder", _) => {
                        return Err(HostError::new(450, "Shape.ZOrder takes one argument"));
                    }
                    ("delete", []) => {
                        self.require_drawing_edit(sheet)?;
                        self.write_worksheet_shape_command(sheet, Command::DeleteShape {
                            slide: sheet,
                            shapes: vec![id],
                            with_attached: true,
                        })?;
                        Value::Empty
                    }
                    ("flip", [value]) => {
                        self.require_drawing_edit(sheet)?;
                        let vertical = match required_long(value)? {
                            0 => false,
                            1 => true,
                            _ => return Err(HostError::new(1004, "Invalid shape flip direction")),
                        };
                        self.write_worksheet_shape_command(sheet, Command::SetTransform {
                            slide: sheet,
                            shape: id,
                            rotation: shape.rotation,
                            flip_h: shape.flip_h ^ !vertical,
                            flip_v: shape.flip_v ^ vertical,
                        })?;
                        Value::Empty
                    }
                    _ => return Ok(None),
                }
            }
            _ => return Ok(None),
        };
        Ok(Some(value))
    }

    fn drawing_format_member(
        &mut self,
        sheet: SlideId,
        id: ShapeId,
        format: DrawingFormat,
        color: bool,
        member: &str,
        args: &[Value],
    ) -> Result<Option<Value>, HostError> {
        if !args.is_empty() {
            return Err(HostError::new(
                450,
                "This drawing format member takes no arguments",
            ));
        }
        let shape = self
            .drawing_slide(sheet)?
            .shape(id)
            .ok_or_else(missing_shape)?;
        let value = match (format, color, member) {
            (_, _, "application") => Value::Object(APPLICATION_OBJECT),
            (_, true, "parent") => self
                .ranges
                .shapes
                .register(Object::Format(sheet, id, format, false))?,
            (_, false, "parent") => self.ranges.shapes.register(Object::Shape(sheet, id))?,
            (_, false, "forecolor") => self
                .ranges
                .shapes
                .register(Object::Format(sheet, id, format, true))?,
            (DrawingFormat::Fill, true, "rgb") => {
                color_long(solid_fill_color(drawing_fill(shape)?)?.rgb)
            }
            (DrawingFormat::Line, true, "rgb") => color_long(
                drawing_stroke(shape)?
                    .map_or(Color::BLACK, |stroke| stroke.color)
                    .rgb,
            ),
            (DrawingFormat::Fill, false, "solid") => {
                self.require_drawing_edit(sheet)?;
                let fill = drawing_fill(shape)?;
                let primary = match fill {
                    Fill::Solid(_) => return Ok(Some(Value::Empty)),
                    Fill::Pattern { foreground, .. } => *foreground,
                    Fill::Linear { stops, .. }
                    | Fill::TileLinear { stops, .. }
                    | Fill::Path { stops, .. } => {
                        stops.first().map_or(Color::WHITE, |stop| stop.color)
                    }
                    _ => Color::WHITE,
                };
                self.write_worksheet_shape_command(sheet, Command::SetFill {
                    slide: sheet,
                    shape: id,
                    fill: Fill::Solid(primary),
                })?;
                Value::Empty
            }
            (DrawingFormat::Fill, false, "type") => Value::Long(match drawing_fill(shape)? {
                Fill::None | Fill::Solid(_) => 1,
                Fill::Pattern { .. } => 2,
                Fill::Linear { .. } | Fill::TileLinear { .. } | Fill::Path { .. } => 3,
                Fill::TileImage { .. } => 4,
                Fill::Image(_) | Fill::Blip(_) => 6,
            }),
            (DrawingFormat::Fill, false, "transparency") => {
                Value::Single(1. - f32::from(solid_fill_color(drawing_fill(shape)?)?.alpha) / 255.)
            }
            (DrawingFormat::Line, false, "transparency") => Value::Single(
                1. - f32::from(drawing_stroke(shape)?.map_or(255, |stroke| stroke.color.alpha))
                    / 255.,
            ),
            (DrawingFormat::Line, false, "weight") => Value::Single(
                drawing_stroke(shape)?.map_or(EMU_PER_POINT, |stroke| stroke.width) as f32
                    / EMU_PER_POINT as f32,
            ),
            (DrawingFormat::Line, false, "dashstyle") => {
                let dash = drawing_stroke(shape)?.map_or(1, |stroke| {
                    DASHES
                        .iter()
                        .position(|&(_, pattern, cap)| {
                            pattern == stroke.dash && cap.is_none_or(|cap| cap == stroke.cap)
                        })
                        .map_or(-2, |index| index as i32 + 1)
                });
                Value::Long(dash)
            }
            _ => return Ok(None),
        };
        Ok(Some(value))
    }

    fn set_drawing_format_member(
        &mut self,
        object: Object,
        member: &str,
        args: &[Value],
        value: Value,
    ) -> Result<(), HostError> {
        let Object::Format(sheet, id, format, color) = object else {
            unreachable!()
        };
        if !args.is_empty() {
            return Err(HostError::new(
                450,
                "Drawing format properties take no arguments",
            ));
        }
        self.require_drawing_edit(sheet)?;
        let shape = self
            .drawing_slide(sheet)?
            .shape(id)
            .ok_or_else(missing_shape)?;
        let alpha = |value: &Value| {
            let transparency = format_number(value)?;
            if !(0. ..=1.).contains(&transparency) {
                return Err(HostError::new(1004, "Transparency must be between 0 and 1"));
            }
            Ok(((1. - transparency) * 255.).round() as u8)
        };
        let command = match format {
            DrawingFormat::Fill => {
                let mut fill = solid_fill_color(drawing_fill(shape)?)?;
                match (color, member) {
                    (true, "rgb") => fill.rgb = from_color_long(&value)?,
                    (false, "transparency") => fill.alpha = alpha(&value)?,
                    _ => {
                        return Err(HostError::new(
                            438,
                            "Unsupported writable FillFormat property",
                        ));
                    }
                }
                Command::SetFill {
                    slide: sheet,
                    shape: id,
                    fill: Fill::Solid(fill),
                }
            }
            DrawingFormat::Line => {
                let mut stroke = drawing_stroke(shape)?
                    .cloned()
                    .unwrap_or_else(|| Stroke::solid(Color::BLACK, EMU_PER_POINT));
                match (color, member) {
                    (true, "rgb") => {
                        stroke.color.rgb = from_color_long(&value)?;
                        stroke.fill = None;
                    }
                    (false, "transparency") => {
                        if stroke.fill.is_some() {
                            return Err(HostError::new(
                                438,
                                "Transparency requires a solid line color",
                            ));
                        }
                        stroke.color.alpha = alpha(&value)?;
                    }
                    (false, "weight") => {
                        let weight = format_number(&value)?;
                        if !(0. ..=1584.).contains(&weight) {
                            return Err(HostError::new(1004, "Invalid line weight in points"));
                        }
                        stroke.width = (weight * EMU_PER_POINT as f64).round() as i64;
                    }
                    (false, "dashstyle") => {
                        let index = required_long(&value)?
                            .checked_sub(1)
                            .and_then(|index| usize::try_from(index).ok());
                        let Some(&(_, dash, cap)) = index.and_then(|index| DASHES.get(index))
                        else {
                            return Err(HostError::new(1004, "Invalid line dash style"));
                        };
                        stroke.dash = dash;
                        stroke.dashed = dash != LineDash::Solid;
                        if let Some(cap) = cap {
                            stroke.cap = cap;
                        }
                    }
                    _ => {
                        return Err(HostError::new(
                            438,
                            "Unsupported writable LineFormat property",
                        ));
                    }
                }
                Command::SetStroke {
                    slide: sheet,
                    shape: id,
                    stroke: Some(stroke),
                }
            }
        };
        self.write_worksheet_shape_command(sheet, command)
    }

    fn drawing_text_member(
        &mut self,
        object: Object,
        name: &str,
        args: &[Value],
    ) -> Result<Option<Value>, HostError> {
        let (sheet, id) = match object {
            Object::TextFrame(sheet, id) | Object::Characters(sheet, id, ..) => (sheet, id),
            _ => unreachable!(),
        };
        let shape = self
            .drawing_slide(sheet)?
            .shape(id)
            .ok_or_else(missing_shape)?;
        let body = shape.text_body().ok_or_else(missing_shape)?;
        let value = match (object, name, args) {
            (_, "application", []) => Value::Object(APPLICATION_OBJECT),
            (_, "creator", []) => Value::Long(XL_CREATOR_CODE),
            (Object::TextFrame(..), "parent", []) => {
                self.ranges.shapes.register(Object::Shape(sheet, id))?
            }
            (Object::TextFrame(..), "characters", args) => {
                if args.len() > 2 {
                    return Err(HostError::new(450, "Characters takes Start and Length"));
                }
                let start = args
                    .first()
                    .filter(|value| **value != Value::Missing)
                    .map(required_long)
                    .transpose()?
                    .unwrap_or(1);
                let length = args
                    .get(1)
                    .filter(|value| **value != Value::Missing)
                    .map(required_long)
                    .transpose()?;
                if start < 1 || length.is_some_and(|length| length < 0) {
                    return Err(HostError::new(1004, "Invalid Characters range"));
                }
                let start = (start - 1) as usize;
                let length = length.map(|length| length as usize);
                text_character_bounds(&body.text(), start, length)?;
                self.ranges
                    .shapes
                    .register(Object::Characters(sheet, id, start, length))?
            }
            (Object::Characters(_, _, start, length), "text" | "caption" | "count", []) => {
                let text = body.text();
                let (start, end) = text_character_bounds(&text, start, length)?;
                let text: String = text.chars().skip(start).take(end - start).collect();
                if name == "count" {
                    Value::Long(text.encode_utf16().count() as i32)
                } else {
                    Value::Text(text)
                }
            }
            (Object::Characters(..), "parent", []) => {
                self.ranges.shapes.register(Object::TextFrame(sheet, id))?
            }
            _ => return Ok(None),
        };
        Ok(Some(value))
    }

    fn add_drawing_shape(
        &mut self,
        sheet: SlideId,
        text_box: bool,
        args: &[Value],
    ) -> Result<Value, HostError> {
        let [kind, left, top, width, height] = args else {
            return Err(HostError::new(
                if args.len() < 5 { 449 } else { 450 },
                "Drawing creation requires a type or orientation and four dimensions",
            ));
        };
        if args.contains(&Value::Missing) {
            return Err(HostError::new(
                449,
                "A required drawing argument is missing",
            ));
        }
        self.require_drawing_edit(sheet)?;
        if self.ranges.shapes.values.len() == MAX_RANGE_OBJECTS {
            return Err(HostError::new(28, "VBA Shape object limit exceeded"));
        }
        let (preset, title, vertical) = if text_box {
            let orientation = required_long(kind)?;
            if !matches!(orientation, 1 | 4) {
                return Err(HostError::new(1004, "TextBox orientation is unavailable"));
            }
            (None, "TextBox", orientation == 4)
        } else {
            let (preset, title) = preset(kind)?;
            (Some(preset), title, false)
        };
        let slide = self.drawing_slide(sheet)?;
        let origin = worksheet_origin(slide);
        let mut frame = EmuRect::new(origin.x, origin.y, EMU_PER_POINT, EMU_PER_POINT);
        for (name, value) in [
            ("left", left),
            ("top", top),
            ("width", width),
            ("height", height),
        ] {
            frame = drawing_frame(name, frame, origin, value.clone())?;
        }
        let id = self.document.ids().new_shape_id();
        let shape = if let Some(preset) = preset {
            crate::shell::shape_items::new_shape(id, preset, frame)
        } else {
            let mut shape = Shape::text_box(id, frame, "");
            shape
                .text_body_mut()
                .expect("new TextBox has a text body")
                .vertical = vertical;
            shape
        };
        self.insert_drawing(sheet, shape, title, None)
    }

    fn add_drawing_line(&mut self, sheet: SlideId, args: &[Value]) -> Result<Value, HostError> {
        let [start_x, start_y, end_x, end_y] = args else {
            return Err(HostError::new(
                if args.len() < 4 { 449 } else { 450 },
                "Shapes.AddLine requires four endpoint coordinates",
            ));
        };
        if args.contains(&Value::Missing) {
            return Err(HostError::new(449, "A required line coordinate is missing"));
        }
        self.require_drawing_edit(sheet)?;
        if self.ranges.shapes.values.len() == MAX_RANGE_OBJECTS {
            return Err(HostError::new(28, "VBA Shape object limit exceeded"));
        }
        let origin = worksheet_origin(self.drawing_slide(sheet)?);
        let endpoint = |x: &Value, y: &Value| {
            let frame = drawing_frame("left", EmuRect::default(), origin, x.clone())?;
            drawing_frame("top", frame, origin, y.clone())
        };
        let start = endpoint(start_x, start_y)?;
        let end = endpoint(end_x, end_y)?;
        let frame = EmuRect::new(
            start.x.min(end.x),
            start.y.min(end.y),
            (end.x - start.x).abs(),
            (end.y - start.y).abs(),
        );
        let id = self.document.ids().new_shape_id();
        let shape =
            crate::shell::shape_items::new_line(id, frame, start.x > end.x, start.y > end.y, false);
        self.insert_drawing(sheet, shape, "Line", None)
    }

    fn add_drawing_picture(
        &mut self,
        sheet: SlideId,
        arguments: &[Value],
    ) -> Result<Value, HostError> {
        const MAX_BYTES: usize = 8 * 1024 * 1024;
        const MAX_PIXELS: u64 = 16 * 1024 * 1024;
        let [filename, linked, saved, left, top, width, height] = arguments else {
            return Err(HostError::new(
                if arguments.len() < 7 { 449 } else { 450 },
                "Shapes.AddPicture takes seven arguments",
            ));
        };
        if arguments.contains(&Value::Missing) {
            return Err(HostError::new(
                449,
                "A required AddPicture argument is missing",
            ));
        }
        let Value::Text(path) = filename else {
            return Err(HostError::new(13, "AddPicture requires a filename"));
        };
        if address_flag(Some(linked), false)? || !address_flag(Some(saved), true)? {
            return Err(HostError::new(
                1004,
                "This workbook supports embedded pictures without a file link",
            ));
        }
        self.require_drawing_edit(sheet)?;
        if self.ranges.shapes.values.len() == MAX_RANGE_OBJECTS {
            return Err(HostError::new(28, "VBA Shape object limit exceeded"));
        }
        let input = workbook_input::open(self.book_path.as_deref(), path)?;
        if input.length as usize > MAX_BYTES {
            return Err(HostError::new(481, "Picture exceeds the input size limit"));
        }
        let mut bytes = Vec::with_capacity(input.length as usize);
        input
            .reader
            .take((MAX_BYTES + 1) as u64)
            .read_to_end(&mut bytes)
            .map_err(|_| HostError::new(75, "Cannot read the worksheet picture"))?;
        if bytes.len() > MAX_BYTES {
            return Err(HostError::new(481, "Picture exceeds the input size limit"));
        }
        let written = self.drawing_media_bytes + bytes.len();
        if written > 4 * MAX_BYTES {
            return Err(HostError::new(28, "VBA embedded picture budget exceeded"));
        }
        let format = MediaFormat::from_path(path);
        let (pixels_x, pixels_y) =
            crate::shell::shape_items::validated_picture_size(format, &bytes)
                .filter(|&(width, height)| u64::from(width) * u64::from(height) <= MAX_PIXELS)
                .ok_or_else(|| HostError::new(481, "Invalid worksheet picture"))?;
        let origin = worksheet_origin(self.drawing_slide(sheet)?);
        let mut frame = EmuRect::new(origin.x, origin.y, EMU_PER_POINT, EMU_PER_POINT);
        let picture_size = |argument: &Value, original| -> Result<Value, HostError> {
            if format_number(argument)? == -1. {
                Ok(Value::Double(f64::from(original) * 0.75))
            } else {
                Ok(argument.clone())
            }
        };
        for (property, value) in [
            ("left", left.clone()),
            ("top", top.clone()),
            ("width", picture_size(width, pixels_x)?),
            ("height", picture_size(height, pixels_y)?),
        ] {
            frame = drawing_frame(property, frame, origin, value)?;
        }
        let ids = self.document.ids();
        let media = Media {
            id: ids.new_media_id(),
            format,
            data: bytes.into(),
        };
        let shape = Shape::new(
            ids.new_shape_id(),
            frame,
            ShapeKind::Picture(Picture::plain(media.id)),
        );
        let result = self.insert_drawing(sheet, shape, "Picture", Some(media))?;
        self.drawing_media_bytes = written;
        Ok(result)
    }

    fn insert_drawing(
        &mut self,
        sheet: SlideId,
        shape: Shape,
        title: &str,
        media: Option<Media>,
    ) -> Result<Value, HostError> {
        let slide = self.drawing_slide(sheet)?;
        let names: std::collections::BTreeSet<_> = drawing_shapes(slide)
            .map(|shape| drawing_name(slide, shape).to_lowercase())
            .collect();
        let name = (1..)
            .map(|index| format!("{title} {index}"))
            .find(|name| !names.contains(&name.to_lowercase()))
            .ok_or_else(missing_shape)?;
        let index = slide.shapes.len();
        let id = shape.id;
        let mut commands = Vec::with_capacity(3);
        if let Some(media) = media {
            commands.push(Command::InsertMedia(media));
        }
        commands.extend([
            Command::InsertShape {
                slide: sheet,
                shapes: vec![(index, shape)],
            },
            Command::SetShapeName {
                slide: sheet,
                shape: id,
                name,
            },
        ]);
        self.write_worksheet_shape_command(sheet, Command::Batch(commands))?;
        self.ranges.shapes.register(Object::Shape(sheet, id))
    }

    fn order_drawing(
        &mut self,
        sheet: SlideId,
        id: ShapeId,
        direction: i32,
    ) -> Result<(), HostError> {
        self.require_drawing_edit(sheet)?;
        let slide = self.drawing_slide(sheet)?;
        let objects: Vec<_> = slide
            .shapes
            .iter()
            .enumerate()
            .filter(|(_, shape)| not_grid(shape) && !slide.is_attached(shape.id))
            .collect();
        let current = objects
            .iter()
            .position(|(_, shape)| shape.id == id)
            .ok_or_else(missing_shape)?;
        let target = match direction {
            0 => objects.len() - 1,
            1 => 0,
            2 => (current + 1).min(objects.len() - 1),
            3 => current.saturating_sub(1),
            _ => return Err(HostError::new(1004, "Invalid worksheet ZOrder command")),
        };
        if current == target {
            return Ok(());
        }
        let index = if target < current {
            objects[target].0
        } else {
            let after_target = objects
                .get(target + 1)
                .map_or(slide.shapes.len(), |(i, _)| *i);
            let after_current = objects
                .get(current + 1)
                .map_or(slide.shapes.len(), |(i, _)| *i);
            after_target - (after_current - objects[current].0)
        };
        self.write_worksheet_shape_command(sheet, Command::MoveShape {
            slide: sheet,
            shape: id,
            index,
        })
    }

    pub(super) fn set_shape_member(
        &mut self,
        object: Object,
        name: &str,
        args: &[Value],
        value: Value,
    ) -> Result<(), HostError> {
        if let Object::Range(sheet, index) = object
            && matches!(name, "visible" | "lockaspectratio")
        {
            if !args.is_empty() {
                return Err(HostError::new(450, "ShapeRange property takes no arguments"));
            }
            self.require_drawing_edit(sheet)?;
            let enabled = match value {
                Value::Boolean(enabled) => enabled,
                _ => match required_long(&value)? {
                    -1 => true,
                    0 => false,
                    _ => return Err(HostError::new(1004, "Invalid ShapeRange property value")),
                },
            };
            let slide = self.drawing_slide(sheet)?;
            let commands: Vec<_> = self.shape_range_ids(sheet, index)?.into_iter()
                .filter_map(|shape| {
                    if name == "visible" {
                        let hidden = !enabled;
                        (slide.hidden_shapes.contains(&shape) != hidden)
                            .then_some(Command::SetShapeHidden { slide: sheet, shape, hidden })
                    } else {
                        (slide.aspect_locked.contains(&shape) != enabled)
                            .then_some(Command::SetAspectLocked { slide: sheet, shape, locked: enabled })
                    }
                })
                .collect();
            let count = commands.len();
            if count > MAX_CELL_WRITES - self.writes {
                return Err(HostError::new(28, "VBA shape write limit exceeded"));
            }
            if count != 0 {
                self.write_worksheet_shape_command(sheet, Command::Batch(commands))?;
                self.writes += count - 1;
            }
            return Ok(());
        }
        if matches!(object, Object::Format(..)) {
            return self.set_drawing_format_member(object, name, args, value);
        }
        if let Object::Characters(sheet, id, start, length) = object {
            if !matches!(name, "text" | "caption") {
                return Err(HostError::new(
                    438,
                    "Characters property is read-only or unsupported",
                ));
            }
            if !args.is_empty() {
                return Err(HostError::new(450, "Characters.Text takes no arguments"));
            }
            self.require_drawing_edit(sheet)?;
            let body = self
                .drawing_slide(sheet)?
                .shape(id)
                .and_then(Shape::text_body)
                .ok_or_else(missing_shape)?;
            let original = body.text();
            let (at, end) = text_character_bounds(&original, start, length)?;
            let insert = text(value)?;
            let removed_bytes: usize = original
                .chars()
                .skip(at)
                .take(end - at)
                .map(char::len_utf8)
                .sum();
            if original.len() - removed_bytes + insert.len() > MAX_CELL_TEXT_BYTES {
                return Err(HostError::new(14, "Shape text exceeds the edit budget"));
            }
            return self.write_worksheet_shape_command(sheet, Command::ReplaceTextRange {
                slide: sheet,
                shape: id,
                at,
                remove: end - at,
                insert,
            });
        }
        let Object::Shape(sheet, id) = object else {
            return Err(HostError::new(
                438,
                "Shapes collection properties are read-only",
            ));
        };
        if !args.is_empty() {
            return Err(HostError::new(450, "Shape properties take no arguments"));
        }
        self.require_drawing_edit(sheet)?;
        let slide = self.drawing_slide(sheet)?;
        let shape = slide
            .shape(id)
            .filter(|shape| not_grid(shape))
            .ok_or_else(missing_shape)?;
        let command = match name {
            "name" => {
                let name = text(value)?;
                if name.is_empty()
                    || drawing_shapes(slide).any(|shape| {
                        shape.id != id && drawing_name(slide, shape).eq_ignore_ascii_case(&name)
                    })
                {
                    return Err(HostError::new(1004, "Invalid or duplicate Shape name"));
                }
                Command::SetShapeName {
                    slide: sheet,
                    shape: id,
                    name,
                }
            }
            "title" | "alternativetext" => {
                let mut alt_text = slide.shape_alt_texts.get(&id).cloned().unwrap_or_default();
                *if name == "title" {
                    &mut alt_text.title
                } else {
                    &mut alt_text.description
                } = text(value)?;
                Command::SetShapeAltText {
                    slide: sheet,
                    shape: id,
                    alt_text,
                }
            }
            "lockaspectratio" => Command::SetAspectLocked {
                slide: sheet,
                shape: id,
                locked: address_flag(Some(&value), false)?,
            },
            "left" | "top" | "width" | "height" => {
                let origin = worksheet_origin(slide);
                let old = shape.frame;
                let mut frame = drawing_frame(name, old, origin, value)?;
                if slide.aspect_locked.contains(&id) && old.width > 0 && old.height > 0 {
                    let paired = match name {
                        "width" => Some(("height", frame.width as f64 * old.height as f64 / old.width as f64)),
                        "height" => Some(("width", frame.height as f64 * old.width as f64 / old.height as f64)),
                        _ => None,
                    };
                    if let Some((name, emu)) = paired {
                        frame = drawing_frame(name, frame, origin, Value::Double(emu / EMU_PER_POINT as f64))?;
                    }
                }
                Command::SetFrame {
                    slide: sheet,
                    frames: vec![(id, frame)],
                    with_attached: true,
                }
            }
            "rotation" => {
                let degrees = value
                    .worksheet_number()
                    .or_else(|| match value {
                        Value::Text(text) => text.trim().parse().ok(),
                        _ => None,
                    })
                    .filter(|degrees| degrees.is_finite())
                    .ok_or_else(|| HostError::new(13, "Shape rotation requires a number"))?;
                let rotation = ((degrees.rem_euclid(360.) * 60_000.).round() as i32) % 21_600_000;
                Command::SetTransform {
                    slide: sheet,
                    shape: id,
                    rotation,
                    flip_h: shape.flip_h,
                    flip_v: shape.flip_v,
                }
            }
            "visible" => Command::SetShapeHidden {
                slide: sheet,
                shape: id,
                hidden: !address_flag(Some(&value), false)?,
            },
            "placement" => {
                let placement = match required_long(&value)? {
                    1 => ObjectPlacement::MoveAndSize,
                    2 => ObjectPlacement::MoveOnly,
                    3 => ObjectPlacement::Free,
                    _ => return Err(HostError::new(1004, "Invalid shape placement")),
                };
                Command::SetShapePlacement {
                    slide: sheet,
                    shape: id,
                    placement,
                }
            }
            "autoshapetype" => {
                let ShapeKind::Auto(auto) = &shape.kind else {
                    return Err(missing_shape());
                };
                let mut updated = auto.clone();
                updated.geometry =
                    ibis_formats::preset_geometry(preset(&value)?.0).ok_or_else(missing_shape)?;
                Command::SetShapeKind {
                    slide: sheet,
                    shape: id,
                    kind: Box::new(ShapeKind::Auto(updated)),
                }
            }
            _ => {
                return Err(HostError::new(
                    438,
                    "Shape property is read-only or unsupported",
                ));
            }
        };
        self.write_worksheet_shape_command(sheet, command)
    }
}

#[cfg(test)]
mod tests {
    use super::*;
    use ibis_doc_model::Document;

    #[test]
    fn vba_text_frame_changes_character_ranges_by_utf16_position() {
        let opened =
            ibis_formats::open(ibis_formats::blank_file(ibis_formats::Kind::Workbook).unwrap())
                .unwrap();
        let mut document = Document::new(opened.presentation);
        let sheet = document.presentation().slides[0].id;
        let output = super::super::run_workbook_macro(
            &mut document,
            sheet,
            r#"
Sub WriteDrawingText()
    Dim caption As Shape, part As Characters
    Set caption = ActiveSheet.Shapes.AddTextbox(msoTextOrientationHorizontal, 20, 10, 92, 25)
    caption.TextFrame.Characters.Text = "A😀売上"
    Set part = caption.TextFrame.Characters(Length:=2, Start:=2)
    Debug.Print part.Text, part.Count
    part.Text = "Q1"
    Debug.Print caption.TextFrame.Characters.Text, caption.Type
    On Error Resume Next
    Set part = caption.TextFrame.Characters(Start:=100)
    Debug.Print Err.Number
End Sub
"#,
            "WriteDrawingText",
            &[],
        )
        .unwrap()
        .immediate_output;
        assert_eq!(output, ["😀\t2", "AQ1売上\t17", "1004"]);
        let saved = opened
            .source
            .save(document.presentation(), Default::default())
            .unwrap();
        let reopened = ibis_formats::open(saved).unwrap();
        let textbox = drawing_shapes(&reopened.presentation.slides[0])
            .next()
            .unwrap();
        assert_eq!(textbox.text_body().unwrap().text(), "AQ1売上");
        assert_eq!(
            text_character_bounds("A😀売上", 1, Some(2)).unwrap(),
            (1, 2)
        );
        assert!(text_character_bounds("A😀売上", 2, Some(1)).is_err());
        assert!(text_character_bounds("A😀売上", 1, Some(1)).is_err());
    }

    #[test]
    fn vba_hidden_drawing_comparison_probe_runs_in_the_host() {
        let source = include_str!(
            "../../../ibis-vba/tests/fixtures/hidden_worksheet_drawings.bas"
        );
        let mut document = Document::new(ibis_formats::blank(ibis_formats::Kind::Workbook));
        let sheet = document.presentation().slides[0].id;
        let run = crate::vba_host::run_workbook_macro(
            &mut document,
            sheet,
            source,
            "SetUpHiddenWorksheetDrawings",
            &[],
        )
        .unwrap();
        assert_eq!(
            run.immediate_output,
            [
                "After hide\t2\t1",
                "Update hidden shape\t0",
                "Add hidden shape\t0",
                "Visibility and shape count\t2\t2",
                "OriginalBox\t35\t19\t76\t88\t20",
                "AlternativeText\tDrawing before hide\tAspect lock\t-1\tVisible\t-1",
                "AddedWhileHidden\t4\t5\t6\t7\t0",
                "AlternativeText\t\tAspect lock\t0\tVisible\t0",
            ],
        );
        let trace = crate::vba_host::run_workbook_macro(
            &mut document, sheet, source, "TraceHiddenWorksheetStructure", &[],
        ).unwrap();
        assert_eq!(trace.immediate_output, [
            "Copy\t2\t2\t1", "Shape left\t35\t55", "Move\t2\t2", "Delete\t0\t2",
        ]);
    }

    #[test]
    fn vba_hides_and_copies_worksheet_without_flattening_drawing_groups() {
        let bytes = ibis_formats::blank_file(ibis_formats::Kind::Workbook).unwrap();
        let opened = ibis_formats::open(bytes).unwrap();
        let mut document = Document::new(opened.presentation);
        let sheet = document.presentation().slides[0].id;
        let code = r#"
Sub PrepareDrawing()
    Dim drawing As Shape
    Set drawing = Worksheets(1).Shapes.AddShape(msoShapeRectangle, 10, 10, 20, 20)
End Sub
"#;
        crate::vba_host::run_workbook_macro(&mut document, sheet, code, "PrepareDrawing", &[]).unwrap();
        let saved = opened.source.save(document.presentation(), Default::default()).unwrap();
        let mut package = ibis_ooxml::Package::open(saved).unwrap();
        let drawing = "xl/drawings/drawing1.xml";
        let child = |id: u32, name: &str, x: u32| format!(r#"
<xdr:sp>
    <xdr:nvSpPr><xdr:cNvPr id="{id}" name="{name}"/><xdr:cNvSpPr/></xdr:nvSpPr>
    <xdr:spPr>
        <a:xfrm><a:off x="{x}" y="0"/><a:ext cx="100000" cy="100000"/></a:xfrm>
        <a:prstGeom prst="rect"><a:avLst/></a:prstGeom>
    </xdr:spPr>
</xdr:sp>"#);
        let first = child(2, "First in group", 0);
        let second = child(3, "Second in group", 100_000).replace(
            "name=\"Second in group\"/>",
            r#"name="Second in group"><a:hlinkClick r:id="rId1" tooltip="Source website"/><a:extLst><a:ext uri="{C183D7F6-B498-43B3-948B-1728B52AA6E4}"><adec:decorative xmlns:adec="http://schemas.microsoft.com/office/drawing/2016/11/main" val="1"/></a:ext></a:extLst></xdr:cNvPr>"#,
        );
        let group = format!(r#"
<xdr:wsDr xmlns:xdr="http://schemas.openxmlformats.org/drawingml/2006/spreadsheetDrawing"
          xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"
          xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">
    <xdr:absoluteAnchor>
        <xdr:pos x="100000" y="100000"/>
        <xdr:ext cx="200000" cy="100000"/>
        <xdr:grpSp>
            <xdr:nvGrpSpPr><xdr:cNvPr id="1" name="Native pair"/><xdr:cNvGrpSpPr/></xdr:nvGrpSpPr>
            <xdr:grpSpPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="200000" cy="100000"/>
                <a:chOff x="0" y="0"/><a:chExt cx="200000" cy="100000"/>
            </a:xfrm></xdr:grpSpPr>
            {first}
            <xdr:grpSp>
                <xdr:nvGrpSpPr><xdr:cNvPr id="4" name="Nested"/><xdr:cNvGrpSpPr/></xdr:nvGrpSpPr>
                <xdr:grpSpPr><a:xfrm><a:off x="100000" y="0"/><a:ext cx="100000" cy="100000"/>
                    <a:chOff x="100000" y="0"/><a:chExt cx="100000" cy="100000"/>
                </a:xfrm></xdr:grpSpPr>
                {second}
            </xdr:grpSp>
        </xdr:grpSp>
        <xdr:clientData/>
    </xdr:absoluteAnchor>
</xdr:wsDr>"#);
        package.set_bytes(drawing, group.as_bytes().to_vec());
        assert_eq!(package.add_relationship(
            drawing, "http://schemas.openxmlformats.org/officeDocument/2006/relationships/hyperlink",
            "https://example.org/", true,
        ).unwrap(), "rId1");
        let grouped = ibis_formats::open(package.save(Default::default()).unwrap()).unwrap();
        let mut document = Document::new(grouped.presentation);
        let first_sheet = document.presentation().slides[0].id;
        let groups = document.presentation().slides[0].groups.clone();
        assert_eq!(groups[0].name, "Native pair");
        assert_eq!(groups[0].leaf_shape_ids().len(), 2);
        assert!(!groups[0].has_unmodelled_children);
        let code = r#"
Sub HideGroup()
    Dim original As Worksheet, anchor As Worksheet
    Set original = Worksheets(1)
    Set anchor = Worksheets.Add(After:=original)
    original.Visible = xlSheetVeryHidden
    original.Copy After:=anchor
    Debug.Print original.Visible, Worksheets("Sheet1 (2)").Visible, ThisWorkbook.Worksheets.Count
End Sub
"#;
        let result = crate::vba_host::run_workbook_macro(&mut document, first_sheet, code, "HideGroup", &[]).unwrap();
        assert_eq!(result.immediate_output, ["2\t2\t3"]);
        let saved = grouped.source.save(document.presentation(), Default::default()).unwrap();
        let saved_package = ibis_ooxml::Package::open(saved.clone()).unwrap();
        assert_eq!(&*saved_package.read(drawing).unwrap(), group.as_bytes());
        let reread = ibis_formats::open(saved).unwrap();
        let book = reread.presentation.workbook.as_ref().unwrap();
        let canvas = |name| {
            &book.sheets.iter().find(|sheet| sheet.name == name).unwrap()
                .hidden.as_ref().unwrap().detached_worksheet.as_ref().unwrap().canvas
        };
        let original = canvas("Sheet1");
        let duplicate = canvas("Sheet1 (2)");
        assert_eq!(original.groups[0].name, "Native pair");
        assert_eq!(duplicate.groups[0].name, "Native pair");
        let ibis_doc_model::GroupMember::Group(nested) = &duplicate.groups[0].children[1] else {
            panic!("expected nested drawing group");
        };
        assert_eq!(nested.name, "Nested");
        let original_ids = original.groups[0].leaf_shape_ids();
        let copied_ids = duplicate.groups[0].leaf_shape_ids();
        assert_eq!(original_ids.len(), 2);
        assert_eq!(copied_ids.len(), 2);
        let linked = copied_ids[1];
        assert_eq!(duplicate.shape_links[&linked], ibis_doc_model::SlideLink::Url("https://example.org/".into()));
        assert_eq!(duplicate.shape_link_tooltips[&linked], "Source website");
        assert!(duplicate.decorative_shapes.contains(&linked));
        for (before, after) in original_ids.into_iter().zip(copied_ids) {
            assert_ne!(before, after);
            assert_eq!(original.shape(before).unwrap().frame, duplicate.shape(after).unwrap().frame);
            assert_eq!(original.shape_names[&before], duplicate.shape_names[&after]);
        }

        let mut document = Document::new(reread.presentation);
        let visible = document.presentation().slides[0].id;
        let delete = r#"
Sub RemoveLeaf()
    Worksheets("Sheet1 (2)").Shapes("Second in group").Delete
End Sub
"#;
        crate::vba_host::run_workbook_macro(&mut document, visible, delete, "RemoveLeaf", &[]).unwrap();
        let saved = reread.source.save(document.presentation(), Default::default()).unwrap();
        let removed = ibis_formats::read(&saved).unwrap();
        let copied = removed.workbook.as_deref().unwrap().sheets.iter()
            .find(|sheet| sheet.name == "Sheet1 (2)").unwrap();
        let canvas = &copied.hidden.as_ref().unwrap().detached_worksheet.as_ref().unwrap().canvas;
        assert_eq!(canvas.groups[0].children.len(), 1);
        assert_eq!(canvas.shape_names[&canvas.groups[0].leaf_shape_ids()[0]], "First in group");
    }

    #[test]
    fn vba_shape_range_visibility_updates_hidden_worksheet_drawings_together() {
        let mut document = Document::new(ibis_formats::blank(ibis_formats::Kind::Workbook));
        let active = document.presentation().slides[0].id;
        let source = r#"
Sub Seed()
    Dim sheet As Worksheet, shape As Shape
    Set sheet = Worksheets.Add(After:=Worksheets(1))
    sheet.Name = "Hidden"
    Set shape = sheet.Shapes.AddShape(msoShapeRectangle, 10, 10, 10, 10)
    shape.Name = "First"
    shape.LockAspectRatio = msoTrue
    Set shape = sheet.Shapes.AddShape(msoShapeRectangle, 25, 10, 10, 10)
    shape.Name = "Second"
    shape.Visible = msoFalse
    sheet.Visible = xlSheetVeryHidden
End Sub
Sub Inspect()
    Dim members As ShapeRange
    Set members = Worksheets("Hidden").Shapes.Range(Array("First", "Second"))
    Debug.Print members.Visible, members.Item(1).Visible, members.Item(2).Visible, members.LockAspectRatio
End Sub
Sub HideBoth()
    Worksheets("Hidden").Shapes.Range(Array("First", "Second")).Visible = msoFalse
End Sub
Sub ShowBoth()
    With Worksheets("Hidden").Shapes.Range(Array("First", "Second"))
        .Visible = msoTrue
        .LockAspectRatio = msoTrue
        .Item(2).Width = 20
        Debug.Print .Item(2).Height
    End With
End Sub
"#;
        let run = |document: &mut Document, procedure| {
            crate::vba_host::run_workbook_macro(document, active, source, procedure, &[]).unwrap()
        };
        run(&mut document, "Seed");
        assert_eq!(run(&mut document, "Inspect").immediate_output, ["-2\t-1\t0\t-2"]);
        run(&mut document, "HideBoth");
        assert_eq!(run(&mut document, "Inspect").immediate_output, ["0\t0\t0\t-2"]);
        assert_eq!(run(&mut document, "ShowBoth").immediate_output, ["20"]);
        assert_eq!(run(&mut document, "Inspect").immediate_output, ["-1\t-1\t-1\t-1"]);
        assert!(document.undo());
        assert_eq!(run(&mut document, "Inspect").immediate_output, ["0\t0\t0\t-2"]);
        assert!(document.undo());
        assert_eq!(run(&mut document, "Inspect").immediate_output, ["-2\t-1\t0\t-2"]);
    }

    #[test]
    fn vba_copy_preserves_a_hidden_worksheet_and_gives_drawings_distinct_ids() {
        let opened = ibis_formats::open(ibis_formats::blank_file(ibis_formats::Kind::Workbook).unwrap()).unwrap();
        let mut document = Document::new(opened.presentation);
        let sheet = document.presentation().slides[0].id;
        let source = r#"
Sub Main()
    Dim template As Worksheet, copied As Worksheet, badge As Shape
    Set template = Worksheets.Add(After:=Worksheets(1))
    template.Name = "Template"
    template.Range("A1").Value2 = 42
    Set badge = template.Shapes.AddShape(msoShapeRectangle, 10, 20, 30, 40)
    badge.Name = "Badge"
    badge.Visible = msoFalse
    template.Visible = xlSheetVeryHidden
    template.Copy After:=template
    Set copied = Worksheets(2)
    Debug.Print ActiveSheet.Name, copied.Name, copied.Visible, Worksheets(3).Name
    Debug.Print copied.Shapes("Badge") Is badge, copied.Shapes("Badge").Visible
    copied.Shapes("Badge").Left = 50
    Debug.Print copied.Range("A1").Value2, badge.Left, copied.Shapes("Badge").Left
    template.Move Before:=Worksheets(1)
    Debug.Print ActiveSheet.Name, Worksheets(1).Name, template.Visible, template.Shapes("Badge") Is badge
End Sub
Sub DeleteCopy()
    Application.DisplayAlerts = False
    Debug.Print Worksheets("Template (2)").Delete, ActiveSheet.Name, Worksheets.Count
End Sub
"#;
        let result = crate::vba_host::run_workbook_macro(&mut document, sheet, source, "Main", &[]).unwrap();
        assert_eq!(result.immediate_output, [
            "Sheet1\tTemplate (2)\t2\tTemplate", "False\t0", "42\t10\t50", "Sheet1\tTemplate\t2\tTrue",
        ]);
        let saved = opened.source.save(document.presentation(), ibis_formats::SaveOptions::default()).unwrap();
        let reopened = ibis_formats::open(saved).unwrap();
        let book = reopened.presentation.workbook.as_deref().unwrap();
        for (index, left) in [(0, 10.), (2, 50.)] {
            let entry = &book.sheets[index];
            assert_eq!(entry.state, ibis_doc_model::SheetState::VeryHidden);
            let canvas = &entry.hidden.as_ref().unwrap().detached_worksheet.as_ref().unwrap().canvas;
            let shape = drawing_shapes(canvas).next().unwrap();
            assert!(canvas.hidden_shapes.contains(&shape.id));
            assert_eq!(shape.frame.x as f64 / 12700., left);
        }
        let mut reloaded = Document::new(reopened.presentation);
        let active = reloaded.presentation().slides[0].id;
        let removed = crate::vba_host::run_workbook_macro(&mut reloaded, active, source, "DeleteCopy", &[]).unwrap();
        assert_eq!(removed.immediate_output, ["True\tSheet1\t2"]);
        assert!(reloaded.undo());
        let book = reloaded.presentation().workbook.as_deref().unwrap();
        assert_eq!(book.sheets[2].name, "Template (2)");
        assert_eq!(book.sheets[2].state, ibis_doc_model::SheetState::VeryHidden);
        assert!(document.undo());
        assert_eq!(document.presentation().workbook.as_deref().unwrap().sheets.len(), 1);
    }

    #[test]
    fn vba_very_hidden_sheet_preserves_drawings_and_project_across_xlsm_saves() {
        let source = r#"
Sub HideDrawings()
    Dim sheet As Worksheet, badge As Shape
    Set sheet = Worksheets.Add(After:=Worksheets(1))
    sheet.Name = "Drawings"
    Set badge = sheet.Shapes.AddShape(msoShapeRectangle, 10, 20, 30, 40)
    badge.Name = "Badge"
    badge.AlternativeText = "drawing on a hidden sheet"
    badge.Rotation = 30
    sheet.Visible = xlSheetVeryHidden
    badge.Left = 16
    badge.Placement = xlFreeFloating
    badge.LockAspectRatio = msoTrue
    badge.Width = 60
    Dim second As Shape
    Set second = sheet.Shapes.AddShape(msoShapeRectangle, 60, 20, 30, 40)
    second.Name = "Second"
    second.Placement = xlFreeFloating
    second.Rotation = 90
    second.Visible = msoFalse
    sheet.Range("B2").Value2 = 51
    Debug.Print ActiveSheet.Name, sheet.Shapes("Badge") Is badge
End Sub
Sub RestoreDrawings()
    Dim sheet As Worksheet, badge As Shape
    Set sheet = Worksheets("Drawings")
    Debug.Print sheet.Visible, sheet.Shapes.Count
    Set badge = sheet.Shapes("Badge")
    sheet.Visible = True
    Debug.Print sheet.Shapes("Badge") Is badge, badge.Left, badge.Rotation
    Debug.Print badge.AlternativeText, sheet.Range("B2").Value2
    Debug.Print badge.LockAspectRatio, badge.Width, badge.Height
    badge.LockAspectRatio = msoFalse
    badge.Height = 40
    Debug.Print badge.LockAspectRatio, badge.Width, badge.Height
    Dim second As Shape
    Set second = sheet.Shapes("Second")
    Debug.Print second.Left, second.Top, second.Width, second.Height, second.Rotation, second.Visible
End Sub
"#;
        let blank = ibis_formats::open(
            ibis_formats::blank_file(ibis_formats::Kind::Workbook).unwrap(),
        ).unwrap();
        let folder = tempfile::tempdir().unwrap();
        let file = folder.path().join("HiddenDrawings.xlsm");
        crate::vba_inspector::save_new_project_copy(
            &blank.source, &blank.presentation, source, &file,
        ).unwrap();
        let opened = ibis_formats::open(std::fs::read(&file).unwrap()).unwrap();
        let original_project = opened.source.workbook_vba_project(4 * 1024 * 1024).unwrap().unwrap();
        let mut document = Document::new(opened.presentation);
        let anchor = document.presentation().slides[0].id;
        let run = crate::vba_host::run_workbook_macro(&mut document, anchor, source, "HideDrawings", &[]).unwrap();
        assert_eq!(run.immediate_output, ["Sheet1\tTrue"]);
        assert_eq!(document.presentation().slides.len(), 1);

        let hidden = document.presentation().workbook.as_ref().unwrap().sheets[1]
            .worksheet_id().unwrap();
        let restored = crate::vba_host::run_workbook_macro(&mut document, anchor, source, "RestoreDrawings", &[]).unwrap();
        let expected = [
            "2\t2", "True\t16\t30", "drawing on a hidden sheet\t51",
            "-1\t60\t80", "0\t60\t40", "60\t20\t30\t40\t90\t0",
        ];
        assert_eq!(restored.immediate_output, expected);
        assert!(document.presentation().slide(hidden).is_some());
        assert!(document.undo());
        let entry = &document.presentation().workbook.as_ref().unwrap().sheets[1];
        assert_eq!(entry.state, ibis_doc_model::SheetState::VeryHidden);
        assert_eq!(entry.worksheet_id(), Some(hidden));
        let grid = entry.hidden.as_ref().unwrap();
        assert_eq!(grid.cell(1, 1).unwrap().value, ibis_doc_model::CellValue::Number(51.));
        assert_eq!(drawing_shapes(&grid.detached_worksheet.as_ref().unwrap().canvas).count(), 2);

        let saved = opened.source.save(document.presentation(), Default::default()).unwrap();
        let reopened = ibis_formats::open(saved).unwrap();
        assert!(reopened.source.workbook_vba_project(4 * 1024 * 1024).unwrap().as_deref()
            == Some(original_project.as_slice()));
        let mut round_trip = Document::new(reopened.presentation);
        assert_eq!(round_trip.presentation().slides.len(), 1);
        let anchor = round_trip.presentation().slides[0].id;
        let restored = crate::vba_host::run_workbook_macro(&mut round_trip, anchor, source, "RestoreDrawings", &[]).unwrap();
        assert_eq!(restored.immediate_output, expected);
        let saved_visible = reopened.source.save(round_trip.presentation(), Default::default()).unwrap();
        let visible = ibis_formats::open(saved_visible).unwrap();
        assert_eq!(visible.presentation.slides.len(), 2);
        assert!(visible.source.workbook_vba_project(4 * 1024 * 1024).unwrap().as_deref()
            == Some(original_project.as_slice()));
        let canvas = &visible.presentation.slides[1];
        let badge = drawing_shapes(canvas).next().unwrap();
        assert_eq!(canvas.shape_alt_texts[&badge.id].description, "drawing on a hidden sheet");
        assert!(!canvas.aspect_locked.contains(&badge.id));
        assert_eq!((badge.frame.width, badge.frame.height), (60 * EMU_PER_POINT, 40 * EMU_PER_POINT));
    }

    #[test]
    fn vba_shapes_add_edit_lookup_and_round_trip_the_drawing() {
        let opened =
            ibis_formats::open(ibis_formats::blank_file(ibis_formats::Kind::Workbook).unwrap())
                .unwrap();
        let mut document = Document::new(opened.presentation);
        let sheet = document.presentation().slides[0].id;
        let invoke = super::super::run_workbook_macro;
        let result = invoke(&mut document, sheet, r#"
Sub Draw()
    Dim rect As Shape, oval As Shape, current As Shape, subset As ShapeRange
    Set rect = ActiveSheet.Shapes.AddShape(Type:=msoShapeRectangle, Width:=80, Height:=24, Top:=12, Left:=48)
    rect.Name = "Region box"
    rect.AlternativeText = "Quarterly sales"
    rect.Rotation = -25
    rect.Flip msoFlipHorizontal
    rect.Width = 91
    Set oval = ActiveSheet.Shapes.AddShape(msoShapeOval, 1, 2, 3, 4)
    Set subset = ActiveSheet.Shapes.Range(Array("Region box", 2))
    Debug.Print subset.Count, subset.Item(2) Is oval
    For Each current In subset
        Debug.Print current.Type
    Next
    ActiveSheet.Shapes.Range(2).Delete
    Debug.Print ActiveSheet.Shapes.Count, ActiveSheet.Shapes.Item("region box") Is rect
    Debug.Print rect.AutoShapeType, rect.Left, rect.Top, rect.Width, rect.Height
    Debug.Print rect.Rotation, rect.HorizontalFlip, rect.AlternativeText
    On Error Resume Next
    Set oval = ActiveSheet.Shapes.AddShape(msoShapeOval, 1, 2, -3, 4)
    Debug.Print Err.Number, ActiveSheet.Shapes.Count
End Sub
"#, "Draw", &[]).unwrap();
        assert_eq!(
            result.immediate_output,
            [
                "2\tTrue",
                "1",
                "1",
                "1\tTrue",
                "1\t48\t12\t91\t24",
                "335\t-1\tQuarterly sales",
                "1004\t1"
            ]
        );
        let saved = opened
            .source
            .save(document.presentation(), Default::default())
            .unwrap();
        let reopened = ibis_formats::open(saved).unwrap();
        let slide = &reopened.presentation.slides[0];
        let shapes: Vec<_> = drawing_shapes(slide).collect();
        assert_eq!(shapes.len(), 1);
        let shape = shapes[0];
        assert_eq!(drawing_name(slide, shape), "Region box");
        assert_eq!(shape.frame.width, 91 * EMU_PER_POINT);
        assert_eq!(shape.rotation, 335 * 60_000);
        assert!(shape.flip_h);
        assert_eq!(
            slide.shape_alt_texts[&shape.id].description,
            "Quarterly sales"
        );
        assert!(document.undo());
        assert_eq!(
            drawing_shapes(&document.presentation().slides[0]).count(),
            0
        );
    }
}
#[cfg(test)]
#[test]
fn vba_add_picture_embeds_source_bytes_and_undoes_media_insertion() {
    let workspace = tempfile::tempdir().unwrap();
    let source = workspace.path().join("Input.png");
    image::RgbImage::from_pixel(8, 12, image::Rgb([30, 70, 110]))
        .save(&source)
        .unwrap();
    let original = std::fs::read(&source).unwrap();
    let kind = ibis_formats::Kind::Workbook;
    let opened = ibis_formats::open(ibis_formats::blank_file(kind).unwrap()).unwrap();
    let mut document = ibis_doc_model::Document::new(opened.presentation);
    document.set_file(Some(
        workspace
            .path()
            .join("Example.xlsm")
            .to_string_lossy()
            .into_owned(),
    ));
    let sheet = document.presentation().slides[0].id;
    let evaluation = super::run_workbook_macro(&mut document, sheet, r#"
Sub InsertEmbedded()
    Dim picture As Shape
    Set picture = ActiveSheet.Shapes.AddPicture(Top:=9, FileName:="Input.png", Left:=12, LinkToFile:=False, SaveWithDocument:=True, Width:=-1, Height:=-1)
    Debug.Print picture.Type, picture.Width, picture.Height, ActiveSheet.Shapes.Count
    On Error Resume Next
    Set picture = ActiveSheet.Shapes.AddPicture("../Outside.png", False, True, 0, 0, -1, -1)
    Debug.Print Err.Number, ActiveSheet.Shapes.Count
End Sub
"#, "InsertEmbedded", &[]).unwrap();
    assert_eq!(evaluation.immediate_output, ["13\t6\t9\t1", "70\t1"]);
    let saved = opened
        .source
        .save(document.presentation(), Default::default())
        .unwrap();
    let restored = ibis_formats::open(saved).unwrap();
    let drawing = drawing_shapes(&restored.presentation.slides[0])
        .next()
        .unwrap();
    let ShapeKind::Picture(picture) = &drawing.kind else {
        panic!("The saved drawing must be an embedded picture")
    };
    assert_eq!(
        restored
            .presentation
            .media(picture.media)
            .unwrap()
            .data
            .as_ref(),
        original.as_slice()
    );
    assert!(document.undo());
    assert!(document.presentation().media.is_empty());
    assert_eq!(
        drawing_shapes(&document.presentation().slides[0]).count(),
        0
    );
}

#[cfg(test)]
#[test]
fn vba_add_line_and_z_order_preserve_geometry_and_order_after_reopen() {
    let kind = ibis_formats::Kind::Workbook;
    let opened = ibis_formats::open(ibis_formats::blank_file(kind).unwrap()).unwrap();
    let mut document = ibis_doc_model::Document::new(opened.presentation);
    let sheet = document.presentation().slides[0].id;
    let code = r#"
Sub Seed()
    Dim item As Shape
    Set item = ActiveSheet.Shapes.AddShape(msoShapeRectangle, 3, 4, 15, 16)
    item.Name = "First"
    Set item = ActiveSheet.Shapes.AddShape(msoShapeOval, 8, 9, 20, 21)
    item.Name = "Second"
End Sub

Sub OrderDrawings()
    Dim line As Shape
    Set line = ActiveSheet.Shapes.AddLine(EndY:=9, BeginX:=44, BeginY:=9, EndX:=11)
    With line.Line
        .Weight = 2.25
        .DashStyle = msoLineDashDotDot
        .ForeColor.RGB = RGB(50, 0, 128)
    End With
    ActiveSheet.Shapes("First").Fill.ForeColor.RGB = RGB(20, 100, 50)
    line.ZOrder ZOrderCmd:=msoSendToBack
    ActiveSheet.Shapes("First").ZOrder msoBringForward
    Debug.Print line.Type, line.Left, line.Top, line.Width, line.Height, line.HorizontalFlip
    Debug.Print line.ZOrderPosition, ActiveSheet.Shapes(2).Name, ActiveSheet.Shapes(3).Name
    Debug.Print line.Line.Weight, line.Line.DashStyle, line.Line.ForeColor.RGB
End Sub
"#;
    let run = super::run_workbook_macro;
    run(&mut document, sheet, code, "Seed", &[]).unwrap();
    let saved = opened
        .source
        .save(document.presentation(), Default::default())
        .unwrap();
    let opened = ibis_formats::open(saved).unwrap();
    let sheet = opened.presentation.slides[0].id;
    let mut document = ibis_doc_model::Document::new(opened.presentation);
    let result = run(&mut document, sheet, code, "OrderDrawings", &[]).unwrap();
    assert_eq!(
        result.immediate_output,
        [
            "9\t11\t9\t33\t0\t-1",
            "1\tSecond\tFirst",
            "2.25\t6\t8388658"
        ]
    );
    let saved = opened
        .source
        .save(document.presentation(), Default::default())
        .unwrap();
    let reopened = ibis_formats::open(saved).unwrap();
    let worksheet = &reopened.presentation.slides[0];
    let drawings: Vec<_> = drawing_shapes(worksheet).collect();
    assert_eq!(
        drawings
            .iter()
            .map(|drawing| drawing_name(worksheet, drawing))
            .collect::<Vec<_>>(),
        ["Line 1", "Second", "First"]
    );
    let ShapeKind::Line(stroke) = &drawings[0].kind else {
        panic!("Reopened drawing is not a line")
    };
    assert_eq!(stroke.width, 28_575);
    assert_eq!(stroke.dash, LineDash::LgDashDotDot);
    assert_eq!(stroke.color.rgb, ibis_doc_model::Rgb(0x320080));
    assert_eq!(
        drawing_fill(drawings[2]).unwrap(),
        &Fill::Solid(Color::opaque(ibis_doc_model::Rgb(0x146432)))
    );
    assert!(drawings[0].flip_h);
    assert_eq!(drawings[0].frame.height, 0);
}
