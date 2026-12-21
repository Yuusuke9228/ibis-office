// SPDX-License-Identifier: AGPL-3.0-only

use ibis_doc_model::{
    CfIcon, CfKind, CfRule, CfStyle, CfValue, ConditionalFormat, DataBarAxisPosition,
    DataBarDirection, Rgb, SheetCommand, SlideId,
};
use ibis_vba::{HostError, ObjectHandle, Value};

use super::{
    APPLICATION_OBJECT, MAX_RANGE_OBJECTS, RangeView, WORKBOOK_OBJECT, WorksheetHost, address_flag,
    range_format::{color_long, from_color_long},
    range_geometry_argument,
};

const BASE: u64 = (1 << 57) + 3 * MAX_RANGE_OBJECTS as u64;
const LIMIT: u64 = MAX_RANGE_OBJECTS as u64;
pub(super) const PARAMETERS: &[&str] = &["type", "operator", "formula1", "formula2"];
const OPERATORS: [(&str, &str); 8] = [
    ("xlbetween", "between"),
    ("xlnotbetween", "notBetween"),
    ("xlequal", "equal"),
    ("xlnotequal", "notEqual"),
    ("xlgreater", "greaterThan"),
    ("xlless", "lessThan"),
    ("xlgreaterequal", "greaterThanOrEqual"),
    ("xllessequal", "lessThanOrEqual"),
];
const ICON_SETS: [(&str, &str); 20] = [
    ("xl3arrows", "3Arrows"),
    ("xl3arrowsgray", "3ArrowsGray"),
    ("xl3flags", "3Flags"),
    ("xl3trafficlights1", "3TrafficLights1"),
    ("xl3trafficlights2", "3TrafficLights2"),
    ("xl3signs", "3Signs"),
    ("xl3symbols", "3Symbols"),
    ("xl3symbols2", "3Symbols2"),
    ("xl4arrows", "4Arrows"),
    ("xl4arrowsgray", "4ArrowsGray"),
    ("xl4redtoblack", "4RedToBlack"),
    ("xl4crv", "4Rating"),
    ("xl4trafficlights", "4TrafficLights"),
    ("xl5arrows", "5Arrows"),
    ("xl5arrowsgray", "5ArrowsGray"),
    ("xl5crv", "5Rating"),
    ("xl5quarters", "5Quarters"),
    ("xl3stars", "3Stars"),
    ("xl3triangles", "3Triangles"),
    ("xl5boxes", "5Boxes"),
];
const SET_ICONS: [&[i32]; ICON_SETS.len()] = [
    &[3, 2, 1],
    &[6, 5, 4],
    &[9, 8, 7],
    &[12, 11, 10],
    &[16, 15, 14],
    &[18, 17, 10],
    &[21, 20, 19],
    &[24, 23, 22],
    &[3, 26, 25, 1],
    &[6, 28, 27, 4],
    &[32, 29, 30, 31],
    &[37, 38, 39, 40],
    &[13, 12, 11, 10],
    &[3, 26, 2, 25, 1],
    &[6, 28, 5, 27, 4],
    &[37, 38, 39, 40, 41],
    &[36, 35, 34, 33, 32],
    &[44, 43, 42],
    &[47, 46, 45],
    &[52, 51, 50, 49, 48],
];
const ICON_NAMES: [&str; 52] = [
    "greenuparrow",
    "yellowsidearrow",
    "reddownarrow",
    "grayuparrow",
    "graysidearrow",
    "graydownarrow",
    "greenflag",
    "yellowflag",
    "redflag",
    "greencircle",
    "yellowcircle",
    "redcirclewithborder",
    "blackcirclewithborder",
    "greentrafficlight",
    "yellowtrafficlight",
    "redtrafficlight",
    "yellowtriangle",
    "reddiamond",
    "greenchecksymbol",
    "yellowexclamationsymbol",
    "redcrosssymbol",
    "greencheck",
    "yellowexclamation",
    "redcross",
    "yellowupinclinearrow",
    "yellowdowninclinearrow",
    "grayupinclinearrow",
    "graydowninclinearrow",
    "redcircle",
    "pinkcircle",
    "graycircle",
    "blackcircle",
    "circlewithonewhitequarter",
    "circlewithtwowhitequarters",
    "circlewiththreewhitequarters",
    "whitecircleallwhitequarters",
    "0bars",
    "1bar",
    "2bars",
    "3bars",
    "4bars",
    "goldstar",
    "halfgoldstar",
    "silverstar",
    "greenuptriangle",
    "yellowdash",
    "reddowntriangle",
    "4filledboxes",
    "3filledboxes",
    "2filledboxes",
    "1filledbox",
    "0filledboxes",
];

fn icon_set_id(set: &str) -> Option<usize> {
    ICON_SETS.iter().position(|&(_, name)| name == set)
}

fn icon_set_size(id: usize) -> usize {
    SET_ICONS[id].len()
}

fn built_in_icon(id: i32) -> Result<CfIcon, HostError> {
    if id == -1 {
        return Ok(CfIcon::no_icon());
    }
    SET_ICONS
        .iter()
        .enumerate()
        .find_map(|(set, icons)| {
            icons
                .iter()
                .position(|&value| value == id)
                .map(|point| CfIcon::new(ICON_SETS[set].1, point as i32))
        })
        .ok_or_else(|| HostError::new(1004, "Invalid conditional format icon"))
}

fn icon_number(set: &str, point: usize) -> Option<i32> {
    SET_ICONS.get(icon_set_id(set)?)?.get(point).copied()
}

pub(super) fn sort_icon(value: &Value) -> Option<(String, u32)> {
    let Value::Object(handle) = value else { return None };
    let ConditionObject::Icon(set, icon) = ConditionObject::decode(*handle)? else {
        return None;
    };
    Some((ICON_SETS[set].1.to_owned(), icon as u32))
}

fn icon_set_values(id: usize) -> Vec<CfValue> {
    let size = icon_set_size(id);
    (0..size)
        .map(|point| CfValue {
            kind: "percent".into(),
            value: Some(((point * 100 + size / 2) / size).to_string()),
            gte: true,
        })
        .collect()
}

fn new_icon_set() -> CfKind {
    let id = 3;
    CfKind::icon_set(ICON_SETS[id].1, icon_set_values(id), false, true)
}

fn builtin_icon_set_member(
    object: ConditionObject,
    name: &str,
    arguments: &[Value],
) -> Result<Option<Value>, HostError> {
    use ConditionObject::{IconSet, IconSets};
    Ok(match (object, name, arguments) {
        (IconSets, "parent", []) => Some(Value::Object(WORKBOOK_OBJECT)),
        (IconSets, "count", []) => Some(Value::Long(ICON_SETS.len() as i32)),
        (IconSets, "item", [index]) => Some(IconSet(icon_set_index(index)?).value()),
        (IconSet(_), "parent", []) => Some(IconSets.value()),
        (IconSet(_), "creator", []) => Some(Value::Long(0x5843454c)),
        (IconSet(id), "id", []) => Some(Value::Long(id as i32 + 1)),
        (IconSet(id), "count", []) => Some(Value::Long(icon_set_size(id) as i32)),
        (IconSet(id), "item", [index]) => {
            let point = super::excel_index(index, icon_set_size(id) as u32 - 1)? as usize;
            Some(ConditionObject::Icon(id, point).value())
        }
        (ConditionObject::Icon(id, _), "parent", []) => Some(IconSet(id).value()),
        (ConditionObject::Icon(_, point), "index", []) => Some(Value::Long(point as i32 + 1)),
        (ConditionObject::Icon(id, point), "id", []) => Some(Value::Long(SET_ICONS[id][point])),
        (ConditionObject::Icon(..), "creator", []) => Some(Value::Long(0x5843454c)),
        (IconSets, "item", _) => {
            return Err(HostError::new(450, "IconSets.Item requires one index"));
        }
        _ => None,
    })
}

fn icon_set_index(value: &Value) -> Result<usize, HostError> {
    let index = range_geometry_argument(Some(value))?;
    index
        .filter(|index| (1..=ICON_SETS.len() as i64).contains(index))
        .map(|index| index as usize - 1)
        .ok_or_else(|| HostError::new(9, "Icon set index is outside the collection"))
}

fn icon_criteria_member(
    object: ConditionObject,
    kind: &CfKind,
    name: &str,
    arguments: &[Value],
) -> Result<Option<Value>, HostError> {
    let CfKind::IconSet {
        set, values, icons, ..
    } = kind
    else {
        return Err(HostError::new(1004, "Icon set rule is unavailable"));
    };
    Ok(match (object, name, arguments) {
        (ConditionObject::IconCriteria(_), "count", []) => Some(Value::Long(values.len() as i32)),
        (ConditionObject::IconCriteria(rule), "item", [value]) => {
            let point = super::excel_index(value, values.len().saturating_sub(1) as u32)? as usize;
            Some(ConditionObject::IconPoint(rule, point).value())
        }
        (ConditionObject::IconPoint(_, point), name, []) => {
            let threshold = values
                .get(point)
                .ok_or_else(|| HostError::new(9, "Icon criterion is unavailable"))?;
            match name {
                "index" => Some(Value::Long(point as i32 + 1)),
                "type" => Some(threshold_type(threshold)),
                "value" => Some(threshold_value(threshold)),
                "operator" => Some(Value::Long(if threshold.gte { 7 } else { 5 })),
                "icon" => {
                    let id = match icons.get(point).and_then(Option::as_ref) {
                        Some(icon) if icon.is_no_icon() => Some(-1),
                        Some(icon) => icon_number(&icon.set, icon.id as usize),
                        None => icon_number(set, point),
                    }
                    .ok_or_else(|| HostError::new(1004, "Icon has no built-in ID"))?;
                    Some(Value::Long(id))
                }
                _ => None,
            }
        }
        _ => None,
    })
}

fn set_icon_criterion(
    kind: &mut CfKind,
    point: usize,
    name: &str,
    value: &Value,
) -> Result<(), HostError> {
    let CfKind::IconSet {
        values,
        icons,
        custom,
        ..
    } = kind
    else {
        return Err(HostError::new(1004, "Icon set rule is unavailable"));
    };
    let count = values.len();
    let threshold = values
        .get_mut(point)
        .ok_or_else(|| HostError::new(9, "Icon criterion is unavailable"))?;
    match name {
        "type" => {
            let kind = bounded_rule_number(value, 0, 5)?;
            if matches!(kind, 1 | 2) {
                return Err(HostError::new(1004, "Invalid icon threshold type"));
            }
            let kind = THRESHOLD_TYPES[kind as usize];
            if threshold.kind != kind {
                threshold.value = Some(if kind == "formula" { "=0" } else { "0" }.into());
                threshold.kind = kind.into();
            }
        }
        "value" => threshold.value = Some(threshold_text(&threshold.kind, value)?),
        "operator" => {
            threshold.gte = match bounded_rule_number(value, 5, 7)? {
                5 => false,
                7 => true,
                _ => return Err(HostError::new(1004, "Invalid icon threshold operator")),
            }
        }
        "icon" => {
            let id = value
                .clone()
                .into_long()
                .map_err(|(number, description)| HostError::new(number, description))?;
            let icon = built_in_icon(id)?;
            icons.resize(count, None);
            icons[point] = Some(icon);
            *custom = true;
        }
        _ => return Err(HostError::new(438, "Unsupported icon criterion property")),
    }
    Ok(())
}

pub(super) fn constant(name: &str) -> Option<i32> {
    match name {
        "xlcellvalue" => Some(1),
        "xlexpression" => Some(2),
        "xlcolorscale" => Some(3),
        "xldatabar" => Some(4),
        "xldatabaraxisautomatic" | "xldatabarfillsolid" => Some(0),
        "xldatabaraxismidpoint" | "xldatabarfillgradient" => Some(1),
        "xldatabaraxisnone" => Some(2),
        "xlcontext" => Some(-5002),
        "xlltr" => Some(-5003),
        "xlrtl" => Some(-5004),
        "xlconditionvaluenumber" => Some(0),
        "xlconditionvaluelowestvalue" => Some(1),
        "xlconditionvaluehighestvalue" => Some(2),
        "xlconditionvaluepercent" => Some(3),
        "xlconditionvalueformula" => Some(4),
        "xlconditionvaluepercentile" => Some(5),
        "xlconditionvalueautomaticmin" => Some(6),
        "xlconditionvalueautomaticmax" => Some(7),
        "xlconditionvaluenone" => Some(-1),
        "xltop10" => Some(5),
        "xliconsets" => Some(6),
        "xlcustomset" => Some(-1),
        "xliconnocellicon" => Some(-1),
        "xluniquevalues" => Some(8),
        "xlaboveaveragecondition" => Some(12),
        "xlunique" | "xltop10bottom" | "xlaboveaverage" => Some(0),
        "xlduplicate" | "xltop10top" | "xlbelowaverage" => Some(1),
        "xlequalaboveaverage" => Some(2),
        "xlequalbelowaverage" => Some(3),
        "xlabovestddev" => Some(4),
        "xlbelowstddev" => Some(5),
        _ if let Some(name) = name.strip_prefix("xlicon") => ICON_NAMES
            .iter()
            .position(|&item| item == name)
            .map(|index| index as i32 + 1),
        _ => OPERATORS
            .iter()
            .position(|&(item, _)| item == name)
            .or_else(|| ICON_SETS.iter().position(|&(item, _)| item == name))
            .map(|index| index as i32 + 1),
    }
}

#[derive(Clone, Copy)]
pub(super) enum ConditionObject {
    Collection(ObjectHandle),
    Rule(usize),
    Font(usize),
    Interior(usize),
    ScaleCriteria(usize),
    ScalePoint(usize, usize),
    ScaleColor(usize, usize),
    BarLimit(usize, bool),
    BarColor(usize),
    IconCriteria(usize),
    IconPoint(usize, usize),
    IconSets,
    IconSet(usize),
    Icon(usize, usize),
}

impl ConditionObject {
    pub(super) fn decode(object: ObjectHandle) -> Option<Self> {
        let offset = object.0.checked_sub(BASE)?;
        let index = (offset % LIMIT) as usize;
        Some(match offset / LIMIT {
            0 => Self::Collection(ObjectHandle(index as u64)),
            1 => Self::Rule(index),
            2 => Self::Font(index),
            3 => Self::Interior(index),
            4 => Self::ScaleCriteria(index),
            point @ 5..=7 => Self::ScalePoint(index, point as usize - 5),
            point @ 8..=10 => Self::ScaleColor(index, point as usize - 8),
            side @ 11..=12 => Self::BarLimit(index, side == 12),
            13 => Self::BarColor(index),
            14 => Self::IconCriteria(index),
            point @ 15..=19 => Self::IconPoint(index, point as usize - 15),
            20 if index == 0 => Self::IconSets,
            21 if index < ICON_SETS.len() => Self::IconSet(index),
            slot @ 22..=26
                if index < ICON_SETS.len() && (slot as usize - 22) < icon_set_size(index) =>
            {
                Self::Icon(index, slot as usize - 22)
            }
            _ => return None,
        })
    }

    pub(super) fn value(self) -> Value {
        let offset = match self {
            Self::Collection(handle) => handle.0,
            Self::Rule(index) => LIMIT + index as u64,
            Self::Font(index) => 2 * LIMIT + index as u64,
            Self::Interior(index) => 3 * LIMIT + index as u64,
            Self::ScaleCriteria(index) => 4 * LIMIT + index as u64,
            Self::ScalePoint(index, point) => (5 + point as u64) * LIMIT + index as u64,
            Self::ScaleColor(index, point) => (8 + point as u64) * LIMIT + index as u64,
            Self::BarLimit(index, maximum) => (11 + u64::from(maximum)) * LIMIT + index as u64,
            Self::BarColor(index) => 13 * LIMIT + index as u64,
            Self::IconCriteria(index) => 14 * LIMIT + index as u64,
            Self::IconPoint(index, point) => (15 + point as u64) * LIMIT + index as u64,
            Self::IconSets => 20 * LIMIT,
            Self::IconSet(index) => 21 * LIMIT + index as u64,
            Self::Icon(set, point) => (22 + point as u64) * LIMIT + set as u64,
        };
        Value::Object(ObjectHandle(BASE + offset))
    }

    pub(super) fn class(self) -> &'static str {
        match self {
            Self::Collection(_) => "FormatConditions",
            Self::Rule(_) => "FormatCondition",
            Self::Font(_) => "Font",
            Self::Interior(_) => "Interior",
            Self::ScaleCriteria(_) => "ColorScaleCriteria",
            Self::ScalePoint(..) => "ColorScaleCriterion",
            Self::BarLimit(..) => "ConditionValue",
            Self::ScaleColor(..) | Self::BarColor(..) => "FormatColor",
            Self::IconCriteria(_) => "IconCriteria",
            Self::IconPoint(..) => "IconCriterion",
            Self::IconSets => "IconSets",
            Self::IconSet(_) => "IconSet",
            Self::Icon(..) => "Icon",
        }
    }
}

fn new_color_scale(arguments: &[Value]) -> Result<CfKind, HostError> {
    let colors = match arguments {
        [] | [Value::Missing] => return Err(HostError::new(449, "ColorScaleType is required")),
        [value] => bounded_rule_number(value, 2, 3)?,
        _ => return Err(HostError::new(450, "AddColorScale takes one argument")),
    };
    let point = |kind: &str, value: Option<&str>, rgb| {
        (
            CfValue {
                kind: kind.to_owned(),
                value: value.map(str::to_owned),
                gte: true,
            },
            Rgb(rgb),
        )
    };
    Ok(CfKind::ColorScale(if colors == 3 {
        vec![
            point("min", None, 0xf8696b),
            point("percentile", Some("50"), 0xffeb84),
            point("max", None, 0x63be7b),
        ]
    } else {
        vec![point("min", None, 0xffef9c), point("max", None, 0x63be7b)]
    }))
}

const THRESHOLD_TYPES: [&str; 8] = [
    "num",
    "min",
    "max",
    "percent",
    "formula",
    "percentile",
    "autoMin",
    "autoMax",
];

fn threshold_type(threshold: &CfValue) -> Value {
    Value::Long(
        THRESHOLD_TYPES
            .iter()
            .position(|kind| *kind == threshold.kind)
            .map_or(-1, |index| index as i32),
    )
}

fn threshold_value(threshold: &CfValue) -> Value {
    match threshold.value.as_ref() {
        Some(value) if threshold.kind == "formula" => Value::Text(value.clone()),
        Some(value) => value.parse().map_or(Value::Empty, Value::Double),
        None => Value::Empty,
    }
}

fn new_data_bar() -> CfKind {
    let threshold = |kind: &str| CfValue {
        kind: kind.to_owned(),
        value: None,
        gte: true,
    };
    CfKind::data_bar(threshold("min"), threshold("max"), Rgb(0x638ec6), true)
}

fn data_bar_threshold(args: &[Value], maximum: bool) -> Result<CfValue, HostError> {
    let (kind, value) = args
        .split_first()
        .ok_or_else(|| HostError::new(449, "ConditionValue.Modify requires NewType"))?;
    let kind = THRESHOLD_TYPES[bounded_rule_number(kind, 0, 7)? as usize];
    if value.len() > 1 {
        return Err(HostError::new(
            450,
            "Wrong number of ConditionValue.Modify arguments",
        ));
    }
    let value = match kind {
        "min" | "autoMin" if !maximum => None,
        "max" | "autoMax" if maximum => None,
        "min" | "max" | "autoMin" | "autoMax" => {
            return Err(HostError::new(
                1004,
                "The threshold type does not match this data bar endpoint",
            ));
        }
        _ => Some(threshold_text(
            kind,
            value.first().unwrap_or(&Value::Missing),
        )?),
    };
    Ok(CfValue {
        kind: kind.to_owned(),
        value,
        gte: true,
    })
}

fn threshold_text(kind: &str, value: &Value) -> Result<String, HostError> {
    if kind == "formula" {
        return match value {
            Value::Text(text) if text.starts_with('=') && (2..=8192).contains(&text.len()) => {
                Ok(text.clone())
            }
            _ => Err(HostError::new(
                1004,
                "A conditional format formula is required",
            )),
        };
    }
    let number = value
        .worksheet_number()
        .or_else(|| match value {
            Value::Text(text) => text.trim().parse().ok(),
            _ => None,
        })
        .filter(|value| value.is_finite())
        .ok_or_else(|| HostError::new(13, "A numeric threshold is required"))?;
    if matches!(kind, "percent" | "percentile") && !(0. ..=100.).contains(&number) {
        return Err(HostError::new(
            1004,
            "A percent threshold must be between 0 and 100",
        ));
    }
    Ok(number.to_string())
}

fn missing_scale() -> HostError {
    HostError::new(1004, "The color scale criterion is unavailable")
}

fn scale_value_types() -> [&'static str; 6] {
    ["num", "min", "max", "percent", "formula", "percentile"]
}

fn color_scale_member(
    object: ConditionObject,
    points: &[(CfValue, Rgb)],
    name: &str,
    arguments: &[Value],
) -> Result<Option<Value>, HostError> {
    let value = match (object, name, arguments) {
        (ConditionObject::ScaleCriteria(index), "item", [value]) => {
            let point = bounded_rule_number(value, 1, points.len().min(3) as i64)? as usize - 1;
            ConditionObject::ScalePoint(index, point).value()
        }
        (ConditionObject::ScaleCriteria(_), "count", []) => Value::Long(points.len().min(3) as i32),
        (ConditionObject::ScaleCriteria(index), "parent", []) => {
            ConditionObject::Rule(index).value()
        }
        (ConditionObject::ScalePoint(index, point), "formatcolor", []) => {
            if point >= points.len() {
                return Err(missing_scale());
            }
            ConditionObject::ScaleColor(index, point).value()
        }
        (ConditionObject::ScalePoint(index, _), "parent", []) => {
            ConditionObject::ScaleCriteria(index).value()
        }
        (ConditionObject::ScaleColor(index, point), "parent", []) => {
            ConditionObject::ScalePoint(index, point).value()
        }
        (ConditionObject::ScaleColor(_, point), "color", []) => {
            color_long(points.get(point).ok_or_else(missing_scale)?.1)
        }
        (ConditionObject::ScalePoint(_, point), "type" | "value", []) => {
            let (value, _) = points.get(point).ok_or_else(missing_scale)?;
            if name == "type" {
                threshold_type(value)
            } else {
                threshold_value(value)
            }
        }
        (_, "item" | "count" | "parent" | "type" | "value" | "formatcolor" | "color", _)
            if !arguments.is_empty() =>
        {
            return Err(HostError::new(450, "Invalid color scale arguments"));
        }
        _ => return Ok(None),
    };
    Ok(Some(value))
}

fn set_color_scale_member(
    object: ConditionObject,
    points: &mut [(CfValue, Rgb)],
    name: &str,
    value: &Value,
) -> Result<(), HostError> {
    match (object, name) {
        (ConditionObject::ScaleColor(_, point), "color") => {
            points.get_mut(point).ok_or_else(missing_scale)?.1 = from_color_long(value)?;
        }
        (ConditionObject::ScalePoint(_, point), "type") => {
            let kind = scale_value_types()[bounded_rule_number(value, 0, 5)? as usize];
            if (kind == "min" && point != 0) || (kind == "max" && point + 1 != points.len()) {
                return Err(HostError::new(
                    1004,
                    "Only the color scale endpoints accept minimum or maximum",
                ));
            }
            let threshold = &mut points.get_mut(point).ok_or_else(missing_scale)?.0;
            if threshold.kind != kind {
                threshold.kind = kind.to_owned();
                threshold.value = match kind {
                    "min" | "max" => None,
                    "percentile" | "percent" => Some("50".into()),
                    "formula" => Some("=0".into()),
                    _ => Some("0".into()),
                };
            }
        }
        (ConditionObject::ScalePoint(_, point), "value") => {
            let threshold = &mut points.get_mut(point).ok_or_else(missing_scale)?.0;
            if matches!(threshold.kind.as_str(), "min" | "max") {
                return Err(HostError::new(
                    1004,
                    "This color scale threshold is calculated automatically",
                ));
            }
            threshold.value = Some(threshold_text(&threshold.kind, value)?);
        }
        _ => return Err(HostError::new(438, "Unsupported color scale property")),
    }
    Ok(())
}

#[derive(Default)]
pub(super) struct ConditionHandles {
    rules: Vec<Option<(SlideId, u32)>>,
}

impl ConditionHandles {
    fn register(&mut self, sheet: SlideId, priority: u32) -> Result<ConditionObject, HostError> {
        if let Some(index) = self
            .rules
            .iter()
            .position(|key| *key == Some((sheet, priority)))
        {
            return Ok(ConditionObject::Rule(index));
        }
        if self.rules.len() >= MAX_RANGE_OBJECTS {
            return Err(HostError::new(
                28,
                "VBA conditional formatting object limit exceeded",
            ));
        }
        let index = self.rules.len();
        self.rules.push(Some((sheet, priority)));
        Ok(ConditionObject::Rule(index))
    }
}

fn criteria(args: &[Value]) -> Result<CfKind, HostError> {
    if args.len() > 4 {
        return Err(HostError::new(
            450,
            "Expected up to four conditional format arguments",
        ));
    }
    let kind = range_geometry_argument(args.first())?
        .ok_or_else(|| HostError::new(449, "A conditional format type is required"))?;
    let formula = |index| match args.get(index) {
        Some(Value::Text(text)) if !text.trim().is_empty() && text.len() <= 8192 => {
            Ok(text.clone())
        }
        Some(Value::Boolean(value)) => Ok(if *value { "TRUE" } else { "FALSE" }.into()),
        Some(value) if value.worksheet_number().is_some() => {
            Ok(value.worksheet_number().unwrap().to_string())
        }
        _ => Err(HostError::new(
            1004,
            "A valid conditional format formula is required",
        )),
    };
    match kind {
        1 => {
            let operator = range_geometry_argument(args.get(1))?.unwrap_or(1);
            let index = operator
                .checked_sub(1)
                .and_then(|index| usize::try_from(index).ok())
                .filter(|&index| index < OPERATORS.len())
                .ok_or_else(|| HostError::new(1004, "Invalid conditional format operator"))?;
            let mut formulas = vec![formula(2)?];
            if index < 2 {
                formulas.push(formula(3)?);
            }
            Ok(CfKind::CellIs {
                operator: OPERATORS[index].1.into(),
                formulas,
            })
        }
        2 => Ok(CfKind::Expression(formula(2)?)),
        4 if args[1..].iter().all(|value| *value == Value::Missing) => Ok(new_data_bar()),
        6 if args[1..].iter().all(|value| *value == Value::Missing) => Ok(new_icon_set()),
        _ => Err(HostError::new(
            1004,
            "Unsupported conditional format type for Add",
        )),
    }
}

impl WorksheetHost<'_> {
    fn rule_at(&self, index: usize) -> Result<(SlideId, usize, usize), HostError> {
        let fail = || HostError::new(1004, "The conditional format is unavailable");
        let (sheet, priority) = self
            .ranges
            .conditions
            .rules
            .get(index)
            .copied()
            .flatten()
            .ok_or_else(fail)?;
        let model = self.sheet(sheet)?;
        let mut matches = model
            .conditional
            .iter()
            .enumerate()
            .flat_map(|(group, format)| {
                format
                    .rules
                    .iter()
                    .enumerate()
                    .filter_map(move |(rule, item)| {
                        (item.priority == priority).then_some((group, rule))
                    })
            });
        let (group, rule) = matches.next().ok_or_else(fail)?;
        if matches.next().is_some() {
            return Err(fail());
        }
        Ok((sheet, group, rule))
    }

    fn set_condition_priority(
        &mut self,
        sheet: SlideId,
        group: usize,
        rule: usize,
        priority: usize,
    ) -> Result<(), HostError> {
        let model = self.sheet(sheet)?;
        if model.protection.is_some() {
            return Err(HostError::new(
                1004,
                "The protected worksheet cannot change conditional formatting",
            ));
        }
        let order =
            ibis_doc_model::sheet_command::conditional_priority_order(model, group, rule, priority)
                .map_err(|_| {
                    HostError::new(
                        1004,
                        "The conditional formatting priority cannot be changed",
                    )
                })?;
        self.execute_recalculating(SheetCommand::PrioritizeConditionalRule {
            sheet,
            index: group,
            rule,
            priority,
        })?;
        let new_positions: std::collections::BTreeMap<_, _> = order
            .into_iter()
            .enumerate()
            .map(|(index, (old, _, _))| (old, index as u32 + 1))
            .collect();
        for (owner, position) in self.ranges.conditions.rules.iter_mut().flatten() {
            if *owner == sheet
                && let Some(&new) = new_positions.get(position)
            {
                *position = new;
            }
        }
        Ok(())
    }

    pub(super) fn condition_class(&self, object: ConditionObject) -> &'static str {
        if let ConditionObject::Rule(index) = object
            && let Ok((sheet, group, position)) = self.rule_at(index)
            && let Ok(model) = self.sheet(sheet)
        {
            return match model.conditional[group].rules[position].kind {
                CfKind::ColorScale(_) => "ColorScale",
                CfKind::DataBar { .. } => "Databar",
                CfKind::IconSet { .. } => "IconSetCondition",
                CfKind::Top10 { .. } => "Top10",
                CfKind::AboveAverage { .. } => "AboveAverage",
                CfKind::Unique | CfKind::Duplicate => "UniqueValues",
                _ => object.class(),
            };
        }
        object.class()
    }

    pub(super) fn condition_member(
        &mut self,
        object: ConditionObject,
        name: &str,
        args: &[Value],
    ) -> Result<Option<Value>, HostError> {
        if name == "application" && args.is_empty() {
            return Ok(Some(Value::Object(APPLICATION_OBJECT)));
        }
        let index = match object {
            ConditionObject::IconSets | ConditionObject::IconSet(_) | ConditionObject::Icon(..) => {
                return builtin_icon_set_member(object, name, args);
            }
            ConditionObject::Collection(handle) => {
                return self.condition_collection(handle, name, args);
            }
            ConditionObject::Rule(index)
            | ConditionObject::Font(index)
            | ConditionObject::Interior(index)
            | ConditionObject::ScaleCriteria(index)
            | ConditionObject::ScalePoint(index, _)
            | ConditionObject::ScaleColor(index, _)
            | ConditionObject::BarLimit(index, _)
            | ConditionObject::BarColor(index)
            | ConditionObject::IconCriteria(index)
            | ConditionObject::IconPoint(index, _) => index,
        };
        let (sheet, group, position) = self.rule_at(index)?;
        let model = self.sheet(sheet)?;
        if matches!(name, "delete" | "modify" | "modifyappliestorange")
            && model.protection.is_some()
        {
            return Err(HostError::new(
                1004,
                "The protected worksheet cannot change conditional formatting",
            ));
        }
        let format = &model.conditional[group];
        let rule = &format.rules[position];
        let style = rule.style.as_ref();
        if matches!(
            object,
            ConditionObject::IconCriteria(_) | ConditionObject::IconPoint(..)
        ) {
            return icon_criteria_member(object, &rule.kind, name, args);
        }
        if matches!(
            object,
            ConditionObject::ScaleCriteria(_)
                | ConditionObject::ScalePoint(..)
                | ConditionObject::ScaleColor(..)
        ) {
            let CfKind::ColorScale(points) = &rule.kind else {
                return Err(missing_scale());
            };
            return color_scale_member(object, points, name, args);
        }
        if matches!(
            object,
            ConditionObject::BarLimit(..) | ConditionObject::BarColor(..)
        ) {
            let CfKind::DataBar {
                min, max, color, ..
            } = &rule.kind
            else {
                return Err(HostError::new(1004, "The data bar is unavailable"));
            };
            return Ok(match (object, name, args) {
                (_, "parent", []) => Some(ConditionObject::Rule(index).value()),
                (ConditionObject::BarColor(_), "color", []) => Some(color_long(*color)),
                (ConditionObject::BarLimit(_, maximum), "type", []) => {
                    Some(threshold_type(if maximum { max } else { min }))
                }
                (ConditionObject::BarLimit(_, maximum), "value", []) => {
                    Some(threshold_value(if maximum { max } else { min }))
                }
                (ConditionObject::BarLimit(_, maximum), "modify", args) => {
                    let threshold = data_bar_threshold(args, maximum)?;
                    let mut format = format.clone();
                    let CfKind::DataBar { min, max, .. } = &mut format.rules[position].kind else {
                        unreachable!()
                    };
                    *if maximum { max } else { min } = threshold;
                    self.execute_recalculating(SheetCommand::UpdateConditional {
                        sheet,
                        index: group,
                        format,
                    })?;
                    Some(Value::Empty)
                }
                (_, "parent" | "type" | "value" | "color", _) if !args.is_empty() => {
                    return Err(HostError::new(450, "Wrong number of data bar arguments"));
                }
                _ => None,
            });
        }
        if !matches!(object, ConditionObject::Rule(_)) {
            if !args.is_empty() {
                return Err(HostError::new(
                    450,
                    "Conditional format style properties take no arguments",
                ));
            }
            return Ok(match (object, name) {
                (_, "parent") => Some(ConditionObject::Rule(index).value()),
                (ConditionObject::Font(_), "bold") => Some(
                    style
                        .and_then(|style| style.bold)
                        .map_or(Value::Null, Value::Boolean),
                ),
                (ConditionObject::Font(_), "italic") => Some(
                    style
                        .and_then(|style| style.italic)
                        .map_or(Value::Null, Value::Boolean),
                ),
                (ConditionObject::Font(_), "color") => Some(
                    style
                        .and_then(|style| style.color)
                        .map_or(Value::Null, color_long),
                ),
                (ConditionObject::Interior(_), "color") => Some(
                    style
                        .and_then(|style| style.fill)
                        .map_or(Value::Null, color_long),
                ),
                _ => None,
            });
        }
        let result = match (name, args) {
            ("type", []) => match rule.kind {
                CfKind::CellIs { .. } => Value::Long(1),
                CfKind::Expression(_) => Value::Long(2),
                CfKind::ColorScale(_) => Value::Long(3),
                CfKind::DataBar { .. } => Value::Long(4),
                CfKind::Top10 { .. } => Value::Long(5),
                CfKind::IconSet { .. } => Value::Long(6),
                CfKind::Unique | CfKind::Duplicate => Value::Long(8),
                CfKind::AboveAverage { .. } => Value::Long(12),
                _ => return Err(HostError::new(438, "Unsupported conditional format type")),
            },
            ("iconset", [])
                if let CfKind::IconSet {
                    ref set, custom, ..
                } = rule.kind =>
            {
                if custom {
                    Value::Long(-1)
                } else {
                    let id = icon_set_id(set)
                        .ok_or_else(|| HostError::new(1004, "Icon set has no built-in ID"))?;
                    ConditionObject::IconSet(id).value()
                }
            }
            ("iconcriteria", arguments) if matches!(rule.kind, CfKind::IconSet { .. }) => {
                let criteria = ConditionObject::IconCriteria(index);
                if arguments.is_empty() {
                    criteria.value()
                } else {
                    return icon_criteria_member(criteria, &rule.kind, "item", arguments);
                }
            }
            ("reverseorder", []) if let CfKind::IconSet { reverse, .. } = rule.kind => {
                Value::Boolean(reverse)
            }
            ("showicononly", []) if let CfKind::IconSet { show_value, .. } = rule.kind => {
                Value::Boolean(!show_value)
            }
            ("showvalue", []) if let CfKind::DataBar { show_value, .. } = rule.kind => {
                Value::Boolean(show_value)
            }
            ("barcolor", []) if matches!(rule.kind, CfKind::DataBar { .. }) => {
                ConditionObject::BarColor(index).value()
            }
            ("minpoint" | "maxpoint", []) if matches!(rule.kind, CfKind::DataBar { .. }) => {
                ConditionObject::BarLimit(index, name == "maxpoint").value()
            }
            ("axiscolor", []) if let CfKind::DataBar { axis_color, .. } = rule.kind => {
                color_long(axis_color.unwrap_or(Rgb(0)))
            }
            ("axisposition", []) if let CfKind::DataBar { axis_position, .. } = rule.kind => {
                Value::Long(match axis_position.unwrap_or_default() {
                    DataBarAxisPosition::Automatic => 0,
                    DataBarAxisPosition::Midpoint => 1,
                    DataBarAxisPosition::None => 2,
                })
            }
            ("barfilltype", []) if let CfKind::DataBar { gradient, .. } = rule.kind => {
                Value::Long(i32::from(gradient))
            }
            ("direction", []) if let CfKind::DataBar { direction, .. } = rule.kind => {
                Value::Long(match direction {
                    DataBarDirection::Context => -5002,
                    DataBarDirection::LeftToRight => -5003,
                    DataBarDirection::RightToLeft => -5004,
                })
            }
            ("percentmin", []) if let CfKind::DataBar { min_length, .. } = rule.kind => {
                Value::Long(min_length.unwrap_or(10) as i32)
            }
            ("percentmax", []) if let CfKind::DataBar { max_length, .. } = rule.kind => {
                Value::Long(max_length.unwrap_or(90) as i32)
            }
            ("rank", []) if let CfKind::Top10 { rank, .. } = rule.kind => Value::Long(rank as i32),
            ("percent", []) if let CfKind::Top10 { percent, .. } = rule.kind => {
                Value::Boolean(percent)
            }
            ("topbottom", []) if let CfKind::Top10 { bottom, .. } = rule.kind => {
                Value::Long(i32::from(!bottom))
            }
            ("dupeunique", []) if matches!(rule.kind, CfKind::Unique | CfKind::Duplicate) => {
                Value::Long(i32::from(matches!(rule.kind, CfKind::Duplicate)))
            }
            ("abovebelow", [])
                if let CfKind::AboveAverage {
                    above,
                    equal,
                    std_dev,
                } = rule.kind =>
            {
                let base = if std_dev > 0 {
                    4
                } else if equal {
                    2
                } else {
                    0
                };
                Value::Long(base + i32::from(!above))
            }
            ("numstddev", []) if let CfKind::AboveAverage { std_dev, .. } = rule.kind => {
                Value::Long(std_dev as i32)
            }
            ("priority", []) => Value::Long(rule.priority as i32),
            ("stopiftrue", []) => Value::Boolean(rule.stop),
            ("colorscalecriteria", args) if let CfKind::ColorScale(points) = &rule.kind => {
                if args.is_empty() || matches!(args, [Value::Missing]) {
                    ConditionObject::ScaleCriteria(index).value()
                } else {
                    return color_scale_member(
                        ConditionObject::ScaleCriteria(index),
                        points,
                        "item",
                        args,
                    );
                }
            }
            ("font", [])
                if !matches!(rule.kind, CfKind::ColorScale(_) | CfKind::DataBar { .. }) =>
            {
                ConditionObject::Font(index).value()
            }
            ("interior", [])
                if !matches!(rule.kind, CfKind::ColorScale(_) | CfKind::DataBar { .. }) =>
            {
                ConditionObject::Interior(index).value()
            }
            ("numberformat", []) => style
                .and_then(|style| style.number_format.clone())
                .map_or(Value::Null, Value::Text),
            ("operator", []) => match &rule.kind {
                CfKind::CellIs { operator, .. } => OPERATORS
                    .iter()
                    .position(|&(_, key)| key == operator)
                    .map_or(Value::Empty, |index| Value::Long(index as i32 + 1)),
                _ => return Err(HostError::new(1004, "The condition has no operator")),
            },
            ("formula1" | "formula2", []) => match &rule.kind {
                CfKind::CellIs { formulas, .. } => formulas
                    .get(usize::from(name == "formula2"))
                    .cloned()
                    .map_or(Value::Empty, Value::Text),
                CfKind::Expression(formula) if name == "formula1" => Value::Text(formula.clone()),
                _ => Value::Empty,
            },
            ("appliesto", []) => {
                let areas = format.ranges.clone();
                return self.register_range(sheet, areas.into(), RangeView::Cells);
            }
            ("setfirstpriority" | "setlastpriority", []) => {
                let position_to_set = if name == "setfirstpriority" {
                    1
                } else {
                    model
                        .conditional
                        .iter()
                        .map(|format| format.rules.len())
                        .sum()
                };
                self.set_condition_priority(sheet, group, position, position_to_set)?;
                Value::Empty
            }
            ("delete", []) => {
                let deleted = rule.priority;
                self.execute_recalculating(SheetCommand::DeleteConditionalRule {
                    sheet,
                    index: group,
                    rule: position,
                })?;
                for key in &mut self.ranges.conditions.rules {
                    if let Some((owner, priority)) = *key
                        && owner == sheet
                    {
                        *key = match priority.cmp(&deleted) {
                            std::cmp::Ordering::Less => *key,
                            std::cmp::Ordering::Equal => None,
                            std::cmp::Ordering::Greater => Some((owner, priority - 1)),
                        };
                    }
                }
                Value::Empty
            }
            ("modify" | "modifyappliestorange", _) => {
                let mut updated = format.clone();
                if name == "modify" {
                    updated.rules[position].kind = criteria(args)?;
                } else {
                    let [Value::Object(handle)] = args else {
                        return Err(HostError::new(13, "Expected a destination Range"));
                    };
                    let target = self.range(*handle)?;
                    if target.worksheet != sheet || updated.rules.len() != 1 {
                        return Err(HostError::new(
                            1004,
                            "The new AppliesTo range must be on the same worksheet and belong to one rule",
                        ));
                    }
                    updated.ranges = target.areas.to_vec();
                }
                self.execute_recalculating(SheetCommand::UpdateConditional {
                    sheet,
                    index: group,
                    format: updated,
                })?;
                Value::Empty
            }
            _ => return Ok(None),
        };
        Ok(Some(result))
    }

    fn condition_priorities(&self, handle: ObjectHandle) -> Result<(SlideId, Vec<u32>), HostError> {
        let range = self.range(handle)?;
        let sheet = range.worksheet;
        let mut priorities: Vec<_> = self
            .sheet(sheet)?
            .conditional
            .iter()
            .filter(|format| {
                format
                    .ranges
                    .iter()
                    .any(|a| range.areas.iter().any(|b| a.intersection(*b).is_some()))
            })
            .flat_map(|format| format.rules.iter().map(|rule| rule.priority))
            .take(MAX_RANGE_OBJECTS + 1)
            .collect();
        if priorities.len() > MAX_RANGE_OBJECTS {
            return Err(HostError::new(
                28,
                "VBA conditional formatting object limit exceeded",
            ));
        }
        priorities.sort_unstable();
        Ok((sheet, priorities))
    }

    pub(super) fn enumerate_conditions(
        &mut self,
        handle: ObjectHandle,
    ) -> Result<Vec<Value>, HostError> {
        let (sheet, priorities) = self.condition_priorities(handle)?;
        priorities
            .into_iter()
            .map(|priority| {
                self.ranges
                    .conditions
                    .register(sheet, priority)
                    .map(ConditionObject::value)
            })
            .collect()
    }

    fn condition_collection(
        &mut self,
        handle: ObjectHandle,
        name: &str,
        args: &[Value],
    ) -> Result<Option<Value>, HostError> {
        let range = self.range(handle)?;
        let (sheet, priorities) = self.condition_priorities(handle)?;
        if matches!(
            name,
            "add"
                | "delete"
                | "addtop10"
                | "adduniquevalues"
                | "addaboveaverage"
                | "addcolorscale"
                | "adddatabar"
                | "addiconsetcondition"
        ) && self.sheet(sheet)?.protection.is_some()
        {
            return Err(HostError::new(
                1004,
                "The protected worksheet cannot change conditional formatting",
            ));
        }
        match (name, args) {
            ("count", []) => Ok(Some(Value::Long(priorities.len() as i32))),
            ("parent", []) => Ok(Some(Value::Object(handle))),
            ("item", [value]) => {
                let position = super::excel_index(
                    value,
                    u32::try_from(priorities.len())
                        .unwrap_or(0)
                        .saturating_sub(1),
                )?;
                let priority = priorities
                    .get(position as usize)
                    .ok_or_else(|| HostError::new(9, "Conditional format index out of range"))?;
                Ok(Some(
                    self.ranges.conditions.register(sheet, *priority)?.value(),
                ))
            }
            ("delete", []) => {
                self.execute_recalculating(SheetCommand::ClearConditionalInRanges {
                    sheet,
                    ranges: range.areas.to_vec(),
                })?;
                let live: std::collections::BTreeSet<_> = self
                    .sheet(sheet)?
                    .conditional
                    .iter()
                    .flat_map(|format| format.rules.iter().map(|rule| rule.priority))
                    .collect();
                for key in &mut self.ranges.conditions.rules {
                    if key.is_some_and(|(owner, priority)| {
                        owner == sheet && !live.contains(&priority)
                    }) {
                        *key = None;
                    }
                }
                Ok(Some(Value::Empty))
            }
            ("add" | "addcolorscale", _)
            | (
                "addtop10"
                | "adduniquevalues"
                | "addaboveaverage"
                | "adddatabar"
                | "addiconsetcondition",
                [],
            ) => {
                let kind = match name {
                    "add" => criteria(args)?,
                    "addcolorscale" => new_color_scale(args)?,
                    "adddatabar" => new_data_bar(),
                    "addiconsetcondition" => new_icon_set(),
                    "addtop10" => CfKind::Top10 {
                        rank: 10,
                        percent: false,
                        bottom: false,
                    },
                    "adduniquevalues" => CfKind::Unique,
                    "addaboveaverage" => CfKind::AboveAverage {
                        above: true,
                        equal: false,
                        std_dev: 0,
                    },
                    _ => unreachable!(),
                };
                if self.ranges.conditions.rules.len() >= MAX_RANGE_OBJECTS {
                    return Err(HostError::new(
                        28,
                        "VBA conditional formatting object limit exceeded",
                    ));
                }
                self.execute_recalculating(SheetCommand::AddConditional {
                    sheet,
                    format: ConditionalFormat {
                        source_index: None,
                        ranges: range.areas.to_vec(),
                        rules: vec![CfRule {
                            stop: name == "add"
                                && !matches!(kind, CfKind::DataBar { .. } | CfKind::IconSet { .. }),
                            kind,
                            priority: 0,
                            style: None,
                        }],
                    },
                })?;
                let priority = self
                    .sheet(sheet)?
                    .conditional
                    .last()
                    .and_then(|format| format.rules.first())
                    .ok_or_else(|| {
                        HostError::new(1004, "The new conditional format is unavailable")
                    })?
                    .priority;
                Ok(Some(
                    self.ranges.conditions.register(sheet, priority)?.value(),
                ))
            }
            (_, []) => Ok(None),
            _ => Err(HostError::new(450, "Invalid FormatConditions arguments")),
        }
    }

    pub(super) fn enumerate_color_scale_criteria(
        &self,
        index: usize,
    ) -> Result<Vec<Value>, HostError> {
        let (sheet, group, position) = self.rule_at(index)?;
        let CfKind::ColorScale(points) =
            &self.sheet(sheet)?.conditional[group].rules[position].kind
        else {
            return Err(missing_scale());
        };
        Ok((0..points.len().min(3))
            .map(|point| ConditionObject::ScalePoint(index, point).value())
            .collect())
    }

    pub(super) fn enumerate_icon_sets(
        &self,
        criteria: Option<usize>,
    ) -> Result<Vec<Value>, HostError> {
        let Some(index) = criteria else {
            return Ok((0..ICON_SETS.len())
                .map(|id| ConditionObject::IconSet(id).value())
                .collect());
        };
        let (sheet, group, position) = self.rule_at(index)?;
        let CfKind::IconSet { values, .. } =
            &self.sheet(sheet)?.conditional[group].rules[position].kind
        else {
            return Err(HostError::new(1004, "Icon set rule is unavailable"));
        };
        Ok((0..values.len().min(5))
            .map(|point| ConditionObject::IconPoint(index, point).value())
            .collect())
    }

    pub(super) fn enumerate_icons(id: usize) -> Vec<Value> {
        (0..icon_set_size(id))
            .map(|point| ConditionObject::Icon(id, point).value())
            .collect()
    }

    pub(super) fn set_condition_member(
        &mut self,
        object: ConditionObject,
        name: &str,
        args: &[Value],
        value: Value,
    ) -> Result<(), HostError> {
        let index = match object {
            ConditionObject::Rule(index)
            | ConditionObject::Font(index)
            | ConditionObject::Interior(index)
            | ConditionObject::ScalePoint(index, _)
            | ConditionObject::ScaleColor(index, _)
            | ConditionObject::BarLimit(index, _)
            | ConditionObject::BarColor(index)
            | ConditionObject::IconPoint(index, _) => index,
            _ => {
                return Err(HostError::new(
                    438,
                    "The FormatConditions collection is read-only",
                ));
            }
        };
        if !args.is_empty() {
            return Err(HostError::new(
                450,
                "Conditional format properties take no arguments",
            ));
        }
        let (sheet, group, position) = self.rule_at(index)?;
        if matches!(object, ConditionObject::Rule(_)) && name == "priority" {
            let priority = bounded_rule_number(&value, 1, i64::from(u32::MAX))? as usize;
            return self.set_condition_priority(sheet, group, position, priority);
        }

        let model = self.sheet(sheet)?;
        if model.protection.is_some() {
            return Err(HostError::new(
                1004,
                "The protected worksheet cannot change conditional formatting",
            ));
        }
        let mut format = model.conditional[group].clone();
        let rule = &mut format.rules[position];
        if let ConditionObject::IconPoint(_, point) = object {
            set_icon_criterion(&mut rule.kind, point, name, &value)?;
            return self.execute_recalculating(SheetCommand::UpdateConditional {
                sheet,
                index: group,
                format,
            });
        }
        if matches!(
            object,
            ConditionObject::ScalePoint(..) | ConditionObject::ScaleColor(..)
        ) {
            let CfKind::ColorScale(points) = &mut rule.kind else {
                return Err(missing_scale());
            };
            set_color_scale_member(object, points, name, &value)?;
            return self.execute_recalculating(SheetCommand::UpdateConditional {
                sheet,
                index: group,
                format,
            });
        }
        if let ConditionObject::BarColor(_) = object {
            let CfKind::DataBar { color, .. } = &mut rule.kind else {
                return Err(HostError::new(1004, "The data bar is unavailable"));
            };
            if name != "color" {
                return Err(HostError::new(
                    438,
                    "Data bar color property is read-only or unsupported",
                ));
            }
            *color = from_color_long(&value)?;
            return self.execute_recalculating(SheetCommand::UpdateConditional {
                sheet,
                index: group,
                format,
            });
        }
        if matches!(object, ConditionObject::Rule(_)) {
            match (name, &mut rule.kind) {
                (
                    "iconset",
                    CfKind::IconSet {
                        set,
                        values,
                        custom,
                        icons,
                        ..
                    },
                ) => {
                    let id = if let Value::Object(handle) = value {
                        let Some(ConditionObject::IconSet(id)) = ConditionObject::decode(handle)
                        else {
                            return Err(HostError::new(13, "An IconSet object is required"));
                        };
                        id
                    } else {
                        icon_set_index(&value)?
                    };
                    if values.len() != icon_set_size(id) {
                        *values = icon_set_values(id);
                    }
                    *set = ICON_SETS[id].1.into();
                    *custom = false;
                    icons.clear();
                }
                ("reverseorder", CfKind::IconSet { reverse, .. }) => {
                    *reverse = address_flag(Some(&value), true)?;
                }
                ("showicononly", CfKind::IconSet { show_value, .. }) => {
                    *show_value = !address_flag(Some(&value), true)?;
                }
                ("showvalue", CfKind::DataBar { show_value, .. }) => {
                    *show_value = address_flag(Some(&value), true)?;
                }
                ("axiscolor", CfKind::DataBar { axis_color, .. }) => {
                    *axis_color = Some(from_color_long(&value)?)
                }
                ("axisposition", CfKind::DataBar { axis_position, .. }) => {
                    *axis_position = Some(match bounded_rule_number(&value, 0, 2)? {
                        0 => DataBarAxisPosition::Automatic,
                        1 => DataBarAxisPosition::Midpoint,
                        _ => DataBarAxisPosition::None,
                    });
                }
                ("barfilltype", CfKind::DataBar { gradient, .. }) => {
                    *gradient = bounded_rule_number(&value, 0, 1)? == 1
                }
                ("direction", CfKind::DataBar { direction, .. }) => {
                    *direction = match value
                        .into_long()
                        .map_err(|(number, message)| HostError::new(number, message))?
                    {
                        -5002 => DataBarDirection::Context,
                        -5003 => DataBarDirection::LeftToRight,
                        -5004 => DataBarDirection::RightToLeft,
                        _ => return Err(HostError::new(1004, "Invalid data bar direction")),
                    };
                }
                (
                    "percentmin",
                    CfKind::DataBar {
                        min_length,
                        max_length,
                        ..
                    },
                ) => {
                    *min_length = Some(bounded_rule_number(
                        &value,
                        0,
                        i64::from(max_length.unwrap_or(90)),
                    )?);
                }
                (
                    "percentmax",
                    CfKind::DataBar {
                        min_length,
                        max_length,
                        ..
                    },
                ) => {
                    *max_length = Some(bounded_rule_number(
                        &value,
                        i64::from(min_length.unwrap_or(10)),
                        100,
                    )?);
                }
                ("rank", CfKind::Top10 { rank, percent, .. }) => {
                    *rank = bounded_rule_number(&value, 1, if *percent { 100 } else { 1000 })?;
                }
                ("percent", CfKind::Top10 { rank, percent, .. }) => {
                    let enabled = address_flag(Some(&value), false)?;
                    if enabled && *rank > 100 {
                        return Err(HostError::new(
                            1004,
                            "A percentage rank must be between 1 and 100",
                        ));
                    }
                    *percent = enabled;
                }
                ("topbottom", CfKind::Top10 { bottom, .. }) => {
                    *bottom = bounded_rule_number(&value, 0, 1)? == 0
                }
                ("dupeunique", kind @ (CfKind::Duplicate | CfKind::Unique)) => {
                    *kind = if bounded_rule_number(&value, 0, 1)? == 0 {
                        CfKind::Unique
                    } else {
                        CfKind::Duplicate
                    };
                }
                (
                    "abovebelow",
                    CfKind::AboveAverage {
                        above,
                        equal,
                        std_dev,
                    },
                ) => {
                    let option = bounded_rule_number(&value, 0, 5)?;
                    *above = option % 2 == 0;
                    *equal = matches!(option, 2 | 3);
                    *std_dev = if option >= 4 { (*std_dev).max(1) } else { 0 };
                }
                ("numstddev", CfKind::AboveAverage { std_dev, equal, .. }) => {
                    *std_dev = bounded_rule_number(&value, 0, 3)?;
                    if *std_dev > 0 {
                        *equal = false;
                    }
                }
                _ => {
                    return self
                        .set_condition_style(object, name, value, sheet, group, position, format);
                }
            }
            return self.execute_recalculating(SheetCommand::UpdateConditional {
                sheet,
                index: group,
                format,
            });
        }
        self.set_condition_style(object, name, value, sheet, group, position, format)
    }

    #[allow(clippy::too_many_arguments)]
    fn set_condition_style(
        &mut self,
        object: ConditionObject,
        name: &str,
        value: Value,
        sheet: SlideId,
        group: usize,
        position: usize,
        mut format: ConditionalFormat,
    ) -> Result<(), HostError> {
        let rule = &mut format.rules[position];
        let style = rule.style.get_or_insert_with(CfStyle::default);
        match (object, name) {
            (ConditionObject::Rule(_), "stopiftrue") => {
                rule.stop = address_flag(Some(&value), false)?
            }
            (ConditionObject::Rule(_), "numberformat") if let Value::Text(text) = value => {
                style.number_format = Some(text)
            }
            (ConditionObject::Font(_), "bold") => {
                style.bold = Some(address_flag(Some(&value), false)?)
            }
            (ConditionObject::Font(_), "italic") => {
                style.italic = Some(address_flag(Some(&value), false)?)
            }
            (ConditionObject::Font(_), "color") => style.color = Some(from_color_long(&value)?),
            (ConditionObject::Interior(_), "color") => {
                style.fill = Some(from_color_long(&value)?);
                style.pattern = None;
                style.gradient = None;
            }
            _ => {
                return Err(HostError::new(
                    438,
                    "Conditional format property is unavailable for assignment",
                ));
            }
        }
        self.execute_recalculating(SheetCommand::UpdateConditional {
            sheet,
            index: group,
            format,
        })
    }
}

fn bounded_rule_number(value: &Value, min: i64, max: i64) -> Result<u32, HostError> {
    range_geometry_argument(Some(value))?
        .filter(|number| (min..=max).contains(number))
        .map(|number| number as u32)
        .ok_or_else(|| HostError::new(1004, "Invalid conditional format property value"))
}

#[cfg(test)]
mod tests {
    #[test]
    fn vba_icon_set_customization_round_trips_and_can_be_edited_after_reopening() {
        use ibis_doc_model::{CfKind, Document, sheet_calc::sheet_of_slide};

        let opened =
            ibis_formats::open(ibis_formats::blank_file(ibis_formats::Kind::Workbook).unwrap())
                .unwrap();
        let mut document = Document::new(opened.presentation);
        let sheet = document.presentation().slides[0].id;
        let result = super::super::run_workbook_macro(
            &mut document,
            sheet,
            r#"
Sub CreateIcons()
    Range("A1:A3").Value2 = 20
    Dim rule As IconSetCondition
    Set rule = Range("A1:A3").FormatConditions.AddIconSetCondition
    rule.IconSet = ActiveWorkbook.IconSets.Item(Index:=xl3Stars)
    Debug.Print rule.Type, rule.IconSet.ID, rule.IconCriteria.Count
    With rule.IconCriteria(2)
        .Type = xlConditionValueNumber
        .Value = 20
        .Operator = xlGreater
        .Icon = xlIconNoCellIcon
    End With
    rule.ShowIconOnly = True
    rule.ReverseOrder = True
    Debug.Print rule.IconSet, rule.IconCriteria(2).Icon, rule.IconCriteria(2).Operator
End Sub
"#,
            "CreateIcons",
            &[],
        )
        .unwrap();
        assert_eq!(result.immediate_output, ["6\t18\t3", "-1\t-1\t5"]);
        let saved = opened
            .source
            .save(document.presentation(), Default::default())
            .unwrap();
        let reopened = ibis_formats::open(saved).unwrap();
        let model = sheet_of_slide(&reopened.presentation.slides[0]).unwrap();
        let CfKind::IconSet {
            set,
            values,
            reverse,
            show_value,
            custom,
            icons,
        } = &model.conditional[0].rules[0].kind
        else {
            panic!("Icon set was lost");
        };
        assert!(model.conditional_x14.is_empty());
        assert_eq!(set, "3Stars");
        assert!(*reverse && !show_value && *custom);
        assert_eq!(values[1].value.as_deref(), Some("20"));
        assert!(!values[1].gte);
        assert!(icons[1].as_ref().unwrap().is_no_icon());

        let mut document = Document::new(reopened.presentation);
        let sheet = document.presentation().slides[0].id;
        super::super::run_workbook_macro(
            &mut document,
            sheet,
            r#"
Sub EditIcons()
    Dim rule As IconSetCondition
    Set rule = Range("A1").FormatConditions(1)
    rule.IconSet = ThisWorkbook.IconSets(xl5Arrows)
    rule.ShowIconOnly = False
End Sub
"#,
            "EditIcons",
            &[],
        )
        .unwrap();
        let saved = reopened
            .source
            .save(document.presentation(), Default::default())
            .unwrap();
        let result = ibis_formats::open(saved).unwrap();
        let model = sheet_of_slide(&result.presentation.slides[0]).unwrap();
        assert!(model.conditional_x14.is_empty());
        let CfKind::IconSet {
            set,
            values,
            show_value,
            custom,
            ..
        } = &model.conditional[0].rules[0].kind
        else {
            panic!("Replacement icon set was lost");
        };
        assert_eq!(
            (set.as_str(), values.len(), *show_value, *custom),
            ("5Arrows", 5, true, false)
        );
    }

    #[test]
    fn vba_data_bars_use_saved_conditional_format_thresholds_and_style() {
        use ibis_doc_model::{
            CfKind, DataBarAxisPosition, DataBarDirection, Document, Rgb,
            sheet_calc::sheet_of_slide,
        };
        let opened =
            ibis_formats::open(ibis_formats::blank_file(ibis_formats::Kind::Workbook).unwrap())
                .unwrap();
        let mut document = Document::new(opened.presentation);
        let sheet = document.presentation().slides[0].id;
        let result = super::super::run_workbook_macro(
            &mut document,
            sheet,
            r#"
Sub FormatBars()
    Dim bar As Databar
    Range("C2").Value2 = 75
    Set bar = Range("C2:C4").FormatConditions.AddDatabar
    bar.MinPoint.Modify NewValue:=25, NewType:=xlConditionValuePercentile
    bar.MaxPoint.Modify xlConditionValueNumber, 150
    bar.BarColor.Color = RGB(12, 34, 56)
    bar.BarFillType = xlDataBarFillSolid
    bar.AxisPosition = xlDataBarAxisMidpoint
    bar.Direction = xlRTL
    bar.PercentMin = 12
    bar.PercentMax = 95
    bar.ShowValue = False
    Debug.Print bar.Type, bar.MinPoint.Type, bar.MinPoint.Value, bar.MaxPoint.Value
    Debug.Print bar.BarFillType, bar.Direction, bar.AxisPosition, bar.PercentMin, bar.PercentMax
    On Error Resume Next
    bar.MaxPoint.Modify xlConditionValuePercentile, 101
    Debug.Print Err.Number, bar.MaxPoint.Value, bar.ShowValue
End Sub
"#,
            "FormatBars",
            &[],
        )
        .unwrap();
        assert_eq!(
            result.immediate_output,
            ["4\t5\t25\t150", "0\t-5004\t1\t12\t95", "1004\t150\tFalse"]
        );
        let saved = opened
            .source
            .save(document.presentation(), Default::default())
            .unwrap();
        let reopened = ibis_formats::open(saved).unwrap();
        let worksheet = sheet_of_slide(&reopened.presentation.slides[0]).unwrap();
        let CfKind::DataBar {
            show_value,
            min,
            max,
            color,
            gradient,
            direction,
            axis_position,
            ..
        } = &worksheet.conditional[0].rules[0].kind
        else {
            panic!("Data bar was lost")
        };
        assert!(!show_value);
        let (_, overlay) = crate::conditional::apply(worksheet).unwrap();
        assert!(overlay.bars.iter().any(|bar| bar.cell == (1, 2)));
        assert_eq!(min.value.as_deref(), Some("25"));
        assert_eq!(max.value.as_deref(), Some("150"));
        assert_eq!(*color, Rgb(0x0c2238));
        assert!(!gradient);
        assert!(*direction == DataBarDirection::RightToLeft);
        assert!(*axis_position == Some(DataBarAxisPosition::Midpoint));
    }

    #[test]
    fn vba_color_scale_criterion_edits_use_the_same_rule_as_display_and_save() {
        let opened =
            ibis_formats::open(ibis_formats::blank_file(ibis_formats::Kind::Workbook).unwrap())
                .unwrap();
        let mut document = ibis_doc_model::Document::new(opened.presentation);
        let sheet = document.presentation().slides[0].id;
        let source = r#"
Sub Define()
    Range("A1") = 10
    Range("A2") = 20
    Range("A3") = 30
    Dim scale As ColorScale
    Set scale = Range("A1:A3").FormatConditions.AddColorScale(ColorScaleType:=3)
    scale.ColorScaleCriteria(2).Type = xlConditionValueNumber
    scale.ColorScaleCriteria.Item(Index:=2).Value = 20
    scale.ColorScaleCriteria(2).FormatColor.Color = RGB(24, 42, 65)
    Debug.Print scale.Type, scale.ColorScaleCriteria.Count, scale.ColorScaleCriteria(2).Value
    Debug.Print Range("A2").DisplayFormat.Interior.Color = RGB(24, 42, 65)
End Sub
"#;
        let result =
            super::super::run_workbook_macro(&mut document, sheet, source, "Define", &[]).unwrap();
        assert_eq!(result.immediate_output, ["3	3	20", "True"]);
        let bytes = opened
            .source
            .save(document.presentation(), Default::default())
            .unwrap();
        let reopened = ibis_formats::open(bytes).unwrap();
        let data =
            ibis_doc_model::sheet_calc::sheet_of_slide(&reopened.presentation.slides[0]).unwrap();
        let ibis_doc_model::CfKind::ColorScale(points) = &data.conditional[0].rules[0].kind else {
            panic!("saved scale was lost");
        };
        assert_eq!(points[1].0.kind, "num");
        assert_eq!(points[1].0.value.as_deref(), Some("20"));
        assert_eq!(points[1].1, ibis_doc_model::Rgb(0x182a41));
    }

    #[test]
    fn vba_format_conditions_add_modify_display_and_delete_without_changing_base_style() {
        use ibis_doc_model::Document;
        let opened =
            ibis_formats::open(ibis_formats::blank_file(ibis_formats::Kind::Workbook).unwrap())
                .unwrap();
        let mut document = Document::new(opened.presentation);
        let id = document.presentation().slides[0].id;
        let source = r#"
Sub Define()
    Dim first As FormatCondition, second As FormatCondition
    Range("A1").Value2 = 5
    Set first = Range("A1:A2").FormatConditions.Add(Type:=xlExpression, Formula1:="=A1=5")
    first.Font.Bold = True
    first.StopIfTrue = False
    Set second = Range("A1:A2").FormatConditions.Add(xlCellValue, xlBetween, 1, 7)
    second.Interior.Color = RGB(255, 0, 0)
    Debug.Print Range("A1:A2").FormatConditions.Count, Range("A1").DisplayFormat.Interior.Color
    Debug.Print Range("A1").Font.Bold, Range("A1").DisplayFormat.Font.Bold
    first.Delete
    Debug.Print second.Priority, second.AppliesTo.Address
    second.Modify xlCellValue, xlGreater, 7
    Debug.Print second.Operator, Range("A1").DisplayFormat.Font.Bold
End Sub
"#;
        let result =
            super::super::run_workbook_macro(&mut document, id, source, "Define", &[]).unwrap();
        assert_eq!(
            result.immediate_output,
            ["2\t255", "False\tTrue", "1\t$A$1:$A$2", "5\tFalse"]
        );
        let saved = opened
            .source
            .save(document.presentation(), Default::default())
            .unwrap();
        let reopened = ibis_formats::open(saved).unwrap();
        let sheet =
            ibis_doc_model::sheet_calc::sheet_of_slide(&reopened.presentation.slides[0]).unwrap();
        assert_eq!(sheet.conditional.len(), 1);
        assert!(document.undo());
        let sheet =
            ibis_doc_model::sheet_calc::sheet_of_slide(&document.presentation().slides[0]).unwrap();
        assert!(sheet.conditional.is_empty());
    }
}
