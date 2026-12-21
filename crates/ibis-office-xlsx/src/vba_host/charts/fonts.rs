// SPDX-License-Identifier: AGPL-3.0-only

use ibis_doc_model::{Chart, ChartText, Color, Command, Rgb, ShapeKind};
use ibis_vba::{HostError, ObjectHandle, Value};

use super::super::range_format::{color_long, font_size, from_color_long};
use super::{
    APPLICATION_OBJECT, OBJECT_BASE, WorksheetHost, XL_CREATOR_CODE, address_flag, missing_chart,
};

const FONT_BASE: u64 = OBJECT_BASE + (1 << 43);

#[derive(Clone, Copy)]
pub(super) enum TextPart {
    Title,
    Legend,
}

impl TextPart {
    pub(super) fn style(self, chart: &Chart) -> Result<&ChartText, HostError> {
        match self {
            Self::Title => chart.title.as_ref().map(|title| &title.style),
            Self::Legend => chart.legend.as_ref().map(|legend| &legend.text),
        }
        .ok_or_else(missing_chart)
    }

    fn style_mut(self, chart: &mut Chart) -> Result<&mut ChartText, HostError> {
        match self {
            Self::Title => chart.title.as_mut().map(|title| &mut title.style),
            Self::Legend => chart.legend.as_mut().map(|legend| &mut legend.text),
        }
        .ok_or_else(missing_chart)
    }

    pub(super) fn font(self, slot: u64) -> Value {
        Value::Object(ObjectHandle(FONT_BASE + slot * 2 + self as u64))
    }

    fn parent(self, slot: u64) -> Value {
        Value::Object(ObjectHandle(OBJECT_BASE + slot * 4 + 2 + self as u64))
    }
}

impl WorksheetHost<'_> {
    pub(super) fn chart_font(&self, object: ObjectHandle) -> Option<(u64, TextPart)> {
        let offset = object.0.checked_sub(FONT_BASE)?;
        let slot = offset / 2;
        self.ranges.charts.get(usize::try_from(slot).ok()?)?;
        let part = if offset % 2 == 0 {
            TextPart::Title
        } else {
            TextPart::Legend
        };
        Some((slot, part))
    }

    pub(super) fn chart_font_member(
        &self,
        slot: u64,
        part: TextPart,
        name: &str,
        args: &[Value],
    ) -> Result<Option<Value>, HostError> {
        if !args.is_empty() {
            return Err(HostError::new(450, "Font properties take no arguments"));
        }
        let style = part.style(self.chart_at_slot(slot).ok_or_else(missing_chart)?)?;
        Ok(Some(match name {
            "application" => Value::Object(APPLICATION_OBJECT),
            "creator" => Value::Long(XL_CREATOR_CODE),
            "parent" => part.parent(slot),
            "bold" => Value::Boolean(style.bold),
            "size" => Value::Double(f64::from(style.size) / 100.0),
            "name" => {
                let theme_font = self
                    .staged
                    .presentation()
                    .theme_fonts
                    .as_ref()
                    .and_then(|theme| theme.minor.latin.as_deref());
                Value::Text(
                    style
                        .font
                        .as_deref()
                        .or(theme_font)
                        .unwrap_or("Calibri")
                        .into(),
                )
            }
            "color" => color_long(style.color.map_or(Rgb::BLACK, |color| color.rgb)),
            _ => return Ok(None),
        }))
    }

    pub(super) fn set_chart_font_member(
        &mut self,
        slot: u64,
        part: TextPart,
        name: &str,
        args: &[Value],
        value: Value,
    ) -> Result<(), HostError> {
        if !args.is_empty() {
            return Err(HostError::new(450, "Font properties take no arguments"));
        }
        let (sheet, id) = self.ranges.charts[slot as usize];
        self.require_drawing_edit(sheet)?;
        let chart = self.chart_at_slot(slot).ok_or_else(missing_chart)?;
        if chart.ex.is_some() {
            return Err(HostError::new(
                445,
                "Font settings are unavailable for this chart type",
            ));
        }
        let mut updated = chart.clone();
        let style = part.style_mut(&mut updated)?;
        match name {
            "bold" => style.bold = address_flag(Some(&value), false)?,
            "size" => style.size = font_size(&value)?,
            "name" => {
                let Value::Text(name) = value else {
                    return Err(HostError::new(13, "Font.Name requires a string"));
                };
                if name.trim().is_empty()
                    || name.encode_utf16().count() > 255
                    || name
                        .chars()
                        .any(|c| c.is_control() || matches!(c, '\u{fffe}' | '\u{ffff}'))
                {
                    return Err(HostError::new(1004, "Invalid font name"));
                }
                style.font_source = ibis_doc_model::ChartFontSource::Direct;
                style.font = Some(name);
            }
            "color" => style.color = Some(Color::opaque(from_color_long(&value)?)),
            _ => return Err(HostError::new(438, "Unsupported chart font property")),
        }
        if updated == *chart {
            return Ok(());
        }
        self.write_drawing_command(Command::SetShapeKind {
            slide: sheet,
            shape: id,
            kind: Box::new(ShapeKind::Chart(Box::new(updated))),
        })
    }
}
