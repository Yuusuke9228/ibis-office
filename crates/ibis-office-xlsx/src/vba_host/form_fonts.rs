// SPDX-License-Identifier: AGPL-3.0-only

use gpui_kit::{FontWeight, Styled, prelude::FluentBuilder, px};
use ibis_vba::{HostError, ObjectHandle, Value};

use super::{CONTROL_HANDLE_MASK, ControlKind, RuntimeForm, address_flag, range_geometry_argument};

const BASE: u64 = CONTROL_HANDLE_MASK | (1 << 48);
const ROOT: u64 = BASE + 1024;
pub(super) const BOLD_WEIGHT: i16 = 700;
pub(super) const NORMAL_WEIGHT: i16 = 400;

#[derive(Clone, Debug, PartialEq, Eq)]
pub(crate) struct FormFont {
    pub(crate) family: String,
    pub(crate) size: i64,
    pub(crate) weight: i16,
    pub(crate) charset: i16,
    pub(crate) italic: bool,
    pub(crate) underline: bool,
    pub(crate) strikethrough: bool,
}

impl Default for FormFont {
    fn default() -> Self {
        Self {
            family: "MS Sans Serif".into(),
            size: 80_000,
            weight: NORMAL_WEIGHT,
            charset: 1,
            italic: false,
            underline: false,
            strikethrough: false,
        }
    }
}

pub(super) fn supports_font(kind: ControlKind) -> bool {
    matches!(
        kind,
        ControlKind::Label
            | ControlKind::Button(_)
            | ControlKind::ToggleButton
            | ControlKind::Frame
            | ControlKind::CheckBox
            | ControlKind::OptionButton
            | ControlKind::TextBox
            | ControlKind::ListBox
            | ControlKind::ComboBox { .. }
            | ControlKind::TabStrip
            | ControlKind::MultiPage
    )
}

pub(super) fn value(index: usize) -> Value {
    Value::Object(ObjectHandle(BASE + index as u64))
}

pub(super) fn root() -> Value {
    Value::Object(ObjectHandle(ROOT))
}

pub(super) enum Owner {
    Form,
    Control(usize),
}

impl Owner {
    pub(super) fn find(form: &RuntimeForm, handle: ObjectHandle) -> Option<Self> {
        if handle.0 == ROOT {
            return Some(Self::Form);
        }
        let index = usize::try_from(handle.0.checked_sub(BASE)?).ok()?;
        (index < 1024 && form.contains_control(index) && supports_font(form.controls[index].kind))
            .then_some(Self::Control(index))
    }

    pub(super) fn font<'a>(&self, form: &'a RuntimeForm) -> &'a Option<FormFont> {
        match *self {
            Self::Form => &form.font,
            Self::Control(index) => &form.controls[index].editing.font,
        }
    }

    pub(super) fn font_mut<'a>(&self, form: &'a mut RuntimeForm) -> &'a mut Option<FormFont> {
        match *self {
            Self::Form => &mut form.font,
            Self::Control(index) => &mut form.controls[index].editing.font,
        }
    }
}

impl FormFont {
    pub(crate) fn caption<E: Styled + FluentBuilder>(&self, mut element: E, scale: f64) -> E {
        let size = self.size as f64 / 10_000. * scale;
        if !self.family.is_empty() {
            element = element.font_family(self.family.clone());
        }
        element
            .text_size(px(size.min(1024.) as f32))
            .font_weight(FontWeight(f32::from(self.weight)))
            .when(self.italic, |element| element.italic())
            .when(self.underline, |element| element.underline())
            .when(self.strikethrough, |element| element.line_through())
    }

    pub(super) fn member(
        &self,
        name: &str,
        arguments: &[Value],
    ) -> Result<Option<Value>, HostError> {
        if !arguments.is_empty() {
            return Err(HostError::new(450, "Font properties take no arguments"));
        }
        Ok(Some(match name {
            "name" => Value::Text(self.family.clone()),
            "size" => Value::Currency(self.size),
            "bold" => Value::Boolean(self.weight >= BOLD_WEIGHT),
            "weight" => Value::Integer(self.weight),
            "charset" => Value::Integer(self.charset),
            "italic" => Value::Boolean(self.italic),
            "underline" => Value::Boolean(self.underline),
            "strikethrough" => Value::Boolean(self.strikethrough),
            _ => return Ok(None),
        }))
    }

    pub(super) fn set_member(
        &mut self,
        name: &str,
        arguments: &[Value],
        value: Value,
    ) -> Result<(), HostError> {
        if !arguments.is_empty() {
            return Err(HostError::new(450, "Font properties take no arguments"));
        }
        let invalid = || HostError::new(380, "Invalid Font property value");
        match name {
            "name" => {
                let Value::Text(name) = value else {
                    return Err(HostError::new(13, "Font.Name requires a string"));
                };
                if name.trim().is_empty()
                    || name.contains('\0')
                    || name.encode_utf16().count() > 256
                {
                    return Err(invalid());
                }
                self.family = name;
            }
            "size" => {
                let size = match value {
                    Value::Currency(size) => size,
                    _ => match Value::from_currency_number(
                        value.worksheet_number().ok_or_else(invalid)?,
                    ) {
                        Some(Value::Currency(size)) => size,
                        _ => return Err(invalid()),
                    },
                };
                if !(1..=2_147_483_500).contains(&size) {
                    return Err(invalid());
                }
                self.size = size;
            }
            "bold" => {
                self.weight = if address_flag(Some(&value), false)? {
                    BOLD_WEIGHT
                } else {
                    NORMAL_WEIGHT
                }
            }
            "weight" | "charset" => {
                let maximum = if name == "weight" { 1000 } else { 255 };
                let integer = range_geometry_argument(Some(&value))?
                    .filter(|number| (0..=maximum).contains(number))
                    .ok_or_else(invalid)? as i16;
                if name == "weight" {
                    self.weight = integer;
                } else {
                    self.charset = integer;
                }
            }
            "italic" => self.italic = address_flag(Some(&value), false)?,
            "underline" => self.underline = address_flag(Some(&value), false)?,
            "strikethrough" => self.strikethrough = address_flag(Some(&value), false)?,
            _ => return Err(HostError::new(438, "Unknown Font property")),
        }
        Ok(())
    }
}
