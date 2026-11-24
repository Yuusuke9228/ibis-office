// SPDX-License-Identifier: AGPL-3.0-only

use ibis_vba::{HostError, ObjectHandle, Value};

use super::{FormTabStrip, WorksheetHost, address_flag, range_geometry_argument};

const TABS_BASE: u64 = 1 << 53;
const TAB_BASE: u64 = 1 << 52;

pub(super) fn collection(object: ObjectHandle) -> Option<usize> {
    let index = object.0.checked_sub(TABS_BASE)?;
    (index <= 1023).then_some(index as usize)
}

pub(super) fn tab(object: ObjectHandle) -> Option<(usize, u32)> {
    let payload = object.0.checked_sub(TAB_BASE)?;
    let strip = payload >> 32;
    (strip <= 1023).then_some((strip as usize, payload as u32))
}

pub(super) fn object_type(object: ObjectHandle) -> Option<&'static str> {
    if collection(object).is_some() {
        Some("Tabs")
    } else if tab(object).is_some() {
        Some("Tab")
    } else {
        None
    }
}

fn tab_value(strip: usize, id: u32) -> Value {
    Value::Object(ObjectHandle(
        TAB_BASE | (strip as u64) << 32 | u64::from(id),
    ))
}

fn wrong_arguments() -> HostError {
    HostError::new(450, "Invalid TabStrip member arguments")
}

fn missing_tab() -> HostError {
    HostError::new(9, "Tab was not found")
}

impl FormTabStrip {
    pub(super) fn strip_member(
        &self,
        strip: usize,
        member: &str,
        arguments: &[Value],
    ) -> Result<Option<Value>, HostError> {
        let value = match (member, arguments) {
            ("count", []) => Value::Long(self.items.len() as i32),
            ("tabs", []) => Value::Object(ObjectHandle(TABS_BASE | strip as u64)),
            ("tabs", [index]) => self.item(strip, index)?,
            ("selecteditem", []) => self.selected_item(strip),
            ("count" | "tabs" | "selecteditem", _) => return Err(wrong_arguments()),
            (
                "enabled" | "visible" | "value" | "name" | "left" | "top" | "width" | "height"
                | "tag" | "controltiptext",
                _,
            ) => return Ok(None),
            (name, [])
                if let Some(tab) = self
                    .items
                    .iter()
                    .find(|tab| tab.name.eq_ignore_ascii_case(name)) =>
            {
                tab_value(strip, tab.id)
            }
            _ => return Ok(None),
        };
        Ok(Some(value))
    }

    pub(super) fn selected_item(&self, strip: usize) -> Value {
        self.items
            .get(self.selected as usize)
            .map_or(Value::Nothing, |tab| tab_value(strip, tab.id))
    }

    fn item(&self, strip: usize, index: &Value) -> Result<Value, HostError> {
        let tab = match index {
            Value::Text(name) => self
                .items
                .iter()
                .find(|tab| tab.name.eq_ignore_ascii_case(name)),
            value => range_geometry_argument(Some(value))?
                .and_then(|index| usize::try_from(index).ok())
                .and_then(|index| self.items.get(index)),
        }
        .ok_or_else(missing_tab)?;
        Ok(tab_value(strip, tab.id))
    }
}

impl WorksheetHost<'_> {
    fn form_tabs(&self, strip: usize) -> Result<&FormTabStrip, HostError> {
        self.form
            .as_ref()
            .and_then(|form| form.controls.get(strip))
            .and_then(|control| control.tabs.as_ref())
            .ok_or_else(|| HostError::new(91, "TabStrip is unavailable"))
    }

    pub(super) fn tab_member(
        &self,
        object: ObjectHandle,
        member: &str,
        arguments: &[Value],
    ) -> Result<Option<Value>, HostError> {
        if let Some(strip) = collection(object) {
            let tabs = self.form_tabs(strip)?;
            return Ok(Some(match (member, arguments) {
                ("count", []) => Value::Long(tabs.items.len() as i32),
                ("item", [index]) => tabs.item(strip, index)?,
                ("selecteditem", []) => tabs.selected_item(strip),
                ("count" | "item" | "selecteditem", _) => return Err(wrong_arguments()),
                _ => return Ok(None),
            }));
        }
        let Some((strip, id)) = tab(object) else {
            return Ok(None);
        };
        if !arguments.is_empty() {
            return Err(wrong_arguments());
        }
        let (index, tab) = self
            .form_tabs(strip)?
            .items
            .iter()
            .enumerate()
            .find(|(_, tab)| tab.id == id)
            .ok_or_else(missing_tab)?;
        Ok(Some(match member {
            "index" => Value::Integer(index as i16),
            "name" => Value::Text(tab.name.clone()),
            "caption" => Value::Text(tab.caption.clone()),
            "tooltip" => Value::Text(tab.tooltip.clone()),
            "tag" => Value::Text(tab.tag.clone()),
            "accelerator" => Value::Text(tab.accelerator.clone()),
            "enabled" => Value::Boolean(tab.enabled),
            "visible" => Value::Boolean(tab.visible),
            _ => return Ok(None),
        }))
    }

    pub(super) fn enumerate_tabs(&self, strip: usize) -> Result<Option<Vec<Value>>, HostError> {
        Ok(Some(
            self.form_tabs(strip)?
                .items
                .iter()
                .map(|tab| tab_value(strip, tab.id))
                .collect(),
        ))
    }

    pub(super) fn set_tab_member(
        &mut self,
        strip: usize,
        id: u32,
        member: &str,
        arguments: &[Value],
        value: Value,
    ) -> Result<(), HostError> {
        if !arguments.is_empty() {
            return Err(wrong_arguments());
        }
        let tabs = self
            .form
            .as_mut()
            .and_then(|form| form.controls.get_mut(strip))
            .and_then(|control| control.tabs.as_mut())
            .ok_or_else(|| HostError::new(91, "TabStrip is unavailable"))?;
        let index = tabs
            .items
            .iter()
            .position(|tab| tab.id == id)
            .ok_or_else(missing_tab)?;
        if member == "index" {
            let next = range_geometry_argument(Some(&value))?
                .and_then(|index| usize::try_from(index).ok())
                .filter(|&index| index < tabs.items.len())
                .ok_or_else(|| HostError::new(380, "Invalid Tab index"))?;
            if next != index {
                let selected = tabs.items.get(tabs.selected as usize).map(|item| item.id);
                let tab = tabs.items.remove(index);
                tabs.items.insert(next, tab);
                tabs.selected = selected
                    .and_then(|id| tabs.items.iter().position(|item| item.id == id))
                    .map_or(-1, |index| index as i32);
            }
            return Ok(());
        }
        let tab = &mut tabs.items[index];
        match (member, value) {
            ("caption", Value::Text(value)) => tab.caption = value,
            ("tooltip", Value::Text(value)) => tab.tooltip = value,
            ("tag", Value::Text(value)) => tab.tag = value,
            ("accelerator", Value::Text(value)) => {
                if value.encode_utf16().count() > 1 {
                    return Err(HostError::new(380, "Tab accelerator must be one character"));
                }
                tab.accelerator = value;
            }
            ("enabled", value) => tab.enabled = address_flag(Some(&value), false)?,
            ("visible", value) => tab.visible = address_flag(Some(&value), false)?,
            ("caption" | "tooltip" | "tag" | "accelerator", _) => {
                return Err(HostError::new(13, "Tab property requires text"));
            }
            _ => {
                return Err(HostError::new(
                    438,
                    "Tab property is unavailable for assignment",
                ));
            }
        }
        Ok(())
    }
}
