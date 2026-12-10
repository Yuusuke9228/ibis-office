// SPDX-License-Identifier: AGPL-3.0-only

use ibis_vba::{HostError, ObjectHandle, Value};

use super::{
    CONTROL_HANDLE_MASK, ControlKind, FormTab, FormTabStrip, RuntimeControl, RuntimeForm,
    WorksheetHost, address_flag, form_point, form_viewport::ScrollProperty, range_geometry_argument,
};

const TABS_BASE: u64 = 1 << 53;
const TAB_BASE: u64 = 1 << 52;

pub(crate) fn form_tab_accelerator(value: &str) -> Option<&str> {
    match value.chars().next() {
        Some(ch) if ch.is_control() => None,
        Some(ch) => Some(&value[..ch.len_utf8()]),
        None => Some(value),
    }
}

pub(crate) const TRANSITION_EFFECTS: [&str; 13] = [
    "None",
    "CoverUp",
    "CoverRightUp",
    "CoverRight",
    "CoverRightDown",
    "CoverDown",
    "CoverLeftDown",
    "CoverLeft",
    "CoverLeftUp",
    "PushUp",
    "PushRight",
    "PushDown",
    "PushLeft",
];

pub(super) fn transition_constant(name: &str) -> Option<i32> {
    let name = name.strip_prefix("fmtransitioneffect")?;
    TRANSITION_EFFECTS
        .iter()
        .position(|effect| effect.eq_ignore_ascii_case(name))
        .map(|index| index as i32)
}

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

pub(super) fn page_value(form: &RuntimeForm, page: usize) -> Option<Value> {
    let strip = form.controls.get(page)?.parent?;
    let tabs = form.controls.get(strip)?.tabs.as_ref()?;
    tabs.items
        .iter()
        .find(|tab| tab.page == Some(page))
        .map(|tab| tab_value(strip, tab.id))
}

fn strip_value(strip: usize) -> Value {
    Value::Object(ObjectHandle(CONTROL_HANDLE_MASK | strip as u64))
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
        multi_page: bool,
        member: &str,
        arguments: &[Value],
    ) -> Result<Option<Value>, HostError> {
        let collection = if multi_page { "pages" } else { "tabs" };
        let value = match (member, arguments) {
            ("count", []) => Value::Long(self.items.len() as i32),
            (name, []) if name == collection => {
                Value::Object(ObjectHandle(TABS_BASE | strip as u64))
            }
            (name, [index]) if name == collection => self.item(strip, index)?,
            ("selecteditem", []) => self.selected_item(strip),
            ("taborientation", []) => Value::Integer(i16::from(self.orientation)),
            ("style", []) => Value::Integer(i16::from(self.style)),
            ("multirow", []) => Value::Boolean(self.multi_row),
            ("tabfixedwidth", []) => Value::Single(self.fixed_width as f32),
            ("tabfixedheight", []) => Value::Single(self.fixed_height as f32),
            (
                "count" | "tabs" | "pages" | "selecteditem" | "taborientation" | "style"
                | "multirow" | "tabfixedwidth" | "tabfixedheight",
                _,
            ) => return Err(wrong_arguments()),
            (
                "enabled" | "visible" | "value" | "name" | "left" | "top" | "width" | "height"
                | "tag" | "controltiptext" | "parent",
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

    pub(super) fn set_layout(&mut self, member: &str, value: Value) -> Result<(), HostError> {
        let invalid = || HostError::new(380, "Invalid tab layout property");
        match member {
            "taborientation" | "style" => {
                let maximum = if member == "style" { 2 } else { 3 };
                let value = range_geometry_argument(Some(&value))?
                    .filter(|value| (0..=maximum).contains(value))
                    .ok_or_else(invalid)? as u8;
                if member == "style" {
                    self.style = value;
                } else {
                    self.orientation = value;
                }
            }
            "multirow" => self.multi_row = address_flag(Some(&value), false)?,
            "tabfixedwidth" | "tabfixedheight" => {
                let value = form_point(value, true)?;
                if value > 0. && value < 4. {
                    return Err(invalid());
                }
                if member == "tabfixedwidth" {
                    self.fixed_width = value;
                } else {
                    self.fixed_height = value;
                }
            }
            _ => return Err(HostError::new(438, "Unsupported tab layout property")),
        }
        Ok(())
    }

    pub(super) fn selected_item(&self, strip: usize) -> Value {
        self.items
            .get(self.selected as usize)
            .map_or(Value::Nothing, |tab| tab_value(strip, tab.id))
    }

    fn item(&self, strip: usize, index: &Value) -> Result<Value, HostError> {
        Ok(tab_value(strip, self.items[self.item_index(index)?].id))
    }

    fn item_index(&self, index: &Value) -> Result<usize, HostError> {
        let position = match index {
            Value::Text(name) => {
                return self
                    .items
                    .iter()
                    .position(|tab| tab.name.eq_ignore_ascii_case(name))
                    .ok_or_else(missing_tab);
            }
            Value::Byte(index) => i64::from(*index),
            Value::Integer(index) => i64::from(*index),
            Value::Long(index) => i64::from(*index),
            Value::LongLong(index) => *index,
            _ => return Err(HostError::new(13, "Tab index must be a name or integer")),
        };
        usize::try_from(position)
            .ok()
            .filter(|&index| index < self.items.len())
            .ok_or_else(missing_tab)
    }

    fn selected_id(&self) -> Option<u32> {
        self.items.get(self.selected as usize).map(|item| item.id)
    }

    fn restore_selection(&mut self, selected: Option<u32>) {
        self.selected = selected
            .and_then(|id| self.items.iter().position(|item| item.id == id))
            .map_or(-1, |index| index as i32);
    }

    fn add(&mut self, arguments: &[Value], page: Option<usize>) -> Result<usize, HostError> {
        if arguments.len() > 3 {
            return Err(wrong_arguments());
        }
        if self.items.len() >= 1024 {
            return Err(HostError::new(28, "Too many tabs"));
        }
        let index = range_geometry_argument(arguments.get(2))?.unwrap_or(self.items.len() as i64);
        let index = usize::try_from(index)
            .ok()
            .filter(|&index| index <= self.items.len())
            .ok_or_else(|| HostError::new(380, "Invalid Tab insertion index"))?;
        let name = match arguments.first() {
            Some(Value::Text(name)) if !name.is_empty() => name.clone(),
            Some(Value::Missing | Value::Empty | Value::Text(_)) | None => (1..)
                .map(|index| format!("{}{index}", if page.is_some() { "Page" } else { "Tab" }))
                .find(|name| {
                    !self
                        .items
                        .iter()
                        .any(|tab| tab.name.eq_ignore_ascii_case(name))
                })
                .expect("the tab count is bounded"),
            _ => return Err(HostError::new(13, "Tab name must be text")),
        };
        if self
            .items
            .iter()
            .any(|tab| tab.name.eq_ignore_ascii_case(&name))
        {
            return Err(HostError::new(380, "Tab name is already in use"));
        }
        let caption = match arguments.get(1) {
            Some(Value::Text(value)) => value.clone(),
            Some(Value::Missing | Value::Empty) | None => name.clone(),
            _ => return Err(HostError::new(13, "Tab caption must be text")),
        };
        let id = self.next_id;
        self.next_id = id
            .checked_add(1)
            .ok_or_else(|| HostError::new(28, "Too many tab objects"))?;
        let selected = self.selected_id();
        self.items.insert(
            index,
            FormTab {
                id,
                created_at_runtime: true,
                name,
                caption,
                tooltip: String::new(),
                tag: String::new(),
                accelerator: String::new(),
                page,
                transition_effect: 0,
                transition_period: 0,
                enabled: true,
                visible: true,
            },
        );
        if self.items.len() == 1 {
            self.selected = 0;
        } else {
            self.restore_selection(selected);
        }
        Ok(index)
    }
}

impl WorksheetHost<'_> {
    fn form_tabs(&self, strip: usize) -> Result<&FormTabStrip, HostError> {
        self.form
            .as_ref()
            .filter(|form| form.contains_control(strip))
            .and_then(|form| form.controls.get(strip))
            .and_then(|control| control.tabs.as_ref())
            .ok_or_else(|| HostError::new(91, "TabStrip is unavailable"))
    }

    fn form_tabs_mut(&mut self, strip: usize) -> Result<&mut FormTabStrip, HostError> {
        self.form
            .as_mut()
            .filter(|form| form.contains_control(strip))
            .and_then(|form| form.controls.get_mut(strip))
            .and_then(|control| control.tabs.as_mut())
            .ok_or_else(|| HostError::new(91, "TabStrip is unavailable"))
    }

    pub(super) fn edit_tabs(
        &mut self,
        strip: usize,
        member: &str,
        arguments: &[Value],
    ) -> Result<Value, HostError> {
        let form = self
            .form
            .as_mut()
            .filter(|form| form.contains_control(strip))
            .ok_or_else(|| HostError::new(91, "TabStrip is unavailable"))?;
        let new_control_index = form.controls.len();
        let control = &mut form.controls[strip];
        let multipage = control.kind == ControlKind::MultiPage;
        let (width, height) = (control.width, control.height);
        let tabs = control
            .tabs
            .as_mut()
            .ok_or_else(|| HostError::new(91, "TabStrip is unavailable"))?;
        let selected = tabs.selected_id();
        let mut page = None;
        let result = match (member, arguments) {
            ("add", args) => {
                if multipage && new_control_index >= 1024 {
                    return Err(HostError::new(28, "Too many UserForm controls"));
                }
                let index = tabs.add(args, multipage.then_some(new_control_index))?;
                let tab = &tabs.items[index];
                if multipage {
                    page = Some(RuntimeControl::page(strip, tab, width, height));
                }
                tab_value(strip, tab.id)
            }
            ("remove", [argument]) => {
                let index = tabs.item_index(argument)?;
                let removed = tabs.items.remove(index);
                if Some(removed.id) == selected {
                    tabs.selected = if tabs.items.is_empty() {
                        -1
                    } else {
                        index.min(tabs.items.len() - 1) as i32
                    };
                } else {
                    tabs.restore_selection(selected);
                }
                Value::Empty
            }
            ("clear", []) => {
                tabs.items.clear();
                tabs.selected = -1;
                Value::Empty
            }
            _ => return Err(wrong_arguments()),
        };
        let changed = tabs.selected_id() != selected;
        if let Some(page) = page {
            form.controls.push(page);
        }
        if changed {
            self.queue_form_change(strip);
        }
        Ok(result)
    }

    pub(super) fn tab_member(
        &mut self,
        object: ObjectHandle,
        member: &str,
        arguments: &[Value],
    ) -> Result<Option<Value>, HostError> {
        if let Some(strip) = collection(object) {
            let tabs = self.form_tabs(strip)?;
            return Ok(Some(match (member, arguments) {
                ("count", []) => Value::Long(tabs.items.len() as i32),
                ("item", [] | [Value::Missing]) => {
                    return Err(HostError::new(449, "Item requires a CollectionIndex"));
                }
                ("item", [index]) => tabs.item(strip, index)?,
                ("selecteditem", []) => tabs.selected_item(strip),
                ("parent", []) => strip_value(strip),
                ("count" | "item" | "selecteditem" | "parent", _) => return Err(wrong_arguments()),
                _ => return Ok(None),
            }));
        }
        let Some((strip, id)) = tab(object) else {
            return Ok(None);
        };
        let (index, tab) = self
            .form_tabs(strip)?
            .items
            .iter()
            .enumerate()
            .find(|(_, tab)| tab.id == id)
            .ok_or_else(missing_tab)?;
        if (matches!(member, "controls" | "activecontrol" | "cycle" | "scroll") || ScrollProperty::named(member).is_some())
            && let Some(page) = tab.page
        {
            return self.form_member(
                ObjectHandle(CONTROL_HANDLE_MASK | page as u64),
                member,
                arguments,
            );
        }
        if !arguments.is_empty() {
            return Err(wrong_arguments());
        }
        Ok(Some(match member {
            "parent" => strip_value(strip),
            "index" => Value::Integer(index as i16),
            "name" => Value::Text(tab.name.clone()),
            "caption" => Value::Text(tab.caption.clone()),
            "controltiptext" | "tooltip" => Value::Text(tab.tooltip.clone()),
            "tag" => Value::Text(tab.tag.clone()),
            "accelerator" => Value::Text(tab.accelerator.clone()),
            "enabled" => Value::Boolean(tab.enabled),
            "visible" => Value::Boolean(tab.visible),
            "transitioneffect" if tab.page.is_some() => {
                Value::Long(i32::from(tab.transition_effect))
            }
            "transitionperiod" if tab.page.is_some() => {
                Value::Long(i32::from(tab.transition_period))
            }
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
        let tabs = self.form_tabs_mut(strip)?;
        let index = tabs
            .items
            .iter()
            .position(|tab| tab.id == id)
            .ok_or_else(missing_tab)?;
        if (member == "cycle" || ScrollProperty::named(member).is_some())
            && let Some(page) = tabs.items[index].page
        {
            return self.set_form_member(ObjectHandle(CONTROL_HANDLE_MASK | page as u64), member, arguments, value);
        }
        if member == "index" {
            let next = range_geometry_argument(Some(&value))?
                .and_then(|index| usize::try_from(index).ok())
                .filter(|&index| index < tabs.items.len())
                .ok_or_else(|| HostError::new(380, "Invalid Tab index"))?;
            if next != index {
                let selected = tabs.selected_id();
                let tab = tabs.items.remove(index);
                tabs.items.insert(next, tab);
                tabs.restore_selection(selected);
            }
            return Ok(());
        }
        if let ("name", Value::Text(name)) = (member, &value) {
            if tabs.items[index].created_at_runtime
                && !name.is_empty()
                && !tabs
                    .items
                    .iter()
                    .enumerate()
                    .any(|(other, tab)| other != index && tab.name.eq_ignore_ascii_case(name))
            {
                tabs.items[index].name.clone_from(name);
                return Ok(());
            }
            return Err(HostError::new(380, "Invalid Tab name"));
        }
        let tab = &mut tabs.items[index];
        match (member, value) {
            ("activecontrol", _) if tab.page.is_some() => {
                return Err(HostError::new(383, "ActiveControl is read-only"));
            }
            ("caption", Value::Text(value)) => tab.caption = value,
            ("controltiptext" | "tooltip", Value::Text(value)) => tab.tooltip = value,
            ("tag", Value::Text(value)) => tab.tag = value,
            ("accelerator", Value::Text(value)) => {
                let value = form_tab_accelerator(&value)
                    .ok_or_else(|| HostError::new(380, "Invalid Tab accelerator"))?;
                tab.accelerator = value.to_owned();
            }
            ("enabled", value) => tab.enabled = address_flag(Some(&value), false)?,
            ("visible", value) => tab.visible = address_flag(Some(&value), false)?,
            ("transitioneffect", value) if tab.page.is_some() => {
                tab.transition_effect = transition_value(value, 12)? as u8;
            }
            ("transitionperiod", value) if tab.page.is_some() => {
                tab.transition_period = transition_value(value, 10_000)?;
            }
            ("caption" | "controltiptext" | "tooltip" | "tag" | "accelerator", _) => {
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

fn transition_value(value: Value, maximum: i32) -> Result<u16, HostError> {
    let value = value
        .into_long()
        .map_err(|(number, message)| HostError::new(number, message))?;
    if !(0..=maximum).contains(&value) {
        return Err(HostError::new(
            380,
            "Invalid Page transition property value",
        ));
    }
    Ok(value as u16)
}
