// SPDX-License-Identifier: AGPL-3.0-only

use std::borrow::Cow;
use std::collections::BTreeSet;

use ibis_vba::{HostError, Value, VbaArray};

use super::{form_point, range_geometry_argument};

const MAX_ITEMS: usize = 4096;
const MAX_LIST_BYTES: usize = 8 * 1024 * 1024;

#[derive(Default)]
enum DropDownWidth {
    #[default]
    TextBox,
    Control,
    Points(f64),
}

struct MultiSelection {
    rows: BTreeSet<usize>,
    anchor: Option<usize>,
    extended: bool,
}

#[derive(Clone, Copy)]
pub(crate) enum ListSelectionGesture {
    Select,
    Toggle,
    Extend,
    Focus,
}

#[derive(Default)]
pub(crate) struct ListBox {
    pub items: Vec<String>,
    pub selected: Option<usize>,
    edit_text: Option<String>,
    row_source: String,
    index_bound: bool,
    text_column: Option<i16>,
    drop_down_rows: Option<u32>,
    drop_down_width: DropDownWidth,
    option_style: bool,
    multi_selection: Option<MultiSelection>,
    bytes: usize,
}

impl ListBox {
    pub(crate) const MAX_SOURCE_ROWS: usize = MAX_ITEMS;
    pub(crate) const DEFAULT_DROP_DOWN_ROWS: u32 = 8;

    pub fn editable(value: String) -> Self {
        Self {
            edit_text: Some(value),
            drop_down_rows: Some(Self::DEFAULT_DROP_DOWN_ROWS),
            ..Self::default()
        }
    }

    pub fn text(&self) -> Cow<'_, str> {
        self.project_text(&self.items, self.selected)
    }

    fn project_text<'a>(&'a self, items: &'a [String], row: Option<usize>) -> Cow<'a, str> {
        match row {
            Some(row) if self.text_column() == 0 => Cow::Owned(row.to_string()),
            Some(row) => Cow::Borrowed(items[row].as_str()),
            None => Cow::Borrowed(self.edit_text.as_deref().unwrap_or_default()),
        }
    }

    fn text_column(&self) -> i16 {
        self.text_column.unwrap_or(-1)
    }

    fn find_row(
        &self,
        items: &[String],
        text: &str,
        by_text: bool,
        ignoring_case: bool,
    ) -> Option<usize> {
        if by_text && self.text_column() == 0 {
            return text
                .parse::<usize>()
                .ok()
                .filter(|&row| row < items.len() && row.to_string() == text);
        }
        items.iter().position(|item| {
            if ignoring_case {
                item.eq_ignore_ascii_case(text)
            } else {
                item == text
            }
        })
    }

    pub(crate) fn row_source(&self) -> &str {
        &self.row_source
    }

    pub(crate) fn with_row_source(mut self, source: &str) -> Self {
        self.row_source = source.to_owned();
        self
    }

    pub(crate) fn with_index_binding(mut self, enabled: bool) -> Self {
        self.index_bound = enabled;
        self
    }

    pub(crate) fn with_text_column(mut self, column: i16) -> Self {
        self.text_column = Some(column);
        self
    }

    pub(crate) fn with_drop_down_rows(mut self, rows: Option<u32>) -> Self {
        self.drop_down_rows = rows;
        self
    }

    pub(crate) fn drop_down_rows(&self) -> usize {
        self.drop_down_rows.unwrap_or(Self::DEFAULT_DROP_DOWN_ROWS) as usize
    }

    pub(crate) fn with_stored_list_width(mut self, points: f64) -> Self {
        if points > 0. {
            self.drop_down_width = DropDownWidth::Points(points);
        }
        self
    }

    pub(crate) fn with_option_style(mut self, enabled: bool) -> Self {
        self.option_style = enabled;
        self
    }

    pub(crate) fn show_option_buttons(&self) -> bool {
        self.option_style
    }

    pub(crate) fn with_multi_selection(mut self, mode: u8) -> Self {
        self.set_multi_selection(mode);
        self
    }

    pub(crate) fn is_multi_select(&self) -> bool {
        self.multi_selection.is_some()
    }

    fn selection_mode(&self) -> u8 {
        self.multi_selection
            .as_ref()
            .map_or(0, |selection| if selection.extended { 2 } else { 1 })
    }

    pub(crate) fn row_is_selected(&self, row: usize) -> bool {
        self.multi_selection
            .as_ref()
            .map_or(self.selected == Some(row), |selected| {
                selected.rows.contains(&row)
            })
    }

    pub(crate) fn choose_row(&mut self, row: usize, gesture: ListSelectionGesture) -> bool {
        let Some(selection) = &mut self.multi_selection else {
            return self.select(Some(row));
        };
        let focused = self.selected.replace(row);
        if matches!(gesture, ListSelectionGesture::Focus) {
            return false;
        }
        if !selection.extended || matches!(gesture, ListSelectionGesture::Toggle) {
            selection.anchor = Some(row);
            if !selection.rows.remove(&row) {
                selection.rows.insert(row);
            }
            return true;
        }
        let anchor = if matches!(gesture, ListSelectionGesture::Extend) {
            selection.anchor.or(focused).unwrap_or(row)
        } else {
            row
        };
        selection.anchor = Some(anchor);
        let next: BTreeSet<_> = (anchor.min(row)..=anchor.max(row)).collect();
        let changed = selection.rows != next;
        selection.rows = next;
        changed
    }

    pub(crate) fn move_row_focus(&mut self, forward: bool, gesture: ListSelectionGesture) -> bool {
        let Some(selection) = &self.multi_selection else {
            return false;
        };
        let Some(last) = self.items.len().checked_sub(1) else {
            return false;
        };
        let row = match self.selected {
            Some(row) if forward => (row + 1).min(last),
            Some(row) => row.saturating_sub(1),
            None if forward => 0,
            None => last,
        };
        let gesture = if selection.extended {
            gesture
        } else {
            ListSelectionGesture::Focus
        };
        self.choose_row(row, gesture)
    }

    fn set_multi_selection(&mut self, mode: u8) {
        match (mode, self.multi_selection.as_mut()) {
            (0, Some(selected)) => {
                self.selected = self
                    .selected
                    .filter(|row| selected.rows.contains(row))
                    .or_else(|| selected.rows.first().copied());
                self.multi_selection = None;
            }
            (0, None) => {}
            (_, Some(selection)) => selection.extended = mode == 2,
            (_, None) => {
                self.multi_selection = Some(MultiSelection {
                    rows: self.selected.into_iter().collect(),
                    anchor: self.selected,
                    extended: mode == 2,
                })
            }
        }
    }

    pub(crate) fn drop_down_width(&self, control: f64, button: f64) -> f64 {
        match self.drop_down_width {
            DropDownWidth::TextBox => (control - button).max(0.),
            DropDownWidth::Control => control,
            DropDownWidth::Points(points) => points,
        }
    }

    pub(crate) fn restore_bound_value(&mut self, saved: &str) -> Result<(), &'static str> {
        if saved.is_empty() {
            return Ok(());
        }
        if self.index_bound {
            let row = saved
                .parse::<usize>()
                .ok()
                .filter(|&row| row < self.items.len())
                .ok_or("The persisted bound list index is unavailable")?;
            self.select(Some(row));
        } else if self.text_column() == 0
            && let Some(row) = self.find_row(&self.items, saved, false, false)
        {
            self.select(Some(row));
        }
        Ok(())
    }

    pub(super) fn load_source_rows(
        &mut self,
        source: &str,
        rows: impl Iterator<Item = String>,
    ) -> Result<bool, HostError> {
        self.replace_items(source, rows.map(Ok))
    }

    fn replace_items(
        &mut self,
        source: &str,
        rows: impl Iterator<Item = Result<String, HostError>>,
    ) -> Result<bool, HostError> {
        let mut items = Vec::new();
        let mut bytes = 0;
        for text in rows {
            let text = text?;
            bytes += text.len();
            if items.len() == MAX_ITEMS || bytes > MAX_LIST_BYTES {
                return Err(HostError::new(28, "UserForm list exceeds its size limit"));
            }
            items.push(text);
        }
        if self.row_source == source && self.items == items {
            return Ok(false);
        }
        let selected = self
            .edit_text
            .as_ref()
            .filter(|text| !text.is_empty())
            .and_then(|text| self.find_row(&items, text, true, false));
        let changed = if let Some(selection) = &self.multi_selection {
            !selection.rows.is_empty()
        } else {
            self.selected != selected
                || self.text() != self.project_text(&items, selected)
                || (!self.index_bound
                    && selected.is_some_and(|row| self.items.get(row) != items.get(row)))
        };
        self.items = items;
        self.bytes = bytes;
        self.selected = selected;
        if let Some(selection) = &mut self.multi_selection {
            selection.rows.clear();
            selection.anchor = None;
        }
        self.row_source = source.to_owned();
        Ok(changed)
    }

    fn items_array(&self, transpose: bool) -> Result<Value, HostError> {
        let row = (0, self.items.len() as i32 - 1);
        let column = (0, 0);
        let bounds = if transpose {
            vec![column, row]
        } else {
            vec![row, column]
        };
        let items = self.items.iter().cloned().map(Value::Text).collect();
        VbaArray::from_automation_values(bounds, items)
            .map(|array| Value::Array(Box::new(array)))
            .ok_or_else(|| HostError::new(7, "The UserForm list array is unavailable"))
    }

    fn set_items_array(&mut self, value: &Value, transpose: bool) -> Result<bool, HostError> {
        let mismatch = || {
            HostError::new(
                13,
                if transpose {
                    "UserForm Column requires a one- or two-dimensional array"
                } else {
                    "UserForm List requires a two-dimensional array"
                },
            )
        };
        let Value::Array(array) = value else {
            return Err(mismatch());
        };
        let ((lo, hi), column) = match array.bounds() {
            [rows] if transpose => (*rows, None),
            [first, second] => {
                let (rows, &(column, last_column)) = if transpose {
                    (second, first)
                } else {
                    (first, second)
                };
                if column != last_column {
                    return Err(HostError::new(
                        380,
                        "This UserForm list accepts a single column",
                    ));
                }
                (*rows, Some(column))
            }
            _ => return Err(mismatch()),
        };
        if i64::from(hi) - i64::from(lo) + 1 > MAX_ITEMS as i64 {
            return Err(HostError::new(28, "UserForm list exceeds its size limit"));
        }
        self.replace_items(
            "",
            (lo..=hi).map(|row| {
                let value = match column {
                    Some(column) if transpose => array.value_at(&[column, row]),
                    Some(column) => array.value_at(&[row, column]),
                    None => array.value_at(&[row]),
                };
                item_text(&value.ok_or_else(bad_index)?)
            }),
        )
    }

    fn column_row(&self, column: &Value, row: Option<&Value>) -> Result<Option<usize>, HostError> {
        if *column != Value::Missing {
            require_column(column)?;
        }
        match row {
            None | Some(Value::Missing) => Ok(self.selected),
            Some(row) => self.index(row, false).map(Some),
        }
    }

    pub fn enter_text(&mut self, text: String) -> Result<bool, HostError> {
        self.enter_text_matching(text, true)
    }

    fn enter_text_matching(&mut self, text: String, by_text: bool) -> Result<bool, HostError> {
        let Some(edited) = &self.edit_text else {
            return Err(HostError::new(438, "The list does not accept free text"));
        };
        if text.len() > MAX_LIST_BYTES {
            return Err(HostError::new(14, "ComboBox text limit exceeded"));
        }
        if let Some(row) = self.find_row(&self.items, &text, by_text, true) {
            return Ok(self.select(Some(row)));
        }
        let changed = self.selected.is_some() || *edited != text;
        self.selected = None;
        self.edit_text = Some(text);
        Ok(changed)
    }

    pub fn select(&mut self, index: Option<usize>) -> bool {
        let editing = self.edit_text.as_ref().is_some_and(|text| !text.is_empty());
        let changed = self.selected != index || editing;
        self.selected = index;
        if let Some(text) = &mut self.edit_text {
            text.clear();
        }
        changed
    }

    pub(super) fn call(
        &mut self,
        name: &str,
        args: &[Value],
    ) -> Result<Option<(Value, bool)>, HostError> {
        if !self.row_source.is_empty() && matches!(name, "additem" | "removeitem" | "clear") {
            return Err(bound_list());
        }
        let mut changed = false;
        let result = match (name, args) {
            ("rowsource", []) => Value::Text(self.row_source.clone()),
            ("listcount", []) => Value::Long(self.items.len() as i32),
            ("liststyle", []) => Value::Integer(i16::from(self.option_style)),
            ("multiselect", []) => Value::Integer(i16::from(self.selection_mode())),
            ("boundcolumn", []) => Value::Integer(i16::from(!self.index_bound)),
            ("textcolumn", []) => Value::Integer(self.text_column()),
            ("listrows", []) if let Some(rows) = self.drop_down_rows => Value::Long(rows as i32),
            ("listrows", _) if self.drop_down_rows.is_some() => {
                return Err(HostError::new(450, "ListRows does not take arguments"));
            }
            ("listwidth", []) => Value::Single(match self.drop_down_width {
                DropDownWidth::Points(points) => points as f32,
                _ => 0.,
            }),
            ("listindex", []) => self.list_index(),
            ("value", []) if self.is_multi_select() => Value::Null,
            ("value", []) if self.index_bound => self.list_index(),
            ("value", []) => self.selected.map_or_else(
                || {
                    self.edit_text
                        .as_ref()
                        .map_or(Value::Null, |text| Value::Text(text.clone()))
                },
                |index| Value::Text(self.items[index].clone()),
            ),
            ("text", []) => Value::Text(self.text().into_owned()),
            ("list" | "column", []) => self.items_array(name == "column")?,
            ("list", [row] | [row, Value::Missing]) => {
                Value::Text(self.items[self.index(row, false)?].clone())
            }
            ("list", [row, column]) => {
                require_column(column)?;
                Value::Text(self.items[self.index(row, false)?].clone())
            }
            ("column", [column] | [column, Value::Missing]) => self
                .column_row(column, None)?
                .map_or(Value::Null, |index| Value::Text(self.items[index].clone())),
            ("column", [column, row]) => self
                .column_row(column, Some(row))?
                .map_or(Value::Null, |index| Value::Text(self.items[index].clone())),
            ("selected", [row]) => Value::Boolean(self.row_is_selected(self.index(row, false)?)),
            ("additem", [] | [_] | [_, _]) => {
                if self.items.len() >= MAX_ITEMS {
                    return Err(HostError::new(28, "UserForm list item limit exceeded"));
                }
                let index = match args.get(1) {
                    None | Some(Value::Missing) => self.items.len(),
                    Some(value) => self.index(value, true)?,
                };
                let text = item_text(args.first().unwrap_or(&Value::Empty))?;
                self.update_bytes(0, text.len())?;
                self.items.insert(index, text);
                if let Some(selection) = &mut self.multi_selection {
                    selection.rows = selection
                        .rows
                        .iter()
                        .map(|&row| row + usize::from(index <= row))
                        .collect();
                    selection.anchor = selection.anchor.map(|row| row + usize::from(index <= row));
                }
                self.selected = self
                    .selected
                    .map(|selected| selected + usize::from(index <= selected));
                Value::Empty
            }
            ("removeitem", [row]) => {
                let index = self.index(row, false)?;
                self.bytes -= self.items.remove(index).len();
                if let Some(selection) = &mut self.multi_selection {
                    changed = selection.rows.remove(&index);
                    selection.rows = selection
                        .rows
                        .iter()
                        .map(|&row| row - usize::from(index < row))
                        .collect();
                    selection.anchor = selection
                        .anchor
                        .filter(|&row| row != index)
                        .map(|row| row - usize::from(index < row));
                }
                if self.selected == Some(index) {
                    changed |= self.select(None) && !self.is_multi_select();
                } else {
                    self.selected = self
                        .selected
                        .map(|selected| selected - usize::from(index < selected));
                }
                Value::Empty
            }
            ("clear", []) => {
                self.items.clear();
                self.bytes = 0;
                changed = self.select(None) && !self.is_multi_select();
                if let Some(selection) = &mut self.multi_selection {
                    changed |= !selection.rows.is_empty();
                    selection.rows.clear();
                    selection.anchor = None;
                }
                Value::Empty
            }
            (
                "additem" | "removeitem" | "clear" | "list" | "column" | "selected" | "listcount"
                | "rowsource" | "boundcolumn" | "textcolumn" | "listwidth" | "liststyle"
                | "multiselect" | "listindex" | "value" | "text",
                _,
            ) => return Err(HostError::new(450, "Invalid ListBox arguments")),
            _ => return Ok(None),
        };
        Ok(Some((result, changed)))
    }

    pub(super) fn set(
        &mut self,
        name: &str,
        args: &[Value],
        value: &Value,
    ) -> Result<Option<bool>, HostError> {
        if !self.row_source.is_empty() && matches!(name, "list" | "column") {
            return Err(bound_list());
        }
        let changed = match (name, args) {
            ("boundcolumn", []) => {
                self.index_bound = match position(value)? {
                    0 => true,
                    1 => false,
                    _ => return Err(HostError::new(380, "Invalid UserForm BoundColumn value")),
                };
                false
            }
            ("textcolumn", []) => {
                let column = position(value)?;
                if !(-1..=1).contains(&column) {
                    return Err(HostError::new(380, "Invalid UserForm TextColumn value"));
                }
                self.text_column = Some(column as i16);
                false
            }
            ("listrows", []) if self.drop_down_rows.is_some() => {
                let rows = position(value)?;
                self.drop_down_rows = Some(
                    i32::try_from(rows)
                        .ok()
                        .filter(|&rows| rows >= 0)
                        .ok_or_else(|| HostError::new(380, "Invalid ComboBox ListRows value"))?
                        as u32,
                );
                false
            }
            ("listrows", _) if self.drop_down_rows.is_some() => {
                return Err(HostError::new(450, "ListRows does not take arguments"));
            }
            ("listwidth", []) => {
                let value = match value {
                    Value::Text(text) => Value::Text(
                        text.trim()
                            .strip_suffix("pt")
                            .unwrap_or(text)
                            .trim()
                            .to_owned(),
                    ),
                    value => value.clone(),
                };
                self.drop_down_width = match form_point(value, true)? {
                    0. => DropDownWidth::Control,
                    points => DropDownWidth::Points(points),
                };
                false
            }
            ("liststyle", []) => {
                self.option_style = match position(value)? {
                    0 => false,
                    1 => true,
                    _ => return Err(HostError::new(380, "Invalid UserForm ListStyle value")),
                };
                false
            }
            ("multiselect", []) => {
                let mode = position(value)?;
                if !(0..=2).contains(&mode) {
                    return Err(HostError::new(380, "Invalid UserForm MultiSelect value"));
                }
                self.set_multi_selection(mode as u8);
                false
            }
            ("listindex", []) => self.select_position(value)?,
            ("value", []) if self.is_multi_select() => {
                if *value != Value::Null {
                    return Err(HostError::new(
                        380,
                        "Value is Null in a multi-select ListBox",
                    ));
                }
                false
            }
            ("value", []) if self.index_bound => {
                if *value == Value::Null {
                    self.select(None)
                } else {
                    self.select_position(value)?
                }
            }
            ("selected", [row]) => {
                let index = position(row)?;
                let Some(index) = usize::try_from(index)
                    .ok()
                    .filter(|&index| index < self.items.len())
                else {
                    return Ok(Some(false));
                };
                match value {
                    Value::Boolean(value) if let Some(selection) = &mut self.multi_selection => {
                        if *value {
                            selection.rows.insert(index)
                        } else {
                            selection.rows.remove(&index)
                        }
                    }
                    Value::Boolean(true) => self.select(Some(index)),
                    Value::Boolean(false) if self.selected == Some(index) => self.select(None),
                    Value::Boolean(false) => false,
                    _ => return Err(HostError::new(13, "ListBox.Selected requires a Boolean")),
                }
            }
            ("value" | "text", []) => {
                let by_text = name == "text";
                if self.edit_text.is_some() && *value != Value::Null {
                    return self
                        .enter_text_matching(item_text(value)?, by_text)
                        .map(Some);
                }
                let index = if *value == Value::Null {
                    None
                } else {
                    let text = item_text(value)?;
                    Some(
                        self.find_row(&self.items, &text, by_text, false)
                            .ok_or_else(bad_index)?,
                    )
                };
                self.select(index)
            }
            ("list" | "column", []) => self.set_items_array(value, name == "column")?,
            ("list", [row] | [row, Value::Missing]) => {
                self.replace_item(self.index(row, false)?, value)?
            }
            ("list", [row, column]) => {
                require_column(column)?;
                self.replace_item(self.index(row, false)?, value)?
            }
            ("column", [column] | [column, Value::Missing]) => {
                self.replace_item(self.column_row(column, None)?.ok_or_else(bad_index)?, value)?
            }
            ("column", [column, row]) => self.replace_item(
                self.column_row(column, Some(row))?.ok_or_else(bad_index)?,
                value,
            )?,
            (
                "boundcolumn" | "textcolumn" | "listwidth" | "liststyle" | "multiselect"
                | "listindex" | "selected" | "value" | "text" | "list" | "column",
                _,
            ) => {
                return Err(HostError::new(450, "Invalid ListBox assignment arguments"));
            }
            _ => return Ok(None),
        };
        Ok(Some(changed))
    }

    fn list_index(&self) -> Value {
        Value::Long(self.selected.map_or(-1, |index| index as i32))
    }

    fn select_position(&mut self, value: &Value) -> Result<bool, HostError> {
        let index = match position(value)? {
            -1 => None,
            index if (0..self.items.len() as i64).contains(&index) => Some(index as usize),
            _ => return Err(HostError::new(380, "Invalid ListBox.ListIndex value")),
        };
        if self.is_multi_select() {
            self.selected = index;
            return Ok(false);
        }
        Ok(self.select(index))
    }

    fn index(&self, value: &Value, allow_append: bool) -> Result<usize, HostError> {
        usize::try_from(position(value)?)
            .ok()
            .filter(|&index| index < self.items.len() || allow_append && index == self.items.len())
            .ok_or_else(bad_index)
    }

    fn replace_item(&mut self, index: usize, value: &Value) -> Result<bool, HostError> {
        let item = item_text(value)?;
        if self.items[index] == item {
            return Ok(false);
        }
        self.update_bytes(self.items[index].len(), item.len())?;
        self.items[index] = item;
        Ok(!self.is_multi_select() && self.selected == Some(index))
    }

    fn update_bytes(&mut self, removed: usize, added: usize) -> Result<(), HostError> {
        let bytes = self.bytes - removed + added;
        if bytes > MAX_LIST_BYTES {
            return Err(HostError::new(14, "UserForm list text limit exceeded"));
        }
        self.bytes = bytes;
        Ok(())
    }
}

fn bound_list() -> HostError {
    HostError::new(70, "The UserForm list is bound to a worksheet RowSource")
}

fn bad_index() -> HostError {
    HostError::new(381, "Invalid ListBox index")
}

fn position(value: &Value) -> Result<i64, HostError> {
    range_geometry_argument(Some(value))
        .map_err(|error| HostError::new(error.number, "Invalid ListBox index"))?
        .ok_or_else(bad_index)
}

fn require_column(column: &Value) -> Result<(), HostError> {
    if position(column)? == 0 {
        Ok(())
    } else {
        Err(bad_index())
    }
}

fn item_text(value: &Value) -> Result<String, HostError> {
    match value {
        Value::Text(text) => Ok(text.clone()),
        Value::Empty | Value::Missing => Ok(String::new()),
        Value::Boolean(value) => Ok(if *value { "True" } else { "False" }.into()),
        Value::Null => Err(HostError::new(94, "Invalid use of Null")),
        value => value
            .worksheet_number()
            .map(|number| number.to_string())
            .ok_or_else(|| HostError::new(13, "ListBox requires a scalar value")),
    }
}

#[cfg(test)]
mod tests {
    use super::{ListBox, ListSelectionGesture, Value};

    #[test]
    fn extends_selection_from_the_anchor_and_tracks_inserted_rows() {
        use ListSelectionGesture::{Extend, Focus, Select, Toggle};

        let mut list = ListBox::default().with_multi_selection(2);
        list.load_source_rows("", ["a", "b", "c", "d", "e"].into_iter().map(str::to_owned))
            .unwrap();
        let rows = |list: &ListBox| {
            (0..list.items.len())
                .filter(|&row| list.row_is_selected(row))
                .collect::<Vec<_>>()
        };
        assert!(list.choose_row(1, Select));
        assert!(list.choose_row(4, Extend));
        assert_eq!(rows(&list), [1, 2, 3, 4]);
        assert!(list.move_row_focus(false, Extend));
        assert_eq!(rows(&list), [1, 2, 3]);
        assert!(!list.move_row_focus(true, Focus));
        assert_eq!(list.selected, Some(4));
        assert_eq!(rows(&list), [1, 2, 3]);
        assert!(list.choose_row(0, Toggle));
        assert_eq!(rows(&list), [0, 1, 2, 3]);
        list.call("additem", &[Value::Text("new".into()), Value::Integer(0)])
            .unwrap();
        assert!(list.choose_row(2, Extend));
        assert_eq!(rows(&list), [1, 2]);
        list.call("removeitem", &[Value::Integer(1)]).unwrap();
        assert!(list.choose_row(3, Extend));
        assert_eq!(rows(&list), [1, 2, 3]);
        assert_eq!(list.call("value", &[]).unwrap(), Some((Value::Null, false)));
    }

    #[test]
    fn userform_row_source_allows_selection_and_rejects_list_edits() {
        let mut list = ListBox::editable("February".into()).with_row_source("A1:A2");
        list.load_source_rows(
            "A1:A2",
            ["January", "February"].into_iter().map(str::to_owned),
        )
        .unwrap();
        assert_eq!(list.selected, Some(1));
        assert_eq!(
            list.call("rowsource", &[]).unwrap(),
            Some((Value::Text("A1:A2".into()), false))
        );
        assert_eq!(
            list.call("list", &[Value::Integer(0)]).unwrap(),
            Some((Value::Text("January".into()), false))
        );
        assert!(
            list.call("additem", &[Value::Text("third".into())])
                .is_err()
        );
        assert!(list.call("removeitem", &[Value::Integer(0)]).is_err());
        assert!(list.call("clear", &[]).is_err());
        assert!(
            list.set("list", &[Value::Integer(0)], &Value::Empty)
                .is_err()
        );
        assert_eq!(
            list.set("listindex", &[], &Value::Integer(0)).unwrap(),
            Some(true)
        );
        assert_eq!(list.items, ["January", "February"]);
        assert_eq!(list.text(), "January");
    }
}
