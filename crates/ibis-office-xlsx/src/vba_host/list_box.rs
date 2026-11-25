// SPDX-License-Identifier: AGPL-3.0-only

use ibis_vba::{HostError, Value};

use super::range_geometry_argument;

const MAX_ITEMS: usize = 4096;
const MAX_LIST_BYTES: usize = 8 * 1024 * 1024;

#[derive(Default)]
pub(crate) struct ListBox {
    pub items: Vec<String>,
    pub selected: Option<usize>,
    edit_text: Option<String>,
    row_source: String,
    bytes: usize,
}

impl ListBox {
    pub(crate) const MAX_SOURCE_ROWS: usize = MAX_ITEMS;

    pub fn editable(value: String) -> Self {
        Self {
            edit_text: Some(value),
            ..Self::default()
        }
    }

    pub fn text(&self) -> &str {
        self.selected.map_or_else(
            || self.edit_text.as_deref().unwrap_or_default(),
            |index| self.items[index].as_str(),
        )
    }

    pub(crate) fn row_source(&self) -> &str {
        &self.row_source
    }

    pub(crate) fn with_row_source(mut self, source: &str) -> Self {
        self.row_source = source.to_owned();
        self
    }

    pub(super) fn load_source_rows(
        &mut self,
        source: &str,
        rows: impl Iterator<Item = String>,
    ) -> Result<bool, HostError> {
        let mut items = Vec::new();
        let mut bytes = 0;
        for text in rows {
            bytes += text.len();
            if items.len() == MAX_ITEMS || bytes > MAX_LIST_BYTES {
                return Err(HostError::new(
                    28,
                    "UserForm RowSource exceeds the list limit",
                ));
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
            .and_then(|text| items.iter().position(|item| item == text));
        let text = selected.map_or_else(
            || self.edit_text.as_deref().unwrap_or_default(),
            |index| items[index].as_str(),
        );
        let changed = self.selected != selected || self.text() != text;
        self.items = items;
        self.bytes = bytes;
        self.selected = selected;
        self.row_source = source.to_owned();
        Ok(changed)
    }

    pub fn enter_text(&mut self, text: String) -> Result<bool, HostError> {
        let Some(edited) = &self.edit_text else {
            return Err(HostError::new(438, "The list does not accept free text"));
        };
        if text.len() > MAX_LIST_BYTES {
            return Err(HostError::new(14, "ComboBox text limit exceeded"));
        }
        if let Some(row) = self
            .items
            .iter()
            .position(|item| item.eq_ignore_ascii_case(&text))
        {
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
            ("listindex", []) => Value::Long(self.selected.map_or(-1, |index| index as i32)),
            ("value", []) => self.selected.map_or_else(
                || {
                    self.edit_text
                        .as_ref()
                        .map_or(Value::Null, |text| Value::Text(text.clone()))
                },
                |index| Value::Text(self.items[index].clone()),
            ),
            ("text", []) => Value::Text(self.text().to_owned()),
            ("list", [row] | [row, Value::Missing]) => {
                Value::Text(self.items[self.index(row, false)?].clone())
            }
            ("list", [row, column]) => {
                require_column(column)?;
                Value::Text(self.items[self.index(row, false)?].clone())
            }
            ("selected", [row]) => Value::Boolean(self.selected == Some(self.index(row, false)?)),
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
                self.selected = self
                    .selected
                    .map(|selected| selected + usize::from(index <= selected));
                Value::Empty
            }
            ("removeitem", [row]) => {
                let index = self.index(row, false)?;
                self.bytes -= self.items.remove(index).len();
                if self.selected == Some(index) {
                    changed = self.select(None);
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
                changed = self.select(None);
                Value::Empty
            }
            (
                "additem" | "removeitem" | "clear" | "list" | "selected" | "listcount"
                | "rowsource" | "listindex" | "value" | "text",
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
        if !self.row_source.is_empty() && name == "list" {
            return Err(bound_list());
        }
        let changed = match (name, args) {
            ("listindex", []) => {
                let index = match position(value)? {
                    -1 => None,
                    index if (0..self.items.len() as i64).contains(&index) => Some(index as usize),
                    _ => return Err(HostError::new(380, "Invalid ListBox.ListIndex value")),
                };
                self.select(index)
            }
            ("selected", [row]) => {
                let index = self.index(row, false)?;
                match value {
                    Value::Boolean(true) => self.select(Some(index)),
                    Value::Boolean(false) if self.selected == Some(index) => self.select(None),
                    Value::Boolean(false) => false,
                    _ => return Err(HostError::new(13, "ListBox.Selected requires a Boolean")),
                }
            }
            ("value" | "text", []) => {
                if self.edit_text.is_some() && *value != Value::Null {
                    return self.enter_text(item_text(value)?).map(Some);
                }
                let index = if *value == Value::Null {
                    None
                } else {
                    let text = item_text(value)?;
                    Some(
                        self.items
                            .iter()
                            .position(|item| *item == text)
                            .ok_or_else(bad_index)?,
                    )
                };
                self.select(index)
            }
            ("list", [row] | [row, Value::Missing]) => self.replace_item(row, value)?,
            ("list", [row, column]) => {
                require_column(column)?;
                self.replace_item(row, value)?
            }
            ("listindex" | "selected" | "value" | "text" | "list", _) => {
                return Err(HostError::new(450, "Invalid ListBox assignment arguments"));
            }
            _ => return Ok(None),
        };
        Ok(Some(changed))
    }

    fn index(&self, value: &Value, allow_append: bool) -> Result<usize, HostError> {
        usize::try_from(position(value)?)
            .ok()
            .filter(|&index| index < self.items.len() || allow_append && index == self.items.len())
            .ok_or_else(bad_index)
    }

    fn replace_item(&mut self, row: &Value, value: &Value) -> Result<bool, HostError> {
        let index = self.index(row, false)?;
        let item = item_text(value)?;
        if self.items[index] == item {
            return Ok(false);
        }
        self.update_bytes(self.items[index].len(), item.len())?;
        self.items[index] = item;
        Ok(self.selected == Some(index))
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
    use super::{ListBox, Value};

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
