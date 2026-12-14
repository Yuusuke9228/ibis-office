// SPDX-License-Identifier: AGPL-3.0-only

use std::borrow::Cow;
use std::collections::BTreeSet;

use ibis_vba::{HostError, Value, VbaArray};

use super::{form_point, range_geometry_argument};

const MAX_ITEMS: usize = 4096;
const MAX_UNBOUND_COLUMNS: usize = 10;
const MAX_BOUND_COLUMNS: usize = 256;
const MAX_LIST_CELLS: usize = 65_536;
const MAX_LIST_BYTES: usize = 8 * 1024 * 1024;

#[derive(Clone, Default)]
enum DropDownWidth {
    #[default]
    TextBox,
    Control,
    Points(f64),
}

#[derive(Clone)]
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

#[derive(Clone, Copy, Debug, Default, PartialEq, Eq)]
pub(crate) enum MatchEntry {
    FirstLetter = 0,
    #[default]
    Complete = 1,
    None = 2,
}

impl MatchEntry {
    pub(crate) fn from_code(value: u32) -> Option<Self> {
        match value {
            0 => Some(Self::FirstLetter),
            1 => Some(Self::Complete),
            2 => Some(Self::None),
            _ => None,
        }
    }
}

#[derive(Clone, PartialEq, Eq)]
pub(super) struct ComboEditValue {
    selected: Option<usize>,
    text: String,
}

#[derive(Clone, Default)]
pub(crate) struct ListBox {
    pub items: Vec<Vec<String>>,
    pub selected: Option<usize>,
    edit_text: Option<String>,
    row_source: String,
    pub(super) row_source_snapshot: Option<super::form_binding::RowSourceSnapshot>,
    column_heads: bool,
    source_headers: Vec<String>,
    bound_column: Option<i16>,
    column_count: Option<i16>,
    column_widths: Vec<Option<f64>>,
    data_columns: usize,
    text_column: Option<i16>,
    drop_down_rows: Option<u32>,
    drop_down_width: DropDownWidth,
    option_style: bool,
    match_entry: MatchEntry,
    search: Option<(std::time::Instant, String, Option<usize>)>,
    completion_start: Option<usize>,
    multi_selection: Option<MultiSelection>,
    bytes: usize,
}

impl ListBox {
    pub(crate) const MAX_SOURCE_ROWS: usize = MAX_ITEMS;
    pub(crate) const MAX_SOURCE_COLUMNS: usize = MAX_BOUND_COLUMNS;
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

    fn project_text<'a>(&'a self, items: &'a [Vec<String>], row: Option<usize>) -> Cow<'a, str> {
        match row {
            Some(row) if self.text_index() == 0 => Cow::Owned(row.to_string()),
            Some(row) => Cow::Borrowed(cell(
                &items[row],
                self.text_index().saturating_sub(1).max(0) as usize,
            )),
            None => Cow::Borrowed(self.edit_text.as_deref().unwrap_or_default()),
        }
    }

    fn text_column(&self) -> i16 {
        self.text_column.unwrap_or(-1)
    }

    fn bound_column(&self) -> i16 {
        self.bound_column.unwrap_or(1)
    }

    fn column_count(&self) -> i16 {
        self.column_count.unwrap_or(1)
    }

    pub(crate) fn with_stored_column_widths(mut self, widths: Vec<Option<f64>>) -> Self {
        self.column_widths = widths;
        self
    }

    fn text_index(&self) -> i16 {
        if self.text_column() >= 0 {
            return self.text_column();
        }
        // TextColumn=-1 chooses the first visible column.
        (0..self.display_columns())
            .find(|&column| !self.column_hidden(column))
            .map_or(1, |column| column as i16 + 1)
    }

    fn column_hidden(&self, column: usize) -> bool {
        self.column_widths.get(column).copied().flatten() == Some(0.)
    }

    pub(crate) fn display_widths(&self, control_width: f64) -> Vec<(usize, f64)> {
        let count = self.display_columns();
        let equal = if count <= 1 {
            control_width
        } else {
            (control_width / count as f64).max(72.)
        };
        (0..count)
            .filter(|&column| !self.column_hidden(column))
            .map(|column| {
                (
                    column,
                    self.column_widths
                        .get(column)
                        .copied()
                        .flatten()
                        .unwrap_or(equal),
                )
            })
            .collect()
    }

    pub(crate) fn display_columns(&self) -> usize {
        match self.column_count() {
            -1 => self.data_columns,
            columns => columns as usize,
        }
    }

    fn available_columns(&self) -> usize {
        self.data_columns.max(self.display_columns()).max(1)
    }

    pub(crate) fn row_cell(&self, row: usize, column: usize) -> &str {
        cell(&self.items[row], column)
    }

    pub(crate) fn row_label(&self, row: usize) -> String {
        (0..self.display_columns())
            .filter(|&column| !self.column_hidden(column))
            .map(|column| self.row_cell(row, column))
            .collect::<Vec<_>>()
            .join("  ")
    }

    fn comparison_column(&self, by_text: bool) -> i16 {
        if by_text {
            self.text_index()
        } else {
            self.bound_column()
        }
    }

    fn find_row(
        &self,
        items: &[Vec<String>],
        text: &str,
        by_text: bool,
        ignoring_case: bool,
    ) -> Option<usize> {
        let column = self.comparison_column(by_text);
        if column == 0 {
            return text
                .parse::<usize>()
                .ok()
                .filter(|&row| row < items.len() && row.to_string() == text);
        }
        let column = column.saturating_sub(1).max(0) as usize;
        items.iter().position(|row| {
            let item = cell(row, column);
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

    pub(crate) fn with_column_heads(mut self, enabled: bool) -> Self {
        self.column_heads = enabled;
        self
    }

    pub(super) fn set_source_headers(&mut self, headers: Vec<String>) {
        self.source_headers = headers;
    }

    pub(crate) fn visible_headers(&self) -> Option<&[String]> {
        (self.column_heads && !self.row_source.is_empty()).then_some(&self.source_headers)
    }

    pub(crate) fn with_columns(mut self, count: i16, bound: i16) -> Self {
        self.column_count = Some(count);
        self.bound_column = Some(bound);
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

    pub(crate) fn with_match_entry(mut self, mode: MatchEntry) -> Self {
        self.match_entry = mode;
        self
    }

    pub(crate) fn matches_typing(&self) -> bool {
        self.match_entry != MatchEntry::None
    }

    /// Focus the first matching TextColumn entry. A first-letter search starts
    /// after the current entry so repeated keys cycle in the list's own order.
    pub(crate) fn search_key(&mut self, typed: char, now: std::time::Instant) -> (bool, bool) {
        if !self.matches_typing() || self.items.is_empty() {
            return (false, false);
        }
        let mode = self.match_entry;
        let (prefix, start, previous_match) = if mode == MatchEntry::FirstLetter {
            (
                typed.to_lowercase().collect::<String>(),
                self.selected.map_or(0, |index| index + 1),
                self.selected,
            )
        } else {
            let (mut prefix, previous) = self
                .search
                .take()
                .filter(|(last, text, _)| {
                    now.saturating_duration_since(*last).as_millis() <= 1_000
                        && text.chars().count() < 128
                })
                .map_or((String::new(), None), |(_, text, confirmed)| {
                    (text, confirmed)
                });
            prefix.extend(typed.to_lowercase());
            (prefix, 0, previous)
        };
        let matches = |index| {
            self.project_text(&self.items, Some(index))
                .to_lowercase()
                .starts_with(&prefix)
        };
        let row = (start..self.items.len())
            .chain(0..start)
            .find(|&row| matches(row));
        let Some(row) = row else {
            if mode == MatchEntry::Complete {
                self.search = Some((now, prefix, None));
            }
            return (false, false);
        };
        let confirmed = !self.is_multi_select()
            && (mode == MatchEntry::FirstLetter
                || row + 1 == self.items.len()
                || !matches(row + 1));
        if mode == MatchEntry::Complete {
            self.search = Some((now, prefix, confirmed.then_some(row)));
        }
        let changed = self.choose_row(row, ListSelectionGesture::Focus);
        (changed, confirmed && previous_match != Some(row))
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

    pub(crate) fn move_row_focus(&mut self, forward: bool, boundary: bool, gesture: ListSelectionGesture) -> bool {
        let Some(last) = self.items.len().checked_sub(1) else {
            return false;
        };
        let row = match self.selected {
            _ if boundary => if forward { last } else { 0 },
            Some(row) if forward => (row + 1).min(last),
            Some(row) => row.saturating_sub(1),
            None if forward => 0,
            None => last,
        };
        let gesture = match &self.multi_selection {
            Some(selection) if !selection.extended => ListSelectionGesture::Focus,
            _ => gesture,
        };
        self.search = None;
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
        if !self.row_source.is_empty() && self.bound_column() as usize > self.data_columns {
            return Err("The persisted bound column is outside the RowSource range");
        }
        if self.bound_column() == 0 {
            let row = saved
                .parse::<usize>()
                .ok()
                .filter(|&row| row < self.items.len())
                .ok_or("The persisted bound list index is unavailable")?;
            self.select(Some(row));
        } else if let Some(row) = self.find_row(&self.items, saved, false, false) {
            self.select(Some(row));
        }
        Ok(())
    }

    pub(super) fn load_source_rows(
        &mut self,
        source: &str,
        rows: impl Iterator<Item = String>,
    ) -> Result<bool, HostError> {
        self.load_source_matrix(source, rows.map(|text| vec![text]), false)
    }

    pub(super) fn load_source_matrix(
        &mut self,
        source: &str,
        rows: impl Iterator<Item = Vec<String>>,
        refresh: bool,
    ) -> Result<bool, HostError> {
        self.replace_items(source, rows.map(Ok), refresh)
    }

    fn replace_items(
        &mut self,
        source: &str,
        rows: impl Iterator<Item = Result<Vec<String>, HostError>>,
        refresh: bool,
    ) -> Result<bool, HostError> {
        let mut items = Vec::new();
        let mut bytes = 0;
        let mut cells = 0;
        for row in rows {
            let row = row?;
            bytes += row.iter().map(String::len).sum::<usize>();
            cells += row.len();
            if items.len() == MAX_ITEMS || cells > MAX_LIST_CELLS || bytes > MAX_LIST_BYTES {
                return Err(HostError::new(28, "UserForm list exceeds its size limit"));
            }
            items.push(row);
        }
        if self.row_source == source && self.items == items {
            return Ok(false);
        }
        let selected = if refresh {
            self.selected.filter(|&row| row < items.len())
        } else {
            self.edit_text
                .as_ref()
                .filter(|text| !text.is_empty())
                .and_then(|text| self.find_row(&items, text, true, false))
        };
        let changed = if let Some(selection) = &self.multi_selection {
            !selection.rows.is_empty()
        } else {
            self.selected != selected
                || self.text() != self.project_text(&items, selected)
                || (self.bound_column() != 0
                    && selected.is_some_and(|row| {
                        let column = self.bound_column() as usize - 1;
                        self.items.get(row).map(|row| cell(row, column))
                            != items.get(row).map(|row| cell(row, column))
                    }))
        };
        self.data_columns = items.iter().map(Vec::len).max().unwrap_or(0);
        self.items = items;
        self.bytes = bytes;
        self.selected = selected;
        if let Some(selection) = &mut self.multi_selection {
            if refresh {
                selection.rows.retain(|&row| row < self.items.len());
                selection.anchor = selection.anchor.filter(|&row| row < self.items.len());
            } else {
                selection.rows.clear();
                selection.anchor = None;
            }
        }
        self.row_source = source.to_owned();
        Ok(changed)
    }

    fn items_array(&self, transpose: bool) -> Result<Value, HostError> {
        let columns = self.available_columns();
        if self.items.len().saturating_mul(columns) > MAX_LIST_CELLS {
            return Err(HostError::new(
                28,
                "UserForm list array exceeds its size limit",
            ));
        }
        let row = (0, self.items.len() as i32 - 1);
        let column = (0, columns as i32 - 1);
        let bounds = if transpose {
            vec![column, row]
        } else {
            vec![row, column]
        };
        let cells = ibis_vba::array_indices(&bounds)
            .map(|indices| {
                let (row, column) = if transpose {
                    (indices[1], indices[0])
                } else {
                    (indices[0], indices[1])
                };
                Value::Text(self.row_cell(row as usize, column as usize).to_owned())
            })
            .collect();
        VbaArray::from_automation_values(bounds, cells)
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
        let ((lo, hi), columns) = match array.bounds() {
            [rows] if transpose => (*rows, None),
            [first, second] if transpose => (*second, Some(*first)),
            [first, second] => (*first, Some(*second)),
            _ => return Err(mismatch()),
        };
        let column_count =
            columns.map_or(1, |(first, last)| i64::from(last) - i64::from(first) + 1);
        if !(1..=MAX_UNBOUND_COLUMNS as i64).contains(&column_count) {
            return Err(HostError::new(
                380,
                "An unbound UserForm list allows up to ten columns",
            ));
        }
        if i64::from(hi) - i64::from(lo) + 1 > MAX_ITEMS as i64 {
            return Err(HostError::new(28, "UserForm list exceeds its size limit"));
        }
        self.replace_items(
            "",
            (lo..=hi).map(|row| {
                let (first, last) = columns.unwrap_or((0, 0));
                (first..=last)
                    .map(|column| {
                        let value = match columns {
                            Some(_) if transpose => array.value_at(&[column, row]),
                            Some(_) => array.value_at(&[row, column]),
                            None => array.value_at(&[row]),
                        };
                        item_text(&value.ok_or_else(bad_index)?)
                    })
                    .collect()
            }),
            false,
        )
    }

    fn column(&self, column: &Value) -> Result<usize, HostError> {
        if *column == Value::Missing {
            return Ok(0);
        }
        usize::try_from(position(column)?)
            .ok()
            .filter(|&column| column < self.available_columns())
            .ok_or_else(bad_index)
    }

    fn column_row(&self, row: Option<&Value>) -> Result<Option<usize>, HostError> {
        match row {
            None | Some(Value::Missing) => Ok(self.selected),
            Some(row) => self.index(row, false).map(Some),
        }
    }

    pub fn enter_text(&mut self, text: String) -> Result<bool, HostError> {
        self.enter_text_matching(text, true)
    }

    pub(crate) fn has_matching_text(&self) -> bool {
        self.selected.is_some()
            || self
                .edit_text
                .as_ref()
                .is_some_and(|text| self.find_row(&self.items, text, true, true).is_some())
    }

    pub(super) fn edit_value(&self) -> ComboEditValue {
        ComboEditValue { selected: self.selected, text: self.text().into_owned() }
    }

    pub(super) fn restore_edit_value(&mut self, saved: ComboEditValue) -> Result<(), HostError> {
        self.completion_start = None;
        if let Some(selected) = saved.selected
            .filter(|&row| row < self.items.len() && self.project_text(&self.items, Some(row)) == saved.text)
            .or_else(|| saved.selected.and_then(|_| self.find_row(&self.items, &saved.text, true, true)))
        {
            self.select(Some(selected));
        } else {
            self.set_free_text(saved.text)?;
        }
        Ok(())
    }

    pub(crate) fn completion_selection(&self) -> Option<std::ops::Range<usize>> {
        Some(self.completion_start?..self.text().len())
    }

    pub(crate) fn enter_user_text(&mut self, text: String) -> Result<(bool, bool), HostError> {
        if self.edit_text.is_none() || text.len() > MAX_LIST_BYTES {
            return self.set_free_text(text).map(|changed| (changed, false));
        }
        let shortened = self
            .completion_start
            .take()
            .is_some_and(|start| text.len() <= start);
        if !shortened && !text.is_empty() && self.matches_typing() {
            let prefix = text.to_lowercase();
            let count = text.chars().count();
            let start = if self.match_entry == MatchEntry::FirstLetter && count == 1 {
                self.selected.map_or(0, |index| index + 1)
            } else {
                0
            };
            let matches = |row| {
                self.project_text(&self.items, Some(row))
                    .to_lowercase()
                    .starts_with(&prefix)
            };
            if let Some(row) = (start..self.items.len())
                .chain(0..start)
                .find(|&row| matches(row))
            {
                let complete = self.project_text(&self.items, Some(row));
                let confirmed = complete.eq_ignore_ascii_case(&text)
                    || self.match_entry == MatchEntry::FirstLetter && count == 1
                    || row + 1 == self.items.len()
                    || !matches(row + 1);
                if confirmed {
                    let suffix = complete.char_indices().nth(count).map(|(index, _)| index);
                    let changed = self.select(Some(row));
                    self.completion_start = suffix;
                    return Ok((changed, changed));
                }
            }
        }
        self.set_free_text(text).map(|changed| (changed, false))
    }

    fn enter_text_matching(&mut self, text: String, by_text: bool) -> Result<bool, HostError> {
        self.completion_start = None;
        if self.edit_text.is_some()
            && let Some(row) = self.find_row(&self.items, &text, by_text, true)
        {
            return Ok(self.select(Some(row)));
        }
        self.set_free_text(text)
    }

    fn set_free_text(&mut self, text: String) -> Result<bool, HostError> {
        let Some(edited) = &self.edit_text else {
            return Err(HostError::new(438, "The list does not accept free text"));
        };
        if text.len() > MAX_LIST_BYTES {
            return Err(HostError::new(14, "ComboBox text limit exceeded"));
        }
        let changed = self.selected.is_some() || *edited != text;
        self.selected = None;
        self.edit_text = Some(text);
        Ok(changed)
    }

    pub fn select(&mut self, index: Option<usize>) -> bool {
        self.completion_start = None;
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
            ("columnheads", []) => Value::Boolean(self.column_heads),
            ("listcount", []) => Value::Long(self.items.len() as i32),
            ("liststyle", []) => Value::Integer(i16::from(self.option_style)),
            ("matchentry", []) => Value::Integer(self.match_entry as i16),
            ("multiselect", []) => Value::Integer(i16::from(self.selection_mode())),
            ("boundcolumn", []) => Value::Integer(self.bound_column()),
            ("textcolumn", []) => Value::Integer(self.text_column()),
            ("columncount", []) => Value::Long(i32::from(self.column_count())),
            ("columnwidths", []) => Value::Text(
                self.column_widths
                    .iter()
                    .map(|width| width.map_or_else(String::new, |points| points.to_string()))
                    .collect::<Vec<_>>()
                    .join(";"),
            ),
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
            ("value", []) if self.bound_column() == 0 => self.list_index(),
            ("value", []) => self.selected.map_or_else(
                || {
                    self.edit_text
                        .as_ref()
                        .map_or(Value::Null, |text| Value::Text(text.clone()))
                },
                |index| {
                    Value::Text(
                        self.row_cell(index, self.bound_column() as usize - 1)
                            .to_owned(),
                    )
                },
            ),
            ("text", []) => Value::Text(self.text().into_owned()),
            ("list" | "column", []) => self.items_array(name == "column")?,
            ("list", [row] | [row, Value::Missing]) => {
                Value::Text(self.row_cell(self.index(row, false)?, 0).to_owned())
            }
            ("list", [row, column]) => Value::Text(
                self.row_cell(self.index(row, false)?, self.column(column)?)
                    .to_owned(),
            ),
            ("column", [column] | [column, _]) => {
                let column = self.column(column)?;
                self.column_row(args.get(1))?.map_or(Value::Null, |row| {
                    Value::Text(self.row_cell(row, column).to_owned())
                })
            }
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
                self.items.insert(index, vec![text]);
                self.data_columns = self.data_columns.max(1);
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
                let removed = self.items.remove(index);
                self.bytes -= removed.iter().map(String::len).sum::<usize>();
                if removed.len() == self.data_columns {
                    self.data_columns = self.items.iter().map(Vec::len).max().unwrap_or(0);
                }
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
                self.data_columns = 0;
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
                | "rowsource" | "boundcolumn" | "textcolumn" | "columncount" | "columnwidths" | "columnheads"
                | "listwidth" | "liststyle" | "matchentry" | "multiselect" | "listindex" | "value"
                | "text",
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
            ("columnwidths", []) => {
                let Value::Text(text) = value else {
                    return Err(HostError::new(13, "ColumnWidths requires text"));
                };
                let widths = if text.is_empty() {
                    Vec::new()
                } else {
                    text.split(';')
                        .take(MAX_BOUND_COLUMNS + 1)
                        .map(parse_column_width)
                        .collect::<Result<Vec<_>, _>>()?
                };
                if widths.len() > MAX_BOUND_COLUMNS {
                    return Err(HostError::new(380, "Too many column widths"));
                }
                self.column_widths = widths;
                false
            }
            ("columncount", []) => {
                let count = position(value)?;
                let max = if self.row_source.is_empty() {
                    MAX_UNBOUND_COLUMNS
                } else {
                    MAX_BOUND_COLUMNS
                };
                if !(-1..=max as i64).contains(&count) {
                    return Err(HostError::new(380, "Invalid UserForm ColumnCount value"));
                }
                self.column_count = Some(count as i16);
                false
            }
            ("columnheads", []) => {
                self.column_heads = super::address_flag(Some(value), false)?;
                false
            }
            ("boundcolumn", []) => {
                let column = position(value)?;
                if !(0..=self.available_columns() as i64).contains(&column) {
                    return Err(HostError::new(380, "Invalid UserForm BoundColumn value"));
                }
                self.bound_column = Some(column as i16);
                false
            }
            ("textcolumn", []) => {
                let column = position(value)?;
                if !(-1..=self.available_columns() as i64).contains(&column) {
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
            ("matchentry", []) => {
                self.match_entry = u32::try_from(position(value)?)
                    .ok()
                    .and_then(MatchEntry::from_code)
                    .ok_or_else(|| HostError::new(380, "Invalid UserForm MatchEntry value"))?;
                self.search = None;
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
            ("value", []) if self.bound_column() == 0 => {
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
                self.replace_item(self.index(row, false)?, 0, value)?
            }
            ("list", [row, column]) => {
                self.replace_item(self.index(row, false)?, self.column(column)?, value)?
            }
            ("column", [column] | [column, _]) => self.replace_item(
                self.column_row(args.get(1))?.ok_or_else(bad_index)?,
                self.column(column)?,
                value,
            )?,
            (
                "boundcolumn" | "textcolumn" | "columncount" | "columnwidths" | "listwidth" | "columnheads"
                | "liststyle" | "matchentry" | "multiselect" | "listindex" | "selected" | "value"
                | "text" | "list" | "column",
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

    fn replace_item(
        &mut self,
        row: usize,
        column: usize,
        value: &Value,
    ) -> Result<bool, HostError> {
        let item = item_text(value)?;
        let previous = self.row_cell(row, column);
        if previous == item {
            return Ok(false);
        }
        self.update_bytes(previous.len(), item.len())?;
        let cells = &mut self.items[row];
        if cells.len() <= column {
            cells.resize_with(column + 1, String::new);
        }
        cells[column] = item;
        self.data_columns = self.data_columns.max(column + 1);
        let text_column = self.text_index().saturating_sub(1).max(0) as usize;
        let value_column = self
            .bound_column()
            .checked_sub(1)
            .map(|index| index as usize);
        Ok(!self.is_multi_select()
            && self.selected == Some(row)
            && (Some(column) == value_column || self.text_index() != 0 && column == text_column))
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

fn parse_column_width(text: &str) -> Result<Option<f64>, HostError> {
    let text = text.trim().to_ascii_lowercase();
    if text.is_empty() || text == "-1" {
        return Ok(None);
    }
    let (text, factor) = if let Some(inches) = text.strip_suffix("in") {
        (inches, 72.)
    } else if let Some(centimeters) = text.strip_suffix("cm") {
        (centimeters, 72. / 2.54)
    } else {
        (text.strip_suffix("pt").unwrap_or(&text), 1.)
    };
    text.trim()
        .parse::<f64>()
        .ok()
        .map(|width| width * factor)
        .filter(|width| (0. ..=100_000.).contains(width))
        .map(Some)
        .ok_or_else(|| HostError::new(380, "Invalid UserForm ColumnWidths value"))
}

fn cell(row: &[String], column: usize) -> &str {
    row.get(column).map_or("", String::as_str)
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
    fn match_entry_searches_text_column_and_confirms_the_selected_row() {
        let mut list = ListBox::default().with_columns(2, 1).with_text_column(2);
        list.load_source_matrix(
            "",
            [
                vec!["E".into(), "East".into()],
                vec!["EG".into(), "Egypt".into()],
                vec!["N".into(), "North".into()],
            ]
            .into_iter(),
            false,
        )
        .unwrap();
        let now = std::time::Instant::now();
        assert_eq!(list.search_key('e', now), (true, false));
        assert_eq!(list.search_key('a', now), (false, true));
        assert_eq!(list.text(), "East");
        assert_eq!(
            list.call("value", &[]).unwrap().unwrap().0,
            Value::Text("E".into())
        );
        assert_eq!(list.search_key('s', now), (false, false));
        assert_eq!(
            list.search_key('n', now + std::time::Duration::from_secs(2)),
            (true, true)
        );
        assert_eq!(list.text(), "North");

        list.set("matchentry", &[], &Value::Integer(0)).unwrap();
        assert_eq!(list.search_key('e', now), (true, true));
        assert_eq!(list.text(), "East");
        assert_eq!(list.search_key('e', now), (true, true));
        assert_eq!(list.text(), "Egypt");
        assert_eq!(list.search_key('e', now), (true, true));
        assert_eq!(list.text(), "East");
        assert_eq!(
            list.set("matchentry", &[], &Value::Integer(3))
                .unwrap_err()
                .number,
            380
        );
        list.set("matchentry", &[], &Value::Integer(2)).unwrap();
        assert_eq!(list.search_key('n', now), (false, false));
        assert_eq!(list.text(), "East");
    }

    #[test]
    fn match_entry_completes_editable_text_and_handles_deletion_or_no_matching() {
        let mut list = ListBox::editable(String::new());
        list.load_source_rows(
            "",
            ["East", "Egypt", "西日本"].into_iter().map(str::to_owned),
        )
        .unwrap();
        assert_eq!(list.enter_user_text("e".into()).unwrap(), (true, false));
        assert_eq!(list.text(), "e");
        assert_eq!(list.enter_user_text("ea".into()).unwrap(), (true, true));
        assert_eq!(list.text(), "East");
        assert_eq!(list.completion_selection(), Some(2..4));
        assert_eq!(list.enter_user_text("Ea".into()).unwrap(), (true, false));
        assert_eq!(list.text(), "Ea");
        assert_eq!(list.enter_user_text("西".into()).unwrap(), (true, true));
        assert_eq!(list.completion_selection(), Some(3..9));

        list.set("matchentry", &[], &Value::Integer(2)).unwrap();
        assert_eq!(list.enter_user_text("East".into()).unwrap(), (true, false));
        assert!(list.selected.is_none());
        assert!(list.has_matching_text());
        assert_eq!(list.completion_selection(), None);
    }

    #[test]
    fn vba_list_keyboard_navigation_respects_selection_mode_and_edges() {
        use ListSelectionGesture::{Extend, Focus, Select};
        let mut list = ListBox::default();
        assert!(!list.move_row_focus(true, true, Select));
        list.load_source_rows("", ["a", "b", "c"].into_iter().map(str::to_owned)).unwrap();
        assert!(list.move_row_focus(true, false, Select));
        assert_eq!(list.selected, Some(0));
        assert!(!list.move_row_focus(false, false, Select));
        assert!(list.move_row_focus(true, true, Select));
        assert_eq!(list.selected, Some(2));
        assert!(list.move_row_focus(false, true, Select));
        let mut extended = list.with_multi_selection(2);
        extended.choose_row(1, Select);
        assert!(extended.move_row_focus(true, true, Extend));
        assert!(!extended.move_row_focus(false, true, Focus));
        assert_eq!(extended.selected, Some(0));
        assert!(!extended.row_is_selected(0));
        assert!(extended.row_is_selected(1) && extended.row_is_selected(2));
    }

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
        assert!(list.move_row_focus(false, false, Extend));
        assert_eq!(rows(&list), [1, 2, 3]);
        assert!(!list.move_row_focus(true, false, Focus));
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
    fn vba_multicolumn_list_transposes_arrays_and_projects_text_and_value_independently() {
        use ibis_vba::VbaArray;
        let text = |value: &str| Value::Text(value.to_owned());
        let mut list = ListBox::editable(String::new());
        let values = ["100", "200", "East", "West", "One", "Two"]
            .map(text)
            .to_vec();
        let array = VbaArray::from_automation_values(vec![(4, 5), (-7, -5)], values).unwrap();
        list.set("list", &[], &Value::Array(Box::new(array)))
            .unwrap();
        list.set("columncount", &[], &Value::Long(-1)).unwrap();
        list.set("boundcolumn", &[], &Value::Long(3)).unwrap();
        list.set("columnwidths", &[], &text("0;1 in;")).unwrap();
        assert_eq!(list.display_widths(90.), [(1, 72.), (2, 72.)]);
        assert_eq!(list.row_label(0), "East  One");
        list.set("listindex", &[], &Value::Long(1)).unwrap();
        assert_eq!(list.text(), "West");
        assert_eq!(list.call("value", &[]).unwrap(), Some((text("Two"), false)));
        let Some((Value::Array(transposed), _)) = list.call("column", &[]).unwrap() else {
            panic!("expected transposed list");
        };
        assert_eq!(transposed.bounds(), [(0, 2), (0, 1)]);
        assert_eq!(transposed.value_at(&[2, 0]), Some(text("One")));
        assert_eq!(transposed.value_at(&[1, 1]), Some(text("West")));
        list.set("column", &[Value::Long(1)], &text("New West"))
            .unwrap();
        assert_eq!(list.text(), "New West");
        list.set("column", &[Value::Long(2)], &text("New Two"))
            .unwrap();
        assert_eq!(
            list.call("value", &[]).unwrap(),
            Some((text("New Two"), false))
        );
        list.call("removeitem", &[Value::Long(0)]).unwrap();
        assert_eq!(list.selected, Some(0));
        assert!(list.set("columnwidths", &[], &text("38;-2")).is_err());
        assert_eq!(list.display_widths(90.), [(1, 72.), (2, 72.)]);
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
        assert_eq!(
            [list.row_cell(0, 0), list.row_cell(1, 0)],
            ["January", "February"]
        );
        assert_eq!(list.text(), "January");
    }
}
