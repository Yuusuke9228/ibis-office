// SPDX-License-Identifier: AGPL-3.0-only
// Copyright (c) ibis inc.
// Additional terms under AGPL-3.0 section 7(b): see NOTICE.
//! 名前付き範囲と名前付き数式: a name typed in the name box for the selected range
//! defines it (as in Excel), the name box and ジャンプ go to a name, and
//! the sidebar's 名前の管理 lists the names, changes what one stands for
//! (to an arbitrary formula, constant, or the selected range), edits names,
//! and deletes names.

use gpui_kit::*;
use ibis_doc_model::{CellRange, CellValue, Command, Sheet, SheetCommand};

use crate::shell::editor::SlideEditor;
use crate::ext::*;

pub(crate) use ibis_doc_model::sheet::valid_defined_name as valid_name;

/// Turn an arbitrary label (e.g. from a header cell) into a valid defined name
/// according to Excel's naming rules:
/// - Replaces spaces and invalid punctuation with `_`
/// - Prefixes with `_` if starting with a non-alphabetic character or conflicting with a cell reference
pub(crate) fn sanitize_name(text: &str) -> Option<String> {
    let text = text.trim();
    if text.is_empty() {
        return None;
    }
    let mut out = String::new();
    let first = text.chars().next()?;
    if !first.is_alphabetic() && first != '_' && first != '\\' {
        out.push('_');
    }
    let budget = if out.is_empty() { 255 } else { 254 };
    for c in text.chars().take(budget) {
        if c.is_alphanumeric() || matches!(c, '_' | '.' | '\\' | '?') {
            out.push(c);
        } else {
            out.push('_');
        }
    }
    if valid_name(&out) {
        Some(out)
    } else {
        let prefixed = format!("_{out}");
        if valid_name(&prefixed) {
            Some(prefixed)
        } else {
            None
        }
    }
}

#[derive(Clone, Copy)]
pub(crate) enum LabelEdge {
    Top,
    Left,
    Bottom,
    Right,
}

impl LabelEdge {
    const ALL: [Self; 4] = [Self::Top, Self::Left, Self::Bottom, Self::Right];

    fn horizontal(self) -> bool {
        matches!(self, Self::Top | Self::Bottom)
    }

    fn labels(self, area: CellRange) -> impl Iterator<Item = (u32, u32)> {
        let along_columns = self.horizontal();
        let (first, last, fixed) = match self {
            Self::Top => (area.first_column, area.last_column, area.first_row),
            Self::Bottom => (area.first_column, area.last_column, area.last_row),
            Self::Left => (area.first_row, area.last_row, area.first_column),
            Self::Right => (area.first_row, area.last_row, area.last_column),
        };
        (first..=last).map(move |moving| {
            if along_columns { (fixed, moving) } else { (moving, fixed) }
        })
    }

    pub(crate) fn guess(sheet: &Sheet, area: CellRange) -> Self {
        // Prefer the edge with the highest share of text headings, with
        // top and left winning ties in conventional table layouts.
        let score = |edge: Self| {
            let width = area.last_column - area.first_column + 1;
            let height = area.last_row - area.first_row + 1;
            if edge.horizontal() && height < 2 || !edge.horizontal() && width < 2 {
                return 0;
            }
            let labels = edge.labels(area).filter(|&(row, col)| {
                matches!(sheet.cell(row, col).map(|cell| &cell.value),
                    Some(CellValue::Text(text)) if !text.trim().is_empty())
            }).count();
            (labels as u64) * 1_000_000 / u64::from(if edge.horizontal() { width } else { height })
        };
        Self::ALL.into_iter().rev().max_by_key(|&edge| score(edge)).unwrap_or(Self::Top)
    }

    pub(crate) fn from_options(flags: [bool; 4]) -> Vec<Self> {
        Self::ALL.into_iter().zip(flags)
            .filter_map(|(edge, enabled)| enabled.then_some(edge))
            .collect()
    }
}

pub(crate) fn names_from_range(
    sheet: &Sheet, sheet_name: &str, area: CellRange, edges: &[LabelEdge],
) -> Vec<Command> {
    let vertical_data = area.first_row < area.last_row;
    let horizontal_data = area.first_column < area.last_column;
    let mut data = area;
    for edge in edges {
        match edge {
            LabelEdge::Top if vertical_data => data.first_row += 1,
            LabelEdge::Bottom if vertical_data => data.last_row -= 1,
            LabelEdge::Left if horizontal_data => data.first_column += 1,
            LabelEdge::Right if horizontal_data => data.last_column -= 1,
            _ => {}
        }
    }
    if data.first_row > data.last_row || data.first_column > data.last_column {
        return Vec::new();
    }
    let quoted = ibis_calc::formula::quote_sheet(sheet_name);
    let coordinate = |row, column| format!(
        "${}${}", ibis_doc_model::cell_name(column, 0).trim_end_matches('1'), row + 1,
    );
    let mut commands = Vec::new();
    for &edge in edges {
        if edge.horizontal() && !vertical_data || !edge.horizontal() && !horizontal_data {
            continue;
        }
        for (row, column) in edge.labels(area) {
            let (start, end) = if edge.horizontal() {
                if !(data.first_column..=data.last_column).contains(&column) { continue; }
                (coordinate(data.first_row, column), coordinate(data.last_row, column))
            } else {
                if !(data.first_row..=data.last_row).contains(&row) { continue; }
                (coordinate(row, data.first_column), coordinate(row, data.last_column))
            };
            let Some(cell) = sheet.cell(row, column) else { continue; };
            let name = match &cell.value {
                CellValue::Text(text) => sanitize_name(text),
                CellValue::Number(number) => sanitize_name(&number.to_string()),
                _ => None,
            };
            if let Some(name) = name {
                commands.push(Command::Sheet(SheetCommand::SetName {
                    name,
                    sheet: None,
                    formula: Some(format!("{quoted}!{start}:{end}")),
                }));
            }
        }
    }
    commands
}

#[ibis_office_macros::editor_ext(Names)]
impl SlideEditor {
    /// The selected range as a name's formula: `Sheet!$A$1:$B$3`.
    pub(crate) fn selection_formula(&self) -> Option<String> {
        let range = self.selected_range()?;
        let name = self.slide().name.clone()?;
        let a = |c: u32, r: u32| format!("${}${}", ibis_doc_model::cell_name(c, 0).trim_end_matches('1'), r + 1);
        let area = if (range.first_row, range.first_column) == (range.last_row, range.last_column) {
            a(range.first_column, range.first_row)
        } else {
            format!("{}:{}", a(range.first_column, range.first_row), a(range.last_column, range.last_row))
        };
        Some(format!("{}!{area}", ibis_calc::formula::quote_sheet(&name)))
    }

    /// Return the workbook sheet index of the currently active slide.
    pub(crate) fn current_workbook_sheet_index(&self) -> Option<usize> {
        let slide_id = self.slide().id;
        self.presentation().workbook.as_ref().and_then(|w| w.sheets.iter().position(|s| s.slide == Some(slide_id)))
    }

    /// What a name typed as `formula` stands for: references without a sheet get the active sheet (absolute), an
    /// empty formula is the selected range. `None` when there is nothing to stand for.
    pub(crate) fn name_target_formula(&self, formula: &str) -> Option<String> {
        let clean = formula.trim().trim_start_matches('=').trim().to_string();
        let current_sheet = self.slide().name.clone().unwrap_or_else(|| "Sheet1".to_string());
        let target = if clean.is_empty() {
            self.selection_formula().unwrap_or_default()
        } else {
            let qualified = ibis_calc::formula::rewrite_references(&clean, |area| {
                if area.sheet.is_none() {
                    let mut a = area.clone();
                    a.sheet = Some(ibis_calc::formula::SheetRef { first: current_sheet.clone(), last: None, book: None, path: None });
                    a.start.row_fixed = true;
                    a.start.column_fixed = true;
                    a.end.row_fixed = true;
                    a.end.column_fixed = true;
                    Some(a)
                } else {
                    Some(area.clone())
                }
            });
            ibis_calc::formula::strip_formula_spaces(&qualified)
        };
        (!target.is_empty()).then_some(target)
    }

    /// Define `name` with a formula or constant (without leading `=`) in workbook scope (`sheet = None`), or fallback to the selected range.
    pub(crate) fn set_named_formula(&mut self, name: &str, formula: &str, cx: &mut Context<Self>) -> bool {
        self.set_named_formula_with_scope(name, None, formula, cx)
    }

    /// Define `name` with an explicit scope (`None` for workbook, `Some(sheet_index)` for sheet-local) and formula/constant.
    pub(crate) fn set_named_formula_with_scope(&mut self, name: &str, sheet: Option<usize>, formula: &str, cx: &mut Context<Self>) -> bool {
        if !valid_name(name) {
            self.status = Some(crate::shell::i18n::format("xlsx.names.status.invalid-name", &[("name", &name)]).into());
            cx.notify();
            return false;
        }
        let Some(target_formula) = self.name_target_formula(formula) else {
            self.status = Some(crate::shell::i18n::text("xlsx.names.err.ref-empty").into());
            cx.notify();
            return false;
        };
        let ok = self.execute_vba_observed_edit(vec![Command::Sheet(SheetCommand::SetName { name: name.to_string(), sheet, formula: Some(target_formula) })], cx).is_ok();
        cx.notify();
        ok
    }

    /// Define `name` (for the whole workbook) as the selected range, or
    /// change what it stands for to it.
    pub(crate) fn name_selection(&mut self, name: &str, cx: &mut Context<Self>) -> bool {
        self.name_selection_with_scope(name, None, cx)
    }

    /// Define `name` with explicit scope as the selected range.
    pub(crate) fn name_selection_with_scope(&mut self, name: &str, sheet: Option<usize>, cx: &mut Context<Self>) -> bool {
        let Some(formula) = self.selection_formula() else { return false };
        self.set_named_formula_with_scope(name, sheet, &formula, cx)
    }

    /// Insert `name` into the active cell:
    /// - If editing: inserts at caret position
    /// - If not editing: begins editing with `={name}`
    pub(crate) fn use_name_in_formula(&mut self, name: &str, window: &mut Window, cx: &mut Context<Self>) {
        if self.cell_edit().is_none() && self.selection.is_none() && self.current_cell().is_some() {
            self.begin_cell_edit(super::cell_edit::EditMode::Edit, true, cx);
        }
        if let Some(edit) = self.cell_edit_mut() {
            if edit.text.is_empty() {
                edit.text = format!("={name}");
            } else if !edit.text.starts_with('=') {
                edit.text.insert(0, '=');
                edit.text.push_str(name);
            } else {
                let caret = edit.caret.min(edit.text.encode_utf16().count());
                let b = super::cell_edit::byte_at(&edit.text, caret);
                edit.text.insert_str(b, name);
            }
            edit.caret = edit.text.encode_utf16().count();
            edit.anchor = None;
        }
        self.focus_handle.focus(window, cx);
        cx.notify();
    }

    /// Create defined names from the edges of the selected range (Excel's 選択範囲から作成 / CreateNames):
    /// - `top_row`: use labels in the top row as names for the cell ranges in columns below
    /// - `left_column`: use labels in the leftmost column as names for the cell ranges in rows to the right
    pub(crate) fn create_names_from_selection(&mut self, top_row: bool, left_column: bool, cx: &mut Context<Self>) -> usize {
        let Some(range) = self.selected_range() else { return 0 };
        let Some((_, sheet)) = self.current_sheet() else { return 0 };
        let Some(sheet_name) = &self.slide().name else { return 0 };
        let edges = LabelEdge::from_options([top_row, left_column, false, false]);
        let commands = names_from_range(sheet, sheet_name, range, &edges);

        let count = commands.len();
        if !commands.is_empty() {
            if let Err(err) = self.execute_vba_observed_edit(commands, cx) {
                log::warn!("create names from selection error: {err}");
            }
            cx.notify();
        }
        count
    }

    /// Delete a name.
    pub(crate) fn delete_name(&mut self, name: &str, sheet: Option<usize>, cx: &mut Context<Self>) {
        if let Err(err) = self.execute_vba_observed_edit(vec![Command::Sheet(SheetCommand::SetName { name: name.to_string(), sheet, formula: None })], cx) {
            log::warn!("deleting a name rejected: {err}");
        }
        cx.notify();
    }
}

#[cfg(test)]
mod tests {
    use super::{sanitize_name, valid_name};

    #[test]
    fn names() {
        assert!(valid_name("売上"));
        assert!(valid_name("Tax_Rate"));
        assert!(!valid_name("A1"));
        assert!(!valid_name("XFD100"));
        assert!(!valid_name("R1C1"));
        assert!(!valid_name("1st"));
        assert!(!valid_name("my name"));
        assert!(valid_name("ABCD1"));

        assert_eq!(sanitize_name("売上 4月"), Some("売上_4月".into()));
        assert_eq!(sanitize_name("2026年"), Some("_2026年".into()));
        assert_eq!(sanitize_name("A1"), Some("_A1".into()));
    }
}
