// SPDX-License-Identifier: AGPL-3.0-only
// Copyright (c) ibis inc.
// Additional terms under AGPL-3.0 section 7(b): see NOTICE.
//! 検索と置換 in the sidebar: finding cells matching text (with options: match case,
//! entire cell contents, look in formulas), finding next, finding all with a result list,
//! and replacing in one cell or all with undo/redo.

use gpui_kit::prelude::FluentBuilder as _;
use gpui_kit::component::{Sizable as _, h_flex, v_flex};
use gpui_kit::*;
use crate::shell::palette::rgb;
use ibis_calc::functions::WorksheetSearchPattern;
use ibis_doc_model::{CellEdit, CellInput, CellValue, Command, SheetCommand};

use crate::shell::chrome::SidebarPanel;
use crate::shell::editor::BaseEditor;
use crate::ext::*;

/// Key context of the find panel (the keys work with its fields focused).
pub(crate) const FIND_PANEL_CONTEXT: &str = "SheetFindPanel";

/// Options controlling search and replace matching.
#[derive(Clone, Copy, Debug, PartialEq, Eq, Default)]
pub(crate) struct FindOptions {
    /// Look in formulas too (Excel's 検索対象: 数式); otherwise only text
    /// and displayed values are matched.
    pub(crate) formulas: bool,
    /// Match case (Excel's 大文字と小文字を区別する).
    pub(crate) match_case: bool,
    /// Match entire cell contents (Excel's セル内容が完全に同一であるものを検索する).
    pub(crate) entire_cell: bool,
    /// Distinguish full-width and half-width forms.
    pub(crate) match_byte: bool,
    /// Search across all visible sheets in the workbook (Excel's 検索場所: ブック).
    pub(crate) search_workbook: bool,
    /// Search column-by-column instead of row-by-row (Excel's 検索方向: 列).
    pub(crate) by_columns: bool,
    /// Search in cell notes and threaded comments too (Excel's 検索対象: メモ・コメント).
    pub(crate) comments: bool,
    pub(crate) look_in: Option<FindLookIn>,
}

/// A matched cell from "Find All".
#[derive(Clone, Debug, PartialEq, Eq)]
pub(crate) struct FindMatch {
    pub(crate) slide: ibis_doc_model::SlideId,
    pub(crate) row: u32,
    pub(crate) column: u32,
    pub(crate) reference: String,
    pub(crate) text: String,
    pub(crate) formula: Option<String>,
}

#[derive(Clone, Copy, Debug, PartialEq, Eq)]
pub(crate) enum FindLookIn {
    Formulas,
    Values,
    Notes,
    Threads,
}

#[derive(Clone, Copy, Default)]
pub(crate) struct RangeSearchOptions {
    pub(crate) look_in: Option<FindLookIn>,
    pub(crate) whole: bool,
    pub(crate) by_columns: bool,
    pub(crate) match_byte: bool,
}

pub(crate) type SharedSearchOptions = std::rc::Rc<std::cell::Cell<RangeSearchOptions>>;

pub struct FindPanel {
    /// The fields and their keys, the one part of the three screens (`find_fields.rs`): `query`, `replacement` and `replace_mode` are read and set through it.
    pub fields: crate::shell::find_fields::FindFields,
    shared: SharedSearchOptions,
    pub(crate) search_workbook: bool,
    pub(crate) comments: bool,
    pub(crate) results: Vec<FindMatch>,
}

impl std::ops::Deref for FindPanel {
    type Target = crate::shell::find_fields::FindFields;
    fn deref(&self) -> &Self::Target {
        &self.fields
    }
}

impl std::ops::DerefMut for FindPanel {
    fn deref_mut(&mut self) -> &mut Self::Target {
        &mut self.fields
    }
}

/// What the spreadsheet screen does with the keys of the find fields: Enter and Shift+Enter walk the cells (the text is searched for when a button asks).
const FIND_HOOKS: crate::shell::find_fields::FindHooks = crate::shell::find_fields::FindHooks {
    changed: |_, _, _, _, _| {},
    step: |this, previous, _, cx| {
        this.sheet_find_step(!previous, cx);
    },
};

impl FindPanel {
    fn options(&self) -> FindOptions {
        let shared = self.shared.get();
        FindOptions {
            formulas: shared.look_in == Some(FindLookIn::Formulas),
            match_case: self.match_case,
            entire_cell: shared.whole,
            match_byte: shared.match_byte,
            search_workbook: self.search_workbook,
            by_columns: shared.by_columns,
            comments: self.comments || matches!(shared.look_in, Some(FindLookIn::Notes | FindLookIn::Threads)),
            look_in: shared.look_in,
        }
    }
}

impl FindOptions {
    fn replacement_pattern(self, query: &str) -> Option<WorksheetSearchPattern> {
        // Excel 365 finds a zero-width joiner but will not replace it (K0121 C02).
        (!query.is_empty() && !query.contains('\u{200D}')).then(|| self.pattern(query))
    }

    fn pattern(self, query: &str) -> WorksheetSearchPattern {
        if self.match_byte {
            WorksheetSearchPattern::new(query, self.entire_cell, self.match_case)
        } else {
            WorksheetSearchPattern::new_ignoring_width(query, self.entire_cell, self.match_case)
        }
    }
}

fn replace_match(text: &str, with: &str, pattern: &WorksheetSearchPattern) -> Option<String> {
    pattern.replace(text, with, usize::MAX).ok().flatten()
}

fn searched_in_sheet(sheet: &ibis_doc_model::Sheet, row: u32, column: u32, formulas: bool) -> Option<String> {
    let c = sheet.cell(row, column)?;
    match (sheet.visible_formula(c), formulas) {
        (Some(f), true) => Some(format!("={f}")),
        _ => (!c.text.is_empty()).then(|| c.text.clone()),
    }
}

fn match_cell_in_sheet(
    sheet: &ibis_doc_model::Sheet,
    row: u32,
    column: u32,
    pattern: &WorksheetSearchPattern,
    options: FindOptions,
) -> Option<(String, Option<String>)> {
    if !matches!(options.look_in, Some(FindLookIn::Notes | FindLookIn::Threads))
        && let Some(target) = searched_in_sheet(sheet, row, column, options.formulas) {
        if pattern.matches(&target) {
            let c = sheet.cell(row, column)?;
            return Some((c.text.clone(), sheet.visible_formula(c).map(|f| format!("={f}"))));
        }
    }
    if options.comments {
        if options.look_in != Some(FindLookIn::Threads) && let Some(note) = sheet.comment_at(row, column) {
            if pattern.matches(&note.text) {
                return Some((note.text.clone(), None));
            }
        }
        if options.look_in != Some(FindLookIn::Notes) && let Some(thread) = sheet.thread_at(row, column) {
            for post in &thread.posts {
                if pattern.matches(&post.text) {
                    return Some((post.text.clone(), None));
                }
            }
        }
    }
    None
}

fn sheet_candidate_coords(sheet: &ibis_doc_model::Sheet, include_comments: bool) -> Vec<(u32, u32)> {
    let mut coords: Vec<(u32, u32)> = sheet.cells.iter().map(|c| (c.row, c.column)).collect();
    if include_comments {
        for n in &sheet.comments {
            coords.push((n.row, n.column));
        }
        for t in &sheet.threads {
            coords.push((t.row, t.column));
        }
    }
    coords.sort_unstable();
    coords.dedup();
    coords
}

fn replacement_in_sheet(
    sheet: &ibis_doc_model::Sheet,
    row: u32,
    column: u32,
    pattern: &WorksheetSearchPattern,
    with: &str,
    options: FindOptions,
) -> Option<CellEdit> {
    if matches!(options.look_in, Some(FindLookIn::Notes | FindLookIn::Threads)) {
        return None;
    }
    let c = sheet.cell(row, column)?;
    // A hidden formula is not searched, so a replacement cannot tell what it holds.
    if sheet.formula_is_hidden(c) {
        return None;
    }
    let input = match (&c.formula, &c.value) {
        (Some(f), _) if options.formulas => {
            let formula_str = format!("={f}");
            let rep = replace_match(&formula_str, with, pattern)?;
            let clean_f = rep.strip_prefix('=').unwrap_or(&rep).to_string();
            CellInput::Formula(clean_f)
        }
        (Some(_), _) => return None,
        (None, CellValue::Text(t)) => CellInput::Value(CellValue::Text(replace_match(t, with, pattern)?)),
        (None, v @ (CellValue::Number(_) | CellValue::Bool(_))) => {
            let text = replace_match(&c.text, with, pattern)?;
            let _ = v;
            match ibis_calc::input::parse_imported(&text, false) {
                ibis_calc::input::Typed::Value(v, _) => CellInput::Value(v),
                ibis_calc::input::Typed::Formula(f) => CellInput::Formula(f),
            }
        }
        _ => return None,
    };
    Some(CellEdit { row, column, input })
}

#[ibis_office_macros::editor_ext(Find)]
impl BaseEditor {
    /// 検索と置換 and Ctrl+F (⌘F): the panel on its find row.
    pub fn open_sheet_find(&mut self, window: &mut Window, cx: &mut Context<Self>) {
        self.open_sheet_find_as(false, window, cx);
    }

    /// The panel on its find row (`replace` false) or its replace row (true: `OpenReplace`, Ctrl+H).
    pub fn open_sheet_find_as(&mut self, replace: bool, window: &mut Window, cx: &mut Context<Self>) {
        self.open_sheet_find_panel(window, cx);
        if let Some(f) = self.sheet_state_mut().and_then(|s| s.find.as_mut()) { f.replace_mode = replace; }
        cx.notify();
    }

    pub(crate) fn open_sheet_find_panel(&mut self, window: &mut Window, cx: &mut Context<Self>) {
        // Already open: keep the options and the text, and put the keys in the field again.
        if let Some(query) = self.sheet_state().and_then(|s| s.find.as_ref()).map(|f| f.query.clone()) {
            query.update(cx, |q, cx| { q.focus(window, cx); q.select_all(window, cx); });
            self.promote_right_pane("sheet_find_panel");
            cx.notify();
            return;
        }
        let fields = crate::shell::find_fields::FindFields::new("_xlsx.find-what", "_xlsx.replace-with", FIND_HOOKS, window, cx);
        fields.take_keys(window, cx);
        let shared = self.wb().panels.find_options.clone();
        if let Some(s) = self.sheet_state_mut() {
            s.names = None;
            s.validation = None;
            s.find = Some(FindPanel {
                fields,
                shared,
                search_workbook: false,
                comments: false,
                results: Vec::new(),
            });
            s.page_setup = false;
            s.custom_format = None;
        }
        self.sidebar_open = true;
        cx.notify();
    }

    /// The Next / Previous button: the next (previous) cell matching the panel's text under its options.
    pub(crate) fn sheet_find_step(&mut self, forward: bool, cx: &mut Context<Self>) -> bool {
        let Some(p) = self.sheet_state().and_then(|s| s.find.as_ref()) else { return false };
        let query = p.query.read(cx).value().to_string();
        let options = p.options();
        if forward { self.find_next_cell_with_options(&query, options, cx) } else { self.find_prev_cell_with_options(&query, options, cx) }
    }

    /// ⌘G / ⇧⌘G (Mac): the next / previous match; with the panel closed it opens, with the text last typed there.
    pub(crate) fn sheet_find_shortcut(&mut self, forward: bool, window: &mut Window, cx: &mut Context<Self>) {
        if self.sheet_state().is_some_and(|s| s.find.is_none()) {
            let query = self.last_find_query.clone();
            self.open_sheet_find(window, cx);
            if query.is_empty() {
                return;
            }
            if let Some(input) = self.sheet_state().and_then(|s| s.find.as_ref()).map(|f| f.query.clone()) {
                input.update(cx, |q, cx| q.set_value(query, window, cx));
            }
        }
        self.sheet_find_step(forward, cx);
    }

    fn find_target_sheets(&self, search_workbook: bool) -> Vec<(ibis_doc_model::SlideId, String)> {
        if !search_workbook {
            let slide = self.current_slide;
            let name = self
                .presentation()
                .workbook
                .as_ref()
                .and_then(|w| w.sheets.iter().find(|s| s.slide == Some(slide)).map(|s| s.name.clone()))
                .or_else(|| self.presentation().slide(slide).and_then(|s| s.name.clone()))
                .unwrap_or_default();
            return vec![(slide, name)];
        }
        if let Some(w) = self.presentation().workbook.as_ref() {
            let list: Vec<(ibis_doc_model::SlideId, String)> = w
                .sheets
                .iter()
                .filter_map(|s| s.slide.map(|id| (id, s.name.clone())))
                .collect();
            if !list.is_empty() {
                return list;
            }
        }
        self.presentation()
            .slides
            .iter()
            .filter(|sl| ibis_doc_model::sheet_calc::sheet_of_slide(sl).is_some())
            .map(|sl| (sl.id, sl.name.clone().unwrap_or_default()))
            .collect()
    }

    fn find_step_cell_with_options(
        &mut self,
        query: &str,
        options: FindOptions,
        forward: bool,
        cx: &mut Context<Self>,
    ) -> bool {
        self.commit_cell_edit(cx);
        if query.is_empty() {
            return false;
        }
        let pattern = options.pattern(query);
        let sheets = self.find_target_sheets(options.search_workbook);
        if sheets.is_empty() {
            return false;
        }
        let pos_key = |r: u32, c: u32| if options.by_columns { (c, r) } else { (r, c) };
        let cur_slide = self.current_slide;
        let cur_sheet_idx = sheets.iter().position(|(id, _)| *id == cur_slide).unwrap_or(0);
        let (cur_col, cur_row) = self.current_cell().unwrap_or((0, 0));
        let cur_key = (cur_sheet_idx, pos_key(cur_row, cur_col));

        let mut hits: Vec<((usize, (u32, u32)), ibis_doc_model::SlideId, u32, u32)> = Vec::new();
        for (sheet_idx, (slide_id, _)) in sheets.iter().enumerate() {
            let Some(slide) = self.presentation().slide(*slide_id) else { continue };
            let Some(sheet) = ibis_doc_model::sheet_calc::sheet_of_slide(slide) else { continue };
            for (r, c) in sheet_candidate_coords(sheet, options.comments) {
                if match_cell_in_sheet(sheet, r, c, &pattern, options).is_some() {
                    hits.push(((sheet_idx, pos_key(r, c)), *slide_id, r, c));
                }
            }
        }
        hits.sort_by_key(|h| h.0);

        let chosen = if forward {
            hits.iter()
                .find(|(k, _, _, _)| *k > cur_key)
                .or_else(|| hits.first())
                .copied()
        } else {
            hits.iter()
                .rev()
                .find(|(k, _, _, _)| *k < cur_key)
                .or_else(|| hits.last())
                .copied()
        };

        match chosen {
            Some((_, slide, row, column)) => {
                self.status = None;
                self.jump_to_sheet_cell(slide, row, column, cx);
                cx.notify();
                true
            }
            None => {
                self.status = Some(crate::shell::i18n::format("_xlsx.cannot-find-query", &[("query", &query)]).into());
                cx.notify();
                false
            }
        }
    }

    /// Select the next cell matching `query` under `options`. Whether one was found.
    pub(crate) fn find_next_cell_with_options(&mut self, query: &str, options: FindOptions, cx: &mut Context<Self>) -> bool {
        self.find_step_cell_with_options(query, options, true, cx)
    }

    /// Select the previous cell matching `query` under `options`. Whether one was found.
    pub(crate) fn find_prev_cell_with_options(&mut self, query: &str, options: FindOptions, cx: &mut Context<Self>) -> bool {
        self.find_step_cell_with_options(query, options, false, cx)
    }

    /// Select the next cell matching `query` (legacy default options).
    pub(crate) fn find_next_cell(&mut self, query: &str, formulas: bool, cx: &mut Context<Self>) -> bool {
        self.find_next_cell_with_options(query, FindOptions { formulas, ..Default::default() }, cx)
    }

    /// Find all cells matching `query` under `options`, updating results list and selecting first match.
    pub(crate) fn find_all_cells(&mut self, query: &str, options: FindOptions, cx: &mut Context<Self>) -> Vec<FindMatch> {
        self.commit_cell_edit(cx);
        if query.is_empty() {
            if let Some(p) = self.sheet_state_mut().and_then(|s| s.find.as_mut()) {
                p.results.clear();
            }
            cx.notify();
            return Vec::new();
        }
        let pattern = options.pattern(query);
        let sheets = self.find_target_sheets(options.search_workbook);
        let pos_key = |r: u32, c: u32| if options.by_columns { (c, r) } else { (r, c) };
        let mut matches = Vec::new();
        for (slide_id, sheet_name) in &sheets {
            let Some(slide) = self.presentation().slide(*slide_id) else { continue };
            let Some(sheet) = ibis_doc_model::sheet_calc::sheet_of_slide(slide) else { continue };
            let mut sheet_matches = Vec::new();
            for (r, c) in sheet_candidate_coords(sheet, options.comments) {
                if let Some((text, formula)) = match_cell_in_sheet(sheet, r, c, &pattern, options) {
                    let cell_ref = ibis_doc_model::cell_name(c, r);
                    let reference = if options.search_workbook && !sheet_name.is_empty() {
                        format!("{}!{cell_ref}", ibis_calc::formula::quote_sheet(sheet_name))
                    } else {
                        cell_ref
                    };
                    sheet_matches.push(FindMatch {
                        slide: *slide_id,
                        row: r,
                        column: c,
                        reference,
                        text,
                        formula,
                    });
                }
            }
            sheet_matches.sort_by_key(|m| pos_key(m.row, m.column));
            matches.extend(sheet_matches);
        }

        if matches.is_empty() {
            self.status = Some(crate::shell::i18n::format("_xlsx.cannot-find-query", &[("query", &query)]).into());
        } else {
            let n = matches.len();
            self.status = Some(crate::shell::i18n::plural("_xlsx.find-matches-count", Some(n as u64), &[]).into());
            let first = &matches[0];
            self.jump_to_sheet_cell(first.slide, first.row, first.column, cx);
        }

        if let Some(p) = self.sheet_state_mut().and_then(|s| s.find.as_mut()) {
            p.results = matches.clone();
        }
        cx.notify();
        matches
    }

    /// Replace in the selected cell, then go to the next.
    pub(crate) fn replace_one_with_options(&mut self, query: &str, with: &str, options: FindOptions, cx: &mut Context<Self>) {
        let Some(pattern) = options.replacement_pattern(query) else { return };
        if let Some((column, row)) = self.current_cell() {
            let slide = self.current_slide;
            let mut commands = Vec::new();
            if let Some((_, sheet)) = self.current_sheet() {
                if let Some(edit) = replacement_in_sheet(sheet, row, column, &pattern, with, options) {
                    commands.push(Command::Sheet(SheetCommand::SetCells { sheet: slide, edits: vec![edit] }));
                }
                if options.comments && options.look_in != Some(FindLookIn::Threads)
                    && let Some(note) = sheet.comment_at(row, column)
                    && let Some(new_text) = replace_match(&note.text, with, &pattern)
                {
                    commands.push(Command::Sheet(SheetCommand::SetComment {
                        sheet: slide,
                        row,
                        column,
                        comment: Some(ibis_doc_model::SheetComment {
                            text: new_text,
                            runs: Vec::new(),
                            ..note.clone()
                        }),
                    }));
                }
            }
            if !commands.is_empty()
                && let Err(err) = self.execute_vba_observed_edit(commands, cx)
            {
                log::warn!("replace rejected: {err}");
            }
        }
        self.find_next_cell_with_options(query, options, cx);
    }

    /// Legacy replace_one.
    #[allow(dead_code)]
    pub(crate) fn replace_one(&mut self, query: &str, with: &str, formulas: bool, cx: &mut Context<Self>) {
        self.replace_one_with_options(query, with, FindOptions { formulas, ..Default::default() }, cx);
    }

    /// Replace in every matching cell of the sheet (or workbook when `options.search_workbook` is set) in one atomic step.
    pub(crate) fn replace_all_cells_with_options(&mut self, query: &str, with: &str, options: FindOptions, cx: &mut Context<Self>) -> usize {
        let Some(pattern) = options.replacement_pattern(query) else { return 0 };
        self.commit_cell_edit(cx);
        let sheets = self.find_target_sheets(options.search_workbook);
        let mut commands = Vec::new();
        let mut total_replaced = 0usize;

        for (slide, _) in sheets {
            let Some(sl) = self.presentation().slide(slide) else { continue };
            let Some(sheet) = ibis_doc_model::sheet_calc::sheet_of_slide(sl) else { continue };
            let positions: Vec<(u32, u32)> = sheet.cells.iter().map(|c| (c.row, c.column)).collect();
            let edits: Vec<CellEdit> = positions
                .into_iter()
                .filter_map(|(r, c)| replacement_in_sheet(sheet, r, c, &pattern, with, options))
                .collect();
            if !edits.is_empty() {
                total_replaced += edits.len();
                commands.push(Command::Sheet(SheetCommand::SetCells { sheet: slide, edits }));
            }
            if options.comments && options.look_in != Some(FindLookIn::Threads) {
                let notes = sheet.comments.clone();
                for note in notes {
                    if let Some(new_text) = replace_match(&note.text, with, &pattern) {
                        total_replaced += 1;
                        commands.push(Command::Sheet(SheetCommand::SetComment {
                            sheet: slide,
                            row: note.row,
                            column: note.column,
                            comment: Some(ibis_doc_model::SheetComment {
                                text: new_text,
                                runs: Vec::new(),
                                ..note
                            }),
                        }));
                    }
                }
            }
        }

        if !commands.is_empty()
            && let Err(err) = self.execute_vba_observed_edit(commands, cx)
        {
            log::warn!("replace all rejected: {err}");
        }
        self.status = Some(crate::shell::i18n::plural("_xlsx.replaced-n-occurrence-s", Some(total_replaced as u64), &[]).into());
        // Also refresh find all results if panel is open
        if let Some(p) = self.sheet_state_mut().and_then(|s| s.find.as_mut()) {
            p.results.clear();
        }
        cx.notify();
        total_replaced
    }

    /// Legacy replace_all_cells.
    pub(crate) fn replace_all_cells(&mut self, query: &str, with: &str, formulas: bool, cx: &mut Context<Self>) -> usize {
        self.replace_all_cells_with_options(query, with, FindOptions { formulas, ..Default::default() }, cx)
    }

    /// Jump to a specific sheet and cell in the workbook.
    pub(crate) fn jump_to_sheet_cell(&mut self, slide: ibis_doc_model::SlideId, row: u32, column: u32, cx: &mut Context<Self>) {
        self.set_current_slide(slide);
        self.selection = None;
        #[cfg(not(target_family = "wasm"))]
        let selection_before = self.vba_selection_snapshot();
        self.set_selected_ranges(&[ibis_doc_model::CellRange {
            first_row: row,
            last_row: row,
            first_column: column,
            last_column: column,
        }]);
        self.scroll_range_into_view(true);
        #[cfg(not(target_family = "wasm"))]
        self.dispatch_vba_selection_change(selection_before, cx);
        cx.notify();
    }

    /// Jump to a specific cell in the current worksheet.
    pub(crate) fn jump_to_cell(&mut self, row: u32, column: u32, cx: &mut Context<Self>) {
        let slide = self.current_slide;
        self.jump_to_sheet_cell(slide, row, column, cx);
    }

    pub fn sheet_find_panel(&mut self, cx: &mut Context<Self>) -> Option<SidebarPanel> {
        let panel = self.sheet_state()?.find.as_ref()?;
        let (query, replacement) = (panel.query.clone(), panel.replacement.clone());
        let (formulas, match_case, entire_cell, search_workbook, by_columns, comments, match_byte) = (
            panel.shared.get().look_in == Some(FindLookIn::Formulas),
            panel.match_case,
            panel.shared.get().whole,
            panel.search_workbook,
            panel.shared.get().by_columns,
            panel.options().comments,
            panel.shared.get().match_byte,
        );
        let results = panel.results.clone();
        let replace_mode = panel.replace_mode;

        let get_values = |this: &BaseEditor, cx: &App| -> (String, String, FindOptions) {
            let p = this.sheet_state().and_then(|s| s.find.as_ref());
            let q = p.map(|p| p.query.read(cx).value().to_string()).unwrap_or_default();
            let r = p.map(|p| p.replacement.read(cx).value().to_string()).unwrap_or_default();
            let opts = p.map_or_else(FindOptions::default, FindPanel::options);
            (q, r, opts)
        };

        let current_slide = self.current_slide;
        let current_cell = self.current_cell();

        let mut body = v_flex()
            .gap_2()
            .px(px(18.))
            .py(px(8.))
            .p_0().child(crate::shell::chrome::radio_group_row("", vec![(crate::shell::chrome::radio_button("xlsx-find-mode-search", !replace_mode, false, crate::shell::i18n::text("_shell.find"), cx.listener(|this, _, _, cx| { if let Some(f) = this.sheet_state_mut().and_then(|s| s.find.as_mut()) { f.replace_mode = false; } cx.notify(); }))).into_any_element(), (crate::shell::chrome::radio_button("xlsx-find-mode-replace", replace_mode, false, crate::shell::i18n::text("_shell.replace"), cx.listener(|this, _, _, cx| { if let Some(f) = this.sheet_state_mut().and_then(|s| s.find.as_mut()) { f.replace_mode = true; } cx.notify(); }))).into_any_element()]))
            .child(crate::shell::chrome::text_field(&query).full_width().select_on_focus())
            .when(replace_mode, |d| d.child(crate::shell::chrome::text_field(&replacement).full_width().select_on_focus()))
            .child(
                v_flex()
                    .gap_1()
                    .child(crate::shell::chrome::checkbox_row("", [crate::shell::chrome::checkbox_button("find-match-case",crate::shell::i18n::text("_shell.match-case"),match_case,false,cx.listener(move |this, _, _, cx| {
                                if let Some(p) = this.sheet_state_mut().and_then(|s| s.find.as_mut()) {
                                    p.match_case = !match_case;
                                }
                                cx.notify();
                            })),]))
                    .child(crate::shell::chrome::checkbox_row("", [crate::shell::chrome::checkbox_button("find-match-byte", crate::shell::i18n::text("xlsx.find-match-byte"), match_byte, false, cx.listener(move |this, _, _, cx| {
                            if let Some(panel) = this.sheet_state_mut().and_then(|state| state.find.as_mut()) {
                                panel.shared.set(RangeSearchOptions { match_byte: !match_byte, ..panel.shared.get() });
                            }
                            cx.notify();
                        })),]))
                    .child(crate::shell::chrome::checkbox_row("", [crate::shell::chrome::checkbox_button("find-formulas",crate::shell::i18n::text("_xlsx.include-formulas"),formulas,false,cx.listener(move |this, _, _, cx| {
                                if let Some(p) = this.sheet_state_mut().and_then(|s| s.find.as_mut()) {
                                    let scope = if formulas { FindLookIn::Values } else { FindLookIn::Formulas };
                                    p.shared.set(RangeSearchOptions { look_in: Some(scope), ..p.shared.get() });
                                }
                                cx.notify();
                            })),]))
                    .child(crate::shell::chrome::checkbox_row("", [crate::shell::chrome::checkbox_button("find-entire-cell",crate::shell::i18n::text("xlsx.match-entire-cell"),entire_cell,false,cx.listener(move |this, _, _, cx| {
                                if let Some(p) = this.sheet_state_mut().and_then(|s| s.find.as_mut()) {
                                    p.shared.set(RangeSearchOptions { whole: !entire_cell, ..p.shared.get() });
                                }
                                cx.notify();
                            })),]))
                    .child(crate::shell::chrome::checkbox_row("", [crate::shell::chrome::checkbox_button("find-workbook",crate::shell::i18n::text("xlsx.find-within-workbook"),search_workbook,false,cx.listener(move |this, _, _, cx| {
                                if let Some(p) = this.sheet_state_mut().and_then(|s| s.find.as_mut()) {
                                    p.search_workbook = !search_workbook;
                                }
                                cx.notify();
                            })),]))
                    .child(crate::shell::chrome::checkbox_row("", [crate::shell::chrome::checkbox_button("find-by-columns",crate::shell::i18n::text("xlsx.find-by-columns"),by_columns,false,cx.listener(move |this, _, _, cx| {
                                if let Some(p) = this.sheet_state_mut().and_then(|s| s.find.as_mut()) {
                                    p.shared.set(RangeSearchOptions { by_columns: !by_columns, ..p.shared.get() });
                                }
                                cx.notify();
                            })),]))
                    .child(crate::shell::chrome::checkbox_row("", [crate::shell::chrome::checkbox_button("find-comments",crate::shell::i18n::text("xlsx.find-include-comments"),comments,false,cx.listener(move |this, _, _, cx| {
                                if let Some(p) = this.sheet_state_mut().and_then(|s| s.find.as_mut()) {
                                    p.comments = !comments;
                                    if matches!(p.shared.get().look_in, Some(FindLookIn::Notes | FindLookIn::Threads)) {
                                        p.shared.set(RangeSearchOptions { look_in: Some(FindLookIn::Values), ..p.shared.get() });
                                    }
                                }
                                cx.notify();
                            })),])),
            )
            .child(crate::shell::chrome::keep_field_focus(
                h_flex()
                    .gap_1()
                    .flex_wrap()
                    .child(crate::shell::chrome::find_nav_button("xfind-prev", crate::shell::chrome::FindNav::Previous).on_click(cx.listener(move |this, _, _, cx| {
                        let (q, _, opts) = get_values(this, cx);
                        this.find_prev_cell_with_options(&q, opts, cx);
                    })))
                    .child(crate::shell::chrome::find_nav_button("xfind-next", crate::shell::chrome::FindNav::Next).on_click(cx.listener(move |this, _, _, cx| {
                        let (q, _, opts) = get_values(this, cx);
                        this.find_next_cell_with_options(&q, opts, cx);
                    })))
                    .child(crate::shell::chrome::find_nav_button("xfind-all", crate::shell::chrome::FindNav::All).on_click(cx.listener(move |this, _, _, cx| {
                        let (q, _, opts) = get_values(this, cx);
                        this.find_all_cells(&q, opts, cx);
                    })))
                    .when(replace_mode, |d| d.child(crate::shell::chrome::action_button("xreplace-one").small().label(crate::shell::i18n::text("_shell.replace")).on_click(cx.listener(move |this, _, _, cx| {
                        let (q, r, opts) = get_values(this, cx);
                        this.replace_one_with_options(&q, &r, opts, cx);
                    })))
                    .child(crate::shell::chrome::action_button("xreplace-all").small().label(crate::shell::i18n::text("_shell.replace-all")).on_click(cx.listener(move |this, _, _, cx| {
                        let (q, r, opts) = get_values(this, cx);
                        this.replace_all_cells_with_options(&q, &r, opts, cx);
                    })))),
            ));

        if !results.is_empty() {
            let mut list = div().id("find-results-list").flex().flex_col().gap_1().max_h(px(200.)).overflow_y_scroll();
            for m in &results {
                let is_sel = m.slide == current_slide && current_cell == Some((m.column, m.row));
                let (slide, r, c) = (m.slide, m.row, m.column);
                let display_text = if let Some(ref f) = m.formula {
                    format!("{} ({})", m.text, f)
                } else {
                    m.text.clone()
                };
                list = list.child(
                    h_flex()
                        .gap_2()
                        .px(px(4.))
                        .py(px(2.))
                        .rounded(px(3.))
                        .cursor_pointer()
                        .when(is_sel, |el| el.bg(rgb(0xCCE8FF)))
                        .hover(|el| if is_sel { el.bg(rgb(0xB8DCFF)) } else { el.bg(rgb(0xF0F0F0)) })
                        .on_mouse_down(MouseButton::Left, cx.listener(move |this, _, _, cx| {
                            this.jump_to_sheet_cell(slide, r, c, cx);
                        }))
                        .child(div().min_w(px(36.)).text_sm().font_weight(FontWeight::BOLD).text_color(rgb(0x107C41)).child(m.reference.clone()))
                        .child(div().flex_1().text_sm().text_ellipsis().child(display_text)),
                );
            }
            body = body
                .child(div().h(px(1.)).bg(rgb(0xE0E0E0)).my(px(4.)))
                .child(h_flex().justify_between().child(div().text_sm().font_weight(FontWeight::BOLD).child(crate::shell::i18n::text("xlsx.find-results"))).child(div().text_sm().text_color(rgb(0x666666)).child(format!("{} hits", results.len()))))
                .child(list);
        }

        // The keys of the sheet's find also work with the focus in the panel's fields.
        let body = body
            .key_context(FIND_PANEL_CONTEXT)
            .on_action(cx.listener(|this, _: &super::sheet_ui::OpenSheetFind, window, cx| this.open_sheet_find(window, cx)))
            .on_action(cx.listener(|this, _: &crate::shell::find::OpenReplace, window, cx| this.open_sheet_find_as(true, window, cx)))
            .on_action(cx.listener(|this, _: &super::sheet_ui::SheetFindNext, window, cx| this.sheet_find_shortcut(true, window, cx)))
            .on_action(cx.listener(|this, _: &super::sheet_ui::SheetFindPrevious, window, cx| this.sheet_find_shortcut(false, window, cx)));
        Some(SidebarPanel { title: "_shell.find-and-replace".into(), body: body.into_any_element() })
    }
}

#[cfg(test)]
mod tests {
    use super::{FindOptions, replace_match};

    fn is_match(text: &str, query: &str, options: FindOptions) -> bool {
        options.pattern(query).matches(text)
    }

    fn replace_text_with_options(text: &str, query: &str, with: &str, options: FindOptions) -> Option<String> {
        replace_match(text, with, &options.replacement_pattern(query)?)
    }

    #[test]
    fn inherited_note_and_thread_searches_exclude_other_sources() {
        use super::{FindLookIn, match_cell_in_sheet};
        use ibis_doc_model::{Sheet, SheetComment, ThreadPost, ThreadedComment};
        let mut sheet = Sheet::default();
        sheet.comments.push(SheetComment { text: "note".into(), ..Default::default() });
        sheet.threads.push(ThreadedComment {
            posts: vec![ThreadPost { text: "reply".into(), ..Default::default() }],
            ..Default::default()
        });
        for (scope, present, absent) in [
            (FindLookIn::Notes, "note", "reply"),
            (FindLookIn::Threads, "reply", "note"),
        ] {
            let options = FindOptions { comments: true, look_in: Some(scope), ..Default::default() };
            assert!(match_cell_in_sheet(&sheet, 0, 0, &options.pattern(present), options).is_some());
            assert!(match_cell_in_sheet(&sheet, 0, 0, &options.pattern(absent), options).is_none());
        }
    }

    #[test]
    fn test_is_match() {
        let opt_def = FindOptions::default();
        assert!(is_match("Apple Store", "apple", opt_def));
        assert!(is_match("Apple Store", "STORE", opt_def));
        assert!(!is_match("Apple Store", "banana", opt_def));

        let opt_case = FindOptions { match_case: true, ..Default::default() };
        assert!(is_match("Apple Store", "Apple", opt_case));
        assert!(!is_match("Apple Store", "apple", opt_case));

        let opt_entire = FindOptions { entire_cell: true, ..Default::default() };
        assert!(is_match("100", "100", opt_entire));
        assert!(is_match("Apple", "apple", opt_entire));
        assert!(!is_match("Apple Store", "Apple", opt_entire));

        let opt_case_entire = FindOptions { match_case: true, entire_cell: true, ..Default::default() };
        assert!(is_match("Apple", "Apple", opt_case_entire));
        assert!(!is_match("Apple", "apple", opt_case_entire));
    }

    #[test]
    fn find_dialog_keeps_joiner_searches_read_only() {
        for entire_cell in [true, false] {
            let options = FindOptions { entire_cell, ..Default::default() };
            let query = "a\u{200D}b";
            assert!(options.pattern(query).matches(query));
            assert!(options.replacement_pattern(query).is_none());
        }
    }

    #[test]
    fn find_dialog_uses_vba_wildcards_and_character_width() {
        let folded = FindOptions::default();
        let exact_width = FindOptions { match_byte: true, ..folded };
        assert!(is_match("北Ａ１２店", "A?2", folded));
        assert!(!is_match("北Ａ１２店", "A?2", exact_width));
        assert!(is_match("sale*2026", "~*", exact_width));
        assert_eq!(replace_text_with_options("支店 ｶﾞ Ｇ", "ガ", "夜", folded).as_deref(), Some("支店 夜 Ｇ"));
        assert_eq!(replace_text_with_options("支店 ｶﾞ Ｇ", "ガ", "夜", exact_width), None);
        assert_eq!(replace_text_with_options("A*B?", "~?", "!", folded).as_deref(), Some("A*B!"));
    }

    #[test]
    fn test_replacing_with_options() {
        let opt_def = FindOptions::default();
        assert_eq!(replace_text_with_options("北町店の店舗", "店舗", "支店", opt_def).as_deref(), Some("北町店の支店"));
        assert_eq!(replace_text_with_options("Apple apple", "APPLE", "pear", opt_def).as_deref(), Some("pear pear"));
        assert_eq!(replace_text_with_options("abc", "x", "y", opt_def), None);

        let opt_case = FindOptions { match_case: true, ..Default::default() };
        assert_eq!(replace_text_with_options("Apple apple", "Apple", "Pear", opt_case).as_deref(), Some("Pear apple"));

        let opt_entire = FindOptions { entire_cell: true, ..Default::default() };
        assert_eq!(replace_text_with_options("Apple", "apple", "Orange", opt_entire).as_deref(), Some("Orange"));
        assert_eq!(replace_text_with_options("Apple Tree", "Apple", "Orange", opt_entire), None);
    }

    fn text_of(hex: &str) -> String {
        hex.split(' ').map(|h| char::from_u32(u32::from_str_radix(h, 16).unwrap()).unwrap()).collect()
    }

    fn hex_of(s: &str) -> String {
        s.chars().map(|c| format!("{:X}", c as u32)).collect::<Vec<_>>().join(" ")
    }

    /// K0121 C02: what Excel 365 finds and replaces in a cell of character clusters (`tests/data/k0121_excel_find.tsv`, made by `scripts/corpus/excel_find_truth_win.ps1`). Excel's Find and
    /// Replace work on code points: the base of an IVS, a mark, a skin tone, a family's member are found by themselves (unlike Word's Find, which wants whole clusters).
    #[test]
    fn excel_finds_and_replaces_by_code_points() {
        let data = std::fs::read_to_string(std::path::Path::new(env!("CARGO_MANIFEST_DIR")).join("tests/data/k0121_excel_find.tsv")).unwrap();
        let options = FindOptions { match_case: true, ..Default::default() };
        let mut diffs = Vec::new();
        let mut total = 0;
        for line in data.lines().skip(1) {
            let f: Vec<&str> = line.trim_end_matches('\r').split('\t').collect();
            if f.len() < 4 {
                continue;
            }
            total += 1;
            let (text, search) = (text_of(f[0].trim_start_matches('\u{feff}')), text_of(f[1]));
            let found = is_match(&text, &search, options) as usize;
            let after = hex_of(&replace_text_with_options(&text, &search, "X", options).unwrap_or_else(|| text.clone()));
            if (found, after.as_str()) != (f[2].parse::<usize>().unwrap(), f[3].trim()) {
                diffs.push(format!("{} / {}: Excel {} -> {}, ours {found} -> {after}", f[0], f[1], f[2], f[3]));
            }
        }
        assert!(diffs.is_empty(), "{} of {total} rows differ from Excel:\n{}", diffs.len(), diffs.join("\n"));
    }
}

