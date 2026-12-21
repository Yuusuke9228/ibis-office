// SPDX-License-Identifier: AGPL-3.0-only
// Additional terms under AGPL-3.0 section 7(b): see NOTICE.

//! Edit and explicitly run an in-memory macro against the current worksheet.

pub(crate) mod comments;
pub(crate) mod debug_expression;
pub(crate) mod debug_input;
pub(crate) mod debugger;
pub(crate) mod file_prompt;
pub(crate) mod recorder;

use std::collections::VecDeque;
use std::path::Path;
use std::rc::Rc;
use std::sync::Arc;

use gpui_kit::component::Disableable as _;
use gpui_kit::component::input::{
    Editor, EditorState, InputEvent, InputState, Rope, RopeExt as _, TextDecoration, TextDecorationCollection,
    Textarea, TextareaState,
};
use gpui_kit::component::menu::DropdownMenu as _;
use gpui_kit::component::v_flex;
use gpui_kit::prelude::FluentBuilder as _;
use gpui_kit::*;
use ibis_doc_model::{CellRange, SlideId};
use ibis_vba::{DebugAction, TokenKind, line_label_prefix, tokenize};

use crate::ext::*;
use crate::shell::chrome::{
    ActionButtonKind, ActionDefinition, MenuEntry, MenuItem, SidebarPanel, action_bar,
    action_button, fill_menu, text_field,
};
use crate::shell::editor::BaseEditor;
use crate::shell::i18n::text;
use crate::vba_host::{WorkbookMacro, WorkbookMacroError};
use crate::vba_inspector::{
    completion::{EditorCompletions, procedure_outline, sub_at_offset},
    format_execution_trace, formatting, VbaSaveRequestExtCrate as _,
};
use debugger::{DebugSettings, DebugMessage, DebugRun};

const DRAFT_PLACEMENT: &str = "vba.draft.placement";
const DRAFT_WRAP: &str = "vba.draft.wrap-lines";

pub(crate) fn saved_pane_size(key: &str, default: f32, min: f32, max: f32) -> f32 {
    pane_size(crate::shell::settings::get(key).as_deref(), default, min, max)
}

fn pane_size(saved: Option<&str>, default: f32, min: f32, max: f32) -> f32 {
    saved
        .and_then(|value| value.parse::<f32>().ok())
        .filter(|value| value.is_finite())
        .unwrap_or(default)
        .clamp(min, max)
}

pub(crate) fn workspace_panes(
    id: &'static str,
    code_height: f32,
    output_height: f32,
    code: impl IntoElement,
    output: impl IntoElement,
) -> Div {
    use gpui_kit::component::resizable::{resizable_panel, v_resizable};

    let height = code_height + output_height;
    let key = format!("{id}.code-height-{output_height}");
    let code_height = saved_pane_size(&key, code_height, 120., height - 64.);
    div().w_full().h(px(height)).flex_none().child(
        v_resizable((id, output_height as usize))
            .on_resize(move |state, _, cx| {
                if let Some(size) = state.read(cx).sizes().first() {
                    crate::shell::settings::set(&key, &f32::from(*size).to_string());
                }
            })
            .child(
                resizable_panel()
                    .size(px(code_height))
                    .size_range(px(120.)..px(height - 64.))
                    .flex_none()
                    .child(code),
            )
            .child(
                resizable_panel()
                    .size_range(px(64.)..px(height - 120.))
                    .child(output),
            ),
    )
}

pub(crate) fn procedure_outline_entries(source: &Entity<EditorState>, cx: &App) -> Vec<MenuEntry> {
    let draft = source.read(cx).value();
    let mut items: Vec<_> = procedure_outline(&draft)
        .into_iter()
        .map(|(name, offset)| {
            let source = source.clone();
            MenuItem::new("vba-outline-definition", name)
                .on(move |_, window, cx| {
                    source.update(cx, |editor, cx| {
                        let position = editor.text().offset_to_position(offset);
                        editor.set_cursor_position(position, window, cx);
                        editor.focus(window, cx);
                    });
                })
                .into()
        })
        .collect();
    if items.is_empty() {
        items.push(MenuItem::tr("xlsx.vba-no-procedures").into());
    }
    items
}

fn adjacent_procedure_offset(source: &str, cursor: usize, forward: bool) -> Option<usize> {
    let outline = procedure_outline(source);
    if forward {
        outline.into_iter().find_map(|(_, offset)| (offset > cursor).then_some(offset))
    } else {
        outline.into_iter().rev().find_map(|(_, offset)| (offset < cursor).then_some(offset))
    }
}

pub(crate) fn navigate_vba_procedures(
    source: &Entity<EditorState>,
    forward: bool,
    window: &mut Window,
    cx: &mut App,
) {
    source.update(cx, |editor, cx| {
        let cursor = editor.text().position_to_offset(&editor.cursor_position());
        if let Some(offset) = adjacent_procedure_offset(&editor.value(), cursor, forward) {
            let position = editor.text().offset_to_position(offset);
            editor.set_cursor_position(position, window, cx);
            editor.focus(window, cx);
        }
    });
}

pub(crate) fn select_sub_at_cursor(
    source: &Entity<EditorState>,
    procedure: &Entity<InputState>,
    window: &mut Window,
    cx: &mut Context<BaseEditor>,
) {
    let editor = source.read(cx);
    let offset = editor.text().position_to_offset(&editor.cursor_position());
    if let Some(name) = sub_at_offset(&editor.value(), offset) {
        procedure.update(cx, |field, cx| field.set_value(name, window, cx));
    }
}

#[derive(Default)]
pub(crate) struct SourceHistory(VecDeque<(usize, lsp_types::Position)>);

impl SourceHistory {
    pub(crate) fn record(&mut self, module: usize, position: lsp_types::Position) {
        if let Some((last_module, last)) = self.0.back_mut()
            && *last_module == module && last.line == position.line
        {
            *last = position;
            return;
        }
        if self.0.len() == 8 {
            self.0.pop_front();
        }
        self.0.push_back((module, position));
    }

    pub(crate) fn previous(
        &mut self, module: usize, position: lsp_types::Position,
    ) -> Option<(usize, lsp_types::Position)> {
        while let Some((candidate, prior)) = self.0.pop_back() {
            if candidate != module || prior.line != position.line {
                return Some((candidate, prior));
            }
        }
        None
    }
}

pub(crate) struct VbaEditor {
    pub(crate) open: bool,
    docked: bool,
    wrap_lines: bool,
    source: Entity<EditorState>,
    pub(crate) completions: Rc<EditorCompletions>,
    source_history: SourceHistory,
    _source_subscription: Subscription,
    procedure: Entity<InputState>,
    output: Entity<TextareaState>,
    trace_display: bool,
    loaded: Option<(SharedString, WorkbookMacro)>,
    debug_run: Option<DebugRun>,
    debug_input: Option<debug_input::Prompt>,
    debug_message: Option<debug_input::MessagePrompt>,
    debug_expression: Option<debug_expression::ExpressionInput>,
    breakpoints: DebugSettings,
    breakpoint_marks: TextDecorationCollection,
    execution_mark: TextDecorationCollection,
    recording: Option<recorder::Recording>,
    recording_selection_before: Option<(SlideId, Vec<CellRange>)>,
}

impl VbaEditor {
    fn new(window: &mut Window, cx: &mut Context<BaseEditor>) -> Self {
        let completions = Rc::new(EditorCompletions::default());
        let wrap_lines = saved_source_wrap(DRAFT_WRAP, false);
        let source = cx.new(|cx| {
            let mut editor = EditorState::new(window, cx)
                .language("vba")
                .soft_wrap(wrap_lines)
                .line_number(true);
            completions.install(&mut editor, cx);
            editor.set_value("Sub Main()\n    \nEnd Sub", window, cx);
            editor
        });
        let source_subscription = cx.subscribe_in(
            &source, window,
            |editor, source, event: &InputEvent, _, cx| {
                if matches!(event, InputEvent::Change)
                    && let Some(panel) = editor.sheet_state_mut().and_then(|state| state.panels.vba.as_mut())
                    && panel.source.entity_id() == source.entity_id()
                {
                    panel.source_history.record(0, source.read(cx).cursor_position());
                }
            },
        );
        let procedure = cx.new(|cx| {
            let mut input = InputState::new(window, cx);
            input.set_value("Main", window, cx);
            input
        });
        // Execution takes precedence on a line that also contains a breakpoint.
        let (execution_mark, breakpoint_marks) = source.update(cx, |editor, cx| {
            (
                editor.create_decorations_collection(Vec::new(), cx),
                editor.create_decorations_collection(Vec::new(), cx),
            )
        });
        Self {
            open: false,
            docked: crate::shell::settings::get(DRAFT_PLACEMENT).as_deref() == Some("docked"),
            wrap_lines,
            source,
            completions,
            source_history: SourceHistory::default(),
            _source_subscription: source_subscription,
            procedure,
            output: cx.new(|cx| TextareaState::new(window, cx)),
            trace_display: false,
            loaded: None,
            debug_run: None,
            debug_input: None,
            debug_message: None,
            debug_expression: None,
            breakpoints: DebugSettings::default(),
            breakpoint_marks,
            execution_mark,
            recording: None,
            recording_selection_before: None,
        }
    }

    fn refresh_breakpoints(&self, cx: &App) {
        let text = self.source.read(cx).text();
        let lines = breakpoint_lines(text, self.breakpoint_marks.get_ranges(cx));
        if let Ok(mut breakpoints) = self.breakpoints.lock() {
            breakpoints.insert(String::new(), lines);
        }
    }

    fn show_breakpoints(&self, lines: &std::collections::BTreeSet<u32>, cx: &mut App) {
        let text = self.source.read(cx).text();
        let decorations = lines
            .iter()
            .filter_map(|&line| breakpoint_decoration(text, line))
            .collect();
        self.breakpoint_marks.set(decorations, cx);
    }
}

fn breakpoint_lines(
    text: &Rope,
    ranges: impl IntoIterator<Item = std::ops::Range<usize>>,
) -> std::collections::BTreeSet<u32> {
    ranges
        .into_iter()
        .filter(|range| !range.is_empty() && range.start < text.len())
        .map(|range| text.offset_to_position(range.start).line + 1)
        .filter(|line| breakpoint_decoration(text, *line).is_some())
        .collect()
}

pub(crate) fn breakpoint_decoration(text: &Rope, line: u32) -> Option<TextDecoration> {
    let row = line.checked_sub(1)? as usize;
    if row >= text.lines_len() {
        return None;
    }
    let line = text.slice_line(row).to_string();
    if !line_has_executable_statement(&line) {
        return None;
    }
    let range = text.line_start_offset(row)..text.line_end_offset(row);
    let style = HighlightStyle {
        background_color: Some(rgba(0xbf375154).into()),
        ..Default::default()
    };
    Some(TextDecoration::new(range, style))
}

fn line_has_executable_statement(line: &str) -> bool {
    let Ok(tokens) = tokenize(line) else {
        // Preserve a marker while the user is in the middle of editing its statement.
        return true;
    };
    let label = line_label_prefix(&tokens);
    // A numbered line can start with Rem without a separating colon.
    if matches!(tokens.get(label).map(|token| &token.kind),
        Some(TokenKind::Word(word)) if word.eq_ignore_ascii_case("Rem"))
    {
        return false;
    }
    tokens[label..]
        .split(|token| token.kind == TokenKind::Punctuation(':'))
        .any(|statement| match statement.first().map(|token| &token.kind) {
            Some(TokenKind::Word(head)) => {
                let declarations = [
                    "Attribute", "Option", "Implements", "Public", "Private", "Friend",
                    "Global", "Static", "Dim", "Const", "Declare", "Enum", "Type", "Sub",
                    "Function", "Property", "DefBool", "DefByte", "DefInt", "DefLng", "DefLngLng",
                    "DefLngPtr", "DefCur", "DefSng", "DefDbl", "DefDate", "DefDec", "DefStr",
                    "DefObj", "DefVar",
                ];
                !declarations.iter().any(|word| head.eq_ignore_ascii_case(word))
                    && !matches!(statement.get(1).map(|token| &token.kind),
                        Some(TokenKind::Word(tail)) if head.eq_ignore_ascii_case("End")
                            && (tail.eq_ignore_ascii_case("Enum") || tail.eq_ignore_ascii_case("Type")))
            }
            Some(TokenKind::Punctuation('#') | TokenKind::EndLine | TokenKind::EndFile) | None => false,
            Some(_) => true,
        })
}

pub(crate) fn set_next_at_caret(editor: &EditorState) -> DebugAction {
    let position = editor.cursor_position();
    let text = editor.text();
    let row = position.line as usize;
    let offset = text.position_to_offset(&position);
    let offset = text.slice_line(row).to_string().find(|ch: char| !ch.is_whitespace())
        .map_or(offset, |first| offset.max(text.line_start_offset(row) + first));
    DebugAction::SetNextStatementAt { offset, line: position.line + 1 }
}

pub(crate) fn execution_decoration(range: ibis_vba::SourceRange) -> TextDecoration {
    TextDecoration::new(
        range.start..range.end,
        HighlightStyle {
            background_color: Some(rgba(0xe5962a73).into()),
            font_weight: Some(FontWeight::BOLD),
            ..Default::default()
        },
    )
}

pub(crate) fn is_vba_workspace_key(key: &Keystroke) -> bool {
    let modifiers = key.modifiers;
    key.key.eq_ignore_ascii_case("f11")
        && modifiers.alt
        && !modifiers.control
        && !modifiers.shift
        && !modifiers.platform
}

pub(crate) fn is_vba_definition_key(key: &Keystroke) -> bool {
    let modifiers = key.modifiers;
    !modifiers.alt && !modifiers.control && !modifiers.platform
        && (key.key.eq_ignore_ascii_case("f12") && !modifiers.shift
            || key.key.eq_ignore_ascii_case("f2") && modifiers.shift)
}

pub(crate) fn vba_procedure_direction(key: &Keystroke) -> Option<bool> {
    let modifiers = key.modifiers;
    if !modifiers.control || modifiers.alt || modifiers.shift || modifiers.platform {
        return None;
    }
    match key.key.as_str() {
        "up" => Some(false),
        "down" => Some(true),
        _ => None,
    }
}

pub(crate) fn is_vba_definition_back_key(key: &Keystroke) -> bool {
    let modifiers = key.modifiers;
    key.key.eq_ignore_ascii_case("f2") && modifiers.control && modifiers.shift
        && !modifiers.alt && !modifiers.platform
}

pub(crate) fn saved_source_wrap(key: &str, default: bool) -> bool {
    crate::shell::settings::get(key)
        .and_then(|value| value.parse().ok())
        .unwrap_or(default)
}

pub(crate) fn source_wrap_label(wrapped: bool) -> SharedString {
    text(if wrapped {
        "xlsx.vba-unwrap-lines"
    } else {
        "xlsx.vba-wrap-lines"
    })
}

pub(crate) fn toggle_source_wrap(
    editor: &Entity<EditorState>,
    wrapped: &mut bool,
    key: &str,
    window: &mut Window,
    cx: &mut Context<BaseEditor>,
) {
    *wrapped = !*wrapped;
    editor.update(cx, |editor, cx| editor.set_soft_wrap(*wrapped, window, cx));
    crate::shell::settings::set(key, if *wrapped { "true" } else { "false" });
    cx.notify();
}

pub(crate) fn is_vba_wrap_key(key: &Keystroke) -> bool {
    let modifiers = key.modifiers;
    key.key.eq_ignore_ascii_case("z")
        && modifiers.alt
        && !modifiers.control
        && !modifiers.shift
        && !modifiers.platform
}

pub(crate) fn is_vba_immediate_key(key: &Keystroke) -> bool {
    let modifiers = key.modifiers;
    key.key.eq_ignore_ascii_case("g")
        && modifiers.control
        && !modifiers.alt
        && !modifiers.shift
        && !modifiers.platform
}

pub(crate) fn is_vba_format_key(key: &Keystroke) -> bool {
    let modifiers = key.modifiers;
    key.key.eq_ignore_ascii_case("f")
        && modifiers.alt
        && modifiers.shift
        && !modifiers.control
        && !modifiers.platform
}

fn draft_diagnostic(source: &Rope, error: &WorkbookMacroError) -> Option<lsp_types::Diagnostic> {
    let (range, message) = match error {
        WorkbookMacroError::Source(issue) => (issue.range, issue.message.as_str()),
        WorkbookMacroError::Runtime(issue) => (issue.range?, issue.message.as_str()),
        WorkbookMacroError::WorksheetUnavailable | WorkbookMacroError::Commit(_) => return None,
    };
    let start = source.offset_to_position(range.start);
    let end = source.offset_to_position(range.end);
    Some(lsp_types::Diagnostic {
        range: lsp_types::Range::new(start, end),
        message: message.into(),
        severity: Some(lsp_types::DiagnosticSeverity::ERROR),
        ..Default::default()
    })
}

#[ibis_office_macros::editor_ext(VbaEditorExt)]
impl BaseEditor {
    pub(crate) fn vba_is_recording(&self) -> bool {
        self.sheet_state()
            .and_then(|state| state.panels.vba.as_ref())
            .is_some_and(|panel| panel.recording.is_some())
    }

    pub(crate) fn remember_vba_recording_selection(&mut self, before: Vec<CellRange>) {
        let sheet = self.current_slide;
        if let Some(panel) = self.sheet_state_mut().and_then(|state| state.panels.vba.as_mut())
            && panel.recording.is_some()
        {
            panel.recording_selection_before = Some((sheet, before));
        }
    }

    pub(crate) fn take_vba_recording_selection(&mut self) -> Option<Vec<CellRange>> {
        let sheet = self.current_slide;
        let (recorded_sheet, before) = self.sheet_state_mut()?.panels.vba.as_mut()?.recording_selection_before.take()?;
        (recorded_sheet == sheet).then_some(before)
    }

    pub(crate) fn record_vba_selection(&mut self) {
        if self.sheet_range_pick_active() {
            return;
        }
        let Some(selection) = self.vba_current_selection() else {
            return;
        };
        let Some(recording) = self
            .sheet_state()
            .and_then(|state| state.panels.vba.as_ref())
            .and_then(|panel| panel.recording.as_ref())
            .filter(|recording| !recording.overflowed())
        else {
            return;
        };
        let captured = recording.capture_selection(self.presentation(), &selection);
        if let Some(recording) = self.wb_mut().panels.vba.as_mut().and_then(|panel| panel.recording.as_mut()) {
            recording.append(captured);
        }
    }

    pub(crate) fn vba_record_auto_fit(
        &mut self,
        axis: ibis_doc_model::sheet_command::Axis,
        first: u32,
        last: u32,
    ) {
        let Some(recording) = self.sheet_state()
            .and_then(|state| state.panels.vba.as_ref())
            .and_then(|panel| panel.recording.as_ref())
            .filter(|recording| !recording.overflowed())
        else {
            return;
        };
        let captured = recording.capture_auto_fit(self.presentation(), self.current_slide, axis, first, last);
        if let Some(recording) = self.wb_mut().panels.vba.as_mut().and_then(|panel| panel.recording.as_mut()) {
            recording.append(captured);
        }
    }

    pub(crate) fn vba_record_capture(
        &self,
        commands: &[ibis_doc_model::Command],
    ) -> Option<(usize, recorder::Recording)> {
        let recording = self
            .sheet_state()?
            .panels
            .vba
            .as_ref()?
            .recording
            .as_ref()?;
        (!recording.overflowed()).then(|| {
            (
                self.document.undo_len(),
                recording.capture(commands, self.presentation()),
            )
        })
    }

    pub(crate) fn vba_remember_copied_sheet_cells(
        &mut self,
        copy: Option<(SlideId, ibis_doc_model::CellRange, std::sync::Arc<ibis_doc_model::Sheet>)>,
    ) {
        if let Some(recording) = self.wb_mut().panels.vba.as_mut().and_then(|panel| panel.recording.as_mut()) {
            recording.remember_copy(copy);
        }
    }

    pub(crate) fn vba_record_paste_special(
        &self,
        clip: &crate::clipboard::Clip,
        target: ibis_doc_model::CellRange,
        options: crate::clipboard::PasteSpecialOptions,
    ) -> Option<(usize, recorder::Recording)> {
        let recording = self.sheet_state()?.panels.vba.as_ref()?.recording.as_ref()?;
        if recording.overflowed() {
            return None;
        }
        let recorded = recording.capture_paste_special(
            self.presentation(), clip, self.current_slide, target, options,
        )?;
        Some((self.document.undo_len(), recorded))
    }

    pub(crate) fn commit_vba_record_capture(
        &mut self,
        capture: Option<(usize, recorder::Recording)>,
    ) {
        if let Some((undo_before, capture)) = capture
            && self.document.undo_len() > undo_before
            && let Some(recording) = self
                .wb_mut()
                .panels
                .vba
                .as_mut()
                .and_then(|panel| panel.recording.as_mut())
        {
            recording.append(capture);
        }
    }

    pub(crate) fn toggle_vba_recording(
        &mut self,
        relative: bool,
        window: &mut Window,
        cx: &mut Context<Self>,
    ) {
        if self.is_read_only() {
            return;
        }
        self.commit_cell_edit(cx);
        let origin = self.vba_current_selection();
        let panel = self
            .wb_mut()
            .panels
            .vba
            .get_or_insert_with(|| Box::new(VbaEditor::new(window, cx)));
        panel.recording_selection_before = None;
        if panel.debug_run.is_some() {
            self.status = Some(text("xlsx.vba-record-debug-active").into());
            cx.notify();
            return;
        }
        let Some(recording) = &panel.recording else {
            let recording = if relative {
                let Some(origin) = origin.as_ref() else {
                    self.status = Some(text("xlsx.vba-record-select-origin"));
                    cx.notify();
                    return;
                };
                recorder::Recording::relative(origin)
            } else {
                recorder::Recording::default()
            };
            panel.recording = Some(recording);
            self.status = Some(text("xlsx.vba-record-started").into());
            cx.notify();
            return;
        };
        let output = panel.output.clone();
        let skipped = recording.skipped();
        let previous = panel.source.read(cx).value();
        let message = if recording.overflowed() {
            text("xlsx.vba-record-limit").to_string()
        } else if let Some((name, draft)) = recording.draft(&previous) {
            match WorkbookMacro::load(&draft) {
                Ok(_) => {
                    panel.source.update(cx, |editor, cx| {
                        let end = previous.len();
                        editor.set_selected_range(end..end, cx);
                        editor.insert(draft[end..].to_owned(), window, cx);
                    });
                    panel
                        .procedure
                        .update(cx, |input, cx| input.set_value(name, window, cx));
                    text("xlsx.vba-record-added").to_string()
                }
                Err(error) => {
                    let message = crate::shell::i18n::format(
                        "xlsx.vba-record-invalid-draft",
                        &[("error", &error)],
                    );
                    self.status = Some(message.clone().into());
                    self.open_vba_editor(window, cx);
                    output.update(cx, |output, cx| output.set_value(message, window, cx));
                    return;
                }
            }
        } else {
            text("xlsx.vba-record-empty").to_string()
        };
        panel.recording = None;
        let message = if skipped == 0 {
            message
        } else {
            format!(
                "{message}\n{}",
                crate::shell::i18n::format("xlsx.vba-record-skipped", &[("count", &skipped)])
            )
        };
        self.status = Some(message.clone().into());
        self.open_vba_editor(window, cx);
        output.update(cx, |output, cx| output.set_value(message, window, cx));
    }

    pub(crate) fn open_vba_editor(&mut self, window: &mut Window, cx: &mut Context<Self>) {
        self.commit_cell_edit(cx);
        self.begin_sheet_settings();
        let panel = self
            .wb_mut()
            .panels
            .vba
            .get_or_insert_with(|| Box::new(VbaEditor::new(window, cx)));
        panel.open = true;
        panel
            .source
            .update(cx, |editor, cx| editor.focus(window, cx));
        let completions = panel.completions.clone();
        completions.set_workbook_schema(self.presentation(), self.current_slide);
        self.sidebar_open = true;
        cx.notify();
    }

    pub(crate) fn open_vba_workspace(&mut self, window: &mut Window, cx: &mut Context<Self>) {
        #[cfg(not(target_family = "wasm"))]
        if self.wb().panels.vba_inspector.is_some()
            || self
                .source
                .as_ref()
                .is_some_and(|source| !matches!(source.workbook_has_vba_project(), Ok(false)))
        {
            self.open_vba_inspector(window, cx);
            return;
        }
        self.open_vba_editor(window, cx);
    }

    fn focus_vba_draft_output(&self, window: &mut Window, cx: &mut Context<Self>) {
        let Some(panel) = self
            .sheet_state()
            .and_then(|state| state.panels.vba.as_ref())
        else {
            return;
        };
        if panel.debug_run.as_ref().is_some_and(|run| run.paused)
            && let Some(expression) = &panel.debug_expression
        {
            expression.focus(window, cx);
        } else {
            panel.output.update(cx, |output, cx| output.focus(window, cx));
        }
    }

    fn toggle_vba_draft_wrap(&mut self, window: &mut Window, cx: &mut Context<Self>) {
        if let Some(panel) = self
            .sheet_state_mut()
            .and_then(|state| state.panels.vba.as_mut())
        {
            toggle_source_wrap(&panel.source, &mut panel.wrap_lines, DRAFT_WRAP, window, cx);
        }
    }

    fn format_vba_draft(&self, window: &mut Window, cx: &mut Context<Self>) {
        let Some(panel) = self
            .sheet_state()
            .and_then(|state| state.panels.vba.as_ref())
        else {
            return;
        };
        if self.is_read_only() || panel.debug_run.is_some() {
            return;
        }
        let editor = panel.source.read(cx);
        let before = editor.value();
        match formatting::format_selection(&before, editor.selected_range()) {
            Ok(after) if after != before.as_str() => panel.source.update(cx, |editor, cx| {
                let selection =
                    formatting::formatted_selection(&before, &after, editor.selected_range());
                editor.replace_all(after, window, cx);
                editor.set_selected_range(selection, cx);
                editor.focus(window, cx);
            }),
            Ok(_) => {}
            Err(error) => panel.output.update(cx, |output, cx| {
                output.set_value(error.to_string(), window, cx);
            }),
        }
    }

    fn check_vba_draft(&self, window: &mut Window, cx: &mut Context<Self>) {
        let Some(panel) = self
            .sheet_state()
            .and_then(|state| state.panels.vba.as_ref())
        else {
            return;
        };
        let source = panel.source.read(cx).value();
        let error = WorkbookMacro::load(&source).err();
        let message = error.as_ref().map_or_else(
            || text("xlsx.vba-project-check-passed").to_string(),
            ToString::to_string,
        );
        panel.source.update(cx, |editor, cx| {
            let diagnostic = error
                .as_ref()
                .and_then(|error| draft_diagnostic(editor.text(), error));
            let position = diagnostic.as_ref().map(|issue| issue.range.start);
            if let Some(diagnostics) = editor.diagnostics_mut() {
                diagnostics.clear();
                diagnostics.extend(diagnostic);
                cx.notify();
            }
            if let Some(position) = position {
                editor.set_cursor_position(position, window, cx);
                editor.focus(window, cx);
            }
        });
        panel
            .output
            .update(cx, |output, cx| output.set_value(message, window, cx));
    }

    fn save_vba_draft(&mut self, add_in: bool, window: &mut Window, cx: &mut Context<Self>) {
        if self.is_read_only() {
            return;
        }
        let Some(source) = self.source.clone() else {
            return;
        };
        let Some(panel) = self.wb().panels.vba.as_ref() else {
            return;
        };
        let draft = panel.source.read(cx).value().to_string();
        let output = panel.output.clone();
        let presentation = self.presentation().clone();
        let directory = self
            .path
            .as_deref()
            .and_then(Path::parent)
            .unwrap_or(Path::new("."));
        let name = self
            .path
            .as_deref()
            .and_then(Path::file_stem)
            .and_then(|name| name.to_str())
            .unwrap_or("Workbook");
        let extension = if add_in { "xlam" } else { "xlsm" };
        let destination =
            cx.prompt_for_new_path(directory, Some(&format!("{name}-VBA.{extension}")));
        cx.spawn_in(window, async move |_, cx| {
            let Ok(Ok(Some(path))) = destination.await else {
                return;
            };
            let result = cx
                .background_executor()
                .spawn(async move {
                    if !path
                        .extension()
                        .and_then(|value| value.to_str())
                        .is_some_and(|value| value.eq_ignore_ascii_case(extension))
                    {
                        return Err(format!(
                            "The VBA workbook copy needs an .{extension} extension"
                        ));
                    }
                    super::vba_inspector::save_new_project_copy(
                        &source,
                        &presentation,
                        &draft,
                        &path,
                    )
                })
                .await;
            let _ = cx.update(|window, cx| {
                output.update(cx, |output, cx| {
                    let message = match result {
                        Ok(()) => text("xlsx.vba-project-copy-saved").to_string(),
                        Err(error) => error,
                    };
                    output.set_value(message, window, cx);
                });
            });
        })
        .detach();
    }

    fn start_vba_debugger(
        &mut self,
        launch: debugger::Launch,
        window: &mut Window,
        cx: &mut Context<Self>,
    ) {
        if cfg!(target_family = "wasm") || self.is_read_only() {
            return;
        }
        let worksheet = self.current_slide;
        let selection = self.vba_current_selection();
        let mut document = ibis_doc_model::Document::new(self.document.presentation().clone());
        document.set_file(self.document.file_path().map(str::to_owned));
        let Some(panel) = self
            .sheet_state_mut()
            .and_then(|state| state.panels.vba.as_mut())
        else {
            return;
        };
        if !panel.open || panel.debug_run.is_some() {
            return;
        }
        let source = panel.source.read(cx).value();
        panel.refresh_breakpoints(cx);
        let procedure = panel.procedure.read(cx).value();
        let started = debugger::start(
            document,
            worksheet,
            selection,
            source.to_string(),
            procedure.trim().to_string(),
            panel.breakpoints.clone(),
            launch,
        );
        let (run, updates) = match started {
            Ok(started) => started,
            Err(error) => {
                panel.output.update(cx, |output, cx| {
                    output.set_value(error.to_string(), window, cx)
                });
                return;
            }
        };
        let identity = Arc::clone(&run.identity);
        panel.completions.bind_debug_hover(&run.hover);
        panel.debug_run = Some(run);
        panel.debug_expression = Some(debug_expression::ExpressionInput::new(
            window, cx, Self::evaluate_draft_expression, Self::navigate_draft_expression_history,
        ));
        panel.trace_display = true;
        panel.output.update(cx, |output, cx| {
            output.set_value(text("xlsx.vba-debug-starting"), window, cx);
        });
        cx.spawn_in(window, async move |editor, cx| {
            loop {
                let message = match updates.try_recv() {
                    Ok(message) => Some(message),
                    Err(std::sync::mpsc::TryRecvError::Empty) => None,
                    Err(std::sync::mpsc::TryRecvError::Disconnected) => Some(
                        DebugMessage::Finished(Err(text("xlsx.vba-debug-ended").to_string())),
                    ),
                };
                let active = editor
                    .update_in(cx, |this, window, cx| {
                        let Some(panel) = this
                            .sheet_state_mut()
                            .and_then(|state| state.panels.vba.as_mut())
                        else {
                            return false;
                        };
                        let Some(run) = panel
                            .debug_run
                            .as_mut()
                            .filter(|run| Arc::ptr_eq(&run.identity, &identity))
                        else {
                            return false;
                        };
                        if !panel.open {
                            panel.execution_mark.clear(cx);
                            panel.debug_input.take();
                            panel.debug_message.take();
                            panel.debug_run.take();
                            return false;
                        }
                        let Some(message) = message else {
                            return true;
                        };
                        let output = match message {
                            DebugMessage::Paused {
                                range,
                                module,
                                procedure,
                                locals,
                                truncated,
                                rejected_line,
                                call_stack,
                                caller_locals,
                                watch,
                            } => {
                                run.remember_stop(module.as_deref(), range, &call_stack);
                                if let Some(expression) = &mut panel.debug_expression {
                                    expression.clear_result();
                                }
                                run.remember_watch_options(&watch, &locals);
                                run.hover.borrow_mut().remember(
                                    None, panel.source.read(cx).text(), range.start, &locals,
                                );
                                panel
                                    .execution_mark
                                    .set(vec![execution_decoration(range)], cx);
                                panel.source.update(cx, |editor, cx| {
                                    let position = editor.text().offset_to_position(range.start);
                                    editor.set_cursor_position(position, window, cx);
                                });
                                let output = watch.annotate(debugger::pause_output(
                                    range,
                                    module.as_deref(),
                                    &procedure,
                                    &locals,
                                    truncated,
                                    rejected_line,
                                    &call_stack,
                                ));
                                run.remember_frame_previews(caller_locals, &output);
                                output
                            }
                            DebugMessage::UserForm { response, .. } => {
                                let _ = response.send(crate::vba_inspector::live_form::ModalFormAction::Unavailable);
                                return true;
                            }
                            DebugMessage::InputBox { request, select_range, response } => {
                                panel.debug_input = Some(debug_input::Prompt::new(
                                    request,
                                    select_range,
                                    response,
                                    |editor, submit, window, cx| {
                                        editor.reply_to_draft_input(submit, window, cx);
                                    },
                                    window,
                                    cx,
                                ));
                                text("xlsx.vba-debug-input-waiting").to_string()
                            }
                            DebugMessage::Expression { source, result } => {
                                if run.paused
                                    && let Some(expression) = &mut panel.debug_expression
                                {
                                    expression.record_result(source, result);
                                    cx.notify();
                                }
                                return true;
                            }
                            DebugMessage::MessageBox { request, options, response } => {
                                panel.debug_message = Some(debug_input::MessagePrompt::new(
                                    request, options, response, window, cx,
                                ));
                                text("xlsx.vba-debug-message-waiting").to_string()
                            }
                            DebugMessage::FileDialog { request, response } => {
                                file_prompt::present(request, response, cx);
                                text("xlsx.vba-debug-file-dialog-waiting").to_string()
                            }
                            DebugMessage::ConditionRejected { source, error } => {
                                run.set_paused(true);
                                if let Some(expression) = &mut panel.debug_expression {
                                    expression.record_result(source, Err(error));
                                }
                                cx.notify();
                                return true;
                            }
                            DebugMessage::Finished(result) => {
                                panel.execution_mark.clear(cx);
                                panel.debug_input.take();
                                panel.debug_message.take();
                                panel.debug_expression.take();
                                panel.debug_run.take();
                                match result {
                                    Ok(output) if output.is_empty() => {
                                        text("xlsx.vba-debug-finished").to_string()
                                    }
                                    Ok(output) => output,
                                    Err(error) => error,
                                }
                            }
                        };
                        panel
                            .output
                            .update(cx, |field, cx| field.set_value(output, window, cx));
                        cx.notify();
                        panel.debug_run.is_some()
                    })
                    .unwrap_or(false);
                if !active {
                    return;
                }
                cx.background_executor()
                    .timer(std::time::Duration::from_millis(25))
                    .await;
            }
        })
        .detach();
        cx.notify();
    }

    fn navigate_draft_expression_history(
        &mut self,
        previous: bool,
        window: &mut Window,
        cx: &mut Context<Self>,
    ) -> bool {
        self.sheet_state_mut()
            .and_then(|state| state.panels.vba.as_mut())
            .and_then(|panel| panel.debug_expression.as_mut())
            .is_some_and(|expression| expression.navigate_history(previous, window, cx))
    }

    fn evaluate_draft_expression(&mut self, action: crate::vba_editor::debug_expression::ExpressionAction, cx: &mut Context<Self>) {
        if let Some(panel) = self.sheet_state_mut().and_then(|state| state.panels.vba.as_mut())
            && let (Some(run), Some(expression)) = (&mut panel.debug_run, &mut panel.debug_expression)
        {
            expression.submit(run, action, cx);
        }
    }

    fn reply_to_draft_input(&mut self, submit: bool, window: &mut Window, cx: &mut Context<Self>) {
        if self.draft_input_is_picking() {
            self.finish_sheet_range_pick(!submit, window, cx);
        }
        if let Some(panel) = self
            .sheet_state_mut()
            .and_then(|state| state.panels.vba.as_mut())
            && let Some(input) = panel.debug_input.take()
        {
            input.respond(submit, cx);
            panel
                .source
                .update(cx, |editor, cx| editor.focus(window, cx));
            cx.notify();
        }
    }

    fn draft_input_is_picking(&self) -> bool {
        self.sheet_state()
            .and_then(|state| state.panels.vba.as_ref())
            .and_then(|panel| panel.debug_input.as_ref())
            .is_some_and(|prompt| prompt.is_picking(self))
    }

    fn reply_to_draft_message(
        &mut self,
        result: ibis_vba::MessageBoxResult,
        window: &mut Window,
        cx: &mut Context<Self>,
    ) {
        if let Some(panel) = self.sheet_state_mut().and_then(|state| state.panels.vba.as_mut())
            && let Some(message) = panel.debug_message.take()
        {
            message.respond(result);
            panel.source.update(cx, |editor, cx| editor.focus(window, cx));
            cx.notify();
        }
    }

    fn control_vba_debugger(&mut self, action: DebugAction, cx: &mut Context<Self>) {
        if let Some(panel) = self
            .sheet_state_mut()
            .and_then(|state| state.panels.vba.as_mut())
            && let Some(run) = panel.debug_run.as_mut()
            && run.control(action)
        {
            panel.execution_mark.clear(cx);
            cx.notify();
        }
    }

    fn break_vba_draft_debugger(&self, cx: &mut Context<Self>) -> bool {
        let requested = self
            .sheet_state()
            .and_then(|state| state.panels.vba.as_ref())
            .and_then(|panel| panel.debug_run.as_ref())
            .is_some_and(debugger::DebugRun::request_break);
        if requested {
            cx.notify();
        }
        requested
    }

    fn set_vba_draft_next_statement(&mut self, cx: &mut Context<Self>) -> bool {
        let Some(panel) = self
            .sheet_state()
            .and_then(|state| state.panels.vba.as_ref())
        else {
            return false;
        };
        if !panel.debug_run.as_ref().is_some_and(|run| run.paused) {
            return false;
        }
        let action = set_next_at_caret(panel.source.read(cx));
        self.control_vba_debugger(action, cx);
        true
    }

    fn run_vba_draft_to_cursor(&mut self, window: &mut Window, cx: &mut Context<Self>) -> bool {
        if cfg!(target_family = "wasm") || self.is_read_only() {
            return false;
        }
        let Some(panel) = self
            .sheet_state_mut()
            .and_then(|state| state.panels.vba.as_mut())
            .filter(|panel| panel.open)
        else {
            return false;
        };
        let editor = panel.source.read(cx);
        let line = editor.cursor_position().line + 1;
        if breakpoint_decoration(editor.text(), line).is_none() {
            return false;
        }
        if let Some(run) = panel.debug_run.as_mut() {
            if !run.run_to_line(None, line) {
                return false;
            }
            panel.execution_mark.clear(cx);
            cx.notify();
        } else {
            select_sub_at_cursor(&panel.source, &panel.procedure, window, cx);
            self.start_vba_debugger(debugger::Launch::RunToLine(None, line), window, cx);
        }
        true
    }

    fn navigate_vba_draft_debugger(
        &mut self,
        navigation: debugger::Navigation,
        window: &mut Window,
        cx: &mut Context<Self>,
    ) {
        let Some(panel) = self
            .sheet_state()
            .and_then(|state| state.panels.vba.as_ref())
        else {
            return;
        };
        let Some(run) = panel.debug_run.as_ref() else {
            return;
        };
        let Some((_, range)) = run.location(navigation) else { return };
        if let Some(output) = run.frame_preview(navigation) {
            panel.output.update(cx, |field, cx| field.set_value(output, window, cx));
        }
        panel.source.update(cx, |editor, cx| {
            let position = editor.text().offset_to_position(range.start);
            editor.set_cursor_position(position, window, cx);
            editor.focus(window, cx);
        });
    }

    fn jump_to_vba_draft_definition(&mut self, window: &mut Window, cx: &mut Context<Self>) {
        let Some(panel) = self
            .sheet_state_mut()
            .and_then(|state| state.panels.vba.as_mut())
        else {
            return;
        };
        if let Some((None, position)) = panel
            .completions
            .definition_destination(panel.source.read(cx))
        {
            let origin = panel.source.read(cx).cursor_position();
            if origin != position {
                panel.source_history.record(0, origin);
            }
            panel.source.update(cx, |editor, cx| {
                editor.set_cursor_position(position, window, cx);
                editor.focus(window, cx);
            });
        } else {
            let details = panel.completions.reference_definition_at(panel.source.read(cx));
            panel.output.update(cx, |field, cx| {
                if let Some(details) = details {
                    field.set_value(details, window, cx);
                    field.focus(window, cx);
                } else {
                    field.set_value(text("xlsx.vba-definition-not-found"), window, cx);
                }
            });
        }
    }

    fn return_to_vba_draft_definition_origin(&mut self, window: &mut Window, cx: &mut Context<Self>) {
        let Some(panel) = self.sheet_state_mut().and_then(|state| state.panels.vba.as_mut()) else {
            return;
        };
        let Some((_, position)) = panel.source_history.previous(0, panel.source.read(cx).cursor_position()) else {
            return;
        };
        panel.source.update(cx, |editor, cx| {
            editor.set_cursor_position(position, window, cx);
            editor.focus(window, cx);
        });
    }

    fn vba_draft_debug_shortcut(
        &mut self,
        key: &Keystroke,
        window: &mut Window,
        cx: &mut Context<Self>,
    ) -> bool {
        use debugger::Shortcut;

        let Some(shortcut) = debugger::shortcut(key) else {
            return false;
        };
        if cfg!(target_family = "wasm") || self.is_read_only() {
            return false;
        }
        let Some(panel) = self
            .sheet_state_mut()
            .and_then(|state| state.panels.vba.as_mut())
            .filter(|panel| panel.open)
        else {
            return false;
        };
        match shortcut {
            Shortcut::Break => self.break_vba_draft_debugger(cx),
            Shortcut::SetNext => self.set_vba_draft_next_statement(cx),
            Shortcut::ToggleBreakpoint | Shortcut::ClearBreakpoints => {
                self.edit_vba_draft_breakpoints(shortcut == Shortcut::ClearBreakpoints, window, cx);
                true
            }
            Shortcut::RunToCursor => self.run_vba_draft_to_cursor(window, cx),
            Shortcut::Run if panel.debug_run.is_none() => {
                select_sub_at_cursor(&panel.source, &panel.procedure, window, cx);
                panel.refresh_breakpoints(cx);
                let has_breakpoints = panel
                    .breakpoints
                    .lock()
                    .is_ok_and(|modules| modules.values().any(|lines| !lines.is_empty()));
                if has_breakpoints {
                    self.start_vba_debugger(debugger::Launch::Continue, window, cx);
                } else {
                    self.run_vba_draft(false, window, cx);
                }
                true
            }
            Shortcut::StepInto | Shortcut::StepOver if panel.debug_run.is_none() => {
                select_sub_at_cursor(&panel.source, &panel.procedure, window, cx);
                self.start_vba_debugger(debugger::Launch::Step, window, cx);
                true
            }
            Shortcut::Run | Shortcut::StepInto | Shortcut::StepOver | Shortcut::StepOut => {
                let action = match shortcut {
                    Shortcut::Run => DebugAction::Continue,
                    Shortcut::StepInto => DebugAction::StepInto,
                    Shortcut::StepOver => DebugAction::StepOver,
                    Shortcut::StepOut => DebugAction::StepOut,
                    _ => unreachable!(),
                };
                self.control_vba_debugger(action, cx);
                true
            }
        }
    }

    fn edit_vba_draft_breakpoints(
        &mut self,
        clear: bool,
        window: &mut Window,
        cx: &mut Context<Self>,
    ) {
        let Some(panel) = self
            .sheet_state_mut()
            .and_then(|state| state.panels.vba.as_mut())
        else {
            return;
        };
        let line = panel.source.read(cx).cursor_position().line + 1;
        panel.refresh_breakpoints(cx);
        if !clear && breakpoint_decoration(panel.source.read(cx).text(), line).is_none() {
            return;
        }
        let Ok(mut modules) = panel.breakpoints.lock() else {
            return;
        };
        let breakpoints = modules.entry(String::new()).or_default();
        if clear {
            breakpoints.clear();
        } else if !breakpoints.remove(&line) {
            breakpoints.insert(line);
        }
        let breakpoints = breakpoints.clone();
        drop(modules);
        panel.show_breakpoints(&breakpoints, cx);
        let list = breakpoints
            .iter()
            .map(u32::to_string)
            .collect::<Vec<_>>()
            .join(", ");
        let message = crate::shell::i18n::format("xlsx.vba-debug-breakpoints", &[("lines", &list)])
            .to_string();
        panel
            .output
            .update(cx, |output, cx| output.set_value(message, window, cx));
    }

    fn run_vba_draft(&mut self, tracing: bool, window: &mut Window, cx: &mut Context<Self>) {
        let read_only = self.is_read_only();
        let selection = self.vba_current_selection();
        let history = self.wb().panels.vba_previous_selections.clone();
        let find_options = self.wb().panels.find_options.clone();
        let status_bar = self.wb().panels.vba_status_bar.clone();
        let save_requests = self.wb().panels.vba_save_requests.clone();
        let mut completed = false;
        let Some(panel) = self
            .sheet_state_mut()
            .and_then(|state| state.panels.vba.as_mut())
        else {
            return;
        };
        if !panel.open || panel.debug_run.is_some() {
            return;
        }
        let output = panel.output.clone();
        panel.trace_display = tracing;
        let mut trace_text = String::new();
        let mut message = if read_only {
            text("xlsx.vba-read-only").to_string()
        } else {
            let source = panel.source.read(cx).value();
            let procedure = panel.procedure.read(cx).value();
            let loaded = panel.loaded.take().filter(|(prior, _)| *prior == source);
            let project = match loaded {
                Some((_, project)) => Ok(project),
                None => WorkbookMacro::load(&source),
            };
            let result = project.and_then(|mut project| {
                let chart_source = self.source.clone().or_else(|| {
                    ibis_formats::blank_file(ibis_formats::Kind::Workbook)
                        .and_then(ibis_formats::open)
                        .ok()
                        .map(|opened| Arc::new(opened.source))
                });
                project.set_workbook_source(chart_source.clone());
                project.set_tracing(tracing);
                project.set_selection(selection);
                project.share_selection_history(history);
                project.share_search_options(find_options);
                project.share_status_bar(status_bar);
                save_requests.begin();
                project.share_save_requests(save_requests);
                let active_slide = self.current_slide;
                let result = project.invoke(
                    &mut self.document,
                    active_slide,
                    procedure.trim(),
                    &[],
                );
                if result.is_ok() {
                    if self.source.is_none() && project.created_chart() {
                        self.source = chart_source;
                    }
                    self.apply_vba_selection(project.selection());
                }
                if let Some(trace) = project.execution_trace() {
                    trace_text = format_execution_trace(trace);
                }
                if let Some(panel) = self
                    .sheet_state_mut()
                    .and_then(|state| state.panels.vba.as_mut())
                {
                    panel.loaded = Some((source, project));
                }
                result
            });
            match result {
                Ok(result) => {
                    completed = true;
                    self.sync_shape_formulas(cx);
                    self.sync_peers(cx);
                    if result.immediate_output.is_empty() {
                        text("xlsx.vba-ran").to_string()
                    } else {
                        result.immediate_output.join("\n")
                    }
                }
                Err(error) => error.to_string(),
            }
        };
        self.finish_vba_save_requests(completed, window, cx);
        if !trace_text.is_empty() {
            message.push_str("\n\n");
            message.push_str(&trace_text);
        }
        output.update(cx, |output, cx| output.set_value(message, window, cx));
        cx.notify();
    }

    pub(crate) fn vba_editor_panel(&mut self, cx: &mut Context<Self>) -> Option<SidebarPanel> {
        let panel = self.sheet_state()?.panels.vba.as_ref()?;
        if !panel.open {
            return None;
        }
        let read_only = self.is_read_only();
        let docked = panel.docked;
        let source = panel.source.clone();
        let completions = panel.completions.clone();
        let debugging = panel.debug_run.is_some();
        let paused = panel.debug_run.as_ref().is_some_and(|run| run.paused);
        let call_stack: Vec<_> = panel
            .debug_run
            .iter()
            .flat_map(DebugRun::stack_menu)
            .collect();
        let watch_button = panel.debug_run.as_ref().and_then(|run| {
            debugger::watch_button(
                run,
                "vba-draft-watch",
                |editor, name, cx| {
                    if let Some(run) = editor
                        .sheet_state_mut()
                        .and_then(|state| state.panels.vba.as_mut())
                        .and_then(|panel| panel.debug_run.as_mut())
                        && run.set_watch(name)
                    {
                        cx.notify();
                    }
                },
                cx,
            )
        });
        let body = v_flex()
            .w_full()
            .min_w_0()
            .gap_2()
            .px_4()
            .py_2()
            .child(div().text_sm().child(text("xlsx.vba-draft")))
            .children(
                panel.debug_expression.as_ref()
                    .filter(|_| panel.debug_run.as_ref().is_some_and(|run| run.paused))
                    .map(|expression| expression.render(cx, Self::evaluate_draft_expression)),
            )
            .children(panel.debug_input.as_ref().map(|prompt| {
                prompt.render(
                    |editor, submit, window, cx| {
                        editor.reply_to_draft_input(submit, window, cx);
                    },
                    cx,
                )
            }))
            .children(panel.debug_message.as_ref().map(|prompt| {
                prompt.render(|editor, result, window, cx| {
                    editor.reply_to_draft_message(result, window, cx);
                }, cx)
            }))
            .child(
                div()
                    .flex()
                    .items_center()
                    .flex_wrap()
                    .gap_2()
                    .child(
                        action_button("vba-draft-complete")
                            .label(text("xlsx.vba-show-completions"))
                            .disabled(read_only)
                            .on_click(cx.listener({
                                let source = source.clone();
                                move |this, _, window, cx| {
                                    completions.set_workbook_schema(this.presentation(), this.current_slide);
                                    source.update(cx, |editor, cx| {
                                        completions.present(editor, window, cx)
                                    })
                                }
                            })),
                    )
                    .child(
                        action_button("vba-draft-breakpoint")
                            .label(text("xlsx.vba-debug-toggle-breakpoint"))
                            .disabled(cfg!(target_family = "wasm") || read_only)
                            .on_click(cx.listener(|this, _, window, cx| {
                                this.edit_vba_draft_breakpoints(false, window, cx)
                            })),
                    )
                    .child(
                        action_button("vba-draft-breakpoint-list")
                            .label(text("xlsx.vba-go-to-breakpoint"))
                            .dropdown_menu({
                                let owner = cx.entity().downgrade();
                                let source = source.clone();
                                let marks = panel.breakpoint_marks.clone();
                                move |menu, window, cx| {
                                    let editor = source.read(cx);
                                    let text = editor.text();
                                    let mut items: Vec<_> =
                                        breakpoint_lines(text, marks.get_ranges(cx))
                                            .into_iter()
                                            .map(|line| {
                                                let preview: String = text
                                                    .slice_line((line - 1) as usize)
                                                    .chars()
                                                    .skip_while(|ch| ch.is_whitespace())
                                                    .take(70)
                                                    .collect();
                                                let source = source.clone();
                                                MenuItem::new(
                                                    "vba-breakpoint-location",
                                                    format!("{line}  {preview}"),
                                                )
                                                .on(move |_, window, cx| {
                                                    source.update(cx, |editor, cx| {
                                                        let Some(mark) = breakpoint_decoration(
                                                            editor.text(),
                                                            line,
                                                        ) else {
                                                            return;
                                                        };
                                                        let position = editor
                                                            .text()
                                                            .offset_to_position(mark.range.start);
                                                        editor.set_cursor_position(
                                                            position, window, cx,
                                                        );
                                                        editor.focus(window, cx);
                                                    });
                                                })
                                                .into()
                                            })
                                            .collect();
                                    if items.is_empty() {
                                        items.push(MenuItem::tr("xlsx.vba-no-breakpoints").into());
                                    }
                                    fill_menu(menu.min_w(px(180.)), &items, &owner, window, cx)
                                }
                            }),
                    )
                    .child(
                        action_button("vba-draft-search")
                            .label(text("xlsx.vba-find-code"))
                            .on_click({
                                let source = source.clone();
                                move |_, window, cx| {
                                    source.update(cx, |editor, cx| {
                                        editor.focus(window, cx);
                                        editor.open_search(false, cx);
                                    })
                                }
                            }),
                    )
                    .child(
                        action_button("vba-draft-procedure-outline")
                            .label(text("xlsx.vba-go-to-procedure"))
                            .dropdown_menu({
                                let owner = cx.entity().downgrade();
                                move |menu, window, cx| {
                                    let items = procedure_outline_entries(&source, cx);
                                    fill_menu(menu.min_w(px(180.)), &items, &owner, window, cx)
                                }
                            }),
                    )
                    .child(
                        action_button("vba-draft-definition")
                            .label(text("xlsx.vba-go-to-definition"))
                            .on_click(cx.listener(|this, _, window, cx| {
                                this.jump_to_vba_draft_definition(window, cx);
                            })),
                    )
                    .child(
                        action_button("vba-draft-placement")
                            .label(text(if docked {
                                "xlsx.vba-float"
                            } else {
                                "xlsx.vba-dock-right"
                            }))
                            .on_click(cx.listener(|this, _, _, cx| {
                                if let Some(panel) = this
                                    .sheet_state_mut()
                                    .and_then(|state| state.panels.vba.as_mut())
                                {
                                    panel.docked = !panel.docked;
                                    crate::shell::settings::set(
                                        DRAFT_PLACEMENT,
                                        if panel.docked { "docked" } else { "floating" },
                                    );
                                    cx.notify();
                                }
                            })),
                    )
                    .when(!call_stack.is_empty(), |row| {
                        row.child(
                            action_button("vba-draft-call-stack")
                                .label(text("xlsx.vba-debug-call-stack"))
                                .dropdown_menu({
                                    let owner = cx.entity().downgrade();
                                    move |menu, window, cx| {
                                        let items: Vec<_> = call_stack
                                            .iter()
                                            .map(|(label, navigation)| {
                                                let navigation = *navigation;
                                                MenuItem::new("vba-stack-location", label.clone())
                                                    .on(move |this, window, cx| {
                                                        this.navigate_vba_draft_debugger(
                                                            navigation, window, cx,
                                                        );
                                                    })
                                                    .into()
                                            })
                                            .collect();
                                        fill_menu(menu.min_w(px(180.)), &items, &owner, window, cx)
                                    }
                                }),
                        )
                    })
                    .children(watch_button),
            )
            .child(div().text_sm().child(text("xlsx.vba-procedure")))
            .child(text_field(&panel.procedure).full_width())
            .child(workspace_panes(
                "vba-draft-editor-output",
                260.,
                if panel.trace_display { 180. } else { 94. },
                div()
                    .size_full()
                    .capture_key_down(cx.listener(|this, event: &KeyDownEvent, window, cx| {
                        let handled = if is_vba_workspace_key(&event.keystroke) {
                            this.focus_handle.focus(window, cx);
                            true
                        } else if comments::shortcut(&event.keystroke) {
                            if !this.is_read_only()
                                && let Some(panel) = this.sheet_state().and_then(|state| state.panels.vba.as_ref())
                                && panel.debug_run.is_none()
                            {
                                comments::apply(&panel.source, window, cx);
                            }
                            true
                        } else if is_vba_definition_key(&event.keystroke) {
                            this.jump_to_vba_draft_definition(window, cx);
                            true
                        } else if is_vba_definition_back_key(&event.keystroke) {
                            this.return_to_vba_draft_definition_origin(window, cx);
                            true
                        } else if let Some(forward) = vba_procedure_direction(&event.keystroke) {
                            if let Some(panel) = this.sheet_state().and_then(|state| state.panels.vba.as_ref()) {
                                navigate_vba_procedures(&panel.source, forward, window, cx);
                            }
                            true
                        } else if is_vba_format_key(&event.keystroke) {
                            this.format_vba_draft(window, cx);
                            true
                        } else if is_vba_wrap_key(&event.keystroke) {
                            this.toggle_vba_draft_wrap(window, cx);
                            true
                        } else if is_vba_immediate_key(&event.keystroke) {
                            this.focus_vba_draft_output(window, cx);
                            true
                        } else {
                            this.vba_draft_debug_shortcut(&event.keystroke, window, cx)
                        };
                        if handled {
                            window.prevent_default();
                            cx.stop_propagation();
                        }
                    }))
                    .child(
                        Editor::new(&panel.source)
                            .aria_label(text("xlsx.vba-source"))
                            .readonly(read_only || debugging)
                            .h(relative(1.)),
                    ),
                v_flex()
                    .size_full()
                    .child(div().text_sm().child(text("xlsx.vba-output")))
                    .child(div().flex_1().min_h_0().child(
                        Textarea::new(&panel.output)
                            .aria_label(text("xlsx.vba-output"))
                            .readonly(true)
                            .h(relative(1.)),
                    )),
            ));
        let actions = if debugging {
            let mut actions = action_bar();
            actions = actions.action(
                ActionDefinition::new("vba-debug-break", "", ActionButtonKind::Normal)
                    .label(text("xlsx.vba-debug-break"))
                    .no_submit()
                    .disabled(!panel.debug_run.as_ref().is_some_and(debugger::DebugRun::can_break))
                    .on_click(cx.listener(|this, _, _, cx| {
                        this.break_vba_draft_debugger(cx);
                    })),
            );
            for (id, label, action) in debugger::ACTIONS {
                actions =
                    actions.action(
                        ActionDefinition::new(id, "", ActionButtonKind::Normal)
                            .label(text(label))
                            .no_submit()
                            .disabled(!paused && action != DebugAction::Stop)
                            .on_click(cx.listener(move |this, _, window, cx| {
                                if action == DebugAction::Stop && this.draft_input_is_picking() {
                                    this.finish_sheet_range_pick(true, window, cx);
                                }
                                this.control_vba_debugger(action, cx)
                            })),
                    );
            }
            for (id, label, navigation) in debugger::NAVIGATION {
                actions = actions.action(
                    ActionDefinition::new(id, "", ActionButtonKind::Normal)
                        .label(text(label))
                        .no_submit()
                        .disabled(
                            panel
                                .debug_run
                                .as_ref()
                                .and_then(|run| run.location(navigation))
                                .is_none(),
                        )
                        .on_click(cx.listener(move |this, _, window, cx| {
                            this.navigate_vba_draft_debugger(navigation, window, cx);
                        })),
                );
            }
            actions
                .action(
                    ActionDefinition::new("vba-debug-run-to-cursor", "", ActionButtonKind::Normal)
                        .label(text("xlsx.vba-debug-run-to-cursor"))
                        .no_submit()
                        .disabled(!paused)
                        .on_click(cx.listener(|this, _, window, cx| {
                            this.run_vba_draft_to_cursor(window, cx);
                        })),
                )
                .action(
                    ActionDefinition::new("vba-debug-set-next", "", ActionButtonKind::Normal)
                        .label(text("xlsx.vba-debug-set-next"))
                        .no_submit()
                        .disabled(!paused)
                        .on_click(cx.listener(|this, _, _, cx| {
                            this.set_vba_draft_next_statement(cx);
                        })),
                )
        } else {
            action_bar()
                .action(
                    ActionDefinition::new("vba-debug-start", "", ActionButtonKind::Normal)
                        .label(text("xlsx.vba-debug-copy"))
                        .no_submit()
                        .disabled(cfg!(target_family = "wasm") || read_only)
                        .on_click(cx.listener(|this, _, window, cx| {
                            this.start_vba_debugger(debugger::Launch::Step, window, cx)
                        })),
                )
                .action(
                    ActionDefinition::new("vba-run", "", ActionButtonKind::Primary)
                        .label(text("_xlsx.run"))
                        .no_submit()
                        .disabled(read_only)
                        .on_click(
                            cx.listener(|this, _, window, cx| {
                                this.run_vba_draft(false, window, cx)
                            }),
                        ),
                )
                .action(
                    ActionDefinition::new("vba-draft-trace", "", ActionButtonKind::Normal)
                        .label(text("xlsx.vba-trace"))
                        .no_submit()
                        .disabled(read_only)
                        .on_click(
                            cx.listener(|this, _, window, cx| this.run_vba_draft(true, window, cx)),
                        ),
                )
                .action(
                    ActionDefinition::new("vba-draft-format", "", ActionButtonKind::Normal)
                        .label(text("xlsx.vba-format-code"))
                        .no_submit()
                        .disabled(read_only)
                        .on_click(
                            cx.listener(|this, _, window, cx| this.format_vba_draft(window, cx)),
                        ),
                )
                .action(
                    ActionDefinition::new("vba-draft-wrap", "", ActionButtonKind::Normal)
                        .label(source_wrap_label(panel.wrap_lines))
                        .no_submit()
                        .on_click(
                            cx.listener(|this, _, window, cx| this.toggle_vba_draft_wrap(window, cx)),
                        ),
                )
                .action(
                    ActionDefinition::new("vba-draft-check", "", ActionButtonKind::Normal)
                        .label(text("xlsx.vba-project-check"))
                        .no_submit()
                        .on_click(
                            cx.listener(|this, _, window, cx| this.check_vba_draft(window, cx)),
                        ),
                )
                .action(
                    ActionDefinition::new("vba-draft-save", "", ActionButtonKind::Normal)
                        .label(text("xlsx.vba-save-project-copy"))
                        .no_submit()
                        .disabled(read_only || self.source.is_none())
                        .on_click(cx.listener(|this, _, window, cx| {
                            this.save_vba_draft(false, window, cx)
                        })),
                )
                .action(
                    ActionDefinition::new("vba-draft-save-add-in", "", ActionButtonKind::Normal)
                        .label(text("xlsx.vba-save-add-in-copy"))
                        .no_submit()
                        .disabled(read_only || self.source.is_none())
                        .on_click(cx.listener(|this, _, window, cx| {
                            this.save_vba_draft(true, window, cx);
                        })),
                )
        };
        let actions = actions.action(
            ActionDefinition::new("vba-close", "", ActionButtonKind::Normal)
                .label(text("_shell.close"))
                .no_submit()
                .on_click(cx.listener(|this, _, window, cx| {
                    if let Some(panel) = this
                        .sheet_state_mut()
                        .and_then(|state| state.panels.vba.as_mut())
                    {
                        panel.open = false;
                        panel.execution_mark.clear(cx);
                        panel.debug_run.take();
                        panel.debug_message.take();
                    }
                    this.close_dialog(window, cx);
                })),
        );
        let panel =
            SidebarPanel::with_footer(text("xlsx.vba-title"), body.into_any_element(), actions);
        Some(if docked {
            panel
        } else {
            panel
                .modeless_named("vba_editor")
                .submit_type(crate::shell::dialog::SubmitType::None)
        })
    }
}

#[cfg(test)]
mod tests {
    use super::{
        WorkbookMacro, breakpoint_decoration, breakpoint_lines, draft_diagnostic,
        is_vba_definition_key, is_vba_workspace_key,
    };
    use gpui_kit::component::input::{Rope, RopeExt as _};

    #[test]
    fn workbook_save_and_save_as_from_a_draft_macro_use_the_editor_save() {
        use super::VbaEditorExtPrivate as _;
        use crate::ext::*;
        use crate::shell::{app_hooks, editor::BaseEditor, format::{Driver, FormatDriver}};
        use gpui_kit::{AppContext as _, HeadlessAppContext, NoopTextSystem, px, size};
        use ibis_doc_model::CellValue;
        use ibis_formats::Kind;

        static WORKBOOK: Driver<crate::Workbook> = Driver::new();
        static DRIVERS: [(Kind, &dyn FormatDriver); 1] = [(Kind::Workbook, &WORKBOOK)];
        app_hooks::register(app_hooks::AppHooks {
            app_init: gpui_kit::component::init,
            drivers: &DRIVERS,
        });
        let folder = tempfile::tempdir().unwrap();
        let book = folder.path().join("Book.xlsx");
        std::fs::write(&book, ibis_formats::blank_file(Kind::Workbook).unwrap()).unwrap();
        let cell = |path: &std::path::Path| {
            let loaded = crate::shell::read_file::read_file(path).unwrap();
            let slide = &loaded.presentation.slides[0];
            ibis_doc_model::sheet_calc::sheet_of_slide(slide)
                .and_then(|sheet| sheet.cell(0, 0).map(|cell| cell.value.clone()))
        };
        let mut app = HeadlessAppContext::new(std::sync::Arc::new(NoopTextSystem));
        app.update(gpui_kit::component::init);
        let opened = crate::shell::read_file::read_file(&book).unwrap();
        let home = app.open_window(size(px(900.), px(600.)), |window, cx| {
            cx.new(|cx| {
                let mut editor = BaseEditor::new(opened.presentation, window, cx);
                editor.source = Some(opened.source);
                editor.set_file_path(Some(book.clone()));
                editor
            })
        }).unwrap();
        app.update(|cx| {
            home.update(cx, |editor, window, cx| {
                editor.open_vba_editor(window, cx);
                let source = editor.wb().panels.vba.as_ref().unwrap().source.clone();
                source.update(cx, |source, cx| {
                    source.set_value("Sub Main()\nRange(\"A1\").Value = 42\nThisWorkbook.Save\nEnd Sub", window, cx);
                });
                editor.run_vba_draft(false, window, cx);
                assert!(!editor.is_dirty());
                source.update(cx, |source, cx| {
                    source.set_value(
                        "Sub Main()\nRange(\"A1\").Value = 7\nThisWorkbook.SaveAs \"Report.xlsx\"\nEnd Sub",
                        window,
                        cx,
                    );
                });
                editor.run_vba_draft(false, window, cx);
                assert!(!editor.is_dirty());
                assert_eq!(editor.path.as_deref(), Some(folder.path().join("Report.xlsx").as_path()));
                // Save from a failing macro is not carried out.
                source.update(cx, |source, cx| {
                    source.set_value("Sub Main()\nRange(\"A1\").Value = 9\nThisWorkbook.Save\nErr.Raise 5\nEnd Sub", window, cx);
                });
                editor.run_vba_draft(false, window, cx);
            }).unwrap();
        });
        assert_eq!(cell(&book), Some(CellValue::Number(42.0)));
        assert_eq!(cell(&folder.path().join("Report.xlsx")), Some(CellValue::Number(7.0)));
    }

    #[test]
    fn vba_status_bar_displays_literal_draft_macro_text_and_preserves_editor_hints() {
        use super::VbaEditorExtPrivate as _;
        use crate::ext::*;
        use crate::shell::{app_hooks, editor::BaseEditor, format::{Driver, FormatDriver}};
        use gpui_kit::{AppContext as _, HeadlessAppContext, NoopTextSystem, px, size};
        use ibis_formats::Kind;

        static WORKBOOK: Driver<crate::Workbook> = Driver::new();
        static DRIVERS: [(Kind, &dyn FormatDriver); 1] = [(Kind::Workbook, &WORKBOOK)];
        app_hooks::register(app_hooks::AppHooks {
            app_init: gpui_kit::component::init,
            drivers: &DRIVERS,
        });
        let mut app = HeadlessAppContext::new(std::sync::Arc::new(NoopTextSystem));
        app.update(gpui_kit::component::init);
        let home = app.open_window(size(px(900.), px(600.)), |window, cx| {
            cx.new(|cx| BaseEditor::new(ibis_formats::blank(Kind::Workbook), window, cx))
        }).unwrap();
        app.update(|cx| {
            home.update(cx, |editor, window, cx| {
                editor.open_vba_editor(window, cx);
                let baseline = editor.status_texts();
                let literal = "xlsx.status.mode-edit";
                assert_ne!(super::text(literal).as_ref(), literal);
                let source = editor.wb().panels.vba.as_ref().unwrap().source.clone();
                source.update(cx, |source, cx| {
                    source.set_value("Sub Main()\nApplication.StatusBar = \"xlsx.status.mode-edit\"\nEnd Sub", window, cx);
                });
                editor.run_vba_draft(false, window, cx);
                let status = editor.status_texts();
                assert_eq!(status.last().unwrap().as_ref(), literal);
                assert_eq!(status[..status.len() - 1], baseline[..baseline.len() - 1]);

                editor.status = Some("status.hint.shape".into());
                assert_eq!(editor.status_texts().last().unwrap(), &super::text("status.hint.shape"));
                editor.status = None;
                assert_eq!(editor.status_texts().last().unwrap().as_ref(), literal);

                source.update(cx, |source, cx| {
                    source.set_value("Sub Main()\nApplication.StatusBar = False\nEnd Sub", window, cx);
                });
                editor.run_vba_draft(false, window, cx);
                assert_eq!(editor.status_texts(), baseline);
            }).unwrap();
        });
    }

    #[test]
    fn vba_workspace_restores_sizes_and_clamps_stale_or_invalid_values() {
        for (saved, expected) in [
            (Some("249.5"), 249.5),
            (Some("0"), 120.),
            (Some("432.5"), 290.),
            (Some("NaN"), 260.),
            (Some("inf"), 260.),
            (Some("invalid"), 260.),
            (None, 260.),
        ] {
            assert_eq!(super::pane_size(saved, 260., 120., 290.), expected);
        }
    }

    #[test]
    fn vba_breakpoint_marker_uses_utf8_bytes_and_ignores_blank_or_absent_lines() {
        let text = Rope::from("Sub 実行()\n    Debug.Print \"東京\"\n   \nEnd Sub");
        let mark = breakpoint_decoration(&text, 2).unwrap();
        assert_eq!(
            &text.to_string()[mark.range.clone()],
            "    Debug.Print \"東京\""
        );
        assert_eq!(text.offset_to_position(mark.range.start).line + 1, 2);
        assert!(breakpoint_decoration(&text, 0).is_none());
        assert!(breakpoint_decoration(&text, 3).is_none());
        assert!(breakpoint_decoration(&text, 5).is_none());
        let blank = text.line_start_offset(2)..text.line_end_offset(2);
        let end = breakpoint_decoration(&text, 4).unwrap().range;
        let deleted = text.len()..text.len();
        let lines = breakpoint_lines(&text, [end, blank, mark.range.clone(), mark.range, deleted]);
        assert_eq!(lines.into_iter().collect::<Vec<_>>(), [2, 4]);
    }

    #[test]
    fn vba_debug_targets_ignore_comment_lines_but_keep_statements_with_comments() {
        let text =
            Rope::from("  ' 備考\r\n rEM  comment\r\n Rem: comment\r\n Remember = 1 ' useful\r\n");
        for line in 1..=3 {
            assert!(breakpoint_decoration(&text, line).is_none());
        }
        assert!(breakpoint_decoration(&text, 4).is_some());
    }

    #[test]
    fn vba_debug_targets_skip_declarations_and_labels_but_keep_executable_segments() {
        let text = Rope::from(concat!(
            "Option Explicit\n",
            "Private Declare PtrSafe Sub Test Lib \"fixture\" ()\n",
            "Private Static Sub Run()\n",
            "Dim count As Long: Const Minimum = 1\n",
            "sourceOnly: ' skipped\n",
            "120 Rem skip numbered comment: Debug.Print 1\n",
            "#If Win64 Then\n",
            "Dim i As Long: Debug.Print \"colon: in a string\"\n",
            "130 Debug.Print 1\n",
            "nextStatement: ReDim data(1)\n",
            "Debug.Print OptionValue\n",
            "End Sub",
        ));
        for line in 1..=7 {
            assert!(breakpoint_decoration(&text, line).is_none(), "line {line}");
        }
        for line in 8..=12 {
            assert!(breakpoint_decoration(&text, line).is_some(), "line {line}");
        }
        let formerly_executable = text.line_start_offset(3)..text.line_end_offset(3);
        let executable = text.line_start_offset(7)..text.line_end_offset(7);
        assert_eq!(
            breakpoint_lines(&text, [formerly_executable, executable])
                .into_iter()
                .collect::<Vec<_>>(),
            [8],
        );
    }

    #[test]
    fn vba_draft_diagnostic_uses_editor_columns_after_multibyte_text() {
        let source = "Sub Main()\n    Debug.Print \"東京\" : End If\nEnd Sub";
        let error = WorkbookMacro::load(source).err().expect("invalid draft");
        let rope = Rope::from(source);
        let diagnostic = draft_diagnostic(&rope, &error).expect("located error");
        assert_eq!(
            diagnostic.severity,
            Some(lsp_types::DiagnosticSeverity::ERROR)
        );
        assert_eq!(diagnostic.range.start.line, 1);
        let start = rope.position_to_offset(&diagnostic.range.start);
        let end = rope.position_to_offset(&diagnostic.range.end);
        assert!(start >= source.find("End If").unwrap());
        assert!(end <= source.find("\nEnd Sub").unwrap());
        assert!(!diagnostic.message.is_empty());
    }

    #[test]
    fn vba_workspace_shortcut_leaves_other_function_keys_available() {
        for (key, expected) in [
            ("alt-f11", true),
            ("alt-f8", false),
            ("f11", false),
            ("alt-shift-f11", false),
            ("ctrl-alt-f11", false),
        ] {
            let stroke = gpui_kit::Keystroke::parse(key).unwrap();
            assert_eq!(is_vba_workspace_key(&stroke), expected, "{key}");
        }
    }

    #[test]
    fn vba_immediate_shortcut_preserves_find_next_and_other_key_combinations() {
        for (key, expected) in [
            ("ctrl-g", true),
            ("cmd-g", false),
            ("alt-g", false),
            ("ctrl-alt-g", false),
            ("ctrl-shift-g", false),
            ("g", false),
        ] {
            let stroke = gpui_kit::Keystroke::parse(key).unwrap();
            assert_eq!(super::is_vba_immediate_key(&stroke), expected, "{key}");
        }
    }

    #[test]
    fn vba_wrap_shortcut_does_not_replace_undo_or_redo() {
        for (key, expected) in [
            ("alt-z", true),
            ("ctrl-z", false),
            ("cmd-z", false),
            ("ctrl-shift-z", false),
            ("alt-shift-z", false),
            ("z", false),
        ] {
            let stroke = gpui_kit::Keystroke::parse(key).unwrap();
            assert_eq!(super::is_vba_wrap_key(&stroke), expected, "{key}");
        }
    }

    #[test]
    fn vba_format_shortcut_preserves_other_key_combinations() {
        for (key, expected) in [
            ("alt-shift-f", true),
            ("alt-f", false),
            ("shift-f", false),
            ("ctrl-alt-shift-f", false),
            ("ctrl-shift-f", false),
            ("alt-shift-f5", false),
        ] {
            let stroke = gpui_kit::Keystroke::parse(key).unwrap();
            assert_eq!(super::is_vba_format_key(&stroke), expected, "{key}");
        }
    }

    #[test]
    fn vba_definition_shortcut_supports_modern_and_vbe_keys() {
        for (key, expected) in [
            ("f12", true),
            ("shift-f12", false),
            ("alt-f12", false),
            ("ctrl-f12", false),
            ("shift-f2", true),
            ("f2", false),
            ("ctrl-shift-f2", false),
            ("f11", false),
        ] {
            let stroke = gpui_kit::Keystroke::parse(key).unwrap();
            assert_eq!(is_vba_definition_key(&stroke), expected, "{key}");
        }
    }

    #[test]
    fn vba_definition_history_keeps_eight_distinct_recent_lines_across_modules() {
        let mut history = super::SourceHistory::default();
        let at = lsp_types::Position::new;
        for line in 1..=8 {
            history.record(0, at(line, 0));
        }
        history.record(0, at(8, 9));
        history.record(1, at(8, 1));
        assert_eq!(history.previous(1, at(20, 2)), Some((1, at(8, 1))));
        assert_eq!(history.previous(1, at(8, 1)), Some((0, at(8, 9))));
        for line in (2..=7).rev() {
            assert_eq!(history.previous(0, at(line + 1, 0)), Some((0, at(line, 0))));
        }
        assert_eq!(history.previous(0, at(2, 0)), None);
    }

    #[test]
    fn vba_definition_return_uses_the_distinct_vbe_modifier_combination() {
        for (key, expected) in [("ctrl-shift-f2", true), ("shift-f2", false), ("ctrl-f2", false), ("alt-ctrl-shift-f2", false)] {
            let stroke = gpui_kit::Keystroke::parse(key).unwrap();
            assert_eq!(super::is_vba_definition_back_key(&stroke), expected);
        }
    }

    #[test]
    fn vba_procedure_navigation_uses_adjacent_declarations_and_preserves_modified_keys() {
        let code = "Sub Alpha()\n    Debug.Print 1\nEnd Sub\nFunction Beta() As Long\nEnd Function\n";
        let alpha = code.find("Alpha").unwrap();
        let beta = code.find("Beta").unwrap();
        let body = code.find("Debug").unwrap();
        assert_eq!(super::adjacent_procedure_offset(code, body, true), Some(beta));
        assert_eq!(super::adjacent_procedure_offset(code, body, false), Some(alpha));
        assert_eq!(super::adjacent_procedure_offset(code, beta, false), Some(alpha));
        assert_eq!(super::adjacent_procedure_offset(code, beta, true), None);
        for (key, expected) in [
            ("ctrl-up", Some(false)), ("ctrl-down", Some(true)), ("up", None),
            ("ctrl-shift-down", None), ("ctrl-alt-up", None),
        ] {
            let stroke = gpui_kit::Keystroke::parse(key).unwrap();
            assert_eq!(super::vba_procedure_direction(&stroke), expected);
        }
    }
}
