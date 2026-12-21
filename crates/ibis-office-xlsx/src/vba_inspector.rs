// SPDX-License-Identifier: AGPL-3.0-only

pub(crate) mod completion;
mod debugging;
use debugging::VbaInspectorDebugExtCrate as _;
pub(crate) mod embedded_sql;
pub(crate) mod form;
mod form_canvas;
use form_canvas::VbaFormCanvasExtSuper as _;
mod form_text_options;
mod form_font_editor;
pub(crate) mod formatting;
mod highlighting;
pub(crate) mod live_form;
mod nested_geometry;
mod page_transition;
mod picture_picker;
mod project_search;
mod references;
mod save_requests;
#[cfg(not(target_family = "wasm"))]
mod sqlite_schema;
pub(crate) use save_requests::VbaSaveRequestExtCrate;
pub(crate) use references::{portable_excel_enum_member, portable_office_enum_constant};
#[cfg(all(feature = "scenarios", any(target_os = "macos", target_os = "linux")))]
pub(crate) mod scenarios;
mod site_text;
mod tab_properties;
pub(crate) mod trust;
#[cfg(test)]
mod auto_macros_probe;
mod workspace;
mod writer;

use std::io::{Cursor, Read, Seek, Write};
use std::path::{Component, Path};
use std::sync::Arc;

use gpui_kit::component::Disableable as _;
use gpui_kit::component::input::{
    EditorState, Input, InputEvent, InputState, RopeExt as _, Textarea, TextareaState,
};
use gpui_kit::component::menu::DropdownMenu as _;
use gpui_kit::component::{h_flex, v_flex};
use gpui_kit::prelude::FluentBuilder as _;
use gpui_kit::*;

use project_search::VbaProjectSearchExtCrate;

use crate::ext::*;
use crate::shell::chrome::{
    ActionButtonKind, ActionDefinition, Dropdown, DropdownItem, SidebarPanel, action_bar,
};
use crate::shell::dialog::SubmitType;
use crate::shell::editor::BaseEditor;
use crate::shell::i18n::{format, text};
use crate::vba_host::{
    BEFORE_DELETE, WorkbookEventRuntime, WorkbookExecution, WorkbookMacro, WorkbookSelection,
};

const MAX_PROJECT_BYTES: usize = 4 * 1024 * 1024;
const MAX_DIRECTORY_BYTES: usize = 1024 * 1024;
const MAX_MODULE_BYTES: usize = 128 * 1024;
const MAX_SOURCE_BYTES: usize = 1024 * 1024;
const MAX_MODULES: usize = 256;
const PROJECT_PLACEMENT: &str = "vba.project.placement";
const EXPLORER_SIDE: &str = "vba.project.explorer-side";
const PROJECT_WRAP: &str = "vba.project.wrap-lines";

#[derive(Clone, Copy, Debug, PartialEq, Eq)]
enum ModuleKind {
    Standard,
    Class,
    Document,
    Form,
    Unknown,
}

impl ModuleKind {
    fn source_extension(self) -> Option<&'static str> {
        match self {
            Self::Standard => Some("bas"),
            Self::Class => Some("cls"),
            _ => None,
        }
    }
}

type CompilerConstants = Arc<[(String, i16)]>;

struct Module {
    code_page: u16,
    compiler_constants: CompilerConstants,
    name: String,
    kind: ModuleKind,
    source: String,
    draft: Option<String>,
    read_only: bool,
    design: Option<Result<form::FormDesign, String>>,
    form_objects: Option<Vec<u8>>,
}

enum ProjectCopyEdit {
    Existing,
    InsertForm,
    InsertModule(ModuleKind),
    RemoveModule(String),
    RenameModule(String, String),
    ImportModule(std::path::PathBuf),
    DescribeModule(String, String),
    EditFormControls(String, form::ControlEdit),
    FormShowModal(String, bool),
    Reference(references::Edit),
}

fn form_cycle_checkbox(
    module: &str,
    design: &form::FormDesign,
    target: form::CycleTarget,
    id: &'static str,
    disabled: bool,
    cx: &mut Context<BaseEditor>,
) -> Option<AnyElement> {
    let within = design.cycle_within(&target)?;
    let module = module.to_owned();
    Some(crate::shell::chrome::checkbox_button(
        id,
        text("xlsx.vba-form-cycle-within"),
        within,
        disabled,
        cx.listener(move |this, _, window, cx| {
            this.save_vba_project_copy(
                ProjectCopyEdit::EditFormControls(
                    module.clone(),
                    form::ControlEdit::Cycle { target: target.clone(), within: !within },
                ),
                window,
                cx,
            );
        }),
    ).into_any_element())
}

const FORM_TOOLBOX: &[(form::NewControl, &str)] = &[
    (
        form::NewControl::CommandButton,
        "vba-form-insert-command-button",
    ),
    (form::NewControl::Label, "vba-form-insert-label"),
    (form::NewControl::TextBox, "vba-form-insert-text-box"),
    (form::NewControl::ComboBox, "vba-form-insert-combo-box"),
    (form::NewControl::ListBox, "vba-form-insert-list-box"),
    (form::NewControl::Frame, "vba-form-insert-frame"),
    (form::NewControl::MultiPage, "vba-form-insert-multi-page"),
    (form::NewControl::Image, "vba-form-insert-image"),
    (form::NewControl::TabStrip, "vba-form-insert-tab-strip"),
    (form::NewControl::SpinButton, "vba-form-insert-spin-button"),
    (form::NewControl::ScrollBar, "vba-form-insert-scroll-bar"),
    (form::NewControl::CheckBox, "vba-form-insert-check-box"),
    (
        form::NewControl::OptionButton,
        "vba-form-insert-option-button",
    ),
    (
        form::NewControl::ToggleButton,
        "vba-form-insert-toggle-button",
    ),
];

const VBA_LINE_BREAKS: [char; 4] = ['\r', '\n', '\u{2028}', '\u{2029}'];

fn physical_lines(source: &str) -> impl Iterator<Item = &str> {
    let mut rest = source;
    std::iter::from_fn(move || {
        if rest.is_empty() {
            return None;
        }
        let end = rest.find(VBA_LINE_BREAKS).map_or(rest.len(), |offset| {
            if rest[offset..].starts_with("\r\n") {
                offset + 2
            } else {
                offset + rest[offset..].chars().next().unwrap().len_utf8()
            }
        });
        let (line, remaining) = rest.split_at(end);
        rest = remaining;
        Some(line)
    })
}

pub(crate) struct VbaInspector {
    pub(crate) open: bool,
    docked: bool,
    explorer_right: bool,
    workspace: workspace::Workspace,
    wrap_lines: bool,
    saved_trust: bool,
    modules: Vec<Module>,
    selected: usize,
    code: Entity<EditorState>,
    completions: std::rc::Rc<completion::EditorCompletions>,
    source_history: crate::vba_editor::SourceHistory,
    _code_subscription: Subscription,
    diagnostics_task: Option<Task<()>>,
    schema_picker: Option<Task<()>>,
    schema_task: Option<Task<()>>,
    diagnostic_locations: Vec<(usize, ibis_vba::SourceRange)>,
    status: Option<SharedString>,
    procedure: Entity<InputState>,
    module_description: Entity<InputState>,
    module_name: Entity<InputState>,
    project_search: Option<project_search::Panel>,
    output: Entity<TextareaState>,
    trace_display: bool,
    live_event_trace: Option<(debugging::LiveEvent, AnyWindowHandle, Option<debugging::LivePause>)>,
    debug_run: Option<crate::vba_editor::debugger::DebugRun>,
    debug_input: Option<crate::vba_editor::debug_input::Prompt>,
    debug_message: Option<crate::vba_editor::debug_input::MessagePrompt>,
    debug_form: Option<live_form::ModalFormPrompt>,
    modeless_forms: std::collections::BTreeMap<u64, live_form::ModalFormPrompt>,
    active_modeless_form: Option<u64>,
    debug_expression: Option<crate::vba_editor::debug_expression::ExpressionInput>,
    breakpoints: crate::vba_editor::debugger::DebugSettings,
    debug_marks: debugging::InspectorMarks,
    workbook_module: Option<usize>,
    loaded: Option<(usize, WorkbookMacro, references::ReferenceBindings)>,
    event_runtime: WorkbookEventRuntime,
    automation: Vec<ibis_vba::AutomationClass>,
    form_site: usize,
    form_page: usize,
    page_transition: page_transition::Editor,
    nested_geometry: nested_geometry::Editor,
    text_options: form_text_options::Editor,
    font_editor: form_font_editor::Editor,
    form_font_editor: form_font_editor::Editor,
    form_left: Entity<InputState>,
    form_top: Entity<InputState>,
    form_width: Entity<InputState>,
    form_height: Entity<InputState>,
    form_caption: Entity<InputState>,
    control_property_text: Entity<TextareaState>,
    tab_control_tip: Entity<TextareaState>,
    tab_accelerator: Entity<TextareaState>,
    control_width: Entity<InputState>,
    control_height: Entity<InputState>,
    form_canvas: form_canvas::Designer,
    live: Option<live_form::LiveForm>,
    hidden_forms: std::collections::BTreeMap<String, live_form::LiveForm>,
    reference_choices: Option<Vec<references::ReferenceChoice>>,
    selected_reference: Option<usize>,
    reference_name: Entity<InputState>,
    reference_libid: Entity<InputState>,
    reference_type: Entity<InputState>,
}

#[ibis_office_macros::editor_ext(VbaInspectorExt)]
impl BaseEditor {
    pub(crate) fn open_vba_inspector(&mut self, window: &mut Window, cx: &mut Context<Self>) {
        self.commit_cell_edit(cx);
        if self.wb().cell_edit.is_some() || self.panel_message.is_some() {
            return;
        }
        if self.wb().panels.vba_inspector.is_some() {
            self.begin_sheet_settings();
            let panel = self
                .wb_mut()
                .panels
                .vba_inspector
                .as_mut()
                .expect("existing inspector");
            panel.open = true;
            if panel.debug_run.is_none() {
                panel.debug_marks.clear_execution(cx);
            }
            if panel.live.is_none() && panel.status.is_none() {
                panel.code.update(cx, |editor, cx| editor.focus(window, cx));
            }
            let completions = panel.completions.clone();
            completions.set_workbook_schema(self.presentation(), self.current_slide);
            self.sidebar_open = true;
            cx.notify();
            return;
        }
        let inspected = self
            .source
            .as_ref()
            .map_or(Ok(None), |source| {
                source.workbook_vba_project(MAX_PROJECT_BYTES)
            })
            .map_err(|error| error.to_string());
        let automation = inspected
            .as_ref()
            .ok()
            .and_then(Option::as_deref)
            .map(references::automation_classes)
            .unwrap_or_default();
        let completions = std::rc::Rc::new(completion::EditorCompletions::default());
        if let Ok(Some(bytes)) = &inspected {
            completions.set_reference_types(references::startup_reference_enums(bytes));
            completions.set_automation_classes(&automation);
        }
        let inspected = inspected.and_then(|bytes| bytes.map(inspect_project).transpose());
        let (modules, status) = match inspected {
            Ok(Some(modules)) if !modules.is_empty() => (modules, None),
            Ok(_) => (Vec::new(), Some(text("xlsx.vba-inspect-empty"))),
            Err(error) => (
                Vec::new(),
                Some(format("xlsx.vba-inspect-error", &[("error", &error)]).into()),
            ),
        };
        completions.set_workbook_schema(self.presentation(), self.current_slide);
        let wrap_lines = crate::vba_editor::saved_source_wrap(PROJECT_WRAP, true);
        let code = cx.new(|cx| {
            let mut state = EditorState::new(window, cx)
                .language("vba")
                .soft_wrap(wrap_lines)
                .replaceable(false);
            completions.install(&mut state, cx);
            if let Some(first) = modules.first() {
                state.set_value(first.source.as_str(), window, cx);
            }
            state
        });
        let owner = cx.entity().downgrade();
        let editor_id = code.entity_id();
        code.update(cx, |editor, _| {
            editor.lsp_mut().show_document = Some(std::rc::Rc::new(move |target, window, cx| {
                let Some(module) = target
                    .uri
                    .as_str()
                    .strip_prefix("vba://project-module/")
                    .and_then(|index| index.parse::<usize>().ok())
                else {
                    return false;
                };
                let Some(position) = target.selection.map(|selection| selection.start) else {
                    return false;
                };
                let owner = owner.clone();
                window.defer(cx, move |window, cx| {
                    let _ = owner.update(cx, |this, cx| {
                        if let Some(panel) = this.wb_mut().panels.vba_inspector.as_mut()
                            && panel.code.entity_id() == editor_id
                        {
                            let origin = (panel.selected, panel.code.read(cx).cursor_position());
                            if !panel.select_module(module, window, cx) {
                                return;
                            }
                            if origin != (module, position) {
                                panel.source_history.record(origin.0, origin.1);
                            }
                            panel.code.update(cx, |editor, cx| {
                                editor.set_cursor_position(position, window, cx)
                            });
                            cx.notify();
                        }
                    });
                });
                true
            }));
        });
        let code_subscription = cx.subscribe_in(
            &code,
            window,
            |editor, code, event: &InputEvent, window, cx| {
                if matches!(event, InputEvent::Change) {
                    if let Some(panel) = editor.wb_mut().panels.vba_inspector.as_mut()
                        && panel.code.entity_id() == code.entity_id()
                    {
                        panel.source_history.record(panel.selected, code.read(cx).cursor_position());
                    }
                    editor.schedule_vba_diagnostics(code.clone(), window, cx);
                }
            },
        );
        let workbook_code_name = self
            .source
            .as_ref()
            .and_then(|source| source.workbook_vba_code_name().ok().flatten());
        let workbook_module = workbook_module_index(&modules, workbook_code_name.as_deref());
        if let Some(first) = modules.first() {
            completions.set_module(first, workbook_module == Some(0));
            completions.set_project(&modules, 0, workbook_module);
        }
        let procedure = cx.new(|cx| {
            let mut input = InputState::new(window, cx);
            input.set_value("Main", window, cx);
            input
        });
        let module_name = cx.new(|cx| {
            let mut input = InputState::new(window, cx);
            if let Some(module) = modules.first() { input.set_value(module.name.clone(), window, cx); }
            input
        });
        let module_description = cx.new(|cx| {
            let mut input = InputState::new(window, cx);
            if let Some(description) = modules
                .first()
                .and_then(|module| writer::module_description(module_source(module)))
            {
                input.set_value(description, window, cx);
            }
            input
        });
        let output = cx.new(|cx| TextareaState::new(window, cx));
        let form_left = cx.new(|cx| InputState::new(window, cx));
        let nested_geometry = nested_geometry::Editor::new(window, cx);
        let text_options = form_text_options::Editor::new(window, cx);
        let font_editor = form_font_editor::Editor::new(window, cx);
        let form_font_editor = form_font_editor::Editor::new(window, cx);
        let page_transition = page_transition::Editor::new(window, cx);
        let form_top = cx.new(|cx| InputState::new(window, cx));
        let form_width = cx.new(|cx| InputState::new(window, cx));
        let form_height = cx.new(|cx| InputState::new(window, cx));
        let form_caption = cx.new(|cx| InputState::new(window, cx));
        let control_property_text = cx.new(|cx| TextareaState::new(window, cx));
        let tab_control_tip = cx.new(|cx| TextareaState::new(window, cx));
        let tab_accelerator = cx.new(|cx| TextareaState::new(window, cx));
        let control_width = cx.new(|cx| InputState::new(window, cx));
        let control_height = cx.new(|cx| InputState::new(window, cx));
        let reference_name = cx.new(|cx| InputState::new(window, cx));
        let reference_libid = cx.new(|cx| InputState::new(window, cx));
        let reference_type = cx.new(|cx| InputState::new(window, cx));
        let event_runtime = self
            .wb()
            .panels
            .vba_events
            .as_ref()
            .map(|events| events.runtime.clone())
            .unwrap_or_default();
        event_runtime.share_search_options(self.wb().panels.find_options.clone());
        event_runtime.share_selection_history(self.wb().panels.vba_previous_selections.clone());
        event_runtime.share_status_bar(self.wb().panels.vba_status_bar.clone());
        let worksheet_code_names = self
            .source
            .as_ref()
            .and_then(|source| source.worksheet_vba_code_names().ok())
            .unwrap_or_default();
        event_runtime.set_code_names(workbook_code_name, worksheet_code_names);
        let saved_trust = self
            .path
            .as_deref()
            .zip(self.source.as_deref())
            .is_some_and(|(path, source)| trust::recognizes(path, source));
        let state = self.wb_mut();
        state.close_settings();
        let debug_marks = debugging::InspectorMarks::new(&code, cx);
        let workspace = workspace::Workspace::new(&code, &output, window, cx);
        state.panels.vba_inspector = Some(Box::new(VbaInspector {
            open: true,
            docked: crate::shell::settings::get(PROJECT_PLACEMENT).as_deref() == Some("docked"),
            explorer_right: crate::shell::settings::get(EXPLORER_SIDE).as_deref() == Some("right"),
            workspace,
            wrap_lines,
            saved_trust,
            modules,
            selected: 0,
            code,
            completions,
            source_history: Default::default(),
            _code_subscription: code_subscription,
            diagnostics_task: None,
            schema_picker: None,
            schema_task: None,
            diagnostic_locations: Vec::new(),
            status,
            procedure,
            module_description,
            module_name,
            project_search: None,
            output,
            trace_display: false,
            live_event_trace: None,
            debug_run: None,
            debug_input: None,
            debug_message: None,
            debug_form: None,
            modeless_forms: Default::default(),
            active_modeless_form: None,
            debug_expression: None,
            breakpoints: Default::default(),
            debug_marks,
            workbook_module,
            loaded: None,
            event_runtime,
            automation,
            form_site: 0,
            form_page: 0,
            page_transition,
            nested_geometry,
            text_options,
            font_editor,
            form_font_editor,
            form_left,
            form_top,
            form_width,
            form_height,
            form_caption,
            control_property_text,
            tab_control_tip,
            tab_accelerator,
            control_width,
            control_height,
            form_canvas: form_canvas::Designer::new(cx),
            live: None,
            hidden_forms: std::collections::BTreeMap::new(),
            reference_choices: None,
            selected_reference: None,
            reference_name,
            reference_libid,
            reference_type,
        }));
        if let Some(panel) = state.panels.vba_inspector.as_mut() {
            panel.select_site(0, window, cx);
            panel.load_form_caption(window, cx);
        }
        self.sidebar_open = true;
        if let Some(code) = self
            .wb()
            .panels
            .vba_inspector
            .as_ref()
            .map(|panel| panel.code.clone())
        {
            self.schedule_vba_diagnostics(code.clone(), window, cx);
        }
        cx.notify();
    }

    fn schedule_vba_diagnostics(
        &mut self,
        code: Entity<EditorState>,
        window: &mut Window,
        cx: &mut Context<Self>,
    ) {
        let Some(panel) = self.wb_mut().panels.vba_inspector.as_mut() else {
            return;
        };
        let constants = panel
            .modules
            .get(panel.selected)
            .map(|module| Arc::clone(&module.compiler_constants))
            .unwrap_or_default();
        let references = panel.completions.reference_bindings();
        let types = project_types(&panel.modules, &references.with_interfaces(&panel.automation));
        let enum_sources: Vec<_> = panel
            .modules
            .iter()
            .enumerate()
            .filter(|(index, _)| *index != panel.selected)
            .filter_map(|(_, module)| {
                let source = module_source(module);
                source
                    .as_bytes()
                    .windows(4)
                    .any(|word| word.eq_ignore_ascii_case(b"enum"))
                    .then(|| (source.to_owned(), Arc::clone(&module.compiler_constants)))
            })
            .collect();
        let constant_sources: Vec<_> = panel
            .modules
            .iter()
            .enumerate()
            .map(|(index, module)| {
                (
                    module.name.clone(),
                    module.kind == ModuleKind::Standard,
                    (index != panel.selected).then(|| module_source(module).to_owned()),
                    Arc::clone(&module.compiler_constants),
                )
            })
            .collect();
        let source = code.read(cx).value();
        let code = code.downgrade();
        panel.diagnostics_task = Some(cx.spawn_in(window, async move |_, cx| {
            let source = source.to_string();
            let checked = source.clone();
            let executor = cx.background_executor().clone();
            executor.timer(std::time::Duration::from_millis(180)).await;
            let issue = executor
                .spawn(async move {
                    let enums: Vec<_> = enum_sources
                        .iter()
                        .flat_map(|(source, constants)| {
                            ibis_vba::public_enum_headers(source, constants).unwrap_or_default()
                        })
                        .map(|(name, _)| name)
                        .collect();
                    let sources: Vec<_> = constant_sources
                        .iter()
                        .map(|(name, exports_constants, source, compiler_constants)| {
                            ibis_vba::ConstantModule {
                                name,
                                exports_constants: *exports_constants,
                                source: source
                                    .as_deref()
                                    .unwrap_or(&checked)
                                    .trim_end_matches('\0'),
                                compiler_constants,
                            }
                        })
                        .collect();
                    let bindings =
                        workbook_project_bindings(references, &types).resolve_modules(&sources, &enums);
                    diagnose_module(
                        checked.trim_end_matches('\0'),
                        &constants,
                        &types,
                        &enums,
                        &bindings,
                    )
                    .err()
                })
                .await;
            let _ = code.update(cx, |code, cx| {
                if code.value().as_str() != source {
                    return;
                }
                let diagnostic = issue.map(|issue| {
                    let start = code.text().offset_to_position(issue.range.start);
                    let end = code.text().offset_to_position(issue.range.end);
                    lsp_types::Diagnostic {
                        range: lsp_types::Range::new(start, end),
                        message: issue.message,
                        severity: Some(lsp_types::DiagnosticSeverity::ERROR),
                        ..Default::default()
                    }
                });
                if let Some(diagnostics) = code.diagnostics_mut() {
                    diagnostics.clear();
                    diagnostics.extend(diagnostic);
                    cx.notify();
                }
            });
        }));
    }

    fn jump_to_inspected_definition(&mut self, window: &mut Window, cx: &mut Context<Self>) {
        let Some(panel) = self.wb_mut().panels.vba_inspector.as_mut() else {
            return;
        };
        let Some((module, position)) = panel
            .completions
            .definition_destination(panel.code.read(cx))
        else {
            if let Some(details) = panel.completions.reference_definition_at(panel.code.read(cx)) {
                panel.workspace.show_definition(&panel.output, &details, window, cx);
            } else {
                panel.output.update(cx, |field, cx| {
                    field.set_value(text("xlsx.vba-definition-not-found"), window, cx);
                });
            }
            return;
        };
        let origin = (panel.selected, panel.code.read(cx).cursor_position());
        if let Some(index) = module
            && index != panel.selected
            && !panel.select_module(index, window, cx)
        {
            return;
        }
        if origin != (panel.selected, position) {
            panel.source_history.record(origin.0, origin.1);
        }
        panel.code.update(cx, |editor, cx| {
            editor.set_cursor_position(position, window, cx);
            editor.focus(window, cx);
        });
        cx.notify();
    }

    fn return_to_inspected_definition_origin(&mut self, window: &mut Window, cx: &mut Context<Self>) {
        let Some(panel) = self.wb_mut().panels.vba_inspector.as_mut() else {
            return;
        };
        let Some((module, position)) = panel.source_history.previous(panel.selected, panel.code.read(cx).cursor_position()) else {
            return;
        };
        if module != panel.selected && !panel.select_module(module, window, cx) {
            return;
        }
        panel.code.update(cx, |editor, cx| {
            editor.set_cursor_position(position, window, cx);
            editor.focus(window, cx);
        });
        cx.notify();
    }

    fn toggle_inspected_vba_wrap(&mut self, window: &mut Window, cx: &mut Context<Self>) {
        if let Some(panel) = self.wb_mut().panels.vba_inspector.as_mut() {
            crate::vba_editor::toggle_source_wrap(
                &panel.code, &mut panel.wrap_lines, PROJECT_WRAP, window, cx,
            );
        }
    }

    fn format_vba_code(&mut self, window: &mut Window, cx: &mut Context<Self>) {
        if self.is_read_only() {
            return;
        }
        let Some(panel) = self.wb_mut().panels.vba_inspector.as_mut() else {
            return;
        };
        if panel.debug_run.is_some()
            || panel
                .modules
                .get(panel.selected)
                .is_none_or(|module| module.read_only)
        {
            return;
        }
        let editor = panel.code.read(cx);
        let before = editor.value();
        match formatting::format_selection(&before, editor.selected_range()) {
            Ok(after) if after != before.as_str() => {
                panel.code.update(cx, |editor, cx| {
                    let selection =
                        formatting::formatted_selection(&before, &after, editor.selected_range());
                    editor.replace_all(after, window, cx);
                    editor.set_selected_range(selection, cx);
                    editor.focus(window, cx);
                });
                panel.store_draft(cx);
            }
            Ok(_) => {}
            Err(error) => {
                panel.output.update(cx, |output, cx| {
                    output.set_value(error.to_string(), window, cx)
                });
            }
        }
    }

    fn show_vba_completions(&self, window: &mut Window, cx: &mut Context<Self>) {
        let Some(panel) = self.wb().panels.vba_inspector.as_ref() else {
            return;
        };
        panel.completions.set_workbook_schema(self.presentation(), self.current_slide);
        panel.code.update(cx, |editor, cx| {
            panel.completions.present(editor, window, cx);
        });
    }

    fn search_vba_code(&self, window: &mut Window, cx: &mut Context<Self>) {
        if let Some(panel) = self.wb().panels.vba_inspector.as_ref() {
            panel.code.update(cx, |editor, cx| {
                editor.focus(window, cx);
                editor.open_search(false, cx);
            });
        }
    }

    fn check_vba_project(&mut self, window: &mut Window, cx: &mut Context<Self>) {
        let Some(panel) = self.wb_mut().panels.vba_inspector.as_mut() else {
            return;
        };
        panel.store_draft(cx);
        panel.trace_display = false;
        let report = project_diagnostic_report(
            &panel.modules,
            &panel.automation,
            panel.completions.reference_bindings(),
        );
        panel.diagnostic_locations = report.locations;
        let message = if report.messages.is_empty() {
            text("xlsx.vba-project-check-passed").to_string()
        } else {
            report.messages.join("\n")
        };
        panel
            .output
            .update(cx, |output, cx| output.set_value(message, window, cx));
        cx.notify();
    }

    fn jump_to_vba_diagnostic(
        &mut self,
        module: usize,
        window: &mut Window,
        cx: &mut Context<Self>,
    ) {
        // Recheck drafts so a previously displayed byte offset can never
        // position the caret in an unrelated or truncated source.
        self.check_vba_project(window, cx);
        let Some(panel) = self.wb_mut().panels.vba_inspector.as_mut() else {
            return;
        };
        let Some((_, range)) = panel
            .diagnostic_locations
            .iter()
            .find(|(index, _)| *index == module)
            .copied()
        else {
            return;
        };
        if panel.selected != module && !panel.select_module(module, window, cx) {
            return;
        }
        panel.code.update(cx, |editor, cx| {
            let position = editor.text().offset_to_position(range.start);
            editor.set_cursor_position(position, window, cx);
            editor.focus(window, cx);
        });
        cx.notify();
    }

    fn save_vba_project_copy(
        &mut self,
        operation: ProjectCopyEdit,
        window: &mut Window,
        cx: &mut Context<Self>,
    ) {
        if self.is_read_only() {
            return;
        }
        if let ProjectCopyEdit::EditFormControls(
            _,
            form::ControlEdit::SiteSource {
                binding, source, ..
            },
        ) = &operation
            && let Err(error) = binding.validate(self.presentation(), self.current_slide, source)
        {
            if let Some(panel) = self.wb_mut().panels.vba_inspector.as_mut() {
                panel
                    .output
                    .update(cx, |output, cx| output.set_value(error, window, cx));
                cx.notify();
            }
            return;
        }
        let Some(source) = self.source.clone() else {
            return;
        };
        let Some(panel) = self.wb_mut().panels.vba_inspector.as_mut() else {
            return;
        };
        panel.store_draft(cx);
        let edits: Vec<_> = panel
            .modules
            .iter()
            .filter_map(|module| Some((module.name.clone(), module.draft.clone()?)))
            .collect();
        let forms: Vec<_> = panel
            .modules
            .iter()
            .filter_map(|module| {
                let design = module.design.as_ref()?.as_ref().ok()?;
                design
                    .changed
                    .then(|| (module.name.clone(), design.bytes.clone()))
            })
            .collect();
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
        let extension = if source.workbook_is_add_in().unwrap_or(false) {
            "xlam"
        } else {
            "xlsm"
        };
        let destination =
            cx.prompt_for_new_path(directory, Some(&format!("{name}-VBA.{extension}")));
        cx.spawn_in(window, async move |editor, cx| {
            let Ok(Ok(Some(path))) = destination.await else {
                return;
            };
            let saved = cx
                .background_executor()
                .spawn(async move {
                    save_project_copy(&source, &presentation, &edits, &forms, &path, operation)
                })
                .await;
            editor
                .update(cx, |editor, cx| {
                    editor.status = Some(match saved {
                        Ok(()) => text("xlsx.vba-project-copy-saved"),
                        Err(error) => format("xlsx.vba-inspect-error", &[("error", &error)]).into(),
                    });
                    cx.notify();
                })
                .ok();
        })
        .detach();
    }

    pub(crate) fn choose_workbook_addin(&mut self, window: &mut Window, cx: &mut Context<Self>) {
        let picked = cx.prompt_for_paths(PathPromptOptions {
            files: true,
            directories: false,
            filters: { let extensions: Vec<String> = vec!["xlam".into()]; if extensions.is_empty() { Vec::new() } else { vec![gpui_kit::PathFilter { label: extensions.join(", ").into(), extensions }] } },
            multiple: false,
            prompt: Some(text("xlsx.vba-addin-choose")),
        });
        cx.spawn_in(window, async move |editor, cx| {
            let Ok(Ok(Some(paths))) = picked.await else { return; };
            let Some(path) = paths.into_iter().next() else { return; };
            editor.update_in(cx, |editor, _, cx| {
                editor.status = match crate::vba_host::addins::register_selected(&path) {
                    Ok(_) => Some(text("xlsx.vba-addin-registered")),
                    Err(error) => Some(error.message.into()),
                };
                cx.notify();
            }).ok();
        }).detach();
    }

    pub(crate) fn toggle_workbook_addin(&mut self, index: usize, installed: bool, window: &mut Window, cx: &mut Context<Self>) {
        if installed {
            match crate::vba_host::addins::saved_approval(index) {
                Ok(Some((path, source))) => {
                    let path_display = path.to_string_lossy();
                    let detail = format("xlsx.vba-addin-approve-detail", &[("file", &path_display)]);
                    let buttons = [gpui_kit::PromptButton::ok(text("xlsx.vba-addin-approve")),
                        gpui_kit::PromptButton::cancel(text("action.cancel"))];
                    let selected = window.prompt(gpui_kit::PromptLevel::Warning,
                        &text("xlsx.vba-addin-approve"), Some(&detail), &buttons, cx);
                    cx.spawn_in(window, async move |editor, cx| {
                        if !matches!(selected.await, Ok(0)) { return; }
                        editor.update_in(cx, |editor, _, cx| {
                            if trust::remember(&path, &source) {
                                editor.set_workbook_addin_installed(index, true, cx);
                            } else {
                                editor.status = Some(text("xlsx.vba-trust-store-error"));
                                cx.notify();
                            }
                        }).ok();
                    }).detach();
                    return;
                }
                Err(error) => {
                    self.status = Some(error.message.into());
                    cx.notify();
                    return;
                }
                Ok(None) => {}
            }
        }
        self.set_workbook_addin_installed(index, installed, cx);
    }

    fn set_workbook_addin_installed(&mut self, index: usize, installed: bool, cx: &mut Context<Self>) {
        let enabled = self.wb().panels.vba_events.as_ref().is_none_or(|events| events.enabled);
        self.status = match crate::vba_host::addins::set_installed(index, installed, enabled) {
            Ok(()) if installed => Some(text("xlsx.vba-addin-installed")),
            Ok(()) => Some(text("xlsx.vba-addin-uninstalled")),
            Err(error) => Some(error.message.into()),
        };
        cx.notify();
    }

    fn import_vba_module(&mut self, window: &mut Window, cx: &mut Context<Self>) {
        let Some(panel) = self.wb().panels.vba_inspector.as_ref() else {
            return;
        };
        let panel_identity = panel.output.entity_id();
        let picked = cx.prompt_for_paths(PathPromptOptions {
            files: true,
            directories: false,
            filters: { let extensions: Vec<String> = vec!["bas".into(), "cls".into()]; if extensions.is_empty() { Vec::new() } else { vec![gpui_kit::PathFilter { label: extensions.join(", ").into(), extensions }] } },
            multiple: false,
            prompt: Some(text("xlsx.vba-import-source-module")),
        });
        cx.spawn_in(window, async move |editor, cx| {
            let Ok(Ok(Some(paths))) = picked.await else {
                return;
            };
            let Some(path) = paths.into_iter().next() else {
                return;
            };
            editor.update_in(cx, |editor, window, cx| {
                if editor.wb().panels.vba_inspector.as_ref().is_some_and(|panel| {
                    panel.output.entity_id() == panel_identity && panel.debug_run.is_none()
                }) {
                    editor.save_vba_project_copy(ProjectCopyEdit::ImportModule(path), window, cx);
                }
            }).ok();
        }).detach();
    }

    fn import_vba_sql_schema(&mut self, window: &mut Window, cx: &mut Context<Self>) {
        let Some(panel) = self.wb_mut().panels.vba_inspector.as_mut() else { return };
        let panel_identity = panel.output.entity_id();
        let picked = cx.prompt_for_paths(PathPromptOptions {
            files: true,
            directories: false,
            filters: { let extensions: Vec<String> = {
                #[cfg(not(target_family = "wasm"))]
                let extensions = vec!["sql".into(), "sqlite".into(), "sqlite3".into(), "db".into()];
                #[cfg(target_family = "wasm")]
                let extensions = vec!["sql".into()];
                extensions
            }; if extensions.is_empty() { Vec::new() } else { vec![gpui_kit::PathFilter { label: extensions.join(", ").into(), extensions }] } },
            multiple: false,
            prompt: Some(text("xlsx.vba-import-sql-schema")),
        });
        panel.schema_picker = Some(cx.spawn_in(window, async move |editor, cx| {
            let Ok(Ok(Some(paths))) = picked.await else { return };
            let Some(path) = paths.into_iter().next() else { return };
            #[cfg(not(target_family = "wasm"))]
            let live = sqlite_schema::accepts(&path);
            #[cfg(target_family = "wasm")]
            let live = false;
            let executor = cx.background_executor().clone();
            let first = path.clone();
            let parsed = executor.spawn(async move { read_sql_schema(&first) }).await;
            editor.update_in(cx, |editor, window, cx| {
                let Some(panel) = editor.wb_mut().panels.vba_inspector.as_mut()
                    .filter(|panel| panel.output.entity_id() == panel_identity) else { return };
                let message = match &parsed {
                    Ok(tables) => {
                        let count = tables.len().to_string();
                        format("xlsx.vba-sql-schema-loaded", &[("count", &count)]).to_string()
                    }
                    Err(key) => text(key).to_string(),
                };
                if let Ok(tables) = parsed {
                    panel.completions.set_external_sql_schema(tables.clone());
                    // A cancelled picker or invalid replacement leaves the
                    // previous connection and its completion catalog intact.
                    panel.schema_task = live.then(|| cx.spawn_in(window, async move |editor, cx| {
                        let mut previous = Ok(tables);
                        loop {
                            executor.timer(std::time::Duration::from_secs(2)).await;
                            let file = path.clone();
                            let current = executor.spawn(async move { read_sql_schema(&file) }).await;
                            if previous == current { continue; }
                            let updated = editor.update_in(cx, |editor, _, cx| {
                                let Some(panel) = editor.wb_mut().panels.vba_inspector.as_mut()
                                    .filter(|panel| panel.open && panel.output.entity_id() == panel_identity)
                                else { return false };
                                match &current {
                                    Ok(tables) => {
                                        panel.completions.set_external_sql_schema(tables.clone());
                                        if let Err(key) = previous.as_ref()
                                            && panel.status.as_ref() == Some(&text(key))
                                        {
                                            panel.status = None;
                                        }
                                    }
                                    Err(key) => {
                                        panel.completions.set_external_sql_schema(Default::default());
                                        panel.status = Some(text(key));
                                    }
                                }
                                cx.notify();
                                true
                            });
                            if !matches!(updated, Ok(true)) { break; }
                            previous = current;
                        }
                    }));
                }
                panel.output.update(cx, |output, cx| output.set_value(message, window, cx));
                cx.notify();
            }).ok();
        }));
    }

    fn export_vba_module(&mut self, window: &mut Window, cx: &mut Context<Self>) {
        let Some(source) = self.source.clone() else {
            return;
        };
        let Some(panel) = self.wb_mut().panels.vba_inspector.as_mut() else {
            return;
        };
        if panel.debug_run.is_some() {
            return;
        }
        panel.store_draft(cx);
        let Some(module) = panel.modules.get(panel.selected) else {
            return;
        };
        let Some(extension) = module.kind.source_extension() else {
            return;
        };
        let name = module.name.clone();
        let edited = module_source(module).to_owned();
        let directory = self.path.as_deref().and_then(Path::parent).unwrap_or(Path::new("."));
        let suggested = format!("{}.{extension}", name.replace(['/', '\\', ':'], "_"));
        let destination = cx.prompt_for_new_path(directory, Some(&suggested));
        cx.spawn_in(window, async move |editor, cx| {
            let Ok(Ok(Some(path))) = destination.await else {
                return;
            };
            let saved = cx.background_executor().spawn(async move {
                let project = source.workbook_vba_project(MAX_PROJECT_BYTES)
                    .map_err(|error| error.to_string())?
                    .ok_or("The workbook has no embedded VBA project")?;
                let bytes = writer::module_export(project, &name, &edited)?;
                persist_vba_copy(&path, &bytes, extension)
            }).await;
            editor.update(cx, |editor, cx| {
                editor.status = Some(match saved {
                    Ok(()) => text("xlsx.vba-module-exported"),
                    Err(error) => format("xlsx.vba-inspect-error", &[("error", &error)]).into(),
                });
                cx.notify();
            }).ok();
        }).detach();
    }

    fn run_inspected_vba(&mut self, tracing: bool, window: &mut Window, cx: &mut Context<Self>) {
        if self.is_read_only() {
            return;
        }
        let live_sources = self.wb().panels.vba_events.as_ref().map(|events| events.runtime.dialog_sources.clone());
        let dialogs_available = !tracing
            && !cfg!(target_family = "wasm")
            && self.wb().panels.vba_events.is_some();
        let selection = self.vba_current_selection();
        let source = self.source.clone();
        let Some(panel) = self.wb_mut().panels.vba_inspector.as_mut() else {
            return;
        };
        let index = panel.selected;
        if panel.debug_run.is_some()
            || panel
                .modules
                .get(index)
                .is_none_or(|module| module.kind != ModuleKind::Standard)
        {
            return;
        }
        panel.store_draft(cx);
        panel.trace_display = tracing;
        let name = panel.procedure.read(cx).value();
        // Select the dialog-capable runner before executing any statements.
        // Retrying after Show fails could repeat writes or external actions.
        if dialogs_available
            && panel.live.is_none()
            && panel.modeless_forms.is_empty()
            && debugging::needs_modal_window(&panel.modules, index, name.trim())
        {
            if panel.loaded.is_some() || live_sources.as_ref().is_some_and(|sources| {
                sources.iter().map(|(name, source, constants)| (name.as_str(), source.as_str(), constants.as_ref()))
                    .eq(panel.modules.iter().map(|m| (m.name.as_str(), module_source(m), m.compiler_constants.as_ref())))
            }) {
                self.run_loaded_modal(window, cx);
            } else {
                self.run_isolated_and_apply(window, cx);
            }
            return;
        }
        let output = panel.output.clone();
        let event_runtime = panel.event_runtime.clone();
        event_runtime.set_workbook_source(source);
        event_runtime.set_selection(selection.clone());
        let references = panel.completions.reference_bindings();
        let reference_snapshot = references.clone();
        let runner = panel
            .loaded
            .take()
            .filter(|(prior, runner, bindings)| {
                *prior == index
                    && bindings == &reference_snapshot
                    && runner.uses_reference_constants(&references.longs)
            })
            .map(|(_, runner, _)| Ok(runner))
            .unwrap_or_else(|| {
                compile_workbook_module_with_references(
                    &panel.modules,
                    index,
                    &panel.automation,
                    references,
                )
            });
        let mut trace_text = String::new();
        let save_requests = self.begin_vba_save_requests();
        let result = runner.and_then(|mut runner| {
            if !runner.has_procedure(name.trim()) {
                return Err(format!("VBA procedure {} was not found", name.trim()));
            }
            runner.set_tracing(tracing);
            event_runtime.bind(&mut runner);
            runner.share_save_requests(save_requests.clone());
            runner.allow_modeless_forms(true);
            let mut events = self.wb_mut().panels.vba_events.take();
            let active_slide = self.current_slide;
            let result = match &mut events {
                Some(events) => {
                    events.runtime.set_selection(selection);
                    events.runtime.dispatch(
                        &mut self.document,
                        active_slide,
                        WorkbookExecution::Procedure {
                            runner: &mut runner,
                            procedure: name.trim(),
                            form: None,
                            arguments: &mut [],
                        },
                        &mut events.sheets,
                        events.workbook.as_mut(),
                        &mut events.enabled,
                    )
                }
                None => runner.invoke(&mut self.document, active_slide, name.trim(), &[]),
            };
            runner.allow_modeless_forms(false);
            let selected = events
                .as_ref()
                .map_or_else(|| runner.selection(), |events| events.runtime.selection());
            self.wb_mut().panels.vba_events = events;
            self.apply_vba_selection(selected);
            if let Some(trace) = runner.execution_trace() {
                trace_text = format_execution_trace(trace);
            }
            if let Some(panel) = self.wb_mut().panels.vba_inspector.as_mut() {
                if result.as_ref().is_ok_and(|evaluation| evaluation.ended) {
                    panel.live.take();
                    panel.hidden_forms.clear();
                }
                panel.loaded = Some((index, runner, reference_snapshot));
            }
            result.map_err(|error| error.to_string())
        });
        self.finish_vba_save_requests(result.is_ok(), window, cx);
        let mut message = match result {
            Ok(result) => {
                self.sync_shape_formulas(cx);
                self.sync_peers(cx);
                if result.immediate_output.is_empty() {
                    text("xlsx.vba-ran").to_string()
                } else {
                    result.immediate_output.join("\n")
                }
            }
            Err(error) => error,
        };
        self.refresh_modeless_vba_forms(window, cx);
        if !trace_text.is_empty() {
            message.push_str("\n\n");
            message.push_str(&trace_text);
        }
        output.update(cx, |output, cx| output.set_value(message, window, cx));
        cx.notify();
    }

    fn toggle_workbook_vba_events(&mut self, window: &mut Window, cx: &mut Context<Self>) {
        if self.wb_mut().panels.vba_events.take().is_some() {
            self.status = Some(text("_shell.workbook-macro-events-off"));
            if let Some(panel) = self.wb_mut().panels.vba_inspector.as_mut() {
                panel.live_event_trace = None;
                panel.output.update(cx, |output, cx| {
                    output.set_value(text("_shell.workbook-macro-events-off"), window, cx)
                });
            }
            cx.notify();
            return;
        }
        if self.is_read_only() {
            return;
        }
        let Some(source) = self.source.clone() else {
            return;
        };
        let Some(panel) = self.wb_mut().panels.vba_inspector.as_mut() else {
            return;
        };
        panel.store_draft(cx);
        let output = panel.output.clone();
        let event_runtime = panel.event_runtime.clone();
        let events = source
            .worksheet_vba_code_names()
            .map_err(|error| error.to_string())
            .and_then(|names| {
                build_workbook_events(
                    &panel.modules,
                    &names,
                    panel.workbook_module,
                    &panel.automation,
                    panel.completions.reference_bindings(),
                )
            });
        let message = match events {
            Ok(mut events) => {
                events.runtime.share_objects_from(&event_runtime);
                self.start_workbook_vba_events(events, cx)
            }
            Err(error) => error,
        };
        output.update(cx, |output, cx| output.set_value(message, window, cx));
        cx.notify();
    }

    fn start_workbook_vba_events(
        &mut self,
        mut events: WorkbookEvents,
        cx: &mut Context<Self>,
    ) -> String {
        events.runtime.share_search_options(self.wb().panels.find_options.clone());
        events.runtime.share_status_bar(self.wb().panels.vba_status_bar.clone());
        events.runtime.set_workbook_source(self.source.clone());
        events.runtime.set_selection(self.vba_current_selection());
        events.runtime.enable_scheduler();
        let active_slide = self.current_slide;
        let result = events.run_open(&mut self.document, active_slide);
        self.apply_vba_selection(events.runtime.selection());
        events.scheduler = Some(cx.spawn(async move |editor, cx| {
            loop {
                cx.background_executor().timer(std::time::Duration::from_millis(250)).await;
                let active = editor.update(cx, |editor, cx| editor.check_vba_schedule(cx)).unwrap_or(false);
                if !active {
                    break;
                }
            }
        }));
        self.wb_mut().panels.vba_events = Some(Box::new(events));
        self.sync_shape_formulas(cx);
        self.sync_peers(cx);
        self.status = Some(text("xlsx.vba-events-enabled"));
        match result {
            Ok(result) if !result.immediate_output.is_empty() => result.immediate_output.join("\n"),
            Ok(_) => text("xlsx.vba-events-enabled").to_string(),
            Err(error) => error.to_string(),
        }
    }

    /// `Application.OnKey`: true when the key was a macro's (it ran, or the key is disabled).
    pub(crate) fn run_vba_key_assignment(&mut self, event: &KeyDownEvent, cx: &mut Context<Self>) -> bool {
        if self.is_read_only() || self.text_editing().is_some() {
            return false;
        }
        let state = self.wb();
        if state.cell_edit.is_some() || self.panel_message.is_some() || self.save_confirm_dialog_open
            || state.panels.vba_inspector.as_ref().is_some_and(|inspector| inspector.debug_run.is_some() || inspector.live.is_some())
        {
            return false;
        }
        let Some(events) = state.panels.vba_events.as_ref() else { return false };
        let keystroke = &event.keystroke;
        let key = crate::vba_host::on_key::KeySpec {
            control: keystroke.modifiers.control,
            shift: keystroke.modifiers.shift,
            alt: keystroke.modifiers.alt,
            command: keystroke.modifiers.platform,
            key: keystroke.key.to_lowercase(),
        };
        let Some(assignment) = events.runtime.key_assignment(&key) else { return false };
        let target = match assignment {
            Ok(None) => return true,
            Ok(Some(target)) => target,
            Err(error) => {
                self.status = Some(error.to_string().into());
                cx.notify();
                return true;
            }
        };
        let selection = self.vba_current_selection();
        let Some(mut events) = self.wb_mut().panels.vba_events.take() else { return false };
        events.runtime.set_selection(selection);
        let (module, procedure) = target;
        let active_slide = self.current_slide;
        let result = events.runtime.dispatch(
            &mut self.document, active_slide,
            WorkbookExecution::StandardEntry { module, procedure, arguments: Vec::new(), caller: None },
            &mut events.sheets, events.workbook.as_mut(), &mut events.enabled,
        );
        match result {
            Ok(evaluation) => events.runtime.keep_event_output(&evaluation.immediate_output),
            Err(error) => self.status = Some(error.to_string().into()),
        }
        self.apply_vba_selection(events.runtime.selection());
        self.wb_mut().panels.vba_events = Some(events);
        self.sync_shape_formulas(cx);
        self.sync_peers(cx);
        cx.notify();
        true
    }

    fn check_vba_schedule(&mut self, cx: &mut Context<Self>) -> bool {
        if self.is_read_only() {
            return false;
        }
        let state = self.wb();
        if state.panels.vba_events.is_none() {
            return false;
        }
        if state.cell_edit.is_some() || self.panel_message.is_some() || self.save_confirm_dialog_open
            || state.panels.vba_inspector.as_ref().is_some_and(|inspector| {
                inspector.debug_run.is_some() || inspector.live.is_some()
            })
        {
            return true;
        }
        let selection = self.vba_current_selection();
        let Some(mut events) = self.wb_mut().panels.vba_events.take() else { return false };
        let due = events.runtime.next_scheduled_macro();
        let active_slide = self.current_slide;
        let result = due.and_then(|due| {
            let Some((module, procedure)) = due else { return Ok(None) };
            events.runtime.set_selection(selection);
            events.runtime.dispatch(
                &mut self.document, active_slide,
                WorkbookExecution::StandardEntry { module, procedure, arguments: Vec::new(), caller: None },
                &mut events.sheets, events.workbook.as_mut(), &mut events.enabled,
            ).map(Some)
        });
        let ran = !matches!(result, Ok(None));
        match result {
            Ok(Some(evaluation)) => events.runtime.keep_event_output(&evaluation.immediate_output),
            Err(error) => self.status = Some(error.to_string().into()),
            Ok(None) => {}
        }
        if ran {
            self.apply_vba_selection(events.runtime.selection());
        }
        self.wb_mut().panels.vba_events = Some(events);
        if ran {
            self.sync_shape_formulas(cx);
            self.sync_peers(cx);
            cx.notify();
        }
        true
    }

    pub(crate) fn prepare_workbook_vba(&mut self, cx: &mut Context<Self>) {
        #[cfg(not(target_family = "wasm"))]
        {
            crate::shell::timing::mark("vba-start");
            crate::vba_host::addins::initialize_installed_addins();
        }
        self.wb_mut().panels.vba_project_available = self.source.as_ref().is_some_and(|source| {
            source.workbook_has_vba_project().unwrap_or(false)
        });
        // Installed add-ins still start for ordinary workbooks. Only embedded
        // projects need a trust-record lookup and a Workbook_Open dispatch.
        if self.wb().panels.vba_project_available {
            self.start_trusted_workbook_vba(cx);
        }
        crate::shell::timing::mark("vba-ready");
    }

    pub(crate) fn render_workbook_vba_banner(&self, cx: &mut Context<Self>) -> Option<AnyElement> {
        let panels = &self.wb().panels;
        if !panels.vba_project_available || panels.vba_events.is_some() || self.is_read_only() {
            return None;
        }
        let button = |id, label, remember| {
            crate::shell::chrome::action_button(id)
                .label(text(label))
                .on_click(cx.listener(move |this, _, window, cx| {
                    this.enable_saved_workbook_vba(remember, window, cx);
                }))
        };
        Some(
            div()
                .id("workbook-vba-banner")
                .flex()
                .flex_wrap()
                .items_center()
                .gap_2()
                .px_3()
                .py_1()
                .bg(rgb(0xfff8e1))
                .text_color(rgb(0x5d4037))
                .child(text("xlsx.vba-banner-disabled"))
                .child(button("vba-enable-once", "xlsx.vba-banner-enable-once", false))
                .when(self.path.as_ref().is_some_and(|path| path.is_absolute()), |bar| {
                    bar.child(button("vba-enable-and-trust", "xlsx.vba-banner-enable-and-trust", true))
                })
                .into_any_element(),
        )
    }

    fn enable_saved_workbook_vba(
        &mut self,
        remember: bool,
        window: &mut Window,
        cx: &mut Context<Self>,
    ) {
        if self.is_read_only()
            || !self.wb().panels.vba_project_available
            || self.wb().panels.vba_events.is_some()
        {
            return;
        }
        let Some(source) = self.source.clone() else {
            return;
        };
        let message = match saved_workbook_events(&source) {
            Ok(events) if !remember || self.path.as_ref().is_some_and(|p| trust::remember(p, &source)) => {
                self.start_workbook_vba_events(events, cx)
            }
            Ok(_) => text("xlsx.vba-trust-store-error").to_string(),
            Err(error) => error,
        };
        let saved_trust = remember
            && self.path.as_ref().is_some_and(|path| trust::recognizes(path, &source));
        if let Some(panel) = self.wb_mut().panels.vba_inspector.as_mut() {
            panel.saved_trust |= saved_trust;
            panel.output.update(cx, |output, cx| output.set_value(message.clone(), window, cx));
        }
        self.status = Some(message.into());
        cx.notify();
    }

    #[cold]
    fn start_trusted_workbook_vba(&mut self, cx: &mut Context<Self>) {
        if self.is_read_only() || self.wb().panels.vba_events.is_some() {
            return;
        }
        let Some((path, source)) = self.path.as_deref().zip(self.source.as_deref()) else {
            return;
        };
        if !trust::recognizes(path, source) {
            return;
        }
        let output = match saved_workbook_events(source) {
            Ok(events) => self.start_workbook_vba_events(events, cx),
            Err(error) => error,
        };
        self.status = Some(output.into());
        cx.notify();
    }

    fn toggle_saved_vba_trust(&mut self, window: &mut Window, cx: &mut Context<Self>) {
        let (Some(path), Some(source)) = (self.path.clone(), self.source.clone()) else {
            return;
        };
        let Some(panel) = self.wb_mut().panels.vba_inspector.as_mut() else {
            return;
        };
        panel.store_draft(cx);
        let revoke = panel.saved_trust;
        let output = panel.output.clone();
        let unchanged = panel.modules.iter().all(|module| {
            module.draft.is_none()
                && !module
                    .design
                    .as_ref()
                    .and_then(|design| design.as_ref().ok())
                    .is_some_and(|design| design.changed)
        });
        let message = if revoke {
            self.wb_mut().panels.vba_events = None;
            if trust::forget(&path) {
                text("xlsx.vba-trust-forgotten").to_string()
            } else {
                text("xlsx.vba-trust-store-error").to_string()
            }
        } else if !unchanged || self.is_read_only() {
            text("xlsx.vba-trust-save-first").to_string()
        } else {
            match saved_workbook_events(&source) {
                Ok(events) if trust::remember(&path, &source) => {
                    if self.wb().panels.vba_events.is_none() {
                        self.start_workbook_vba_events(events, cx)
                    } else {
                        text("xlsx.vba-trust-saved").to_string()
                    }
                }
                Ok(_) => text("xlsx.vba-trust-store-error").to_string(),
                Err(error) => error,
            }
        };
        if let Some(panel) = self.wb_mut().panels.vba_inspector.as_mut() {
            panel.saved_trust = trust::recognizes(&path, &source);
        }
        output.update(cx, |output, cx| output.set_value(message, window, cx));
        cx.notify();
    }

    fn apply_vba_event_drafts(&mut self, window: &mut Window, cx: &mut Context<Self>) {
        if self.is_read_only() {
            return;
        }
        let Some(source) = self.source.clone() else {
            return;
        };
        let state = self.wb_mut();
        let Some(events) = state.panels.vba_events.as_mut() else {
            return;
        };
        let Some(panel) = state.panels.vba_inspector.as_mut() else {
            return;
        };
        panel.store_draft(cx);
        let result = source
            .worksheet_vba_code_names()
            .map_err(|error| error.to_string())
            .and_then(|names| {
                events.apply_drafts(
                    &panel.modules,
                    &names,
                    panel.workbook_module,
                    &panel.automation,
                    panel.completions.reference_bindings(),
                )
            });
        let message = match result {
            Ok(()) => {
                panel.event_runtime = events.runtime.clone();
                panel.loaded = None;
                text("xlsx.vba-event-drafts-applied").to_string()
            }
            Err(error) => error,
        };
        panel.trace_display = false;
        panel
            .output
            .update(cx, |output, cx| output.set_value(message, window, cx));
        cx.notify();
    }

    pub(crate) fn vba_sheet_events_active(&self) -> bool {
        self.sheet_state()
            .and_then(|state| state.panels.vba_events.as_ref())
            .is_some_and(|events| events.has_change_handler() || events.runtime.has_worksheet_functions())
    }

    pub(crate) fn dispatch_vba_edit_events(
        &mut self,
        mut calculated: Vec<ibis_doc_model::SlideId>,
        mut changed: Option<SheetChangeTargets>,
        changes_first: bool,
        cx: &mut Context<Self>,
    ) {
        // Only an explicitly loaded project can supply worksheet functions.
        // Publish all caches before Calculate and Change observe the edit.
        if let Some(targets) = changed.as_ref()
            && let Some(mut events) = self.wb_mut().panels.vba_events.take()
        {
            events.runtime.set_selection(self.vba_current_selection());
            let result = events.calculate_grid_edits(&mut self.document, targets, &mut calculated);
            self.wb_mut().panels.vba_events = Some(events);
            if let Err(error) = result {
                self.status = Some(error.into());
                return;
            }
        }
        if changes_first && let Some(targets) = changed.take() {
            self.dispatch_vba_sheet_changes(targets, cx);
        }
        if !calculated.is_empty() {
            self.dispatch_vba_calculation(calculated, cx);
        }
        if let Some(changed) = changed {
            self.dispatch_vba_sheet_changes(changed, cx);
        }
    }

    pub(crate) fn dispatch_vba_sheet_changes(
        &mut self,
        targets: SheetChangeTargets,
        cx: &mut Context<Self>,
    ) {
        if !self.wb().panels.vba_events.as_deref().is_some_and(WorkbookEvents::has_change_handler) {
            return;
        }
        let Some(mut events) = self.wb_mut().panels.vba_events.take() else {
            return;
        };
        events.runtime.set_selection(self.vba_current_selection());
        let mut observer = targets.iter().any(|(worksheet, target)| {
            !target.is_empty() && events.has_change_handler_on(*worksheet)
        }).then(|| debugging::Observation::take(
            self.wb_mut().panels.vba_inspector.as_deref_mut(), debugging::LiveEvent::Change,
        )).flatten();
        let mut failure = None;
        for (worksheet, target) in targets {
            let result = if let Some(trace) = observer.as_mut().filter(|_| events.has_change_handler_on(worksheet)) {
                trace.dispatch(&mut events, &mut self.document, worksheet, target)
            } else {
                events.change(&mut self.document, worksheet, target)
            };
            if let Err(error) = result {
                self.status = Some(error.clone().into());
                failure = Some(error);
                break;
            }
        }
        self.apply_vba_selection(events.runtime.selection());
        self.wb_mut().panels.vba_events = Some(events);
        self.sync_shape_formulas(cx);
        if let Some(observer) = observer {
            observer.publish(failure.as_deref(), cx);
        }
    }

    pub(crate) fn vba_calculation_events_active(&self) -> bool {
        self.sheet_state()
            .and_then(|state| state.panels.vba_events.as_ref())
            .is_some_and(|events| {
                events.enabled
                    && ibis_doc_model::sheet_calc::worksheet_tabs(self.presentation())
                        .filter_map(|(id, _)| id).any(|id| events.has_calculation_handler(id))
            })
    }

    pub(crate) fn vba_calculation_targets(
        &self,
        commands: &[ibis_doc_model::Command],
    ) -> Vec<ibis_doc_model::SlideId> {
        use ibis_doc_model::{Command, SheetCommand, sheet_calc::worksheet_tabs};

        let Some(events) = self
            .sheet_state()
            .and_then(|state| state.panels.vba_events.as_ref())
        else {
            return Vec::new();
        };
        if !events.enabled {
            return Vec::new();
        }
        let all = commands
            .iter()
            .any(|command| matches!(command, Command::Sheet(SheetCommand::CalculateNow | SheetCommand::CalculateFullRebuild)));
        let explicit: std::collections::BTreeSet<_> = commands
            .iter()
            .filter_map(|command| match command {
                Command::Sheet(SheetCommand::CalculateSheet { sheet }) => Some(*sheet),
                _ => None,
            })
            .collect();
        if !all && explicit.is_empty() {
            return Vec::new();
        }
        worksheet_tabs(self.presentation())
            .filter_map(|(id, _)| id)
            .filter(|id| (all || explicit.contains(id)) && events.has_calculation_handler(*id))
            .collect()
    }

    pub(crate) fn dispatch_vba_calculation(
        &mut self,
        sheets: Vec<ibis_doc_model::SlideId>,
        cx: &mut Context<Self>,
    ) {
        let Some(mut events) = self.wb_mut().panels.vba_events.take() else {
            return;
        };
        events.runtime.set_selection(self.vba_current_selection());
        let mut observer = sheets.iter().any(|&sheet| events.has_calculation_handler(sheet))
            .then(|| debugging::Observation::take(
                self.wb_mut().panels.vba_inspector.as_deref_mut(), debugging::LiveEvent::Calculate,
            )).flatten();
        let mut failure = None;
        for sheet in sheets {
            let result = if let Some(trace) = observer.as_mut().filter(|_| events.has_calculation_handler(sheet)) {
                trace.dispatch(&mut events, &mut self.document, sheet, Vec::new())
            } else {
                events.calculation(&mut self.document, sheet)
            };
            if let Err(error) = result {
                self.status = Some(error.clone().into());
                failure = Some(error);
                break;
            }
        }
        if let Some(observer) = observer {
            observer.publish(failure.as_deref(), cx);
        }
        self.apply_vba_selection(events.runtime.selection());
        self.wb_mut().panels.vba_events = Some(events);
        self.sync_shape_formulas(cx);
    }

    pub(crate) fn dispatch_vba_pivot_updates(
        &mut self,
        targets: Vec<(ibis_doc_model::SlideId, String)>,
        cx: &mut Context<Self>,
    ) {
        if targets.is_empty() || self.is_read_only() {
            return;
        }
        let Some(mut events) = self.wb_mut().panels.vba_events.take() else {
            return;
        };
        events.runtime.set_selection(self.vba_current_selection());
        let active_slide = self.current_slide;
        let result = events.runtime.dispatch(
            &mut self.document,
            active_slide,
            WorkbookExecution::PivotUpdates(targets),
            &mut events.sheets,
            events.workbook.as_mut(),
            &mut events.enabled,
        );
        self.apply_vba_selection(events.runtime.selection());
        self.wb_mut().panels.vba_events = Some(events);
        if let Err(error) = result {
            self.status = Some(error.to_string().into());
        }
        self.sync_shape_formulas(cx);
        self.sync_peers(cx);
    }

    pub(crate) fn vba_current_selection(&self) -> Option<WorkbookSelection> {
        let (column, row) = self.current_cell()?;
        let areas = self.selected_ranges();
        (!areas.is_empty()).then_some(WorkbookSelection {
            goto_scroll: None,
            worksheet: self.current_slide,
            row,
            column,
            areas,
        })
    }

    pub(crate) fn apply_vba_selection(&mut self, selection: Option<WorkbookSelection>) {
        let Some(selection) = selection else { return };
        if selection.worksheet != self.current_slide {
            let Some(index) = self.presentation().slide_index(selection.worksheet) else {
                return;
            };
            self.set_current_slide(selection.worksheet);
            self.set_selection(Vec::new());
            self.list_scroll.scroll_to_item(index);
        }
        if Some(&selection) != self.vba_current_selection().as_ref() {
            if self.selected_ranges() != selection.areas {
                self.set_selected_ranges(&selection.areas);
            }
            let scroll = selection.goto_scroll;
            self.wb_mut().panels.vba_active_cell = (self.selection_anchor()
                != Some((selection.column, selection.row)))
            .then_some(selection);
            match scroll {
                Some(true) => self.scroll_range_to_origin(),
                Some(false) => {}
                None => self.scroll_cell_into_view(),
            }
        }
    }

    pub(crate) fn vba_selection_snapshot(&self) -> Option<Vec<ibis_doc_model::CellRange>> {
        if self.is_read_only() {
            return None;
        }
        if self.vba_is_recording() && !self.sheet_range_pick_active() {
            return Some(self.selected_ranges());
        }
        self.sheet_state()
            .and_then(|state| state.panels.vba_events.as_ref())
            .filter(|events| events.has_selection_handler(self.current_slide))
            .map(|_| self.selected_ranges())
    }

    pub(crate) fn track_vba_grid_selection(&mut self) {
        let before = self.vba_selection_snapshot();
        let worksheet = self.current_slide;
        if self.vba_is_recording()
            && let Some(before) = &before
        {
            self.remember_vba_recording_selection(before.clone());
        }
        if let Some(events) = self.wb_mut().panels.vba_events.as_mut() {
            events.grid_selection_before = before.map(|before| (worksheet, before));
        }
    }

    pub(crate) fn finish_vba_grid_selection(&mut self, cx: &mut Context<Self>) {
        let recorded_before = self.take_vba_recording_selection();
        let before = self
            .wb_mut()
            .panels
            .vba_events
            .as_mut()
            .and_then(|events| events.grid_selection_before.take())
            .filter(|(worksheet, _)| *worksheet == self.current_slide)
            .map(|(_, before)| before);
        self.dispatch_vba_selection_change(before.or(recorded_before), cx);
    }

    pub(crate) fn dispatch_vba_selection_change(
        &mut self,
        before: Option<Vec<ibis_doc_model::CellRange>>,
        cx: &mut Context<Self>,
    ) {
        let Some(before) = before else {
            return;
        };
        let Some(after) = self.vba_selection_snapshot() else {
            return;
        };
        if before != after && self.vba_is_recording() {
            self.record_vba_selection();
        }
        let Some(mut events) = self.wb_mut().panels.vba_events.take() else {
            return;
        };
        events.runtime.set_selection(self.vba_current_selection());
        let undo_before = self.document.undo_len();
        let active_slide = self.current_slide;
        let result = if !after.is_empty() && before != after && events.has_selection_handler(self.current_slide)
            && let Some(mut observer) = debugging::Observation::take(
                self.wb_mut().panels.vba_inspector.as_deref_mut(), debugging::LiveEvent::SelectionChange,
            )
        {
            let result = observer.dispatch(&mut events, &mut self.document, active_slide, after);
            observer.publish(result.as_ref().err().map(String::as_str), cx);
            result
        } else {
            events.selection(&mut self.document, active_slide, &before, after)
        };
        self.apply_vba_selection(events.runtime.selection());
        self.wb_mut().panels.vba_events = Some(events);
        if let Err(error) = result {
            self.status = Some(error.into());
        }
        if self.document.undo_len() != undo_before {
            self.sync_shape_formulas(cx);
            self.sync_peers(cx);
        }
    }

    pub(crate) fn dispatch_vba_sheet_activation(
        &mut self,
        worksheet: ibis_doc_model::SlideId,
        activated: bool,
        cx: &mut Context<Self>,
    ) {
        // Editor metadata follows selection even when macro events are disabled.
        if activated {
            let panels = &self.wb().panels;
            if let Some(panel) = panels.vba.as_ref().filter(|panel| panel.open) {
                panel.completions.set_active_sheet_tables(self.presentation(), worksheet);
            }
            if let Some(panel) = panels.vba_inspector.as_ref().filter(|panel| panel.open) {
                panel.completions.set_active_sheet_tables(self.presentation(), worksheet);
            }
        }
        if self.is_read_only() || self.presentation().slide(worksheet).is_none() {
            return;
        }
        let Some(mut events) = self.wb_mut().panels.vba_events.take() else {
            return;
        };
        events.runtime.set_selection(self.vba_current_selection());
        let undo_before = self.document.undo_len();
        let kind = if activated { debugging::LiveEvent::Activate } else { debugging::LiveEvent::Deactivate };
        let mut trace = events.has_handlers(worksheet, kind.procedures())
            .then(|| debugging::Observation::take(self.wb_mut().panels.vba_inspector.as_deref_mut(), kind)).flatten();
        let result = events.activation(&mut self.document, worksheet, activated, trace.as_mut());
        if let Some(trace) = trace {
            trace.publish(result.as_ref().err().map(String::as_str), cx);
        }
        self.apply_vba_selection(events.runtime.selection());
        self.wb_mut().panels.vba_events = Some(events);
        if let Err(error) = result {
            self.status = Some(error.into());
        }
        if self.document.undo_len() != undo_before {
            self.sync_shape_formulas(cx);
            self.sync_peers(cx);
        }
    }

    pub(crate) fn dispatch_vba_new_sheet(
        &mut self,
        worksheet: ibis_doc_model::SlideId,
        amend: bool,
        cx: &mut Context<Self>,
    ) {
        if self.is_read_only() || self.presentation().slide(worksheet).is_none() {
            return;
        }
        if !self.wb().panels.vba_events.as_ref().is_some_and(|events| {
            events.enabled
                && (events.has_application_events() || events
                    .workbook
                    .as_ref()
                    .is_some_and(|book| book.has_procedure("Workbook_NewSheet")))
        }) {
            return;
        }
        let Some(mut events) = self.wb_mut().panels.vba_events.take() else {
            return;
        };
        events.runtime.set_selection(self.vba_current_selection());
        let mut observer = debugging::Observation::take(
            self.wb_mut().panels.vba_inspector.as_deref_mut(), debugging::LiveEvent::Workbook(debugging::BookEvent::NewSheet),
        );
        let result = events.new_sheet(&mut self.document, worksheet, amend, observer.as_mut());
        if let Some(trace) = observer {
            trace.publish(result.as_ref().err().map(String::as_str), cx);
        }
        self.apply_vba_selection(events.runtime.selection());
        self.wb_mut().panels.vba_events = Some(events);
        if let Err(error) = result {
            self.status = Some(error.into());
        }
        self.sync_shape_formulas(cx);
        self.sync_peers(cx);
    }

    pub(crate) fn dispatch_confirmed_vba_sheet_delete(
        &mut self,
        worksheet: ibis_doc_model::SlideId,
        cx: &mut Context<Self>,
    ) -> bool {
        if self.is_read_only()
            || !self.sheet_group().is_empty()
            || !self.wb().panels.vba_events.as_ref().is_some_and(|events| {
                events.enabled
                    && (events.has_application_events() || events
                        .sheets
                        .get(&worksheet)
                        .is_some_and(|sheet| sheet.has_procedure(BEFORE_DELETE.0))
                        || events
                            .workbook
                            .as_ref()
                            .is_some_and(|book| book.has_procedure(BEFORE_DELETE.1)))
            })
        {
            return false;
        }
        let Some(mut events) = self.wb_mut().panels.vba_events.take() else {
            return false;
        };
        if let Some(state) = self.sheet_state_mut() {
            state.last_fill = None;
        }
        super::sheet_view::release_layouts();
        events.runtime.set_selection(self.vba_current_selection());
        let mut observer = debugging::Observation::take(
            self.wb_mut().panels.vba_inspector.as_deref_mut(), debugging::LiveEvent::BeforeDelete,
        );
        let result = events.confirmed_sheet_delete(&mut self.document, worksheet, observer.as_mut());
        if let Some(trace) = observer {
            trace.publish(result.as_ref().err().map(String::as_str), cx);
        }
        self.apply_vba_selection(events.runtime.selection());
        self.wb_mut().panels.vba_events = Some(events);
        match result {
            Ok(()) => {
                self.sync_shape_formulas(cx);
                self.sync_peers(cx);
            }
            Err(error) => self.status = Some(error.into()),
        }
        cx.notify();
        true
    }

    pub(crate) fn close_vba_workbook(&mut self, active: bool) {
        let selection = self.vba_current_selection();
        let sheet = self.current_slide;
        let active = active && !self.is_read_only();
        let panels = &mut self.wb_mut().panels;
        let Some(events) = panels.vba_events.take() else {
            return;
        };
        let mut manual = panels.vba_inspector.as_mut().and_then(|panel| panel.loaded.take());
        let runner = manual.as_mut().map(|(_, runner, _)| runner);
        if let Err(error) = events.close(&mut self.document, sheet, selection, active, runner) {
            log::warn!("Workbook close event: {error}");
        }
    }

    pub(crate) fn dispatch_vba_workbook_callback(
        &mut self,
        procedure: &'static str,
        argument: Option<bool>,
        cancel: Option<&mut bool>,
        cx: &mut Context<Self>,
    ) -> Result<(), String> {
        if self.is_read_only() {
            return Ok(());
        }
        let Some(mut events) = self.wb_mut().panels.vba_events.take() else {
            return Ok(());
        };
        let selection = self.vba_current_selection();
        events.runtime.set_selection(selection);
        let undo_before = self.document.undo_len();
        let mut observation = debugging::BookEvent::from_procedure(procedure)
            .filter(|_| events.has_handlers(self.current_slide, ("", procedure)))
            .and_then(|event| debugging::Observation::take(
                self.wb_mut().panels.vba_inspector.as_deref_mut(), debugging::LiveEvent::Workbook(event),
            ));
        if let Some(trace) = &mut observation {
            trace.record(&self.document, self.current_slide, &[]);
        }
        let active_slide = self.current_slide;
        let result = events.monitored_workbook_callback(
            &mut self.document, active_slide, procedure, argument, cancel,
            observation.as_mut().map(debugging::Observation::monitor),
        );
        if let Some(trace) = observation {
            trace.publish(result.as_ref().err().map(String::as_str), cx);
        }
        self.apply_vba_selection(events.runtime.selection());
        self.wb_mut().panels.vba_events = Some(events);
        if self.document.undo_len() != undo_before {
            self.sync_shape_formulas(cx);
            self.sync_peers(cx);
        }
        result
    }

    pub(crate) fn dispatch_vba_before_sheet_click(
        &mut self,
        action: SheetClickEvent,
        row: u32,
        column: u32,
        cx: &mut Context<Self>,
    ) -> bool {
        if self.is_read_only() {
            return false;
        }
        let Some(mut events) = self.wb_mut().panels.vba_events.take() else {
            return false;
        };
        events.runtime.set_selection(self.vba_current_selection());
        let undo_before = self.document.undo_len();
        let mut trace = events.has_handlers(self.current_slide, action.procedures())
            .then(|| debugging::Observation::take(
                self.wb_mut().panels.vba_inspector.as_deref_mut(), debugging::LiveEvent::Click(action),
            )).flatten();
        let active_slide = self.current_slide;
        let result = events.before_click(&mut self.document, active_slide, action, row, column, trace.as_mut());
        if let Some(trace) = trace {
            trace.publish(result.as_ref().err().map(String::as_str), cx);
        }
        self.apply_vba_selection(events.runtime.selection());
        self.wb_mut().panels.vba_events = Some(events);
        if self.document.undo_len() != undo_before {
            self.sync_shape_formulas(cx);
            self.sync_peers(cx);
        }
        match result {
            Ok(cancel) => cancel,
            Err(error) => {
                self.status = Some(error.into());
                cx.notify();
                false
            }
        }
    }

    fn move_inspected_form_site(&mut self, window: &mut Window, cx: &mut Context<Self>) {
        if self.is_read_only() {
            return;
        }
        let Some(panel) = self.wb_mut().panels.vba_inspector.as_mut() else {
            return;
        };
        let Some(module) = panel.modules.get_mut(panel.selected) else {
            return;
        };
        if module.read_only {
            return;
        }
        let Some(Ok(design)) = module.design.as_mut() else {
            return;
        };
        let left = panel.form_left.read(cx).value().trim().parse::<f64>();
        let top = panel.form_top.read(cx).value().trim().parse::<f64>();
        let result = match (left, top) {
            (Ok(left), Ok(top)) => design.move_site(panel.form_site, left, top),
            _ => Err(text("xlsx.vba-form-position-invalid").to_string()),
        };
        let message = match result {
            Ok(()) => {
                panel.select_site(panel.form_site, window, cx);
                text("xlsx.vba-form-position-changed")
            }
            Err(error) => error.into(),
        };
        panel
            .output
            .update(cx, |output, cx| output.set_value(message, window, cx));
        cx.notify();
    }

    fn move_inspected_form_tab_order(
        &mut self,
        direction: form::TabOrderDirection,
        window: &mut Window,
        cx: &mut Context<Self>,
    ) {
        if self.is_read_only() {
            return;
        }
        let Some(panel) = self.wb_mut().panels.vba_inspector.as_mut() else {
            return;
        };
        let Some(module) = panel.modules.get_mut(panel.selected) else {
            return;
        };
        if module.read_only {
            return;
        }
        let Some(Ok(design)) = module.design.as_mut() else {
            return;
        };
        let message = match design.move_tab_order(panel.form_site, direction) {
            Ok(()) => text("xlsx.vba-form-tab-order-changed"),
            Err(error) => error.into(),
        };
        panel
            .output
            .update(cx, |output, cx| output.set_value(message, window, cx));
        cx.notify();
    }

    fn set_inspected_form_site_flag(
        &mut self,
        flag: form::SiteFlag,
        enabled: bool,
        window: &mut Window,
        cx: &mut Context<Self>,
    ) {
        if self.is_read_only() {
            return;
        }
        let Some(panel) = self.wb_mut().panels.vba_inspector.as_mut() else {
            return;
        };
        let Some(module) = panel.modules.get_mut(panel.selected) else {
            return;
        };
        if module.read_only {
            return;
        }
        let Some(Ok(design)) = module.design.as_mut() else {
            return;
        };
        let message = match design.set_site_flag(panel.form_site, flag, enabled) {
            Ok(()) => text("xlsx.vba-form-site-flags-changed"),
            Err(error) => error.into(),
        };
        panel
            .output
            .update(cx, |output, cx| output.set_value(message, window, cx));
        cx.notify();
    }

    fn resize_inspected_form(&mut self, window: &mut Window, cx: &mut Context<Self>) {
        if self.is_read_only() {
            return;
        }
        let Some(panel) = self.wb_mut().panels.vba_inspector.as_mut() else {
            return;
        };
        let Some(module) = panel.modules.get_mut(panel.selected) else {
            return;
        };
        if module.read_only {
            return;
        }
        let Some(Ok(design)) = module.design.as_mut() else {
            return;
        };
        let width = panel.form_width.read(cx).value().trim().parse::<f64>();
        let height = panel.form_height.read(cx).value().trim().parse::<f64>();
        let result = match (width, height) {
            (Ok(width), Ok(height)) => design.resize(width, height),
            _ => Err(text("xlsx.vba-form-size-invalid").to_string()),
        };
        let message = match result {
            Ok(()) => {
                panel.select_site(panel.form_site, window, cx);
                text("xlsx.vba-form-size-changed")
            }
            Err(error) => error.into(),
        };
        panel
            .output
            .update(cx, |output, cx| output.set_value(message, window, cx));
        cx.notify();
    }

    fn rename_inspected_form_caption(&mut self, window: &mut Window, cx: &mut Context<Self>) {
        if self.is_read_only() {
            return;
        }
        let Some(panel) = self.wb_mut().panels.vba_inspector.as_mut() else {
            return;
        };
        let Some(module) = panel.modules.get_mut(panel.selected) else {
            return;
        };
        if module.read_only {
            return;
        }
        let Some(Ok(design)) = module.design.as_mut() else {
            return;
        };
        let caption = panel.form_caption.read(cx).value();
        let message = match design.rename_caption(caption.as_str()) {
            Ok(()) => text("xlsx.vba-form-caption-changed"),
            Err(error) => error.into(),
        };
        panel
            .output
            .update(cx, |output, cx| output.set_value(message, window, cx));
        cx.notify();
    }

    fn show_vba_references(&mut self, window: &mut Window, cx: &mut Context<Self>) {
        let references = self
            .source
            .as_ref()
            .ok_or_else(|| text("xlsx.vba-inspect-empty").to_string())
            .and_then(|source| {
                source
                    .workbook_vba_project(MAX_PROJECT_BYTES)
                    .map_err(|error| error.to_string())?
                    .ok_or_else(|| text("xlsx.vba-inspect-empty").to_string())
            })
            .and_then(|bytes| references::choices(&bytes));
        let message = match &references {
            Ok(entries) if entries.is_empty() => text("xlsx.vba-references-empty").to_string(),
            Ok(entries) => entries
                .iter()
                .enumerate()
                .map(|(index, entry)| format!("{}. {}", index + 1, entry.detail))
                .collect::<Vec<_>>()
                .join("\n"),
            Err(error) => format("xlsx.vba-inspect-error", &[("error", error)]).to_string(),
        };
        if let Some(panel) = self.wb_mut().panels.vba_inspector.as_mut() {
            panel.reference_choices = Some(references.unwrap_or_default());
            panel.selected_reference = None;
            panel
                .output
                .update(cx, |output, cx| output.set_value(message, window, cx));
            cx.notify();
        }
    }

    fn add_vba_reference(&mut self, window: &mut Window, cx: &mut Context<Self>) {
        let Some(panel) = self.wb().panels.vba_inspector.as_ref() else {
            return;
        };
        let edit = references::Edit::AddRegistered {
            name: panel.reference_name.read(cx).value().trim().to_string(),
            libid: panel.reference_libid.read(cx).value().trim().to_string(),
        };
        self.save_vba_project_copy(ProjectCopyEdit::Reference(edit), window, cx);
    }

    fn check_vba_reference_resolution(&mut self, window: &mut Window, cx: &mut Context<Self>) {
        let Some(panel) = self.wb().panels.vba_inspector.as_ref() else {
            return;
        };
        let Some(source) = self.source.clone() else {
            return;
        };
        let output = panel.output.downgrade();
        cx.spawn_in(window, async move |_, cx| {
            let result = cx.background_executor().spawn(async move {
                let bytes = source.workbook_vba_project(MAX_PROJECT_BYTES)
                    .map_err(|error| error.to_string())?
                    .ok_or("The workbook has no embedded VBA project")?;
                references::resolution_report(&bytes)
            }).await;
            let _ = cx.update(|window, cx| {
                let message = match result {
                    Ok(entries) if entries.is_empty() => text("xlsx.vba-references-empty").to_string(),
                    Ok(entries) => entries.into_iter().map(|(name, status)| {
                        format!("{name} — {}", text(status))
                    }).collect::<Vec<_>>().join("\n"),
                    Err(error) => format("xlsx.vba-inspect-error", &[("error", &error)]).to_string(),
                };
                let _ = output.update(cx, |field, cx| field.set_value(message, window, cx));
            });
        }).detach();
    }

    fn browse_vba_reference_types(&mut self, window: &mut Window, cx: &mut Context<Self>) {
        let Some(panel) = self.wb().panels.vba_inspector.as_ref() else {
            return;
        };
        let index = panel.selected_reference;
        let Some(source) = self.source.clone() else {
            return;
        };
        let type_name = panel.reference_type.read(cx).value().trim().to_owned();
        let output = panel.output.downgrade();
        let completion = std::rc::Rc::downgrade(&panel.completions);
        cx.spawn_in(window, async move |_, cx| {
            let result = cx
                .background_executor()
                .spawn(async move {
                    let project = source
                        .workbook_vba_project(MAX_PROJECT_BYTES)
                        .map_err(|error| error.to_string())?
                        .ok_or("The workbook has no embedded VBA project")?;
                    references::inspect_registered_types(&project, index, &type_name)
                })
                .await;
            let _ = cx.update(|window, cx| {
                let message = match result {
                    Ok(result) => {
                        if let Some(catalog) = result.catalog_type
                            && let Some(completion) = completion.upgrade()
                        {
                            completion.add_reference_types(std::iter::once(catalog).chain(result.related));
                        }
                        result.message
                    }
                    Err(error) => {
                        format("xlsx.vba-inspect-error", &[("error", &error)]).to_string()
                    }
                };
                if let Some(output) = output.upgrade() {
                    output.update(cx, |output, cx| output.set_value(message, window, cx));
                }
            });
        })
        .detach();
    }

    pub(crate) fn vba_inspector_panel(&self, cx: &mut Context<Self>) -> Option<SidebarPanel> {
        let panel = self.wb().panels.vba_inspector.as_ref()?;
        if !panel.open {
            return None;
        }
        if let Some(form) = &panel.debug_form {
            return Some(form.panel(None, cx));
        }
        if let Some(form) = &panel.live {
            return Some(live_form::panel(form, cx));
        }
        if let Some(current) = panel.inline_modeless_form()
            && let Some(form) = panel.modeless_forms.get(&current)
        {
            return Some(form.panel(Some((current, &panel.modeless_forms)), cx));
        }
        let mut body = v_flex().gap_2();
        body = body.children(
            panel
                .debug_input
                .as_ref()
                .map(|prompt| prompt.render(debugging::reply_to_input, cx)),
        );
        body = body.children(
            panel
                .debug_message
                .as_ref()
                .map(|prompt| prompt.render(debugging::reply_to_message, cx)),
        );
        if let Some(status) = &panel.status {
            body = body.child(status.clone());
        } else {
            let module_selector = panel.docked.then(|| {
                let items = panel
                    .modules
                    .iter()
                    .enumerate()
                    .map(|(index, module)| {
                        DropdownItem::new(module.name.clone()).on_select(std::rc::Rc::new(
                            move |this, window, cx| {
                                if let Some(panel) = this.wb_mut().panels.vba_inspector.as_mut() {
                                    panel.select_module(index, window, cx);
                                }
                                cx.notify();
                            },
                        ))
                    })
                    .collect();
                Dropdown::new(
                    "vba-inspect-module",
                    panel.modules[panel.selected].name.clone(),
                    items,
                    &cx.entity().downgrade(),
                )
                .button_width(px(160.))
            });
            let module = &panel.modules[panel.selected];
            let read_only = module.read_only || self.is_read_only();
            body = body
                .child(
                    div()
                        .flex()
                        .items_center()
                        .flex_wrap()
                        .gap_2()
                        .children(module_selector)
                        .when(!panel.form_canvas.in_front && matches!(module.design, Some(Ok(_))), |row| {
                            row.child(crate::shell::chrome::action_button("vba-view-form-designer")
                                .label(text("xlsx.vba-view-form-designer"))
                                .on_click(cx.listener(|editor, _, window, cx| {
                                    editor.show_selected_form_designer(window, cx);
                                })))
                        })
                        .child(
                            crate::shell::chrome::action_button("vba-code-complete")
                                .label(text("xlsx.vba-show-completions"))
                                .disabled(read_only)
                                .on_click(cx.listener(|this, _, window, cx| {
                                    this.show_vba_completions(window, cx)
                                })),
                        )
                        .child(
                            crate::shell::chrome::action_button("vba-code-search")
                                .label(text("xlsx.vba-find-code"))
                                .on_click(cx.listener(|this, _, window, cx| {
                                    this.search_vba_code(window, cx)
                                })),
                        )
                        .child(
                            crate::shell::chrome::action_button("vba-open-project-search")
                                .label(text("xlsx.vba-search-project"))
                                .on_click(cx.listener(|this, _, window, cx| {
                                    this.toggle_vba_project_search(window, cx);
                                })),
                        )
                        .child(
                            crate::shell::chrome::action_button("vba-inspector-procedure-outline")
                                .label(text("xlsx.vba-go-to-procedure"))
                                .dropdown_menu({
                                    let code = panel.code.clone();
                                    let owner = cx.entity().downgrade();
                                    move |menu, window, cx| {
                                        let items =
                                            crate::vba_editor::procedure_outline_entries(&code, cx);
                                        crate::shell::chrome::fill_menu(
                                            menu.min_w(px(180.)),
                                            &items,
                                            &owner,
                                            window,
                                            cx,
                                        )
                                    }
                                }),
                        )
                        .child(
                            crate::shell::chrome::action_button("vba-insert-module-copy")
                                .label(text("xlsx.vba-insert-module-copy"))
                                .disabled(self.is_read_only() || panel.debug_run.is_some())
                                .dropdown_menu({
                                    let owner = cx.entity().downgrade();
                                    let removable = panel.modules.get(panel.selected)
                                        .filter(|module| {
                                            !module.read_only
                                                && matches!(module.kind, ModuleKind::Standard | ModuleKind::Class)
                                        })
                                        .map(|module| module.name.clone());
                                    move |menu, window, cx| {
                                        let mut items: Vec<_> = [
                                            (
                                                "xlsx.vba-insert-standard-module",
                                                ModuleKind::Standard,
                                            ),
                                            ("xlsx.vba-insert-class-module", ModuleKind::Class),
                                        ]
                                        .into_iter()
                                        .map(|(key, kind)| {
                                            crate::shell::chrome::MenuItem::tr(key)
                                                .on(move |this, window, cx| {
                                                    this.save_vba_project_copy(
                                                        ProjectCopyEdit::InsertModule(kind),
                                                        window,
                                                        cx,
                                                    )
                                                })
                                                .into()
                                        })
                                        .collect();
                                        if let Some(name) = removable.clone() {
                                            items.push(
                                                crate::shell::chrome::MenuItem::tr("xlsx.vba-remove-module-copy")
                                                    .on(move |this, window, cx| {
                                                        this.save_vba_project_copy(
                                                            ProjectCopyEdit::RemoveModule(name.clone()),
                                                            window,
                                                            cx,
                                                        )
                                                    })
                                                    .into(),
                                            );
                                        }
                                        crate::shell::chrome::fill_menu(
                                            menu.min_w(px(230.)),
                                            &items,
                                            &owner,
                                            window,
                                            cx,
                                        )
                                    }
                                }),
                        )
                        .child(
                            crate::shell::chrome::action_button("vba-inspector-definition")
                                .label(text("xlsx.vba-go-to-definition"))
                                .on_click(cx.listener(|this, _, window, cx| {
                                    this.jump_to_inspected_definition(window, cx);
                                })),
                        )
                        .child(
                            crate::shell::chrome::action_button("vba-import-source-module")
                                .label(text("xlsx.vba-import-source-module"))
                                .disabled(self.is_read_only() || panel.debug_run.is_some())
                                .on_click(cx.listener(|this, _, window, cx| {
                                    this.import_vba_module(window, cx);
                                })),
                        )
                        .when(panel.modules[panel.selected].kind == ModuleKind::Document, |row| {
                            row.child(
                                crate::shell::chrome::action_button("vba-debug-event-on-copy")
                                    .label(text("xlsx.vba-debug-event-on-copy"))
                                    .disabled(self.is_read_only() || panel.debug_run.is_some() || panel.live.is_some())
                                    .dropdown_menu({
                                        let owner = cx.entity().downgrade();
                                        move |menu, window, cx| {
                                            use debugging::LiveEvent;
                                            let items: Vec<_> = [
                                                ("xlsx.vba-debug-change-on-copy", LiveEvent::Change),
                                                ("xlsx.vba-debug-selection-on-copy", LiveEvent::SelectionChange),
                                                ("xlsx.vba-debug-double-on-copy", LiveEvent::Click(SheetClickEvent::Double)),
                                                ("xlsx.vba-debug-right-on-copy", LiveEvent::Click(SheetClickEvent::Right)),
                                                ("xlsx.vba-debug-calculate-on-copy", LiveEvent::Calculate),
                                                ("xlsx.vba-debug-activate-on-copy", LiveEvent::Activate),
                                                ("xlsx.vba-debug-deactivate-on-copy", LiveEvent::Deactivate),
                                                ("xlsx.vba-debug-book-open", LiveEvent::Workbook(debugging::BookEvent::Open)),
                                                ("xlsx.vba-debug-book-activate", LiveEvent::Workbook(debugging::BookEvent::Activate)),
                                                ("xlsx.vba-debug-book-deactivate", LiveEvent::Workbook(debugging::BookEvent::Deactivate)),
                                                ("xlsx.vba-debug-new-sheet", LiveEvent::Workbook(debugging::BookEvent::NewSheet)),
                                                ("xlsx.vba-debug-before-delete", LiveEvent::BeforeDelete),
                                                ("xlsx.vba-debug-before-close", LiveEvent::Workbook(debugging::BookEvent::BeforeClose)),
                                                ("xlsx.vba-debug-before-print", LiveEvent::Workbook(debugging::BookEvent::BeforePrint)),
                                                ("xlsx.vba-debug-before-save", LiveEvent::Workbook(debugging::BookEvent::BeforeSave)),
                                                ("xlsx.vba-debug-before-save-as", LiveEvent::Workbook(debugging::BookEvent::BeforeSaveAs)),
                                                ("xlsx.vba-debug-after-save", LiveEvent::Workbook(debugging::BookEvent::AfterSave)),
                                                ("xlsx.vba-debug-after-save-failed", LiveEvent::Workbook(debugging::BookEvent::AfterFailedSave)),
                                            ].into_iter().map(|(key, event)| {
                                                crate::shell::chrome::MenuItem::tr(key)
                                                    .on(move |this, window, cx| {
                                                        this.debug_inspected_event_on_copy(event, window, cx);
                                                    }).into()
                                            }).collect();
                                            crate::shell::chrome::fill_menu(menu.min_w(px(230.)), &items, &owner, window, cx)
                                        }
                                    }),
                            )
                            .child(
                                crate::shell::chrome::action_button("vba-debug-event-and-apply")
                                    .label(text("xlsx.vba-debug-event-and-apply"))
                                    .disabled(self.is_read_only() || panel.debug_run.is_some()
                                        || panel.live.is_some() || self.wb().panels.vba_events.is_none())
                                    .dropdown_menu({
                                        let owner = cx.entity().downgrade();
                                        move |menu, window, cx| {
                                            use debugging::LiveEvent;
                                            let items: Vec<_> = [
                                                ("xlsx.vba-debug-change-and-apply", LiveEvent::Change),
                                                ("xlsx.vba-debug-selection-and-apply", LiveEvent::SelectionChange),
                                                ("xlsx.vba-debug-calculate-and-apply", LiveEvent::Calculate),
                                            ].into_iter().map(|(key, event)| {
                                                crate::shell::chrome::MenuItem::tr(key)
                                                    .on(move |this, window, cx| {
                                                        this.debug_inspected_event_and_apply(event, window, cx);
                                                    }).into()
                                            }).collect();
                                            crate::shell::chrome::fill_menu(menu.min_w(px(230.)), &items, &owner, window, cx)
                                        }
                                    }),
                            )
                            .child(
                                crate::shell::chrome::action_button("vba-trace-live-change")
                                    .label(text(if panel.live_event_trace.is_some() {
                                        "xlsx.vba-live-event-pending"
                                    } else {
                                        "xlsx.vba-live-event-next"
                                    }))
                                    .disabled(self.is_read_only() || self.wb().panels.vba_events.is_none() || panel.debug_run.is_some())
                                    .dropdown_menu({
                                        let owner = cx.entity().downgrade();
                                        move |menu, window, cx| {
                                            use debugging::LiveEvent;
                                            let events = [
                                                ("xlsx.vba-live-change-trace-next", Some(LiveEvent::Change)),
                                                ("xlsx.vba-live-selection-next", Some(LiveEvent::SelectionChange)),
                                                ("xlsx.vba-live-calculate-next", Some(LiveEvent::Calculate)),
                                                ("xlsx.vba-live-activate-next", Some(LiveEvent::Activate)),
                                                ("xlsx.vba-live-deactivate-next", Some(LiveEvent::Deactivate)),
                                                ("xlsx.vba-live-new-sheet", Some(LiveEvent::Workbook(debugging::BookEvent::NewSheet))),
                                                ("xlsx.vba-live-before-delete", Some(LiveEvent::BeforeDelete)),
                                                ("xlsx.vba-live-before-close", Some(LiveEvent::Workbook(debugging::BookEvent::BeforeClose))),
                                                ("xlsx.vba-live-before-print", Some(LiveEvent::Workbook(debugging::BookEvent::BeforePrint))),
                                                ("xlsx.vba-live-before-save", Some(LiveEvent::Workbook(debugging::BookEvent::BeforeSave))),
                                                ("xlsx.vba-live-after-save", Some(LiveEvent::Workbook(debugging::BookEvent::AfterSave))),
                                                ("xlsx.vba-live-double-next", Some(LiveEvent::Click(SheetClickEvent::Double))),
                                                ("xlsx.vba-live-right-next", Some(LiveEvent::Click(SheetClickEvent::Right))),
                                                ("xlsx.vba-live-event-cancel", None),
                                            ];
                                            let mut items: Vec<_> = events.into_iter().map(|(key, event)| {
                                                crate::shell::chrome::MenuItem::tr(key)
                                                    .on(move |this, window, cx| {
                                                        this.set_live_event_trace(event, window, cx);
                                                    }).into()
                                            }).collect();
                                            if cfg!(any(windows, target_os = "macos")) {
                                                let breaks = events.into_iter().filter_map(|(key, event)| {
                                                    let event = event?;
                                                    let (sheet, book) = event.procedures();
                                                    let label = if sheet.is_empty() { book.to_owned() } else { format!("{sheet} / {book}") };
                                                    Some(crate::shell::chrome::MenuItem::new(key, label)
                                                        .on(move |this, window, cx| {
                                                            this.arm_live_callback(Some(event), Some(debugging::pause_live_event), window, cx);
                                                        }).into())
                                                }).collect();
                                                items.insert(0, crate::shell::chrome::Submenu::tr("xlsx.vba-live-break-next", "pause", breaks).into());
                                            }
                                            crate::shell::chrome::fill_menu(menu.min_w(px(230.)), &items, &owner, window, cx)
                                        }
                                    }),
                            )
                        })
                        .child(
                            crate::shell::chrome::action_button("vba-import-sql-schema")
                                .label(text("xlsx.vba-import-sql-schema"))
                                .on_click(cx.listener(|this, _, window, cx| {
                                    this.import_vba_sql_schema(window, cx);
                                })),
                        )
                        .when(panel.schema_task.is_some() || panel.completions.has_external_sql_schema(), |row| {
                            row.child(
                                crate::shell::chrome::action_button("vba-clear-sql-schema")
                                    .label(text("xlsx.vba-clear-sql-schema"))
                                    .on_click(cx.listener(|this, _, _, cx| {
                                        if let Some(panel) = this.wb_mut().panels.vba_inspector.as_mut() {
                                            panel.schema_picker = None;
                                            panel.schema_task = None;
                                            panel.completions.set_external_sql_schema(Default::default());
                                            cx.notify();
                                        }
                                    })),
                            )
                        })
                        .when(panel.modules[panel.selected].kind.source_extension().is_some(), |row| {
                            row.child(
                                crate::shell::chrome::action_button("vba-export-source-module")
                                    .label(text("xlsx.vba-export-source-module"))
                                    .disabled(panel.debug_run.is_some())
                                    .on_click(cx.listener(|this, _, window, cx| {
                                        this.export_vba_module(window, cx);
                                    })),
                            )
                        })
                        .when(!panel.docked, |row| {
                            row.child(
                                crate::shell::chrome::action_button("vba-project-explorer-side")
                                    .label(text(if panel.explorer_right {
                                        "xlsx.vba-project-move-left"
                                    } else {
                                        "xlsx.vba-project-move-right"
                                    }))
                                    .on_click(cx.listener(|this, _, window, cx| {
                                        if let Some(panel) = this.wb_mut().panels.vba_inspector.as_mut() {
                                            panel.explorer_right = !panel.explorer_right;
                                            panel.workspace.move_explorer(
                                                panel.explorer_right, window, cx,
                                            );
                                            crate::shell::settings::set(
                                                EXPLORER_SIDE,
                                                if panel.explorer_right { "right" } else { "left" },
                                            );
                                            cx.notify();
                                        }
                                    })),
                            )
                            .child(
                                crate::shell::chrome::action_button("vba-reset-workspace-layout")
                                    .label(text("xlsx.vba-reset-workspace-layout"))
                                    .on_click(cx.listener(|this, _, window, cx| {
                                        if let Some(panel) = this.wb_mut().panels.vba_inspector.as_mut() {
                                            panel.workspace = workspace::Workspace::reset_layout(
                                                &panel.code, &panel.output, window, cx,
                                            );
                                            cx.notify();
                                        }
                                    })),
                            )
                        })
                        .child(
                            crate::shell::chrome::action_button("vba-inspector-placement")
                                .label(text(if panel.docked {
                                    "xlsx.vba-float"
                                } else {
                                    "xlsx.vba-dock-right"
                                }))
                                .on_click(cx.listener(|this, _, _, cx| {
                                    if let Some(panel) = this.wb_mut().panels.vba_inspector.as_mut()
                                    {
                                        panel.docked = !panel.docked;
                                        if panel.docked {
                                            panel.workspace.redock_all(cx);
                                        }
                                        crate::shell::settings::set(
                                            PROJECT_PLACEMENT,
                                            if panel.docked { "docked" } else { "floating" },
                                        );
                                        cx.notify();
                                    }
                                })),
                        ),
                )
                .children(
                    panel
                        .project_search
                        .as_ref()
                        .map(|search| search.render(&panel.modules, cx)),
                )
                .child(
                    crate::shell::chrome::action_button("vba-references")
                        .label(text("xlsx.vba-references"))
                        .on_click(
                            cx.listener(|this, _, window, cx| this.show_vba_references(window, cx)),
                        ),
                )
                .child(text("xlsx.vba-procedure"))
                .child(crate::shell::chrome::text_field(&panel.procedure).full_width())
                .child(debugging::toolbar(panel, self.is_read_only(), cx))
                .children(
                    panel.debug_expression.as_ref()
                        .filter(|_| panel.debug_run.as_ref().is_some_and(|run| run.paused)
                            && !panel.workspace.output_is_detached(cx))
                        .map(|expression| expression.render(cx, debugging::evaluate_expression)),
                )
                .child(if panel.form_canvas.in_front
                    && let Some(Ok(design)) = &module.design
                {
                    v_flex().gap_2()
                        .child(crate::shell::chrome::action_button("vba-view-form-code")
                            .label(text("xlsx.vba-view-form-code"))
                            .on_click(cx.listener(|editor, _, window, cx| editor.show_selected_form_code(window, cx))))
                        .child(form_canvas::render(panel, design, read_only, cx))
                } else {
                    panel.code_workspace(read_only, self.wb().panels.vba_events.as_deref(), cx)
                })
                .children(
                    panel
                        .diagnostic_locations
                        .iter()
                        .filter_map(|&(index, range)| {
                            let name = &panel.modules.get(index)?.name;
                            Some(
                                crate::shell::chrome::action_button((
                                    "vba-diagnostic-location",
                                    index,
                                ))
                                .label(format!("{}:{}:{}", name, range.line, range.column))
                                .on_click(cx.listener(
                                    move |this, _, window, cx| {
                                        this.jump_to_vba_diagnostic(index, window, cx);
                                    },
                                )),
                            )
                        }),
                );
        }
        if let Some(choices) = &panel.reference_choices
            && !self.is_read_only()
            && !panel.modules.is_empty()
        {
            let selected = panel
                .selected_reference
                .and_then(|index| choices.get(index));
            let no_selection = text("xlsx.vba-reference-select");
            let item = |name, index| {
                DropdownItem::new(name)
                    .checked(panel.selected_reference == index)
                    .on_select(std::rc::Rc::new(move |this, _, cx| {
                        if let Some(panel) = this.wb_mut().panels.vba_inspector.as_mut() {
                            panel.selected_reference = index;
                            cx.notify();
                        }
                    }))
            };
            let items = std::iter::once(item(no_selection.clone(), None))
                .chain(choices.iter().enumerate().map(|(index, choice)| {
                    item(SharedString::from(choice.name.clone()), Some(index))
                }))
                .collect();
            let choice_label = selected.map_or(no_selection, |choice| choice.name.clone().into());
            body = body
                .child(text("xlsx.vba-reference-name"))
                .child(crate::shell::chrome::text_field(&panel.reference_name).full_width())
                .child(text("xlsx.vba-reference-libid"))
                .child(crate::shell::chrome::text_field(&panel.reference_libid).full_width())
                .child(
                    crate::shell::chrome::action_button("vba-reference-add")
                        .label(text("xlsx.vba-reference-add"))
                        .on_click(
                            cx.listener(|this, _, window, cx| this.add_vba_reference(window, cx)),
                        ),
                )
                .child(
                    Dropdown::new(
                        "vba-reference-picker",
                        choice_label,
                        items,
                        &cx.entity().downgrade(),
                    )
                    .fill_width(),
                )
                .child(
                    crate::shell::chrome::action_button("vba-reference-check-resolution")
                        .label(text("xlsx.vba-reference-check-resolution"))
                        .on_click(cx.listener(|this, _, window, cx| {
                            this.check_vba_reference_resolution(window, cx)
                        })),
                );
            let edits: [(_, fn(usize) -> references::Edit, _); 3] = [
                (
                    "vba-reference-move-up",
                    references::Edit::MoveUp,
                    selected.is_some_and(|choice| choice.move_up),
                ),
                (
                    "vba-reference-move-down",
                    references::Edit::MoveDown,
                    selected.is_some_and(|choice| choice.move_down),
                ),
                (
                    "vba-reference-remove",
                    references::Edit::Remove,
                    selected.is_some_and(|choice| choice.remove),
                ),
            ];
            for (key, edit, enabled) in edits {
                let index = panel.selected_reference.filter(|_| enabled);
                body = body.child(
                    crate::shell::chrome::action_button(key)
                        .label(text(&format!("xlsx.{key}")))
                        .disabled(index.is_none())
                        .on_click(cx.listener(move |this, _, window, cx| {
                            if let Some(index) = index {
                                this.save_vba_project_copy(
                                    ProjectCopyEdit::Reference(edit(index)),
                                    window,
                                    cx,
                                );
                            }
                        })),
                );
            }
        }
        if let Some(choices) = &panel.reference_choices
            && !self.is_read_only()
        {
            let cannot_browse = panel
                .selected_reference
                .and_then(|index| choices.get(index))
                .is_some_and(|choice| !choice.browse);
            body = body
                .child(text("xlsx.vba-reference-type-name"))
                .child(crate::shell::chrome::text_field(&panel.reference_type).full_width())
                .child(
                    crate::shell::chrome::action_button("vba-reference-types")
                        .label(text(if cfg!(windows) {
                            "xlsx.vba-reference-types"
                        } else {
                            "xlsx.vba-reference-portable-enums"
                        }))
                        .disabled(cannot_browse)
                        .on_click(cx.listener(|this, _, window, cx| {
                            this.browse_vba_reference_types(window, cx)
                        })),
                );
        }
        if let Some(module) = panel.modules.get(panel.selected) {
            if let Some(Ok(design)) = &module.design
                && design.caption().is_some()
            {
                body = body
                    .child(text("xlsx.vba-form-caption"))
                    .child(crate::shell::chrome::text_field(&panel.form_caption).full_width())
                    .child(
                        action_bar().action(
                            ActionDefinition::new(
                                "vba-form-rename-caption",
                                "",
                                ActionButtonKind::Normal,
                            )
                            .label(text("xlsx.vba-form-rename-caption"))
                            .no_submit()
                            .disabled(self.is_read_only() || module.read_only)
                            .on_click(cx.listener(
                                |this, _, window, cx| {
                                    this.rename_inspected_form_caption(window, cx)
                                },
                            )),
                        ),
                    );
            }
            if let Some(Ok(design)) = &module.design {
                if !self.is_read_only() && !module.read_only && design.font().is_some() {
                    body = body.child(panel.form_font_editor.render(&module.name, None, &panel.output, cx));
                }
                let name = module.name.clone();
                let modal = !design.modeless_by_default;
                body = body.child(crate::shell::chrome::checkbox_button(
                    "vba-form-show-modal",
                    text("xlsx.vba-form-show-modal"),
                    modal,
                    self.is_read_only() || module.read_only,
                    cx.listener(move |this, _, window, cx| {
                        this.save_vba_project_copy(ProjectCopyEdit::FormShowModal(name.clone(), !modal), window, cx);
                    }),
                ));
                body = body.child(
                    crate::shell::chrome::action_button("vba-show-form")
                        .label(text("xlsx.vba-show-form"))
                        .disabled(self.is_read_only())
                        .on_click(cx.listener(|this, _, window, cx| {
                            this.show_inspected_vba_form(window, cx)
                        })),
                );
                if panel.hidden_forms.contains_key(&module.name.to_lowercase()) {
                    body = body.child(
                        crate::shell::chrome::action_button("vba-unload-hidden-form")
                            .label(text("xlsx.vba-unload-hidden-form"))
                            .disabled(self.is_read_only())
                            .on_click(cx.listener(|this, _, window, cx| {
                                this.unload_hidden_vba_form(window, cx)
                            })),
                    );
                }
                body = body.child(
                    crate::shell::chrome::action_button("vba-form-toolbox")
                        .label(text("xlsx.vba-form-toolbox"))
                        .disabled(
                            self.is_read_only()
                                || module.read_only
                                || module.form_objects.is_none(),
                        )
                        .dropdown_menu({
                            let name = module.name.clone();
                            let owner = cx.entity().downgrade();
                            move |menu, window, cx| {
                                let items: Vec<_> = FORM_TOOLBOX
                                    .iter()
                                    .map(|&(control, key)| {
                                        let name = name.clone();
                                        crate::shell::chrome::MenuItem::new(
                                            key,
                                            text(&format!("xlsx.{key}")),
                                        )
                                        .on(move |this, window, cx| {
                                            this.save_vba_project_copy(
                                                ProjectCopyEdit::EditFormControls(
                                                    name.clone(),
                                                    form::ControlEdit::Append(control),
                                                ),
                                                window,
                                                cx,
                                            );
                                        })
                                        .into()
                                    })
                                    .collect();
                                crate::shell::chrome::fill_menu(
                                    menu.min_w(px(240.)),
                                    &items,
                                    &owner,
                                    window,
                                    cx,
                                )
                            }
                        }),
                );
            }
            if let Some(Ok(design)) = &module.design {
                body = body.children(form_cycle_checkbox(
                    &module.name,
                    design,
                    form::CycleTarget::UserForm,
                    "vba-form-cycle",
                    self.is_read_only() || module.read_only,
                    cx,
                ));
            }
            if let Some(Ok(design)) = &module.design
                && design.displayed_size().is_some()
            {
                body = body
                    .child(text("xlsx.vba-form-size"))
                    .child(
                        gpui_kit::component::h_flex()
                            .gap_2()
                            .child(crate::shell::chrome::text_field(&panel.form_width))
                            .child(crate::shell::chrome::text_field(&panel.form_height)),
                    )
                    .child(
                        action_bar().action(
                            ActionDefinition::new("vba-form-resize", "", ActionButtonKind::Normal)
                                .label(text("xlsx.vba-form-resize"))
                                .no_submit()
                                .disabled(self.is_read_only() || module.read_only)
                                .on_click(cx.listener(|this, _, window, cx| {
                                    this.resize_inspected_form(window, cx)
                                })),
                        ),
                    );
            }
            if !panel.form_canvas.in_front
                && let Some(Ok(design)) = &module.design
            {
                body = body.child(form_canvas::render(panel, design, self.is_read_only() || module.read_only, cx));
            }
            match &module.design {
                Some(Ok(design)) if !design.sites.is_empty() => {
                    let display = |site: &form::Site| {
                        format!(
                            "{}{} ({})",
                            "  ".repeat(usize::from(site.depth)),
                            site.name,
                            site.kind
                        )
                    };
                    let items = design
                        .sites
                        .iter()
                        .enumerate()
                        .map(|(index, site)| {
                            DropdownItem::new(display(site)).on_select(std::rc::Rc::new(
                                move |this, window, cx| {
                                    if let Some(panel) = this.wb_mut().panels.vba_inspector.as_mut()
                                    {
                                        panel.select_site(index, window, cx);
                                        cx.notify();
                                    }
                                },
                            ))
                        })
                        .collect();
                    body = body
                        .child(text("xlsx.vba-form-controls"))
                        .child(
                            Dropdown::new(
                                "vba-form-control",
                                display(&design.sites[panel.form_site]),
                                items,
                                &cx.entity().downgrade(),
                            )
                            .button_width(px(260.)),
                        )
                        .child(text("xlsx.vba-form-position"))
                        .child(
                            gpui_kit::component::h_flex()
                                .gap_2()
                                .child(crate::shell::chrome::text_field(&panel.form_left))
                                .child(crate::shell::chrome::text_field(&panel.form_top)),
                        )
                        .child(
                            action_bar().action(
                                ActionDefinition::new(
                                    "vba-form-move-control",
                                    "",
                                    ActionButtonKind::Normal,
                                )
                                .label(text("xlsx.vba-form-move-control"))
                                .no_submit()
                                .disabled(
                                    self.is_read_only()
                                        || module.read_only
                                        || design.position(panel.form_site).is_none(),
                                )
                                .on_click(cx.listener(
                                    |this, _, window, cx| this.move_inspected_form_site(window, cx),
                                )),
                            ),
                        )
                        .child(
                            crate::shell::chrome::action_button("vba-form-remove-control")
                                .label(text("xlsx.vba-form-remove-control"))
                                .disabled(
                                    self.is_read_only()
                                        || module.read_only
                                        || module.form_objects.is_none()
                                        || !design.removable_site(panel.form_site),
                                )
                                .on_click(cx.listener({
                                    let form = module.name.clone();
                                    let site = design.sites[panel.form_site].name.clone();
                                    move |this, _, window, cx| {
                                        this.save_vba_project_copy(
                                            ProjectCopyEdit::EditFormControls(
                                                form.clone(),
                                                form::ControlEdit::Remove(site.clone()),
                                            ),
                                            window,
                                            cx,
                                        );
                                    }
                                })),
                        );
                    let site = &design.sites[panel.form_site];
                    if !self.is_read_only()
                        && !module.read_only
                        && design.site_text(panel.form_site).is_some()
                    {
                        body = body.child(
                            panel.nested_geometry.root_site_text.render(
                                &module.name,
                                form::ControlTarget::Root(site.name.clone()),
                                design
                                    .site_source(panel.form_site)
                                    .map(|(binding, _)| binding),
                                module.form_objects.as_deref().and_then(|objects| {
                                    design.control_accelerator(objects, panel.form_site)
                                }),
                                cx,
                            ),
                        );
                    }
                    if !self.is_read_only()
                        && !module.read_only
                        && site.kind == 18
                        && let Some(objects) = module.form_objects.as_deref()
                    {
                        let tabs = design.tab_strip_items(objects, panel.form_site);
                        if let Some(active) = tabs.get(panel.form_page) {
                            let items = tabs
                                .iter()
                                .enumerate()
                                .map(|(index, tab)| {
                                    let caption = tab.caption.clone();
                                    let tooltip = tab.tooltip.clone();
                                    let accelerator = tab.accelerator.clone();
                                    DropdownItem::new(format!("{} {}", index + 1, caption))
                                        .on_select(std::rc::Rc::new(move |this, window, cx| {
                                            if let Some(panel) =
                                                this.wb_mut().panels.vba_inspector.as_mut()
                                            {
                                                panel.form_page = index;
                                                panel.load_tab_text(
                                                    caption.clone(),
                                                    tooltip.clone(),
                                                    accelerator.clone(),
                                                    window,
                                                    cx,
                                                );
                                                cx.notify();
                                            }
                                        }))
                                })
                                .collect();
                            let target = form::TabTarget::TabStrip {
                                site: site.name.clone(),
                                tab: panel.form_page,
                            };
                            body = body
                                .child(
                                    Dropdown::new(
                                        "vba-form-tab-caption-picker",
                                        format!("{} {}", panel.form_page + 1, active.caption),
                                        items,
                                        &cx.entity().downgrade(),
                                    )
                                    .button_width(px(180.)),
                                )
                                .child(tab_properties::render(
                                    &module.name,
                                    target.clone(),
                                    form::TabTextProperty::Caption,
                                    &panel.control_property_text,
                                    cx,
                                ))
                                .child(tab_properties::render(
                                    &module.name,
                                    target.clone(),
                                    form::TabTextProperty::ControlTipText,
                                    &panel.tab_control_tip,
                                    cx,
                                ))
                                .child(tab_properties::render(
                                    &module.name,
                                    target.clone(),
                                    form::TabTextProperty::Accelerator,
                                    &panel.tab_accelerator,
                                    cx,
                                ));
                            if design.tab_flags_editable(objects, panel.form_site) {
                                body = body.child(tab_properties::render_flags(
                                    &module.name,
                                    target,
                                    active,
                                    cx,
                                ));
                            }
                        }
                    }
                    if !self.is_read_only()
                        && !module.read_only
                        && let Some(objects) = module.form_objects.as_deref()
                        && let Some(has_picture) =
                            design.control_picture_state(objects, panel.form_site)
                    {
                        body = body.child(picture_picker::render(
                            &module.name,
                            form::ControlTarget::Root(site.name.clone()),
                            has_picture,
                            design.control_picture_position(objects, panel.form_site),
                            cx,
                        ));
                    }
                    if !self.is_read_only() && !module.read_only && site.kind == 57 {
                        let pages = design.page_choices(panel.form_site);
                        if !pages.is_empty() {
                            body = body.child(
                                crate::shell::chrome::action_button("vba-form-add-page")
                                    .label(text("xlsx.vba-form-add-page"))
                                    .on_click(cx.listener({
                                        let form = module.name.clone();
                                        let multi_page = site.name.clone();
                                        move |this, _, window, cx| {
                                            this.save_vba_project_copy(
                                                ProjectCopyEdit::EditFormControls(
                                                    form.clone(),
                                                    form::ControlEdit::AppendPage {
                                                        multi_page: multi_page.clone(),
                                                    },
                                                ),
                                                window,
                                                cx,
                                            );
                                        }
                                    })),
                            );
                        }
                        if let Some(&(page_id, page_name, can_append)) = pages.get(panel.form_page)
                        {
                            let page_items = pages
                                .iter()
                                .enumerate()
                                .map(|(index, (id, name, _))| {
                                    let (caption, tooltip, accelerator) = design
                                        .page_tab(panel.form_site, *id)
                                        .map(|tab| {
                                            (
                                                tab.caption.clone(),
                                                tab.tooltip.clone(),
                                                tab.accelerator.clone(),
                                            )
                                        })
                                        .unwrap_or_default();
                                    let transition = design.page_transition(panel.form_site, *id);
                                    DropdownItem::new(*name).on_select(std::rc::Rc::new(
                                        move |this, window, cx| {
                                            if let Some(panel) =
                                                this.wb_mut().panels.vba_inspector.as_mut()
                                            {
                                                panel.form_page = index;
                                                panel.nested_geometry.clear();
                                                panel.page_transition.load(transition, window, cx);
                                                panel.load_tab_text(
                                                    caption.clone(),
                                                    tooltip.clone(),
                                                    accelerator.clone(),
                                                    window,
                                                    cx,
                                                );
                                                cx.notify();
                                            }
                                        },
                                    ))
                                })
                                .collect();
                            let controls = FORM_TOOLBOX
                                .iter()
                                .copied()
                                .map(|(control, key)| {
                                    let form = module.name.clone();
                                    let multi_page = site.name.clone();
                                    DropdownItem::new(text(&format!("xlsx.{key}"))).on_select(
                                        std::rc::Rc::new(move |this, window, cx| {
                                            this.save_vba_project_copy(
                                                ProjectCopyEdit::EditFormControls(
                                                    form.clone(),
                                                    form::ControlEdit::AppendInPage {
                                                        multi_page: multi_page.clone(),
                                                        page_id,
                                                        control,
                                                    },
                                                ),
                                                window,
                                                cx,
                                            );
                                        }),
                                    )
                                })
                                .collect();
                            body = body.child(
                                gpui_kit::component::h_flex()
                                    .gap_2()
                                    .child(
                                        Dropdown::new(
                                            "vba-form-page-picker",
                                            page_name,
                                            page_items,
                                            &cx.entity().downgrade(),
                                        )
                                        .button_width(px(150.)),
                                    )
                                    .child(
                                        Dropdown::new(
                                            "vba-form-insert-into-page",
                                            text("xlsx.vba-form-insert-into-page"),
                                            controls,
                                            &cx.entity().downgrade(),
                                        )
                                        .disabled(!can_append)
                                        .button_width(px(260.)),
                                    ),
                            );
                            if let Some(editor) = nested_geometry::render(
                                panel,
                                &module.name,
                                design,
                                Some(page_id),
                                cx,
                            ) {
                                body = body.child(editor);
                            }
                            body = body.children(form_cycle_checkbox(
                                &module.name,
                                design,
                                form::CycleTarget::Page { multi_page: site.name.clone(), page_id },
                                "vba-form-page-cycle",
                                self.is_read_only() || module.read_only,
                                cx,
                            ));
                            let target = form::TabTarget::Page {
                                multi_page: site.name.clone(),
                                page_id,
                            };
                            body = body
                                .child(tab_properties::render(
                                    &module.name,
                                    target.clone(),
                                    form::TabTextProperty::Caption,
                                    &panel.control_property_text,
                                    cx,
                                ))
                                .child(tab_properties::render(
                                    &module.name,
                                    target.clone(),
                                    form::TabTextProperty::ControlTipText,
                                    &panel.tab_control_tip,
                                    cx,
                                ))
                                .child(tab_properties::render(
                                    &module.name,
                                    target.clone(),
                                    form::TabTextProperty::Accelerator,
                                    &panel.tab_accelerator,
                                    cx,
                                ));
                            if design.page_flags_editable(panel.form_site)
                                && let Some(tab) = design.page_tab(panel.form_site, page_id)
                            {
                                body = body.child(tab_properties::render_flags(
                                    &module.name,
                                    target,
                                    tab,
                                    cx,
                                ));
                            }
                            body = body.child(page_transition::render(
                                panel,
                                &module.name,
                                &site.name,
                                page_id,
                                cx,
                            ));
                            let mut order = gpui_kit::component::h_flex().gap_2();
                            for (id, key, direction, disabled) in [
                                (
                                    "vba-form-page-earlier",
                                    "xlsx.vba-form-tab-earlier",
                                    form::TabOrderDirection::Earlier,
                                    panel.form_page == 0,
                                ),
                                (
                                    "vba-form-page-later",
                                    "xlsx.vba-form-tab-later",
                                    form::TabOrderDirection::Later,
                                    panel.form_page + 1 == pages.len(),
                                ),
                            ] {
                                order = order.child(
                                    crate::shell::chrome::action_button(id)
                                        .label(text(key))
                                        .disabled(disabled)
                                        .on_click(cx.listener({
                                            let form = module.name.clone();
                                            let multi_page = site.name.clone();
                                            move |this, _, window, cx| {
                                                this.save_vba_project_copy(
                                                    ProjectCopyEdit::EditFormControls(
                                                        form.clone(),
                                                        form::ControlEdit::MovePage {
                                                            multi_page: multi_page.clone(),
                                                            page_id,
                                                            direction,
                                                        },
                                                    ),
                                                    window,
                                                    cx,
                                                );
                                            }
                                        })),
                                );
                            }
                            if design.can_remove_page(panel.form_site, page_id) {
                                order = order.child(
                                    crate::shell::chrome::action_button("vba-form-remove-page")
                                        .label(text("xlsx.vba-form-remove-page"))
                                        .on_click(cx.listener({
                                            let form = module.name.clone();
                                            let multi_page = site.name.clone();
                                            move |this, _, window, cx| {
                                                this.save_vba_project_copy(
                                                    ProjectCopyEdit::EditFormControls(
                                                        form.clone(),
                                                        form::ControlEdit::RemovePage {
                                                            multi_page: multi_page.clone(),
                                                            page_id,
                                                        },
                                                    ),
                                                    window,
                                                    cx,
                                                );
                                            }
                                        })),
                                );
                            }
                            body = body.child(order);
                        }
                    }
                    if site.kind == 14 {
                        body = body.children(form_cycle_checkbox(
                            &module.name,
                            design,
                            form::CycleTarget::Frame(site.name.clone()),
                            "vba-form-frame-cycle",
                            self.is_read_only() || module.read_only,
                            cx,
                        ));
                    }
                    if !self.is_read_only()
                        && !module.read_only
                        && site.kind == 14
                        && let Some(editor) =
                            nested_geometry::render(panel, &module.name, design, None, cx)
                    {
                        body = body.child(editor);
                    }
                    if !self.is_read_only()
                        && !module.read_only
                        && design.can_append_in_frame(panel.form_site)
                    {
                        let controls = FORM_TOOLBOX
                            .iter()
                            .copied()
                            .map(|(control, key)| {
                                let form = module.name.clone();
                                let frame = site.name.clone();
                                DropdownItem::new(text(&format!("xlsx.{key}"))).on_select(
                                    std::rc::Rc::new(move |this, window, cx| {
                                        this.save_vba_project_copy(
                                            ProjectCopyEdit::EditFormControls(
                                                form.clone(),
                                                form::ControlEdit::AppendInFrame {
                                                    frame: frame.clone(),
                                                    control,
                                                },
                                            ),
                                            window,
                                            cx,
                                        );
                                    }),
                                )
                            })
                            .collect();
                        body = body.child(
                            Dropdown::new(
                                "vba-form-insert-into-frame",
                                text("xlsx.vba-form-insert-into-frame"),
                                controls,
                                &cx.entity().downgrade(),
                            )
                            .button_width(px(260.)),
                        );
                    }
                    for (key, flag) in [
                        ("vba-form-site-visible", form::SiteFlag::Visible),
                        ("vba-form-site-tab-stop", form::SiteFlag::TabStop),
                    ] {
                        if let Some(checked) = design.site_flag(panel.form_site, flag) {
                            body = body.child(crate::shell::chrome::checkbox_button(
                                key,
                                text(&format!("xlsx.{key}")),
                                checked,
                                self.is_read_only() || module.read_only,
                                cx.listener(move |this, _, window, cx| {
                                    this.set_inspected_form_site_flag(flag, !checked, window, cx)
                                }),
                            ));
                        }
                    }
                    if let Some((index, earlier, later)) = design.tab_order_state(panel.form_site) {
                        body = body.child(format(
                            "xlsx.vba-form-tab-index",
                            &[("index", &index.to_string())],
                        ));
                        let mut actions = gpui_kit::component::h_flex().gap_2();
                        for (key, direction, available) in [
                            (
                                "vba-form-tab-earlier",
                                form::TabOrderDirection::Earlier,
                                earlier,
                            ),
                            ("vba-form-tab-later", form::TabOrderDirection::Later, later),
                        ] {
                            actions = actions.child(
                                crate::shell::chrome::action_button(key)
                                    .label(text(&format!("xlsx.{key}")))
                                    .disabled(!available || self.is_read_only() || module.read_only)
                                    .on_click(cx.listener(move |this, _, window, cx| {
                                        this.move_inspected_form_tab_order(direction, window, cx)
                                    })),
                            );
                        }
                        body = body.child(actions);
                    }
                    if matches!(site.kind, 12 | 14 | 16..=18 | 21 | 23..=28 | 47)
                        && let Some(objects) = module.form_objects.as_deref()
                        && (site.kind != 14
                            || design.control_size(objects, panel.form_site).is_ok())
                    {
                        body = body
                            .child(text("xlsx.vba-form-control-size"))
                            .child(
                                gpui_kit::component::h_flex()
                                    .gap_2()
                                    .child(crate::shell::chrome::text_field(&panel.control_width))
                                    .child(crate::shell::chrome::text_field(&panel.control_height)),
                            )
                            .child(
                                crate::shell::chrome::action_button("vba-form-save-control-size")
                                    .label(text("xlsx.vba-form-save-control-size"))
                                    .disabled(self.is_read_only() || module.read_only)
                                    .on_click(cx.listener({
                                        let form = module.name.clone();
                                        let site = site.name.clone();
                                        let width = panel.control_width.clone();
                                        let height = panel.control_height.clone();
                                        let output = panel.output.clone();
                                        move |this, _, window, cx| {
                                            let width =
                                                width.read(cx).value().trim().parse::<f64>();
                                            let height =
                                                height.read(cx).value().trim().parse::<f64>();
                                            let (Ok(width), Ok(height)) = (width, height) else {
                                                output.update(cx, |output, cx| {
                                                    output.set_value(
                                                        text("xlsx.vba-form-size-invalid"),
                                                        window,
                                                        cx,
                                                    )
                                                });
                                                return;
                                            };
                                            this.save_vba_project_copy(
                                                ProjectCopyEdit::EditFormControls(
                                                    form.clone(),
                                                    form::ControlEdit::Resize {
                                                        site: site.clone(),
                                                        width,
                                                        height,
                                                    },
                                                ),
                                                window,
                                                cx,
                                            );
                                        }
                                    })),
                            );
                    }
                    if !self.is_read_only()
                        && !module.read_only
                        && let Some(objects) = module.form_objects.as_deref()
                        && let Some(keys) = design.control_command_keys(objects, panel.form_site)
                    {
                        body = body.child(nested_geometry::command_role_actions(
                            &module.name,
                            form::ControlTarget::Root(site.name.clone()),
                            keys,
                            cx,
                        ));
                    }
                    if !self.is_read_only()
                        && !module.read_only
                        && let Some(objects) = module.form_objects.as_deref()
                        && let Some(wrap) = design.control_caption_wrap(objects, panel.form_site)
                    {
                        body = body.child(nested_geometry::caption_wrap_action(
                            &module.name,
                            form::ControlTarget::Root(site.name.clone()),
                            wrap,
                            cx,
                        ));
                    }
                    if !self.is_read_only()
                        && !module.read_only
                        && let Some(objects) = module.form_objects.as_deref()
                        && let Some(enabled) = design.control_column_heads(objects, panel.form_site)
                    {
                        body = body.child(nested_geometry::column_heads_action(
                            &module.name,
                            form::ControlTarget::Root(site.name.clone()),
                            enabled,
                            cx,
                        ));
                    }
                    if !self.is_read_only()
                        && !module.read_only
                        && let Some(objects) = module.form_objects.as_deref()
                        && let Some(alignment) = design.control_text_alignment(objects, panel.form_site)
                    {
                        body = body.child(nested_geometry::text_alignment_action(
                            &module.name,
                            form::ControlTarget::Root(site.name.clone()),
                            alignment,
                            cx,
                        ));
                    }
                    if !self.is_read_only()
                        && !module.read_only
                        && let Some(editor) = panel.text_options.render(
                            &module.name,
                            form::ControlTarget::Root(site.name.clone()),
                            &panel.output,
                            cx,
                        )
                    {
                        body = body.child(editor);
                    }
                    if !self.is_read_only()
                        && !module.read_only
                        && let Some(objects) = module.form_objects.as_deref()
                        && design.control_font(objects, panel.form_site).is_some()
                    {
                        body = body.child(panel.font_editor.render(
                            &module.name,
                            Some(form::ControlTarget::Root(site.name.clone())),
                            &panel.output,
                            cx,
                        ));
                    }
                    if matches!(site.kind, 14 | 17 | 21 | 23 | 26..=28)
                        && let Some(objects) = module.form_objects.as_deref()
                        && (site.kind != 14
                            || design.control_text(objects, panel.form_site).is_ok())
                    {
                        let (property, action) = if site.kind == 23 {
                            (
                                "xlsx.vba-form-text-box-value",
                                "xlsx.vba-form-save-text-box-value",
                            )
                        } else {
                            (
                                "xlsx.vba-form-control-caption",
                                "xlsx.vba-form-save-control-caption",
                            )
                        };
                        body = body
                            .child(text(property))
                            .child(
                                Textarea::new(&panel.control_property_text)
                                    .readonly(self.is_read_only() || module.read_only)
                                    .h(px(if site.kind == 23 { 64. } else { 32. }))
                                    .aria_label(text(property)),
                            )
                            .child(
                                crate::shell::chrome::action_button("vba-form-save-control-text")
                                    .label(text(action))
                                    .disabled(self.is_read_only() || module.read_only)
                                    .on_click(cx.listener({
                                        let form = module.name.clone();
                                        let site = site.name.clone();
                                        let field = panel.control_property_text.clone();
                                        move |this, _, window, cx| {
                                            this.save_vba_project_copy(
                                                ProjectCopyEdit::EditFormControls(
                                                    form.clone(),
                                                    form::ControlEdit::Text {
                                                        site: site.clone(),
                                                        text: field.read(cx).value().to_string(),
                                                    },
                                                ),
                                                window,
                                                cx,
                                            );
                                        }
                                    })),
                            );
                    }
                }
                Some(Err(error)) => {
                    body = body.child(error.clone());
                }
                _ => {}
            }
        }
        Some({
            let sidebar = SidebarPanel::with_footer(
                text("xlsx.vba-inspect"),
                body.into_any_element(),
                action_bar()
                    .action(
                        ActionDefinition::new(
                            "vba-run-workbook-procedure",
                            "",
                            ActionButtonKind::Normal,
                        )
                        .label(text("_xlsx.run"))
                        .no_submit()
                        .disabled(
                            self.is_read_only()
                                || panel.debug_run.is_some()
                                || panel
                                    .modules
                                    .get(panel.selected)
                                    .is_none_or(|module| module.kind != ModuleKind::Standard),
                        )
                        .on_click(cx.listener(|this, _, window, cx| {
                            this.run_inspected_vba(false, window, cx)
                        })),
                    )
                    .action(
                        ActionDefinition::new("vba-run-isolated", "", ActionButtonKind::Normal)
                            .label(text("xlsx.vba-run-isolated"))
                            .no_submit()
                            .disabled(
                                cfg!(target_family = "wasm")
                                    || self.is_read_only()
                                    || panel.debug_run.is_some()
                                    || panel.live.is_some()
                                    || !panel.modeless_forms.is_empty()
                                    || self.wb().panels.vba_events.is_none()
                                    || panel.modules.get(panel.selected)
                                        .is_none_or(|module| module.kind != ModuleKind::Standard),
                            )
                            .on_click(cx.listener(|this, _, window, cx| {
                                this.run_isolated_and_apply(window, cx)
                            })),
                    )
                    .action(
                        ActionDefinition::new("vba-trace", "", ActionButtonKind::Normal)
                            .label(text("xlsx.vba-trace"))
                            .no_submit()
                            .disabled(
                                self.is_read_only()
                                    || panel
                                        .modules
                                        .get(panel.selected)
                                        .is_none_or(|module| module.kind != ModuleKind::Standard),
                            )
                            .on_click(cx.listener(|this, _, window, cx| {
                                this.run_inspected_vba(true, window, cx)
                            })),
                    )
                    .action(
                        ActionDefinition::new("vba-project-check", "", ActionButtonKind::Normal)
                            .label(text("xlsx.vba-project-check"))
                            .no_submit()
                            .disabled(panel.modules.is_empty())
                            .on_click(cx.listener(|this, _, window, cx| {
                                this.check_vba_project(window, cx)
                            })),
                    )
                    .action(
                        ActionDefinition::new("vba-format-code", "", ActionButtonKind::Normal)
                            .label(text("xlsx.vba-format-code"))
                            .no_submit()
                            .disabled(
                                self.is_read_only()
                                    || panel
                                        .modules
                                        .get(panel.selected)
                                        .is_none_or(|module| module.read_only),
                            )
                            .on_click(
                                cx.listener(|this, _, window, cx| this.format_vba_code(window, cx)),
                            ),
                    )
                    .action(
                        ActionDefinition::new("vba-inspector-wrap", "", ActionButtonKind::Normal)
                            .label(crate::vba_editor::source_wrap_label(panel.wrap_lines))
                            .no_submit()
                            .on_click(cx.listener(|this, _, window, cx| {
                                this.toggle_inspected_vba_wrap(window, cx)
                            })),
                    )
                    .action(
                        ActionDefinition::new("vba-workbook-events", "", ActionButtonKind::Normal)
                            .label(text(if self.wb().panels.vba_events.is_some() {
                                "xlsx.vba-events-disable"
                            } else {
                                "xlsx.vba-events-enable"
                            }))
                            .no_submit()
                            .disabled(self.is_read_only() || panel.modules.is_empty())
                            .on_click(cx.listener(|this, _, window, cx| {
                                this.toggle_workbook_vba_events(window, cx)
                            })),
                    )
                    .action(
                        ActionDefinition::new(
                            "vba-trust-saved-workbook",
                            "",
                            ActionButtonKind::Normal,
                        )
                        .label(text(if panel.saved_trust {
                            "xlsx.vba-trust-forget"
                        } else {
                            "xlsx.vba-trust-saved-version"
                        }))
                        .no_submit()
                        .disabled(
                            !self.path.as_deref().is_some_and(Path::is_absolute)
                                || (!panel.saved_trust
                                    && (self.is_read_only() || panel.modules.is_empty())),
                        )
                        .on_click(cx.listener(|this, _, window, cx| {
                            this.toggle_saved_vba_trust(window, cx)
                        })),
                    )
                    .action(
                        ActionDefinition::new(
                            "vba-apply-event-drafts",
                            "",
                            ActionButtonKind::Normal,
                        )
                        .label(text("xlsx.vba-apply-event-drafts"))
                        .no_submit()
                        .disabled(self.is_read_only() || self.wb().panels.vba_events.is_none())
                        .on_click(cx.listener(|this, _, window, cx| {
                            this.apply_vba_event_drafts(window, cx)
                        })),
                    )
                    .action(
                        ActionDefinition::new(
                            "vba-save-project-copy",
                            "",
                            ActionButtonKind::Primary,
                        )
                        .label(text(
                            if self
                                .source
                                .as_ref()
                                .is_some_and(|source| source.workbook_is_add_in().unwrap_or(false))
                            {
                                "xlsx.vba-save-add-in-copy"
                            } else {
                                "xlsx.vba-save-project-copy"
                            },
                        ))
                        .no_submit()
                        .disabled(panel.modules.is_empty() || self.is_read_only())
                        .on_click(cx.listener(|this, _, window, cx| {
                            this.save_vba_project_copy(ProjectCopyEdit::Existing, window, cx)
                        })),
                    )
                    .action(
                        ActionDefinition::new("vba-add-form-copy", "", ActionButtonKind::Normal)
                            .label(text("xlsx.vba-add-form-copy"))
                            .no_submit()
                            .disabled(self.is_read_only() || panel.modules.is_empty())
                            .on_click(cx.listener(|this, _, window, cx| {
                                this.save_vba_project_copy(ProjectCopyEdit::InsertForm, window, cx)
                            })),
                    )
                    .action(
                        ActionDefinition::new("vba-inspector-close", "", ActionButtonKind::Normal)
                            .label(text("_shell.close"))
                            .no_submit()
                            .on_click(cx.listener(|this, _, window, cx| {
                                if let Some(panel) = this.wb_mut().panels.vba_inspector.as_mut() {
                                    panel.hide();
                                }
                                this.close_dialog(window, cx);
                            })),
                    ),
            );
            if panel.docked {
                sidebar
            } else {
                sidebar
                    .modeless_named("vba_inspector_panel")
                    .submit_type(SubmitType::None)
            }
        })
    }
}

impl VbaInspector {
    pub(crate) fn hide(&mut self) {
        self.open = false;
        self.schema_picker = None;
        if self.schema_task.take().is_some() {
            self.completions.set_external_sql_schema(Default::default());
        }
        self.debug_run = None;
        self.debug_input = None;
        self.debug_message = None;
        self.debug_form = None;
        self.modeless_forms.retain(|_, form| form.is_native());
        self.active_modeless_form = None;
        self.debug_expression = None;
        self.live = None;
    }

    fn code_workspace(&self, read_only: bool, events: Option<&WorkbookEvents>, cx: &mut Context<BaseEditor>) -> Div {
        if !self.docked {
            return self.workspace.render(self.trace_display);
        }
        crate::vba_editor::workspace_panes(
            "vba-inspector-editor-output",
            300.,
            if self.trace_display { 230. } else { 80. },
            workspace::code_pane(self, read_only, cx),
            workspace::output_pane(self, events),
        )
    }

    fn project_explorer(&self, cx: &mut Context<BaseEditor>) -> Div {
        use crate::shell::chrome::{action_button, primary_button};

        let mut modules = v_flex()
            .id("vba-project-modules")
            .flex_1()
            .min_h_0()
            .overflow_y_scroll()
            .pr_2()
            .gap_1();
        for (kind, label) in [
            (ModuleKind::Document, "xlsx.vba-project-documents"),
            (ModuleKind::Standard, "xlsx.vba-project-standard"),
            (ModuleKind::Class, "xlsx.vba-project-classes"),
            (ModuleKind::Form, "xlsx.vba-project-forms"),
            (ModuleKind::Unknown, "xlsx.vba-project-other"),
        ] {
            let mut group = self.modules.iter().enumerate().filter(|(_, module)| module.kind == kind).peekable();
            if group.peek().is_none() {
                continue;
            }
            modules = modules.child(div().text_sm().child(text(label)));
            for (index, module) in group {
                let id = ("vba-project-module", index);
                let button = if index == self.selected { primary_button(id) } else { action_button(id) };
                modules = modules.child(
                    button.w_full().label(module.name.clone()).on_click(cx.listener(move |this, _, window, cx| {
                        if let Some(panel) = this.wb_mut().panels.vba_inspector.as_mut() {
                            panel.select_module(index, window, cx);
                        }
                        cx.notify();
                    })),
                );
            }
        }
        v_flex().size_full().child(modules)
    }

    fn module_properties(&self, read_only: bool, cx: &mut Context<BaseEditor>) -> Div {
        use crate::shell::chrome::action_button;

        let Some(module) = self.modules.get(self.selected) else {
            return div();
        };
        let kind = match module.kind {
            ModuleKind::Document => "xlsx.vba-project-documents",
            ModuleKind::Standard => "xlsx.vba-project-standard",
            ModuleKind::Class => "xlsx.vba-project-classes",
            ModuleKind::Form => "xlsx.vba-project-forms",
            ModuleKind::Unknown => "xlsx.vba-project-other",
        };
        let read_only = read_only || module.read_only || self.debug_run.is_some();
        let name = module.name.clone();
        let description = self.module_description.clone();
        let rename = self.module_name.clone();
        let old_name = name.clone();
        let can_rename = matches!(module.kind, ModuleKind::Standard | ModuleKind::Class) && !read_only;
        v_flex()
            .gap_1()
            .p_2()
            .text_sm()
            .child(
                h_flex()
                    .gap_2()
                    .child(text("xlsx.vba-property-name"))
                    .child(Input::new(&self.module_name).disabled(!can_rename)),
            )
            .child(action_button("vba-rename-module")
                .label(text("xlsx.vba-rename-module")).disabled(!can_rename)
                .on_click(cx.listener(move |this, _, window, cx| {
                    let new_name = rename.read(cx).value().to_string();
                    this.save_vba_project_copy(ProjectCopyEdit::RenameModule(old_name.clone(), new_name), window, cx);
                })))
            .child(
                h_flex()
                    .gap_2()
                    .child(text("xlsx.vba-property-kind"))
                    .child(text(kind)),
            )
            .child(text("xlsx.vba-property-description"))
            .child(Input::new(&self.module_description).disabled(read_only))
            .child(
                action_button("vba-save-module-description")
                    .label(text("xlsx.vba-save-module-description"))
                    .disabled(read_only)
                    .on_click(cx.listener(move |this, _, window, cx| {
                        let value = description.read(cx).value().to_string();
                        this.save_vba_project_copy(
                            ProjectCopyEdit::DescribeModule(name.clone(), value),
                            window,
                            cx,
                        );
                    })),
            )
    }

    fn load_tab_text(
        &self,
        caption: String,
        tooltip: String,
        accelerator: String,
        window: &mut Window,
        cx: &mut App,
    ) {
        for (field, value) in [
            (&self.control_property_text, caption),
            (&self.tab_control_tip, tooltip),
            (&self.tab_accelerator, accelerator),
        ] {
            field.update(cx, |field, cx| field.set_value(value, window, cx));
        }
    }

    fn select_site(&mut self, index: usize, window: &mut Window, cx: &mut App) {
        self.form_canvas
            .refresh(self.selected, self.modules.get(self.selected));
        self.form_site = index;
        self.form_page = 0;
        self.nested_geometry.clear();
        let design = self
            .modules
            .get(self.selected)
            .and_then(|module| module.design.as_ref()?.as_ref().ok());
        let transition = design.and_then(|design| {
            let page = design.page_choices(index).first()?.0;
            design.page_transition(index, page)
        });
        self.page_transition.load(transition, window, cx);
        let (tag, tooltip) = design
            .and_then(|design| design.site_text(index))
            .unwrap_or_default();
        let name = design
            .and_then(|design| design.sites.get(index))
            .map_or("", |site| site.name.as_str());
        self.nested_geometry.root_site_text.set(
            name,
            tag,
            tooltip,
            design.and_then(|design| design.site_source(index).map(|(_, source)| source)),
            window,
            cx,
        );
        let control_accelerator = self.modules.get(self.selected).and_then(|module| {
            design?.control_accelerator(module.form_objects.as_deref()?, index)
        });
        self.nested_geometry.root_site_text.load_accelerator(control_accelerator, window, cx);
        let (caption, tooltip, accelerator) = self
            .modules
            .get(self.selected)
            .and_then(|module| {
                let design = design?;
                let objects = module.form_objects.as_deref()?;
                match design.sites.get(index)?.kind {
                    18 => design
                        .tab_strip_items(objects, index)
                        .into_iter()
                        .next()
                        .map(|tab| (tab.caption, tab.tooltip, tab.accelerator)),
                    57 => {
                        let page = design.page_choices(index).first()?.0;
                        design.page_tab(index, page).map(|tab| {
                            (
                                tab.caption.clone(),
                                tab.tooltip.clone(),
                                tab.accelerator.clone(),
                            )
                        })
                    }
                    _ => design
                        .control_text(objects, index)
                        .ok()
                        .map(|text| (text, String::new(), String::new())),
                }
            })
            .unwrap_or_default();
        self.load_tab_text(caption, tooltip, accelerator, window, cx);
        let text_options = self.modules.get(self.selected).and_then(|module| {
            design?.control_text_options(module.form_objects.as_deref()?, index)
        });
        self.text_options.load(text_options, window, cx);
        let font = self.modules.get(self.selected).and_then(|module| {
            design?.control_font(module.form_objects.as_deref()?, index)
        });
        self.font_editor.load(font, window, cx);
        let control_size = self.modules.get(self.selected).and_then(|module| {
            design?
                .control_size(module.form_objects.as_deref()?, index)
                .ok()
        });
        let (width, height) = control_size
            .map_or((String::new(), String::new()), |(width, height)| {
                (format!("{width:.3}"), format!("{height:.3}"))
            });
        self.control_width
            .update(cx, |field, cx| field.set_value(width, window, cx));
        self.control_height
            .update(cx, |field, cx| field.set_value(height, window, cx));
        let position = design.and_then(|design| design.position(index));
        let (left, top) = position.map_or((String::new(), String::new()), |(left, top)| {
            (format!("{left:.3}"), format!("{top:.3}"))
        });
        self.form_left
            .update(cx, |field, cx| field.set_value(left, window, cx));
        self.form_top
            .update(cx, |field, cx| field.set_value(top, window, cx));
        let size = design.and_then(form::FormDesign::displayed_size);
        let (width, height) = size.map_or((String::new(), String::new()), |(width, height)| {
            (format!("{width:.3}"), format!("{height:.3}"))
        });
        self.form_width
            .update(cx, |field, cx| field.set_value(width, window, cx));
        self.form_height
            .update(cx, |field, cx| field.set_value(height, window, cx));
    }

    fn load_form_caption(&mut self, window: &mut Window, cx: &mut App) {
        let design = self
            .modules
            .get(self.selected)
            .and_then(|module| module.design.as_ref()?.as_ref().ok());
        let caption = design.and_then(form::FormDesign::caption).unwrap_or_default();
        self.form_caption
            .update(cx, |field, cx| field.set_value(caption, window, cx));
        self.form_font_editor.load(design.and_then(form::FormDesign::font), window, cx);
    }

    fn select_module(&mut self, index: usize, window: &mut Window, cx: &mut App) -> bool {
        if self.modules.get(index).is_none() {
            return false;
        }
        self.store_draft(cx);
        self.selected = index;
        self.select_site(0, window, cx);
        self.load_form_caption(window, cx);
        let module = &self.modules[index];
        self.module_name.update(cx, |input, cx| input.set_value(module.name.clone(), window, cx));
        let description = writer::module_description(module_source(module)).unwrap_or_default();
        self.module_description
            .update(cx, |input, cx| input.set_value(description, window, cx));
        self.completions
            .set_module(module, self.workbook_module == Some(index));
        self.completions.set_project(&self.modules, index, self.workbook_module);
        self.code.update(cx, |input, cx| {
            input.set_value(module_source(module), window, cx)
        });
        self.show_debug_marks(cx);
        true
    }

    fn show_debug_marks(&self, cx: &mut App) {
        if let Some(module) = self.modules.get(self.selected) {
            self.debug_marks
                .show(&self.code, &self.breakpoints, &module.name, cx);
        }
    }

    fn store_draft(&mut self, cx: &App) {
        if let Some(module) = self.modules.get_mut(self.selected) {
            let draft = self.code.read(cx).value();
            let replacement = (!module.source.lines().eq(draft.lines())).then(|| draft.to_string());
            if module.draft != replacement {
                module.draft = replacement;
                self.loaded = None;
                self.debug_marks.refresh_breakpoints(
                    &self.code,
                    &self.breakpoints,
                    &module.name,
                    cx,
                );
            }
        }
    }
}

pub(crate) fn format_execution_trace(trace: &ibis_vba::ExecutionTrace) -> String {
    use ibis_vba::TraceKind;
    use std::fmt::Write as _;
    let mut output = String::new();
    for event in &trace.events {
        let kind = match event.kind {
            TraceKind::Call => text("xlsx.vba-trace-call").to_string(),
            TraceKind::Statement => text("xlsx.vba-trace-statement").to_string(),
            TraceKind::Return => text("xlsx.vba-trace-return").to_string(),
            TraceKind::Error(number) => {
                format("xlsx.vba-trace-error", &[("number", &number.to_string())]).to_string()
            }
        };
        let indent = "  ".repeat(event.depth);
        let _ = write!(output, "{indent}{kind} ");
        if let Some(module) = &event.module {
            let _ = write!(output, "{module}.");
        }
        output.push_str(&event.procedure);
        if let Some(location) = event.location {
            let _ = write!(output, " {}:{}", location.line, location.column);
        }
        for local in &event.locals {
            let _ = write!(output, "  {} = {}", local.name, local.value);
        }
        if event.locals_truncated {
            output.push_str("  …");
        }
        output.push('\n');
    }
    if trace.truncated {
        output.push_str(&text("xlsx.vba-trace-truncated"));
    }
    output
}

fn module_source(module: &Module) -> &str {
    module
        .draft
        .as_deref()
        .unwrap_or(&module.source)
        .trim_end_matches('\0')
}

fn workbook_project_bindings(
    references: references::ReferenceBindings,
    project_types: &[String],
) -> ibis_vba::ProjectConstants {
    let mut names = references.enums;
    if names.iter().any(|name| {
        project_types
            .iter()
            .any(|kind| kind.eq_ignore_ascii_case(name))
    }) {
        Arc::make_mut(&mut names).retain(|name| {
            !project_types
                .iter()
                .any(|kind| kind.eq_ignore_ascii_case(name))
        });
    }
    crate::vba_host::workbook_compile_bindings()
        .with_library_longs(references.longs)
        .with_library_enums(names)
}

fn project_constant_catalog_with_references(
    modules: &[Module],
    enums: &[String],
    types: &[String],
    references: references::ReferenceBindings,
) -> ibis_vba::ProjectConstants {
    let sources: Vec<_> = modules
        .iter()
        .map(|module| ibis_vba::ConstantModule {
            name: &module.name,
            exports_constants: module.kind == ModuleKind::Standard,
            source: module_source(module),
            compiler_constants: &module.compiler_constants,
        })
        .collect();
    workbook_project_bindings(references, types).resolve_modules(&sources, enums)
}

fn parse_project_module(
    modules: &[Module],
    module: &Module,
    enums: &[String],
    constants: &ibis_vba::ProjectConstants,
) -> Result<ibis_vba::Module, ibis_vba::SourceError> {
    ibis_vba::parse_module_with_bindings(
        module_source(module),
        &module.compiler_constants,
        enums,
        &constants.in_module(&module.name),
    ).map(|parsed| parsed.with_project_code_page(module.code_page).with_designer_types(
        modules.iter().filter(|module| module.kind == ModuleKind::Form).map(|module| module.name.as_str())
    ))
}

fn project_enum_catalog(modules: &[Module]) -> (Vec<String>, Vec<String>) {
    let mut names = std::collections::BTreeSet::new();
    let mut issues = Vec::new();
    for module in modules {
        let Ok(headers) =
            ibis_vba::public_enum_headers(module_source(module), &module.compiler_constants)
        else {
            continue;
        };
        for (name, range) in headers {
            let message = if !names.insert(name.clone()) {
                Some(format!("Duplicate public Enum {name}"))
            } else if modules
                .iter()
                .any(|module| module.name.eq_ignore_ascii_case(&name))
            {
                Some(format!("Public Enum {name} conflicts with a module name"))
            } else {
                None
            };
            if let Some(message) = message {
                let issue = ibis_vba::SourceError { range, message };
                issues.push(format!("{} · {issue}", module.name));
            }
        }
    }
    (names.into_iter().collect(), issues)
}

#[cfg(test)]
fn project_diagnostics(modules: &[Module], bindings: &[ibis_vba::AutomationClass]) -> Vec<String> {
    project_diagnostics_with_references(modules, bindings, Default::default())
}

#[cfg(test)]
fn project_diagnostics_with_references(
    modules: &[Module],
    bindings: &[ibis_vba::AutomationClass],
    references: references::ReferenceBindings,
) -> Vec<String> {
    project_diagnostic_report(modules, bindings, references).messages
}

struct ProjectDiagnosticReport {
    messages: Vec<String>,
    locations: Vec<(usize, ibis_vba::SourceRange)>,
}

fn project_diagnostic_report(
    modules: &[Module],
    bindings: &[ibis_vba::AutomationClass],
    references: references::ReferenceBindings,
) -> ProjectDiagnosticReport {
    let types = project_types(modules, &references.with_interfaces(bindings));
    let (enums, messages) = project_enum_catalog(modules);
    let constants = project_constant_catalog_with_references(modules, &enums, &types, references);
    let mut report = ProjectDiagnosticReport {
        messages,
        locations: Vec::new(),
    };
    let parsed: Vec<_> = modules.iter().map(|module| {
        let parsed = parse_project_module(modules, module, &enums, &constants)?;
        parsed.validate_declarations(&types)?;
        Ok(parsed)
    }).collect();
    let catalog = |kind| modules.iter().zip(&parsed)
        .filter(|(module, _)| module.kind == kind || kind == ModuleKind::Class && module.kind == ModuleKind::Form)
        .filter_map(|(module, result)| Some((module.name.to_lowercase(), result.as_ref().ok()?)))
        .collect::<std::collections::BTreeMap<_, _>>();
    let classes = catalog(ModuleKind::Class);
    let standards = catalog(ModuleKind::Standard);
    for (index, result) in parsed.iter().enumerate() {
        let validation = result.as_ref().map_err(Clone::clone)
            .and_then(|module| module.validate_project_operands_with_members(
                |name| classes.get(name).copied(),
                |name| standards.get(name).copied(),
                standards.values().copied(),
            ));
        if let Err(error) = validation {
            report.locations.push((index, error.range));
            report.messages.push(format!("{} · {error}", modules[index].name));
        }
    }
    report
}

fn project_types(modules: &[Module], bindings: &[ibis_vba::AutomationClass]) -> Vec<String> {
    modules
        .iter()
        .filter(|module| matches!(module.kind, ModuleKind::Class | ModuleKind::Form))
        .map(|module| module.name.clone())
        .chain(bindings.iter().map(|binding| binding.name.clone()))
        .collect()
}

fn diagnose_module(
    source: &str,
    constants: &[(String, i16)],
    types: &[String],
    enums: &[String],
    bindings: &ibis_vba::ProjectConstants,
) -> Result<(), ibis_vba::SourceError> {
    let module = ibis_vba::parse_module_with_bindings(source, constants, enums, bindings)?;
    module.validate_declarations(types)
}

fn project_form_designs(modules: &[Module]) -> std::collections::BTreeMap<String, Arc<crate::vba_host::RuntimeForm>> {
    modules.iter().filter_map(|module| {
        let design = module.design.as_ref()?.as_ref().ok()?;
        let mut form = design.instantiate(&module.name, module.form_objects.as_deref().unwrap_or_default()).ok()?;
        form.visibility.pointer_procedures = completion::procedure_outline(module_source(module))
            .into_iter()
            .map(|(name, _)| name.to_ascii_lowercase())
            .filter(|name| name.ends_with("_mousedown") || name.ends_with("_mouseup") || name.ends_with("_mousemove"))
            .collect();
        Some((module.name.to_lowercase(), Arc::new(form)))
    }).collect()
}

fn compile_workbook_classes<'a>(
    modules: &'a [Module],
    enums: &[String],
    constants: &ibis_vba::ProjectConstants,
    preview_form: Option<&str>,
) -> Result<Vec<(&'a str, ibis_vba::Module)>, String> {
    modules
        .iter()
        .filter(|module| module.kind == ModuleKind::Class
            || module.kind == ModuleKind::Form && preview_form != Some(module.name.as_str()))
        .map(|module| {
            parse_project_module(modules, module, enums, constants)
                .map(|class| (module.name.as_str(), if module.kind == ModuleKind::Form {
                    class.as_user_form()
                } else {
                    class
                }))
                .map_err(|error| format!("{}: {error}", module.name))
        })
        .collect()
}

#[cfg(test)]
fn compile_workbook_module(
    modules: &[Module],
    index: usize,
    automation: &[ibis_vba::AutomationClass],
) -> Result<WorkbookMacro, String> {
    compile_workbook_module_with_references(modules, index, automation, Default::default())
}

fn compile_workbook_module_with_references(
    modules: &[Module],
    index: usize,
    automation: &[ibis_vba::AutomationClass],
    references: references::ReferenceBindings,
) -> Result<WorkbookMacro, String> {
    let (enums, issues) = project_enum_catalog(modules);
    if let Some(issue) = issues.into_iter().next() {
        return Err(issue);
    }
    let interfaces = references.with_interfaces(automation);
    let automation = interfaces.as_ref();
    let reference_longs = references.longs.clone();
    let constants = project_constant_catalog_with_references(
        modules,
        &enums,
        &project_types(modules, automation),
        references,
    );
    let module = &modules[index];
    let preview_form = (module.kind == ModuleKind::Form).then_some(module.name.as_str());
    let classes = compile_workbook_classes(modules, &enums, &constants, preview_form)?;
    let parsed = parse_project_module(modules, module, &enums, &constants)
        .map_err(|error| format!("{}: {error}", module.name))?;
    let mut runner = WorkbookMacro::load_parsed_with_bindings(&parsed, &classes, automation)
        .map_err(|error| format!("{}: {error}", module.name))?;
    runner.set_reference_constants(reference_longs);
    runner.set_form_designs(project_form_designs(modules));
    if module.kind == ModuleKind::Standard {
        runner.allow_legacy_auto_macros();
    }
    if matches!(module.kind, ModuleKind::Standard | ModuleKind::Form) {
        let standard_modules = modules
            .iter()
            .enumerate()
            .filter(|(other, module)| *other != index && module.kind == ModuleKind::Standard)
            .map(|(_, module)| {
                parse_project_module(modules, module, &enums, &constants)
                    .map(|compiled| (module.name.as_str(), compiled))
                    .map_err(|error| format!("{}: {error}", module.name))
            })
            .collect::<Result<Vec<_>, _>>()?;
        runner
            .attach_standard_modules(
                &module.name,
                module_source(module),
                standard_modules,
                &classes,
                automation,
            )
            .map_err(|error| format!("{}: {error}", module.name))?;
    } else {
        runner.set_document_source(&module.name, module_source(module));
    }
    Ok(runner)
}

pub(crate) struct WorkbookEvents {
    enabled: bool,
    scheduler: Option<Task<()>>,
    grid_selection_before: Option<(ibis_doc_model::SlideId, Vec<ibis_doc_model::CellRange>)>,
    runtime: WorkbookEventRuntime,
    sheets: std::collections::BTreeMap<ibis_doc_model::SlideId, WorkbookMacro>,
    workbook: Option<WorkbookMacro>,
}

#[derive(Clone, Copy, PartialEq, Eq)]
pub(crate) enum SheetClickEvent {
    Double,
    Right,
}

impl SheetClickEvent {
    fn procedures(self) -> (&'static str, &'static str) {
        match self {
            SheetClickEvent::Double => (
                "Worksheet_BeforeDoubleClick",
                "Workbook_SheetBeforeDoubleClick",
            ),
            SheetClickEvent::Right => (
                "Worksheet_BeforeRightClick",
                "Workbook_SheetBeforeRightClick",
            ),
        }
    }
}

impl Drop for WorkbookEvents {
    fn drop(&mut self) {
        if self.scheduler.is_some() {
            self.runtime.disable_scheduler();
        }
    }
}

impl WorkbookEvents {
    pub(crate) fn run_open(
        &mut self,
        document: &mut ibis_doc_model::Document,
        worksheet: ibis_doc_model::SlideId,
    ) -> Result<ibis_vba::Evaluation, crate::vba_host::WorkbookMacroError> {
        let mut result = self.runtime.dispatch(
            document,
            worksheet,
            WorkbookExecution::Event {
                procedures: ("", "Workbook_Open"),
                target: Vec::new(),
                amend: false,
            },
            &mut self.sheets,
            self.workbook.as_mut(),
            &mut self.enabled,
        )?;
        if let Some(module) = self.runtime.auto_open_module()? {
            let automatic = self.runtime.dispatch(
                document,
                worksheet,
                WorkbookExecution::StandardEntry { module, procedure: "Auto_Open".into(), arguments: Vec::new(), caller: None },
                &mut self.sheets,
                self.workbook.as_mut(),
                &mut self.enabled,
            )?;
            result.immediate_output.extend(automatic.immediate_output);
            result.ended |= automatic.ended;
        }
        Ok(result)
    }

    pub(crate) fn set_addin_execution(&mut self, source: Arc<ibis_formats::Source>, enabled: bool) {
        self.runtime.set_workbook_source(Some(source));
        self.runtime.mark_isolated_addin();
        self.enabled = enabled;
    }

    pub(crate) fn find_addin_entry(&self, qualifier: Option<&str>, procedure: &str) -> Result<bool, String> {
        self.runtime.public_standard_module(procedure, qualifier, false)
            .map(|entry| entry.is_some()).map_err(|error| error.to_string())
    }

    pub(crate) fn call_addin_entry(
        &mut self, document: &mut ibis_doc_model::Document, specification: &str,
        arguments: Vec<ibis_vba::Value>, optional: bool,
    ) -> Result<Option<ibis_vba::Evaluation>, crate::vba_host::WorkbookMacroError> {
        self.call_addin_entry_with_caller(document, specification, arguments, optional, None)
    }

    pub(crate) fn call_addin_entry_with_caller(
        &mut self, document: &mut ibis_doc_model::Document, specification: &str,
        arguments: Vec<ibis_vba::Value>, optional: bool, caller: Option<crate::vba_host::addins::CallerContext<'_>>,
    ) -> Result<Option<ibis_vba::Evaluation>, crate::vba_host::WorkbookMacroError> {
        let (module, procedure) = specification.rsplit_once('.').map_or((None, specification), |(module, proc)| (Some(module), proc));
        let Some(module) = self.runtime.public_standard_module(procedure, module, optional)? else {
            return Ok(None);
        };
        let worksheet = document.presentation().slides.first().map(|slide| slide.id)
            .ok_or_else(|| crate::vba_host::WorkbookMacroError::Runtime(ibis_vba::RuntimeError::new(1004, None, "The add-in has no worksheet host")))?;
        self.runtime.dispatch(document, worksheet, WorkbookExecution::StandardEntry {
            module, procedure: procedure.into(), arguments, caller,
        }, &mut self.sheets, self.workbook.as_mut(), &mut self.enabled).map(Some)
    }

    pub(crate) fn addin_event(
        &mut self, document: &mut ibis_doc_model::Document, installed: bool, enabled: bool,
    ) -> Result<(), String> {
        let worksheet = document.presentation().slides.first().ok_or("The add-in has no worksheet host")?.id;
        self.enabled = enabled;
        let (legacy, event) = if installed {
            ("Auto_Add", "Workbook_AddinInstall")
        } else {
            ("Auto_Remove", "Workbook_AddinUninstall")
        };
        self.call_addin_entry(document, legacy, Vec::new(), true).map_err(|error| error.to_string())?;
        self.workbook_callback(document, worksheet, event, None, None)
    }

    fn apply_drafts(
        &mut self,
        modules: &[Module],
        sheets: &[(ibis_doc_model::SlideId, String)],
        workbook: Option<usize>,
        automation: &[ibis_vba::AutomationClass],
        references: references::ReferenceBindings,
    ) -> Result<(), String> {
        let report = project_diagnostic_report(modules, automation, references.clone());
        if let Some(issue) = report.messages.into_iter().next() {
            return Err(issue);
        }
        let mut updated = build_workbook_events(modules, sheets, workbook, automation, references)?;
        updated.runtime.share_objects_from(&self.runtime);
        updated.enabled = self.enabled;
        updated.scheduler = self.scheduler.take();
        *self = updated;
        Ok(())
    }

    fn change(
        &mut self,
        document: &mut ibis_doc_model::Document,
        worksheet: ibis_doc_model::SlideId,
        target: Vec<ibis_doc_model::CellRange>,
    ) -> Result<(), String> {
        let (sheet, book) = debugging::LiveEvent::Change.procedures();
        self.dispatch(document, worksheet, sheet, book, target, true)
    }

    fn workbook_callback(
        &mut self,
        document: &mut ibis_doc_model::Document,
        sheet: ibis_doc_model::SlideId,
        procedure: &str,
        argument: Option<bool>,
        cancel: Option<&mut bool>,
    ) -> Result<(), String> {
        self.monitored_workbook_callback(document, sheet, procedure, argument, cancel, None)
    }

    fn monitored_workbook_callback(
        &mut self,
        document: &mut ibis_doc_model::Document,
        sheet: ibis_doc_model::SlideId,
        procedure: &str,
        argument: Option<bool>,
        cancel: Option<&mut bool>,
        monitor: Option<crate::vba_host::ExecutionMonitor<'_>>,
    ) -> Result<(), String> {
        if !self.enabled
            || !(self.workbook.as_ref().is_some_and(|book| book.has_procedure(procedure))
                || crate::vba_host::application_workbook_event(procedure).is_some()
                    && self.has_application_events())
        {
            return Ok(());
        }
        self.runtime
            .dispatch_inner(
                document,
                sheet,
                WorkbookExecution::WorkbookCallback {
                    procedure,
                    arguments: argument.map(ibis_vba::Value::Boolean).into_iter().collect(),
                    cancel,
                },
                &mut self.sheets,
                self.workbook.as_mut(),
                &mut self.enabled,
                monitor,
            )
            .map(|_| ())
            .map_err(|error| error.to_string())
    }

    pub(crate) fn close(
        mut self,
        document: &mut ibis_doc_model::Document,
        sheet: ibis_doc_model::SlideId,
        selection: Option<WorkbookSelection>,
        active: bool,
        manual_runner: Option<&mut WorkbookMacro>,
    ) -> Result<(), String> {
        self.runtime.set_selection(selection);
        let mut result = Ok(());
        if active {
            result = self.workbook_callback(document, sheet, "Workbook_Deactivate", None, None);
        }
        let released = self.runtime.dispatch(
            document, sheet, WorkbookExecution::UnloadProject { manual_runner }, &mut self.sheets,
            self.workbook.as_mut(), &mut self.enabled,
        ).map(|_| ()).map_err(|error| error.to_string());
        result.and(released)
    }

    fn new_sheet(
        &mut self,
        document: &mut ibis_doc_model::Document,
        worksheet: ibis_doc_model::SlideId,
        amend: bool,
        mut observer: Option<&mut debugging::Observation>,
    ) -> Result<(), String> {
        if let Some(trace) = &mut observer {
            trace.record(document, worksheet, &[]);
        }
        if !self.enabled {
            return Ok(());
        }
        self.runtime.dispatch_inner(
            document, worksheet,
            WorkbookExecution::Event {
                procedures: ("", "Workbook_NewSheet"), target: Vec::new(), amend,
            },
            &mut self.sheets, self.workbook.as_mut(), &mut self.enabled,
            observer.map(debugging::Observation::monitor),
        ).map(|_| ()).map_err(|error| error.to_string())
    }

    fn confirmed_sheet_delete(
        &mut self,
        document: &mut ibis_doc_model::Document,
        worksheet: ibis_doc_model::SlideId,
        mut observer: Option<&mut debugging::Observation>,
    ) -> Result<(), String> {
        if let Some(trace) = &mut observer {
            trace.record(document, worksheet, &[]);
        }
        self.runtime
            .dispatch_inner(
                document,
                worksheet,
                WorkbookExecution::ConfirmedSheetDelete,
                &mut self.sheets,
                self.workbook.as_mut(),
                &mut self.enabled,
                observer.map(debugging::Observation::monitor),
            )
            .map(|_| ())
            .map_err(|error| error.to_string())
    }

    fn activation(
        &mut self,
        document: &mut ibis_doc_model::Document,
        worksheet: ibis_doc_model::SlideId,
        activated: bool,
        mut trace: Option<&mut debugging::Observation>,
    ) -> Result<(), String> {
        let event = if activated { debugging::LiveEvent::Activate } else { debugging::LiveEvent::Deactivate };
        let (sheet, book) = event.procedures();
        if let Some(trace) = trace.as_mut() {
            trace.record(document, worksheet, &[]);
        }
        // The first handler may disable events before the workbook callback.
        for procedures in [(sheet, ""), ("", book)] {
            if !self.enabled {
                break;
            }
            self.runtime.dispatch_inner(
                document, worksheet, WorkbookExecution::Event { procedures, target: Vec::new(), amend: false },
                &mut self.sheets, self.workbook.as_mut(), &mut self.enabled,
                trace.as_deref_mut().map(debugging::Observation::monitor),
            ).map_err(|error| error.to_string())?;
        }
        Ok(())
    }

    fn has_handlers(&self, worksheet: ibis_doc_model::SlideId, procedures: (&str, &str)) -> bool {
        self.enabled && (
            self.sheets.get(&worksheet).is_some_and(|sheet| sheet.has_procedure(procedures.0))
                || self.workbook.as_ref().is_some_and(|book| book.has_procedure(procedures.1))
                || self.has_application_events()
        )
    }

    fn before_click(
        &mut self,
        document: &mut ibis_doc_model::Document,
        worksheet: ibis_doc_model::SlideId,
        action: SheetClickEvent,
        row: u32,
        column: u32,
        mut trace: Option<&mut debugging::Observation>,
    ) -> Result<bool, String> {
        let procedures = action.procedures();
        if !self.has_handlers(worksheet, procedures) {
            return Ok(false);
        }
        let mut cancel = false;
        let target = vec![ibis_doc_model::CellRange {
            first_row: row, last_row: row, first_column: column, last_column: column,
        }];
        if let Some(trace) = trace.as_mut() {
            trace.record(document, worksheet, &target);
        }
        self.runtime.dispatch_inner(
            document, worksheet, WorkbookExecution::CancellableEvent { procedures, target, cancel: &mut cancel },
            &mut self.sheets, self.workbook.as_mut(), &mut self.enabled,
            trace.map(debugging::Observation::monitor),
        ).map_err(|error| error.to_string())?;
        Ok(cancel)
    }

    fn has_application_events(&self) -> bool {
        self.runtime.may_handle_application_events()
            || self.workbook.as_ref().is_some_and(WorkbookMacro::may_handle_application_events)
            || self.sheets.values().any(WorkbookMacro::may_handle_application_events)
    }

    fn calculate_grid_edits(
        &mut self,
        document: &mut ibis_doc_model::Document,
        targets: &SheetChangeTargets,
        calculated: &mut Vec<ibis_doc_model::SlideId>,
    ) -> Result<(), String> {
        if !self.runtime.has_worksheet_functions()
            || document.presentation().workbook.as_ref()
                .is_some_and(|book| book.calc_mode == ibis_doc_model::CalcMode::Manual)
        {
            return Ok(());
        }
        let view = ibis_doc_model::sheet_calc::BookView::new(document.presentation());
        // Bound the addresses inspected independently from the number of
        // cells a macro may write. A discontiguous paste can have thousands
        // of input cells and a single project formula as its only output.
        let mut inputs = std::collections::BTreeSet::new();
        let mut first = None;
        for (sheet, areas) in targets {
            let Some(index) = view.index_of_slide(*sheet) else { continue };
            for &area in areas {
                first.get_or_insert((*sheet, area.first_row, area.first_column));
                let rows = u64::from(area.last_row) + 1 - u64::from(area.first_row);
                let columns = u64::from(area.last_column) + 1 - u64::from(area.first_column);
                if rows * columns > crate::vba_host::MAX_CELL_WRITES as u64 {
                    // Large rectangles are never expanded into individual
                    // addresses, even for a whole-sheet paste.
                    inputs.extend(view.formula_roots_in_edit(index, area));
                } else {
                    for row in area.first_row..=area.last_row {
                        for column in area.first_column..=area.last_column {
                            inputs.insert((index, row, column));
                        }
                    }
                }
                if inputs.len() as u64 > crate::vba_host::MAX_RANGE_INSPECT_CELLS {
                    return Err("Project formula grid inspection limit exceeded".into());
                }
            }
        }
        let Some((sheet, row, column)) = first else { return Ok(()) };
        let mut edits: Vec<_> = inputs.into_iter().filter_map(|(tab, row, col)| {
            Some((view.worksheet_id(tab)?, row, col))
        }).collect();
        // Even without static dependents, Application.Volatile must run.
        if edits.is_empty() {
            edits.push((sheet, row, column));
        }
        drop(view);
        self.runtime.dispatch(
            document, sheet, WorkbookExecution::GridCalculation { edits, calculated },
            &mut self.sheets, self.workbook.as_mut(), &mut self.enabled,
        ).map(|_| ()).map_err(|error| error.to_string())
    }

    fn has_change_handler(&self) -> bool {
        self.enabled
            && (self.sheets.values().any(|sheet| sheet.has_procedure("Worksheet_Change"))
                || self.workbook.as_ref().is_some_and(|book| book.has_procedure("Workbook_SheetChange"))
                || self.has_application_events())
    }

    fn has_change_handler_on(&self, worksheet: ibis_doc_model::SlideId) -> bool {
        self.has_handlers(worksheet, debugging::LiveEvent::Change.procedures())
    }

    fn has_calculation_handler(&self, sheet: ibis_doc_model::SlideId) -> bool {
        self.has_handlers(sheet, debugging::LiveEvent::Calculate.procedures())
    }

    fn calculation(
        &mut self,
        document: &mut ibis_doc_model::Document,
        sheet: ibis_doc_model::SlideId,
    ) -> Result<(), String> {
        let (sheet_handler, book_handler) = debugging::LiveEvent::Calculate.procedures();
        self.dispatch(document, sheet, sheet_handler, book_handler, Vec::new(), true)
    }

    fn has_selection_handler(&self, worksheet: ibis_doc_model::SlideId) -> bool {
        self.has_handlers(worksheet, debugging::LiveEvent::SelectionChange.procedures())
    }

    fn selection(
        &mut self,
        document: &mut ibis_doc_model::Document,
        worksheet: ibis_doc_model::SlideId,
        before: &[ibis_doc_model::CellRange],
        target: Vec<ibis_doc_model::CellRange>,
    ) -> Result<(), String> {
        if target.is_empty() || before == target || !self.has_selection_handler(worksheet) {
            return Ok(());
        }
        let (sheet_handler, book_handler) = debugging::LiveEvent::SelectionChange.procedures();
        self.dispatch(document, worksheet, sheet_handler, book_handler, target, false)
    }

    fn dispatch(
        &mut self,
        document: &mut ibis_doc_model::Document,
        worksheet: ibis_doc_model::SlideId,
        sheet_event: &str,
        workbook_event: &str,
        target: Vec<ibis_doc_model::CellRange>,
        amend: bool,
    ) -> Result<(), String> {
        if !self.enabled {
            return Ok(());
        }
        self.runtime
            .dispatch(
                document,
                worksheet,
                WorkbookExecution::Event {
                    procedures: (sheet_event, workbook_event),
                    target,
                    amend,
                },
                &mut self.sheets,
                self.workbook.as_mut(),
                &mut self.enabled,
            )
            .map(|_| ())
            .map_err(|error| error.to_string())
    }
}

fn workbook_module_index(modules: &[Module], code_name: Option<&str>) -> Option<usize> {
    modules.iter().position(|module| {
        module.kind == ModuleKind::Document
            && module
                .name
                .eq_ignore_ascii_case(code_name.unwrap_or("ThisWorkbook"))
    })
}

pub(crate) fn saved_workbook_events(source: &ibis_formats::Source) -> Result<WorkbookEvents, String> {
    let project = source
        .workbook_vba_project(MAX_PROJECT_BYTES)
        .map_err(|error| error.to_string())?
        .ok_or_else(|| text("xlsx.vba-inspect-empty").to_string())?;
    let bindings = completion::EditorCompletions::default();
    bindings.set_reference_types(references::startup_reference_enums(&project));
    let automation = references::automation_classes(&project);
    let modules = inspect_project(project)?;
    let sheets = source
        .worksheet_vba_code_names()
        .map_err(|error| error.to_string())?;
    let code_name = source
        .workbook_vba_code_name()
        .map_err(|error| error.to_string())?;
    let workbook = workbook_module_index(&modules, code_name.as_deref());
    let events = build_workbook_events(&modules, &sheets, workbook, &automation, bindings.reference_bindings())?;
    events.runtime.set_code_names(code_name, sheets);
    Ok(events)
}

fn build_workbook_events(
    modules: &[Module],
    sheets: &[(ibis_doc_model::SlideId, String)],
    workbook: Option<usize>,
    automation: &[ibis_vba::AutomationClass],
    references: references::ReferenceBindings,
) -> Result<WorkbookEvents, String> {
    let mut events = load_sheet_events(modules, sheets, automation, references.clone())?;
    events.workbook = workbook
        .map(|index| compile_workbook_module_with_references(modules, index, automation, references))
        .transpose()?;
    Ok(events)
}

fn load_sheet_events(
    modules: &[Module],
    bindings: &[(ibis_doc_model::SlideId, String)],
    automation: &[ibis_vba::AutomationClass],
    references: references::ReferenceBindings,
) -> Result<WorkbookEvents, String> {
    let mut sheets = std::collections::BTreeMap::new();
    for (worksheet, name) in bindings {
        let Some(index) = modules.iter().position(|module| {
            module.kind == ModuleKind::Document && module.name.eq_ignore_ascii_case(name)
        }) else {
            continue;
        };
        let module = &modules[index];
        let source = module
            .draft
            .as_deref()
            .unwrap_or(&module.source)
            .to_ascii_lowercase();
        const SHEET_EVENTS: [&str; 8] = [
            "worksheet_change",
            "worksheet_activate",
            "worksheet_deactivate",
            "worksheet_selectionchange",
            "worksheet_calculate",
            "worksheet_beforedoubleclick",
            "worksheet_beforerightclick",
            "worksheet_beforedelete",
        ];
        if !SHEET_EVENTS.iter().any(|event| source.contains(event)) {
            continue;
        }
        let runtime = compile_workbook_module_with_references(modules, index, automation, references.clone())?;
        if SHEET_EVENTS
            .iter()
            .any(|event| runtime.has_procedure(event))
        {
            sheets.insert(*worksheet, runtime);
        }
    }
    let (enums, issues) = project_enum_catalog(modules);
    if let Some(issue) = issues.into_iter().next() {
        return Err(issue);
    }
    let interfaces = references.with_interfaces(automation);
    let automation = interfaces.as_ref();
    let reference_longs = references.longs.clone();
    let constants = project_constant_catalog_with_references(
        modules, &enums, &project_types(modules, automation), references,
    );
    let classes = compile_workbook_classes(modules, &enums, &constants, None)?;
    let standards = modules
        .iter()
        .filter(|module| module.kind == ModuleKind::Standard)
        .map(|module| {
            parse_project_module(modules, module, &enums, &constants)
                .map(|compiled| (module.name.as_str(), module_source(module), compiled))
                .map_err(|error| format!("{}: {error}", module.name))
        })
        .collect::<Result<Vec<_>, _>>()?;
    let mut runtime = WorkbookEventRuntime::with_standard_modules(standards, &classes, automation)
        .map_err(|error| error.to_string())?;
    runtime.dialog_sources = modules.iter()
        .map(|m| (m.name.clone(), module_source(m).to_owned(), m.compiler_constants.clone()))
        .collect();
    runtime.reference_constants = reference_longs;
    runtime.set_form_designs(project_form_designs(modules));
    Ok(WorkbookEvents {
        enabled: true,
        scheduler: None,
        grid_selection_before: None,
        runtime,
        sheets,
        workbook: None,
    })
}

type SheetChangeTargets = Vec<(ibis_doc_model::SlideId, Vec<ibis_doc_model::CellRange>)>;

pub(crate) fn editor_change_targets(
    commands: &[ibis_doc_model::Command],
    book: &ibis_doc_model::Presentation,
) -> SheetChangeTargets {
    if let [ibis_doc_model::Command::Sheet(ibis_doc_model::SheetCommand::RemoveDuplicates {
        sheet, range, header, ..
    })] = commands {
        return book.slide(*sheet)
            .and_then(ibis_doc_model::sheet_calc::sheet_of_slide)
            .and_then(|model| crate::vba_host::range_remove_duplicates::change_target(model, *range, *header))
            .map(|area| (*sheet, vec![area])).into_iter().collect();
    }
    if let [ibis_doc_model::Command::Sheet(ibis_doc_model::SheetCommand::SetTable { sheet, cells, .. })] = commands
        && let Some(model) = ibis_doc_model::sheet_calc::worksheet_by_id(book, *sheet)
    {
        use ibis_doc_model::{CellEdit, CellInput, Command, SheetCommand};
        let edits = cells.iter().filter(|edit| {
            let current = model.cell(edit.row, edit.column);
            match &edit.input {
                CellInput::Clear => current.is_some_and(|cell| !cell.value.is_empty() || cell.formula.is_some()),
                CellInput::Value(value) => current.is_none_or(|cell| cell.formula.is_some() || cell.value != *value),
                CellInput::Formula(formula) => {
                    current.and_then(|cell| cell.formula.as_deref()).map(|text| text.trim_start_matches('='))
                        != Some(formula.trim_start_matches('='))
                }
            }
        }).map(|edit| CellEdit {
            row: edit.row,
            column: edit.column,
            input: edit.input.clone(),
        }).collect();
        return sheet_change_targets(&[Command::Sheet(SheetCommand::SetCells { sheet: *sheet, edits })]);
    }
    sheet_change_targets(commands)
}

pub(crate) fn sheet_change_targets(commands: &[ibis_doc_model::Command]) -> SheetChangeTargets {
    use ibis_doc_model::{CellRange, Command, SheetCommand};
    let mut rectangles = std::collections::BTreeMap::<_, Vec<_>>::new();
    let cell = |row, column| CellRange {
        first_row: row,
        last_row: row,
        first_column: column,
        last_column: column,
    };
    for command in commands {
        match command {
            Command::Sheet(SheetCommand::SetCells { sheet, edits }) => {
                rectangles
                    .entry(*sheet)
                    .or_default()
                    .extend(edits.iter().map(|edit| cell(edit.row, edit.column)));
            }
            Command::Sheet(SheetCommand::PasteCells { sheet, cells }) => {
                rectangles
                    .entry(*sheet)
                    .or_default()
                    .extend(cells.iter().map(|entry| cell(entry.row, entry.column)));
            }
            Command::Sheet(SheetCommand::InsertOrDeleteCells { sheet, range, .. }) => {
                rectangles.entry(*sheet).or_default().push(*range);
            }
            Command::Sheet(
                SheetCommand::Insert {
                    sheet,
                    axis,
                    at,
                    count,
                }
                | SheetCommand::Delete {
                    sheet,
                    axis,
                    at,
                    count,
                },
            ) => {
                if let Some(area) = crate::vba_host::range_delete::axis_range(*axis, *at, *count) {
                    rectangles.entry(*sheet).or_default().push(area);
                }
            }
            Command::Sheet(SheetCommand::MoveCells {
                sheet,
                from,
                row,
                column,
            }) => {
                let destination = CellRange {
                    first_row: *row,
                    first_column: *column,
                    last_row: row.saturating_add(from.last_row.saturating_sub(from.first_row)),
                    last_column: column
                        .saturating_add(from.last_column.saturating_sub(from.first_column)),
                };
                if destination != *from {
                    rectangles
                        .entry(*sheet)
                        .or_default()
                        .extend([*from, destination]);
                }
            }
            _ => {}
        }
    }
    rectangles
        .into_iter()
        .filter_map(|(sheet, ranges)| {
            let areas = disjoint_areas(&ranges);
            (!areas.is_empty()).then_some((sheet, areas))
        })
        .collect()
}

fn disjoint_areas(ranges: &[ibis_doc_model::CellRange]) -> Vec<ibis_doc_model::CellRange> {
    use ibis_doc_model::CellRange;
    use std::collections::BTreeMap;

    let mut edges = BTreeMap::<u32, Vec<((u32, u32), i32)>>::new();
    for range in ranges {
        let Some(end) = range.last_row.checked_add(1) else {
            continue;
        };
        let columns = (range.first_column, range.last_column);
        edges.entry(range.first_row).or_default().push((columns, 1));
        edges.entry(end).or_default().push((columns, -1));
    }
    let mut active = BTreeMap::<(u32, u32), i32>::new();
    let mut rectangles: Vec<CellRange> = Vec::new();
    let mut prior = BTreeMap::<(u32, u32), usize>::new();
    let mut edges = edges.into_iter().peekable();
    while let Some((row, changes)) = edges.next() {
        for (columns, change) in changes {
            let count = active.entry(columns).or_default();
            *count += change;
            if *count == 0 {
                active.remove(&columns);
            }
        }
        let Some((upper, _)) = edges.peek() else {
            break;
        };
        let mut spans: Vec<(u32, u32)> = Vec::new();
        for &(first, last) in active.keys() {
            if let Some((_, previous_last)) = spans.last_mut()
                && first <= previous_last.saturating_add(1)
            {
                *previous_last = (*previous_last).max(last);
            } else {
                spans.push((first, last));
            }
        }
        let mut next = BTreeMap::new();
        for columns @ (first_column, last_column) in spans {
            let index = if let Some(&index) = prior.get(&columns) {
                rectangles[index].last_row = upper - 1;
                index
            } else {
                let index = rectangles.len();
                rectangles.push(CellRange {
                    first_row: row,
                    last_row: upper - 1,
                    first_column,
                    last_column,
                });
                index
            };
            next.insert(columns, index);
        }
        prior = next;
    }
    rectangles
}

fn save_project_copy(
    source: &ibis_formats::Source,
    presentation: &ibis_doc_model::Presentation,
    edits: &[(String, String)],
    forms: &[(String, Vec<u8>)],
    path: &Path,
    operation: ProjectCopyEdit,
) -> Result<(), String> {
    let mut project = source
        .workbook_vba_project(MAX_PROJECT_BYTES)
        .map_err(|error| error.to_string())?
        .ok_or("The workbook has no embedded VBA project")?;
    for (name, code) in edits {
        if !matches!(&operation, ProjectCopyEdit::RemoveModule(removed) if removed == name) {
            project = writer::replace_source(project, name, code)?;
        }
    }
    for (name, form) in forms {
        project = writer::replace_form_design(project, name, form)?;
    }
    project = match operation {
        ProjectCopyEdit::Existing => project,
        ProjectCopyEdit::InsertForm => writer::append_blank_form(project)?,
        ProjectCopyEdit::InsertModule(kind) => writer::append_component(project, kind)?,
        ProjectCopyEdit::RemoveModule(name) => writer::remove_module(project, &name)?,
        ProjectCopyEdit::RenameModule(name, replacement) => writer::rename_module(project, &name, &replacement)?,
        ProjectCopyEdit::ImportModule(path) => {
            let extension = path.extension().and_then(|extension| extension.to_str()).unwrap_or_default();
            let kind = [ModuleKind::Standard, ModuleKind::Class]
                .into_iter()
                .find(|kind| kind.source_extension().is_some_and(|candidate| candidate.eq_ignore_ascii_case(extension)))
                .ok_or("The imported module needs a .bas or .cls extension")?;
            let mut bytes = Vec::new();
            std::fs::File::open(path)
                .map_err(|error| error.to_string())?
                .take(MAX_MODULE_BYTES as u64 + 1)
                .read_to_end(&mut bytes)
                .map_err(|error| error.to_string())?;
            writer::append_module_file(project, kind, &bytes)?
        }
        ProjectCopyEdit::FormShowModal(name, modal) => writer::set_form_show_modal(project, &name, modal)?,
        ProjectCopyEdit::EditFormControls(name, edit) => {
            writer::edit_form_controls(project, &name, &edit)?
        }
        ProjectCopyEdit::DescribeModule(name, description) => {
            writer::set_module_description(project, &name, &description)?
        }
        ProjectCopyEdit::Reference(edit) => writer::edit_references(project, &edit)?,
    };
    let bytes = source
        .save_with_workbook_vba_project(presentation, project, Default::default())
        .map_err(|error| error.to_string())?;
    let add_in = source
        .workbook_is_add_in()
        .map_err(|error| error.to_string())?;
    persist_vba_copy(path, &bytes, if add_in { "xlam" } else { "xlsm" })
}

pub(crate) fn save_new_project_copy(
    source: &ibis_formats::Source,
    presentation: &ibis_doc_model::Presentation,
    draft: &str,
    path: &Path,
) -> Result<(), String> {
    let add_in = path
        .extension()
        .and_then(|extension| extension.to_str())
        .is_some_and(|extension| extension.eq_ignore_ascii_case("xlam"));
    let create_project = |workbook: &str, sheets: &[String]| {
        writer::create_workbook_project(draft, workbook, sheets).map_err(ibis_formats::Error::new)
    };
    let bytes = if add_in {
        source.save_with_new_workbook_vba_add_in(presentation, create_project)
    } else {
        source.save_with_new_workbook_vba_project(presentation, create_project)
    }
    .map_err(|error| error.to_string())?;
    persist_vba_copy(path, &bytes, if add_in { "xlam" } else { "xlsm" })
}

fn persist_vba_copy(path: &Path, bytes: &[u8], expected_extension: &str) -> Result<(), String> {
    if !path
        .extension()
        .and_then(|extension| extension.to_str())
        .is_some_and(|extension| extension.eq_ignore_ascii_case(expected_extension))
    {
        return Err(format!(
            "The VBA export needs an .{expected_extension} extension"
        ));
    }
    let directory = path.parent().ok_or("The save directory is unavailable")?;
    let mut temporary =
        tempfile::NamedTempFile::new_in(directory).map_err(|error| error.to_string())?;
    temporary
        .write_all(bytes)
        .and_then(|()| temporary.as_file().sync_all())
        .map_err(|error| error.to_string())?;
    temporary
        .persist_noclobber(path)
        .map_err(|error| error.to_string())?;
    Ok(())
}

pub(crate) fn workbook_has_stdole(source: &ibis_formats::Source) -> Result<bool, String> {
    match source.workbook_vba_project(MAX_PROJECT_BYTES).map_err(|e| e.to_string())? {
        Some(bytes) => references::has_stdole(&bytes),
        None => Ok(true), // A new VBA project receives the default references.
    }
}

fn read_sql_schema(path: &std::path::Path) -> Result<embedded_sql::TableSchema, &'static str> {
    use std::io::Read as _;
    const MAX_SCHEMA_BYTES: u64 = 1024 * 1024;
    #[cfg(not(target_family = "wasm"))]
    if sqlite_schema::accepts(path) {
        return sqlite_schema::read(path);
    }
    let invalid = "xlsx.vba-sql-schema-invalid";
    let input = std::fs::File::open(path).map_err(|_| invalid)?;
    if !input.metadata().map_err(|_| invalid)?.is_file() {
        return Err(invalid);
    }
    let mut sql = String::new();
    input.take(MAX_SCHEMA_BYTES + 1).read_to_string(&mut sql).map_err(|_| invalid)?;
    if sql.len() as u64 > MAX_SCHEMA_BYTES {
        return Err(invalid);
    }
    let result = embedded_sql::imported_table_schema(&sql);
    if result.is_empty() {
        return Err("xlsx.vba-sql-schema-empty");
    }
    Ok(result)
}

pub(crate) fn workbook_module_has_source(source: &ibis_formats::Source, code_name: &str) -> Result<bool, String> {
    let Some(bytes) = source.workbook_vba_project(MAX_PROJECT_BYTES).map_err(|error| error.to_string())?
    else { return Ok(false) };
    Ok(inspect_project(bytes)?.iter().any(|module| {
        module.kind == ModuleKind::Document && module.name.eq_ignore_ascii_case(code_name)
            && module_source(module).lines().any(|line| {
                let line = line.trim();
                !line.is_empty() && !line.to_ascii_lowercase().starts_with("attribute ")
            })
    }))
}

fn inspect_project(bytes: Vec<u8>) -> Result<Vec<Module>, String> {
    if bytes.len() > MAX_PROJECT_BYTES {
        return Err("VBA project exceeds the import size limit".into());
    }
    // Upstream ovba asserts on some malformed directories in debug builds.
    std::panic::catch_unwind(|| read_project(bytes))
        .map_err(|_| "Invalid or unsupported VBA project directory".to_string())?
}

fn read_project(bytes: Vec<u8>) -> Result<Vec<Module>, String> {
    let mut file = cfb::CompoundFile::open(Cursor::new(bytes.as_slice()))
        .map_err(|error| error.to_string())?;
    let metadata = read_stream(&mut file, "/PROJECT", MAX_DIRECTORY_BYTES)?;
    if !project_is_unlocked(&metadata) {
        return Err("The VBA project is protected or its protection state is invalid".into());
    }
    let (project, directory) = open_project_directory(&bytes)?;
    let compiler_constants = read_compiler_constants(&directory)?;
    if project.modules.len() > MAX_MODULES {
        return Err("Too many modules in the VBA project".into());
    }
    let encoding = codepage::to_encoding(project.information.code_page)
        .ok_or("Unsupported VBA project metadata code page")?;
    let (metadata, invalid) = encoding.decode_without_bom_handling(&metadata);
    if invalid {
        return Err("Invalid VBA project metadata encoding".into());
    }
    let kinds = project_module_kinds(&metadata);
    let mut names = std::collections::HashSet::new();
    let mut modules = Vec::new();
    let mut size = 0usize;
    for module in &project.modules {
        if !names.insert(module.name.to_ascii_lowercase()) {
            return Err("Duplicate VBA module name".into());
        }
        let stream = Path::new(&module.stream_name);
        if module.stream_name.contains(['/', '\\'])
            || !matches!(stream.components().next(), Some(Component::Normal(_)))
        {
            return Err("Invalid VBA module stream name".into());
        }
        let stream = read_stream(&mut file, Path::new("/VBA").join(stream), MAX_PROJECT_BYTES)?;
        let compressed = stream
            .get(module.text_offset..)
            .ok_or("Invalid VBA module source offset")?;
        validate_compressed(compressed, MAX_MODULE_BYTES)?;
        let source = project
            .module_source(&module.name)
            .map_err(|error| error.to_string())?;
        size += source.len();
        if size > MAX_SOURCE_BYTES {
            return Err("VBA source exceeds the display limit".into());
        }
        let kind = if matches!(module.module_type, ovba::ModuleType::Procedural) {
            ModuleKind::Standard
        } else {
            kinds
                .get(&module.name.to_lowercase())
                .copied()
                .unwrap_or(ModuleKind::Unknown)
        };
        let design = (kind == ModuleKind::Form).then(|| {
            let storage = Path::new("/").join(&module.stream_name);
            let mut design = read_stream(&mut file, storage.join("f"), MAX_DIRECTORY_BYTES)
                .and_then(form::FormDesign::read)?;
            if let Ok(frame) = read_stream(&mut file, storage.join("\u{3}VBFrame"), MAX_DIRECTORY_BYTES) {
                let code_page = project.information.code_page;
                design.set_frame_text(
                    writer::read_frame_text(&frame, code_page, "Caption"),
                    writer::read_frame_text(&frame, code_page, "Tag"),
                );
                design.modeless_by_default = writer::frame_modeless(&frame, code_page);
            }
            design.load_frames(&mut file, &storage, 0);
            Ok(design)
        });
        let form_objects = (kind == ModuleKind::Form)
            .then(|| {
                read_stream(
                    &mut file,
                    Path::new("/").join(&module.stream_name).join("o"),
                    MAX_DIRECTORY_BYTES,
                )
                .ok()
            })
            .flatten();
        modules.push(Module {
            code_page: project.information.code_page,
            compiler_constants: Arc::clone(&compiler_constants),
            name: module.name.clone(),
            kind,
            design,
            form_objects,
            source,
            draft: None,
            read_only: module.read_only,
        });
    }
    Ok(modules)
}

fn open_directory(bytes: &[u8]) -> Result<ovba::Project, String> {
    open_project_directory(bytes).map(|(project, _)| project)
}

fn open_project_directory(bytes: &[u8]) -> Result<(ovba::Project, Vec<u8>), String> {
    let mut scratch =
        cfb::CompoundFile::open(Cursor::new(bytes.to_vec())).map_err(|error| error.to_string())?;
    let compressed = read_stream(&mut scratch, "/VBA/dir", MAX_DIRECTORY_BYTES)?;
    let mut directory = decompress(&compressed, MAX_DIRECTORY_BYTES)?;
    let terminator_end = directory
        .iter()
        .rposition(|&byte| byte != 0)
        .and_then(|last| {
            (directory[last] == 0x10 && directory.len() > last + 6).then_some(last + 6)
        });
    let input = if let Some(end) = terminator_end {
        // Extra zero bytes after the MS-OVBA project terminator occur in real workbooks.
        // The published parser expects EOF there. Normalize only the temporary parse copy.
        directory.truncate(end);
        scratch
            .create_stream("/VBA/dir")
            .and_then(|mut stream| stream.write_all(&writer::compress(&directory)))
            .map_err(|error| error.to_string())?;
        scratch.flush().map_err(|error| error.to_string())?;
        scratch.into_inner().into_inner()
    } else {
        bytes.to_vec()
    };
    let project = ovba::open_project(input).map_err(|error| error.to_string())?;
    Ok((project, directory))
}

/// Read MS-OVBA PROJECTCONSTANTS following the PROJECTVERSION information record.
fn read_compiler_constants(mut records: &[u8]) -> Result<CompilerConstants, String> {
    let invalid = || "Invalid VBA project compilation constants".to_owned();
    loop {
        let (id, size, remaining) = directory_record_header(records).ok_or_else(invalid)?;
        // PROJECTVERSION declares a reserved field of 4 but its version also has a minor word.
        if id == 0x0009 {
            records = remaining.get(6..).ok_or_else(invalid)?;
            break;
        }
        records = remaining.get(size..).ok_or_else(invalid)?;
    }
    if !records.starts_with(&[0x0c, 0x00]) {
        return Ok(Arc::default());
    }
    let (_, size, remaining) = directory_record_header(records).ok_or_else(invalid)?;
    if size > 1015 {
        return Err(invalid());
    }
    let unicode = remaining.get(size..).ok_or_else(invalid)?;
    let (_, size, remaining) = directory_record_header(unicode).ok_or_else(invalid)?;
    let payload = remaining.get(..size).ok_or_else(invalid)?;
    let units = payload.as_chunks::<2>();
    if !units.1.is_empty() {
        return Err(invalid());
    }
    let decoded = String::from_utf16(
        &units
            .0
            .iter()
            .copied()
            .map(u16::from_le_bytes)
            .collect::<Vec<_>>(),
    )
    .map_err(|_| invalid())?;
    if decoded.is_empty() {
        return Ok(Arc::default());
    }
    let mut names = std::collections::HashSet::new();
    decoded
        .split(':')
        .map(|binding| {
            let (name, value) = binding.split_once('=').ok_or_else(invalid)?;
            let name = name.trim();
            let mut chars = name.chars();
            if !chars.next().is_some_and(char::is_alphabetic)
                || !chars.all(|ch| ch.is_alphanumeric() || ch == '_')
                || !names.insert(name.to_lowercase())
            {
                return Err(invalid());
            }
            let value = value.trim().parse::<i16>().map_err(|_| invalid())?;
            Ok((name.to_owned(), value))
        })
        .collect::<Result<Vec<_>, _>>()
        .map(Arc::from)
}

fn directory_record_header(bytes: &[u8]) -> Option<(u16, usize, &[u8])> {
    let (id, remaining) = bytes.split_first_chunk()?;
    let (size, remaining) = remaining.split_first_chunk()?;
    Some((
        u16::from_le_bytes(*id),
        u32::from_le_bytes(*size) as usize,
        remaining,
    ))
}

fn project_module_kinds(metadata: &str) -> std::collections::BTreeMap<String, ModuleKind> {
    metadata
        .lines()
        .take_while(|line| !line.trim_start().starts_with('['))
        .filter_map(|line| {
            let (key, value) = line.split_once('=')?;
            let (kind, name) = match key {
                "Class" => (ModuleKind::Class, value),
                "Document" => (ModuleKind::Document, value.split_once('/')?.0),
                "BaseClass" => (ModuleKind::Form, value),
                _ => return None,
            };
            Some((name.to_lowercase(), kind))
        })
        .collect()
}

fn read_stream<R: Read + Seek>(
    file: &mut cfb::CompoundFile<R>,
    path: impl AsRef<Path>,
    limit: usize,
) -> Result<Vec<u8>, String> {
    let mut result = Vec::new();
    file.open_stream(path)
        .map_err(|error| error.to_string())?
        .take(limit as u64 + 1)
        .read_to_end(&mut result)
        .map_err(|error| error.to_string())?;
    if result.len() > limit {
        return Err("VBA stream exceeds the import size limit".into());
    }
    Ok(result)
}

/// MS-OVBA 2.3.1.15 and 2.4.3.3. Only inspect protection flags.
fn project_is_unlocked(project: &[u8]) -> bool {
    let Some(encrypted) = project.split(|&byte| byte == b'\n').find_map(|line| {
        let line = line.strip_suffix(b"\r").unwrap_or(line);
        line.strip_prefix(b"CMG=\"")?.strip_suffix(b"\"")
    }) else {
        return false;
    };
    if !(22..=28).contains(&encrypted.len()) || encrypted.len() % 2 != 0 {
        return false;
    }
    let Some(bytes) = encrypted
        .as_chunks::<2>()
        .0
        .iter()
        .map(|digits| {
            let digits = std::str::from_utf8(digits).ok()?;
            u8::from_str_radix(digits, 16).ok()
        })
        .collect::<Option<Vec<_>>>()
    else {
        return false;
    };
    let [seed, version, key, body @ ..] = bytes.as_slice() else {
        return false;
    };
    if seed ^ version != 2 {
        return false;
    }
    let mut previous = *key;
    let mut earlier = *version;
    let mut plain = seed ^ key;
    let plain: Vec<_> = body
        .iter()
        .map(|&byte| {
            plain = byte ^ earlier.wrapping_add(plain);
            earlier = previous;
            previous = byte;
            plain
        })
        .collect();
    let ignored = usize::from((seed & 6) / 2);
    matches!(plain.get(ignored..), Some([4, 0, 0, 0, flags, _, _, _]) if flags & 7 == 0)
}

/// Check MS-OVBA copy tokens and output length before handing a compressed
/// container to the project decoder. Offsets are relative to a 4 KiB chunk.
fn validate_compressed(data: &[u8], maximum: usize) -> Result<(), String> {
    decompress(data, maximum).map(|_| ())
}

fn decompress(data: &[u8], maximum: usize) -> Result<Vec<u8>, String> {
    let invalid = || "Invalid VBA compressed stream".to_string();
    let Some(mut data) = data.strip_prefix(&[1]) else {
        return Err(invalid());
    };
    let mut contents = Vec::new();
    while !data.is_empty() {
        let header = u16::from_le_bytes(data.first_chunk().copied().ok_or_else(invalid)?);
        let len = (header & 0x0fff) as usize + 3;
        if (header >> 12) & 7 != 3 {
            return Err(invalid());
        }
        let (chunk, rest) = data.split_at_checked(len).ok_or_else(invalid)?;
        let buffer = if header & 0x8000 != 0 {
            decode_chunk(&chunk[2..]).ok_or_else(invalid)?
        } else if len == 4098 {
            chunk[2..].to_vec()
        } else {
            return Err(invalid());
        };
        if contents.len() + buffer.len() > maximum {
            return Err("VBA decompressed stream exceeds the import size limit".into());
        }
        contents.extend(buffer);
        data = rest;
    }
    Ok(contents)
}

fn decode_chunk(mut tokens: &[u8]) -> Option<Vec<u8>> {
    let mut chunk = Vec::new();
    while let Some((&flags, rest)) = tokens.split_first() {
        tokens = rest;
        for bit in 0..8 {
            if tokens.is_empty() {
                break;
            }
            if flags & (1 << bit) == 0 {
                if chunk.len() == 4096 {
                    return None;
                }
                chunk.push(tokens[0]);
                tokens = &tokens[1..];
            } else {
                let bits = usize::BITS - chunk.len().saturating_sub(1).leading_zeros();
                let length_bits = 16 - bits.max(4);
                let token = u16::from_le_bytes(*tokens.first_chunk()?);
                let offset = usize::from(token >> length_bits) + 1;
                let count = usize::from(token & ((1 << length_bits) - 1)) + 3;
                if offset > chunk.len() || chunk.len() + count > 4096 {
                    return None;
                }
                for _ in 0..count {
                    chunk.push(chunk[chunk.len() - offset]);
                }
                tokens = &tokens[2..];
            }
        }
    }
    Some(chunk)
}

#[cfg(test)]
mod tests {
    use super::{MAX_PROJECT_BYTES, inspect_project, validate_compressed};
    use std::io::{Cursor, Write};

    fn write_stream(file: &mut cfb::CompoundFile<Cursor<Vec<u8>>>, path: &str, data: &[u8]) {
        file.create_stream(path).unwrap().write_all(data).unwrap();
    }

    fn compressed_literals(data: &[u8]) -> Vec<u8> {
        let mut output = vec![1, 0, 0];
        for group in data.chunks(8) {
            output.push(0);
            output.extend(group);
        }
        let header = 0xb000 | (output.len() - 4) as u16;
        output[1..3].copy_from_slice(&header.to_le_bytes());
        output
    }

    fn fixture(protection: &[u8], source_offset: u32) -> Vec<u8> {
        fixture_with_constants(protection, source_offset, 932, "")
    }

    fn fixture_with_constants(
        protection: &[u8],
        source_offset: u32,
        code_page: u16,
        constants: &str,
    ) -> Vec<u8> {
        fn record(directory: &mut Vec<u8>, id: u16, value: &[u8]) {
            directory.extend(id.to_le_bytes());
            directory.extend((value.len() as u32).to_le_bytes());
            directory.extend(value);
        }
        let mut dir = Vec::new();
        for (id, value) in [(0x01, 3u32), (0x02, 0x411), (0x14, 0x411)] {
            record(&mut dir, id, &value.to_le_bytes());
        }
        record(&mut dir, 0x03, &code_page.to_le_bytes());
        record(&mut dir, 0x04, b"VBAProject");
        for id in [0x05, 0x40, 0x06, 0x3d] {
            record(&mut dir, id, &[]);
        }
        for id in [0x07, 0x08, 0x09] {
            record(&mut dir, id, &0u32.to_le_bytes());
        }
        dir.extend([0; 2]); // PROJECTVERSION minor version.
        if !constants.is_empty() {
            let encoding = codepage::to_encoding(code_page).unwrap();
            let (encoded, _, failed) = encoding.encode(constants);
            assert!(!failed);
            record(&mut dir, 0x0c, &encoded);
            let unicode: Vec<_> = constants
                .encode_utf16()
                .flat_map(u16::to_le_bytes)
                .collect();
            record(&mut dir, 0x3c, &unicode);
        }
        record(&mut dir, 0x0f, &1u16.to_le_bytes());
        record(&mut dir, 0x13, &0xffffu16.to_le_bytes());
        record(&mut dir, 0x19, b"Module1");
        record(&mut dir, 0x1a, b"Module1");
        record(&mut dir, 0x32, b"M\0o\0d\0u\0l\0e\x001\0");
        record(&mut dir, 0x1c, &[]);
        record(&mut dir, 0x48, &[]);
        record(&mut dir, 0x31, &source_offset.to_le_bytes());
        record(&mut dir, 0x1e, &0u32.to_le_bytes());
        record(&mut dir, 0x2c, &0xffffu16.to_le_bytes());
        record(&mut dir, 0x21, &[]);
        record(&mut dir, 0x2b, &[]);
        record(&mut dir, 0x10, &[]);
        let mut file = cfb::CompoundFile::create(Cursor::new(Vec::new())).unwrap();
        file.create_storage("/VBA").unwrap();
        write_stream(&mut file, "/PROJECT", protection);
        write_stream(&mut file, "/VBA/dir", &compressed_literals(&dir));
        let source: &[u8] = if code_page == 932 {
            b"Option Explicit\r\n' \x93\xfa\x96\x7b\x8c\xea\r\n"
        } else {
            b"Option Explicit\r\n"
        };
        write_stream(&mut file, "/VBA/Module1", &compressed_literals(source));
        file.into_inner().into_inner()
    }

    const UNLOCKED: &[u8] = b"CMG=\"0705D8E3D8EDDBF1DBF1DBF1DBF1\"\r\n";

    #[test]
    #[ignore = "requires IBIS_VBA_WINDOWS_RESAVE pointing to the Excel-resaved form design probe"]
    fn reimports_form_design_and_cells_after_windows_excel_save() {
        let path = std::env::var_os("IBIS_VBA_WINDOWS_RESAVE").unwrap();
        let workbook = ibis_formats::open(std::fs::read(path).unwrap()).unwrap();
        let sheet =
            ibis_doc_model::sheet_calc::sheet_of_slide(&workbook.presentation.slides[0]).unwrap();
        assert_eq!(
            sheet.cell(0, 0).unwrap().value,
            ibis_doc_model::CellValue::Number(42.0)
        );
        let modules = inspect_project(
            workbook
                .source
                .workbook_vba_project(MAX_PROJECT_BYTES)
                .unwrap()
                .unwrap(),
        )
        .unwrap();
        let module = modules
            .iter()
            .find(|module| module.name == "UserForm1")
            .unwrap();
        assert!(module.source.contains("Attribute VB_Name = \"UserForm1\""));
        let design = module.design.as_ref().unwrap().as_ref().unwrap();
        assert_eq!(design.caption(), Some("ibisOffice Form Check"));
        let (width, height) = design.displayed_size().unwrap();
        // Excel stores the original client area in HIMETRIC units. Compare
        // the actual design edit against that area, including DPI rounding.
        let source = std::env::var_os("IBIS_VBA_FORM_FIXTURE").unwrap();
        let source = ibis_formats::open(std::fs::read(source).unwrap()).unwrap();
        let original = inspect_project(source.source.workbook_vba_project(MAX_PROJECT_BYTES)
            .unwrap().unwrap()).unwrap();
        let original = original.iter().find(|module| module.name == "UserForm1").unwrap();
        let (original_width, original_height) = original.design.as_ref().unwrap().as_ref()
            .unwrap().displayed_size().unwrap();
        assert!((width - original_width - 24.).abs() < 0.12, "resaved width {width}");
        assert!((height - original_height - 16.).abs() < 0.12, "resaved height {height}");
        let form = design
            .instantiate(&module.name, module.form_objects.as_deref().unwrap())
            .unwrap();
        assert_eq!(
            form.controls
                .iter()
                .map(|control| control.name.as_str())
                .collect::<Vec<_>>(),
            ["Label1", "TextBox1", "CommandButton1"]
        );
        assert!((form.controls[0].left - 24.).abs() < 0.12);
        assert!((form.controls[0].top - 25.).abs() < 0.12);
    }

    #[test]
    fn adds_the_first_userform_without_a_designer_template() {
        let xlsx = ibis_formats::blank_file(ibis_formats::Kind::Workbook).unwrap();
        let opened = ibis_formats::open(xlsx).unwrap();
        let generated = opened
            .source
            .save_with_new_workbook_vba_project(&opened.presentation, |workbook, sheets| {
                super::writer::create_workbook_project(
                    "Sub Main()\nDebug.Print 42\nEnd Sub",
                    workbook,
                    sheets,
                )
                .map_err(ibis_formats::Error::new)
            })
            .unwrap();
        let opened = ibis_formats::open(generated).unwrap();
        let directory = tempfile::tempdir().unwrap();
        let path = directory.path().join("First form.xlsm");
        super::save_project_copy(
            &opened.source,
            &opened.presentation,
            &[],
            &[],
            &path,
            super::ProjectCopyEdit::InsertForm,
        )
        .unwrap();
        let converted = ibis_formats::open(std::fs::read(&path).unwrap()).unwrap();
        let bytes = converted
            .source
            .workbook_vba_project(MAX_PROJECT_BYTES)
            .unwrap()
            .unwrap();
        let modules = inspect_project(bytes).unwrap();
        let form = modules
            .iter()
            .find(|module| module.kind == super::ModuleKind::Form)
            .unwrap();
        let design = form.design.as_ref().unwrap().as_ref().unwrap();
        assert_eq!(form.name, "UserForm1");
        assert_eq!(design.caption(), Some("UserForm1"));
        let (width, height) = design.displayed_size().unwrap();
        assert!((width - 240.).abs() < 0.1 && (height - 180.).abs() < 0.1);
        assert!(
            design
                .instantiate("UserForm1", &[])
                .unwrap()
                .controls
                .is_empty()
        );
        let source = modules
            .iter()
            .find(|module| module.name == "Module1")
            .unwrap();
        assert!(source.source.contains("Debug.Print 42"));
    }

    #[test]
    fn vba_project_arrays_reopen_with_cached_results_and_recalculate_from_saved_source() {
        use ibis_doc_model::{CellValue, Document, sheet_calc::sheet_of_slide};
        let workbook = ibis_formats::open(ibis_formats::blank_file(ibis_formats::Kind::Workbook).unwrap()).unwrap();
        let mut document = Document::new(workbook.presentation);
        let worksheet = document.presentation().slides[0].id;
        let draft = r#"
Option Explicit
Public Function SampleGrid(ByVal n As Long) As Variant
    Dim grid(1 To 2, 1 To 2) As Long
    grid(1, 1) = n
    grid(1, 2) = n + 1
    grid(2, 1) = n + 2
    grid(2, 2) = n + 3
    SampleGrid = grid
End Function
Public Sub Prepare()
    Range("A1").Value2 = 4
    Range("B2:C3").FormulaArray = "=SampleGrid(A1)"
    Range("E2").Formula2 = "=SampleGrid(A1)"
End Sub
Public Sub Recalculate()
    Range("A1").Value2 = 10
    Application.CalculateFull
    Debug.Print Range("C3").Value2, Range("F3").Value2
    Debug.Print Range("C3").CurrentArray.Address, Range("E2").SpillingToRange.Address
End Sub
"#;
        super::WorkbookMacro::load(draft).unwrap().invoke(&mut document, worksheet, "Prepare", &[]).unwrap();
        let directory = tempfile::tempdir().unwrap();
        let path = directory.path().join("ProjectArrays.xlsm");
        super::save_new_project_copy(&workbook.source, document.presentation(), draft, &path).unwrap();
        let opened = ibis_formats::open(std::fs::read(path).unwrap()).unwrap();
        let sheet = sheet_of_slide(&opened.presentation.slides[0]).unwrap();
        for column in [2, 5] {
            assert_eq!(sheet.cell(2, column).unwrap().value, CellValue::Number(7.0));
        }
        assert!(sheet.legacy_array_regions.contains_key(&(1, 1)));
        assert!(sheet.spills.contains_key(&(1, 4)));
        let modules = inspect_project(opened.source.workbook_vba_project(MAX_PROJECT_BYTES).unwrap().unwrap()).unwrap();
        let index = modules.iter().position(|module| module.name == "Module1").unwrap();
        let mut session = super::compile_workbook_module(&modules, index, &[]).unwrap();
        let mut document = Document::new(opened.presentation);
        let worksheet = document.presentation().slides[0].id;
        let result = session.invoke(&mut document, worksheet, "Recalculate", &[]).unwrap();
        assert_eq!(result.immediate_output, ["13\t13", "$B$2:$C$3\t$E$2:$F$3"]);
    }

    #[test]
    fn exports_and_reopens_a_new_vba_project_from_an_xlsx_draft() {
        use ibis_doc_model::{CellValue, Document, sheet_calc::sheet_of_slide};
        let original = ibis_formats::blank_file(ibis_formats::Kind::Workbook).unwrap();
        let workbook = ibis_formats::open(original).unwrap();
        let mut document = Document::new(workbook.presentation);
        let worksheet = document.presentation().slides[0].id;
        let mut setup = super::WorkbookMacro::load(
            r#"Sub Setup()
    Range("A1").Formula = "=21*2"
End Sub"#,
        )
        .unwrap();
        setup
            .invoke(&mut document, worksheet, "Setup", &[])
            .unwrap();

        let destination = tempfile::tempdir().unwrap();
        let path = destination.path().join("New VBA.xlsm");
        let draft = r#"
Option Explicit
Public Sub Main()
    Range("B1").Value2 = "日本語"
    Debug.Print Sheet1.Range("A1").Value2, Sheet1.CodeName, ThisWorkbook.CodeName
End Sub
"#;
        super::save_new_project_copy(&workbook.source, document.presentation(), draft, &path)
            .unwrap();
        let bytes = std::fs::read(&path).unwrap();
        assert!(
            super::save_new_project_copy(&workbook.source, document.presentation(), draft, &path)
                .is_err()
        );
        assert_eq!(std::fs::read(&path).unwrap(), bytes);
        assert!(
            workbook
                .source
                .workbook_vba_project(MAX_PROJECT_BYTES)
                .unwrap()
                .is_none()
        );

        let opened = ibis_formats::open(bytes).unwrap();
        assert_eq!(
            opened.source.workbook_vba_code_name().unwrap().as_deref(),
            Some("ThisWorkbook")
        );
        let code_names = opened.source.worksheet_vba_code_names().unwrap();
        assert_eq!(code_names[0].1, "Sheet1");
        let project = opened
            .source
            .workbook_vba_project(MAX_PROJECT_BYTES)
            .unwrap()
            .unwrap();
        let modules = inspect_project(project).unwrap();
        assert_eq!(modules.len(), 3);
        let main = modules
            .iter()
            .position(|module| module.name == "Module1")
            .unwrap();
        assert!(modules[main].source.contains("日本語"));
        assert!(
            modules.iter().any(|module| module.name == "ThisWorkbook"
                && module.kind == super::ModuleKind::Document)
        );
        let mut session = super::compile_workbook_module(&modules, main, &[]).unwrap();
        let mut document = Document::new(opened.presentation);
        let worksheet = code_names[0].0;
        let runtime = super::WorkbookEventRuntime::default();
        runtime.set_code_names(opened.source.workbook_vba_code_name().unwrap(), code_names);
        runtime.bind(&mut session);
        assert_eq!(
            session
                .invoke(&mut document, worksheet, "Main", &[])
                .unwrap()
                .immediate_output,
            ["42\tSheet1\tThisWorkbook"]
        );
        let sheet = sheet_of_slide(document.presentation().slide(worksheet).unwrap()).unwrap();
        assert_eq!(
            sheet.cell(0, 1).unwrap().value,
            CellValue::Text("日本語".into())
        );
        assert!(
            super::save_new_project_copy(
                &opened.source,
                document.presentation(),
                draft,
                &destination.path().join("Invalid replacement.xlsm")
            )
            .is_err()
        );
    }

    #[test]
    fn vba_properties_save_module_description_with_source_drafts() {
        use super::{ProjectCopyEdit, save_new_project_copy, save_project_copy, writer};

        let blank =
            ibis_formats::open(ibis_formats::blank_file(ibis_formats::Kind::Workbook).unwrap())
                .unwrap();
        let dir = tempfile::tempdir().unwrap();
        let original = dir.path().join("Source.xlsm");
        let edited = dir.path().join("Edited.xlsm");
        let cleared = dir.path().join("Cleared.xlsm");
        save_new_project_copy(
            &blank.source,
            &blank.presentation,
            "Sub Main()\nDebug.Print \"日本語\"\nEnd Sub",
            &original,
        )
        .unwrap();
        let original_bytes = std::fs::read(&original).unwrap();
        let workbook = ibis_formats::open(original_bytes.clone()).unwrap();
        let modules = |source: &ibis_formats::Source| {
            let project = source
                .workbook_vba_project(MAX_PROJECT_BYTES)
                .unwrap()
                .unwrap();
            inspect_project(project).unwrap()
        };
        let before = modules(&workbook.source);
        let source = before
            .iter()
            .find(|module| module.name == "Module1")
            .unwrap();
        let draft = source.source.replace("日本語", "大阪");
        let description = "売上の \"集計\"";
        save_project_copy(
            &workbook.source,
            &workbook.presentation,
            &[("Module1".into(), draft.clone())],
            &[],
            &edited,
            ProjectCopyEdit::DescribeModule("Module1".into(), description.into()),
        )
        .unwrap();
        assert_eq!(std::fs::read(&original).unwrap(), original_bytes);
        let workbook = ibis_formats::open(std::fs::read(&edited).unwrap()).unwrap();
        let after = modules(&workbook.source);
        assert_eq!(before.len(), after.len());
        for (original, current) in before.iter().zip(&after) {
            assert_eq!(original.name, current.name);
            if current.name == "Module1" {
                assert_eq!(
                    writer::module_description(&current.source).as_deref(),
                    Some(description)
                );
                assert!(current.source.contains("Debug.Print \"大阪\""));
                assert!(current.source.contains("Attribute VB_Name = \"Module1\""));
            } else {
                assert_eq!(original.source, current.source);
            }
        }
        save_project_copy(
            &workbook.source,
            &workbook.presentation,
            &[],
            &[],
            &cleared,
            ProjectCopyEdit::DescribeModule("Module1".into(), String::new()),
        )
        .unwrap();
        let cleared = ibis_formats::open(std::fs::read(cleared).unwrap()).unwrap();
        let cleared = modules(&cleared.source);
        let restored = cleared
            .iter()
            .find(|module| module.name == "Module1")
            .unwrap();
        assert_eq!(restored.source, draft);

        if let Some(path) = std::env::var_os("IBIS_VBA_PROPERTIES_UI_RESULT") {
            let saved = ibis_formats::open(std::fs::read(path).unwrap()).unwrap();
            let actual = modules(&saved.source);
            let module = actual.iter().find(|module| module.name == "Module1").unwrap();
            assert_eq!(
                writer::module_description(&module.source).as_deref(),
                Some("回帰検証 \"VBA\"")
            );
            assert!(module.source.contains("Public Sub Auto_Open()"));
            assert!(actual.iter().any(|module| module.name == "UserForm1"));
        }
    }

    #[test]
    fn vba_renames_modules_without_rewriting_callers_or_losing_attributes() {
        use super::writer;
        let project = writer::create_workbook_project("' 会計\nPublic Sub Run()\nEnd Sub", "ThisWorkbook", &["Sheet1".into()]).unwrap();
        let project = writer::set_module_description(project, "Module1", "説明").unwrap();
        let caller = b"Attribute VB_Name = \"Caller\"\r\nPublic Sub Test()\r\nModule1.Run\r\nEnd Sub\r\n";
        let project = writer::append_module_file(project, super::ModuleKind::Standard, caller).unwrap();
        let original = super::inspect_project(project.clone()).unwrap();
        for invalid in ["Caller", "Sheet1", "1Name", "A.B", "", "sUb", "Me", "VBA", "Excel", "VBAProject"] {
            assert!(writer::rename_module(project.clone(), "Module1", invalid).is_err());
        }
        assert!(writer::rename_module(project.clone(), "ThisWorkbook", "Renamed").is_err());
        let bytes = writer::rename_module(project.clone(), "Module1", "Ledger").unwrap();
        let renamed = super::inspect_project(bytes.clone()).unwrap();
        for (a, b) in renamed.iter().zip(original.iter()) {
            if b.name == "Module1" {
                assert_eq!(a.name, "Ledger");
                assert_eq!(writer::module_description(&a.source).as_deref(), Some("説明"));
            } else {
                assert_eq!((&a.name, &a.source), (&b.name, &b.source));
            }
        }
        assert!(writer::remove_module(bytes, "Ledger").is_ok());
        let class = writer::append_component(project, super::ModuleKind::Class).unwrap();
        assert!(writer::rename_module(class, "Class1", "LedgerClass").is_ok());
        if let (Some(source), Some(target)) = (std::env::var_os("IBIS_VBA_RENAME_FIXTURE"), std::env::var_os("IBIS_VBA_RENAME_OUTPUT")) {
            let native = ibis_formats::open(std::fs::read(source).unwrap()).unwrap();
            super::save_project_copy(&native.source, &native.presentation, &[], &[], std::path::Path::new(&target),
                super::ProjectCopyEdit::RenameModule("Module1".into(), "Ledger".into())).unwrap();
        }
        for (variable, expected_name) in [
            ("IBIS_VBA_RENAME_EXCEL_RESULT", "Ledger"),
            ("IBIS_VBA_RENAME_UI_RESULT", "WindowsLedger"),
        ] {
            let Some(path) = std::env::var_os(variable) else { continue };
            let saved = ibis_formats::open(std::fs::read(path).unwrap()).unwrap();
            let project = saved.source.workbook_vba_project(MAX_PROJECT_BYTES).unwrap().unwrap();
            let modules = super::inspect_project(project).unwrap();
            assert!(modules.iter().all(|module| module.name != "Module1"));
            assert!(modules.iter().any(|module| module.name == "UserForm1"));
            assert!(modules.iter().any(|module| module.name == expected_name && module.source.contains("Sub TestEntry(")));
        }
    }

    #[test]
    fn vba_module_description_respects_source_and_encoding_limits() {
        let project = super::writer::create_workbook_project(
            "Sub Main()\nEnd Sub",
            "ThisWorkbook",
            &["Sheet1".into()],
        )
        .unwrap();
        for invalid in [
            "line one\nline two",
            "attribute\0",
            "🙂",
            "\"".repeat(512).as_str(),
        ] {
            assert!(
                super::writer::set_module_description(project.clone(), "Module1", invalid).is_err()
            );
        }
        let project =
            super::writer::set_module_description(project, "Module1", "'quoted \"text\"'").unwrap();
        let project = super::writer::set_module_description(project, "Module1", "updated").unwrap();
        let modules = inspect_project(project).unwrap();
        let module = modules
            .iter()
            .find(|module| module.name == "Module1")
            .unwrap();
        assert_eq!(
            super::writer::module_description(&module.source).as_deref(),
            Some("updated")
        );
        assert_eq!(module.source.matches("Attribute VB_Description").count(), 1);
    }

    #[test]
    fn vba_imports_a_named_standard_module_with_japanese_code_and_preserves_the_project() {
        let imported = b"\xef\xbb\xbf".iter().copied().chain(
            "Attribute VB_Name = \"計算\"\nOption Explicit\nSub Run()\nDebug.Print \"名古屋\"\nEnd Sub".bytes(),
        ).collect::<Vec<_>>();
        let blank = ibis_formats::open(ibis_formats::blank_file(ibis_formats::Kind::Workbook).unwrap()).unwrap();
        let dir = tempfile::tempdir().unwrap();
        let source_path = dir.path().join("Source.xlsm");
        let module_path = dir.path().join("Module.bas");
        let output_path = dir.path().join("Imported.xlsm");
        super::save_new_project_copy(
            &blank.source, &blank.presentation, "Sub Main()\n' 日本語\nEnd Sub", &source_path,
        ).unwrap();
        let input = std::fs::read(&source_path).unwrap();
        std::fs::write(&module_path, imported.as_slice()).unwrap();
        let source = ibis_formats::open(input.clone()).unwrap();
        let original = source.source.workbook_vba_project(super::MAX_PROJECT_BYTES).unwrap().unwrap();
        super::save_project_copy(
            &source.source, &source.presentation, &[], &[], &output_path,
            super::ProjectCopyEdit::ImportModule(module_path.clone()),
        ).unwrap();
        assert_eq!(std::fs::read(&source_path).unwrap(), input);
        assert_eq!(std::fs::read(&module_path).unwrap(), imported);
        let workbook = ibis_formats::open(std::fs::read(output_path).unwrap()).unwrap();
        let result = workbook.source.workbook_vba_project(super::MAX_PROJECT_BYTES).unwrap().unwrap();
        let modules = super::inspect_project(result.clone()).unwrap();
        let before = super::inspect_project(original.clone()).unwrap();
        assert_eq!(modules.len(), before.len() + 1);
        assert!(before.iter().all(|old| modules.iter().any(|module| module.name == old.name && module.source == old.source)));
        let entry = modules.iter().position(|module| module.name == "計算").unwrap();
        assert_eq!(modules[entry].kind, super::ModuleKind::Standard);
        let mut session = super::compile_workbook_module(&modules, entry, &[]).unwrap();
        let mut doc = ibis_doc_model::Document::new(workbook.presentation);
        let sheet = doc.presentation().slides[0].id;
        assert_eq!(session.invoke(&mut doc, sheet, "Run", &[]).unwrap().immediate_output, ["名古屋"]);

        assert!(super::writer::append_module_file(result, super::ModuleKind::Standard, &imported).is_err());
        assert!(super::writer::append_module_file(original.clone(), super::ModuleKind::Standard, b"Sub Run(): End Sub").is_err());
        assert!(super::writer::append_module_file(original.clone(), super::ModuleKind::Standard, b"Attribute VB_Name = \"First\"\r\nAttribute VB_Name = \"Second\"\r\n").is_err());
        assert!(super::writer::append_module_file(original, super::ModuleKind::Standard, b"Attribute VB_Name = \"../unsafe\"\r\n").is_err());
    }

    #[test]
    fn vba_exports_a_standard_module_draft_with_original_attributes_and_code_page() {
        let module_code = "Sub Main()\nDebug.Print \"日本語\"\nEnd Sub";
        let project = super::writer::create_workbook_project(module_code, "ThisWorkbook", &["Sheet1".into()]).unwrap();
        let modules = super::inspect_project(project.clone()).unwrap();
        let original = modules.iter().find(|module| module.name == "Module1").unwrap();
        let draft = original.source.replace("日本語", "名古屋");
        let bytes = super::writer::module_export(project.clone(), "Module1", &draft).unwrap();
        let encoding = codepage::to_encoding(932).unwrap();
        let (decoded, failed) = encoding.decode_without_bom_handling(&bytes);
        assert!(!failed);
        assert_eq!(decoded, "Attribute VB_Name = \"Module1\"\r\nSub Main()\r\nDebug.Print \"名古屋\"\r\nEnd Sub\r\n");
        assert!(super::writer::module_export(project.clone(), "ThisWorkbook", &draft).is_err());
        assert!(super::writer::module_export(project.clone(), "Module1", module_code).is_err());
        assert!(super::writer::module_export(project, "Module1", &draft.replace("名古屋", "🙂")).is_err());

        let dir = tempfile::tempdir().unwrap();
        let path = dir.path().join("Module1.bas");
        super::persist_vba_copy(&path, &bytes, "bas").unwrap();
        assert_eq!(std::fs::read(&path).unwrap(), bytes);
        assert!(super::persist_vba_copy(&path, b"replacement", "bas").is_err());
        assert_eq!(std::fs::read(&path).unwrap(), bytes);
    }

    #[test]
    fn vba_imports_utf16_modules_with_either_byte_order_and_rejects_bad_units() {
        use super::{ModuleKind, writer};

        let project = writer::create_workbook_project(
            "Sub Main()\n' 日本語\nEnd Sub",
            "ThisWorkbook",
            &["Sheet1".into()],
        )
        .unwrap();
        let module = "Attribute VB_Name = \"計算\"\r\nSub Run()\r\nDebug.Print \"こんにちは\"\r\nEnd Sub\r\n";
        let encodings: [([u8; 2], fn(u16) -> [u8; 2]); 2] = [
            ([0xff, 0xfe], u16::to_le_bytes),
            ([0xfe, 0xff], u16::to_be_bytes),
        ];
        for (bom, encode) in encodings {
            let source = bom.into_iter().chain(module.encode_utf16().flat_map(encode)).collect::<Vec<_>>();
            let bytes = writer::append_module_file(project.clone(), ModuleKind::Standard, &source).unwrap();
            let modules = inspect_project(bytes).unwrap();
            let entry = modules.iter().position(|module| module.name == "計算").unwrap();
            assert_eq!(modules[entry].source, module);
            let mut session = super::compile_workbook_module(&modules, entry, &[]).unwrap();
            let mut doc = ibis_doc_model::Document::new(ibis_formats::blank(ibis_formats::Kind::Workbook));
            let sheet = doc.presentation().slides[0].id;
            assert_eq!(session.invoke(&mut doc, sheet, "Run", &[]).unwrap().immediate_output, ["こんにちは"]);
        }
        for invalid in [&[0xff, 0xfe, 0x30][..], &[0xfe, 0xff, 0xd8, 0x00]] {
            assert!(writer::append_module_file(project.clone(), ModuleKind::Standard, invalid).is_err());
        }
    }

    #[test]
    fn vba_imports_and_exports_modules_with_legacy_or_mixed_line_endings() {
        use super::{ModuleKind, writer};

        let project = writer::create_workbook_project(
            "Sub Main()\rDebug.Print 1\u{2028}End Sub",
            "ThisWorkbook",
            &["Sheet1".into()],
        )
        .unwrap();
        let standard = b"Attribute VB_Name = \"Legacy\"\rSub Run()\rDebug.Print 23\rEnd Sub\r";
        let class = b"VERSION 1.0 CLASS\rBEGIN\r  MultiUse = -1\rEND\rAttribute VB_Name = \"LegacyClass\"\rOption Explicit\r";
        let project = writer::append_module_file(project, ModuleKind::Standard, standard).unwrap();
        let project = writer::append_module_file(project, ModuleKind::Class, class).unwrap();
        let modules = inspect_project(project.clone()).unwrap();
        let standard = modules.iter().find(|module| module.name == "Legacy").unwrap();
        let boxed = modules.iter().find(|module| module.name == "LegacyClass").unwrap();
        assert_eq!(boxed.kind, ModuleKind::Class);
        assert!(boxed.source.starts_with("Attribute VB_Name = \"LegacyClass\"\r\n"));
        assert!(boxed.source.contains("Attribute VB_Base = \"0{FCFB3D2A-A0FA-1068-A738-08002B3371B5}\"\r\n"));
        assert!(boxed.source.ends_with("Option Explicit\r\n"));
        let draft = standard.source.replace("\r\n", "\r").replace("23", "37");
        let exported = writer::module_export(project.clone(), "Legacy", &draft).unwrap();
        assert_eq!(
            exported,
            b"Attribute VB_Name = \"Legacy\"\r\nSub Run()\r\nDebug.Print 37\r\nEnd Sub\r\n"
        );
        let edited = writer::replace_source(project, "Legacy", &draft).unwrap();
        let modules = inspect_project(edited).unwrap();
        let entry = modules.iter().position(|module| module.name == "Legacy").unwrap();
        let mut session = super::compile_workbook_module(&modules, entry, &[]).unwrap();
        let mut doc = ibis_doc_model::Document::new(ibis_formats::blank(ibis_formats::Kind::Workbook));
        let sheet = doc.presentation().slides[0].id;
        assert_eq!(session.invoke(&mut doc, sheet, "Run", &[]).unwrap().immediate_output, ["37"]);
    }

    #[test]
    fn vba_class_source_round_trip_preserves_attributes_and_executes_imported_code() {
        let source = "Sub Main()\nDim item As New Class1\nDebug.Print item.ReadValue()\nEnd Sub";
        let original = super::writer::create_workbook_project(source, "ThisWorkbook", &["Sheet1".into()]).unwrap();
        let with_class = super::writer::append_component(original.clone(), super::ModuleKind::Class).unwrap();
        let modules = super::inspect_project(with_class.clone()).unwrap();
        let draft = modules.iter().find(|module| module.name == "Class1").unwrap().source.clone()
            + "\r\nPublic Function ReadValue() As Long\r\nReadValue = 37\r\nEnd Function\r\n";
        let exported = super::writer::module_export(with_class, "Class1", &draft).unwrap();
        assert!(exported.starts_with(b"VERSION 1.0 CLASS\r\nBEGIN\r\n"));
        assert!(exported.ends_with(b"ReadValue = 37\r\nEnd Function\r\n"));
        let result = super::writer::append_module_file(original.clone(), super::ModuleKind::Class, &exported).unwrap();
        assert!(super::writer::append_module_file(original, super::ModuleKind::Standard, &exported).is_err());
        let modules = super::inspect_project(result).unwrap();
        let class = modules.iter().find(|module| module.name == "Class1").unwrap();
        assert_eq!(class.kind, super::ModuleKind::Class);
        assert!(class.source.contains("Attribute VB_PredeclaredId = False"));
        assert!(!class.source.contains("VERSION"));
        let entry = modules.iter().position(|module| module.name == "Module1").unwrap();
        let mut session = super::compile_workbook_module(&modules, entry, &[]).unwrap();
        let mut doc = ibis_doc_model::Document::new(ibis_formats::blank(ibis_formats::Kind::Workbook));
        let sheet = doc.presentation().slides[0].id;
        assert_eq!(session.invoke(&mut doc, sheet, "Main", &[]).unwrap().immediate_output, ["37"]);
    }

    #[test]
    fn vba_imported_predeclared_class_survives_an_xlsm_round_trip() {
        let original =
            ibis_formats::open(ibis_formats::blank_file(ibis_formats::Kind::Workbook).unwrap())
                .unwrap();
        let folder = tempfile::tempdir().unwrap();
        let base = folder.path().join("Base.xlsm");
        let class = folder.path().join("DefaultCounter.cls");
        let copy = folder.path().join("WithCounter.xlsm");
        super::save_new_project_copy(
            &original.source,
            &original.presentation,
            "Option Explicit\nSub Main()\nDefaultCounter.Hits = DefaultCounter.Hits + 1\n\
             Debug.Print DefaultCounter.Hits\nEnd Sub",
            &base,
        )
        .unwrap();
        std::fs::write(
            &class,
            b"VERSION 1.0 CLASS\r\nBEGIN\r\n  MultiUse = -1\r\nEND\r\n\
              Attribute VB_Name = \"DefaultCounter\"\r\nAttribute VB_PredeclaredId = True\r\n\
              Public Hits As Long\r\nPrivate Sub Class_Initialize()\r\n  Hits = 20\r\nEnd Sub\r\n",
        )
        .unwrap();
        let base = ibis_formats::open(std::fs::read(base).unwrap()).unwrap();
        super::save_project_copy(
            &base.source,
            &base.presentation,
            &[],
            &[],
            &copy,
            super::ProjectCopyEdit::ImportModule(class),
        )
        .unwrap();
        let reopened = ibis_formats::open(std::fs::read(copy).unwrap()).unwrap();
        let project = reopened
            .source
            .workbook_vba_project(MAX_PROJECT_BYTES)
            .unwrap()
            .unwrap();
        let modules = inspect_project(project).unwrap();
        let class = modules
            .iter()
            .find(|module| module.name == "DefaultCounter")
            .unwrap();
        assert!(class.source.contains("Attribute VB_PredeclaredId = True"));
        let entry = modules
            .iter()
            .position(|module| module.name == "Module1")
            .unwrap();
        let mut runtime = super::compile_workbook_module(&modules, entry, &[]).unwrap();
        let mut doc = ibis_doc_model::Document::new(reopened.presentation);
        let sheet = doc.presentation().slides[0].id;
        for expected in ["21", "22"] {
            let result = runtime.invoke(&mut doc, sheet, "Main", &[]).unwrap();
            assert_eq!(result.immediate_output, [expected]);
        }
    }

    #[test]
    fn vba_removes_only_the_selected_standard_or_class_module_from_a_copy() {
        use super::{ModuleKind, ProjectCopyEdit};

        let original =
            ibis_formats::open(ibis_formats::blank_file(ibis_formats::Kind::Workbook).unwrap())
                .unwrap();
        let directory = tempfile::tempdir().unwrap();
        let base = directory.path().join("Base.xlsm");
        let standard_file = directory.path().join("Removal.bas");
        let standard = directory.path().join("Standard.xlsm");
        let class = directory.path().join("Class.xlsm");
        super::save_new_project_copy(
            &original.source,
            &original.presentation,
            "Sub Main()\nDebug.Print \"本体\"\nEnd Sub",
            &base,
        )
        .unwrap();
        std::fs::write(
            &standard_file,
            "\u{feff}Attribute VB_Name = \"削除用\"\r\nSub ToRemove()\r\nEnd Sub\r\n",
        )
        .unwrap();
        let open = |path: &std::path::Path| ibis_formats::open(std::fs::read(path).unwrap()).unwrap();
        let save = |input: &std::path::Path, output: &std::path::Path, operation| {
            let source = open(input);
            super::save_project_copy(&source.source, &source.presentation, &[], &[], output, operation)
        };
        save(&base, &standard, ProjectCopyEdit::ImportModule(standard_file)).unwrap();
        save(&standard, &class, ProjectCopyEdit::InsertModule(ModuleKind::Class)).unwrap();
        let before = std::fs::read(&class).unwrap();
        let inspect = |path: &std::path::Path| {
            let workbook = open(path);
            inspect_project(
                workbook.source.workbook_vba_project(MAX_PROJECT_BYTES).unwrap().unwrap(),
            )
            .unwrap()
        };
        for (removed, kept) in [("削除用", "Class1"), ("Class1", "削除用")] {
            let copy = directory.path().join(format!("Without-{removed}.xlsm"));
            save(&class, &copy, ProjectCopyEdit::RemoveModule(removed.into())).unwrap();
            let modules = inspect(&copy);
            assert!(!modules.iter().any(|module| module.name == removed));
            assert!(modules.iter().any(|module| module.name == kept));
            let main = modules.iter().find(|module| module.name == "Module1").unwrap();
            let mut loaded = crate::vba_host::WorkbookMacro::load(&main.source).unwrap();
            let mut doc = ibis_doc_model::Document::new(open(&copy).presentation);
            let sheet = doc.presentation().slides[0].id;
            assert_eq!(loaded.invoke(&mut doc, sheet, "Main", &[]).unwrap().immediate_output, ["本体"]);
        }
        let invalid = directory.path().join("Invalid.xlsm");
        assert!(save(&class, &invalid, ProjectCopyEdit::RemoveModule("ThisWorkbook".into())).is_err());
        assert!(!invalid.exists());
        assert_eq!(std::fs::read(&class).unwrap(), before);
    }

    #[test]
    fn vba_inserts_standard_and_class_modules_in_workbook_copies() {
        use super::ModuleKind;
        use std::path::Path;

        let original =
            ibis_formats::open(ibis_formats::blank_file(ibis_formats::Kind::Workbook).unwrap())
                .unwrap();
        let directory = tempfile::tempdir().unwrap();
        let base = directory.path().join("Base.xlsm");
        let standard = directory.path().join("Standard.xlsm");
        let class = directory.path().join("Class.xlsm");
        let edited = directory.path().join("Edited.xlsm");
        super::save_new_project_copy(
            &original.source,
            &original.presentation,
            "Public Sub Main()\nDim item As New Class1\nDebug.Print Module2.ReadValue() + item.ReadValue()\nEnd Sub",
            &base,
        )
        .unwrap();
        let open = |path: &Path| ibis_formats::open(std::fs::read(path).unwrap()).unwrap();
        let append = |input: &Path, output: &Path, kind| {
            let source = open(input);
            super::save_project_copy(
                &source.source,
                &source.presentation,
                &[],
                &[],
                output,
                super::ProjectCopyEdit::InsertModule(kind),
            )
            .unwrap();
        };
        let base_bytes = std::fs::read(&base).unwrap();
        append(&base, &standard, ModuleKind::Standard);
        append(&standard, &class, ModuleKind::Class);
        assert_eq!(std::fs::read(&base).unwrap(), base_bytes);
        let read_modules = |source: &ibis_formats::Source| {
            inspect_project(
                source
                    .workbook_vba_project(MAX_PROJECT_BYTES)
                    .unwrap()
                    .unwrap(),
            )
            .unwrap()
        };
        let workbook = open(&class);
        let modules = read_modules(&workbook.source);
        let base = ibis_formats::open(base_bytes).unwrap();
        assert_eq!(modules.len(), read_modules(&base.source).len() + 2);
        let edits: Vec<_> = [
            ("Module2", ModuleKind::Standard, 20),
            ("Class1", ModuleKind::Class, 22),
        ]
        .into_iter()
        .map(|(name, kind, number)| {
            let module = modules.iter().find(|module| module.name == name).unwrap();
            assert_eq!(module.kind, kind);
            assert!(module.design.is_none());
            (
                String::from(name),
                format!(
                    "{}\nPublic Function ReadValue() As Long\nReadValue = {number}\nEnd Function\n",
                    module.source.trim_end_matches('\0')
                ),
            )
        })
        .collect();
        super::save_project_copy(
            &workbook.source,
            &workbook.presentation,
            &edits,
            &[],
            &edited,
            super::ProjectCopyEdit::Existing,
        )
        .unwrap();
        let reopened = open(&edited);
        let modules = read_modules(&reopened.source);
        let entry = modules
            .iter()
            .position(|module| module.name == "Module1")
            .unwrap();
        let mut macro_session = super::compile_workbook_module(&modules, entry, &[]).unwrap();
        let sheet = reopened.presentation.slides[0].id;
        let mut document = ibis_doc_model::Document::new(reopened.presentation);
        assert_eq!(
            macro_session
                .invoke(&mut document, sheet, "Main", &[])
                .unwrap()
                .immediate_output,
            ["42"]
        );
    }

    #[test]
    fn builds_an_excel_add_in_copy_and_keeps_the_workbook_source_immutable() {
        let original = ibis_formats::blank_file(ibis_formats::Kind::Workbook).unwrap();
        let workbook = ibis_formats::open(original).unwrap();
        let destination = tempfile::tempdir().unwrap();
        let add_in_path = destination.path().join("Workbook Add-In.XLAM");
        let code = "Public Sub Main()\n    Debug.Print 42\nEnd Sub";
        super::save_new_project_copy(&workbook.source, &workbook.presentation, code, &add_in_path)
            .unwrap();
        if let Some(output) = std::env::var_os("IBIS_VBA_ADD_IN_OUTPUT") {
            super::save_new_project_copy(
                &workbook.source,
                &workbook.presentation,
                code,
                std::path::Path::new(&output),
            )
            .unwrap();
        }
        let original_copy = std::fs::read(&add_in_path).unwrap();
        assert!(
            super::save_new_project_copy(
                &workbook.source,
                &workbook.presentation,
                code,
                &add_in_path
            )
            .is_err()
        );
        assert_eq!(std::fs::read(&add_in_path).unwrap(), original_copy);
        assert!(!workbook.source.workbook_is_add_in().unwrap());
        assert!(!workbook.presentation.is_workbook_window_hidden());
        assert!(
            workbook
                .source
                .workbook_vba_project(MAX_PROJECT_BYTES)
                .unwrap()
                .is_none()
        );

        let add_in = ibis_formats::open(original_copy).unwrap();
        assert_eq!(
            ibis_formats::Kind::from_extension("XLAM"),
            Some(ibis_formats::Kind::Workbook)
        );
        assert!(ibis_formats::Kind::has_macros("XLAM"));
        assert!(add_in.source.workbook_is_add_in().unwrap());
        assert!(add_in.presentation.is_workbook_window_hidden());
        let project = add_in
            .source
            .workbook_vba_project(MAX_PROJECT_BYTES)
            .unwrap()
            .unwrap();
        let modules = inspect_project(project).unwrap();
        assert!(
            modules
                .iter()
                .any(|module| module.name == "Module1" && module.source.contains("Debug.Print 42"))
        );

        let edited = destination.path().join("Updated Add-In.xlam");
        let replacement = modules
            .iter()
            .find(|module| module.name == "Module1")
            .unwrap()
            .source
            .replace("Debug.Print 42", "Debug.Print 84");
        super::save_project_copy(
            &add_in.source,
            &add_in.presentation,
            &[("Module1".into(), replacement)],
            &[],
            &edited,
            super::ProjectCopyEdit::Existing,
        )
        .unwrap();
        let reopened = ibis_formats::open(std::fs::read(edited).unwrap()).unwrap();
        assert!(reopened.source.workbook_is_add_in().unwrap());
        let project = reopened
            .source
            .workbook_vba_project(MAX_PROJECT_BYTES)
            .unwrap()
            .unwrap();
        assert!(
            inspect_project(project)
                .unwrap()
                .iter()
                .any(|module| module.source.contains("Debug.Print 84"))
        );

        let stripped = reopened
            .source
            .save_without_macros(&reopened.presentation, Default::default())
            .unwrap();
        let normal = ibis_formats::open(stripped).unwrap();
        assert!(!normal.source.workbook_is_add_in().unwrap());
        assert!(!normal.presentation.is_workbook_window_hidden());
        assert!(
            normal
                .source
                .workbook_vba_project(MAX_PROJECT_BYTES)
                .unwrap()
                .is_none()
        );
        let mut probe = super::WorkbookMacro::load(
            "Sub Probe()\n    Debug.Print ThisWorkbook.IsAddin\nEnd Sub",
        )
        .unwrap();
        for (presentation, expected) in [
            (reopened.presentation, "True"),
            (normal.presentation, "False"),
        ] {
            let worksheet = presentation.slides[0].id;
            let mut document = ibis_doc_model::Document::new(presentation);
            // Use the same extension on both to verify package-based identification.
            document.set_file(Some("identical-name.xlsx".into()));
            assert_eq!(
                probe
                    .invoke(&mut document, worksheet, "Probe", &[])
                    .unwrap()
                    .immediate_output,
                [expected]
            );
        }
    }

    #[test]
    fn uses_embedded_project_constants_for_diagnostics_and_execution() {
        let bindings = "Féature = -32768 : Öther = 32767";
        let original = fixture_with_constants(UNLOCKED, 0, 1252, bindings);
        let mut modules = inspect_project(original.clone()).unwrap();
        assert_eq!(
            &*modules[0].compiler_constants,
            &[
                ("Féature".to_owned(), i16::MIN),
                ("Öther".to_owned(), i16::MAX)
            ]
        );
        let source = r#"
#Const öther% = 4
#If FÉATURE = -32768 And Öther = 4 Then
Sub Main()
    Debug.Print "compiled"
End Sub
#Else
An invalid branch for this project
#End If
"#;
        modules[0].draft = Some(source.to_owned());
        assert!(super::project_diagnostics(&modules, &[]).is_empty());

        let changed = super::writer::replace_source(original, "Module1", source).unwrap();
        let saved = inspect_project(changed).unwrap();
        assert_eq!(saved[0].compiler_constants, modules[0].compiler_constants);
        assert!(
            super::compile_workbook_module(&saved, 0, &[])
                .unwrap()
                .has_procedure("Main")
        );

        for bindings in [
            "Feature = 32768",
            "Feature = 1 : feature = 2",
            "Féature = 1 : FÉATURE = 2",
            "Feature = x",
        ] {
            let bytes = fixture_with_constants(UNLOCKED, 0, 1252, bindings);
            assert_eq!(
                inspect_project(bytes).err().as_deref(),
                Some("Invalid VBA project compilation constants")
            );
        }
    }

    #[test]
    fn diagnoses_cross_module_types_at_their_sources_without_cascading() {
        let module = |name: &str, kind, source: &str| super::Module {
            code_page: 1252,
            compiler_constants: Default::default(),
            name: name.into(),
            kind,
            source: source.into(),
            draft: None,
            read_only: false,
            design: None,
            form_objects: None,
        };
        let source = "' 日本語\nPrivate item As Widget\nPrivate lookup As Scripting.Dictionary\n";
        let mut modules = [
            module("Consumer", super::ModuleKind::Standard, source),
            module(
                "Widget",
                super::ModuleKind::Class,
                "Private data As MissingType",
            ),
        ];
        let bindings = [ibis_vba::AutomationClass {
            name: "Scripting.Dictionary".into(),
            program_id: "Scripting.Dictionary".into(),
            object_type: "Dictionary".into(),
        }];
        let issues = super::project_diagnostics(&modules, &bindings);
        assert_eq!(issues.len(), 1);
        assert!(issues[0].starts_with("Widget · 1:9:"));
        assert!(issues[0].ends_with("missingtype"));

        let types = super::project_types(&modules, &[]);
        let issue =
            super::diagnose_module(source, &[], &types, &[], &Default::default()).unwrap_err();
        assert_eq!(
            &source[issue.range.start..issue.range.end],
            "lookup As Scripting.Dictionary"
        );
        assert_eq!(issue.range.line, 3);

        modules[1].draft = Some("Private data As Long".into());
        assert!(super::project_diagnostics(&modules, &bindings).is_empty());

        let caller = "Sub Check(peer As Widget)\nIf TypeOf peer.Child.Answer Is Object Then Stop\nEnd Sub";
        modules[0].draft = Some(caller.into());
        modules[1].draft = Some("Public Child As Widget\nPublic Answer As Long".into());
        let report = super::project_diagnostic_report(&modules, &[], Default::default());
        let [(0, range)] = report.locations.as_slice() else { panic!("{:?}", report.messages) };
        assert_eq!(&caller[range.start..range.end], "peer.Child.Answer");
        modules[1].draft = Some("Public Child As Widget\nPublic Answer As Object".into());
        assert!(super::project_diagnostics(&modules, &[]).is_empty());
        let caller = "Sub Check()\nIf TypeOf Helpers.Answer() Is Object Then Stop\nEnd Sub";
        modules[0].draft = Some(caller.into());
        modules[1].name = "Helpers".into();
        modules[1].kind = super::ModuleKind::Standard;
        modules[1].draft = Some("Public Function Answer() As String\nEnd Function".into());
        let report = super::project_diagnostic_report(&modules, &[], Default::default());
        let [(0, range)] = report.locations.as_slice() else { panic!("{:?}", report.messages) };
        assert_eq!(&caller[range.start..range.end], "Helpers.Answer()");
        modules[0].draft = Some("Sub Check(Helpers As Object)\nIf TypeOf Helpers.Answer() Is Object Then Stop\nEnd Sub".into());
        assert!(super::project_diagnostics(&modules, &[]).is_empty());
    }

    #[test]
    fn workbook_compiles_public_enum_types_and_diagnoses_duplicate_headers() {
        use ibis_doc_model::Document;
        let module = |name: &str, source: &str| super::Module {
            code_page: 1252,
            compiler_constants: Default::default(),
            name: name.into(),
            kind: super::ModuleKind::Standard,
            source: source.into(),
            draft: None,
            read_only: false,
            design: None,
            form_objects: None,
        };
        let mut modules = [
            module(
                "Runner",
                r#"
Option Explicit
Sub Run()
    Dim chosen As Mode
    Dim values(1 To 2) As Mode
    chosen = Mode.Ready
    values(1) = chosen
    Debug.Print VarType(chosen), VarType(values), values(1), Fallback()
End Sub
Private Function Fallback(Optional ByVal value As Mode = 7) As Mode
    Fallback = value
End Function
"#,
            ),
            module("Definitions", "Public Enum Mode\nReady = 6\nEnd Enum"),
            module(
                "Other",
                "#If False Then\nEnum Mode\nHidden\nEnd Enum\n#End If",
            ),
        ];
        assert!(super::project_diagnostics(&modules, &[]).is_empty());
        let mut workbook = Document::new(ibis_formats::blank(ibis_formats::Kind::Workbook));
        let worksheet = workbook.presentation().slides[0].id;
        let mut runner = super::compile_workbook_module(&modules, 0, &[]).unwrap();
        let result = runner.invoke(&mut workbook, worksheet, "Run", &[]).unwrap();
        assert_eq!(result.immediate_output, ["3\t8195\t6\t7"]);

        modules[2].draft = Some("Enum Mode\nDuplicate\nEnd Enum".into());
        assert_eq!(
            super::project_diagnostics(&modules, &[]),
            ["Other · 1:6: Duplicate public Enum mode"]
        );
        assert!(super::compile_workbook_module(&modules, 0, &[]).is_err());
    }

    #[test]
    fn binds_public_enum_members_in_workbook_static_expressions() {
        use ibis_doc_model::Document;
        let module = |name: &str, kind, source: &str| super::Module {
            code_page: 1252,
            compiler_constants: Default::default(),
            name: name.into(),
            kind,
            source: source.into(),
            draft: None,
            read_only: false,
            design: None,
            form_objects: None,
        };
        let mut modules = [
            module(
                "Main",
                super::ModuleKind::Standard,
                r#"
Const MinIndex = Bounds.Start
Sub Run()
    Dim values(MinIndex To Finish) As Long
    Debug.Print LBound(values), UBound(values), Fallback()
End Sub
Private Function Fallback(Optional ByVal value As Long = Settings.Ready) As Long
    Fallback = value
End Function
"#,
            ),
            module(
                "Limits",
                super::ModuleKind::Standard,
                "Enum Bounds
Start = Settings.Ready - 2
Finish
End Enum",
            ),
            module(
                "SettingClass",
                super::ModuleKind::Class,
                "Enum Settings
Ready = 7
End Enum
Private Enum Internal
Unused = 8
End Enum",
            ),
            module(
                "Duplicate",
                super::ModuleKind::Standard,
                "#If False Then
Enum Extras
Finish = 20
End Enum
#End If",
            ),
        ];
        assert!(super::project_diagnostics(&modules, &[]).is_empty());
        let mut workbook = Document::new(ibis_formats::blank(ibis_formats::Kind::Workbook));
        let worksheet = workbook.presentation().slides[0].id;
        let mut runner = super::compile_workbook_module(&modules, 0, &[]).unwrap();
        assert_eq!(
            runner
                .invoke(&mut workbook, worksheet, "Run", &[])
                .unwrap()
                .immediate_output,
            ["5\t6\t7"]
        );

        modules[3].draft = Some(
            "Enum Extras
Finish = 20
End Enum"
                .into(),
        );
        modules[0].draft = Some("Const Check = Finish".into());
        assert!(
            super::project_diagnostics(&modules, &[])
                .iter()
                .any(|issue| {
                    issue.starts_with("Main") && issue.ends_with("Ambiguous VBA project constant")
                })
        );
        modules[0].draft = Some("Const Check = Internal.Unused".into());
        assert!(
            super::project_diagnostics(&modules, &[])
                .iter()
                .any(|issue| {
                    issue.starts_with("Main") && issue.ends_with("Unknown qualified VBA constant")
                })
        );
    }

    #[test]
    fn binds_public_constants_across_workbook_module_declarations() {
        use ibis_doc_model::Document;
        let standard = |name: &str, source: &str| super::Module {
            code_page: 1252,
            compiler_constants: Default::default(),
            name: name.into(),
            kind: super::ModuleKind::Standard,
            source: source.into(),
            draft: None,
            read_only: false,
            design: None,
            form_objects: None,
        };
        let mut modules = [
            standard(
                "Main",
                r#"
Option Explicit
Const Lower As Long = BaseWidth - 2
Sub Run()
    Dim result(Lower To Width) As Long
    Debug.Print LBound(result), UBound(result), DefaultValue()
End Sub
Private Function DefaultValue(Optional ByVal value As Long = Second.Code) As Long
    Const Offset = First.Code
    Const FormsEffect = MSForms.fmSpecialEffectRaised
    DefaultValue = value + Offset + FormsEffect
End Function
"#,
            ),
            standard(
                "Second",
                "Public Const Code = 2, Width = First.BaseWidth + 4",
            ),
            standard(
                "First",
                "Private Const Hidden = Excel.xlCellTypeVisible - 7
Public Const BaseWidth = Hidden + 1, Code = 7",
            ),
        ];
        assert!(super::project_diagnostics(&modules, &[]).is_empty());
        let mut workbook = Document::new(ibis_formats::blank(ibis_formats::Kind::Workbook));
        let worksheet = workbook.presentation().slides[0].id;
        let mut runner = super::compile_workbook_module(&modules, 0, &[]).unwrap();
        assert_eq!(
            runner
                .invoke(&mut workbook, worksheet, "Run", &[])
                .unwrap()
                .immediate_output,
            ["4\t10\t10"],
        );

        modules[0].draft = Some(
            "Const Rejected = Code
Sub Run()
End Sub"
                .into(),
        );
        assert!(super::compile_workbook_module(&modules, 0, &[]).is_err());

        modules[0].draft = Some(
            "Const Rejected = First.Hidden
Sub Run()
End Sub"
                .into(),
        );
        assert!(super::compile_workbook_module(&modules, 0, &[]).is_err());

        modules[0].draft = None;
        modules[2].draft = Some("Public Const BaseWidth = Second.Width, Code = 7".into());
        assert!(super::compile_workbook_module(&modules, 0, &[]).is_err());
    }

    #[test]
    fn inspects_decoded_module_source_with_registry_ovba() {
        let modules = inspect_project(fixture(UNLOCKED, 0)).unwrap();
        assert_eq!(modules.len(), 1);
        assert_eq!(modules[0].name, "Module1");
        assert_eq!(modules[0].source, "Option Explicit\r\n' 日本語\r\n");
    }

    #[test]
    fn rejects_unknown_protection_and_invalid_source_offsets() {
        assert!(
            inspect_project(fixture(b"CMG=\"0000\"\r\n", 0))
                .err()
                .unwrap()
                .contains("protected")
        );
        assert!(
            inspect_project(fixture(UNLOCKED, 1024))
                .err()
                .unwrap()
                .contains("offset")
        );
    }

    #[test]
    fn edits_sources_in_the_workbook_code_page_and_preserves_unrelated_streams() {
        let original = fixture(UNLOCKED, 0);
        let mut file = cfb::CompoundFile::open(Cursor::new(original)).unwrap();
        file.create_storage("/UserForm1").unwrap();
        write_stream(&mut file, "/UserForm1/f", b"opaque form design");
        write_stream(&mut file, "/UserForm1/o", b"opaque control properties");
        write_stream(&mut file, "/VBA/__SRP_0", b"stale performance cache");
        let original = file.into_inner().into_inner();
        let source = "Option Explicit\nSub Main()\nDebug.Print \"日本語\"\nEnd Sub\n";
        let changed = super::writer::replace_source(original.clone(), "Module1", source).unwrap();
        let modules = inspect_project(changed.clone()).unwrap();
        assert_eq!(modules[0].source, source.replace('\n', "\r\n"));
        let mut file = cfb::CompoundFile::open(Cursor::new(changed)).unwrap();
        assert!(!file.exists("/VBA/__SRP_0"));
        assert_eq!(
            super::read_stream(&mut file, "/UserForm1/f", 100).unwrap(),
            b"opaque form design"
        );
        assert_eq!(
            super::read_stream(&mut file, "/UserForm1/o", 100).unwrap(),
            b"opaque control properties"
        );
        assert!(super::writer::replace_source(original.clone(), "Module1", "Rem 🚀").is_err());
        assert!(
            super::writer::replace_source(original, "Module1", "Attribute VB_Name = \"Different\"")
                .is_err()
        );
    }

    #[test]
    fn workbook_project_resolves_standard_modules_in_the_macro_entry() {
        let module = |name: &str, source: &str| super::Module {
            code_page: 1252,
            compiler_constants: Default::default(),
            name: name.into(),
            kind: super::ModuleKind::Standard,
            source: source.into(),
            draft: None,
            read_only: false,
            design: None,
            form_objects: None,
        };
        let modules = [
            module(
                "Main",
                "Sub Run()\nRange(\"A1\") = Counters.Advance()\nEnd Sub",
            ),
            module(
                "Counters",
                r#"
Private total As Long
Public Function Advance() As Long
    total = total + 2
    Advance = total
End Function
"#,
            ),
        ];
        let mut runner = super::compile_workbook_module(&modules, 0, &[]).unwrap();
        let mut document =
            ibis_doc_model::Document::new(ibis_formats::blank(ibis_formats::Kind::Workbook));
        let worksheet = document.presentation().slides[0].id;
        for expected in [2., 4.] {
            runner.invoke(&mut document, worksheet, "Run", &[]).unwrap();
            let sheet =
                ibis_doc_model::sheet_calc::sheet_of_slide(&document.presentation().slides[0])
                    .unwrap();
            assert_eq!(
                sheet.cell(0, 0).unwrap().value,
                ibis_doc_model::CellValue::Number(expected)
            );
        }
    }

    #[test]
    fn workbook_events_and_manual_macros_share_the_same_standard_module_slots() {
        use ibis_doc_model::{CellRange, CellValue, Document, sheet_calc::sheet_of_slide};
        let module = |name: &str, kind, source: &str| super::Module {
            code_page: 1252,
            compiler_constants: Default::default(),
            name: name.into(),
            kind,
            source: source.into(),
            draft: None,
            read_only: false,
            design: None,
            form_objects: None,
        };
        let modules = [
            module(
                "Counter",
                super::ModuleKind::Standard,
                r#"
Public SharedCounter As Long
Public SharedObject As Accumulator
Sub Run()
    SharedCounter = SharedCounter + 1
    Range("D1") = SharedCounter
    Range("E1") = SharedObject.Total
End Sub
"#,
            ),
            module(
                "Sheet1",
                super::ModuleKind::Document,
                r#"
Private Sub Worksheet_Change(ByVal Target As Range)
    If Target.Address <> "$A$1" Then Exit Sub
    SharedCounter = SharedCounter + 1
    SharedObject.Increment
    Me.Range("B1") = SharedCounter
End Sub
"#,
            ),
            module(
                "ThisWorkbook",
                super::ModuleKind::Document,
                r#"
Private Sub Workbook_Open()
    SharedCounter = 10
    Set SharedObject = New Accumulator
End Sub
Private Sub Workbook_SheetChange(ByVal Sh As Object, ByVal Target As Range)
    If Target.Address <> "$A$1" Then Exit Sub
    SharedCounter = SharedCounter + 1
    Sh.Range("C1") = SharedCounter
End Sub
"#,
            ),
            module(
                "Accumulator",
                super::ModuleKind::Class,
                r#"
Public Total As Long
Public Sub Increment()
    Total = Total + 1
End Sub
"#,
            ),
        ];
        let mut document = Document::new(ibis_formats::blank(ibis_formats::Kind::Workbook));
        let sheet = document.presentation().slides[0].id;
        let mut events =
            super::load_sheet_events(&modules, &[(sheet, "Sheet1".into())], &[], Default::default()).unwrap();
        events.workbook = Some(super::compile_workbook_module(&modules, 2, &[]).unwrap());
        events
            .dispatch(&mut document, sheet, "", "Workbook_Open", Vec::new(), false)
            .unwrap();
        let mut runner = super::compile_workbook_module(&modules, 0, &[]).unwrap();
        for (expected, expected_object) in [(13., 1.), (16., 2.)] {
            events
                .dispatch(
                    &mut document,
                    sheet,
                    "Worksheet_Change",
                    "Workbook_SheetChange",
                    vec![CellRange {
                        first_row: 0,
                        last_row: 0,
                        first_column: 0,
                        last_column: 0,
                    }],
                    false,
                )
                .unwrap();
            events
                .runtime
                .dispatch(
                    &mut document,
                    sheet,
                    super::WorkbookExecution::Procedure {
                        runner: &mut runner,
                        procedure: "Run",
                        form: None,
                        arguments: &mut [],
                    },
                    &mut events.sheets,
                    events.workbook.as_mut(),
                    &mut events.enabled,
                )
                .unwrap();
            let sheet = sheet_of_slide(&document.presentation().slides[0]).unwrap();
            for (column, number) in [(1, expected - 2.), (2, expected - 1.), (3, expected)] {
                assert_eq!(
                    sheet.cell(0, column).unwrap().value,
                    CellValue::Number(number)
                );
            }
            assert_eq!(
                sheet.cell(0, 4).unwrap().value,
                CellValue::Number(expected_object)
            );
        }
    }

    #[test]
    fn workbook_module_runs_with_class_and_an_explicit_open_entry() {
        let kinds = super::project_module_kinds(
            "Document=ThisWorkbook/&H00000000\r\nClass=Counter\r\nBaseClass=UserForm1\r\n",
        );
        assert_eq!(kinds["userform1"], super::ModuleKind::Form);
        let module = |name: &str, source: &str| super::Module {
            code_page: 1252,
            compiler_constants: Default::default(),
            name: name.into(),
            kind: kinds[&name.to_lowercase()],
            source: source.into(),
            draft: None,
            read_only: false,
            design: None,
            form_objects: None,
        };
        let modules = [
            module(
                "ThisWorkbook",
                r#"
Attribute VB_Name = "ThisWorkbook"
Attribute VB_PredeclaredId = True
Private Sub Workbook_Open()
    Dim item As Counter
    Set item = New Counter
    Range("A1") = item.Amount
End Sub
"#,
            ),
            module(
                "Counter",
                r#"
Attribute VB_Name = "Counter"
Attribute VB_Exposed = False
Public Amount As Long
Private Sub Class_Initialize()
    Me.Amount = 42
End Sub
"#,
            ),
        ];
        let mut document =
            ibis_doc_model::Document::new(ibis_formats::blank(ibis_formats::Kind::Workbook));
        let worksheet = document.presentation().slides[0].id;
        let mut open_handler = super::compile_workbook_module(&modules, 0, &[]).unwrap();
        assert!(open_handler.has_procedure("Workbook_Open"));
        assert_eq!(document.undo_len(), 0);
        open_handler
            .invoke(&mut document, worksheet, "Workbook_Open", &[])
            .unwrap();
        let sheet = ibis_doc_model::sheet_calc::sheet_of_slide(
            document.presentation().slide(worksheet).unwrap(),
        )
        .unwrap();
        assert_eq!(
            sheet.cell(0, 0).unwrap().value,
            ibis_doc_model::CellValue::Number(42.0)
        );
        assert!(document.undo());
    }

    #[test]
    fn project_diagnostic_report_links_current_drafts_with_exact_module_and_source() {
        let module = |name: &str, source: &str| super::Module {
            name: name.into(),
            kind: super::ModuleKind::Standard,
            source: source.into(),
            code_page: 1252,
            compiler_constants: Default::default(),
            draft: None,
            read_only: false,
            design: None,
            form_objects: None,
        };
        let mut modules = [
            module("Module1", "Sub Main()\nEnd Sub"),
            module(
                "Module2",
                "Sub Test()\n    Dim item As UnavailableType\nEnd Sub",
            ),
        ];
        let diagnostics = |modules: &[super::Module]| {
            super::project_diagnostic_report(modules, &[], Default::default())
        };
        let report = diagnostics(&modules);
        let [(module, range)] = report.locations.as_slice() else {
            panic!("Expected one located diagnostic: {:?}", report.messages);
        };
        assert_eq!((*module, range.line), (1, 2));
        assert!(report.messages[0].starts_with("Module2 · "));
        assert!(modules[1].source.get(range.start..range.end).is_some());
        modules[1].draft = Some("Sub Test()\n    Dim item As String\nEnd Sub".into());
        let report = diagnostics(&modules);
        assert!(report.locations.is_empty());
        assert!(report.messages.is_empty());

        modules[0].draft = Some("Sub Main()\nIf TypeOf Answer() Is Object Then Stop\nEnd Sub".into());
        modules[1].draft = Some("Option Private Module\nPublic Function Answer() As Long\nEnd Function".into());
        let report = diagnostics(&modules);
        let [(owner, range)] = report.locations.as_slice() else {
            panic!("Expected the linked TypeOf diagnostic: {:?}", report.messages);
        };
        assert_eq!(*owner, 0);
        assert_eq!(&modules[0].draft.as_deref().unwrap()[range.start..range.end], "Answer()");
        modules[1].draft = Some("Option Private Module\nPublic Function Answer() As Object\nEnd Function".into());
        assert!(diagnostics(&modules).locations.is_empty());
    }

    #[test]
    fn project_diagnostics_bind_expression_classes_to_the_current_reference_alias() {
        let mut module = super::Module {
            name: "Module1".into(),
            kind: super::ModuleKind::Standard,
            source: "Sub Main()\nEnd Sub".into(),
            code_page: 1252,
            compiler_constants: Default::default(),
            draft: Some(
                "Sub Main()\nDim item As Object\nIf TypeOf item Is Tools.Dictionary Then Stop\nEnd Sub"
                    .into(),
            ),
            read_only: false,
            design: None,
            form_objects: None,
        };
        let project = std::slice::from_ref(&module);
        let report = super::project_diagnostic_report(project, &[], Default::default());
        let [(owner, range)] = report.locations.as_slice() else {
            panic!("Expected the missing project reference diagnostic: {:?}", report.messages);
        };
        assert_eq!(*owner, 0);
        assert_eq!(&module.draft.as_deref().unwrap()[range.start..range.end], "Tools.Dictionary");
        let reference = ibis_vba::AutomationClass {
            name: "Tools.Dictionary".into(),
            program_id: "Scripting.Dictionary".into(),
            object_type: "Dictionary".into(),
        };
        assert!(
            super::project_diagnostic_report(project, std::slice::from_ref(&reference), Default::default())
                .locations
                .is_empty()
        );

        module.draft = Some("Sub Main()\nDim item As Object\nSet item = New Wrong.Dictionary\nEnd Sub".into());
        let report = super::project_diagnostic_report(&[module], &[reference], Default::default());
        let [(0, range)] = report.locations.as_slice() else {
            panic!("Expected a diagnostic for the incorrect alias: {:?}", report.messages);
        };
        assert_eq!(range.line, 3);
        assert!(report.messages[0].contains("wrong.dictionary"));
    }

    #[test]
    fn grid_line_edits_route_whole_rows_and_columns_without_expanding_them() {
        use ibis_doc_model::{CellRange, Command, SheetCommand, SlideId, sheet_command::Axis};
        let sheet = SlideId(1);
        let rows = Command::Sheet(SheetCommand::Delete {
            sheet,
            axis: Axis::Rows,
            at: 1,
            count: 2,
        });
        let columns = Command::Sheet(SheetCommand::Insert {
            sheet,
            axis: Axis::Columns,
            at: 4,
            count: 3,
        });
        let empty = Command::Sheet(SheetCommand::Delete {
            sheet,
            axis: Axis::Rows,
            at: 4,
            count: 0,
        });
        assert_eq!(
            super::sheet_change_targets(&[rows, empty]),
            [(
                sheet,
                vec![CellRange {
                    first_row: 1,
                    last_row: 2,
                    first_column: 0,
                    last_column: ibis_calc::formula::MAX_COLUMN
                }]
            )]
        );
        assert_eq!(
            super::sheet_change_targets(&[columns]),
            [(
                sheet,
                vec![CellRange {
                    first_row: 0,
                    last_row: ibis_calc::formula::MAX_ROW,
                    first_column: 4,
                    last_column: 6
                }]
            )]
        );
    }

    #[test]
    fn grid_cell_shift_dispatches_one_change_after_the_move_and_joins_undo() {
        use ibis_doc_model::{
            CellRange, CellValue, Command, Document, SheetCommand, sheet_calc::sheet_of_slide,
        };
        let mut document = Document::new(ibis_formats::blank(ibis_formats::Kind::Workbook));
        let sheet = document.presentation().slides[0].id;
        crate::vba_host::run_workbook_macro(
            &mut document,
            sheet,
            "Sub Seed()\nRange(\"A1:B1\") = Array(1, 2)\nRange(\"A2:B2\") = Array(3, 4)\nEnd Sub",
            "Seed",
            &[],
        )
        .unwrap();
        let baseline = document.undo_len();
        let worksheet = super::WorkbookMacro::load(
            r#"Private Sub Worksheet_Change(ByVal Target As Range)
    Application.EnableEvents = False
    Me.Range("D1") = Target.Address & ":" & Target.Cells(1, 1).Value2
    Application.EnableEvents = True
End Sub"#,
        )
        .unwrap();
        let workbook = super::WorkbookMacro::load(
            r#"Private Sub Workbook_SheetChange(ByVal Sh As Worksheet, ByVal Target As Range)
    Application.EnableEvents = False
    Sh.Range("E1") = Sh.Range("D1").Value2 & ":" & Target.Cells.Count
    Application.EnableEvents = True
End Sub"#,
        )
        .unwrap();
        let mut events = super::WorkbookEvents {
            enabled: true,
            scheduler: None,
            grid_selection_before: None,
            runtime: super::WorkbookEventRuntime::default(),
            sheets: [(sheet, worksheet)].into(),
            workbook: Some(workbook),
        };
        let range = CellRange {
            first_row: 0,
            last_row: 0,
            first_column: 0,
            last_column: 1,
        };
        let commands = vec![Command::Sheet(SheetCommand::InsertOrDeleteCells {
            sheet,
            range,
            down: true,
            insert: false,
        })];
        let targets = super::sheet_change_targets(&commands);
        assert_eq!(targets, [(sheet, vec![range])]);
        document.execute(commands).unwrap();
        for (sheet, target) in targets {
            events.change(&mut document, sheet, target).unwrap();
        }
        assert!(events.enabled);
        let read = |document: &Document, column| {
            sheet_of_slide(document.presentation().slide(sheet).unwrap())
                .unwrap()
                .cell(0, column)
                .map(|cell| cell.value.clone())
        };
        assert_eq!(read(&document, 0), Some(CellValue::Number(3.0)));
        assert_eq!(
            read(&document, 3),
            Some(CellValue::Text("$A$1:$B$1:3".into()))
        );
        assert_eq!(
            read(&document, 4),
            Some(CellValue::Text("$A$1:$B$1:3:2".into()))
        );
        assert_eq!(document.undo_len(), baseline + 1);
        assert!(document.undo());
        assert_eq!(read(&document, 0), Some(CellValue::Number(1.0)));
        assert_eq!(read(&document, 3), None);
        assert_eq!(read(&document, 4), None);
    }

    #[test]
    fn worksheet_change_receives_a_range_and_retains_undo_and_event_suppression() {
        use ibis_doc_model::{CellEdit, CellInput, CellValue, Command, Document, SheetCommand};
        let mut document = Document::new(ibis_formats::blank(ibis_formats::Kind::Workbook));
        let id = document.presentation().slides[0].id;
        let module = super::Module {
            code_page: 1252,
            compiler_constants: Default::default(),
            name: "Sheet1".into(),
            kind: super::ModuleKind::Document,
            source: r#"
Private Sub Worksheet_Change(ByVal Target As Range)
    Application.EnableEvents = False
    Range("D1") = Target.Address
End Sub
"#
            .into(),
            read_only: false,
            design: None,
            form_objects: None,
            draft: None,
        };
        let mut events =
            super::load_sheet_events(&[module], &[(id, "Sheet1".into())], &[], Default::default()).unwrap();
        let edit = |row, column| CellEdit {
            row,
            column,
            input: CellInput::Value(CellValue::Number(5.0)),
        };
        let commands = vec![Command::Sheet(SheetCommand::SetCells {
            sheet: id,
            edits: vec![edit(0, 0), edit(0, 1)],
        })];
        let targets = super::sheet_change_targets(&commands);
        document.execute(commands).unwrap();
        for (sheet, target) in targets {
            events.change(&mut document, sheet, target).unwrap();
        }
        assert!(!events.enabled);
        let sheet =
            ibis_doc_model::sheet_calc::sheet_of_slide(document.presentation().slide(id).unwrap())
                .unwrap();
        assert_eq!(
            sheet.cell(0, 3).unwrap().value,
            CellValue::Text("$A$1:$B$1".into())
        );
        assert_eq!(document.undo_len(), 1);
        assert!(document.undo());
        let commands = vec![Command::Sheet(SheetCommand::SetCells {
            sheet: id,
            edits: vec![edit(1, 0)],
        })];
        let targets = super::sheet_change_targets(&commands);
        document.execute(commands).unwrap();
        for (sheet, target) in targets {
            events.change(&mut document, sheet, target).unwrap();
        }
        let sheet =
            ibis_doc_model::sheet_calc::sheet_of_slide(document.presentation().slide(id).unwrap())
                .unwrap();
        assert!(sheet.cell(0, 3).is_none());
    }

    #[test]
    fn worksheet_change_represents_cut_source_and_destination_as_distinct_areas() {
        use ibis_doc_model::{
            CellEdit, CellInput, CellRange, CellValue, Command, Document, SheetCommand,
        };
        let mut document = Document::new(ibis_formats::blank(ibis_formats::Kind::Workbook));
        let sheet = document.presentation().slides[0].id;
        let handler = super::WorkbookMacro::load(
            r#"
Private Sub Worksheet_Change(ByVal Target As Range)
    If Target.Count <> 4 Then Exit Sub
    Range("G1") = Target.Address
    Range("G2") = Target.Areas.Count
    Range("G3") = Target.Areas.Item(2).Address
    Range("G4") = Target.Count
    Range("G5") = Target.Rows.Count
    Range("G6") = Target.Columns.Count
    Range("G7") = Application.Intersect(Target, Me.Range("A2:C2")).Address
End Sub
"#,
        )
        .unwrap();
        document
            .execute(vec![Command::Sheet(SheetCommand::SetCells {
                sheet,
                edits: vec![CellEdit {
                    row: 0,
                    column: 0,
                    input: CellInput::Value(CellValue::Number(5.0)),
                }],
            })])
            .unwrap();
        let cmds = vec![Command::Sheet(SheetCommand::MoveCells {
            sheet,
            from: CellRange {
                first_row: 0,
                last_row: 1,
                first_column: 0,
                last_column: 0,
            },
            row: 0,
            column: 2,
        })];
        let mut targets = super::sheet_change_targets(&cmds);
        document.execute(cmds).unwrap();
        let mut events = super::WorkbookEvents {
            enabled: true,
            scheduler: None,
            grid_selection_before: None,
            runtime: super::WorkbookEventRuntime::default(),
            sheets: [(sheet, handler)].into(),
            workbook: None,
        };
        events
            .change(&mut document, sheet, targets.remove(0).1)
            .unwrap();
        let sheet = ibis_doc_model::sheet_calc::sheet_of_slide(
            document.presentation().slide(sheet).unwrap(),
        )
        .unwrap();
        assert_eq!(
            sheet.cell(0, 6).unwrap().value,
            CellValue::Text("$A$1:$A$2,$C$1:$C$2".into())
        );
        assert_eq!(sheet.cell(1, 6).unwrap().value, CellValue::Number(2.0));
        assert_eq!(
            sheet.cell(2, 6).unwrap().value,
            CellValue::Text("$C$1:$C$2".into())
        );
        assert_eq!(sheet.cell(3, 6).unwrap().value, CellValue::Number(4.0));
        assert_eq!(sheet.cell(4, 6).unwrap().value, CellValue::Number(2.0));
        assert_eq!(sheet.cell(5, 6).unwrap().value, CellValue::Number(1.0));
        assert_eq!(
            sheet.cell(6, 6).unwrap().value,
            CellValue::Text("$A$2,$C$2".into())
        );
        assert!(document.undo());
    }

    #[test]
    fn vba_ontime_routes_to_a_standard_module_with_cancellation_and_expiration() {
        let mut document = ibis_doc_model::Document::new(ibis_formats::blank(ibis_formats::Kind::Workbook));
        let id = document.presentation().slides[0].id;
        let modules = [super::Module {
            name: "Timers".into(), kind: super::ModuleKind::Standard, code_page: 1252,
            source: r#"Public Sub Auto_Open()
    Application.OnTime 90000, "Timers.Tick"
    Application.OnTime 90000.001, "Timers.Tick"
    Application.OnTime 90000.001, "Timers.Tick", Schedule:=False
    Application.OnTime 90000.002, "Timers.Tick", LatestTime:=90000.003
End Sub
Public Sub Tick()
    Range("A1").Value2 = 80
End Sub"#.into(), compiler_constants: Default::default(), draft: None,
            read_only: false, design: None, form_objects: None,
        }];
        let mut events = super::build_workbook_events(&modules, &[], None, &[], Default::default()).unwrap();
        events.runtime.enable_scheduler();
        events.run_open(&mut document, id).unwrap();
        let epoch = 90_000 * 86_400;
        assert_eq!(events.runtime.next_scheduled_macro_at(epoch - 1).unwrap(), None);
        let (module, procedure) = events.runtime.next_scheduled_macro_at(epoch).unwrap().unwrap();
        events.runtime.dispatch(&mut document, id, crate::vba_host::WorkbookExecution::StandardEntry { module, procedure, arguments: Vec::new(), caller: None },
            &mut events.sheets, events.workbook.as_mut(), &mut events.enabled).unwrap();
        assert_eq!(events.runtime.next_scheduled_macro_at(epoch + 100).unwrap(), None);
        assert_eq!(events.runtime.next_scheduled_macro_at(epoch + 500).unwrap(), None);
        let sheet = ibis_doc_model::sheet_calc::sheet_of_slide(&document.presentation().slides[0]).unwrap();
        assert_eq!(sheet.cell(0, 0).unwrap().value, ibis_doc_model::CellValue::Number(80.));
    }

    #[test]
    fn vba_onkey_assigns_disables_and_restores_keys_for_the_editor() {
        use crate::vba_host::on_key::{KeySpec, parse};
        let mut document = ibis_doc_model::Document::new(ibis_formats::blank(ibis_formats::Kind::Workbook));
        let id = document.presentation().slides[0].id;
        let modules = [super::Module {
            name: "Keys".into(), kind: super::ModuleKind::Standard, code_page: 1252,
            source: r#"Public Sub Auto_Open()
    Application.OnKey "^+k", "Keys.Mark"
    Application.OnKey "{F1}", ""
    Application.OnKey "%x", "Mark"
    Application.OnKey "%x"
    On Error Resume Next
    Application.OnKey "{NOPE}", "Mark"
    Range("B1").Value2 = Err.Number
End Sub
Public Sub Mark()
    Range("A1").Value2 = 7
End Sub"#.into(), compiler_constants: Default::default(), draft: None,
            read_only: false, design: None, form_objects: None,
        }];
        let mut events = super::build_workbook_events(&modules, &[], None, &[], Default::default()).unwrap();
        events.runtime.enable_scheduler();
        events.run_open(&mut document, id).unwrap();
        let key = |text: &str| parse(text).unwrap();
        let ctrl_shift_k = KeySpec { control: true, shift: true, alt: false, command: false, key: "k".into() };
        assert_eq!(key("^+K"), ctrl_shift_k);
        let (module, procedure) = events.runtime.key_assignment(&ctrl_shift_k).unwrap().unwrap().unwrap();
        assert!(module.eq_ignore_ascii_case("Keys") && procedure.eq_ignore_ascii_case("Mark"));
        assert!(matches!(events.runtime.key_assignment(&key("{F1}")), Some(Ok(None))));
        assert!(events.runtime.key_assignment(&key("%x")).is_none());
        assert!(events.runtime.key_assignment(&key("k")).is_none());
        events.runtime.dispatch(&mut document, id, crate::vba_host::WorkbookExecution::StandardEntry { module, procedure, arguments: Vec::new(), caller: None },
            &mut events.sheets, events.workbook.as_mut(), &mut events.enabled).unwrap();
        let sheet = ibis_doc_model::sheet_calc::sheet_of_slide(&document.presentation().slides[0]).unwrap();
        assert_eq!(sheet.cell(0, 0).unwrap().value, ibis_doc_model::CellValue::Number(7.));
        assert_eq!(sheet.cell(0, 1).unwrap().value, ibis_doc_model::CellValue::Number(1004.));
        events.runtime.disable_scheduler();
        assert!(events.runtime.key_assignment(&ctrl_shift_k).is_none());
    }

    #[test]
    fn applies_event_drafts_atomically_without_dispatching_workbook_open() {
        use ibis_doc_model::{CellRange, CellValue, Document, sheet_calc::sheet_of_slide};
        let mut document = Document::new(ibis_formats::blank(ibis_formats::Kind::Workbook));
        let worksheet = document.presentation().slides[0].id;
        let names = [(worksheet, "Sheet1".into())];
        let module = |name: &str, source: String| super::Module {
            code_page: 1252,
            compiler_constants: Default::default(),
            name: name.into(),
            kind: super::ModuleKind::Document,
            source,
            draft: None,
            read_only: false,
            design: None,
            form_objects: None,
        };
        let handler = |value| {
            format!(
                r#"
Private Sub Worksheet_Change(ByVal Target As Range)
    If Target.Address = "$A$1" Then Range("B1") = {value}
End Sub
"#
            )
        };
        let sheet_source = handler(4).replace(
            "    If Target.Address",
            "    If TypeOf Helpers.Result Is Collection Then Stop\n    If Target.Address",
        );
        let mut modules = [
            module("Sheet1", sheet_source),
            module(
                "ThisWorkbook",
                r#"
Private Sub Workbook_Open()
    Range("C1") = 99
End Sub
"#
                .into(),
            ),
            super::Module {
                kind: super::ModuleKind::Standard,
                ..module("Helpers", "Public Result As Variant".into())
            },
        ];
        let mut events = super::build_workbook_events(&modules, &names, Some(1), &[], Default::default()).unwrap();
        let target = || {
            vec![CellRange {
                first_row: 0,
                last_row: 0,
                first_column: 0,
                last_column: 0,
            }]
        };
        let cell = |document: &Document, column| {
            sheet_of_slide(document.presentation().slide(worksheet).unwrap())
                .unwrap()
                .cell(0, column)
                .map(|cell| cell.value.clone())
        };

        modules[2].draft = Some("Public Result As Integer".into());
        let issue = events.apply_drafts(&modules, &names, Some(1), &[], Default::default()).unwrap_err();
        assert!(issue.contains("Sheet1") && issue.to_lowercase().contains("object"), "{issue}");
        events.change(&mut document, worksheet, target()).unwrap();
        assert_eq!(cell(&document, 1), Some(CellValue::Number(4.)));
        modules[2].draft = None;

        modules[0].draft = Some("Private Sub Incomplete(".into());
        assert!(events.apply_drafts(&modules, &names, Some(1), &[], Default::default()).is_err());
        events.change(&mut document, worksheet, target()).unwrap();
        assert_eq!(cell(&document, 1), Some(CellValue::Number(4.)));

        events.enabled = false;
        modules[0].draft = Some(handler(8));
        events.apply_drafts(&modules, &names, Some(1), &[], Default::default()).unwrap();
        events.change(&mut document, worksheet, target()).unwrap();
        assert_eq!(cell(&document, 1), Some(CellValue::Number(4.)));
        events.enabled = true;
        events.change(&mut document, worksheet, target()).unwrap();
        assert_eq!(cell(&document, 1), Some(CellValue::Number(8.)));
        assert_eq!(cell(&document, 2), None);

        let references = super::references::ReferenceBindings {
            longs: std::sync::Arc::new([("testlibrary.eventcode".to_owned(), 39)].into()),
            ..Default::default()
        };
        modules[0].draft = Some(handler(8).replace("= 8", "= TestLibrary.EventCode"));
        events.apply_drafts(&modules, &names, Some(1), &[], references).unwrap();
        events.change(&mut document, worksheet, target()).unwrap();
        assert_eq!(cell(&document, 1), Some(CellValue::Number(39.)));
        assert_eq!(cell(&document, 2), None);
    }

    #[test]
    fn click_cancellation_is_shared_by_sheet_and_workbook_handlers() {
        use super::SheetClickEvent::{Double, Right};
        use ibis_doc_model::{CellValue, Document, sheet_calc::sheet_of_slide};
        let mut document = Document::new(ibis_formats::blank(ibis_formats::Kind::Workbook));
        let worksheet = document.presentation().slides[0].id;
        let module = |name: &str, source: &str| super::Module {
            code_page: 1252,
            compiler_constants: Default::default(),
            name: name.into(),
            kind: super::ModuleKind::Document,
            source: source.into(),
            draft: None,
            read_only: false,
            design: None,
            form_objects: None,
        };
        let modules = [
            module(
                "Sheet1",
                include_str!("../../ibis-vba/tests/fixtures/worksheet_click_parity.txt"),
            ),
            module(
                "ThisWorkbook",
                include_str!("../../ibis-vba/tests/fixtures/workbook_click_parity.txt"),
            ),
        ];
        let mut events =
            super::build_workbook_events(&modules, &[(worksheet, "Sheet1".into())], Some(1), &[], Default::default())
                .unwrap();
        let read = |document: &Document, column| {
            sheet_of_slide(document.presentation().slide(worksheet).unwrap())
                .unwrap()
                .cell(0, column)
                .map(|cell| cell.value.clone())
        };
        assert!(
            events
                .before_click(&mut document, worksheet, Double, 0, 0, None)
                .unwrap()
        );
        assert_eq!(
            read(&document, 3),
            Some(CellValue::Text("$A$1:True".into()))
        );
        assert_eq!(document.undo_len(), 1);
        assert!(
            !events
                .before_click(&mut document, worksheet, Double, 1, 0, None)
                .unwrap()
        );
        assert_eq!(
            read(&document, 3),
            Some(CellValue::Text("$A$2:True".into()))
        );
        assert!(
            events
                .before_click(&mut document, worksheet, Double, 2, 0, None)
                .is_err()
        );
        assert_eq!(read(&document, 2), Some(CellValue::Text("$A$2".into())));
        assert_eq!(document.undo_len(), 2);
        events.enabled = false;
        assert!(
            !events
                .before_click(&mut document, worksheet, Double, 0, 0, None)
                .unwrap()
        );
        assert_eq!(document.undo_len(), 2);
        assert!(document.undo());
        assert_eq!(
            read(&document, 3),
            Some(CellValue::Text("$A$1:True".into()))
        );
        events.enabled = true;
        assert!(
            events
                .before_click(&mut document, worksheet, Right, 2, 1, None)
                .unwrap()
        );
        assert_eq!(
            read(&document, 5),
            Some(CellValue::Text("$B$3:True".into()))
        );
    }

    #[test]
    fn vba_grid_calculation_deduplicates_large_batches_and_keeps_volatile_roots() {
        use ibis_doc_model::{CellEdit, CellInput, CellRange, CellValue, Command, Document, SheetCommand, sheet_calc::sheet_of_slide};
        let mut document = Document::new(ibis_formats::blank(ibis_formats::Kind::Workbook));
        let sheet = document.presentation().slides[0].id;
        let module = super::Module {
            code_page: 1252, compiler_constants: Default::default(), name: "Module1".into(),
            kind: super::ModuleKind::Standard,
            source: "Private n As Long\nFunction SequenceNo() As Long\nApplication.Volatile\nn = n + 1\nSequenceNo = n\nEnd Function".into(),
            draft: None, read_only: false, design: None, form_objects: None,
        };
        let mut runtime = super::load_sheet_events(&[module], &[(sheet, "Sheet1".into())], &[], Default::default()).unwrap();
        let area = |column, last_row| CellRange { first_row: 0, last_row, first_column: column, last_column: column };
        for (i, areas) in [
            vec![area(0, 0)],
            vec![area(1, 4095), area(2, 4095), area(1, 4095)],
            vec![area(3, 1_048_575)],
        ].into_iter().enumerate() {
            let before = document.undo_len();
            let input = if i == 0 { CellInput::Formula("SequenceNo()".into()) } else { CellInput::Value(CellValue::Number(i as f64)) };
            document.execute(vec![Command::Sheet(SheetCommand::SetCells {
                sheet, edits: vec![CellEdit { row: 0, column: areas[0].first_column, input }],
            })]).unwrap();
            let mut calculated = Vec::new();
            runtime.calculate_grid_edits(&mut document, &vec![(sheet, areas)], &mut calculated).unwrap();
            assert_eq!(document.undo_len(), before + 1);
            assert_eq!(calculated, [sheet]);
            let data = sheet_of_slide(document.presentation().slide(sheet).unwrap()).unwrap();
            assert_eq!(data.cell(0, 0).unwrap().value, CellValue::Number((i + 1) as f64));
        }
    }

    #[test]
    fn vba_grid_calculation_runs_enabled_functions_even_with_events_off_and_amends_undo() {
        use ibis_doc_model::{CellEdit, CellInput, CellRange, CellValue, Command, Document, SheetCommand, sheet_calc::sheet_of_slide};
        let mut document = Document::new(ibis_formats::blank(ibis_formats::Kind::Workbook));
        let sheet = document.presentation().slides[0].id;
        let module = super::Module {
            code_page: 1252, compiler_constants: Default::default(), name: "Module1".into(),
            kind: super::ModuleKind::Standard,
            source: "Function Triple(ByVal n As Long) As Long\nTriple = n * 3\nEnd Function".into(),
            draft: None, read_only: false, design: None, form_objects: None,
        };
        let mut events = super::load_sheet_events(&[module], &[(sheet, "Sheet1".into())], &[], Default::default()).unwrap();
        events.enabled = false;
        let edit = |column, input| vec![Command::Sheet(SheetCommand::SetCells {
            sheet, edits: vec![CellEdit { row: 0, column, input }],
        })];
        document.execute(edit(1, CellInput::Formula("Triple(A1)".into()))).unwrap();
        document.execute(edit(2, CellInput::Formula("B1+2".into()))).unwrap();
        let before = document.undo_len();
        document.execute(edit(0, CellInput::Value(CellValue::Number(4.0)))).unwrap();
        let mut calculated = vec![sheet];
        let targets = vec![(sheet, vec![CellRange { first_row: 0, last_row: 0, first_column: 0, last_column: 0 }])];
        events.calculate_grid_edits(&mut document, &targets, &mut calculated).unwrap();
        assert_eq!(calculated, [sheet]);
        assert!(!events.enabled);
        let value = |doc: &Document, column| sheet_of_slide(doc.presentation().slide(sheet).unwrap()).unwrap()
            .cell(0, column).map(|cell| cell.value.clone());
        assert_eq!(value(&document, 1), Some(CellValue::Number(12.0)));
        assert_eq!(value(&document, 2), Some(CellValue::Number(14.0)));
        assert_eq!(document.undo_len(), before + 1);
        document.undo();
        assert_eq!(value(&document, 0), None);
        document.redo();
        assert_eq!(value(&document, 2), Some(CellValue::Number(14.0)));
        let whole_column = vec![(sheet, vec![CellRange { first_row: 0, last_row: 1_048_575, first_column: 0, last_column: 0 }])];
        document.execute(edit(0, CellInput::Value(CellValue::Number(5.0)))).unwrap();
        calculated.clear();
        events.calculate_grid_edits(&mut document, &whole_column, &mut calculated).unwrap();
        assert_eq!(calculated, [sheet]);
        assert_eq!(value(&document, 2), Some(CellValue::Number(17.0)));
        document.execute(vec![Command::Sheet(SheetCommand::SetCalculationMode {
            mode: ibis_doc_model::CalcMode::Manual,
        })]).unwrap();
        document.execute(edit(0, CellInput::Value(CellValue::Number(7.0)))).unwrap();
        calculated.clear();
        events.calculate_grid_edits(&mut document, &targets, &mut calculated).unwrap();
        assert!(calculated.is_empty());
        assert_eq!(value(&document, 2), Some(CellValue::Number(17.0)));
    }

    #[test]
    fn automatic_calculation_reports_unchanged_results_before_vba_change_handlers() {
        use ibis_doc_model::{
            CellEdit, CellInput, CellValue, Command, Document, SheetCommand,
            sheet_calc::sheet_of_slide, sheet_command::observe_sheet_calculations,
        };
        let mut document = Document::new(ibis_formats::blank(ibis_formats::Kind::Workbook));
        let worksheet = document.presentation().slides[0].id;
        let edit = |column, input| {
            vec![Command::Sheet(SheetCommand::SetCells {
                sheet: worksheet,
                edits: vec![CellEdit {
                    row: 0,
                    column,
                    input,
                }],
            })]
        };
        document
            .execute(edit(1, CellInput::Formula("A1*0".into())))
            .unwrap();
        let (result, calculated) = observe_sheet_calculations(|| {
            document.execute(edit(0, CellInput::Value(CellValue::Number(2.))))
        });
        result.unwrap();
        assert_eq!(calculated, [worksheet]);
        let (_, calculated) = observe_sheet_calculations(|| {
            document
                .execute(edit(5, CellInput::Value(CellValue::Number(8.))))
                .unwrap()
        });
        assert!(calculated.is_empty());
        document.execute(edit(2, CellInput::Value(CellValue::Number(2.)))).unwrap();
        let source = r#"
Private Sub Worksheet_Change(ByVal Target As Range)
    If Target.Address = "$A$1" Then Range("C1") = Target.Value2
End Sub
Private Sub Worksheet_Calculate()
    Range("D1") = Range("C1").Value2
End Sub
"#;
        let module = super::Module {
            code_page: 1252,
            compiler_constants: Default::default(),
            name: "Sheet1".into(),
            kind: super::ModuleKind::Document,
            source: source.into(),
            draft: None,
            read_only: false,
            design: None,
            form_objects: None,
        };
        let mut events =
            super::load_sheet_events(&[module], &[(worksheet, "Sheet1".into())], &[], Default::default()).unwrap();
        events.workbook = Some(
            super::WorkbookMacro::load(
                r#"
Private Sub Workbook_SheetCalculate(ByVal Sh As Object)
    Sh.Range("E1") = Sh.Range("D1").Value2
End Sub
"#,
            )
            .unwrap(),
        );
        let mut runner = super::WorkbookMacro::load(
            r#"
Sub Run()
    Range("A1") = 5
    Debug.Print Range("B1").Value2, Range("E1").Value2
    Application.EnableEvents = False
    Range("A1") = 7
    Debug.Print Range("A1").Value2, Range("E1").Value2
End Sub
"#,
        )
        .unwrap();
        let before = document.undo_len();
        let output = events
            .runtime
            .dispatch(
                &mut document,
                worksheet,
                super::WorkbookExecution::Procedure {
                    runner: &mut runner,
                    procedure: "Run",
                    form: None,
                    arguments: &mut [],
                },
                &mut events.sheets,
                events.workbook.as_mut(),
                &mut events.enabled,
            )
            .unwrap();
        assert_eq!(output.immediate_output, ["0\t2", "7\t2"]);
        assert_eq!(document.undo_len(), before + 1);
        assert!(document.undo());
        let sheet = sheet_of_slide(document.presentation().slide(worksheet).unwrap()).unwrap();
        assert_eq!(sheet.cell(0, 0).unwrap().value, CellValue::Number(2.));
        assert!(sheet.cell(0, 4).is_none());
    }

    #[test]
    fn calculation_events_observe_recalculated_values_and_amend_the_undo_step() {
        use ibis_doc_model::{
            CellEdit, CellInput, CellValue, Command, Document, SheetCommand, sheet::CalcMode,
            sheet_calc::sheet_of_slide,
        };
        let mut document = Document::new(ibis_formats::blank(ibis_formats::Kind::Workbook));
        let worksheet = document.presentation().slides[0].id;
        let source = include_str!("../../ibis-vba/tests/fixtures/worksheet_events_parity.bas");
        let mut runner = super::WorkbookMacro::load(source).unwrap();
        runner
            .invoke(&mut document, worksheet, "PrepareCalculationParity", &[])
            .unwrap();
        document
            .execute(vec![
                Command::Sheet(SheetCommand::SetCalculationMode {
                    mode: CalcMode::Manual,
                }),
                Command::Sheet(SheetCommand::SetCells {
                    sheet: worksheet,
                    edits: vec![CellEdit {
                        row: 0,
                        column: 0,
                        input: CellInput::Value(CellValue::Number(5.)),
                    }],
                }),
            ])
            .unwrap();
        let module = super::Module {
            code_page: 1252,
            compiler_constants: Default::default(),
            name: "Sheet1".into(),
            kind: super::ModuleKind::Document,
            source: include_str!("../../ibis-vba/tests/fixtures/worksheet_calculation_parity.txt")
                .into(),
            draft: None,
            read_only: false,
            design: None,
            form_objects: None,
        };
        let mut events =
            super::load_sheet_events(&[module], &[(worksheet, "Sheet1".into())], &[], Default::default()).unwrap();
        events.workbook = Some(
            super::WorkbookMacro::load(include_str!(
                "../../ibis-vba/tests/fixtures/workbook_calculation_parity.txt"
            ))
            .unwrap(),
        );
        let before = document.undo_len();
        document
            .execute(vec![Command::Sheet(SheetCommand::CalculateSheet {
                sheet: worksheet,
            })])
            .unwrap();
        events.calculation(&mut document, worksheet).unwrap();
        let sheet = sheet_of_slide(document.presentation().slide(worksheet).unwrap()).unwrap();
        assert_eq!(sheet.cell(0, 1).unwrap().value, CellValue::Number(10.));
        assert_eq!(sheet.cell(0, 2).unwrap().value, CellValue::Number(11.));
        assert_eq!(sheet.cell(0, 3).unwrap().value, CellValue::Number(12.));
        assert_eq!(document.undo_len(), before + 1);
        assert!(document.undo());
        let sheet = sheet_of_slide(document.presentation().slide(worksheet).unwrap()).unwrap();
        assert_eq!(sheet.cell(0, 1).unwrap().value, CellValue::Number(4.));
        assert!(sheet.cell(0, 2).is_none());

        let output = events
            .runtime
            .dispatch(
                &mut document,
                worksheet,
                super::WorkbookExecution::Procedure {
                    runner: &mut runner,
                    procedure: "WorksheetCalculationParity",
                    form: None,
                    arguments: &mut [],
                },
                &mut events.sheets,
                events.workbook.as_mut(),
                &mut events.enabled,
            )
            .unwrap();
        assert_eq!(output.immediate_output, ["12", "14\t12"]);
        assert_eq!(document.undo_len(), before + 1);

        let output = events
            .runtime
            .dispatch(
                &mut document,
                worksheet,
                super::WorkbookExecution::Procedure {
                    runner: &mut runner,
                    procedure: "ApplicationCalculationParity",
                    form: None,
                    arguments: &mut [],
                },
                &mut events.sheets,
                events.workbook.as_mut(),
                &mut events.enabled,
            )
            .unwrap();
        assert_eq!(
            output.immediate_output,
            [
                "calculation-mode\t-4135",
                "application-calculate\t16\t18",
                "invalid-calculation-mode\t1004\t-4135",
            ]
        );
        assert_eq!(document.undo_len(), before + 2);
        assert!(document.undo());
        let sheet = sheet_of_slide(document.presentation().slide(worksheet).unwrap()).unwrap();
        assert_eq!(sheet.cell(0, 0).unwrap().value, CellValue::Number(7.));
        assert_eq!(sheet.cell(0, 3).unwrap().value, CellValue::Number(12.));
    }

    #[test]
    fn selection_events_deliver_areas_in_order_and_share_the_handler_transaction() {
        use ibis_doc_model::{CellRange, CellValue, Document, sheet_calc::sheet_of_slide};
        let mut document = Document::new(ibis_formats::blank(ibis_formats::Kind::Workbook));
        let worksheet = document.presentation().slides[0].id;
        let module = super::Module {
            code_page: 1252,
            compiler_constants: Default::default(),
            name: "Sheet1".into(),
            kind: super::ModuleKind::Document,
            source: include_str!("../../ibis-vba/tests/fixtures/worksheet_selection_parity.txt")
                .into(),
            draft: None,
            read_only: false,
            design: None,
            form_objects: None,
        };
        let mut events =
            super::load_sheet_events(&[module], &[(worksheet, "Sheet1".into())], &[], Default::default()).unwrap();
        events.workbook = Some(
            super::WorkbookMacro::load(include_str!(
                "../../ibis-vba/tests/fixtures/workbook_selection_parity.txt"
            ))
            .unwrap(),
        );
        let cell = |row: u32, column: u32| CellRange {
            first_row: row,
            last_row: row,
            first_column: column,
            last_column: column,
        };
        let previous = [cell(0, 0)];
        let target = vec![cell(2, 1), cell(4, 3)];
        events
            .selection(&mut document, worksheet, &previous, target.clone())
            .unwrap();
        let sheet = sheet_of_slide(document.presentation().slide(worksheet).unwrap()).unwrap();
        assert_eq!(
            sheet.cell(0, 0).unwrap().value,
            CellValue::Text("$B$3,$D$5".into())
        );
        assert_eq!(
            sheet.cell(2, 0).unwrap().value,
            CellValue::Text("$B$3,$D$5:2".into())
        );
        assert_eq!(document.undo_len(), 1);
        events
            .selection(&mut document, worksheet, &target, target.clone())
            .unwrap();
        assert_eq!(document.undo_len(), 1);

        events
            .selection(&mut document, worksheet, &target, vec![cell(2, 1)])
            .unwrap();
        let sheet = sheet_of_slide(document.presentation().slide(worksheet).unwrap()).unwrap();
        assert_eq!(
            sheet.cell(2, 0).unwrap().value,
            CellValue::Text("$B$3:1".into())
        );
        assert!(!events.enabled);
        events
            .selection(&mut document, worksheet, &previous, target)
            .unwrap();
        assert_eq!(document.undo_len(), 2);
        let sheet = sheet_of_slide(document.presentation().slide(worksheet).unwrap()).unwrap();
        assert_eq!(
            sheet.cell(2, 0).unwrap().value,
            CellValue::Text("$B$3:1".into())
        );
        assert!(document.undo());
        let sheet = sheet_of_slide(document.presentation().slide(worksheet).unwrap()).unwrap();
        assert_eq!(
            sheet.cell(0, 0).unwrap().value,
            CellValue::Text("$B$3,$D$5".into())
        );
        assert_eq!(
            sheet.cell(2, 0).unwrap().value,
            CellValue::Text("$B$3,$D$5:2".into())
        );
    }

    #[test]
    fn vba_confirmed_sheet_delete_loads_a_standalone_before_delete_handler() {
        use ibis_doc_model::{
            CellValue, Command, Document, SheetCommand, sheet_calc::sheet_of_slide,
        };

        let mut document = Document::new(ibis_formats::blank(ibis_formats::Kind::Workbook));
        let retained = document.presentation().slides[0].id;
        let deleted = document.ids().new_slide_id();
        let shape = document.ids().new_shape_id();
        document
            .execute(vec![Command::Sheet(SheetCommand::AddSheet {
                index: 1,
                name: "ToRemove".into(),
                sheet: deleted,
                shape,
            })])
            .unwrap();
        let module = |name: &str, source: &str| super::Module {
            code_page: 1252,
            compiler_constants: Default::default(),
            name: name.into(),
            kind: super::ModuleKind::Document,
            source: source.into(),
            draft: None,
            read_only: false,
            design: None,
            form_objects: None,
        };
        let mut events = super::build_workbook_events(
            &[
                module(
                    "Sheet2",
                    r#"
Private Sub Worksheet_BeforeDelete()
    Worksheets(1).Range("A1").Value2 = Me.Name
End Sub
"#,
                ),
                module(
                    "ThisWorkbook",
                    r#"
Private Sub Workbook_SheetBeforeDelete(ByVal Sh As Object)
    If Worksheets(1).Range("A1").Value2 <> Sh.Name Then Err.Raise 5
    If Not Application.DisplayAlerts Then Err.Raise 5
    Worksheets(1).Range("B1").Value2 = Worksheets.Count
End Sub
"#,
                ),
            ],
            &[(deleted, "Sheet2".into())],
            Some(1),
            &[],
            Default::default(),
        )
        .unwrap();
        let baseline = document.undo_len();
        events
            .confirmed_sheet_delete(&mut document, deleted, None)
            .unwrap();
        assert_eq!(document.undo_len(), baseline + 1);
        assert!(document.presentation().slide(deleted).is_none());
        assert_eq!(events.runtime.selection().unwrap().worksheet, retained);
        let sheet = sheet_of_slide(document.presentation().slide(retained).unwrap()).unwrap();
        assert_eq!(
            sheet.cell(0, 0).unwrap().value,
            CellValue::Text("ToRemove".into())
        );
        assert_eq!(sheet.cell(0, 1).unwrap().value, CellValue::Number(2.0));
        assert!(document.undo());
        assert!(document.presentation().slide(deleted).is_some());
        let sheet = sheet_of_slide(document.presentation().slide(retained).unwrap()).unwrap();
        assert!(sheet.cell(0, 0).is_none());

        events.enabled = false;
        events
            .confirmed_sheet_delete(&mut document, deleted, None)
            .unwrap();
        let sheet = sheet_of_slide(document.presentation().slide(retained).unwrap()).unwrap();
        assert!(sheet.cell(0, 0).is_none());
        assert!(
            events
                .confirmed_sheet_delete(&mut document, retained, None)
                .is_err()
        );
        assert_eq!(document.undo_len(), baseline + 1);
    }

    #[test]
    fn vba_before_close_can_veto_an_inactive_tab_and_its_window() {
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
                let other = crate::shell::tab_document::TabDocument::new_for_kind(Kind::Workbook, window, cx).unwrap();
                let index = editor.push_tab(other);
                assert!(editor.switch_tab(index));
                let mut events = super::load_sheet_events(&[], &[], &[], Default::default()).unwrap();
                events.workbook = Some(super::WorkbookMacro::load(
                    "Private Sub Workbook_BeforeClose(Cancel As Boolean)\nCancel = True\nEnd Sub",
                ).unwrap());
                editor.wb_mut().panels.vba_events = Some(Box::new(events));
                assert!(editor.switch_tab(0));
                let active = editor.active_document_id();
                editor.close_tab(index, window, cx);
                assert_eq!(editor.tabs().len(), 2);
                editor.close_other_tabs(0, window, cx);
                assert_eq!(editor.tabs().len(), 2);
                assert!(!editor.window_should_close(window, cx));
                assert_eq!(editor.active_document_id(), active);
            }).unwrap();
        });
    }

    #[test]
    fn vba_workbook_before_close_preserves_cancel_and_sees_pending_workbook_edits() {
        use ibis_doc_model::{CellValue, Document, sheet_calc::sheet_of_slide};

        let mut document = Document::new(ibis_formats::blank(ibis_formats::Kind::Workbook));
        let worksheet = document.presentation().slides[0].id;
        let mut events = super::load_sheet_events(&[], &[], &[], Default::default()).unwrap();
        events.workbook = Some(
            super::WorkbookMacro::load(
                r#"
Private Sub Workbook_BeforeClose(Cancel As Boolean)
    Me.Worksheets(1).Range("A1").Value2 = Me.Saved
    Me.Worksheets(1).Range("B1").Value2 = Me.Saved
    Cancel = Not CBool(Me.Worksheets(1).Range("C1").Value2)
End Sub
"#,
            )
            .unwrap(),
        );
        assert!(!document.is_dirty());
        let mut cancel = false;
        events
            .workbook_callback(
                &mut document,
                worksheet,
                "Workbook_BeforeClose",
                None,
                Some(&mut cancel),
            )
            .unwrap();
        assert!(cancel);
        assert!(document.is_dirty());
        let sheet = sheet_of_slide(document.presentation().slide(worksheet).unwrap()).unwrap();
        assert_eq!(sheet.cell(0, 0).unwrap().value, CellValue::Bool(true));
        assert_eq!(sheet.cell(0, 1).unwrap().value, CellValue::Bool(false));
        assert_eq!(document.undo_len(), 1);

        events.enabled = false;
        cancel = false;
        events
            .workbook_callback(
                &mut document,
                worksheet,
                "Workbook_BeforeClose",
                None,
                Some(&mut cancel),
            )
            .unwrap();
        assert!(!cancel);
        assert_eq!(document.undo_len(), 1);
    }

    #[test]
    fn vba_workbook_close_discards_project_roots_without_running_class_terminate() {
        use ibis_doc_model::{CellValue, Document, sheet_calc::worksheet_by_id};

        let mut document = Document::new(ibis_formats::blank(ibis_formats::Kind::Workbook));
        let worksheet = document.presentation().slides[0].id;
        let resource = ibis_vba::parse_module(r#"
Private Sub Class_Terminate()
    Range("A1").Value2 = Range("A1").Value2 & "T"
End Sub
"#).unwrap();
        let book = ibis_vba::parse_module(r#"
Private kept As CloseResource
Private attempts As Long
Private Sub Workbook_BeforeClose(Cancel As Boolean)
    attempts = attempts + 1
    If attempts = 1 Then
        Set kept = New CloseResource
        Range("A1").Value2 = "B"
        Cancel = True
    Else
        Range("A1").Value2 = Range("A1").Value2 & "C"
    End If
End Sub
Private Sub Workbook_Deactivate()
    Range("A1").Value2 = Range("A1").Value2 & "D"
End Sub
"#).unwrap();
        let mut events = super::load_sheet_events(&[], &[], &[], Default::default()).unwrap();
        events.workbook = Some(super::WorkbookMacro::load_parsed_with_bindings(
            &book, &[("CloseResource", resource)], &[],
        ).unwrap());
        let mut cancel = false;
        events.workbook_callback(&mut document, worksheet, "Workbook_BeforeClose", None, Some(&mut cancel)).unwrap();
        assert!(cancel);
        let value = |document: &Document| {
            worksheet_by_id(document.presentation(), worksheet).unwrap().cell(0, 0).unwrap().value.clone()
        };
        assert_eq!(value(&document), CellValue::Text("B".into()));
        cancel = false;
        events.workbook_callback(&mut document, worksheet, "Workbook_BeforeClose", None, Some(&mut cancel)).unwrap();
        assert!(!cancel);
        events.close(&mut document, worksheet, None, true, None).unwrap();
        assert_eq!(value(&document), CellValue::Text("BCD".into()));
    }

    #[test]
    fn vba_workbook_save_events_pass_cancellation_ui_and_write_status() {
        use ibis_doc_model::{CellValue, Document, sheet_calc::sheet_of_slide};

        let mut document = Document::new(ibis_formats::blank(ibis_formats::Kind::Workbook));
        let worksheet = document.presentation().slides[0].id;
        let mut events = super::load_sheet_events(&[], &[], &[], Default::default()).unwrap();
        events.workbook = Some(
            super::WorkbookMacro::load(
                r#"
Private Sub Workbook_BeforeSave(ByVal SaveAsUI As Boolean, Cancel As Boolean)
    Me.Worksheets(1).Range("A1").Value2 = SaveAsUI
    Cancel = SaveAsUI
End Sub
Private Sub Workbook_AfterSave(ByVal Success As Boolean)
    Me.Worksheets(1).Range("B1").Value2 = Success
    Application.EnableEvents = Not Success
End Sub
"#,
            )
            .unwrap(),
        );
        let mut cancel = false;
        events
            .workbook_callback(
                &mut document,
                worksheet,
                "Workbook_BeforeSave",
                Some(true),
                Some(&mut cancel),
            )
            .unwrap();
        assert!(cancel);
        events
            .workbook_callback(
                &mut document,
                worksheet,
                "Workbook_BeforeSave",
                Some(false),
                Some(&mut cancel),
            )
            .unwrap();
        assert!(!cancel);
        events
            .workbook_callback(
                &mut document,
                worksheet,
                "Workbook_AfterSave",
                Some(false),
                None,
            )
            .unwrap();
        assert!(events.enabled);
        let sheet = sheet_of_slide(document.presentation().slide(worksheet).unwrap()).unwrap();
        assert_eq!(sheet.cell(0, 0).unwrap().value, CellValue::Bool(false));
        assert_eq!(sheet.cell(0, 1).unwrap().value, CellValue::Bool(false));

        events
            .workbook_callback(
                &mut document,
                worksheet,
                "Workbook_AfterSave",
                Some(true),
                None,
            )
            .unwrap();
        assert!(!events.enabled);
        events
            .workbook_callback(
                &mut document,
                worksheet,
                "Workbook_BeforeSave",
                Some(true),
                Some(&mut cancel),
            )
            .unwrap();
        assert!(!cancel);
        let sheet = sheet_of_slide(document.presentation().slide(worksheet).unwrap()).unwrap();
        assert_eq!(sheet.cell(0, 0).unwrap().value, CellValue::Bool(false));
        assert_eq!(sheet.cell(0, 1).unwrap().value, CellValue::Bool(true));
    }

    #[test]
    fn vba_new_sheet_event_amends_the_ui_sheet_insertion() {
        use ibis_doc_model::{
            CellValue, Command, Document, SheetCommand, sheet_calc::sheet_of_slide,
        };

        let mut document = Document::new(ibis_formats::blank(ibis_formats::Kind::Workbook));
        let mut events = super::load_sheet_events(&[], &[], &[], Default::default()).unwrap();
        events.workbook = Some(
            super::WorkbookMacro::load(
                r#"
Private Sub Workbook_NewSheet(ByVal Sh As Object)
    Sh.Range("A1").Value2 = Sh.Name & " created"
End Sub
"#,
            )
            .unwrap(),
        );
        let sheet = document.ids().new_slide_id();
        let shape = document.ids().new_shape_id();
        document
            .execute(vec![Command::Sheet(SheetCommand::AddSheet {
                index: 1,
                name: "Inserted".into(),
                sheet,
                shape,
            })])
            .unwrap();
        events.new_sheet(&mut document, sheet, true, None).unwrap();
        let new_sheet = sheet_of_slide(document.presentation().slide(sheet).unwrap()).unwrap();
        assert_eq!(
            new_sheet.cell(0, 0).unwrap().value,
            CellValue::Text("Inserted created".into())
        );
        assert_eq!(document.undo_len(), 1);
        assert!(document.undo());
        assert!(document.presentation().slide(sheet).is_none());
    }

    #[test]
    fn sheet_activation_dispatch_binds_me_and_sh_and_honors_event_disabling() {
        use ibis_doc_model::{CellValue, Document, sheet_calc::sheet_of_slide};
        let mut document = Document::new(ibis_formats::blank(ibis_formats::Kind::Workbook));
        let worksheet = document.presentation().slides[0].id;
        let module = super::Module {
            code_page: 1252,
            compiler_constants: Default::default(),
            name: "Sheet1".into(),
            kind: super::ModuleKind::Document,
            source: r#"
Private Sub Worksheet_Activate()
    Me.Range("A1") = "worksheet"
End Sub
Private Sub Worksheet_Deactivate()
    Me.Range("A3") = True
    Application.EnableEvents = False
End Sub
"#
            .into(),
            draft: None,
            read_only: false,
            design: None,
            form_objects: None,
        };
        let mut events =
            super::load_sheet_events(&[module], &[(worksheet, "Sheet1".into())], &[], Default::default()).unwrap();
        events.workbook = Some(
            super::WorkbookMacro::load(
                r#"
Private Sub Workbook_SheetActivate(ByVal Sh As Object)
    Sh.Range("A2") = Sh.Range("A1").Value2 & "-workbook"
End Sub
Private Sub Workbook_SheetDeactivate(ByVal Sh As Object)
    Sh.Range("A4") = True
End Sub
"#,
            )
            .unwrap(),
        );
        events.activation(&mut document, worksheet, true, None).unwrap();
        events.activation(&mut document, worksheet, false, None).unwrap();
        assert!(!events.enabled);
        let sheet = sheet_of_slide(document.presentation().slide(worksheet).unwrap()).unwrap();
        assert_eq!(
            sheet.cell(1, 0).unwrap().value,
            CellValue::Text("worksheet-workbook".into())
        );
        assert_eq!(sheet.cell(2, 0).unwrap().value, CellValue::Bool(true));
        assert!(sheet.cell(3, 0).is_none());
        assert_eq!(document.undo_len(), 3);
    }

    #[test]
    fn sheet_change_reenters_other_modules_before_the_next_statement() {
        use ibis_doc_model::{
            CellEdit, CellInput, CellValue, Command, Document, SheetCommand, SlideId,
            sheet_calc::sheet_of_slide,
        };
        let mut presentation = ibis_formats::blank(ibis_formats::Kind::Workbook);
        let first = presentation.slides[0].id;
        let second = SlideId(first.0 + 1);
        let mut another = presentation.slides[0].clone();
        another.id = second;
        another.name = Some("Other".into());
        presentation.slides.push(another);
        let mut document = Document::new(presentation);
        let sheet1 = super::WorkbookMacro::load(
            r#"
Private Sub Worksheet_Change(ByVal Target As Range)
    If Target.Address <> "$A$1" Then Exit Sub
    ThisWorkbook.Worksheets("Other").Range("A1:B1") = 10
    Application.EnableEvents = False
    Me.Range("B1") = ThisWorkbook.Worksheets("Other").Range("C1").Value2
    Application.EnableEvents = True
End Sub
"#,
        )
        .unwrap();
        let sheet2 = super::WorkbookMacro::load(
            r#"
Private Sub Worksheet_Change(ByVal Target As Range)
    If Target.Address <> "$A$1:$B$1" Then Exit Sub
    Application.EnableEvents = False
    Me.Range("C1") = Target.Count
    Me.Range("E1") = ActiveSheet Is Me
    Application.Cells(1, 6).Value2 = Application.Range("A1").Value2
    Application.EnableEvents = True
End Sub
"#,
        )
        .unwrap();
        let workbook = super::WorkbookMacro::load(
            r#"
Private Sub Workbook_SheetChange(ByVal Sh As Worksheet, ByVal Target As Range)
    Static calls As Long
    calls = calls + 1
    Application.EnableEvents = False
    If Target.Address = "$A$1:$B$1" Then
        Sh.Range("C1") = Sh.Range("C1").Value2 + 5
        Sh.Range("E2") = ActiveWorkbook.ActiveSheet Is Sh
        Range("G1").Value2 = Application.Rows(1).Parent Is ActiveSheet
    Else
        Sh.Range("D1") = calls
    End If
    Application.EnableEvents = True
End Sub
"#,
        )
        .unwrap();
        let mut events = super::WorkbookEvents {
            enabled: true,
            scheduler: None,
            grid_selection_before: None,
            runtime: super::WorkbookEventRuntime::default(),
            sheets: [(first, sheet1), (second, sheet2)].into(),
            workbook: Some(workbook),
        };
        let edit = vec![Command::Sheet(SheetCommand::SetCells {
            sheet: first,
            edits: vec![CellEdit {
                row: 0,
                column: 0,
                input: CellInput::Value(CellValue::Number(1.0)),
            }],
        })];
        let mut targets = super::sheet_change_targets(&edit);
        document.execute(edit).unwrap();
        events
            .change(&mut document, first, targets.remove(0).1)
            .unwrap();
        let cell = |document: &Document, sheet, col| {
            let sheet = sheet_of_slide(document.presentation().slide(sheet).unwrap()).unwrap();
            sheet.cell(0, col).map(|cell| cell.value.clone())
        };
        assert_eq!(cell(&document, first, 1), Some(CellValue::Number(7.)));
        assert_eq!(cell(&document, first, 3), Some(CellValue::Number(2.)));
        assert_eq!(cell(&document, second, 2), Some(CellValue::Number(7.)));
        assert_eq!(cell(&document, second, 4), Some(CellValue::Bool(false)));
        assert_eq!(cell(&document, first, 5), Some(CellValue::Number(1.)));
        assert_eq!(cell(&document, first, 6), Some(CellValue::Bool(true)));
        assert!(cell(&document, second, 5).is_none());
        let other = sheet_of_slide(document.presentation().slide(second).unwrap()).unwrap();
        assert_eq!(other.cell(1, 4).unwrap().value, CellValue::Bool(false));
        assert_eq!(document.undo_len(), 1);
        assert!(document.undo());
        assert!(cell(&document, first, 1).is_none());
        assert!(cell(&document, second, 2).is_none());
    }

    #[test]
    fn workbook_open_and_manual_macros_run_change_handlers_before_returning() {
        use ibis_doc_model::{CellValue, Document, sheet_calc::sheet_of_slide};
        let mut document = Document::new(ibis_formats::blank(ibis_formats::Kind::Workbook));
        let sheet = document.presentation().slides[0].id;
        let mut sheets = [(
            sheet,
            super::WorkbookMacro::load(
                r#"
Private Sub Worksheet_Change(ByVal Target As Range)
    If Target.Address <> "$A$1" Then Exit Sub
    Application.EnableEvents = False
    Me.Range("B1") = Target.Value2 + 1
    Application.EnableEvents = True
End Sub
"#,
            )
            .unwrap(),
        )]
        .into();
        let mut book = super::WorkbookMacro::load(
            r#"
Private Sub Workbook_Open()
    Me.Worksheets(1).Range("A1") = 6
    Debug.Print Me.Worksheets(1).Range("B1").Value2
End Sub
"#,
        )
        .unwrap();
        let mut manual = super::WorkbookMacro::load(
            r#"
Private saved As Range
Sub Main()
    Set saved = Range("B1")
    Range("A1") = saved.Value2 + 1
    Debug.Print saved.Value2
End Sub
Sub ReadSaved()
    Debug.Print saved.Value2
End Sub
"#,
        )
        .unwrap();
        let mut runtime = super::WorkbookEventRuntime::default();
        runtime.bind(&mut manual);
        let mut enabled = true;
        let opened = runtime
            .dispatch(
                &mut document,
                sheet,
                super::WorkbookExecution::Event {
                    procedures: ("", "Workbook_Open"),
                    target: Vec::new(),
                    amend: false,
                },
                &mut sheets,
                Some(&mut book),
                &mut enabled,
            )
            .unwrap();
        assert_eq!(opened.immediate_output, ["7"]);
        let ran = runtime
            .dispatch(
                &mut document,
                sheet,
                super::WorkbookExecution::Procedure {
                    runner: &mut manual,
                    procedure: "Main",
                    form: None,
                    arguments: &mut [],
                },
                &mut sheets,
                Some(&mut book),
                &mut enabled,
            )
            .unwrap();
        assert_eq!(ran.immediate_output, ["9"]);
        assert_eq!(
            manual
                .invoke(&mut document, sheet, "ReadSaved", &[])
                .unwrap()
                .immediate_output,
            ["9"]
        );
        let sheet = sheet_of_slide(document.presentation().slide(sheet).unwrap()).unwrap();
        assert_eq!(sheet.cell(0, 1).unwrap().value, CellValue::Number(9.));
    }

    #[test]
    fn vba_live_events_retain_immediate_output_in_project_order() {
        let mut doc = ibis_doc_model::Document::new(ibis_formats::blank(ibis_formats::Kind::Workbook));
        let sheet = doc.presentation().slides[0].id;
        let mut events = super::WorkbookEvents {
            enabled: true,
            scheduler: None,
            grid_selection_before: None,
            runtime: super::WorkbookEventRuntime::default(),
            sheets: [(sheet, super::WorkbookMacro::load(
                "Sub Worksheet_Calculate()\nDebug.Print \"sheet\"\nEnd Sub"
            ).unwrap())].into(),
            workbook: Some(super::WorkbookMacro::load(
                "Sub Workbook_SheetCalculate(ByVal Sh As Object)\nDebug.Print \"book\"\nEnd Sub"
            ).unwrap()),
        };
        events.calculation(&mut doc, sheet).unwrap();
        assert_eq!(events.runtime.event_output(), "sheet\nbook");
        events.enabled = false;
        events.calculation(&mut doc, sheet).unwrap();
        assert_eq!(events.runtime.event_output(), "sheet\nbook");
        assert!(super::WorkbookEventRuntime::default().event_output().is_empty());
    }

    #[test]
    fn vba_pivot_update_events_share_the_refreshed_report_across_routes() {
        use ibis_doc_model::{CellValue, sheet_calc::sheet_of_slide};

        let mut document = ibis_doc_model::Document::new(ibis_formats::blank(ibis_formats::Kind::Workbook));
        let worksheet = document.presentation().slides[0].id;
        crate::vba_host::run_workbook_macro(&mut document, worksheet, r#"
Sub Seed()
    Range("A1:B3").Value2 = Array("Category", "Amount")
    Range("A2:B2").Value2 = Array("North", 5)
    Range("A3:B3").Value2 = Array("South", 7)
    Dim cache As PivotCache, report As PivotTable
    Set cache = ThisWorkbook.PivotCaches.Create(xlDatabase, Range("A1:B3"))
    Set report = cache.CreatePivotTable(Range("E5"), "Revenue")
    report.PivotFields("Category").Orientation = xlRowField
    report.AddDataField report.PivotFields("Amount")
End Sub
"#, "Seed", &[]).unwrap();
        let project = r#"
Private sink As Listener
Public Sub Refresh()
    Set sink = New Listener
    sink.Subscribe
    Range("B2").Value2 = 15
    Dim report As PivotTable
    Set report = ActiveSheet.PivotTables("Revenue")
    Debug.Print report.RefreshTable
    Application.EnableEvents = False
    Range("B2").Value2 = 23
    Debug.Print report.RefreshTable
    Application.EnableEvents = True
End Sub
"#;
        let listener = ibis_vba::parse_module(r#"
Private WithEvents app As Excel.Application
Public Sub Subscribe()
    Set app = Application
End Sub
Private Sub app_SheetPivotTableUpdate(ByVal Sh As Object, ByVal Target As PivotTable)
    Debug.Print "app", Sh.Name, Target.Name
End Sub
"#).unwrap();
        let mut runtime = super::WorkbookEventRuntime::with_standard_modules(
            vec![("Module1", project, ibis_vba::parse_module(project).unwrap())],
            &[("Listener", listener)],
            &[],
        ).unwrap();
        let mut sheets = [(worksheet, super::WorkbookMacro::load(r#"
Private Sub Worksheet_PivotTableUpdate(ByVal Target As PivotTable)
    Debug.Print "sheet", Target.Name, Target.GetPivotData("Amount", "Category", "North").Value2
    Range("C1").Value2 = Target.GetPivotData("Amount", "Category", "North").Value2
End Sub
"#).unwrap())].into();
        let mut workbook = super::WorkbookMacro::load(r#"
Private Sub Workbook_SheetPivotTableUpdate(ByVal Sh As Object, ByVal Target As PivotTable)
    Debug.Print "book", Sh.Name, Target.Name
End Sub
"#).unwrap();
        let result = runtime.dispatch(
            &mut document,
            worksheet,
            super::WorkbookExecution::StandardEntry {
                module: "module1".into(),
                procedure: "Refresh".into(),
                arguments: Vec::new(),
                caller: None,
            },
            &mut sheets,
            Some(&mut workbook),
            &mut true,
        ).unwrap();
        let lines = &result.immediate_output;
        let pivot_events = lines.iter().filter(|line| line.contains('\t')).map(String::as_str).collect::<Vec<_>>();
        assert_eq!(pivot_events, ["sheet\tRevenue\t15", "book\tSheet1\tRevenue", "app\tSheet1\tRevenue"]);
        assert_eq!(lines.iter().filter(|line| *line == "True").count(), 2);

        let before = document.undo_len();
        crate::vba_host::run_workbook_macro(&mut document, worksheet,
            "Sub Edit()\nRange(\"D1\").Value2 = 7\nEnd Sub", "Edit", &[]).unwrap();
        let result = runtime.dispatch(
            &mut document,
            worksheet,
            super::WorkbookExecution::PivotUpdates(vec![(worksheet, "Revenue".into())]),
            &mut sheets,
            Some(&mut workbook),
            &mut true,
        ).unwrap();
        assert_eq!(result.immediate_output, ["sheet\tRevenue\t23", "book\tSheet1\tRevenue", "app\tSheet1\tRevenue"]);
        assert_eq!(document.undo_len(), before + 1);
        assert!(document.undo());
        let restored = sheet_of_slide(document.presentation().slide(worksheet).unwrap()).unwrap();
        assert_eq!(restored.cell(0, 2).unwrap().value, CellValue::Number(15.));
        assert!(restored.cell(0, 3).is_none());
    }

    #[test]
    fn vba_application_connection_points_survive_routed_workbook_edits() {
        let mut document = ibis_doc_model::Document::new(ibis_formats::blank(ibis_formats::Kind::Workbook));
        let worksheet = document.presentation().slides[0].id;
        let project = r#"
Private sink As Listener
Public Sub Hook()
    Set sink = New Listener
    sink.Subscribe
End Sub
Public Sub Unhook()
    Set sink = Nothing
End Sub
"#;
        let listener = ibis_vba::parse_module(r#"
Private WithEvents app As Excel.Application
Public Sub Subscribe()
    Set app = Application
End Sub
Private Sub app_SheetChange(ByVal Sh As Object, ByVal Target As Range)
    Debug.Print "application", Sh.Name, Target.Address
End Sub
Private Sub app_SheetSelectionChange(ByVal Sh As Object, ByVal Target As Range)
    Debug.Print "selection", Target.Address
End Sub
"#).unwrap();
        let mut events = super::WorkbookEvents {
            enabled: true,
            scheduler: None,
            grid_selection_before: None,
            runtime: super::WorkbookEventRuntime::with_standard_modules(
                vec![("Module1", project, ibis_vba::parse_module(project).unwrap())],
                &[("Listener", listener)],
                &[],
            ).unwrap(),
            sheets: Default::default(),
            workbook: None,
        };
        let invoke = |events: &mut super::WorkbookEvents, document: &mut ibis_doc_model::Document, procedure: &str| {
            events.runtime.dispatch(
                document,
                worksheet,
                super::WorkbookExecution::StandardEntry { module: "module1".into(), procedure: procedure.into(), arguments: Vec::new(), caller: None },
                &mut events.sheets,
                None,
                &mut events.enabled,
            ).unwrap()
        };
        invoke(&mut events, &mut document, "Hook");
        assert!(events.has_change_handler());
        let target = ibis_doc_model::CellRange { first_row: 1, last_row: 2, first_column: 2, last_column: 2 };
        events.change(&mut document, worksheet, vec![target]).unwrap();
        events.selection(&mut document, worksheet, &[], vec![target]).unwrap();
        assert_eq!(events.runtime.event_output(), "application	Sheet1	$C$2:$C$3
selection	$C$2:$C$3");
        events.enabled = false;
        assert!(!events.has_change_handler());
        events.change(&mut document, worksheet, vec![target]).unwrap();
        events.enabled = true;
        invoke(&mut events, &mut document, "Unhook");
        events.change(&mut document, worksheet, vec![target]).unwrap();
        assert_eq!(events.runtime.event_output().lines().count(), 2);
    }

    #[test]
    fn vba_application_before_events_share_cancel_with_workbook_and_other_sinks() {
        let mut document = ibis_doc_model::Document::new(ibis_formats::blank(ibis_formats::Kind::Workbook));
        let sheet = document.presentation().slides[0].id;
        let project = r#"
Private first As Listener
Private second As Listener
Public Sub Hook()
    Set first = New Listener
    first.Subscribe True
    Set second = New Listener
    second.Subscribe False
End Sub
"#;
        let listener = ibis_vba::parse_module(r#"
Private WithEvents App As Excel.Application
Private deny As Boolean
Public Sub Subscribe(ByVal veto As Boolean)
    deny = veto
    Set App = Application
End Sub
Private Sub App_WorkbookBeforeClose(ByVal Wb As Workbook, Cancel As Boolean)
    Debug.Print Wb.Name, Cancel
    Cancel = deny Or Cancel
End Sub
Private Sub App_WorkbookBeforeSave(ByVal Wb As Workbook, ByVal SaveAsUI As Boolean, Cancel As Boolean)
    Debug.Print "save", SaveAsUI, Cancel
    Cancel = deny Or Cancel
End Sub
Private Sub App_WorkbookBeforePrint(ByVal Wb As Workbook, Cancel As Boolean)
    Debug.Print "print", Wb Is ThisWorkbook, Cancel
    Cancel = deny Or Cancel
End Sub
Private Sub App_SheetBeforeRightClick(ByVal Sh As Object, ByVal Target As Range, Cancel As Boolean)
    Debug.Print Sh.Name, Target.Address, Cancel
    Cancel = deny Or Cancel
End Sub
"#).unwrap();
        let mut events = super::WorkbookEvents {
            enabled: true,
            scheduler: None,
            grid_selection_before: None,
            runtime: super::WorkbookEventRuntime::with_standard_modules(
                vec![("Module1", project, ibis_vba::parse_module(project).unwrap())],
                &[("Listener", listener)],
                &[],
            ).unwrap(),
            sheets: Default::default(),
            workbook: Some(super::WorkbookMacro::load(r#"
Private Sub Workbook_BeforeClose(Cancel As Boolean)
    Debug.Print "workbook"
    Cancel = True
End Sub
Private Sub Workbook_BeforePrint(Cancel As Boolean)
    Debug.Print "workbook-print", Cancel
    Me.Worksheets(1).Range("A1").Value2 = "ready"
End Sub
"#).unwrap()),
        };
        events.runtime.dispatch(
            &mut document, sheet,
            super::WorkbookExecution::StandardEntry { module: "module1".into(), procedure: "Hook".into(), arguments: Vec::new(), caller: None },
            &mut events.sheets,
            events.workbook.as_mut(),
            &mut events.enabled,
        ).unwrap();
        let mut cancel = false;
        events.workbook_callback(&mut document, sheet, "Workbook_BeforeClose", None, Some(&mut cancel)).unwrap();
        assert!(cancel);
        cancel = false;
        events.workbook_callback(&mut document, sheet, "Workbook_BeforeSave", Some(true), Some(&mut cancel)).unwrap();
        assert!(cancel);
        cancel = false;
        events.workbook_callback(&mut document, sheet, "Workbook_BeforePrint", None, Some(&mut cancel)).unwrap();
        assert!(cancel);
        let book_sheet = ibis_doc_model::sheet_calc::worksheet_by_id(document.presentation(), sheet).unwrap();
        assert_eq!(book_sheet.cell(0, 0).unwrap().text, "ready");
        assert!(events.before_click(&mut document, sheet, super::SheetClickEvent::Right, 2, 1, None).unwrap());

        let output = events.runtime.event_output();
        let mut lines = output.lines();
        assert_eq!(lines.next(), Some("workbook"));
        assert!(lines.next().unwrap().ends_with("\tTrue"));
        assert!(lines.next().unwrap().ends_with("\tTrue"));
        assert_eq!(lines.collect::<Vec<_>>(), [
            "save\tTrue\tFalse", "save\tTrue\tTrue",
            "workbook-print\tFalse", "print\tTrue\tFalse", "print\tTrue\tTrue",
            "Sheet1\t$B$3\tFalse", "Sheet1\t$B$3\tTrue",
        ]);
        events.enabled = false;
        cancel = false;
        events.workbook_callback(&mut document, sheet, "Workbook_BeforePrint", None, Some(&mut cancel)).unwrap();
        assert!(!cancel);
        assert!(!events.before_click(&mut document, sheet, super::SheetClickEvent::Right, 2, 1, None).unwrap());
    }

    #[test]
    fn vba_application_sheet_lifecycle_callbacks_do_not_require_workbook_handlers() {
        let mut document = ibis_doc_model::Document::new(ibis_formats::blank(ibis_formats::Kind::Workbook));
        let anchor = document.presentation().slides[0].id;
        let project = r#"
Private instance As Listener
Public Sub Hook()
    Set instance = New Listener
    instance.Subscribe
End Sub
"#;
        let listener = ibis_vba::parse_module(r#"
Private WithEvents App As Excel.Application
Public Sub Subscribe()
    Set App = Application
End Sub
Private Sub App_WorkbookNewSheet(ByVal Wb As Workbook, ByVal Sh As Object)
    Debug.Print "created", Wb.Name, Sh.Name
    Sh.Range("A1").Value2 = 12
End Sub
Private Sub App_SheetBeforeDelete(ByVal Sh As Object)
    Debug.Print "deleting", Sh.Name, Sh.Range("A1").Value2
    Application.DisplayAlerts = False
    On Error Resume Next
    Sh.Delete
    Debug.Print Err.Number
End Sub
"#).unwrap();
        let mut events = super::WorkbookEvents {
            enabled: true,
            scheduler: None,
            grid_selection_before: None,
            runtime: super::WorkbookEventRuntime::with_standard_modules(
                vec![("Module1", project, ibis_vba::parse_module(project).unwrap())],
                &[("Listener", listener)],
                &[],
            ).unwrap(),
            sheets: Default::default(),
            workbook: None,
        };
        events.runtime.dispatch(
            &mut document, anchor,
            super::WorkbookExecution::StandardEntry { module: "module1".into(), procedure: "Hook".into(), arguments: Vec::new(), caller: None },
            &mut events.sheets,
            None,
            &mut events.enabled,
        ).unwrap();
        assert!(events.has_application_events());
        let mut standalone = super::WorkbookMacro::load(
            "Sub InsertPage()\n Worksheets.Add(After:=Worksheets(1)).Name = \"Ledger\"\nEnd Sub",
        ).unwrap();
        standalone.invoke(&mut document, anchor, "InsertPage", &[]).unwrap();
        let ledger = document.presentation().slides[1].id;
        events.new_sheet(&mut document, ledger, true, None).unwrap();
        events.confirmed_sheet_delete(&mut document, ledger, None).unwrap();
        assert_eq!(
            events.runtime.event_output(), "created\tBook1\tLedger\ndeleting\tLedger\t12\n1004",
        );
        assert!(document.presentation().slide(ledger).is_none());
        assert!(document.undo());
        assert!(document.presentation().slide(ledger).is_some());
    }

    #[test]
    fn unbounded_sheet_reentry_discards_staged_handler_writes() {
        use ibis_doc_model::{
            CellEdit, CellInput, CellValue, Command, Document, SheetCommand,
            sheet_calc::sheet_of_slide,
        };
        let mut document = Document::new(ibis_formats::blank(ibis_formats::Kind::Workbook));
        let sheet = document.presentation().slides[0].id;
        let handler = super::WorkbookMacro::load(
            r#"
Private Sub Worksheet_Change(ByVal Target As Range)
    Range("B1") = 9
End Sub
"#,
        )
        .unwrap();
        let mut events = super::WorkbookEvents {
            enabled: true,
            scheduler: None,
            grid_selection_before: None,
            runtime: super::WorkbookEventRuntime::default(),
            sheets: [(sheet, handler)].into(),
            workbook: None,
        };
        let commands = vec![Command::Sheet(SheetCommand::SetCells {
            sheet,
            edits: vec![CellEdit {
                row: 0,
                column: 0,
                input: CellInput::Value(CellValue::Number(1.0)),
            }],
        })];
        let mut targets = super::sheet_change_targets(&commands);
        document.execute(commands).unwrap();
        let error = events
            .change(&mut document, sheet, targets.remove(0).1)
            .unwrap_err();
        assert!(error.contains("28"), "{error}");
        let sheet = sheet_of_slide(document.presentation().slide(sheet).unwrap()).unwrap();
        assert_eq!(sheet.cell(0, 0).unwrap().value, CellValue::Number(1.));
        assert!(sheet.cell(0, 1).is_none());
        assert_eq!(document.undo_len(), 1);
    }

    #[test]
    fn workbook_sheet_change_observes_the_sheet_handler_first() {
        use ibis_doc_model::{CellEdit, CellInput, CellValue, Command, Document, SheetCommand};
        let mut document = Document::new(ibis_formats::blank(ibis_formats::Kind::Workbook));
        let sheet = document.presentation().slides[0].id;
        let local = super::WorkbookMacro::load(
            r#"
Private Sub Worksheet_Change(ByVal Target As Range)
    If Target.Address <> "$A$1" Then Exit Sub
    Me.Range("D1") = Target.Address
End Sub
"#,
        )
        .unwrap();
        let workbook = super::WorkbookMacro::load(
            r#"
Private Sub Workbook_SheetChange(ByVal Sh As Worksheet, ByVal Target As Range)
    If Target.Address <> "$A$1" Then Exit Sub
    Sh.Range("E1") = Sh.Name & ":" & Sh.Range("D1").Value2
End Sub
"#,
        )
        .unwrap();
        let mut events = super::WorkbookEvents {
            enabled: true,
            scheduler: None,
            grid_selection_before: None,
            runtime: super::WorkbookEventRuntime::default(),
            sheets: [(sheet, local)].into(),
            workbook: Some(workbook),
        };
        let commands = vec![Command::Sheet(SheetCommand::SetCells {
            sheet,
            edits: vec![CellEdit {
                row: 0,
                column: 0,
                input: CellInput::Value(CellValue::Number(5.0)),
            }],
        })];
        let mut targets = super::sheet_change_targets(&commands);
        document.execute(commands).unwrap();
        events
            .change(&mut document, sheet, targets.remove(0).1)
            .unwrap();
        let slide = document.presentation().slide(sheet).unwrap();
        let expected = format!("{}:$A$1", slide.name.as_deref().unwrap());
        let sheet = ibis_doc_model::sheet_calc::sheet_of_slide(slide).unwrap();
        assert_eq!(sheet.cell(0, 4).unwrap().value, CellValue::Text(expected));
        assert_eq!(document.undo_len(), 1);
        assert!(document.undo());
    }

    #[test]
    fn vba_userform_font_aliases_update_the_caption_on_the_loaded_instance() {
        let project = super::writer::create_workbook_project(r#"
Sub Main()
    Dim aliasFont As Object
    Load UserForm1
    Set aliasFont = UserForm1.Label1.Font
    Debug.Print VarType(aliasFont.Size), TypeName(aliasFont), aliasFont.Name, aliasFont.Size
    With UserForm1.Label1.Font
        .Name = "Arial"
        .Size = 11.25
        .Bold = True
        .Italic = True
        .Underline = True
    End With
    Debug.Print aliasFont.Name, aliasFont.Size, aliasFont.Weight, aliasFont.Italic, aliasFont.Underline
    On Error Resume Next
    aliasFont.Size = -1
    Debug.Print Err.Number, aliasFont.Size
    Unload UserForm1
End Sub
"#, "ThisWorkbook", &[])
            .and_then(super::writer::append_blank_form)
            .and_then(|project| super::writer::edit_form_controls(
                project, "UserForm1", &super::form::ControlEdit::Append(super::form::NewControl::Label),
            ))
            .and_then(|project| super::writer::edit_form_controls(
                project,
                "UserForm1",
                &super::form::ControlEdit::Font {
                    target: super::form::ControlTarget::Root("Label1".into()),
                    family: "游ゴシック".into(),
                    height_twips: 205,
                },
            ))
            .unwrap();
        let modules = inspect_project(project).unwrap();
        let module = modules.iter().position(|module| module.kind == super::ModuleKind::Standard).unwrap();
        let mut runner = super::compile_workbook_module(&modules, module, &[]).unwrap();
        let mut document = ibis_doc_model::Document::new(ibis_formats::blank(ibis_formats::Kind::Workbook));
        let sheet = document.presentation().slides[0].id;
        let result = runner.invoke(&mut document, sheet, "Main", &[]).unwrap();
        assert_eq!(result.immediate_output, ["6\tStdFont\t游ゴシック\t10.25", "Arial\t11.25\t700\tTrue\tTrue", "380\t11.25"]);
    }

    #[test]
    fn vba_userform_text_and_list_fonts_preserve_morph_control_data() {
        use super::form::{ControlEdit, ControlTarget, NewControl};
        let mut project = super::writer::create_workbook_project(r#"
Sub Main()
    Load UserForm1
    With UserForm1
        .TextBox1.Text = "type here"
        .ListBox1.AddItem "row"
        .ComboBox1.AddItem "first"
        .ComboBox1.ListIndex = 0
        Debug.Print .TextBox1.Font.Name, .TextBox1.Font.Size, .TextBox1.Text
        Debug.Print .ListBox1.Font.Name, .ListBox1.Font.Size, .ListBox1.List(0)
        Debug.Print .ComboBox1.Font.Name, .ComboBox1.Font.Size, .ComboBox1.Text
        .TextBox1.Font.Italic = True
        Debug.Print .TextBox1.Font.Italic, .ListBox1.Font.Italic
    End With
End Sub
"#, "ThisWorkbook", &[]).and_then(super::writer::append_blank_form).unwrap();
        for change in [
            ControlEdit::Append(NewControl::TextBox),
            ControlEdit::Append(NewControl::ListBox),
            ControlEdit::Append(NewControl::ComboBox),
            ControlEdit::Font {
                target: ControlTarget::Root("TextBox1".into()), family: "Arial".into(), height_twips: 220,
            },
            ControlEdit::Font {
                target: ControlTarget::Root("ListBox1".into()), family: "Calibri".into(), height_twips: 235,
            },
            ControlEdit::Font {
                target: ControlTarget::Root("ComboBox1".into()), family: "Tahoma".into(), height_twips: 230,
            },
        ] {
            project = super::writer::edit_form_controls(project, "UserForm1", &change).unwrap();
        }
        let modules = inspect_project(project).unwrap();
        let index = modules.iter().position(|module| module.kind == super::ModuleKind::Standard).unwrap();
        let mut runner = super::compile_workbook_module(&modules, index, &[]).unwrap();
        let mut document = ibis_doc_model::Document::new(ibis_formats::blank(ibis_formats::Kind::Workbook));
        let sheet = document.presentation().slides[0].id;
        let result = runner.invoke(&mut document, sheet, "Main", &[]).unwrap();
        assert_eq!(result.immediate_output, [
            "Arial\t11\ttype here", "Calibri\t11.75\trow", "Tahoma\t11.5\tfirst", "True\tFalse",
        ]);
    }

    #[test]
    fn vba_userform_tabs_keep_fonts_and_page_order_after_save() {
        use super::form::{ControlEdit, ControlTarget, NewControl};
        let source = r#"
Sub Main()
    Dim strip As MSForms.TabStrip, book As MSForms.MultiPage
    Load UserForm1
    Set strip = UserForm1.TabStrip1
    Set book = UserForm1.MultiPage1
    Debug.Print strip.Font.Name, strip.Font.Size, strip.Tabs(1).Caption
    Debug.Print book.Font.Name, book.Font.Size, book.Pages(0).Name, book.Pages(1).Name
    book.Font.Size = 15
    Debug.Print book.Font.Size, strip.Font.Size
End Sub
"#;
        let mut project = super::writer::create_workbook_project(source, "ThisWorkbook", &[])
            .and_then(super::writer::append_blank_form)
            .unwrap();
        for change in [
            ControlEdit::Append(NewControl::TabStrip),
            ControlEdit::Append(NewControl::MultiPage),
            ControlEdit::Font {
                target: ControlTarget::Root("TabStrip1".into()),
                family: "Arial".into(),
                height_twips: 220,
            },
            ControlEdit::Font {
                target: ControlTarget::Root("MultiPage1".into()),
                family: "游ゴシック".into(),
                height_twips: 235,
            },
        ] {
            project = super::writer::edit_form_controls(project, "UserForm1", &change).unwrap();
        }
        let modules = inspect_project(project).unwrap();
        let index = modules.iter().position(|module| module.kind == super::ModuleKind::Standard).unwrap();
        let mut runner = super::compile_workbook_module(&modules, index, &[]).unwrap();
        let mut document = ibis_doc_model::Document::new(ibis_formats::blank(ibis_formats::Kind::Workbook));
        let sheet = document.presentation().slides[0].id;
        let result = runner.invoke(&mut document, sheet, "Main", &[]).unwrap();
        assert_eq!(result.immediate_output, [
            "Arial\t11\tTab2",
            "游ゴシック\t11.75\tPage1\tPage2",
            "15\t11",
        ]);
    }

    #[test]
    fn vba_userform_choice_control_fonts_preserve_values_and_caption() {
        use super::form::{ControlEdit, ControlTarget, NewControl};
        let mut project = super::writer::create_workbook_project(r#"
Sub Main()
    Load UserForm1
    With UserForm1
        Debug.Print .CheckBox1.Caption, .CheckBox1.Font.Name, .CheckBox1.Font.Size
        Debug.Print .OptionButton1.Caption, .OptionButton1.Font.Name, .OptionButton1.Font.Size
        .CheckBox1.Value = True
        .OptionButton1.Value = True
        .CheckBox1.Font.Bold = True
        Debug.Print .CheckBox1.Value, .OptionButton1.Value, .OptionButton1.Font.Bold
    End With
End Sub
"#, "ThisWorkbook", &[]).and_then(super::writer::append_blank_form).unwrap();
        for change in [
            ControlEdit::Append(NewControl::CheckBox),
            ControlEdit::Append(NewControl::OptionButton),
            ControlEdit::Font {
                target: ControlTarget::Root("CheckBox1".into()), family: "Arial".into(), height_twips: 220,
            },
            ControlEdit::Font {
                target: ControlTarget::Root("OptionButton1".into()), family: "Calibri".into(), height_twips: 235,
            },
        ] {
            project = super::writer::edit_form_controls(project, "UserForm1", &change).unwrap();
        }
        let modules = inspect_project(project).unwrap();
        let index = modules.iter().position(|module| module.kind == super::ModuleKind::Standard).unwrap();
        let mut runner = super::compile_workbook_module(&modules, index, &[]).unwrap();
        let mut document = ibis_doc_model::Document::new(ibis_formats::blank(ibis_formats::Kind::Workbook));
        let sheet = document.presentation().slides[0].id;
        let result = runner.invoke(&mut document, sheet, "Main", &[]).unwrap();
        assert_eq!(result.immediate_output, [
            "CheckBox1\tArial\t11", "OptionButton1\tCalibri\t11.75", "True\tTrue\tFalse",
        ]);
    }

    #[test]
    fn vba_userform_and_frame_fonts_follow_their_own_form_instance() {
        let project = super::writer::create_workbook_project(r#"
Sub Main()
    Dim first As New UserForm1, second As New UserForm1, held As Object
    Set held = first.Font
    Debug.Print held.Name, VarType(held.Size), TypeName(held)
    first.Font.Size = 12.5
    first.Frame1.Font.Name = "Arial"
    Debug.Print held.Size, first.Frame1.Font.Name, second.Font.Size, second.Frame1.Font.Name
    Debug.Print first.Font Is held, first.Frame1.Font Is held, first.Font Is second.Font
End Sub
"#, "ThisWorkbook", &[]).and_then(super::writer::append_blank_form)
            .and_then(|project| super::writer::edit_form_controls(
                project,
                "UserForm1",
                &super::form::ControlEdit::Append(super::form::NewControl::Frame),
            )).unwrap();
        let modules = inspect_project(project).unwrap();
        let module = modules.iter().position(|module| module.kind == super::ModuleKind::Standard).unwrap();
        let mut runner = super::compile_workbook_module(&modules, module, &[]).unwrap();
        let mut document = ibis_doc_model::Document::new(ibis_formats::blank(ibis_formats::Kind::Workbook));
        let sheet = document.presentation().slides[0].id;
        let result = runner.invoke(&mut document, sheet, "Main", &[]).unwrap();
        assert_eq!(result.immediate_output, [
            "MS Sans Serif\t6\tStdFont", "12.5\tArial\t8\tMS Sans Serif", "True\tFalse\tFalse",
        ]);
    }

    #[test]
    fn vba_userform_designer_saves_form_and_frame_fonts_without_moving_controls() {
        use super::form::{ControlEdit, ControlTarget, NewControl};

        let source = r#"
Sub Main()
    Load UserForm1
    With UserForm1
        Debug.Print .Caption, .Font.Name, .Font.Size
        Debug.Print .Frame1.Caption, .Frame1.Font.Name, .Frame1.Font.Size
        Debug.Print .Frame1.Controls("Label1").Caption
    End With
End Sub
"#;
        let mut project = super::writer::create_workbook_project(source, "ThisWorkbook", &[])
            .and_then(super::writer::append_blank_form)
            .unwrap();
        for change in [
            ControlEdit::Append(NewControl::Frame),
            ControlEdit::AppendInFrame { frame: "Frame1".into(), control: NewControl::Label },
            ControlEdit::FormFont { family: "游ゴシック".into(), height_twips: 240 },
            ControlEdit::Font {
                target: ControlTarget::Root("Frame1".into()),
                family: "Arial".into(),
                height_twips: 225,
            },
        ] {
            project = super::writer::edit_form_controls(project, "UserForm1", &change).unwrap();
        }
        let modules = inspect_project(project).unwrap();
        let index = modules.iter().position(|module| module.kind == super::ModuleKind::Standard).unwrap();
        let mut runner = super::compile_workbook_module(&modules, index, &[]).unwrap();
        let mut document = ibis_doc_model::Document::new(ibis_formats::blank(ibis_formats::Kind::Workbook));
        let sheet = document.presentation().slides[0].id;
        let result = runner.invoke(&mut document, sheet, "Main", &[]).unwrap();
        assert_eq!(result.immediate_output, ["UserForm1\t游ゴシック\t12", "Frame1\tArial\t11.25", "Label1"]);
    }

    #[test]
    fn vba_userform_designer_persists_child_fonts_in_their_container_streams() {
        use super::form::{ControlEdit, ControlTarget, NewControl};

        let mut project = super::writer::create_workbook_project("Sub Main()\nEnd Sub", "ThisWorkbook", &[])
            .and_then(super::writer::append_blank_form)
            .unwrap();
        for change in [
            ControlEdit::Append(NewControl::Label),
            ControlEdit::Append(NewControl::Frame),
            ControlEdit::AppendInFrame { frame: "Frame1".into(), control: NewControl::CommandButton },
        ] {
            project = super::writer::edit_form_controls(project, "UserForm1", &change).unwrap();
        }
        let original = inspect_project(project.clone()).unwrap();
        let before = original.iter().find(|component| component.name == "UserForm1").unwrap();
        let edited = super::writer::edit_form_controls(project, "UserForm1", &ControlEdit::Font {
            target: ControlTarget::Nested {
                container: "Frame1".into(),
                page_id: None,
                child: "CommandButton1".into(),
            },
            family: "Arial".into(),
            height_twips: 230,
        }).unwrap();
        let modules = inspect_project(edited).unwrap();
        let after = modules.iter().find(|component| component.name == "UserForm1").unwrap();
        assert_eq!(before.form_objects, after.form_objects);
        let design = after.design.as_ref().unwrap().as_ref().unwrap();
        let frame = design.sites.iter().position(|site| site.name == "Frame1").unwrap();
        let child = &design.nested_geometries(frame, None)[0];
        assert_eq!(child.name, "CommandButton1");
        let font = child.font.as_ref().unwrap();
        assert_eq!((font.family.as_str(), font.size), ("Arial", 115_000));
    }

    #[test]
    fn vba_userform_show_modal_comes_from_the_saved_vbframe() {
        let program = r#"
Public Sub Main()
    Dim form As UserForm1
    Set form = New UserForm1
    Debug.Print form.ShowModal
    form.Show
    Debug.Print form.Visible
    On Error Resume Next
    form.Show Modal:=vbModal
    Debug.Print Err.Number
    Err.Clear
    form.ShowModal = True
    Debug.Print Err.Number, form.ShowModal
    Unload form
End Sub
"#;
        let original = super::writer::create_workbook_project(program, "ThisWorkbook", &[])
            .and_then(super::writer::append_blank_form).unwrap();
        let modeless = super::writer::set_form_show_modal(original.clone(), "UserForm1", false).unwrap();
        let form_stream = |bytes: &[u8], stream: &str| {
            let mut compound = cfb::CompoundFile::open(std::io::Cursor::new(bytes)).unwrap();
            super::read_stream(&mut compound, std::path::Path::new(stream), super::MAX_DIRECTORY_BYTES).unwrap()
        };
        for stream in ["/UserForm1/f", "/UserForm1/o", "/VBA/UserForm1", "/VBA/dir", "/PROJECT"] {
            assert_eq!(form_stream(&original, stream), form_stream(&modeless, stream), "{stream}");
        }
        let modules = inspect_project(modeless.clone()).unwrap();
        let standard = modules.iter().position(|module| module.kind == super::ModuleKind::Standard).unwrap();
        let mut runner = super::compile_workbook_module(&modules, standard, &[]).unwrap();
        runner.allow_modeless_forms(true);
        let mut document = ibis_doc_model::Document::new(ibis_formats::blank(ibis_formats::Kind::Workbook));
        let sheet = document.presentation().slides[0].id;
        let result = runner.invoke(&mut document, sheet, "Main", &[]).unwrap();
        assert_eq!(result.immediate_output, ["False", "True", "400", "383\tFalse"]);
        assert!(runner.modeless_forms().is_empty());

        let modal = super::writer::set_form_show_modal(modeless, "UserForm1", true).unwrap();
        let modules = inspect_project(modal).unwrap();
        let form = modules.iter().find(|module| module.kind == super::ModuleKind::Form).unwrap();
        assert!(!form.design.as_ref().unwrap().as_ref().unwrap().modeless_by_default);
        let standard = modules.iter().position(|module| module.kind == super::ModuleKind::Standard).unwrap();
        let mut runner = super::compile_workbook_module(&modules, standard, &[]).unwrap();
        runner.allow_modeless_forms(true);
        let error = runner.invoke(&mut document, sheet, "Main", &[]).unwrap_err();
        assert!(error.to_string().contains("compatible form window"));
    }

    #[test]
    fn vba_modeless_form_callbacks_update_the_same_macro_instance_after_show_returns() {
        use super::live_form::{ControlAction, ModalFormAction, PointerArguments};
        use ibis_doc_model::{CellEdit, CellInput, CellValue, Command, Document, SheetCommand, sheet_calc::worksheet_by_id};

        let program = r#"
Private form As UserForm1
Public Sub Main()
    Set form = New UserForm1
    form.Show vbModeless
    Range("A1").Value2 = form.Visible
    form.Scroll ActionY:=fmScrollActionEnd
    Range("F1").Value2 = form.ScrollTop
    form.ProbeStale
    form.ScrollTop = 30
    Range("F2").Value2 = form.ScrollTop
End Sub
"#;
        let bytes = super::writer::create_workbook_project(program, "ThisWorkbook", &[])
            .and_then(super::writer::append_blank_form).unwrap();
        let mut modules = inspect_project(bytes).unwrap();
        let item = modules.iter_mut().find(|module| module.kind == super::ModuleKind::Form).unwrap();
        let design = item.design.take().unwrap().unwrap();
        let (bytes, objects) = design.append_control(&[], super::form::NewControl::CommandButton).unwrap();
        let (bytes, objects) = super::form::FormDesign::read(bytes).unwrap()
            .append_control(&objects, super::form::NewControl::CheckBox).unwrap();
        item.design = Some(super::form::FormDesign::read(bytes));
        item.form_objects = Some(objects);
        item.draft = Some(r#"
Private clicks As Long
Private previous As MSForms.ReturnSingle
Private Sub UserForm_Initialize()
    CheckBox1.ControlSource = "D1"
    ScrollBars = fmScrollBarsVertical
    Me.ScrollHeight = Me.Height + 36
    Scroll ActionY:=fmScrollActionBegin
End Sub
Private Sub UserForm_Scroll(ByVal ActionX As MSForms.fmScrollAction, ByVal ActionY As MSForms.fmScrollAction, ByVal RequestDx As Single, ByVal RequestDy As Single, ByVal ActualDx As MSForms.ReturnSingle, ByVal ActualDy As MSForms.ReturnSingle)
    Dim row As Long
    Select Case ActionY
        Case fmScrollActionEnd: row = 1
        Case fmScrollActionPropertyChange: row = 2
        Case Else: row = 3
    End Select
    Cells(row, 8).Value2 = ActionY
    Cells(row, 9).Value2 = RequestDy
    Cells(row, 10).Value2 = ActualDy.Value
    ActualDx.Value = 0
    ActualDy.Value = ActualDy.Value / 2
    Set previous = ActualDy
End Sub
Public Sub ProbeStale()
    On Error Resume Next
    Range("K1").Value2 = previous.Value
    Range("L1").Value2 = Err.Number
End Sub
Private Sub CheckBox1_Change()
    Range("E1").Value2 = CheckBox1.Value
End Sub
Private Sub CommandButton1_Click()
    clicks = clicks + 1
    ThisWorkbook.Worksheets(1).Range("B1").Value2 = clicks
    Range("G1").Value2 = Me.ScrollTop
End Sub
Private Sub CommandButton1_MouseDown(Button As Integer, Shift As Integer, X As Single, Y As Single)
    ThisWorkbook.Worksheets(1).Range("C1").Value2 = Button * 1000 + Shift * 100 + X * 10 + Y
End Sub
Private Sub UserForm_QueryClose(Cancel As Integer, CloseMode As Integer)
    If clicks < 2 Then Cancel = 1
End Sub
"#.into());
        let index = modules.iter().position(|module| module.kind == super::ModuleKind::Standard).unwrap();
        let mut runner = super::compile_workbook_module(&modules, index, &[]).unwrap();
        let mut runtime = super::WorkbookEventRuntime::for_runner(&runner);
        runner.allow_modeless_forms(true);
        let mut document = Document::new(ibis_formats::blank(ibis_formats::Kind::Workbook));
        let worksheet = document.presentation().slides[0].id;
        runner.invoke(&mut document, worksheet, "Main", &[]).unwrap();
        let forms = runner.modeless_forms();
        assert_eq!(forms.len(), 1);
        let instance = forms[0].0;
        assert!(forms[0].1.visibility.pointer_procedures.contains("commandbutton1_mousedown"));
        let run = |action, runtime: &mut super::WorkbookEventRuntime, runner: &mut super::WorkbookMacro, document: &mut Document| {
            runtime.dispatch(document, worksheet,
                super::WorkbookExecution::ProjectFormAction { runner, instance, action },
                &mut Default::default(), None, &mut true).unwrap()
        };
        document.execute(vec![Command::Sheet(SheetCommand::SetCells {
            sheet: worksheet,
            edits: vec![CellEdit {
                row: 0,
                column: 3,
                input: CellInput::Value(CellValue::Bool(true)),
            }],
        })]).unwrap();
        let bound_changes = |document: &Document| forms[0].1.control_source_changes(document.presentation());
        assert_eq!(bound_changes(&document), [(1, "1".into())]);
        assert!(document.undo());
        assert!(bound_changes(&document).is_empty());
        assert!(document.redo());
        assert_eq!(bound_changes(&document), [(1, "1".into())]);
        run(ModalFormAction::PositionViewport { parent: None, axis: 1, fraction: 0.25 },
            &mut runtime, &mut runner, &mut document);
        run(ModalFormAction::Control(1, ControlAction::Click), &mut runtime, &mut runner, &mut document);
        run(ModalFormAction::Pointer {
            procedure: "CommandButton1_MouseDown".into(),
            arguments: PointerArguments { tab: None, button: 1, shift: 2, x: 3., y: 4. },
            moving: false,
        }, &mut runtime, &mut runner, &mut document);
        run(ModalFormAction::Control(0, ControlAction::Click), &mut runtime, &mut runner, &mut document);
        run(ModalFormAction::Close, &mut runtime, &mut runner, &mut document);
        assert_eq!(runner.modeless_forms().len(), 1);
        run(ModalFormAction::Control(0, ControlAction::Click), &mut runtime, &mut runner, &mut document);
        run(ModalFormAction::Close, &mut runtime, &mut runner, &mut document);
        assert!(runner.modeless_forms().is_empty());
        let sheet = worksheet_by_id(document.presentation(), worksheet).unwrap();
        assert_eq!(sheet.cell(0, 0).unwrap().value, CellValue::Bool(true));
        assert_eq!(sheet.cell(0, 1).unwrap().value, CellValue::Number(2.0));
        assert_eq!(sheet.cell(0, 2).unwrap().value, CellValue::Number(1234.0));
        assert_eq!(sheet.cell(0, 3).unwrap().value, CellValue::Bool(false));
        assert_eq!(sheet.cell(0, 4).unwrap().value, CellValue::Bool(false));
        assert_eq!(sheet.cell(0, 5).unwrap().value, CellValue::Number(18.));
        assert_eq!(sheet.cell(0, 6).unwrap().value, CellValue::Number(16.5));
        assert_eq!(sheet.cell(0, 7).unwrap().value, CellValue::Number(6.));
        assert_eq!(sheet.cell(0, 8).unwrap().value, CellValue::Number(36.));
        assert_eq!(sheet.cell(0, 9).unwrap().value, CellValue::Number(36.));
        assert_eq!(sheet.cell(0, 11).unwrap().value, CellValue::Number(91.));
        assert_eq!(sheet.cell(1, 5).unwrap().value, CellValue::Number(24.));
        assert_eq!(sheet.cell(1, 7).unwrap().value, CellValue::Number(8.));
        assert_eq!(sheet.cell(2, 7).unwrap().value, CellValue::Number(7.));
    }

    #[test]
    fn vba_project_forms_bind_designer_controls_to_each_loaded_instance() {
        use ibis_doc_model::{CellValue, Document, sheet_calc::sheet_of_slide};

        let source = r#"
Option Explicit
Private First As UserForm1
Private Second As UserForm1
Private Stale As Object
Public Sub Start()
    Set First = New UserForm1
    Set Second = UserForms.Add("UserForm1")
    Set Stale = First.TextBox1
    Stale.Value = "changed"
    Range("A1") = First.Caption
    Range("A2") = Second.Caption
    Range("A3") = TypeName(Stale)
    Range("A4") = First.Controls.Count
    Range("A5") = UserForms.Count
End Sub
Public Sub CloseFirst()
    Unload First
    On Error Resume Next
    Range("B1") = Stale.Value
    Range("B2") = Err.Number
    Range("B3") = Second.TextBox1.Value
    Range("B4") = UserForms.Count
End Sub
"#;
        let project = super::writer::create_workbook_project(source, "ThisWorkbook", &[])
            .and_then(super::writer::append_blank_form).unwrap();
        let mut modules = inspect_project(project).unwrap();
        let form = modules.iter_mut().find(|module| module.kind == super::ModuleKind::Form).unwrap();
        let design = form.design.take().unwrap().unwrap();
        let (design, objects) = design.append_control(&[], super::form::NewControl::TextBox).unwrap();
        form.design = Some(super::form::FormDesign::read(design));
        form.form_objects = Some(objects);
        form.draft = Some(r#"
Option Explicit
Private Sub UserForm_Initialize()
    TextBox1.Value = "initial"
End Sub
Private Sub TextBox1_Change()
    Caption = TextBox1.Value
End Sub
"#.into());
        let entry = modules.iter().position(|module| module.kind == super::ModuleKind::Standard).unwrap();
        let mut runner = super::compile_workbook_module(&modules, entry, &[]).unwrap();
        let mut document = Document::new(ibis_formats::blank(ibis_formats::Kind::Workbook));
        let worksheet = document.presentation().slides[0].id;

        runner.invoke(&mut document, worksheet, "Start", &[]).unwrap();
        runner.invoke(&mut document, worksheet, "CloseFirst", &[]).unwrap();

        let sheet = sheet_of_slide(document.presentation().slide(worksheet).unwrap()).unwrap();
        let value = |row, column| &sheet.cell(row, column).unwrap().value;
        assert_eq!(value(0, 0), &CellValue::Text("changed".into()));
        assert_eq!(value(1, 0), &CellValue::Text("initial".into()));
        assert_eq!(value(2, 0), &CellValue::Text("TextBox".into()));
        assert_eq!(value(3, 0), &CellValue::Number(1.));
        assert_eq!(value(4, 0), &CellValue::Number(2.));
        assert_eq!(value(1, 1), &CellValue::Number(91.));
        assert_eq!(value(2, 1), &CellValue::Text("initial".into()));
        assert_eq!(value(3, 1), &CellValue::Number(1.));
    }

    #[test]
    fn form_handlers_share_controls_and_query_close_can_cancel_unload() {
        use crate::vba_host::{ControlKind, RuntimeControl, RuntimeForm};
        use ibis_doc_model::CellValue;
        let mut runtime = super::WorkbookMacro::load(
            r#"
Option Explicit
Private clicks As Long
Private Sub UserForm_Initialize()
    Me.Caption = "Example"
    Me.Width = 175.5
    Entry.Tag = Me.Name
    Entry.ControlTipText = "Enter a value"
    Entry.Left = -2.5
    Entry.Top = 3.25
    Entry.Width = "60.5"
    Entry.Value = "initial"
    Submit.Default = True
    ClearForm.Cancel = True
    ClearForm.Default = True
    Submit.Cancel = True
    If Submit.Default Or ClearForm.Cancel Then Err.Raise 5
    If Not Submit.Cancel Or Not ClearForm.Default Then Err.Raise 5
    Range("A3") = StatusLabel.Caption
    Range("A4") = Entry.Tag & ":" & Entry.ControlTipText
    Range("A5") = Me.Width + Entry.Left + Entry.Top + Entry.Width
    On Error Resume Next
    Entry.Height = -1
    Range("A6") = Err.Number
    Err.Clear
End Sub
Private Sub Entry_Change()
    StatusLabel.Caption = Entry.Text
End Sub
Private Sub Submit_Click()
    clicks = clicks + 1
    Range("A1") = Entry.Value
    Unload Me
End Sub
Private Sub UserForm_QueryClose(Cancel As Integer, CloseMode As Integer)
    If clicks = 0 Then Cancel = 1
End Sub
Private Sub UserForm_Terminate()
    Range("A2") = Me.Caption
End Sub
"#,
        )
        .unwrap();
        let control = |name: &str, kind| RuntimeControl {
            state: crate::vba_host::FormControlState::DesignTime,
            editing: Default::default(),
            tab_index: -1,
            tab_stop: false,
            parent: None,
            name: name.into(),
            kind,
            caption: String::new(),
            value: String::new(),
            triple_state: false,
            group: String::new(),
            tag: String::new(),
            tooltip: String::new(),
            list: None,
            picture: None,
            tabs: None,
            width: 50.,
            height: 18.,
            left: 0.,
            top: 0.,
            visible: true,
            enabled: true,
        };
        let mut form = RuntimeForm {
            font: None,
            tag: String::new(),
            name: "Form1".into(),
            caption: "Original".into(),
            width: 160.,
            height: 120.,
            controls: vec![
                control("Entry", ControlKind::TextBox),
                control("StatusLabel", ControlKind::Label),
                control("Submit", ControlKind::Button(Default::default())),
                control("ClearForm", ControlKind::Button(Default::default())),
            ],
            close_requested: false,
            visibility: Default::default(),
            abrupt_end: false,
            return_integer: None,
            focus: Default::default(),
        };
        let mut document =
            ibis_doc_model::Document::new(ibis_formats::blank(ibis_formats::Kind::Workbook));
        let sheet = document.presentation().slides[0].id;
        runtime
            .invoke_form(
                &mut document,
                sheet,
                "UserForm_Initialize",
                &mut form,
                &mut true,
            )
            .unwrap();
        assert_eq!(form.controls[0].value, "initial");
        assert_eq!(form.width, 175.5);
        assert_eq!((form.controls[0].left, form.controls[0].top), (-2.5, 3.25));
        assert_eq!(
            (form.controls[0].width, form.controls[0].height),
            (60.5, 18.)
        );
        assert_eq!(form.controls[1].caption, "initial");
        assert!(
            runtime
                .invoke_form_query_close(&mut document, sheet, 0, &mut form, &mut true)
                .unwrap()
        );
        form.controls[0].value = "入力".into();
        runtime
            .invoke_form(&mut document, sheet, "Entry_Change", &mut form, &mut true)
            .unwrap();
        assert_eq!(form.controls[1].caption, "入力");
        runtime
            .invoke_form(&mut document, sheet, "Submit_Click", &mut form, &mut true)
            .unwrap();
        assert!(form.close_requested);
        assert!(
            !runtime
                .invoke_form_query_close(&mut document, sheet, 1, &mut form, &mut true)
                .unwrap()
        );
        runtime
            .invoke_form(
                &mut document,
                sheet,
                "UserForm_Terminate",
                &mut form,
                &mut true,
            )
            .unwrap();
        let sheet = ibis_doc_model::sheet_calc::sheet_of_slide(
            document.presentation().slide(sheet).unwrap(),
        )
        .unwrap();
        assert_eq!(
            sheet.cell(3, 0).unwrap().value,
            CellValue::Text("Form1:Enter a value".into())
        );
        assert_eq!(sheet.cell(4, 0).unwrap().value, CellValue::Number(236.75));
        assert_eq!(sheet.cell(5, 0).unwrap().value, CellValue::Number(380.));
        assert_eq!(
            sheet.cell(0, 0).unwrap().value,
            ibis_doc_model::CellValue::Text("入力".into())
        );
        assert_eq!(
            sheet.cell(1, 0).unwrap().value,
            ibis_doc_model::CellValue::Text("Example".into())
        );
        assert_eq!(
            sheet.cell(2, 0).unwrap().value,
            ibis_doc_model::CellValue::Text("initial".into())
        );
    }

    #[test]
    fn bounds_compressed_input_before_decoding() {
        let data = compressed_literals(b"abc");
        assert!(validate_compressed(&data, 3).is_ok());
        assert!(validate_compressed(&data, 2).is_err());
        assert!(validate_compressed(&data[..data.len() - 1], 3).is_err());
        assert!(validate_compressed(&[1, 2, 0xb0, 1, 0, 0], 4096).is_err());
    }

    #[test]
    #[ignore = "requires IBIS_VBA_FORM_FIXTURE pointing to an unlocked XLSM with a UserForm"]
    fn edits_userform_design_and_preserves_the_rest_of_its_streams() {
        let path = std::env::var_os("IBIS_VBA_FORM_FIXTURE").unwrap();
        let workbook = ibis_formats::open(std::fs::read(path).unwrap()).unwrap();
        let original = workbook
            .source
            .workbook_vba_project(MAX_PROJECT_BYTES)
            .unwrap()
            .unwrap();
        let project = super::open_directory(&original).unwrap();
        let mut modules = inspect_project(original.clone()).unwrap();
        let form = modules
            .iter_mut()
            .find(|module| module.kind == super::ModuleKind::Form)
            .unwrap();
        let design = form.design.take().unwrap().unwrap();
        let binary = project
            .modules
            .iter()
            .find(|module| module.name == form.name)
            .unwrap();
        let storage = std::path::Path::new("/").join(&binary.stream_name);
        let mut before = cfb::CompoundFile::open(Cursor::new(original)).unwrap();
        let objects_before =
            super::read_stream(&mut before, storage.join("o"), MAX_PROJECT_BYTES).unwrap();
        let form_before = design.bytes.clone();
        let mut design = design;
        let control = design
            .sites
            .iter()
            .enumerate()
            .find(|(index, _)| design.position(*index).is_some())
            .unwrap()
            .0;
        let (left, top) = design.position(control).unwrap();
        design.move_site(control, left + 12., top + 5.).unwrap();
        let related_changed_bytes = form_before
            .iter()
            .zip(&design.bytes)
            .filter(|(a, b)| a != b)
            .count();
        assert!((1..=8).contains(&related_changed_bytes));
        let (width, height) = design.displayed_size().unwrap();
        let moved = design.bytes.clone();
        assert!(design.resize(f64::NAN, height).is_err());
        assert!(design.resize(width, 0.).is_err());
        assert_eq!(design.bytes, moved);
        design.resize(width + 24., height + 16.).unwrap();
        let size_changes = moved
            .iter()
            .zip(&design.bytes)
            .filter(|(a, b)| a != b)
            .count();
        assert_eq!(design.bytes.len(), moved.len());
        assert!((1..=8).contains(&size_changes));
        design.rename_caption("ibisOffice Form Check").unwrap();

        let dir = tempfile::tempdir().unwrap();
        let saved_path = std::env::var_os("IBIS_VBA_FORM_OUTPUT")
            .map(std::path::PathBuf::from)
            .unwrap_or_else(|| dir.path().join("FormMove.xlsm"));
        super::save_project_copy(
            &workbook.source,
            &workbook.presentation,
            &[],
            &[(form.name.clone(), design.bytes)],
            &saved_path,
            super::ProjectCopyEdit::Existing,
        )
        .unwrap();
        let saved = ibis_formats::open(std::fs::read(saved_path).unwrap()).unwrap();
        let bytes = saved
            .source
            .workbook_vba_project(MAX_PROJECT_BYTES)
            .unwrap()
            .unwrap();
        let modules = inspect_project(bytes.clone()).unwrap();
        let edited = modules
            .iter()
            .find(|module| module.name == form.name)
            .unwrap();
        assert_eq!(edited.source, form.source);
        let design = edited.design.as_ref().unwrap().as_ref().unwrap();
        assert_eq!(design.caption(), Some("ibisOffice Form Check"));
        let (actual_left, actual_top) = design.position(control).unwrap();
        assert!((actual_left - left - 12.).abs() < 0.03);
        assert!((actual_top - top - 5.).abs() < 0.03);
        let (actual_width, actual_height) = design.displayed_size().unwrap();
        assert!((actual_width - width - 24.).abs() < 0.03);
        assert!((actual_height - height - 16.).abs() < 0.03);
        let mut after = cfb::CompoundFile::open(Cursor::new(bytes)).unwrap();
        let frame_path = storage.join("\u{3}VBFrame");
        let before_frame = super::read_stream(&mut before, &frame_path, MAX_PROJECT_BYTES).unwrap();
        let after_frame = super::read_stream(&mut after, &frame_path, MAX_PROJECT_BYTES).unwrap();
        let encoding = codepage::to_encoding(project.information.code_page).unwrap();
        let decode = |bytes: &[u8]| encoding.decode_without_bom_handling(bytes).0.into_owned();
        let before_text = decode(&before_frame);
        let after_text = decode(&after_frame);
        assert!(after_text.contains("\"ibisOffice Form Check\""));
        let geometry = |text: &str, property: &str| -> f64 {
            text.lines()
                .filter_map(|line| line.split_once('='))
                .find_map(|(key, value)| {
                    (key.trim() == property)
                        .then(|| value.trim().parse().unwrap())
                })
                .unwrap()
        };
        for (key, points) in [("ClientHeight", actual_height), ("ClientWidth", actual_width)] {
            assert_eq!(geometry(&after_text, key), (points * 20.).round());
        }
        let untouched = |text: &str| -> String {
            text.split_inclusive('\n')
                .filter(|line| {
                    !line.split_once('=').is_some_and(|(key, _)| {
                        matches!(key.trim(), "Caption" | "ClientHeight" | "ClientWidth")
                    })
                })
                .collect()
        };
        assert_eq!(untouched(&before_text), untouched(&after_text));
        assert_eq!(
            super::read_stream(&mut after, storage.join("o"), MAX_PROJECT_BYTES).unwrap(),
            objects_before
        );
    }

    #[test]
    #[ignore = "requires an Excel-authored workbook without a Scripting reference"]
    fn adds_and_removes_registered_references_in_xlsm_copies() {
        use super::{
            ProjectCopyEdit,
            references::{Edit, inspect},
        };
        let path = std::env::var_os("IBIS_VBA_INSPECT_FIXTURE").unwrap();
        let workbook = ibis_formats::open(std::fs::read(path).unwrap()).unwrap();
        let project = |opened: &ibis_formats::Source| {
            opened
                .workbook_vba_project(MAX_PROJECT_BYTES)
                .unwrap()
                .unwrap()
        };
        let original_project = project(&workbook.source);
        let original = inspect(&original_project).unwrap();
        let folder = tempfile::tempdir().unwrap();
        let added = std::env::var_os("IBIS_VBA_REFERENCE_PROBE")
            .map(std::path::PathBuf::from)
            .unwrap_or_else(|| folder.path().join("ReferencesAdded.xlsm"));
        let libid = r"*\G{420B2830-E718-11CF-893D-00A0C9054228}#1.0#0#C:\Windows\System32\scrrun.dll#Microsoft Scripting Runtime";
        let change = || Edit::AddRegistered {
            name: "Scripting".into(),
            libid: libid.into(),
        };
        super::save_project_copy(
            &workbook.source,
            &workbook.presentation,
            &[],
            &[],
            &added,
            ProjectCopyEdit::Reference(change()),
        )
        .unwrap();
        let reopened = ibis_formats::open(std::fs::read(&added).unwrap()).unwrap();
        let new_project = project(&reopened.source);
        let entries = inspect(&new_project).unwrap();
        assert_eq!(&entries[..original.len()], &original);
        assert_eq!(entries[original.len()], format!("Scripting: {libid}"));
        assert_eq!(entries.len(), original.len() + 1);
        let bindings = super::references::automation_classes(&new_project);
        let typed_source = r#"
Sub Probe()
    Dim d As Scripting.Dictionary
    Set d = New Scripting.Dictionary
End Sub
"#;
        assert!(super::WorkbookMacro::load_with_bindings(typed_source, &[], &bindings).is_ok());
        assert!(super::WorkbookMacro::load(typed_source).is_err());
        let aliased = super::writer::edit_references(original_project.clone(), &Edit::AddRegistered {
            name: "ScriptTools".into(),
            libid: libid.into(),
        }).unwrap();
        let bindings = super::references::automation_classes(&aliased);
        let qualified = typed_source.replace("Scripting.Dictionary", "ScriptTools.Dictionary");
        assert!(super::WorkbookMacro::load_with_bindings(&qualified, &[], &bindings).is_ok());
        assert!(super::WorkbookMacro::load_with_bindings(typed_source, &[], &bindings).is_err());
        let mut classes: Vec<_> = bindings.iter().map(|class| (class.name.as_str(), class.program_id.as_str())).collect();
        classes.sort_unstable();
        assert_eq!(classes, [
            ("Dictionary", "Scripting.Dictionary"),
            ("File", ""),
            ("FileSystemObject", "Scripting.FileSystemObject"),
            ("Files", ""),
            ("Folder", ""),
            ("Folders", ""),
            ("ScriptTools.Dictionary", "Scripting.Dictionary"),
            ("ScriptTools.File", ""),
            ("ScriptTools.FileSystemObject", "Scripting.FileSystemObject"),
            ("ScriptTools.Files", ""),
            ("ScriptTools.Folder", ""),
            ("ScriptTools.Folders", ""),
            ("ScriptTools.TextStream", ""),
            ("TextStream", ""),
        ]);
        let mut runner = super::WorkbookMacro::load_with_bindings(r#"
Sub Probe()
    Dim fs As ScriptTools.FileSystemObject, stream As ScriptTools.TextStream, localFile As ScriptTools.File
    Dim folder As ScriptTools.Folder, entries As ScriptTools.Files
    Set fs = New ScriptTools.FileSystemObject
    Set folder = fs.GetFolder(FolderSpec:=ThisWorkbook.Path)
    Set entries = folder.Files
    Set localFile = entries.Item(Key:="table.csv")
    Set stream = localFile.OpenAsTextStream()
    Debug.Print fs.GetBaseName(localFile.Name), TypeName(localFile), stream.ReadAll
    stream.Close
End Sub
"#, &[], &bindings).unwrap();
        let mut document = ibis_doc_model::Document::new(reopened.presentation.clone());
        document.set_file(Some(folder.path().join("ReferenceProbe.xlsm").to_str().unwrap().into()));
        std::fs::write(folder.path().join("table.csv"), "sample").unwrap();
        let sheet = document.presentation().slides[0].id;
        assert_eq!(runner.invoke(&mut document, sheet, "Probe", &[]).unwrap().immediate_output, ["table\tFile\tsample"]);

        assert!(super::writer::edit_references(new_project.clone(), &change()).is_err());
        let builtin = entries
            .iter()
            .position(|entry| entry.contains("{000204EF-0000-0000-C000-000000000046}"))
            .unwrap();
        assert!(super::writer::edit_references(new_project, &Edit::Remove(builtin)).is_err());
        let removed = folder.path().join("ReferencesRemoved.xlsm");
        super::save_project_copy(
            &reopened.source,
            &reopened.presentation,
            &[],
            &[],
            &removed,
            ProjectCopyEdit::Reference(Edit::Remove(original.len())),
        )
        .unwrap();
        let removed = ibis_formats::open(std::fs::read(removed).unwrap()).unwrap();
        let after = project(&removed.source);
        assert_eq!(inspect(&after).unwrap(), original);
        let modules = |bytes| {
            inspect_project(bytes)
                .unwrap()
                .into_iter()
                .map(|module| (module.name, module.source))
                .collect::<Vec<_>>()
        };
        assert_eq!(modules(after), modules(original_project));
    }

    #[test]
    fn vba_designer_text_alignment_round_trips_in_a_macro_enabled_workbook() {
        use super::form::{ControlEdit, ControlTarget, NewControl};
        use crate::vba_host::FormTextAlign;

        let workbook = ibis_formats::open(
            ibis_formats::blank_file(ibis_formats::Kind::Workbook).unwrap(),
        ).unwrap();
        let bytes = workbook.source.save_with_new_workbook_vba_project(
            &workbook.presentation,
            |book, sheets| {
                super::writer::create_workbook_project("Sub Main()\nEnd Sub", book, sheets)
                    .and_then(super::writer::append_blank_form)
                    .map_err(ibis_formats::Error::new)
            },
        ).unwrap();
        let workbook = ibis_formats::open(bytes).unwrap();
        let original = workbook.source.workbook_vba_project(MAX_PROJECT_BYTES).unwrap().unwrap();
        let original = super::writer::edit_form_controls(
            original, "UserForm1", &ControlEdit::Append(NewControl::Label),
        ).unwrap();
        let edited = super::writer::edit_form_controls(
            original.clone(),
            "UserForm1",
            &ControlEdit::TextAlignment {
                target: ControlTarget::Root("Label1".into()),
                alignment: FormTextAlign::Right,
            },
        ).unwrap();
        let bytes = workbook.source.save_with_workbook_vba_project(
            &workbook.presentation, edited, Default::default(),
        ).unwrap();
        let reopened = ibis_formats::open(bytes).unwrap();
        let saved = reopened.source.workbook_vba_project(MAX_PROJECT_BYTES).unwrap().unwrap();
        let modules = inspect_project(saved.clone()).unwrap();
        let form = modules.iter().find(|m| m.name == "UserForm1").unwrap();
        let design = form.design.as_ref().unwrap().as_ref().unwrap();
        let objects = form.form_objects.as_deref().unwrap();
        assert_eq!(design.control_text_alignment(objects, 0), Some(FormTextAlign::Right));
        assert_eq!(design.instantiate("UserForm1", objects).unwrap().controls[0].editing.text_align, FormTextAlign::Right);

        let mut before = cfb::CompoundFile::open(std::io::Cursor::new(original)).unwrap();
        let mut after = cfb::CompoundFile::open(std::io::Cursor::new(saved)).unwrap();
        let before_paths: Vec<_> = before.walk().filter(|entry| entry.is_stream())
            .map(|entry| entry.path().to_owned()).collect();
        assert_eq!(before_paths.len(), after.walk().filter(|entry| entry.is_stream()).count());
        for path in before_paths {
            let previous = super::read_stream(&mut before, &path, MAX_PROJECT_BYTES).unwrap();
            let actual = super::read_stream(&mut after, &path, MAX_PROJECT_BYTES).unwrap();
            let changed = ["/UserForm1/f", "/UserForm1/o"].iter()
                .any(|expected| path == std::path::Path::new(expected));
            assert_eq!(previous != actual, changed, "{}", path.display());
        }
    }

    #[test]
    fn vba_designer_column_headings_round_trip_in_xlsm() {
        use super::form::{ControlEdit, ControlTarget, NewControl};

        let workbook = ibis_formats::open(
            ibis_formats::blank_file(ibis_formats::Kind::Workbook).unwrap(),
        ).unwrap();
        let bytes = workbook.source.save_with_new_workbook_vba_project(
            &workbook.presentation,
            |book, sheets| {
                super::writer::create_workbook_project("Sub Main()\nEnd Sub", book, sheets)
                    .and_then(super::writer::append_blank_form)
                    .map_err(ibis_formats::Error::new)
            },
        ).unwrap();
        let workbook = ibis_formats::open(bytes).unwrap();
        let project = workbook.source.workbook_vba_project(MAX_PROJECT_BYTES).unwrap().unwrap();
        let project = super::writer::edit_form_controls(
            project, "UserForm1", &ControlEdit::Append(NewControl::ListBox),
        ).unwrap();
        let project = super::writer::edit_form_controls(
            project, "UserForm1", &ControlEdit::Append(NewControl::ComboBox),
        ).unwrap();
        let edited = super::writer::edit_form_controls(
            project, "UserForm1",
            &ControlEdit::ColumnHeads { target: ControlTarget::Root("ListBox1".into()), enabled: true },
        ).unwrap();
        let bytes = workbook.source.save_with_workbook_vba_project(
            &workbook.presentation, edited, Default::default(),
        ).unwrap();
        let reopened = ibis_formats::open(bytes).unwrap();
        let saved = reopened.source.workbook_vba_project(MAX_PROJECT_BYTES).unwrap().unwrap();
        let modules = inspect_project(saved).unwrap();
        let form = modules.iter().find(|m| m.name == "UserForm1").unwrap();
        let design = form.design.as_ref().unwrap().as_ref().unwrap();
        let objects = form.form_objects.as_deref().unwrap();
        assert_eq!(design.control_column_heads(objects, 0), Some(true));
        assert_eq!(design.control_column_heads(objects, 1), Some(false));
        assert!(modules.iter().any(|module| module.source.contains("Sub Main()")));
    }

    #[test]
    fn vba_saves_form_frame_and_page_cycle_without_rewriting_other_streams() {
        use super::form::{ControlEdit, CycleTarget, NewControl};

        let workbook =
            ibis_formats::open(ibis_formats::blank_file(ibis_formats::Kind::Workbook).unwrap())
                .unwrap();
        let source = workbook
            .source
            .save_with_new_workbook_vba_project(&workbook.presentation, |book, sheets| {
                super::writer::create_workbook_project("Sub Main()\nEnd Sub", book, sheets)
                    .and_then(super::writer::append_blank_form)
                    .map_err(ibis_formats::Error::new)
            })
            .unwrap();
        let workbook = ibis_formats::open(source).unwrap();
        let project = workbook.source.workbook_vba_project(MAX_PROJECT_BYTES).unwrap().unwrap();
        let edit = |project, edit: &ControlEdit| {
            super::writer::edit_form_controls(project, "UserForm1", edit).unwrap()
        };
        let project = edit(project, &ControlEdit::Append(NewControl::Frame));
        let project = edit(project, &ControlEdit::Append(NewControl::MultiPage));
        let modules = inspect_project(project.clone()).unwrap();
        let form = modules.iter().find(|module| module.name == "UserForm1").unwrap();
        let design = form.design.as_ref().unwrap().as_ref().unwrap();
        let [frame, multi_page] = &design.sites[..] else { panic!("Expected Frame and MultiPage") };
        let (page_id, _) = design.editable_pages(1)[0];
        let targets = [
            CycleTarget::UserForm,
            CycleTarget::Frame(frame.name.clone()),
            CycleTarget::Page { multi_page: multi_page.name.clone(), page_id },
        ];
        let frame_id = design.edit_cycle(&targets[1], false).unwrap().container_id.unwrap();
        let multi_page_id = design.edit_cycle(&targets[2], false).unwrap().container_id.unwrap();
        let paths = [
            std::path::PathBuf::from("/UserForm1/f"),
            std::path::PathBuf::from(format!("/UserForm1/i{frame_id:02}/f")),
            std::path::PathBuf::from(format!("/UserForm1/i{multi_page_id:02}/i{page_id:02}/f")),
        ];
        let mut edited = project.clone();
        for target in &targets {
            assert_eq!(design.cycle_within(target), Some(false));
            edited = edit(edited, &ControlEdit::Cycle { target: target.clone(), within: true });
        }
        let saved = workbook
            .source
            .save_with_workbook_vba_project(&workbook.presentation, edited, Default::default())
            .unwrap();
        let saved = ibis_formats::open(saved).unwrap();
        let saved = saved.source.workbook_vba_project(MAX_PROJECT_BYTES).unwrap().unwrap();
        let actual = inspect_project(saved.clone()).unwrap();
        let form = actual.iter().find(|module| module.name == "UserForm1").unwrap();
        let design = form.design.as_ref().unwrap().as_ref().unwrap();
        for target in &targets {
            assert_eq!(design.cycle_within(target), Some(true));
        }
        let mut before = cfb::CompoundFile::open(std::io::Cursor::new(project)).unwrap();
        let mut after = cfb::CompoundFile::open(std::io::Cursor::new(saved)).unwrap();
        let names: Vec<_> = before.walk().filter(|entry| entry.is_stream())
            .map(|entry| entry.path().to_owned()).collect();
        assert_eq!(names.len(), after.walk().filter(|entry| entry.is_stream()).count());
        for path in names {
            let previous = super::read_stream(&mut before, &path, MAX_PROJECT_BYTES).unwrap();
            let changed = super::read_stream(&mut after, &path, MAX_PROJECT_BYTES).unwrap();
            assert_eq!(previous != changed, paths.contains(&path), "{}", path.display());
        }
    }

    #[test]
    fn appends_standard_controls_and_reopens_the_xlsm_copy() {
        use super::form::NewControl::{
            CheckBox, ComboBox, CommandButton, Frame, Image, Label, ListBox, MultiPage,
            OptionButton, ScrollBar, SpinButton, TabStrip, TextBox, ToggleButton,
        };
        use crate::vba_host::ControlKind;

        let workbook =
            ibis_formats::open(ibis_formats::blank_file(ibis_formats::Kind::Workbook).unwrap())
                .unwrap();
        let source = workbook
            .source
            .save_with_new_workbook_vba_project(&workbook.presentation, |book, sheets| {
                super::writer::create_workbook_project("Sub Main()\nEnd Sub", book, sheets)
                    .and_then(super::writer::append_blank_form)
                    .map_err(ibis_formats::Error::new)
            })
            .unwrap();
        let directory = tempfile::tempdir().unwrap();
        let mut workbook = ibis_formats::open(source).unwrap();
        let mut previous_objects = Vec::new();
        let controls = [
            (CommandButton, "CommandButton1"),
            (TextBox, "TextBox1"),
            (Label, "Label1"),
            (CommandButton, "CommandButton2"),
            (Label, "Label2"),
            (TextBox, "TextBox2"),
            (CheckBox, "CheckBox1"),
            (OptionButton, "OptionButton1"),
            (ToggleButton, "ToggleButton1"),
            (ComboBox, "ComboBox1"),
            (ListBox, "ListBox1"),
            (SpinButton, "SpinButton1"),
            (ScrollBar, "ScrollBar1"),
            (Frame, "Frame1"),
            (MultiPage, "MultiPage1"),
            (Image, "Image1"),
            (TabStrip, "TabStrip1"),
            (CommandButton, "CommandButton3"),
        ];
        for (index, &(kind, _)) in controls.iter().enumerate() {
            let target = directory.path().join(format!("Controls{index}.xlsm"));
            super::save_project_copy(
                &workbook.source,
                &workbook.presentation,
                &[],
                &[],
                &target,
                super::ProjectCopyEdit::EditFormControls(
                    "UserForm1".into(),
                    super::form::ControlEdit::Append(kind),
                ),
            )
            .unwrap();
            workbook = ibis_formats::open(std::fs::read(target).unwrap()).unwrap();
            let bytes = workbook
                .source
                .workbook_vba_project(MAX_PROJECT_BYTES)
                .unwrap()
                .unwrap();
            let modules = inspect_project(bytes).unwrap();
            let module = modules
                .iter()
                .find(|module| module.name == "UserForm1")
                .unwrap();
            let objects = module.form_objects.as_deref().unwrap();
            assert!(objects.starts_with(&previous_objects));
            if matches!(kind, Frame | MultiPage) {
                assert_eq!(objects, previous_objects);
            }
            let design = module.design.as_ref().unwrap().as_ref().unwrap();
            let runtime = design.instantiate(&module.name, objects).unwrap();
            let controls_on_form: Vec<_> = runtime
                .controls
                .iter()
                .enumerate()
                .filter(|(_, control)| control.parent.is_none())
                .collect();
            assert_eq!(controls_on_form.len(), index + 1);
            for (position, (control, &(kind, name))) in
                controls_on_form.iter().zip(&controls).enumerate()
            {
                let &(runtime_index, control) = control;
                assert_eq!(control.name, name);
                let size = match kind {
                    ListBox => (72., 54.),
                    SpinButton => (18., 36.),
                    ScrollBar => (18., 72.),
                    Frame => (4233. * 72. / 2540., 72.),
                    Image => (72., 72.),
                    TabStrip => (144., 90.),
                    MultiPage => (144., 108.),
                    _ => (72., 18.),
                };
                assert_eq!((control.width, control.height), size);
                assert_eq!(control.tab_index, position as i16);
                assert!(control.enabled && control.visible);
                match kind {
                    CommandButton => {
                        assert_eq!(control.caption, name);
                        assert!(matches!(control.kind, ControlKind::Button(_)));
                        assert!(control.tab_stop);
                    }
                    Label => {
                        assert_eq!(control.caption, name);
                        assert!(matches!(control.kind, ControlKind::Label));
                        assert!(!control.tab_stop);
                    }
                    TextBox => {
                        assert!(matches!(control.kind, ControlKind::TextBox));
                        assert!(control.caption.is_empty() && control.value.is_empty());
                        assert!(control.tab_stop && !control.editing.locked);
                        assert_eq!(control.editing.max_length, 0);
                    }
                    CheckBox | OptionButton | ToggleButton => {
                        let expected = match kind {
                            CheckBox => ControlKind::CheckBox,
                            OptionButton => ControlKind::OptionButton,
                            ToggleButton => ControlKind::ToggleButton,
                            _ => unreachable!(),
                        };
                        assert!(control.kind == expected);
                        assert_eq!(
                            (control.caption.as_str(), control.value.as_str()),
                            (name, "0")
                        );
                        assert!(control.tab_stop && !control.triple_state);
                        assert!(control.group.is_empty());
                    }
                    ComboBox | ListBox => {
                        let expected = if matches!(kind, ComboBox) {
                            ControlKind::ComboBox { editable: true }
                        } else {
                            ControlKind::ListBox
                        };
                        assert!(control.kind == expected);
                        assert!(control.caption.is_empty() && control.value.is_empty());
                        assert!(control.tab_stop);
                        let list = control.list.as_ref().unwrap();
                        assert!(list.items.is_empty() && list.selected.is_none());
                    }
                    SpinButton | ScrollBar => {
                        let ControlKind::Numeric(settings) = control.kind else {
                            panic!("Expected a numeric UserForm control");
                        };
                        let scrollbar = matches!(kind, ScrollBar);
                        assert_eq!(settings.bounds(), 0..=if scrollbar { 32_767 } else { 100 });
                        assert_eq!(settings.large_change, scrollbar.then_some(1));
                        assert_eq!(
                            (settings.small_change, settings.orientation, settings.delay),
                            (1, -1, 50)
                        );
                        assert_eq!(control.value, "0");
                        assert!(control.caption.is_empty() && control.tab_stop);
                    }
                    Frame => {
                        assert!(matches!(control.kind, ControlKind::Frame));
                        assert_eq!(control.caption, name);
                        assert!(control.value.is_empty() && control.tab_stop);
                        assert_eq!(design.control_text(objects, position).unwrap(), name);
                        assert_eq!(design.control_size(objects, position).unwrap(), size);
                    }
                    Image => {
                        assert!(matches!(control.kind, ControlKind::Image));
                        let picture = control.picture.as_ref().unwrap();
                        assert!(picture.raster.is_none());
                        assert_eq!(picture.pixel_size, (0, 0));
                        assert!(!control.tab_stop && control.caption.is_empty());
                        assert_eq!(design.control_size(objects, position).unwrap(), size);
                    }
                    TabStrip => {
                        assert!(matches!(control.kind, ControlKind::TabStrip));
                        assert!(control.caption.is_empty() && control.tab_stop);
                        let tabs = control.tabs.as_ref().unwrap();
                        assert_eq!(tabs.selected, 0);
                        assert_eq!(tabs.items.len(), 2);
                        for (tab, name) in tabs.items.iter().zip(["Tab1", "Tab2"]) {
                            assert_eq!((tab.name.as_str(), tab.caption.as_str()), (name, name));
                            assert!(tab.visible && tab.enabled);
                        }
                        assert_eq!(design.control_size(objects, position).unwrap(), size);
                    }
                    MultiPage => {
                        assert!(matches!(control.kind, ControlKind::MultiPage));
                        assert!(control.tab_stop);
                        let tabs = control.tabs.as_ref().unwrap();
                        assert_eq!(tabs.selected, 0);
                        assert_eq!(tabs.items.len(), 2);
                        for (tab, name) in tabs.items.iter().zip(["Page1", "Page2"]) {
                            assert_eq!((tab.name.as_str(), tab.caption.as_str()), (name, name));
                            let page = &runtime.controls[tab.page.unwrap()];
                            assert_eq!(page.name, name);
                            assert_eq!(page.parent, Some(runtime_index));
                        }
                    }
                }
            }
            previous_objects = objects.to_vec();
        }
    }

    #[test]
    fn removes_a_userform_control_in_a_copy_and_discards_stale_code_cache() {
        use super::form::{ControlEdit, NewControl};
        use std::io::Write;

        let workbook =
            ibis_formats::open(ibis_formats::blank_file(ibis_formats::Kind::Workbook).unwrap())
                .unwrap();
        let source = workbook
            .source
            .save_with_new_workbook_vba_project(&workbook.presentation, |book, sheets| {
                let create = || -> Result<Vec<u8>, String> {
                    let project = super::writer::create_workbook_project(
                        "Sub Main()\nEnd Sub",
                        book,
                        sheets,
                    )?;
                    let project = super::writer::append_blank_form(project)?;
                    let project = super::writer::edit_form_controls(
                        project,
                        "UserForm1",
                        &ControlEdit::Append(NewControl::CommandButton),
                    )?;
                    let project = super::writer::edit_form_controls(
                        project,
                        "UserForm1",
                        &ControlEdit::Append(NewControl::Label),
                    )?;
                    let mut container = cfb::CompoundFile::open(Cursor::new(project))
                        .map_err(|error| error.to_string())?;
                    container
                        .create_stream("/VBA/__SRP_0")
                        .and_then(|mut stream| stream.write_all(b"stale cache"))
                        .map_err(|error| error.to_string())?;
                    container.flush().map_err(|error| error.to_string())?;
                    Ok(container.into_inner().into_inner())
                };
                create().map_err(ibis_formats::Error::new)
            })
            .unwrap();
        let workbook = ibis_formats::open(source).unwrap();
        let before = workbook
            .source
            .workbook_vba_project(MAX_PROJECT_BYTES)
            .unwrap()
            .unwrap();
        let original = inspect_project(before.clone()).unwrap();
        let directory = tempfile::tempdir().unwrap();
        let target = directory.path().join("RemovedControl.xlsm");
        let edit = |name: &str| {
            super::save_project_copy(
                &workbook.source,
                &workbook.presentation,
                &[],
                &[],
                &target,
                super::ProjectCopyEdit::EditFormControls(
                    "UserForm1".into(),
                    ControlEdit::Remove(name.into()),
                ),
            )
        };
        assert!(edit("MissingControl").is_err());
        assert!(!target.exists());
        edit("CommandButton1").unwrap();
        let edited = ibis_formats::open(std::fs::read(target).unwrap()).unwrap();
        let after = edited
            .source
            .workbook_vba_project(MAX_PROJECT_BYTES)
            .unwrap()
            .unwrap();
        let modules = inspect_project(after.clone()).unwrap();
        let sources = |modules: &[super::Module]| {
            modules
                .iter()
                .map(|module| (module.name.clone(), module.source.clone()))
                .collect::<Vec<_>>()
        };
        assert_eq!(sources(&modules), sources(&original));
        let module = modules
            .iter()
            .find(|module| module.name == "UserForm1")
            .unwrap();
        let design = module.design.as_ref().unwrap().as_ref().unwrap();
        let form = design
            .instantiate(&module.name, module.form_objects.as_deref().unwrap())
            .unwrap();
        assert_eq!(form.controls.len(), 1);
        assert_eq!(form.controls[0].caption, "Label1");
        assert_eq!(form.controls[0].tab_index, 1);
        assert!(
            cfb::CompoundFile::open(Cursor::new(before))
                .unwrap()
                .is_stream("/VBA/__SRP_0")
        );
        assert!(
            !cfb::CompoundFile::open(Cursor::new(after))
                .unwrap()
                .exists("/VBA/__SRP_0")
        );
    }

    #[test]
    #[ignore = "requires an Excel-authored UserForm workbook"]
    fn removes_a_label_from_an_excel_saved_form() {
        let path = std::env::var_os("IBIS_VBA_FORM_FIXTURE").unwrap();
        let workbook = ibis_formats::open(std::fs::read(path).unwrap()).unwrap();
        let bytes = workbook
            .source
            .workbook_vba_project(MAX_PROJECT_BYTES)
            .unwrap()
            .unwrap();
        let original = inspect_project(bytes.clone()).unwrap();
        let form = original
            .iter()
            .find(|module| module.kind == super::ModuleKind::Form)
            .unwrap();
        let design = form.design.as_ref().unwrap().as_ref().unwrap();
        let label = design
            .sites
            .iter()
            .enumerate()
            .find(|(index, site)| site.kind == 21 && design.removable_site(*index))
            .unwrap()
            .1
            .name
            .clone();
        let result = super::writer::edit_form_controls(
            bytes,
            &form.name,
            &super::form::ControlEdit::Remove(label.clone()),
        )
        .unwrap();
        let edited = inspect_project(result).unwrap();
        for (before, after) in original.iter().zip(&edited) {
            assert_eq!((&before.name, &before.source), (&after.name, &after.source));
        }
        assert_eq!(original.len(), edited.len());
        let edited = edited
            .iter()
            .find(|module| module.name == form.name)
            .unwrap();
        let edited_design = edited.design.as_ref().unwrap().as_ref().unwrap();
        let expected = design
            .sites
            .iter()
            .filter(|site| site.name != label)
            .map(|site| site.name.as_str())
            .collect::<Vec<_>>();
        assert_eq!(
            edited_design
                .sites
                .iter()
                .map(|site| site.name.as_str())
                .collect::<Vec<_>>(),
            expected
        );
        assert_eq!(design.caption(), edited_design.caption());
    }

    #[test]
    #[ignore = "requires an Excel-authored UserForm workbook"]
    fn appends_a_button_to_an_excel_form_without_replacing_existing_streams() {
        appends_control_to_excel_form(
            super::form::NewControl::CommandButton,
            "IBIS_VBA_FORM_BUTTON_OUTPUT",
            17,
        );
    }

    #[test]
    #[ignore = "requires an Excel-authored UserForm workbook"]
    fn appends_a_label_to_an_excel_form_without_replacing_existing_streams() {
        appends_control_to_excel_form(
            super::form::NewControl::Label,
            "IBIS_VBA_FORM_LABEL_OUTPUT",
            21,
        );
    }

    #[test]
    #[ignore = "requires an Excel-authored UserForm workbook with a TextBox"]
    fn appends_a_text_box_to_an_excel_form_without_replacing_existing_streams() {
        appends_control_to_excel_form(
            super::form::NewControl::TextBox,
            "IBIS_VBA_FORM_TEXT_BOX_OUTPUT",
            23,
        );
    }

    #[test]
    #[ignore = "requires an Excel-authored UserForm workbook"]
    fn appends_choice_controls_to_an_excel_form_without_replacing_existing_streams() {
        use super::form::NewControl::{CheckBox, OptionButton, ToggleButton};
        for (control, output, kind) in [
            (CheckBox, "IBIS_VBA_FORM_CHECK_BOX_OUTPUT", 26),
            (OptionButton, "IBIS_VBA_FORM_OPTION_BUTTON_OUTPUT", 27),
            (ToggleButton, "IBIS_VBA_FORM_TOGGLE_BUTTON_OUTPUT", 28),
        ] {
            appends_control_to_excel_form(control, output, kind);
        }
    }

    #[test]
    #[ignore = "requires an Excel-authored UserForm workbook"]
    fn appends_list_controls_to_an_excel_form_without_replacing_existing_streams() {
        use super::form::NewControl::{ComboBox, ListBox};
        appends_control_to_excel_form(ComboBox, "IBIS_VBA_FORM_COMBO_BOX_OUTPUT", 25);
        appends_control_to_excel_form(ListBox, "IBIS_VBA_FORM_LIST_BOX_OUTPUT", 24);
    }

    #[test]
    #[ignore = "requires an Excel-authored UserForm workbook"]
    fn appends_numeric_controls_to_an_excel_form_without_replacing_existing_streams() {
        use super::form::NewControl::{ScrollBar, SpinButton};
        appends_control_to_excel_form(ScrollBar, "IBIS_VBA_FORM_SCROLL_BAR_OUTPUT", 47);
        appends_control_to_excel_form(SpinButton, "IBIS_VBA_FORM_SPIN_BUTTON_OUTPUT", 16);
    }

    #[test]
    #[ignore = "requires an Excel-authored UserForm workbook"]
    fn appends_an_image_to_an_excel_form_without_replacing_existing_streams() {
        appends_control_to_excel_form(
            super::form::NewControl::Image,
            "IBIS_VBA_FORM_IMAGE_OUTPUT",
            12,
        );
    }

    #[test]
    #[ignore = "requires an Excel-authored UserForm workbook"]
    fn appends_a_tab_strip_to_an_excel_form_without_replacing_existing_streams() {
        appends_control_to_excel_form(
            super::form::NewControl::TabStrip,
            "IBIS_VBA_FORM_TAB_STRIP_OUTPUT",
            18,
        );
    }

    #[test]
    #[ignore = "requires an Excel-authored UserForm workbook"]
    fn appends_a_multi_page_to_an_excel_form_without_replacing_existing_streams() {
        use super::form::{ControlEdit, NewControl};
        let input = std::env::var_os("IBIS_VBA_FORM_FIXTURE").unwrap();
        let workbook = ibis_formats::open(std::fs::read(input).unwrap()).unwrap();
        let original = workbook
            .source
            .workbook_vba_project(MAX_PROJECT_BYTES)
            .unwrap()
            .unwrap();
        let modules = inspect_project(original.clone()).unwrap();
        let form = modules
            .iter()
            .find(|module| module.kind == super::ModuleKind::Form)
            .unwrap();
        let project = super::open_directory(&original).unwrap();
        let stream_name = &project
            .modules
            .iter()
            .find(|candidate| candidate.name == form.name)
            .unwrap()
            .stream_name;
        let root = std::path::Path::new("/").join(stream_name);
        let directory = tempfile::tempdir().unwrap();
        let output = std::env::var_os("IBIS_VBA_FORM_MULTI_PAGE_OUTPUT")
            .map(std::path::PathBuf::from)
            .unwrap_or_else(|| directory.path().join("AddedMultiPage.xlsm"));
        super::save_project_copy(
            &workbook.source,
            &workbook.presentation,
            &[],
            &[],
            &output,
            super::ProjectCopyEdit::EditFormControls(
                form.name.clone(),
                ControlEdit::Append(NewControl::MultiPage),
            ),
        )
        .unwrap();
        let copy = ibis_formats::open(std::fs::read(output).unwrap()).unwrap();
        let edited = copy
            .source
            .workbook_vba_project(MAX_PROJECT_BYTES)
            .unwrap()
            .unwrap();
        let mut before = cfb::CompoundFile::open(Cursor::new(original)).unwrap();
        let mut after = cfb::CompoundFile::open(Cursor::new(edited.clone())).unwrap();
        let paths: Vec<_> = before
            .walk()
            .filter(|entry| entry.is_stream())
            .map(|entry| entry.path().to_owned())
            .collect();
        for path in &paths {
            if *path != root.join("f") {
                assert_eq!(
                    super::read_stream(&mut before, path, MAX_PROJECT_BYTES).unwrap(),
                    super::read_stream(&mut after, path, MAX_PROJECT_BYTES).unwrap(),
                    "{}",
                    path.display(),
                );
            }
        }
        let added_paths: Vec<_> = after
            .walk()
            .filter(|entry| entry.is_stream())
            .map(|entry| entry.path().to_owned())
            .filter(|path| !paths.contains(path))
            .collect();
        assert_eq!(added_paths.len(), 10);
        let x = added_paths
            .iter()
            .find(|path| path.file_name().unwrap() == "x")
            .unwrap();
        let container = x.parent().unwrap();
        assert_eq!(container.parent().unwrap(), root);
        assert_eq!(
            *after.entry(container).unwrap().clsid(),
            uuid::uuid!("46E31370-3F7A-11CE-BED6-00AA00611080")
        );
        let properties = super::read_stream(&mut after, x, MAX_PROJECT_BYTES).unwrap();
        assert_eq!(properties.len(), 48);
        let ids: Vec<_> = properties[36..]
            .chunks_exact(4)
            .map(|id| u32::from_le_bytes(id.try_into().unwrap()))
            .collect();
        let outer_id: u32 = container.file_name().unwrap().to_str().unwrap()[1..]
            .parse()
            .unwrap();
        assert_eq!(ids, [outer_id + 1, outer_id + 2, outer_id + 3]);
        for id in &ids[1..] {
            let page = container.join(format!("i{id:02}"));
            assert_eq!(
                *after.entry(&page).unwrap().clsid(),
                uuid::uuid!("C62A69F0-16DC-11CE-9E98-00AA00574A4F")
            );
            assert!(after.is_stream(page.join("\u{1}CompObj")));
            assert!(
                super::read_stream(&mut after, page.join("o"), MAX_PROJECT_BYTES)
                    .unwrap()
                    .is_empty()
            );
        }
        let edited = inspect_project(edited).unwrap();
        let edited = edited
            .iter()
            .find(|module| module.name == form.name)
            .unwrap();
        let runtime = edited
            .design
            .as_ref()
            .unwrap()
            .as_ref()
            .unwrap()
            .instantiate(&edited.name, edited.form_objects.as_ref().unwrap())
            .unwrap();
        let (index, control) = runtime
            .controls
            .iter()
            .enumerate()
            .rev()
            .find(|(_, control)| matches!(control.kind, crate::vba_host::ControlKind::MultiPage))
            .unwrap();
        assert!(control.name.starts_with("MultiPage"));
        let tabs = control.tabs.as_ref().unwrap();
        assert_eq!(tabs.selected, 0);
        assert_eq!(tabs.items.len(), 2);
        for (tab, name) in tabs.items.iter().zip(["Page1", "Page2"]) {
            assert_eq!((tab.name.as_str(), tab.caption.as_str()), (name, name));
            assert_eq!(runtime.controls[tab.page.unwrap()].parent, Some(index));
        }
    }

    #[test]
    #[ignore = "requires an Excel-authored UserForm workbook with an embedded Frame"]
    fn appends_a_frame_without_replacing_existing_frame_streams() {
        use super::form::{ControlEdit, NewControl};
        let input = std::env::var_os("IBIS_VBA_FRAME_FIXTURE")
            .or_else(|| std::env::var_os("IBIS_VBA_FRAME_NATIVE_FIXTURE"))
            .expect("Set IBIS_VBA_FRAME_FIXTURE or IBIS_VBA_FRAME_NATIVE_FIXTURE");
        let workbook = ibis_formats::open(std::fs::read(input).unwrap()).unwrap();
        let original = workbook
            .source
            .workbook_vba_project(MAX_PROJECT_BYTES)
            .unwrap()
            .unwrap();
        let modules = inspect_project(original.clone()).unwrap();
        let module = modules
            .iter()
            .find(|module| {
                module
                    .design
                    .as_ref()
                    .and_then(|design| design.as_ref().ok())
                    .is_some_and(|design| design.sites.iter().any(|site| site.kind == 14))
            })
            .unwrap();
        let directory = tempfile::tempdir().unwrap();
        let output = std::env::var_os("IBIS_VBA_FRAME_OUTPUT")
            .map(std::path::PathBuf::from)
            .unwrap_or_else(|| directory.path().join("AddedFrame.xlsm"));
        super::save_project_copy(
            &workbook.source,
            &workbook.presentation,
            &[],
            &[],
            &output,
            super::ProjectCopyEdit::EditFormControls(
                module.name.clone(),
                ControlEdit::Append(NewControl::Frame),
            ),
        )
        .unwrap();
        let edited_workbook = ibis_formats::open(std::fs::read(output).unwrap()).unwrap();
        let edited = edited_workbook
            .source
            .workbook_vba_project(MAX_PROJECT_BYTES)
            .unwrap()
            .unwrap();
        let project = super::open_directory(&original).unwrap();
        let stream_name = &project
            .modules
            .iter()
            .find(|candidate| candidate.name == module.name)
            .unwrap()
            .stream_name;
        let root = std::path::Path::new("/").join(stream_name);
        let mut before = cfb::CompoundFile::open(Cursor::new(original)).unwrap();
        let mut after = cfb::CompoundFile::open(Cursor::new(edited.clone())).unwrap();
        let paths: Vec<_> = before
            .walk()
            .filter(|entry| entry.is_stream())
            .map(|entry| entry.path().to_owned())
            .collect();
        for path in &paths {
            if *path != root.join("f") {
                assert_eq!(
                    super::read_stream(&mut before, path, MAX_PROJECT_BYTES).unwrap(),
                    super::read_stream(&mut after, path, MAX_PROJECT_BYTES).unwrap(),
                    "{}",
                    path.display()
                );
            }
        }
        let additional: Vec<_> = after
            .walk()
            .filter(|entry| entry.is_stream())
            .map(|entry| entry.path().to_owned())
            .filter(|path| !paths.contains(path))
            .collect();
        assert_eq!(additional.len(), 3);
        let storage = additional[0].parent().unwrap();
        assert_eq!(storage.parent().unwrap(), root);
        let clsid = uuid::uuid!("6E182020-F460-11CE-9BCD-00AA00608E01");
        assert_eq!(*after.entry(storage).unwrap().clsid(), clsid);
        assert!(after.is_stream(storage.join("\u{1}CompObj")));
        assert!(after.is_stream(storage.join("f")));
        assert!(
            super::read_stream(&mut after, storage.join("o"), MAX_PROJECT_BYTES)
                .unwrap()
                .is_empty()
        );
        let edited = inspect_project(edited).unwrap();
        let form = edited
            .iter()
            .find(|candidate| candidate.name == module.name)
            .unwrap();
        let design = form.design.as_ref().unwrap().as_ref().unwrap();
        let runtime = design
            .instantiate(&form.name, form.form_objects.as_ref().unwrap())
            .unwrap();
        let added = runtime.controls.last().unwrap();
        assert!(matches!(added.kind, crate::vba_host::ControlKind::Frame));
        assert_eq!(added.name, "Frame2");
        assert_eq!(added.caption, added.name);
        assert_eq!((added.width, added.height), (4233. * 72. / 2540., 72.));
        assert!(
            runtime
                .controls
                .iter()
                .any(|control| control.parent.is_some())
        );
    }

    fn appends_control_to_excel_form(
        control: super::form::NewControl,
        output_env: &str,
        class_index: u16,
    ) {
        let path = std::env::var_os("IBIS_VBA_FORM_FIXTURE").unwrap();
        let workbook = ibis_formats::open(std::fs::read(path).unwrap()).unwrap();
        let original = workbook
            .source
            .workbook_vba_project(MAX_PROJECT_BYTES)
            .unwrap()
            .unwrap();
        let project = super::open_directory(&original).unwrap();
        let modules = inspect_project(original.clone()).unwrap();
        let module = modules
            .iter()
            .find(|module| module.kind == super::ModuleKind::Form)
            .unwrap();
        let stream_name = &project
            .modules
            .iter()
            .find(|candidate| candidate.name == module.name)
            .unwrap()
            .stream_name;
        let storage = std::path::Path::new("/").join(stream_name);
        let directory = tempfile::tempdir().unwrap();
        let output = std::env::var_os(output_env)
            .map(std::path::PathBuf::from)
            .unwrap_or_else(|| directory.path().join("FormControl.xlsm"));
        super::save_project_copy(
            &workbook.source,
            &workbook.presentation,
            &[],
            &[],
            &output,
            super::ProjectCopyEdit::EditFormControls(
                module.name.clone(),
                super::form::ControlEdit::Append(control),
            ),
        )
        .unwrap();
        let edited_workbook = ibis_formats::open(std::fs::read(output).unwrap()).unwrap();
        let edited = edited_workbook
            .source
            .workbook_vba_project(MAX_PROJECT_BYTES)
            .unwrap()
            .unwrap();
        let mut before = cfb::CompoundFile::open(Cursor::new(original)).unwrap();
        let mut after = cfb::CompoundFile::open(Cursor::new(edited.clone())).unwrap();
        let paths: Vec<_> = before
            .walk()
            .filter(|entry| entry.is_stream())
            .map(|entry| entry.path().to_owned())
            .collect();
        assert_eq!(
            paths.len(),
            after.walk().filter(|entry| entry.is_stream()).count()
        );
        for path in paths {
            let original = super::read_stream(&mut before, &path, MAX_PROJECT_BYTES).unwrap();
            let edited = super::read_stream(&mut after, &path, MAX_PROJECT_BYTES).unwrap();
            if path == storage.join("o") {
                assert!(edited.starts_with(&original) && edited.len() > original.len());
            } else if path != storage.join("f") {
                assert_eq!(edited, original, "{}", path.display());
            }
        }
        let edited_modules = inspect_project(edited).unwrap();
        let edited_form = edited_modules
            .iter()
            .find(|candidate| candidate.name == module.name)
            .unwrap();
        let original_design = module.design.as_ref().unwrap().as_ref().unwrap();
        let edited_design = edited_form.design.as_ref().unwrap().as_ref().unwrap();
        assert_eq!(edited_design.sites.len(), original_design.sites.len() + 1);
        assert_eq!(edited_design.sites.last().unwrap().kind, class_index);
        assert_eq!(edited_design.caption(), original_design.caption());
        if matches!(control, super::form::NewControl::TextBox) {
            assert!(
                original_design
                    .sites
                    .iter()
                    .any(|site| site.name == "TextBox1" && site.kind == 23)
            );
            let objects = edited_form.form_objects.as_deref().unwrap();
            let appended = &objects[module.form_objects.as_ref().unwrap().len()..];
            assert_eq!(
                u64::from_le_bytes(appended[4..12].try_into().unwrap()),
                0x8000_0101
            );
            assert_eq!(
                u32::from_le_bytes(appended[12..16].try_into().unwrap()),
                0x2c80_481b
            );
            let form = edited_design
                .instantiate(&edited_form.name, objects)
                .unwrap();
            let added = form.controls.last().unwrap();
            let expected_name = (2..=edited_design.sites.len())
                .map(|number| format!("TextBox{number}"))
                .find(|name| {
                    original_design
                        .sites
                        .iter()
                        .all(|site| !site.name.eq_ignore_ascii_case(name))
                })
                .unwrap();
            assert_eq!(added.name, expected_name);
            assert!(matches!(added.kind, crate::vba_host::ControlKind::TextBox));
            assert!(added.value.is_empty() && added.enabled && !added.editing.locked);
        }
        if let 26..=28 = class_index {
            let objects = edited_form.form_objects.as_deref().unwrap();
            let appended = &objects[module.form_objects.as_ref().unwrap().len()..];
            assert_eq!(
                u64::from_le_bytes(appended[4..12].try_into().unwrap()),
                0x80c0_0140
            );
            assert_eq!(appended[12], (class_index - 22) as u8);
            let form = edited_design
                .instantiate(&edited_form.name, objects)
                .unwrap();
            let added = form.controls.last().unwrap();
            assert_eq!(added.caption, added.name);
            assert_eq!(added.value, "0");
            assert!(added.enabled && added.visible && added.tab_stop && !added.triple_state);
        }
        if let 24 | 25 = class_index {
            let objects = edited_form.form_objects.as_deref().unwrap();
            let appended = &objects[module.form_objects.as_ref().unwrap().len()..];
            let mask = u64::from_le_bytes(appended[4..12].try_into().unwrap());
            let mut form = edited_design
                .instantiate(&edited_form.name, objects)
                .unwrap();
            let added = form.controls.last_mut().unwrap();
            assert!(added.value.is_empty() && added.enabled && added.visible && added.tab_stop);
            let list = added.list.as_mut().unwrap();
            assert!(list.items.is_empty() && list.selected.is_none());
            if class_index == 25 {
                assert_eq!(mask, 0x8005_0141);
                assert_eq!(
                    u32::from_le_bytes(appended[12..16].try_into().unwrap()),
                    0x2c80_401b
                );
                assert_eq!(appended[16..20], [3, 1, 2, 0]);
                assert_eq!((added.width, added.height), (72., 18.));
                assert!(list.enter_text("custom value".into()).unwrap());
            } else {
                assert_eq!(mask, 0x8001_0140);
                assert_eq!(appended[12..16], [2, 1, 0, 0]);
                assert_eq!((added.width, added.height), (72., 54.));
                assert!(list.enter_text("custom value".into()).is_err());
            }
        }
        if let 16 | 47 = class_index {
            let objects = edited_form.form_objects.as_deref().unwrap();
            let appended = &objects[module.form_objects.as_ref().unwrap().len()..];
            // The numeric control record includes only fSize and no TextProps.
            assert_eq!(appended.len(), 16);
            assert_eq!(appended[..8], [0, 2, 12, 0, 8, 0, 0, 0]);
            let form = edited_design
                .instantiate(&edited_form.name, objects)
                .unwrap();
            let added = form.controls.last().unwrap();
            assert!(added.enabled && added.visible && added.tab_stop && added.value == "0");
            assert!(matches!(
                added.kind,
                crate::vba_host::ControlKind::Numeric(_)
            ));
        }
        if class_index == 12 {
            let objects = edited_form.form_objects.as_deref().unwrap();
            let appended = &objects[module.form_objects.as_ref().unwrap().len()..];
            assert_eq!(appended.len(), 16);
            assert_eq!(appended[..8], [0, 2, 12, 0, 0, 2, 0, 0]);
            let form = edited_design
                .instantiate(&edited_form.name, objects)
                .unwrap();
            let added = form.controls.last().unwrap();
            assert!(!added.tab_stop && added.enabled && added.visible);
            assert!(matches!(added.kind, crate::vba_host::ControlKind::Image));
            assert_eq!((added.width, added.height), (72., 72.));
            assert!(added.picture.as_ref().unwrap().raster.is_none());
        }
        if class_index == 18 {
            let objects = edited_form.form_objects.as_deref().unwrap();
            let appended = &objects[module.form_objects.as_ref().unwrap().len()..];
            assert_eq!(appended.len(), 84);
            assert_eq!(
                u32::from_le_bytes(appended[4..8].try_into().unwrap()),
                0x005a_0031
            );
            let form = edited_design
                .instantiate(&edited_form.name, objects)
                .unwrap();
            let added = form.controls.last().unwrap();
            assert!(matches!(added.kind, crate::vba_host::ControlKind::TabStrip));
            assert_eq!((added.width, added.height), (144., 90.));
            let tabs = added.tabs.as_ref().unwrap();
            assert_eq!(tabs.selected, 0);
            assert_eq!(tabs.items.len(), 2);
            for (tab, expected) in tabs.items.iter().zip(["Tab1", "Tab2"]) {
                assert_eq!(
                    (tab.name.as_str(), tab.caption.as_str()),
                    (expected, expected)
                );
                assert!(tab.visible && tab.enabled);
            }
        }
        for (index, original) in original_design.sites.iter().enumerate() {
            assert_eq!(edited_design.sites[index].name, original.name);
            assert_eq!(
                edited_design.position(index),
                original_design.position(index)
            );
        }
    }

    #[test]
    #[ignore = "requires a VBA workbook with an existing UserForm"]
    fn saves_a_blank_userform_in_a_copy_of_an_existing_forms_project() {
        let path = std::env::var_os("IBIS_VBA_FORM_FIXTURE").unwrap();
        let workbook = ibis_formats::open(std::fs::read(path).unwrap()).unwrap();
        let directory = tempfile::tempdir().unwrap();
        let output = std::env::var_os("IBIS_VBA_BLANK_FORM_OUTPUT")
            .map(std::path::PathBuf::from)
            .unwrap_or_else(|| directory.path().join("BlankUserForm.xlsm"));
        super::save_project_copy(
            &workbook.source,
            &workbook.presentation,
            &[],
            &[],
            &output,
            super::ProjectCopyEdit::InsertForm,
        )
        .unwrap();
        let copy = ibis_formats::open(std::fs::read(output).unwrap()).unwrap();
        let bytes = copy
            .source
            .workbook_vba_project(MAX_PROJECT_BYTES)
            .unwrap()
            .unwrap();
        let modules = inspect_project(bytes).unwrap();
        let blank = modules
            .iter()
            .find(|module| module.name == "UserForm2")
            .unwrap();
        let design = blank.design.as_ref().unwrap().as_ref().unwrap();
        assert_eq!(design.caption(), Some("UserForm2"));
        assert!(design.sites.is_empty());
        assert!(modules.iter().any(|module| module.name == "UserForm1"));
    }

    #[test]
    #[ignore = "requires the Windows-resaved UserForm with Frame1 and CommandButton1"]
    fn imports_the_frame_hierarchy_after_excel_resaves_an_added_form() {
        let path = std::env::var_os("IBIS_VBA_FRAME_NATIVE_FIXTURE").unwrap();
        let workbook = ibis_formats::open(std::fs::read(path).unwrap()).unwrap();
        let project = workbook
            .source
            .workbook_vba_project(MAX_PROJECT_BYTES)
            .unwrap()
            .unwrap();
        let modules = inspect_project(project).unwrap();
        assert!(modules.iter().any(|module| module.name == "UserForm1"));
        let module = modules
            .iter()
            .find(|module| module.name == "UserForm2")
            .unwrap();
        let mut form = module
            .design
            .as_ref()
            .unwrap()
            .as_ref()
            .unwrap()
            .instantiate(&module.name, module.form_objects.as_deref().unwrap())
            .unwrap();
        assert_eq!(form.caption, "UserForm2");
        assert_eq!(form.controls.len(), 2);
        assert_eq!(form.controls[0].name, "Frame1");
        assert_eq!(form.controls[0].parent, None);
        assert_eq!(form.controls[1].name, "CommandButton1");
        assert_eq!(form.controls[1].parent, Some(0));
        let mut macro_session = super::WorkbookMacro::load(
            r#"
Sub Main()
    Dim frameControls As MSForms.Controls
    Set frameControls = Me.Frame1.Controls
    Debug.Print Me.Controls.Count, frameControls.Count
    Debug.Print Me.Controls.Item(0).Name, frameControls("CommandButton1").Name
    Debug.Print Me.Frame1.Controls(0) Is CommandButton1
    On Error Resume Next
    Debug.Print Me.Frame1.Controls(-1).Name
    Debug.Print Err.Number
End Sub
"#,
        )
        .unwrap();
        let mut document = ibis_doc_model::Document::new(workbook.presentation);
        let sheet = document.presentation().slides[0].id;
        let result = macro_session
            .invoke_form(&mut document, sheet, "Main", &mut form, &mut true)
            .unwrap();
        assert_eq!(
            result.immediate_output,
            ["1\t1", "Frame1\tCommandButton1", "True", "9"]
        );
    }

    #[test]
    #[ignore = "requires the UserForm fixture containing Label1, TextBox1, and CommandButton1"]
    fn runs_handlers_from_a_saved_userform_fixture() {
        use crate::vba_host::ControlKind;
        let path = std::env::var_os("IBIS_VBA_FORM_FIXTURE").unwrap();
        let workbook = ibis_formats::open(std::fs::read(path).unwrap()).unwrap();
        let original = workbook
            .source
            .workbook_vba_project(MAX_PROJECT_BYTES)
            .unwrap()
            .unwrap();
        let modules = inspect_project(original).unwrap();
        let form = modules
            .iter()
            .find(|module| module.kind == super::ModuleKind::Form)
            .unwrap();
        let attributes = form
            .source
            .lines()
            .filter(|line| line.starts_with("Attribute "))
            .collect::<Vec<_>>()
            .join("\r\n");
        let edited = attributes
            + r#"
Option Explicit
Private Sub UserForm_Initialize()
    Me.Caption = "ibis VBA LIVE CHECK"
    Label1.Caption = "Type a value"
    CommandButton1.Caption = "Apply"
End Sub
Private Sub TextBox1_Change()
    Label1.Caption = TextBox1.Text
End Sub
Private Sub CommandButton1_Click()
    Range("A1").Value2 = TextBox1.Value
    Unload Me
End Sub
Private Sub UserForm_QueryClose(Cancel As Integer, CloseMode As Integer)
    If TextBox1.Text = "" Then Cancel = 1
End Sub
"#;
        let dir = tempfile::tempdir().unwrap();
        let saved = std::env::var_os("IBIS_VBA_FORM_OUTPUT")
            .map(std::path::PathBuf::from)
            .unwrap_or_else(|| dir.path().join("LiveForm.xlsm"));
        super::save_project_copy(
            &workbook.source,
            &workbook.presentation,
            &[(form.name.clone(), edited)],
            &[],
            &saved,
            super::ProjectCopyEdit::Existing,
        )
        .unwrap();
        let reopened = ibis_formats::open(std::fs::read(saved).unwrap()).unwrap();
        let modules = inspect_project(
            reopened
                .source
                .workbook_vba_project(MAX_PROJECT_BYTES)
                .unwrap()
                .unwrap(),
        )
        .unwrap();
        let index = modules
            .iter()
            .position(|module| module.name == form.name)
            .unwrap();
        let module = &modules[index];
        let mut model = module
            .design
            .as_ref()
            .unwrap()
            .as_ref()
            .unwrap()
            .instantiate(&module.name, module.form_objects.as_deref().unwrap())
            .unwrap();
        let mut runner = super::compile_workbook_module(&modules, index, &[]).unwrap();
        let mut document = ibis_doc_model::Document::new(reopened.presentation);
        let sheet = document.presentation().slides[0].id;
        runner
            .invoke_form(
                &mut document,
                sheet,
                "UserForm_Initialize",
                &mut model,
                &mut true,
            )
            .unwrap();
        assert_eq!(model.caption, "ibis VBA LIVE CHECK");
        let field = model
            .controls
            .iter_mut()
            .find(|control| control.kind == ControlKind::TextBox)
            .unwrap();
        field.value = "fixture confirmed".into();
        runner
            .invoke_form(
                &mut document,
                sheet,
                "TextBox1_Change",
                &mut model,
                &mut true,
            )
            .unwrap();
        runner
            .invoke_form(
                &mut document,
                sheet,
                "CommandButton1_Click",
                &mut model,
                &mut true,
            )
            .unwrap();
        assert!(model.close_requested);
        assert!(
            !runner
                .invoke_form_query_close(&mut document, sheet, 1, &mut model, &mut true)
                .unwrap()
        );
        let sheet = ibis_doc_model::sheet_calc::sheet_of_slide(
            document.presentation().slide(sheet).unwrap(),
        )
        .unwrap();
        assert_eq!(
            sheet.cell(0, 0).unwrap().value,
            ibis_doc_model::CellValue::Text("fixture confirmed".into())
        );
    }

    #[test]
    #[ignore = "requires IBIS_VBA_INSPECT_FIXTURE pointing to an unlocked XLSM with a macro"]
    fn reads_embedded_project_from_xlsm() {
        let path = std::env::var_os("IBIS_VBA_INSPECT_FIXTURE").unwrap();
        let workbook = ibis_formats::open(std::fs::read(path).unwrap()).unwrap();
        assert!(workbook.source.workbook_vba_project(1).is_err());
        let project = workbook
            .source
            .workbook_vba_project(MAX_PROJECT_BYTES)
            .unwrap()
            .unwrap();
        let modules = inspect_project(project).unwrap();
        assert!(modules.iter().any(|module| {
            !module.name.is_empty()
                && module
                    .source
                    .lines()
                    .any(|line| line.trim().eq_ignore_ascii_case("End Sub"))
        }));
        let module = modules.iter().find(|module| !module.read_only).unwrap();
        let edited = format!(
            "{}\r\n' round-trip VBA source probe\r\n",
            module.source.trim_end_matches('\0')
        );
        let directory = tempfile::tempdir().unwrap();
        let path = directory.path().join("RoundTrip.xlsm");
        let edits = [(module.name.clone(), edited)];
        super::save_project_copy(
            &workbook.source,
            &workbook.presentation,
            &edits,
            &[],
            &path,
            super::ProjectCopyEdit::Existing,
        )
        .unwrap();
        assert!(
            super::save_project_copy(
                &workbook.source,
                &workbook.presentation,
                &edits,
                &[],
                &path,
                super::ProjectCopyEdit::Existing,
            )
            .is_err()
        );
        let saved = ibis_formats::open(std::fs::read(&path).unwrap()).unwrap();
        let after = inspect_project(
            saved
                .source
                .workbook_vba_project(MAX_PROJECT_BYTES)
                .unwrap()
                .unwrap(),
        )
        .unwrap();
        assert!(after.iter().any(|candidate| candidate.name == module.name
            && candidate.source.contains("round-trip VBA source probe")));
    }
}
