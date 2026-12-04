// SPDX-License-Identifier: AGPL-3.0-only

use std::sync::{Arc, mpsc::TryRecvError};

use gpui_kit::component::Disableable as _;
use gpui_kit::component::input::{EditorState, RopeExt as _, TextDecorationCollection};
use gpui_kit::component::menu::DropdownMenu as _;
use gpui_kit::*;
use ibis_doc_model::Document;
use ibis_vba::{AutomationClass, DebugAction, MessageBoxResult, SourceRange};

use super::project_search::{self, VbaProjectSearchExtCrate as _};
use super::{
    CompilerConstants, Module, ModuleKind, VbaInspectorExtPrivate,
    compile_workbook_module_with_references, module_source, references::ReferenceBindings,
};
use crate::ext::*;
use crate::shell::{
    chrome::{MenuItem, action_button, fill_menu},
    editor::SlideEditor,
    i18n::{format, text},
};
use crate::vba_editor::{
    breakpoint_decoration,
    debug_expression::ExpressionInput,
    debug_input,
    debugger::{self, DebugMessage},
    execution_decoration, is_vba_definition_key, is_vba_format_key, is_vba_immediate_key,
    is_vba_workspace_key, is_vba_wrap_key, select_sub_at_cursor,
};

fn navigate_expression_history(
    editor: &mut SlideEditor,
    previous: bool,
    window: &mut Window,
    cx: &mut Context<SlideEditor>,
) -> bool {
    editor.wb_mut().panels.vba_inspector.as_mut()
        .and_then(|panel| panel.debug_expression.as_mut())
        .is_some_and(|expression| expression.navigate_history(previous, window, cx))
}

pub(super) fn evaluate_expression(
    editor: &mut SlideEditor,
    action: crate::vba_editor::debug_expression::ExpressionAction,
    cx: &mut Context<SlideEditor>,
) {
    let Some(panel) = editor.wb_mut().panels.vba_inspector.as_mut() else {
        return;
    };
    let (Some(run), Some(expression)) = (&mut panel.debug_run, &mut panel.debug_expression) else {
        return;
    };
    expression.submit(run, action, cx);
}

pub(super) struct InspectorMarks {
    breakpoints: TextDecorationCollection,
    execution: TextDecorationCollection,
    location: Option<(String, SourceRange)>,
}

impl InspectorMarks {
    pub(super) fn new(code: &Entity<EditorState>, cx: &mut App) -> Self {
        code.update(cx, |editor, cx| Self {
            execution: editor.create_decorations_collection(Vec::new(), cx),
            breakpoints: editor.create_decorations_collection(Vec::new(), cx),
            location: None,
        })
    }

    pub(super) fn refresh_breakpoints(
        &self,
        code: &Entity<EditorState>,
        breakpoints: &debugger::Breakpoints,
        module: &str,
        cx: &App,
    ) {
        let text = code.read(cx).text();
        let lines = self
            .breakpoints
            .get_ranges(cx)
            .into_iter()
            .map(|range| text.offset_to_position(range.start).line + 1)
            .collect();
        if let Ok(mut modules) = breakpoints.lock() {
            modules.insert(module.to_lowercase(), lines);
        }
    }

    pub(super) fn show(
        &self,
        code: &Entity<EditorState>,
        breakpoints: &debugger::Breakpoints,
        module: &str,
        cx: &mut App,
    ) {
        let module = module.to_lowercase();
        let decorations = breakpoints
            .lock()
            .ok()
            .and_then(|entries| {
                entries.get(&module).map(|lines| {
                    let text = code.read(cx).text();
                    lines
                        .iter()
                        .filter_map(|&line| breakpoint_decoration(text, line))
                        .collect()
                })
            })
            .unwrap_or_default();
        self.breakpoints.set(decorations, cx);
        let marks = self
            .location
            .as_ref()
            .filter(|(at, _)| at == &module)
            .map(|(_, range)| vec![execution_decoration(*range)])
            .unwrap_or_default();
        self.execution.set(marks, cx);
    }

    pub(super) fn clear_execution(&mut self, cx: &mut App) {
        self.location = None;
        self.execution.clear(cx);
    }
}

fn project_loader(
    modules: &[Module],
    index: usize,
    automation: Vec<AutomationClass>,
    references: ReferenceBindings,
) -> impl FnOnce() -> Result<crate::vba_host::WorkbookMacro, String> + Send + 'static {
    let drafts: Vec<(String, ModuleKind, String, CompilerConstants, u16)> = modules
        .iter()
        .map(|module| {
            (
                module.name.clone(),
                module.kind,
                module_source(module).to_owned(),
                Arc::clone(&module.compiler_constants),
                module.code_page,
            )
        })
        .collect();
    move || {
        let modules: Vec<_> = drafts
            .into_iter()
            .map(|(name, kind, source, compiler_constants, code_page)| Module {
                code_page,
                name,
                kind,
                source,
                compiler_constants,
                draft: None,
                read_only: true,
                design: None,
                form_objects: None,
            })
            .collect();
        compile_workbook_module_with_references(&modules, index, &automation, references)
    }
}

#[ibis_office_macros::editor_ext(VbaInspectorDebugExt)]
impl SlideEditor {
    fn start_inspected_debugger(
        &mut self,
        launch: debugger::Launch,
        window: &mut Window,
        cx: &mut Context<Self>,
    ) {
        if cfg!(target_family = "wasm") || self.is_read_only() {
            return;
        }
        let sheet = self.current_slide;
        let selection = self.vba_current_selection();
        let mut document = Document::new(self.document.presentation().clone());
        document.set_file(self.document.file_path().map(str::to_owned));
        let Some(panel) = self.wb_mut().panels.vba_inspector.as_mut() else {
            return;
        };
        if panel.debug_run.is_some()
            || panel.live.is_some()
            || panel
                .modules
                .get(panel.selected)
                .is_none_or(|module| module.kind != ModuleKind::Standard)
        {
            return;
        }
        panel.store_draft(cx);
        let procedure = panel.procedure.read(cx).value().trim().to_owned();
        let loader = project_loader(
            &panel.modules,
            panel.selected,
            panel.automation.clone(),
            panel.completions.reference_bindings(),
        );
        let (run, updates) = match debugger::start_project(
            document,
            sheet,
            selection,
            procedure,
            Arc::clone(&panel.breakpoints),
            launch,
            loader,
        ) {
            Ok(started) => started,
            Err(error) => {
                panel.output.update(cx, |output, cx| {
                    output.set_value(error.to_string(), window, cx)
                });
                return;
            }
        };
        let identity = Arc::clone(&run.identity);
        panel.debug_run = Some(run);
        panel.debug_expression = Some(ExpressionInput::new(
            window, cx, evaluate_expression, navigate_expression_history,
        ));
        panel.trace_display = true;
        panel.output.update(cx, |output, cx| {
            output.set_value(text("xlsx.vba-debug-starting"), window, cx)
        });
        cx.spawn_in(window, async move |editor, cx| {
            loop {
                let message = match updates.try_recv() {
                    Ok(message) => Some(message),
                    Err(TryRecvError::Empty) => None,
                    Err(TryRecvError::Disconnected) => Some(DebugMessage::Finished(Err(text(
                        "xlsx.vba-debug-ended",
                    )
                    .to_string()))),
                };
                let active = editor
                    .update_in(cx, |this, window, cx| {
                        let Some(panel) = this.wb_mut().panels.vba_inspector.as_mut() else {
                            return false;
                        };
                        let Some(run) = panel
                            .debug_run
                            .as_mut()
                            .filter(|run| Arc::ptr_eq(&run.identity, &identity))
                        else {
                            return false;
                        };
                        let Some(message) = message else { return true };
                        let output = match message {
                            DebugMessage::Paused {
                                range,
                                module,
                                procedure,
                                locals,
                                truncated,
                                rejected_line,
                                call_stack,
                                watch,
                            } => {
                                run.remember_stop(module.as_deref(), range, &call_stack);
                                if let Some(expression) = &mut panel.debug_expression {
                                    expression.clear_result();
                                }
                                run.remember_watch_options(&watch, &locals);
                                panel.debug_marks.location =
                                    run.paused_module.clone().map(|module| (module, range));
                                if let Some(index) = run.paused_module.as_ref().and_then(|module| {
                                    panel.modules.iter().position(|candidate| {
                                        candidate.name.to_lowercase() == *module
                                    })
                                }) {
                                    if panel.selected != index {
                                        panel.select_module(index, window, cx);
                                    }
                                    panel.show_debug_marks(cx);
                                    panel.code.update(cx, |editor, cx| {
                                        let position =
                                            editor.text().offset_to_position(range.start);
                                        editor.set_cursor_position(position, window, cx);
                                    });
                                }
                                watch.annotate(debugger::pause_output(
                                    range,
                                    module.as_deref(),
                                    &procedure,
                                    locals,
                                    truncated,
                                    rejected_line,
                                    &call_stack,
                                ))
                            }
                            DebugMessage::InputBox {
                                request,
                                select_range,
                                response,
                            } => {
                                panel.debug_input = Some(debug_input::Prompt::new(
                                    request,
                                    select_range,
                                    response,
                                    reply_to_input,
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
                            DebugMessage::ConditionRejected { source, error } => {
                                run.paused = true;
                                if let Some(expression) = &mut panel.debug_expression {
                                    expression.record_result(source, Err(error));
                                }
                                cx.notify();
                                return true;
                            }
                            DebugMessage::Finished(result) => {
                                panel.debug_marks.clear_execution(cx);
                                panel.debug_input.take();
                                panel.debug_message.take();
                                panel.debug_expression.take();
                                panel.debug_run.take();
                                match result {
                                    Ok(output) if output.is_empty() => {
                                        text("xlsx.vba-debug-finished").to_string()
                                    }
                                    Ok(output) | Err(output) => output,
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

    fn control_inspected_debugger(&mut self, action: DebugAction, cx: &mut Context<Self>) {
        if let Some(panel) = self.wb_mut().panels.vba_inspector.as_mut()
            && let Some(run) = panel.debug_run.as_mut()
            && run.control(action)
        {
            panel.debug_marks.clear_execution(cx);
            cx.notify();
        }
    }

    fn set_inspected_next_statement(&mut self, cx: &mut Context<Self>) -> bool {
        let Some(panel) = self.wb().panels.vba_inspector.as_ref() else {
            return false;
        };
        if !panel.debug_run.as_ref().is_some_and(|run| {
            run.paused
                && run.paused_module.as_ref().is_some_and(|module| {
                    panel.modules[panel.selected].name.to_lowercase() == *module
                })
        }) {
            return false;
        }
        let line = panel.code.read(cx).cursor_position().line + 1;
        self.control_inspected_debugger(DebugAction::SetNextStatement { line }, cx);
        true
    }

    fn navigate_inspected_debugger(
        &mut self,
        navigation: debugger::Navigation,
        window: &mut Window,
        cx: &mut Context<Self>,
    ) {
        let Some(panel) = self.wb_mut().panels.vba_inspector.as_mut() else {
            return;
        };
        let Some((Some(module), range)) = panel
            .debug_run
            .as_ref()
            .and_then(|run| run.location(navigation))
        else {
            return;
        };
        let Some(index) = panel
            .modules
            .iter()
            .position(|item| item.name.to_lowercase() == module)
        else {
            return;
        };
        if panel.selected != index {
            panel.select_module(index, window, cx);
        }
        panel.code.update(cx, |editor, cx| {
            let position = editor.text().offset_to_position(range.start);
            editor.set_cursor_position(position, window, cx);
            editor.focus(window, cx);
        });
        cx.notify();
    }

    fn edit_inspected_breakpoints(
        &mut self,
        clear: bool,
        window: &mut Window,
        cx: &mut Context<Self>,
    ) {
        let Some(panel) = self.wb_mut().panels.vba_inspector.as_mut() else {
            return;
        };
        panel.store_draft(cx);
        let Some(module) = panel.modules.get(panel.selected) else {
            return;
        };
        if !clear && !matches!(module.kind, ModuleKind::Standard | ModuleKind::Class) {
            return;
        }
        let line = panel.code.read(cx).cursor_position().line + 1;
        if !clear && breakpoint_decoration(panel.code.read(cx).text(), line).is_none() {
            return;
        }
        let Ok(mut modules) = panel.breakpoints.lock() else {
            return;
        };
        if clear {
            modules.clear();
        }
        let lines = modules.entry(module.name.to_lowercase()).or_default();
        if !clear && !lines.remove(&line) {
            lines.insert(line);
        }
        let list = lines
            .iter()
            .map(u32::to_string)
            .collect::<Vec<_>>()
            .join(", ");
        drop(modules);
        panel.show_debug_marks(cx);
        let message = format("xlsx.vba-debug-breakpoints", &[("lines", &list)]);
        panel
            .output
            .update(cx, |output, cx| output.set_value(message, window, cx));
    }

    fn run_inspected_to_cursor(&mut self, window: &mut Window, cx: &mut Context<Self>) -> bool {
        if cfg!(target_family = "wasm") || self.is_read_only() {
            return false;
        }
        let Some(panel) = self.wb_mut().panels.vba_inspector.as_mut() else {
            return false;
        };
        let Some(module) = panel
            .modules
            .get(panel.selected)
            .filter(|_| panel.live.is_none())
        else {
            return false;
        };
        let code = panel.code.read(cx);
        let line = code.cursor_position().line + 1;
        if breakpoint_decoration(code.text(), line).is_none() {
            return false;
        }
        let target = Some(module.name.to_lowercase());
        if let Some(run) = panel.debug_run.as_mut() {
            if !run.run_to_line(target, line) {
                return false;
            }
            panel.debug_marks.clear_execution(cx);
            cx.notify();
        } else if module.kind == ModuleKind::Standard {
            select_sub_at_cursor(&panel.code, &panel.procedure, window, cx);
            self.start_inspected_debugger(debugger::Launch::RunToLine(target, line), window, cx);
        } else {
            return false;
        }
        true
    }

    fn focus_inspected_output(&self, window: &mut Window, cx: &mut Context<Self>) {
        let Some(panel) = self.wb().panels.vba_inspector.as_ref() else {
            return;
        };
        if !panel.docked {
            panel.workspace.reveal_output(window, cx);
        }
        if panel.debug_run.as_ref().is_some_and(|run| run.paused)
            && let Some(expression) = &panel.debug_expression
        {
            if !panel.workspace.focus_detached_output(|window, cx| expression.focus(window, cx), cx) {
                expression.focus(window, cx);
            }
        } else if !panel.workspace.focus_detached_output(|window, cx| {
            panel.output.update(cx, |output, cx| output.focus(window, cx));
        }, cx) {
            panel.output.update(cx, |output, cx| output.focus(window, cx));
        }
    }

    fn inspected_debug_shortcut(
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
        let Some(panel) = self.wb_mut().panels.vba_inspector.as_mut() else {
            return false;
        };
        let Some(module) = panel.modules.get(panel.selected) else {
            return false;
        };
        if panel.live.is_some() {
            return false;
        }
        let entry_module = module.kind == ModuleKind::Standard;
        match shortcut {
            Shortcut::SetNext => self.set_inspected_next_statement(cx),
            Shortcut::ToggleBreakpoint | Shortcut::ClearBreakpoints => {
                self.edit_inspected_breakpoints(shortcut == Shortcut::ClearBreakpoints, window, cx);
                true
            }
            Shortcut::RunToCursor => self.run_inspected_to_cursor(window, cx),
            Shortcut::Run if entry_module && panel.debug_run.is_none() => {
                select_sub_at_cursor(&panel.code, &panel.procedure, window, cx);
                self.start_inspected_debugger(debugger::Launch::Continue, window, cx);
                true
            }
            Shortcut::StepInto | Shortcut::StepOver
                if entry_module && panel.debug_run.is_none() =>
            {
                select_sub_at_cursor(&panel.code, &panel.procedure, window, cx);
                self.start_inspected_debugger(debugger::Launch::Step, window, cx);
                true
            }
            Shortcut::Run | Shortcut::StepInto | Shortcut::StepOver | Shortcut::StepOut => {
                if !panel.debug_run.as_ref().is_some_and(|run| run.paused) {
                    return false;
                }
                let action = match shortcut {
                    Shortcut::Run => DebugAction::Continue,
                    Shortcut::StepInto => DebugAction::StepInto,
                    Shortcut::StepOver => DebugAction::StepOver,
                    Shortcut::StepOut => DebugAction::StepOut,
                    _ => unreachable!(),
                };
                self.control_inspected_debugger(action, cx);
                true
            }
        }
    }
}

pub(super) fn reply_to_input(
    editor: &mut SlideEditor,
    submit: bool,
    window: &mut Window,
    cx: &mut Context<SlideEditor>,
) {
    if input_is_picking(editor) {
        editor.finish_sheet_range_pick(!submit, window, cx);
    }
    if let Some(panel) = editor.wb_mut().panels.vba_inspector.as_mut()
        && let Some(input) = panel.debug_input.take()
    {
        input.respond(submit, cx);
        panel.code.update(cx, |editor, cx| editor.focus(window, cx));
        cx.notify();
    }
}

fn input_is_picking(editor: &SlideEditor) -> bool {
    editor
        .wb()
        .panels
        .vba_inspector
        .as_ref()
        .and_then(|panel| panel.debug_input.as_ref())
        .is_some_and(|prompt| prompt.is_picking(editor))
}

pub(super) fn reply_to_message(
    editor: &mut SlideEditor,
    result: MessageBoxResult,
    window: &mut Window,
    cx: &mut Context<SlideEditor>,
) {
    if let Some(panel) = editor.wb_mut().panels.vba_inspector.as_mut()
        && let Some(message) = panel.debug_message.take()
    {
        message.respond(result);
        panel.code.update(cx, |editor, cx| editor.focus(window, cx));
        cx.notify();
    }
}

pub(super) fn code_container(cx: &mut Context<SlideEditor>) -> Div {
    div().capture_key_down(cx.listener(|this, event: &KeyDownEvent, window, cx| {
        let handled = if is_vba_workspace_key(&event.keystroke) {
            this.focus_handle.focus(window, cx);
            true
        } else if is_vba_definition_key(&event.keystroke) {
            this.jump_to_inspected_definition(window, cx);
            true
        } else if is_vba_format_key(&event.keystroke) {
            this.format_vba_code(window, cx);
            true
        } else if is_vba_wrap_key(&event.keystroke) {
            this.toggle_inspected_vba_wrap(window, cx);
            true
        } else if is_vba_immediate_key(&event.keystroke) {
            this.focus_inspected_output(window, cx);
            true
        } else if project_search::is_shortcut(&event.keystroke) {
            this.focus_vba_project_search(window, cx);
            true
        } else {
            this.inspected_debug_shortcut(&event.keystroke, window, cx)
        };
        if handled {
            window.prevent_default();
            cx.stop_propagation();
        }
    }))
}

pub(super) fn toolbar(
    panel: &super::VbaInspector,
    read_only: bool,
    cx: &mut Context<SlideEditor>,
) -> Div {
    let module = &panel.modules[panel.selected];
    let usable = !cfg!(target_family = "wasm") && !read_only;
    let mut row = div().flex().flex_wrap().gap_2().child(
        action_button("vba-inspector-breakpoint")
            .label(text("xlsx.vba-debug-toggle-breakpoint"))
            .disabled(!usable || !matches!(module.kind, ModuleKind::Standard | ModuleKind::Class))
            .on_click(cx.listener(|this, _, window, cx| {
                this.edit_inspected_breakpoints(false, window, cx)
            })),
    );
    if let Some(run) = &panel.debug_run {
        row = row.children(debugger::watch_button(
            run,
            "vba-inspector-watch",
            |editor, name, cx| {
                if let Some(run) = editor
                    .wb_mut()
                    .panels
                    .vba_inspector
                    .as_mut()
                    .and_then(|panel| panel.debug_run.as_mut())
                    && run.set_watch(name)
                {
                    cx.notify();
                }
            },
            cx,
        ));
        for (id, label, action) in debugger::ACTIONS {
            row = row.child(
                action_button(id)
                    .label(text(label))
                    .disabled(!run.paused && action != DebugAction::Stop)
                    .on_click(cx.listener(move |this, _, window, cx| {
                        if action == DebugAction::Stop && input_is_picking(this) {
                            this.finish_sheet_range_pick(true, window, cx);
                        }
                        this.control_inspected_debugger(action, cx)
                    })),
            );
        }
        for (id, label, navigation) in debugger::NAVIGATION {
            row = row.child(
                action_button(id)
                    .label(text(label))
                    .disabled(run.location(navigation).is_none())
                    .on_click(cx.listener(move |this, _, window, cx| {
                        this.navigate_inspected_debugger(navigation, window, cx);
                    })),
            );
        }
        let frames: Vec<_> = run.stack_menu().collect();
        if !frames.is_empty() {
            let owner = cx.entity().downgrade();
            row = row.child(
                action_button("vba-inspector-call-stack")
                    .label(text("xlsx.vba-debug-call-stack"))
                    .dropdown_menu(move |menu, window, cx| {
                        let items: Vec<_> = frames
                            .iter()
                            .map(|(label, navigation)| {
                                let navigation = *navigation;
                                MenuItem::new("vba-inspector-frame", label.clone())
                                    .on(move |this, window, cx| {
                                        this.navigate_inspected_debugger(navigation, window, cx);
                                    })
                                    .into()
                            })
                            .collect();
                        fill_menu(menu.min_w(px(180.)), &items, &owner, window, cx)
                    }),
            );
        }
        row = row.child(
            action_button("vba-inspector-debug-run-to-cursor")
                .label(text("xlsx.vba-debug-run-to-cursor"))
                .disabled(!run.paused)
                .on_click(cx.listener(|this, _, window, cx| {
                    this.run_inspected_to_cursor(window, cx);
                })),
        );
        row = row.child(
            action_button("vba-inspector-debug-set-next")
                .label(text("xlsx.vba-debug-set-next"))
                .disabled(
                    !run.paused
                        || run.paused_module.as_deref() != Some(&module.name.to_lowercase()),
                )
                .on_click(cx.listener(|this, _, _, cx| {
                    this.set_inspected_next_statement(cx);
                })),
        );
    } else {
        row = row.child(
            action_button("vba-inspector-debug")
                .label(text("xlsx.vba-debug-copy"))
                .disabled(!usable || module.kind != ModuleKind::Standard)
                .on_click(cx.listener(|this, _, window, cx| {
                    this.start_inspected_debugger(debugger::Launch::Step, window, cx)
                })),
        );
    }
    row
}

#[cfg(test)]
mod tests {
    use super::{
        Arc, DebugAction, DebugMessage, Document, Module, ModuleKind, ReferenceBindings, debugger,
        project_loader,
    };
    use std::time::Duration;

    #[test]
    fn vba_inspector_debugger_run_to_cursor_matches_only_the_selected_module() {
        let module = |name: &str, source: &str| Module {
            code_page: 1252,
            compiler_constants: Arc::default(),
            name: name.into(),
            kind: ModuleKind::Standard,
            source: source.into(),
            draft: None,
            read_only: false,
            design: None,
            form_objects: None,
        };
        let modules = [
            module(
                "Runner",
                "Sub Main()\n    Support.WriteProbe\n    Debug.Print \"runner\"\nEnd Sub",
            ),
            module(
                "Support",
                "Public Sub WriteProbe()\n    Range(\"A1\") = 7\n    Debug.Print \"support\"\nEnd Sub",
            ),
        ];
        let original = Document::new(ibis_formats::blank(ibis_formats::Kind::Workbook));
        let sheet = original.presentation().slides[0].id;
        for launch in [
            debugger::Launch::Step,
            debugger::Launch::RunToLine(Some("runner".into()), 3),
        ] {
            let started_at_entry = matches!(launch, debugger::Launch::Step);
            let breakpoints = debugger::Breakpoints::default();
            let (mut run, updates) = debugger::start_project(
                Document::new(original.presentation().clone()),
                sheet,
                None,
                "Main".into(),
                Arc::clone(&breakpoints),
                launch,
                project_loader(&modules, 0, Vec::new(), Default::default()),
            )
            .unwrap();
            let next = || updates.recv_timeout(Duration::from_secs(5)).unwrap();
            if started_at_entry {
                assert!(matches!(next(), DebugMessage::Paused { range, .. } if range.line == 2));
                run.paused = true;
                assert!(run.run_to_line(Some("runner".into()), 3));
            }
            assert!(matches!(
                next(),
                DebugMessage::Paused { range, module: Some(module), .. }
                    if range.line == 3 && module == "runner"
            ));
            assert!(breakpoints.lock().unwrap().is_empty());
            run.paused = true;
            assert!(run.control(DebugAction::Continue));
            assert!(
                matches!(next(), DebugMessage::Finished(Ok(output)) if output == "support\nrunner")
            );
        }
        let original_sheet =
            ibis_doc_model::sheet_calc::sheet_of_slide(&original.presentation().slides[0]).unwrap();
        assert!(original_sheet.cell(0, 0).is_none());
        assert_eq!(original.undo_len(), 0);
    }

    #[test]
    fn vba_inspector_debugger_breaks_in_qualified_modules_with_drafts() {
        let module = |name: &str, source: &str| Module {
            code_page: 1252,
            compiler_constants: Arc::default(),
            name: name.into(),
            kind: ModuleKind::Standard,
            source: source.into(),
            draft: None,
            read_only: false,
            design: None,
            form_objects: None,
        };
        let modules = [
            module(
                "Runner",
                "Option Explicit\nConst ProbeInput As Long = ImportedStart + 1\nSub Main()\n    Debug.Print Support.Compute(ProbeInput)\n    Debug.Print \"skip me\"\n    Debug.Print \"complete\"\nEnd Sub",
            ),
            Module {
                draft: Some(
                    "Public Function Compute(ByVal inputValue As VendorModes.Mode) As Mode\n    Range(\"A1\") = inputValue\n    Compute = Range(\"A1\").Value2 * VendorModes.Factor\nEnd Function"
                        .into(),
                ),
                ..module("Support", "Public Function Compute(inputValue)\nCompute = 0\nEnd Function")
            },
        ];
        let original = Document::new(ibis_formats::blank(ibis_formats::Kind::Workbook));
        let sheet = original.presentation().slides[0].id;
        let constants = Arc::new(
            [
                ("importedstart".into(), 20),
                ("vendormodes.factor".into(), 2),
            ]
            .into(),
        );
        let breakpoints = debugger::Breakpoints::default();
        breakpoints
            .lock()
            .unwrap()
            .entry("support".into())
            .or_default()
            .insert(3);
        let (mut run, updates) = debugger::start_project(
            Document::new(original.presentation().clone()),
            sheet,
            None,
            "Main".into(),
            breakpoints,
            debugger::Launch::Step,
            project_loader(
                &modules,
                0,
                Vec::new(),
                ReferenceBindings {
                    longs: constants,
                    enums: Arc::new(["vendormodes.mode".into(), "mode".into()].into()),
                },
            ),
        )
        .unwrap();
        let next = || updates.recv_timeout(Duration::from_secs(5)).unwrap();
        assert!(matches!(
            next(),
            DebugMessage::Paused { range, module: Some(module), .. }
                if range.line == 4 && module == "runner"
        ));
        run.paused = true;
        assert!(run.control(DebugAction::Continue));
        let stop = next();
        let DebugMessage::Paused {
            range,
            module,
            locals,
            call_stack,
            ..
        } = stop
        else {
            panic!("expected to stop in the workbook's Support module, received {stop:?}");
        };
        assert_eq!(module.as_deref(), Some("support"));
        assert_eq!(range.line, 3);
        let [root, child] = call_stack.as_slice() else {
            panic!("expected Main to call Compute, got {call_stack:?}");
        };
        assert_eq!(root.module.as_deref(), Some("runner"));
        assert_eq!(root.procedure, "main");
        assert_eq!(root.call_site, None);
        assert_eq!(child.module.as_deref(), Some("support"));
        assert_eq!(child.procedure, "compute");
        assert_eq!(child.call_site.map(|site| site.line), Some(4));
        assert!(
            locals
                .iter()
                .any(|local| local.name == "inputvalue" && local.value == "21")
        );
        run.remember_stop(module.as_deref(), range, &call_stack);
        assert_eq!(
            run.location(debugger::Navigation::Execution),
            Some((Some("support"), range))
        );
        assert!(matches!(
            run.location(debugger::Navigation::Caller),
            Some((Some("runner"), site)) if site.line == 4
        ));
        assert!(run.control(DebugAction::StepOut));
        assert!(run.location(debugger::Navigation::Caller).is_none());
        assert!(matches!(
            next(),
            DebugMessage::Paused { range, module: Some(module), call_stack, .. }
                if range.line == 5 && module == "runner" && call_stack.len() == 1
        ));
        run.paused = true;
        assert!(run.control(DebugAction::SetNextStatement { line: 10 }));
        assert!(matches!(
            next(),
            DebugMessage::Paused { range, rejected_line: Some(10), .. } if range.line == 5
        ));
        run.paused = true;
        assert!(run.control(DebugAction::SetNextStatement { line: 6 }));
        assert!(matches!(next(), DebugMessage::Paused { range, .. } if range.line == 6));
        run.paused = true;
        assert!(run.control(DebugAction::Continue));
        assert!(matches!(next(), DebugMessage::Finished(Ok(output)) if output == "42\ncomplete"));
        let sheet =
            ibis_doc_model::sheet_calc::sheet_of_slide(&original.presentation().slides[0]).unwrap();
        assert!(sheet.cell(0, 0).is_none());
        assert_eq!(original.undo_len(), 0);
    }
}
