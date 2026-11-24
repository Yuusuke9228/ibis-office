// SPDX-License-Identifier: AGPL-3.0-only

use std::sync::{Arc, mpsc::TryRecvError};

use gpui_kit::component::Disableable as _;
use gpui_kit::component::input::RopeExt as _;
use gpui_kit::*;
use ibis_doc_model::Document;
use ibis_vba::{AutomationClass, DebugAction};

use super::{CompilerConstants, Module, ModuleKind, compile_workbook_module, module_source};
use crate::ext::*;
use crate::shell::{
    chrome::action_button,
    editor::SlideEditor,
    i18n::{format, text},
};
use crate::vba_editor::debugger::{self, DebugMessage};

fn project_loader(
    modules: &[Module],
    index: usize,
    automation: Vec<AutomationClass>,
) -> impl FnOnce() -> Result<crate::vba_host::WorkbookMacro, String> + Send + 'static {
    let drafts: Vec<(String, ModuleKind, String, CompilerConstants)> = modules
        .iter()
        .map(|module| {
            (
                module.name.clone(),
                module.kind,
                module_source(module).to_owned(),
                Arc::clone(&module.compiler_constants),
            )
        })
        .collect();
    move || {
        let modules: Vec<_> = drafts
            .into_iter()
            .map(|(name, kind, source, compiler_constants)| Module {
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
        compile_workbook_module(&modules, index, &automation)
    }
}

#[ibis_office_macros::editor_ext(VbaInspectorDebugExt)]
impl SlideEditor {
    fn start_inspected_debugger(&mut self, window: &mut Window, cx: &mut Context<Self>) {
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
        let loader = project_loader(&panel.modules, panel.selected, panel.automation.clone());
        let (run, updates) = match debugger::start_project(
            document,
            sheet,
            selection,
            procedure,
            Arc::clone(&panel.breakpoints),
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
                            } => {
                                run.paused = true;
                                run.paused_module =
                                    module.as_ref().map(|module| module.to_lowercase());
                                if let Some(index) = run.paused_module.as_ref().and_then(|module| {
                                    panel.modules.iter().position(|candidate| {
                                        candidate.name.to_lowercase() == *module
                                    })
                                }) {
                                    if panel.selected != index {
                                        panel.select_module(index, window, cx);
                                    }
                                    panel.code.update(cx, |editor, cx| {
                                        let position =
                                            editor.text().offset_to_position(range.start);
                                        editor.set_cursor_position(position, window, cx);
                                    });
                                }
                                debugger::pause_output(
                                    range,
                                    module.as_deref(),
                                    &procedure,
                                    locals,
                                    truncated,
                                    rejected_line,
                                )
                            }
                            DebugMessage::Finished(result) => {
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
        if let Some(run) = self
            .wb_mut()
            .panels
            .vba_inspector
            .as_mut()
            .and_then(|panel| panel.debug_run.as_mut())
            && run.control(action)
        {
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

    fn toggle_inspected_breakpoint(&mut self, window: &mut Window, cx: &mut Context<Self>) {
        let Some(panel) = self.wb_mut().panels.vba_inspector.as_mut() else {
            return;
        };
        panel.store_draft(cx);
        let Some(module) = panel.modules.get(panel.selected) else {
            return;
        };
        if !matches!(module.kind, ModuleKind::Standard | ModuleKind::Class) {
            return;
        }
        let line = panel.code.read(cx).cursor_position().line + 1;
        let Ok(mut modules) = panel.breakpoints.lock() else {
            return;
        };
        let lines = modules.entry(module.name.to_lowercase()).or_default();
        if !lines.remove(&line) {
            lines.insert(line);
        }
        let list = lines
            .iter()
            .map(u32::to_string)
            .collect::<Vec<_>>()
            .join(", ");
        let message = format("xlsx.vba-debug-breakpoints", &[("lines", &list)]);
        panel
            .output
            .update(cx, |output, cx| output.set_value(message, window, cx));
    }
}

pub(super) fn code_container(cx: &mut Context<SlideEditor>) -> Div {
    div().on_key_down(cx.listener(|this, event: &KeyDownEvent, _, cx| {
        if debugger::set_next_shortcut(event) && this.set_inspected_next_statement(cx) {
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
            .on_click(
                cx.listener(|this, _, window, cx| this.toggle_inspected_breakpoint(window, cx)),
            ),
    );
    if let Some(run) = &panel.debug_run {
        for (id, label, action) in debugger::ACTIONS {
            row = row.child(
                action_button(id)
                    .label(text(label))
                    .disabled(!run.paused && action != DebugAction::Stop)
                    .on_click(cx.listener(move |this, _, _, cx| {
                        this.control_inspected_debugger(action, cx)
                    })),
            );
        }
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
                .on_click(
                    cx.listener(|this, _, window, cx| this.start_inspected_debugger(window, cx)),
                ),
        );
    }
    row
}

#[cfg(test)]
mod tests {
    use super::{
        Arc, DebugAction, DebugMessage, Document, Module, ModuleKind, debugger, project_loader,
    };
    use std::time::Duration;

    #[test]
    fn vba_inspector_debugger_breaks_in_qualified_modules_with_drafts() {
        let module = |name: &str, source: &str| Module {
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
                "Sub Main()\n    Debug.Print Support.Compute(21)\n    Debug.Print \"skip me\"\n    Debug.Print \"complete\"\nEnd Sub",
            ),
            Module {
                draft: Some(
                    "Public Function Compute(ByVal inputValue As Long) As Long\n    Range(\"A1\") = inputValue\n    Compute = Range(\"A1\").Value2 * 2\nEnd Function"
                        .into(),
                ),
                ..module("Support", "Public Function Compute(inputValue)\nCompute = 0\nEnd Function")
            },
        ];
        let original = Document::new(ibis_formats::blank(ibis_formats::Kind::Workbook));
        let sheet = original.presentation().slides[0].id;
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
            project_loader(&modules, 0, Vec::new()),
        )
        .unwrap();
        let next = || updates.recv_timeout(Duration::from_secs(5)).unwrap();
        assert!(matches!(
            next(),
            DebugMessage::Paused { range, module: Some(module), .. }
                if range.line == 2 && module == "runner"
        ));
        run.paused = true;
        assert!(run.control(DebugAction::Continue));
        let stop = next();
        let DebugMessage::Paused {
            range,
            module,
            locals,
            ..
        } = stop
        else {
            panic!("expected to stop in the workbook's Support module, received {stop:?}");
        };
        assert_eq!(module.as_deref(), Some("support"));
        assert_eq!(range.line, 3);
        assert!(
            locals
                .iter()
                .any(|local| local.name == "inputvalue" && local.value == "21")
        );
        run.paused = true;
        assert!(run.control(DebugAction::StepOut));
        assert!(matches!(
            next(),
            DebugMessage::Paused { range, module: Some(module), .. }
                if range.line == 3 && module == "runner"
        ));
        run.paused = true;
        assert!(run.control(DebugAction::SetNextStatement { line: 10 }));
        assert!(matches!(
            next(),
            DebugMessage::Paused { range, rejected_line: Some(10), .. } if range.line == 3
        ));
        run.paused = true;
        assert!(run.control(DebugAction::SetNextStatement { line: 4 }));
        assert!(matches!(next(), DebugMessage::Paused { range, .. } if range.line == 4));
        run.paused = true;
        assert!(run.control(DebugAction::Continue));
        assert!(matches!(next(), DebugMessage::Finished(Ok(output)) if output == "42\ncomplete"));
        let sheet =
            ibis_doc_model::sheet_calc::sheet_of_slide(&original.presentation().slides[0]).unwrap();
        assert!(sheet.cell(0, 0).is_none());
        assert_eq!(original.undo_len(), 0);
    }
}
