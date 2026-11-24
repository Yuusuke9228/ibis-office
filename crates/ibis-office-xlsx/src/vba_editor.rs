// SPDX-License-Identifier: AGPL-3.0-only
// Additional terms under AGPL-3.0 section 7(b): see NOTICE.

//! Edit and explicitly run an in-memory macro against the current worksheet.

use std::path::Path;
use std::rc::Rc;

use gpui_kit::component::Disableable as _;
use gpui_kit::component::input::{Editor, EditorState, InputState, Textarea, TextareaState};
use gpui_kit::component::v_flex;
use gpui_kit::*;

use crate::ext::*;
use crate::shell::chrome::{
    ActionButtonKind, ActionDefinition, SidebarPanel, action_bar, action_button, text_field,
};
use crate::shell::editor::SlideEditor;
use crate::shell::i18n::text;
use crate::vba_host::WorkbookMacro;
use crate::vba_inspector::{completion::EditorCompletions, format_execution_trace, formatting};

pub(crate) struct VbaEditor {
    pub(crate) open: bool,
    source: Entity<EditorState>,
    completions: Rc<EditorCompletions>,
    procedure: Entity<InputState>,
    output: Entity<TextareaState>,
    trace_display: bool,
    loaded: Option<(SharedString, WorkbookMacro)>,
}

impl VbaEditor {
    fn new(window: &mut Window, cx: &mut Context<SlideEditor>) -> Self {
        let completions = Rc::new(EditorCompletions::default());
        let source = cx.new(|cx| {
            let mut editor = EditorState::new(window, cx)
                .language("vba")
                .soft_wrap(false)
                .line_number(true);
            completions.install(&mut editor, cx);
            editor.set_value("Sub Main()\n    \nEnd Sub", window, cx);
            editor
        });
        let procedure = cx.new(|cx| {
            let mut input = InputState::new(window, cx);
            input.set_value("Main", window, cx);
            input
        });
        Self {
            open: false,
            source,
            completions,
            procedure,
            output: cx.new(|cx| TextareaState::new(window, cx)),
            trace_display: false,
            loaded: None,
        }
    }
}

#[ibis_office_macros::editor_ext(VbaEditorExt)]
impl SlideEditor {
    pub(crate) fn open_vba_editor(&mut self, window: &mut Window, cx: &mut Context<Self>) {
        self.commit_cell_edit(cx);
        self.begin_sheet_settings();
        let panel = self
            .wb_mut()
            .panels
            .vba
            .get_or_insert_with(|| VbaEditor::new(window, cx));
        panel.open = true;
        self.sidebar_open = true;
        cx.notify();
    }

    fn format_vba_draft(&self, window: &mut Window, cx: &mut Context<Self>) {
        let Some(panel) = self
            .sheet_state()
            .and_then(|state| state.panels.vba.as_ref())
        else {
            return;
        };
        if self.is_read_only() {
            return;
        }
        let before = panel.source.read(cx).value();
        match formatting::format_source(&before) {
            Ok(after) if after != before.as_str() => panel.source.update(cx, |editor, cx| {
                editor.replace_all(after, window, cx);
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
        let message = match WorkbookMacro::load(&source) {
            Ok(_) => text("xlsx.vba-project-check-passed").to_string(),
            Err(error) => error.to_string(),
        };
        panel
            .output
            .update(cx, |output, cx| output.set_value(message, window, cx));
    }

    fn save_vba_draft_as_xlsm(&mut self, window: &mut Window, cx: &mut Context<Self>) {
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
        let destination = cx.prompt_for_new_path(directory, Some(&format!("{name}-VBA.xlsm")));
        cx.spawn_in(window, async move |_, cx| {
            let Ok(Ok(Some(path))) = destination.await else {
                return;
            };
            let result = cx
                .background_executor()
                .spawn(async move {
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

    fn run_vba_draft(&mut self, tracing: bool, window: &mut Window, cx: &mut Context<Self>) {
        let read_only = self.is_read_only();
        let Some(panel) = self
            .sheet_state_mut()
            .and_then(|state| state.panels.vba.as_mut())
        else {
            return;
        };
        if !panel.open {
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
                project.set_tracing(tracing);
                let result = project.invoke(
                    &mut self.document,
                    self.current_slide,
                    procedure.trim(),
                    &[],
                );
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
        let source = panel.source.clone();
        let completions = panel.completions.clone();
        let body = v_flex()
            .w_full()
            .min_w_0()
            .gap_2()
            .px_4()
            .py_2()
            .child(div().text_sm().child(text("xlsx.vba-draft")))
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
                            .on_click({
                                let source = source.clone();
                                move |_, window, cx| {
                                    source.update(cx, |editor, cx| {
                                        completions.present(editor, window, cx)
                                    })
                                }
                            }),
                    )
                    .child(
                        action_button("vba-draft-search")
                            .label(text("xlsx.vba-find-code"))
                            .on_click(move |_, window, cx| {
                                source.update(cx, |editor, cx| {
                                    editor.focus(window, cx);
                                    editor.open_search(false, cx);
                                })
                            }),
                    ),
            )
            .child(
                Editor::new(&panel.source)
                    .aria_label(text("xlsx.vba-source"))
                    .readonly(read_only)
                    .h(px(260.)),
            )
            .child(div().text_sm().child(text("xlsx.vba-procedure")))
            .child(text_field(&panel.procedure).full_width())
            .child(div().text_sm().child(text("xlsx.vba-output")))
            .child(
                Textarea::new(&panel.output)
                    .aria_label(text("xlsx.vba-output"))
                    .readonly(true)
                    .h(px(if panel.trace_display { 180. } else { 94. })),
            );
        let actions = action_bar()
            .action(
                ActionDefinition::new("vba-run", "", ActionButtonKind::Primary)
                    .label(text("_xlsx.run"))
                    .no_submit()
                    .disabled(read_only)
                    .on_click(
                        cx.listener(|this, _, window, cx| this.run_vba_draft(false, window, cx)),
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
                    .on_click(cx.listener(|this, _, window, cx| this.format_vba_draft(window, cx))),
            )
            .action(
                ActionDefinition::new("vba-draft-check", "", ActionButtonKind::Normal)
                    .label(text("xlsx.vba-project-check"))
                    .no_submit()
                    .on_click(cx.listener(|this, _, window, cx| this.check_vba_draft(window, cx))),
            )
            .action(
                ActionDefinition::new("vba-draft-save", "", ActionButtonKind::Normal)
                    .label(text("xlsx.vba-save-project-copy"))
                    .no_submit()
                    .disabled(read_only || self.source.is_none())
                    .on_click(
                        cx.listener(|this, _, window, cx| this.save_vba_draft_as_xlsm(window, cx)),
                    ),
            )
            .action(
                ActionDefinition::new("vba-close", "", ActionButtonKind::Normal)
                    .label(text("_shell.close"))
                    .no_submit()
                    .on_click(cx.listener(|this, _, window, cx| this.close_dialog(window, cx))),
            );
        Some(SidebarPanel::with_footer(
            text("xlsx.vba-title"),
            body.into_any_element(),
            actions,
        ))
    }
}
