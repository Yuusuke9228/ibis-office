// SPDX-License-Identifier: AGPL-3.0-only
// Additional terms under AGPL-3.0 section 7(b): see NOTICE.

//! Edit and explicitly run an in-memory macro against the current worksheet.

use gpui_kit::component::input::{Editor, EditorState, InputState, Textarea, TextareaState};
use gpui_kit::component::v_flex;
use gpui_kit::*;

use crate::ext::*;
use crate::shell::chrome::{
    ActionButtonKind, ActionDefinition, SidebarPanel, action_bar, text_field,
};
use crate::shell::editor::SlideEditor;
use crate::shell::i18n::text;
use crate::vba_host::run_workbook_macro;

pub(crate) struct VbaEditor {
    pub(crate) open: bool,
    source: Entity<EditorState>,
    procedure: Entity<InputState>,
    output: Entity<TextareaState>,
}

impl VbaEditor {
    fn new(window: &mut Window, cx: &mut Context<SlideEditor>) -> Self {
        let source = cx.new(|cx| {
            let mut editor = EditorState::new(window, cx)
                .soft_wrap(false)
                .line_number(true);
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
            procedure,
            output: cx.new(|cx| TextareaState::new(window, cx)),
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

    fn run_vba_draft(&mut self, window: &mut Window, cx: &mut Context<Self>) {
        let Some(panel) = self
            .sheet_state()
            .and_then(|state| state.panels.vba.as_ref())
        else {
            return;
        };
        if !panel.open {
            return;
        }
        let output = panel.output.clone();
        let source = panel.source.read(cx).value();
        let procedure = panel.procedure.read(cx).value();
        let message = if self.is_read_only() {
            text("xlsx.vba-read-only").to_string()
        } else {
            match run_workbook_macro(
                &mut self.document,
                self.current_slide,
                &source,
                procedure.trim(),
                &[],
            ) {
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
        output.update(cx, |output, cx| output.set_value(message, window, cx));
        cx.notify();
    }

    pub(crate) fn vba_editor_panel(&mut self, cx: &mut Context<Self>) -> Option<SidebarPanel> {
        let panel = self.sheet_state()?.panels.vba.as_ref()?;
        if !panel.open {
            return None;
        }
        let body = v_flex()
            .w_full()
            .min_w_0()
            .gap_2()
            .px_4()
            .py_2()
            .child(div().text_sm().child(text("xlsx.vba-draft")))
            .child(div().text_sm().child(text("xlsx.vba-source")))
            .child(
                Editor::new(&panel.source)
                    .aria_label(text("xlsx.vba-source"))
                    .h(px(260.)),
            )
            .child(div().text_sm().child(text("xlsx.vba-procedure")))
            .child(text_field(&panel.procedure).full_width())
            .child(div().text_sm().child(text("xlsx.vba-output")))
            .child(
                Textarea::new(&panel.output)
                    .aria_label(text("xlsx.vba-output"))
                    .readonly(true)
                    .h(px(94.)),
            );
        let actions = action_bar()
            .action(
                ActionDefinition::new("vba-run", "", ActionButtonKind::Primary)
                    .label(text("_xlsx.run"))
                    .no_submit()
                    .disabled(self.is_read_only())
                    .on_click(cx.listener(|this, _, window, cx| this.run_vba_draft(window, cx))),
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
