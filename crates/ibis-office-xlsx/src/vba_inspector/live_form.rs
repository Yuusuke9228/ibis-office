// SPDX-License-Identifier: AGPL-3.0-only

//! Preview a UserForm with an independent VBA session and live procedure handlers.

use gpui_kit::component::Disableable as _;
use gpui_kit::component::input::{Input, InputEvent, InputState};
use gpui_kit::component::v_flex;
use gpui_kit::*;

use crate::ext::*;
use crate::shell::chrome::{
    ActionButtonKind, ActionDefinition, SidebarPanel, action_bar, action_button,
};
use crate::shell::dialog::SubmitType;
use crate::shell::editor::SlideEditor;
use crate::shell::i18n::text;
use crate::vba_host::{ControlKind, RuntimeForm, WorkbookMacro};

pub(crate) struct LiveForm {
    model: RuntimeForm,
    runner: WorkbookMacro,
    worksheet: ibis_doc_model::SlideId,
    inputs: Vec<Option<Entity<InputState>>>,
    _subscriptions: Vec<Subscription>,
    message: String,
}

impl LiveForm {
    fn event(&mut self, document: &mut ibis_doc_model::Document, name: &str) -> Result<(), String> {
        if self.runner.has_procedure(name) {
            let result = self
                .runner
                .invoke_form(document, self.worksheet, name, &mut self.model)
                .map_err(|error| error.to_string())?;
            if !result.immediate_output.is_empty() {
                self.message = result.immediate_output.join("\n");
            }
        }
        Ok(())
    }

    fn close(
        &mut self,
        document: &mut ibis_doc_model::Document,
        mode: i16,
    ) -> Result<bool, String> {
        if self.runner.has_procedure("UserForm_QueryClose")
            && self
                .runner
                .invoke_form_query_close(document, self.worksheet, mode, &mut self.model)
                .map_err(|error| error.to_string())?
        {
            self.model.close_requested = false;
            return Ok(false);
        }
        self.event(document, "UserForm_Terminate")?;
        Ok(true)
    }
}

#[ibis_office_macros::editor_ext(LiveFormExt)]
impl SlideEditor {
    pub(crate) fn show_inspected_vba_form(&mut self, window: &mut Window, cx: &mut Context<Self>) {
        if self.is_read_only() {
            return;
        }
        let worksheet = self.current_slide;
        let Some(panel) = self.wb_mut().panels.vba_inspector.as_mut() else {
            return;
        };
        panel.store_draft(cx);
        let output = panel.output.clone();
        let module = &panel.modules[panel.selected];
        let design = match &module.design {
            Some(Ok(design)) => design,
            _ => return,
        };
        let model = design.instantiate(
            &module.name,
            module.form_objects.as_deref().unwrap_or_default(),
        );
        let runner = super::compile_workbook_module(&panel.modules, panel.selected);
        let (model, runner) = match (model, runner) {
            (Ok(model), Ok(runner)) => (model, runner),
            (Err(error), _) | (_, Err(error)) => {
                output.update(cx, |output, cx| output.set_value(error, window, cx));
                return;
            }
        };
        let mut live = LiveForm {
            model,
            runner,
            worksheet,
            inputs: Vec::new(),
            _subscriptions: Vec::new(),
            message: String::new(),
        };
        if let Err(error) = live
            .event(&mut self.document, "UserForm_Initialize")
            .and_then(|()| live.event(&mut self.document, "UserForm_Activate"))
        {
            output.update(cx, |output, cx| output.set_value(error, window, cx));
            return;
        }
        if live.model.close_requested {
            match live.close(&mut self.document, 1) {
                Ok(true) => return,
                Ok(false) => {}
                Err(error) => {
                    output.update(cx, |output, cx| output.set_value(error, window, cx));
                    return;
                }
            }
        }
        for (index, control) in live.model.controls.iter().enumerate() {
            let input = (control.kind == ControlKind::TextBox).then(|| {
                let input = cx.new(|cx| {
                    let mut state = InputState::new(window, cx);
                    state.set_value(control.value.as_str(), window, cx);
                    state
                });
                live._subscriptions.push(cx.subscribe_in(
                    &input,
                    window,
                    move |editor, input, event: &InputEvent, window, cx| {
                        if matches!(event, InputEvent::Change) {
                            let value = input.read(cx).value().to_string();
                            editor.inspected_vba_form_action(index, Some(value), window, cx);
                        }
                    },
                ));
                input
            });
            live.inputs.push(input);
        }
        if let Some(panel) = self.wb_mut().panels.vba_inspector.as_mut() {
            panel.live = Some(live);
        }
        self.sync_shape_formulas(cx);
        self.sync_peers(cx);
        cx.notify();
    }

    fn inspected_vba_form_action(
        &mut self,
        index: usize,
        input: Option<String>,
        window: &mut Window,
        cx: &mut Context<Self>,
    ) {
        let Some(mut form) = self
            .wb_mut()
            .panels
            .vba_inspector
            .as_mut()
            .and_then(|panel| panel.live.take())
        else {
            return;
        };
        let mut close = false;
        if let Some(control) = form.model.controls.get_mut(index)
            && control.enabled
            && control.visible
        {
            let event = if let Some(value) = input {
                control.value = value;
                format!("{}_Change", control.name)
            } else {
                format!("{}_Click", control.name)
            };
            let result = form.event(&mut self.document, &event).and_then(|()| {
                if form.model.close_requested {
                    form.close(&mut self.document, 1)
                } else {
                    Ok(false)
                }
            });
            match result {
                Ok(should_close) => close = should_close,
                Err(error) => form.message = error,
            }
        }
        self.return_form(form, close, window, cx);
    }

    pub(crate) fn close_inspected_vba_form(&mut self, window: &mut Window, cx: &mut Context<Self>) {
        let Some(mut form) = self
            .wb_mut()
            .panels
            .vba_inspector
            .as_mut()
            .and_then(|panel| panel.live.take())
        else {
            return;
        };
        let close = match form.close(&mut self.document, 0) {
            Ok(close) => close,
            Err(error) => {
                form.message = error;
                false
            }
        };
        self.return_form(form, close, window, cx);
    }

    fn return_form(
        &mut self,
        form: LiveForm,
        close: bool,
        window: &mut Window,
        cx: &mut Context<Self>,
    ) {
        if let Some(panel) = self.wb_mut().panels.vba_inspector.as_mut() {
            if close {
                panel
                    .output
                    .update(cx, |output, cx| output.set_value(form.message, window, cx));
            } else {
                for (control, input) in form.model.controls.iter().zip(&form.inputs) {
                    if let Some(input) = input
                        && input.read(cx).value().as_str() != control.value
                    {
                        input.update(cx, |input, cx| {
                            input.set_value(control.value.as_str(), window, cx)
                        });
                    }
                }
                panel.live = Some(form);
            }
        }
        self.sync_shape_formulas(cx);
        self.sync_peers(cx);
        cx.notify();
    }
}

pub(super) fn panel(form: &LiveForm, cx: &mut Context<SlideEditor>) -> SidebarPanel {
    let points = |value: f64| px((value * 4. / 3.) as f32);
    let mut surface = div()
        .relative()
        .overflow_hidden()
        .w(points(form.model.width.clamp(60., 720.)))
        .h(points(form.model.height.clamp(30., 800.)));
    for (index, control) in form.model.controls.iter().enumerate() {
        if !control.visible {
            continue;
        }
        let child = match control.kind {
            ControlKind::Label => div().child(control.caption.clone()).into_any_element(),
            ControlKind::Button => action_button(("vba-form-command", index))
                .label(control.caption.clone())
                .disabled(!control.enabled)
                .w_full()
                .h_full()
                .on_click(cx.listener(move |editor, _, window, cx| {
                    editor.inspected_vba_form_action(index, None, window, cx);
                }))
                .into_any_element(),
            ControlKind::TextBox => {
                let Some(input) = form.inputs[index].as_ref() else {
                    continue;
                };
                Input::new(input)
                    .disabled(!control.enabled)
                    .aria_label(control.name.clone())
                    .into_any_element()
            }
        };
        surface = surface.child(
            div()
                .absolute()
                .top(points(control.top))
                .left(points(control.left))
                .w(points(control.width.max(0.)))
                .h(points(control.height.max(0.)))
                .child(child),
        );
    }
    let body = v_flex()
        .gap_2()
        .child(surface)
        .children(crate::shell::chrome::panel_message(&form.message));
    SidebarPanel::with_footer(
        form.model.caption.clone(),
        body.into_any_element(),
        action_bar().action(
            ActionDefinition::new("vba-close-form", "", ActionButtonKind::Normal)
                .label(text("_shell.close"))
                .no_submit()
                .on_click(cx.listener(|editor, _, window, cx| {
                    editor.close_inspected_vba_form(window, cx);
                })),
        ),
    )
    .modal_named("vba_userform")
    .submit_type(SubmitType::None)
}
