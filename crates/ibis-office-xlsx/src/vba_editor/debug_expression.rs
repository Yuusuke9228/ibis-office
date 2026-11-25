// SPDX-License-Identifier: AGPL-3.0-only
// Additional terms under AGPL-3.0 section 7(b): see NOTICE.

use gpui_kit::component::input::{InputEvent, InputState};
use gpui_kit::*;

use super::debugger::DebugRun;
use crate::shell::{
    chrome::{action_button, text_field},
    editor::SlideEditor,
    i18n::text,
};

type Submit = fn(&mut SlideEditor, bool, &mut Context<SlideEditor>);

pub(crate) struct ExpressionInput {
    input: Entity<InputState>,
    result: Option<SharedString>,
    _submission: Subscription,
}

impl ExpressionInput {
    pub(crate) fn new(window: &mut Window, cx: &mut Context<SlideEditor>, submit: Submit) -> Self {
        let input =
            cx.new(|cx| InputState::new(window, cx).placeholder(text("xlsx.vba-debug-expression")));
        let submission = cx.subscribe_in(&input, window, move |editor, _, event, _, cx| {
            if matches!(event, InputEvent::PressEnter { .. }) {
                submit(editor, false, cx);
            }
        });
        Self {
            input,
            result: None,
            _submission: submission,
        }
    }

    pub(crate) fn focus(&self, window: &mut Window, cx: &mut Context<SlideEditor>) {
        self.input.update(cx, |input, cx| input.focus(window, cx));
    }

    pub(crate) fn render(&self, cx: &mut Context<SlideEditor>, submit: Submit) -> Div {
        div()
            .flex()
            .flex_col()
            .gap_2()
            .child(
                div()
                    .flex()
                    .gap_2()
                    .child(
                        div()
                            .min_w_0()
                            .flex_1()
                            .child(text_field(&self.input).full_width()),
                    )
                    .child(
                        action_button("vba-evaluate-expression")
                            .label(text("xlsx.vba-debug-evaluate-expression"))
                            .on_click(
                                cx.listener(move |editor, _, _, cx| submit(editor, false, cx)),
                            ),
                    )
                    .child(
                        action_button("vba-run-until-expression")
                            .label(text("xlsx.vba-debug-run-until-expression"))
                            .on_click(
                                cx.listener(move |editor, _, _, cx| submit(editor, true, cx)),
                            ),
                    ),
            )
            .children(self.result.clone().map(|result| div().child(result)))
    }
    pub(crate) fn submit(
        &mut self,
        run: &mut DebugRun,
        until: bool,
        cx: &mut Context<SlideEditor>,
    ) {
        let source = self.input.read(cx).value();
        let source = source.trim();
        if source.is_empty() {
            return;
        }
        if source.len() > 4096 {
            self.result = Some(text("xlsx.vba-debug-expression-too-long"));
            cx.notify();
            return;
        }
        let sent = if until {
            run.run_until(source.to_owned())
        } else {
            run.evaluate(source.to_owned())
        };
        if sent {
            self.result = None;
            cx.notify();
        }
    }

    pub(crate) fn clear_result(&mut self) {
        self.result = None;
    }

    pub(crate) fn record_result(&mut self, source: String, result: Result<String, String>) {
        self.result = Some(
            match result {
                Ok(value) => format!("{source} = {value}"),
                Err(error) => error,
            }
            .into(),
        );
    }
}
