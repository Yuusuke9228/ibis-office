// SPDX-License-Identifier: AGPL-3.0-only

use std::sync::mpsc::Sender;

use gpui_kit::component::input::{InputEvent, InputState};
use gpui_kit::component::{h_flex, v_flex};
use gpui_kit::*;
use ibis_vba::InputBoxRequest;

use crate::ext::*;
use crate::shell::{
    chrome::{action_button, text_field},
    editor::SlideEditor,
    i18n::text,
};

type Reply = fn(&mut SlideEditor, bool, &mut Window, &mut Context<SlideEditor>);

pub(crate) struct Prompt {
    title: SharedString,
    message: SharedString,
    value: Entity<InputState>,
    select_range: bool,
    response: Sender<Option<String>>,
    _submission: Subscription,
}

impl Prompt {
    pub(crate) fn new(
        request: InputBoxRequest,
        select_range: bool,
        response: Sender<Option<String>>,
        reply: Reply,
        window: &mut Window,
        cx: &mut Context<SlideEditor>,
    ) -> Self {
        let value = cx.new(|cx| InputState::new(window, cx).default_value(request.default_text));
        let submission = cx.subscribe_in(&value, window, move |editor, _, event, window, cx| {
            if matches!(event, InputEvent::PressEnter { .. }) {
                reply(editor, true, window, cx);
            }
        });
        value.update(cx, |input, cx| {
            input.focus(window, cx);
            input.select_all(window, cx);
        });
        Self {
            title: request
                .title
                .map_or_else(|| "ibisOffice".into(), SharedString::from),
            message: request.prompt.into(),
            value,
            select_range,
            response,
            _submission: submission,
        }
    }

    pub(crate) fn respond(self, submit: bool, cx: &App) {
        let result = submit.then(|| self.value.read(cx).value().to_string());
        let _ = self.response.send(result);
    }

    pub(crate) fn is_picking(&self, editor: &SlideEditor) -> bool {
        self.select_range && editor.is_sheet_range_pick_target(&self.value)
    }

    pub(crate) fn render(&self, reply: Reply, cx: &mut Context<SlideEditor>) -> AnyElement {
        let mut field = h_flex().gap_2().child(
            div()
                .min_w_0()
                .flex_1()
                .child(text_field(&self.value).full_width()),
        );
        if self.select_range {
            let value = self.value.clone();
            field = field.child(
                action_button("vba-inputbox-select-range")
                    .label(text("xlsx.range-field.pick"))
                    .on_click(cx.listener(move |editor, _, window, cx| {
                        editor.start_sheet_range_pick(value.clone(), window, cx);
                    })),
            );
        }
        v_flex()
            .gap_2()
            .child(
                div()
                    .font_weight(FontWeight::SEMIBOLD)
                    .child(self.title.clone()),
            )
            .child(self.message.clone())
            .child(field)
            .child(
                h_flex()
                    .gap_2()
                    .child(
                        action_button("vba-inputbox-ok")
                            .label(text("shell.action.ok"))
                            .on_click(cx.listener(move |editor, _, window, cx| {
                                reply(editor, true, window, cx);
                            })),
                    )
                    .child(
                        action_button("vba-inputbox-cancel")
                            .label(text("_shell.cancel"))
                            .on_click(cx.listener(move |editor, _, window, cx| {
                                reply(editor, false, window, cx);
                            })),
                    ),
            )
            .capture_key_down(
                cx.listener(move |editor, event: &KeyDownEvent, window, cx| {
                    if event.keystroke.key == "escape" {
                        reply(editor, false, window, cx);
                        window.prevent_default();
                        cx.stop_propagation();
                    }
                }),
            )
            .into_any_element()
    }
}
