// SPDX-License-Identifier: AGPL-3.0-only

use std::sync::mpsc::Sender;

use gpui_kit::component::button::ButtonVariants as _;
use gpui_kit::component::input::{InputEvent, InputState};
use gpui_kit::component::{ActiveTheme as _, h_flex, v_flex};
use gpui_kit::prelude::FluentBuilder as _;
use gpui_kit::*;
use ibis_vba::{HostError, InputBoxRequest, MessageBoxRequest, MessageBoxResult};

use crate::ext::*;
use crate::shell::{
    chrome::{action_button, icon, text_field},
    editor::SlideEditor,
    i18n::text,
};

type Reply = fn(&mut SlideEditor, bool, &mut Window, &mut Context<SlideEditor>);
type MessageReply = fn(&mut SlideEditor, MessageBoxResult, &mut Window, &mut Context<SlideEditor>);

pub(crate) struct Prompt {
    title: SharedString,
    message: SharedString,
    value: Entity<InputState>,
    select_range: bool,
    response: Sender<Option<String>>,
    _submission: Subscription,
}

#[derive(Debug)]
pub(crate) struct MessageOptions {
    choices: &'static [MessageBoxResult],
    default: MessageBoxResult,
    icon: Option<&'static str>,
    right_aligned: bool,
}

impl MessageOptions {
    pub(super) fn from_request(request: &MessageBoxRequest) -> Result<Self, HostError> {
        use MessageBoxResult::*;
        let style = request.style;
        if request.help_file.is_some() || style & 16_384 != 0 {
            return Err(HostError::new(
                5,
                "VBA MsgBox Help is unavailable in this host",
            ));
        }
        if style & (4_096 | 1_048_576) != 0 {
            return Err(HostError::new(
                5,
                "This VBA MsgBox modality or reading direction is unavailable",
            ));
        }
        let invalid = || HostError::new(5, "Invalid VBA MsgBox button style");
        if style & !(0x0f | 0xf0 | 0x300 | 65_536 | 524_288) != 0 {
            return Err(invalid());
        }
        let choices: &'static [MessageBoxResult] = match style & 0x0f {
            0 => &[Ok],
            1 => &[Ok, Cancel],
            2 => &[Abort, Retry, Ignore],
            3 => &[Yes, No, Cancel],
            4 => &[Yes, No],
            5 => &[Retry, Cancel],
            _ => return Err(invalid()),
        };
        let icon = match style & 0xf0 {
            0 => None,
            16 => Some("error"),
            32 => Some("help"),
            48 => Some("warning"),
            64 => Some("info"),
            _ => return Err(invalid()),
        };
        let default = choices
            .get(((style >> 8) & 3) as usize)
            .copied()
            .unwrap_or(choices[0]);
        Result::Ok(Self {
            choices,
            default,
            icon,
            right_aligned: style & 524_288 != 0,
        })
    }
}

pub(crate) struct MessagePrompt {
    title: SharedString,
    message: SharedString,
    options: MessageOptions,
    focus: FocusHandle,
    response: Sender<MessageBoxResult>,
}

impl MessagePrompt {
    pub(crate) fn new(
        request: MessageBoxRequest,
        options: MessageOptions,
        response: Sender<MessageBoxResult>,
        window: &mut Window,
        cx: &mut Context<SlideEditor>,
    ) -> Self {
        let focus = cx.focus_handle();
        focus.focus(window, cx);
        Self {
            title: request
                .title
                .map_or_else(|| "ibisOffice".into(), SharedString::from),
            message: request.prompt.into(),
            options,
            focus,
            response,
        }
    }

    pub(crate) fn respond(self, result: MessageBoxResult) {
        let _ = self.response.send(result);
    }

    pub(crate) fn render(&self, reply: MessageReply, cx: &mut Context<SlideEditor>) -> AnyElement {
        let default = self.options.default;
        let cancel = self.options.choices.contains(&MessageBoxResult::Cancel);
        let buttons = self
            .options
            .choices
            .iter()
            .map(|&choice| {
                use MessageBoxResult::*;
                let (id, label) = match choice {
                    Ok => ("vba-msgbox-ok", "shell.action.ok"),
                    Cancel => ("vba-msgbox-cancel", "_shell.cancel"),
                    Abort => ("vba-msgbox-abort", "xlsx.vba-message-abort"),
                    Retry => ("vba-msgbox-retry", "xlsx.vba-message-retry"),
                    Ignore => ("vba-msgbox-ignore", "xlsx.vba-message-ignore"),
                    Yes => ("vba-msgbox-yes", "shell.action.yes"),
                    No => ("vba-msgbox-no", "shell.action.no"),
                };
                let button = action_button(id).label(text(label)).on_click(
                    cx.listener(move |editor, _, window, cx| reply(editor, choice, window, cx)),
                );
                if choice == default {
                    button.primary()
                } else {
                    button
                }
            })
            .collect::<Vec<_>>();
        let icon = self
            .options
            .icon
            .map(|name| icon(name, 20., cx.theme().foreground));
        v_flex()
            .id("vba-msgbox")
            .track_focus(&self.focus)
            .gap_2()
            .child(
                div()
                    .font_weight(FontWeight::SEMIBOLD)
                    .child(self.title.clone()),
            )
            .child(
                h_flex().gap_2().children(icon).child(
                    div()
                        .flex_1()
                        .when(self.options.right_aligned, |message| message.text_right())
                        .child(self.message.clone()),
                ),
            )
            .child(h_flex().gap_2().children(buttons))
            .capture_key_down(
                cx.listener(move |editor, event: &KeyDownEvent, window, cx| {
                    match event.keystroke.key.as_str() {
                        "enter" => reply(editor, default, window, cx),
                        "escape" if cancel => reply(editor, MessageBoxResult::Cancel, window, cx),
                        "escape" => {}
                        _ => return,
                    }
                    window.prevent_default();
                    cx.stop_propagation();
                }),
            )
            .into_any_element()
    }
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

#[cfg(test)]
mod tests {
    use super::MessageOptions;
    use ibis_vba::{MessageBoxRequest, MessageBoxResult};

    #[test]
    fn vba_msgbox_models_each_button_group_and_default() {
        use MessageBoxResult::*;
        let request = |style| MessageBoxRequest {
            prompt: String::new(),
            style,
            title: None,
            help_file: None,
            help_context: None,
        };
        let groups: &[&[MessageBoxResult]] = &[
            &[Ok],
            &[Ok, Cancel],
            &[Abort, Retry, Ignore],
            &[Yes, No, Cancel],
            &[Yes, No],
            &[Retry, Cancel],
        ];
        for (group, expected) in groups.iter().enumerate() {
            for index in 0..4 {
                let style = group as i32 | ((index as i32) << 8) | 32 | 524_288;
                let options = MessageOptions::from_request(&request(style)).unwrap();
                assert_eq!(options.choices, *expected);
                assert_eq!(
                    options.default,
                    *expected.get(index).unwrap_or(&expected[0])
                );
                assert_eq!(options.icon, Some("help"));
                assert!(options.right_aligned);
            }
        }
        for invalid in [6, -1, 128, 4_096, 16_384, 1_048_576] {
            assert_eq!(
                MessageOptions::from_request(&request(invalid))
                    .unwrap_err()
                    .number,
                5
            );
        }
    }
}
