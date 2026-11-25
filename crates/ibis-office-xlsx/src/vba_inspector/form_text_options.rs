// SPDX-License-Identifier: AGPL-3.0-only

use gpui_kit::component::input::{InputState, TextareaState};
use gpui_kit::component::{h_flex, v_flex};
use gpui_kit::*;

use super::form::{ControlEdit, ControlTarget, TextOptions};
use super::{ProjectCopyEdit, VbaInspectorExtPrivate};
use crate::shell::chrome::{action_button, checkbox_button, text_field};
use crate::shell::{editor::SlideEditor, i18n::text};

pub(super) struct Editor {
    options: Entity<Option<TextOptions>>,
    maximum_length: Entity<InputState>,
}

impl Editor {
    pub(super) fn new(window: &mut Window, cx: &mut App) -> Self {
        Self {
            options: cx.new(|_| None),
            maximum_length: cx.new(|cx| InputState::new(window, cx)),
        }
    }

    pub(super) fn load(&self, options: Option<TextOptions>, window: &mut Window, cx: &mut App) {
        self.options.update(cx, |draft, _| *draft = options);
        let length = options.map_or(String::new(), |options| options.maximum_length.to_string());
        self.maximum_length
            .update(cx, |field, cx| field.set_value(length, window, cx));
    }

    pub(super) fn render(
        &self,
        form: &str,
        target: ControlTarget,
        output: &Entity<TextareaState>,
        cx: &mut Context<SlideEditor>,
    ) -> Option<AnyElement> {
        let draft = (*self.options.read(cx))?;
        let (locked_id, required_id, save_id) = match target {
            ControlTarget::Root(_) => (
                "form-input-locked",
                "form-match-required",
                "form-input-save",
            ),
            ControlTarget::Nested { .. } => (
                "nested-input-locked",
                "nested-match-required",
                "nested-input-save",
            ),
        };
        let options = self.options.clone();
        let mut flags = h_flex().gap_2().child(checkbox_button(
            locked_id,
            text("xlsx.vba-form-input-locked"),
            draft.locked,
            false,
            cx.listener(move |_, _, _, cx| {
                options.update(cx, |draft, _| {
                    if let Some(draft) = draft {
                        draft.locked = !draft.locked;
                    }
                });
                cx.notify();
            }),
        ));
        if let Some(required) = draft.match_required {
            let options = self.options.clone();
            flags = flags.child(checkbox_button(
                required_id,
                text("xlsx.vba-form-input-match-required"),
                required,
                false,
                cx.listener(move |_, _, _, cx| {
                    options.update(cx, |draft, _| {
                        if let Some(draft) = draft {
                            draft.match_required = draft.match_required.map(|required| !required);
                        }
                    });
                    cx.notify();
                }),
            ));
        }
        let length = self.maximum_length.clone();
        let options = self.options.clone();
        let output = output.clone();
        let form = form.to_owned();
        Some(
            v_flex()
                .gap_2()
                .child(flags)
                .child(text("xlsx.vba-form-input-maximum-length"))
                .child(text_field(&length))
                .child(
                    action_button(save_id)
                        .label(text("xlsx.vba-form-input-save"))
                        .on_click(cx.listener(move |this, _, window, cx| {
                            let Some(mut options) = *options.read(cx) else {
                                return;
                            };
                            let Some(length) = parse_maximum_length(&length.read(cx).value())
                            else {
                                output.update(cx, |output, cx| {
                                    output.set_value(
                                        text("xlsx.vba-form-input-length-invalid"),
                                        window,
                                        cx,
                                    )
                                });
                                return;
                            };
                            options.maximum_length = length;
                            this.save_vba_project_copy(
                                ProjectCopyEdit::EditFormControls(
                                    form.clone(),
                                    ControlEdit::TextOptions {
                                        target: target.clone(),
                                        options,
                                    },
                                ),
                                window,
                                cx,
                            );
                        })),
                )
                .into_any_element(),
        )
    }
}

fn parse_maximum_length(text: &str) -> Option<i32> {
    let digits: String = text
        .trim()
        .chars()
        .map(|character| match character {
            '\u{ff10}'..='\u{ff19}' => {
                char::from_u32(character as u32 - 0xfee0).unwrap_or(character)
            }
            _ => character,
        })
        .collect();
    digits.parse::<i32>().ok().filter(|length| *length >= 0)
}

#[cfg(test)]
mod tests {
    use super::parse_maximum_length;

    #[test]
    fn vba_form_maximum_length_accepts_full_width_digits_without_truncation() {
        assert_eq!(parse_maximum_length("　１２　"), Some(12));
        assert_eq!(parse_maximum_length("２14７４８３64７"), Some(i32::MAX));
        assert_eq!(parse_maximum_length("０"), Some(0));
        for invalid in ["", "２１４７４８３６４８", "-１２", "１２.５", "１２文字"]
        {
            assert_eq!(parse_maximum_length(invalid), None, "{invalid}");
        }
    }
}
