// SPDX-License-Identifier: AGPL-3.0-only

use gpui_kit::component::{
    input::{InputState, TextareaState},
    v_flex,
};
use gpui_kit::*;

use super::form::{ControlEdit, ControlTarget, MAX_FONT_HEIGHT_TWIPS};
use super::{ProjectCopyEdit, VbaInspectorExtPrivate};
use crate::shell::chrome::{action_button, text_field};
use crate::shell::{editor::SlideEditor, i18n::text};
use crate::vba_host::form_fonts::FormFont;

pub(super) struct Editor {
    family: Entity<InputState>,
    size: Entity<InputState>,
}

impl Editor {
    pub(super) fn new(window: &mut Window, cx: &mut App) -> Self {
        Self {
            family: cx.new(|cx| InputState::new(window, cx)),
            size: cx.new(|cx| InputState::new(window, cx)),
        }
    }

    pub(super) fn load(&self, font: Option<FormFont>, window: &mut Window, cx: &mut App) {
        let (family, size) = font.map_or_else(Default::default, |font| {
            (font.family, (font.size as f64 / 10_000.).to_string())
        });
        self.family
            .update(cx, |field, cx| field.set_value(family, window, cx));
        self.size
            .update(cx, |field, cx| field.set_value(size, window, cx));
    }

    pub(super) fn render(
        &self,
        form: &str,
        target: ControlTarget,
        output: &Entity<TextareaState>,
        cx: &mut Context<SlideEditor>,
    ) -> AnyElement {
        let family = self.family.clone();
        let size = self.size.clone();
        let output = output.clone();
        let form = form.to_owned();
        v_flex()
            .gap_2()
            .child(text("xlsx.vba-form-font-family"))
            .child(text_field(&family))
            .child(text("xlsx.vba-form-font-size"))
            .child(text_field(&size))
            .child(
                action_button("vba-form-save-font")
                    .label(text("xlsx.vba-form-font-save"))
                    .on_click(cx.listener(move |this, _, window, cx| {
                        let family = family.read(cx).value().trim().to_owned();
                        let Some(height_twips) = font_twips(&size.read(cx).value()) else {
                            output.update(cx, |output, cx| {
                                output.set_value(
                                    text("xlsx.vba-form-font-size-invalid"),
                                    window,
                                    cx,
                                )
                            });
                            return;
                        };
                        this.save_vba_project_copy(
                            ProjectCopyEdit::EditFormControls(
                                form.clone(),
                                ControlEdit::Font {
                                    target: target.clone(),
                                    family,
                                    height_twips,
                                },
                            ),
                            window,
                            cx,
                        );
                    })),
            )
            .into_any_element()
    }
}

fn font_twips(input: &str) -> Option<u32> {
    let points = input.trim().replace(',', ".").parse::<f64>().ok()?;
    let twips = (points * 20.).round();
    (1.0..=f64::from(MAX_FONT_HEIGHT_TWIPS))
        .contains(&twips)
        .then_some(twips as u32)
}
