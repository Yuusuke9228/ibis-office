// SPDX-License-Identifier: AGPL-3.0-only

use gpui_kit::component::input::{Textarea, TextareaState};
use gpui_kit::component::v_flex;
use gpui_kit::*;

use super::form::{ControlEdit, ControlTarget};
use super::{ProjectCopyEdit, VbaInspectorExtPrivate};
use crate::shell::{chrome::action_button, editor::SlideEditor, i18n::text};

pub(super) struct Editor {
    tag: Entity<TextareaState>,
    tooltip: Entity<TextareaState>,
}

impl Editor {
    pub(super) fn new(window: &mut Window, cx: &mut App) -> Self {
        Self {
            tag: cx.new(|cx| TextareaState::new(window, cx)),
            tooltip: cx.new(|cx| TextareaState::new(window, cx)),
        }
    }

    pub(super) fn set(&self, tag: &str, tooltip: &str, window: &mut Window, cx: &mut App) {
        self.tag
            .update(cx, |field, cx| field.set_value(tag, window, cx));
        self.tooltip
            .update(cx, |field, cx| field.set_value(tooltip, window, cx));
    }

    pub(super) fn render(
        &self,
        module: &str,
        target: ControlTarget,
        cx: &mut Context<SlideEditor>,
    ) -> impl IntoElement {
        let module = module.to_owned();
        let tag = self.tag.clone();
        let tooltip = self.tooltip.clone();
        let button = match target {
            ControlTarget::Root(_) => "vba-form-save-site-text-root",
            ControlTarget::Nested { .. } => "vba-form-save-site-text-nested",
        };
        v_flex()
            .gap_2()
            .child(text("xlsx.vba-form-tag"))
            .child(
                Textarea::new(&tag)
                    .h(px(32.))
                    .aria_label(text("xlsx.vba-form-tag")),
            )
            .child(text("xlsx.vba-form-control-tip-text"))
            .child(
                Textarea::new(&tooltip)
                    .h(px(32.))
                    .aria_label(text("xlsx.vba-form-control-tip-text")),
            )
            .child(
                action_button(button)
                    .label(text("xlsx.vba-form-save-site-text"))
                    .on_click(cx.listener(move |this, _, window, cx| {
                        this.save_vba_project_copy(
                            ProjectCopyEdit::EditFormControls(
                                module.clone(),
                                ControlEdit::SiteText {
                                    target: target.clone(),
                                    tag: tag.read(cx).value().to_string(),
                                    tooltip: tooltip.read(cx).value().to_string(),
                                },
                            ),
                            window,
                            cx,
                        );
                    })),
            )
    }
}
