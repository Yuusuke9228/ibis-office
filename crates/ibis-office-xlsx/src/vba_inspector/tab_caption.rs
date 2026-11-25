// SPDX-License-Identifier: AGPL-3.0-only

use gpui_kit::component::input::{Textarea, TextareaState};
use gpui_kit::component::v_flex;
use gpui_kit::*;

use super::form::{ControlEdit, TabCaptionTarget};
use super::{ProjectCopyEdit, VbaInspectorExtPrivate};
use crate::shell::{chrome::action_button, editor::SlideEditor, i18n::text};

pub(super) fn render(
    module: &str,
    target: TabCaptionTarget,
    field: &Entity<TextareaState>,
    cx: &mut Context<SlideEditor>,
) -> impl IntoElement {
    let module = module.to_owned();
    let field = field.clone();
    let label = text("xlsx.vba-form-tab-caption");
    v_flex()
        .gap_2()
        .child(label.clone())
        .child(Textarea::new(&field).h(px(32.)).aria_label(label))
        .child(
            action_button("vba-form-save-tab-caption")
                .label(text("xlsx.vba-form-save-control-caption"))
                .on_click(cx.listener(move |this, _, window, cx| {
                    this.save_vba_project_copy(
                        ProjectCopyEdit::EditFormControls(
                            module.clone(),
                            ControlEdit::TabCaption {
                                target: target.clone(),
                                caption: field.read(cx).value().to_string(),
                            },
                        ),
                        window,
                        cx,
                    );
                })),
        )
}
