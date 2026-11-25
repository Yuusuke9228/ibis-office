// SPDX-License-Identifier: AGPL-3.0-only

use gpui_kit::component::input::{Textarea, TextareaState};
use gpui_kit::component::v_flex;
use gpui_kit::*;

use super::form::{ControlEdit, TabTextProperty, TabTextTarget};
use super::{ProjectCopyEdit, VbaInspectorExtPrivate};
use crate::shell::{chrome::action_button, editor::SlideEditor, i18n::text};

pub(super) fn render(
    module: &str,
    target: TabTextTarget,
    property: TabTextProperty,
    field: &Entity<TextareaState>,
    cx: &mut Context<SlideEditor>,
) -> impl IntoElement {
    let module = module.to_owned();
    let field = field.clone();
    let (label, save, id) = match property {
        TabTextProperty::Caption => (
            "xlsx.vba-form-tab-caption",
            "xlsx.vba-form-save-control-caption",
            "vba-form-save-tab-caption",
        ),
        TabTextProperty::ControlTipText => (
            "xlsx.vba-form-control-tip-text",
            "xlsx.vba-form-save-tab-control-tip",
            "vba-form-save-tab-control-tip",
        ),
    };
    let label = text(label);
    v_flex()
        .gap_2()
        .child(label.clone())
        .child(Textarea::new(&field).h(px(32.)).aria_label(label))
        .child(action_button(id).label(text(save)).on_click(cx.listener(
            move |this, _, window, cx| {
                this.save_vba_project_copy(
                    ProjectCopyEdit::EditFormControls(
                        module.clone(),
                        ControlEdit::TabText {
                            target: target.clone(),
                            property,
                            value: field.read(cx).value().to_string(),
                        },
                    ),
                    window,
                    cx,
                );
            },
        )))
}
