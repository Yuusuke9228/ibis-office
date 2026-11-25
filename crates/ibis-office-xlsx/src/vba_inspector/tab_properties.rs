// SPDX-License-Identifier: AGPL-3.0-only

use gpui_kit::component::input::{Textarea, TextareaState};
use gpui_kit::component::v_flex;
use gpui_kit::*;

use super::form::{ControlEdit, TabFlag, TabPropertyEdit, TabTarget, TabTextProperty};
use super::{ProjectCopyEdit, VbaInspectorExtPrivate};
use crate::shell::{
    chrome::{action_button, checkbox_button},
    editor::SlideEditor,
    i18n::text,
};
use crate::vba_host::FormTab;

pub(super) fn render(
    module: &str,
    target: TabTarget,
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
        TabTextProperty::Accelerator => (
            "xlsx.vba-form-tab-accelerator",
            "xlsx.vba-form-save-tab-accelerator",
            "vba-form-save-tab-accelerator",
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
                        ControlEdit::TabProperty {
                            target: target.clone(),
                            edit: TabPropertyEdit::Text(
                                property,
                                field.read(cx).value().to_string(),
                            ),
                        },
                    ),
                    window,
                    cx,
                );
            },
        )))
}

pub(super) fn render_flags(
    module: &str,
    target: TabTarget,
    tab: &FormTab,
    cx: &mut Context<SlideEditor>,
) -> impl IntoElement {
    let mut content = v_flex();
    for (id, key, flag) in [
        (
            "vba-form-tab-visible",
            "xlsx.vba-form-tab-visible",
            TabFlag::Visible,
        ),
        (
            "vba-form-tab-enabled",
            "xlsx.vba-form-tab-enabled",
            TabFlag::Enabled,
        ),
    ] {
        let checked = flag.checked(tab);
        let target = target.clone();
        let module = module.to_owned();
        content = content.child(checkbox_button(
            id,
            text(key),
            checked,
            false,
            cx.listener(move |this, _, window, cx| {
                this.save_vba_project_copy(
                    ProjectCopyEdit::EditFormControls(
                        module.clone(),
                        ControlEdit::TabProperty {
                            target: target.clone(),
                            edit: TabPropertyEdit::Flag(flag, !checked),
                        },
                    ),
                    window,
                    cx,
                );
            }),
        ));
    }
    content
}
