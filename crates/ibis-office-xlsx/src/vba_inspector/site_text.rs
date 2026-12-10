// SPDX-License-Identifier: AGPL-3.0-only

use gpui_kit::component::input::{InputState, Textarea, TextareaState};
use gpui_kit::component::v_flex;
use gpui_kit::prelude::FluentBuilder as _;
use gpui_kit::*;

use super::form::{ControlEdit, ControlTarget, SiteBinding};
use super::{ProjectCopyEdit, VbaInspectorExtPrivate};
use crate::shell::{
    chrome::{action_button, text_field},
    editor::SlideEditor,
    i18n::text,
};

pub(super) struct Editor {
    name: Entity<InputState>,
    tag: Entity<TextareaState>,
    tooltip: Entity<TextareaState>,
    source: Entity<InputState>,
    accelerator: Entity<InputState>,
}

impl Editor {
    pub(super) fn new(window: &mut Window, cx: &mut App) -> Self {
        Self {
            name: cx.new(|cx| InputState::new(window, cx)),
            tag: cx.new(|cx| TextareaState::new(window, cx)),
            tooltip: cx.new(|cx| TextareaState::new(window, cx)),
            source: cx.new(|cx| InputState::new(window, cx)),
            accelerator: cx.new(|cx| InputState::new(window, cx)),
        }
    }

    pub(super) fn load_accelerator(&self, key: Option<u16>, window: &mut Window, cx: &mut App) {
        let value = key
            .filter(|&unit| unit != 0)
            .and_then(|unit| char::from_u32(u32::from(unit)))
            .map_or_else(String::new, |character| character.to_string());
        self.accelerator.update(cx, |field, cx| field.set_value(value, window, cx));
    }

    pub(super) fn set(
        &self,
        name: &str,
        tag: &str,
        tooltip: &str,
        source: Option<&str>,
        window: &mut Window,
        cx: &mut App,
    ) {
        self.name
            .update(cx, |field, cx| field.set_value(name, window, cx));
        self.tag
            .update(cx, |field, cx| field.set_value(tag, window, cx));
        self.tooltip
            .update(cx, |field, cx| field.set_value(tooltip, window, cx));
        self.source.update(cx, |field, cx| {
            field.set_value(source.unwrap_or_default(), window, cx);
        });
    }

    pub(super) fn render(
        &self,
        module: &str,
        target: ControlTarget,
        binding: Option<SiteBinding>,
        accelerator: Option<u16>,
        cx: &mut Context<SlideEditor>,
    ) -> impl IntoElement {
        let module = module.to_owned();
        let tag = self.tag.clone();
        let tooltip = self.tooltip.clone();
        let (button, rename_button) = match target {
            ControlTarget::Root(_) => (
                "vba-form-save-site-text-root",
                "vba-form-rename-control-root",
            ),
            ControlTarget::Nested { .. } => (
                "vba-form-save-site-text-nested",
                "vba-form-rename-control-nested",
            ),
        };
        let rename_module = module.clone();
        let rename_target = target.clone();
        let renamed = self.name.clone();
        v_flex()
            .gap_2()
            .child(text("xlsx.vba-form-control-name"))
            .child(text_field(&self.name))
            .child(
                action_button(rename_button)
                    .label(text("xlsx.vba-form-rename-control"))
                    .on_click(cx.listener(move |this, _, window, cx| {
                        this.save_vba_project_copy(
                            ProjectCopyEdit::EditFormControls(
                                rename_module.clone(),
                                ControlEdit::RenameControl {
                                    target: rename_target.clone(),
                                    name: renamed.read(cx).value().to_string(),
                                },
                            ),
                            window,
                            cx,
                        );
                    })),
            )
            .child(text("xlsx.vba-form-site-rename-note"))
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
            .when_some(accelerator, |body, current| {
                let module = module.clone();
                let target = target.clone();
                let field = self.accelerator.clone();
                body.child(text("xlsx.vba-form-control-accelerator"))
                    .child(text_field(&self.accelerator))
                    .child(
                        action_button("vba-form-save-control-accelerator")
                            .label(text("xlsx.vba-form-save-control-accelerator"))
                            .on_click(cx.listener(move |this, _, window, cx| {
                                let value = field.read(cx).value();
                                let key = value.encode_utf16().next().unwrap_or(0);
                                if key == current || (key == 0 && char::from_u32(u32::from(current)).is_none()) {
                                    return;
                                }
                                this.save_vba_project_copy(
                                    ProjectCopyEdit::EditFormControls(
                                        module.clone(),
                                        ControlEdit::Accelerator { target: target.clone(), key },
                                    ),
                                    window,
                                    cx,
                                );
                            })),
                    )
            })
            .when_some(binding, |body, binding| {
                let target = target.clone();
                let module = module.clone();
                let field = self.source.clone();
                let (label, action) = match binding {
                    SiteBinding::ControlSource => (
                        "xlsx.vba-form-control-source",
                        "xlsx.vba-form-save-control-source",
                    ),
                    SiteBinding::RowSource => {
                        ("xlsx.vba-form-row-source", "xlsx.vba-form-save-row-source")
                    }
                };
                body.child(text(label))
                    .child(text_field(&self.source))
                    .child(
                        action_button(match target {
                            ControlTarget::Root(_) => "vba-form-save-site-source-root",
                            ControlTarget::Nested { .. } => "vba-form-save-site-source-nested",
                        })
                        .label(text(action))
                        .on_click(cx.listener(
                            move |this, _, window, cx| {
                                this.save_vba_project_copy(
                                    ProjectCopyEdit::EditFormControls(
                                        module.clone(),
                                        ControlEdit::SiteSource {
                                            target: target.clone(),
                                            binding,
                                            source: field.read(cx).value().trim().to_string(),
                                        },
                                    ),
                                    window,
                                    cx,
                                );
                            },
                        )),
                    )
            })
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
