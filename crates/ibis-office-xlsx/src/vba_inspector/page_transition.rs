// SPDX-License-Identifier: AGPL-3.0-only

use std::rc::Rc;

use gpui_kit::component::input::InputState;
use gpui_kit::component::v_flex;
use gpui_kit::*;

use super::form::ControlEdit;
use super::{ProjectCopyEdit, VbaInspector, VbaInspectorExtPrivate};
use crate::ext::*;
use crate::shell::chrome::{Dropdown, DropdownItem, action_button, text_field};
use crate::shell::{editor::SlideEditor, i18n::text};
use crate::vba_host::TRANSITION_EFFECTS;

pub(super) struct Editor {
    effect: u8,
    period: Entity<InputState>,
}

impl Editor {
    pub(super) fn new(window: &mut Window, cx: &mut App) -> Self {
        Self {
            effect: 0,
            period: cx.new(|cx| InputState::new(window, cx)),
        }
    }

    pub(super) fn load(&mut self, values: Option<(u8, u16)>, window: &mut Window, cx: &mut App) {
        let (effect, period) = values.unwrap_or_default();
        self.effect = effect;
        self.period.update(cx, |field, cx| {
            field.set_value(period.to_string(), window, cx)
        });
    }
}

pub(super) fn render(
    panel: &VbaInspector,
    module: &str,
    multi_page: &str,
    page_id: u32,
    cx: &mut Context<SlideEditor>,
) -> impl IntoElement {
    let effect = panel.page_transition.effect;
    let period = panel.page_transition.period.clone();
    let choices = TRANSITION_EFFECTS
        .iter()
        .enumerate()
        .map(|(index, name)| {
            let index = index as u8;
            DropdownItem::new(*name)
                .checked(index == effect)
                .on_select(Rc::new(move |this, _, cx| {
                    if let Some(panel) = this.wb_mut().panels.vba_inspector.as_mut() {
                        panel.page_transition.effect = index;
                        cx.notify();
                    }
                }))
        })
        .collect();
    let module = module.to_owned();
    let multi_page = multi_page.to_owned();
    let output = panel.output.clone();
    v_flex()
        .gap_2()
        .child(text("xlsx.vba-form-transition-effect"))
        .child(
            Dropdown::new(
                "vba-form-transition-effect",
                TRANSITION_EFFECTS[usize::from(effect)],
                choices,
                &cx.entity().downgrade(),
            )
            .button_width(px(160.)),
        )
        .child(text("xlsx.vba-form-transition-period"))
        .child(text_field(&period))
        .child(
            action_button("vba-form-save-page-transition")
                .label(text("xlsx.vba-form-save-page-transition"))
                .on_click(cx.listener(move |this, _, window, cx| {
                    let duration = period.read(cx).value().trim().parse::<u16>().ok();
                    let Some(duration) = duration.filter(|duration| *duration <= 10_000) else {
                        output.update(cx, |output, cx| {
                            output.set_value(
                                text("xlsx.vba-form-transition-period-invalid"),
                                window,
                                cx,
                            )
                        });
                        return;
                    };
                    this.save_vba_project_copy(
                        ProjectCopyEdit::EditFormControls(
                            module.clone(),
                            ControlEdit::PageTransition {
                                multi_page: multi_page.clone(),
                                page_id,
                                effect,
                                period: duration,
                            },
                        ),
                        window,
                        cx,
                    );
                })),
        )
}
