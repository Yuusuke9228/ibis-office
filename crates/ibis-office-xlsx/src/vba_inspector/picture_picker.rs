// SPDX-License-Identifier: AGPL-3.0-only

use gpui_kit::component::menu::DropdownMenu as _;
use gpui_kit::component::{Disableable as _, h_flex};
use gpui_kit::*;

use super::form::{ControlEdit, ControlTarget};
use super::{ProjectCopyEdit, VbaInspectorExtPrivate};
use crate::ext::*;
use crate::shell::{chrome::action_button, editor::BaseEditor, i18n::text};

pub(super) fn render(
    module: &str,
    target: ControlTarget,
    has_picture: bool,
    position: Option<u8>,
    cx: &mut Context<BaseEditor>,
) -> impl IntoElement {
    let module = module.to_owned();
    let mut actions = h_flex().gap_2();
    #[cfg(not(target_family = "wasm"))]
    {
        let module = module.clone();
        let target = target.clone();
        actions =
            actions.child(
                action_button("vba-form-pick-image")
                    .label(text("xlsx.vba-form-pick-image"))
                    .on_click(cx.listener(move |this, _, window, cx| {
                        let Some(panel) = this.wb_mut().panels.vba_inspector.as_ref() else {
                            return;
                        };
                        let output = panel.output.clone();
                        let module = module.clone();
                        let target = target.clone();
                        let picked = cx.prompt_for_paths(PathPromptOptions {
                            files: true,
                            directories: false,
                            filters: { let extensions: Vec<String> = ["bmp", "gif", "ico", "jpg", "jpeg", "wmf"]
                                .into_iter()
                                .map(str::to_owned)
                                .collect(); if extensions.is_empty() { Vec::new() } else { vec![gpui_kit::PathFilter { label: extensions.join(", ").into(), extensions }] } },
                            multiple: false,
                            prompt: Some(text("xlsx.vba-form-pick-image")),
                        });
                        cx.spawn_in(window, async move |this, cx| {
                            let Ok(Ok(Some(paths))) = picked.await else {
                                return;
                            };
                            let Some(path) = paths.into_iter().next() else {
                                return;
                            };
                            let bytes = cx
                                .background_executor()
                                .spawn(async move { read_picture(&path) })
                                .await;
                            this.update_in(cx, |this, window, cx| {
                                let same_panel =
                                    this.wb_mut().panels.vba_inspector.as_ref().is_some_and(
                                        |panel| panel.output.entity_id() == output.entity_id(),
                                    );
                                if !same_panel {
                                    return;
                                }
                                match bytes {
                                    Ok(bytes) => this.save_vba_project_copy(
                                        ProjectCopyEdit::EditFormControls(
                                            module,
                                            ControlEdit::Picture {
                                                target,
                                                bytes: Some(bytes),
                                            },
                                        ),
                                        window,
                                        cx,
                                    ),
                                    Err(error) => output.update(cx, |field, cx| {
                                        field.set_value(error, window, cx);
                                    }),
                                }
                            })
                            .ok();
                        })
                        .detach();
                    })),
            );
    }
    if let Some(current) = position {
        use crate::shell::chrome::{MenuItem, fill_menu};
        let owner = cx.entity().downgrade();
        let module = module.clone();
        let target = target.clone();
        actions = actions.child(
            action_button("vba-form-picture-position")
                .label(format!("PicturePosition = {current}"))
                .dropdown_menu(move |menu, window, cx| {
                    let items: Vec<_> = super::references::PICTURE_POSITIONS
                        .iter()
                        .map(|&(name, value)| {
                            let module = module.clone();
                            let target = target.clone();
                            MenuItem::new(name, format!("{value} - {name}"))
                                .on(move |this, window, cx| {
                                    this.save_vba_project_copy(
                                        ProjectCopyEdit::EditFormControls(
                                            module.clone(),
                                            ControlEdit::PicturePosition {
                                                target: target.clone(),
                                                position: value as u8,
                                            },
                                        ),
                                        window,
                                        cx,
                                    );
                                })
                                .into()
                        })
                        .collect();
                    fill_menu(menu, &items, &owner, window, cx)
                }),
        );
    }
    actions.child(
        action_button("vba-form-clear-image")
            .label(text("xlsx.vba-form-clear-image"))
            .disabled(!has_picture)
            .on_click(cx.listener(move |this, _, window, cx| {
                this.save_vba_project_copy(
                    ProjectCopyEdit::EditFormControls(
                        module.clone(),
                        ControlEdit::Picture {
                            target: target.clone(),
                            bytes: None,
                        },
                    ),
                    window,
                    cx,
                );
            })),
    )
}

#[cfg(not(target_family = "wasm"))]
fn read_picture(path: &std::path::Path) -> Result<Vec<u8>, String> {
    use super::MAX_PROJECT_BYTES;
    use std::io::Read;

    let mut file = std::fs::File::open(path)
        .map_err(|error| error.to_string())?
        .take(MAX_PROJECT_BYTES as u64 + 1);
    let mut bytes = Vec::new();
    file.read_to_end(&mut bytes)
        .map_err(|error| error.to_string())?;
    if bytes.len() > MAX_PROJECT_BYTES {
        return Err("The selected picture exceeds the 4 MiB VBA project limit".into());
    }
    Ok(bytes)
}
