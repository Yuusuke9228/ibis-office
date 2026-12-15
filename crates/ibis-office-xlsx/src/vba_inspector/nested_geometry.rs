// SPDX-License-Identifier: AGPL-3.0-only

use std::rc::Rc;

use gpui_kit::component::input::{InputState, Textarea, TextareaState};
use gpui_kit::component::{Disableable as _, h_flex, v_flex};
use gpui_kit::*;

use super::form::{ControlEdit, ControlTarget, FormDesign, SiteFlag, TabOrderDirection};
use super::{ProjectCopyEdit, VbaInspector, VbaInspectorExtPrivate};
use crate::ext::*;
use crate::shell::chrome::{Dropdown, DropdownItem, action_button, checkbox_button, text_field};
use crate::shell::{
    editor::SlideEditor,
    i18n::{format, text},
};
use crate::vba_host::CommandKeys;

pub(super) struct Editor {
    selected: Option<usize>,
    left: Entity<InputState>,
    top: Entity<InputState>,
    width: Entity<InputState>,
    height: Entity<InputState>,
    text: Entity<TextareaState>,
    pub root_site_text: super::site_text::Editor,
    site_text: super::site_text::Editor,
    text_options: super::form_text_options::Editor,
    font_editor: super::form_font_editor::Editor,
    visible: Option<bool>,
    tab_stop: Option<bool>,
}

impl Editor {
    pub(super) fn new(window: &mut Window, cx: &mut App) -> Self {
        let mut input = || cx.new(|cx| InputState::new(window, cx));
        Self {
            selected: None,
            left: input(),
            top: input(),
            width: input(),
            height: input(),
            text: cx.new(|cx| TextareaState::new(window, cx)),
            root_site_text: super::site_text::Editor::new(window, cx),
            site_text: super::site_text::Editor::new(window, cx),
            text_options: super::form_text_options::Editor::new(window, cx),
            font_editor: super::form_font_editor::Editor::new(window, cx),
            visible: None,
            tab_stop: None,
        }
    }

    pub(super) fn clear(&mut self) {
        self.selected = None;
    }
}

pub(super) fn render(
    panel: &VbaInspector,
    module: &str,
    design: &FormDesign,
    page_id: Option<u32>,
    cx: &mut Context<SlideEditor>,
) -> Option<AnyElement> {
    let site = &design.sites[panel.form_site];
    let children = design.nested_geometries(panel.form_site, page_id);
    if children.is_empty() {
        return None;
    }
    let editor = &panel.nested_geometry;
    let selected = editor.selected.and_then(|index| children.get(index));
    let label = selected.map_or_else(
        || text("xlsx.vba-form-edit-nested-control"),
        |child| SharedString::from(child.name.to_owned()),
    );
    let child_items = children
        .iter()
        .enumerate()
        .map(|(index, child)| {
            let position = child.position;
            let size = child.size;
            let value = child.text.clone().unwrap_or_default();
            let (tag, tooltip) = child.site_text.unwrap_or_default();
            let (tag, tooltip) = (tag.to_owned(), tooltip.to_owned());
            let source = child.source.map(|(_, source)| source.to_owned());
            let name = child.name.to_owned();
            let (visible, tab_stop) = (child.visible, child.tab_stop);
            let text_options = child.text_options;
            let font = child.font.clone();
            let accelerator = child.accelerator;
            DropdownItem::new(child.name)
                .checked(editor.selected == Some(index))
                .on_select(Rc::new(move |this, window, cx| {
                    if let Some(panel) = this.wb_mut().panels.vba_inspector.as_mut() {
                        let editor = &mut panel.nested_geometry;
                        editor.selected = Some(index);
                        editor.visible = visible;
                        editor.tab_stop = tab_stop;
                        let (left, top) = position.map_or_else(Default::default, |(left, top)| {
                            (left.to_string(), top.to_string())
                        });
                        let (width, height) = size
                            .map_or((String::new(), String::new()), |(width, height)| {
                                (width.to_string(), height.to_string())
                            });
                        for (field, value) in [
                            (&editor.left, left),
                            (&editor.top, top),
                            (&editor.width, width),
                            (&editor.height, height),
                        ] {
                            field.update(cx, |input, cx| input.set_value(value, window, cx));
                        }
                        editor.text.update(cx, |input, cx| {
                            input.set_value(value.clone(), window, cx);
                        });
                        editor
                            .site_text
                            .set(&name, &tag, &tooltip, source.as_deref(), window, cx);
                        editor.site_text.load_accelerator(accelerator, window, cx);
                        editor.text_options.load(text_options, window, cx);
                        editor.font_editor.load(font.clone(), window, cx);
                        cx.notify();
                    }
                }))
        })
        .collect();
    let mut body = v_flex().gap_2().child(
        Dropdown::new(
            "vba-form-nested-control-picker",
            label,
            child_items,
            &cx.entity().downgrade(),
        )
        .button_width(px(260.)),
    );
    if let Some(child) = selected.filter(|child| child.removable) {
        let module = module.to_owned();
        let container = site.name.clone();
        let name = child.name.to_owned();
        body = body.child(
            action_button("vba-form-remove-nested-control")
                .label(text("xlsx.vba-form-remove-control"))
                .on_click(cx.listener(move |this, _, window, cx| {
                    this.save_vba_project_copy(
                        ProjectCopyEdit::EditFormControls(
                            module.clone(),
                            ControlEdit::RemoveNested {
                                container: container.clone(),
                                page_id,
                                child: name.clone(),
                            },
                        ),
                        window,
                        cx,
                    );
                })),
        );
    }
    if let Some(child) = selected.filter(|child| child.text.is_some()) {
        let (property, action, height) = if child.text_box {
            (
                "xlsx.vba-form-text-box-value",
                "xlsx.vba-form-save-text-box-value",
                64.,
            )
        } else {
            (
                "xlsx.vba-form-control-caption",
                "xlsx.vba-form-save-control-caption",
                32.,
            )
        };
        let module = module.to_owned();
        let container = site.name.clone();
        let name = child.name.to_owned();
        let field = editor.text.clone();
        body = body
            .child(text(property))
            .child(
                Textarea::new(&field)
                    .h(px(height))
                    .aria_label(text(property)),
            )
            .child(
                action_button("vba-form-save-nested-text")
                    .label(text(action))
                    .on_click(cx.listener(move |this, _, window, cx| {
                        this.save_vba_project_copy(
                            ProjectCopyEdit::EditFormControls(
                                module.clone(),
                                ControlEdit::NestedText {
                                    container: container.clone(),
                                    page_id,
                                    child: name.clone(),
                                    text: field.read(cx).value().to_string(),
                                },
                            ),
                            window,
                            cx,
                        );
                    })),
            );
    }
    if let Some(child) = selected.filter(|child| child.site_text.is_some()) {
        body = body.child(editor.site_text.render(
            module,
            ControlTarget::Nested {
                container: site.name.clone(),
                page_id,
                child: child.name.to_owned(),
            },
            child.source.map(|(binding, _)| binding),
            child.accelerator,
            cx,
        ));
    }
    if let Some(child) =
        selected.filter(|child| child.visible.is_some() || child.tab_stop.is_some())
    {
        let mut flags = h_flex().gap_2();
        for (id, label, flag, checked) in [
            (
                "vba-form-nested-visible",
                "xlsx.vba-form-site-visible",
                SiteFlag::Visible,
                editor.visible,
            ),
            (
                "vba-form-nested-tab-stop",
                "xlsx.vba-form-site-tab-stop",
                SiteFlag::TabStop,
                editor.tab_stop,
            ),
        ] {
            if let Some(checked) = checked {
                flags = flags.child(checkbox_button(
                    id,
                    text(label),
                    checked,
                    false,
                    cx.listener(move |this, _, _, cx| {
                        if let Some(panel) = this.wb_mut().panels.vba_inspector.as_mut() {
                            let editor = &mut panel.nested_geometry;
                            match flag {
                                SiteFlag::Visible => editor.visible = Some(!checked),
                                SiteFlag::TabStop => editor.tab_stop = Some(!checked),
                                SiteFlag::DefaultButton | SiteFlag::CancelButton => unreachable!(),
                            }
                            cx.notify();
                        }
                    }),
                ));
            }
        }
        let module = module.to_owned();
        let container = site.name.clone();
        let name = child.name.to_owned();
        let (visible, tab_stop) = (editor.visible, editor.tab_stop);
        body = body.child(flags).child(
            action_button("vba-form-save-nested-flags")
                .label(text("xlsx.vba-form-save-nested-flags"))
                .disabled((visible, tab_stop) == (child.visible, child.tab_stop))
                .on_click(cx.listener(move |this, _, window, cx| {
                    this.save_vba_project_copy(
                        ProjectCopyEdit::EditFormControls(
                            module.clone(),
                            ControlEdit::SiteFlags {
                                target: ControlTarget::Nested {
                                    container: container.clone(),
                                    page_id,
                                    child: name.clone(),
                                },
                                visible,
                                tab_stop,
                            },
                        ),
                        window,
                        cx,
                    );
                })),
        );
    }
    if let Some((child, keys)) =
        selected.and_then(|child| child.command_keys.map(|keys| (child, keys)))
    {
        body = body.child(command_role_actions(
            module,
            ControlTarget::Nested {
                container: site.name.clone(),
                page_id,
                child: child.name.to_owned(),
            },
            keys,
            cx,
        ));
    }
    if let Some((child, wrap)) = selected.and_then(|child| child.caption_wrap.map(|wrap| (child, wrap))) {
        body = body.child(caption_wrap_action(
            module,
            ControlTarget::Nested {
                container: site.name.clone(),
                page_id,
                child: child.name.to_owned(),
            },
            wrap,
            cx,
        ));
    }
    if let Some((child, enabled)) = selected.and_then(|child| child.column_heads.map(|enabled| (child, enabled))) {
        body = body.child(column_heads_action(
            module,
            ControlTarget::Nested {
                container: site.name.clone(),
                page_id,
                child: child.name.to_owned(),
            },
            enabled,
            cx,
        ));
    }
    if let Some((child, alignment)) = selected.and_then(|child| child.text_alignment.map(|alignment| (child, alignment))) {
        body = body.child(text_alignment_action(
            module,
            ControlTarget::Nested {
                container: site.name.clone(),
                page_id,
                child: child.name.to_owned(),
            },
            alignment,
            cx,
        ));
    }
    if let Some((child, has_picture)) =
        selected.and_then(|child| child.picture.map(|value| (child, value)))
    {
        body = body.child(super::picture_picker::render(
            module,
            ControlTarget::Nested {
                container: site.name.clone(),
                page_id,
                child: child.name.to_owned(),
            },
            has_picture,
            child.picture_position,
            cx,
        ));
    }
    if let Some(child) = selected
        && let Some(options) = editor.text_options.render(
            module,
            ControlTarget::Nested {
                container: site.name.clone(),
                page_id,
                child: child.name.to_owned(),
            },
            &panel.output,
            cx,
        )
    {
        body = body.child(options);
    }
    if let Some(child) = selected.filter(|child| child.font.is_some()) {
        body = body.child(editor.font_editor.render(
            module,
            Some(ControlTarget::Nested {
                container: site.name.clone(),
                page_id,
                child: child.name.to_owned(),
            }),
            &panel.output,
            cx,
        ));
    }
    if let Some(child) = selected
        && let Some((index, earlier, later)) = child.tab_order
    {
        let mut order = h_flex().gap_2().child(format(
            "xlsx.vba-form-tab-index",
            &[("index", &index.to_string())],
        ));
        for (id, label, direction, available) in [
            (
                "vba-form-nested-tab-earlier",
                "xlsx.vba-form-tab-earlier",
                TabOrderDirection::Earlier,
                earlier,
            ),
            (
                "vba-form-nested-tab-later",
                "xlsx.vba-form-tab-later",
                TabOrderDirection::Later,
                later,
            ),
        ] {
            let module = module.to_owned();
            let container = site.name.clone();
            let name = child.name.to_owned();
            order = order.child(
                action_button(id)
                    .label(text(label))
                    .disabled(!available)
                    .on_click(cx.listener(move |this, _, window, cx| {
                        this.save_vba_project_copy(
                            ProjectCopyEdit::EditFormControls(
                                module.clone(),
                                ControlEdit::SiteTabOrder {
                                    target: ControlTarget::Nested {
                                        container: container.clone(),
                                        page_id,
                                        child: name.clone(),
                                    },
                                    direction,
                                },
                            ),
                            window,
                            cx,
                        );
                    })),
            );
        }
        body = body.child(order);
    }
    if let Some(child) = selected.filter(|child| child.position.is_some()) {
        let module = module.to_owned();
        let container = site.name.clone();
        let name = child.name.to_owned();
        let [left, top, width, height] = [
            editor.left.clone(),
            editor.top.clone(),
            editor.width.clone(),
            editor.height.clone(),
        ];
        let resizable = child.size.is_some();
        let output = panel.output.clone();
        body = body.child(text("xlsx.vba-form-position")).child(
            h_flex()
                .gap_2()
                .child(text_field(&editor.left))
                .child(text_field(&editor.top)),
        );
        if resizable {
            body = body.child(text("xlsx.vba-form-control-size")).child(
                h_flex()
                    .gap_2()
                    .child(text_field(&editor.width))
                    .child(text_field(&editor.height)),
            );
        }
        body = body.child(
            action_button("vba-form-save-nested-geometry")
                .label(text("xlsx.vba-form-save-nested-geometry"))
                .on_click(cx.listener(move |this, _, window, cx| {
                    let number =
                        |field: &Entity<InputState>| field.read(cx).value().trim().parse::<f64>();
                    let properties = match (
                        (number(&left), number(&top)),
                        resizable.then(|| (number(&width), number(&height))),
                    ) {
                        ((Ok(left), Ok(top)), None) => Ok(((left, top), None)),
                        ((Ok(left), Ok(top)), Some((Ok(width), Ok(height)))) => {
                            Ok(((left, top), Some((width, height))))
                        }
                        ((Ok(_), Ok(_)), Some(_)) => Err("xlsx.vba-form-size-invalid"),
                        _ => Err("xlsx.vba-form-position-invalid"),
                    };
                    match properties {
                        Ok((position, size)) => this.save_vba_project_copy(
                            ProjectCopyEdit::EditFormControls(
                                module.clone(),
                                ControlEdit::NestedGeometry {
                                    container: container.clone(),
                                    page_id,
                                    child: name.clone(),
                                    position,
                                    size,
                                },
                            ),
                            window,
                            cx,
                        ),
                        Err(error) => output
                            .update(cx, |output, cx| output.set_value(text(error), window, cx)),
                    }
                })),
        );
    }
    Some(body.into_any_element())
}
pub(super) fn command_role_actions(
    module: &str,
    target: ControlTarget,
    keys: CommandKeys,
    cx: &mut Context<crate::shell::editor::SlideEditor>,
) -> impl IntoElement {
    let mut actions = h_flex().gap_2().flex_wrap();
    for (role, active, set, clear) in [
        (
            SiteFlag::DefaultButton,
            keys.default,
            "vba-form-make-default-in-copy",
            "vba-form-clear-default-in-copy",
        ),
        (
            SiteFlag::CancelButton,
            keys.cancel,
            "vba-form-make-cancel-in-copy",
            "vba-form-clear-cancel-in-copy",
        ),
    ] {
        let module = module.to_owned();
        let nested = matches!(target, ControlTarget::Nested { .. });
        let target = target.clone();
        let key = if active { clear } else { set };
        actions = actions.child(
            action_button((key, usize::from(nested)))
                .label(text(&format!("xlsx.{key}")))
                .on_click(cx.listener(move |this, _, window, cx| {
                    this.save_vba_project_copy(
                        ProjectCopyEdit::EditFormControls(
                            module.clone(),
                            ControlEdit::CommandRole {
                                target: target.clone(),
                                flag: role,
                                enabled: !active,
                            },
                        ),
                        window,
                        cx,
                    );
                })),
        );
    }
    let module = module.to_owned();
    let key = if keys.keep_focus_on_click {
        "vba-form-focus-on-click-in-copy"
    } else {
        "vba-form-keep-focus-in-copy"
    };
    actions.child(
        action_button(key)
            .label(text(&format!("xlsx.{key}")))
            .on_click(cx.listener(move |this, _, window, cx| {
                this.save_vba_project_copy(
                    ProjectCopyEdit::EditFormControls(
                        module.clone(),
                        ControlEdit::CommandFocus {
                            target: target.clone(),
                            enabled: keys.keep_focus_on_click,
                        },
                    ),
                    window,
                    cx,
                );
            })),
    )
}


pub(super) fn column_heads_action(
    module: &str,
    target: ControlTarget,
    enabled: bool,
    cx: &mut Context<SlideEditor>,
) -> impl IntoElement {
    let module = module.to_owned();
    crate::shell::chrome::checkbox_button(
        "vba-form-column-heads",
        text("xlsx.vba-form-column-heads"),
        enabled,
        false,
        cx.listener(move |editor, _, window, cx| {
            editor.save_vba_project_copy(
                ProjectCopyEdit::EditFormControls(
                    module.clone(),
                    ControlEdit::ColumnHeads { target: target.clone(), enabled: !enabled },
                ),
                window,
                cx,
            );
        }),
    )
}

pub(super) fn caption_wrap_action(
    module: &str,
    target: ControlTarget,
    wrap: bool,
    cx: &mut Context<crate::shell::editor::SlideEditor>,
) -> impl IntoElement {
    let module = module.to_owned();
    let key = if wrap { "xlsx.vba-form-disable-caption-wrap" } else { "xlsx.vba-form-enable-caption-wrap" };
    action_button(key)
        .label(text(key))
        .on_click(cx.listener(move |this, _, window, cx| {
            this.save_vba_project_copy(
                ProjectCopyEdit::EditFormControls(
                    module.clone(),
                    ControlEdit::CaptionWrap { target: target.clone(), enabled: !wrap },
                ),
                window,
                cx,
            );
        }))
}

pub(super) fn text_alignment_action(
    module: &str,
    target: ControlTarget,
    current: crate::vba_host::FormTextAlign,
    cx: &mut Context<SlideEditor>,
) -> impl IntoElement {
    use crate::vba_host::FormTextAlign;

    let label = |alignment| text(match alignment {
        FormTextAlign::Left => "_shell.left",
        FormTextAlign::Center => "_shell.center",
        FormTextAlign::Right => "_shell.right",
    });
    let choices = [FormTextAlign::Left, FormTextAlign::Center, FormTextAlign::Right]
        .into_iter()
        .map(|alignment| {
            let module = module.to_owned();
            let target = target.clone();
            DropdownItem::new(label(alignment))
                .checked(current == alignment)
                .on_select(Rc::new(move |this, window, cx| {
                    if current != alignment {
                        this.save_vba_project_copy(
                            ProjectCopyEdit::EditFormControls(
                                module.clone(),
                                ControlEdit::TextAlignment { target: target.clone(), alignment },
                            ),
                            window,
                            cx,
                        );
                    }
                }))
        })
        .collect();
    h_flex().gap_2()
        .child(text("xlsx.text-align"))
        .child(Dropdown::new("vba-form-text-align", label(current), choices, &cx.weak_entity()))
}
