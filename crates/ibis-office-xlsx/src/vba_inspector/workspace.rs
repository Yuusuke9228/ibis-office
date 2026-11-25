// SPDX-License-Identifier: AGPL-3.0-only

use std::sync::Arc;

use gpui_kit::component::{
    Placement,
    dock::{
        BasePanel, BasePanelView, DockArea, DockAreaState, DockEvent, DockLayout, DockPlacement,
        DockSkin, InsertTarget, Panel, PanelEvent, PanelId, PanelInfo, PanelState, panel_handle,
    },
    input::{Editor, EditorState, Textarea, TextareaState},
};
use gpui_kit::prelude::FluentBuilder as _;
use gpui_kit::*;

use super::{EXPLORER_SIDE, VbaInspector, debugging};
use crate::ext::*;
use crate::shell::{editor::SlideEditor, i18n::text};
use crate::vba_editor::saved_pane_size;

const EXPLORER_WIDTH: &str = "vba.project.explorer-width";
const LAYOUT: &str = "vba.project.pane-layout";
const VERSION: usize = 1;
const PANES: [&str; 3] = ["vba-project-explorer", "vba-source", "vba-output"];

pub(super) struct Workspace {
    area: Entity<DockArea>,
    explorer: PanelId,
    output: PanelId,
    _layout_subscription: Subscription,
}

impl Workspace {
    pub(super) fn reset_layout(
        code: &Entity<EditorState>,
        output: &Entity<TextareaState>,
        window: &mut Window,
        cx: &mut Context<SlideEditor>,
    ) -> Self {
        crate::shell::settings::remove(LAYOUT);
        Self::new(code, output, window, cx)
    }

    pub(super) fn new(
        code: &Entity<EditorState>,
        output: &Entity<TextareaState>,
        window: &mut Window,
        cx: &mut Context<SlideEditor>,
    ) -> Self {
        let code_focus = Focusable::focus_handle(code.read(cx), cx);
        let output_focus = Focusable::focus_handle(output.read(cx), cx);
        let owner = cx.entity();
        let mut pane = |kind, focus: Option<FocusHandle>| {
            cx.new(|cx| {
                cx.observe(&owner, |_, _, cx| cx.notify()).detach();
                WorkspacePane {
                    editor: owner.downgrade(),
                    kind,
                    focus: focus.unwrap_or_else(|| cx.focus_handle()),
                }
            })
        };
        let explorer = pane(PaneKind::Explorer, None);
        let explorer_id = PanelId::from(explorer.entity_id());
        let output = pane(PaneKind::Output, Some(output_focus));
        let output_id = PanelId::from(output.entity_id());
        let panes = [
            panel_handle(explorer),
            panel_handle(pane(PaneKind::Code, Some(code_focus))),
            panel_handle(output),
        ];
        let (area, _) = DockSkin::dock_area("vba-inspector-workspace", Some(VERSION), window, cx);
        let saved = crate::shell::settings::get(LAYOUT)
            .filter(|text| text.len() <= 8192)
            .and_then(|text| serde_json::from_str(&text).ok())
            .and_then(|state| {
                restore(state, &|layout, index| {
                    layout.panel_view(panes[index].clone(), cx)
                })
            });
        area.update(cx, |area, cx| {
            if let Some((center, docks)) = saved {
                area.set_center(center, window, cx);
                for (placement, layout, size, open) in docks {
                    area.set_dock(placement, layout, window, cx);
                    area.set_dock_size(placement, size, window, cx);
                    if open != area.is_dock_open(placement) {
                        area.toggle_dock(placement, window, cx);
                    }
                }
            } else {
                area.set_center(default_layout(&panes, cx), window, cx);
            }
        });
        let layout_subscription = cx.subscribe(&area, |_, area, event: &DockEvent, cx| {
            if matches!(event, DockEvent::LayoutChanged)
                && let Ok(layout) = serde_json::to_string(&area.read(cx).dump(cx))
            {
                crate::shell::settings::set(LAYOUT, &layout);
            }
        });
        Self {
            area,
            explorer: explorer_id,
            output: output_id,
            _layout_subscription: layout_subscription,
        }
    }

    pub(super) fn move_explorer(&self, right: bool, window: &mut Window, cx: &mut App) {
        self.area.update(cx, |area, cx| {
            let Some(node) = area
                .layout(DockPlacement::Center)
                .map(|tree| tree.root().id())
            else {
                return;
            };
            let placement = if right {
                Placement::Right
            } else {
                Placement::Left
            };
            let width = saved_pane_size(EXPLORER_WIDTH, 170., 96., 280.);
            area.move_panel(
                self.explorer,
                InsertTarget::Split {
                    node,
                    placement,
                    size: Some(px(width)),
                },
                window,
                cx,
            );
        });
    }

    pub(super) fn reveal_output(&self, window: &mut Window, cx: &mut App) {
        self.area.update(cx, |area, cx| {
            for placement in [
                DockPlacement::Left,
                DockPlacement::Right,
                DockPlacement::Bottom,
            ] {
                if !area.is_dock_open(placement)
                    && area
                        .layout(placement)
                        .is_some_and(|tree| tree.find_panel_node(self.output).is_some())
                {
                    area.toggle_dock(placement, window, cx);
                    break;
                }
            }
            area.select_panel(self.output, window, cx);
        });
    }

    pub(super) fn render(&self, trace: bool) -> Div {
        div()
            .w_full()
            .h(px(if trace { 530. } else { 380. }))
            .flex_none()
            .child(self.area.clone())
    }
}

fn default_layout(panes: &[Arc<dyn BasePanelView>; 3], cx: &App) -> DockLayout {
    let width = saved_pane_size(EXPLORER_WIDTH, 170., 96., 280.);
    let height = saved_pane_size(
        "vba-inspector-editor-output.code-height-80",
        300.,
        120.,
        316.,
    );
    let tabs = |index: usize| DockLayout::tabs().panel_view(panes[index].clone(), cx);
    let editors = DockLayout::v_split()
        .child(tabs(1), Some(px(height)))
        .child(tabs(2), None);
    if crate::shell::settings::get(EXPLORER_SIDE).as_deref() == Some("right") {
        DockLayout::h_split()
            .child(editors, None)
            .child(tabs(0), Some(px(width)))
    } else {
        DockLayout::h_split()
            .child(tabs(0), Some(px(width)))
            .child(editors, None)
    }
}

type SavedDock = (DockPlacement, DockLayout, Pixels, bool);

fn restore(
    state: DockAreaState,
    attach: &impl Fn(DockLayout, usize) -> DockLayout,
) -> Option<(DockLayout, Vec<SavedDock>)> {
    if state.version != Some(VERSION) {
        return None;
    }
    let mut used = [false; 3];
    let center = restore_pane(&state.center, attach, &mut used, 0)?;
    let mut docks = Vec::new();
    for (placement, dock) in [
        (DockPlacement::Left, state.left_dock),
        (DockPlacement::Right, state.right_dock),
        (DockPlacement::Bottom, state.bottom_dock),
    ] {
        if let Some(dock) = dock {
            if dock.placement() != placement {
                return None;
            }
            let size = bounded_size(dock.size())?;
            let layout = restore_pane(dock.panel(), attach, &mut used, 0)?;
            docks.push((placement, layout, size, dock.open()));
        }
    }
    used.into_iter().all(|pane| pane).then_some((center, docks))
}

fn bounded_size(size: Pixels) -> Option<Pixels> {
    (size > px(0.) && f32::from(size).is_finite()).then_some(size)
}

fn restore_pane(
    state: &PanelState,
    attach: &impl Fn(DockLayout, usize) -> DockLayout,
    used: &mut [bool; 3],
    depth: usize,
) -> Option<DockLayout> {
    if depth > 6 || !(1..=PANES.len()).contains(&state.children.len()) {
        return None;
    }
    match &state.info {
        PanelInfo::Tabs { active_index } if *active_index < state.children.len() => {
            let mut tabs = DockLayout::tabs().active_index(*active_index);
            for child in &state.children {
                let index = PANES.iter().position(|name| *name == child.panel_name)?;
                if used[index]
                    || !child.children.is_empty()
                    || !matches!(child.info, PanelInfo::Panel(_))
                {
                    return None;
                }
                used[index] = true;
                tabs = attach(tabs, index);
            }
            Some(tabs)
        }
        PanelInfo::Stack { axis, sizes } if sizes.len() == state.children.len() && *axis <= 1 => {
            let mut split = if *axis == 0 {
                DockLayout::h_split()
            } else {
                DockLayout::v_split()
            };
            for (child, size) in state.children.iter().zip(sizes) {
                let size = if *size == px(0.) {
                    None
                } else {
                    Some(bounded_size(*size)?)
                };
                split = split.child(restore_pane(child, attach, used, depth + 1)?, size);
            }
            Some(split)
        }
        _ => None,
    }
}

#[derive(Clone, Copy)]
enum PaneKind {
    Explorer,
    Code,
    Output,
}

struct WorkspacePane {
    editor: WeakEntity<SlideEditor>,
    kind: PaneKind,
    focus: FocusHandle,
}

impl EventEmitter<PanelEvent> for WorkspacePane {}

impl Focusable for WorkspacePane {
    fn focus_handle(&self, _: &App) -> FocusHandle {
        self.focus.clone()
    }
}

impl BasePanel for WorkspacePane {
    fn panel_name(&self) -> &'static str {
        PANES[self.kind as usize]
    }

    fn closable(&self, _: &App) -> bool {
        false
    }
}

impl Panel for WorkspacePane {
    fn title(&mut self, _: &mut Window, _: &mut Context<Self>) -> impl IntoElement {
        text(match self.kind {
            PaneKind::Explorer => "xlsx.vba-project-explorer",
            PaneKind::Code => "xlsx.vba-edit-source",
            PaneKind::Output => "xlsx.vba-output",
        })
    }
}

impl Render for WorkspacePane {
    fn render(&mut self, _: &mut Window, cx: &mut Context<Self>) -> impl IntoElement {
        let content = self.editor.update(cx, |editor, cx| {
            let Some(panel) = editor.wb().panels.vba_inspector.as_ref() else {
                return div();
            };
            match self.kind {
                PaneKind::Explorer => panel.project_explorer(cx),
                PaneKind::Code => code_pane(panel, editor.is_read_only(), cx),
                PaneKind::Output => div().size_full().child(output_pane(panel)),
            }
        });
        div()
            .size_full()
            .when(matches!(self.kind, PaneKind::Explorer), |this| {
                this.track_focus(&self.focus)
            })
            .child(content.unwrap_or_else(|_| div()))
    }
}

pub(super) fn code_pane(
    panel: &VbaInspector,
    read_only: bool,
    cx: &mut Context<SlideEditor>,
) -> Div {
    debugging::code_container(cx).size_full().child(
        Editor::new(&panel.code)
            .h(relative(1.))
            .readonly(read_only || panel.debug_run.is_some())
            .aria_label(text(if read_only {
                "xlsx.vba-inspect-source"
            } else {
                "xlsx.vba-edit-source"
            })),
    )
}

pub(super) fn output_pane(panel: &VbaInspector) -> Textarea {
    Textarea::new(&panel.output)
        .readonly(true)
        .h(relative(1.))
        .aria_label(text("xlsx.vba-output"))
}

#[cfg(test)]
mod tests {
    use std::cell::RefCell;

    use gpui_kit::{
        Axis,
        component::dock::{DockAreaState, DockPlacement, DockState, PanelInfo, PanelState},
        px,
    };

    use super::{PANES, VERSION, restore};

    fn tabs(names: &[&str], active_index: usize) -> PanelState {
        PanelState {
            panel_name: "TabPanel".into(),
            children: names.iter().map(|name| PanelState::new(*name)).collect(),
            info: PanelInfo::tabs(active_index),
        }
    }

    #[test]
    fn vba_workspace_layout_restores_tabs_and_rejects_incomplete_or_duplicate_panes() {
        let state = DockAreaState {
            version: Some(VERSION),
            center: PanelState {
                panel_name: "StackPanel".into(),
                children: vec![tabs(&[PANES[1], PANES[0]], 1)],
                info: PanelInfo::stack(vec![px(0.)], Axis::Horizontal),
            },
            bottom_dock: Some(DockState::new(
                tabs(&[PANES[2]], 0),
                DockPlacement::Bottom,
                px(96.),
                true,
            )),
            ..DockAreaState::default()
        };
        let serialized = serde_json::to_string(&state).unwrap();
        let attached = RefCell::new(Vec::new());
        let (_, docks) = restore(
            serde_json::from_str(&serialized).unwrap(),
            &|tabs, index| {
                attached.borrow_mut().push(PANES[index]);
                tabs
            },
        )
        .unwrap();
        assert_eq!(*attached.borrow(), [PANES[1], PANES[0], PANES[2]]);
        assert_eq!(docks.len(), 1);
        assert_eq!(docks[0].0, DockPlacement::Bottom);
        assert_eq!(docks[0].2, px(96.));
        assert!(docks[0].3);

        let attach = |tabs, _| tabs;
        let mut missing = state.clone();
        missing.bottom_dock = None;
        assert!(restore(missing, &attach).is_none());
        let mut duplicate = state.clone();
        duplicate.center = tabs(&[PANES[0], PANES[0]], 0);
        assert!(restore(duplicate, &attach).is_none());
        let mut unknown = state.clone();
        unknown.center = tabs(&[PANES[0], "other"], 0);
        assert!(restore(unknown, &attach).is_none());
        let mut invalid_size = state.clone();
        invalid_size.center.info = PanelInfo::stack(vec![px(-1.)], Axis::Horizontal);
        assert!(restore(invalid_size, &attach).is_none());
        let mut wrong_version = state;
        wrong_version.version = Some(VERSION + 1);
        assert!(restore(wrong_version, &attach).is_none());
    }
}
