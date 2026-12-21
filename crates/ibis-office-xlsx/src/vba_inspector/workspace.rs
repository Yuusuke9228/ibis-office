// SPDX-License-Identifier: AGPL-3.0-only

use std::{cell::Cell, rc::Rc, sync::Arc};

use gpui_kit::base::ElementExt as _;
use gpui_kit::component::{
    Placement, Root,
    dock::{
        BasePanel, BasePanelView, DockArea, DockAreaState, DockEvent, DockLayout, DockPlacement,
        DockSkin, InsertTarget, Panel, PanelEvent, PanelId, PanelInfo, PanelState, panel_handle,
    },
    h_flex,
    input::{Editor, EditorState, Textarea, TextareaState},
    menu::DropdownMenu,
    v_flex,
};
use gpui_kit::prelude::FluentBuilder as _;
use gpui_kit::*;

use super::{EXPLORER_SIDE, VbaInspector, debugging};
use crate::ext::*;
use crate::shell::{editor::BaseEditor, i18n::text};
use crate::vba_editor::saved_pane_size;

const EXPLORER_WIDTH: &str = "vba.project.explorer-width";
const LAYOUT: &str = "vba.project.pane-layout";
const VERSION: usize = 2;
const PANES: [&str; 4] = [
    "vba-project-explorer",
    "vba-source",
    "vba-output",
    "vba-properties",
];

pub(super) struct Workspace {
    area: Entity<DockArea>,
    panes: [PanelId; PANES.len()],
    home: AnyWindowHandle,
    drop_bounds: Rc<Cell<Option<Bounds<Pixels>>>>,
    explorer: PanelId,
    output: PanelId,
    detached: Entity<DetachedPanes>,
    _layout_subscription: Subscription,
    _window_closed: Subscription,
}

#[derive(Default)]
struct DetachedPanes {
    windows: [Option<AnyWindowHandle>; PANES.len()],
}

impl DetachedPanes {
    fn close_all(&mut self, cx: &mut App) {
        let windows = std::mem::take(&mut self.windows);
        if windows.iter().any(Option::is_some) {
            cx.defer(move |cx| {
                for handle in windows.into_iter().flatten() {
                    let _ = handle.update(cx, |_, window, _| window.remove_window());
                }
            });
        }
    }
}

impl Workspace {
    pub(super) fn reset_layout(
        code: &Entity<EditorState>,
        output: &Entity<TextareaState>,
        window: &mut Window,
        cx: &mut Context<BaseEditor>,
    ) -> Self {
        crate::shell::settings::remove(LAYOUT);
        Self::new(code, output, window, cx)
    }

    pub(super) fn new(
        code: &Entity<EditorState>,
        output: &Entity<TextareaState>,
        window: &mut Window,
        cx: &mut Context<BaseEditor>,
    ) -> Self {
        let code_focus = Focusable::focus_handle(code.read(cx), cx);
        let output_focus = Focusable::focus_handle(output.read(cx), cx);
        let owner = cx.entity();
        let home = window.window_handle();
        let detached = cx.new(|cx: &mut Context<DetachedPanes>| {
            cx.on_release(DetachedPanes::close_all).detach();
            cx.observe(&owner, |state, owner, cx| {
                if !owner
                    .read(cx)
                    .wb()
                    .panels
                    .vba_inspector
                    .as_ref()
                    .is_some_and(|panel| panel.open)
                    && state.windows.iter().any(Option::is_some)
                {
                    state.close_all(cx);
                    cx.notify();
                }
            })
            .detach();
            DetachedPanes::default()
        });
        let mut pane = |kind, focus: Option<FocusHandle>| {
            cx.new(|cx| {
                cx.observe(&owner, |_, _, cx| cx.notify()).detach();
                cx.observe(&detached, |_, _, cx| cx.notify()).detach();
                WorkspacePane {
                    editor: owner.downgrade(),
                    kind,
                    focus: focus.unwrap_or_else(|| cx.focus_handle()),
                    detached: detached.downgrade(),
                    floating: false,
                    dragging_to_dock: false,
                    home,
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
            panel_handle(pane(PaneKind::Properties, None)),
        ];
        let panel_ids = std::array::from_fn(|index| panes[index].panel_id(cx));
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
        let window_closed = observe_closed_panes(&detached, &area, panel_ids, home, cx);
        Self {
            area,
            panes: panel_ids,
            home,
            drop_bounds: Rc::default(),
            explorer: explorer_id,
            output: output_id,
            detached,
            _layout_subscription: layout_subscription,
            _window_closed: window_closed,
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
            reveal_panel(area, self.output, window, cx);
        });
    }

    pub(super) fn show_definition(
        &self, output: &Entity<TextareaState>, details: &str, window: &mut Window, cx: &mut App,
    ) {
        let display = |window: &mut Window, cx: &mut App| {
            output.update(cx, |output, cx| {
                output.set_value(details, window, cx);
                output.focus(window, cx);
            });
        };
        if !self.focus_detached_output(display, cx) {
            if window.window_handle() == self.home {
                self.reveal_output(window, cx);
                display(window, cx);
            } else {
                let _ = self.home.update(cx, |_, window, cx| {
                    crate::shell::front::focus_tool_window(window);
                    self.reveal_output(window, cx);
                    display(window, cx);
                });
            }
        }
    }

    pub(super) fn output_is_detached(&self, cx: &App) -> bool {
        self.detached.read(cx).windows[PaneKind::Output as usize].is_some()
    }

    pub(super) fn focus_detached_output(
        &self,
        focus: impl FnOnce(&mut Window, &mut App),
        cx: &mut App,
    ) -> bool {
        self.focus_detached_pane(PaneKind::Output, focus, cx)
    }

    pub(super) fn reveal_code(
        &self,
        focus: impl Fn(&mut Window, &mut App),
        window: &mut Window,
        cx: &mut App,
    ) {
        if !self.focus_detached_pane(PaneKind::Code, &focus, cx) {
            self.area.update(cx, |area, cx| {
                reveal_panel(area, self.panes[PaneKind::Code as usize], window, cx);
            });
            focus(window, cx);
        }
    }

    pub(super) fn focus_designer(&self, focus: &FocusHandle, window: &mut Window, cx: &mut App) {
        if window.window_handle() == self.home {
            focus.focus(window, cx);
        } else {
            let _ = self.home.update(cx, |_, window, cx| {
                crate::shell::front::focus_tool_window(window);
                focus.focus(window, cx);
            });
        }
    }

    fn focus_detached_pane(
        &self,
        kind: PaneKind,
        focus: impl FnOnce(&mut Window, &mut App),
        cx: &mut App,
    ) -> bool {
        self.detached.read(cx).windows[kind as usize].is_some_and(|handle| {
            handle
                .update(cx, |_, window, cx| {
                    crate::shell::front::focus_tool_window(window);
                    focus(window, cx);
                })
                .is_ok()
        })
    }

    fn redock(&self, kind: PaneKind, placement: Option<Placement>, cx: &mut App) {
        let area = self.area.clone();
        let home = self.home;
        let panel = self.panes[kind as usize];
        self.detached.update(cx, |state, cx| {
            let Some(floating) = state.windows[kind as usize].take() else {
                return;
            };
            cx.notify();
            cx.defer(move |cx| {
                let _ = floating.update(cx, |_, window, _| window.remove_window());
                let _ = home.update(cx, |_, window, cx| {
                    crate::shell::front::focus_tool_window(window);
                    area.update(cx, |area, cx| {
                        reattach_pane(area, panel, placement, window, cx);
                    });
                });
            });
        });
    }

    pub(super) fn redock_all(&self, cx: &mut App) {
        self.detached.update(cx, |state, cx| {
            state.close_all(cx);
            cx.notify();
        });
    }

    pub(super) fn render(&self, trace: bool) -> Div {
        let bounds = Rc::clone(&self.drop_bounds);
        div()
            .w_full()
            .h(px(if trace { 530. } else { 380. }))
            .flex_none()
            .on_prepaint(move |area, _, _| bounds.set(Some(area)))
            .child(self.area.clone())
    }
}

fn observe_closed_panes(
    detached: &Entity<DetachedPanes>,
    area: &Entity<DockArea>,
    panel_ids: [PanelId; PANES.len()],
    home: AnyWindowHandle,
    cx: &App,
) -> Subscription {
    let closed_state = detached.downgrade();
    let dock_area = area.downgrade();
    cx.on_window_closed(move |cx, closed| {
        let _ = closed_state.update(cx, |state, cx| {
            let Some(index) = state
                .windows
                .iter()
                .position(|entry| entry.is_some_and(|handle| handle.window_id() == closed))
            else {
                return;
            };
            state.windows[index] = None;
            cx.notify();
            let dock_area = dock_area.clone();
            cx.defer(move |cx| {
                let _ = home.update(cx, |_, window, cx| {
                    let _ = dock_area.update(cx, |area, cx| {
                        crate::shell::front::focus_tool_window(window);
                        reattach_pane(area, panel_ids[index], None, window, cx);
                    });
                });
            });
        });
    })
}

fn reattach_pane(
    area: &mut DockArea,
    panel: PanelId,
    placement: Option<Placement>,
    window: &mut Window,
    cx: &mut Context<DockArea>,
) {
    if let Some(placement) = placement
        && let Some(node) = area
            .layout(DockPlacement::Center)
            .map(|tree| tree.root().id())
    {
        let size = if placement.is_horizontal() {
            px(220.)
        } else {
            px(140.)
        };
        area.move_panel(
            panel,
            InsertTarget::Split {
                node,
                placement,
                size: Some(size),
            },
            window,
            cx,
        );
    }
    reveal_panel(area, panel, window, cx);
    if let Some(view) = area.panel(panel) {
        view.focus_handle(cx).focus(window, cx);
    }
}

fn reveal_panel(
    area: &mut DockArea,
    panel: PanelId,
    window: &mut Window,
    cx: &mut Context<DockArea>,
) {
    for placement in [
        DockPlacement::Left,
        DockPlacement::Right,
        DockPlacement::Bottom,
    ] {
        if !area.is_dock_open(placement)
            && area
                .layout(placement)
                .is_some_and(|tree| tree.find_panel_node(panel).is_some())
        {
            area.toggle_dock(placement, window, cx);
            break;
        }
    }
    area.select_panel(panel, window, cx);
}

fn default_layout(panes: &[Arc<dyn BasePanelView>; PANES.len()], cx: &App) -> DockLayout {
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
    let project = DockLayout::v_split()
        .child(tabs(0), None)
        .child(tabs(3), Some(px(115.)));
    if crate::shell::settings::get(EXPLORER_SIDE).as_deref() == Some("right") {
        DockLayout::h_split()
            .child(editors, None)
            .child(project, Some(px(width)))
    } else {
        DockLayout::h_split()
            .child(project, Some(px(width)))
            .child(editors, None)
    }
}

type SavedDock = (DockPlacement, DockLayout, Pixels, bool);

fn restore(
    state: DockAreaState,
    attach: &impl Fn(DockLayout, usize) -> DockLayout,
) -> Option<(DockLayout, Vec<SavedDock>)> {
    let migrating = state.version == Some(1);
    if !migrating && state.version != Some(VERSION) {
        return None;
    }
    let mut used = [false; PANES.len()];
    let mut center = restore_pane(&state.center, attach, &mut used, 0)?;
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
    if migrating && !used[3] {
        center = DockLayout::h_split()
            .child(center, None)
            .child(attach(DockLayout::tabs(), 3), Some(px(160.)));
        used[3] = true;
    }
    used.into_iter().all(|pane| pane).then_some((center, docks))
}

fn bounded_size(size: Pixels) -> Option<Pixels> {
    (size > px(0.) && f32::from(size).is_finite()).then_some(size)
}

fn restore_pane(
    state: &PanelState,
    attach: &impl Fn(DockLayout, usize) -> DockLayout,
    used: &mut [bool; PANES.len()],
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
    Properties,
}

struct WorkspacePane {
    editor: WeakEntity<BaseEditor>,
    kind: PaneKind,
    focus: FocusHandle,
    detached: WeakEntity<DetachedPanes>,
    floating: bool,
    dragging_to_dock: bool,
    home: AnyWindowHandle,
}

impl PaneKind {
    fn title(self) -> &'static str {
        match self {
            Self::Explorer => "xlsx.vba-project-explorer",
            Self::Code => "xlsx.vba-edit-source",
            Self::Output => "xlsx.vba-output",
            Self::Properties => "xlsx.vba-properties",
        }
    }
}

fn content_origin(frame: Bounds<Pixels>, viewport: Size<Pixels>) -> Point<Pixels> {
    // Native macOS frames include the title bar. Mouse events and dock bounds
    // are relative to the content view. Windows reports client bounds already.
    frame.origin + point(px(0.), (frame.size.height - viewport.height).max(px(0.)))
}

fn dock_drop_side(bounds: Bounds<Pixels>, cursor: Point<Pixels>) -> Option<Placement> {
    if !bounds.contains(&cursor) {
        return None;
    }
    let left = cursor.x - bounds.left();
    let top = cursor.y - bounds.top();
    [
        (left, Placement::Left),
        (bounds.right() - cursor.x, Placement::Right),
        (top, Placement::Top),
        (bounds.bottom() - cursor.y, Placement::Bottom),
    ]
    .into_iter()
    .filter(|(distance, _)| *distance <= px(48.))
    .min_by(|a, b| a.0.partial_cmp(&b.0).unwrap_or(std::cmp::Ordering::Equal))
    .map(|(_, side)| side)
}

impl WorkspacePane {
    fn detach(&self, cx: &mut Context<Self>) {
        let Some(state) = self.detached.upgrade() else {
            return;
        };
        let kind = self.kind;
        if state.read(cx).windows[kind as usize].is_some() {
            return;
        }
        let editor = self.editor.clone();
        let weak = self.detached.clone();
        let focus = self.focus.clone();
        let home = self.home;
        let size = match kind {
            PaneKind::Explorer | PaneKind::Properties => size(px(340.), px(350.)),
            PaneKind::Code => size(px(760.), px(570.)),
            PaneKind::Output => size(px(620.), px(320.)),
        };
        let options = WindowOptions {
            window_bounds: Some(WindowBounds::Windowed(Bounds::centered(None, size, cx))),
            titlebar: Some(TitlebarOptions {
                title: Some(text(kind.title()).into()),
                ..Default::default()
            }),
            ..Default::default()
        };
        let opened = cx.open_window(options, move |window, cx| {
            let pane = cx.new(|cx| {
                if let Some(owner) = editor.upgrade() {
                    cx.observe(&owner, |_, _, cx| cx.notify()).detach();
                }
                Self {
                    editor,
                    kind,
                    focus: focus.clone(),
                    detached: weak,
                    floating: true,
                    dragging_to_dock: false,
                    home,
                }
            });
            focus.focus(window, cx);
            cx.new(|cx| Root::new(pane, window, cx))
        });
        if let Ok(handle) = opened {
            state.update(cx, |state, cx| {
                state.windows[kind as usize] = Some(handle.into());
                cx.notify();
            });
        }
    }

    fn finish_dock_drag(
        &mut self,
        event: &MouseUpEvent,
        window: &mut Window,
        cx: &mut Context<Self>,
    ) {
        if !std::mem::take(&mut self.dragging_to_dock)
            || Bounds::new(point(px(0.), px(0.)), window.viewport_size()).contains(&event.position)
        {
            return;
        }
        let cursor = content_origin(window.bounds(), window.viewport_size()) + event.position;
        let display = window.display(cx).map(|display| display.id());
        let destination = self.home.update(cx, |_, home, cx| {
            (display.is_some() && home.display(cx).map(|display| display.id()) == display)
                .then_some(cursor - content_origin(home.bounds(), home.viewport_size()))
        });
        let Ok(Some(cursor)) = destination else {
            return;
        };
        let _ = self.editor.update(cx, |editor, cx| {
            if let Some(inspector) = editor.wb().panels.vba_inspector.as_ref()
                && inspector.open
                && !inspector.docked
                && let Some(placement) = inspector
                    .workspace
                    .drop_bounds
                    .get()
                    .and_then(|bounds| dock_drop_side(bounds, cursor))
            {
                inspector.workspace.redock(self.kind, Some(placement), cx);
            }
        });
    }

    fn redock(&self, cx: &mut Context<Self>) {
        let _ = self.editor.update(cx, |editor, cx| {
            if let Some(panel) = editor.wb().panels.vba_inspector.as_ref() {
                panel.workspace.redock(self.kind, None, cx);
            }
        });
    }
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
        text(self.kind.title())
    }
}

impl Render for WorkspacePane {
    fn render(&mut self, _: &mut Window, cx: &mut Context<Self>) -> impl IntoElement {
        use crate::shell::chrome::action_button;

        let detached = self
            .detached
            .upgrade()
            .and_then(|state| state.read(cx).windows[self.kind as usize]);
        let show_body = self.floating || detached.is_none();
        let content = self.editor.update(cx, |editor, cx| {
            let Some(panel) = editor.wb().panels.vba_inspector.as_ref() else {
                return div();
            };
            match self.kind {
                PaneKind::Explorer => panel.project_explorer(cx),
                PaneKind::Code => code_pane(panel, editor.is_read_only(), cx),
                PaneKind::Output => v_flex()
                    .size_full()
                    .children(
                        panel
                            .debug_expression
                            .as_ref()
                            .filter(|_| {
                                self.floating
                                    && panel.debug_run.as_ref().is_some_and(|run| run.paused)
                            })
                            .map(|expression| {
                                expression.render(cx, debugging::evaluate_expression)
                            }),
                    )
                    .child(div().flex_1().min_h_0().child(output_pane(panel, editor.wb().panels.vba_events.as_deref()))),
                PaneKind::Properties => panel.module_properties(editor.is_read_only(), cx),
            }
        });
        let controls = h_flex()
            .gap_1()
            .flex_none()
            .p_1()
            .when(!self.floating && detached.is_none(), |bar| {
                bar.child(
                    action_button(("vba-pane-undock", self.kind as usize))
                        .label(text("xlsx.vba-undock-pane"))
                        .on_click(cx.listener(|pane, _, _, cx| pane.detach(cx))),
                )
            })
            .when_some(detached.filter(|_| !self.floating), |bar, handle| {
                bar.child(
                    action_button(("vba-pane-raise", self.kind as usize))
                        .label(text("xlsx.vba-show-pane-window"))
                        .on_click(move |_, _, cx| {
                            let _ = handle.update(cx, |_, window, _| crate::shell::front::focus_tool_window(window));
                        }),
                )
            })
            .when(self.floating || detached.is_some(), |bar| {
                bar.child(
                    action_button(("vba-pane-redock", self.kind as usize))
                        .label(text("xlsx.vba-redock-pane"))
                        .on_click(cx.listener(|pane, _, _, cx| pane.redock(cx))),
                )
            })
            .when(self.floating, |bar| {
                use crate::shell::chrome::{MenuItem, fill_menu};

                let home = self.home;
                let editor = self.editor.clone();
                let kind = self.kind;
                bar.child(
                    action_button(("vba-pane-redock-at", kind as usize))
                        .label(text("xlsx.vba-redock-at"))
                        .dropdown_menu(move |menu, window, cx| {
                            let entries = [
                                ("xlsx.vba-redock-left", Placement::Left),
                                ("xlsx.vba-redock-right", Placement::Right),
                                ("xlsx.vba-redock-top", Placement::Top),
                                ("xlsx.vba-redock-bottom", Placement::Bottom),
                            ]
                            .map(|(key, side)| {
                                MenuItem::tr(key)
                                    .on(move |editor, _, cx| {
                                        if let Some(inspector) =
                                            editor.wb().panels.vba_inspector.as_ref()
                                        {
                                            inspector.workspace.redock(kind, Some(side), cx);
                                        }
                                    })
                                    .into()
                            });
                            fill_menu(menu, &entries, &editor, window, cx)
                        }),
                )
                .child(
                    action_button(("vba-pane-show-workbook", self.kind as usize))
                        .label(text("xlsx.vba-show-workbook"))
                        .on_click(move |_, _, cx| {
                            let _ = home.update(cx, |_, window, _| crate::shell::front::focus_tool_window(window));
                        }),
                )
            });
        v_flex()
            .size_full()
            .min_h_0()
            .when(self.floating, |pane| {
                pane.on_key_down(cx.listener(|pane, event: &KeyDownEvent, _, cx| {
                    let key = &event.keystroke;
                    if key.key == "escape" && pane.dragging_to_dock {
                        pane.dragging_to_dock = false;
                        cx.stop_propagation();
                        return;
                    }
                    if key.key == "w"
                        && key.modifiers.secondary()
                        && key.modifiers.number_of_modifiers() == 1
                    {
                        cx.stop_propagation();
                        pane.redock(cx);
                    }
                }))
            })
            .when(
                matches!(self.kind, PaneKind::Explorer | PaneKind::Properties),
                |this| this.track_focus(&self.focus),
            )
            .child(controls)
            .when(self.floating, |pane| {
                pane.child(
                    div()
                        .id("vba-pane-drag-to-dock")
                        .cursor_move()
                        .p_1()
                        .text_sm()
                        .child(text("xlsx.vba-drag-to-dock"))
                        .on_mouse_down(
                            MouseButton::Left,
                            cx.listener(|pane, _, _, _| {
                                pane.dragging_to_dock = true;
                            }),
                        )
                        .on_mouse_up(MouseButton::Left, cx.listener(Self::finish_dock_drag))
                        .on_mouse_up_out(MouseButton::Left, cx.listener(Self::finish_dock_drag)),
                )
            })
            .when(show_body, |pane| {
                pane.child(
                    div()
                        .flex_1()
                        .min_h_0()
                        .overflow_hidden()
                        .child(content.unwrap_or_else(|_| div())),
                )
            })
    }
}

pub(super) fn code_pane(
    panel: &VbaInspector,
    read_only: bool,
    cx: &mut Context<BaseEditor>,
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

pub(super) fn output_pane(panel: &VbaInspector, events: Option<&super::WorkbookEvents>) -> Div {
    let history = events.map(|events| events.runtime.event_output()).unwrap_or_default();
    let output = Textarea::new(&panel.output)
        .readonly(true)
        .h(relative(1.))
        .aria_label(text("xlsx.vba-output"));
    v_flex().size_full()
        .child(div().flex_1().min_h_0().child(output))
        .when(!history.is_empty(), |pane| pane.child(
            div().id("workbook-event-output").max_h(relative(0.5)).overflow_y_scroll()
                .text_sm().child(history)
        ))
}

#[cfg(test)]
mod tests {
    use std::cell::RefCell;

    use gpui_kit::{
        Axis,
        component::dock::{
            DockAreaState, DockPlacement, DockState, PanelId, PanelInfo, PanelState,
        },
        px,
    };

    use super::{PANES, VERSION, restore};

    #[test]
    fn vba_workspace_dock_drag_selects_only_the_nearest_inside_edge() {
        use gpui_kit::{Bounds, component::Placement, point, size};

        let bounds = Bounds::new(point(px(40.), px(80.)), size(px(360.), px(240.)));
        for (x, y, expected) in [
            (50., 200., Some(Placement::Left)),
            (392., 200., Some(Placement::Right)),
            (200., 83., Some(Placement::Top)),
            (200., 317., Some(Placement::Bottom)),
            (43., 95., Some(Placement::Left)),
            (30., 200., None),
            (200., 200., None),
        ] {
            assert_eq!(super::dock_drop_side(bounds, point(px(x), px(y))), expected);
        }
    }

    #[test]
    fn vba_workspace_dock_drag_translates_between_client_views() {
        use gpui_kit::{Bounds, component::Placement, point, size};

        let source = Bounds::new(point(px(300.), px(40.)), size(px(220.), px(234.)));
        let destination = Bounds::new(point(px(40.), px(300.)), size(px(700.), px(500.)));
        let cursor = super::content_origin(source, size(px(220.), px(200.)))
            + point(px(200.), px(243.))
            - super::content_origin(destination, destination.size);
        let editor = Bounds::new(point(px(20.), px(8.)), size(px(660.), px(460.)));

        assert_eq!(cursor, point(px(460.), px(17.)));
        assert_eq!(super::dock_drop_side(editor, cursor), Some(Placement::Top));
    }

    #[test]
    fn vba_workspace_redock_reveals_and_focuses_the_returning_pane() {
        use std::sync::Arc;

        use gpui_kit::*;

        let mut app = HeadlessAppContext::new(Arc::new(NoopTextSystem));
        let home = app
            .open_window(size(px(1000.), px(650.)), |_, cx| cx.new(|_| Empty))
            .unwrap();
        let floating = app
            .open_window(size(px(480.), px(300.)), |_, cx| cx.new(|_| Empty))
            .unwrap();
        let unrelated = app
            .open_window(size(px(200.), px(150.)), |_, cx| cx.new(|_| Empty))
            .unwrap();
        let (state, _subscription, _area, focus) = app
            .update_window(home.into(), |_, window, cx| {
                let code_focus = cx.focus_handle();
                let pane = |kind, focus, cx: &mut App| {
                    cx.new(|_| super::WorkspacePane {
                        editor: WeakEntity::new_invalid(),
                        detached: WeakEntity::new_invalid(),
                        kind,
                        focus,
                        home: home.into(),
                        floating: false,
                        dragging_to_dock: false,
                    })
                };
                let code = pane(super::PaneKind::Code, code_focus.clone(), cx);
                let properties = pane(super::PaneKind::Properties, cx.focus_handle(), cx);
                let panel = PanelId::from(code.entity_id());
                let center = super::DockLayout::tabs().panel_view(
                    super::panel_handle(pane(super::PaneKind::Explorer, cx.focus_handle(), cx)),
                    cx,
                );
                let area = cx.new(|cx| super::DockArea::new("vba-reattach-test", None, window, cx));
                area.update(cx, |area, cx| {
                    area.set_center(center, window, cx);
                    let dock = super::DockLayout::tabs()
                        .panel_view(super::panel_handle(properties), cx)
                        .panel_view(super::panel_handle(code), cx);
                    area.set_dock(DockPlacement::Right, dock, window, cx);
                    if area.is_dock_open(DockPlacement::Right) {
                        area.toggle_dock(DockPlacement::Right, window, cx);
                    }
                    assert!(!area.is_dock_open(DockPlacement::Right));

                    super::reattach_pane(area, panel, None, window, cx);

                    assert!(area.is_dock_open(DockPlacement::Right));
                    assert_eq!(
                        area.dump(cx).right_dock.unwrap().panel().info,
                        PanelInfo::tabs(1)
                    );
                    assert!(code_focus.is_focused(window));

                    super::reattach_pane(area, panel, Some(super::Placement::Bottom), window, cx);

                    assert!(
                        area.layout(DockPlacement::Center)
                            .unwrap()
                            .find_panel_node(panel)
                            .is_some()
                    );
                    assert!(code_focus.is_focused(window));
                });
                let state = cx.new(|_| super::DetachedPanes::default());
                state.update(cx, |state, _| {
                    state.windows[super::PaneKind::Code as usize] = Some(floating.into())
                });
                let subscription =
                    super::observe_closed_panes(&state, &area, [panel; 4], home.into(), cx);
                window.blur(cx);
                (state, subscription, area, code_focus)
            })
            .unwrap();
        app.update_window(unrelated.into(), |_, window, _| window.remove_window())
            .unwrap();
        app.update(|cx| {
            assert_eq!(
                state.read(cx).windows[super::PaneKind::Code as usize],
                Some(floating.into())
            )
        });
        app.update_window(floating.into(), |_, window, _| window.remove_window())
            .unwrap();
        app.update_window(home.into(), |_, window, cx| {
            assert!(state.read(cx).windows.iter().all(Option::is_none));
            assert!(focus.is_focused(window));
        })
        .unwrap();
        if let Some(path) = std::env::var_os("IBIS_VBA_NATIVE_PANE_SAVE") {
            use crate::vba_inspector::{MAX_PROJECT_BYTES, inspect_project};
            let saved = ibis_formats::open(std::fs::read(path).unwrap()).unwrap();
            let bytes = saved.source.workbook_vba_project(MAX_PROJECT_BYTES).unwrap().unwrap();
            let modules = inspect_project(bytes).unwrap();
            let code = &modules.iter().find(|module| module.name == "Module1").unwrap().source;
            assert!(code.contains("Public Sub TestEntry()"));
            assert!(code.lines().any(|line| line == "'DraftBeforeCloseAndAfterClose"));
            assert!(modules.iter().any(|module| module.name == "UserForm1"));
        }
    }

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
                children: vec![tabs(&[PANES[1], PANES[0]], 1), tabs(&[PANES[3]], 0)],
                info: PanelInfo::stack(vec![px(0.), px(160.)], Axis::Horizontal),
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
        assert_eq!(*attached.borrow(), [PANES[1], PANES[0], PANES[3], PANES[2]]);
        assert_eq!(docks.len(), 1);
        assert_eq!(docks[0].0, DockPlacement::Bottom);
        assert_eq!(docks[0].2, px(96.));
        assert!(docks[0].3);

        let attach = |tabs, _| tabs;
        let mut previous = state.clone();
        previous.version = Some(1);
        previous.center = tabs(&[PANES[1], PANES[0]], 1);
        let migrated = RefCell::new(Vec::new());
        assert!(
            restore(previous, &|tabs, index| {
                migrated.borrow_mut().push(PANES[index]);
                tabs
            })
            .is_some()
        );
        assert_eq!(*migrated.borrow(), [PANES[1], PANES[0], PANES[2], PANES[3]]);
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
