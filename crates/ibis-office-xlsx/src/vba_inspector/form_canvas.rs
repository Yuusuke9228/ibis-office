// SPDX-License-Identifier: AGPL-3.0-only

use std::{cell::Cell, rc::Rc};

use gpui_kit::prelude::FluentBuilder as _;
use gpui_kit::base::ElementExt as _;
use gpui_kit::component::ActiveTheme as _;
use gpui_kit::component::input::RopeExt as _;
use gpui_kit::*;

use super::{Module, VbaInspector, VbaInspectorExtPrivate, form::FormDesign};
use crate::ext::*;
use crate::shell::{editor::SlideEditor, i18n::text};

pub(super) struct Designer {
    module: Option<usize>,
    tiles: Vec<Tile>,
    drag: Option<Drag>,
    focus: FocusHandle,
    pub(super) in_front: bool,
}

struct Tile {
    site: usize,
    caption: String,
    text_alignment: crate::vba_host::FormTextAlign,
    font: Option<crate::vba_host::form_fonts::FormFont>,
    width: f64,
    height: f64,
    resizable: bool,
}

impl Designer {
    pub(super) fn new(cx: &App) -> Self {
        Self {
            module: None,
            tiles: Vec::new(),
            drag: None,
            focus: cx.focus_handle(),
            in_front: false,
        }
    }

    pub(super) fn refresh(&mut self, index: usize, module: Option<&Module>) {
        if self.module == Some(index) {
            return;
        }
        self.module = Some(index);
        self.in_front = false;
        self.drag = None;
        self.tiles.clear();
        let Some(module) = module else { return };
        let Some(Ok(design)) = &module.design else {
            return;
        };
        let runtime = module
            .form_objects
            .as_deref()
            .and_then(|objects| design.instantiate(&module.name, objects).ok());
        self.tiles.extend(
            design
                .sites
                .iter()
                .enumerate()
                .filter(|(index, site)| site.depth == 0 && design.position(*index).is_some())
                .map(|(index, site)| {
                    let control = runtime.as_ref().and_then(|runtime| {
                        runtime
                            .controls
                            .iter()
                            .find(|control| control.parent.is_none() && control.name == site.name)
                    });
                    let (width, height) =
                        control.map_or((60., 18.), |control| (control.width, control.height));
                    let caption = control
                        .map(|control| control.caption.as_str())
                        .filter(|caption| !caption.is_empty())
                        .unwrap_or(&site.name);
                    Tile {
                        site: index,
                        resizable: module.form_objects.as_deref()
                            .is_some_and(|objects| design.control_size(objects, index).is_ok()),
                        caption: caption.to_owned(),
                        text_alignment: control
                            .map_or_else(Default::default, |control| control.editing.text_align),
                        font: control.and_then(|control| control.editing.font.clone()),
                        width,
                        height,
                    }
                }),
        );
    }
}

#[derive(Clone, Copy)]
struct Drag {
    module: usize,
    site: usize,
    origin: (f64, f64),
    resize: Option<(f64, f64)>,
    start: Point<Pixels>,
    cursor: Point<Pixels>,
    scale: f64,
}

impl Drag {
    fn size_at(self, cursor: Point<Pixels>) -> Option<(f64, f64)> {
        let (width, height) = self.resize?;
        let delta = cursor - self.start;
        Some((
            (width + f64::from(f32::from(delta.x)) / self.scale).max(1.),
            (height + f64::from(f32::from(delta.y)) / self.scale).max(1.),
        ))
    }

    fn position_at(self, cursor: Point<Pixels>) -> (f64, f64) {
        if self.resize.is_some() {
            return self.origin;
        }
        let delta = cursor - self.start;
        (
            self.origin.0 + f64::from(f32::from(delta.x)) / self.scale,
            self.origin.1 + f64::from(f32::from(delta.y)) / self.scale,
        )
    }

    fn apply(self, design: &mut FormDesign, cursor: Point<Pixels>) -> Result<bool, String> {
        let delta = cursor - self.start;
        if self.resize.is_some() || (delta.x.abs() < px(2.) && delta.y.abs() < px(2.)) {
            return Ok(false);
        }
        if design.position(self.site) != Some(self.origin) {
            return Ok(false);
        }
        let (left, top) = self.position_at(cursor);
        design.move_site(self.site, left, top)?;
        Ok(true)
    }
}

fn display_scale(width: f64, height: f64) -> f64 {
    (420. / width).min(230. / height).min(4. / 3.)
}

fn is_view_code(key: &Keystroke) -> bool {
    let modifiers = key.modifiers;
    key.key.eq_ignore_ascii_case("f7")
        && !modifiers.alt
        && !modifiers.control
        && !modifiers.shift
        && !modifiers.platform
}

pub(super) fn is_view_object(key: &Keystroke) -> bool {
    key.key.eq_ignore_ascii_case("f7")
        && key.modifiers.shift
        && key.modifiers.number_of_modifiers() == 1
}

fn control_event_offset(source: &str, control: &str) -> Option<usize> {
    let prefix = format!("{}_", control.to_lowercase());
    super::completion::procedure_outline(source)
        .into_iter()
        .find_map(|(name, offset)| {
            let lower = name.to_lowercase();
            let event = lower.strip_prefix(&prefix)?;
            matches!(
                event,
                "afterupdate"
                    | "beforeupdate"
                    | "change"
                    | "click"
                    | "dblclick"
                    | "enter"
                    | "exit"
                    | "keydown"
                    | "keypress"
                    | "keyup"
                    | "mousedown"
                    | "mousemove"
                    | "mouseup"
                    | "scroll"
                    | "spinup"
                    | "spindown"
                    | "dropbuttonclick"
                    | "beforedragover"
                    | "beforedroporpaste"
                    | "addcontrol"
                    | "removecontrol"
                    | "layout"
                    | "error"
            )
            .then_some(offset)
        })
}

// A double-click requests the default event. F7 remains navigation-only.
fn default_handler(source: &str, control: &str, kind: u16) -> Option<(Option<String>, usize)> {
    let event = match kind {
        12 | 14 | 17 | 21 | 24 | 26..=28 => "Click",
        16 | 18 | 23 | 25 | 47 | 57 => "Change",
        _ => return None,
    };
    let name = format!("{control}_{event}");
    if let Some((_, offset)) = super::completion::procedure_outline(source)
        .into_iter()
        .find(|(candidate, _)| candidate.to_lowercase() == name.to_lowercase())
    {
        return Some((None, offset));
    }
    // Never interpolate an unchecked workbook-provided site name into source.
    crate::vba_host::validate_control_name(control).ok()?;
    let newline = if source.contains("\r\n") { "\r\n" } else { "\n" };
    let mut draft = source.to_owned();
    if !draft.is_empty() {
        if !draft.ends_with('\n') {
            draft.push_str(newline);
        }
        draft.push_str(newline);
    }
    draft.push_str(&format!("Private Sub {name}(){newline}    "));
    let cursor = draft.len();
    draft.push_str(newline);
    draft.push_str("End Sub");
    draft.push_str(newline);
    Some((Some(draft), cursor))
}

pub(super) fn render(
    panel: &VbaInspector,
    design: &FormDesign,
    read_only: bool,
    cx: &mut Context<SlideEditor>,
) -> impl IntoElement {
    let (width, height) = design.designer_size();
    let (width, height) = (width.max(1.), height.max(1.));
    let scale = display_scale(width, height);
    let pixels = |value: f64| px((value * scale) as f32);
    let bounds = Rc::new(Cell::new(None));
    let theme = cx.theme();
    let (border, muted, primary, accent, background, foreground) = (
        theme.border,
        theme.muted,
        theme.primary,
        theme.accent,
        theme.background,
        theme.foreground,
    );
    let mut surface = div()
        .id("vba-form-placement")
        .track_focus(&panel.form_canvas.focus)
        .relative()
        .overflow_hidden()
        .w(pixels(width))
        .h(pixels(height))
        .border_1()
        .border_color(border)
        .bg(muted)
        .on_mouse_down(MouseButton::Left, {
            let focus = panel.form_canvas.focus.clone();
            move |_, window, cx| focus.focus(window, cx)
        })
        .on_prepaint({
            let bounds = Rc::clone(&bounds);
            move |rect, window, _| bounds.set(Some(rect.intersect(&window.content_mask().bounds)))
        })
        .capture_key_down(cx.listener(|editor, event: &KeyDownEvent, window, cx| {
            let handled = if is_view_code(&event.keystroke) {
                editor.show_selected_form_code(window, cx);
                true
            } else if event.keystroke.key == "escape" {
                editor.cancel_form_design_drag(cx)
            } else {
                editor.navigate_form_control(&event.keystroke, window, cx)
                    || editor.nudge_form_control(&event.keystroke, window, cx)
            };
            if handled {
                window.prevent_default();
                cx.stop_propagation();
            }
        }));
    if !read_only {
        let moved = cx.listener(|editor, event: &MouseMoveEvent, _, cx| {
            editor.update_form_design_drag(event, cx);
        });
        let ended = cx.listener(move |editor, event: &MouseUpEvent, window, cx| {
            if event.button == MouseButton::Left {
                let inside = bounds
                    .get()
                    .is_some_and(|rect| rect.contains(&event.position));
                editor.finish_form_design_drag(inside.then_some(event.position), window, cx);
            }
        });
        surface = surface.child(
            canvas(
                |_, _, _| {},
                move |_, _, window, _| {
                    window.on_mouse_event(move |event, phase, window, cx| {
                        if phase == DispatchPhase::Capture {
                            moved(event, window, cx);
                        }
                    });
                    window.on_mouse_event(move |event, phase, window, cx| {
                        if phase == DispatchPhase::Capture {
                            ended(event, window, cx);
                        }
                    });
                },
            )
            .absolute()
            .size_full(),
        );
    }
    for tile in &panel.form_canvas.tiles {
        let site = tile.site;
        let selected = site == panel.form_site;
        let Some(origin) = design.position(site) else {
            continue;
        };
        let (left, top) = panel
            .form_canvas
            .drag
            .filter(|drag| drag.site == site)
            .map_or(origin, |drag| drag.position_at(drag.cursor));
        let (width, height) = panel.form_canvas.drag
            .filter(|drag| drag.site == site)
            .and_then(|drag| drag.size_at(drag.cursor))
            .unwrap_or((tile.width, tile.height));
        let tile_view = div()
            .id(("vba-form-placement-site", site))
            .absolute()
            .left(pixels(left))
            .top(pixels(top))
            .w(pixels(width).max(px(8.)))
            .h(pixels(height).max(px(8.)))
            .border_1()
            .border_color(if selected { primary } else { border })
            .bg(if selected { accent } else { background })
            .text_color(foreground)
            .overflow_hidden()
            .whitespace_nowrap()
            .text_xs()
            .px_1()
            .text_align(tile.text_alignment.rendered())
            .when_some(tile.font.as_ref(), |element, font| font.caption(element, scale))
            .child(tile.caption.clone());
        let tile_view = if read_only {
            tile_view
        } else {
            tile_view.cursor_move().on_mouse_down(
                MouseButton::Left,
                cx.listener(move |editor, event: &MouseDownEvent, window, cx| {
                    if event.click_count == 2 {
                        editor.open_form_default_handler(site, window, cx);
                        cx.stop_propagation();
                    } else {
                        editor.begin_form_design_drag(site, scale, false, event.position, window, cx);
                    }
                }),
            )
        };
        surface = surface.child(tile_view.when(selected && !read_only && tile.resizable, |tile| {
            tile.child(
                div()
                    .id(("vba-form-control-resize", site))
                    .absolute()
                    .right_0()
                    .bottom_0()
                    .size(px(7.))
                    .bg(primary)
                    .cursor(CursorStyle::ResizeUpLeftDownRight)
                    .on_mouse_down(MouseButton::Left, cx.listener(move |editor, event: &MouseDownEvent, window, cx| {
                        editor.begin_form_design_drag(site, scale, true, event.position, window, cx);
                        cx.stop_propagation();
                    })),
            )
        }));
    }
    surface
}

#[ibis_office_macros::editor_ext(VbaFormCanvasExt)]
impl SlideEditor {
    fn open_form_default_handler(&mut self, site: usize, window: &mut Window, cx: &mut Context<Self>) {
        if self.is_read_only() {
            return;
        }
        let Some(panel) = self.wb_mut().panels.vba_inspector.as_mut() else { return };
        let Some(module) = panel.modules.get(panel.selected) else { return };
        if module.read_only || panel.debug_run.is_some() {
            return;
        }
        let Some(Ok(design)) = &module.design else { return };
        let Some(control) = design.sites.get(site) else { return };
        let handler = default_handler(&panel.code.read(cx).value(), &control.name, control.kind);
        panel.select_site(site, window, cx);
        let Some((replacement, offset)) = handler else {
            self.show_selected_form_code(window, cx);
            return;
        };
        panel.form_canvas.drag = None;
        panel.form_canvas.in_front = false;
        panel.workspace.reveal_code(
            |window, cx| {
                panel.code.update(cx, |editor, cx| {
                    if let Some(source) = &replacement {
                        editor.replace_all(source.clone(), window, cx);
                    }
                    let position = editor.text().offset_to_position(offset);
                    editor.set_cursor_position(position, window, cx);
                    editor.focus(window, cx);
                });
            },
            window,
            cx,
        );
        panel.store_draft(cx);
        cx.notify();
    }

    pub(super) fn show_selected_form_code(&mut self, window: &mut Window, cx: &mut Context<Self>) {
        let Some(panel) = self.wb_mut().panels.vba_inspector.as_mut() else {
            return;
        };
        let Some(Ok(design)) = &panel.modules[panel.selected].design else {
            return;
        };
        panel.form_canvas.in_front = false;
        let code = &panel.code;
        let target = design
            .sites
            .get(panel.form_site)
            .and_then(|site| control_event_offset(&code.read(cx).value(), &site.name));
        panel.workspace.reveal_code(
            |window, cx| {
                code.update(cx, |editor, cx| {
                    if let Some(offset) = target {
                        let position = editor.text().offset_to_position(offset);
                        editor.set_cursor_position(position, window, cx);
                    }
                    editor.focus(window, cx);
                });
            },
            window,
            cx,
        );
        cx.notify();
    }

    pub(super) fn show_selected_form_designer(&mut self, window: &mut Window, cx: &mut Context<Self>) -> bool {
        let Some(panel) = self.wb_mut().panels.vba_inspector.as_mut() else { return false; };
        if !matches!(&panel.modules[panel.selected].design, Some(Ok(_))) {
            return false;
        }
        panel.form_canvas.in_front = true;
        panel.workspace.focus_designer(&panel.form_canvas.focus, window, cx);
        cx.notify();
        true
    }

    fn navigate_form_control(
        &mut self,
        key: &Keystroke,
        window: &mut Window,
        cx: &mut Context<Self>,
    ) -> bool {
        if key.modifiers.number_of_modifiers() != 0 {
            return false;
        }
        let read_only = self.is_read_only();
        let Some(panel) = self.wb_mut().panels.vba_inspector.as_mut() else { return false };
        let canvas = &panel.form_canvas;
        if canvas.drag.is_some() || !canvas.focus.is_focused(window) || canvas.module != Some(panel.selected) {
            return false;
        }
        // Follow the displayed root controls only. Container children may
        // appear between them in the site's binary storage order.
        let tiles = &canvas.tiles;
        let current = tiles.iter().position(|tile| tile.site == panel.form_site);
        let target = match key.key.as_str() {
            "home" => tiles.first(),
            "end" => tiles.last(),
            "left" | "up" => current.map_or_else(|| tiles.last(), |i| tiles.get(i.saturating_sub(1))),
            "right" | "down" => current.map_or_else(|| tiles.first(), |i| tiles.get(i + 1).or_else(|| tiles.last())),
            "enter" if !read_only && current.is_some()
                && panel.modules.get(panel.selected).is_some_and(|module| !module.read_only) =>
            {
                let site = panel.form_site;
                self.open_form_default_handler(site, window, cx);
                return true;
            }
            _ => return false,
        };
        let Some(site) = target.map(|tile| tile.site) else { return false };
        if panel.form_site != site {
            panel.select_site(site, window, cx);
            cx.notify();
        }
        true
    }

    fn nudge_form_control(
        &mut self,
        key: &Keystroke,
        window: &mut Window,
        cx: &mut Context<Self>,
    ) -> bool {
        if self.is_read_only() || !key.modifiers.control || key.modifiers.number_of_modifiers() != 1 {
            return false;
        }
        let (dx, dy) = match key.key.as_str() {
            "left" => (-1., 0.),
            "right" => (1., 0.),
            "up" => (0., -1.),
            "down" => (0., 1.),
            _ => return false,
        };
        let Some(panel) = self.wb_mut().panels.vba_inspector.as_mut() else { return false };
        if panel.form_canvas.drag.is_some() || !panel.form_canvas.focus.is_focused(window) {
            return false;
        }
        let Some(module) = panel.modules.get_mut(panel.selected).filter(|module| !module.read_only) else {
            return false;
        };
        let Some(Ok(design)) = module.design.as_mut() else { return false };
        let site = panel.form_site;
        if design.sites.get(site).is_none_or(|site| site.depth != 0) {
            return false;
        }
        let Some((left, top)) = design.position(site) else { return false };
        match design.move_site(site, left + dx, top + dy) {
            Ok(()) => panel.select_site(site, window, cx),
            Err(error) => panel.output.update(cx, |output, cx| output.set_value(error, window, cx)),
        }
        cx.notify();
        true
    }

    fn begin_form_design_drag(
        &mut self,
        site: usize,
        scale: f64,
        resizing: bool,
        cursor: Point<Pixels>,
        window: &mut Window,
        cx: &mut Context<Self>,
    ) {
        if self.is_read_only() {
            return;
        }
        let Some(panel) = self.wb_mut().panels.vba_inspector.as_mut() else {
            return;
        };
        let Some(module) = panel
            .modules
            .get(panel.selected)
            .filter(|module| !module.read_only)
        else {
            return;
        };
        let Some(Ok(design)) = &module.design else {
            return;
        };
        let Some(origin) = design.position(site) else {
            return;
        };
        let resize = if resizing {
            let Some(objects) = module.form_objects.as_deref() else { return };
            let Ok(size) = design.control_size(objects, site) else { return };
            Some(size)
        } else {
            None
        };
        panel.select_site(site, window, cx);
        panel.form_canvas.drag = Some(Drag {
            resize,
            module: panel.selected,
            site,
            origin,
            start: cursor,
            cursor,
            scale,
        });
        panel.form_canvas.focus.focus(window, cx);
        cx.stop_propagation();
        cx.notify();
    }

    fn update_form_design_drag(&mut self, event: &MouseMoveEvent, cx: &mut Context<Self>) {
        let Some(panel) = self.wb_mut().panels.vba_inspector.as_mut() else {
            return;
        };
        if let Some(drag) = panel.form_canvas.drag.as_mut() {
            if event.pressed_button == Some(MouseButton::Left) {
                drag.cursor = event.position;
            } else {
                panel.form_canvas.drag = None;
            }
            cx.notify();
        }
    }

    fn cancel_form_design_drag(&mut self, cx: &mut Context<Self>) -> bool {
        let cancelled = self
            .wb_mut()
            .panels
            .vba_inspector
            .as_mut()
            .is_some_and(|panel| panel.form_canvas.drag.take().is_some());
        if cancelled {
            cx.notify();
        }
        cancelled
    }

    fn finish_form_design_drag(
        &mut self,
        cursor: Option<Point<Pixels>>,
        window: &mut Window,
        cx: &mut Context<Self>,
    ) {
        let read_only = self.is_read_only();
        let Some(panel) = self.wb_mut().panels.vba_inspector.as_mut() else {
            return;
        };
        let Some(drag) = panel.form_canvas.drag.take() else {
            return;
        };
        cx.notify();
        let Some(cursor) = cursor else { return };
        if read_only || panel.selected != drag.module {
            return;
        }
        let Some(module) = panel
            .modules
            .get_mut(drag.module)
            .filter(|module| !module.read_only)
        else {
            return;
        };
        let Some(Ok(design)) = module.design.as_mut() else {
            return;
        };
        if let Some((width, height)) = drag.size_at(cursor) {
            let delta = cursor - drag.start;
            let Some(objects) = module.form_objects.as_deref() else { return };
            if (delta.x.abs() < px(2.) && delta.y.abs() < px(2.))
                || design.position(drag.site) != Some(drag.origin)
                || design.control_size(objects, drag.site).ok() != drag.resize
            {
                return;
            }
            let edit = super::ProjectCopyEdit::EditFormControls(
                module.name.clone(),
                super::form::ControlEdit::Resize {
                    site: design.sites[drag.site].name.clone(),
                    width,
                    height,
                },
            );
            self.save_vba_project_copy(edit, window, cx);
            return;
        }
        let message = match drag.apply(design, cursor) {
            Ok(true) => {
                panel.select_site(drag.site, window, cx);
                text("xlsx.vba-form-position-changed")
            }
            Ok(false) => return,
            Err(error) => error.into(),
        };
        panel
            .output
            .update(cx, |output, cx| output.set_value(message, window, cx));
    }
}

#[cfg(test)]
mod tests {
    use super::{Drag, FormDesign, display_scale};
    use gpui_kit::{point, px};

    #[test]
    fn form_designer_view_object_uses_shift_f7_only() {
        for (key, expected) in [
            ("shift-f7", true), ("f7", false), ("ctrl-shift-f7", false), ("shift-f8", false),
        ] {
            assert_eq!(super::is_view_object(&gpui_kit::Keystroke::parse(key).unwrap()), expected, "{key}");
        }
    }

    #[test]
    fn vba_designer_open_default_event_keeps_unsaved_code_across_module_navigation() {
        use super::VbaFormCanvasExtPrivate as _;
        use super::super::{form::{ControlEdit, NewControl}, inspect_project, writer};
        use crate::ext::*;
        use crate::shell::{app_hooks, editor::SlideEditor, format::{Driver, FormatDriver}};
        use gpui_kit::{AppContext as _, HeadlessAppContext, NoopTextSystem, size};
        use ibis_formats::Kind;
        use std::sync::Arc;

        static DRIVER: Driver<crate::Workbook> = Driver::new();
        static DRIVERS: [(Kind, &dyn FormatDriver); 1] = [(Kind::Workbook, &DRIVER)];
        app_hooks::register(app_hooks::AppHooks { app_init: gpui_kit::component::init, drivers: &DRIVERS });
        let mut app = HeadlessAppContext::new(Arc::new(NoopTextSystem));
        app.update(gpui_kit::component::init);
        let home = app.open_window(size(px(900.), px(600.)), |window, cx| {
            cx.new(|cx| SlideEditor::new(ibis_formats::blank(Kind::Workbook), window, cx))
        }).unwrap();
        let project = writer::create_workbook_project("Sub Main()\nEnd Sub", "ThisWorkbook", &[])
            .and_then(writer::append_blank_form).unwrap();
        let project = writer::edit_form_controls(
            project, "UserForm1", &ControlEdit::Append(NewControl::CommandButton),
        ).unwrap();
        let project = writer::edit_form_controls(
            project, "UserForm1", &ControlEdit::Append(NewControl::CommandButton),
        ).unwrap();
        let modules = inspect_project(project).unwrap();
        let index = modules.iter().position(|module| module.name == "UserForm1").unwrap();
        app.update(|cx| {
            home.update(cx, |editor, window, cx| {
                editor.open_vba_inspector(window, cx);
                let panel = editor.wb_mut().panels.vba_inspector.as_mut().unwrap();
                panel.modules = modules;
                panel.selected = 0;
                assert!(panel.select_module(index, window, cx));
                panel.code.update(cx, |code, cx| code.set_value("' unsaved", window, cx));
                let before = panel.modules[index].design.as_ref().unwrap().as_ref().unwrap().bytes.clone();
                let next = gpui_kit::Keystroke::parse("right").unwrap();
                let home = gpui_kit::Keystroke::parse("home").unwrap();
                assert!(!editor.navigate_form_control(&next, window, cx));
                let right = gpui_kit::Keystroke::parse("ctrl-right").unwrap();
                let left = gpui_kit::Keystroke::parse("ctrl-left").unwrap();
                assert!(!editor.nudge_form_control(&right, window, cx));
                let start = point(px(20.), px(30.));
                editor.begin_form_design_drag(0, 1., true, start, window, cx);
                assert!(!editor.nudge_form_control(&right, window, cx));
                assert!(!editor.navigate_form_control(&next, window, cx));
                assert!(editor.cancel_form_design_drag(cx));
                assert!(!editor.navigate_form_control(&right, window, cx));
                assert!(editor.navigate_form_control(&next, window, cx));
                assert!(editor.navigate_form_control(&next, window, cx));
                assert_eq!(editor.wb().panels.vba_inspector.as_ref().unwrap().form_site, 1);
                assert!(editor.navigate_form_control(&home, window, cx));
                assert_eq!(editor.wb().panels.vba_inspector.as_ref().unwrap().form_site, 0);
                assert!(editor.nudge_form_control(&right, window, cx));
                let panel = editor.wb().panels.vba_inspector.as_ref().unwrap();
                assert_ne!(panel.modules[index].design.as_ref().unwrap().as_ref().unwrap().bytes, before);
                assert!(editor.nudge_form_control(&left, window, cx));
                let panel = editor.wb().panels.vba_inspector.as_ref().unwrap();
                assert_eq!(panel.modules[index].design.as_ref().unwrap().as_ref().unwrap().bytes, before);
                let enter = gpui_kit::Keystroke::parse("enter").unwrap();
                assert!(editor.navigate_form_control(&enter, window, cx));
                let panel = editor.wb_mut().panels.vba_inspector.as_mut().unwrap();
                let draft = panel.modules[index].draft.clone().unwrap();
                assert!(draft.starts_with("' unsaved"));
                assert!(draft.contains("Private Sub CommandButton1_Click()"));
                assert!(panel.select_module(0, window, cx));
                assert!(panel.select_module(index, window, cx));
                editor.open_form_default_handler(0, window, cx);
                let panel = editor.wb().panels.vba_inspector.as_ref().unwrap();
                assert_eq!(panel.code.read(cx).value().as_str(), draft);
            }).unwrap();
        });
    }

    #[test]
    fn form_designer_default_handler_preserves_drafts_and_reuses_exact_procedures() {
        let before = "' 日本語\r\nPrivate Sub Input1_Enter()\r\nEnd Sub";
        let (Some(after), cursor) = super::default_handler(before, "Input1", 23).unwrap() else {
            panic!("expected Change handler");
        };
        assert!(after.starts_with(before));
        assert!(after[..cursor].ends_with("\r\n\r\nPrivate Sub Input1_Change()\r\n    "));
        assert_eq!(&after[cursor..], "\r\nEnd Sub\r\n");
        assert_eq!(super::default_handler(&after, "input1", 23), Some((None, after.find("Input1_Change").unwrap())));
        for (kind, event) in [(17, "Click"), (24, "Click"), (25, "Change"), (57, "Change")] {
            let (Some(text), _) = super::default_handler("", "Item1", kind).unwrap() else { panic!() };
            assert!(text.starts_with(&format!("Private Sub Item1_{event}()\n")));
            ibis_vba::parse_module(&text).unwrap();
        }
        assert!(super::default_handler("", "Bad()\nEnd Sub", 17).is_none());
        assert!(super::default_handler("", "Custom", 65535).is_none());
    }

    #[test]
    fn form_designer_view_code_picks_the_selected_controls_existing_handler() {
        let code = "Private Sub TextBox10_Change()\nEnd Sub\nPrivate Sub TextBox1_Helper()\nEnd Sub\nPrivate Sub TextBox1_Change()\nEnd Sub\n";
        assert_eq!(
            super::control_event_offset(code, "textbox1"),
            code.find("TextBox1_Change")
        );
        assert!(super::control_event_offset(code, "Label1").is_none());
        for (key, expected) in [
            ("f7", true),
            ("shift-f7", false),
            ("ctrl-f7", false),
            ("f8", false),
        ] {
            assert_eq!(
                super::is_view_code(&gpui_kit::Keystroke::parse(key).unwrap()),
                expected
            );
        }
    }

    #[test]
    fn scaled_drag_changes_only_the_selected_sites_position() {
        let mut site = Vec::new();
        for word in [(1u32 << 0) | (1 << 7) | (1 << 8), 0x8000_0004] {
            site.extend(word.to_le_bytes());
        }
        site.extend(17u16.to_le_bytes());
        site.extend([0, 0]);
        site.extend(b"Save");
        site.extend(2540i32.to_le_bytes());
        site.extend(1270i32.to_le_bytes());
        let mut bytes = vec![0, 4, 4, 0, 0, 0, 0, 0, 0, 0];
        bytes.extend(1u32.to_le_bytes());
        bytes.extend(((8 + site.len()) as u32).to_le_bytes());
        bytes.extend([0, 1, 0, 0, 0, 0]);
        bytes.extend((site.len() as u16).to_le_bytes());
        bytes.extend(site);
        let tail = bytes.len();
        bytes.extend([0x9f, 0xac, 0xde, 0x11]);
        let mut design = FormDesign::read(bytes.clone()).unwrap();

        let start = point(px(50.), px(100.));
        let drag = Drag {
            module: 0,
            site: 0,
            origin: (72., 36.),
            resize: None,
            start,
            cursor: start,
            scale: display_scale(840., 440.),
        };
        assert_eq!(drag.scale, 0.5);
        let resize = Drag { resize: Some((60., 24.)), ..drag };
        let end = point(px(68.), px(91.));
        assert_eq!(resize.size_at(end), Some((96., 6.)));
        assert_eq!(resize.size_at(point(px(0.), px(0.))), Some((1., 1.)));
        assert_eq!(resize.position_at(end), drag.origin);
        assert!(!resize.apply(&mut design, end).unwrap());
        assert_eq!(design.bytes, bytes);
        assert!(!drag.apply(&mut design, point(px(51.), px(100.))).unwrap());
        assert_eq!(design.bytes, bytes);
        assert!(!design.changed);
        assert!(drag.apply(&mut design, point(px(68.), px(91.))).unwrap());
        assert_eq!(design.position(0), Some((108., 18.)));
        assert_eq!(&design.bytes[..tail - 8], &bytes[..tail - 8]);
        assert_eq!(&design.bytes[tail..], &bytes[tail..]);
        assert!(design.changed);

        let moved = design.bytes.clone();
        assert!(!drag.apply(&mut design, point(px(105.), px(80.))).unwrap());
        assert_eq!(design.bytes, moved);
        let current_drag = Drag {
            origin: (108., 18.),
            ..drag
        };
        assert!(
            current_drag
                .apply(&mut design, point(px(1_000_000.), px(80.)))
                .is_err()
        );
        assert_eq!(design.bytes, moved);
        let reopened = FormDesign::read(moved).unwrap();
        assert_eq!(reopened.position(0), Some((108., 18.)));
        assert_eq!(reopened.sites[0].name, "Save");
    }
}
