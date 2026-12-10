// SPDX-License-Identifier: AGPL-3.0-only

use ibis_vba::{HostError, HostEvent, ObjectHandle, Value};

use super::{ControlKind, RuntimeForm, WorksheetHost, form_point};
use crate::vba_inspector::live_form::ModalFormAction;

pub(super) const RETURN_SINGLE_START: u64 = (1 << 51) + (1 << 50);
const RETURN_SINGLE_END: u64 = 1 << 52;
static NEXT_RETURN_SINGLE: std::sync::atomic::AtomicU64 =
    std::sync::atomic::AtomicU64::new(RETURN_SINGLE_START);

pub(super) fn is_return_single(handle: ObjectHandle) -> bool {
    (RETURN_SINGLE_START..RETURN_SINGLE_END).contains(&handle.0)
}

pub(super) struct ScrollCallback {
    parent: Option<usize>,
    initial_position: [f64; 2],
    actual: [f32; 2],
    extra_bars: u8,
}

fn result_handle(event: &HostEvent) -> Option<ObjectHandle> {
    let Value::Object(handle) = *event.arguments.get(event.arguments.len().checked_sub(2)?)? else {
        return None;
    };
    is_return_single(handle).then_some(handle)
}

impl WorksheetHost<'_> {
    pub(super) fn apply_viewport_action(
        &mut self,
        action: ModalFormAction,
    ) -> Result<(), HostError> {
        match action {
            ModalFormAction::ScrollViewport {
                parent,
                actions,
                delta,
            } => self.queue_viewport_motion(parent, actions, delta, 0),
            ModalFormAction::PositionViewport {
                parent,
                axis,
                fraction,
            } => self.queue_absolute_viewport_motion(parent, axis, fraction),
            _ => Err(HostError::new(5, "Invalid form viewport action")),
        }
    }

    pub(super) fn queue_form_scroll(
        &mut self,
        parent: Option<usize>,
        arguments: &[Value],
    ) -> Result<(), HostError> {
        let Some(form) = self.form.as_deref() else {
            return Ok(());
        };
        let (actions, requested) = form.viewport_request(parent, arguments)?;
        self.queue_viewport_motion(parent, actions, requested, 0)
    }

    pub(super) fn queue_viewport_motion(
        &mut self,
        parent: Option<usize>,
        actions: [i32; 2],
        requested: [f64; 2],
        extra_bars: u8,
    ) -> Result<(), HostError> {
        let Some(form) = self.form.as_deref() else {
            return Ok(());
        };
        if parent.is_some_and(|index| !form.control_enabled(index) && extra_bars == 0) {
            return Ok(());
        }
        let mut viewport = form.viewport(parent);
        viewport.bars |= extra_bars;
        let size = form.viewport_size(parent);
        let initial_position = viewport.offset(size);
        let position = viewport.scroll(size, requested);
        if position == initial_position {
            return Ok(());
        }
        let (name, mut arguments) = match parent {
            None => ("UserForm", Vec::new()),
            Some(index) if form.controls[index].kind == ControlKind::Page => {
                let owner = form.controls[index]
                    .parent
                    .and_then(|index| form.controls.get(index))
                    .ok_or_else(|| HostError::new(91, "The page has no MultiPage container"))?;
                let Some(page_index) = owner
                    .tabs
                    .as_ref()
                    .and_then(|tabs| tabs.items.iter().position(|tab| tab.page == Some(index)))
                else {
                    return Ok(());
                };
                (owner.name.as_str(), vec![Value::Long(page_index as i32)])
            }
            Some(index) => (form.controls[index].name.as_str(), Vec::new()),
        };
        let procedure = format!("{name}_Scroll");
        let id = NEXT_RETURN_SINGLE
            .fetch_update(
                std::sync::atomic::Ordering::Relaxed,
                std::sync::atomic::Ordering::Relaxed,
                |id| (id < RETURN_SINGLE_END - 1).then_some(id + 2),
            )
            .map_err(|_| HostError::new(28, "VBA form event argument budget exceeded"))?;
        self.form_scroll_callbacks.insert(
            id,
            ScrollCallback {
                parent,
                initial_position,
                actual: std::array::from_fn(|axis| {
                    (position[axis] - initial_position[axis]) as f32
                }),
                extra_bars,
            },
        );
        arguments.extend(actions.map(Value::Long));
        arguments.extend(requested.map(|delta| Value::Single(delta as f32)));
        arguments.extend([
            Value::Object(ObjectHandle(id)),
            Value::Object(ObjectHandle(id + 1)),
        ]);
        self.pending_events.push(HostEvent {
            procedure,
            arguments,
            route: None,
            context: None,
        });
        Ok(())
    }

    pub(super) fn finish_form_scroll(&mut self, event: &HostEvent, succeeded: bool) -> bool {
        let Some(handle) = result_handle(event) else {
            return false;
        };
        if let Some(scroll) = self.form_scroll_callbacks.remove(&handle.0)
            && succeeded
        {
            let apply = |form: &mut RuntimeForm| {
                if scroll
                    .parent
                    .is_some_and(|index| !form.contains_control(index))
                {
                    return;
                }
                let current = form
                    .viewport(scroll.parent)
                    .offset(form.viewport_size(scroll.parent));
                let delta = std::array::from_fn(|axis| {
                    scroll.initial_position[axis] + f64::from(scroll.actual[axis]) - current[axis]
                });
                if scroll.extra_bars == 0 {
                    form.scroll_viewport(scroll.parent, delta);
                } else {
                    form.move_viewport(scroll.parent, delta, scroll.extra_bars);
                }
            };
            if let Some(instance) = super::program_forms::Registry::event_instance(event) {
                let _ = self.with_program_form(instance, |host| {
                    if let Some(form) = host.form.as_deref_mut() {
                        apply(form);
                    }
                    Ok(())
                });
            } else if let Some(form) = self.form.as_deref_mut() {
                apply(form);
            }
        }
        true
    }

    fn queue_absolute_viewport_motion(
        &mut self,
        parent: Option<usize>,
        axis: usize,
        fraction: f64,
    ) -> Result<(), HostError> {
        let Some(form) = self.form.as_deref() else {
            return Ok(());
        };
        let viewport = form.viewport(parent);
        let size = form.viewport_size(parent);
        let mut delta = [0.; 2];
        delta[axis] =
            fraction.clamp(0., 1.) * viewport.limits(size)[axis] - viewport.offset(size)[axis];
        let mut actions = [0; 2];
        // This is the MSForms action used when the thumb moves to an absolute position.
        actions[axis] = 7;
        self.queue_viewport_motion(parent, actions, delta, 0)
    }

    pub(super) fn return_single(&mut self, handle: ObjectHandle) -> Result<&mut f32, HostError> {
        self.form_scroll_callbacks
            .get_mut(&(handle.0 & !1))
            .map(|scroll| &mut scroll.actual[(handle.0 & 1) as usize])
            .ok_or_else(|| HostError::new(91, "The form event argument is no longer available"))
    }
}

#[derive(Clone, Copy)]
pub(crate) struct FormViewport {
    pub(crate) extent: [f64; 2],
    pub(crate) position: [f64; 2],
    pub(crate) bars: u8,
    pub(crate) keep_visible: u8,
}

impl Default for FormViewport {
    fn default() -> Self {
        Self {
            extent: [0.; 2],
            position: [0.; 2],
            bars: 0,
            keep_visible: 3,
        }
    }
}

#[derive(Clone, Copy)]
pub(super) enum ScrollProperty {
    Width,
    Height,
    Left,
    Top,
    Bars,
    KeepVisible,
}

impl ScrollProperty {
    pub(super) fn axis(self) -> Option<usize> {
        match self {
            Self::Left => Some(0),
            Self::Top => Some(1),
            _ => None,
        }
    }

    pub(super) fn named(name: &str) -> Option<Self> {
        Some(match name {
            "scrollwidth" => Self::Width,
            "scrollheight" => Self::Height,
            "scrollleft" => Self::Left,
            "scrolltop" => Self::Top,
            "scrollbars" => Self::Bars,
            "keepscrollbarsvisible" => Self::KeepVisible,
            _ => return None,
        })
    }
}

impl FormViewport {
    fn logical_size(self, view: [f64; 2]) -> [f64; 2] {
        std::array::from_fn(|axis| {
            if self.extent[axis] == 0. {
                view[axis]
            } else {
                self.extent[axis]
            }
        })
    }

    pub(crate) fn limits(self, view: [f64; 2]) -> [f64; 2] {
        let extent = self.logical_size(view);
        std::array::from_fn(|axis| (extent[axis] - view[axis]).max(0.))
    }

    pub(crate) fn offset(self, view: [f64; 2]) -> [f64; 2] {
        let limits = self.limits(view);
        std::array::from_fn(|axis| self.position[axis].clamp(0., limits[axis]))
    }

    pub(crate) fn scroll(self, view: [f64; 2], delta: [f64; 2]) -> [f64; 2] {
        let position = self.offset(view);
        let limits = self.limits(view);
        std::array::from_fn(|axis| {
            if self.bars & (1 << axis) != 0 {
                (position[axis] + delta[axis]).clamp(0., limits[axis])
            } else {
                position[axis]
            }
        })
    }

    pub(super) fn get(self, property: ScrollProperty, size: [f64; 2]) -> Value {
        use ScrollProperty::*;
        match property {
            Width | Height => Value::Single(
                self.logical_size(size)[usize::from(matches!(property, Height))] as f32,
            ),
            Left | Top => {
                Value::Single(self.offset(size)[usize::from(matches!(property, Top))] as f32)
            }
            Bars => Value::Long(i32::from(self.bars)),
            KeepVisible => Value::Long(i32::from(self.keep_visible)),
        }
    }

    pub(super) fn set(
        &mut self,
        property: ScrollProperty,
        value: Value,
        size: [f64; 2],
    ) -> Result<(), HostError> {
        use ScrollProperty::*;
        match property {
            Width | Height => {
                self.extent[usize::from(matches!(property, Height))] = form_point(value, true)?
            }
            Left | Top => {
                self.position[usize::from(matches!(property, Top))] = form_point(value, false)?
            }
            Bars | KeepVisible => {
                let value = form_point(value, true)?;
                if !matches!(value, 0. | 1. | 2. | 3.) {
                    return Err(HostError::new(380, "Invalid form scroll bar setting"));
                }
                if matches!(property, Bars) {
                    self.bars = value as u8;
                } else {
                    self.keep_visible = value as u8;
                }
            }
        }
        self.position = self.offset(size);
        Ok(())
    }
}

impl RuntimeForm {
    pub(crate) fn viewport_size(&self, parent: Option<usize>) -> [f64; 2] {
        parent
            .and_then(|index| self.controls.get(index))
            .map_or([self.width, self.height], |control| {
                [control.width, control.height]
            })
    }

    pub(crate) fn viewport(&self, parent: Option<usize>) -> FormViewport {
        self.visibility
            .viewports
            .get(&parent)
            .copied()
            .unwrap_or_default()
    }

    fn viewport_request(
        &self,
        parent: Option<usize>,
        arguments: &[Value],
    ) -> Result<([i32; 2], [f64; 2]), HostError> {
        if arguments.len() > 2 {
            return Err(HostError::new(450, "Scroll takes at most two arguments"));
        }
        let viewport = self.viewport(parent);
        let size = self.viewport_size(parent);
        let position = viewport.offset(size);
        let limits = viewport.limits(size);
        let mut actions = [0; 2];
        let mut delta = [0.; 2];
        for (axis, action) in arguments.iter().enumerate() {
            let action = match action {
                Value::Missing => 0,
                value => value
                    .clone()
                    .into_long()
                    .map_err(|(number, message)| HostError::new(number, message))?,
            };
            actions[axis] = action;
            // The default line increment is 16 logical pixels.
            let line = size[axis].min(12.);
            delta[axis] = match action {
                0 => 0.,
                1 => -line,
                2 => line,
                3 => -size[axis],
                4 => size[axis],
                5 => -position[axis],
                6 => limits[axis] - position[axis],
                _ => return Err(HostError::new(380, "Invalid form scroll action")),
            };
        }
        Ok((actions, delta))
    }

    pub(crate) fn scroll_viewport(&mut self, parent: Option<usize>, delta: [f64; 2]) -> bool {
        self.move_viewport(parent, delta, 0)
    }

    fn move_viewport(&mut self, parent: Option<usize>, delta: [f64; 2], extra_bars: u8) -> bool {
        if parent.is_some_and(|index| !self.control_enabled(index) && extra_bars == 0) {
            return false;
        }
        let mut viewport = self.viewport(parent);
        let size = self.viewport_size(parent);
        let mut motion = viewport;
        motion.bars |= extra_bars;
        let position = motion.scroll(size, delta);
        if position == viewport.offset(size) {
            return false;
        }
        viewport.position = position;
        self.visibility.viewports.insert(parent, viewport);
        true
    }
}
