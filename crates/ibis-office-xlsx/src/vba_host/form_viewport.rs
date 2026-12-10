// SPDX-License-Identifier: AGPL-3.0-only

use ibis_vba::{HostError, Value};

use super::{RuntimeForm, form_point};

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

    pub(super) fn scroll_viewport_by_action(
        &mut self,
        parent: Option<usize>,
        arguments: &[Value],
    ) -> Result<(), HostError> {
        if arguments.len() > 2 {
            return Err(HostError::new(450, "Scroll takes at most two arguments"));
        }
        let viewport = self.viewport(parent);
        let size = self.viewport_size(parent);
        let position = viewport.offset(size);
        let limits = viewport.limits(size);
        let mut delta = [0.; 2];
        for (axis, action) in arguments.iter().enumerate() {
            let action = match action {
                Value::Missing => 0,
                value => value
                    .clone()
                    .into_long()
                    .map_err(|(number, message)| HostError::new(number, message))?,
            };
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
        self.scroll_viewport(parent, delta);
        Ok(())
    }

    pub(crate) fn position_viewport(&mut self, parent: Option<usize>, axis: usize, fraction: f64) -> bool {
        let viewport = self.viewport(parent);
        let size = self.viewport_size(parent);
        let mut delta = [0.; 2];
        delta[axis] = fraction.clamp(0., 1.) * viewport.limits(size)[axis] - viewport.offset(size)[axis];
        self.scroll_viewport(parent, delta)
    }

    pub(crate) fn scroll_viewport(&mut self, parent: Option<usize>, delta: [f64; 2]) -> bool {
        if parent.is_some_and(|index| !self.control_enabled(index)) {
            return false;
        }
        let mut viewport = self.viewport(parent);
        let size = self.viewport_size(parent);
        let position = viewport.scroll(size, delta);
        if position == viewport.offset(size) {
            return false;
        }
        viewport.position = position;
        self.visibility.viewports.insert(parent, viewport);
        true
    }
}
