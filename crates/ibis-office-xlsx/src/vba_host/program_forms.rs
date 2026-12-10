// SPDX-License-Identifier: AGPL-3.0-only

use std::{
    collections::BTreeMap,
    ops::{Deref, DerefMut},
    sync::{Arc, Weak},
};

use ibis_doc_model::{Presentation, SlideId};
use ibis_vba::{HostError, HostEvent, ObjectHandle, Value};

use super::{
    CONTROL_HANDLE_MASK, CONTROLS_HANDLE_MASK, ControlKind, FORM_OBJECT, RuntimeControl,
    RuntimeForm, WorksheetHost, form_fonts, tab_strip,
};

// Ordinary workbook object pools in this block use compact low offsets.
const HANDLE_BASE: u64 = (1 << 58) | (1 << 47);
const MAX_HANDLES: usize = 1 << 20;
const FORM_EVENT_ROUTE: u64 = u64::MAX;

pub(super) type Designs = BTreeMap<String, Arc<RuntimeForm>>;

pub(super) enum Access<'a> {
    Borrowed(&'a mut RuntimeForm),
    Owned(Box<RuntimeForm>),
}

impl Deref for Access<'_> {
    type Target = RuntimeForm;

    fn deref(&self) -> &Self::Target {
        match self {
            Self::Borrowed(form) => form,
            Self::Owned(form) => form,
        }
    }
}

impl DerefMut for Access<'_> {
    fn deref_mut(&mut self) -> &mut Self::Target {
        match self {
            Self::Borrowed(form) => form,
            Self::Owned(form) => form,
        }
    }
}

#[derive(Clone, Copy)]
pub(super) struct Target {
    pub instance: u64,
    pub local: ObjectHandle,
}

#[derive(Default)]
pub(super) struct Registry {
    pub designs: Option<Arc<Designs>>,
    instances: BTreeMap<u64, Box<RuntimeForm>>,
    lifetimes: BTreeMap<u64, Weak<()>>,
    handles: Vec<Target>,
    by_target: BTreeMap<(u64, u64), ObjectHandle>,
}

impl Registry {
    pub(super) fn load(
        &mut self,
        instance: u64,
        name: &str,
        lifetime: &Arc<()>,
        workbook: &Presentation,
        worksheet: SlideId,
    ) -> Result<(), HostError> {
        self.retain_loaded();
        let mut form = self
            .designs
            .as_deref()
            .and_then(|designs| designs.get(name))
            .map(|design| design.as_ref().clone())
            .ok_or_else(|| {
                HostError::new(
                    48,
                    format!("The designer of UserForm {name} is unavailable"),
                )
            })?;
        form.bind_workbook(workbook, worksheet)
            .map_err(|error| HostError::new(380, error))?;
        self.instances.insert(instance, Box::new(form));
        self.lifetimes.insert(instance, Arc::downgrade(lifetime));
        Ok(())
    }

    pub(super) fn unload(&mut self, instance: u64) {
        self.instances.remove(&instance);
        self.lifetimes.remove(&instance);
        self.by_target.retain(|&(owner, _), _| owner != instance);
    }

    pub(super) fn clear_instances(&mut self) {
        self.instances.clear();
        self.lifetimes.clear();
        self.by_target.clear();
        // Previously exposed handles cannot be reassigned to another object.
    }

    fn retain_loaded(&mut self) {
        self.lifetimes.retain(|_, token| token.strong_count() != 0);
        self.instances
            .retain(|identity, _| self.lifetimes.contains_key(identity));
        self.by_target
            .retain(|&(identity, _), _| self.lifetimes.contains_key(&identity));
    }

    pub(super) fn snapshots(&mut self) -> Vec<(u64, RuntimeForm)> {
        self.retain_loaded();
        self.instances
            .iter()
            .filter(|(_, form)| form.visibility.visible())
            .map(|(&id, form)| (id, form.as_ref().clone()))
            .collect()
    }

    pub(super) fn target(&self, object: ObjectHandle) -> Result<Option<Target>, HostError> {
        let Some(index) = object
            .0
            .checked_sub(HANDLE_BASE)
            .filter(|index| *index < MAX_HANDLES as u64)
        else {
            return Ok(None);
        };
        self.handles
            .get(index as usize)
            .filter(|target| {
                self.instances.contains_key(&target.instance)
                    && self
                        .lifetimes
                        .get(&target.instance)
                        .is_some_and(|token| token.strong_count() != 0)
            })
            .copied()
            .map(Some)
            .ok_or_else(unavailable)
    }

    pub(super) fn wrap(
        &mut self,
        instance: u64,
        value: Option<Value>,
    ) -> Result<Option<Value>, HostError> {
        let Some(Value::Object(local)) = value else {
            return Ok(value);
        };
        if local != FORM_OBJECT
            && local.0 < CONTROLS_HANDLE_MASK
            && tab_strip::object_type(local).is_none()
        {
            return Ok(Some(Value::Object(local)));
        }
        let target = Target { instance, local };
        if let Some(handle) = self.by_target.get(&(instance, local.0)) {
            return Ok(Some(Value::Object(*handle)));
        }
        if self.handles.len() == MAX_HANDLES {
            return Err(HostError::new(28, "Loaded UserForm object limit exceeded"));
        }
        let handle = ObjectHandle(HANDLE_BASE + self.handles.len() as u64);
        self.handles.push(target);
        self.by_target.insert((instance, local.0), handle);
        Ok(Some(Value::Object(handle)))
    }

    pub(super) fn visible(&self, instance: u64) -> bool {
        self.instances
            .get(&instance)
            .is_some_and(|form| form.visibility.visible())
    }

    pub(super) fn event_instance(event: &HostEvent) -> Option<u64> {
        if event.route == Some(FORM_EVENT_ROUTE) {
            return event.context;
        }
        None
    }

    pub(super) fn object_type(&self, target: Target) -> Option<&'static str> {
        let form = self.instances.get(&target.instance)?;
        if target.local == FORM_OBJECT {
            return Some("UserForm");
        }
        if form_fonts::Owner::find(form, target.local).is_some() {
            return Some("StdFont");
        }
        if let Some(id) = tab_strip::collection(target.local) {
            return Some(if form.controls.get(id)?.kind == ControlKind::MultiPage {
                "Pages"
            } else {
                "Tabs"
            });
        }
        if let Some((id, _)) = tab_strip::tab(target.local) {
            return Some(if form.controls.get(id)?.kind == ControlKind::MultiPage {
                "Page"
            } else {
                "Tab"
            });
        }
        if let Some(control) = self.control(target) {
            return Some(control.kind.class_name());
        }
        (CONTROLS_HANDLE_MASK..CONTROL_HANDLE_MASK)
            .contains(&target.local.0)
            .then_some("Controls")
    }

    fn control(&self, target: Target) -> Option<&RuntimeControl> {
        let form = self.instances.get(&target.instance)?;
        let index = usize::try_from(target.local.0.checked_sub(CONTROL_HANDLE_MASK)?).ok()?;
        form.contains_control(index).then(|| &form.controls[index])
    }

    pub(super) fn takes_string(&self, target: Target, member: &str) -> bool {
        if target.local == FORM_OBJECT {
            return matches!(member, "caption" | "tag");
        }
        self.control(target).is_some_and(|control| {
            matches!(member, "tag" | "controltiptext")
                || member == "caption" && control.kind.exposes_caption()
        })
    }
}

impl WorksheetHost<'_> {
    pub(super) fn modal_program_form_action(&mut self, instance: u64) -> Result<bool, HostError> {
        use crate::vba_inspector::live_form::ModalFormAction;
        let mut rendered = self
            .ranges
            .program_forms
            .instances
            .get_mut(&instance)
            .map(|form| {
                let rendered = form.as_ref().clone();
                form.take_requested_focus();
                rendered
            })
            .ok_or_else(unavailable)?;
        rendered.refresh_control_sources(self.staged.presentation());
        let action = self
            .dialogs
            .as_deref_mut()
            .ok_or_else(|| HostError::new(5, "VBA UserForm presentation is unavailable"))?
            .modal_form_action(instance, rendered)?;
        if matches!(action, ModalFormAction::Close) {
            return Ok(true);
        }
        self.apply_program_form_action(instance, action)?;
        Ok(false)
    }

    pub(super) fn apply_program_form_action(
        &mut self,
        instance: u64,
        action: crate::vba_inspector::live_form::ModalFormAction,
    ) -> Result<(), HostError> {
        use crate::vba_inspector::live_form::{
            ControlAction, ModalFormAction, apply_control_action,
        };
        let (index, mut action, focus) = match action {
            ModalFormAction::Close => {
                self.pending_events.push(HostEvent {
                    procedure: String::new(),
                    arguments: Vec::new(),
                    route: Some(FORM_EVENT_ROUTE),
                    context: Some(instance),
                });
                return Ok(());
            }
            ModalFormAction::Unavailable => {
                return Err(HostError::new(
                    5,
                    "VBA UserForm presentation is unavailable",
                ));
            }
            ModalFormAction::QueueOverflow => {
                return Err(HostError::new(28, "Too many pending UserForm actions"));
            }
            ModalFormAction::Pointer { procedure, arguments, .. } => {
                self.pending_events.push(HostEvent {
                    procedure,
                    arguments: arguments.into_values(),
                    route: Some(FORM_EVENT_ROUTE),
                    context: Some(instance),
                });
                return Ok(());
            }
            ModalFormAction::ScrollViewport { .. } | ModalFormAction::PositionViewport { .. } => {
                return self.with_program_form(instance, |host| host.apply_viewport_action(action));
            }
            ModalFormAction::Focus(index) => {
                return self.with_program_form(instance, |host| {
                    host.enter_program_form_control(index);
                    Ok(())
                });
            }
            ModalFormAction::Control(index, action) => (index, action, None),
            ModalFormAction::FocusedControl { index, action, focus } => (index, action, focus),
        };
        self.with_program_form(instance, |host| {
            if let Some(index) = focus {
                host.enter_program_form_control(index);
            }
            let form = host.form.as_deref_mut().ok_or_else(unavailable)?;
            form.refresh_control_sources(host.staged.presentation());
            form.observe_control_focus(focus);
            if !form.control_enabled(index) {
                return Ok(());
            }
            if let Some(list) = &mut form.controls[index].list {
                super::form_binding::refresh_rows(host.staged.presentation(), list)?;
            }
            let control = &form.controls[index];
            let input = if control.editing.source.is_some() {
                match &mut action {
                    ControlAction::Text(text)
                        if control.kind.has_text_value() && !control.editing.locked =>
                    {
                        control.editing.limit_user_input(text);
                        Some(super::BoundFormInput::Text(std::mem::take(text)))
                    }
                    ControlAction::Click if control.kind.toggles() => {
                        Some(super::BoundFormInput::Toggle(control.toggle_click_value()))
                    }
                    _ => None,
                }
            } else {
                None
            };
            if let Some(input) = input {
                let is_click = matches!(input, super::BoundFormInput::Toggle(Some(_)));
                let name = control.name.clone();
                if host.set_bound_control(index, input, true)? {
                    host.queue_form_change(index);
                    if is_click {
                        host.pending_events.push(HostEvent {
                            route: None,
                            context: None,
                            arguments: Vec::new(),
                            procedure: format!("{name}_Click"),
                        });
                    }
                }
                return Ok(());
            }
            let mut drag = form.visibility.modal_drag.take();
            let result = apply_control_action(form, index, action, &mut drag, &None);
            form.visibility.modal_drag = drag;
            if let Some(events) = result? {
                let changed: Vec<_> = events
                    .changed
                    .iter()
                    .map(|&index| format!("{}_Change", form.controls[index].name))
                    .collect();
                host.pending_events
                    .extend(changed.into_iter().map(|procedure| HostEvent {
                        procedure,
                        arguments: Vec::new(),
                        route: None,
                        context: None,
                    }));
                if let Some(action) = events.action {
                    host.pending_events.push(HostEvent {
                        procedure: format!("{}_{action}", events.control),
                        arguments: events.index.into_iter().collect(),
                        route: None,
                        context: None,
                    });
                }
            }
            Ok(())
        })
    }

    fn enter_program_form_control(&mut self, index: usize) {
        if let Some(procedure) = self.form.as_deref_mut().and_then(|form| form.enter_control(index)) {
            self.pending_events.push(HostEvent {
                procedure,
                arguments: Vec::new(),
                route: None,
                context: None,
            });
        }
    }

    pub(super) fn with_program_form<T>(
        &mut self,
        instance: u64,
        use_form: impl FnOnce(&mut Self) -> Result<T, HostError>,
    ) -> Result<T, HostError> {
        let form = self
            .ranges
            .program_forms
            .instances
            .remove(&instance)
            .ok_or_else(unavailable)?;
        let previous = self.form.replace(Access::Owned(form));
        let events_before = self.pending_events.len();
        let result = use_form(self);
        if let Some(Access::Owned(form)) = std::mem::replace(&mut self.form, previous) {
            self.ranges.program_forms.instances.insert(instance, form);
        }
        for event in &mut self.pending_events[events_before..] {
            if event.route.is_none() && event.context.is_none() {
                event.route = Some(FORM_EVENT_ROUTE);
                event.context = Some(instance);
            }
        }
        result
    }
}

fn unavailable() -> HostError {
    HostError::new(91, "The UserForm instance is no longer loaded")
}
