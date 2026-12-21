// SPDX-License-Identifier: AGPL-3.0-only

use std::{
    collections::BTreeMap,
    ops::{Deref, DerefMut},
    sync::{Arc, Weak, atomic::{AtomicI16, AtomicU64, Ordering}},
};

use ibis_doc_model::{Presentation, SlideId};
use ibis_vba::{HostError, HostEvent, ObjectHandle, Value};

use crate::vba_inspector::live_form::{
    ControlAction, ModalFormAction, ModalTextKey, apply_control_action, form_tab_target, form_text_character, form_text_key_code, normalized_lines,
};

use super::{
    CONTROL_HANDLE_MASK, CONTROLS_HANDLE_MASK, ControlKind, FORM_OBJECT, FormFocusSelection, RuntimeControl,
    RuntimeForm, WorksheetHost, form_fonts, tab_strip,
};

// Ordinary workbook object pools in this block use compact low offsets.
const HANDLE_BASE: u64 = (1 << 58) | (1 << 47);
const MAX_HANDLES: usize = 1 << 20;
const FORM_EVENT_ROUTE: u64 = u64::MAX;
pub(super) const RETURN_BOOLEAN_START: u64 = (1 << 51) + (1 << 49);
const RETURN_BOOLEAN_END: u64 = super::form_viewport::RETURN_SINGLE_START;
static NEXT_RETURN_BOOLEAN: AtomicU64 = AtomicU64::new(RETURN_BOOLEAN_START);

pub(super) fn is_return_boolean(handle: ObjectHandle) -> bool {
    (RETURN_BOOLEAN_START..RETURN_BOOLEAN_END).contains(&handle.0)
}

#[derive(Clone, PartialEq, Eq)]
pub(super) enum FormEditValue {
    TextBox(String),
    ComboBox(super::list_box::ComboEditValue),
}

impl FormEditValue {
    fn capture(control: &RuntimeControl) -> Option<Self> {
        if control.editing.source.is_some() {
            return None;
        }
        match control.kind {
            ControlKind::TextBox => Some(Self::TextBox(control.value.clone())),
            ControlKind::ComboBox { editable: true } => control.list.as_ref()
                .map(|list| Self::ComboBox(list.edit_value())),
            _ => None,
        }
    }

    fn restore(self, control: &mut RuntimeControl) -> Result<(), HostError> {
        match self {
            Self::TextBox(text) => control.value = text,
            Self::ComboBox(value) => {
                if let Some(list) = control.list.as_mut() {
                    list.restore_edit_value(value)?;
                }
            }
        }
        Ok(())
    }
}

struct FocusAction {
    index: usize,
    action: ControlAction,
}

struct FocusTransition {
    previous: usize,
    target: usize,
    action: Option<FocusAction>,
    selection: Option<FormFocusSelection>,
}

struct CancelDecision {
    handle: u64,
    canceled: bool,
}

impl CancelDecision {
    fn new() -> Result<Self, HostError> {
        let handle = NEXT_RETURN_BOOLEAN.fetch_update(Ordering::Relaxed, Ordering::Relaxed, |id| {
            (id < RETURN_BOOLEAN_END).then_some(id + 1)
        }).map_err(|_| HostError::new(7, "Too many UserForm event arguments"))?;
        Ok(Self { handle, canceled: false })
    }
}

enum FocusCallback {
    BeforeUpdate { decision: CancelDecision, original: FormEditValue },
    AfterUpdate,
    Exit(CancelDecision),
}

impl FocusCallback {
    fn suffix(&self) -> &'static str {
        match self {
            Self::BeforeUpdate { .. } => "BeforeUpdate",
            Self::AfterUpdate => "AfterUpdate",
            Self::Exit(_) => "Exit",
        }
    }

    fn decision(&self) -> Option<&CancelDecision> {
        match self {
            Self::BeforeUpdate { decision, .. } | Self::Exit(decision) => Some(decision),
            Self::AfterUpdate => None,
        }
    }
}

struct PendingFocus {
    transition: FocusTransition,
    callback: FocusCallback,
    procedure: String,
}

impl PendingFocus {
    fn matches(&self, event: &HostEvent) -> bool {
        if self.procedure != event.procedure {
            return false;
        }
        match (self.callback.decision(), event.arguments.as_slice()) {
            (Some(decision), [Value::Object(handle)]) => decision.handle == handle.0,
            (None, []) => true,
            _ => false,
        }
    }
}

struct PendingEnter {
    procedure: String,
    action: FocusAction,
}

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

enum KeyInputResult {
    Report(Arc<AtomicI16>),
    SelectionDown(usize, ControlAction),
    ListPress(usize, ControlAction),
    Tab { origin: Option<usize>, backwards: bool },
    TextDown(ModalTextKey),
    Text(ModalTextKey),
}

#[derive(Default)]
pub(super) struct Registry {
    pub designs: Option<Arc<Designs>>,
    active_modeless: Option<u64>,
    instances: BTreeMap<u64, Box<RuntimeForm>>,
    lifetimes: BTreeMap<u64, Weak<()>>,
    handles: Vec<Target>,
    by_target: BTreeMap<(u64, u64), ObjectHandle>,
    updating_focus: BTreeMap<u64, PendingFocus>,
    entering: BTreeMap<u64, PendingEnter>,
    key_input_results: BTreeMap<u64, KeyInputResult>,
}

pub(super) struct DormantForms {
    instances: BTreeMap<u64, Box<RuntimeForm>>,
    lifetimes: BTreeMap<u64, Weak<()>>,
}

impl Registry {
    pub(super) fn dormant(&self) -> Option<DormantForms> {
        if !self.updating_focus.is_empty() || !self.entering.is_empty() || !self.key_input_results.is_empty() {
            return None;
        }
        let mut saved = DormantForms { instances: BTreeMap::new(), lifetimes: BTreeMap::new() };
        for (&id, form) in &self.instances {
            let lifetime = self.lifetimes.get(&id)?;
            if lifetime.strong_count() == 0 { continue; }
            if form.visibility.visible() || form.close_requested || form.return_integer.is_some() {
                return None;
            }
            let mut copy = form.clone();
            // Numeric picture handles belong to the old host.
            copy.visibility.background.empty_handle = None;
            for control in &mut copy.controls {
                for picture in control.picture.iter_mut().chain(control.editing.caption_picture.as_deref_mut()) {
                    picture.empty_handle = None;
                }
            }
            saved.instances.insert(id, copy);
            saved.lifetimes.insert(id, lifetime.clone());
        }
        Some(saved)
    }

    pub(super) fn restore_dormant(&mut self, saved: DormantForms) {
        self.clear_instances();
        self.instances = saved.instances;
        self.lifetimes = saved.lifetimes;
        self.retain_loaded();
    }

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
        if self.active_modeless == Some(instance) {
            self.active_modeless = None;
        }
        self.instances.remove(&instance);
        self.updating_focus.remove(&instance);
        self.entering.remove(&instance);
        self.lifetimes.remove(&instance);
        self.by_target.retain(|&(owner, _), _| owner != instance);
    }

    pub(super) fn clear_instances(&mut self) {
        self.active_modeless = None;
        self.instances.clear();
        self.updating_focus.clear();
        self.entering.clear();
        self.key_input_results.clear();
        self.lifetimes.clear();
        self.by_target.clear();
        // Previously exposed handles cannot be reassigned to another object.
    }

    fn retain_loaded(&mut self) {
        self.lifetimes.retain(|_, token| token.strong_count() != 0);
        self.updating_focus.retain(|id, _| self.lifetimes.contains_key(id));
        self.entering.retain(|id, _| self.lifetimes.contains_key(id));
        self.instances
            .retain(|identity, _| self.lifetimes.contains_key(identity));
        self.by_target
            .retain(|&(identity, _), _| self.lifetimes.contains_key(&identity));
    }

    pub(super) fn snapshots(&mut self) -> Vec<(u64, RuntimeForm)> {
        self.retain_loaded();
        self.instances
            .iter_mut()
            .filter(|(_, form)| form.visibility.visible())
            .map(|(&id, form)| {
                let snapshot = form.as_ref().clone();
                form.take_requested_focus();
                (id, snapshot)
            })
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

    pub(super) fn return_boolean(&mut self, handle: ObjectHandle) -> Result<&mut bool, HostError> {
        self.updating_focus.values_mut().find_map(|pending| match &mut pending.callback {
            FocusCallback::BeforeUpdate { decision, .. } | FocusCallback::Exit(decision)
                if decision.handle == handle.0 => Some(&mut decision.canceled),
            _ => None,
        }).ok_or_else(|| HostError::new(91, "The form event argument is no longer available"))
    }

    pub(super) fn is_modeless(&self, instance: u64) -> bool {
        self.instances.get(&instance).is_some_and(|form| form.visibility.modeless)
    }

    pub(super) fn activation_pending(&self, instance: u64) -> bool {
        self.instances.get(&instance).is_some_and(|form| form.visibility.activation_pending)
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

    pub(super) fn key_argument(&self, object: ObjectHandle) -> Option<&i16> {
        self.instances.values().find_map(|form| {
            form.return_integer.as_ref().filter(|(handle, _)| *handle == object).map(|(_, value)| value)
        })
    }

    pub(super) fn key_argument_mut(&mut self, object: ObjectHandle) -> Option<&mut i16> {
        self.instances.values_mut().find_map(|form| {
            form.return_integer.as_mut().filter(|(handle, _)| *handle == object).map(|(_, value)| value)
        })
    }

    fn finish_key_argument(&mut self, event: &HostEvent, succeeded: bool) -> Option<(u64, i16, KeyInputResult)> {
        let id = Self::event_instance(event)?;
        let Some(Value::Object(object)) = event.arguments.first() else { return None };
        let result = self.key_input_results.remove(&object.0);
        let form = self.instances.get_mut(&id)
            .filter(|form| form.return_integer.is_some_and(|(handle, _)| handle == *object))?;
        let code = form.finish_key_event()?;
        succeeded.then_some((id, code, result?))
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

    pub(super) fn control(&self, target: Target) -> Option<&RuntimeControl> {
        let form = self.instances.get(&target.instance)?;
        let index = usize::try_from(target.local.0.checked_sub(CONTROL_HANDLE_MASK)?).ok()?;
        form.contains_control(index).then(|| &form.controls[index])
    }

    pub(super) fn is_text_box(&self, target: Target) -> bool {
        self.control(target).is_some_and(|control| control.kind == ControlKind::TextBox)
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
        action: ModalFormAction,
    ) -> Result<(), HostError> {
        let (index, mut action) = match action {
            ModalFormAction::Presented | ModalFormAction::WindowActivated => {
                let forms = &mut self.ranges.program_forms;
                let pending = forms.activation_pending(instance);
                if forms.visible(instance) && forms.is_modeless(instance)
                    && (pending || (matches!(action, ModalFormAction::WindowActivated)
                        && forms.active_modeless != Some(instance)))
                {
                    if let Some(previous) = forms.active_modeless.replace(instance)
                        && previous != instance && forms.visible(previous)
                        && forms.is_modeless(previous) && !forms.activation_pending(previous)
                    {
                        self.pending_events.push(HostEvent {
                            procedure: "UserForm_Deactivate".into(),
                            arguments: Vec::new(),
                            route: Some(FORM_EVENT_ROUTE),
                            context: Some(previous),
                        });
                    }
                    let form = forms.instances.get_mut(&instance).ok_or_else(unavailable)?;
                    form.visibility.activation_pending = false;
                    self.pending_events.push(HostEvent {
                        procedure: "UserForm_Activate".into(),
                        arguments: Vec::new(),
                        route: Some(FORM_EVENT_ROUTE),
                        context: Some(instance),
                    });
                }
                return Ok(());
            }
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
            ModalFormAction::Focus(target) => return self.change_program_form_focus(instance, target, None, None),
            ModalFormAction::KeyUp { control, code, shift, after_tab_navigation } => {
                return self.with_program_form(instance, |host| {
                    let form = host.form.as_deref_mut().ok_or_else(unavailable)?;
                    let control = if after_tab_navigation {
                        form.focus.active.filter(|&index| form.control_enabled(index)).or(control)
                    } else {
                        control
                    };
                    let name = match control {
                        Some(index) if form.control_enabled(index) => form.controls[index].name.as_str(),
                        Some(_) => return Ok(()),
                        None => "UserForm",
                    };
                    let procedure = format!("{name}_KeyUp");
                    let key = form.begin_key_event(code)?;
                    host.pending_events.push(HostEvent {
                        procedure,
                        arguments: vec![key, Value::Integer(shift)],
                        route: None,
                        context: None,
                    });
                    Ok(())
                });
            }
            ModalFormAction::KeyInput { control, code, shift, result } => {
                return self.queue_form_key_input(instance, control, code, shift, KeyInputResult::Report(result));
            }
            ModalFormAction::SelectionKey { index, code, shift, action } => {
                return self.queue_form_key_input(
                    instance, Some(index), code, Some(shift), KeyInputResult::SelectionDown(index, action),
                );
            }
            ModalFormAction::TabKey { focused, shift } => {
                let form = self.ranges.program_forms.instances.get(&instance).ok_or_else(unavailable)?;
                let origin = form.focus.active.filter(|&index| form.control_enabled(index))
                    .or_else(|| focused.filter(|&index| form.control_enabled(index)));
                let result = KeyInputResult::Tab { origin, backwards: shift & 1 != 0 };
                return self.queue_form_key_input(instance, origin, 9, Some(shift), result);
            }
            ModalFormAction::TextKey(mut key) => {
                if let Some((code, shift)) = key.down.take() {
                    return self.queue_form_key_input(instance, Some(key.index), code, Some(shift), KeyInputResult::TextDown(key));
                }
                return self.queue_form_key_input(instance, Some(key.index), key.code, None, KeyInputResult::Text(key));
            }
            ModalFormAction::FocusedControl { index, action, focus: Some(target) } => {
                return self.change_program_form_focus(instance, target, Some(FocusAction { index, action }), None);
            }
            ModalFormAction::Control(index, action)
            | ModalFormAction::FocusedControl { index, action, focus: None } => (index, action),
        };
        if let ControlAction::NavigateOption { forward } = action {
            let form = self.ranges.program_forms.instances.get(&instance).ok_or_else(unavailable)?;
            let Some(target) = ControlAction::option_target(form, index, forward) else { return Ok(()) };
            let click = FocusAction { index: target, action: ControlAction::Click };
            return self.change_program_form_focus(instance, target, Some(click), None);
        }
        self.with_program_form(instance, |host| {
            let form = host.form.as_deref_mut().ok_or_else(unavailable)?;
            form.refresh_control_sources(host.staged.presentation());
            if !form.control_enabled(index) || !action.resolve_shortcut(form, index) {
                return Ok(());
            }
            if let Some(list) = &mut form.controls[index].list {
                super::form_binding::refresh_rows(host.staged.presentation(), list)?;
            }
            let control = &form.controls[index];
            if matches!(action, ControlAction::CancelEdit)
                && form.focus.entered == Some(index)
                && matches!(control.kind, ControlKind::ComboBox { editable: true })
            {
                if let Some(original) = form.focus.value_before_update.take()
                    && FormEditValue::capture(control).as_ref() != Some(&original)
                {
                    original.restore(&mut form.controls[index])?;
                    host.queue_form_change(index);
                }
                return Ok(());
            }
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
                    other => other.bound_numeric_input(index, control, &mut form.visibility.modal_drag),
                }
            } else {
                None
            };
            if let Some(input) = input {
                let event = input.action();
                let name = control.name.clone();
                if host.set_bound_control(index, input, true)? {
                    if event != Some("Scroll") {
                        host.queue_form_change(index);
                    }
                    if let Some(suffix) = event {
                        host.pending_events.push(HostEvent {
                            route: None,
                            context: None,
                            arguments: Vec::new(),
                            procedure: format!("{name}_{suffix}"),
                        });
                    }
                }
                return Ok(());
            }
            let initial_value = if matches!(action, ControlAction::Text(_))
                && form.focus.entered == Some(index)
                && form.focus.value_before_update.is_none()
            {
                FormEditValue::capture(control)
            } else {
                None
            };
            let mut drag = form.visibility.modal_drag.take();
            let result = apply_control_action(form, index, action, &mut drag, &None);
            form.visibility.modal_drag = drag;
            if let Some(events) = result? {
                if let Some(initial) = initial_value.filter(|_| events.changed.contains(&index)) {
                    form.focus.value_before_update = Some(initial);
                }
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

    fn queue_form_key_input(
        &mut self, instance: u64, control: Option<usize>, code: i16, shift: Option<i16>, result: KeyInputResult,
    ) -> Result<(), HostError> {
        self.with_program_form(instance, |host| {
            let form = host.form.as_deref_mut().ok_or_else(unavailable)?;
            let name = match control {
                Some(index) if form.control_enabled(index)
                    && (shift.is_some() || !form.controls[index].editing.locked) => form.controls[index].name.as_str(),
                Some(_) => return Ok(()),
                None => "UserForm",
            };
            let event = if shift.is_some() { "KeyDown" } else { "KeyPress" };
            let procedure = format!("{name}_{event}");
            let key = form.begin_key_event(code)?;
            if let Value::Object(handle) = key {
                host.ranges.program_forms.key_input_results.insert(handle.0, result);
            }
            let mut arguments = vec![key];
            arguments.extend(shift.map(Value::Integer));
            host.pending_events.push(HostEvent { procedure, arguments, route: None, context: None });
            Ok(())
        })
    }

    fn change_program_form_focus(
        &mut self, instance: u64, target: usize, action: Option<FocusAction>, selection: Option<FormFocusSelection>,
    ) -> Result<(), HostError> {
        let registry = &mut self.ranges.program_forms;
        let form = registry.instances.get_mut(&instance).ok_or_else(unavailable)?;
        if target >= form.controls.len() || !form.control_enabled(target)
            || !form.controls[target].kind.can_take_focus()
        {
            return Ok(());
        }

        let previous = form.focus.entered.filter(|&previous| {
            previous != target && form.contains_control(previous)
        });
        if let Some(previous) = previous {
            let control = &form.controls[previous];
            if control.editing.match_required && !control.editing.locked && form.control_enabled(previous)
                && form.focus.value_before_update.is_some()
                && control.list.as_ref().is_some_and(|list| !list.has_matching_text())
            {
                form.request_control_focus(previous);
                return Ok(());
            }
            let original = form.focus.value_before_update.take()
                .filter(|original| FormEditValue::capture(&form.controls[previous]).as_ref() != Some(original));
            let decision = CancelDecision::new()?;
            let callback = match original {
                Some(original) => FocusCallback::BeforeUpdate { decision, original },
                None => FocusCallback::Exit(decision),
            };
            self.queue_program_form_focus(instance, FocusTransition { previous, target, action, selection }, callback);
            Ok(())
        } else {
            self.enter_program_form_control(instance, target, action, selection)
        }
    }

    fn queue_program_form_focus(
        &mut self, instance: u64, transition: FocusTransition, callback: FocusCallback,
    ) {
        let registry = &mut self.ranges.program_forms;
        let Some(form) = registry.instances.get(&instance) else { return; };
        let Some(control) = form.controls.get(transition.previous) else { return; };
        let procedure = format!("{}_{}", control.name, callback.suffix());
        let arguments = callback.decision().map(|decision| Value::Object(ObjectHandle(decision.handle)))
            .into_iter().collect();
        self.pending_events.push(HostEvent {
            procedure: procedure.clone(),
            arguments,
            route: Some(FORM_EVENT_ROUTE),
            context: Some(instance),
        });
        registry.updating_focus.insert(instance, PendingFocus { transition, callback, procedure });
    }

    fn enter_program_form_control(
        &mut self, instance: u64, target: usize, action: Option<FocusAction>, selection: Option<FormFocusSelection>,
    ) -> Result<(), HostError> {
        let registry = &mut self.ranges.program_forms;
        let form = registry.instances.get_mut(&instance).ok_or_else(unavailable)?;
        if selection.is_some() && form.request_control_focus(target) {
            form.focus.requested_selection = selection;
        }
        if let Some(procedure) = form.enter_control(target) {
            if let Some(action) = action {
                registry.entering.insert(instance, PendingEnter { procedure: procedure.clone(), action });
            }
            self.pending_events.push(HostEvent {
                procedure,
                arguments: Vec::new(),
                route: Some(FORM_EVENT_ROUTE),
                context: Some(instance),
            });
        } else if let Some(FocusAction { index, action }) = action {
            self.apply_program_form_action(instance, ModalFormAction::Control(index, action))?;
        }
        Ok(())
    }

    pub(super) fn finish_program_form_key(
        &mut self, event: &HostEvent, succeeded: bool,
    ) -> Result<(), HostError> {
        let Some((instance, code, result)) = self.ranges.program_forms.finish_key_argument(event, succeeded)
        else { return Ok(()) };
        match result {
            KeyInputResult::Report(result) => result.store(code, Ordering::Relaxed),
            KeyInputResult::SelectionDown(index, action) if code != 0 => {
                let form = &self.ranges.program_forms.instances[&instance];
                if form.focus.active.is_some_and(|active| active != index) {
                    return Ok(());
                }
                if let Some(character) = action.list_character() {
                    if character.len_utf16() == 1 {
                        self.queue_form_key_input(
                            instance, Some(index), character as u16 as i16, None,
                            KeyInputResult::ListPress(index, action),
                        )?;
                    }
                } else {
                    self.apply_program_form_action(instance, ModalFormAction::Control(index, action))?;
                }
            }
            KeyInputResult::ListPress(index, action) if code != 0 => {
                let form = &self.ranges.program_forms.instances[&instance];
                if form.focus.active.is_none_or(|active| active == index)
                    && let Some(action) = action.after_list_press(code)
                {
                    self.apply_program_form_action(instance, ModalFormAction::Control(index, action))?;
                }
            }
            KeyInputResult::Tab { origin, backwards } if code != 0 => {
                let form = &self.ranges.program_forms.instances[&instance];
                if form.focus.active.filter(|&index| form.control_enabled(index)).is_none_or(|active| Some(active) == origin)
                    && let Some(target) = form_tab_target(form, origin, backwards)
                    && Some(target) != origin
                {
                    self.change_program_form_focus(instance, target, None, Some(FormFocusSelection::Tab))?;
                }
            }
            KeyInputResult::TextDown(key) if code != 0 => {
                let form = &self.ranges.program_forms.instances[&instance];
                if !form.focus.active.is_some_and(|active| active != key.index)
                    && form.control_enabled(key.index)
                    && form.controls[key.index].kind.supports_text_key_press()
                {
                    self.queue_form_key_input(instance, Some(key.index), key.code, None, KeyInputResult::Text(key))?;
                }
            }
            KeyInputResult::Text(key) if code != 0 => self.edit_program_form_key(instance, key, code)?,
            _ => {}
        }
        Ok(())
    }

    fn edit_program_form_key(&mut self, instance: u64, key: ModalTextKey, code: i16) -> Result<(), HostError> {
        let form = &self.ranges.program_forms.instances[&instance];
        if !form.control_enabled(key.index) || form.focus.active.is_some_and(|index| index != key.index) {
            return Ok(());
        }
        let control = &form.controls[key.index];
        if !control.kind.supports_text_key_press() || control.editing.locked {
            return Ok(());
        }
        let multiline = control.editing.multiline;
        let Some(current) = control.input_text() else { return Ok(()) };
        let mut current = if multiline { normalized_lines(&current) } else { current.into_owned() };
        // A handler that changes the field deliberately invalidates the original edit.
        if current != key.previous || current.get(key.selection.clone()).is_none() {
            return Ok(());
        }
        let code = if form_text_key_code(code) { code } else { key.code };
        let mut selection = key.selection;
        let mut buffer = [0; 4];
        let replacement = match code {
            8 => {
                if selection.is_empty() {
                    selection.start = backspace_boundary(&current[..selection.end]);
                }
                if selection.is_empty() {
                    return Ok(());
                }
                ""
            }
            _ => match form_text_character(code) {
                Some(character) => character.encode_utf8(&mut buffer),
                None => return Ok(()),
            },
        };
        let caret = selection.start + replacement.len();
        current.replace_range(selection, replacement);
        if multiline {
            current = current.replace('\n', "\r\n");
        }
        self.apply_program_form_action(instance, ModalFormAction::Control(key.index, ControlAction::Text(current)))?;
        if let Some(form) = self.ranges.program_forms.instances.get_mut(&instance) {
            let selection = form.controls[key.index].list.as_ref().and_then(|list| list.completion_selection());
            form.request_control_edit_range(key.index, selection.unwrap_or(caret..caret));
        }
        Ok(())
    }

    pub(super) fn finish_program_form_focus(
        &mut self, event: &HostEvent, succeeded: bool,
    ) -> Result<(), HostError> {
        let Some(instance) = Registry::event_instance(event) else { return Ok(()); };
        let registry = &mut self.ranges.program_forms;
        if registry.updating_focus.get(&instance).is_some_and(|pending| pending.matches(event))
            && let Some(PendingFocus { transition, callback, .. }) = registry.updating_focus.remove(&instance)
        {
            let Some(form) = registry.instances.get_mut(&instance) else { return Ok(()); };
            let canceled = callback.decision().is_some_and(|decision| decision.canceled);
            if canceled || !succeeded {
                if let FocusCallback::BeforeUpdate { original, .. } = callback
                    && form.contains_control(transition.previous)
                {
                    original.restore(&mut form.controls[transition.previous])?;
                }
                form.request_control_focus(transition.previous);
            } else {
                match callback {
                    FocusCallback::BeforeUpdate { .. } => {
                        self.queue_program_form_focus(instance, transition, FocusCallback::AfterUpdate);
                    }
                    FocusCallback::AfterUpdate => {
                        self.queue_program_form_focus(instance, transition, FocusCallback::Exit(CancelDecision::new()?));
                    }
                    FocusCallback::Exit(_) => {
                        self.enter_program_form_control(instance, transition.target, transition.action, transition.selection)?;
                    }
                }
            }
        } else if event.arguments.is_empty()
            && registry.entering.get(&instance).is_some_and(|enter| enter.procedure == event.procedure)
            && let Some(enter) = registry.entering.remove(&instance)
            && succeeded
        {
            self.apply_program_form_action(
                instance, ModalFormAction::Control(enter.action.index, enter.action.action),
            )?;
        }
        Ok(())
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

fn backspace_boundary(prefix: &str) -> usize {
    let mut characters = prefix.char_indices().rev();
    let Some((mut start, mut current)) = characters.next() else { return 0 };
    for (offset, previous) in characters {
        if !ibis_office_render::rich_text::joins_previous(Some(previous), current)
            && (previous, current) != ('\r', '\n')
        {
            break;
        }
        (start, current) = (offset, previous);
    }
    start
}
