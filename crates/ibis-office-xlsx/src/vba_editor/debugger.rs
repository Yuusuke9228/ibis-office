// SPDX-License-Identifier: AGPL-3.0-only

use std::cell::RefCell;
use std::collections::{BTreeMap, BTreeSet};
use std::rc::Rc;
use std::sync::atomic::{AtomicBool, Ordering};
use std::sync::mpsc::{Receiver, Sender};
use std::sync::{Arc, Mutex};
use std::time::Duration;

use gpui_kit::component::menu::DropdownMenu as _;
use gpui_kit::{AnyElement, Context, IntoElement, px};
use ibis_doc_model::{Document, SlideId};
use ibis_vba::{
    DebugAction, DebugCallFrame, DebugCondition, DebugLocalWatch, DebugLocation, DebugStop,
    Debugger, HostError, InputBoxRequest, MessageBoxRequest, MessageBoxResult, SourceRange,
    TraceLocal, Value,
};

use crate::shell::chrome::{MenuItem, action_button, fill_menu};
use crate::shell::editor::SlideEditor;
use crate::shell::i18n::{format, text};
use crate::vba_inspector::completion::PausedHover;
use crate::vba_host::{DebugDialogs, WorkbookMacro, WorkbookSelection};

type CallerLocals = Vec<(Vec<TraceLocal>, bool)>;

#[derive(Debug)]
pub(crate) enum DebugMessage {
    UserForm {
        instance: u64,
        form: Box<crate::vba_host::RuntimeForm>,
        response: Sender<crate::vba_inspector::live_form::ModalFormAction>,
    },
    Paused {
        range: SourceRange,
        module: Option<String>,
        procedure: String,
        locals: Vec<TraceLocal>,
        truncated: bool,
        rejected_line: Option<u32>,
        call_stack: Vec<DebugCallFrame>,
        caller_locals: CallerLocals,
        watch: WatchStop,
    },
    InputBox {
        request: InputBoxRequest,
        select_range: bool,
        response: Sender<Option<String>>,
    },
    MessageBox {
        request: MessageBoxRequest,
        options: super::debug_input::MessageOptions,
        response: Sender<MessageBoxResult>,
    },
    FileDialog {
        request: crate::vba_host::file_dialog::FileDialogRequest,
        response: Sender<Result<Option<Vec<std::path::PathBuf>>, String>>,
    },
    Expression {
        source: String,
        result: Result<String, String>,
    },
    ConditionRejected {
        source: String,
        error: String,
    },
    Finished(Result<String, String>),
}

type BreakpointLines = BTreeMap<String, BTreeSet<u32>>;
type WatchKey = (Option<String>, String, String);

#[derive(Clone, Default)]
pub(crate) struct DebugSettings {
    lines: Arc<Mutex<BreakpointLines>>,
    watches: Arc<Mutex<WatchDefinitions>>,
}

#[derive(Clone, Default)]
struct WatchDefinitions {
    expressions: BTreeSet<WatchKey>,
    breaks: BTreeMap<WatchKey, bool>,
}

impl DebugSettings {
    /// Snapshot before the synchronous sheet edit. Never hold the settings lock
    /// while evaluating expressions in a workbook event.
    pub(crate) fn trace_settings(&self) -> TraceSettings {
        let watches = self.watches.lock().unwrap_or_else(|err| err.into_inner()).clone();
        let lines = self.lines.lock().unwrap_or_else(|err| err.into_inner()).clone();
        TraceSettings {
            lines,
            expressions: watches.expressions.iter().chain(watches.breaks.keys()).cloned().collect(),
            conditions: compile_watches(watches.breaks),
        }
    }

    #[cfg(test)]
    pub(crate) fn add_trace_condition(&self, module: &str, procedure: &str, source: &str, changed: bool) {
        self.watches.lock().unwrap().breaks.insert(
            (Some(module.into()), procedure.into(), source.into()), changed,
        );
    }

    #[cfg(test)]
    pub(crate) fn add_trace_watch(&self, module: &str, procedure: &str, source: &str) {
        self.watches.lock().unwrap().expressions.insert((
            Some(module.into()), procedure.into(), source.into(),
        ));
    }

    pub(crate) fn lock(&self) -> std::sync::LockResult<std::sync::MutexGuard<'_, BreakpointLines>> {
        self.lines.lock()
    }
}

#[derive(Debug)]
pub(crate) struct WatchStop {
    frame_id: u64,
    changed: Option<String>,
    frame_alive: bool,
    condition: Option<(String, Result<(), String>)>,
    expressions: Vec<(String, Result<String, String>)>,
}

impl WatchStop {
    pub(crate) fn annotate(&self, mut output: String) -> String {
        if let Some(name) = &self.changed {
            output.push('\n');
            output.push_str(&format("xlsx.vba-debug-watch-changed", &[("name", name)]));
        }
        if let Some((source, result)) = &self.condition {
            output.push('\n');
            output.push_str(&match result {
                Ok(()) => format("xlsx.vba-debug-condition-met", &[("expression", source)]),
                Err(error) => format(
                    "xlsx.vba-debug-condition-error",
                    &[("expression", source), ("error", error)],
                ),
            });
        }
        for (source, result) in &self.expressions {
            output.push_str(&std::format!(
                "\n{source} = {}",
                match result {
                    Ok(value) | Err(value) => value,
                }
            ));
        }
        output
    }
}

pub(crate) const ACTIONS: [(&str, &str, DebugAction); 5] = [
    (
        "vba-debug-continue",
        "xlsx.vba-debug-continue",
        DebugAction::Continue,
    ),
    (
        "vba-debug-into",
        "xlsx.vba-debug-into",
        DebugAction::StepInto,
    ),
    (
        "vba-debug-over",
        "xlsx.vba-debug-over",
        DebugAction::StepOver,
    ),
    ("vba-debug-out", "xlsx.vba-debug-out", DebugAction::StepOut),
    ("vba-debug-stop", "xlsx.vba-debug-stop", DebugAction::Stop),
];

#[derive(Clone, Copy)]
pub(crate) enum Navigation {
    Execution,
    Caller,
    Frame(usize),
}

pub(crate) const NAVIGATION: [(&str, &str, Navigation); 2] = [
    (
        "vba-debug-show-execution",
        "xlsx.vba-debug-show-execution",
        Navigation::Execution,
    ),
    (
        "vba-debug-show-caller",
        "xlsx.vba-debug-show-caller",
        Navigation::Caller,
    ),
];

#[derive(Clone, Copy, Debug, PartialEq, Eq)]
pub(crate) enum Shortcut {
    Run,
    Break,
    StepInto,
    StepOver,
    StepOut,
    RunToCursor,
    ToggleBreakpoint,
    ClearBreakpoints,
    SetNext,
}

pub(crate) fn shortcut(key: &gpui_kit::Keystroke) -> Option<Shortcut> {
    let modifiers = key.modifiers;
    if modifiers.alt || modifiers.platform {
        return None;
    }
    Some(
        match (key.key.as_str(), modifiers.control, modifiers.shift) {
            ("f5", false, false) => Shortcut::Run,
            ("pause" | "break", true, false) => Shortcut::Break,
            ("f8", false, false) => Shortcut::StepInto,
            ("f8", false, true) => Shortcut::StepOver,
            ("f8", true, true) => Shortcut::StepOut,
            ("f8", true, false) => Shortcut::RunToCursor,
            ("f9", false, false) => Shortcut::ToggleBreakpoint,
            ("f9", true, true) => Shortcut::ClearBreakpoints,
            ("f9", true, false) => Shortcut::SetNext,
            _ => return None,
        },
    )
}

pub(crate) fn pause_output(
    range: SourceRange,
    module: Option<&str>,
    procedure: &str,
    locals: &[TraceLocal],
    truncated: bool,
    rejected_line: Option<u32>,
    call_stack: &[DebugCallFrame],
) -> String {
    let mut result = match module {
        Some(module) => format!("{module}.{procedure} {}:{}", range.line, range.column),
        None => format!("{procedure} {}:{}", range.line, range.column),
    };
    if let Some(line) = rejected_line {
        result.push('\n');
        result.push_str(&crate::shell::i18n::format(
            "xlsx.vba-debug-invalid-next",
            &[("line", &line.to_string())],
        ));
    }
    for local in locals {
        result.push_str(&format!("\n{} = {}", local.name, local.value));
    }
    if truncated {
        result.push_str("\n…");
    }
    // The paused location above already identifies the innermost procedure.
    if call_stack.len() > 1 {
        result.push_str("\n\n");
        result.push_str(&crate::shell::i18n::text("xlsx.vba-debug-callers"));
        for frames in call_stack.windows(2).rev() {
            let [caller, callee] = frames else {
                unreachable!()
            };
            result.push('\n');
            if let Some(module) = &caller.module {
                result.push_str(module);
                result.push('.');
            }
            result.push_str(&caller.procedure);
            if let Some(site) = callee.call_site {
                result.push_str(&format!(" {}:{}", site.line, site.column));
            }
        }
    }
    result
}

struct WorkerDebugger {
    breakpoints: DebugSettings,
    messages: Sender<DebugMessage>,
    actions: Receiver<WorkerCommand>,
    stop: Arc<AtomicBool>,
    break_requested: Arc<AtomicBool>,
    start_paused: bool,
    run_to_line: Option<(Option<String>, u32)>,
    watch: Option<(u64, String)>,
    condition: Option<(u64, String, DebugCondition)>,
    condition_source: Option<String>,
    expressions: BTreeSet<WatchKey>,
    break_watches: BTreeMap<WatchKey, BreakWatch>,
}

struct BreakWatch {
    condition: DebugCondition,
    previous: Option<BTreeMap<u64, Value>>,
}

impl BreakWatch {
    fn test(&mut self, value: Value, frame: u64) -> Result<bool, String> {
        let Some(previous) = &mut self.previous else {
            return self.condition.matches_value(value);
        };
        let changed = previous.get(&frame).is_some_and(|prior| DebugCondition::value_changed(prior, &value));
        previous.insert(frame, value);
        Ok(changed)
    }
}

fn compile_watches(definitions: BTreeMap<WatchKey, bool>) -> BTreeMap<WatchKey, BreakWatch> {
    definitions.into_iter().filter_map(|(key, changed)| {
        let condition = DebugCondition::compile(&key.2).ok()?;
        Some((key, BreakWatch { condition, previous: changed.then(BTreeMap::new) }))
    }).collect()
}

#[derive(Default)]
pub(crate) struct TraceSettings {
    lines: BreakpointLines,
    expressions: BTreeSet<WatchKey>,
    conditions: BTreeMap<WatchKey, BreakWatch>,
}

impl TraceSettings {
    pub(crate) fn marked(&self, location: DebugLocation<'_>) -> bool {
        let line = location.range.line;
        self.lines.get("").is_some_and(|lines| lines.contains(&line))
            || location.module.is_some_and(|name| self.lines.get(name).is_some_and(|lines| lines.contains(&line)))
    }

    fn in_scope(owner: Option<&str>, procedure: &str, location: DebugLocation<'_>) -> bool {
        procedure.eq_ignore_ascii_case(location.procedure)
            && match (owner, location.module) {
                (Some(a), Some(b)) => a.eq_ignore_ascii_case(b),
                (None, None) => true,
                _ => false,
            }
    }

    pub(crate) fn watches_at<'a>(
        &'a self, location: DebugLocation<'a>, hit: Option<&'a str>,
    ) -> impl Iterator<Item = &'a str> {
        self.expressions.iter().filter_map(move |(owner, procedure, source)| {
            (Some(source.as_str()) != hit && Self::in_scope(owner.as_deref(), procedure, location))
                .then_some(source.as_str())
        })
    }

    pub(crate) fn evaluate(
        &mut self,
        location: DebugLocation<'_>,
        evaluate: &mut dyn FnMut(&DebugCondition) -> Result<Value, String>,
    ) -> Option<(String, Result<(), String>)> {
        for ((owner, procedure, source), watch) in &mut self.conditions {
            if Self::in_scope(owner.as_deref(), procedure, location)
                && let result @ (Ok(true) | Err(_)) = evaluate(&watch.condition)
                    .and_then(|value| watch.test(value, location.frame_id))
            {
                return Some((source.clone(), result.map(|_| ())));
            }
        }
        None
    }

    pub(crate) fn frame_exited(&mut self, frame_id: u64) {
        for watch in self.conditions.values_mut() {
            if let Some(previous) = &mut watch.previous {
                previous.remove(&frame_id);
            }
        }
    }
}

pub(crate) enum Launch {
    Step,
    Continue,
    RunToLine(Option<String>, u32),
}

enum WorkerCommand {
    Control(DebugAction),
    RunToLine(Option<String>, u32),
    SetWatch(Option<(u64, String)>),
    Evaluate(String),
    ToggleExpressionWatch(String),
    ToggleBreakWatch { source: String, changed: bool },
    RunUntil { source: String, changed: bool },
}

impl Debugger for WorkerDebugger {
    fn start_paused(&self) -> bool {
        self.start_paused
    }

    fn stop_requested(&self) -> bool {
        self.stop.load(Ordering::Relaxed)
    }

    fn has_breakpoint(&self, location: DebugLocation<'_>) -> bool {
        if self.break_requested.load(Ordering::Relaxed) {
            return true;
        }
        if self.run_to_line.as_ref().is_some_and(|(module, line)| {
            *line == location.range.line && module.as_deref() == location.module
        }) {
            return true;
        }
        self.breakpoints.lock().is_ok_and(|modules| {
            let contains = |name| {
                modules
                    .get(name)
                    .is_some_and(|lines| lines.contains(&location.range.line))
            };
            contains("") || location.module.is_some_and(contains)
        })
    }

    fn watched_local(&self) -> Option<DebugLocalWatch<'_>> {
        let (frame_id, name) = self.watch.as_ref()?;
        Some(DebugLocalWatch {
            frame_id: *frame_id,
            name,
        })
    }

    fn check_break_conditions(
        &mut self,
        location: DebugLocation<'_>,
        evaluate: &mut dyn FnMut(&DebugCondition) -> Result<Value, String>,
    ) -> Option<Result<(), String>> {
        if let Some((frame, _, condition)) = self.condition.as_ref()
            && *frame == location.frame_id
            && let result @ (Ok(true) | Err(_)) = evaluate(condition).and_then(|value| condition.matches_value(value))
        {
            self.condition_source = self.condition.take().map(|(_, source, _)| source);
            return Some(result.map(|_| ()));
        }
        for ((module, procedure, source), watch) in &mut self.break_watches {
            if module.as_deref() == location.module && procedure == location.procedure
                && let result @ (Ok(true) | Err(_)) = evaluate(&watch.condition).and_then(|value| watch.test(value, location.frame_id))
            {
                self.condition_source = Some(source.clone());
                return Some(result.map(|_| ()));
            }
        }
        None
    }

    fn frame_exited(&mut self, frame_id: u64) {
        for watch in self.break_watches.values_mut() {
            if let Some(previous) = &mut watch.previous {
                previous.remove(&frame_id);
            }
        }
        if self.condition.as_ref().is_some_and(|(frame, _, _)| *frame == frame_id) {
            self.condition = None;
        }
    }

    fn stopped(&mut self, mut stop: DebugStop<'_>) -> DebugAction {
        self.break_requested.store(false, Ordering::Relaxed);
        self.run_to_line = None;
        if !stop.watch_frame_alive {
            self.watch = None;
        }
        let condition = self.condition_source.take().zip(stop.conditional_stop.take());
        let module = stop.location.module.map(str::to_owned);
        let procedure = stop.location.procedure;
        let expressions = self
            .expressions
            .iter()
            .chain(self.break_watches.keys())
            .filter(|(owner, name, _)| owner == &module && name == procedure)
            .map(|(_, _, source)| source)
            .collect::<BTreeSet<_>>()
            .into_iter()
            .map(|source| (source.clone(), stop.evaluate_expression(source)))
            .collect();
        if self
            .messages
            .send(DebugMessage::Paused {
                range: stop.location.range,
                module: stop.location.module.map(str::to_owned),
                procedure: stop.location.procedure.into(),
                locals: std::mem::take(&mut stop.locals),
                truncated: stop.locals_truncated,
                rejected_line: stop.rejected_line,
                call_stack: stop.call_stack.to_vec(),
                caller_locals: stop.caller_locals().collect(),
                watch: WatchStop {
                    frame_id: stop.location.frame_id,
                    changed: stop.local_changed.map(|watched| watched.name.to_owned()),
                    frame_alive: stop.watch_frame_alive,
                    expressions,
                    condition,
                },
            })
            .is_err()
        {
            return DebugAction::Stop;
        }
        loop {
            match self.actions.recv() {
                Ok(WorkerCommand::Control(action)) => return action,
                Ok(WorkerCommand::RunToLine(module, line)) => {
                    self.run_to_line = Some((module, line));
                    return DebugAction::Continue;
                }
                Ok(WorkerCommand::SetWatch(watch)) => self.watch = watch,
                Ok(WorkerCommand::Evaluate(source)) => {
                    let result = stop.evaluate_expression(&source);
                    if self
                        .messages
                        .send(DebugMessage::Expression { source, result })
                        .is_err()
                    {
                        return DebugAction::Stop;
                    }
                }
                Ok(WorkerCommand::ToggleExpressionWatch(source)) => {
                    let key = (module.clone(), procedure.to_owned(), source.clone());
                    let result = if self.expressions.remove(&key) {
                        Ok(text("xlsx.vba-debug-watch-removed").to_string())
                    } else if self.expressions.len() >= 32 {
                        Err(text("xlsx.vba-debug-watch-limit").to_string())
                    } else {
                        stop.evaluate_expression(&source).inspect(|_| {
                            self.expressions.insert(key.clone());
                        })
                    };
                    if result.is_ok() && let Ok(mut definitions) = self.breakpoints.watches.lock() {
                        if self.expressions.contains(&key) {
                            definitions.expressions.insert(key);
                        } else {
                            definitions.expressions.remove(&key);
                        }
                    }
                    if self
                        .messages
                        .send(DebugMessage::Expression { source, result })
                        .is_err()
                    {
                        return DebugAction::Stop;
                    }
                }
                Ok(WorkerCommand::ToggleBreakWatch { source, changed }) => {
                    let key = (module.clone(), procedure.to_owned(), source.clone());
                    let existing = self.break_watches.get(&key);
                    let result = if existing.is_some_and(|watch| watch.previous.is_some() == changed) {
                        self.break_watches.remove(&key);
                        Ok(text("xlsx.vba-debug-watch-removed").to_string())
                    } else if existing.is_none() && self.break_watches.len() >= 32 {
                        Err(text("xlsx.vba-debug-watch-limit").to_string())
                    } else {
                        DebugCondition::compile(&source).and_then(|condition| {
                            let value = stop.condition_value(&condition)?;
                            let (previous, message) = if changed {
                                (Some(BTreeMap::from([(stop.location.frame_id, value)])), "xlsx.vba-debug-break-on-change-watch-added")
                            } else {
                                condition.matches_value(value)?;
                                (None, "xlsx.vba-debug-break-watch-added")
                            };
                            self.break_watches.insert(key.clone(), BreakWatch { condition, previous });
                            Ok(text(message).to_string())
                        })
                    };
                    if result.is_ok() && let Ok(mut definitions) = self.breakpoints.watches.lock() {
                        if self.break_watches.contains_key(&key) {
                            definitions.breaks.insert(key, changed);
                        } else {
                            definitions.breaks.remove(&key);
                        }
                    }
                    if self.messages.send(DebugMessage::Expression { source, result }).is_err() {
                        return DebugAction::Stop;
                    }
                }
                Ok(WorkerCommand::RunUntil { source, changed }) => {
                    let condition = if changed {
                        stop.break_on_change(&source)
                    } else {
                        DebugCondition::compile(&source).and_then(|condition| {
                            stop.test_condition(&condition)?;
                            Ok(condition)
                        })
                    };
                    match condition {
                        Ok(condition) => {
                            self.condition = Some((stop.location.frame_id, source, condition));
                            return DebugAction::Continue;
                        }
                        Err(error) => {
                            if self
                                .messages
                                .send(DebugMessage::ConditionRejected { source, error })
                                .is_err()
                            {
                                return DebugAction::Stop;
                            }
                        }
                    }
                }
                Err(_) => return DebugAction::Stop,
            }
        }
    }
}

pub(crate) struct DebugRun {
    actions: Sender<WorkerCommand>,
    pub identity: Arc<()>,
    pub paused: bool,
    pub(crate) hover: Rc<RefCell<PausedHover>>,
    pub paused_module: Option<String>,
    paused_range: Option<SourceRange>,
    stack: Vec<DebugCallFrame>,
    caller_locals: CallerLocals,
    paused_output: String,
    stop: Arc<AtomicBool>,
    break_requested: Arc<AtomicBool>,
    watched: Option<(u64, String)>,
    watch_options: Option<(u64, Vec<String>)>,
}

impl DebugRun {
    pub(crate) fn stop_requested(&self) -> bool {
        self.stop.load(Ordering::Relaxed)
    }

    pub(crate) fn can_break(&self) -> bool {
        !self.paused && !self.stop_requested() && !self.break_requested.load(Ordering::Relaxed)
    }

    pub(crate) fn set_paused(&mut self, paused: bool) {
        self.paused = paused;
        self.hover.borrow_mut().visible = paused;
    }

    pub(crate) fn request_break(&self) -> bool {
        if !self.can_break() {
            return false;
        }
        self.break_requested.store(true, Ordering::Relaxed);
        true
    }

    pub(crate) fn evaluate(&self, source: String) -> bool {
        self.paused && self.actions.send(WorkerCommand::Evaluate(source)).is_ok()
    }

    pub(crate) fn toggle_expression_watch(&self, source: String) -> bool {
        self.paused
            && self
                .actions
                .send(WorkerCommand::ToggleExpressionWatch(source))
                .is_ok()
    }

    pub(crate) fn toggle_break_watch(&self, source: String, changed: bool) -> bool {
        self.paused && self.actions.send(WorkerCommand::ToggleBreakWatch { source, changed }).is_ok()
    }

    pub(crate) fn run_until(&mut self, source: String, changed: bool) -> bool {
        if !self.paused || self.actions.send(WorkerCommand::RunUntil { source, changed }).is_err() {
            return false;
        }
        self.set_paused(false);
        true
    }

    pub(crate) fn remember_watch_options(&mut self, watch: &WatchStop, locals: &[TraceLocal]) {
        if !watch.frame_alive {
            self.watched = None;
        }
        let options = locals
            .iter()
            .filter(|local| local.watchable)
            .map(|local| local.name.clone())
            .collect();
        self.watch_options = Some((watch.frame_id, options));
    }

    pub(crate) fn set_watch(&mut self, name: Option<String>) -> bool {
        let Some((frame, options)) = self.watch_options.as_ref().filter(|_| self.paused) else {
            return false;
        };
        if name.as_ref().is_some_and(|name| !options.contains(name)) {
            return false;
        }
        let watch = name.map(|name| (*frame, name));
        if self
            .actions
            .send(WorkerCommand::SetWatch(watch.clone()))
            .is_err()
        {
            return false;
        }
        self.watched = watch;
        true
    }

    pub fn remember_stop(
        &mut self,
        module: Option<&str>,
        range: SourceRange,
        call_stack: &[DebugCallFrame],
    ) {
        self.break_requested.store(false, Ordering::Relaxed);
        self.set_paused(true);
        self.paused_module = module.map(str::to_lowercase);
        self.paused_range = Some(range);
        self.stack.clear();
        self.stack.extend_from_slice(call_stack);
    }

    pub fn location(&self, navigation: Navigation) -> Option<(Option<&str>, SourceRange)> {
        if !self.paused {
            return None;
        }
        match navigation {
            Navigation::Execution => Some((self.paused_module.as_deref(), self.paused_range?)),
            Navigation::Caller => self.location(Navigation::Frame(1)),
            Navigation::Frame(depth) => {
                let index = self.stack.len().checked_sub(depth.checked_add(1)?)?;
                let frame = self.stack.get(index)?;
                let range = if depth == 0 {
                    self.paused_range?
                } else {
                    self.stack.get(index + 1)?.call_site?
                };
                Some((frame.module.as_deref(), range))
            }
        }
    }

    pub(crate) fn remember_frame_previews(&mut self, callers: CallerLocals, paused_output: &str) {
        self.caller_locals = callers;
        self.paused_output.clear();
        self.paused_output.push_str(paused_output);
    }

    pub(crate) fn frame_preview(&self, navigation: Navigation) -> Option<String> {
        let (module, range) = self.location(navigation)?;
        let depth = match navigation {
            Navigation::Execution | Navigation::Frame(0) => return Some(self.paused_output.clone()),
            Navigation::Caller => 1,
            Navigation::Frame(depth) => depth,
        };
        let frame = self.stack.get(self.stack.len().checked_sub(depth + 1)?)?;
        let (locals, truncated) = self.caller_locals.get(depth - 1)?;
        let header = text("xlsx.vba-debug-suspended-caller");
        let preview = pause_output(range, module, &frame.procedure, locals, *truncated, None, &[]);
        Some(format!("{header}\n{preview}"))
    }

    pub(crate) fn stack_menu(&self) -> impl Iterator<Item = (String, Navigation)> + '_ {
        self.stack
            .iter()
            .rev()
            .enumerate()
            .filter_map(|(depth, frame)| {
                let navigation = Navigation::Frame(depth);
                let (module, range) = self.location(navigation)?;
                let prefix = module.map_or_else(String::new, |module| format!("{module}."));
                Some((
                    format!(
                        "{prefix}{} {}:{}",
                        frame.procedure, range.line, range.column
                    ),
                    navigation,
                ))
            })
    }

    pub fn control(&mut self, action: DebugAction) -> bool {
        if action == DebugAction::Stop {
            self.stop.store(true, Ordering::Relaxed);
        }
        if !self.paused && action != DebugAction::Stop {
            return false;
        }
        let sent = self.actions.send(WorkerCommand::Control(action)).is_ok();
        self.set_paused(false);
        sent
    }

    pub fn run_to_line(&mut self, module: Option<String>, line: u32) -> bool {
        if !self.paused
            || self
                .actions
                .send(WorkerCommand::RunToLine(module, line))
                .is_err()
        {
            return false;
        }
        self.set_paused(false);
        true
    }
}

pub(crate) fn watch_button(
    run: &DebugRun,
    id: &'static str,
    choose: impl Fn(&mut SlideEditor, Option<String>, &mut Context<SlideEditor>) + Copy + 'static,
    cx: &mut Context<SlideEditor>,
) -> Option<AnyElement> {
    let (frame, options) = run.watch_options.as_ref().filter(|_| run.paused)?;
    if options.is_empty() && run.watched.is_none() {
        return None;
    }
    let watching = run.watched.clone();
    let label = watching.as_ref().map_or_else(
        || text("xlsx.vba-debug-watch-local"),
        |(_, name)| format("xlsx.vba-debug-watching", &[("name", name)]).into(),
    );
    let frame = *frame;
    let options = options.clone();
    let owner = cx.entity().downgrade();
    Some(
        action_button(id)
            .label(label)
            .dropdown_menu(move |menu, window, cx| {
                let mut items: Vec<_> = options
                    .iter()
                    .map(|name| {
                        let checked = watching
                            .as_ref()
                            .is_some_and(|(id, watched)| *id == frame && watched == name);
                        let name = name.clone();
                        MenuItem::new("vba-local-watch-option", name.clone())
                            .checked(checked)
                            .on(move |this, _, cx| choose(this, Some(name.clone()), cx))
                            .into()
                    })
                    .collect();
                if watching.is_some() {
                    items.push(
                        MenuItem::tr("xlsx.vba-debug-clear-watch")
                            .on(move |this, _, cx| choose(this, None, cx))
                            .into(),
                    );
                }
                fill_menu(menu.min_w(px(180.)), &items, &owner, window, cx)
            })
            .into_any_element(),
    )
}

impl Drop for DebugRun {
    fn drop(&mut self) {
        self.stop.store(true, Ordering::Relaxed);
    }
}

pub(super) fn start(
    document: Document,
    sheet: SlideId,
    selection: Option<WorkbookSelection>,
    source: String,
    procedure: String,
    breakpoints: DebugSettings,
    launch: Launch,
) -> std::io::Result<(DebugRun, Receiver<DebugMessage>)> {
    start_project(
        document,
        sheet,
        selection,
        procedure,
        breakpoints,
        launch,
        move || WorkbookMacro::load(&source).map_err(|error| error.to_string()),
    )
}

pub(crate) fn start_project(
    mut document: Document,
    sheet: SlideId,
    selection: Option<WorkbookSelection>,
    procedure: String,
    breakpoints: DebugSettings,
    launch: Launch,
    load: impl FnOnce() -> Result<WorkbookMacro, String> + Send + 'static,
) -> std::io::Result<(DebugRun, Receiver<DebugMessage>)> {
    start_run(breakpoints, launch, move |debugger, dialogs| {
        let mut project = load()?;
        project.set_selection(selection);
        project.invoke_debugger(&mut document, sheet, &procedure, debugger, dialogs)
            .map(|result| result.immediate_output.join("\n"))
            .map_err(|error| error.to_string())
    })
}

pub(crate) fn start_run(
    breakpoints: DebugSettings,
    launch: Launch,
    execute: impl FnOnce(
        &mut (dyn ibis_vba::Debugger + 'static),
        &mut (dyn DebugDialogs + 'static),
    ) -> Result<String, String> + Send + 'static,
) -> std::io::Result<(DebugRun, Receiver<DebugMessage>)> {
    let (messages, updates) = std::sync::mpsc::channel();
    let (actions, controls) = std::sync::mpsc::channel();
    let stop = Arc::new(AtomicBool::new(false));
    let worker_stop = Arc::clone(&stop);
    let break_requested = Arc::new(AtomicBool::new(false));
    let worker_break = Arc::clone(&break_requested);
    std::thread::Builder::new()
        .name("VBA debugger".into())
        // Nested form callbacks must reach the interpreter's call-depth check.
        .stack_size(8 * 1024 * 1024)
        .spawn(move || {
            // Only sources and modes cross runs. Each worker owns its parsed conditions and
            // starts with fresh per-frame baselines, including any automation values.
            let definitions = breakpoints.watches.lock().map(|watches| watches.clone()).unwrap_or_default();
            let break_watches = compile_watches(definitions.breaks);
            let mut debugger = WorkerDebugger {
                stop: worker_stop,
                break_requested: worker_break,
                breakpoints,
                messages,
                actions: controls,
                start_paused: matches!(&launch, Launch::Step),
                watch: None,
                condition: None,
                expressions: definitions.expressions,
                break_watches,
                condition_source: None,
                run_to_line: match launch {
                    Launch::RunToLine(module, line) => Some((module, line)),
                    _ => None,
                },
            };
            let mut dialogs = WorkerDialogs {
                messages: debugger.messages.clone(),
                stop: Arc::clone(&debugger.stop),
            };
            let result = execute(&mut debugger, &mut dialogs);
            let _ = debugger.messages.send(DebugMessage::Finished(result));
        })?;
    Ok((
        DebugRun {
            actions,
            identity: Arc::new(()),
            paused: false,
            hover: Rc::default(),
            paused_module: None,
            paused_range: None,
            stack: Vec::new(),
            caller_locals: Vec::new(),
            paused_output: String::new(),
            stop,
            break_requested,
            watched: None,
            watch_options: None,
        },
        updates,
    ))
}

struct WorkerDialogs {
    messages: Sender<DebugMessage>,
    stop: Arc<AtomicBool>,
}

impl DebugDialogs for WorkerDialogs {
    fn supports_modal_form(&self) -> bool { true }

    fn modal_form_action(
        &mut self, instance: u64, form: crate::vba_host::RuntimeForm,
    ) -> Result<crate::vba_inspector::live_form::ModalFormAction, HostError> {
        self.request(|response| DebugMessage::UserForm { instance, form: Box::new(form), response })?
            .ok_or_else(|| HostError::new(18, "Execution stopped while displaying a VBA UserForm"))
    }

    fn input_box(
        &mut self,
        request: InputBoxRequest,
        select_range: bool,
    ) -> Result<Option<String>, HostError> {
        self.request(|response| DebugMessage::InputBox {
            request,
            select_range,
            response,
        })
        .map(Option::flatten)
    }

    fn message_box(&mut self, request: MessageBoxRequest) -> Result<MessageBoxResult, HostError> {
        let options = super::debug_input::MessageOptions::from_request(&request)?;
        self.request(|response| DebugMessage::MessageBox {
            request,
            options,
            response,
        })?
        .ok_or_else(|| HostError::new(18, "Execution stopped by the debugger"))
    }

    fn file_dialog(
        &mut self,
        request: crate::vba_host::file_dialog::FileDialogRequest,
    ) -> Result<Option<Vec<std::path::PathBuf>>, HostError> {
        self.request(|response| DebugMessage::FileDialog { request, response })?
            .ok_or_else(|| HostError::new(18, "File chooser disconnected"))?
            .map_err(|error| HostError::new(1004, error))
    }
}

impl WorkerDialogs {
    fn request<T>(
        &self,
        message: impl FnOnce(Sender<T>) -> DebugMessage,
    ) -> Result<Option<T>, HostError> {
        let stopped = || HostError::new(18, "Execution stopped by the debugger");
        if self.stop.load(Ordering::Relaxed) {
            return Err(stopped());
        }
        let (response, answer) = std::sync::mpsc::channel();
        self.messages
            .send(message(response))
            .map_err(|_| stopped())?;
        loop {
            let result = answer.recv_timeout(Duration::from_millis(25));
            if self.stop.load(Ordering::Relaxed) {
                return Err(stopped());
            }
            match result {
                Ok(answer) => return Ok(Some(answer)),
                Err(std::sync::mpsc::RecvTimeoutError::Disconnected) => return Ok(None),
                Err(std::sync::mpsc::RecvTimeoutError::Timeout) => {}
            }
        }
    }
}

#[cfg(test)]
mod tests {
    use super::{
        DebugSettings, DebugAction, DebugMessage, DebugRun, Launch, Navigation, Shortcut, shortcut,
        start,
    };
    use ibis_doc_model::{Document, sheet_calc::sheet_of_slide};
    use ibis_vba::{DebugCallFrame, SourceRange};
    use std::{rc::Rc, sync::{Arc, atomic::AtomicBool}};
    use std::time::Duration;

    #[test]
    fn vba_debugger_navigates_to_each_paused_frame_without_advancing() {
        let (actions, commands) = std::sync::mpsc::channel();
        let mut run = DebugRun {
            actions,
            identity: Arc::new(()),
            paused: false,
            hover: Rc::default(),
            paused_module: None,
            paused_range: None,
            stack: Vec::new(),
            caller_locals: Vec::new(),
            paused_output: String::new(),
            stop: Arc::new(AtomicBool::new(false)),
            break_requested: Arc::new(AtomicBool::new(false)),
            watched: None,
            watch_options: None,
        };
        let range = |line| SourceRange {
            start: line as usize,
            end: line as usize + 1,
            line,
            column: 4,
        };
        run.remember_stop(
            Some("helper"),
            range(12),
            &[
                DebugCallFrame {
                    module: Some("entry".into()),
                    procedure: "main".into(),
                    call_site: None,
                },
                DebugCallFrame {
                    module: Some("helper".into()),
                    procedure: "outer".into(),
                    call_site: Some(range(2)),
                },
                DebugCallFrame {
                    module: Some("helper".into()),
                    procedure: "inner".into(),
                    call_site: Some(range(8)),
                },
            ],
        );
        let stack: Vec<_> = run.stack_menu().collect();
        let labels: Vec<_> = stack.iter().map(|(label, _)| label.as_str()).collect();
        assert_eq!(
            labels,
            ["helper.inner 12:4", "helper.outer 8:4", "entry.main 2:4"]
        );
        assert_eq!(run.location(stack[2].1), Some((Some("entry"), range(2))));
        assert_eq!(run.location(Navigation::Caller), run.location(stack[1].1));
        assert!(commands.try_recv().is_err());
        assert!(run.control(DebugAction::Continue));
        assert_eq!(run.stack_menu().count(), 0);
    }

    #[test]
    fn vba_debugger_evaluates_an_expression_without_resuming_the_frame() {
        let document = Document::new(ibis_formats::blank(ibis_formats::Kind::Workbook));
        let sheet = document.presentation().slides[0].id;
        let (mut run, updates) = start(
            document,
            sheet,
            None,
            "Sub Main()\nDim count As Long\ncount = 12\nDebug.Print count\nEnd Sub".into(),
            "Main".into(),
            DebugSettings::default(),
            Launch::RunToLine(None, 4),
        )
        .unwrap();
        let next = || updates.recv_timeout(Duration::from_secs(5)).unwrap();
        let DebugMessage::Paused {
            range,
            module,
            call_stack,
            ..
        } = next()
        else {
            panic!("expected the original paused procedure");
        };
        run.remember_stop(module.as_deref(), range, &call_stack);
        assert_eq!(range.line, 4);
        assert!(run.evaluate("? count + 5".into()));
        assert!(
            matches!(next(), DebugMessage::Expression { source, result: Ok(value) }
            if source == "? count + 5" && value == "17")
        );
        assert!(run.evaluate("Range(\"A1\").Value2".into()));
        assert!(matches!(
            next(),
            DebugMessage::Expression { result: Err(_), .. }
        ));
        assert_eq!(run.location(Navigation::Execution).unwrap().1.line, 4);
        assert!(run.control(DebugAction::Continue));
        assert!(matches!(next(), DebugMessage::Finished(Ok(output)) if output == "12"));
    }

    #[test]
    fn vba_debugger_set_next_uses_the_caret_within_shared_and_continued_lines() {
        let document = Document::new(ibis_formats::blank(ibis_formats::Kind::Workbook));
        let sheet = document.presentation().slides[0].id;
        let source = "Sub Main()\n    Dim value As Long\n    value = 1\n    value = 9: value = value + 5\n    value = _\n        value * 2\n    Debug.Print value\nEnd Sub";
        let (mut run, updates) = start(
            document, sheet, None, source.into(), "Main".into(),
            DebugSettings::default(), Launch::RunToLine(None, 3),
        ).unwrap();
        let next = || updates.recv_timeout(Duration::from_secs(5)).unwrap();
        assert!(matches!(next(), DebugMessage::Paused { range, .. } if range.line == 3));
        run.paused = true;
        assert!(run.control(DebugAction::SetNextStatementAt {
            offset: source.find("As Long").unwrap() + 3, line: 2,
        }));
        assert!(matches!(next(), DebugMessage::Paused { range, rejected_line: Some(2), .. }
            if range.line == 3));
        run.paused = true;
        assert!(run.control(DebugAction::SetNextStatementAt {
            offset: source.find("value + 5").unwrap() + 8, line: 4,
        }));
        assert!(matches!(next(), DebugMessage::Paused { range, rejected_line: None, .. }
            if range.start == source.find("value = value + 5").unwrap()));
        run.paused = true;
        assert!(run.control(DebugAction::StepInto));
        assert!(matches!(next(), DebugMessage::Paused { range, .. } if range.line == 5));
        run.paused = true;
        assert!(run.control(DebugAction::SetNextStatementAt {
            offset: source.find("value * 2").unwrap() + 8, line: 6,
        }));
        assert!(matches!(next(), DebugMessage::Paused { range, rejected_line: None, .. }
            if range.line == 5 && range.start == source.find("value = _").unwrap()));
        run.paused = true;
        assert!(run.control(DebugAction::Continue));
        assert!(matches!(next(), DebugMessage::Finished(Ok(value)) if value == "10"));
    }

    #[test]
    fn vba_debugger_previews_suspended_caller_locals_after_a_byref_write() {
        let document = Document::new(ibis_formats::blank(ibis_formats::Kind::Workbook));
        let sheet = document.presentation().slides[0].id;
        let source = "Sub Main()\nDim count As Long\ncount = 4\ntransient = \"ready\"\nUpdate count\nEnd Sub\nPrivate Sub Update(ByRef value As Long)\nvalue = value + 3\nDebug.Print value\nEnd Sub";
        let (mut run, updates) = start(
            document, sheet, None, source.into(), "Main".into(),
            DebugSettings::default(), Launch::RunToLine(None, 9),
        ).unwrap();
        let next = || updates.recv_timeout(Duration::from_secs(5)).unwrap();
        let DebugMessage::Paused { range, module, locals, call_stack, caller_locals, .. } = next() else {
            panic!("expected Update to pause after changing Main's local");
        };
        assert_eq!(range.line, 9);
        assert!(locals.iter().any(|local| local.name == "value" && local.value == "7"));
        let [(caller, false)] = caller_locals.as_slice() else {
            panic!("expected exactly one suspended caller: {caller_locals:?}");
        };
        assert!(caller.iter().any(|local| local.name == "count" && local.value == "7"));
        assert!(caller.iter().any(|local| local.name == "transient"));
        run.remember_stop(module.as_deref(), range, &call_stack);
        run.remember_frame_previews(caller_locals, "paused in Update");
        let preview = run.frame_preview(Navigation::Caller).unwrap();
        assert!(preview.contains("main 5:1") && preview.contains("count = 7"), "{preview}");
        assert_eq!(run.frame_preview(Navigation::Execution).as_deref(), Some("paused in Update"));
        assert!(run.control(DebugAction::Continue));
        assert!(run.frame_preview(Navigation::Caller).is_none());
        assert!(matches!(next(), DebugMessage::Finished(Ok(output)) if output == "7"));
    }

    #[test]
    fn vba_debugger_break_requests_pause_and_preserve_the_running_frame() {
        let document = Document::new(ibis_formats::blank(ibis_formats::Kind::Workbook));
        let sheet = document.presentation().slides[0].id;
        let source = "Sub Main()\nDim count As Long\ncount = 2\nMsgBox \"Ready\"\ncount = count + 3\nDebug.Print count\nEnd Sub";
        let (mut run, updates) = start(
            document,
            sheet,
            None,
            source.into(),
            "Main".into(),
            DebugSettings::default(),
            Launch::Continue,
        )
        .unwrap();
        let next = || updates.recv_timeout(Duration::from_secs(5)).unwrap();
        let DebugMessage::MessageBox { response, .. } = next() else {
            panic!("expected the running procedure to show its message box");
        };
        assert!(run.request_break());
        assert!(!run.request_break());
        response.send(ibis_vba::MessageBoxResult::Ok).unwrap();
        let DebugMessage::Paused { range, module, locals, call_stack, .. } = next() else {
            panic!("expected a pause before the next statement");
        };
        run.remember_stop(module.as_deref(), range, &call_stack);
        assert_eq!(range.line, 5);
        assert!(locals.iter().any(|local| local.name == "count" && local.value == "2"));
        assert!(!run.request_break());
        assert!(run.control(DebugAction::Continue));
        assert!(matches!(next(), DebugMessage::Finished(Ok(output)) if output == "5"));
    }

    #[test]
    fn vba_debugger_refreshes_expression_watches_only_in_the_selected_procedure() {
        let document = Document::new(ibis_formats::blank(ibis_formats::Kind::Workbook));
        let sheet = document.presentation().slides[0].id;
        let code = "Sub Main()\nDim n As Long\nn = 2\nHelper\nn = 7\nDebug.Print n\nn = 9\nDebug.Print n\nEnd Sub\nSub Helper()\nDim n As Long\nDebug.Print n\nEnd Sub";
        let breaks = DebugSettings::default();
        breaks
            .lock()
            .unwrap()
            .insert(String::new(), [4, 6, 8, 12].into());
        let (mut run, updates) = start(
            document,
            sheet,
            None,
            code.into(),
            "Main".into(),
            breaks,
            Launch::Continue,
        )
        .unwrap();
        let next = || updates.recv_timeout(Duration::from_secs(5)).unwrap();
        for line in [4, 12, 6, 8] {
            let DebugMessage::Paused {
                range,
                module,
                call_stack,
                watch,
                ..
            } = next()
            else {
                panic!("expected breakpoint {line}");
            };
            assert_eq!(range.line, line);
            run.remember_stop(module.as_deref(), range, &call_stack);
            if line == 6 {
                assert_eq!(watch.expressions, [("n + 1".into(), Ok("8".into()))]);
            } else {
                assert!(watch.expressions.is_empty());
            }
            if line == 4 || line == 6 {
                assert!(run.toggle_expression_watch("n + 1".into()));
                let DebugMessage::Expression {
                    result: Ok(value), ..
                } = next()
                else {
                    panic!("expected expression watch feedback");
                };
                if line == 4 {
                    assert_eq!(value, "3");
                    assert!(run.toggle_expression_watch("Helper()".into()));
                    assert!(matches!(
                        next(),
                        DebugMessage::Expression { result: Err(_), .. }
                    ));
                }
            }
            assert!(run.control(DebugAction::Continue));
        }
        assert!(matches!(next(), DebugMessage::Finished(Ok(output)) if output == "0\n7\n9"));
    }

    #[test]
    fn vba_debugger_break_watch_persists_across_calls_and_ignores_other_procedures() {
        let document = Document::new(ibis_formats::blank(ibis_formats::Kind::Workbook));
        let sheet = document.presentation().slides[0].id;
        let code = r#"Sub Main()
Probe
Probe
End Sub
Sub Probe()
Dim n As Long
n = 0
Helper
n = 1
Debug.Print n
Debug.Print n
n = 0
n = 1
Debug.Print n
End Sub
Sub Helper()
Dim n As Long
n = 1
Debug.Print 9
End Sub"#;
        let (mut run, updates) = start(
            document, sheet, None, code.into(), "Main".into(), DebugSettings::default(),
            Launch::RunToLine(None, 7),
        ).unwrap();
        let next = || updates.recv_timeout(Duration::from_secs(5)).unwrap();
        let DebugMessage::Paused { range, module, call_stack, .. } = next() else {
            panic!("expected to enter Probe");
        };
        assert_eq!(range.line, 7);
        run.remember_stop(module.as_deref(), range, &call_stack);
        assert!(run.toggle_break_watch("Helper()".into(), false));
        assert!(matches!(next(), DebugMessage::Expression { result: Err(_), .. }));
        let expression = "n = 1";
        assert!(run.toggle_break_watch(expression.into(), false));
        assert!(matches!(next(), DebugMessage::Expression { result: Ok(_), .. }));
        assert!(run.control(DebugAction::Continue));
        for line in [10, 11, 12, 14, 10, 11, 12, 14] {
            let DebugMessage::Paused { range, module, procedure, call_stack, watch, .. } = next() else {
                panic!("expected a true condition");
            };
            assert_eq!((procedure.as_str(), range.line), ("probe", line));
            assert_eq!(watch.condition, Some((expression.into(), Ok(()))));
            run.remember_stop(module.as_deref(), range, &call_stack);
            assert!(run.control(DebugAction::Continue));
        }
        assert!(matches!(next(), DebugMessage::Finished(Ok(output)) if output == "9\n1\n1\n1\n9\n1\n1\n1"));
    }

    #[test]
    fn vba_debugger_change_watch_keeps_distinct_baselines_for_calls() {
        let document = Document::new(ibis_formats::blank(ibis_formats::Kind::Workbook));
        let sheet = document.presentation().slides[0].id;
        let code = r#"Sub Main()
Probe
Probe
End Sub
Sub Probe()
Dim label As String
label = "first"
label = "first"
label = "second"
label = "second"
Debug.Print label
End Sub"#;
        let (mut run, updates) = start(
            document, sheet, None, code.into(), "Main".into(), DebugSettings::default(),
            Launch::RunToLine(None, 7),
        ).unwrap();
        let next = || updates.recv_timeout(Duration::from_secs(5)).unwrap();
        let DebugMessage::Paused { range, module, call_stack, .. } = next() else {
            panic!("expected to enter Probe");
        };
        run.remember_stop(module.as_deref(), range, &call_stack);
        let expression = "label";
        assert!(run.toggle_break_watch(expression.into(), true));
        assert!(matches!(next(), DebugMessage::Expression { result: Ok(_), .. }));
        assert!(run.control(DebugAction::Continue));
        for line in [8, 10, 8, 10] {
            let DebugMessage::Paused { range, module, call_stack, watch, .. } = next() else {
                panic!("expected a changed value");
            };
            assert_eq!(range.line, line);
            assert_eq!(watch.condition, Some((expression.into(), Ok(()))));
            run.remember_stop(module.as_deref(), range, &call_stack);
            assert!(run.control(DebugAction::Continue));
        }
        assert!(matches!(next(), DebugMessage::Finished(Ok(output)) if output == "second\nsecond"));
    }

    #[test]
    fn vba_debugger_restores_project_watches_between_runs() {
        let document = Document::new(ibis_formats::blank(ibis_formats::Kind::Workbook));
        let sheet = document.presentation().slides[0].id;
        let settings = DebugSettings::default();
        let code = "Sub Main()\nDim n As Long\nn = 2\nDebug.Print n\nEnd Sub";
        let launch = |settings, mode| {
            start(document.clone(), sheet, None, code.into(), "Main".into(), settings, mode)
                .unwrap()
        };
        let (mut run, updates) = launch(settings.clone(), Launch::RunToLine(None, 3));
        let next = || updates.recv_timeout(Duration::from_secs(5)).unwrap();
        let DebugMessage::Paused { range, module, call_stack, .. } = next() else {
            panic!("expected Run To Cursor to pause");
        };
        run.remember_stop(module.as_deref(), range, &call_stack);
        assert!(run.toggle_expression_watch("n + 1".into()));
        assert!(matches!(next(), DebugMessage::Expression { result: Ok(_), .. }));
        assert!(run.toggle_break_watch("n".into(), true));
        assert!(matches!(next(), DebugMessage::Expression { result: Ok(_), .. }));
        assert!(run.control(DebugAction::Stop));
        assert!(matches!(next(), DebugMessage::Finished(_)));

        let (mut run, updates) = launch(settings.clone(), Launch::Continue);
        let next = || updates.recv_timeout(Duration::from_secs(5)).unwrap();
        let DebugMessage::Paused { range, module, call_stack, watch, .. } = next() else {
            panic!("expected a restored watch to pause");
        };
        assert_eq!(range.line, 4);
        assert_eq!(watch.condition, Some(("n".into(), Ok(()))));
        assert_eq!(watch.expressions, [("n".into(), Ok("2".into())), ("n + 1".into(), Ok("3".into()))]);
        run.remember_stop(module.as_deref(), range, &call_stack);
        assert!(run.toggle_break_watch("n".into(), true));
        assert!(matches!(next(), DebugMessage::Expression { result: Ok(_), .. }));
        assert!(run.control(DebugAction::Continue));
        assert!(matches!(next(), DebugMessage::Finished(Ok(output)) if output == "2"));

        for project in [settings, DebugSettings::default()] {
            let (_run, updates) = launch(project, Launch::Continue);
            assert!(matches!(
                updates.recv_timeout(Duration::from_secs(5)).unwrap(),
                DebugMessage::Finished(Ok(output)) if output == "2"
            ));
        }
    }

    #[test]
    fn vba_debugger_runs_until_a_boolean_condition_matches_its_original_frame() {
        let document = Document::new(ibis_formats::blank(ibis_formats::Kind::Workbook));
        let sheet = document.presentation().slides[0].id;
        let code = r#"Sub Main()
Dim count As Long
Debug.Print count
Helper
count = 1
count = 2
Debug.Print count
count = 3
Debug.Print count
End Sub
Sub Helper()
Dim count As Long
count = 2
Debug.Print count + 10
End Sub"#;
        let (mut run, updates) = start(
            document,
            sheet,
            None,
            code.into(),
            "Main".into(),
            DebugSettings::default(),
            Launch::RunToLine(None, 3),
        )
        .unwrap();
        let next = || updates.recv_timeout(Duration::from_secs(5)).unwrap();
        let DebugMessage::Paused {
            range,
            module,
            call_stack,
            ..
        } = next()
        else {
            panic!("expected a paused procedure");
        };
        run.remember_stop(module.as_deref(), range, &call_stack);
        for invalid in [r#""text""#, "Helper()", "3 +"] {
            assert!(run.run_until(invalid.into(), false));
            assert!(
                matches!(next(), DebugMessage::ConditionRejected { source, .. } if source == invalid)
            );
            run.paused = true;
        }
        assert!(run.run_until("count * (count - 1)".into(), false));
        assert!(!run.paused);
        let DebugMessage::Paused {
            range,
            procedure,
            module,
            call_stack,
            watch,
            ..
        } = next()
        else {
            panic!("expected the condition to pause the procedure");
        };
        assert_eq!(range.line, 7);
        assert_eq!(procedure, "main");
        assert_eq!(watch.condition, Some(("count * (count - 1)".into(), Ok(()))));
        run.remember_stop(module.as_deref(), range, &call_stack);
        assert!(run.control(DebugAction::Continue));
        assert!(matches!(next(), DebugMessage::Finished(Ok(output)) if output == "0\n12\n2\n3"));
    }

    #[test]
    fn breaks_when_a_scalar_expression_changes_in_the_paused_frame() {
        let source = "Sub Main()\nDim values(1 To 2) As Long\nvalues(1) = 10\nCall Helper\nvalues(2) = 4\nDebug.Print values(2)\nEnd Sub\nSub Helper()\nDim values(1 To 2) As Long\nvalues(2) = 10\nEnd Sub";
        let document = Document::new(ibis_formats::blank(ibis_formats::Kind::Workbook));
        let sheet = document.presentation().slides[0].id;
        let (mut run, updates) = start(
            document,
            sheet,
            None,
            source.into(),
            "Main".into(),
            DebugSettings::default(),
            Launch::RunToLine(None, 4),
        ).unwrap();
        let next = || updates.recv_timeout(Duration::from_secs(5)).unwrap();
        let DebugMessage::Paused { range, module, call_stack, .. } = next() else {
            panic!("expected a pause before calling Helper");
        };
        run.remember_stop(module.as_deref(), range, &call_stack);
        assert!(run.run_until("Helper()".into(), true));
        assert!(matches!(next(), DebugMessage::ConditionRejected { .. }));
        run.paused = true;
        let expression = "values(1) + values(2)";
        assert!(run.run_until(expression.into(), true));
        let DebugMessage::Paused { range, procedure, watch, .. } = next() else {
            panic!("expected a pause after the expression changed");
        };
        assert_eq!(range.line, 6);
        assert_eq!(procedure, "main");
        assert!(matches!(watch.condition, Some((source, Ok(()))) if source == expression));
        run.paused = true;
        assert!(run.control(DebugAction::Continue));
        assert!(matches!(next(), DebugMessage::Finished(Ok(_))));
    }

    #[test]
    fn vba_debugger_inspects_record_array_elements_and_bounds() {
        let document = Document::new(ibis_formats::blank(ibis_formats::Kind::Workbook));
        let sheet = document.presentation().slides[0].id;
        let source = "Private Type RowInfo\nAmounts(-1 To 1, 2 To 3) As Long\nEnd Type\nSub Main()\nDim row As RowInfo\nrow.Amounts(-1, 3) = 9\nDebug.Print row.Amounts(-1, 3)\nEnd Sub";
        let (mut run, updates) = start(
            document, sheet, None, source.into(), "Main".into(),
            DebugSettings::default(), Launch::RunToLine(None, 7),
        ).unwrap();
        let next = || updates.recv_timeout(Duration::from_secs(5)).unwrap();
        let DebugMessage::Paused { range, module, call_stack, .. } = next() else {
            panic!("expected the record array to be initialized before inspecting it");
        };
        run.remember_stop(module.as_deref(), range, &call_stack);
        for (expression, expected) in [
            ("row.Amounts(-1, 3)", "9"),
            ("VBA.IsNumeric(row.Amounts(-1, 3))", "True"),
            (r#"IsNumeric("42")"#, "True"),
            (r#"IsNumeric("x42")"#, "False"),
            ("IsDate(row.Amounts(1, 2))", "False"),
            ("IsNumeric(#12/31/2020#)", "False"),
            ("VBA.IsDate(#12/31/2020#)", "True"),
            (r#"IsDate("2020-02-29")"#, "True"),
            (r#"IsDate("2021-02-29")"#, "False"),
            ("row.Amounts(1, 2)", "0"),
            ("LBound(row.Amounts)", "-1"),
            ("VBA.UBound(row.Amounts, 2)", "3"),
        ] {
            assert!(run.evaluate(expression.into()));
            let message = next();
            assert!(matches!(&message, DebugMessage::Expression { result: Ok(value), .. }
                if value == expected), "{expression}: {message:?}");
        }
        for expression in ["row.Amounts", "row.Amounts(-2, 3)", "UBound(row.Amounts, 3)"] {
            assert!(run.evaluate(expression.into()));
            let message = next();
            assert!(matches!(message, DebugMessage::Expression { result: Err(_), .. }), "{expression}: {message:?}");
        }
        assert!(run.control(DebugAction::Continue));
        assert!(matches!(next(), DebugMessage::Finished(Ok(value)) if value == "9"));
    }

    #[test]
    fn debugger_reads_nested_record_fields_without_invoking_a_property() {
        let document = Document::new(ibis_formats::blank(ibis_formats::Kind::Workbook));
        let sheet = document.presentation().slides[0].id;
        let source = r#"Private Type Detail
    Count As Long
End Type
Private Type RowInfo
    Item As Detail
End Type
Sub Main()
    Dim row As RowInfo
    Dim rows(1 To 2) As RowInfo
    row.Item.Count = 3
    rows(1).Item.Count = 20
    rows(1).Item.Count = 21
    Debug.Print row.Item.Count + rows(1).Item.Count
End Sub"#;
        let (mut run, updates) = start(
            document, sheet, None, source.into(), "Main".into(),
            DebugSettings::default(), Launch::RunToLine(None, 12),
        ).unwrap();
        let next = || updates.recv_timeout(Duration::from_secs(5)).unwrap();
        let DebugMessage::Paused { range, module, call_stack, .. } = next() else {
            panic!("expected a pause before changing the record field");
        };
        run.remember_stop(module.as_deref(), range, &call_stack);
        let expression = "row.Item.Count + rows(1).Item.Count";
        assert!(run.evaluate(expression.into()));
        assert!(matches!(next(), DebugMessage::Expression { result: Ok(value), .. } if value == "23"));
        assert!(run.evaluate("row.Unknown".into()));
        assert!(matches!(next(), DebugMessage::Expression { result: Err(_), .. }));
        assert!(run.run_until(expression.into(), true));
        let DebugMessage::Paused { range, module, call_stack, watch, .. } = next() else {
            panic!("expected a pause after changing the record field");
        };
        assert_eq!(range.line, 13);
        assert_eq!(watch.condition, Some((expression.into(), Ok(()))));
        run.remember_stop(module.as_deref(), range, &call_stack);
        assert!(run.control(DebugAction::Continue));
        assert!(matches!(next(), DebugMessage::Finished(Ok(value)) if value == "24"));
    }

    #[test]
    fn vba_debugger_reports_a_runtime_condition_error_without_aborting_the_macro() {
        let document = Document::new(ibis_formats::blank(ibis_formats::Kind::Workbook));
        let sheet = document.presentation().slides[0].id;
        let code = "Sub Main()\nDim counts() As Long\nReDim counts(1)\nDebug.Print counts(1)\nReDim counts(0)\nDebug.Print 42\nEnd Sub";
        let (mut run, updates) = start(
            document,
            sheet,
            None,
            code.into(),
            "Main".into(),
            DebugSettings::default(),
            Launch::RunToLine(None, 4),
        )
        .unwrap();
        let next = || updates.recv_timeout(Duration::from_secs(5)).unwrap();
        let DebugMessage::Paused {
            range,
            module,
            call_stack,
            ..
        } = next()
        else {
            panic!("expected a paused procedure");
        };
        run.remember_stop(module.as_deref(), range, &call_stack);
        assert!(run.run_until("counts(1) = 2".into(), false));
        let DebugMessage::Paused {
            range,
            module,
            call_stack,
            watch,
            ..
        } = next()
        else {
            panic!("expected failed condition evaluation to pause the procedure");
        };
        assert_eq!(range.line, 6);
        assert!(
            matches!(watch.condition, Some((source, Err(error))) if source == "counts(1) = 2" && error.starts_with("VBA error 9"))
        );
        run.remember_stop(module.as_deref(), range, &call_stack);
        assert!(run.control(DebugAction::Continue));
        assert!(matches!(next(), DebugMessage::Finished(Ok(output)) if output == "0\n42"));
    }

    #[test]
    fn vba_debugger_inspects_local_array_elements_without_calls_or_side_effects() {
        let document = Document::new(ibis_formats::blank(ibis_formats::Kind::Workbook));
        let sheet = document.presentation().slides[0].id;
        let code = "Sub Main()\nDim values(-2 To -1, 5 To 6) As Integer\nDim item As Variant, absent As Object, live As Object, grid As Variant\nitem = Array(42)\ngrid = Array(Array(1, 9), Array(7))\nSet live = ActiveSheet\nvalues(-2, 6) = 9\nDebug.Print values(-2, 6)\nEnd Sub\nFunction SideEffect() As Long\nDebug.Print 99\nSideEffect = -2\nEnd Function";
        let (mut run, updates) = start(
            document,
            sheet,
            None,
            code.into(),
            "Main".into(),
            DebugSettings::default(),
            Launch::RunToLine(None, 8),
        )
        .unwrap();
        let next = || updates.recv_timeout(Duration::from_secs(5)).unwrap();
        let DebugMessage::Paused {
            range,
            module,
            call_stack,
            ..
        } = next()
        else {
            panic!("expected a paused procedure");
        };
        run.remember_stop(module.as_deref(), range, &call_stack);
        for (expression, expected) in [
            ("values(-1 - 1, 6) + item(0)", "51"),
            ("values(-1, 5)", "0"),
            ("LBound(values)", "-2"),
            ("VBA.UBound(values, 1 + 1)", "6"),
            ("values(LBound(values), UBound(values, 2))", "9"),
            ("UBound(item)", "0"),
            ("VBA.TypeName(values)", "\"Integer()\""),
            ("VarType(values)", "8194"),
            ("IsArray(item)", "True"),
            ("IsObject(item)", "False"),
            ("VBA.IsObject(absent)", "True"),
            ("TypeName(absent)", "\"Nothing\""),
            ("IsObject(live)", "True"),
            ("live Is Nothing", "False"),
            ("live Is live", "True"),
            ("absent Is Nothing", "True"),
            ("IsArray(grid(0))", "True"),
            ("UBound(grid(0))", "1"),
            ("grid(0)(UBound(grid(0))) + grid(1)(0)", "16"),
            ("IsArray(item(0))", "False"),
            ("IsEmpty(Empty)", "True"),
            ("IsNull(Null)", "True"),
            ("IsMissing(Empty)", "False"),
            ("VBA.IsError(1 + 2)", "False"),
        ] {
            assert!(run.evaluate(expression.into()));
            assert!(
                matches!(next(), DebugMessage::Expression { result: Ok(value), .. } if value == expected)
            );
        }
        for expression in ["values(-2)", "values(0, 6)", "UBound(values, 0)", "LBound(values, 3)"] {
            assert!(run.evaluate(expression.into()));
            assert!(
                matches!(next(), DebugMessage::Expression { result: Err(error), .. } if error.starts_with("VBA error 9"))
            );
        }
        for expression in ["grid(0)(2)", "grid(0)(SideEffect())", "grid(1)", "item Is Nothing", "live.Name Is Nothing", "VarType(live)", "IsObject(SideEffect())", "IsArray(SideEffect())", "TypeName(item(0), 1)", "VarType(Unknown)"] {
            assert!(run.evaluate(expression.into()));
            assert!(matches!(next(), DebugMessage::Expression { result: Err(_), .. }));
        }
        assert!(run.evaluate("values(SideEffect(), 6)".into()));
        assert!(matches!(
            next(),
            DebugMessage::Expression { result: Err(_), .. }
        ));
        assert!(run.evaluate("LBound(values, SideEffect())".into()));
        assert!(matches!(
            next(),
            DebugMessage::Expression { result: Err(_), .. }
        ));
        assert!(run.control(DebugAction::Continue));
        assert!(matches!(next(), DebugMessage::Finished(Ok(output)) if output == "9"));
    }

    #[test]
    fn vba_debugger_watch_uses_the_paused_value_and_ignores_equal_writes() {
        let workbook = Document::new(ibis_formats::blank(ibis_formats::Kind::Workbook));
        let sheet = workbook.presentation().slides[0].id;
        let source = "Sub Main()\nDim count As Long\ncount = 1\ncount = 1\ncount = 2\nDebug.Print count\nEnd Sub";
        let (mut run, updates) = start(
            workbook,
            sheet,
            None,
            source.into(),
            "Main".into(),
            DebugSettings::default(),
            Launch::RunToLine(None, 3),
        )
        .unwrap();
        for (line, changed) in [(3, None), (4, Some("count")), (6, Some("count"))] {
            let DebugMessage::Paused {
                range,
                module,
                locals,
                call_stack,
                watch,
                ..
            } = updates.recv_timeout(Duration::from_secs(5)).unwrap()
            else {
                panic!("expected a pause on line {line}");
            };
            assert_eq!(range.line, line);
            assert_eq!(watch.changed.as_deref(), changed);
            run.remember_stop(module.as_deref(), range, &call_stack);
            run.remember_watch_options(&watch, &locals);
            if line == 3 {
                assert!(!run.set_watch(Some("missing".into())));
                assert!(run.set_watch(Some("count".into())));
            } else if line == 6 {
                assert!(run.set_watch(None));
            }
            assert!(run.control(DebugAction::Continue));
        }
        assert!(
            matches!(updates.recv_timeout(Duration::from_secs(5)).unwrap(), DebugMessage::Finished(Ok(output)) if output == "2")
        );
    }

    #[test]
    fn vba_draft_debugger_steps_and_reads_writes_in_an_isolated_workbook() {
        let document = Document::new(ibis_formats::blank(ibis_formats::Kind::Workbook));
        let sheet = document.presentation().slides[0].id;
        let breakpoints = DebugSettings::default();
        breakpoints
            .lock()
            .unwrap()
            .entry(String::new())
            .or_default()
            .insert(5);
        let (mut run, updates) = start(
            Document::new(document.presentation().clone()),
            sheet,
            None,
            "Sub Main()\nDim n As Long\nn = 42\nRange(\"A1\") = n\nDebug.Print Range(\"A1\").Value2\nEnd Sub".into(),
            "Main".into(),
            breakpoints,
            Launch::Step,
        ).unwrap();
        let next = || updates.recv_timeout(Duration::from_secs(5)).unwrap();
        assert!(matches!(next(), DebugMessage::Paused { range, .. } if range.line == 2));
        run.paused = true;
        assert!(run.control(DebugAction::Continue));
        let DebugMessage::Paused { range, locals, .. } = next() else {
            panic!("Expected a breakpoint")
        };
        assert_eq!(range.line, 5);
        assert_eq!(locals[0].value, "42");
        run.set_paused(true);
        assert!(run.hover.borrow().visible);
        assert!(run.control(DebugAction::StepOver));
        assert!(!run.hover.borrow().visible);
        assert!(matches!(next(), DebugMessage::Finished(Ok(value)) if value == "42"));
        let original = sheet_of_slide(document.presentation().slide(sheet).unwrap()).unwrap();
        assert!(original.cell(0, 0).is_none());
        assert_eq!(document.undo_len(), 0);
    }

    #[test]
    fn vba_debugger_input_box_confirm_and_cancel_stay_in_the_workbook_copy() {
        let document = Document::new(ibis_formats::blank(ibis_formats::Kind::Workbook));
        let sheet = document.presentation().slides[0].id;
        let (_run, updates) = start(
            Document::new(document.presentation().clone()),
            sheet,
            None,
            "Sub Main()\nRange(\"A1\") = InputBox(\"Name\", \"Title\", \"Default\")\nDebug.Print Range(\"A1\").Value2\nDebug.Print Len(InputBox(\"Cancel this\"))\nEnd Sub".into(),
            "Main".into(),
            DebugSettings::default(),
            Launch::Continue,
        )
        .unwrap();
        let next = || updates.recv_timeout(Duration::from_secs(5)).unwrap();
        let DebugMessage::InputBox {
            request,
            response,
            select_range,
        } = next()
        else {
            panic!("Expected a request to confirm");
        };
        assert!(!select_range);
        assert_eq!(request.prompt, "Name");
        assert_eq!(request.title.as_deref(), Some("Title"));
        assert_eq!(request.default_text, "Default");
        response.send(Some("Confirmed".into())).unwrap();
        let DebugMessage::InputBox {
            request, response, ..
        } = next()
        else {
            panic!("Expected a request to cancel");
        };
        assert_eq!(request.prompt, "Cancel this");
        response.send(None).unwrap();
        assert!(matches!(next(), DebugMessage::Finished(Ok(value)) if value == "Confirmed\n0"));
        let original = sheet_of_slide(document.presentation().slide(sheet).unwrap()).unwrap();
        assert!(original.cell(0, 0).is_none());
        assert_eq!(document.undo_len(), 0);
    }

    #[test]
    fn vba_debugger_msgbox_replies_and_stops_without_modifying_the_original() {
        use ibis_vba::MessageBoxResult;

        let document = Document::new(ibis_formats::blank(ibis_formats::Kind::Workbook));
        let sheet = document.presentation().slides[0].id;
        let (_run, updates) = start(
            Document::new(document.presentation().clone()),
            sheet,
            None,
            r#"Sub Main()
Range("A1").Value = MsgBox("Decide", vbYesNo Or vbQuestion Or vbDefaultButton2, "Test")
Debug.Print Range("A1").Value2
Debug.Print MsgBox("Cancel?", vbOKCancel)
On Error Resume Next
MsgBox "Unsupported", vbSystemModal
Debug.Print Err.Number
End Sub"#
                .into(),
            "Main".into(),
            DebugSettings::default(),
            Launch::Continue,
        )
        .unwrap();
        let next = || updates.recv_timeout(Duration::from_secs(5)).unwrap();
        let DebugMessage::MessageBox {
            request, response, ..
        } = next()
        else {
            panic!("Expected Yes/No message box");
        };
        assert_eq!(request.prompt, "Decide");
        assert_eq!(request.title.as_deref(), Some("Test"));
        assert_eq!(request.style, 4 | 32 | 256);
        response.send(MessageBoxResult::No).unwrap();
        let DebugMessage::MessageBox {
            request, response, ..
        } = next()
        else {
            panic!("Expected message box with Cancel");
        };
        assert_eq!(request.prompt, "Cancel?");
        response.send(MessageBoxResult::Cancel).unwrap();
        assert!(matches!(next(), DebugMessage::Finished(Ok(output)) if output == "7\n2\n5"));
        let original = sheet_of_slide(document.presentation().slide(sheet).unwrap()).unwrap();
        assert!(original.cell(0, 0).is_none());
        assert_eq!(document.undo_len(), 0);

        let (mut run, updates) = start(
            Document::new(document.presentation().clone()),
            sheet,
            None,
            "Sub Main()\nOn Error Resume Next\nMsgBox \"Waiting\"\nEnd Sub".into(),
            "Main".into(),
            DebugSettings::default(),
            Launch::Continue,
        )
        .unwrap();
        let next = || updates.recv_timeout(Duration::from_secs(5)).unwrap();
        let DebugMessage::MessageBox { response, .. } = next() else {
            panic!("Expected the pending message box before stopping");
        };
        assert!(run.control(DebugAction::Stop));
        assert!(
            matches!(next(), DebugMessage::Finished(Err(error)) if error.contains("Execution stopped by the debugger"))
        );
        assert!(response.send(MessageBoxResult::Ok).is_err());
    }

    #[test]
    fn vba_file_dialogs_return_chosen_paths_or_false_on_cancel() {
        use crate::vba_host::file_dialog::FileDialogKind;
        use std::path::PathBuf;

        let folder = tempfile::tempdir().unwrap();
        let mut document = Document::new(ibis_formats::blank(ibis_formats::Kind::Workbook));
        document.set_file(Some(folder.path().join("Book.xlsm").to_string_lossy().into_owned()));
        let sheet = document.presentation().slides[0].id;
        let (_run, updates) = start(
            document,
            sheet,
            None,
            r#"Sub Main()
Dim chosen As Variant, item As Variant, savedFilter As Object, picker As Object
chosen = Application.GetOpenFilename("Excel Files (*.xls*),*.xls*,Text,*.txt", 2, "Pick", "Import")
Debug.Print chosen
chosen = Application.GetOpenFilename(MultiSelect:=True)
Debug.Print LBound(chosen), UBound(chosen), chosen(2)
Debug.Print Application.GetOpenFilename() = False
Debug.Print Application.GetSaveAsFilename(InitialFileName:="Report.xlsx", FileFilter:="Workbook,*.xlsx")
Set picker = Application.FileDialog(msoFileDialogFilePicker)
With picker
    Debug.Print .Filters.Count, .FilterIndex
    .Title = "Choose data"
    .AllowMultiSelect = True
    .Filters.Clear
    .Filters.Add "CSV", "*.csv"
    Set savedFilter = .Filters.Item(1)
    .Filters.Add "Text", "*.txt", 1
    Debug.Print savedFilter.Description, .Filters(1).Description
    .Filters.Delete 1
    Debug.Print .Filters.Count, .Filters(1).Description, .Filters(1).Extensions
    Debug.Print .Show, .SelectedItems.Count
    For Each item In .SelectedItems
        Debug.Print item
    Next
    Debug.Print .SelectedItems(1)
    .Filters.Delete 1
    Debug.Print savedFilter.Description
End With
With Application.FileDialog(msoFileDialogFolderPicker)
    Debug.Print .Show, .SelectedItems.Count
    On Error Resume Next
    .AllowMultiSelect = True
    Debug.Print picker.DialogType, .AllowMultiSelect, Err.Number
End With
Err.Clear
chosen = Application.GetOpenFilename()
Debug.Print Err.Number
End Sub"#
                .into(),
            "Main".into(),
            DebugSettings::default(),
            Launch::Continue,
        )
        .unwrap();
        let next = || updates.recv_timeout(Duration::from_secs(5)).unwrap();
        let answer = |expected: FileDialogKind, check: &dyn Fn(&crate::vba_host::file_dialog::FileDialogRequest), paths: Option<Vec<&str>>| {
            let message = next();
            let DebugMessage::FileDialog { request, response } = message else {
                if let DebugMessage::Finished(result) = message { panic!("Expected a file dialog: {result:?}") }
                panic!("Expected a file dialog");
            };
            assert_eq!(request.kind, expected);
            check(&request);
            response.send(Ok(paths.map(|paths| paths.into_iter().map(PathBuf::from).collect()))).unwrap();
        };
        answer(FileDialogKind::Open, &|request| {
            assert_eq!(request.title.as_deref(), Some("Pick"));
            assert_eq!(request.button.as_deref(), Some("Import"));
            assert_eq!(request.extensions(), ["txt"]);
            assert!(!request.multiple);
            assert_eq!(request.directory.as_deref(), Some(folder.path()));
        }, Some(vec!["/data/a.txt"]));
        answer(FileDialogKind::Open, &|request| assert!(request.multiple), Some(vec!["/data/1.xlsx", "/data/2.xlsx"]));
        answer(FileDialogKind::Open, &|_| {}, None);
        answer(FileDialogKind::Save, &|request| {
            assert_eq!(request.suggested_name.as_deref(), Some("Report.xlsx"));
            assert_eq!(request.extensions(), ["xlsx"]);
        }, Some(vec!["/data/Report.xlsx"]));
        answer(FileDialogKind::Open, &|request| {
            assert_eq!(request.title.as_deref(), Some("Choose data"));
            assert!(request.multiple);
            assert_eq!(request.extensions(), ["csv"]);
        }, Some(vec!["/data/x.csv", "/data/y.csv"]));
        answer(FileDialogKind::Folder, &|_| {}, None);
        let DebugMessage::FileDialog { response, .. } = next() else { panic!("Expected file chooser") };
        response.send(Err("Platform dialog failed".into())).unwrap();
        let DebugMessage::Finished(Ok(output)) = next() else { panic!("Expected the macro to finish") };
        assert_eq!(
            output,
            "/data/a.txt\n1\t2\t/data/2.xlsx\nTrue\n/data/Report.xlsx\n0\t0\nCSV\tText\n1\tCSV\t*.csv\n-1\t2\n/data/x.csv\n/data/y.csv\n/data/x.csv\nCSV\n0\t0\n4\tFalse\t0\n1004",
        );
    }

    #[test]
    fn vba_application_input_box_checks_type_retries_and_returns_false_on_cancel() {
        let document = Document::new(ibis_formats::blank(ibis_formats::Kind::Workbook));
        let sheet = document.presentation().slides[0].id;
        let (_run, updates) = start(
            document,
            sheet,
            None,
            r#"Sub Main()
Dim chosen As Range
Dim items As Variant
Debug.Print VarType(Application.InputBox("Text", Type:=2))
Debug.Print Application.InputBox(Type:=1 + 4, Prompt:="Numeric or logical")
Debug.Print Application.InputBox("Formula", Type:=0)
Debug.Print IsError(Application.InputBox("Error value", Type:=16))
items = Application.InputBox("Array values", Type:=64)
Debug.Print items(1, 1), items(2, 2)
Set chosen = Application.InputBox("Range", Default:=Range("A2:B3"), Type:=8)
Debug.Print chosen.Address
Debug.Print VarType(Application.InputBox("Cancel"))
Debug.Print IsError(Application.InputBox(String(256, "a")))
End Sub"#
                .into(),
            "Main".into(),
            DebugSettings::default(),
            Launch::Continue,
        )
        .unwrap();
        let next = || updates.recv_timeout(Duration::from_secs(5)).unwrap();
        for (prompt, initial, answer) in [
            ("Text", "", Some("12")),
            ("Numeric or logical", "", Some("invalid")),
            ("Numeric or logical", "invalid", Some("True")),
            ("Formula", "", Some("=2+3")),
            ("Error value", "", Some("#N/A")),
            ("Array values", "", Some("{-2,\"red\";#N/A,TRUE}")),
            ("Range", "$A$2:$B$3", Some("Sheet1!$B$2:$C$4")),
            ("Cancel", "", None),
        ] {
            let DebugMessage::InputBox {
                request,
                response,
                select_range,
            } = next()
            else {
                panic!("Expected an Application.InputBox request for {prompt}");
            };
            assert_eq!(select_range, prompt == "Range");
            assert!(request.prompt.ends_with(prompt));
            assert_eq!(request.title.as_deref(), Some("Input"));
            assert_eq!(request.default_text, initial);
            response.send(answer.map(str::to_owned)).unwrap();
        }
        assert!(matches!(
            next(),
            DebugMessage::Finished(Ok(output))
                if output == "8\nTrue\n=2+3\nTrue\n-2\tTrue\n$B$2:$C$4\n11\nTrue"
        ));
    }

    #[test]
    fn vba_debugger_input_box_wait_ends_when_stopped_or_dropped() {
        for explicit_stop in [true, false] {
            let document = Document::new(ibis_formats::blank(ibis_formats::Kind::Workbook));
            let sheet = document.presentation().slides[0].id;
            let (mut run, updates) = start(
                document,
                sheet,
                None,
                "Sub Main()\nOn Error Resume Next\nRange(\"A1\") = 42\nDebug.Print InputBox(\"Wait\")\nEnd Sub".into(),
                "Main".into(),
                DebugSettings::default(),
                Launch::Continue,
            )
            .unwrap();
            let next = || updates.recv_timeout(Duration::from_secs(5)).unwrap();
            let DebugMessage::InputBox { response, .. } = next() else {
                panic!("Expected a request before stopping");
            };
            if explicit_stop {
                assert!(run.control(DebugAction::Stop));
                assert!(
                    matches!(next(), DebugMessage::Finished(Err(error)) if error.contains("Execution stopped by the debugger"))
                );
            } else {
                drop(run);
                assert!(
                    matches!(next(), DebugMessage::Finished(Err(error)) if error.contains("Execution stopped by the debugger"))
                );
            }
            assert!(response.send(Some("Too late".into())).is_err());
        }
    }

    #[test]
    fn vba_debugger_run_to_cursor_stops_once_without_changing_permanent_breakpoints() {
        let document = Document::new(ibis_formats::blank(ibis_formats::Kind::Workbook));
        let sheet = document.presentation().slides[0].id;
        let breakpoints = DebugSettings::default();
        breakpoints
            .lock()
            .unwrap()
            .entry(String::new())
            .or_default()
            .insert(6);
        let (mut run, updates) = start(
            document, sheet, None,
            "Sub Main()\nDim i As Long\nFor i = 1 To 2\nDebug.Print i\nNext\nDebug.Print \"done\"\nEnd Sub".into(),
            "Main".into(), breakpoints.clone(), Launch::Step,
        ).unwrap();
        let next = || updates.recv_timeout(Duration::from_secs(5)).unwrap();
        assert!(matches!(next(), DebugMessage::Paused { range, .. } if range.line == 2));
        assert!(!run.run_to_line(None, 4));
        run.paused = true;
        assert!(run.run_to_line(None, 4));
        assert!(matches!(next(), DebugMessage::Paused { range, .. } if range.line == 4));
        assert_eq!(
            breakpoints.lock().unwrap()[""]
                .iter()
                .copied()
                .collect::<Vec<_>>(),
            [6]
        );
        run.paused = true;
        assert!(run.control(DebugAction::Continue));
        assert!(matches!(next(), DebugMessage::Paused { range, .. } if range.line == 6));
        run.paused = true;
        assert!(run.control(DebugAction::Continue));
        assert!(matches!(next(), DebugMessage::Finished(Ok(value)) if value == "1\n2\ndone"));
    }

    #[test]
    fn vba_draft_keyboard_shortcuts_match_code_window_actions() {
        use gpui_kit::Keystroke;
        for (key, expected) in [
            ("f5", Some(Shortcut::Run)),
            ("ctrl-pause", Some(Shortcut::Break)),
            ("ctrl-break", Some(Shortcut::Break)),
            ("pause", None),
            ("f8", Some(Shortcut::StepInto)),
            ("shift-f8", Some(Shortcut::StepOver)),
            ("ctrl-shift-f8", Some(Shortcut::StepOut)),
            ("ctrl-f8", Some(Shortcut::RunToCursor)),
            ("f9", Some(Shortcut::ToggleBreakpoint)),
            ("ctrl-shift-f9", Some(Shortcut::ClearBreakpoints)),
            ("ctrl-f9", Some(Shortcut::SetNext)),
            ("shift-f9", None),
            ("alt-f8", None),
        ] {
            assert_eq!(shortcut(&Keystroke::parse(key).unwrap()), expected);
        }
    }

    #[test]
    fn vba_debugger_can_start_at_a_temporary_or_permanent_breakpoint() {
        for (launch, first_pause) in [(Launch::RunToLine(None, 3), 3), (Launch::Continue, 4)] {
            let document = Document::new(ibis_formats::blank(ibis_formats::Kind::Workbook));
            let sheet = document.presentation().slides[0].id;
            let breakpoints = DebugSettings::default();
            breakpoints
                .lock()
                .unwrap()
                .entry(String::new())
                .or_default()
                .insert(4);
            let (_run, updates) = start(
                document,
                sheet,
                None,
                "Sub Main()\nDebug.Print 1\nDebug.Print 2\nDebug.Print 3\nEnd Sub".into(),
                "Main".into(),
                breakpoints,
                launch,
            )
            .unwrap();
            assert!(
                matches!(updates.recv_timeout(Duration::from_secs(5)).unwrap(),
                DebugMessage::Paused { range, .. } if range.line == first_pause)
            );
        }
    }
}
