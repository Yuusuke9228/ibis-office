// SPDX-License-Identifier: AGPL-3.0-only

use std::sync::{Arc, mpsc::TryRecvError};
use std::{cell::Cell, fmt::Write as _, rc::Rc};

use gpui_kit::component::Disableable as _;
use gpui_kit::component::input::{EditorState, RopeExt as _, TextDecorationCollection};
use gpui_kit::component::menu::DropdownMenu as _;
use gpui_kit::*;
use ibis_doc_model::{CellRange, Command, Document, Presentation, SlideId};
use ibis_vba::{AutomationClass, DebugAction, DebugLocation, DebugStop, Debugger, ExecutionTrace, MessageBoxResult, SourceRange, TraceEvent, TraceKind};

use super::form_canvas::VbaFormCanvasExtSuper as _;
use super::project_search::{self, VbaProjectSearchExtCrate as _};
use super::{
    Module, ModuleKind, VbaInspectorExtPrivate,
    compile_workbook_module_with_references, module_source, references::ReferenceBindings,
};
use crate::ext::*;
use crate::shell::{
    chrome::{MenuItem, action_button, fill_menu},
    editor::BaseEditor,
    i18n::{format, text},
};
use crate::vba_editor::{
    breakpoint_decoration,
    debug_expression::ExpressionInput,
    debug_input,
    debugger::{self, DebugMessage},
    execution_decoration, is_vba_definition_back_key, is_vba_definition_key, is_vba_format_key, is_vba_immediate_key,
    is_vba_workspace_key, is_vba_wrap_key, navigate_vba_procedures, select_sub_at_cursor, set_next_at_caret,
    vba_procedure_direction,
};

struct DebugEdits {
    commands: Vec<Command>,
    result: Presentation,
    selection: Option<crate::vba_host::WorkbookSelection>,
}

#[derive(Clone, Copy, PartialEq, Eq)]
pub(crate) enum LiveEvent {
    Change,
    SelectionChange,
    Calculate,
    Activate,
    Deactivate,
    BeforeDelete,
    Click(super::SheetClickEvent),
    Workbook(BookEvent),
}

#[derive(Clone, Copy, PartialEq, Eq)]
pub(crate) enum BookEvent {
    Open,
    Activate,
    Deactivate,
    NewSheet,
    BeforeClose,
    BeforePrint,
    BeforeSave,
    BeforeSaveAs,
    AfterSave,
    AfterFailedSave,
}

impl BookEvent {
    pub(super) fn from_procedure(name: &str) -> Option<Self> {
        [Self::BeforeClose, Self::BeforePrint, Self::BeforeSave, Self::AfterSave]
            .into_iter()
            .find(|event| event.name().eq_ignore_ascii_case(name))
    }

    fn name(self) -> &'static str {
        match self {
            Self::Open => "Workbook_Open",
            Self::Activate => "Workbook_Activate",
            Self::Deactivate => "Workbook_Deactivate",
            Self::NewSheet => "Workbook_NewSheet",
            Self::BeforeClose => "Workbook_BeforeClose",
            Self::BeforePrint => "Workbook_BeforePrint",
            Self::BeforeSave | Self::BeforeSaveAs => "Workbook_BeforeSave",
            Self::AfterSave | Self::AfterFailedSave => "Workbook_AfterSave",
        }
    }
}

impl LiveEvent {
    pub(super) fn procedures(self) -> (&'static str, &'static str) {
        match self {
            Self::BeforeDelete => crate::vba_host::BEFORE_DELETE,
            Self::Workbook(event) => ("", event.name()),
            Self::Activate => ("Worksheet_Activate", "Workbook_SheetActivate"),
            Self::Deactivate => ("Worksheet_Deactivate", "Workbook_SheetDeactivate"),
            Self::Click(action) => action.procedures(),
            Self::Change => ("Worksheet_Change", "Workbook_SheetChange"),
            Self::SelectionChange => ("Worksheet_SelectionChange", "Workbook_SheetSelectionChange"),
            Self::Calculate => ("Worksheet_Calculate", "Workbook_SheetCalculate"),
        }
    }
}

pub(crate) type LivePause = fn(&str) -> DebugAction;

#[cfg(any(windows, test))]
fn select_live_action(mut choose: impl FnMut([&str; 2], &str) -> Option<bool>) -> DebugAction {
    match choose(["xlsx.vba-debug-continue", "xlsx.vba-live-break-step"], "xlsx.vba-live-break-keys") {
        Some(true) => DebugAction::Continue,
        Some(false) => match choose(["xlsx.vba-live-into", "xlsx.vba-live-more"], "xlsx.vba-live-depth-keys") {
            Some(true) => DebugAction::StepInto,
            Some(false) => match choose(["xlsx.vba-live-over", "xlsx.vba-live-out"], "xlsx.vba-live-return-keys") {
                Some(true) => DebugAction::StepOver,
                Some(false) => DebugAction::StepOut,
                None => DebugAction::Stop,
            },
            None => DebugAction::Stop,
        },
        None => DebugAction::Stop,
    }
}

// A synchronous workbook callback cannot wait on its own GPUI event queue.
// No document or session handle crosses into the native prompt.
#[cfg(target_os = "macos")]
fn mac_live_action(response: usize) -> DebugAction {
    use core_foundation_sys::user_notification::*;
    let button = response & 3;
    if button == kCFUserNotificationDefaultResponse {
        return DebugAction::Continue;
    }
    if button != kCFUserNotificationAlternateResponse {
        return DebugAction::Stop;
    }
    match response >> 8 & 7 {
        1 => DebugAction::StepInto,
        2 => DebugAction::StepOver,
        4 => DebugAction::StepOut,
        _ => DebugAction::Stop,
    }
}

#[cfg(target_os = "macos")]
pub(super) fn pause_live_event(message: &str) -> DebugAction {
    use core_foundation::{
        array::CFArray, base::{CFType, TCFType}, dictionary::CFDictionary, string::CFString,
    };
    use core_foundation_sys::user_notification::*;
    use std::ptr::null;

    let choices = ["xlsx.vba-live-into", "xlsx.vba-live-over", "xlsx.vba-live-out"]
        .map(|key| CFString::new(&text(key)));
    let buttons = CFArray::from_CFTypes(&choices);
    let string = |s: &str| CFString::new(s).as_CFType();
    // The keys are constant Core Foundation strings. The dictionary retains
    // all values for the duration of the synchronous notification.
    let options = unsafe {
        let key = |raw| CFString::wrap_under_get_rule(raw);
        CFDictionary::from_CFType_pairs(&[
            (key(kCFUserNotificationAlertHeaderKey), string("ibisOffice VBA")),
            (key(kCFUserNotificationAlertMessageKey), string(message)),
            (key(kCFUserNotificationDefaultButtonTitleKey), string(&text("xlsx.vba-debug-continue"))),
            (key(kCFUserNotificationAlternateButtonTitleKey), string(&text("xlsx.vba-live-break-step"))),
            (key(kCFUserNotificationOtherButtonTitleKey), string(&text("xlsx.vba-debug-stop"))),
            (key(kCFUserNotificationCheckBoxTitlesKey), buttons.as_CFType()),
        ])
    };
    let flags = kCFUserNotificationPlainAlertLevel
        | kCFUserNotificationUseRadioButtonsFlag
        | CFUserNotificationCheckBoxChecked(0);
    let mut status = 0;
    let notification = unsafe {
        CFUserNotificationCreate(null(), 0.0, flags, &mut status, options.as_concrete_TypeRef())
    };
    if notification.is_null() {
        return DebugAction::Stop;
    }
    // Own the Create reference on every return path, including IPC failure.
    let _owner = unsafe { CFType::wrap_under_create_rule(notification.cast()) };
    let mut response = kCFUserNotificationCancelResponse;
    if status != 0 || unsafe { CFUserNotificationReceiveResponse(notification, 0.0, &mut response) } != 0 {
        return DebugAction::Stop;
    }
    mac_live_action(response)
}

#[cfg(any(windows, test))]
mod live_dialog;

#[cfg(windows)]
pub(super) fn pause_live_event(message: &str) -> DebugAction {
    use windows::Win32::UI::WindowsAndMessaging::{MessageBoxW, MB_YESNOCANCEL, MB_SETFOREGROUND, IDYES, IDNO};
    use windows::core::{HSTRING, w};
    let captions = [
        "xlsx.vba-debug-continue", "xlsx.vba-live-into", "xlsx.vba-live-over",
        "xlsx.vba-live-out", "xlsx.vba-debug-stop",
    ].map(|key| text(key).to_string());
    if let Some(action) = live_dialog::show(message, captions) {
        return action;
    }
    // Keep the standard prompt available if Windows cannot create the dialog.
    select_live_action(|_, hint| {
        let body = format!("{message}\n\n{}", text(hint));
        // Keep the Windows message loop separate from the borrowed editor.
        std::thread::Builder::new().spawn(move || {
            let body = HSTRING::from(body);
            match unsafe { MessageBoxW(None, &body, w!("ibisOffice VBA"), MB_YESNOCANCEL | MB_SETFOREGROUND) } {
                IDYES => Some(true),
                IDNO => Some(false),
                _ => None,
            }
        }).ok()?.join().ok()?
    })
}

#[cfg(not(any(windows, target_os = "macos")))]
pub(super) fn pause_live_event(_: &str) -> DebugAction {
    DebugAction::Stop
}

pub(super) struct Observation {
    trace: LiveEventTrace,
    window: AnyWindowHandle,
    output: Entity<super::TextareaState>,
    event: LiveEvent,
}

impl Observation {
    pub(super) fn take(panel: Option<&mut super::VbaInspector>, event: LiveEvent) -> Option<Self> {
        let panel = panel?;
        if panel.debug_run.is_some() || panel.live_event_trace?.0 != event {
            return None;
        }
        let (_, window, pause) = panel.live_event_trace.take()?;
        let mut trace = LiveEventTrace::new(&panel.breakpoints);
        trace.pause = pause;
        if pause.is_some() {
            trace.sources = panel.modules.iter().map(|module| {
                (module.name.to_lowercase(), module_source(module).to_owned())
            }).collect();
        }
        Some(Self { trace, output: panel.output.clone(), window, event })
    }

    pub(super) fn monitor(&mut self) -> crate::vba_host::ExecutionMonitor<'_> {
        crate::vba_host::ExecutionMonitor::Live(&mut self.trace)
    }

    pub(super) fn record(&mut self, document: &Document, sheet: SlideId, target: &[CellRange]) {
        self.trace.record_target(document, sheet, target);
    }

    pub(super) fn dispatch(
        &mut self, events: &mut super::WorkbookEvents, document: &mut Document,
        worksheet: SlideId, target: Vec<CellRange>,
    ) -> Result<(), String> {
        self.trace.record_target(document, worksheet, &target);
        events.runtime.dispatch_inner(
            document, worksheet,
            crate::vba_host::WorkbookExecution::Event {
                procedures: self.event.procedures(), target, amend: matches!(self.event, LiveEvent::Change | LiveEvent::Calculate),
            },
            &mut events.sheets, events.workbook.as_mut(), &mut events.enabled, Some(self.monitor()),
        ).map(|_| ()).map_err(|error| error.to_string())
    }

    pub(super) fn publish(self, error: Option<&str>, cx: &mut Context<BaseEditor>) {
        let message = self.trace.into_output(self.event, error);
        cx.defer(move |cx| {
            let _ = self.window.update(cx, |_, window, cx| {
                self.output.update(cx, |output, cx| output.set_value(message, window, cx));
            });
        });
    }
}

#[derive(Default)]
pub(super) struct LiveEventTrace {
    pause: Option<LivePause>,
    sources: std::collections::BTreeMap<String, String>,
    targets: Vec<String>,
    settings: debugger::TraceSettings,
    condition: Option<String>,
    trace: ExecutionTrace,
    truncated: Cell<bool>,
}

impl LiveEventTrace {
    pub(super) fn new(settings: &debugger::DebugSettings) -> Self {
        Self { settings: settings.trace_settings(), ..Self::default() }
    }

    pub(super) fn record_target(&mut self, document: &Document, worksheet: SlideId, target: &[CellRange]) {
        if self.targets.len() >= 32 {
            self.truncated.set(true);
            return;
        }
        let name = ibis_doc_model::sheet_calc::worksheet_tabs(document.presentation())
            .find_map(|(id, name)| (id == Some(worksheet)).then_some(name))
            .unwrap_or("");
        let cell = |row: u32, column: u32| format!("{}{}",
            crate::sheet_ui::column_letters(column.min(crate::sheet_ui::MAX_COLUMNS - 1)),
            row.min(crate::sheet_ui::MAX_ROWS - 1) + 1,
        );
        let ranges: Vec<_> = target.iter().take(8).map(|area| {
            let first = cell(area.first_row, area.first_column);
            if area.first_row == area.last_row && area.first_column == area.last_column {
                first
            } else {
                format!("{first}:{}", cell(area.last_row, area.last_column))
            }
        }).collect();
        self.targets.push(if ranges.is_empty() { name.to_owned() } else { format!("{name}!{}", ranges.join(",")) });
        if target.len() > ranges.len() {
            self.truncated.set(true);
        }
    }

    pub(super) fn into_output(mut self, event: LiveEvent, error: Option<&str>) -> String {
        self.trace.truncated |= self.truncated.get();
        let mut output = text(match event {
            LiveEvent::Activate | LiveEvent::Deactivate | LiveEvent::BeforeDelete | LiveEvent::Click(_) | LiveEvent::Workbook(_) => "xlsx.vba-live-event-trace",
            LiveEvent::Change => "xlsx.vba-live-change-trace",
            LiveEvent::SelectionChange => "xlsx.vba-live-selection-trace",
            LiveEvent::Calculate => "xlsx.vba-live-calculate-trace",
        }).to_string();
        for target in self.targets {
            let _ = write!(output, "\n{target}");
        }
        output.push('\n');
        output.push_str(&super::format_execution_trace(&self.trace));
        if let Some(error) = error {
            let _ = write!(output, "\n{error}");
        }
        output
    }
}

impl Debugger for LiveEventTrace {
    fn has_breakpoint(&self, location: DebugLocation<'_>) -> bool {
        if self.pause.is_some() {
            return self.trace.events.is_empty() || self.settings.marked(location);
        }
        if self.trace.events.len() < 128 {
            return true;
        }
        // Keep a bounded reserve for hits after a long loop. Synchronous editing
        // must not wait for the UI thread to resume its own event handler.
        self.truncated.set(true);
        self.trace.events.len() < 160 && self.settings.marked(location)
    }

    fn check_break_conditions(
        &mut self,
        location: DebugLocation<'_>,
        evaluate: &mut dyn FnMut(&ibis_vba::DebugCondition) -> Result<ibis_vba::Value, String>,
    ) -> Option<Result<(), String>> {
        if self.pause.is_none() && self.trace.events.len() >= 160 {
            return None;
        }
        let (source, result) = self.settings.evaluate(location, evaluate)?;
        self.condition = Some(source);
        Some(result)
    }

    fn frame_exited(&mut self, frame_id: u64) {
        self.settings.frame_exited(frame_id);
    }

    fn stopped(&mut self, stop: DebugStop<'_>) -> DebugAction {
        let location = stop.location;
        let hit = self.condition.take();
        let mut watches = self.settings.watches_at(location, hit.as_deref());
        let mut locals: Vec<_> = watches.by_ref().take(8).map(|source| {
            let value = stop.evaluate_expression(source).unwrap_or_else(|error| format!("<{error}>"));
            ibis_vba::TraceLocal {
                name: format!("? {source}"),
                value: value.chars().take(256).collect(),
                watchable: false,
            }
        }).collect();
        if let Some(source) = hit.as_deref() {
            let result = match &stop.conditional_stop {
                Some(Err(error)) => format!("<{error}>"),
                _ => stop.evaluate_expression(source).unwrap_or_else(|error| format!("<{error}>")),
            };
            locals.insert(0, ibis_vba::TraceLocal {
                name: format!("◆ {source}"),
                value: result.chars().take(256).collect(),
                watchable: false,
            });
        }
        if self.settings.marked(location) {
            locals.insert(0, ibis_vba::TraceLocal {
                name: "●".into(),
                value: location.range.line.to_string(),
                watchable: false,
            });
        }
        let mut locals_truncated = stop.locals_truncated || stop.locals.len() > 12 || watches.next().is_some();
        // A step into an unmarked statement must expose the same caller
        // snapshot as a breakpoint. Never invoke a getter while stopped.
        let mut callers = Vec::new();
        if self.pause.is_some() || self.settings.marked(location) || hit.is_some() {
            locals_truncated |= stop.call_stack.len() > 5;
            for (frame, (values, more)) in stop.call_stack.iter().rev().skip(1)
                .zip(stop.caller_locals()).take(4)
            {
                let owner = match &frame.module {
                    Some(module) => format!("{module}.{}", frame.procedure),
                    None => frame.procedure.clone(),
                };
                locals_truncated |= more || values.len() > 4;
                callers.extend(values.into_iter().take(4).map(|value| ibis_vba::TraceLocal {
                    name: format!("↑ {owner}.{}", value.name),
                    value: value.value.chars().take(256).collect(),
                    watchable: false,
                }));
            }
        }
        locals.extend(stop.locals.into_iter().take(12));
        let action = self.pause.map_or(DebugAction::Continue, |pause| {
            let module = location.module.unwrap_or("");
            let mut prompt = format!("{}.{}  [{}]", module, location.procedure, location.range.line);
            if let Some(line) = self.sources.get(&module.to_lowercase())
                .and_then(|source| source.lines().nth(location.range.line.saturating_sub(1) as usize))
            {
                let _ = write!(prompt, "\n{}", line.trim().chars().take(220).collect::<String>());
            }
            for pair in stop.call_stack.windows(2).rev().take(4) {
                let caller = &pair[0];
                let _ = write!(prompt, "\n↑ {}.{}", caller.module.as_deref().unwrap_or(""), caller.procedure);
                if let Some(site) = pair[1].call_site {
                    let _ = write!(prompt, " [{}]", site.line);
                }
            }
            for local in locals.iter().take(12).chain(callers.iter().take(4)) {
                let _ = write!(prompt, "\n{} = {}", local.name, local.value.chars().take(96).collect::<String>());
            }
            pause(&prompt.replace('\0', "␀"))
        });
        if self.trace.events.len() >= 160 {
            self.truncated.set(true);
            return action;
        }
        locals.extend(callers);
        self.trace.events.push(TraceEvent {
            procedure: Rc::from(location.procedure),
            module: location.module.map(Rc::from),
            depth: location.depth,
            location: Some(location.range),
            kind: TraceKind::Statement,
            locals_truncated,
            locals,
        });
        action
    }
}

fn apply_debug_edits(
    document: &mut Document,
    baseline: &(Presentation, Option<String>),
    edits: DebugEdits,
) -> Result<Option<crate::vba_host::WorkbookSelection>, String> {
    if document.presentation() != &baseline.0
        || document.file_path() != baseline.1.as_deref()
    {
        return Err(text("xlsx.vba-debug-apply-conflict").to_string());
    }
    document.execute(edits.commands).map_err(|error| error.to_string())?;
    document.ids().reserve_allocated_ids(&edits.result);
    Ok(edits.selection)
}

fn navigate_expression_history(
    editor: &mut BaseEditor,
    previous: bool,
    window: &mut Window,
    cx: &mut Context<BaseEditor>,
) -> bool {
    editor.wb_mut().panels.vba_inspector.as_mut()
        .and_then(|panel| panel.debug_expression.as_mut())
        .is_some_and(|expression| expression.navigate_history(previous, window, cx))
}

pub(super) fn evaluate_expression(
    editor: &mut BaseEditor,
    action: crate::vba_editor::debug_expression::ExpressionAction,
    cx: &mut Context<BaseEditor>,
) {
    let Some(panel) = editor.wb_mut().panels.vba_inspector.as_mut() else {
        return;
    };
    let (Some(run), Some(expression)) = (&mut panel.debug_run, &mut panel.debug_expression) else {
        return;
    };
    expression.submit(run, action, cx);
}

pub(super) struct InspectorMarks {
    breakpoints: TextDecorationCollection,
    execution: TextDecorationCollection,
    location: Option<(String, SourceRange)>,
}

impl InspectorMarks {
    pub(super) fn new(code: &Entity<EditorState>, cx: &mut App) -> Self {
        code.update(cx, |editor, cx| Self {
            execution: editor.create_decorations_collection(Vec::new(), cx),
            breakpoints: editor.create_decorations_collection(Vec::new(), cx),
            location: None,
        })
    }

    pub(super) fn refresh_breakpoints(
        &self,
        code: &Entity<EditorState>,
        breakpoints: &debugger::DebugSettings,
        module: &str,
        cx: &App,
    ) {
        let text = code.read(cx).text();
        let lines = self
            .breakpoints
            .get_ranges(cx)
            .into_iter()
            .map(|range| text.offset_to_position(range.start).line + 1)
            .collect();
        if let Ok(mut modules) = breakpoints.lock() {
            modules.insert(module.to_lowercase(), lines);
        }
    }

    pub(super) fn show(
        &self,
        code: &Entity<EditorState>,
        breakpoints: &debugger::DebugSettings,
        module: &str,
        cx: &mut App,
    ) {
        let module = module.to_lowercase();
        let decorations = breakpoints
            .lock()
            .ok()
            .and_then(|entries| {
                entries.get(&module).map(|lines| {
                    let text = code.read(cx).text();
                    lines
                        .iter()
                        .filter_map(|&line| breakpoint_decoration(text, line))
                        .collect()
                })
            })
            .unwrap_or_default();
        self.breakpoints.set(decorations, cx);
        let marks = self
            .location
            .as_ref()
            .filter(|(at, _)| at == &module)
            .map(|(_, range)| vec![execution_decoration(*range)])
            .unwrap_or_default();
        self.execution.set(marks, cx);
    }

    pub(super) fn clear_execution(&mut self, cx: &mut App) {
        self.location = None;
        self.execution.clear(cx);
    }
}

fn project_loader(
    modules: &[Module],
    index: usize,
    automation: Vec<AutomationClass>,
    references: ReferenceBindings,
) -> impl FnOnce() -> Result<crate::vba_host::WorkbookMacro, String> + Send + 'static {
    let load_drafts = project_drafts(modules);
    move || compile_workbook_module_with_references(&load_drafts(), index, &automation, references)
}

// Editor drafts can change while a worker is paused even when no
// workbook cell or event handler has changed. Inspect the editor buffer
// directly, since its selected module may not have stored the draft yet.
struct RunSources(Vec<(String, ModuleKind, super::CompilerConstants, String)>);

impl RunSources {
    fn capture(modules: &[Module]) -> Self {
        Self(modules.iter().map(|m| (
            m.name.clone(), m.kind, Arc::clone(&m.compiler_constants), module_source(m).to_owned(),
        )).collect())
    }

    fn matches(&self, modules: &[Module], selected: usize, buffer: &str) -> bool {
        self.0.len() == modules.len() && selected < modules.len()
            && self.0.iter().zip(modules).enumerate().all(|(index, ((name, kind, constants, source), module))| {
                name == &module.name && kind == &module.kind && constants == &module.compiler_constants
                    && source == module_source(module)
                    && (index != selected || source.lines().eq(buffer.trim_end_matches('\0').lines()))
            })
    }
}

fn project_drafts(modules: &[Module]) -> impl FnOnce() -> Vec<Module> + Send + 'static {
    let drafts: Vec<_> = modules.iter().map(|module| Module {
        code_page: module.code_page,
        name: module.name.clone(),
        kind: module.kind,
        source: module_source(module).to_owned(),
        compiler_constants: Arc::clone(&module.compiler_constants),
        draft: None,
        read_only: true,
        design: module.design.clone(),
        form_objects: module.form_objects.clone(),
    }).collect();
    move || drafts
}

/// Resolve direct calls before Run so a modal helper cannot block the UI.
/// Late-bound modes and modeless calls stay on the persistent runner.
pub(super) fn needs_modal_window(modules: &[Module], index: usize, procedure: &str) -> bool {
    if !modules.iter().any(|module| module.kind == ModuleKind::Form)
        && !modules.iter().any(|module| mentions_dialog(super::module_source(module)))
    {
        return false;
    }
    let mut entries = std::collections::BTreeMap::new();
    for (owner, module) in modules.iter().enumerate() {
        if owner != index && module.kind != ModuleKind::Standard {
            continue;
        }
        for (name, offset, public) in super::completion::callable_procedures(super::module_source(module)) {
            entries.entry(name).or_insert_with(Vec::new).push((owner, offset, public));
        }
    }
    let Some(&(owner, offset, _)) = entries.get(&procedure.to_lowercase())
        .and_then(|items| items.iter().find(|item| item.0 == index)) else { return false };
    let mut pending = vec![(owner, offset)];
    let mut visited = std::collections::BTreeSet::new();
    let mut modal = false;
    while let Some((owner, offset)) = pending.pop() {
        if !visited.insert((owner, offset)) {
            continue;
        }
        let mut follow = |qualifier: Option<&str>, name: &str| {
            let Some(items) = entries.get(&name.to_lowercase()) else { return };
            if qualifier.is_none()
                && let Some(item) = items.iter().find(|item| item.0 == owner)
            {
                pending.push((owner, item.1));
                return;
            }
            let mut targets = items.iter().filter(|&&(id, _, public)| {
                (public || id == owner) && modules[id].kind == ModuleKind::Standard
                    && qualifier.is_none_or(|key| modules[id].name.eq_ignore_ascii_case(key))
            });
            if let Some(&(id, start, _)) = targets.next()
                && targets.next().is_none()
            {
                pending.push((id, start));
            }
        };
        let Some(found) = modal_calls(modules, super::module_source(&modules[owner]), offset,
            entries.iter().filter(|(_, items)| items.iter().any(|&(id, _, public)| id == owner || public))
                .map(|(name, _)| name), &mut follow)
        else { return false };
        modal |= found;
    }
    modal
}

/// Built-in calls that wait for the user: MsgBox, InputBox and the file choosers.
const DIALOG_CALLS: &[&str] = &["msgbox", "inputbox", "getopenfilename", "getsaveasfilename", "filedialog"];

fn mentions_dialog(source: &str) -> bool {
    let lower = source.to_ascii_lowercase();
    DIALOG_CALLS.iter().any(|name| lower.contains(name))
}

fn argument_separator(kinds: &[ibis_vba::TokenKind<'_>]) -> Option<usize> {
    use ibis_vba::TokenKind::Punctuation;
    let mut depth = 0usize;
    for (index, kind) in kinds.iter().enumerate() {
        match kind {
            Punctuation('(') => depth += 1,
            Punctuation(')') => depth = depth.checked_sub(1)?,
            Punctuation(',') if depth == 0 => return Some(index),
            _ => {}
        }
    }
    None
}

fn modal_calls<'a>(
    modules: &[Module], source: &str, offset: usize,
    visible_names: impl Iterator<Item = &'a String>, follow: &mut dyn FnMut(Option<&str>, &str),
) -> Option<bool> {
    use ibis_vba::TokenKind::{EndFile, EndLine, Operator, Punctuation, Word};
    let (body, bindings, mut constants) = super::completion::procedure_receivers(source, offset)?;
    constants.hide_intrinsics(visible_names);
    let tokens = ibis_vba::tokenize(&source[body]).ok()?;
    let kinds: Vec<_> = tokens.into_iter().map(|token| token.kind).collect();
    let shadowed = bindings.contains_key("userforms");
    for statement in kinds.split(|kind| matches!(kind, EndLine | EndFile | Punctuation(':'))) {
        constants.record(statement);
    }
    let mut modal = false;
    let mut scopes = Vec::new();
    let mut constructed = std::collections::BTreeMap::new();
    let mut start = 0;
    for (pos, kind) in kinds.iter().enumerate() {
        let created = |expr: &[ibis_vba::TokenKind<'_>]| {
            let name = match expr {
                [Word(new), Word(class)] if new.eq_ignore_ascii_case("new") => (*class).to_owned(),
                _ if shadowed => return None,
                _ => constants.added_form(expr)?,
            };
            modules.iter().find(|m| m.kind == ModuleKind::Form && m.name.eq_ignore_ascii_case(&name))
                .map(|m| m.name.as_str())
        };
        if matches!(kind, EndLine | EndFile | Punctuation(':')) {
            let statement = &kinds[start..pos];
            super::completion::track_new_receiver(&mut constructed, statement, shadowed, &constants, |key| {
                if let Some(binding) = bindings.get(key) {
                    return binding.clone();
                }
                modules.iter().find(|module| module.kind == ModuleKind::Form && module.name.to_lowercase() == key)
                    .map(|_| key.to_owned())
            });
            let call = match statement {
                [Word(call), rest @ ..] if call.eq_ignore_ascii_case("call") => rest,
                _ => statement,
            };
            // Follow statically resolvable Application.Run calls within this project.
            // Workbook-qualified and unresolved names must not select a local procedure.
            let invoked = match call {
                [Word(app), Punctuation('.'), Word(run), args @ ..]
                    if app.eq_ignore_ascii_case("application") && !bindings.contains_key("application")
                        && run.eq_ignore_ascii_case("run") => Some(args),
                [Word(run), args @ ..] if run.eq_ignore_ascii_case("run")
                    && !bindings.contains_key("run") => Some(args),
                _ => None,
            };
            if let Some(args) = invoked {
                let args = match args {
                    [Punctuation('('), args @ .., Punctuation(')')] => args,
                    _ => args,
                };
                let target = &args[..argument_separator(args).unwrap_or(args.len())];
                if let Some(target) = constants.constant_text(target)
                    && !target.contains('!')
                {
                    match target.split_once('.') {
                        Some((owner, name)) => follow(Some(owner), name),
                        None => follow(None, &target),
                    }
                }
            }
            match call {
                [Word(module), Punctuation('.'), Word(name), ..]
                    if !bindings.contains_key(&module.to_lowercase()) => follow(Some(module), name),
                [Word(name), tail @ ..] if !bindings.contains_key(&name.to_lowercase())
                    && !matches!(tail.first(), Some(Operator("=") | Punctuation('.' | '!'))) => follow(None, name),
                _ => {}
            }
            match &kinds[start..pos] {
                [Word(end), Word(block)] if end.eq_ignore_ascii_case("end")
                    && block.eq_ignore_ascii_case("with") => { scopes.pop(); }
                [Word(block), expr @ ..] if block.eq_ignore_ascii_case("with") => {
                    // An unresolved inner With masks its enclosing receiver.
                    scopes.push(match expr {
                        [Word(name)] => Some(*name),
                        _ => created(expr),
                    });
                }
                _ => {}
            }
            constants.advance(statement);
            start = pos + 1;
            continue;
        }
        let Word(method) = kind else { continue };
        if DIALOG_CALLS.iter().any(|name| method.eq_ignore_ascii_case(name))
            && !bindings.contains_key(&method.to_lowercase())
        {
            let qualified = pos >= 1 && matches!(kinds[pos - 1], Punctuation('.' | '!'));
            let on_application = pos >= 2
                && matches!(&kinds[pos - 2], Word(owner) if owner.eq_ignore_ascii_case("application")
                    && !bindings.contains_key("application"));
            if !qualified || on_application {
                modal = true;
                continue;
            }
        }
        let (receiver, args) = if method.eq_ignore_ascii_case("callbyname")
            && !bindings.contains_key("callbyname")
            && !matches!(kinds[start..pos].last(), Some(Punctuation('.' | '!')))
        {
            let tail = &kinds[pos + 1..];
            let end = tail.iter().position(|kind| matches!(kind, EndFile | EndLine | Punctuation(':')))
                .unwrap_or(tail.len());
            let args = match &tail[..end] {
                [Punctuation('('), args @ .., Punctuation(')')] => args,
                args => args,
            };
            let Some(comma) = argument_separator(args) else { continue };
            let tail = &args[comma + 1..];
            let Some(split) = argument_separator(tail) else { continue };
            let member = &tail[..split];
            let call_type = &tail[split + 1..];
            let (mode, rest) = call_type.split_at(argument_separator(call_type).unwrap_or(call_type.len()));
            let method_call = matches!(mode, [Word(w)] if w.eq_ignore_ascii_case("vbmethod")
                && !bindings.contains_key("vbmethod")) || constants.is_one(mode);
            if !method_call || !constants.constant_text(member).is_some_and(|key| key.eq_ignore_ascii_case("show")) {
                continue;
            }
            let receiver = match &args[..comma] {
                [Word(name)] => Some(*name),
                expr => created(expr),
            };
            match rest {
                [] => (receiver, rest),
                [Punctuation(','), modes @ ..] => (receiver, modes),
                _ => continue,
            }
        } else if method.eq_ignore_ascii_case("show") {
            let receiver = match &kinds[start..pos] {
                [Punctuation('.')] => scopes.last().copied().flatten(),
                [Word(call), Punctuation('.')] if call.eq_ignore_ascii_case("call") => {
                    scopes.last().copied().flatten()
                }
                [Word(call), expr @ .., Punctuation('.')] if call.eq_ignore_ascii_case("call") && created(expr).is_some() => created(expr),
                [expr @ .., Punctuation('.')] if created(expr).is_some() => created(expr),
                [prefix @ .., Word(receiver), Punctuation('.')]
                    if !matches!(prefix.last(), Some(Punctuation('.' | '!'))) => Some(*receiver),
                _ => None,
            };
            let tail = &kinds[pos + 1..];
            let end = tail.iter().position(|kind| matches!(kind, EndFile | EndLine | Punctuation(':')))
                .unwrap_or(tail.len());
            (receiver, &tail[..end])
        } else {
            continue;
        };
        let Some(receiver) = receiver else { continue };
        let name = receiver.to_lowercase();
        let class = match bindings.get(&name) {
            Some(Some(class)) if class != "object" && class != "variant" => class,
            Some(_) => match constructed.get(&name) {
                Some(class) => class,
                None => continue,
            },
            None => constructed.get(&name).unwrap_or(&name),
        };
        let Some(design) = modules.iter()
            .find(|module| module.kind == ModuleKind::Form && module.name.to_lowercase() == *class)
            .and_then(|module| module.design.as_ref()?.as_ref().ok())
        else { continue };
        // Only peel parentheses enclosing the entire argument. In
        // (2) - (1) the outer two belong to separate operands.
        let mut args = args;
        let mut named = false;
        for layer in 0..32 {
            match args {
                [Punctuation('('), inner @ .., Punctuation(')')] => {
                    let mut depth = 0i32;
                    if inner.iter().any(|token| {
                        match token {
                            Punctuation('(') => depth += 1,
                            Punctuation(')') => depth -= 1,
                            _ => {}
                        }
                        depth < 0
                    }) || depth != 0 { break; }
                    if inner.is_empty() && layer != 0 { return None; }
                    args = inner;
                }
                [Word(key), Operator(":="), rest @ ..] if !named && key.eq_ignore_ascii_case("modal") => {
                    if rest.is_empty() { return None; }
                    named = true;
                    args = rest;
                }
                _ => break,
            }
        }
        match args {
            [] if !design.modeless_by_default => modal = true,
            [Word(mode)] if constants.modal(mode) == Some(true) => modal = true,
            expression if constants.is_one(expression) => modal = true,
            _ => return None,
        }
    }
    Some(modal)
}

fn run_isolated_procedure(
    document: &mut Document,
    sheet: SlideId,
    project: &mut crate::vba_host::WorkbookMacro,
    events: &mut super::WorkbookEvents,
    procedure: &str,
    debugger: &mut (dyn ibis_vba::Debugger + 'static),
    dialogs: &mut (dyn crate::vba_host::DebugDialogs + 'static),
) -> Result<(String, DebugEdits), String> {
    events.runtime.bind(project);
    events.runtime.capture_debug_edits();
    let evaluation = events.runtime.dispatch_inner(
        document, sheet,
        crate::vba_host::WorkbookExecution::Procedure {
            runner: project, procedure, form: None, arguments: &mut [],
        },
        &mut events.sheets, events.workbook.as_mut(), &mut events.enabled,
        Some(crate::vba_host::ExecutionMonitor::Copy { debugger, dialogs }),
    ).map_err(|error| error.to_string())?;
    let edits = DebugEdits {
        commands: events.runtime.take_debug_edits(),
        result: document.presentation().clone(),
        selection: events.runtime.selection(),
    };
    Ok((evaluation.immediate_output.join("\n"), edits))
}

fn debug_event(
    event: LiveEvent,
    document: &mut Document,
    events: &mut super::WorkbookEvents,
    target_sheet: ibis_doc_model::SlideId,
    regions: Vec<ibis_doc_model::CellRange>,
    debugger: &mut (dyn ibis_vba::Debugger + 'static),
    dialogs: &mut (dyn crate::vba_host::DebugDialogs + 'static),
) -> Result<String, String> {
    let (sheet_handler, book_handler) = event.procedures();
    let missing_handler = match event {
        LiveEvent::Change => "xlsx.vba-debug-no-change-handler",
        LiveEvent::SelectionChange => "xlsx.vba-debug-no-selection-handler",
        LiveEvent::Calculate => "xlsx.vba-debug-no-calculate-handler",
        LiveEvent::Activate => "xlsx.vba-debug-no-activate-handler",
        LiveEvent::Deactivate => "xlsx.vba-debug-no-deactivate-handler",
        LiveEvent::BeforeDelete => "xlsx.vba-debug-no-delete-handler",
        LiveEvent::Click(_) => "xlsx.vba-debug-no-click-handler",
        LiveEvent::Workbook(_) => "xlsx.vba-debug-no-book-handler",
    };
    if !events.sheets.get(&target_sheet).is_some_and(|runner| runner.has_procedure(sheet_handler))
        && !events.workbook.as_ref().is_some_and(|runner| runner.has_procedure(book_handler))
    {
        return Err(text(missing_handler).to_string());
    }
    use crate::vba_host::WorkbookExecution;
    let procedures = (sheet_handler, book_handler);
    let mut cancel = false;
    let entry = match event {
        // Supply the selected sheet as Sh without creating or deleting a real sheet.
        LiveEvent::BeforeDelete | LiveEvent::Workbook(BookEvent::NewSheet | BookEvent::Open) => WorkbookExecution::Event {
            procedures, target: Vec::new(), amend: false,
        },
        LiveEvent::Workbook(callback) => WorkbookExecution::WorkbookCallback {
            procedure: callback.name(),
            arguments: match callback {
                BookEvent::BeforeSave | BookEvent::AfterFailedSave => vec![ibis_vba::Value::Boolean(false)],
                BookEvent::BeforeSaveAs | BookEvent::AfterSave => vec![ibis_vba::Value::Boolean(true)],
                _ => Vec::new(),
            },
            cancel: matches!(
                callback,
                BookEvent::BeforeClose | BookEvent::BeforePrint | BookEvent::BeforeSave | BookEvent::BeforeSaveAs
            ).then_some(&mut cancel),
        },
        LiveEvent::Click(_) => {
            let [cell] = regions.as_slice() else {
                return Err(text("xlsx.vba-debug-click-target").to_string());
            };
            if cell.first_row != cell.last_row || cell.first_column != cell.last_column {
                return Err(text("xlsx.vba-debug-click-target").to_string());
            }
            WorkbookExecution::CancellableEvent { procedures, target: regions, cancel: &mut cancel }
        }
        LiveEvent::SelectionChange | LiveEvent::Change => WorkbookExecution::Event {
            procedures, target: regions, amend: false,
        },
        LiveEvent::Calculate | LiveEvent::Activate | LiveEvent::Deactivate => WorkbookExecution::Event {
            procedures, target: Vec::new(), amend: false,
        },
    };
    events.runtime.dispatch_inner(
        document, target_sheet, entry,
        &mut events.sheets, events.workbook.as_mut(), &mut events.enabled,
        Some(crate::vba_host::ExecutionMonitor::Copy { debugger, dialogs }),
    ).map(|evaluation| evaluation.immediate_output.join("\n")).map_err(|error| error.to_string())
}

#[ibis_office_macros::editor_ext(VbaInspectorDebugExt)]
impl BaseEditor {
    pub(crate) fn set_live_event_trace(&mut self, event: Option<LiveEvent>, window: &mut Window, cx: &mut Context<Self>) {
        self.arm_live_callback(event, None, window, cx);
    }

    pub(crate) fn arm_live_callback(&mut self, event: Option<LiveEvent>, pause: Option<LivePause>, window: &mut Window, cx: &mut Context<Self>) {
        if self.is_read_only() || self.wb().panels.vba_events.is_none() {
            return;
        }
        let Some(panel) = self.wb_mut().panels.vba_inspector.as_mut() else { return };
        if panel.debug_run.is_some() {
            return;
        }
        panel.live_event_trace = event.map(|kind| (kind, window.window_handle(), pause));
        let message = match event {
            Some(_) if pause.is_some() => "xlsx.vba-live-break-next",
            None => "xlsx.vba-live-event-cancelled",
            Some(LiveEvent::Activate | LiveEvent::Deactivate | LiveEvent::BeforeDelete | LiveEvent::Click(_) | LiveEvent::Workbook(_)) => "xlsx.vba-live-event-pending",
            Some(LiveEvent::Change) => "xlsx.vba-live-change-trace-armed",
            Some(LiveEvent::SelectionChange) => "xlsx.vba-live-selection-armed",
            Some(LiveEvent::Calculate) => "xlsx.vba-live-calculate-armed",
        };
        panel.trace_display = true;
        let status = event.map_or_else(|| text(message).to_string(), |event| {
            let (sheet, book) = event.procedures();
            if sheet.is_empty() {
                format!("{}\n{book}", text(message))
            } else {
                format!("{}\n{sheet} / {book}", text(message))
            }
        });
        panel.output.update(cx, |output, cx| output.set_value(status, window, cx));
        cx.notify();
    }

    fn start_inspected_debugger(
        &mut self,
        launch: debugger::Launch,
        window: &mut Window,
        cx: &mut Context<Self>,
    ) {
        self.start_inspected_debugger_entry(launch, None, false, false, window, cx);
    }

    pub(crate) fn debug_inspected_event_on_copy(
        &mut self, event: LiveEvent, window: &mut Window, cx: &mut Context<Self>,
    ) {
        self.start_inspected_debugger_entry(debugger::Launch::Step, Some(event), false, false, window, cx);
    }

    pub(crate) fn run_isolated_and_apply(&mut self, window: &mut Window, cx: &mut Context<Self>) {
        self.start_inspected_debugger_entry(debugger::Launch::Continue, None, true, false, window, cx);
    }

    pub(crate) fn debug_inspected_event_and_apply(&mut self, event: LiveEvent, window: &mut Window, cx: &mut Context<Self>) {
        self.start_inspected_debugger_entry(debugger::Launch::Step, Some(event), true, false, window, cx);
    }

    pub(crate) fn run_loaded_modal(&mut self, window: &mut Window, cx: &mut Context<Self>) {
        self.start_inspected_debugger_entry(debugger::Launch::Continue, None, true, true, window, cx);
    }

    fn start_inspected_debugger_entry(
        &mut self, launch: debugger::Launch, event: Option<LiveEvent>, apply_edits: bool,
        resume_loaded: bool,
        window: &mut Window, cx: &mut Context<Self>,
    ) {
        if cfg!(target_family = "wasm") || self.is_read_only() {
            return;
        }
        let project_guard = self.wb().panels.vba_events.as_ref().map(|events| events.runtime.project_guard());
        if apply_edits && project_guard.is_none() {
            return;
        }
        let sheet = self.current_slide;
        let selection = self.vba_current_selection();
        let source = self.source.clone();
        let live_events_enabled = self.wb().panels.vba_events.as_ref().is_none_or(|events| events.enabled);
        let mut document = Document::new(self.document.presentation().clone());
        document.set_file(self.document.file_path().map(str::to_owned));
        let baseline = apply_edits.then(|| {
            (document.presentation().clone(), document.file_path().map(str::to_owned))
        });
        let mut resume_epoch = None;
        let (variables_sender, variables_receiver) = std::sync::mpsc::channel();
        let variables = if resume_loaded {
            let Some(events) = self.wb().panels.vba_events.as_ref() else { return };
            let Some(state) = events.runtime.dialog_variables(&events.sheets, events.workbook.as_ref(), events.enabled) else {
                if let Some(panel) = self.wb().panels.vba_inspector.as_ref() {
                    panel.output.update(cx, |output, cx| output.set_value(text("xlsx.vba-modal-resource"), window, cx));
                }
                return;
            };
            resume_epoch = Some(events.runtime.dispatch_epoch());
            Some(state)
        } else { None };
        let (edits_sender, edits_receiver) = std::sync::mpsc::channel();
        let Some(panel) = self.wb_mut().panels.vba_inspector.as_mut() else {
            return;
        };
        if panel.debug_run.is_some() || panel.live.is_some()
            || panel.modules.get(panel.selected).is_none_or(|module| {
                module.kind != if event.is_some() { ModuleKind::Document } else { ModuleKind::Standard }
            }) {
            return;
        }
        panel.store_draft(cx);
        let procedure = panel.procedure.read(cx).value().trim().to_owned();
        let references = panel.completions.reference_bindings();
        let source_guard = apply_edits.then(|| (RunSources::capture(&panel.modules), references.clone()));
        let breakpoints = panel.breakpoints.clone();
        let started = if let Some(event) = event {
            let names = source.as_ref().and_then(|source| source.worksheet_vba_code_names().ok()).unwrap_or_default();
            let workbook_name = source.as_ref().and_then(|source| source.workbook_vba_code_name().ok().flatten());
            let workbook = super::workbook_module_index(&panel.modules, workbook_name.as_deref());
            let target_sheet = if workbook == Some(panel.selected) || matches!(event, LiveEvent::Workbook(_)) {
                sheet
            } else {
                let name = &panel.modules[panel.selected].name;
                let Some((matching, _)) = names.iter().find(|(_, code)| code.eq_ignore_ascii_case(name)) else { return };
                *matching
            };
            let regions = match selection.as_ref()
                .filter(|selection| selection.worksheet == target_sheet && !selection.areas.is_empty())
            {
                Some(selection) if matches!(event, LiveEvent::Click(_)) => vec![ibis_doc_model::CellRange {
                    first_row: selection.row, last_row: selection.row,
                    first_column: selection.column, last_column: selection.column,
                }],
                Some(selection) => selection.areas.clone(),
                None if matches!(event, LiveEvent::Click(_)) => {
                    panel.output.update(cx, |output, cx| {
                        output.set_value(text("xlsx.vba-debug-click-target"), window, cx);
                    });
                    return;
                }
                None if matches!(event, LiveEvent::SelectionChange) || (apply_edits && event == LiveEvent::Change) => {
                    panel.output.update(cx, |output, cx| {
                        output.set_value(text("xlsx.vba-debug-selection-target"), window, cx);
                    });
                    return;
                }
                None => vec![ibis_doc_model::CellRange {
                    first_row: 0, last_row: 0, first_column: 0, last_column: 0,
                }],
            };
            let drafts = project_drafts(&panel.modules);
            let automation = panel.automation.clone();
            debugger::start_run(breakpoints, launch, move |debugger, dialogs| {
                let mut events = super::build_workbook_events(&drafts(), &names, workbook, &automation, references)?;
                events.runtime.set_code_names(workbook_name, names);
                events.runtime.set_workbook_source(source);
                events.runtime.set_selection(selection);
                if apply_edits {
                    events.runtime.capture_debug_edits();
                }
                let output = debug_event(event, &mut document, &mut events, target_sheet, regions, debugger, dialogs)?;
                if apply_edits {
                    let _ = edits_sender.send(DebugEdits {
                        commands: events.runtime.take_debug_edits(),
                        result: document.presentation().clone(),
                        selection: events.runtime.selection(),
                    });
                }
                Ok(output)
            })
        } else {
            let loader = project_loader(&panel.modules, panel.selected, panel.automation.clone(), references);
            if apply_edits {
                let drafts = project_drafts(&panel.modules);
                let references = panel.completions.reference_bindings();
                let automation = panel.automation.clone();
                debugger::start_run(breakpoints, launch, move |debugger, dialogs| {
                    let mut project = loader()?;
                    let names = source.as_ref().and_then(|source| source.worksheet_vba_code_names().ok()).unwrap_or_default();
                    let workbook_name = source.as_ref().and_then(|source| source.workbook_vba_code_name().ok().flatten());
                    let modules = drafts();
                    let workbook = super::workbook_module_index(&modules, workbook_name.as_deref());
                    let mut events = super::build_workbook_events(&modules, &names, workbook, &automation, references)?;
                    events.enabled = live_events_enabled;
                    events.runtime.set_code_names(workbook_name, names);
                    events.runtime.set_workbook_source(source);
                    events.runtime.set_selection(selection);
                    if let Some(state) = variables {
                        if !state.matches(&events.runtime, &events.sheets, events.workbook.as_ref()) {
                            return Err(text("xlsx.vba-debug-apply-disabled").to_string());
                        }
                        state.restore(&events.runtime, &mut events.sheets, events.workbook.as_mut());
                    }
                    let (output, edits) = run_isolated_procedure(
                        &mut document, sheet, &mut project, &mut events, &procedure, debugger, dialogs,
                    )?;
                    if resume_loaded {
                        let state = events.runtime.dialog_variables(&events.sheets, events.workbook.as_ref(), events.enabled)
                            .ok_or_else(|| text("xlsx.vba-modal-resource").to_string())?;
                        variables_sender.send(state).map_err(|_| text("xlsx.vba-debug-ended").to_string())?;
                    }
                    let _ = edits_sender.send(edits);
                    Ok(output)
                })
            } else {
                debugger::start_project(document, sheet, selection, procedure, breakpoints, launch, loader)
            }
        };
        let (run, updates) = match started {
            Ok(started) => started,
            Err(error) => {
                panel.output.update(cx, |output, cx| {
                    output.set_value(error.to_string(), window, cx)
                });
                return;
            }
        };
        let identity = Arc::clone(&run.identity);
        panel.completions.bind_debug_hover(&run.hover);
        panel.debug_run = Some(run);
        panel.debug_expression = Some(ExpressionInput::new(
            window, cx, evaluate_expression, navigate_expression_history,
        ));
        panel.trace_display = true;
        panel.output.update(cx, |output, cx| {
            output.set_value(text("xlsx.vba-debug-starting"), window, cx)
        });
        cx.spawn_in(window, async move |editor, cx| {
            loop {
                let message = match updates.try_recv() {
                    Ok(message) => Some(message),
                    Err(TryRecvError::Empty) => None,
                    Err(TryRecvError::Disconnected) => Some(DebugMessage::Finished(Err(text(
                        "xlsx.vba-debug-ended",
                    )
                    .to_string()))),
                };
                let active = editor
                    .update_in(cx, |this, window, cx| {
                        let Some(stopped) = this.wb().panels.vba_inspector.as_ref()
                            .and_then(|panel| panel.debug_run.as_ref())
                            .filter(|run| Arc::ptr_eq(&run.identity, &identity))
                            .map(|run| run.stop_requested())
                        else {
                            return false;
                        };
                        let Some(mut message) = message else { return true };
                        if let (Some(baseline), DebugMessage::Finished(Ok(output))) =
                            (&baseline, &mut message)
                        {
                            let applied = if stopped {
                                Err(text("xlsx.vba-debug-ended").to_string())
                            } else if this.is_read_only()
                                || !this.wb().panels.vba_inspector.as_ref().is_some_and(|panel| {
                                    source_guard.as_ref().is_some_and(|(sources, bindings)| {
                                        bindings == &panel.completions.reference_bindings()
                                            && sources.matches(&panel.modules, panel.selected, &panel.code.read(cx).value())
                                    })
                                })
                                || !this.wb().panels.vba_events.as_ref().is_some_and(|events| {
                                    project_guard.as_ref().is_some_and(|same| same(&events.runtime))
                                })
                            {
                                Err(text("xlsx.vba-debug-apply-disabled").to_string())
                            } else {
                                edits_receiver.try_recv()
                                    .map_err(|_| text("xlsx.vba-debug-ended").to_string())
                                    .and_then(|edits| {
                                        let variables = if let Some(epoch) = resume_epoch {
                                            let state = variables_receiver.try_recv().map_err(|_| text("xlsx.vba-debug-ended").to_string())?;
                                            let events = this.wb().panels.vba_events.as_ref().expect("checked project");
                                            if events.runtime.dispatch_epoch() != epoch || events.enabled != live_events_enabled
                                                || !state.matches(&events.runtime, &events.sheets, events.workbook.as_ref())
                                            {
                                                return Err(text("xlsx.vba-debug-apply-disabled").to_string());
                                            }
                                            Some(state)
                                        } else { None };
                                        let selected = apply_debug_edits(&mut this.document, baseline, edits)?;
                                        if let Some(state) = variables {
                                            let events = this.wb_mut().panels.vba_events.as_mut().expect("checked project");
                                            events.enabled = state.enabled;
                                            state.restore(&events.runtime, &mut events.sheets, events.workbook.as_mut());
                                        }
                                        Ok(selected)
                                    })
                            };
                            match applied {
                                Ok(selection) => {
                                    this.apply_vba_selection(selection);
                                    this.sync_shape_formulas(cx);
                                    this.sync_peers(cx);
                                    if !output.is_empty() {
                                        output.push('\n');
                                    }
                                    output.push_str(&text("xlsx.vba-debug-applied"));
                                }
                                Err(error) => message = DebugMessage::Finished(Err(error)),
                            }
                        }
                        let Some(panel) = this.wb_mut().panels.vba_inspector.as_mut() else {
                            return false;
                        };
                        let Some(run) = panel
                            .debug_run
                            .as_mut()
                            .filter(|run| Arc::ptr_eq(&run.identity, &identity))
                        else {
                            return false;
                        };
                        let output = match message {
                            DebugMessage::Paused {
                                range,
                                module,
                                procedure,
                                locals,
                                truncated,
                                rejected_line,
                                call_stack,
                                caller_locals,
                                watch,
                            } => {
                                panel.debug_form.take();
                                run.remember_stop(module.as_deref(), range, &call_stack);
                                if let Some(expression) = &mut panel.debug_expression {
                                    expression.clear_result();
                                }
                                run.remember_watch_options(&watch, &locals);
                                let output = watch.annotate(debugger::pause_output(
                                    range,
                                    module.as_deref(),
                                    &procedure,
                                    &locals,
                                    truncated,
                                    rejected_line,
                                    &call_stack,
                                ));
                                run.remember_frame_previews(caller_locals, &output);
                                panel.debug_marks.location =
                                    run.paused_module.clone().map(|module| (module, range));
                                let hover = std::rc::Rc::clone(&run.hover);
                                if let Some(index) = run.paused_module.as_ref().and_then(|module| {
                                    panel.modules.iter().position(|candidate| {
                                        candidate.name.to_lowercase() == *module
                                    })
                                }) {
                                    if panel.selected != index {
                                        panel.select_module(index, window, cx);
                                    }
                                    hover.borrow_mut().remember(
                                        module.as_deref(), panel.code.read(cx).text(), range.start, &locals,
                                    );
                                    panel.show_debug_marks(cx);
                                    panel.code.update(cx, |editor, cx| {
                                        let position =
                                            editor.text().offset_to_position(range.start);
                                        editor.set_cursor_position(position, window, cx);
                                    });
                                } else {
                                    hover.borrow_mut().clear();
                                }
                                output
                            }
                            DebugMessage::UserForm { instance, form, response } => {
                                if let Some(prompt) = &mut panel.debug_form && prompt.instance == instance {
                                    prompt.refresh(*form, Some(response), window, cx);
                                } else {
                                    panel.debug_form = Some(super::live_form::ModalFormPrompt::new(instance, *form, Some(response), window, cx));
                                }
                                text("xlsx.vba-debug-form-waiting").to_string()
                            }
                            DebugMessage::InputBox {
                                request,
                                select_range,
                                response,
                            } => {
                                panel.debug_form.take();
                                panel.debug_input = Some(debug_input::Prompt::new(
                                    request,
                                    select_range,
                                    response,
                                    reply_to_input,
                                    window,
                                    cx,
                                ));
                                text("xlsx.vba-debug-input-waiting").to_string()
                            }
                            DebugMessage::Expression { source, result } => {
                                if run.paused
                                    && let Some(expression) = &mut panel.debug_expression
                                {
                                    expression.record_result(source, result);
                                    cx.notify();
                                }
                                return true;
                            }
                            DebugMessage::MessageBox { request, options, response } => {
                                panel.debug_form.take();
                                panel.debug_message = Some(debug_input::MessagePrompt::new(
                                    request, options, response, window, cx,
                                ));
                                text("xlsx.vba-debug-message-waiting").to_string()
                            }
                            DebugMessage::FileDialog { request, response } => {
                                panel.debug_form.take();
                                crate::vba_editor::file_prompt::present(request, response, cx);
                                text("xlsx.vba-debug-file-dialog-waiting").to_string()
                            }
                            DebugMessage::ConditionRejected { source, error } => {
                                run.set_paused(true);
                                if let Some(expression) = &mut panel.debug_expression {
                                    expression.record_result(source, Err(error));
                                }
                                cx.notify();
                                return true;
                            }
                            DebugMessage::Finished(result) => {
                                panel.debug_marks.clear_execution(cx);
                                panel.debug_input.take();
                                panel.debug_message.take();
                                panel.debug_form.take();
                                panel.debug_expression.take();
                                panel.debug_run.take();
                                match result {
                                    Ok(output) if output.is_empty() => {
                                        text("xlsx.vba-debug-finished").to_string()
                                    }
                                    Ok(output) | Err(output) => output,
                                }
                            }
                        };
                        panel
                            .output
                            .update(cx, |field, cx| field.set_value(output, window, cx));
                        cx.notify();
                        panel.debug_run.is_some()
                    })
                    .unwrap_or(false);
                if !active {
                    return;
                }
                cx.background_executor()
                    .timer(std::time::Duration::from_millis(25))
                    .await;
            }
        })
        .detach();
        cx.notify();
    }

    fn control_inspected_debugger(&mut self, action: DebugAction, cx: &mut Context<Self>) {
        if let Some(panel) = self.wb_mut().panels.vba_inspector.as_mut()
            && let Some(run) = panel.debug_run.as_mut()
            && run.control(action)
        {
            panel.debug_marks.clear_execution(cx);
            cx.notify();
        }
    }

    fn break_inspected_debugger(&self, cx: &mut Context<Self>) -> bool {
        let requested = self
            .wb()
            .panels
            .vba_inspector
            .as_ref()
            .and_then(|panel| panel.debug_run.as_ref())
            .is_some_and(debugger::DebugRun::request_break);
        if requested {
            cx.notify();
        }
        requested
    }

    fn set_inspected_next_statement(&mut self, cx: &mut Context<Self>) -> bool {
        let Some(panel) = self.wb().panels.vba_inspector.as_ref() else {
            return false;
        };
        if !panel.debug_run.as_ref().is_some_and(|run| {
            run.paused
                && run.paused_module.as_ref().is_some_and(|module| {
                    panel.modules[panel.selected].name.to_lowercase() == *module
                })
        }) {
            return false;
        }
        let action = set_next_at_caret(panel.code.read(cx));
        self.control_inspected_debugger(action, cx);
        true
    }

    fn navigate_inspected_debugger(
        &mut self,
        navigation: debugger::Navigation,
        window: &mut Window,
        cx: &mut Context<Self>,
    ) {
        let Some(panel) = self.wb_mut().panels.vba_inspector.as_mut() else {
            return;
        };
        let Some(run) = panel.debug_run.as_ref() else {
            return;
        };
        let Some((Some(module), range)) = run.location(navigation) else { return };
        let Some(index) = panel
            .modules
            .iter()
            .position(|item| item.name.to_lowercase() == module)
        else {
            return;
        };
        let output = run.frame_preview(navigation);
        if panel.selected != index {
            panel.select_module(index, window, cx);
        }
        if let Some(output) = output {
            panel.output.update(cx, |field, cx| field.set_value(output, window, cx));
        }
        panel.code.update(cx, |editor, cx| {
            let position = editor.text().offset_to_position(range.start);
            editor.set_cursor_position(position, window, cx);
            editor.focus(window, cx);
        });
        cx.notify();
    }

    fn edit_inspected_breakpoints(
        &mut self,
        clear: bool,
        window: &mut Window,
        cx: &mut Context<Self>,
    ) {
        let Some(panel) = self.wb_mut().panels.vba_inspector.as_mut() else {
            return;
        };
        panel.store_draft(cx);
        let Some(module) = panel.modules.get(panel.selected) else {
            return;
        };
        if !clear && module.kind == ModuleKind::Unknown {
            return;
        }
        let line = panel.code.read(cx).cursor_position().line + 1;
        if !clear && breakpoint_decoration(panel.code.read(cx).text(), line).is_none() {
            return;
        }
        let Ok(mut modules) = panel.breakpoints.lock() else {
            return;
        };
        if clear {
            modules.clear();
        }
        let lines = modules.entry(module.name.to_lowercase()).or_default();
        if !clear && !lines.remove(&line) {
            lines.insert(line);
        }
        let list = lines
            .iter()
            .map(u32::to_string)
            .collect::<Vec<_>>()
            .join(", ");
        drop(modules);
        panel.show_debug_marks(cx);
        let message = format("xlsx.vba-debug-breakpoints", &[("lines", &list)]);
        panel
            .output
            .update(cx, |output, cx| output.set_value(message, window, cx));
    }

    fn run_inspected_to_cursor(&mut self, window: &mut Window, cx: &mut Context<Self>) -> bool {
        if cfg!(target_family = "wasm") || self.is_read_only() {
            return false;
        }
        let Some(panel) = self.wb_mut().panels.vba_inspector.as_mut() else {
            return false;
        };
        let Some(module) = panel
            .modules
            .get(panel.selected)
            .filter(|_| panel.live.is_none())
        else {
            return false;
        };
        let code = panel.code.read(cx);
        let line = code.cursor_position().line + 1;
        if breakpoint_decoration(code.text(), line).is_none() {
            return false;
        }
        let target = Some(module.name.to_lowercase());
        if let Some(run) = panel.debug_run.as_mut() {
            if !run.run_to_line(target, line) {
                return false;
            }
            panel.debug_marks.clear_execution(cx);
            cx.notify();
        } else if module.kind == ModuleKind::Standard {
            select_sub_at_cursor(&panel.code, &panel.procedure, window, cx);
            self.start_inspected_debugger(debugger::Launch::RunToLine(target, line), window, cx);
        } else {
            return false;
        }
        true
    }

    fn focus_inspected_output(&self, window: &mut Window, cx: &mut Context<Self>) {
        let Some(panel) = self.wb().panels.vba_inspector.as_ref() else {
            return;
        };
        if !panel.docked {
            panel.workspace.reveal_output(window, cx);
        }
        if panel.debug_run.as_ref().is_some_and(|run| run.paused)
            && let Some(expression) = &panel.debug_expression
        {
            if !panel.workspace.focus_detached_output(|window, cx| expression.focus(window, cx), cx) {
                expression.focus(window, cx);
            }
        } else if !panel.workspace.focus_detached_output(|window, cx| {
            panel.output.update(cx, |output, cx| output.focus(window, cx));
        }, cx) {
            panel.output.update(cx, |output, cx| output.focus(window, cx));
        }
    }

    fn inspected_debug_shortcut(
        &mut self,
        key: &Keystroke,
        window: &mut Window,
        cx: &mut Context<Self>,
    ) -> bool {
        use debugger::Shortcut;

        let Some(shortcut) = debugger::shortcut(key) else {
            return false;
        };
        if cfg!(target_family = "wasm") || self.is_read_only() {
            return false;
        }
        let Some(panel) = self.wb_mut().panels.vba_inspector.as_mut() else {
            return false;
        };
        let Some(module) = panel.modules.get(panel.selected) else {
            return false;
        };
        if panel.live.is_some() {
            return false;
        }
        let entry_module = module.kind == ModuleKind::Standard;
        match shortcut {
            Shortcut::Break => self.break_inspected_debugger(cx),
            Shortcut::SetNext => self.set_inspected_next_statement(cx),
            Shortcut::ToggleBreakpoint | Shortcut::ClearBreakpoints => {
                self.edit_inspected_breakpoints(shortcut == Shortcut::ClearBreakpoints, window, cx);
                true
            }
            Shortcut::RunToCursor => self.run_inspected_to_cursor(window, cx),
            Shortcut::Run if entry_module && panel.debug_run.is_none() => {
                select_sub_at_cursor(&panel.code, &panel.procedure, window, cx);
                self.start_inspected_debugger(debugger::Launch::Continue, window, cx);
                true
            }
            Shortcut::StepInto | Shortcut::StepOver
                if entry_module && panel.debug_run.is_none() =>
            {
                select_sub_at_cursor(&panel.code, &panel.procedure, window, cx);
                self.start_inspected_debugger(debugger::Launch::Step, window, cx);
                true
            }
            Shortcut::Run | Shortcut::StepInto | Shortcut::StepOver | Shortcut::StepOut => {
                if !panel.debug_run.as_ref().is_some_and(|run| run.paused) {
                    return false;
                }
                let action = match shortcut {
                    Shortcut::Run => DebugAction::Continue,
                    Shortcut::StepInto => DebugAction::StepInto,
                    Shortcut::StepOver => DebugAction::StepOver,
                    Shortcut::StepOut => DebugAction::StepOut,
                    _ => unreachable!(),
                };
                self.control_inspected_debugger(action, cx);
                true
            }
        }
    }
}

pub(super) fn reply_to_input(
    editor: &mut BaseEditor,
    submit: bool,
    window: &mut Window,
    cx: &mut Context<BaseEditor>,
) {
    if input_is_picking(editor) {
        editor.finish_sheet_range_pick(!submit, window, cx);
    }
    if let Some(panel) = editor.wb_mut().panels.vba_inspector.as_mut()
        && let Some(input) = panel.debug_input.take()
    {
        input.respond(submit, cx);
        panel.code.update(cx, |editor, cx| editor.focus(window, cx));
        cx.notify();
    }
}

fn input_is_picking(editor: &BaseEditor) -> bool {
    editor
        .wb()
        .panels
        .vba_inspector
        .as_ref()
        .and_then(|panel| panel.debug_input.as_ref())
        .is_some_and(|prompt| prompt.is_picking(editor))
}

pub(super) fn reply_to_message(
    editor: &mut BaseEditor,
    result: MessageBoxResult,
    window: &mut Window,
    cx: &mut Context<BaseEditor>,
) {
    if let Some(panel) = editor.wb_mut().panels.vba_inspector.as_mut()
        && let Some(message) = panel.debug_message.take()
    {
        message.respond(result);
        panel.code.update(cx, |editor, cx| editor.focus(window, cx));
        cx.notify();
    }
}

pub(super) fn code_container(cx: &mut Context<BaseEditor>) -> Div {
    div().capture_key_down(cx.listener(|this, event: &KeyDownEvent, window, cx| {
        let handled = if is_vba_workspace_key(&event.keystroke) {
            this.focus_handle.focus(window, cx);
            true
        } else if super::form_canvas::is_view_object(&event.keystroke) {
            this.show_selected_form_designer(window, cx)
        } else if crate::vba_editor::comments::shortcut(&event.keystroke) {
            if !this.is_read_only()
                && let Some(panel) = this.wb_mut().panels.vba_inspector.as_mut()
                && panel.debug_run.is_none()
                && panel.modules.get(panel.selected).is_some_and(|module| !module.read_only)
            {
                crate::vba_editor::comments::apply(&panel.code, window, cx);
                panel.store_draft(cx);
            }
            true
        } else if is_vba_definition_key(&event.keystroke) {
            this.jump_to_inspected_definition(window, cx);
            true
        } else if is_vba_definition_back_key(&event.keystroke) {
            this.return_to_inspected_definition_origin(window, cx);
            true
        } else if let Some(forward) = vba_procedure_direction(&event.keystroke) {
            if let Some(panel) = this.wb().panels.vba_inspector.as_ref() {
                navigate_vba_procedures(&panel.code, forward, window, cx);
            }
            true
        } else if is_vba_format_key(&event.keystroke) {
            this.format_vba_code(window, cx);
            true
        } else if is_vba_wrap_key(&event.keystroke) {
            this.toggle_inspected_vba_wrap(window, cx);
            true
        } else if is_vba_immediate_key(&event.keystroke) {
            this.focus_inspected_output(window, cx);
            true
        } else if let Some(kind) = project_search::navigation_key(&event.keystroke) {
            this.navigate_vba_project(kind, window, cx);
            true
        } else if project_search::is_shortcut(&event.keystroke) {
            this.focus_vba_project_search(window, cx);
            true
        } else {
            this.inspected_debug_shortcut(&event.keystroke, window, cx)
        };
        if handled {
            window.prevent_default();
            cx.stop_propagation();
        }
    }))
}

pub(super) fn toolbar(
    panel: &super::VbaInspector,
    read_only: bool,
    cx: &mut Context<BaseEditor>,
) -> Div {
    let module = &panel.modules[panel.selected];
    let usable = !cfg!(target_family = "wasm") && !read_only;
    let mut row = div().flex().flex_wrap().gap_2().child(
        action_button("vba-inspector-breakpoint")
            .label(text("xlsx.vba-debug-toggle-breakpoint"))
            .disabled(!usable || module.kind == ModuleKind::Unknown)
            .on_click(cx.listener(|this, _, window, cx| {
                this.edit_inspected_breakpoints(false, window, cx)
            })),
    );
    if let Some(run) = &panel.debug_run {
        row = row.child(
            action_button("vba-debug-break")
                .label(text("xlsx.vba-debug-break"))
                .disabled(!run.can_break())
                .on_click(cx.listener(|this, _, _, cx| {
                    this.break_inspected_debugger(cx);
                })),
        );
        row = row.children(debugger::watch_button(
            run,
            "vba-inspector-watch",
            |editor, name, cx| {
                if let Some(run) = editor
                    .wb_mut()
                    .panels
                    .vba_inspector
                    .as_mut()
                    .and_then(|panel| panel.debug_run.as_mut())
                    && run.set_watch(name)
                {
                    cx.notify();
                }
            },
            cx,
        ));
        for (id, label, action) in debugger::ACTIONS {
            row = row.child(
                action_button(id)
                    .label(text(label))
                    .disabled(!run.paused && action != DebugAction::Stop)
                    .on_click(cx.listener(move |this, _, window, cx| {
                        if action == DebugAction::Stop && input_is_picking(this) {
                            this.finish_sheet_range_pick(true, window, cx);
                        }
                        this.control_inspected_debugger(action, cx)
                    })),
            );
        }
        for (id, label, navigation) in debugger::NAVIGATION {
            row = row.child(
                action_button(id)
                    .label(text(label))
                    .disabled(run.location(navigation).is_none())
                    .on_click(cx.listener(move |this, _, window, cx| {
                        this.navigate_inspected_debugger(navigation, window, cx);
                    })),
            );
        }
        let frames: Vec<_> = run.stack_menu().collect();
        if !frames.is_empty() {
            let owner = cx.entity().downgrade();
            row = row.child(
                action_button("vba-inspector-call-stack")
                    .label(text("xlsx.vba-debug-call-stack"))
                    .dropdown_menu(move |menu, window, cx| {
                        let items: Vec<_> = frames
                            .iter()
                            .map(|(label, navigation)| {
                                let navigation = *navigation;
                                MenuItem::new("vba-inspector-frame", label.clone())
                                    .on(move |this, window, cx| {
                                        this.navigate_inspected_debugger(navigation, window, cx);
                                    })
                                    .into()
                            })
                            .collect();
                        fill_menu(menu.min_w(px(180.)), &items, &owner, window, cx)
                    }),
            );
        }
        row = row.child(
            action_button("vba-inspector-debug-run-to-cursor")
                .label(text("xlsx.vba-debug-run-to-cursor"))
                .disabled(!run.paused)
                .on_click(cx.listener(|this, _, window, cx| {
                    this.run_inspected_to_cursor(window, cx);
                })),
        );
        row = row.child(
            action_button("vba-inspector-debug-set-next")
                .label(text("xlsx.vba-debug-set-next"))
                .disabled(
                    !run.paused
                        || run.paused_module.as_deref() != Some(&module.name.to_lowercase()),
                )
                .on_click(cx.listener(|this, _, _, cx| {
                    this.set_inspected_next_statement(cx);
                })),
        );
    } else {
        row = row.child(
            action_button("vba-inspector-debug")
                .label(text("xlsx.vba-debug-copy"))
                .disabled(!usable || module.kind != ModuleKind::Standard)
                .on_click(cx.listener(|this, _, window, cx| {
                    this.start_inspected_debugger(debugger::Launch::Step, window, cx)
                })),
        );
        row = row.child(
            action_button("vba-inspector-debug-apply")
                .label(text("xlsx.vba-debug-apply"))
                .disabled(!usable || module.kind != ModuleKind::Standard)
                .on_click(cx.listener(|this, _, window, cx| {
                    if this.wb().panels.vba_events.is_none() {
                        if let Some(panel) = this.wb_mut().panels.vba_inspector.as_mut() {
                            panel.output.update(cx, |output, cx| {
                                output.set_value(text("xlsx.vba-debug-apply-disabled"), window, cx)
                            });
                        }
                        return;
                    }
                    this.start_inspected_debugger_entry(
                        debugger::Launch::Step, None, true, false, window, cx,
                    );
                })),
        );
    }
    row
}

#[cfg(test)]
mod tests {
    use super::{
        Arc, DebugAction, DebugMessage, Document, Module, ModuleKind, ReferenceBindings, debugger,
        project_loader,
    };
    use std::time::Duration;

    #[cfg(target_os = "macos")]
    #[test]
    fn vba_live_macos_step_choices_keep_stop_and_cancel_independent_of_radio_state() {
        use core_foundation_sys::user_notification::*;
        for (index, action) in [DebugAction::StepInto, DebugAction::StepOver, DebugAction::StepOut]
            .into_iter().enumerate()
        {
            let selected = CFUserNotificationCheckBoxChecked(index as isize);
            assert_eq!(super::mac_live_action(selected | kCFUserNotificationAlternateResponse), action);
            assert_eq!(super::mac_live_action(selected | kCFUserNotificationDefaultResponse), DebugAction::Continue);
            for response in [kCFUserNotificationOtherResponse, kCFUserNotificationCancelResponse] {
                assert_eq!(super::mac_live_action(selected | response), DebugAction::Stop);
            }
        }
        assert_eq!(super::mac_live_action(kCFUserNotificationAlternateResponse), DebugAction::Stop);
    }

    #[test]
    fn vba_live_step_choices_cancel_at_every_depth() {
        for (answers, action) in [
            (vec![true], DebugAction::Continue),
            (vec![false,true], DebugAction::StepInto),
            (vec![false,false,true], DebugAction::StepOver),
            (vec![false,false,false], DebugAction::StepOut),
            (vec![], DebugAction::Stop),
            (vec![false], DebugAction::Stop),
            (vec![false,false], DebugAction::Stop),
        ] {
            let mut answers = answers.into_iter();
            assert_eq!(super::select_live_action(|_, _| answers.next()), action);
        }
    }

    #[test]
    fn vba_live_selection_and_calculate_trace_only_the_requested_real_event() {
        use super::VbaInspectorDebugExtCrate as _;
        use crate::ext::*;
        use crate::shell::{app_hooks, editor::BaseEditor, format::{Driver, FormatDriver}};
        use gpui_kit::{AppContext as _, HeadlessAppContext, NoopTextSystem, px, size};
        use ibis_formats::Kind;

        static DRIVER: Driver<crate::Workbook> = Driver::new();
        static DRIVERS: [(Kind, &dyn FormatDriver); 1] = [(Kind::Workbook, &DRIVER)];
        app_hooks::register(app_hooks::AppHooks { app_init: gpui_kit::component::init, drivers: &DRIVERS });
        let mut app = HeadlessAppContext::new(Arc::new(NoopTextSystem));
        app.update(gpui_kit::component::init);
        let home = app.open_window(size(px(900.), px(600.)), |window, cx| {
            cx.new(|cx| BaseEditor::new(ibis_formats::blank(Kind::Workbook), window, cx))
        }).unwrap();
        let module = |name: &str, source: &str| Module {
            code_page: 1252, compiler_constants: Arc::default(), name: name.into(), kind: ModuleKind::Document,
            source: source.into(), draft: None, read_only: false, design: None, form_objects: None,
        };
        let dir = tempfile::tempdir().unwrap();
        let modules = [module("Sheet1", r#"
Private Sub Worksheet_Activate()
    Debug.Print "sheet on"
End Sub
Private Sub Worksheet_Deactivate()
    Debug.Print "sheet off"
End Sub
Private Sub Worksheet_BeforeRightClick(ByVal Target As Range, Cancel As Boolean)
    Cancel = True
End Sub
Private Sub Worksheet_BeforeDoubleClick(ByVal Target As Range, Cancel As Boolean)
    Cancel = True
End Sub
Private Sub Worksheet_SelectionChange(ByVal Target As Range)
    Open "observed.txt" For Output As #1
    Print #1, Target.Address
    Close #1
    Debug.Print Target.Address
End Sub
Private Sub Worksheet_Calculate()
    Debug.Print "calculated"
End Sub
"#), module("ThisWorkbook", r#"
Private Sub Workbook_NewSheet(ByVal Sh As Object)
    Debug.Print "added " & Sh.Name
End Sub
Private Sub Workbook_SheetBeforeDelete(ByVal Sh As Object)
    Debug.Print "removed " & Sh.Name
End Sub
Private Sub Workbook_BeforeClose(Cancel As Boolean)
    Cancel = True
End Sub
Private Sub Workbook_BeforeSave(ByVal SaveAsUI As Boolean, Cancel As Boolean)
    Cancel = SaveAsUI
End Sub
Private Sub Workbook_BeforePrint(Cancel As Boolean)
    Cancel = True
End Sub
Private Sub Workbook_AfterSave(ByVal Success As Boolean)
    Debug.Print Success
End Sub
Private Sub Workbook_SheetActivate(ByVal Sh As Object)
    Debug.Print "book on"
End Sub
Private Sub Workbook_SheetDeactivate(ByVal Sh As Object)
    Debug.Print "book off"
End Sub
Private Sub Workbook_SheetBeforeRightClick(ByVal Sh As Object, ByVal Target As Range, Cancel As Boolean)
    Debug.Print Cancel
End Sub
Private Sub Workbook_SheetBeforeDoubleClick(ByVal Sh As Object, ByVal Target As Range, Cancel As Boolean)
    Cancel = False
End Sub
Private Sub Workbook_SheetSelectionChange(ByVal Sh As Object, ByVal Target As Range)
    Debug.Print "selected"
End Sub
Private Sub Workbook_SheetCalculate(ByVal Sh As Object)
    Debug.Print "book"
End Sub
"#)];
        app.update(|cx| {
            home.update(cx, |editor, window, cx| {
                editor.document.set_file(Some(dir.path().join("Live.xlsm").to_str().unwrap().into()));
                editor.open_vba_inspector(window, cx);
                let sheet = editor.current_slide;
                editor.wb_mut().panels.vba_events = Some(Box::new(super::super::build_workbook_events(
                    &modules, &[(sheet, "Sheet1".into())], Some(1), &[], Default::default(),
                ).unwrap()));
                editor.set_live_event_trace(Some(super::LiveEvent::SelectionChange), window, cx);
                editor.dispatch_vba_calculation(vec![sheet], cx);
                let before = editor.vba_selection_snapshot();
                editor.dispatch_vba_selection_change(before.clone(), cx);
                assert!(editor.wb().panels.vba_inspector.as_ref().unwrap().live_event_trace.is_some());
                editor.set_cell(2, 2);
                editor.dispatch_vba_selection_change(before, cx);
            }).unwrap();
        });
        app.run_until_parked();
        assert_eq!(std::fs::read_to_string(dir.path().join("observed.txt")).unwrap().trim(), "$C$3");
        app.update(|cx| {
            home.update(cx, |editor, window, cx| {
                let panel = editor.wb().panels.vba_inspector.as_ref().unwrap();
                assert!(panel.live_event_trace.is_none());
                let output = panel.output.read(cx).value().to_ascii_lowercase();
                assert!(output.contains("!c3") && output.contains("workbook_sheetselectionchange"), "{output}");
                assert!(!output.contains("worksheet_calculate"));
                editor.set_live_event_trace(Some(super::LiveEvent::Calculate), window, cx);
                editor.dispatch_vba_calculation(vec![editor.current_slide], cx);
            }).unwrap();
        });
        app.run_until_parked();
        app.update(|cx| {
            home.update(cx, |editor, _, cx| {
                let panel = editor.wb().panels.vba_inspector.as_ref().unwrap();
                assert!(panel.live_event_trace.is_none());
                let output = panel.output.read(cx).value().to_ascii_lowercase();
                assert!(output.find("worksheet_calculate").unwrap() < output.find("workbook_sheetcalculate").unwrap());
                let events = editor.wb().panels.vba_events.as_ref().unwrap();
                assert_eq!(events.runtime.event_output(), "calculated\nbook\n$C$3\nselected\ncalculated\nbook");
            }).unwrap();
        });
        use super::LiveEvent;
        use super::super::SheetClickEvent::{Double, Right};
        use super::BookEvent;
        for callback in [BookEvent::BeforeClose, BookEvent::BeforeSave, BookEvent::BeforePrint, BookEvent::AfterSave] {
            app.update(|cx| {
                home.update(cx, |editor, window, cx| {
                    editor.arm_live_callback(Some(LiveEvent::Workbook(callback)), Some(|message| {
                        assert!(message.to_ascii_lowercase().contains("workbook_"), "{message}");
                        ibis_vba::DebugAction::StepOver
                    }), window, cx);
                    let mut cancel = false;
                    let argument = matches!(callback, BookEvent::BeforeSave | BookEvent::AfterSave).then_some(true);
                    let veto = (callback != BookEvent::AfterSave).then_some(&mut cancel);
                    editor.dispatch_vba_workbook_callback(callback.name(), argument, veto, cx).unwrap();
                    assert_eq!(cancel, callback != BookEvent::AfterSave);
                }).unwrap();
            });
            app.run_until_parked();
            app.update(|cx| {
                home.update(cx, |editor, _, cx| {
                    let panel = editor.wb().panels.vba_inspector.as_ref().unwrap();
                    assert!(panel.live_event_trace.is_none());
                    let output = panel.output.read(cx).value().to_ascii_lowercase();
                    assert!(output.contains(&callback.name().to_ascii_lowercase()), "{output}");
                }).unwrap();
            });
        }
        for (event, suffix) in [
            (LiveEvent::Activate, "activate"),
            (LiveEvent::Deactivate, "deactivate"),
            (LiveEvent::Click(Right), "beforerightclick"),
            (LiveEvent::Click(Double), "beforedoubleclick"),
        ] {
            app.update(|cx| {
                home.update(cx, |editor, window, cx| {
                    editor.set_live_event_trace(Some(event), window, cx);
                    if let LiveEvent::Click(action) = event {
                        let cancelled = editor.dispatch_vba_before_sheet_click(action, 1, 3, cx);
                        assert_eq!(cancelled, action == Right);
                    } else {
                        editor.dispatch_vba_sheet_activation(editor.current_slide, event == LiveEvent::Activate, cx);
                    }
                }).unwrap();
            });
            app.run_until_parked();
            app.update(|cx| {
                home.update(cx, |editor, _, cx| {
                    let panel = editor.wb().panels.vba_inspector.as_ref().unwrap();
                    assert!(panel.live_event_trace.is_none());
                    let output = panel.output.read(cx).value().to_ascii_lowercase();
                    let sheet = output.find(&format!("worksheet_{suffix}")).unwrap();
                    let book = output.find(&format!("workbook_sheet{suffix}")).unwrap();
                    assert!(sheet < book, "{output}");
                    if matches!(event, LiveEvent::Click(_)) {
                        assert!(output.contains("!d2"), "{output}");
                    }
                }).unwrap();
            });
        }
        let added = app.update(|cx| {
            home.update(cx, |editor, window, cx| {
                use ibis_doc_model::{Command, SheetCommand};
                let sheet = editor.document.ids().new_slide_id();
                let shape = editor.document.ids().new_shape_id();
                editor.document.execute(vec![Command::Sheet(SheetCommand::AddSheet {
                    index: 1, name: "TraceSheet".into(), sheet, shape,
                })]).unwrap();
                editor.set_live_event_trace(Some(LiveEvent::Workbook(BookEvent::NewSheet)), window, cx);
                editor.dispatch_vba_new_sheet(sheet, true, cx);
                sheet
            }).unwrap()
        });
        app.run_until_parked();
        app.update(|cx| {
            home.update(cx, |editor, window, cx| {
                let panel = editor.wb().panels.vba_inspector.as_ref().unwrap();
                let output = panel.output.read(cx).value().to_ascii_lowercase();
                assert!(output.contains("workbook_newsheet") && output.contains("tracesheet"), "{output}");
                editor.set_live_event_trace(Some(LiveEvent::BeforeDelete), window, cx);
                let undo = editor.document.undo_len();
                assert!(editor.dispatch_confirmed_vba_sheet_delete(added, cx));
                assert_eq!(editor.document.undo_len(), undo + 1);
                assert!(editor.document.presentation().slide(added).is_none());
            }).unwrap();
        });
        app.run_until_parked();
        app.update(|cx| {
            home.update(cx, |editor, _, cx| {
                let panel = editor.wb().panels.vba_inspector.as_ref().unwrap();
                let output = panel.output.read(cx).value().to_ascii_lowercase();
                assert!(output.contains("workbook_sheetbeforedelete") && output.contains("tracesheet"), "{output}");
                let events = editor.wb().panels.vba_events.as_ref().unwrap();
                assert!(events.runtime.event_output().ends_with("added TraceSheet\nremoved TraceSheet"));
            }).unwrap();
        });
    }

    #[test]
    fn vba_live_change_trace_observes_real_cell_entry_once_and_preserves_undo() {
        use super::VbaInspectorDebugExtCrate as _;
        use crate::cell_edit::EditMode;
        use crate::ext::*;
        use crate::shell::{app_hooks, editor::BaseEditor, format::{Driver, FormatDriver}};
        use gpui_kit::{AppContext as _, Context, HeadlessAppContext, NoopTextSystem, px, size};
        use ibis_doc_model::CellValue;
        use ibis_formats::Kind;

        static DRIVER: Driver<crate::Workbook> = Driver::new();
        static DRIVERS: [(Kind, &dyn FormatDriver); 1] = [(Kind::Workbook, &DRIVER)];
        app_hooks::register(app_hooks::AppHooks { app_init: gpui_kit::component::init, drivers: &DRIVERS });
        let mut app = HeadlessAppContext::new(Arc::new(NoopTextSystem));
        app.update(gpui_kit::component::init);
        let home = app.open_window(size(px(900.), px(600.)), |window, cx| {
            cx.new(|cx| BaseEditor::new(ibis_formats::blank(Kind::Workbook), window, cx))
        }).unwrap();
        let module = |name: &str, source: &str| Module {
            code_page: 1252, compiler_constants: Arc::default(), name: name.into(), kind: ModuleKind::Document,
            source: source.into(), draft: None, read_only: false, design: None, form_objects: None,
        };
        let modules = [module("Sheet1", r#"
Private calls As Long
Private Sub Worksheet_Change(ByVal Target As Range)
    Dim count As Long
    calls = calls + 1
    count = calls
    Application.EnableEvents = False
    Range("E1").Value2 = count
    Application.EnableEvents = True
    Debug.Print "sheet:" & Target.Address & ":" & count
    Call CheckCount(count)
End Sub
Private Sub CheckCount(ByVal expected As Long)
    If expected < 0 Then Err.Raise 5
End Sub
"#), module("ThisWorkbook", r#"
Private Sub Workbook_SheetChange(ByVal Sh As Object, ByVal Target As Range)
    Debug.Print "book:" & Target.Address & ":" & Sh.Range("E1").Value2
    Dim i As Long, last As Long
    For i = 1 To 180
        last = i
    Next
    last = 0
End Sub
"#)];
        let edit = |editor: &mut BaseEditor, column, row, value, cx: &mut Context<BaseEditor>| {
            editor.set_cell(column, row);
            editor.begin_cell_edit(EditMode::Edit, false, cx);
            editor.replace_cell_text(0, 0, value, cx);
            editor.commit_cell_edit(cx);
        };
        app.update(|cx| {
            home.update(cx, |editor, window, cx| {
                editor.open_vba_inspector(window, cx);
                let sheet = editor.current_slide;
                let events = super::super::build_workbook_events(
                    &modules, &[(sheet, "Sheet1".into())], Some(1), &[], Default::default(),
                ).unwrap();
                editor.wb_mut().panels.vba_events = Some(Box::new(events));
                edit(editor, 0, 0, "10", cx);
                let settings = &editor.wb().panels.vba_inspector.as_ref().unwrap().breakpoints;
                settings.add_trace_watch("Sheet1", "Worksheet_Change", "count + 17");
                settings.add_trace_condition("Sheet1", "Worksheet_Change", "count", true);
                settings.add_trace_condition("ThisWorkbook", "Workbook_SheetChange", "i = 180", false);
                settings.lock().unwrap().entry("thisworkbook".into()).or_default().insert(8);
                settings.lock().unwrap().entry("sheet1".into()).or_default().insert(7);
                settings.lock().unwrap().entry("sheet1".into()).or_default().insert(14);
                settings.add_trace_watch("Sheet2", "Worksheet_Change", "count + 99");
                editor.set_live_event_trace(Some(super::LiveEvent::Change), window, cx);
                editor.wb_mut().panels.vba_events.as_mut().unwrap().enabled = false;
                edit(editor, 1, 1, "20", cx);
                assert!(editor.wb().panels.vba_inspector.as_ref().unwrap().live_event_trace.is_some());
                editor.wb_mut().panels.vba_events.as_mut().unwrap().enabled = true;
                let undo_before = editor.document.undo_len();
                edit(editor, 2, 2, "30", cx);
                assert_eq!(editor.document.undo_len(), undo_before + 1);
                let (_, sheet) = editor.current_sheet().unwrap();
                assert_eq!(sheet.cell(2, 2).unwrap().value, CellValue::Number(30.));
                assert_eq!(sheet.cell(0, 4).unwrap().value, CellValue::Number(2.));
                assert!(editor.wb().panels.vba_inspector.as_ref().unwrap().live_event_trace.is_none());
                let events = editor.wb().panels.vba_events.as_ref().unwrap();
                assert_eq!(events.runtime.event_output(), "sheet:$A$1:1\nbook:$A$1:1\nsheet:$C$3:2\nbook:$C$3:2");
            }).unwrap();
        });
        app.run_until_parked();
        app.update(|cx| {
            home.update(cx, |editor, window, cx| {
                let output = editor.wb().panels.vba_inspector.as_ref().unwrap().output.clone();
                let recorded = output.read(cx).value().to_string();
                assert!(recorded.contains("!C3"), "{recorded}");
                assert!(recorded.to_lowercase().contains("↑ sheet1.worksheet_change.count = 2"), "{recorded}");
                assert!(recorded.contains("count = 2"), "{recorded}");
                assert!(recorded.contains("? count + 17 = 19"), "{recorded}");
                assert!(recorded.contains("◆ count = 2"), "{recorded}");
                assert!(recorded.contains("● = 7"), "{recorded}");
                assert!(recorded.contains("◆ i = 180 = True"), "{recorded}");
                assert!(recorded.contains("● = 8"), "{recorded}");
                assert!(!recorded.contains("count + 99"));
                let lower = recorded.to_ascii_lowercase();
                assert!(lower.find("worksheet_change").unwrap() < lower.find("workbook_sheetchange").unwrap());
                assert!(!recorded.contains("!B2"));
                edit(editor, 3, 3, "40", cx);
                assert_eq!(output.read(cx).value().as_str(), recorded);
                assert_eq!(editor.current_sheet().unwrap().1.cell(0, 4).unwrap().value, CellValue::Number(3.));
                editor.document.undo();
                let (_, sheet) = editor.current_sheet().unwrap();
                assert_eq!(sheet.cell(0, 4).unwrap().value, CellValue::Number(2.));
                assert!(sheet.cell(3, 3).is_none_or(|cell| cell.value == CellValue::Empty));
                thread_local! {
                    static STOPS: std::cell::RefCell<Vec<String>> = const { std::cell::RefCell::new(Vec::new()) };
                }
                editor.set_live_event_trace(Some(super::LiveEvent::Change), window, cx);
                let panel = editor.wb_mut().panels.vba_inspector.as_mut().unwrap();
                // Stop at the call, then enter the unmarked child and inspect both frames.
                {
                    let mut points = panel.breakpoints.lock().unwrap();
                    let lines = points.entry("sheet1".into()).or_default();
                    lines.remove(&14);
                    lines.insert(11);
                }
                panel.live_event_trace.as_mut().unwrap().2 = Some(|message| {
                    STOPS.with_borrow_mut(|stops| {
                        stops.push(message.to_owned());
                        let step = stops.len() == 1 || message.lines().next().unwrap().ends_with("[11]");
                        #[cfg(windows)]
                        {
                            let captions = ["Continue", "Into", "Over", "Out", "Stop"].map(String::from);
                            super::live_dialog::run_dialog(message, captions, Some(if step { 3 } else { 1 }))
                                .expect("native live event prompt")
                        }
                        #[cfg(not(windows))]
                        if step {
                            ibis_vba::DebugAction::StepInto
                        } else {
                            ibis_vba::DebugAction::Continue
                        }
                    })
                });
                let before = editor.document.undo_len();
                edit(editor, 4, 4, "50", cx);
                let stops = STOPS.with_borrow_mut(std::mem::take);
                assert!(stops.len() >= 3, "{stops:?}");
                assert!(stops.iter().any(|msg| {
                    let prompt = msg.to_lowercase();
                    // Undo restored the cells, but not the module-level calls counter.
                    prompt.contains("checkcount  [14]") && prompt.contains("expected = 4")
                        && prompt.contains("↑ sheet1.worksheet_change.count = 4")
                        && prompt.contains("↑ sheet1.worksheet_change [11]")
                }), "{stops:?}");
                assert_ne!(stops[0].lines().next(), stops[1].lines().next());
                assert!(stops.iter().any(|msg| msg.to_lowercase().contains("worksheet_change") && msg.contains("[7]")), "{stops:?}");
                assert!(stops.iter().any(|msg| msg.to_lowercase().contains("workbook_sheetchange") && msg.contains("i = 180")), "{stops:?}");
                assert_eq!(editor.document.undo_len(), before + 1);
                assert!(editor.wb().panels.vba_inspector.as_ref().unwrap().live_event_trace.is_none());

            }).unwrap();
        });
    }

    #[test]
    fn vba_pending_edits_do_not_inherit_a_reopened_projects_permission() {
        use crate::vba_host::WorkbookEventRuntime;
        let runtime = WorkbookEventRuntime::default();
        let same = runtime.project_guard();
        assert!(same(&runtime.clone()));
        let mut replacement = WorkbookEventRuntime::default();
        assert!(!same(&replacement));
        replacement.share_objects_from(&runtime);
        assert!(!same(&replacement));
        drop(runtime);
        assert!(!same(&replacement));
    }

    #[test]
    fn vba_debug_edits_replay_once_and_reject_a_changed_workbook() {
        let mut document = Document::new(ibis_formats::blank(ibis_formats::Kind::Workbook));
        let baseline = (document.presentation().clone(), None);
        let sheet = baseline.0.slides[0].id;
        let mut copy = Document::new(baseline.0.clone());
        let source = Module {
            code_page: 1252,
            compiler_constants: Arc::default(),
            name: "Runner".into(),
            kind: ModuleKind::Standard,
            source: "Sub Main()\n Range(\"A1:B1\").Value2 = 7\nEnd Sub".into(),
            draft: None,
            read_only: false,
            design: None,
            form_objects: None,
        };
        let mut project = project_loader(&[source], 0, Vec::new(), Default::default())().unwrap();
        let runtime = crate::vba_host::WorkbookEventRuntime::for_runner(&project);
        runtime.capture_debug_edits();
        project.invoke(&mut copy, sheet, "Main", &[]).unwrap();
        let commands = runtime.take_debug_edits();
        assert!(!commands.is_empty());
        let edits = |commands| super::DebugEdits {
            commands, result: copy.presentation().clone(), selection: project.selection(),
        };
        super::apply_debug_edits(&mut document, &baseline, edits(commands.clone())).unwrap();
        assert_eq!(document.undo_len(), 1);
        assert_eq!(document.presentation(), copy.presentation());
        assert!(super::apply_debug_edits(&mut document, &baseline, edits(commands)).is_err());
        assert_eq!(document.undo_len(), 1);
        document.undo();
        assert_eq!(document.presentation(), &baseline.0);
    }

    #[test]
    fn vba_debugger_stops_inside_sheet_change_with_a_real_multi_cell_target() {
        let original = Document::new(ibis_formats::blank(ibis_formats::Kind::Workbook));
        let mut copy = Document::new(original.presentation().clone());
        let sheet = copy.presentation().slides[0].id;
        let module = Module {
            code_page: 1252,
            compiler_constants: Arc::default(),
            name: "Sheet1".into(),
            kind: ModuleKind::Document,
            source: "Private Sub Worksheet_Change(ByVal Target As Range)\n    Debug.Print Target.Address\n    If Target.Count > 1 Then Range(\"Z1\") = 9\nEnd Sub".into(),
            draft: None, read_only: false, design: None, form_objects: None,
        };
        let (mut run, updates) = debugger::start_run(
            debugger::DebugSettings::default(),
            debugger::Launch::Step,
            move |debugger, dialogs| {
                let mut events = super::super::build_workbook_events(
                    &[module], &[(sheet, "Sheet1".into())], None, &[], Default::default(),
                )?;
                super::debug_event(super::LiveEvent::Change,
                    &mut copy, &mut events, sheet,
                    vec![ibis_doc_model::CellRange { first_row: 1, last_row: 3, first_column: 2, last_column: 2 }],
                    debugger, dialogs,
                )
            },
        ).unwrap();
        let next = || updates.recv_timeout(Duration::from_secs(5)).unwrap();
        let first = next();
        assert!(
            matches!(&first, DebugMessage::Paused { range, module: Some(name), .. } if range.line == 2 && name == "sheet1"),
            "unexpected debugger message: {first:?}"
        );
        run.paused = true;
        assert!(run.control(DebugAction::Continue));
        let finished = next();
        assert!(
            matches!(&finished, DebugMessage::Finished(Ok(output)) if output == "$C$2:$C$4\n$Z$1"),
            "unexpected debugger message: {finished:?}"
        );
        let sheet = ibis_doc_model::sheet_calc::sheet_of_slide(&original.presentation().slides[0]).unwrap();
        assert!(sheet.cell(0, 25).is_none());
    }

    #[test]
    fn vba_debugger_replays_selection_event_and_breaks_in_both_document_modules() {

        assert_sheet_replay(
            super::LiveEvent::SelectionChange,
            "Private Sub Worksheet_SelectionChange(ByVal Target As Range)\nDebug.Print \"sheet:\" & Target.Address\nRange(\"Z1\").Value2 = Target.Areas.Count\nEnd Sub",
            "Private Sub Workbook_SheetSelectionChange(ByVal Sh As Object, ByVal Target As Range)\nDebug.Print \"book:\" & Sh.Range(\"Z1\").Value2 & \":\" & Target.Address\nEnd Sub",
            "sheet:$C$2:$C$4,$E$6\nbook:2:$C$2:$C$4,$E$6",
        );
    }

    #[test]
    fn vba_debugger_replays_targetless_handlers_without_passing_the_selection() {
        for (event, suffix) in [
            (super::LiveEvent::Calculate, "Calculate"),
            (super::LiveEvent::Activate, "Activate"),
            (super::LiveEvent::Deactivate, "Deactivate"),
            (super::LiveEvent::BeforeDelete, "BeforeDelete"),
        ] {
            assert_sheet_replay(
                event,
                &format!("Private Sub Worksheet_{suffix}()\nDebug.Print \"sheet\"\nRange(\"Z1\").Value2 = 42\nEnd Sub"),
                &format!("Private Sub Workbook_Sheet{suffix}(ByVal Sh As Object)\nDebug.Print Sh.Range(\"Z1\").Value2\nEnd Sub"),
                "sheet\n42",
            );
        }
    }

    #[test]
    fn vba_debugger_click_replay_shares_cancel_across_document_modules() {
        use super::super::SheetClickEvent;
        for (action, suffix) in [
            (SheetClickEvent::Double, "BeforeDoubleClick"),
            (SheetClickEvent::Right, "BeforeRightClick"),
        ] {
            assert_sheet_replay(
                super::LiveEvent::Click(action),
                &format!("Private Sub Worksheet_{suffix}(ByVal Target As Range, Cancel As Boolean)\nDebug.Print Target.Address\nCancel = True\nEnd Sub"),
                &format!("Private Sub Workbook_Sheet{suffix}(ByVal Sh As Object, ByVal Target As Range, Cancel As Boolean)\nDebug.Print Target.Address & CStr(Cancel)\nCancel = False\nEnd Sub"),
                "$C$2\n$C$2True",
            );
        }
    }

    #[test]
    fn vba_workbook_copy_breaks_before_close_print_and_save_without_performing_the_action() {
        use super::BookEvent;
        for (callback, args, body, expected) in [
            (BookEvent::Open, "", "Debug.Print 10", "10"),
            (BookEvent::Activate, "", "Debug.Print 11", "11"),
            (BookEvent::Deactivate, "", "Debug.Print 12", "12"),
            (BookEvent::NewSheet, "ByVal Sh As Object", "Debug.Print Sh.Range(\"A1\").Address", "$A$1"),
            (BookEvent::BeforeClose, "Cancel As Boolean", "Cancel = True\nDebug.Print Cancel", "True"),
            (BookEvent::BeforePrint, "Cancel As Boolean", "Debug.Print Cancel", "False"),
            (BookEvent::BeforeSave, "ByVal SaveAsUI As Boolean, Cancel As Boolean", "Debug.Print SaveAsUI, Cancel", "False\tFalse"),
            (BookEvent::BeforeSaveAs, "ByVal SaveAsUI As Boolean, Cancel As Boolean", "Cancel = SaveAsUI\nDebug.Print SaveAsUI, Cancel", "True\tTrue"),
            (BookEvent::AfterFailedSave, "ByVal Success As Boolean", "Debug.Print Success", "False"),
            (BookEvent::AfterSave, "ByVal Success As Boolean", "Debug.Print Success", "True"),
        ] {
            assert_sheet_replay(
                super::LiveEvent::Workbook(callback),
                "Private Sub Worksheet_Activate()\nDebug.Print 99\nEnd Sub",
                &format!("Private Sub {}({args})\n{body}\nEnd Sub", callback.name()),
                expected,
            );
        }
    }

    #[test]
    fn vba_debugger_event_copy_still_rejects_file_output() {
        assert_sheet_replay(
            super::LiveEvent::Calculate,
            "Private Sub Worksheet_Calculate()\nOn Error Resume Next\nOpen \"observed.txt\" For Output As #1\nDebug.Print Err.Number\nEnd Sub",
            "Private Sub Workbook_SheetCalculate(ByVal Sh As Object)\nDebug.Print \"book\"\nEnd Sub",
            "70\nbook",
        );
    }

    fn assert_sheet_replay(event: super::LiveEvent, sheet_code: &str, book_code: &str, expected: &str) {
        use ibis_doc_model::CellRange;
        let original = Document::new(ibis_formats::blank(ibis_formats::Kind::Workbook));
        let mut copy = Document::new(original.presentation().clone());
        let dir = tempfile::tempdir().unwrap();
        copy.set_file(Some(dir.path().join("Copy.xlsm").to_str().unwrap().into()));
        let sheet = copy.presentation().slides[0].id;
        let module = |name: &str, source: &str| Module {
            code_page: 1252,
            compiler_constants: Arc::default(),
            name: name.into(),
            kind: ModuleKind::Document,
            source: source.into(),
            draft: None,
            read_only: false,
            design: None,
            form_objects: None,
        };
        let modules = [module("Sheet1", sheet_code), module("ThisWorkbook", book_code)];
        let breakpoints = debugger::DebugSettings::default();
        for module in &modules {
            breakpoints.lock().unwrap().insert(module.name.to_lowercase(), [2].into());
        }
        let (mut run, updates) = debugger::start_run(
            breakpoints,
            debugger::Launch::Continue,
            move |debugger, dialogs| {
                let mut events = super::super::build_workbook_events(
                    &modules, &[(sheet, "Sheet1".into())], Some(1), &[], Default::default(),
                )?;
                let regions = if matches!(event, super::LiveEvent::Click(_)) {
                    vec![CellRange { first_row: 1, last_row: 1, first_column: 2, last_column: 2 }]
                } else {
                    vec![
                        CellRange { first_row: 1, last_row: 3, first_column: 2, last_column: 2 },
                        CellRange { first_row: 5, last_row: 5, first_column: 4, last_column: 4 },
                    ]
                };
                super::debug_event(
                    event,
                    &mut copy, &mut events, sheet, regions, debugger, dialogs,
                )
            },
        ).unwrap();
        let next = || updates.recv_timeout(Duration::from_secs(10)).unwrap();
        let modules: &[&str] = if matches!(event, super::LiveEvent::Workbook(_)) {
            &["thisworkbook"]
        } else {
            &["sheet1", "thisworkbook"]
        };
        for &name in modules {
            let message = next();
            assert!(matches!(message, DebugMessage::Paused { range, module: Some(ref module), .. }
                if range.line == 2 && module == name), "{message:?}");
            run.paused = true;
            assert!(run.control(DebugAction::Continue));
        }
        let message = next();
        assert!(matches!(&message, DebugMessage::Finished(Ok(output))
            if output == expected), "{message:?}");
        assert!(!dir.path().join("observed.txt").exists());
        let original = ibis_doc_model::sheet_calc::sheet_of_slide(&original.presentation().slides[0]).unwrap();
        assert!(original.cell(0, 25).is_none());
    }

    #[test]
    fn vba_debug_replay_applies_selection_and_calculation_writes_as_one_undo() {
        use super::LiveEvent;
        for (event, argument, expression) in [
            (LiveEvent::SelectionChange, "ByVal Target As Range", "Target.Row"),
            (LiveEvent::Calculate, "", "2"),
        ] {
            let mut document = Document::new(ibis_formats::blank(ibis_formats::Kind::Workbook));
            let baseline = (document.presentation().clone(), None);
            let mut copy = Document::new(baseline.0.clone());
            let sheet = copy.presentation().slides[0].id;
            let module = Module {
                code_page: 1252, compiler_constants: Arc::default(), name: "Sheet1".into(),
                kind: ModuleKind::Document,
                source: format!(
                    "Private Sub {}({argument})\nRange(\"A1\").Value2 = {expression}\nRange(\"B1\").Value2 = 3\nEnd Sub",
                    event.procedures().0,
                ),
                draft: None, read_only: false, design: None, form_objects: None,
            };
            let (send, receive) = std::sync::mpsc::channel();
            let (_run, messages) = debugger::start_run(
                Default::default(), debugger::Launch::Continue,
                move |debugger, dialogs| {
                    let mut events = super::super::build_workbook_events(
                        &[module], &[(sheet, "Sheet1".into())], None, &[], Default::default(),
                    )?;
                    events.runtime.capture_debug_edits();
                    let target = ibis_doc_model::CellRange {
                        first_row: 1, last_row: 1, first_column: 2, last_column: 2,
                    };
                    let output = super::debug_event(
                        event, &mut copy, &mut events, sheet, vec![target], debugger, dialogs,
                    )?;
                    send.send(super::DebugEdits {
                        commands: events.runtime.take_debug_edits(),
                        result: copy.presentation().clone(),
                        selection: events.runtime.selection(),
                    }).unwrap();
                    Ok(output)
                },
            ).unwrap();
            let done = messages.recv_timeout(Duration::from_secs(10)).unwrap();
            assert!(matches!(done, DebugMessage::Finished(Ok(_))), "{done:?}");
            assert_eq!(document.presentation(), &baseline.0);
            super::apply_debug_edits(&mut document, &baseline, receive.try_recv().unwrap()).unwrap();
            let cells = ibis_doc_model::sheet_calc::sheet_of_slide(&document.presentation().slides[0]).unwrap();
            assert_eq!(cells.cell(0, 0).unwrap().value, ibis_doc_model::CellValue::Number(2.));
            assert_eq!(cells.cell(0, 1).unwrap().value, ibis_doc_model::CellValue::Number(3.));
            assert_eq!(document.undo_len(), 1);
            document.undo();
            assert_eq!(document.presentation(), &baseline.0);
        }
    }

    #[test]
    fn vba_debugger_inspects_nested_class_fields_without_running_getters() {
        let document = Document::new(ibis_formats::blank(ibis_formats::Kind::Workbook));
        let sheet = document.presentation().slides[0].id;
        let module = |name: &str, kind, source: &str| Module {
            code_page: 1252,
            compiler_constants: Arc::default(),
            name: name.into(),
            kind,
            source: source.into(),
            draft: None,
            read_only: false,
            design: None,
            form_objects: None,
        };
        let modules = [
            module("Entry", ModuleKind::Standard, "Sub Main()\nDim box As New HolderBox\nSet box.Detail = New DetailBox\nbox.Detail.Count = 12\nDebug.Print box.Calls\nEnd Sub"),
            module("HolderBox", ModuleKind::Class, "Public Detail As DetailBox\nPublic Calls As Long\nPrivate secret As Long\nPublic Property Get Trap() As Long\nCalls = Calls + 1\nTrap = Calls\nEnd Property"),
            module("DetailBox", ModuleKind::Class, "Public Count As Long"),
        ];
        let (mut run, updates) = debugger::start_project(
            document, sheet, None, "Main".into(),
            debugger::DebugSettings::default(), debugger::Launch::RunToLine(Some("entry".into()), 5),
            project_loader(&modules, 0, Vec::new(), Default::default()),
        ).unwrap();
        let next = || updates.recv_timeout(Duration::from_secs(10)).unwrap();
        let DebugMessage::Paused { range, module, call_stack, .. } = next() else {
            panic!("expected the original paused procedure");
        };
        assert_eq!(range.line, 5);
        run.remember_stop(module.as_deref(), range, &call_stack);
        assert!(run.evaluate("? box.Detail.Count& + 5".into()));
        let message = next();
        assert!(matches!(&message, DebugMessage::Expression { result: Ok(value), .. }
            if value == "17"), "{message:?}");
        for denied in ["box.Trap", "box.secret", "box.Detail.Count%", "box.Detail"] {
            assert!(run.evaluate(denied.into()));
            let message = next();
            assert!(matches!(message, DebugMessage::Expression { result: Err(_), .. }), "{denied}: {message:?}");
        }
        assert!(run.control(DebugAction::Continue));
        let message = next();
        assert!(matches!(&message, DebugMessage::Finished(Ok(output)) if output == "0"), "{message:?}");
    }

    #[test]
    fn vba_debugger_reports_the_interpreter_limit_for_recursive_modal_forms() {
        use super::super::{inspect_project, writer};

        let project = writer::create_workbook_project(
            "Sub Main()\nUserForm1.Show\nEnd Sub", "ThisWorkbook", &[],
        ).and_then(writer::append_blank_form).unwrap();
        let mut modules = inspect_project(project).unwrap();
        let form = modules.iter_mut().find(|module| module.kind == ModuleKind::Form).unwrap();
        form.draft = Some(r#"
Private Sub UserForm_Activate()
    Dim nested As New UserForm1
    nested.Show
End Sub
"#.into());
        let current = modules.iter().position(|module| module.kind == ModuleKind::Standard).unwrap();
        let document = Document::new(ibis_formats::blank(ibis_formats::Kind::Workbook));
        let id = document.presentation().slides[0].id;
        let (_run, updates) = debugger::start_project(
            document, id, None, "Main".into(),
            debugger::DebugSettings::default(), debugger::Launch::Continue,
            super::project_loader(&modules, current, Vec::new(), Default::default()),
        ).unwrap();
        let message = updates.recv_timeout(Duration::from_secs(5)).unwrap();
        assert!(matches!(
            &message, DebugMessage::Finished(Err(error)) if error.contains("VBA error 28")
        ), "{message:?}");
    }

    #[test]
    fn vba_run_selects_dialogs_only_for_direct_modal_calls_in_the_selected_draft() {
        use super::super::{inspect_project, writer};
        let bytes = writer::create_workbook_project("Sub Main()\nEnd Sub", "ThisWorkbook", &[])
            .and_then(writer::append_blank_form).unwrap();
        let mut project = inspect_project(bytes.clone()).unwrap();
        let owner = project.iter().position(|m| m.kind == ModuleKind::Standard).unwrap();
        for (parameter, expected) in [("", true), ("key As String", false), ("mode As Long", false)] {
            let source = format!("Private Const key = \"UserForm1\"\nPublic Const mode = vbModal\nSub Main({parameter})\nUserForms.Add(key).Show mode\nEnd Sub");
            project[owner].draft = Some(source.clone());
            let found = super::modal_calls(&project, &source, source.find("UserForms.Add").unwrap(), std::iter::empty(), &mut |_, _| {});
            // An unknown mode has no static answer, while an unknown
            // receiver contributes no confirmed modal call.
            if parameter == "mode As Long" {
                assert_eq!(found, None);
            } else {
                assert_eq!(found, Some(expected), "{parameter}");
            }
            assert_eq!(super::needs_modal_window(&project, owner, "Main"), expected, "{parameter}");
        }
        for default in [true, false] {
            let mut modules = inspect_project(
                writer::set_form_show_modal(bytes.clone(), "UserForm1", default).unwrap(),
            ).unwrap();
            let index = modules.iter().position(|m| m.kind == ModuleKind::Standard).unwrap();
            for (statement, expected) in [
                ("Call Other()", true),
                ("Application.Run \"Ot\" & \"her\"", true),
                ("UserForms.Add(Name:=\"UserForm1\").Show vbModal", true),
                ("Dim n As Integer\nn = 1\nWith UserForms.Add(name:=\"UserForm\" & n)\n.Show vbModal\nEnd With", true),
                (r#"UserForms.Add(VBA.Trim$(" UserForm1 ")).Show vbModal"#, true),
                (r#"UserForms.Add(Trim$(" UserForm") & CStr(1)).Show vbModal"#, true),
                ("Dim Trim As Object\nUserForms.Add(Trim(\"UserForm1\")).Show vbModal", false),
                ("Dim Trim As Object\nUserForms.Add(VBA.Trim(\"UserForm1\")).Show vbModal", true),
                (r#"UserForms.Add("UserForm" & VBA.CStr(2 - 1)).Show vbModal"#, true),
                (r#"CallByName UserForms.Add(VBA.Right$("prefixUserForm1", 9)), VBA.Left$("ShowMore", 4), vbMethod, vbModal"#, true),
                (r#"UserForms.Add(VBA.Mid$("😀UserForm1!", 3, 9)).Show vbModal"#, true),
                (r#"UserForms.Add(VBA.Mid$("😀UserForm1!", 2, 9)).Show vbModal"#, false),
                (r#"UserForms.Add(VBA.Mid$("UserForm1", 0)).Show vbModal"#, false),
                (r#"UserForms.Add(VBA.Left$("UserForm1", -1)).Show vbModal"#, false),
                ("Dim VBA As Object\nUserForms.Add(VBA.Trim(\"UserForm1\")).Show vbModal", false),
                (r#"UserForms.Add(VBA.Trim(GetName())).Show vbModal"#, false),
                ("UserForms.Add(Index:=\"UserForm1\").Show vbModal", false),
                ("UserForms.Add(Name:=\"UserForm1\").Show vbModeless", false),
                ("Const n As Long = &H1&\nUserForms.Add(\"UserForm\" & n).Show vbModal", true),
                ("Const id As Integer = 3 - 2\nUserForms.Add(\"UserForm\" & id).Show vbModal", true),
                ("Dim id As Integer\nid = 7 - 3 * 2\nUserForms.Add(\"UserForm\" & id).Show vbModal", true),
                ("UserForms.Add(\"UserForm\" & (32767 + 1 - 32767)).Show vbModal", false),
                ("UserForms.Add(\"UserForm\" & (GetId() + 1)).Show vbModal", false),
                ("UserForms.Add(\"UserForm\" & &O1).Show vbModal", true),
                ("UserForms.Add(\"UserForm\" & 1%).Show vbModal", true),
                ("UserForms.Add(\"UserForm\" & 1!).Show vbModal", false),
                ("Const n As Long = 1\nUserForms.Add(\"UserForm\" & n).Show vbModal", true),
                ("Dim n As Integer\nn = 1\nUserForms.Add(\"UserForm\" & n).Show vbModal", true),
                ("Dim n As Integer\nn = 1\nChange n\nUserForms.Add(\"UserForm\" & n).Show vbModal", false),
                ("Const prefix = \"User\" & \"Form\"\nWith UserForms.Add(prefix & \"1\")\n.Show vbModal\nEnd With", true),
                ("CallByName UserForm1, \"Sh\" & \"ow\", vbMethod, vbModal", true),
                ("CallByName UserForm1, \"Sh\" & action, vbMethod, vbModal", false),
                ("Application.Run \"Other\"", true),
                ("Const entry = \"Other\"\nCall Application.Run(entry)", true),
                ("Application.Run \"Other\" & \"Suffix\"", false),
                ("Application.Run \"External.xlsm!Other\"", false),
                ("CallByName UserForm1, \"Show\", vbMethod", default),
                ("Call CallByName(UserForm1, \"Show\", 1, vbModal)", true),
                ("CallByName UserForm1, \"Show\", vbGet", false),
                ("CallByName UserForm1, \"Hide\", vbMethod", false),
                ("CallByName UserForm1, \"Show\", vbMethod, vbModeless", false),
                ("Const action = \"Show\"\nDim d As Object\nSet d = New UserForm1\nCallByName d, action, vbMethod, 1", true),
                ("Other", true),
                ("Call Main()", false),
                ("Call Main()\nOther", true),
                ("Other\nUserForm1.Show 0", false),
                ("Dim Other As Object\nOther = 1", false),
                ("UserForm1.Show", default),
                ("Call UserForm1.Show()", default),
                ("userform1.show vbModal", true),
                ("Call UserForm1.Show(1)", true),
                ("UserForm1.Show (2) - (1)", true),
                ("Call UserForm1.Show(Modal:=2 * 3 - 5)", true),
                ("UserForm1.Show Modal:=&H1", true),
                ("UserForm1.Show Modal:=1 - 1", false),
                ("UserForm1.Show Modal:=ReadMode()", false),
                ("Dim dlg As Object\nSet dlg = UserForms.Add(\"UserForm1\")\ndlg.Show", default),
                ("With UserForms.Add(\"UserForm1\")\n.Show vbModal\nEnd With", true),
                ("UserForms.Add(\"UserForm1\").Show vbModal", true),
                ("Call UserForms.Add(\"UserForm1\").Show(vbModal)", true),
                ("Dim UserForms As Object\nUserForms.Add(\"UserForm1\").Show vbModal", false),
                ("Const which As String = \"UserForm1\", style As Long = vbModal\nUserForms.Add(which).Show style", true),
                ("Const which = \"UserForm1\", aliasName = which, style = 1\nDim dlg As Object\nSet dlg = UserForms.Add(aliasName)\ndlg.Show style", true),
                ("Const which = \"UserForm1\", style = vbModeless\nWith UserForms.Add(which)\n.Show style\nEnd With", false),
                ("Dim key As String\nkey = \"User\" & \"Form1\"\nUserForms.Add(key).Show vbModal", true),
                ("Dim key As String\nkey = \"UserForm1\"\nMutate key\nUserForms.Add(key).Show vbModal", false),
                ("Dim style As Integer\nstyle = vbModal\nUserForm1.Show style", true),
                ("Dim style As Long\nstyle = 1\nstyle = 0\nUserForm1.Show style", false),
                ("Dim entry As String\nentry = \"O\" & \"ther\"\nApplication.Run entry", true),
                ("UserForms.Add(\"UserForm\" & 1).Show Modal:=((vbModal))", true),
                ("UserForms.Add(\"UserForm\" + 1).Show vbModal", false),
                ("UserForms.Add(\"User\" + \"Form1\").Show ((vbModeless))", false),
                ("UserForms.Add(dynamicName).Show vbModal", false),
                ("Dim dlg As Object\nSet dlg = UserForm1\ndlg.Show", default),
                ("Dim UserForm1 As Object, dlg As Object\nSet dlg = UserForm1\ndlg.Show vbModal", false),
                ("Dim src As New UserForm1, dlg As Object\nSet dlg = src\ndlg.Show vbModal", true),
                ("Dim src As New UserForm1, dlg As Object\nSet dlg = (src)\ndlg.Show vbModeless", false),
                ("Dim dlg As Object\nSet dlg = New UserForm1\ndlg.Show", default),
                ("Dim dlg As Variant, aliasDlg\nSet dlg = New UserForm1\nSet aliasDlg = dlg\nWith aliasDlg\n.Show vbModal\nEnd With", true),
                ("Dim dlg As Object\nSet dlg = New UserForm1\nSet dlg = Nothing\ndlg.Show vbModal", false),
                ("Dim dlg As Object\nSet dlg = New UserForm1\nIf flag Then Set dlg = Nothing\ndlg.Show vbModal", false),
                ("Dim dialog As New UserForm1\ndialog.Show", default),
                ("Dim dialog As UserForm1\nSet dialog = New UserForm1\ndialog.Show Modal:=vbModal", true),
                ("Dim UserForm1 As Object\nUserForm1.Show vbModal", false),
                ("Dim UserForm1\nUserForm1.Show vbModal", false),
                ("Dim dialog As New UserForm1\ndialog.Show Modal:=vbModeless", false),
                ("With New UserForm1\n.Show vbModal\nEnd With", true),
                ("With New UserForm1\n.Show vbModeless\nEnd With", false),
                ("With New NotAForm\n.Show vbModal\nEnd With", false),
                ("With UserForm1\n.Show\nEnd With", default),
                ("Dim dlg As New UserForm1\nWith dlg: Call .Show(vbModal): End With", true),
                ("With UserForm1\nWith .Controls(0)\n.Show vbModal\nEnd With\nEnd With", false),
                ("With UserForm1\nWith .Controls(0)\nEnd With\n.Show 1\nEnd With", true),
                ("With UserForm1\n.Show vbModeless\nEnd With", false),
                ("UserForm1.Show vbModeless", false),
                ("UserForm1.Show 0", false),
                ("UserForm1.Show mode", false),
                ("UserForm1.Show vbModal: UserForm1.Show 0", false),
                ("Debug.Print \"UserForm1.Show vbModal\"", false),
                ("' UserForm1.Show vbModal", false),
                ("other.UserForm1.Show vbModal", false),
            ] {
                modules[index].draft = Some(format!(
                    "Sub Main()\n{statement}\nEnd Sub\nSub Other()\nUserForm1.Show vbModal\nEnd Sub"
                ));
                assert_eq!(super::needs_modal_window(&modules, index, "main"), expected, "{statement}");
                assert!(super::needs_modal_window(&modules, index, "Other"));
            }
        }
    }

    #[test]
    fn vba_run_selects_the_dialog_runner_for_msgbox_input_and_file_choosers() {
        use super::super::{inspect_project, writer};
        let project = writer::create_workbook_project("Sub Main()\nEnd Sub", "ThisWorkbook", &[]).unwrap();
        let project = writer::append_module_file(
            project,
            ModuleKind::Standard,
            b"Attribute VB_Name = \"Helpers\"\r\nSub Ask()\r\nIf MsgBox(\"Go?\", vbYesNo) = vbYes Then Range(\"A1\").Value = 1\r\nEnd Sub\r\n",
        )
        .unwrap();
        let mut modules = inspect_project(project).unwrap();
        let main = modules.iter().position(|m| m.kind == ModuleKind::Standard && m.name != "Helpers").unwrap();
        for (source, expected) in [
            ("Sub Main()\nRange(\"A1\").Value = 1\nEnd Sub", false),
            ("Sub Main()\nAsk\nEnd Sub", true),
            ("Sub Main()\nDim p As Variant\np = Application.GetOpenFilename()\nEnd Sub", true),
            ("Sub Main()\nWith Application.FileDialog(msoFileDialogFolderPicker)\n.Show\nEnd With\nEnd Sub", true),
            ("Sub Main()\nx = InputBox(\"Name\")\nEnd Sub", true),
            ("Sub Main()\nDim msgbox As Long\nmsgbox = 1\nEnd Sub", false),
            ("Sub Main()\nSheet1.MsgBox\nEnd Sub", false),
        ] {
            modules[main].draft = Some(source.into());
            assert_eq!(super::needs_modal_window(&modules, main, "Main"), expected, "{source}");
        }
    }

    #[test]
    fn vba_modal_helper_resolution_respects_visibility_ambiguity_and_local_precedence() {
        use super::super::{inspect_project, writer};
        let mut project = writer::create_workbook_project("Sub Main()\nEnd Sub", "ThisWorkbook", &[])
            .and_then(writer::append_blank_form).unwrap();
        for name in ["Helpers", "Extra"] {
            let source = format!("Attribute VB_Name = \"{name}\"\r\nSub RunDialog()\r\nUserForm1.Show vbModal\r\nEnd Sub\r\n");
            project = writer::append_module_file(project, ModuleKind::Standard, source.as_bytes()).unwrap();
        }
        let mut modules = inspect_project(project).unwrap();
        let main = modules.iter().position(|m| m.kind == ModuleKind::Standard
            && !matches!(m.name.as_str(), "Helpers" | "Extra")).unwrap();
        let helpers = modules.iter().position(|m| m.name == "Helpers").unwrap();
        modules[main].draft = Some("Sub Main()\nUserForms.Add(Trim(\" UserForm1 \")).Show vbModal\nEnd Sub".into());
        for (access, expected) in [("Public", false), ("Private", true)] {
            modules[helpers].draft = Some(format!("{access} Function Trim(value As String) As String\nTrim = value\nEnd Function"));
            assert_eq!(super::needs_modal_window(&modules, main, "Main"), expected);
        }
        modules[helpers].draft = None;
        modules[main].draft = Some("Sub Main()\nRunDialog\nEnd Sub".into());
        assert!(!super::needs_modal_window(&modules, main, "Main"));
        modules[main].draft = Some("Sub Main()\nApplication.Run VBA.Left$(\"Helpers.RunDialogMore\", 17)\nEnd Sub".into());
        assert!(super::needs_modal_window(&modules, main, "Main"));
        modules[main].draft = Some("Sub Main()\nCall Helpers.RunDialog()\nEnd Sub".into());
        assert!(super::needs_modal_window(&modules, main, "Main"));
        modules[helpers].draft = Some("Private Sub RunDialog()\nUserForm1.Show vbModal\nEnd Sub".into());
        assert!(!super::needs_modal_window(&modules, main, "Main"));
        modules[main].draft = Some("Sub Main()\nRunDialog\nEnd Sub".into());
        assert!(super::needs_modal_window(&modules, main, "Main"));
        modules[main].draft = Some("Sub Main()\nRunDialog\nEnd Sub\nPrivate Sub RunDialog()\nEnd Sub".into());
        assert!(!super::needs_modal_window(&modules, main, "Main"));
    }

    #[test]
    fn vba_pending_worker_rejects_unstored_and_other_module_source_edits() {
        use super::super::{inspect_project, writer};
        let bytes = writer::create_workbook_project("Sub Main()\nEnd Sub", "ThisWorkbook", &[])
            .and_then(writer::append_blank_form).unwrap();
        let mut modules = inspect_project(bytes).unwrap();
        let current = modules.iter().position(|m| m.kind == ModuleKind::Standard).unwrap();
        let form = modules.iter().position(|m| m.kind == ModuleKind::Form).unwrap();
        let guard = super::RunSources::capture(&modules);
        let code = super::module_source(&modules[current]).replace("\r\n", "\n");
        assert!(guard.matches(&modules, current, &code));
        assert!(!guard.matches(&modules, current, &format!("{code}\n' edited")));
        modules[form].draft = Some("Private Sub UserForm_Click()\nEnd Sub".to_string());
        assert!(!guard.matches(&modules, current, &code));
        modules[form].draft = None;
        modules[form].compiler_constants = vec![("TEST".to_string(), 1)].into();
        assert!(!guard.matches(&modules, current, &code));
    }

    #[test]
    fn vba_modeless_two_forms_activation_native_roundtrip() {
        use super::super::{MAX_PROJECT_BYTES, build_workbook_events, inspect_project, persist_vba_copy, writer};
        use ibis_doc_model::sheet_calc::sheet_of_slide;
        use ibis_formats::{Kind, blank_file, open};
        use std::path::Path;

        let source = r#"Public Sub ProbeModeless()
    Dim first As UserForm1, second As UserForm1
    On Error GoTo Failed
    Range("A1").Value2 = "start"
    Set first = New UserForm1
    first.Caption = "First"
    first.Show vbModeless
    Set second = New UserForm1
    second.Caption = "Second"
    second.Show vbModeless
    Range("A2").Value2 = "shown:" & UserForms.Count
    first.Hide
    Range("A3").Value2 = "hidden:" & first.Visible & "/" & second.Visible
    second.Hide
    Unload second
    Unload first
    Range("A4").Value2 = "left:" & UserForms.Count
    Set first = Nothing
    Set second = Nothing
    Exit Sub
Failed:
    Range("A5").Value2 = "error:" & Err.Number
End Sub"#;
        let make_workbook = |source: &str| {
            let blank = open(blank_file(Kind::Workbook).unwrap()).unwrap();
            blank.source.save_with_new_workbook_vba_project(&blank.presentation, |book, sheets| {
                let assemble = || -> Result<Vec<u8>, String> {
                    let project = writer::append_blank_form(writer::create_workbook_project(source, book, sheets)?)?;
                    let modules = inspect_project(project.clone())?;
                    let form = modules.iter().find(|m| m.kind == ModuleKind::Form).unwrap();
                    let code = format!(r#"{}
Private Sub UserForm_Initialize()
    Range("A1").Value2 = Range("A1").Value2 & "/init"
End Sub
Private Sub UserForm_Activate()
    Range("A1").Value2 = Range("A1").Value2 & "/" & Me.Caption
End Sub
Private Sub UserForm_Deactivate()
    Range("A1").Value2 = Range("A1").Value2 & "/-" & Me.Caption
End Sub
Private Sub UserForm_QueryClose(Cancel As Integer, CloseMode As Integer)
    Range("A1").Value2 = Range("A1").Value2 & "/close" & CloseMode & Me.Caption
End Sub
Private Sub UserForm_Terminate()
    Range("A1").Value2 = Range("A1").Value2 & "/end"
End Sub
"#, form.source.trim_end());
                    writer::replace_source(project, "UserForm1", &code)
                };
                assemble().map_err(ibis_formats::Error::new)
            }).unwrap()
        };
        // A separate Excel-only fixture yields to the native window manager
        // between shows. The no-yield comparison below must remain independent.
        if let Some(path) = std::env::var_os("IBIS_VBA_MODELESS_FOCUS_PATH") {
            let yielding = source.replace(".Show vbModeless", ".Show vbModeless\n    DoEvents")
                .replace("first.Hide", "first.Hide\n    DoEvents")
                .replace("second.Hide", "second.Hide\n    DoEvents");
            persist_vba_copy(Path::new(&path), &make_workbook(&yielding), "xlsm").unwrap();
        }
        let bytes = make_workbook(source);
        if let Some(path) = std::env::var_os("IBIS_VBA_MODELESS_PATH") {
            persist_vba_copy(Path::new(&path), &bytes, "xlsm").unwrap();
        }
        let book = open(bytes).unwrap();
        let modules = inspect_project(book.source.workbook_vba_project(MAX_PROJECT_BYTES).unwrap().unwrap()).unwrap();
        let owner = modules.iter().position(|m| m.kind == ModuleKind::Standard).unwrap();
        let mut live = build_workbook_events(&modules, &[], None, &[], Default::default()).unwrap();
        let mut runner = project_loader(&modules, owner, Vec::new(), Default::default())().unwrap();
        let mut document = Document::new(book.presentation);
        let sheet = document.presentation().slides[0].id;
        live.runtime.bind(&mut runner);
        runner.allow_modeless_forms(true);
        live.runtime.dispatch(
            &mut document, sheet, crate::vba_host::WorkbookExecution::Procedure {
                runner: &mut runner, procedure: "ProbeModeless", form: None, arguments: &mut [],
            }, &mut live.sheets, live.workbook.as_mut(), &mut live.enabled,
        ).unwrap();
        let read = |s: &ibis_doc_model::Sheet| [0, 1, 2, 3, 4].map(|row| s.cell(row, 0).map(|c| c.text.clone()));
        let cells = read(sheet_of_slide(&document.presentation().slides[0]).unwrap());
        assert_eq!(cells, [Some("start/init/init/close1Second/end/close1First/end".into()), Some("shown:2".into()),
            Some("hidden:False/True".into()), Some("left:0".into()), None]);
        if let Some(path) = std::env::var_os("IBIS_VBA_MODELESS_RESULT") {
            let saved = open(std::fs::read(path).unwrap()).unwrap();
            assert_eq!(read(sheet_of_slide(&saved.presentation.slides[0]).unwrap()), cells);
            let modules = inspect_project(saved.source.workbook_vba_project(MAX_PROJECT_BYTES).unwrap().unwrap()).unwrap();
            assert!(modules.iter().any(|m| m.kind == ModuleKind::Form && m.source.contains("UserForm_Activate")
                && m.design.as_ref().is_some_and(Result::is_ok)));
            assert!(modules.iter().any(|m| m.kind == ModuleKind::Standard && m.source.contains("ProbeModeless")));
        }

        // Reproduce the two native message pumps explicitly, without allowing
        // a modal wait or a second project to replace the running instances.
        use crate::vba_host::WorkbookExecution;
        use super::super::live_form::ModalFormAction;
        let phased = r#"Private first As UserForm1, second As UserForm1
Public Sub ProbeModeless()
    Range("A1").Value2 = "start"
    Set first = New UserForm1
    first.Caption = "First"
    first.Show vbModeless
End Sub
Public Sub ShowSecond()
    Set second = New UserForm1
    second.Caption = "Second"
    second.Show vbModeless
End Sub
Public Sub FinishBoth()
    Range("A2").Value2 = "shown:" & UserForms.Count
    first.Hide
    Range("A3").Value2 = "hidden:" & first.Visible & "/" & second.Visible
    second.Hide
    Unload second
    Unload first
    Range("A4").Value2 = "left:" & UserForms.Count
    Set first = Nothing
    Set second = Nothing
End Sub"#;
        let book = open(make_workbook(phased)).unwrap();
        let modules = inspect_project(book.source.workbook_vba_project(MAX_PROJECT_BYTES).unwrap().unwrap()).unwrap();
        let owner = modules.iter().position(|m| m.kind == ModuleKind::Standard).unwrap();
        let mut live = build_workbook_events(&modules, &[], None, &[], Default::default()).unwrap();
        let mut runner = project_loader(&modules, owner, Vec::new(), Default::default())().unwrap();
        let mut document = Document::new(book.presentation);
        let sheet = document.presentation().slides[0].id;
        live.runtime.bind(&mut runner);
        runner.allow_modeless_forms(true);
        for (procedure, caption) in [("ProbeModeless", "First"), ("ShowSecond", "Second"), ("FinishBoth", "")] {
            live.runtime.dispatch(
                &mut document, sheet, WorkbookExecution::Procedure {
                    runner: &mut runner, procedure, form: None, arguments: &mut [],
                }, &mut live.sheets, live.workbook.as_mut(), &mut live.enabled,
            ).unwrap();
            if caption.is_empty() { break; }
            let instance = runner.modeless_forms().into_iter()
                .find(|(_, form)| form.caption == caption).unwrap().0;
            for action in [ModalFormAction::Presented, ModalFormAction::WindowActivated] {
                live.runtime.dispatch(
                    &mut document, sheet, WorkbookExecution::ProjectFormAction { runner: &mut runner, instance, action },
                    &mut live.sheets, live.workbook.as_mut(), &mut live.enabled,
                ).unwrap();
            }
        }
        let focused = read(sheet_of_slide(&document.presentation().slides[0]).unwrap());
        assert_eq!(focused[0].as_deref(), Some("start/init/First/init/-First/Second/close1Second/end/close1First/end"));
        assert_eq!(focused[1..], cells[1..]);
        if let Some(path) = std::env::var_os("IBIS_VBA_MODELESS_FOCUS_RESULT") {
            let saved = open(std::fs::read(path).unwrap()).unwrap();
            assert_eq!(read(sheet_of_slide(&saved.presentation.slides[0]).unwrap()), focused);
        }
    }

    #[test]
    fn vba_modal_new_form_activation_native_roundtrip() {
        modal_form_roundtrip("IBIS_VBA_MODAL_NEW", "", "start/init/first");
    }

    #[test]
    fn vba_form_background_native_roundtrip() {
        modal_form_roundtrip("IBIS_VBA_FORM_BACKGROUND", r#"
    Me.PictureAlignment = 4
    Me.PictureSizeMode = 3
    Me.PictureTiling = True
    Set Me.Picture = LoadPicture()
    Set Me.Picture = Nothing
    If Me.Picture Is Nothing Then
        Range("A1").Value2 = Range("A1").Value2 & "/" & Me.PictureAlignment & "/" & Me.PictureSizeMode
    End If
    If Me.PictureTiling Then Range("A1").Value2 = Range("A1").Value2 & "/tile"
"#, "start/init/4/3/tile/first");
    }

    fn modal_form_roundtrip(prefix: &str, initialize: &str, expected: &str) {
        use super::super::{MAX_PROJECT_BYTES, build_workbook_events, inspect_project, persist_vba_copy, writer};
        use ibis_doc_model::sheet_calc::sheet_of_slide;
        use ibis_formats::{Kind, blank_file, open};
        use std::path::Path;

        let source = r#"Public Sub ProbeNewForm()
    Range("A1").Value2 = "start"
    With New UserForm1
        .Caption = "first"
        .Show vbModal
    End With
    Range("A2").Value2 = "returned"
End Sub"#;
        let blank = open(blank_file(Kind::Workbook).unwrap()).unwrap();
        let bytes = blank.source.save_with_new_workbook_vba_project(&blank.presentation, |book, sheets| {
            let assemble = || -> Result<Vec<u8>, String> {
                let project = writer::append_blank_form(writer::create_workbook_project(source, book, sheets)?)?;
                let modules = inspect_project(project.clone())?;
                let form = modules.iter().find(|m| m.kind == ModuleKind::Form).unwrap();
                let code = format!(r#"{}
Private Sub UserForm_Initialize()
    Range("A1").Value2 = Range("A1").Value2 & "/init"
{initialize}
End Sub
Private Sub UserForm_Activate()
    Range("A1").Value2 = Range("A1").Value2 & "/" & Me.Caption
    Me.Hide
End Sub
"#, form.source.trim_end());
                writer::replace_source(project, "UserForm1", &code)
            };
            assemble().map_err(ibis_formats::Error::new)
        }).unwrap();
        if let Some(path) = std::env::var_os(format!("{prefix}_PATH")) {
            persist_vba_copy(Path::new(&path), &bytes, "xlsm").unwrap();
        }
        let book = open(bytes).unwrap();
        let modules = inspect_project(book.source.workbook_vba_project(MAX_PROJECT_BYTES).unwrap().unwrap()).unwrap();
        let owner = modules.iter().position(|m| m.kind == ModuleKind::Standard).unwrap();
        assert!(super::needs_modal_window(&modules, owner, "ProbeNewForm"));
        let loader = project_loader(&modules, owner, Vec::new(), Default::default());
        let drafts = super::project_drafts(&modules);
        let mut copy = Document::new(book.presentation);
        let sheet = copy.presentation().slides[0].id;
        let read = |s: &ibis_doc_model::Sheet| [0, 1].map(|row| s.cell(row, 0).map(|c| c.text.clone()));
        let (tx, rx) = std::sync::mpsc::channel();
        let (_run, messages) = debugger::start_run(
            debugger::DebugSettings::default(), debugger::Launch::Continue,
            move |debugger, dialogs| {
                let mut project = loader()?;
                let mut events = build_workbook_events(&drafts(), &[], None, &[], Default::default())?;
                let (output, _) = super::run_isolated_procedure(
                    &mut copy, sheet, &mut project, &mut events, "ProbeNewForm", debugger, dialogs,
                )?;
                tx.send(read(sheet_of_slide(&copy.presentation().slides[0]).unwrap())).unwrap();
                Ok(output)
            },
        ).unwrap();
        let done = messages.recv_timeout(Duration::from_secs(5)).unwrap();
        assert!(matches!(&done, DebugMessage::Finished(Ok(_))), "{done:?}");
        let cells = rx.try_recv().unwrap();
        assert_eq!(cells, [Some(expected.into()), Some("returned".into())]);
        if let Some(path) = std::env::var_os(format!("{prefix}_RESULT")) {
            let saved = open(std::fs::read(path).unwrap()).unwrap();
            assert_eq!(read(sheet_of_slide(&saved.presentation.slides[0]).unwrap()), cells);
            let modules = inspect_project(saved.source.workbook_vba_project(MAX_PROJECT_BYTES).unwrap().unwrap()).unwrap();
            assert!(modules.iter().any(|m| m.kind == ModuleKind::Form && m.source.contains("UserForm_Activate")
                && m.design.as_ref().is_some_and(Result::is_ok)));
            assert!(modules.iter().any(|m| m.kind == ModuleKind::Standard && m.source.contains("ProbeNewForm")));
        }
    }

    #[test]
    fn vba_loaded_modal_round_trips_shared_counter_static_and_enabled_state() {
        assert_modal_state("UserForm1.Show vbModal");
    }

    #[test]
    fn vba_computed_modal_receiver_and_method_keep_the_loaded_session() {
        assert_modal_state("With New UserForm1\n        .Show vbModal\n    End With");
        assert_modal_state("Const invoke As Long = 1\n    CallByName New UserForm1, \"Show\", invoke, vbModal");
        assert_modal_state(r#"UserForms.Add(Mid$("xUserForm", 2) & CStr(1)).Show vbModal"#);
        assert_modal_state(r#"CallByName UserForms.Add(VBA.Mid$("xxUserForm1!", 3, 9)), VBA.Mid("xShow", 2), vbMethod, vbModal"#);
        assert_modal_state(r#"UserForms.Add(VBA.RTrim$(VBA.LTrim$(" UserForm1 "))).Show vbModal"#);
        assert_modal_state(r#"CallByName UserForms.Add(VBA.Right$("prefixUserForm1", 9)), VBA.Left$("ShowMore", 4), vbMethod, vbModal"#);
        assert_modal_state(r#"UserForms.Add(VBA.Trim$(" UserForm") & VBA.CStr(1)).Show vbModal"#);
    }

    #[test]
    fn vba_late_bound_show_runs_only_for_method_and_restores_the_loaded_session() {
        assert_modal_state(r#"
    On Error Resume Next
    CallByName UserForm1, "Show", vbGet
    If Err.Number <> 438 Then Debug.Print "unexpected get"
    Err.Clear
    On Error GoTo 0
    CallByName UserForm1, "Show", vbMethod, vbModal"#);
    }

    fn assert_modal_state(show: &str) {
        use super::super::{inspect_project, writer, build_workbook_events, live_form::ModalFormAction};
        use crate::vba_host::WorkbookExecution;
        let bytes = writer::create_workbook_project(&format!(r#"
Private counter As Long
Sub Bump()
    Static count As Long
    count = count + 1
    counter = counter + 5
    Debug.Print counter, count
End Sub
Sub Main()
    Bump
    {show}
    Application.EnableEvents = False
    Bump
End Sub
"#), "ThisWorkbook", &[]).and_then(writer::append_blank_form).unwrap();
        let modules = inspect_project(bytes).unwrap();
        let current = modules.iter().position(|m| m.kind == ModuleKind::Standard).unwrap();
        assert!(super::needs_modal_window(&modules, current, "Main"));
        let mut live = build_workbook_events(&modules, &[], None, &[], Default::default()).unwrap();
        let mut runner = super::project_loader(&modules, current, Vec::new(), Default::default())().unwrap();
        let mut document = Document::new(ibis_formats::blank(ibis_formats::Kind::Workbook));
        let sheet = document.presentation().slides[0].id;
        let mut bump = |events: &mut super::super::WorkbookEvents| {
            events.runtime.bind(&mut runner);
            events.runtime.dispatch(
                &mut document, sheet, WorkbookExecution::Procedure {
                    runner: &mut runner, procedure: "Bump", form: None, arguments: &mut [],
                }, &mut events.sheets, events.workbook.as_mut(), &mut events.enabled,
            ).unwrap().immediate_output
        };
        assert_eq!(bump(&mut live), ["5\t1"]);
        let epoch = live.runtime.dispatch_epoch();
        let state = live.runtime.dialog_variables(&live.sheets, live.workbook.as_ref(), live.enabled).unwrap();
        let drafts = super::project_drafts(&modules);
        let loader = super::project_loader(&modules, current, Vec::new(), Default::default());
        let (send, receive) = std::sync::mpsc::channel();
        let (_run, messages) = debugger::start_run(
            debugger::DebugSettings::default(), debugger::Launch::Continue,
            move |debugger, dialogs| {
                let mut copy = Document::new(ibis_formats::blank(ibis_formats::Kind::Workbook));
                let mut project = loader()?;
                let mut events = build_workbook_events(&drafts(), &[], None, &[], Default::default())?;
                assert!(state.matches(&events.runtime, &events.sheets, events.workbook.as_ref()));
                state.restore(&events.runtime, &mut events.sheets, events.workbook.as_mut());
                let (output, _) = super::run_isolated_procedure(
                    &mut copy, sheet, &mut project, &mut events, "Main", debugger, dialogs,
                )?;
                send.send(events.runtime.dialog_variables(&events.sheets, events.workbook.as_ref(), events.enabled).unwrap()).unwrap();
                Ok(output)
            },
        ).unwrap();
        let next = || messages.recv_timeout(Duration::from_secs(5)).unwrap();
        let message = next();
        let DebugMessage::UserForm { response, .. } = message else { panic!("{message:?}") };
        response.send(ModalFormAction::Close).unwrap();
        let result = next();
        assert!(matches!(&result, DebugMessage::Finished(Ok(s)) if s == "10\t2\n15\t3"), "{result:?}");
        let updated = receive.try_recv().unwrap();
        assert!(updated.matches(&live.runtime, &live.sheets, live.workbook.as_ref()));
        assert_eq!(live.runtime.dispatch_epoch(), epoch);
        assert!(!updated.enabled);
        updated.restore(&live.runtime, &mut live.sheets, live.workbook.as_mut());
        assert_ne!(live.runtime.dispatch_epoch(), epoch);
        assert_eq!(bump(&mut live), ["20\t4"]);
        let mut changed = modules;
        changed[current].draft = Some("Sub Bump()\nEnd Sub".into());
        let changed = build_workbook_events(&changed, &[], None, &[], Default::default()).unwrap();
        let saved = live.runtime.dialog_variables(&live.sheets, live.workbook.as_ref(), live.enabled).unwrap();
        assert!(!saved.matches(&changed.runtime, &changed.sheets, changed.workbook.as_ref()));
    }

    #[test]
    fn vba_cold_modal_hide_keeps_default_instance_fields_and_designer_state_until_unload() {
        assert_hidden_modal("", "UserForm1", "");
    }

    #[test]
    fn vba_cold_modal_keeps_explicit_alias_identity_separate_from_the_default_instance() {
        assert_hidden_modal(
            "Private dlg As UserForm1\nPrivate other As Object",
            "dlg",
            r#"
    If dlg Is Nothing Then
        Set dlg = New UserForm1
        Set other = dlg
    End If
    If Not (dlg Is other) Then Debug.Print "alias lost"
    If dlg Is UserForm1 Then Debug.Print "default replaced"
"#,
        );
    }

    fn assert_hidden_modal(declarations: &str, receiver: &str, initialize: &str) {
        use super::super::{build_workbook_events, inspect_project, writer, form::{ControlEdit, NewControl}};
        use super::super::live_form::{ControlAction, ModalFormAction};
        let bytes = writer::create_workbook_project(&format!(r#"
{declarations}
Private calls As Long
Sub Main()
    calls = calls + 1
    {initialize}
    {receiver}.Show vbModal
    Debug.Print calls, {receiver}.Caption
    If calls = 2 Then
        Unload {receiver}
        {cleanup}
    End If
End Sub
"#, cleanup = if declarations.is_empty() { "" } else { "Set dlg = Nothing\nSet other = Nothing" }), "ThisWorkbook", &[]).and_then(writer::append_blank_form)
            .and_then(|project| writer::edit_form_controls(
                project, "UserForm1", &ControlEdit::Append(NewControl::CommandButton),
            )).unwrap();
        let mut modules = inspect_project(bytes).unwrap();
        let index = modules.iter().position(|m| m.kind == ModuleKind::Standard).unwrap();
        let form = modules.iter().position(|m| m.kind == ModuleKind::Form).unwrap();
        modules[form].draft = Some(r#"
Private visits As Long
Private saved As Object
Private Sub UserForm_Initialize()
    Caption = "new"
    Set saved = Me
End Sub
Private Sub CommandButton1_Click()
    Static previous As Object
    If Not (saved Is Me) Then Caption = "lost field"
    If visits > 0 Then
        If Not (previous Is Me) Then Caption = "lost static"
    End If
    Set previous = Me
    visits = visits + 1
    Caption = Caption & CStr(visits)
    Hide
End Sub
"#.into());
        let build = |modules: &[super::Module]| build_workbook_events(modules, &[], None, &[], Default::default()).unwrap();
        let mut live = build(&modules);
        for expected in ["1\tnew1", "2\tnew12", "3\tnew1"] {
            let state = live.runtime.dialog_variables(&live.sheets, live.workbook.as_ref(), live.enabled).unwrap();
            let loader = super::project_loader(&modules, index, Vec::new(), Default::default());
            let drafts = super::project_drafts(&modules);
            let (send, receive) = std::sync::mpsc::channel();
            let (_run, messages) = debugger::start_run(
                debugger::DebugSettings::default(), debugger::Launch::Continue,
                move |debugger, dialogs| {
                    let mut project = loader()?;
                    let mut events = build(&drafts());
                    let mut doc = Document::new(ibis_formats::blank(ibis_formats::Kind::Workbook));
                    let sheet = doc.presentation().slides[0].id;
                    assert!(state.matches(&events.runtime, &events.sheets, events.workbook.as_ref()));
                    state.restore(&events.runtime, &mut events.sheets, events.workbook.as_mut());
                    let (output, _) = super::run_isolated_procedure(
                        &mut doc, sheet, &mut project, &mut events, "Main", debugger, dialogs,
                    )?;
                    send.send(events.runtime.dialog_variables(&events.sheets, events.workbook.as_ref(), events.enabled)
                        .ok_or("Unable to suspend hidden form")?).unwrap();
                    Ok(output)
                },
            ).unwrap();
            let next = || messages.recv_timeout(Duration::from_secs(5)).unwrap();
            let first = next();
            let DebugMessage::UserForm { response, .. } = first else { panic!("{first:?}") };
            response.send(ModalFormAction::Control(0, ControlAction::Click)).unwrap();
            let done = next();
            assert!(matches!(&done, DebugMessage::Finished(Ok(output)) if output == expected), "{done:?}");
            let state = receive.try_recv().unwrap();
            assert!(state.matches(&live.runtime, &live.sheets, live.workbook.as_ref()));
            state.restore(&live.runtime, &mut live.sheets, live.workbook.as_mut());
        }
        modules[form].draft = Some("Private Sub UserForm_Click()\nEnd Sub".into());
        let changed = build(&modules);
        let state = live.runtime.dialog_variables(&live.sheets, live.workbook.as_ref(), live.enabled).unwrap();
        assert!(!state.matches(&changed.runtime, &changed.sheets, changed.workbook.as_ref()));
    }

    #[test]
    fn vba_isolated_modal_run_commits_before_action_and_after_hide_as_one_edit() {
        use super::super::{inspect_project, writer, form::{ControlEdit, NewControl}};
        use super::super::live_form::{ControlAction, ModalFormAction};
        let bytes = writer::create_workbook_project(r#"
Sub Main()
    Range("A1").Value2 = 40
    UserForm1.Show vbModal
    Range("A3").Value2 = Range("A2").Value2 + 1
End Sub
"#, "ThisWorkbook", &[])
            .and_then(writer::append_blank_form)
            .and_then(|project| writer::edit_form_controls(
                project, "UserForm1", &ControlEdit::Append(NewControl::CommandButton),
            )).unwrap();
        let mut modules = inspect_project(bytes).unwrap();
        modules.iter_mut().find(|m| m.kind == ModuleKind::Form).unwrap().draft = Some(
            "Private Sub CommandButton1_Click()\nRange(\"A2\").Value2 = Range(\"A1\").Value2 + 1\nHide\nEnd Sub".into()
        );
        let current = modules.iter().position(|module| module.kind == ModuleKind::Standard).unwrap();
        let mut original = Document::new(ibis_formats::blank(ibis_formats::Kind::Workbook));
        let baseline = (original.presentation().clone(), None);
        let sheet = original.presentation().slides[0].id;
        let mut copy = Document::new(baseline.0.clone());
        let drafts = super::project_drafts(&modules);
        let loader = super::project_loader(&modules, current, Vec::new(), Default::default());
        let (send, receive) = std::sync::mpsc::channel();
        let (_run, messages) = debugger::start_run(
            debugger::DebugSettings::default(), debugger::Launch::Continue,
            move |debugger, dialogs| {
                let mut project = loader()?;
                let mut events = super::super::build_workbook_events(&drafts(), &[], None, &[], Default::default())?;
                let (output, edits) = super::run_isolated_procedure(
                    &mut copy, sheet, &mut project, &mut events, "Main", debugger, dialogs,
                )?;
                send.send(edits).unwrap();
                Ok(output)
            },
        ).unwrap();
        let next = || messages.recv_timeout(Duration::from_secs(5)).unwrap();
        let first = next();
        let DebugMessage::UserForm { response, .. } = first else { panic!("{first:?}") };
        assert_eq!(original.presentation(), &baseline.0);
        response.send(ModalFormAction::Control(0, ControlAction::Click)).unwrap();
        let done = next();
        assert!(matches!(done, DebugMessage::Finished(Ok(_))), "{done:?}");
        super::apply_debug_edits(&mut original, &baseline, receive.try_recv().unwrap()).unwrap();
        let cells = ibis_doc_model::sheet_calc::sheet_of_slide(&original.presentation().slides[0]).unwrap();
        for row in 0..3 {
            assert_eq!(cells.cell(row, 0).unwrap().value, ibis_doc_model::CellValue::Number(40. + f64::from(row)));
        }
        assert_eq!(original.undo_len(), 1);
        original.undo();
        assert_eq!(original.presentation(), &baseline.0);
    }

    #[test]
    fn vba_debugger_modal_userform_waits_for_action_and_honors_query_close_cancellation() {
        use super::super::{inspect_project, writer, form::{ControlEdit, NewControl}};
        use super::super::live_form::{ControlAction, ModalFormAction};

        let bytes = writer::create_workbook_project(r#"
Sub Main()
    Dim form As New UserForm1
    Debug.Print "before", form.ShowModal
    form.Show Modal:=vbModal
    Debug.Print "after", form.Visible
End Sub
"#, "ThisWorkbook", &[])
            .and_then(writer::append_blank_form)
            .and_then(|project| writer::set_form_show_modal(project, "UserForm1", false))
            .and_then(|project| writer::edit_form_controls(
                project, "UserForm1", &ControlEdit::Append(NewControl::CommandButton),
            ))
            .unwrap();
        let mut modules = inspect_project(bytes).unwrap();
        let form = modules.iter_mut().find(|module| module.kind == ModuleKind::Form).unwrap();
        assert!(form.design.as_ref().unwrap().as_ref().unwrap().modeless_by_default);
        form.draft = Some(r#"
Private Sub UserForm_Activate()
    Caption = "Ready"
    Debug.Print "activated"
    Dim other As New UserForm1
    On Error Resume Next
    other.Show
    Debug.Print Err.Number
    Unload other
End Sub
Private Sub UserForm_QueryClose(Cancel As Integer, CloseMode As Integer)
    If CloseMode = 0 Then
        Caption = "Close cancelled"
        Cancel = 1
        Debug.Print "cancelled"
    End If
End Sub
Private Sub CommandButton1_Click()
    Hide
End Sub
Private Sub UserForm_Deactivate()
    Debug.Print "hidden"
End Sub
"#.into());
        let current = modules.iter().position(|module| module.kind == ModuleKind::Standard).unwrap();
        let document = Document::new(ibis_formats::blank(ibis_formats::Kind::Workbook));
        let sheet = document.presentation().slides[0].id;
        let (_run, updates) = debugger::start_project(
            document, sheet, None, "Main".into(),
            debugger::DebugSettings::default(), debugger::Launch::Continue,
            super::project_loader(&modules, current, Vec::new(), Default::default()),
        ).unwrap();
        let next = || updates.recv_timeout(Duration::from_secs(5)).unwrap();
        let first = next();
        let DebugMessage::UserForm { form, response, .. } = first else { panic!("Expected a UserForm, got {first:?}"); };
        assert_eq!(form.caption, "Ready");
        response.send(ModalFormAction::Close).unwrap();
        let DebugMessage::UserForm { form, response, .. } = next() else { panic!("Expected the cancelled UserForm"); };
        assert_eq!(form.caption, "Close cancelled");
        response.send(ModalFormAction::Control(0, ControlAction::Click)).unwrap();
        assert!(matches!(next(), DebugMessage::Finished(Ok(output))
            if output == "before\tFalse\nactivated\n401\ncancelled\nhidden\nafter\tFalse"));
    }

    #[test]
    fn vba_modal_page_navigation_obeys_keydown_cancellation_and_fires_change_once() {
        use super::super::{
            form::{ControlEdit, NewControl},
            inspect_project,
            live_form::{ControlAction, ModalFormAction},
            writer,
        };

        for (kind, name) in [(NewControl::TabStrip, "TabStrip1"), (NewControl::MultiPage, "MultiPage1")] {
            let bytes = writer::create_workbook_project(
                "Sub Main()\nUserForm1.Show\nEnd Sub", "ThisWorkbook", &[],
            ).and_then(writer::append_blank_form).unwrap();
            let bytes = writer::edit_form_controls(
                bytes, "UserForm1", &ControlEdit::Append(kind),
            ).unwrap();
            let mut modules = inspect_project(bytes).unwrap();
            let form = modules.iter_mut().find(|module| module.kind == ModuleKind::Form).unwrap();
            form.draft = Some(format!(r#"
Private Sub {name}_KeyDown(ByVal KeyCode As MSForms.ReturnInteger, ByVal Shift As MSForms.fmShiftState)
    Debug.Print "down", KeyCode.Value
    If KeyCode.Value = 39 Then KeyCode.Value = 0
End Sub
Private Sub {name}_Change()
    Debug.Print "change", Me.{name}.Value
End Sub
"#));
            let current = modules.iter().position(|module| module.kind == ModuleKind::Standard).unwrap();
            let document = Document::new(ibis_formats::blank(ibis_formats::Kind::Workbook));
            let sheet = document.presentation().slides[0].id;
            let (_run, updates) = debugger::start_project(
                document, sheet, None, "Main".into(), debugger::DebugSettings::default(),
                debugger::Launch::Continue, super::project_loader(&modules, current, Vec::new(), Default::default()),
            ).unwrap();
            let next = || updates.recv_timeout(Duration::from_secs(5)).unwrap();
            for (selected, code) in [(0, 39), (0, 35), (1, 35), (1, 0)] {
                let prompt = next();
                let DebugMessage::UserForm { form, response, .. } = prompt else {
                    panic!("{name}: {prompt:?}");
                };
                assert_eq!(form.controls[0].tabs.as_ref().unwrap().selected, selected, "{name}");
                response.send(if code == 0 {
                    ModalFormAction::Close
                } else {
                    ModalFormAction::SelectionKey {
                        index: 0, code, shift: 0,
                        action: ControlAction::NavigateTabs { forward: true, boundary: code == 35 },
                    }
                }).unwrap();
            }
            let DebugMessage::Finished(Ok(output)) = next() else { panic!("form failed") };
            assert_eq!(output, "down\t39\ndown\t35\nchange\t1\ndown\t35", "{name}");
        }
    }

    #[test]
    fn vba_debugger_modal_list_waits_for_keydown_and_uses_rewritten_keypress() {
        use super::super::{
            form::{ControlEdit, NewControl},
            inspect_project,
            live_form::{ControlAction, ModalFormAction},
            writer,
        };
        use crate::vba_host::ListSelectionGesture;

        let bytes = writer::create_workbook_project(
            "Sub Main()\nUserForm1.Show\nEnd Sub", "ThisWorkbook", &[],
        ).and_then(writer::append_blank_form).unwrap();
        let bytes = writer::edit_form_controls(
            bytes, "UserForm1", &ControlEdit::Append(NewControl::ListBox),
        ).unwrap();
        let mut modules = inspect_project(bytes).unwrap();
        let form = modules.iter_mut().find(|module| module.kind == ModuleKind::Form).unwrap();
        form.draft = Some(r#"
Private Sub UserForm_Initialize()
    Me.ListBox1.AddItem "Alpha"
    Me.ListBox1.AddItem "Beta"
    Me.ListBox1.AddItem "Charlie"
End Sub
Private Sub ListBox1_KeyDown(ByVal KeyCode As MSForms.ReturnInteger, ByVal Shift As MSForms.fmShiftState)
    Debug.Print "down", KeyCode.Value
    If Shift = 1 Then KeyCode.Value = 0
End Sub
Private Sub ListBox1_KeyPress(ByVal KeyAscii As MSForms.ReturnInteger)
    Debug.Print "press", KeyAscii.Value
    If KeyAscii.Value = 32 Then
        KeyAscii.Value = 0
    Else
        KeyAscii.Value = 99
    End If
End Sub
Private Sub ListBox1_Change()
    Debug.Print "change", Me.ListBox1.ListIndex
End Sub
"#.into());
        let current = modules.iter().position(|module| module.kind == ModuleKind::Standard).unwrap();
        let document = Document::new(ibis_formats::blank(ibis_formats::Kind::Workbook));
        let sheet = document.presentation().slides[0].id;
        let (_run, updates) = debugger::start_project(
            document, sheet, None, "Main".into(), debugger::DebugSettings::default(),
            debugger::Launch::Continue, super::project_loader(&modules, current, Vec::new(), Default::default()),
        ).unwrap();
        let next = || updates.recv_timeout(Duration::from_secs(5)).unwrap();
        let prompt = || match next() {
            DebugMessage::UserForm { form, response, .. } => (form, response),
            other => panic!("expected modal UserForm, got {other:?}"),
        };
        for shift in [1, 0] {
            let (_, response) = prompt();
            response.send(ModalFormAction::SelectionKey {
                index: 0, code: 40, shift,
                action: ControlAction::MoveListFocus {
                    forward: true, boundary: false, gesture: ListSelectionGesture::Select,
                },
            }).unwrap();
        }
        let (_, response) = prompt();
        response.send(ModalFormAction::SelectionKey {
            index: 0, code: 66, shift: 0, action: ControlAction::SearchList('b'),
        }).unwrap();
        let (_, response) = prompt();
        response.send(ModalFormAction::SelectionKey {
            index: 0, code: 32, shift: 0, action: ControlAction::SelectFocusedListRow(ListSelectionGesture::Toggle),
        }).unwrap();
        let (_, response) = prompt();
        response.send(ModalFormAction::Close).unwrap();
        let DebugMessage::Finished(Ok(output)) = next() else { panic!("form failed") };
        assert_eq!(output, "down\t40\ndown\t40\nchange\t0\ndown\t66\npress\t98\nchange\t2\ndown\t32\npress\t32");
    }

    #[test]
    fn vba_debugger_modal_tab_waits_for_cancellable_key_down_and_routes_release() {
        use super::super::{inspect_project, writer, form::{ControlEdit, NewControl}, live_form::ModalFormAction};
        use crate::vba_host::FormFocusSelection;

        let mut bytes = writer::create_workbook_project(
            "Sub Main()\nUserForm1.Show\nDebug.Print \"after\"\nEnd Sub", "ThisWorkbook", &[],
        ).and_then(writer::append_blank_form).unwrap();
        for _ in 0..2 {
            bytes = writer::edit_form_controls(bytes, "UserForm1", &ControlEdit::Append(NewControl::TextBox)).unwrap();
        }
        let mut modules = inspect_project(bytes).unwrap();
        let form = modules.iter_mut().find(|module| module.kind == ModuleKind::Form).unwrap();
        form.draft = Some(r#"
Private attempts As Integer
Private exits As Integer
Private Sub UserForm_Activate()
    Me.TextBox1.SetFocus
End Sub
Private Sub TextBox1_KeyDown(ByVal KeyCode As MSForms.ReturnInteger, ByVal Shift As MSForms.fmShiftState)
    attempts = attempts + 1
    Debug.Print "first", KeyCode.Value, Shift
    If attempts = 1 Then KeyCode.Value = 0
End Sub
Private Sub TextBox1_Enter()
    Debug.Print "enter first"
End Sub
Private Sub TextBox1_Exit(ByVal Cancel As MSForms.ReturnBoolean)
    exits = exits + 1
    Debug.Print "leave first"
    If exits = 1 Then Cancel.Value = True
End Sub
Private Sub TextBox2_KeyDown(ByVal KeyCode As MSForms.ReturnInteger, ByVal Shift As MSForms.fmShiftState)
    Debug.Print "second", KeyCode.Value, Shift
End Sub
Private Sub TextBox2_KeyUp(ByVal KeyCode As MSForms.ReturnInteger, ByVal Shift As MSForms.fmShiftState)
    Debug.Print "release", KeyCode.Value, Shift
End Sub
Private Sub TextBox2_Enter()
    Debug.Print "enter second"
End Sub
Private Sub TextBox2_Exit(ByVal Cancel As MSForms.ReturnBoolean)
    Debug.Print "leave second"
End Sub
"#.into());
        let current = modules.iter().position(|module| module.kind == ModuleKind::Standard).unwrap();
        let document = Document::new(ibis_formats::blank(ibis_formats::Kind::Workbook));
        let sheet = document.presentation().slides[0].id;
        let (_run, updates) = debugger::start_project(
            document, sheet, None, "Main".into(), debugger::DebugSettings::default(),
            debugger::Launch::Continue, super::project_loader(&modules, current, Vec::new(), Default::default()),
        ).unwrap();
        let next = || updates.recv_timeout(Duration::from_secs(5)).unwrap();
        let prompt = || match next() {
            DebugMessage::UserForm { form, response, .. } => (form, response),
            other => panic!("expected modal UserForm, got {other:?}"),
        };
        let (mut form, response) = prompt();
        assert_eq!(form.take_requested_focus(), Some(0));
        response.send(ModalFormAction::Focus(0)).unwrap();
        let (_, response) = prompt();
        response.send(ModalFormAction::TabKey { focused: Some(0), shift: 0 }).unwrap();
        let (mut form, response) = prompt();
        assert_eq!(form.take_requested_focus(), None);
        assert_eq!(form.active_control(None), Some(0));
        response.send(ModalFormAction::TabKey { focused: Some(0), shift: 0 }).unwrap();
        let (mut form, response) = prompt();
        assert_eq!(form.take_requested_focus(), Some(0));
        assert_eq!(form.active_control(None), Some(0));
        response.send(ModalFormAction::TabKey { focused: Some(0), shift: 0 }).unwrap();
        let (mut form, response) = prompt();
        assert_eq!(form.take_requested_focus_with_selection(), Some((1, Some(FormFocusSelection::Tab))));
        response.send(ModalFormAction::KeyUp {
            control: Some(0), code: 9, shift: 0, after_tab_navigation: true,
        }).unwrap();
        let (_, response) = prompt();
        response.send(ModalFormAction::TabKey { focused: Some(0), shift: 1 }).unwrap();
        let (mut form, response) = prompt();
        assert_eq!(form.take_requested_focus_with_selection(), Some((0, Some(FormFocusSelection::Tab))));
        response.send(ModalFormAction::Close).unwrap();
        assert!(matches!(next(), DebugMessage::Finished(Ok(output))
            if output == concat!(
                "enter first\nfirst\t9\t0\nfirst\t9\t0\nleave first\nfirst\t9\t0\nleave first\n",
                "enter second\nrelease\t9\t0\nsecond\t9\t1\nleave second\nenter first\nafter",
            )));
    }

    #[test]
    fn vba_debugger_modal_key_press_cancels_remaps_and_preserves_selected_text() {
        use super::super::{
            inspect_project, writer, form::{ControlEdit, NewControl},
            live_form::{ModalFormAction, ModalTextKey},
        };
        use crate::vba_host::FormFocusSelection;

        let bytes = writer::create_workbook_project(
            "Sub Main()\nUserForm1.Show\nDebug.Print \"after\"\nEnd Sub", "ThisWorkbook", &[],
        ).and_then(writer::append_blank_form)
            .and_then(|project| writer::edit_form_controls(project, "UserForm1", &ControlEdit::Append(NewControl::TextBox)))
            .and_then(|project| writer::edit_form_controls(project, "UserForm1", &ControlEdit::Append(NewControl::ComboBox)))
            .unwrap();
        let mut modules = inspect_project(bytes).unwrap();
        let form = modules.iter_mut().find(|module| module.kind == ModuleKind::Form).unwrap();
        form.draft = Some(r#"
Private ready As Boolean
Private backspaces As Integer
Private Sub UserForm_Activate()
    Me.TextBox1.Value = "東京AB"
    Me.ComboBox1.AddItem "Alpha"
    Me.ComboBox1.MatchEntry = 1
    Me.TextBox1.SetFocus
    ready = True
End Sub
Private Sub TextBox1_KeyDown(ByVal KeyCode As MSForms.ReturnInteger, ByVal Shift As Integer)
    Debug.Print "down", KeyCode.Value, Shift
    If KeyCode.Value = 66 Then KeyCode.Value = 0
End Sub
Private Sub TextBox1_KeyPress(ByVal KeyAscii As MSForms.ReturnInteger)
    Debug.Print "key", KeyAscii.Value
    If KeyAscii.Value = 120 Then KeyAscii.Value = 0
    If KeyAscii.Value = 97 Then KeyAscii.Value = 90
    If KeyAscii.Value = 115 Then Me.TextBox1.Value = "VBA"
    If KeyAscii.Value = 8 Then
        backspaces = backspaces + 1
        If backspaces = 1 Then KeyAscii.Value = 0
        If backspaces = 2 Then KeyAscii.Value = 90
    End If
    If KeyAscii.Value = 98 Then KeyAscii.Value = 8
    If KeyAscii.Value = 109 Then Me.TextBox1.Value = "A葛󠄀😀"
End Sub
Private Sub TextBox1_Change()
    If ready Then Debug.Print "change", Me.TextBox1.Value
End Sub
Private Sub ComboBox1_KeyPress(ByVal KeyAscii As MSForms.ReturnInteger)
    Debug.Print "combo key", KeyAscii.Value
    If KeyAscii.Value = 120 Then KeyAscii.Value = 0
    If KeyAscii.Value = 97 Then KeyAscii.Value = 65
End Sub
Private Sub ComboBox1_Change()
    Debug.Print "combo change", Me.ComboBox1.Text, Me.ComboBox1.ListIndex
End Sub
"#.into());
        let current = modules.iter().position(|module| module.kind == ModuleKind::Standard).unwrap();
        let document = Document::new(ibis_formats::blank(ibis_formats::Kind::Workbook));
        let sheet = document.presentation().slides[0].id;
        let (_run, updates) = debugger::start_project(
            document, sheet, None, "Main".into(), debugger::DebugSettings::default(),
            debugger::Launch::Continue, super::project_loader(&modules, current, Vec::new(), Default::default()),
        ).unwrap();
        let next = || updates.recv_timeout(Duration::from_secs(5)).unwrap();
        let prompt = || match next() {
            DebugMessage::UserForm { form, response, .. } => (form, response),
            other => panic!("expected modal UserForm, got {other:?}"),
        };
        let (mut form, mut response) = prompt();
        assert_eq!(form.take_requested_focus(), Some(0));
        response.send(ModalFormAction::TextKey(ModalTextKey {
            index: 0, code: 66, down: Some((66, 1)), previous: form.controls[0].value.clone(), selection: 0..6,
        })).unwrap();
        (form, response) = prompt();
        assert_eq!(form.controls[0].value, "東京AB");
        for (code, selection, expected, caret) in [
            (120, 6..7, "東京AB", None),
            (97, 6..7, "東京ZB", Some(7)),
            (113, 7..7, "東京ZqB", Some(8)),
            (33, 1..2, "東京ZqB", None),
            (115, 8..9, "VBA", None),
            (8, 3..3, "VBA", None),
            (8, 1..2, "VZA", Some(2)),
            (98, 1..2, "VA", Some(1)),
            (109, 2..2, "A葛󠄀😀", None),
            (8, 12..12, "A葛󠄀", Some(8)),
            (8, 8..8, "A", Some(1)),
            (8, 0..0, "A", None),
        ] {
            response.send(ModalFormAction::TextKey(ModalTextKey {
                index: 0, code, down: (code == 97).then_some((65, 0)), previous: form.controls[0].value.clone(), selection,
            })).unwrap();
            (form, response) = prompt();
            assert_eq!(form.controls[0].value, expected);
            assert_eq!(form.take_requested_focus_with_selection(), caret.map(|offset| {
                (0, Some(FormFocusSelection::EditRange { start: offset, end: offset }))
            }));
        }
        response.send(ModalFormAction::Focus(1)).unwrap();
        (form, response) = prompt();
        assert_eq!(form.active_control(None), Some(1));
        for (code, expected, selection) in [
            (120, "", None),
            (97, "Alpha", Some((1, Some(FormFocusSelection::EditRange { start: 1, end: 5 })))),
        ] {
            response.send(ModalFormAction::TextKey(ModalTextKey {
                index: 1, code, down: None, previous: String::new(), selection: 0..0,
            })).unwrap();
            (form, response) = prompt();
            assert_eq!(form.controls[1].input_text().as_deref(), Some(expected));
            assert_eq!(form.take_requested_focus_with_selection(), selection);
        }
        response.send(ModalFormAction::Close).unwrap();
        let message = next();
        assert!(matches!(&message, DebugMessage::Finished(Ok(output))
            if output == concat!("down\t66\t1\nkey\t120\ndown\t65\t0\nkey\t97\nchange\t東京ZB\nkey\t113\nchange\t東京ZqB\nkey\t33\nkey\t115\nchange\tVBA\n",
                "key\t8\nkey\t8\nchange\tVZA\nkey\t98\nchange\tVA\nkey\t109\nchange\tA葛󠄀😀\n",
                "key\t8\nchange\tA葛󠄀\nkey\t8\nchange\tA\nkey\t8\n",
                "combo key\t120\ncombo key\t97\ncombo change\tAlpha\t0\nafter")),
            "{message:?}");
    }

    #[test]
    fn vba_inspector_debugger_run_to_cursor_matches_only_the_selected_module() {
        let module = |name: &str, source: &str| Module {
            code_page: 1252,
            compiler_constants: Arc::default(),
            name: name.into(),
            kind: ModuleKind::Standard,
            source: source.into(),
            draft: None,
            read_only: false,
            design: None,
            form_objects: None,
        };
        let modules = [
            module(
                "Runner",
                "Sub Main()\n    Support.WriteProbe\n    Debug.Print \"runner\"\nEnd Sub",
            ),
            module(
                "Support",
                "Public Sub WriteProbe()\n    Range(\"A1\") = 7\n    Debug.Print \"support\"\nEnd Sub",
            ),
        ];
        let original = Document::new(ibis_formats::blank(ibis_formats::Kind::Workbook));
        let sheet = original.presentation().slides[0].id;
        for launch in [
            debugger::Launch::Step,
            debugger::Launch::RunToLine(Some("runner".into()), 3),
        ] {
            let started_at_entry = matches!(launch, debugger::Launch::Step);
            let breakpoints = debugger::DebugSettings::default();
            let (mut run, updates) = debugger::start_project(
                Document::new(original.presentation().clone()),
                sheet,
                None,
                "Main".into(),
                breakpoints.clone(),
                launch,
                project_loader(&modules, 0, Vec::new(), Default::default()),
            )
            .unwrap();
            let next = || updates.recv_timeout(Duration::from_secs(5)).unwrap();
            if started_at_entry {
                assert!(matches!(next(), DebugMessage::Paused { range, .. } if range.line == 2));
                run.paused = true;
                assert!(run.run_to_line(Some("runner".into()), 3));
            }
            assert!(matches!(
                next(),
                DebugMessage::Paused { range, module: Some(module), .. }
                    if range.line == 3 && module == "runner"
            ));
            assert!(breakpoints.lock().unwrap().is_empty());
            run.paused = true;
            assert!(run.control(DebugAction::Continue));
            assert!(
                matches!(next(), DebugMessage::Finished(Ok(output)) if output == "support\nrunner")
            );
        }
        let original_sheet =
            ibis_doc_model::sheet_calc::sheet_of_slide(&original.presentation().slides[0]).unwrap();
        assert!(original_sheet.cell(0, 0).is_none());
        assert_eq!(original.undo_len(), 0);
    }

    #[test]
    fn vba_inspector_debugger_breaks_in_qualified_modules_with_drafts() {
        let module = |name: &str, source: &str| Module {
            code_page: 1252,
            compiler_constants: Arc::default(),
            name: name.into(),
            kind: ModuleKind::Standard,
            source: source.into(),
            draft: None,
            read_only: false,
            design: None,
            form_objects: None,
        };
        let modules = [
            module(
                "Runner",
                "Option Explicit\nConst ProbeInput As Long = ImportedStart + 1\nSub Main()\n    Debug.Print Support.Compute(ProbeInput)\n    Debug.Print \"skip me\"\n    Debug.Print \"complete\"\nEnd Sub",
            ),
            Module {
                draft: Some(
                    "Public Function Compute(ByVal inputValue As VendorModes.Mode) As Mode\n    Range(\"A1\") = inputValue\n    Compute = Range(\"A1\").Value2 * VendorModes.Factor\nEnd Function"
                        .into(),
                ),
                ..module("Support", "Public Function Compute(inputValue)\nCompute = 0\nEnd Function")
            },
        ];
        let original = Document::new(ibis_formats::blank(ibis_formats::Kind::Workbook));
        let sheet = original.presentation().slides[0].id;
        let constants = Arc::new(
            [
                ("importedstart".into(), 20),
                ("vendormodes.factor".into(), 2),
            ]
            .into(),
        );
        let breakpoints = debugger::DebugSettings::default();
        breakpoints
            .lock()
            .unwrap()
            .entry("support".into())
            .or_default()
            .insert(3);
        let (mut run, updates) = debugger::start_project(
            Document::new(original.presentation().clone()),
            sheet,
            None,
            "Main".into(),
            breakpoints,
            debugger::Launch::Step,
            project_loader(
                &modules,
                0,
                Vec::new(),
                ReferenceBindings {
                    longs: constants,
                    enums: Arc::new(["vendormodes.mode".into(), "mode".into()].into()),
                    ..Default::default()
                },
            ),
        )
        .unwrap();
        let next = || updates.recv_timeout(Duration::from_secs(5)).unwrap();
        assert!(matches!(
            next(),
            DebugMessage::Paused { range, module: Some(module), .. }
                if range.line == 4 && module == "runner"
        ));
        run.paused = true;
        assert!(run.control(DebugAction::Continue));
        let stop = next();
        let DebugMessage::Paused {
            range,
            module,
            locals,
            call_stack,
            ..
        } = stop
        else {
            panic!("expected to stop in the workbook's Support module, received {stop:?}");
        };
        assert_eq!(module.as_deref(), Some("support"));
        assert_eq!(range.line, 3);
        let [root, child] = call_stack.as_slice() else {
            panic!("expected Main to call Compute, got {call_stack:?}");
        };
        assert_eq!(root.module.as_deref(), Some("runner"));
        assert_eq!(root.procedure, "main");
        assert_eq!(root.call_site, None);
        assert_eq!(child.module.as_deref(), Some("support"));
        assert_eq!(child.procedure, "compute");
        assert_eq!(child.call_site.map(|site| site.line), Some(4));
        assert!(
            locals
                .iter()
                .any(|local| local.name == "inputvalue" && local.value == "21")
        );
        run.remember_stop(module.as_deref(), range, &call_stack);
        assert_eq!(
            run.location(debugger::Navigation::Execution),
            Some((Some("support"), range))
        );
        assert!(matches!(
            run.location(debugger::Navigation::Caller),
            Some((Some("runner"), site)) if site.line == 4
        ));
        assert!(run.control(DebugAction::StepOut));
        assert!(run.location(debugger::Navigation::Caller).is_none());
        assert!(matches!(
            next(),
            DebugMessage::Paused { range, module: Some(module), call_stack, .. }
                if range.line == 5 && module == "runner" && call_stack.len() == 1
        ));
        run.paused = true;
        assert!(run.control(DebugAction::SetNextStatement { line: 10 }));
        assert!(matches!(
            next(),
            DebugMessage::Paused { range, rejected_line: Some(10), .. } if range.line == 5
        ));
        run.paused = true;
        assert!(run.control(DebugAction::SetNextStatement { line: 6 }));
        assert!(matches!(next(), DebugMessage::Paused { range, .. } if range.line == 6));
        run.paused = true;
        assert!(run.control(DebugAction::Continue));
        assert!(matches!(next(), DebugMessage::Finished(Ok(output)) if output == "42\ncomplete"));
        let sheet =
            ibis_doc_model::sheet_calc::sheet_of_slide(&original.presentation().slides[0]).unwrap();
        assert!(sheet.cell(0, 0).is_none());
        assert_eq!(original.undo_len(), 0);
    }
}
