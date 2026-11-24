// SPDX-License-Identifier: AGPL-3.0-only

use std::collections::{BTreeMap, BTreeSet};
use std::sync::atomic::{AtomicBool, Ordering};
use std::sync::mpsc::{Receiver, Sender};
use std::sync::{Arc, Mutex};

use ibis_doc_model::{Document, SlideId};
use ibis_vba::{DebugAction, DebugLocation, DebugStop, Debugger, SourceRange, TraceLocal};

use crate::vba_host::{WorkbookMacro, WorkbookSelection};

#[derive(Debug)]
pub(crate) enum DebugMessage {
    Paused {
        range: SourceRange,
        module: Option<String>,
        procedure: String,
        locals: Vec<TraceLocal>,
        truncated: bool,
        rejected_line: Option<u32>,
    },
    Finished(Result<String, String>),
}

pub(crate) type Breakpoints = Arc<Mutex<BTreeMap<String, BTreeSet<u32>>>>;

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

pub(crate) fn set_next_shortcut(event: &gpui_kit::KeyDownEvent) -> bool {
    let key = &event.keystroke;
    key.key == "f9"
        && key.modifiers.control
        && !key.modifiers.alt
        && !key.modifiers.shift
        && !key.modifiers.platform
}

pub(crate) fn pause_output(
    range: SourceRange,
    module: Option<&str>,
    procedure: &str,
    locals: Vec<TraceLocal>,
    truncated: bool,
    rejected_line: Option<u32>,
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
    result
}

struct WorkerDebugger {
    breakpoints: Breakpoints,
    messages: Sender<DebugMessage>,
    actions: Receiver<DebugAction>,
    stop: Arc<AtomicBool>,
}

impl Debugger for WorkerDebugger {
    fn start_paused(&self) -> bool {
        true
    }

    fn stop_requested(&self) -> bool {
        self.stop.load(Ordering::Relaxed)
    }

    fn has_breakpoint(&self, location: DebugLocation<'_>) -> bool {
        self.breakpoints.lock().is_ok_and(|modules| {
            let contains = |name| {
                modules
                    .get(name)
                    .is_some_and(|lines| lines.contains(&location.range.line))
            };
            contains("") || location.module.is_some_and(contains)
        })
    }

    fn stopped(&mut self, stop: DebugStop<'_>) -> DebugAction {
        if self
            .messages
            .send(DebugMessage::Paused {
                range: stop.location.range,
                module: stop.location.module.map(str::to_owned),
                procedure: stop.location.procedure.into(),
                locals: stop.locals,
                truncated: stop.locals_truncated,
                rejected_line: stop.rejected_line,
            })
            .is_err()
        {
            return DebugAction::Stop;
        }
        self.actions.recv().unwrap_or(DebugAction::Stop)
    }
}

pub(crate) struct DebugRun {
    actions: Sender<DebugAction>,
    pub identity: Arc<()>,
    pub paused: bool,
    pub paused_module: Option<String>,
    stop: Arc<AtomicBool>,
}

impl DebugRun {
    pub fn control(&mut self, action: DebugAction) -> bool {
        if action == DebugAction::Stop {
            self.stop.store(true, Ordering::Relaxed);
        }
        if !self.paused && action != DebugAction::Stop {
            return false;
        }
        let sent = self.actions.send(action).is_ok();
        self.paused = false;
        sent
    }
}

impl Drop for DebugRun {
    fn drop(&mut self) {
        self.stop.store(true, Ordering::Relaxed);
    }
}

pub(crate) fn start(
    document: Document,
    sheet: SlideId,
    selection: Option<WorkbookSelection>,
    source: String,
    procedure: String,
    breakpoints: Breakpoints,
) -> std::io::Result<(DebugRun, Receiver<DebugMessage>)> {
    start_project(
        document,
        sheet,
        selection,
        procedure,
        breakpoints,
        move || WorkbookMacro::load(&source).map_err(|error| error.to_string()),
    )
}

pub(crate) fn start_project(
    mut document: Document,
    sheet: SlideId,
    selection: Option<WorkbookSelection>,
    procedure: String,
    breakpoints: Breakpoints,
    load: impl FnOnce() -> Result<WorkbookMacro, String> + Send + 'static,
) -> std::io::Result<(DebugRun, Receiver<DebugMessage>)> {
    let (messages, updates) = std::sync::mpsc::channel();
    let (actions, controls) = std::sync::mpsc::channel();
    let stop = Arc::new(AtomicBool::new(false));
    let mut debugger = WorkerDebugger {
        stop: Arc::clone(&stop),
        breakpoints: Arc::clone(&breakpoints),
        messages,
        actions: controls,
    };
    std::thread::Builder::new()
        .name("VBA debugger".into())
        .spawn(move || {
            let result = load().and_then(|mut project| {
                project.set_selection(selection);
                project
                    .invoke_debugger(&mut document, sheet, &procedure, &mut debugger)
                    .map(|result| result.immediate_output.join("\n"))
                    .map_err(|error| error.to_string())
            });
            let _ = debugger.messages.send(DebugMessage::Finished(result));
        })?;
    Ok((
        DebugRun {
            actions,
            identity: Arc::new(()),
            paused: false,
            paused_module: None,
            stop,
        },
        updates,
    ))
}

#[cfg(test)]
mod tests {
    use super::{Breakpoints, DebugAction, DebugMessage, start};
    use ibis_doc_model::{Document, sheet_calc::sheet_of_slide};
    use std::time::Duration;

    #[test]
    fn vba_draft_debugger_steps_and_reads_writes_in_an_isolated_workbook() {
        let document = Document::new(ibis_formats::blank(ibis_formats::Kind::Workbook));
        let sheet = document.presentation().slides[0].id;
        let breakpoints = Breakpoints::default();
        breakpoints
            .lock()
            .unwrap()
            .entry(String::new())
            .or_default()
            .insert(5);
        let (run, updates) = start(
            Document::new(document.presentation().clone()),
            sheet,
            None,
            "Sub Main()\nDim n As Long\nn = 42\nRange(\"A1\") = n\nDebug.Print Range(\"A1\").Value2\nEnd Sub".into(),
            "Main".into(),
            breakpoints,
        ).unwrap();
        let next = || updates.recv_timeout(Duration::from_secs(5)).unwrap();
        assert!(matches!(next(), DebugMessage::Paused { range, .. } if range.line == 2));
        run.actions.send(DebugAction::Continue).unwrap();
        let DebugMessage::Paused { range, locals, .. } = next() else {
            panic!("Expected a breakpoint")
        };
        assert_eq!(range.line, 5);
        assert_eq!(locals[0].value, "42");
        run.actions.send(DebugAction::StepOver).unwrap();
        assert!(matches!(next(), DebugMessage::Finished(Ok(value)) if value == "42"));
        let original = sheet_of_slide(document.presentation().slide(sheet).unwrap()).unwrap();
        assert!(original.cell(0, 0).is_none());
        assert_eq!(document.undo_len(), 0);
    }
}
