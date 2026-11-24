// SPDX-License-Identifier: AGPL-3.0-only

use std::collections::BTreeSet;
use std::sync::atomic::{AtomicBool, Ordering};
use std::sync::mpsc::{Receiver, Sender};
use std::sync::{Arc, Mutex};

use ibis_doc_model::{Document, SlideId};
use ibis_vba::{DebugAction, DebugLocation, DebugStop, Debugger, SourceRange, TraceLocal};

use crate::vba_host::{WorkbookMacro, WorkbookSelection};

pub(super) enum DebugMessage {
    Paused {
        range: SourceRange,
        procedure: String,
        locals: Vec<TraceLocal>,
        truncated: bool,
    },
    Finished(Result<String, String>),
}

pub(super) type Breakpoints = Arc<Mutex<BTreeSet<u32>>>;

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
        self.breakpoints
            .lock()
            .is_ok_and(|lines| lines.contains(&location.range.line))
    }

    fn stopped(&mut self, stop: DebugStop<'_>) -> DebugAction {
        if self
            .messages
            .send(DebugMessage::Paused {
                range: stop.location.range,
                procedure: stop.location.procedure.into(),
                locals: stop.locals,
                truncated: stop.locals_truncated,
            })
            .is_err()
        {
            return DebugAction::Stop;
        }
        self.actions.recv().unwrap_or(DebugAction::Stop)
    }
}

pub(super) struct DebugRun {
    actions: Sender<DebugAction>,
    pub identity: Arc<()>,
    pub paused: bool,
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

pub(super) fn start(
    mut document: Document,
    sheet: SlideId,
    selection: Option<WorkbookSelection>,
    source: String,
    procedure: String,
    breakpoints: Breakpoints,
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
        .name("VBA draft debugger".into())
        .spawn(move || {
            let result = WorkbookMacro::load(&source)
                .and_then(|mut project| {
                    project.set_selection(selection);
                    project.invoke_debugger(&mut document, sheet, &procedure, &mut debugger)
                })
                .map(|result| result.immediate_output.join("\n"))
                .map_err(|error| error.to_string());
            let _ = debugger.messages.send(DebugMessage::Finished(result));
        })?;
    Ok((
        DebugRun {
            actions,
            identity: Arc::new(()),
            paused: false,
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
        breakpoints.lock().unwrap().insert(5);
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
