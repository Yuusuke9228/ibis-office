// SPDX-License-Identifier: AGPL-3.0-only
// Additional terms under AGPL-3.0 section 7(b): see NOTICE.

use std::collections::VecDeque;

use gpui_kit::component::input::{InputEvent, InputState};
use gpui_kit::*;

use super::debugger::DebugRun;
use crate::shell::{
    chrome::{action_button, text_field},
    editor::SlideEditor,
    i18n::text,
};

#[derive(Clone, Copy)]
pub(crate) enum ExpressionAction {
    Evaluate,
    Watch,
    BreakWatch,
    BreakWatchChanged,
    RunUntil,
    RunUntilChanged,
}

type Submit = fn(&mut SlideEditor, ExpressionAction, &mut Context<SlideEditor>);
type Navigate = fn(&mut SlideEditor, bool, &mut Window, &mut Context<SlideEditor>) -> bool;

const HISTORY_LIMIT: usize = 32;

#[derive(Default)]
struct ExpressionHistory {
    entries: VecDeque<String>,
    selected: Option<usize>,
    draft: Option<SharedString>,
}

impl ExpressionHistory {
    fn record(&mut self, expression: &str) {
        if self.entries.back().is_none_or(|entry| entry != expression) {
            if self.entries.len() == HISTORY_LIMIT {
                self.entries.pop_front();
            }
            self.entries.push_back(expression.into());
        }
        self.selected = None;
        self.draft = None;
    }

    fn navigate(&mut self, previous: bool, current: SharedString) -> Option<SharedString> {
        let index = if previous {
            match self.selected {
                Some(index) => index.checked_sub(1)?,
                None => {
                    let last = self.entries.len().checked_sub(1)?;
                    self.draft = Some(current);
                    last
                }
            }
        } else {
            self.selected? + 1
        };
        if index == self.entries.len() {
            self.selected = None;
            return self.draft.take();
        }
        self.selected = Some(index);
        Some(self.entries[index].clone().into())
    }
}

pub(crate) struct ExpressionInput {
    input: Entity<InputState>,
    result: Option<SharedString>,
    history: ExpressionHistory,
    navigate: Navigate,
    _submission: Subscription,
}

impl ExpressionInput {
    pub(crate) fn new(
        window: &mut Window,
        cx: &mut Context<SlideEditor>,
        submit: Submit,
        navigate: Navigate,
    ) -> Self {
        let input =
            cx.new(|cx| InputState::new(window, cx).placeholder(text("xlsx.vba-debug-expression")));
        let submission = cx.subscribe_in(&input, window, move |editor, _, event, _, cx| {
            if matches!(event, InputEvent::PressEnter { .. }) {
                submit(editor, ExpressionAction::Evaluate, cx);
            }
        });
        Self {
            input,
            result: None,
            history: ExpressionHistory::default(),
            navigate,
            _submission: submission,
        }
    }

    pub(crate) fn focus(&self, window: &mut Window, cx: &mut App) {
        self.input.update(cx, |input, cx| input.focus(window, cx));
    }

    pub(crate) fn navigate_history(
        &mut self,
        previous: bool,
        window: &mut Window,
        cx: &mut Context<SlideEditor>,
    ) -> bool {
        let value = self.input.read(cx).value();
        let Some(expression) = self.history.navigate(previous, value) else {
            return false;
        };
        self.input
            .update(cx, |input, cx| input.set_value(expression, window, cx));
        true
    }

    pub(crate) fn render(&self, cx: &mut Context<SlideEditor>, submit: Submit) -> Div {
        let navigate = self.navigate;
        div()
            .flex()
            .flex_col()
            .gap_2()
            .child(
                div()
                    .flex()
                    .flex_wrap()
                    .gap_2()
                    .child(
                        div()
                            .min_w(px(120.))
                            .flex_1()
                            .capture_key_down(cx.listener(
                                move |editor, event: &KeyDownEvent, window, cx| {
                                    let key = event.keystroke.key.as_str();
                                    if event.keystroke.modifiers == Modifiers::default()
                                        && matches!(key, "up" | "down")
                                        && navigate(editor, key == "up", window, cx)
                                    {
                                        window.prevent_default();
                                        cx.stop_propagation();
                                    }
                                },
                            ))
                            .child(text_field(&self.input).full_width()),
                    )
                    .child(
                        action_button("vba-evaluate-expression")
                            .label(text("xlsx.vba-debug-evaluate-expression"))
                            .on_click(cx.listener(move |editor, _, _, cx| {
                                submit(editor, ExpressionAction::Evaluate, cx)
                            })),
                    )
                    .child(
                        action_button("vba-toggle-expression-watch")
                            .label(text("xlsx.vba-debug-toggle-expression-watch"))
                            .on_click(cx.listener(move |editor, _, _, cx| {
                                submit(editor, ExpressionAction::Watch, cx)
                            })),
                    )
                    .child(
                        action_button("vba-toggle-break-watch")
                            .label(text("xlsx.vba-debug-toggle-break-watch"))
                            .on_click(cx.listener(move |editor, _, _, cx| {
                                submit(editor, ExpressionAction::BreakWatch, cx)
                            })),
                    )
                    .child(
                        action_button("vba-toggle-break-on-change-watch")
                            .label(text("xlsx.vba-debug-toggle-break-on-change-watch"))
                            .on_click(cx.listener(move |editor, _, _, cx| {
                                submit(editor, ExpressionAction::BreakWatchChanged, cx)
                            })),
                    )
                    .child(
                        action_button("vba-run-until-expression")
                            .label(text("xlsx.vba-debug-run-until-expression"))
                            .on_click(cx.listener(move |editor, _, _, cx| {
                                submit(editor, ExpressionAction::RunUntil, cx)
                            })),
                    )
                    .child(
                        action_button("vba-run-until-expression-changes")
                            .label(text("xlsx.vba-debug-run-until-expression-changes"))
                            .on_click(cx.listener(move |editor, _, _, cx| {
                                submit(editor, ExpressionAction::RunUntilChanged, cx)
                            })),
                    ),
            )
            .children(self.result.clone().map(|result| div().child(result)))
    }
    pub(crate) fn submit(
        &mut self,
        run: &mut DebugRun,
        action: ExpressionAction,
        cx: &mut Context<SlideEditor>,
    ) {
        let source = self.input.read(cx).value();
        let source = source.trim();
        if source.is_empty() {
            return;
        }
        if source.len() > 4096 {
            self.result = Some(text("xlsx.vba-debug-expression-too-long"));
            cx.notify();
            return;
        }
        let sent = match action {
            ExpressionAction::Evaluate => run.evaluate(source.to_owned()),
            ExpressionAction::Watch => run.toggle_expression_watch(source.to_owned()),
            ExpressionAction::BreakWatch => run.toggle_break_watch(source.to_owned(), false),
            ExpressionAction::BreakWatchChanged => run.toggle_break_watch(source.to_owned(), true),
            ExpressionAction::RunUntil => run.run_until(source.to_owned(), false),
            ExpressionAction::RunUntilChanged => run.run_until(source.to_owned(), true),
        };
        if sent {
            self.history.record(source);
            self.result = None;
            cx.notify();
        }
    }

    pub(crate) fn clear_result(&mut self) {
        self.result = None;
    }

    pub(crate) fn record_result(&mut self, source: String, result: Result<String, String>) {
        self.result = Some(
            match result {
                Ok(value) => format!("{source} = {value}"),
                Err(error) => error,
            }
            .into(),
        );
    }
}

#[cfg(test)]
mod tests {
    use super::{ExpressionHistory, HISTORY_LIMIT};

    #[test]
    fn vba_immediate_history_recalls_submitted_expressions_and_restores_the_draft() {
        let mut history = ExpressionHistory::default();
        assert_eq!(history.navigate(true, "unfinished".into()), None);
        history.record("A");
        history.record("B");
        history.record("B");
        assert_eq!(
            history
                .navigate(true, "unfinished".into())
                .unwrap()
                .as_str(),
            "B"
        );
        assert_eq!(history.navigate(true, "B".into()).unwrap().as_str(), "A");
        assert_eq!(history.navigate(true, "A".into()), None);
        assert_eq!(history.navigate(false, "A".into()).unwrap().as_str(), "B");
        assert_eq!(
            history.navigate(false, "B".into()).unwrap().as_str(),
            "unfinished"
        );
        assert_eq!(history.navigate(false, "unfinished".into()), None);
        for index in 0..=HISTORY_LIMIT {
            history.record(&format!("Var{index}"));
        }
        assert_eq!(history.entries.len(), HISTORY_LIMIT);
        assert_eq!(history.entries.front().unwrap(), "Var1");
    }
}
