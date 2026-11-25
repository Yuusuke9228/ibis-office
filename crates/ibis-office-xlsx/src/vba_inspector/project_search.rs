// SPDX-License-Identifier: AGPL-3.0-only

use std::ops::Range;

use gpui_kit::component::input::{InputEvent, InputState, RopeExt as _};
use gpui_kit::component::{h_flex, v_flex};
use gpui_kit::*;

use super::{Module, module_source};
use crate::ext::*;
use crate::shell::{
    chrome::{action_button, primary_button, text_field},
    editor::SlideEditor,
    i18n::text,
};

const MAX_HITS: usize = 64;

pub(super) fn is_shortcut(key: &Keystroke) -> bool {
    let modifiers = key.modifiers;
    key.key.eq_ignore_ascii_case("f")
        && modifiers.shift
        && !modifiers.alt
        && (modifiers.platform ^ modifiers.control)
}

#[derive(Clone, Debug, PartialEq, Eq)]
struct Hit {
    module: usize,
    line: usize,
    range: Range<usize>,
    matched: String,
    preview: String,
}

#[derive(Default)]
struct Results {
    query: String,
    hits: Vec<Hit>,
    selected: Option<usize>,
    truncated: bool,
}

impl Results {
    fn selected_for(&self, query: &str) -> Option<&Hit> {
        if self.query != query {
            return None;
        }
        self.selected.and_then(|index| self.hits.get(index))
    }

    fn move_selection(&mut self, query: &str, backwards: bool) -> Option<usize> {
        if self.query != query || self.hits.is_empty() {
            return None;
        }
        let last = self.hits.len() - 1;
        let index = match (self.selected, backwards) {
            (None | Some(0), true) => last,
            (Some(index), true) => index - 1,
            (Some(index), false) if index < last => index + 1,
            _ => 0,
        };
        self.selected = Some(index);
        Some(index)
    }
}

fn search<'a>(sources: impl IntoIterator<Item = &'a str>, query: &str) -> Results {
    let mut result = Results {
        query: query.into(),
        ..Results::default()
    };
    if query.is_empty() {
        return result;
    }
    let Ok(pattern) = regex::RegexBuilder::new(&regex::escape(query))
        .case_insensitive(true)
        .build()
    else {
        return result;
    };
    for (module, source) in sources.into_iter().enumerate() {
        let mut offset = 0;
        for (line, contents) in super::physical_lines(source).enumerate() {
            for matched in pattern.find_iter(contents) {
                if result.hits.len() == MAX_HITS {
                    result.truncated = true;
                    return result;
                }
                let range = matched.range();
                result.hits.push(Hit {
                    module,
                    line: line + 1,
                    range: offset + range.start..offset + range.end,
                    matched: matched.as_str().to_owned(),
                    preview: contents[range.start..]
                        .trim_end()
                        .chars()
                        .take(96)
                        .collect(),
                });
            }
            offset += contents.len();
        }
    }
    result
}

pub(super) struct Panel {
    query: Entity<InputState>,
    _subscription: Subscription,
    results: Option<Results>,
    scroll: ScrollHandle,
}

impl Panel {
    fn new(window: &mut Window, cx: &mut Context<SlideEditor>) -> Self {
        let query = cx.new(|cx| InputState::new(window, cx).placeholder(text("_shell.find-what")));
        let subscription = cx.subscribe_in(
            &query,
            window,
            |editor, _, event: &InputEvent, window, cx| match event {
                InputEvent::PressEnter { .. } => editor.submit_vba_project_search(window, cx),
                InputEvent::Change => cx.notify(),
                _ => {}
            },
        );
        Self {
            query,
            _subscription: subscription,
            results: None,
            scroll: ScrollHandle::new(),
        }
    }

    pub(super) fn render(&self, modules: &[Module], cx: &mut Context<SlideEditor>) -> AnyElement {
        let mut body = v_flex().gap_2().child(
            h_flex()
                .gap_2()
                .child(
                    div()
                        .min_w_0()
                        .flex_1()
                        .child(text_field(&self.query).full_width()),
                )
                .child(
                    action_button("vba-search-project-submit")
                        .label(text("_shell.find"))
                        .on_click(cx.listener(|this, _, _, cx| this.search_vba_project(cx))),
                )
                .child(
                    action_button("vba-search-project-close")
                        .label(text("_shell.close"))
                        .on_click(cx.listener(|this, _, window, cx| {
                            this.toggle_vba_project_search(window, cx);
                        })),
                ),
        );
        if let Some(results) = &self.results {
            if results.hits.is_empty() {
                body = body.child(text("xlsx.vba-search-project-empty"));
            } else {
                let mut list = v_flex()
                    .id("vba-project-search-results")
                    .max_h(px(196.))
                    .overflow_y_scroll()
                    .track_scroll(&self.scroll);
                let selected = results
                    .selected
                    .filter(|_| results.query == self.query.read(cx).value().as_ref());
                for (index, hit) in results.hits.iter().enumerate() {
                    let label =
                        format!("{}:{}  {}", modules[hit.module].name, hit.line, hit.preview);
                    let id = ("vba-search-project-result", index);
                    let button = if selected == Some(index) {
                        primary_button(id)
                    } else {
                        action_button(id)
                    };
                    list = list.child(button.label(label).on_click(cx.listener({
                        let hit = hit.clone();
                        move |this, _, window, cx| {
                            this.jump_to_vba_search_hit(&hit, window, cx);
                        }
                    })));
                }
                body = body.child(list);
                if results.truncated {
                    body = body.child(text("xlsx.vba-search-project-truncated"));
                }
            }
        }
        let input = self.query.clone();
        body.capture_key_down(cx.listener(move |this, event: &KeyDownEvent, window, cx| {
            let handled = match event.keystroke.key.as_str() {
                "escape" => {
                    this.toggle_vba_project_search(window, cx);
                    true
                }
                "up" | "down" if input.read(cx).focus_handle(cx).is_focused(window) => {
                    this.move_vba_search_selection(event.keystroke.key == "up", cx)
                }
                _ => false,
            };
            if handled {
                window.prevent_default();
                cx.stop_propagation();
            }
        }))
        .into_any_element()
    }
}

#[ibis_office_macros::editor_ext(VbaProjectSearchExt)]
impl SlideEditor {
    pub(crate) fn toggle_vba_project_search(
        &mut self,
        window: &mut Window,
        cx: &mut Context<Self>,
    ) {
        let Some(panel) = self.wb_mut().panels.vba_inspector.as_mut() else {
            return;
        };
        if panel.project_search.take().is_some() {
            panel.code.update(cx, |editor, cx| editor.focus(window, cx));
            cx.notify();
        } else {
            self.focus_vba_project_search(window, cx);
        }
    }

    pub(crate) fn focus_vba_project_search(&mut self, window: &mut Window, cx: &mut Context<Self>) {
        let Some(panel) = self.wb_mut().panels.vba_inspector.as_mut() else {
            return;
        };
        panel
            .project_search
            .get_or_insert_with(|| Panel::new(window, cx))
            .query
            .read(cx)
            .focus_handle(cx)
            .focus(window, cx);
        cx.notify();
    }

    fn search_vba_project(&mut self, cx: &mut Context<Self>) {
        let Some(panel) = self.wb_mut().panels.vba_inspector.as_mut() else {
            return;
        };
        panel.store_draft(cx);
        if let Some(search_panel) = &mut panel.project_search {
            let query = search_panel.query.read(cx).value();
            search_panel.results = Some(search(panel.modules.iter().map(module_source), &query));
            search_panel.scroll.scroll_to_item(0);
            cx.notify();
        }
    }

    fn move_vba_search_selection(&mut self, backwards: bool, cx: &mut Context<Self>) -> bool {
        let Some(panel) = self
            .wb_mut()
            .panels
            .vba_inspector
            .as_mut()
            .and_then(|panel| panel.project_search.as_mut())
        else {
            return false;
        };
        let query = panel.query.read(cx).value();
        let Some(index) = panel
            .results
            .as_mut()
            .and_then(|results| results.move_selection(&query, backwards))
        else {
            return false;
        };
        panel.scroll.scroll_to_item(index);
        cx.notify();
        true
    }

    fn submit_vba_project_search(&mut self, window: &mut Window, cx: &mut Context<Self>) {
        let selected = self
            .wb()
            .panels
            .vba_inspector
            .as_ref()
            .and_then(|panel| panel.project_search.as_ref())
            .and_then(|panel| {
                panel
                    .results
                    .as_ref()?
                    .selected_for(&panel.query.read(cx).value())
            })
            .cloned();
        if let Some(hit) = selected {
            self.jump_to_vba_search_hit(&hit, window, cx);
        } else {
            self.search_vba_project(cx);
        }
    }

    fn jump_to_vba_search_hit(&mut self, hit: &Hit, window: &mut Window, cx: &mut Context<Self>) {
        let Some(panel) = self.wb_mut().panels.vba_inspector.as_mut() else {
            return;
        };
        panel.store_draft(cx);
        let current = panel
            .modules
            .get(hit.module)
            .and_then(|module| module_source(module).get(hit.range.clone()));
        if current != Some(hit.matched.as_str()) {
            self.search_vba_project(cx);
            return;
        }
        if hit.module != panel.selected && !panel.select_module(hit.module, window, cx) {
            return;
        }
        panel.code.update(cx, |editor, cx| {
            let position = editor.text().offset_to_position(hit.range.start);
            editor.set_cursor_position(position, window, cx);
            editor.focus(window, cx);
        });
        cx.notify();
    }
}

#[cfg(test)]
mod tests {
    use super::{MAX_HITS, search};

    #[test]
    fn project_search_folds_unicode_case_and_keeps_original_byte_ranges() {
        let source = "' 東京 K.ς and K.Σ\r\n' Kxσ";
        let result = search([source], "k.σ");
        assert_eq!(result.hits.len(), 2);
        for (hit, expected) in result.hits.iter().zip(["K.ς", "K.Σ"]) {
            assert_eq!(hit.line, 1);
            assert_eq!(hit.matched, expected);
            assert_eq!(&source[hit.range.clone()], expected);
        }
    }

    #[test]
    fn project_search_uses_the_same_physical_lines_as_the_vba_compiler() {
        let source = "Sub Test()\r'前書き\u{2028}Call target\u{2029}End Sub";
        let result = search([source], "target");
        assert_eq!(result.hits[0].line, 3);
        assert_eq!(&source[result.hits[0].range.clone()], "target");
    }

    #[test]
    fn project_search_keyboard_selection_wraps_and_rejects_a_stale_query() {
        let mut results = search(["Sub Test()", "Sub TestAgain()"], "test");
        assert!(results.selected_for("test").is_none());
        assert_eq!(results.move_selection("test", true), Some(1));
        assert_eq!(results.selected_for("test").unwrap().module, 1);
        assert_eq!(results.move_selection("test", false), Some(0));
        assert_eq!(results.move_selection("new query", false), None);
        assert!(results.selected_for("new query").is_none());
        assert_eq!(results.selected_for("test").unwrap().module, 0);
        assert_eq!(
            search(["Sub Test()"], "missing").move_selection("missing", true),
            None
        );
    }

    #[test]
    fn project_search_shortcut_requires_shift_and_one_main_modifier() {
        for (key, accepted) in [
            ("cmd-shift-f", true),
            ("ctrl-shift-f", true),
            ("cmd-f", false),
            ("ctrl-f", false),
            ("alt-shift-f", false),
            ("cmd-ctrl-shift-f", false),
            ("cmd-shift-g", false),
        ] {
            assert_eq!(
                super::is_shortcut(&gpui_kit::Keystroke::parse(key).unwrap()),
                accepted
            );
        }
    }

    #[test]
    fn vba_project_search_preserves_utf8_offsets_and_module_order() {
        let sources = [
            "Sub Main()\r\n  Call 東京.Run\r\nEnd Sub\r\n",
            "Sub RUN()\nEnd Sub\n",
        ];
        let result = search(sources, "run");
        let [first, second] = result.hits.as_slice() else {
            panic!("expected two VBA search matches");
        };
        assert_eq!(
            (first.module, first.line, &sources[0][first.range.clone()]),
            (0, 2, "Run")
        );
        assert_eq!(
            (
                second.module,
                second.line,
                &sources[1][second.range.clone()]
            ),
            (1, 1, "RUN")
        );
        assert!(!result.truncated);
        assert!(search(sources, "").hits.is_empty());
    }

    #[test]
    fn vba_project_search_caps_results_and_detects_an_extra_match() {
        let text = "Print 42\n".repeat(MAX_HITS);
        assert!(!search([text.as_str()], "42").truncated);
        let source = format!("{text}Print 42");
        let result = search([source.as_str()], "42");
        assert_eq!(result.hits.len(), MAX_HITS);
        assert!(result.truncated);
    }
}
