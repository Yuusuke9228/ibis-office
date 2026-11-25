// SPDX-License-Identifier: AGPL-3.0-only

use std::ops::Range;

use gpui_kit::component::input::{InputEvent, InputState, RopeExt as _};
use gpui_kit::component::{h_flex, v_flex};
use gpui_kit::*;

use super::{Module, module_source};
use crate::ext::*;
use crate::shell::{
    chrome::{action_button, text_field},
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
    hits: Vec<Hit>,
    truncated: bool,
}

fn search<'a>(sources: impl IntoIterator<Item = &'a str>, query: &str) -> Results {
    let mut result = Results::default();
    if query.is_empty() {
        return result;
    }
    let needle = query.to_ascii_lowercase();
    for (module, source) in sources.into_iter().enumerate() {
        let mut offset = 0;
        for (line, contents) in source.split_inclusive('\n').enumerate() {
            let folded = contents.to_ascii_lowercase();
            for (start, _) in folded.match_indices(&needle) {
                if result.hits.len() == MAX_HITS {
                    result.truncated = true;
                    return result;
                }
                let end = start + query.len();
                result.hits.push(Hit {
                    module,
                    line: line + 1,
                    range: offset + start..offset + end,
                    matched: contents[start..end].to_owned(),
                    preview: contents[start..].trim_end().chars().take(96).collect(),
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
}

impl Panel {
    fn new(window: &mut Window, cx: &mut Context<SlideEditor>) -> Self {
        let query = cx.new(|cx| InputState::new(window, cx).placeholder(text("_shell.find-what")));
        let subscription =
            cx.subscribe_in(&query, window, |editor, _, event: &InputEvent, _, cx| {
                if matches!(event, InputEvent::PressEnter { .. }) {
                    editor.search_vba_project(cx);
                }
            });
        Self {
            query,
            _subscription: subscription,
            results: None,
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
                    .overflow_y_scroll();
                for (index, hit) in results.hits.iter().enumerate() {
                    let label =
                        format!("{}:{}  {}", modules[hit.module].name, hit.line, hit.preview);
                    list = list.child(
                        action_button(("vba-search-project-result", index))
                            .label(label)
                            .on_click(cx.listener({
                                let hit = hit.clone();
                                move |this, _, window, cx| {
                                    this.jump_to_vba_search_hit(&hit, window, cx);
                                }
                            })),
                    );
                }
                body = body.child(list);
                if results.truncated {
                    body = body.child(text("xlsx.vba-search-project-truncated"));
                }
            }
        }
        body.capture_key_down(cx.listener(|this, event: &KeyDownEvent, window, cx| {
            if event.keystroke.key == "escape" {
                this.toggle_vba_project_search(window, cx);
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
            cx.notify();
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
