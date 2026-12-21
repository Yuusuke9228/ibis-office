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

#[derive(Clone, Copy, PartialEq, Eq)]
pub(crate) enum SearchKind {
    Text,
    Procedures,
    Identifier,
}

pub(super) fn navigation_key(key: &Keystroke) -> Option<SearchKind> {
    let m = key.modifiers;
    if m.alt || !m.shift {
        return None;
    }
    if key.key.eq_ignore_ascii_case("o") && (m.platform ^ m.control) {
        Some(SearchKind::Procedures)
    } else if key.key.eq_ignore_ascii_case("f12") && !m.platform && !m.control {
        Some(SearchKind::Identifier)
    } else {
        None
    }
}

// Tokenize individual lines so an incomplete string elsewhere does not hide matches.
fn words(line: &str) -> impl Iterator<Item = Range<usize>> + '_ {
    ibis_vba::tokenize(line)
        .unwrap_or_default()
        .into_iter()
        .filter_map(|token| {
            matches!(token.kind, ibis_vba::TokenKind::Word(_))
                .then_some(token.range.start..token.range.end)
        })
}

fn identifier_at(source: &str, cursor: usize) -> Option<&str> {
    let mut offset = 0;
    for line in super::physical_lines(source) {
        if cursor <= offset + line.len() {
            let at = cursor - offset;
            return words(line)
                .find(|r| r.start <= at && at <= r.end)
                .map(|r| &line[r]);
        }
        offset += line.len();
    }
    None
}

fn navigate<'a>(
    sources: impl IntoIterator<Item = &'a str>,
    query: &str,
    kind: SearchKind,
) -> Results {
    if kind == SearchKind::Text {
        return search(sources, query);
    }
    let needle = query.trim().to_lowercase();
    let mut result = Results {
        query: query.into(),
        ..Default::default()
    };
    for (module, source) in sources.into_iter().enumerate() {
        let outlines = if kind == SearchKind::Procedures {
            super::completion::procedure_outline(source)
        } else {
            Vec::new()
        };
        let mut next = outlines.iter().peekable();
        let mut offset = 0;
        for (index, line) in super::physical_lines(source).enumerate() {
            let mut add = |range: Range<usize>| {
                if result.hits.len() == MAX_HITS {
                    result.truncated = true;
                    return;
                }
                // Enter jumps to the first match without requiring an arrow key.
                result.selected.get_or_insert(0);
                result.hits.push(Hit {
                    module,
                    line: index + 1,
                    matched: source[range.clone()].into(),
                    range,
                    preview: line.trim().chars().take(96).collect(),
                });
            };
            if kind == SearchKind::Procedures {
                while let Some((name, start)) =
                    next.next_if(|(_, start)| *start < offset + line.len())
                {
                    let end = start + name.len();
                    if name.to_lowercase().contains(&needle) && source.get(*start..end).is_some() {
                        add(*start..end);
                    }
                }
            } else if !needle.is_empty() {
                for r in words(line) {
                    if line[r.clone()].to_lowercase() == needle {
                        add(offset + r.start..offset + r.end);
                    }
                }
            }
            if result.truncated {
                return result;
            }
            offset += line.len();
        }
    }
    result
}

pub(super) struct Panel {
    kind: SearchKind,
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
                InputEvent::Change => {
                    if editor
                        .wb()
                        .panels
                        .vba_inspector
                        .as_ref()
                        .and_then(|p| p.project_search.as_ref())
                        .is_some_and(|p| p.kind == SearchKind::Procedures)
                    {
                        editor.search_vba_project(cx);
                    }
                    cx.notify();
                }
                _ => {}
            },
        );
        Self {
            query,
            kind: SearchKind::Text,
            _subscription: subscription,
            results: None,
            scroll: ScrollHandle::new(),
        }
    }

    pub(super) fn render(&self, modules: &[Module], cx: &mut Context<SlideEditor>) -> AnyElement {
        let mut body = v_flex()
            .gap_2()
            .child(
                h_flex()
                    .gap_2()
                    .child(
                        action_button("vba-text-search")
                            .label(text("xlsx.vba-search-project"))
                            .on_click(cx.listener(|this, _, window, cx| {
                                this.focus_vba_project_search(window, cx)
                            })),
                    )
                    .child(
                        action_button("vba-symbol-search")
                            .label(text("xlsx.vba-project-symbols"))
                            .on_click(cx.listener(|this, _, window, cx| {
                                this.navigate_vba_project(SearchKind::Procedures, window, cx)
                            })),
                    )
                    .child(
                        action_button("vba-word-search")
                            .label(text("xlsx.vba-project-word"))
                            .on_click(cx.listener(|this, _, window, cx| {
                                this.navigate_vba_project(SearchKind::Identifier, window, cx)
                            })),
                    ),
            )
            .child(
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
        self.navigate_vba_project(SearchKind::Text, window, cx);
    }

    pub(crate) fn navigate_vba_project(
        &mut self,
        kind: SearchKind,
        window: &mut Window,
        cx: &mut Context<Self>,
    ) {
        let Some(panel) = self.wb_mut().panels.vba_inspector.as_mut() else {
            return;
        };
        let search = panel
            .project_search
            .get_or_insert_with(|| Panel::new(window, cx));
        let value = if kind == SearchKind::Identifier {
            let code = panel.code.read(cx);
            let offset = code.text().position_to_offset(&code.cursor_position());
            identifier_at(&code.value(), offset)
                .unwrap_or_default()
                .to_owned()
        } else if kind == SearchKind::Text {
            search.query.read(cx).value().to_string()
        } else {
            String::new()
        };
        search.kind = kind;
        search
            .query
            .update(cx, |field, cx| field.set_value(value, window, cx));
        search.query.read(cx).focus_handle(cx).focus(window, cx);
        self.search_vba_project(cx);
        cx.notify();
    }

    fn search_vba_project(&mut self, cx: &mut Context<Self>) {
        let Some(panel) = self.wb_mut().panels.vba_inspector.as_mut() else {
            return;
        };
        panel.store_draft(cx);
        if let Some(search_panel) = &mut panel.project_search {
            let query = search_panel.query.read(cx).value();
            search_panel.results = Some(navigate(
                panel.modules.iter().map(module_source),
                &query,
                search_panel.kind,
            ));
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
        let origin = (panel.selected, panel.code.read(cx).cursor_position());
        if hit.module != panel.selected && !panel.select_module(hit.module, window, cx) {
            return;
        }
        let position = panel
            .code
            .read(cx)
            .text()
            .offset_to_position(hit.range.start);
        if origin != (hit.module, position) {
            panel.source_history.record(origin.0, origin.1);
        }
        panel.code.update(cx, |editor, cx| {
            editor.set_cursor_position(position, window, cx);
            editor.focus(window, cx);
        });
        cx.notify();
    }
}

#[cfg(test)]
mod tests {
    use super::{MAX_HITS, SearchKind, identifier_at, navigate, search};

    #[test]
    fn vba_project_jump_returns_to_unsaved_code_without_enabling_macros() {
        use super::super::{VbaInspectorExtPrivate as _, writer};
        use super::{VbaProjectSearchExtCrate as _, VbaProjectSearchExtPrivate as _};
        use crate::ext::*;
        use crate::shell::{
            app_hooks,
            editor::SlideEditor,
            format::{Driver, FormatDriver},
        };
        use gpui_kit::{AppContext as _, HeadlessAppContext, NoopTextSystem, px, size};
        use ibis_formats::{Kind, blank_file, open};

        static WORKBOOK: Driver<crate::Workbook> = Driver::new();
        static DRIVERS: [(Kind, &dyn FormatDriver); 1] = [(Kind::Workbook, &WORKBOOK)];
        app_hooks::register(app_hooks::AppHooks {
            app_init: gpui_kit::component::init,
            drivers: &DRIVERS,
        });
        let blank = open(blank_file(Kind::Workbook).unwrap()).unwrap();
        let bytes = blank
            .source
            .save_with_new_workbook_vba_project(&blank.presentation, |book, sheets| {
                writer::create_workbook_project("Sub BuildReport()\r\nEnd Sub", book, sheets)
                    .map_err(ibis_formats::Error::new)
            })
            .unwrap();
        let opened = open(bytes).unwrap();
        let mut app = HeadlessAppContext::new(std::sync::Arc::new(NoopTextSystem));
        app.update(gpui_kit::component::init);
        let home = app
            .open_window(size(px(900.), px(600.)), |window, cx| {
                cx.new(|cx| {
                    let mut editor = SlideEditor::new(opened.presentation, window, cx);
                    editor.source = Some(opened.source.into());
                    editor
                })
            })
            .unwrap();
        app.update(|cx| {
            home.update(cx, |editor, window, cx| {
                editor.open_vba_inspector(window, cx);
                let panel = editor.wb_mut().panels.vba_inspector.as_mut().unwrap();
                let target = panel
                    .modules
                    .iter()
                    .position(|m| m.source.contains("BuildReport"))
                    .unwrap();
                let start = (target + 1) % panel.modules.len();
                assert_ne!(target, start);
                assert!(panel.select_module(start, window, cx));
                let draft = "' 未保存の編集";
                panel
                    .code
                    .update(cx, |code, cx| code.set_value(draft, window, cx));
                editor.navigate_vba_project(SearchKind::Procedures, window, cx);
                editor.submit_vba_project_search(window, cx);
                assert_eq!(
                    editor.wb().panels.vba_inspector.as_ref().unwrap().selected,
                    target
                );
                editor.return_to_inspected_definition_origin(window, cx);
                let panel = editor.wb().panels.vba_inspector.as_ref().unwrap();
                assert_eq!(panel.selected, start);
                assert_eq!(panel.code.read(cx).value().as_str(), draft);
                assert!(editor.wb().panels.vba_events.is_none());
            })
            .unwrap()
        });
    }

    #[test]
    fn vba_symbol_navigation_across_drafts() {
        let a = "Private Sub BuildReport()\r\nEnd Sub";
        let b = "' Function FakeReport()\nFunction 売上Report()\nEnd Function";
        let hits = navigate([a, b], "report", SearchKind::Procedures).hits;
        assert_eq!(hits.len(), 2);
        assert_eq!(&a[hits[0].range.clone()], "BuildReport");
        assert_eq!(&b[hits[1].range.clone()], "売上Report");
        assert_eq!((hits[1].module, hits[1].line), (1, 2));
    }

    #[test]
    fn vba_identifier_search_ignores_literals_comments_and_prefixes() {
        let a = "Sub Target()\r\nRem Target\rEnd Sub";
        let b = "Call Target2 ' Target\nDebug.Print \"Target\"\nCall TARGET";
        let hits = navigate([a, b], "target", SearchKind::Identifier).hits;
        assert_eq!(hits.len(), 2);
        assert_eq!(hits[1].matched, "TARGET");
        assert_eq!(identifier_at(b, b.len()), Some("TARGET"));
        assert_eq!(identifier_at(b, b.find(" Target\n").unwrap() + 2), None);
    }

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
    fn vba_navigation_keeps_definition_and_file_shortcuts_distinct() {
        for (key, expected) in [
            ("cmd-shift-o", Some(SearchKind::Procedures)),
            ("ctrl-shift-o", Some(SearchKind::Procedures)),
            ("shift-f12", Some(SearchKind::Identifier)),
            ("f12", None),
            ("cmd-o", None),
            ("ctrl-shift-f12", None),
            ("alt-shift-o", None),
        ] {
            let stroke = gpui_kit::Keystroke::parse(key).unwrap();
            assert!(super::navigation_key(&stroke) == expected, "{key}");
        }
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
