// SPDX-License-Identifier: AGPL-3.0-only

use std::{ops::Range, rc::Rc};

use gpui_kit::component::{
    ActiveTheme as _,
    input::{
        EditorState, FoldRange, HighlightStyleResolver, InputEdit, InputHighlighter,
        InputHighlighterFactory, Rope,
    },
};
use gpui_kit::{Context, HighlightStyle, SharedString, Window, rgb};

#[derive(Clone, Copy, Debug, PartialEq, Eq)]
pub(crate) enum Ink {
    Keyword,
    Type,
    Number,
    String,
    Comment,
    #[cfg(not(target_family = "wasm"))]
    Sql,
}

impl Ink {
    fn style(self, dark: bool) -> HighlightStyle {
        let (light, night) = match self {
            Self::Keyword => (0x5541a0, 0xbeb0ff),
            Self::Type => (0x075e75, 0x86dcee),
            Self::Number => (0x984809, 0xffc177),
            Self::String => (0x306749, 0x9bd0a7),
            Self::Comment => (0x636872, 0x9da5b3),
            #[cfg(not(target_family = "wasm"))]
            Self::Sql => (0x973671, 0xffa7d4),
        };
        HighlightStyle {
            color: Some(rgb(if dark { night } else { light }).into()),
            ..Default::default()
        }
    }
}

pub(crate) type Span = (Range<usize>, Ink);

struct CodeHighlighter {
    language: &'static str,
    lex: fn(&str) -> Vec<Span>,
    spans: Vec<Span>,
    dark: bool,
}

pub(crate) fn factory(
    language: &'static str,
    lex: fn(&str) -> Vec<Span>,
) -> InputHighlighterFactory {
    Rc::new(move |requested| {
        requested.eq_ignore_ascii_case(language).then(|| {
            Box::new(CodeHighlighter {
                language,
                lex,
                spans: Vec::new(),
                dark: false,
            }) as Box<dyn InputHighlighter>
        })
    })
}

impl InputHighlighter for CodeHighlighter {
    fn language(&self) -> SharedString {
        self.language.into()
    }

    fn update(
        &mut self,
        _: Option<InputEdit>,
        text: &Rope,
        _: bool,
        _: &mut Window,
        cx: &mut Context<EditorState>,
    ) {
        self.dark = cx.theme().mode.is_dark();
        self.spans = (self.lex)(&text.to_string());
    }

    fn styles(
        &self,
        range: &Range<usize>,
        _: &dyn HighlightStyleResolver,
    ) -> Vec<(Range<usize>, HighlightStyle)> {
        let mut styles = Vec::new();
        let mut position = range.start;
        let first = self.spans.partition_point(|(span, _)| span.end <= position);
        for (span, ink) in &self.spans[first..] {
            if span.start >= range.end {
                break;
            }
            let end = span.end.min(range.end);
            if end <= position {
                continue;
            }
            let start = span.start.max(position);
            if position < start {
                styles.push((position..start, HighlightStyle::default()));
            }
            styles.push((start..end, ink.style(self.dark)));
            position = end;
        }
        if position < range.end {
            styles.push((position..range.end, HighlightStyle::default()));
        }
        styles
    }

    fn fold_ranges(&self, _: &Rope) -> Vec<FoldRange> {
        Vec::new()
    }
}
