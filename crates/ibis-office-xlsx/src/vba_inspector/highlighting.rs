// SPDX-License-Identifier: AGPL-3.0-only

use std::{ops::Range, rc::Rc};

use gpui_kit::component::{
    ActiveTheme as _,
    input::{
        EditorState, FoldRange, HighlightStyleResolver, InputEdit, InputHighlighter,
        InputHighlighterFactory,
    },
};
use gpui_kit::{Context, HighlightStyle, SharedString, Window, rgb};
use ibis_vba::{TokenKind, tokenize};
use ropey::Rope;

use super::embedded_sql;

#[derive(Clone, Copy, Debug, PartialEq, Eq)]
enum Ink {
    Keyword,
    Type,
    Number,
    String,
    Comment,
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
            Self::Sql => (0x973671, 0xffa7d4),
        };
        HighlightStyle {
            color: Some(rgb(if dark { night } else { light }).into()),
            ..Default::default()
        }
    }
}

fn word_ink(word: &str) -> Option<Ink> {
    Some(match word.to_ascii_lowercase().as_str() {
        "boolean" | "byte" | "currency" | "date" | "double" | "integer" | "long" | "longlong"
        | "longptr" | "object" | "single" | "string" | "variant" => Ink::Type,
        "and" | "as" | "attribute" | "byref" | "byval" | "call" | "case" | "const" | "declare"
        | "dim" | "do" | "each" | "else" | "elseif" | "empty" | "end" | "enum" | "eqv"
        | "erase" | "error" | "event" | "exit" | "explicit" | "false" | "for" | "friend"
        | "function" | "get" | "global" | "gosub" | "goto" | "if" | "imp" | "implements" | "in"
        | "is" | "let" | "like" | "loop" | "me" | "mod" | "new" | "next" | "not" | "nothing"
        | "null" | "on" | "option" | "optional" | "or" | "paramarray" | "preserve" | "private"
        | "property" | "public" | "raiseevent" | "redim" | "resume" | "return" | "select"
        | "set" | "static" | "step" | "stop" | "sub" | "then" | "to" | "true" | "type"
        | "until" | "wend" | "while" | "with" | "withevents" | "xor" => Ink::Keyword,
        _ => return None,
    })
}

type Span = (Range<usize>, Ink);

fn spans(source: &str) -> Vec<Span> {
    let mut fragments = embedded_sql::fragments(source).into_iter().peekable();
    let mut result = Vec::new();
    let mut base = 0;
    for physical in super::physical_lines(source) {
        let line = physical.trim_end_matches(['\r', '\n']);
        let tokens = tokenize(line).or_else(|error| tokenize(&line[..error.range.start]));
        if let Ok(tokens) = tokens {
            let mut code_end = 0;
            for token in tokens {
                let ink = match token.kind {
                    TokenKind::EndLine | TokenKind::EndFile => continue,
                    TokenKind::Word(word) => word_ink(word),
                    TokenKind::Number(_) | TokenKind::Date(_) => Some(Ink::Number),
                    _ => None,
                };
                code_end = token.range.end;
                if let Some(ink) = ink {
                    result.push((base + token.range.start..base + code_end, ink));
                }
            }
            let tail = line[code_end..].trim_start();
            if tail.starts_with('\'')
                || tail
                    .get(..3)
                    .is_some_and(|word| word.eq_ignore_ascii_case("Rem"))
                    && tail[3..].chars().next().is_none_or(char::is_whitespace)
            {
                result.push((
                    base + line.len() - tail.len()..base + line.len(),
                    Ink::Comment,
                ));
            }
        }
        while let Some(fragment) =
            fragments.next_if(|item| item.contents.start <= base + line.len())
        {
            let mut start = fragment.contents.start - 1;
            let end = fragment.contents.end
                + usize::from(source.as_bytes().get(fragment.contents.end) == Some(&b'"'));
            if fragment.sql {
                let sql = &source[fragment.contents.clone()];
                for (range, _) in
                    embedded_sql::sql_words(sql).filter(|(_, word)| embedded_sql::keyword(word))
                {
                    let low = fragment.contents.start + range.start;
                    let high = fragment.contents.start + range.end;
                    result.push((start..low, Ink::String));
                    result.push((low..high, Ink::Sql));
                    start = high;
                }
            }
            if start < end {
                result.push((start..end, Ink::String));
            }
        }
        base += physical.len();
    }
    result.sort_unstable_by_key(|(range, _)| range.start);
    result
}

#[derive(Default)]
struct VbaHighlighter {
    spans: Vec<Span>,
    dark: bool,
}

pub(super) fn factory() -> InputHighlighterFactory {
    Rc::new(|language| {
        language
            .eq_ignore_ascii_case("vba")
            .then(|| Box::new(VbaHighlighter::default()) as Box<dyn InputHighlighter>)
    })
}

impl InputHighlighter for VbaHighlighter {
    fn language(&self) -> SharedString {
        "vba".into()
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
        self.spans = spans(&text.to_string());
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

#[cfg(test)]
mod tests {
    use super::*;

    #[test]
    fn vba_and_embedded_sql_have_distinct_non_overlapping_highlights() {
        let source = "Dim 問合せ As String\r\n問合せ = \"SELECT 名 FROM 顧客\" ' VBA\n";
        let spans = spans(source);
        assert!(
            spans
                .windows(2)
                .all(|pair| pair[0].0.end <= pair[1].0.start)
        );
        let classified: Vec<_> = spans
            .iter()
            .map(|(range, ink)| (&source[range.clone()], *ink))
            .collect();
        assert!(classified.contains(&("Dim", Ink::Keyword)));
        assert!(classified.contains(&("String", Ink::Type)));
        assert!(classified.contains(&("SELECT", Ink::Sql)));
        assert!(classified.contains(&("' VBA", Ink::Comment)));
    }

    #[test]
    fn highlights_unterminated_strings_during_editing() {
        let source = "sql = \"SELECT 名 FROM";
        let spans = spans(source);
        assert!(
            spans
                .iter()
                .any(|(range, ink)| &source[range.clone()] == "FROM" && *ink == Ink::Sql)
        );
    }
}
