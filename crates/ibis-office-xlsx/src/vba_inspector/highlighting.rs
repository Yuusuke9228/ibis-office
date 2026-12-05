// SPDX-License-Identifier: AGPL-3.0-only

use ibis_vba::{TokenKind, tokenize};

use crate::code_highlighting::{Ink, Span};

use super::embedded_sql;

fn word_ink(word: &str) -> Option<Ink> {
    Some(match word.to_ascii_lowercase().as_str() {
        "boolean" | "byte" | "currency" | "date" | "double" | "integer" | "long" | "longlong"
        | "longptr" | "object" | "single" | "string" | "variant" => Ink::Type,
        "alias" | "and" | "any" | "as" | "attribute" | "byref" | "byval" | "call" | "case" | "const" | "declare"
        | "defbool" | "defbyte" | "defcur" | "defdate" | "defdbl" | "defint" | "deflng"
        | "deflnglng" | "deflngptr" | "defobj" | "defsng" | "defstr" | "defvar" | "dim" | "do"
        | "each" | "else" | "elseif" | "empty" | "end" | "enum" | "eqv" | "erase" | "error"
        | "event" | "exit" | "explicit" | "false" | "for" | "friend" | "function" | "get"
        | "global" | "gosub" | "goto" | "if" | "imp" | "implements" | "in" | "is" | "let"
        | "lib" | "like" | "loop" | "lset" | "me" | "mod" | "new" | "next" | "not" | "nothing" | "null"
        | "on" | "option" | "optional" | "or" | "paramarray" | "preserve" | "private"
        | "property" | "ptrsafe" | "public" | "raiseevent" | "redim" | "resume" | "return" | "rset"
        | "select" | "set" | "static" | "step" | "stop" | "sub" | "then" | "to" | "true"
        | "type" | "until" | "wend" | "while" | "with" | "withevents" | "xor" => Ink::Keyword,
        _ => return None,
    })
}

pub(super) fn spans(source: &str) -> Vec<Span> {
    let fragments = embedded_sql::fragments(source);
    let mut sql_spans = embedded_sql::highlight_spans(source, &fragments)
        .into_iter()
        .peekable();
    let mut fragments = fragments.into_iter().peekable();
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
            while let Some((range, ink)) =
                sql_spans.next_if(|(range, _)| range.start < fragment.contents.end)
            {
                if start < range.start {
                    result.push((start..range.start, Ink::String));
                }
                start = range.end;
                result.push((range, ink));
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
    fn colors_concatenated_sql_with_the_same_literal_boundaries_as_completion() {
        let source =
            "q = \"SELECT 'FROM\" & \" WHERE' -- JOIN\" & vbLf & _\r\n    \"FROM orders WH\"";
        let spans = spans(source);
        let classified: Vec<_> = spans
            .iter()
            .map(|(range, ink)| (&source[range.clone()], *ink))
            .collect();
        assert_eq!(
            classified
                .iter()
                .filter(|(_, ink)| *ink == Ink::Sql)
                .map(|(text, _)| *text)
                .collect::<Vec<_>>(),
            ["SELECT", "FROM"]
        );
        assert!(classified.contains(&("-- JOIN", Ink::Comment)));
        assert!(
            spans
                .windows(2)
                .all(|pair| pair[0].0.end <= pair[1].0.start)
        );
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
