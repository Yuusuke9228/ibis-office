// SPDX-License-Identifier: AGPL-3.0-only

use crate::code_highlighting::{Ink, Span};
#[cfg(not(target_family = "wasm"))]
use crate::vba_inspector::embedded_sql::{self, Dialect, SuggestionKind, TableSchema};

fn word(ch: char) -> bool {
    ch.is_alphanumeric() || matches!(ch, '_' | '.' | '#')
}

fn word_ink(token: &str) -> Option<Ink> {
    Some(match token {
        "and" | "as" | "each" | "else" | "error" | "if" | "in" | "is" | "let" | "meta" | "not"
        | "or" | "otherwise" | "section" | "shared" | "then" | "try" | "type" | "#binary"
        | "#date" | "#datetime" | "#datetimezone" | "#duration" | "#sections" | "#shared"
        | "#table" | "#time" => Ink::Keyword,
        "false" | "true" | "null" | "#infinity" | "#nan" => Ink::Number,
        "any" | "anynonnull" | "binary" | "date" | "datetime" | "datetimezone" | "duration"
        | "function" | "list" | "logical" | "none" | "number" | "record" | "table" | "text"
        | "time" | "nullable" => Ink::Type,
        _ => return None,
    })
}

fn quoted_end(source: &str, opening: usize) -> usize {
    let mut offset = opening + 1;
    while let Some(index) = source[offset..].find('"') {
        offset += index + 1;
        if source.as_bytes().get(offset) != Some(&b'"') {
            return offset;
        }
        offset += 1;
    }
    source.len()
}

fn number_end(source: &str) -> usize {
    if let Some(hex) = source
        .strip_prefix("0x")
        .or_else(|| source.strip_prefix("0X"))
    {
        return 2 + hex.bytes().take_while(u8::is_ascii_hexdigit).count();
    }
    let mut end = source.bytes().take_while(u8::is_ascii_digit).count();
    if let Some(rest) = source[end..].strip_prefix('.')
        && !rest.starts_with('.')
    {
        end += 1 + rest.bytes().take_while(u8::is_ascii_digit).count();
    }
    if let Some(exponent) = source[end..].strip_prefix(['e', 'E']) {
        let digits = exponent.strip_prefix(['+', '-']).unwrap_or(exponent);
        let count = digits.bytes().take_while(u8::is_ascii_digit).count();
        if count != 0 {
            end += 1 + exponent.len() - digits.len() + count;
        }
    }
    end
}

#[cfg(not(target_family = "wasm"))]
#[derive(Clone, Copy)]
enum Context {
    NativeQuery(u8),
    SqlDatabase,
    Record,
    Other,
}

#[cfg(not(target_family = "wasm"))]
#[derive(Default)]
struct SqlLiterals<'a> {
    context: Vec<Context>,
    previous: &'a str,
    query_field: bool,
}

#[cfg(not(target_family = "wasm"))]
impl<'a> SqlLiterals<'a> {
    fn advance(&mut self, token: &'a str, ink: Option<Ink>) -> Option<Dialect> {
        if ink == Some(Ink::Comment) || token.chars().all(char::is_whitespace) {
            return None;
        }
        let sql = if ink != Some(Ink::String) {
            None
        } else if self.query_field {
            Some(Dialect::SqlServer)
        } else if self.previous == ","
            && matches!(self.context.last(), Some(Context::NativeQuery(1)))
        {
            Some(Dialect::Generic)
        } else {
            None
        };
        self.query_field = token == "="
            && matches!(self.previous, "Query" | "#\"Query\"")
            && matches!(self.context.last(), Some(Context::Record))
            && self
                .context
                .iter()
                .rev()
                .nth(1)
                .is_some_and(|scope| matches!(scope, Context::SqlDatabase));
        match token {
            "(" => self.context.push(match self.previous {
                "Value.NativeQuery" => Context::NativeQuery(0),
                "Sql.Database" => Context::SqlDatabase,
                _ => Context::Other,
            }),
            "[" => self.context.push(Context::Record),
            "{" => self.context.push(Context::Other),
            ")" | "]" | "}" => {
                self.context.pop();
            }
            "," => {
                if let Some(Context::NativeQuery(index)) = self.context.last_mut() {
                    *index = index.saturating_add(1);
                }
            }
            _ => {}
        }
        self.previous = token;
        sql
    }
}

#[cfg(not(target_family = "wasm"))]
fn paint_sql_literal(spans: &mut Vec<Span>, start: usize, token: &str) {
    use crate::vba_inspector::embedded_sql::literal_highlights;

    let Some((sql, mapping)) = decode_sql_literal(m_literal_contents(token)) else {
        spans.push((start..start + token.len(), Ink::String));
        return;
    };
    let mut painted = start;
    for (range, ink) in literal_highlights(&sql) {
        let (Some(low), Some(high)) = (
            sql_source_offset(&mapping, range.start),
            sql_source_offset(&mapping, range.end),
        ) else {
            continue;
        };
        let (low, high) = (start + 1 + low, start + 1 + high);
        if painted < low {
            spans.push((painted..low, Ink::String));
        }
        spans.push((low..high, ink));
        painted = high;
    }
    spans.push((painted..start + token.len(), Ink::String));
}

#[cfg(not(target_family = "wasm"))]
fn m_literal_contents(token: &str) -> &str {
    let inner = &token[1..];
    let quotes = inner.bytes().rev().take_while(|&byte| byte == b'"').count();
    &inner[..inner.len() - quotes % 2]
}

#[cfg(not(target_family = "wasm"))]
fn sql_source_offset(mapping: &[(usize, usize)], position: usize) -> Option<usize> {
    let index = mapping
        .binary_search_by_key(&position, |&(_, cooked)| cooked)
        .ok()?;
    Some(mapping[index].0)
}

/// A permissive lexical pass for the query editor, including incomplete drafts.
pub(crate) fn spans(source: &str) -> Vec<Span> {
    let mut spans = Vec::new();
    #[cfg(not(target_family = "wasm"))]
    let mut sql_literals = SqlLiterals::default();
    for (range, ink) in lexemes(source) {
        #[cfg(not(target_family = "wasm"))]
        if let token = &source[range.clone()]
            && sql_literals.advance(token, ink).is_some()
        {
            paint_sql_literal(&mut spans, range.start, token);
            continue;
        }
        if let Some(ink) = ink {
            spans.push((range, ink));
        }
    }
    spans
}

#[cfg(not(target_family = "wasm"))]
fn parse_character_escape(escape: &str) -> Option<String> {
    let mut cooked = String::new();
    for code in escape.split(',') {
        cooked.push(match code {
            "cr" => '\r',
            "lf" => '\n',
            "tab" => '\t',
            "#" => '#',
            code if matches!(code.len(), 4 | 8) => {
                char::from_u32(u32::from_str_radix(code, 16).ok()?)?
            }
            _ => return None,
        });
    }
    Some(cooked)
}

#[cfg(not(target_family = "wasm"))]
fn decode_sql_literal(contents: &str) -> Option<(String, Vec<(usize, usize)>)> {
    let mut mapping = vec![(0, 0)];
    let mut sql = String::new();
    let mut raw = 0;
    while raw < contents.len() {
        let remaining = &contents[raw..];
        if remaining.starts_with("\"\"") {
            // The shared SQL tokenizer receives double quotes as escaped VBA text.
            sql.push_str("\"\"");
            raw += 2;
        } else if let Some(escape) = remaining.strip_prefix("#(") {
            let (codes, _) = escape.split_once(')')?;
            sql.push_str(&parse_character_escape(codes)?.replace('"', "\"\""));
            raw += codes.len() + 3;
        } else {
            let ch = remaining.chars().next()?;
            sql.push(ch);
            raw += ch.len_utf8();
        }
        mapping.push((raw, sql.len()));
    }
    Some((sql, mapping))
}

#[cfg(not(target_family = "wasm"))]
fn m_sql_edits(
    source: &str,
    offset: usize,
    schema: &TableSchema,
) -> Option<(std::ops::Range<usize>, embedded_sql::Candidates)> {
    let mut sql_literals = SqlLiterals::default();
    for (range, ink) in lexemes(source).take_while(|(range, _)| range.start <= offset) {
        let token = &source[range.clone()];
        let Some(dialect) = sql_literals.advance(token, ink) else {
            continue;
        };
        let contents_start = range.start + 1;
        let contents = m_literal_contents(token);
        let contents_end = contents_start + contents.len();
        if !(contents_start..=contents_end).contains(&offset) {
            continue;
        }
        let (sql, mapping) = decode_sql_literal(contents)?;
        let original = offset - contents_start;
        let caret = mapping[mapping
            .binary_search_by_key(&original, |&(raw, _)| raw)
            .ok()?]
        .1;
        let (edit, items) =
            embedded_sql::raw_completion_edits(&sql, caret, 0..sql.len(), true, dialect, schema)?;
        let items = items
            .into_iter()
            .map(|(item, kind)| {
                let item = if item.starts_with("\"\"") {
                    item.replace("\"\"", "\"")
                } else {
                    item
                };
                (item, kind)
            })
            .collect();
        let offset_to_source =
            |position: usize| Some(contents_start + sql_source_offset(&mapping, position)?);
        return Some((
            offset_to_source(edit.start)?..offset_to_source(edit.end)?,
            items,
        ));
    }
    None
}

#[cfg(not(target_family = "wasm"))]
pub(crate) struct SqlCompletions(pub(crate) std::sync::Arc<TableSchema>);

#[cfg(not(target_family = "wasm"))]
impl gpui_kit::component::input::CompletionProvider for SqlCompletions {
    fn completions(
        &self,
        rope: &gpui_kit::component::input::Rope,
        offset: usize,
        _: lsp_types::CompletionContext,
        _: &mut gpui_kit::Window,
        cx: &mut gpui_kit::App,
    ) -> gpui_kit::Task<anyhow::Result<lsp_types::CompletionResponse>> {
        use gpui_kit::{AppContext as _, component::input::RopeExt as _};
        use lsp_types::{
            CompletionItem, CompletionItemKind, CompletionResponse, CompletionTextEdit, TextEdit,
        };

        let rope = rope.clone();
        let schema = self.0.clone();
        cx.background_spawn(async move {
            let Some((range, items)) = m_sql_edits(&rope.to_string(), offset, &schema) else {
                return Ok(CompletionResponse::Array(Vec::new()));
            };
            let range = lsp_types::Range::new(
                rope.offset_to_position(range.start),
                rope.offset_to_position(range.end),
            );
            let items = items
                .into_iter()
                .take(80)
                .map(|(label, kind)| {
                    let replacement = label.replace("#(", "#(#)(").replace('"', "\"\"");
                    let kind = match kind {
                        SuggestionKind::Keyword => CompletionItemKind::KEYWORD,
                        SuggestionKind::Function => CompletionItemKind::FUNCTION,
                        SuggestionKind::Query => CompletionItemKind::REFERENCE,
                        SuggestionKind::Column => CompletionItemKind::FIELD,
                        SuggestionKind::Variable => CompletionItemKind::VARIABLE,
                    };
                    CompletionItem {
                        label,
                        kind: Some(kind),
                        detail: Some("SQL".into()),
                        text_edit: Some(CompletionTextEdit::Edit(TextEdit {
                            range,
                            new_text: replacement,
                        })),
                        ..CompletionItem::default()
                    }
                })
                .collect();
            Ok(CompletionResponse::Array(items))
        })
    }

    fn is_completion_trigger(&self, _: usize, text: &str, _: &mut gpui_kit::App) -> bool {
        let mut chars = text.chars();
        chars
            .next()
            .is_some_and(|ch| ch.is_alphanumeric() || matches!(ch, '.' | '_' | '@'))
            && chars.next().is_none()
    }
}

fn lexemes(source: &str) -> impl Iterator<Item = (std::ops::Range<usize>, Option<Ink>)> + '_ {
    let mut offset = 0;
    std::iter::from_fn(move || {
        let rest = &source[offset..];
        let ch = rest.chars().next()?;
        let (len, ink) = if rest.starts_with("//") {
            (
                rest.find(['\r', '\n', '\u{85}', '\u{2028}', '\u{2029}'])
                    .unwrap_or(rest.len()),
                Some(Ink::Comment),
            )
        } else if let Some(comment) = rest.strip_prefix("/*") {
            (
                comment.find("*/").map_or(rest.len(), |end| end + 4),
                Some(Ink::Comment),
            )
        } else if rest.starts_with("#\"") {
            (quoted_end(rest, 1), Some(Ink::Type))
        } else if ch == '"' {
            (quoted_end(rest, 0), Some(Ink::String))
        } else if rest.starts_with("..") {
            (2, None)
        } else if ch.is_ascii_digit()
            || ch == '.' && rest.as_bytes().get(1).is_some_and(u8::is_ascii_digit)
        {
            (number_end(rest), Some(Ink::Number))
        } else if ch.is_alphabetic() || matches!(ch, '_' | '#') {
            let end = rest.find(|ch| !word(ch)).unwrap_or(rest.len());
            (end, word_ink(&rest[..end]))
        } else {
            (ch.len_utf8(), None)
        };
        let start = offset;
        offset += len;
        Some((start..offset, ink))
    })
}

#[cfg(test)]
mod tests {
    use super::*;

    #[cfg(not(target_family = "wasm"))]
    #[test]
    fn completes_sql_inside_m_literals_without_replacing_their_escapes() {
        let schema = [(
            "sales".into(),
            (
                "Sales".into(),
                vec!["売上".into(), "Region".into(), "A\"Total".into()],
            ),
        )]
        .into();
        let source = r#"let q = Sql.Database("server", "book", [Query="SELECT s.[売]#(cr,lf)FROM Sales AS s"]) in q"#;
        let start = source.find("[売]").unwrap();
        let caret = start + "[売".len();
        let (range, items) = m_sql_edits(source, caret, &schema).unwrap();
        assert_eq!(&source[range], "[売]");
        assert!(
            items.contains(&("[売上]".into(), SuggestionKind::Column)),
            "{items:?}"
        );
        let escaped = source.find("#(cr,lf)").unwrap();
        assert!(m_sql_edits(source, escaped + 3, &schema).is_none());
        assert!(m_sql_edits(source, source.find("server").unwrap() + 1, &schema).is_none());

        let source = r#"Value.NativeQuery(Source, "SELECT s.""Re"" FROM Sales s")"#;
        let start = source.find("\"\"Re\"\"").unwrap();
        let (range, items) = m_sql_edits(source, start + "\"\"Re".len(), &schema).unwrap();
        assert_eq!(&source[range], "\"\"Re\"\"");
        assert!(
            items.contains(&("\"Region\"".into(), SuggestionKind::Column)),
            "{items:?}"
        );

        let source = r#"Value.NativeQuery(Source, "SELECT s.""A""""To"" FROM Sales s")"#;
        let token = r#"""A""""To"""#;
        let start = source.find(token).unwrap();
        let (range, items) = m_sql_edits(source, start + token.len() - 2, &schema).unwrap();
        assert_eq!(&source[range], token);
        assert!(
            items.contains(&(r#""A""Total""#.into(), SuggestionKind::Column)),
            "{items:?}"
        );
    }

    #[test]
    fn distinguishes_m_code_from_strings_identifiers_and_comments() {
        let source = "let #\"顧客 let\" = #table(type table [A = text], {{\"//文字\"\"列\"}}) /* if */\r\nin // otherwise";
        let styles: Vec<_> = spans(source)
            .into_iter()
            .map(|(range, ink)| (&source[range], ink))
            .collect();
        assert!(styles.contains(&("let", Ink::Keyword)));
        assert!(styles.contains(&("#\"顧客 let\"", Ink::Type)));
        assert!(styles.contains(&("#table", Ink::Keyword)));
        assert!(styles.contains(&("\"//文字\"\"列\"", Ink::String)));
        assert!(styles.contains(&("/* if */", Ink::Comment)));
        assert!(styles.contains(&("in", Ink::Keyword)));
        assert!(styles.contains(&("// otherwise", Ink::Comment)));
    }

    #[test]
    fn highlights_numbers_without_consuming_ranges_and_handles_incomplete_text() {
        let source = "{1..10, 0xF, .5, 2.5e-3, \"下書き";
        let styles: Vec<_> = spans(source)
            .into_iter()
            .map(|(range, ink)| (&source[range], ink))
            .collect();
        assert_eq!(
            styles,
            [
                ("1", Ink::Number),
                ("10", Ink::Number),
                ("0xF", Ink::Number),
                (".5", Ink::Number),
                ("2.5e-3", Ink::Number),
                ("\"下書き", Ink::String),
            ]
        );
    }

    #[cfg(not(target_family = "wasm"))]
    #[test]
    fn highlights_sql_only_in_builtin_query_arguments() {
        let source = r#"let
    Db = Sql.Database("SELECT", "Sales", [Query = "SELECT [顧客] FROM Orders"]),
    Native = Value.NativeQuery(Get(Db, {1, 2}), /* argument */ "SELECT ""ORDER"" FROM Events #(lf)-- FROM #(cr,lf)WHERE kind = 'SELECT'", [Text = "SELECT"]),
    Plain = [Query = "SELECT city FROM places"]
in Native"#;
        let styled = spans(source);
        assert!(
            styled
                .windows(2)
                .all(|pair| pair[0].0.end <= pair[1].0.start)
        );
        let sql: Vec<_> = styled
            .iter()
            .filter(|(_, ink)| *ink == Ink::Sql)
            .map(|(range, _)| &source[range.clone()])
            .collect();
        assert_eq!(sql, ["SELECT", "FROM", "SELECT", "FROM", "WHERE"]);
        assert!(
            styled
                .iter()
                .any(|(range, ink)| *ink == Ink::Comment && &source[range.clone()] == "-- FROM ")
        );
        assert!(styled.iter().any(|(range, ink)| *ink == Ink::String
            && &source[range.clone()] == "\"SELECT city FROM places\""));
    }
}
