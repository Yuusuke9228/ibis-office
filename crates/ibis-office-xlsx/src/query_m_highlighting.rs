// SPDX-License-Identifier: AGPL-3.0-only

use crate::code_highlighting::{Ink, Span};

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
    fn advance(&mut self, token: &'a str, ink: Option<Ink>) -> bool {
        if ink == Some(Ink::Comment) || token.chars().all(char::is_whitespace) {
            return false;
        }
        let sql = ink == Some(Ink::String)
            && (self.query_field
                || self.previous == ","
                    && matches!(self.context.last(), Some(Context::NativeQuery(1))));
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

    let contents = token[1..].strip_suffix('"').unwrap_or(&token[1..]);
    let mut normalized = contents.as_bytes().to_vec();
    // Replace the line and tab escapes in place so SQL tokens still address
    // the corresponding bytes in the original M string.
    let mut offset = 0;
    while let Some(open) = contents[offset..].find("#(") {
        let escape = offset + open;
        let content = escape + 2;
        let Some(close) = contents[content..].find(')') else {
            break;
        };
        offset = content + close + 1;
        let whitespace = match &contents[content..offset - 1] {
            "cr" | "lf" | "cr,lf" => b'\n',
            "tab" => b' ',
            _ => continue,
        };
        normalized[escape..offset].fill(b' ');
        normalized[escape] = whitespace;
    }
    let normalized = std::str::from_utf8(&normalized).unwrap_or(contents);
    let mut painted = start;
    for (range, ink) in literal_highlights(normalized) {
        let (low, high) = (start + 1 + range.start, start + 1 + range.end);
        if painted < low {
            spans.push((painted..low, Ink::String));
        }
        spans.push((low..high, ink));
        painted = high;
    }
    spans.push((painted..start + token.len(), Ink::String));
}

/// A permissive lexical pass for the query editor, including incomplete drafts.
pub(crate) fn spans(source: &str) -> Vec<Span> {
    let mut spans = Vec::new();
    #[cfg(not(target_family = "wasm"))]
    let mut sql_literals = SqlLiterals::default();
    let mut offset = 0;
    while let Some(ch) = source[offset..].chars().next() {
        let rest = &source[offset..];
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
        #[cfg(not(target_family = "wasm"))]
        if sql_literals.advance(&rest[..len], ink) {
            paint_sql_literal(&mut spans, offset, &rest[..len]);
            offset += len;
            continue;
        }
        if let Some(ink) = ink {
            spans.push((offset..offset + len, ink));
        }
        offset += len;
    }
    spans
}

#[cfg(test)]
mod tests {
    use super::*;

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
