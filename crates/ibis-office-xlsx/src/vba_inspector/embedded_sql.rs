// SPDX-License-Identifier: AGPL-3.0-only

use std::ops::Range;

const STATEMENTS: &[&str] = &[
    "SELECT", "WITH", "INSERT", "UPDATE", "DELETE", "MERGE", "CREATE", "ALTER", "DROP", "EXEC",
    "EXECUTE", "TRUNCATE",
];
const CLAUSES: &[&str] = &[
    "ALL",
    "AND",
    "AS",
    "ASC",
    "BETWEEN",
    "BY",
    "CASE",
    "CROSS JOIN",
    "DESC",
    "DISTINCT",
    "ELSE",
    "END",
    "EXCEPT",
    "EXISTS",
    "FETCH",
    "FROM",
    "GROUP BY",
    "HAVING",
    "IN",
    "INNER JOIN",
    "INTERSECT",
    "INTO",
    "IS NULL",
    "IS NOT NULL",
    "JOIN",
    "LEFT JOIN",
    "LIKE",
    "LIMIT",
    "NOT",
    "NULL",
    "OFFSET",
    "ON",
    "OR",
    "ORDER BY",
    "OUTER JOIN",
    "RIGHT JOIN",
    "SET",
    "THEN",
    "TOP",
    "UNION",
    "UNION ALL",
    "VALUES",
    "WHEN",
    "WHERE",
];
const FUNCTIONS: &[&str] = &[
    "ABS",
    "AVG",
    "CAST",
    "COALESCE",
    "CONCAT",
    "COUNT",
    "LENGTH",
    "LOWER",
    "MAX",
    "MIN",
    "NULLIF",
    "ROUND",
    "SUBSTRING",
    "SUM",
    "TRIM",
    "UPPER",
];

fn word_char(ch: char) -> bool {
    ch.is_alphanumeric() || ch == '_'
}

pub(super) fn sql_words(source: &str) -> impl Iterator<Item = (Range<usize>, &str)> {
    let mut offset = 0;
    std::iter::from_fn(move || {
        offset += source[offset..].find(word_char)?;
        let start = offset;
        offset = source[start..]
            .find(|ch| !word_char(ch))
            .map_or(source.len(), |end| start + end);
        Some((start..offset, &source[start..offset]))
    })
}

fn matches_any(word: &str, words: &[&str]) -> bool {
    words.iter().any(|item| item.eq_ignore_ascii_case(word))
}

pub(super) fn keyword(word: &str) -> bool {
    matches_any(word, STATEMENTS)
        || CLAUSES
            .iter()
            .flat_map(|clause| clause.split_ascii_whitespace())
            .any(|part| part.eq_ignore_ascii_case(word))
        || matches_any(word, FUNCTIONS)
}

pub(super) struct Fragment {
    pub(super) contents: Range<usize>,
    pub(super) sql: bool,
    closed: bool,
}

pub(super) fn fragments(source: &str) -> Vec<Fragment> {
    let mut result = Vec::new();
    let mut carried_sql = false;
    let mut line_start = 0;
    for line in super::physical_lines(source) {
        let mut bytes = line.as_bytes().iter().enumerate().peekable();
        let mut sql = carried_sql;
        let mut code_end = line.len();
        while let Some((index, byte)) = bytes.next() {
            match byte {
                b'\'' => {
                    code_end = index;
                    break;
                }
                b'"' => {
                    let start = index + 1;
                    let mut end = line.trim_end_matches(['\r', '\n']).len();
                    let mut closed = false;
                    while let Some((index, byte)) = bytes.next() {
                        if *byte == b'"' {
                            if bytes.next_if(|(_, next)| **next == b'"').is_some() {
                                continue;
                            }
                            end = index;
                            closed = true;
                            break;
                        }
                    }
                    let content = line[start..end].trim_start();
                    let first = content
                        .split(|ch| !word_char(ch))
                        .next()
                        .unwrap_or_default();
                    sql |= matches_any(first, STATEMENTS);
                    result.push(Fragment {
                        contents: line_start + start..line_start + end,
                        sql,
                        closed,
                    });
                }
                b':' => sql = false,
                b'R' | b'r'
                    if line
                        .get(index..index + 3)
                        .is_some_and(|word| word.eq_ignore_ascii_case("Rem"))
                        && line[..index]
                            .chars()
                            .next_back()
                            .is_none_or(|ch| !word_char(ch))
                        && line[index + 3..]
                            .chars()
                            .next()
                            .is_none_or(char::is_whitespace) =>
                {
                    code_end = index;
                    break;
                }
                _ => {}
            }
        }
        carried_sql = sql
            && line[..code_end]
                .trim_end()
                .strip_suffix('_')
                .is_some_and(|code| code.trim_end().ends_with('&'));
        line_start += line.len();
    }
    result
}

pub(super) type Suggestions = (usize, Vec<(&'static str, bool)>);

pub(super) fn complete(source: &str, offset: usize) -> Option<Suggestions> {
    let fragment = fragments(source).into_iter().find(|fragment| {
        (fragment.contents.start..=fragment.contents.end).contains(&offset)
            && (offset < fragment.contents.end
                || !fragment.closed
                || source.as_bytes().get(offset) == Some(&b'"'))
    })?;
    let before = source.get(fragment.contents.start..offset)?;
    let start = before.rfind(|ch| !word_char(ch)).map_or(0, |start| {
        start + before[start..].chars().next().unwrap().len_utf8()
    });
    let prefix = &before[start..];
    let head = before[..start].trim_end();
    let previous = sql_words(head).last().map(|(_, word)| word);
    let starters = head.is_empty() && !fragment.sql;
    if starters && (prefix.len() < 2 || !STATEMENTS.iter().any(|item| begins(item, prefix))) {
        return None;
    }
    if !fragment.sql && !starters {
        return None;
    }
    if inside_sql_literal(before) {
        return Some((fragment.contents.start + start, Vec::new()));
    }
    let mut items = Vec::new();
    let clause = match previous.map(str::to_ascii_uppercase).as_deref() {
        Some("GROUP" | "ORDER") => &["BY"][..],
        Some("LEFT" | "RIGHT" | "INNER" | "CROSS" | "OUTER") => &["JOIN"][..],
        Some("IS") => &["NULL", "NOT NULL"][..],
        Some("INSERT") => &["INTO"][..],
        Some("DELETE") => &["FROM"][..],
        Some("UNION") => &["ALL", "SELECT"][..],
        _ => CLAUSES,
    };
    let statements = if starters { STATEMENTS } else { clause };
    items.extend(
        statements
            .iter()
            .filter(|item| begins(item, prefix))
            .map(|item| (*item, false)),
    );
    if !starters && std::ptr::eq(clause, CLAUSES) {
        items.extend(
            FUNCTIONS
                .iter()
                .filter(|item| begins(item, prefix))
                .map(|item| (*item, true)),
        );
    }
    Some((fragment.contents.start + start, items))
}

fn begins(item: &str, prefix: &str) -> bool {
    item.get(..prefix.len())
        .is_some_and(|start| start.eq_ignore_ascii_case(prefix))
}

fn inside_sql_literal(before: &str) -> bool {
    let mut quote = None;
    let mut chars = before.chars().peekable();
    while let Some(ch) = chars.next() {
        match quote {
            Some(end) if ch == end => {
                if chars.next_if_eq(&end).is_none() {
                    quote = None;
                }
            }
            Some(_) => {}
            None => match ch {
                '\'' | '`' => quote = Some(ch),
                '[' => quote = Some(']'),
                '"' if chars.next_if_eq(&'"').is_some() => quote = Some('\0'),
                '-' if chars.next_if_eq(&'-').is_some() => return true,
                _ => {}
            },
        }
        if quote == Some('\0') {
            // VBA escapes a double quote with another double quote.
            while let Some(ch) = chars.next() {
                if ch == '"' && chars.next_if_eq(&'"').is_some() {
                    quote = None;
                    break;
                }
            }
        }
    }
    quote.is_some()
}

#[cfg(test)]
mod tests {
    use super::*;

    #[test]
    fn completes_partial_statements_and_continued_sql() {
        let source = "query = \"SEL";
        assert_eq!(
            complete(source, source.len()),
            Some((9, vec![("SELECT", false)]))
        );
        let source = "query = \"SELECT 名前 FROM users \" & _\r\n    \"WHERE id > 1 ORDER B";
        let (start, items) = complete(source, source.len()).unwrap();
        assert_eq!(&source[start..], "B");
        assert_eq!(items, vec![("BY", false)]);
    }

    #[test]
    fn ignores_comments_and_non_query_strings_and_sql_literals() {
        for source in ["' \"SELECT fo", "Rem \"SELECT fo", "message = \"hello fo"] {
            assert!(complete(source, source.len()).is_none());
        }
        for source in [
            "query = \"SELECT 'FR",
            "query = \"SELECT \"\"FR",
            "query = \"SELECT 1 -- FR",
        ] {
            assert!(complete(source, source.len()).unwrap().1.is_empty());
        }
    }
}
