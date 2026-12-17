// SPDX-License-Identifier: AGPL-3.0-only

use std::{borrow::Cow, collections::BTreeSet, ops::Range};

use crate::code_highlighting::{Ink, Span};

const STATEMENTS: &[&str] = &[
    "SELECT",
    "WITH",
    "INSERT",
    "UPDATE",
    "DELETE",
    "DECLARE",
    "MERGE",
    "CREATE",
    "ALTER",
    "DROP",
    "EXEC",
    "EXECUTE",
    "TRUNCATE",
    "PRAGMA",
    "SHOW",
    "EXPLAIN",
    "REPLACE",
    "PARAMETERS",
    "TRANSFORM",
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
    "FULL JOIN",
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
    "USING",
    "VALUES",
    "WHERE",
    "WHEN",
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

#[derive(Clone, Copy, PartialEq, Eq)]
pub(crate) enum Dialect {
    Generic,
    SqlServer,
    PostgreSql,
    MySql,
    Oracle,
    Sqlite,
    Access,
}

// Semicolons in quoted OLE DB or braced ODBC values are data. An unfinished
// quoted value at the caret must not expose its contents as new properties.
fn connection_properties(mut text: &str) -> impl Iterator<Item = (&str, &str)> {
    std::iter::from_fn(move || loop {
        let split = text.find(['=', ';'])?;
        let key = text[..split].trim();
        let separator = text.as_bytes()[split];
        text = text[split + 1..].trim_start();
        if separator == b';' {
            continue;
        }
        let closing = match text.as_bytes().first() {
            Some(b'{') => "}",
            Some(b'\'') => "'",
            Some(b'"') => "\"",
            _ => {
                let (value, tail) = text.split_once(';').unwrap_or((text, ""));
                text = tail;
                return Some((key, value.trim_end()));
            }
        };
        let end = delimited_end(text, &text[..1], closing)?;
        let value = &text[1..end - 1];
        let tail = text[end..].trim_start();
        text = if tail.is_empty() { tail } else { tail.strip_prefix(';')? };
        return Some((key, value));
    })
}

impl Dialect {
    fn from_connections(source: &str, fragments: &[Fragment], cursor: usize) -> Self {
        Self::connection_dialect(source, fragments).unwrap_or_else(|| {
            let Some(body) = super::completion::procedure_body_at(source, cursor) else {
                return Self::Generic;
            };
            let first = fragments.partition_point(|part| part.contents.start < body.start);
            let end = fragments.partition_point(|part| part.contents.start < body.end);
            Self::connection_dialect(source, &fragments[first..end]).unwrap_or(Self::Generic)
        })
    }

    fn connection_dialect(source: &str, fragments: &[Fragment]) -> Option<Self> {
        let mut dialect = Self::Generic;
        // Only join literal concatenations. Looking across a variable,
        // call or statement boundary could invent a provider or mistake
        // a quoted property value for a driver declaration.
        for group in fragments.chunk_by(|left, right| {
            if left.sql || right.sql {
                return false;
            }
            let Some(gap) = source.get(left.contents.end + 1..right.contents.start - 1) else {
                return false;
            };
            let gap = gap.trim_matches([' ', '\t']);
            let Some(rest) = gap.strip_prefix('&').or_else(|| gap.strip_prefix('+')) else {
                return false;
            };
            let rest = rest.trim_start_matches([' ', '\t']);
            rest.is_empty() || rest.strip_prefix('_').is_some_and(|tail| {
                tail.contains(['\n', '\r']) && tail.trim().is_empty()
            })
        }) {
            if group[0].sql || !group.iter().any(|part| source[part.contents.clone()].contains('=')) {
                continue;
            }
            let joined;
            let raw = if group.len() == 1 {
                &source[group[0].contents.clone()]
            } else {
                joined = group.iter().map(|part| &source[part.contents.clone()]).collect::<String>();
                &joined
            };
            let decoded;
            let text = if raw.contains("\"\"") {
                decoded = raw.replace("\"\"", "\"");
                &decoded
            } else {
                raw
            };
            for (key, value) in connection_properties(text) {
                if !matches_any(key, &["provider", "driver"]) {
                    continue;
                }
                let value = value.trim().to_ascii_lowercase();
                let detected = if matches!(
                    value.as_str(),
                    "msoledbsql" | "msoledbsql19" | "sqloledb" | "sqloledb.1" | "sql server"
                    | "sqlncli" | "sqlncli10" | "sqlncli11" | "sqlncli11.1"
                    | "sql server native client 10.0" | "sql server native client 11.0"
                ) || value.starts_with("odbc driver ")
                    && value.ends_with(" for sql server")
                {
                    Self::SqlServer
                } else if value.starts_with("postgresql") || value.starts_with("psqlodbc") {
                    Self::PostgreSql
                } else if value.starts_with("mysql odbc") || value.starts_with("mariadb odbc") {
                    Self::MySql
                } else if key.eq_ignore_ascii_case("provider") && matches!(value.as_str(), "oraoledb.oracle" | "oraoledb.oracle.1" | "msdaora" | "msdaora.1")
                    || key.eq_ignore_ascii_case("driver") && value.starts_with("oracle in ")
                {
                    Self::Oracle
                } else if value.starts_with("sqlite") {
                    Self::Sqlite
                } else if (key.eq_ignore_ascii_case("provider")
                    && (value.starts_with("microsoft.ace.oledb.")
                        || value == "microsoft.jet.oledb.4.0"))
                    || (key.eq_ignore_ascii_case("driver")
                        && (value.starts_with("microsoft access driver (")
                            || value.starts_with("microsoft excel driver (")))
                {
                    Self::Access
                } else {
                    continue;
                };
                if dialect != Self::Generic && dialect != detected {
                    return None;
                }
                dialect = detected;
            }
        }
        Some(dialect)
    }

    fn functions(self) -> &'static [&'static str] {
        match self {
            Self::Generic => &[],
            Self::SqlServer => &[
                "DATEADD",
                "DATEDIFF",
                "GETDATE",
                "ISNULL",
                "LEN",
                "STRING_AGG",
                "TRY_CAST",
            ],
            Self::PostgreSql => &[
                "ARRAY_AGG",
                "DATE_PART",
                "DATE_TRUNC",
                "JSONB_BUILD_OBJECT",
                "NOW",
                "STRING_AGG",
            ],
            Self::MySql => &[
                "DATE_FORMAT",
                "GROUP_CONCAT",
                "IFNULL",
                "JSON_EXTRACT",
                "NOW",
            ],
            Self::Oracle => &[
                "ADD_MONTHS",
                "DECODE",
                "LISTAGG",
                "MONTHS_BETWEEN",
                "NVL",
                "NVL2",
                "REGEXP_LIKE",
                "SUBSTR",
                "TO_CHAR",
                "TO_DATE",
                "TO_NUMBER",
                "TO_TIMESTAMP",
                "TRUNC",
            ],
            Self::Sqlite => &[
                "CHANGES",
                "DATETIME",
                "GROUP_CONCAT",
                "IFNULL",
                "INSTR",
                "LAST_INSERT_ROWID",
                "STRFTIME",
            ],
            Self::Access => &[
                "DATEADD",
                "DATEDIFF",
                "DATEPART",
                "DATESERIAL",
                "FIRST",
                "IIF",
                "ISNULL",
                "LAST",
                "LCASE",
                "LEN",
                "MID",
                "NOW",
                "STDEV",
                "SWITCH",
                "UCASE",
                "VARP",
            ],
        }
    }

    fn clauses(self) -> &'static [&'static str] {
        match self {
            Self::Generic => &[],
            Self::SqlServer => &["CROSS APPLY", "OUTER APPLY", "OUTPUT", "WITH TIES"],
            Self::PostgreSql => &["ILIKE", "ON CONFLICT", "RETURNING"],
            Self::MySql => &["DISTINCTROW", "ON DUPLICATE KEY UPDATE"],
            Self::Oracle => &[
                "CONNECT BY",
                "LEVEL",
                "MINUS",
                "NULLS FIRST",
                "NULLS LAST",
                "ORDER SIBLINGS BY",
                "PRIOR",
                "ROWNUM",
                "START WITH",
                "SYSDATE",
                "SYSTIMESTAMP",
            ],
            Self::Sqlite => &["GLOB", "ON CONFLICT", "RETURNING"],
            Self::Access => &["DISTINCTROW", "PIVOT", "WITH OWNERACCESS OPTION"],
        }
    }

    fn recognizes_keyword(self, word: &str) -> bool {
        matches_any(word, self.functions())
            || self.clauses()
                .iter()
                .flat_map(|clause| clause.split_ascii_whitespace())
                .any(|part| part.eq_ignore_ascii_case(word))
    }

    fn allows(self, name: &str) -> bool {
        match name {
            "TOP" => matches!(self, Self::Generic | Self::SqlServer | Self::Access),
            "EXEC" => matches!(self, Self::Generic | Self::SqlServer),
            "DECLARE" => matches!(self, Self::Generic | Self::SqlServer),
            "EXECUTE" => !matches!(self, Self::Sqlite | Self::Access),
            "LIMIT" => !matches!(self, Self::Oracle | Self::SqlServer | Self::Access),
            "LENGTH" => !matches!(self, Self::SqlServer | Self::Access),
            "FULL JOIN" => !matches!(self, Self::MySql | Self::Access),
            "USING" => !matches!(self, Self::SqlServer | Self::Access),
            "PRAGMA" => matches!(self, Self::Generic | Self::Sqlite),
            "SHOW" => matches!(self, Self::Generic | Self::MySql | Self::PostgreSql),
            "REPLACE" => matches!(self, Self::Generic | Self::MySql | Self::Sqlite),
            "TRUNCATE" => !matches!(self, Self::Sqlite | Self::Access),
            "MERGE" => !matches!(self, Self::MySql | Self::Sqlite | Self::Access),
            "PARAMETERS" | "TRANSFORM" => matches!(self, Self::Generic | Self::Access),
            "CASE" | "CAST" | "COALESCE" | "CONCAT" | "CROSS JOIN" | "ELSE" | "EXCEPT"
            | "EXPLAIN" | "FETCH" | "INTERSECT" | "LOWER" | "NULLIF" | "OFFSET" | "SUBSTRING"
            | "THEN" | "UPPER" | "WHEN" | "WITH" => self != Self::Access,
            _ => true,
        }
    }
}

fn word_char(ch: char) -> bool {
    ch.is_alphanumeric() || ch == '_'
}

pub(super) fn sql_words(source: &str) -> impl Iterator<Item = (Range<usize>, &str)> {
    sql_tokens(source).filter(|(_, token)| token.starts_with(word_char))
}

fn sql_tokens(source: &str) -> impl Iterator<Item = (Range<usize>, &str)> {
    let mut offset = 0;
    std::iter::from_fn(move || {
        offset += source[offset..].find(|ch: char| !ch.is_whitespace())?;
        let start = offset;
        let rest = &source[start..];
        let first = rest.chars().next().unwrap();
        let end = if word_char(first) {
            rest.find(|ch| !word_char(ch) && ch != '$')
                .unwrap_or(rest.len())
        } else if let Some(name) = temp_table_suffix(rest).or_else(|| sql_variable_suffix(rest)) {
            rest.len() - name.len() + name.find(|ch| !word_char(ch)).unwrap_or(name.len())
        } else if let Some(tag) = dollar_quote_tag(rest) {
            dollar_quote_end(rest, tag).unwrap_or(rest.len())
        } else if rest.starts_with("--") {
            rest.find(['\r', '\n']).unwrap_or(rest.len())
        } else if rest.starts_with("/*") {
            block_comment_end(rest).unwrap_or(rest.len())
        } else if rest.starts_with("\"\"") {
            delimited(rest, "\"\"", "\"\"")
        } else if let Some(delimiter) = match first {
            '\'' => Some(("'", "'")),
            '"' => Some(("\"", "\"")),
            '[' => Some(("[", "]")),
            '`' => Some(("`", "`")),
            _ => None,
        } {
            delimited(rest, delimiter.0, delimiter.1)
        } else {
            first.len_utf8()
        };
        offset += end;
        Some((start..offset, &source[start..offset]))
    })
}

fn block_comment_end(source: &str) -> Option<usize> {
    let mut depth = 1usize;
    let mut index = 2;
    let bytes = source.as_bytes();
    while let Some(pair) = bytes.get(index..index + 2) {
        match pair {
            b"/*" => {
                depth += 1;
                index += 2;
            }
            b"*/" => {
                depth -= 1;
                index += 2;
                if depth == 0 {
                    return Some(index);
                }
            }
            _ => index += 1,
        }
    }
    None
}

fn dollar_quote_tag(source: &str) -> Option<&str> {
    let body = source.strip_prefix('$')?;
    let stop = body.find(|ch| !word_char(ch))?;
    let name = &body[..stop];
    if body.as_bytes()[stop] != b'$' || name.chars().next().is_some_and(|ch| ch.is_ascii_digit()) {
        return None;
    }
    Some(&source[..stop + 2])
}

fn dollar_quote_end(source: &str, tag: &str) -> Option<usize> {
    source[tag.len()..].find(tag).map(|end| end + tag.len() * 2)
}

fn delimited(source: &str, opening: &str, closing: &str) -> usize {
    delimited_end(source, opening, closing).unwrap_or(source.len())
}

fn delimited_end(source: &str, opening: &str, closing: &str) -> Option<usize> {
    let mut remaining = &source[opening.len()..];
    while let Some(end) = remaining.find(closing) {
        let after = &remaining[end + closing.len()..];
        if let Some(escaped) = after.strip_prefix(closing) {
            remaining = escaped;
        } else {
            return Some(source.len() - after.len());
        }
    }
    None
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
        || [
            Dialect::SqlServer,
            Dialect::PostgreSql,
            Dialect::MySql,
            Dialect::Sqlite,
            Dialect::Access,
        ]
        .iter()
        .any(|dialect| dialect.recognizes_keyword(word))
}

pub(super) struct Fragment {
    pub(super) contents: Range<usize>,
    pub(super) sql: bool,
    statement_start: usize,
}

pub(super) fn fragments(source: &str) -> Vec<Fragment> {
    let mut result = Vec::new();
    let mut carried_sql = false;
    let mut statement_start = 0;
    let mut line_start = 0;
    for line in super::physical_lines(source) {
        if !carried_sql {
            statement_start = result.len();
        }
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
                    let mut end = line.trim_end_matches(super::VBA_LINE_BREAKS).len();
                    while let Some((index, byte)) = bytes.next() {
                        if *byte == b'"' {
                            if bytes.next_if(|(_, next)| **next == b'"').is_some() {
                                continue;
                            }
                            end = index;
                            break;
                        }
                    }
                    let first = sql_tokens(&line[start..end])
                        .map(|(_, token)| token)
                        .find(|token| !is_comment(token));
                    sql |= first.is_some_and(|token| matches_any(token, STATEMENTS));
                    result.push(Fragment {
                        contents: line_start + start..line_start + end,
                        sql,
                        statement_start,
                    });
                }
                b':' => {
                    sql = false;
                    statement_start = result.len();
                }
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

#[derive(Clone, Copy, Debug, PartialEq, Eq)]
pub(crate) enum SuggestionKind {
    Keyword,
    Function,
    Query,
    Column,
    Variable,
}

pub(crate) type Candidates = Vec<(String, SuggestionKind)>;

pub(crate) type TableSchema = std::collections::BTreeMap<String, (String, Vec<String>)>;

pub(crate) fn workbook_table_schema(presentation: &ibis_doc_model::Presentation) -> TableSchema {
    presentation.slides.iter()
        .filter_map(ibis_doc_model::sheet_calc::sheet_of_slide)
        .chain(presentation.workbook.iter().flat_map(|book| book.sheets.iter().filter_map(|entry| entry.hidden.as_ref())))
        .flat_map(|sheet| &sheet.tables)
        .map(|table| (table.name.to_lowercase(), (table.name.clone(), table.columns.clone())))
        .collect()
}

fn append_vba_whitespace(sql: &mut String, gap: &str) {
    let start = sql.len();
    let mut parts = gap.split('&');
    if !parts.next().is_some_and(|part| part.trim().is_empty()) {
        return;
    }
    for part in parts {
        let mut tokens = part.split_whitespace().filter(|token| *token != "_");
        let Some(token) = tokens.next() else {
            continue;
        };
        let token = token.to_ascii_lowercase();
        let whitespace = match token.strip_prefix("vba.").unwrap_or(&token) {
            "vbcrlf" => "\r\n",
            "vbcr" => "\r",
            "vblf" => "\n",
            "vbnewline" => "\n",
            "vbtab" => "\t",
            _ => "",
        };
        if whitespace.is_empty() || tokens.next().is_some() {
            sql.truncate(start);
            break;
        }
        sql.push_str(whitespace);
    }
}

fn joined_sql(
    source: &str,
    fragments: &[Fragment],
    current: Option<usize>,
) -> (String, Vec<(usize, Range<usize>)>) {
    let mut sql = String::new();
    let mut ranges = Vec::new();
    let mut previous_end = None;
    for (index, part) in fragments.iter().enumerate() {
        if Some(index) != current && !part.sql {
            previous_end = None;
            continue;
        }
        if let Some(end) = previous_end
            && let Some(gap) = source.get(end + 1..part.contents.start - 1)
        {
            append_vba_whitespace(&mut sql, gap);
        }
        let start = sql.len();
        sql.push_str(&source[part.contents.clone()]);
        ranges.push((index, start..sql.len()));
        previous_end = Some(part.contents.end);
    }
    (sql, ranges)
}

pub(super) fn highlight_spans(source: &str, fragments: &[Fragment]) -> Vec<Span> {
    let mut result = Vec::new();
    for statement in fragments.chunk_by(|left, right| left.statement_start == right.statement_start)
    {
        let (sql, ranges) = joined_sql(source, statement, None);
        if sql.is_empty() {
            continue;
        }
        let dialect = Dialect::from_connections(source, fragments, statement[0].contents.start);
        for (token_range, ink) in dialect_highlights(&sql, dialect) {
            let first = ranges.partition_point(|(_, range)| range.end <= token_range.start);
            for (index, range) in &ranges[first..] {
                if range.start >= token_range.end {
                    break;
                }
                let origin = statement[*index].contents.start;
                let low = origin + token_range.start.saturating_sub(range.start);
                let high = origin + token_range.end.min(range.end) - range.start;
                if low < high {
                    result.push((low..high, ink));
                }
            }
        }
    }
    result
}

pub(crate) fn literal_highlights(sql: &str) -> impl Iterator<Item = Span> + '_ {
    dialect_highlights(sql, Dialect::Generic)
}

fn dialect_highlights(sql: &str, dialect: Dialect) -> impl Iterator<Item = Span> + '_ {
    sql_tokens(sql).filter_map(move |(range, token)| {
        if is_comment(token) {
            Some((range, Ink::Comment))
        } else if keyword(token) || dialect.recognizes_keyword(token) {
            Some((range, Ink::Sql))
        } else {
            None
        }
    })
}

#[cfg(test)]
pub(super) fn complete(source: &str, offset: usize) -> Option<(usize, Candidates)> {
    complete_with_schema(source, offset, &TableSchema::new())
}

#[cfg(test)]
fn complete_with_schema(
    source: &str,
    offset: usize,
    tables: &TableSchema,
) -> Option<(usize, Candidates)> {
    completion_edits(source, offset, tables).map(|(range, items)| (range.start, items))
}

pub(super) fn completion_edits(
    source: &str,
    offset: usize,
    tables: &TableSchema,
) -> Option<(Range<usize>, Candidates)> {
    let fragments = fragments(source);
    let index = fragments
        .iter()
        .position(|fragment| (fragment.contents.start..=fragment.contents.end).contains(&offset))?;
    let fragment = &fragments[index];
    let statement = &fragments[fragment.statement_start..];
    let end = statement.partition_point(|part| part.statement_start == fragment.statement_start);
    let current = index - fragment.statement_start;
    let (full_sql, ranges) = joined_sql(source, &statement[..end], Some(current));
    let (_, fragment_range) = ranges.iter().find(|(index, _)| *index == current)?;
    let caret = fragment_range.start + offset.checked_sub(fragment.contents.start)?;
    let dialect = Dialect::from_connections(source, &fragments, offset);
    let (edit, candidates) = raw_completion_edits(
        &full_sql, caret, fragment_range.clone(), fragment.sql, dialect, tables,
    )?;
    let offset_in_source = |position: usize| fragment.contents.start + (position - fragment_range.start);
    Some((offset_in_source(edit.start)..offset_in_source(edit.end), candidates))
}

pub(crate) fn raw_completion_edits(
    full_sql: &str,
    caret: usize,
    editable: Range<usize>,
    known_sql: bool,
    dialect: Dialect,
    tables: &TableSchema,
) -> Option<(Range<usize>, Candidates)> {
    let projection_tokens = |source| dialect_tokens(source, dialect);
    let before = full_sql.get(editable.start..caret)?;
    let suffix = full_sql.get(caret..editable.end)?;
    let start = before.rfind(|ch| !word_char(ch)).map_or(0, |start| {
        start + before[start..].chars().next().unwrap().len_utf8()
    });
    let start = if dialect == Dialect::SqlServer {
        let hashes = before[..start].bytes().rev().take_while(|&byte| byte == b'#').count();
        if (1..=2).contains(&hashes) { start - hashes } else { start }
    } else {
        start
    };
    let prefix = &before[start..];
    let range = editable.start + start
        ..caret + suffix.find(|ch| !word_char(ch)).unwrap_or(suffix.len());
    let batch = &full_sql[..caret];
    let statement = sql_statement(full_sql, caret, dialect);
    let batch_tables = batch_table_schema(&full_sql[..statement.start], tables, dialect);
    let tables = batch_tables.as_ref();
    let context = &full_sql[statement.start..caret];
    let batch_sql = full_sql;
    let full_sql = &full_sql[statement];
    let head = context[..context.len() - prefix.len()].trim_end();
    let (penultimate, previous) =
        sql_words(head).fold((None, None), |(_, last), (_, word)| (last, Some(word)));
    let starters = sql_tokens(head).all(|(_, token)| is_comment(token));
    if !known_sql && starters && (prefix.len() < 2 || !STATEMENTS.iter().any(|item| begins(item, prefix))) {
        return None;
    }
    if !known_sql && !starters {
        return None;
    }
    if inside_sql_literal(context, dialect) {
        if let Some((start, open, close)) = quoted_column(context, before.len(), dialect) {
            let head = context[..start].trim_end();
            let (scope, enclosing) = active_query(full_sql, start);
            let namespace = table_schema_prefix(head.get(scope.start..).unwrap_or(head), dialect);
            let windows = named_windows_at(full_sql, start, dialect);
            let kind = if namespace.is_some() || windows.is_some() {
                SuggestionKind::Query
            } else {
                SuggestionKind::Column
            };
            let columns = if let Some((windows, _)) = windows {
                windows
            } else if let Some(schema) = &namespace {
                schema_tables(tables, schema, "").map(str::to_owned).collect()
            } else if let Some(columns) = destination_columns(head, tables) {
                columns
            } else if let Some(qualifier) = qualifier(head) {
                qualified_columns(
                    full_sql, scope, &enclosing, start, qualifier, tables, dialect,
                )
            } else {
                Vec::new()
            };
            let source_start = caret - (context.len() - start);
            let field = batch_sql.get(source_start..editable.end)?;
            let end = delimited_end(field, open, close).map_or(range.end, |len| source_start + len);
            let escaped_close = close.repeat(2);
            let close_char = close.chars().next().unwrap();
            let prefix =
                context[start + open.len()..].replace(&escaped_close, &close_char.to_string());
            let items = columns
                .into_iter()
                .filter(|name| starts_with_name(name, &prefix))
                .map(|name| format!("{open}{}{close}", name.replace(close_char, &escaped_close)))
                .collect::<std::collections::BTreeSet<_>>()
                .into_iter()
                .map(|name| (name, kind))
                .collect();
            return Some((source_start..end, items));
        }
        return Some((range, Vec::new()));
    }
    if before[..start].ends_with('$') && dialect == Dialect::SqlServer && starts_with_name("action", prefix) {
        let tokens = outer_tokens(head.trim_end_matches('$'));
        if main_statement(tokens.iter().copied()).is_some_and(|statement| statement.eq_ignore_ascii_case("MERGE"))
            && in_output_clause(&tokens)
        {
            return Some((range.start - 1..range.end, vec![("$action".into(), SuggestionKind::Column)]));
        }
    }
    if let Some(before_marker) = before[..start].strip_suffix('@') {
        let items = if dialect == Dialect::SqlServer
            && !before_marker.ends_with('@')
            && previous.is_some_and(|word| matches_any(word, &["FROM", "JOIN", "INTO", "UPDATE"]))
        {
            let name_prefix = format!("@{prefix}");
            tables.values().filter(|(name, _)| starts_with_name(name, &name_prefix))
                .map(|(name, _)| (name.clone(), SuggestionKind::Query)).collect()
        } else if dialect.allows("DECLARE") && !before_marker.ends_with('@') {
            sql_server_variables(&batch[..batch.len() - prefix.len() - 1], prefix)
        } else {
            Vec::new()
        };
        return Some((range.start - 1..range.end, items));
    }
    if let Some(columns) = destination_columns(head, tables) {
        let items = columns
            .into_iter()
            .filter(|name| starts_with_name(name, prefix))
            .map(|name| (identifier(&name, dialect), SuggestionKind::Column))
            .collect();
        return Some((range, items));
    }
    if previous.is_some_and(|word| word.eq_ignore_ascii_case("OVER"))
        && let Some((windows, inline)) = named_windows_at(full_sql, context.len() - prefix.len(), dialect)
    {
        let mut items: Candidates = windows
            .into_iter()
            .filter(|name| starts_with_name(name, prefix))
            .map(|name| (identifier(&name, dialect), SuggestionKind::Query))
            .collect();
        if inline {
            items.extend(
                ["PARTITION BY", "ORDER BY", "ROWS", "RANGE", "GROUPS"]
                    .into_iter()
                    .filter(|clause| begins(clause, prefix) && (*clause != "GROUPS" || dialect != Dialect::MySql))
                    .map(|clause| (clause.into(), SuggestionKind::Keyword)),
            );
        }
        return Some((range, items));
    }
    let mut items = Vec::new();
    let mut choosing_sort_key = false;
    if !starters {
        let caret = context.len() - prefix.len();
        let (scope, enclosing) = active_query(full_sql, caret);
        if let Some(qualifier) = qualifier(head) {
            if let Some(schema) = table_schema_prefix(head.get(scope.start..).unwrap_or(head), dialect) {
                let items = schema_tables(tables, &schema, prefix)
                    .map(|name| (identifier(name, dialect), SuggestionKind::Query))
                    .collect();
                return Some((range, items));
            }
            let columns = qualified_columns(
                full_sql, scope, &enclosing, caret, qualifier, tables, dialect,
            );
            let items = columns
                .into_iter()
                .filter(|name| starts_with_name(name, prefix))
                .map(|name| identifier(&name, dialect))
                .collect::<std::collections::BTreeSet<_>>()
                .into_iter()
                .map(|name| (name, SuggestionKind::Column))
                .collect();
            return Some((range, items));
        }
        let scope_head = head.get(scope.start..).unwrap_or("");
        let returning = matches!(dialect, Dialect::Generic | Dialect::PostgreSql | Dialect::Sqlite)
            && dml_returning_clause(&projection_tokens(scope_head)).is_some();
        let active_arm = if returning { scope.clone() } else { query_arm(full_sql, scope.clone(), caret) };
        let local_head = head.get(active_arm.start..).unwrap_or("");
        let mut local = TableSchema::new();
        for &(parent, child) in &enclosing {
            cte_schema_at(
                &projection_tokens(&full_sql[parent..child]),
                &projection_tokens(&full_sql[child..caret]),
                dialect == Dialect::SqlServer,
                tables,
                &mut local,
            );
        }
        cte_schema(&projection_tokens(&full_sql[scope.clone()]), tables, &mut local);
        if dialect.allows("USING")
            && let Some(items) = using_columns(local_head, prefix, tables, &mut local, dialect)
        {
            return Some((range, items));
        }
        choosing_sort_key = starts_ordering_item(local_head);
        let compound_ordering = choosing_sort_key
            && active_arm.start != scope.start
            && matches!(dialect, Dialect::PostgreSql | Dialect::SqlServer);
        if choosing_sort_key {
            let projection = if compound_ordering {
                query_arm(full_sql, scope.clone(), scope.start)
            } else {
                active_arm.clone()
            };
            items.extend(
                projection_names(&projection_tokens(&full_sql[projection]), tables, &local, 0)
                    .into_iter()
                    .filter(|name| starts_with_name(name, prefix))
                    .map(|name| (identifier(&name, dialect), SuggestionKind::Column)),
            );
        }
        if compound_ordering {
            return Some((range, items));
        }
        for candidate in schema_names(
            &full_sql[active_arm],
            local_head,
            previous,
            prefix,
            tables,
            &mut local,
            dialect,
        ) {
            if !items.contains(&candidate) {
                items.push(candidate);
            }
        }
        if returning {
            return Some((range, items));
        }
    }
    let clause: Option<&[&str]> = match previous.map(str::to_ascii_uppercase).as_deref() {
        Some("ORDER") if dialect == Dialect::Oracle => Some(&["BY", "SIBLINGS BY"]),
        Some("SIBLINGS" | "CONNECT") if dialect == Dialect::Oracle => Some(&["BY"]),
        Some("START") if dialect == Dialect::Oracle => Some(&["WITH"]),
        Some("GROUP" | "ORDER") => Some(&["BY"]),
        Some("LEFT" | "RIGHT") if dialect != Dialect::Access => Some(&["JOIN", "OUTER JOIN"]),
        Some("FULL") if dialect.allows("FULL JOIN") => Some(&["JOIN", "OUTER JOIN"]),
        Some("CROSS") if dialect == Dialect::SqlServer => Some(&["APPLY", "JOIN"]),
        Some("OUTER")
            if dialect == Dialect::SqlServer
                && !penultimate
                    .is_some_and(|kind| matches_any(kind, &["LEFT", "RIGHT", "FULL"])) =>
        {
            Some(&["APPLY"])
        }
        Some("LEFT" | "RIGHT" | "INNER" | "CROSS" | "OUTER") => Some(&["JOIN"]),
        Some("IS") => Some(&["NULL", "NOT NULL"]),
        Some("INSERT") => Some(&["INTO"]),
        Some("DELETE") => Some(&["FROM"]),
        Some("UNION") => Some(&["ALL", "SELECT"]),
        Some("CASE") => Some(&["WHEN"]),
        _ => None,
    };
    let statements = if starters {
        STATEMENTS
    } else if choosing_sort_key {
        &["CASE"]
    } else {
        clause.unwrap_or(CLAUSES)
    };
    items.extend(
        statements
            .iter()
            .chain(
                dialect
                    .clauses()
                    .iter()
                    .filter(|_| !starters && !choosing_sort_key && clause.is_none()),
            )
            .filter(|item| dialect.allows(item) && begins(item, prefix))
            .map(|item| ((*item).to_owned(), SuggestionKind::Keyword)),
    );
    if !starters && clause.is_none() {
        items.extend(
            FUNCTIONS
                .iter()
                .chain(dialect.functions())
                .filter(|item| dialect.allows(item) && begins(item, prefix))
                .map(|item| ((*item).to_owned(), SuggestionKind::Function)),
        );
    }
    Some((range, items))
}

fn qualifier(head: &str) -> Option<&str> {
    let (_, token) = sql_tokens(head.strip_suffix('.')?).last()?;
    Some(token)
}

fn quoted_column(
    context: &str,
    fragment_prefix_len: usize,
    dialect: Dialect,
) -> Option<(usize, &'static str, &'static str)> {
    let (range, token) = sql_tokens(context).last()?;
    if token.len() > fragment_prefix_len {
        return None;
    }
    let (open, close) = if token.starts_with('[')
        && matches!(
            dialect,
            Dialect::Generic | Dialect::SqlServer | Dialect::Sqlite | Dialect::Access
        ) {
        ("[", "]")
    } else if token.starts_with('`')
        && matches!(dialect, Dialect::Generic | Dialect::MySql | Dialect::Sqlite)
    {
        ("`", "`")
    } else if token.starts_with("\"\"")
        && matches!(
            dialect,
            Dialect::Generic | Dialect::PostgreSql | Dialect::Sqlite
        )
    {
        ("\"\"", "\"\"")
    } else {
        return None;
    };
    if inside_sql_literal(&context[..range.start], dialect)
        || delimited_end(token, open, close).is_some()
    {
        return None;
    }
    Some((range.start, open, close))
}

fn sql_batch_end(sql: &str, offset: &Range<usize>, token: &str) -> Option<usize> {
    if !token.eq_ignore_ascii_case("GO")
        || !sql[..offset.start].rsplit(['\n', '\r']).next()?.trim().is_empty()
    {
        return None;
    }
    let end = sql[offset.end..].find(['\r', '\n']).map_or(sql.len(), |end| offset.end + end);
    let trailer = &sql[offset.end..end];
    let count = trailer.split_once("--").map_or(trailer, |(count, _)| count).trim();
    count.bytes().all(|byte| byte.is_ascii_digit()).then_some(end)
}

fn sql_statement(sql: &str, caret: usize, dialect: Dialect) -> Range<usize> {
    let mut start = 0;
    for (offset, token) in sql_tokens(sql) {
        if offset.start < start {
            continue;
        }
        let end = if token == ";" {
            Some(offset.end)
        } else if matches!(dialect, Dialect::Generic | Dialect::SqlServer) {
            sql_batch_end(sql, &offset, token)
        } else {
            None
        };
        if let Some(end) = end {
            if offset.start >= caret {
                return start..offset.start;
            }
            if caret < end {
                return offset.start..end;
            }
            start = end;
        }
    }
    start..sql.len()
}

/// Read table and view definitions from a schema export.
pub(super) fn imported_table_schema(sql: &str) -> TableSchema {
    batch_table_schema(
        sql.trim_start_matches('\u{feff}'),
        &TableSchema::new(),
        Dialect::Generic,
    )
    .into_owned()
}

fn batch_table_schema<'a>(
    sql: &str,
    catalog: &'a TableSchema,
    dialect: Dialect,
) -> Cow<'a, TableSchema> {
    let mut tables = Cow::Borrowed(catalog);
    const BATCH_END: &str = "\0GO";
    let mut skip_until = 0;
    let mut tokens: Vec<_> = sql_tokens(sql)
        .filter_map(|(offset, token)| {
            if offset.start < skip_until || is_comment(token) {
                return None;
            }
            if matches!(dialect, Dialect::Generic | Dialect::SqlServer)
                && let Some(end) = sql_batch_end(sql, &offset, token)
            {
                skip_until = end;
                return Some(BATCH_END);
            }
            Some(token)
        })
        .collect();
    strip_select_options(&mut tokens, dialect);
    let mut table_variables = std::collections::BTreeSet::new();
    let mut table_types = TableSchema::new();
    let mut synonyms = std::collections::BTreeMap::new();
    for entry in tokens.split_inclusive(|token| matches!(*token, ";" | BATCH_END)) {
        let (statement, clears_variables) = match entry.split_last() {
            Some((&BATCH_END, statement)) => (statement, true),
            Some((&";", statement)) => (statement, false),
            _ => (entry, false),
        };
        if !update_synonym(statement, dialect, &mut synonyms) {
            update_schema_statement(statement, dialect, &mut tables, &mut table_variables, &mut table_types);
        }
        if clears_variables {
            for table in std::mem::take(&mut table_variables) {
                tables.to_mut().remove(&table);
            }
        }
    }
    // Resolve the final catalog rather than copying the columns when
    // CREATE SYNONYM runs. Targets can be altered, dropped or declared later.
    let mut remaining = 65_536usize;
    let mut resolved = TableSchema::new();
    for (key, (name, target)) in &synonyms {
        if tables.contains_key(key) {
            continue;
        }
        let mut target = target;
        for _ in 0..32 {
            if let Some((_, columns)) = tables.get(target) {
                let cost = columns.iter().map(|c| 1 + c.len()).sum::<usize>();
                if cost <= remaining {
                    remaining -= cost;
                    resolved.insert(key.clone(), (name.clone(), columns.clone()));
                }
                break;
            }
            if dialect == Dialect::SqlServer {
                break;
            }
            let Some((_, next)) = synonyms.get(target) else { break };
            target = next;
        }
    }
    if !resolved.is_empty() {
        tables.to_mut().extend(resolved);
    }
    tables
}

fn update_synonym(
    statement: &[&str], dialect: Dialect,
    aliases: &mut std::collections::BTreeMap<String, (String, String)>,
) -> bool {
    if !matches!(dialect, Dialect::SqlServer | Dialect::Oracle | Dialect::Generic) {
        return false;
    }
    let [verb, rest @ ..] = statement else { return false };
    let create = verb.eq_ignore_ascii_case("CREATE");
    if !create && !verb.eq_ignore_ascii_case("DROP") {
        return false;
    }
    let (replace, rest) = match rest {
        [or, replace, tail @ ..] if create && dialect != Dialect::SqlServer
            && or.eq_ignore_ascii_case("OR") && replace.eq_ignore_ascii_case("REPLACE") => (true, tail),
        _ => (false, rest),
    };
    let [kind, rest @ ..] = rest else { return false };
    if !kind.eq_ignore_ascii_case("SYNONYM") {
        return false;
    }
    let rest = match rest {
        [guard, exists, tail @ ..] if !create && guard.eq_ignore_ascii_case("IF")
            && exists.eq_ignore_ascii_case("EXISTS") => tail,
        _ => rest,
    };
    let Some((name, tail)) = schema_relation_name(rest) else { return true };
    let key = name.to_lowercase();
    if !create && tail.is_empty() {
        aliases.remove(&key);
    } else if create && (replace || !aliases.contains_key(&key))
        && let [keyword, target @ ..] = tail
        && keyword.eq_ignore_ascii_case("FOR")
        && let Some((target, [])) = schema_relation_name(target)
        && !target.starts_with(['@', '#'])
    {
        aliases.insert(key, (name, target.to_lowercase()));
    }
    true
}

// MySQL applies RENAME TABLE pairs from left to right. Validate the
// entire list before mutating the catalog so a partially typed swap cannot
// hide a table or change the columns suggested to the editor.
fn rename_mysql_tables(mut tokens: &[&str], tables: &mut Cow<'_, TableSchema>) -> Option<()> {
    let mut occupied = std::collections::BTreeMap::new();
    let mut moves = Vec::new();
    loop {
        let (old, [to, target @ ..]) = schema_relation_name(tokens)? else { return None };
        if !to.eq_ignore_ascii_case("TO") { return None; }
        let (name, rest) = schema_relation_name(target)?;
        let key = old.to_lowercase();
        let next = name.to_lowercase();
        if !occupied.get(&key).copied().unwrap_or_else(|| tables.contains_key(&key))
            || occupied.get(&next).copied().unwrap_or_else(|| tables.contains_key(&next))
        {
            return None;
        }
        occupied.insert(key.clone(), false);
        occupied.insert(next, true);
        moves.push((key, name));
        match rest {
            [] => break,
            [",", tail @ ..] => tokens = tail,
            _ => return None,
        }
    }
    for (key, name) in moves {
        move_schema_relation(tables, &key, name);
    }
    Some(())
}

// Strip only unquoted SELECT options, including inside CTEs and derived
// tables. Keep the original source offsets for completion edits.
fn strip_select_options(tokens: &mut Vec<&str>, dialect: Dialect) {
    if !matches!(dialect, Dialect::Access | Dialect::MySql) {
        return;
    }
    let mut after_select = false;
    tokens.retain(|word| {
        if after_select && (word.eq_ignore_ascii_case("DISTINCTROW")
            || dialect == Dialect::MySql && matches_any(word, &[
                "ALL", "DISTINCT", "HIGH_PRIORITY", "STRAIGHT_JOIN",
                "SQL_SMALL_RESULT", "SQL_BIG_RESULT", "SQL_BUFFER_RESULT",
                "SQL_NO_CACHE", "SQL_CALC_FOUND_ROWS",
            ]))
        {
            return false;
        }
        after_select = word.eq_ignore_ascii_case("SELECT");
        true
    });
}

fn schema_projection(query: &[&str], tables: &TableSchema) -> Vec<String> {
    let mut ctes = TableSchema::new();
    cte_schema(query, tables, &mut ctes);
    projection_names(query, tables, &ctes, 0)
}

fn update_schema_statement(
    statement: &[&str],
    dialect: Dialect,
    tables: &mut Cow<'_, TableSchema>,
    table_variables: &mut BTreeSet<String>,
    table_types: &mut TableSchema,
) {
    let Some((&verb, mut rest)) = statement.split_first() else {
        return;
    };
    if dialect == Dialect::SqlServer && verb.eq_ignore_ascii_case("ALTER")
        && let [schema, destination, transfer, source @ ..] = rest
        && schema.eq_ignore_ascii_case("SCHEMA") && transfer.eq_ignore_ascii_case("TRANSFER")
        && is_source_name(destination)
    {
        // Only transfer known relations in the current database. SQL Server
        // also accepts TYPE and XML SCHEMA COLLECTION, which are separate catalogs.
        let source = match source {
            [kind, ":", ":", tail @ ..] if kind.eq_ignore_ascii_case("OBJECT") => tail,
            _ => source,
        };
        if matches!(source, [_] | [_, ".", _])
            && let Some((name, [])) = schema_relation_name(source)
            && let Some((original, _)) = tables.get(&name.to_lowercase())
        {
            let basename = original.rsplit('.').next().unwrap_or(original);
            let moved = format!("{}.{basename}", identifier_text(destination));
            move_schema_relation(tables, &name.to_lowercase(), moved);
        }
        return;
    }
    if dialect == Dialect::MySql && verb.eq_ignore_ascii_case("RENAME")
        && let [table, pairs @ ..] = rest
        && table.eq_ignore_ascii_case("TABLE")
    {
        let _ = rename_mysql_tables(pairs, tables);
        return;
    }
    if matches_any(verb, &["SELECT", "WITH"])
        && let Some(name) = select_into_table(statement, dialect)
    {
        let key = name.to_lowercase();
        if !tables.contains_key(&key) {
            let columns = schema_projection(statement, tables);
            if !columns.is_empty() {
                tables.to_mut().insert(key, (name, columns));
            }
        }
        return;
    }
    // A table type has schema scope and survives GO. Only variables
    // declared with that type can appear in FROM or JOIN.
    if dialect == Dialect::SqlServer
        && let Some((kind, tail)) = rest.split_first()
        && kind.eq_ignore_ascii_case("TYPE")
    {
        if verb.eq_ignore_ascii_case("CREATE")
            && let Some((name, [as_word, table, body @ ..])) = schema_relation_name(tail)
            && as_word.eq_ignore_ascii_case("AS") && table.eq_ignore_ascii_case("TABLE")
            && let Some((fields, [])) = parenthesized(body)
        {
            let columns = declared_columns(fields);
            if !columns.is_empty() {
                table_types.entry(name.to_lowercase()).or_insert((name, columns));
            }
        } else if verb.eq_ignore_ascii_case("DROP") {
            let target = match tail {
                [if_word, exists, name @ ..] if if_word.eq_ignore_ascii_case("IF")
                    && exists.eq_ignore_ascii_case("EXISTS") => name,
                _ => tail,
            };
            if let Some((name, [])) = schema_relation_name(target) {
                table_types.remove(&name.to_lowercase());
            }
        }
        return;
    }
    if dialect == Dialect::SqlServer && verb.eq_ignore_ascii_case("DECLARE") {
        for (name, columns) in declared_table_variables(rest, table_types) {
            let key = name.to_lowercase();
            if !columns.is_empty() && !tables.contains_key(&key) {
                tables.to_mut().insert(key.clone(), (name.into(), columns));
                table_variables.insert(key);
            }
        }
        return;
    }
    let create = verb.eq_ignore_ascii_case("CREATE");
    let alter = verb.eq_ignore_ascii_case("ALTER");
    if !create && !alter && !verb.eq_ignore_ascii_case("DROP") {
        return;
    }
    let mut replaces_view = false;
    if create && let [or_word, action, tail @ ..] = rest
        && or_word.eq_ignore_ascii_case("OR")
    {
        replaces_view = match dialect {
            Dialect::Generic => matches_any(action, &["REPLACE", "ALTER"]),
            Dialect::PostgreSql | Dialect::MySql | Dialect::Oracle => action.eq_ignore_ascii_case("REPLACE"),
            Dialect::SqlServer => action.eq_ignore_ascii_case("ALTER"),
            _ => false,
        };
        if !replaces_view {
            return;
        }
        rest = tail;
    }
    let temporary = create && rest.first().is_some_and(|word| matches_any(word, &["TEMP", "TEMPORARY"]));
    if temporary {
        rest = &rest[1..];
    }
    let materialized = rest.first().is_some_and(|word| word.eq_ignore_ascii_case("MATERIALIZED"));
    if materialized {
        if temporary || replaces_view || !matches!(dialect, Dialect::Generic | Dialect::PostgreSql)
            || !rest.get(1).is_some_and(|word| word.eq_ignore_ascii_case("VIEW"))
        {
            return;
        }
        rest = &rest[1..];
    }
    let Some((kind, mut rest)) = rest.split_first() else {
        return;
    };
    let view = kind.eq_ignore_ascii_case("VIEW");
    if !view && (replaces_view || !kind.eq_ignore_ascii_case("TABLE")) {
        return;
    }
    let guard: &[&str] = if create {
        &["IF", "NOT", "EXISTS"]
    } else {
        &["IF", "EXISTS"]
    };
    let guarded = rest.len() >= guard.len()
        && rest
            .iter()
            .zip(guard)
            .all(|(a, b)| a.eq_ignore_ascii_case(b));
    if guarded {
        rest = &rest[guard.len()..];
    }
    if !create && !alter {
        if let Some(names) = dropped_relations(rest, dialect) {
            for name in names {
                let key = name.to_lowercase();
                if tables.contains_key(&key) {
                    tables.to_mut().remove(&key);
                }
            }
        }
        return;
    }
    let Some((name, rest)) = schema_relation_name(rest) else {
        return;
    };
    let key = name.to_lowercase();
    if alter && let [set, schema, to] = rest
        && matches!(dialect, Dialect::Generic | Dialect::PostgreSql)
        && set.eq_ignore_ascii_case("SET")
        && schema.eq_ignore_ascii_case("SCHEMA")
        && is_source_name(to)
    {
        if let Some((name, _)) = tables.get(&key) {
            let basename = name.rsplit_once('.').map_or(name.as_str(), |(_, name)| name);
            let name = format!("{}.{basename}", identifier_text(to));
            move_schema_relation(tables, &key, name);
        }
        return;
    }
    if alter && !view {
        alter_table_schema(tables, &key, rest, dialect);
        return;
    }
    if alter && view {
        if matches!(dialect, Dialect::Generic | Dialect::PostgreSql)
            && rest.first().is_some_and(|verb| verb.eq_ignore_ascii_case("RENAME"))
        {
            alter_table_schema(tables, &key, rest, dialect);
            return;
        }
        if !matches!(dialect, Dialect::Generic | Dialect::SqlServer | Dialect::MySql) {
            return;
        }
    }
    if (guarded || materialized) && tables.contains_key(&key) {
        return;
    }
    if view {
        let (names, mut rest) = parenthesized(rest)
            .map_or((None, rest), |(names, rest)| (Some(names), rest));
        if materialized && let [using, method, tail @ ..] = rest
            && using.eq_ignore_ascii_case("USING") && is_source_name(method)
        {
            rest = tail;
        }
        if let [with, arguments @ ..] = rest
            && with.eq_ignore_ascii_case("WITH")
        {
            if matches!(dialect, Dialect::Generic | Dialect::PostgreSql)
                && let Some((_, tail)) = parenthesized(arguments)
            {
                rest = tail;
            } else if matches!(dialect, Dialect::Generic | Dialect::SqlServer)
                && let Some(position) = arguments.iter().position(|word| word.eq_ignore_ascii_case("AS"))
                && arguments[..position].split(|word| *word == ",").all(|option| {
                    matches!(option, [name] if matches_any(name, &["ENCRYPTION", "SCHEMABINDING", "VIEW_METADATA"]))
                })
            {
                rest = &arguments[position..];
            }
        }
        if materialized && let [tablespace, name, tail @ ..] = rest
            && tablespace.eq_ignore_ascii_case("TABLESPACE") && is_source_name(name)
        {
            rest = tail;
        }
        let [as_word, query @ ..] = rest else {
            return;
        };
        if !as_word.eq_ignore_ascii_case("AS") || query.is_empty() {
            return;
        }
        let explicit = if let Some(names) = names {
            let Some(columns) = names.split(|token| *token == ",")
                .map(|part| match part {
                    [name] if is_source_name(name) => Some(identifier_text(name).into_owned()),
                    _ => None,
                })
                .collect::<Option<Vec<_>>>() else {
                    return;
                };
            Some(columns)
        } else {
            None
        };
        let columns = if materialized {
            let mut columns = materialized_view_projection(query, tables);
            if let Some(explicit) = explicit {
                if columns.is_empty() {
                    columns = explicit;
                } else {
                    if explicit.len() > columns.len() {
                        return;
                    }
                    columns.splice(..explicit.len(), explicit);
                }
            }
            columns
        } else if let Some(columns) = explicit {
            columns
        } else {
            schema_projection(query, tables)
        };
        if replaces_view && dialect == Dialect::PostgreSql
            && let Some((_, existing)) = tables.get(&key)
            && !columns.starts_with(existing)
        {
            return;
        }
        if !columns.is_empty() {
            tables.to_mut().insert(key, (name, columns));
        }
        return;
    }
    if let [as_word, query @ ..] = rest
        && as_word.eq_ignore_ascii_case("AS")
        && matches!(
            dialect,
            Dialect::Generic | Dialect::Sqlite | Dialect::PostgreSql | Dialect::MySql
        )
    {
        let columns = schema_projection(query, tables);
        if !columns.is_empty() {
            tables.to_mut().insert(key, (name, columns));
        }
        return;
    }
    let columns = if let [like, source @ ..] = rest
        && like.eq_ignore_ascii_case("LIKE")
        && matches!(dialect, Dialect::MySql | Dialect::Generic)
    {
        let Some((origin, [])) = schema_relation_name(source) else { return };
        let Some((_, columns)) = tables.get(&origin.to_lowercase()) else { return };
        if columns.len() > MAX_PROJECTED_COLUMNS { return }
        columns.clone()
    } else {
        let Some((fields, _)) = parenthesized(rest) else { return };
        let Some(columns) = table_definition_columns(fields, tables, dialect) else { return };
        columns
    };
    if !columns.is_empty() {
        tables.to_mut().insert(key, (name, columns));
    }
}

fn materialized_view_projection(query: &[&str], tables: &TableSchema) -> Vec<String> {
    let query = match query {
        [body @ .., with, no, data] if with.eq_ignore_ascii_case("WITH")
            && no.eq_ignore_ascii_case("NO") && data.eq_ignore_ascii_case("DATA") => body,
        [body @ .., with, data] if with.eq_ignore_ascii_case("WITH")
            && data.eq_ignore_ascii_case("DATA") => body,
        _ => query,
    };
    if let [verb, rest @ ..] = query {
        if verb.eq_ignore_ascii_case("TABLE") {
            return schema_relation_name(rest)
                .and_then(|(name, _)| tables.get(&name.to_lowercase()))
                .map_or_else(Vec::new, |(_, columns)| columns.clone());
        }
        if verb.eq_ignore_ascii_case("VALUES") {
            let Some((columns, _)) = parenthesized(rest) else { return Vec::new() };
            let count = 1 + top_level_tokens(columns.iter().copied()).filter(|word| *word == ",").count();
            return (1..=count.min(MAX_PROJECTED_COLUMNS))
                .map(|column| format!("column{column}"))
                .collect();
        }
    }
    let mut ctes = TableSchema::new();
    cte_schema(query, tables, &mut ctes);
    projection_names(query, tables, &ctes, 0)
}

fn declared_table_variables<'a, 'sql>(
    tokens: &'a [&'sql str], types: &'a TableSchema,
) -> impl Iterator<Item = (&'sql str, Vec<String>)> + 'a {
    let commas = tokens.iter().enumerate().scan(0usize, |depth, (index, token)| {
        let boundary = match *token {
            "(" => { *depth += 1; None }
            ")" => { *depth = depth.saturating_sub(1); None }
            "," if *depth == 0 => Some(index),
            _ => None,
        };
        Some(boundary)
    }).flatten();
    let mut start = 0;
    commas.chain(std::iter::once(tokens.len())).filter_map(move |end| {
        let declaration = &tokens[start..end];
        start = end + 1;
        let (&name, mut rest) = declaration.split_first()?;
        if !is_sql_variable(name) {
            return None;
        }
        if rest.first().is_some_and(|word| word.eq_ignore_ascii_case("AS")) {
            rest = &rest[1..];
        }
        let (&table, body) = rest.split_first()?;
        if !table.eq_ignore_ascii_case("TABLE") {
            let (ty, []) = schema_relation_name(rest)? else { return None };
            let ty = ty.to_lowercase();
            let (_, columns) = types.get(&ty).or_else(|| {
                (!ty.contains('.')).then(|| types.get(&format!("dbo.{ty}"))).flatten()
            })?;
            return Some((name, columns.clone()));
        }
        let (fields, []) = parenthesized(body)? else { return None; };
        Some((name, declared_columns(fields)))
    })
}

// LIKE copies the column list at declaration time. A later ALTER on
// the source must not leak into the copy or into an earlier completion.
fn table_definition_columns(fields: &[&str], tables: &TableSchema, dialect: Dialect) -> Option<Vec<String>> {
    if !fields.iter().any(|word| word.eq_ignore_ascii_case("LIKE")) {
        return Some(declared_columns(fields));
    }
    let outer: Vec<_> = top_level_tokens(fields.iter().copied()).collect();
    let mut columns = Vec::new();
    for field in outer.split(|token| *token == ",") {
        if let [like, source @ ..] = field && like.eq_ignore_ascii_case("LIKE") {
            if !matches!(dialect, Dialect::PostgreSql | Dialect::Generic | Dialect::MySql)
                || dialect == Dialect::MySql && field.len() != outer.len()
            {
                return None;
            }
            let (relation, options) = schema_relation_name(source)?;
            if dialect == Dialect::MySql && !options.is_empty() { return None }
            for option in options.chunks(2) {
                if !matches!(option, [verb, attribute] if matches_any(verb, &["INCLUDING", "EXCLUDING"])
                    && matches_any(attribute, &["ALL", "COMMENTS", "COMPRESSION", "CONSTRAINTS", "DEFAULTS",
                        "GENERATED", "IDENTITY", "INDEXES", "STATISTICS", "STORAGE"]))
                {
                    return None;
                }
            }
            let inherited = &tables.get(&relation.to_lowercase())?.1;
            if inherited.len() > MAX_PROJECTED_COLUMNS - columns.len() { return None }
            columns.extend(inherited.iter().cloned());
        } else {
            columns.extend(declared_columns(field));
            if columns.len() > MAX_PROJECTED_COLUMNS { return None }
        }
    }
    let mut seen = BTreeSet::new();
    columns.iter().all(|name| seen.insert(name.to_lowercase())).then_some(columns)
}

fn declared_columns(fields: &[&str]) -> Vec<String> {
    let outer: Vec<_> = top_level_tokens(fields.iter().copied()).collect();
    outer
        .split(|token| *token == ",")
        .filter_map(|field| field.first().copied())
        .filter(|name| {
            is_source_name(name)
                && !matches_any(
                    name,
                    &[
                        "CONSTRAINT",
                        "PRIMARY",
                        "UNIQUE",
                        "CHECK",
                        "FOREIGN",
                        "KEY",
                        "INDEX",
                        "EXCLUDE",
                    ],
                )
        })
        .map(|name| identifier_text(name).into_owned())
        .collect()
}

fn select_into_table(statement: &[&str], dialect: Dialect) -> Option<String> {
    if !matches!(dialect, Dialect::Generic | Dialect::SqlServer | Dialect::PostgreSql | Dialect::Access) {
        return None;
    }
    let outer: Vec<_> = top_level_tokens(statement.iter().copied()).collect();
    if !main_statement(outer.iter().copied())?.eq_ignore_ascii_case("SELECT") {
        return None;
    }
    let select = outer.iter().position(|word| word.eq_ignore_ascii_case("SELECT"))?;
    let into = outer[select + 1..].iter().position(|word| {
        matches_any(word, &["INTO", "FROM", "UNION", "EXCEPT", "INTERSECT"])
    })? + select + 1;
    if !outer[into].eq_ignore_ascii_case("INTO") {
        return None;
    }
    let mut tail = &outer[into + 1..];
    if matches!(dialect, Dialect::Generic | Dialect::PostgreSql) {
        if tail.first().is_some_and(|word| matches_any(word, &["TEMP", "TEMPORARY", "UNLOGGED"])) {
            tail = &tail[1..];
        }
        if tail.first().is_some_and(|word| word.eq_ignore_ascii_case("TABLE")) {
            tail = &tail[1..];
        }
    }
    if tail.first().is_some_and(|word| is_sql_variable(word)) {
        return None;
    }
    let (name, rest) = schema_relation_name(tail)?;
    if rest.first().is_some_and(|word| {
        !matches_any(word, &["FROM", "ON", "WHERE", "GROUP", "HAVING", "WINDOW", "UNION", "EXCEPT",
            "INTERSECT", "ORDER", "LIMIT", "OFFSET", "FETCH", "FOR"])
    }) {
        return None;
    }
    Some(name)
}

fn schema_relation_name<'a, 'sql>(tokens: &'a [&'sql str]) -> Option<(String, &'a [&'sql str])> {
    let (&first, mut rest) = tokens.split_first()?;
    if !is_source_name(first) {
        return None;
    }
    let mut name = identifier_text(first).into_owned();
    while let [".", part, tail @ ..] = rest {
        if !is_source_name(part) {
            return None;
        }
        name.push('.');
        name.push_str(&identifier_text(part));
        rest = tail;
    }
    Some((name, rest))
}

fn dropped_relations(mut tokens: &[&str], dialect: Dialect) -> Option<Vec<String>> {
    let multiple = !matches!(dialect, Dialect::Sqlite | Dialect::Access);
    let mode_allowed = matches!(dialect, Dialect::Generic | Dialect::PostgreSql | Dialect::MySql);
    let mut names = Vec::new();
    loop {
        if mode_allowed && tokens.first().is_some_and(|token| matches_any(token, &["CASCADE", "RESTRICT"])) {
            return None;
        }
        let (name, rest) = schema_relation_name(tokens)?;
        names.push(name);
        match rest {
            [] => return Some(names),
            [mode] if mode_allowed && matches_any(mode, &["CASCADE", "RESTRICT"]) => return Some(names),
            [",", tail @ ..] if multiple => tokens = tail,
            _ => return None,
        }
    }
}

// A partial ALTER can leave the completion catalog in an impossible state.
// Keep the original columns if any action is incomplete or unsupported.
fn alter_column_list(columns: &[String], actions: &[&str], dialect: Dialect) -> Option<Vec<String>> {
    if !matches!(dialect, Dialect::Generic | Dialect::SqlServer | Dialect::PostgreSql | Dialect::MySql) {
        return None;
    }
    let mut depth = 0_usize;
    let mut start = 0;
    let mut result = columns.to_vec();
    let mut inherited = None;
    for (index, token) in actions.iter().copied().chain(std::iter::once(",")).enumerate() {
        match token {
            "(" => depth += 1,
            ")" => depth = depth.checked_sub(1)?,
            "," if depth == 0 => {
                let part = &actions[start..index];
                let (&first, tail) = part.split_first()?;
                start = index + 1;
                let (add, mut field) = if matches_any(first, &["ADD", "DROP"]) {
                    if inherited.is_some() && dialect == Dialect::SqlServer { return None }
                    (first.eq_ignore_ascii_case("ADD"), tail)
                } else if matches!(dialect, Dialect::Generic | Dialect::SqlServer) {
                    (inherited?, part)
                } else {
                    return None;
                };
                if let [word, rest @ ..] = field && word.eq_ignore_ascii_case("COLUMN") {
                    field = rest;
                }
                inherited = Some(add);
                let (&column, tail) = field.split_first()?;
                if !is_source_name(column) || matches_any(column, &[
                    "CONSTRAINT", "PRIMARY", "UNIQUE", "CHECK", "FOREIGN", "KEY", "INDEX",
                    "PARTITION", "IF", "ALTER", "RENAME", "MODIFY", "CHANGE",
                ]) { return None }
                let name = identifier_text(column);
                let found = result.iter().position(|value| value.eq_ignore_ascii_case(&name));
                if add {
                    if found.is_some() || !is_source_name(tail.first()?) { return None }
                    result.push(name.into_owned());
                } else {
                    if !tail.is_empty() { return None }
                    result.remove(found?);
                }
            }
            _ => {}
        }
    }
    (depth == 0).then_some(result)
}

fn alter_table_schema(
    tables: &mut Cow<'_, TableSchema>,
    key: &str,
    action: &[&str],
    dialect: Dialect,
) {
    let Some((name, columns)) = tables.get(key) else { return };
    let Some((&verb, mut fields)) = action.split_first() else { return };
    if top_level_tokens(action.iter().copied()).any(|token| token == ",") {
        let Some(next) = alter_column_list(columns, action, dialect) else { return };
        let updated = (name.clone(), next);
        tables.to_mut().insert(key.to_owned(), updated);
        return;
    }
    let explicit_column = fields.first().is_some_and(|token| token.eq_ignore_ascii_case("COLUMN"));
    if explicit_column {
        fields = &fields[1..];
    }
    let rename = verb.eq_ignore_ascii_case("RENAME");
    if rename && matches!(dialect, Dialect::SqlServer | Dialect::Access) {
        return;
    }
    if rename && !explicit_column
        && let [to, next] = fields
        && to.eq_ignore_ascii_case("TO") && is_source_name(next)
    {
        let next = identifier_text(next);
        let name = name.rsplit_once('.').map_or_else(|| next.to_string(), |(schema, _)| format!("{schema}.{next}"));
        move_schema_relation(tables, key, name);
        return;
    }

    let add = verb.eq_ignore_ascii_case("ADD");
    let drop = verb.eq_ignore_ascii_case("DROP");
    if !explicit_column && drop && matches!(dialect, Dialect::Sqlite | Dialect::SqlServer | Dialect::Access) {
        return;
    }
    if matches!(dialect, Dialect::PostgreSql | Dialect::Generic) {
        if add && let [if_word, not, exists, tail @ ..] = fields
            && if_word.eq_ignore_ascii_case("IF") && not.eq_ignore_ascii_case("NOT")
            && exists.eq_ignore_ascii_case("EXISTS")
        {
            fields = tail;
        } else if drop && let [if_word, exists, tail @ ..] = fields
            && if_word.eq_ignore_ascii_case("IF") && exists.eq_ignore_ascii_case("EXISTS")
        {
            fields = tail;
        }
    }
    let Some((&column, tail)) = fields.split_first() else { return };
    if !is_source_name(column) || matches_any(column, &[
        "CONSTRAINT", "PRIMARY", "UNIQUE", "CHECK", "FOREIGN", "KEY", "INDEX", "PARTITION", "IF",
    ]) {
        return;
    }
    let column = identifier_text(column);
    let found = columns.iter().position(|existing| existing.eq_ignore_ascii_case(&column));
    let mut next = columns.clone();
    if add && found.is_none() && tail.first().is_some_and(|datatype| is_source_name(datatype))
        && !top_level_tokens(tail.iter().copied()).any(|token| token == ",")
    {
        next.push(column.into_owned());
    } else if drop && let Some(index) = found
        && (tail.is_empty() || matches!(tail, [mode] if matches_any(mode, &["CASCADE", "RESTRICT"])))
    {
        next.remove(index);
    } else if rename && let (Some(index), [to, name]) = (found, tail)
        && to.eq_ignore_ascii_case("TO") && is_source_name(name)
    {
        let name = identifier_text(name);
        if columns.iter().enumerate().any(|(other, column)| other != index && column.eq_ignore_ascii_case(&name)) {
            return;
        }
        next[index] = name.into_owned();
    } else {
        return;
    }
    let updated = (name.clone(), next);
    tables.to_mut().insert(key.to_owned(), updated);
}

fn move_schema_relation(
    tables: &mut Cow<'_, TableSchema>,
    key: &str,
    name: String,
) {
    let next = name.to_lowercase();
    if !tables.contains_key(&next)
        && let Some((_, columns)) = tables.get(key)
    {
        let columns = columns.clone();
        let tables = tables.to_mut();
        tables.remove(key);
        tables.insert(next, (name, columns));
    }
}

fn sql_server_variables(sql: &str, prefix: &str) -> Vec<(String, SuggestionKind)> {
    let mut tokens = sql_tokens(sql)
        .filter(|(_, token)| !token.starts_with("--") && !token.starts_with("/*"))
        .peekable();
    let mut variables = std::collections::BTreeMap::new();
    let mut declaring = false;
    let mut depth = 0usize;
    while let Some((position, token)) = tokens.next() {
        match token {
            "(" => depth += 1,
            ")" => depth = depth.saturating_sub(1),
            _ if depth != 0 => {}
            _ if sql_batch_end(sql, &position, token).is_some() => {
                declaring = false;
                variables.clear();
            }
            _ if token.eq_ignore_ascii_case("DECLARE") || token == "," && declaring => {
                declaring = true;
                if let Some((_, name)) = tokens.next_if(|(_, token)| is_sql_variable(token))
                    && starts_with_name(&name[1..], prefix)
                {
                    variables.insert(name.to_lowercase(), name.to_owned());
                }
            }
            ";" => declaring = false,
            _ if matches_any(token, STATEMENTS)
                || matches_any(token, &["BEGIN", "END", "SET", "PRINT", "RETURN"]) =>
            {
                declaring = false;
            }
            _ => {}
        }
    }
    variables
        .into_values()
        .map(|name| (name, SuggestionKind::Variable))
        .collect()
}

fn is_comment(token: &str) -> bool {
    token.starts_with("--") || token.starts_with("/*")
}

fn dialect_tokens(sql: &str, dialect: Dialect) -> Vec<&str> {
    let mut tokens = query_tokens(sql);
    strip_select_options(&mut tokens, dialect);
    tokens
}

fn query_tokens(sql: &str) -> Vec<&str> {
    sql_tokens(sql)
        .map(|(_, token)| token)
        .filter(|token| !is_comment(token))
        .collect()
}

fn query_arm(sql: &str, scope: Range<usize>, caret: usize) -> Range<usize> {
    let mut arm = scope.clone();
    let mut depth = 0usize;
    for (offset, token) in sql_tokens(&sql[scope.clone()]) {
        match token {
            "(" => depth += 1,
            ")" => depth = depth.saturating_sub(1),
            token if depth == 0 && matches_any(token, &["UNION", "EXCEPT", "INTERSECT"]) => {
                let start = scope.start + offset.start;
                if start >= caret {
                    arm.end = start;
                    break;
                }
                arm.start = scope.start + offset.end;
            }
            _ => {}
        }
    }
    arm
}

fn named_windows_at(sql: &str, caret: usize, dialect: Dialect) -> Option<(Vec<String>, bool)> {
    if !matches!(dialect, Dialect::Generic | Dialect::PostgreSql | Dialect::MySql | Dialect::Sqlite) {
        return None;
    }
    let mut prefix = query_tokens(&sql[..caret]);
    let copying = prefix.last() == Some(&"(");
    if copying {
        prefix.pop();
    }
    if !matches!(prefix.as_slice(), [.., ")", over] if over.eq_ignore_ascii_case("OVER")) {
        return None;
    }
    let (scope, _) = active_query(sql, caret);
    let arm = &sql[query_arm(sql, scope, caret)];
    let mut depth = 0usize;
    let start = sql_tokens(arm).find_map(|(range, token)| match token {
        "(" => {
            depth += 1;
            None
        }
        ")" => {
            depth = depth.saturating_sub(1);
            None
        }
        token if depth == 0 && token.eq_ignore_ascii_case("WINDOW") => Some(range.end),
        _ => None,
    });
    let definitions = start.map_or_else(Vec::new, |start| query_tokens(&arm[start..]));
    let mut remaining = definitions.as_slice();
    let mut names = BTreeSet::new();
    while let [name, keyword, tail @ ..] = remaining {
        if !is_source_name(name) || !keyword.eq_ignore_ascii_case("AS") {
            break;
        }
        let Some((body, rest)) = parenthesized(tail) else { break };
        if !copying || dialect == Dialect::MySql || !top_level_tokens(body.iter().copied()).any(|token| {
            matches_any(token, &["ROWS", "RANGE", "GROUPS"])
        }) {
            names.insert(identifier_text(name).into_owned());
        }
        let Some(rest) = rest.strip_prefix(&[","]) else { break };
        remaining = rest;
    }
    Some((names.into_iter().collect(), copying))
}

/// Find the SELECT or WITH body containing the caret while retaining the
/// completed common table expressions at each enclosing level.
fn active_query(sql: &str, caret: usize) -> (std::ops::Range<usize>, Vec<(usize, usize)>) {
    let mut tokens = sql_tokens(sql)
        .filter(|(_, token)| !token.starts_with("--") && !token.starts_with("/*"))
        .peekable();
    let mut parentheses = Vec::new();
    let mut enclosing = Vec::new();
    let mut end = sql.len();
    while let Some((offset, token)) = tokens.next() {
        if offset.start >= caret && enclosing.is_empty() {
            let mut start = 0;
            for query in parentheses.iter().copied().flatten() {
                enclosing.push((start, query));
                start = query;
            }
            if enclosing.is_empty() {
                return (0..end, enclosing);
            }
        }
        match token {
            "(" => parentheses.push(tokens.peek().and_then(|(start, token)| {
                matches_any(token, &["SELECT", "WITH", "VALUES"]).then_some(start.start)
            })),
            ")" => {
                let closed = parentheses.pop().flatten();
                if closed
                    .is_some_and(|start| enclosing.last().is_some_and(|&(_, query)| query == start))
                {
                    end = offset.start;
                    break;
                }
            }
            _ => {}
        }
    }
    if enclosing.is_empty() {
        let mut start = 0;
        for query in parentheses.into_iter().flatten() {
            enclosing.push((start, query));
            start = query;
        }
    }
    (
        enclosing.last().map_or(0, |&(_, query)| query)..end,
        enclosing,
    )
}

fn schema_names(
    sql: &str,
    head: &str,
    previous: Option<&str>,
    prefix: &str,
    tables: &TableSchema,
    local: &mut TableSchema,
    dialect: Dialect,
) -> Vec<(String, SuggestionKind)> {
    let projection_tokens = |source| dialect_tokens(source, dialect);
    let query = projection_tokens(sql);
    cte_schema(&query, tables, local);
    let merge = merge_query(&query) && dialect.allows("MERGE");
    if previous.is_some_and(|word| {
        matches_any(word, &["FROM", "JOIN", "INTO", "UPDATE"])
            || merge && matches_any(word, &["MERGE", "USING", "ONLY"])
    }) {
        return local
            .values()
            .chain(
                tables
                    .iter()
                    .filter(|(name, _)| !local.contains_key(*name))
                    .map(|(_, table)| table),
            )
            .filter(|(name, _)| starts_with_name(name, prefix))
            .map(|(name, _)| (identifier(name, dialect), SuggestionKind::Query))
            .collect();
    }
    let sources = if dml_returning_clause(&projection_tokens(head)).is_some() {
        returning_sources(&query, tables, local, dialect, 0)
    } else {
        None
    };
    let candidates: std::collections::BTreeSet<_> = sources.unwrap_or_else(|| query_sources(&query, tables, local, 0))
        .into_iter()
        .flat_map(|(_, columns)| {
            columns
                .iter()
                .filter(|name| starts_with_name(name, prefix))
                .map(|name| identifier(name, dialect))
                .collect::<Vec<_>>()
        })
        .collect();
    candidates
        .into_iter()
        .map(|name| (name, SuggestionKind::Column))
        .collect()
}

fn destination_columns(head: &str, tables: &TableSchema) -> Option<Vec<String>> {
    let tokens = query_tokens(head);
    let (insert, target) = match tokens.as_slice() {
        [insert, into, target @ ..]
            if insert.eq_ignore_ascii_case("INSERT") && into.eq_ignore_ascii_case("INTO") =>
        {
            (true, target)
        }
        [update, target @ ..] if update.eq_ignore_ascii_case("UPDATE") => (false, target),
        _ => return None,
    };
    let (&table, mut tail) = target.split_first()?;
    if !is_source_name(table) {
        return None;
    }
    let mut parts = vec![identifier_text(table).to_lowercase()];
    while let [".", part, remaining @ ..] = tail {
        if !is_source_name(part) {
            return None;
        }
        parts.push(identifier_text(part).to_lowercase());
        tail = remaining;
    }

    let used = if insert {
        insert_columns_already_listed(tail)?
    } else {
        update_columns_already_assigned(tail)?
    };
    let columns = tables
        .get(&parts.join("."))
        .or_else(|| tables.get(parts.last().unwrap()));
    if !insert && columns.is_none() {
        return None;
    }
    Some(
        columns
            .into_iter()
            .flat_map(|(_, columns)| columns)
            .filter(|column| !used.contains(&column.to_lowercase()))
            .cloned()
            .collect(),
    )
}

fn insert_columns_already_listed(tail: &[&str]) -> Option<std::collections::BTreeSet<String>> {
    let ["(", selected @ ..] = tail else {
        return None;
    };
    let mut entries = selected.chunks_exact(2);
    let mut used = std::collections::BTreeSet::new();
    for entry in &mut entries {
        if !is_source_name(entry[0]) || entry[1] != "," {
            return None;
        }
        used.insert(identifier_text(entry[0]).to_lowercase());
    }
    entries.remainder().is_empty().then_some(used)
}

fn update_columns_already_assigned(tail: &[&str]) -> Option<std::collections::BTreeSet<String>> {
    let tail = take_source_alias(tail).map_or(tail, |(_, rest)| rest);
    let [set, assigned @ ..] = tail else {
        return None;
    };
    if !set.eq_ignore_ascii_case("SET") {
        return None;
    }
    let assigned: Vec<_> = top_level_tokens(assigned.iter().copied()).collect();
    if assigned.is_empty() {
        return Some(std::collections::BTreeSet::new());
    }
    if assigned.last() != Some(&",")
        || assigned.iter().any(|token| {
            matches_any(
                token,
                &["WHERE", "FROM", "RETURNING", "OUTPUT", "ORDER", "LIMIT"],
            )
        })
    {
        return None;
    }
    assigned[..assigned.len() - 1]
        .split(|token| *token == ",")
        .map(|assignment| match assignment {
            [column, "=", _, ..] if is_source_name(column) => {
                Some(identifier_text(column).to_lowercase())
            }
            _ => None,
        })
        .collect()
}

/// A USING list can only contain names shared by the two join operands.
fn using_columns(
    head: &str,
    prefix: &str,
    tables: &TableSchema,
    local: &mut TableSchema,
    dialect: Dialect,
) -> Option<Vec<(String, SuggestionKind)>> {
    let query = query_tokens(head);
    let using = query
        .windows(2)
        .rposition(|pair| pair[0].eq_ignore_ascii_case("USING") && pair[1] == "(")?;
    let (joined, list) = (&query[..using], &query[using + 2..]);
    if !top_level_tokens(joined.iter().copied()).any(|token| token.eq_ignore_ascii_case("JOIN"))
        || !list
            .chunks(2)
            .all(|pair| matches!(pair, [name, ","] if is_source_name(name)))
    {
        return None;
    }
    let used = list.iter().step_by(2).map(|token| identifier_text(token));
    cte_schema(joined, tables, local);
    let sources = query_sources(joined, tables, local, 0);
    let ((_, right), left) = sources.split_last()?;
    let left: std::collections::BTreeSet<_> = left
        .iter()
        .flat_map(|(_, columns)| columns.iter().map(|column| column.to_lowercase()))
        .collect();
    let used: std::collections::BTreeSet<_> = used.map(|name| name.to_lowercase()).collect();
    Some(
        right
            .iter()
            .filter(|name| {
                let key = name.to_lowercase();
                left.contains(&key) && !used.contains(&key) && starts_with_name(name, prefix)
            })
            .map(|name| identifier(name, dialect))
            .collect::<std::collections::BTreeSet<_>>()
            .into_iter()
            .map(|name| (name, SuggestionKind::Column))
            .collect(),
    )
}

fn qualified_columns(
    sql: &str,
    scope: std::ops::Range<usize>,
    enclosing: &[(usize, usize)],
    caret: usize,
    qualifier: &str,
    tables: &TableSchema,
    dialect: Dialect,
) -> Vec<String> {
    let projection_tokens = |source| dialect_tokens(source, dialect);
    let qualifier = identifier_text(qualifier).to_lowercase();
    let mut local = TableSchema::new();
    let mut columns = None;
    let lookup = |query: &[&str], local: &TableSchema| {
        query_sources(query, tables, local, 0)
            .into_iter()
            .find(|(name, _)| name.to_lowercase() == qualifier)
            .map(|(_, columns)| columns.into_owned())
    };
    for &(parent, child) in enclosing {
        let mut head = projection_tokens(&sql[parent..child]);
        cte_schema_at(
            &head,
            &projection_tokens(&sql[child..caret]),
            dialect == Dialect::SqlServer,
            tables,
            &mut local,
        );
        head.pop(); // Opening parenthesis of this child query.
        columns = match head.last() {
            Some(word) if matches_any(word, &["LATERAL", "APPLY"]) => {
                head.pop();
                lookup(&head, &local).or(columns)
            }
            _ if independent_subquery(&head) => None,
            _ => {
                let parent_query = projection_tokens(&sql[parent..]);
                let end = parent_query_end(&parent_query);
                lookup(&parent_query[..end], &local).or(columns)
            }
        };
    }
    let query = projection_tokens(&sql[scope.clone()]);
    cte_schema(&query, tables, &mut local);
    if qualifier == "excluded"
        && matches!(dialect, Dialect::PostgreSql | Dialect::Sqlite)
        && in_upsert_update(&sql[scope.start..caret])
    {
        return query_sources(&query, tables, &local, 0)
            .into_iter()
            .next()
            .map_or_else(Vec::new, |(_, columns)| columns.into_owned());
    }
    let scope_head = sql.get(scope.start..caret).unwrap_or("");
    let returning = dml_returning_clause(&projection_tokens(scope_head)).is_some();
    let selection = if returning { scope } else { query_arm(sql, scope, caret) };
    let arm = projection_tokens(&sql[selection.clone()]);
    if dialect == Dialect::SqlServer
        && let Some(columns) = sql_server_output_columns(
            &sql[selection.start..caret],
            &arm,
            &qualifier,
            tables,
            &local,
        )
    {
        return columns;
    }
    if returning && let Some(sources) = returning_sources(&arm, tables, &local, dialect, 0)
    {
        return sources.into_iter()
            .find(|(name, _)| name.eq_ignore_ascii_case(&qualifier))
            .map(|(_, columns)| columns.into_owned()).or(columns).unwrap_or_default();
    }
    lookup(&arm, &local).or(columns).unwrap_or_default()
}

fn in_upsert_update(head: &str) -> bool {
    let tokens = outer_tokens(head);
    let Some(statement) = tokens
        .iter()
        .find(|word| matches_any(word, &["INSERT", "SELECT", "UPDATE", "DELETE", "MERGE"]))
    else {
        return false;
    };
    if !statement.eq_ignore_ascii_case("INSERT") {
        return false;
    }
    let Some(conflict) = tokens.windows(2).rposition(|pair| {
        pair[0].eq_ignore_ascii_case("ON") && pair[1].eq_ignore_ascii_case("CONFLICT")
    }) else {
        return false;
    };
    let action = &tokens[conflict + 2..];
    action.windows(3).any(|words| {
        words[0].eq_ignore_ascii_case("DO")
            && words[1].eq_ignore_ascii_case("UPDATE")
            && words[2].eq_ignore_ascii_case("SET")
    }) && !action
        .iter()
        .any(|word| word.eq_ignore_ascii_case("RETURNING"))
}

fn dml_returning_clause<'sql>(tokens: &[&'sql str]) -> Option<(&'sql str, usize)> {
    let kind = main_statement(top_level_tokens(tokens.iter().copied()))?;
    if !matches_any(kind, &["INSERT", "UPDATE", "DELETE"]) {
        return None;
    }
    let mut depth = 0usize;
    let returning = tokens.iter().position(|&token| match token {
        "(" => { depth += 1; false }
        ")" => { depth = depth.saturating_sub(1); false }
        _ => depth == 0 && token.eq_ignore_ascii_case("RETURNING"),
    })?;
    Some((kind, returning))
}

fn returning_sources<'sql, 'schema>(
    query: &[&'sql str], tables: &'schema TableSchema, local: &'schema TableSchema, dialect: Dialect,
    depth: usize,
) -> Option<Vec<(Cow<'sql, str>, Cow<'schema, [String]>)>> {
    if !matches!(dialect, Dialect::Generic | Dialect::PostgreSql | Dialect::Sqlite) {
        return None;
    }
    let (kind, returning) = dml_returning_clause(query)?;
    let head = &query[..returning];
    let mut sources = query_sources(head, tables, local, depth);
    if dialect == Dialect::Sqlite || kind.eq_ignore_ascii_case("INSERT") {
        sources.truncate(1);
    }
    if dialect == Dialect::Sqlite && let Some((name, _)) = sources.first_mut() {
        let outer: Vec<_> = top_level_tokens(head.iter().copied()).collect();
        let start = outer.iter().position(|word| word.eq_ignore_ascii_case(kind))?;
        let mut target = &outer[start + 1..];
        if let [or, _, tail @ ..] = target && or.eq_ignore_ascii_case("OR") {
            target = tail;
        }
        if let [marker, tail @ ..] = target && matches_any(marker, &["INTO", "FROM"]) {
            target = tail;
        }
        if let Some((_, tail)) = schema_relation_name(target) {
            // SQLite resolves RETURNING through the table's name, including
            // when UPDATE's other clauses refer to the same table by its alias.
            *name = identifier_text(target[target.len() - tail.len() - 1]);
        }
    }
    Some(sources)
}

fn sql_server_output_columns(
    head: &str,
    arm: &[&str],
    qualifier: &str,
    tables: &TableSchema,
    local: &TableSchema,
) -> Option<Vec<String>> {
    if !matches!(qualifier, "inserted" | "deleted") {
        return None;
    }
    let outer = outer_tokens(head);
    let command = outer
        .iter()
        .position(|word| matches_any(word, &["INSERT", "UPDATE", "DELETE", "SELECT", "MERGE"]))?;
    let kind = outer[command];
    if kind.eq_ignore_ascii_case("SELECT") {
        return None;
    }
    let mut target = &outer[command + 1..];
    if let [top, "(", ")", tail @ ..] = target
        && top.eq_ignore_ascii_case("TOP")
    {
        target = tail;
        if target
            .first()
            .is_some_and(|word| word.eq_ignore_ascii_case("PERCENT"))
        {
            target = &target[1..];
        }
    }
    if target
        .first()
        .is_some_and(|word| matches_any(word, &["INTO", "FROM"]))
    {
        target = &target[1..];
    }
    let (&first, mut tail) = target.split_first()?;
    if !is_source_name(first) {
        return None;
    }
    let mut name = vec![identifier_text(first).to_lowercase()];
    while let [".", part, remaining @ ..] = tail {
        if !is_source_name(part) {
            break;
        }
        name.push(identifier_text(part).to_lowercase());
        tail = remaining;
    }
    if !in_output_clause(tail) {
        return None;
    }
    if kind.eq_ignore_ascii_case("INSERT") && qualifier == "deleted"
        || kind.eq_ignore_ascii_case("DELETE") && qualifier == "inserted"
    {
        return Some(Vec::new());
    }
    if let [alias] = name.as_slice() {
        let sources = query_sources(arm, tables, local, 0);
        for (source, columns) in sources.into_iter().rev() {
            if source.eq_ignore_ascii_case(alias) && !columns.is_empty() {
                return Some(columns.into_owned());
            }
        }
        return Some(
            local
                .get(alias)
                .or_else(|| tables.get(alias))
                .map_or_else(Vec::new, |(_, columns)| columns.clone()),
        );
    }
    Some(
        tables
            .get(&name.join("."))
            .or_else(|| tables.get(name.last().unwrap()))
            .map_or_else(Vec::new, |(_, columns)| columns.clone()),
    )
}

fn parent_query_end(query: &[&str]) -> usize {
    let mut depth = 0;
    for (index, &token) in query.iter().enumerate() {
        match token {
            "(" => depth += 1,
            ")" if depth == 0 => return index,
            ")" => depth -= 1,
            _ => {}
        }
    }
    query.len()
}

fn independent_subquery(head: &[&str]) -> bool {
    if head
        .last()
        .is_some_and(|word| matches_any(word, &["FROM", "JOIN", "AS", "MATERIALIZED"]))
    {
        return true;
    }
    if head.last() != Some(&",") {
        return false;
    }
    let mut depth = 0;
    for &token in head[..head.len() - 1].iter().rev() {
        match token {
            ")" => depth += 1,
            "(" if depth == 0 => return false,
            "(" => depth -= 1,
            _ if depth == 0 && matches_any(token, &["FROM", "JOIN"]) => return true,
            _ if depth == 0 && matches_any(token, &["SELECT", "WHERE", "ON", "BY"]) => {
                return false;
            }
            _ => {}
        }
    }
    false
}

fn main_statement<'a>(outer: impl Iterator<Item = &'a str>) -> Option<&'a str> {
    outer.into_iter().find(|word| matches_any(word, &["SELECT", "INSERT", "UPDATE", "DELETE", "MERGE"]))
}

fn merge_query(tokens: &[&str]) -> bool {
    main_statement(top_level_tokens(tokens.iter().copied()))
        .is_some_and(|word| word.eq_ignore_ascii_case("MERGE"))
}

fn table_schema_prefix(head: &str, dialect: Dialect) -> Option<String> {
    let tokens = outer_tokens(head);
    let statement = main_statement(tokens.iter().copied())?;
    let merge = statement.eq_ignore_ascii_case("MERGE") && dialect.allows("MERGE");
    let mut end = tokens.len();
    let mut schema = Vec::new();
    while let [.., name, "."] = &tokens[..end] {
        let unquoted = identifier_text(name);
        if unquoted == *name && !is_identifier(name) {
            return None;
        }
        schema.push(unquoted);
        end -= 2;
    }
    if schema.is_empty() {
        return None;
    }
    let mut syntax = &tokens[..end];
    if syntax.last().is_some_and(|word| word.eq_ignore_ascii_case("ONLY")) {
        syntax = &syntax[..syntax.len() - 1];
    }
    let relation = syntax.last().is_some_and(|word| {
        matches_any(word, &["FROM", "JOIN"])
            || word.eq_ignore_ascii_case("INTO")
                && (merge || statement.eq_ignore_ascii_case("INSERT"))
            || word.eq_ignore_ascii_case("UPDATE")
                && statement.eq_ignore_ascii_case("UPDATE")
    });
    if !(relation || merge && merge_schema_prefix(head)) {
        return None;
    }
    schema.reverse();
    Some(schema.join("."))
}

fn schema_tables<'a>(
    tables: &'a TableSchema,
    schema: &'a str,
    prefix: &'a str,
) -> impl Iterator<Item = &'a str> {
    tables.values()
        .filter_map(|(name, _)| name.rsplit_once('.'))
        .filter(|(namespace, name)| {
            namespace.eq_ignore_ascii_case(schema) && starts_with_name(name, prefix)
        })
        .map(|(_, name)| name)
}

fn merge_schema_prefix(head: &str) -> bool {
    let tokens = outer_tokens(head);
    if !merge_query(&tokens) {
        return false;
    }
    let Some(marker) = tokens.iter().rposition(|word| {
        matches_any(word, &["MERGE", "INTO", "USING", "ON", "WHEN", "OUTPUT", "RETURNING"])
    }) else {
        return false;
    };
    matches_any(tokens[marker], &["MERGE", "INTO", "USING"])
        && matches!(&tokens[marker + 1..], [_, "."] | [_, _, "."])
}


fn in_output_clause(tokens: &[&str]) -> bool {
    tokens.iter().rposition(|word| {
        matches_any(word, &["OUTPUT", "INTO", "WHERE", "FROM", "VALUES", "SELECT", "OPTION"])
    }).is_some_and(|marker| tokens[marker].eq_ignore_ascii_case("OUTPUT") && tokens.get(marker + 1) != Some(&"="))
}

fn query_sources<'q, 't>(
    query: &[&'q str],
    tables: &'t TableSchema,
    local: &'t TableSchema,
    depth: usize,
) -> Vec<(Cow<'q, str>, Cow<'t, [String]>)> {
    const MAX_QUERY_DEPTH: usize = 16;
    let mut sources = Vec::new();
    let mut rest = query;
    let mut from_clause = false;
    let mut merge = merge_query(query);
    let mut merge_using = false;
    let mut delete_using = main_statement(top_level_tokens(query.iter().copied()))
        .is_some_and(|kind| kind.eq_ignore_ascii_case("DELETE"));
    while let Some((token, tail)) = rest.split_first() {
        if *token == "(" {
            let Some((_, next)) = parenthesized(rest) else {
                break;
            };
            rest = next;
            continue;
        }
        rest = tail;
        if token.eq_ignore_ascii_case("FROM") {
            from_clause = true;
        } else if matches_any(
            token,
            &[
                "WHERE",
                "GROUP",
                "HAVING",
                "ORDER",
                "LIMIT",
                "UNION",
                "EXCEPT",
                "INTERSECT",
                "RETURNING",
            ],
        ) {
            from_clause = false;
        }
        let merge_operand = merge && token.eq_ignore_ascii_case("MERGE")
            || merge_using && token.eq_ignore_ascii_case("USING");
        if merge && token.eq_ignore_ascii_case("MERGE") {
            merge = false;
            merge_using = true;
            if rest.first().is_some_and(|word| word.eq_ignore_ascii_case("TOP"))
                && let Some((_, after)) = parenthesized(&rest[1..])
            {
                rest = after;
            }
            if rest.first().is_some_and(|word| word.eq_ignore_ascii_case("PERCENT")) {
                rest = &rest[1..];
            }
            if rest.first().is_some_and(|word| word.eq_ignore_ascii_case("INTO")) {
                rest = &rest[1..];
            }
        } else if merge_using && token.eq_ignore_ascii_case("USING") {
            merge_using = false;
        } else if delete_using && token.eq_ignore_ascii_case("USING") {
            delete_using = false;
        } else if !(matches_any(token, &["FROM", "JOIN", "APPLY", "UPDATE", "INTO"])
            || from_clause && *token == ",")
        {
            continue;
        }
        if token.eq_ignore_ascii_case("UPDATE")
            && let [or, _, next @ ..] = rest && or.eq_ignore_ascii_case("OR")
        {
            rest = next;
        }
        if rest.first().is_some_and(|word| matches_any(word, &["LATERAL", "ONLY"])) {
            rest = &rest[1..];
        }
        let (name, columns) = if rest.first() == Some(&"(") {
            let Some((body, next)) = parenthesized(rest) else {
                break;
            };
            rest = next;
            let Some((alias, aliases)) = take_source_alias(rest) else {
                continue;
            };
            let projection = if depth < MAX_QUERY_DEPTH {
                projection_names(body, tables, local, depth + 1)
            } else {
                Vec::new()
            };
            (
                alias,
                rename_source_columns(Cow::Owned(projection), aliases),
            )
        } else {
            let Some((&first, mut next)) = rest.split_first() else {
                break;
            };
            if !is_source_name(first) {
                continue;
            }
            let mut last = identifier_text(first);
            let mut names = vec![last.to_lowercase()];
            while let [".", name, tail @ ..] = next {
                if !is_source_name(name) {
                    break;
                }
                last = identifier_text(name);
                names.push(last.to_lowercase());
                next = tail;
            }
            rest = next;
            if merge_operand && rest.first() == Some(&"*") {
                rest = &rest[1..];
            }
            let lookup = names.last().unwrap();
            let table = if names.len() == 1 {
                local.get(lookup).or_else(|| tables.get(lookup))
            } else {
                tables.get(&names.join(".")).or_else(|| tables.get(lookup))
            };
            let columns = table.map_or(&[][..], |(_, columns)| columns.as_slice());
            match take_source_alias(rest) {
                Some((alias, aliases)) => (
                    alias,
                    rename_source_columns(Cow::Borrowed(columns), aliases),
                ),
                None => (last, Cow::Borrowed(columns)),
            }
        };
        sources.push((name, columns));
    }
    sources
}

fn rename_source_columns<'a>(columns: Cow<'a, [String]>, tokens: &[&str]) -> Cow<'a, [String]> {
    let Some((aliases, _)) = parenthesized(tokens) else {
        return columns;
    };
    let Some(mut names) = aliases
        .split(|token| *token == ",")
        .map(|alias| match alias {
            [name] if is_source_name(name) => Some(identifier_text(name).into_owned()),
            _ => None,
        })
        .collect::<Option<Vec<_>>>()
    else {
        return columns;
    };
    names.extend(columns.iter().skip(names.len()).cloned());
    Cow::Owned(names)
}

fn take_source_alias<'a, 's>(tokens: &'a [&'s str]) -> Option<(Cow<'s, str>, &'a [&'s str])> {
    let tokens = if tokens
        .first()
        .is_some_and(|token| token.eq_ignore_ascii_case("AS"))
    {
        &tokens[1..]
    } else {
        tokens
    };
    let (&alias, tail) = tokens.split_first()?;
    is_source_name(alias).then(|| (identifier_text(alias), tail))
}

fn parenthesized<'a, 's>(tokens: &'a [&'s str]) -> Option<(&'a [&'s str], &'a [&'s str])> {
    let tokens = tokens.strip_prefix(&["("])?;
    let mut depth = 0usize;
    for (index, token) in tokens.iter().enumerate() {
        match *token {
            "(" => depth += 1,
            ")" if depth == 0 => return Some((&tokens[..index], &tokens[index + 1..])),
            ")" => depth -= 1,
            _ => {}
        }
    }
    None
}

fn is_source_name(token: &str) -> bool {
    let name = identifier_text(token);
    if name != token {
        !name.is_empty()
    } else {
        is_identifier(&name) || is_temp_table(&name) || is_sql_variable(&name)
    }
}

const MAX_PROJECTED_COLUMNS: usize = 16_384;

fn projection_names(
    tokens: &[&str],
    tables: &TableSchema,
    local: &TableSchema,
    depth: usize,
) -> Vec<String> {
    if let Some((_, returning)) = dml_returning_clause(tokens) {
        let projection: Vec<_> = top_level_tokens(tokens[returning + 1..].iter().copied()).collect();
        return projected_columns(&projection, true, || {
            returning_sources(tokens, tables, local, Dialect::PostgreSql, depth).unwrap_or_default()
        });
    }
    if !tokens
        .first()
        .is_some_and(|token| matches_any(token, &["SELECT", "WITH", "ALL", "DISTINCT"]))
    {
        return Vec::new();
    }
    let mut outer = top_level_tokens(tokens.iter().copied());
    if !outer.any(|token| token.eq_ignore_ascii_case("SELECT")) {
        return Vec::new();
    }
    let mut projection_tokens = outer.peekable();
    let distinct = projection_tokens.next_if(|token| matches_any(token, &["DISTINCT", "ALL"]));
    if distinct.is_some_and(|word| word.eq_ignore_ascii_case("DISTINCT"))
        && projection_tokens.next_if(|word| word.eq_ignore_ascii_case("ON")).is_some()
    {
        if projection_tokens.next() != Some("(") || projection_tokens.next() != Some(")") {
            return Vec::new();
        }
    }
    if projection_tokens.next_if(|word| word.eq_ignore_ascii_case("TOP")).is_some() {
        match projection_tokens.next() {
            Some("(") if projection_tokens.next() == Some(")") => {}
            Some(count) if count.bytes().all(|byte| byte.is_ascii_digit()) => {}
            _ => return Vec::new(),
        }
        projection_tokens.next_if(|word| word.eq_ignore_ascii_case("PERCENT"));
        if projection_tokens.next_if(|word| word.eq_ignore_ascii_case("WITH")).is_some()
            && projection_tokens.next_if(|word| word.eq_ignore_ascii_case("TIES")).is_none()
        {
            return Vec::new();
        }
    }
    let projection: Vec<_> = projection_tokens
        .take_while(|token| {
            !matches_any(
                token,
                &[
                    "FROM",
                    "INTO",
                    "WHERE",
                    "GROUP",
                    "HAVING",
                    "UNION",
                    "EXCEPT",
                    "INTERSECT",
                    "ORDER",
                ],
            )
        })
        .collect();
    projected_columns(&projection, false, || query_sources(tokens, tables, local, depth))
}

fn projected_columns<'sql, 'schema>(
    projection: &[&str],
    wildcard_target_only: bool,
    resolve_sources: impl FnOnce() -> Vec<(Cow<'sql, str>, Cow<'schema, [String]>)>,
) -> Vec<String> {
    let mut columns = Vec::new();
    let mut sources = None;
    let mut resolve_sources = Some(resolve_sources);
    for expression in projection.split(|token| *token == ",") {
        let wildcard = match expression {
            ["*"] => Some(None),
            [alias, ".", "*"] if is_source_name(alias) => Some(Some(identifier_text(alias))),
            _ => None,
        };
        if let Some(alias) = wildcard {
            let sources = sources.get_or_insert_with(|| resolve_sources.take().unwrap()());
            let count = if wildcard_target_only && alias.is_none() { 1 } else { sources.len() };
            for (name, names) in sources.iter().take(count) {
                if alias
                    .as_ref()
                    .is_none_or(|alias| alias.to_lowercase() == name.to_lowercase())
                {
                    if names.len() > MAX_PROJECTED_COLUMNS - columns.len() {
                        return Vec::new();
                    }
                    columns.extend(names.iter().cloned());
                }
            }
            continue;
        }

        if let Some(name) = projected_source_name(expression) {
            if columns.len() == MAX_PROJECTED_COLUMNS {
                return Vec::new();
            }
            columns.push(identifier_text(name).into_owned());
        }
    }
    columns
}

fn projected_source_name<'sql>(expression: &[&'sql str]) -> Option<&'sql str> {
    let (&name, before) = expression.split_last()?;
    // A modifier has already been consumed at the SELECT boundary. Keep
    // DISTINCTROW when it occupies a column slot in a different dialect.
    if name.eq_ignore_ascii_case("DISTINCTROW")
        && (before.is_empty() || matches!(before, [path @ .., "."] if identifier_path(path)))
    {
        return Some(name);
    }
    if !is_source_name(name) {
        return None;
    }
    if identifier_path(expression) || matches!(before, [body @ .., keyword] if !body.is_empty() && keyword.eq_ignore_ascii_case("AS")) {
        return Some(name);
    }
    // A bare alias has to follow a complete expression. A trailing operator,
    // qualification dot or type/collation modifier does not introduce a name.
    let complete = matches!(before, [first, .., last] if first.eq_ignore_ascii_case("CASE") && last.eq_ignore_ascii_case("END"))
        || before.split(|token| matches!(*token, "+" | "-" | "*" | "/" | "%" | "^"))
            .all(|part| {
                identifier_path(part)
                    || matches!(part, [literal] if literal.starts_with('\'') || literal.parse::<f64>().is_ok()
                        || matches_any(literal, &["NULL", "TRUE", "FALSE"]))
                    || matches!(part, [whole, ".", fraction] if whole.parse::<u64>().is_ok() && fraction.parse::<u64>().is_ok())
                    || matches!(part, [.., "(", ")"])
            });
    complete.then_some(name)
}

fn identifier_path(tokens: &[&str]) -> bool {
    tokens.split_last().is_some_and(|(&last, qualifiers)| {
        is_source_name(last)
            && qualifiers.len().is_multiple_of(2)
            && qualifiers.chunks_exact(2).all(|pair| is_source_name(pair[0]) && pair[1] == ".")
    })
}

fn cte_schema(tokens: &[&str], tables: &TableSchema, result: &mut TableSchema) {
    cte_schema_at(tokens, &[], false, tables, result);
}

fn anchor_query<'a, 's>(body: &'a [&'s str]) -> Option<&'a [&'s str]> {
    let mut depth = 0usize;
    for (index, token) in body.iter().enumerate() {
        match *token {
            "(" => depth += 1,
            ")" => depth = depth.saturating_sub(1),
            token if depth == 0 && token.eq_ignore_ascii_case("UNION") => {
                return Some(&body[..index]);
            }
            _ => {}
        }
    }
    None
}

fn recursive_cte_outputs<'tokens, 'sql>(
    mut tail: &'tokens [&'sql str],
    columns: &mut Vec<String>,
) -> &'tokens [&'sql str] {
    fn set_column<'tokens, 'sql>(
        mut input: &'tokens [&'sql str],
    ) -> Option<(&'sql str, &'tokens [&'sql str])> {
        while let [column, rest @ ..] = input {
            if !is_source_name(column) {
                return None;
            }
            match rest {
                [",", rest @ ..] => input = rest,
                [set, name, rest @ ..] if set.eq_ignore_ascii_case("SET") && is_source_name(name) => {
                    return Some((name, rest));
                }
                _ => return None,
            }
        }
        None
    }

    let mut append = |name| {
        if columns.len() < MAX_PROJECTED_COLUMNS {
            columns.push(identifier_text(name).into_owned());
        }
    };
    if let [search, mode, first, by, list @ ..] = tail
        && search.eq_ignore_ascii_case("SEARCH")
        && (mode.eq_ignore_ascii_case("BREADTH") || mode.eq_ignore_ascii_case("DEPTH"))
        && first.eq_ignore_ascii_case("FIRST")
        && by.eq_ignore_ascii_case("BY")
        && let Some((name, rest)) = set_column(list)
    {
        append(name);
        tail = rest;
    }
    if let [cycle, list @ ..] = tail
        && cycle.eq_ignore_ascii_case("CYCLE")
        && let Some((mark, mut rest)) = set_column(list)
    {
        if rest.first().is_some_and(|token| token.eq_ignore_ascii_case("TO")) {
            let mut depth = 0usize;
            let mut has_default = false;
            for (index, token) in rest.iter().copied().enumerate().skip(1) {
                match token {
                    "(" => depth += 1,
                    ")" if depth == 0 => break,
                    ")" => depth -= 1,
                    "," | ";" if depth == 0 => break,
                    token if depth == 0 && token.eq_ignore_ascii_case("DEFAULT") => has_default = true,
                    token if depth == 0 && has_default && token.eq_ignore_ascii_case("USING") => {
                        rest = &rest[index..];
                        break;
                    }
                    _ => {}
                }
            }
        }
        if let [using, path, rest @ ..] = rest
            && using.eq_ignore_ascii_case("USING")
            && is_source_name(path)
        {
            append(mark);
            append(path);
            tail = rest;
        }
    }
    tail
}

fn cte_schema_at(
    tokens: &[&str],
    active_body: &[&str],
    implicit_recursive: bool,
    tables: &TableSchema,
    result: &mut TableSchema,
) {
    let Some((with, mut ctes)) = tokens.split_first() else {
        return;
    };
    if !with.eq_ignore_ascii_case("WITH") {
        return;
    }
    let explicit_recursive = ctes
        .first()
        .is_some_and(|word| word.eq_ignore_ascii_case("RECURSIVE"));
    if explicit_recursive {
        ctes = &ctes[1..];
    }
    while let Some((&name, mut rest)) = ctes.split_first() {
        if !is_source_name(name) {
            break;
        }
        let names = if rest.starts_with(&["("]) {
            let Some((columns, remaining)) = parenthesized(rest) else {
                break;
            };
            rest = remaining;
            Some(
                columns
                    .split(|token| *token == ",")
                    .filter_map(|column| match column {
                        [name] if is_source_name(name) => Some(identifier_text(name).into_owned()),
                        _ => None,
                    })
                    .collect(),
            )
        } else {
            None
        };
        let Some((&as_word, mut rest)) = rest.split_first() else {
            break;
        };
        if !as_word.eq_ignore_ascii_case("AS") {
            break;
        }
        if rest
            .first()
            .is_some_and(|word| word.eq_ignore_ascii_case("NOT"))
            && rest
                .get(1)
                .is_some_and(|word| word.eq_ignore_ascii_case("MATERIALIZED"))
        {
            rest = &rest[2..];
        } else if rest
            .first()
            .is_some_and(|word| word.eq_ignore_ascii_case("MATERIALIZED"))
        {
            rest = &rest[1..];
        }
        let Some((query, tail)) = parenthesized(rest) else {
            if rest == ["("]
                && (explicit_recursive || implicit_recursive)
                && let Some(anchor) = anchor_query(active_body)
            {
                let name = identifier_text(name);
                let columns = names.unwrap_or_else(|| projection_names(anchor, tables, result, 0));
                result.insert(name.to_lowercase(), (name.into_owned(), columns));
            }
            break;
        };
        let name = identifier_text(name);
        let mut columns = names.unwrap_or_else(|| projection_names(query, tables, result, 0));
        let tail = if explicit_recursive && anchor_query(query).is_some() {
            recursive_cte_outputs(tail, &mut columns)
        } else {
            tail
        };
        result.insert(name.to_lowercase(), (name.into_owned(), columns));
        let Some(tail) = tail.strip_prefix(&[","]) else {
            break;
        };
        ctes = tail;
    }
}

fn identifier_text(token: &str) -> Cow<'_, str> {
    let (open, close, escaped, character) = match token.as_bytes() {
        [b'[', ..] => ("[", "]", "]]", "]"),
        [b'`', ..] => ("`", "`", "``", "`"),
        [b'"', b'"', ..] => ("\"\"", "\"\"", "\"\"\"\"", "\""),
        [b'"', ..] => ("\"", "\"", "\"\"", "\""),
        _ => return Cow::Borrowed(token),
    };
    if let Some(body) = token
        .strip_prefix(open)
        .and_then(|body| body.strip_suffix(close))
    {
        if body.contains(escaped) {
            return Cow::Owned(body.replace(escaped, character));
        }
        return Cow::Borrowed(body);
    }
    Cow::Borrowed(token)
}

fn is_identifier(name: &str) -> bool {
    name.chars()
        .next()
        .is_some_and(|ch| ch.is_alphabetic() || ch == '_')
        && name.chars().all(word_char)
        && !keyword(name)
}

fn temp_table_suffix(name: &str) -> Option<&str> {
    let name = name.strip_prefix('#')?;
    let name = name.strip_prefix('#').unwrap_or(name);
    name.starts_with(|ch: char| ch.is_alphabetic() || ch == '_').then_some(name)
}

fn is_temp_table(name: &str) -> bool {
    temp_table_suffix(name).is_some_and(|name| name.chars().all(word_char))
}

fn sql_variable_suffix(name: &str) -> Option<&str> {
    let name = name.strip_prefix('@')?;
    name.starts_with(|ch: char| ch.is_alphabetic() || ch == '_').then_some(name)
}

fn is_sql_variable(name: &str) -> bool {
    sql_variable_suffix(name).is_some_and(|name| name.chars().all(word_char))
}

fn identifier(name: &str, dialect: Dialect) -> String {
    if is_identifier(name)
        || name.eq_ignore_ascii_case("DISTINCTROW")
            && !matches!(dialect, Dialect::Generic | Dialect::Access | Dialect::MySql)
        || dialect == Dialect::SqlServer && (is_temp_table(name) || is_sql_variable(name))
    {
        name.into()
    } else {
        match dialect {
            Dialect::PostgreSql | Dialect::Oracle => format!(r#"""{}"""#, name.replace('"', "\"\"\"\"")),
            Dialect::MySql => format!("`{}`", name.replace('`', "``")),
            _ => format!("[{}]", name.replace(']', "]]")),
        }
    }
}

fn begins(item: &str, prefix: &str) -> bool {
    item.get(..prefix.len())
        .is_some_and(|start| start.eq_ignore_ascii_case(prefix))
}

fn starts_with_name(name: &str, prefix: &str) -> bool {
    name.to_lowercase().starts_with(&prefix.to_lowercase())
}

fn outer_tokens(head: &str) -> Vec<&str> {
    top_level_tokens(sql_tokens(head).map(|(_, token)| token)).collect()
}

fn top_level_tokens<'a>(tokens: impl Iterator<Item = &'a str>) -> impl Iterator<Item = &'a str> {
    let mut depth: usize = 0;
    tokens.filter(move |token| {
        if *token == ")" {
            depth = depth.saturating_sub(1);
        }
        let visible = depth == 0;
        if *token == "(" {
            depth += 1;
        }
        visible && !is_comment(token)
    })
}

fn starts_ordering_item(head: &str) -> bool {
    let outer = outer_tokens(head);
    let Some(order) = outer.windows(2).rposition(|pair| {
        pair[0].eq_ignore_ascii_case("ORDER") && pair[1].eq_ignore_ascii_case("BY")
    }) else {
        return false;
    };
    let entries = &outer[order + 2..];
    entries.is_empty()
        || (entries.ends_with(&[","])
            && !entries
                .iter()
                .any(|token| matches_any(token, &["LIMIT", "OFFSET", "FETCH", "FOR", "OPTION"])))
}

fn inside_sql_literal(before: &str, dialect: Dialect) -> bool {
    let mut quote = None;
    let mut chars = before.char_indices().peekable();
    while let Some((offset, ch)) = chars.next() {
        match quote {
            Some(end) if ch == end => {
                if chars.next_if(|&(_, ch)| ch == end).is_none() {
                    quote = None;
                }
            }
            Some(_) => {}
            None => match ch {
                '\'' | '`' => quote = Some(ch),
                '[' => quote = Some(']'),
                '#' if dialect == Dialect::Access => quote = Some('#'),
                '"' if chars.next_if(|&(_, ch)| ch == '"').is_some() => {
                    let Some(end) = delimited_end(&before[offset..], "\"\"", "\"\"") else {
                        return true;
                    };
                    while chars.next_if(|&(index, _)| index < offset + end).is_some() {}
                }
                '$' if matches!(dialect, Dialect::Generic | Dialect::PostgreSql)
                    && !before[..offset].ends_with(|ch| word_char(ch) || ch == '$')
                    && let Some(tag) = dollar_quote_tag(&before[offset..]) =>
                {
                    let Some(end) = dollar_quote_end(&before[offset..], tag) else {
                        return true;
                    };
                    while chars.next_if(|&(index, _)| index < offset + end).is_some() {}
                }
                '-' if chars.next_if(|&(_, ch)| ch == '-').is_some() => {
                    if !chars.by_ref().any(|(_, ch)| matches!(ch, '\r' | '\n')) {
                        return true;
                    }
                }
                '/' if chars.next_if(|&(_, ch)| ch == '*').is_some() => {
                    let Some(end) = block_comment_end(&before[offset..]) else {
                        return true;
                    };
                    while chars.next_if(|&(index, _)| index < offset + end).is_some() {}
                }
                _ => {}
            },
        }
    }
    quote.is_some()
}

#[cfg(test)]
mod tests {
    use super::*;

    #[test]
    fn completes_only_insert_target_columns_from_the_upsert_excluded_row() {
        let tables = TableSchema::from([
            (
                "inventory".into(),
                (
                    "Inventory".into(),
                    vec!["Stock".into(), "Stock Label".into()],
                ),
            ),
            (
                "delivery".into(),
                ("Delivery".into(), vec!["Storage".into()]),
            ),
        ]);
        let complete = |connection: &str, sql: &str| {
            let sql = format!("cn.Open \"{connection}\"\nq = \"{sql}\"");
            let caret = sql.find('|').unwrap();
            let sql = sql.replace('|', "");
            completion_edits(&sql, caret, &tables).unwrap().1
        };
        for connection in [
            "Driver={PostgreSQL Unicode}",
            "Driver={SQLite3 ODBC Driver}",
        ] {
            for sql in [
                "INSERT INTO Inventory SELECT * FROM Delivery WHERE TRUE ON CONFLICT (id) DO UPDATE SET stock = excluded.Sto|",
                "INSERT INTO Inventory VALUES (1, 2) ON CONFLICT (id) DO UPDATE SET stock = 2 WHERE excluded.Sto| > 0",
            ] {
                let items = complete(connection, sql);
                assert!(
                    items.contains(&("Stock".into(), SuggestionKind::Column)),
                    "{sql}: {items:?}"
                );
                assert!(!items.contains(&("Storage".into(), SuggestionKind::Column)));
            }
            for sql in [
                "INSERT INTO Inventory VALUES (1, 2) ON CONFLICT (id) WHERE excluded.Sto| > 0 DO NOTHING",
                "INSERT INTO Inventory VALUES (1, 2) ON CONFLICT (id) DO UPDATE SET stock = 2 RETURNING excluded.Sto|",
                "SELECT excluded.Sto| FROM Delivery",
            ] {
                assert!(complete(connection, sql).is_empty(), "{sql}");
            }
        }
        assert!(
            complete("Driver={SQLite3 ODBC Driver}",
                "INSERT INTO Inventory VALUES (1, 2) ON CONFLICT (id) DO UPDATE SET stock = 2 ON CONFLICT DO NOTHING RETURNING excluded.Sto|")
            .is_empty()
        );
        assert!(
            complete("Driver={MySQL ODBC 9.0}",
                "INSERT INTO Inventory VALUES (1, 2) ON CONFLICT (id) DO UPDATE SET stock = excluded.Sto|")
            .is_empty()
        );
    }


    #[test]
    fn completes_qualified_table_names_without_confusing_column_qualifiers() {
        let tables = TableSchema::from([
            ("sales.orders".into(), ("Sales.Orders".into(), vec!["OrderId".into()])),
            ("sales.order history".into(), ("Sales.Order History".into(), Vec::new())),
            ("sales.other".into(), ("Sales.Other".into(), Vec::new())),
            ("archive.sales.orders".into(), ("Archive.Sales.Orders".into(), Vec::new())),
        ]);
        let complete = |marked: &str| {
            let caret = marked.find('|').unwrap();
            let sql = marked.replace('|', "");
            let (range, items) = raw_completion_edits(
                &sql, caret, 0..sql.len(), true, Dialect::SqlServer, &tables,
            ).unwrap();
            (sql[range].to_owned(), items)
        };

        for sql in [
            "SELECT * FROM Sales.Ord|ers",
            "SELECT * FROM Sales.Other JOIN [Sales].Ord|ers ON 1=1",
            "SELECT * FROM Archive.[Sales].Ord|ers",
            "SELECT * FROM (SELECT * FROM Sales.Ord|ers) AS source",
            "INSERT INTO Sales.Ord|ers (OrderId) VALUES (1)",
            "UPDATE Sales.Ord|ers SET OrderId = 1",
            "DELETE FROM Sales.Ord|ers",
        ] {
            let (replacement, items) = complete(sql);
            assert_eq!(replacement, "Orders", "{sql}");
            assert!(items.contains(&("Orders".into(), SuggestionKind::Query)), "{sql}");
            assert!(!items.contains(&("Other".into(), SuggestionKind::Query)), "{sql}");
        }

        let (replacement, items) = complete("SELECT * FROM Sales.[Order H|istory]");
        assert_eq!(replacement, "[Order History]");
        assert_eq!(items, [("[Order History]".into(), SuggestionKind::Query)]);

        let (_, items) = complete("SELECT Sales.Ord|erId FROM Sales.Orders AS Sales");
        assert_eq!(items, [("OrderId".into(), SuggestionKind::Column)]);
        assert!(complete("SELECT * FROM Other.Ord|ers").1.is_empty());
    }

    #[test]
    fn completes_merge_source_aliases_and_sql_server_output_columns() {
        let tables = TableSchema::from([
            ("dbo.inventory".into(), ("dbo.Inventory".into(), vec!["StockId".into(), "Quantity".into()])),
            ("dbo.arrival".into(), ("dbo.Arrival".into(), vec!["ArrivalId".into()])),
        ]);
        let complete = |connection: &str, sql: &str| {
            let sql = format!("cn.Open \"{connection}\"\nq = \"{sql}\"");
            let caret = sql.find('|').unwrap();
            let code = sql.replace('|', "");
            let (range, items) = completion_edits(&code, caret, &tables).unwrap();
            (code[range].to_owned(), items)
        };
        let cases = [
            ("Provider=MSOLEDBSQL",
             "MERGE TOP (1) dbo.Inventory t USING dbo.Arrival a ON t.StockId = a.Arr|ivalId WHEN MATCHED THEN DELETE",
             "ArrivalId", SuggestionKind::Column),
            ("Provider=MSOLEDBSQL",
             "MERGE dbo.Inventory t USING dbo.Ar| ON t.StockId = s.ArrivalId WHEN MATCHED THEN DELETE",
             "Arrival", SuggestionKind::Query),
            ("Provider=MSOLEDBSQL",
             "MERGE INTO dbo.Inventory t USING dbo.Arrival a ON t.StockId = a.ArrivalId WHEN MATCHED THEN DELETE OUTPUT deleted.Qu|antity",
             "Quantity", SuggestionKind::Column),
            ("Provider=MSOLEDBSQL",
             "MERGE dbo.Inventory t USING dbo.Arrival a ON t.StockId = a.ArrivalId WHEN MATCHED THEN DELETE OUTPUT $act|ion",
             "$action", SuggestionKind::Column),
            ("Driver={PostgreSQL Unicode}",
             "MERGE INTO ONLY dbo.Inventory t USING (SELECT ArrivalId FROM dbo.Arrival) AS a(id) ON a.i|d = t.StockId",
             "id", SuggestionKind::Column),
        ];
        for (connection, sql, candidate, kind) in cases {
            assert!(complete(connection, sql).1.contains(&(candidate.into(), kind)), "{sql}");
        }
        assert!(complete("Provider=MSOLEDBSQL", "SELECT $act|").1.is_empty());
    }

    #[test]
    fn completes_sql_server_output_columns_in_their_dml_scope() {
        let tables = TableSchema::from([
            (
                "dbo.orders".into(),
                (
                    "dbo.Orders".into(),
                    vec!["OrderId".into(), "Order Total".into()],
                ),
            ),
            ("orders".into(), ("Orders".into(), vec!["OtherId".into()])),
            (
                "archive".into(),
                ("Archive".into(), vec!["OrderImported".into()]),
            ),
        ]);
        let complete = |connection: &str, sql: &str| {
            let sql = format!("cn.Open \"{connection}\"\nq = \"{sql}\"");
            let caret = sql.find('|').unwrap();
            let sql = sql.replace('|', "");
            let (range, items) = completion_edits(&sql, caret, &tables).unwrap();
            (sql[range].to_owned(), items)
        };
        let selected = [("OrderId".into(), SuggestionKind::Column)];
        for sql in [
            "INSERT INTO dbo.Orders OUTPUT inserted.OrderI|d VALUES (1)",
            "UPDATE o SET Qty = 2 OUTPUT INSERTED.OrderI|d FROM dbo.Orders o INNER JOIN Archive a ON a.OrderImported = o.OrderId",
            "DELETE TOP (1) FROM dbo.Orders OUTPUT deleted.OrderI|d WHERE Qty = 0",
        ] {
            assert_eq!(
                complete("Provider=MSOLEDBSQL", sql),
                ("OrderId".into(), selected.to_vec())
            );
        }
        assert_eq!(
            complete(
                "Provider=MSOLEDBSQL",
                "UPDATE dbo.Orders SET Qty = 2 OUTPUT deleted.[Order T|otal]"
            ),
            (
                "[Order Total]".into(),
                vec![("[Order Total]".into(), SuggestionKind::Column)]
            ),
        );
        for sql in [
            "INSERT dbo.Orders OUTPUT deleted.OrderI|d VALUES (1)",
            "DELETE FROM dbo.Orders OUTPUT inserted.OrderI|d",
            "UPDATE dbo.Orders SET Qty = 2 OUTPUT inserted.OrderId INTO Archive WHERE inserted.OrderI|d = 3",
            "UPDATE dbo.Orders SET Qty = 2 /* OUTPUT */ WHERE inserted.OrderI|d = 3",
        ] {
            assert!(complete("Provider=MSOLEDBSQL", sql).1.is_empty(), "{sql}");
        }
        assert!(
            complete(
                "Driver={PostgreSQL Unicode}",
                "UPDATE dbo.Orders SET Qty = 2 OUTPUT inserted.OrderI|d"
            )
            .1
            .is_empty()
        );
    }

    #[test]
    fn completes_declared_sql_server_variables_across_statements() {
        let source = r#"Conn = "Provider=MSOLEDBSQL"
q = "DECLARE @MinPrice decimal(9, 2) = 50, @MaxPrice decimal(9, 2); " & _
    "DECLARE @CurrentUser int; SELECT * FROM Orders WHERE Price >= @M""#;
        let (start, items) = complete(source, source.len() - 1).unwrap();
        assert_eq!(&source[start..source.len() - 1], "@M");
        assert_eq!(
            items,
            [
                ("@MaxPrice".into(), SuggestionKind::Variable),
                ("@MinPrice".into(), SuggestionKind::Variable),
            ]
        );
    }

    #[test]
    fn sql_server_variables_do_not_leak_across_batches_or_quoted_text() {
        for sql in [
            "DECLARE @Min int;\nGO\nSELECT @M",
            "SELECT 'DECLARE @Min int;'; SELECT @M",
            "SELECT 1; /* DECLARE @Min int; */ SELECT @M",
            "SELECT @M; DECLARE @Min int",
            "DECLARE @Min int; SELECT @@M",
            "DECLARE @Min int; SELECT '@M",
        ] {
            let sql = sql.lines().collect::<Vec<_>>().join("\" & vbCrLf & _\n\"");
            let source = format!("q = \"{sql}\"");
            let offset = source
                .find("@M;")
                .map_or(source.len() - 1, |start| start + 2);
            let (_, items) = complete(&source, offset)
                .unwrap_or_else(|| panic!("SQL fragment was not recognized: {source}"));
            assert!(items.is_empty(), "{source}: {items:?}");
        }
        let source = r#"conn = "Driver={MySQL ODBC 9.0}"
q = "SELECT @M""#;
        assert!(complete(source, source.len() - 1).unwrap().1.is_empty());
    }

    #[test]
    fn sql_join_using_completes_shared_columns_once_and_in_the_correct_scope() {
        let tables = TableSchema::from([
            (
                "orders".into(),
                (
                    "Orders".into(),
                    vec!["key_id".into(), "key region".into(), "key_local".into()],
                ),
            ),
            (
                "items".into(),
                (
                    "Items".into(),
                    vec!["KEY_ID".into(), "key region".into(), "key_remote".into()],
                ),
            ),
        ]);
        for (sql, expected) in [
            (
                "SELECT * FROM Orders o JOIN Items i USING (key",
                vec!["KEY_ID", "[key region]"],
            ),
            (
                "SELECT * FROM Orders o JOIN Items i USING (key_id, key",
                vec!["[key region]"],
            ),
            (
                "WITH base AS (SELECT key_id FROM Orders) SELECT * FROM base JOIN Items USING (key",
                vec!["KEY_ID"],
            ),
            ("SELECT * FROM Orders o JOIN Items i USING (key_loc", vec![]),
        ] {
            let source = format!("q = \"{sql}");
            let (start, items) = complete_with_schema(&source, source.len(), &tables).unwrap();
            assert_eq!(
                &source[start..],
                sql.split_whitespace()
                    .last()
                    .unwrap()
                    .trim_start_matches('(')
            );
            assert_eq!(
                items,
                expected
                    .into_iter()
                    .map(|name| (name.into(), SuggestionKind::Column))
                    .collect::<Vec<_>>()
            );
        }
    }

    #[test]
    fn sql_join_keywords_follow_connection_dialect() {
        for (connection, sql, expected) in [
            (
                "Provider=MSOLEDBSQL",
                "SELECT * FROM T FULL OU",
                "OUTER JOIN",
            ),
            ("Provider=MSOLEDBSQL", "SELECT * FROM T OUTER AP", "APPLY"),
            (
                "Provider=MSOLEDBSQL",
                "SELECT * FROM T LEFT OUTER J",
                "JOIN",
            ),
            (
                "Driver={PostgreSQL Unicode}",
                "SELECT * FROM T FU",
                "FULL JOIN",
            ),
            ("Driver={MySQL ODBC 9.0}", "SELECT * FROM T FU", ""),
            (
                "Provider=Microsoft.ACE.OLEDB.16.0",
                "SELECT * FROM T LEFT OU",
                "",
            ),
            ("Provider=MSOLEDBSQL", "SELECT * FROM T JOIN V US", ""),
        ] {
            let source = format!("c = \"{connection}\"\nq = \"{sql}");
            let (_, items) = complete(&source, source.len()).unwrap();
            if expected.is_empty() {
                assert!(items.is_empty(), "{source}: {items:?}");
            } else {
                assert_eq!(
                    items,
                    [(expected.into(), SuggestionKind::Keyword)],
                    "{source}"
                );
            }
        }
    }

    #[test]
    fn nested_block_comments_mask_completion_and_statement_separators() {
        let open = r#"q = "SELECT /* outer /* inner */ SELECT ';' WHER"#;
        assert!(complete(open, open.len()).unwrap().1.is_empty());
        let closed = r#"q = "SELECT /* outer /* inner */ SELECT ';' */ * FROM orders WHER"#;
        assert_eq!(
            complete(closed, closed.len()).unwrap().1,
            [("WHERE".into(), SuggestionKind::Keyword)]
        );
        assert_eq!(
            sql_words(r#"SELECT /* OUTER /* SELECT */ FROM ';' */ TableName"#)
                .map(|(_, word)| word)
                .collect::<Vec<_>>(),
            ["SELECT", "TableName"]
        );
    }

    #[test]
    fn dollar_quoted_postgresql_text_keeps_semicolons_and_keywords_in_the_literal() {
        let open = r#"q = "SELECT $sql$ FROM secrets; SEL"#;
        assert!(complete(open, open.len()).unwrap().1.is_empty());
        let open = r#"q = "SELECT $tag$ 'text' $TAG$ WHER"#;
        assert!(complete(open, open.len()).unwrap().1.is_empty());
        let closed = r#"q = "SELECT $$ WHERE ';' -- $$ FROM orders WHER"#;
        assert_eq!(
            complete(closed, closed.len()).unwrap().1,
            [("WHERE".into(), SuggestionKind::Keyword)]
        );
        let closed = r#"q = "SELECT $1, identifier$part FROM orders WHER"#;
        assert_eq!(
            complete(closed, closed.len()).unwrap().1,
            [("WHERE".into(), SuggestionKind::Keyword)]
        );
    }

    #[test]
    fn scopes_sql_columns_to_the_statement_containing_the_caret() {
        let tables = TableSchema::from([
            ("orders".into(), ("Orders".into(), vec!["order_id".into()])),
            (
                "products".into(),
                ("Products".into(), vec!["product_id".into()]),
            ),
        ]);
        let check = |marked: &str, expected: &str| {
            let offset = marked.find('|').unwrap();
            let source = marked.replace('|', "");
            let (_, suggestions) = complete_with_schema(&source, offset, &tables).unwrap();
            assert_eq!(suggestions, [(expected.into(), SuggestionKind::Column)]);
        };
        check(
            r#"q = "SELECT t.or| FROM Orders t; SELECT t.product_id FROM Products t""#,
            "order_id",
        );
        check(
            r#"q = "SELECT t.order_id FROM Orders t; SELECT t.pr|, ';' FROM Products t""#,
            "product_id",
        );
    }

    #[test]
    fn honors_sql_comment_boundaries_in_vba_string_concatenation() {
        for constant in ["vbCr", "vbLf", "VBA.vbCrLf", "vbNewLine"] {
            let source =
                format!("q = \"SELECT * FROM orders -- query\" & {constant} & _\r\n    \"WHER");
            let (start, items) = complete(&source, source.len()).unwrap();
            assert_eq!(&source[start..], "WHER");
            assert_eq!(items, [("WHERE".into(), SuggestionKind::Keyword)]);
        }
        for separator in ["", " & vbTab", " & customValue"] {
            let source =
                format!("q = \"SELECT * FROM orders -- query\"{separator} & _\r\n    \"WH");
            assert!(complete(&source, source.len()).unwrap().1.is_empty());
        }
        let source = "q = \"SELECT\" & vbTab & \"o.id FROM orders o ORDER B";
        assert_eq!(
            complete(source, source.len()).unwrap().1,
            [("BY".into(), SuggestionKind::Keyword)]
        );
    }

    #[test]
    fn recognizes_embedded_sql_after_a_leading_block_comment() {
        let source = r#"q = "/* export /* draft */ */ SEL"#;
        assert_eq!(
            complete(source, source.len()).unwrap().1,
            [("SELECT".into(), SuggestionKind::Keyword)]
        );

        let source = r#"q = "/* report */ SELECT * FROM Orders WH"#;
        assert!(
            complete(source, source.len())
                .unwrap()
                .1
                .contains(&("WHERE".into(), SuggestionKind::Keyword))
        );
        let highlights: Vec<_> = highlight_spans(source, &fragments(source))
            .into_iter()
            .map(|(range, ink)| (&source[range], ink))
            .collect();
        assert!(highlights.contains(&("/* report */", Ink::Comment)));
        assert!(highlights.contains(&("SELECT", Ink::Sql)));

        let source = r#"q = "/* SELECT * FROM Orders WH"#;
        assert!(complete(source, source.len()).is_none());
    }

    #[test]
    fn completes_partial_statements_and_continued_sql() {
        let source = "query = \"SEL";
        assert_eq!(
            complete(source, source.len()),
            Some((9, vec![("SELECT".into(), SuggestionKind::Keyword)]))
        );
        let source = "query = \"SELECT 名前 FROM users \" & _\r\n    \"WHERE id > 1 ORDER B";
        let (start, items) = complete(source, source.len()).unwrap();
        assert_eq!(&source[start..], "B");
        assert_eq!(items, vec![("BY".into(), SuggestionKind::Keyword)]);
    }

    #[test]
    fn offers_when_inside_case_and_where_in_a_plain_select() {
        let select = "query = \"SELECT * FROM orders WH";
        let case = "query = \"SELECT CASE WH";
        assert_eq!(
            complete(select, select.len()).unwrap().1[0],
            ("WHERE".into(), SuggestionKind::Keyword)
        );
        assert!(
            complete(case, case.len())
                .unwrap()
                .1
                .contains(&("WHEN".into(), SuggestionKind::Keyword))
        );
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
            "query = \"SELECT 1 /* FR",
        ] {
            assert!(complete(source, source.len()).unwrap().1.is_empty());
        }
    }

    #[test]
    fn carries_sql_clause_and_literal_context_across_concatenation() {
        let query = "q = \"SELECT * FROM orders ORDER \" & _\n\"B";
        assert_eq!(
            complete(query, query.len()).unwrap().1,
            [("BY".into(), SuggestionKind::Keyword)]
        );
        let quoted = "q = \"SELECT 'a \" & _\n\"WH";
        assert!(complete(quoted, quoted.len()).unwrap().1.is_empty());
        let distinct = "q = \"SELECT 'a\": msg = \"WH";
        assert!(complete(distinct, distinct.len()).is_none());
    }

    #[test]
    fn offers_local_sql_column_aliases_and_query_names() {
        let order = "q = \"SELECT SUM(amount) AS 合計, (SELECT x AS hidden FROM q) AS subtotal FROM t ORDER BY 合";
        assert_eq!(
            complete(order, order.len()).unwrap().1,
            [("合計".into(), SuggestionKind::Column)]
        );
        let order = "q = \"SELECT 'AS hidden' AS actual FROM t ORDER BY hi";
        assert!(complete(order, order.len()).unwrap().1.is_empty());
        let source = "q = \"WITH recent AS (SELECT id FROM orders), active AS (SELECT id FROM users) \" & _\n\"SELECT id FROM re";
        assert!(
            complete(source, source.len())
                .unwrap()
                .1
                .contains(&("recent".into(), SuggestionKind::Query))
        );
        let source = "q = \"WITH RECURSIVE recent(id) AS (SELECT 1) SELECT id FROM re";
        assert!(
            complete(source, source.len())
                .unwrap()
                .1
                .contains(&("recent".into(), SuggestionKind::Query))
        );
    }

    #[test]
    fn named_window_completion_stays_within_its_select_arm() {
        let complete_sql = |connection: &str, sql: &str| {
            let source = format!("cn.Open \"{connection}\"\nq = \"{sql}\"");
            let caret = source.find('|').unwrap();
            let source = source.replacen('|', "", 1);
            let (edit, candidates) = completion_edits(&source, caret, &TableSchema::new()).unwrap();
            (source[edit].to_owned(), candidates)
        };
        let postgres = "Driver={PostgreSQL Unicode}";
        let sqlite = "Driver={SQLite3 ODBC Driver}";
        let mysql = "Driver={MySQL ODBC 8.4 Unicode Driver}";
        for connection in [postgres, sqlite, mysql] {
            let (edit, items) = complete_sql(connection,
                "SELECT sum(x) OVER weekly|_stale FROM t WINDOW weekly_sales AS (ORDER BY x)");
            assert_eq!(edit, "weekly_stale");
            assert_eq!(items, [("weekly_sales".into(), SuggestionKind::Query)]);
        }
        let (_, items) = complete_sql(postgres,
            "SELECT (SELECT sum(x) OVER win_| FROM inner_t WINDOW win_inner AS (ORDER BY x)) FROM t WINDOW win_outer AS ()");
        assert_eq!(items, [("win_inner".into(), SuggestionKind::Query)]);
        let (_, items) = complete_sql(postgres,
            "SELECT sum(x) OVER win_| FROM t WINDOW win_left AS () UNION ALL SELECT sum(x) OVER win_right FROM t WINDOW win_right AS ()");
        assert_eq!(items, [("win_left".into(), SuggestionKind::Query)]);
        let (_, items) = complete_sql(sqlite,
            "SELECT sum(x) OVER (win_|) FROM t WINDOW win_frame AS (ORDER BY x ROWS UNBOUNDED PRECEDING), win_plain AS (ORDER BY x)");
        assert_eq!(items, [("win_plain".into(), SuggestionKind::Query)]);
        let (_, items) = complete_sql(postgres, "SELECT sum(x) OVER (PAR|) FROM t WINDOW win AS ()");
        assert_eq!(items, [("PARTITION BY".into(), SuggestionKind::Keyword)]);
        let (edit, items) = complete_sql(mysql,
            "SELECT sum(x) OVER `sales| typo` FROM t WINDOW `sales window` AS (ORDER BY x)");
        assert_eq!(edit, "`sales typo`");
        assert_eq!(items, [("`sales window`".into(), SuggestionKind::Query)]);
        let (_, items) = complete_sql("Provider=Microsoft.ACE.OLEDB.16.0",
            "SELECT sum(x) OVER win_| FROM t WINDOW win_local AS (ORDER BY x)");
        assert!(items.is_empty());
    }

    #[test]
    fn order_by_completes_projected_names_and_uses_the_first_compound_arm() {
        let complete_at_caret = |source: &str| {
            let offset = source.find('|').unwrap();
            let source = source.replacen('|', "", 1);
            complete(&source, offset).unwrap().1
        };
        assert_eq!(
            complete_at_caret(
                r#"q = "WITH ready AS (SELECT 1 AS Amount) SELECT r.Amount, Sum(1) AS [Order Total] FROM ready r ORDER BY Amount, Ord|""#,
            ),
            [("[Order Total]".into(), SuggestionKind::Column)]
        );
        for connection in ["Provider=MSOLEDBSQL", "Driver={PostgreSQL Unicode}"] {
            let first = format!(
                "cn.Open \"{connection}\"\nq = \"SELECT 1 AS first_total UNION ALL SELECT 2 AS last_total ORDER BY first_|\""
            );
            assert_eq!(
                complete_at_caret(&first),
                [("first_total".into(), SuggestionKind::Column)]
            );
            let second = first.replace("BY first_|", "BY last_|");
            assert!(complete_at_caret(&second).is_empty());
        }
        assert!(
            complete_at_caret(r#"q = "SELECT 1 AS projected FROM ready ORDER BY ABS(proj|)""#)
                .is_empty()
        );
    }

    #[test]
    fn completes_cte_columns_from_explicit_lists_and_select_projections() {
        let source = "q = \"WITH recent([Order Date], sku) AS (SELECT d, id FROM Orders), totals AS (SELECT sku, SUM(1) AS units FROM recent) \" & _\r\n    \"SELECT r.Or, t.un FROM recent AS r JOIN totals AS t ON r.sku = t.sku\"";
        let date = source.find("r.Or").unwrap() + "r.Or".len();
        let qty = source.find("t.un").unwrap() + "t.un".len();
        let (_, date_items) = complete(source, date).unwrap();
        let (_, qty_items) = complete(source, qty).unwrap();
        assert_eq!(
            date_items,
            [("[Order Date]".into(), SuggestionKind::Column)]
        );
        assert_eq!(qty_items, [("units".into(), SuggestionKind::Column)]);
        let tables =
            TableSchema::from([("totals".into(), ("Totals".into(), vec!["unrelated".into()]))]);
        assert_eq!(
            complete_with_schema(source, qty, &tables).unwrap().1,
            qty_items
        );
        let unrelated = "q = \"WITH recent([Order Date], sku) AS (SELECT d, id FROM Orders) SELECT o.Or FROM other o\"";
        let cursor = unrelated.find("o.Or").unwrap() + "o.Or".len();
        assert!(complete(unrelated, cursor).unwrap().1.is_empty());
    }

    #[test]
    fn completes_returning_columns_in_each_dialect() {
        let tables = TableSchema::from([
            ("orders".into(), ("Orders".into(), vec!["order_id".into()])),
            ("archive".into(), ("Archive".into(), vec!["source_id".into()])),
        ]);
        let complete = |driver: &str, sql: &str| {
            let source = format!("cn.Open \"Driver={{{driver}}}\"\nq = \"{sql}\"");
            let caret = source.find('|').unwrap();
            let source = source.replace('|', "");
            completion_edits(&source, caret, &tables).unwrap().1
        };
        let postgres = "PostgreSQL Unicode";
        let sqlite = "SQLite3 ODBC Driver";
        let order = [("order_id".into(), SuggestionKind::Column)];
        let source = [("source_id".into(), SuggestionKind::Column)];
        assert_eq!(
            complete(postgres, "INSERT INTO Orders SELECT source_id FROM Archive RETURNING ord|"),
            order
        );
        assert!(
            complete(postgres, "INSERT INTO Orders SELECT source_id FROM Archive RETURNING Archive.sour|").is_empty()
        );
        assert_eq!(
            complete(postgres, "DELETE FROM Orders o USING Archive a WHERE o.order_id = a.source_id RETURNING a.sour|"),
            source
        );
        assert_eq!(
            complete(sqlite, "UPDATE OR IGNORE Orders AS o SET order_id=1 FROM Archive a RETURNING Orders.ord|"),
            order
        );
        assert!(
            complete(sqlite, "UPDATE Orders o SET order_id=1 FROM Archive a RETURNING a.sour|").is_empty()
        );
        assert_eq!(
            complete(postgres, "WITH moved AS (DELETE FROM Orders o USING Archive a WHERE o.order_id = a.source_id RETURNING *, a.source_id AS imported) SELECT moved.imp| FROM moved"),
            [("imported".into(), SuggestionKind::Column)]
        );
        assert!(
            complete(postgres, "WITH moved AS (DELETE FROM Orders o USING Archive a WHERE o.order_id = a.source_id RETURNING *) SELECT moved.sour| FROM moved").is_empty()
        );
    }

    #[test]
    fn completes_recursive_ctes_inside_the_recursive_term_only() {
        let complete_at = |marked: &str| {
            let position = marked.find('|').unwrap();
            let source = marked.replace('|', "");
            complete(&source, position).unwrap().1
        };
        for statement in [
            r#"q = "WITH RECURSIVE chain(depth) AS (SELECT 1 UNION ALL SELECT f.de| + 1 FROM chain f) SELECT * FROM chain""#,
            r#"q = "WITH RECURSIVE chain AS (SELECT 1 AS depth UNION ALL SELECT f.de| + 1 FROM chain f) SELECT * FROM chain""#,
            r#"q = "WITH RECURSIVE chain(depth) AS (VALUES (1) UNION ALL SELECT f.de| + 1 FROM chain f) SELECT * FROM chain""#,
        ] {
            assert_eq!(
                complete_at(statement),
                [("depth".into(), SuggestionKind::Column)]
            );
        }
        assert!(complete_at(r#"q = "WITH RECURSIVE chain(depth) AS (SELECT f.de| FROM chain f UNION ALL SELECT 1) SELECT * FROM chain""#).is_empty());
        assert!(complete_at(r#"q = "WITH chain(depth) AS (SELECT 1 UNION ALL SELECT f.de| FROM chain f) SELECT * FROM chain""#).is_empty());
        assert!(complete_at(r#"q = "WITH RECURSIVE chain(depth) AS (SELECT 1 UNION ALL SELECT depth FROM ch|) SELECT * FROM chain""#)
            .contains(&("chain".into(), SuggestionKind::Query)));
        let marked = r#"q = "WITH RECURSIVE walk(depth) AS (SELECT f.initial FROM Nodes f union all SELECT f.de| FROM walk f) SELECT * FROM walk""#;
        let position = marked.find('|').unwrap();
        let source = marked.replace('|', "");
        let tables =
            TableSchema::from([("nodes".into(), ("Nodes".into(), vec!["initial".into()]))]);
        assert_eq!(
            complete_with_schema(&source, position, &tables).unwrap().1,
            [("depth".into(), SuggestionKind::Column)]
        );
    }

    #[test]
    fn completes_postgresql_search_and_cycle_columns_outside_the_recursive_term() {
        let complete_at = |marked: &str| {
            let position = marked.find('|').unwrap();
            let source = marked.replace('|', "");
            complete(&source, position).unwrap().1
        };
        let definition = "WITH RECURSIVE walk(node, depth) AS (SELECT 1, 0 UNION ALL SELECT node + 1, depth + 1 FROM walk) SEARCH BREADTH FIRST BY node, depth SET traversal CYCLE node SET is_cycle TO 'Y' DEFAULT 'N' USING path";
        for (prefix, expected) in [("tra", "traversal"), ("is_", "is_cycle"), ("pa", "path")] {
            assert_eq!(
                complete_at(&format!(r#"q = "{definition} SELECT w.{prefix}| FROM walk w""#)),
                [(expected.into(), SuggestionKind::Column)]
            );
        }
        assert_eq!(
            complete_at(&format!(r#"q = "{definition}, summary AS (SELECT traversal, path FROM walk) SELECT s.pa| FROM summary s""#)),
            [("path".into(), SuggestionKind::Column)]
        );
        let inner = definition.replace("SELECT node + 1", "SELECT walk.tra| + 1");
        assert!(complete_at(&format!(r#"q = "{inner} SELECT * FROM walk""#)).is_empty());
    }

    #[test]
    fn completes_only_unassigned_target_columns_in_update_set() {
        let tables = TableSchema::from([
            (
                "orders".into(),
                (
                    "Orders".into(),
                    vec!["amount".into(), "Order Date".into(), "shipDate".into()],
                ),
            ),
            (
                "items".into(),
                ("Items".into(), vec!["OrderLabel".into(), "shipping".into()]),
            ),
        ]);
        let complete_at = |marked: &str| {
            let position = marked.find('|').unwrap();
            let source = marked.replace('|', "");
            let (range, items) = completion_edits(&source, position, &tables).unwrap();
            (source[range].to_owned(), items)
        };

        assert_eq!(
            complete_at(
                r#"q = "UPDATE dbo.Orders SET [Order Date] = COALESCE(x.orderDate, 1), sh| FROM Items x""#
            ),
            (
                "sh".into(),
                vec![("shipDate".into(), SuggestionKind::Column)]
            )
        );
        assert_eq!(
            complete_at(r#"q = "UPDATE Orders SET amount = 0, [Order| Old] = 1""#),
            (
                "[Order Old]".into(),
                vec![("[Order Date]".into(), SuggestionKind::Column)]
            )
        );
        assert!(
            complete_at(r#"q = "UPDATE Orders SET amount = 0, am|""#)
                .1
                .is_empty()
        );
        let (_, items) = complete_at(r#"q = "UPDATE Orders SET amount = COALESCE(0, RO|)""#);
        assert!(items.contains(&("ROUND".into(), SuggestionKind::Function)));
        let (_, items) =
            complete_at(r#"q = "UPDATE Orders SET amount = 1 FROM Items x WHERE x.Order| = 4""#);
        assert_eq!(items, [("OrderLabel".into(), SuggestionKind::Column)]);
    }

    #[test]
    fn completes_only_remaining_insert_target_columns_and_replaces_quoted_names() {
        let tables = TableSchema::from([
            (
                "dbo.orders".into(),
                ("Orders".into(), vec!["sku".into(), "Order Date".into()]),
            ),
            ("orders".into(), ("Orders".into(), vec!["other".into()])),
            ("items".into(), ("Items".into(), vec!["Other".into()])),
        ]);
        let complete_at = |marked: &str| {
            let position = marked.find('|').unwrap();
            let source = marked.replace('|', "");
            let (range, items) = completion_edits(&source, position, &tables).unwrap();
            (source[range].to_owned(), items)
        };

        assert_eq!(
            complete_at(r#"q = "INSERT INTO dbo.Orders (SKU, Or|d) SELECT Other FROM Items""#),
            (
                "Ord".into(),
                vec![("[Order Date]".into(), SuggestionKind::Column)]
            )
        );
        assert_eq!(
            complete_at(r#"q = "INSERT INTO dbo.Orders (sku, [Order| Wrong]) VALUES (1, 2)""#),
            (
                "[Order Wrong]".into(),
                vec![("[Order Date]".into(), SuggestionKind::Column)]
            )
        );
        assert!(
            complete_at(r#"q = "INSERT INTO dbo.Orders (sku, s|) VALUES (1, 2)""#)
                .1
                .is_empty()
        );
        assert!(
            complete_at(r#"q = "INSERT INTO Missing (s|) SELECT Other FROM Items""#)
                .1
                .is_empty()
        );
        let (_, values) = complete_at(r#"q = "INSERT INTO dbo.Orders (sku) VALUES (SU|)""#);
        assert!(values.contains(&("SUM".into(), SuggestionKind::Function)));
    }

    #[test]
    fn completes_workbook_tables_and_only_columns_of_the_qualified_table() {
        let tables = TableSchema::from([
            (
                "orders".into(),
                ("Orders".into(), vec!["Order Date".into(), "sku".into()]),
            ),
            (
                "items".into(),
                ("Items".into(), vec!["OrderLabel".into(), "sku".into()]),
            ),
        ]);
        let statement = "q = \"SELECT o.Or FROM Orders AS o JOIN Items i ON i.sku=o.sku\"";
        let cursor = statement.find("o.Or").unwrap() + "o.Or".len();
        let (start, items) = complete_with_schema(statement, cursor, &tables).unwrap();
        assert_eq!(&statement[start..cursor], "Or");
        assert_eq!(items, [("[Order Date]".into(), SuggestionKind::Column)]);

        let statement = "q = \"SELECT * FROM Or";
        let (_, items) = complete_with_schema(statement, statement.len(), &tables).unwrap();
        assert!(items.contains(&("Orders".into(), SuggestionKind::Query)));

        let statement = "q = \"SELECT * FROM Orders o\" & _\n \" WHERE o.sk";
        let (_, items) = complete_with_schema(statement, statement.len(), &tables).unwrap();
        assert_eq!(items, [("sku".into(), SuggestionKind::Column)]);
    }

    #[test]
    fn completes_and_replaces_quoted_sql_columns_inside_vba_strings() {
        let tables = TableSchema::from([(
            "orders".into(),
            (
                "Orders".into(),
                vec!["Order Date]".into(), "Order`Date".into(), "注文\"数".into()],
            ),
        )]);
        for (driver, old, prefix, expected) in [
            ("SQL Server", "[Order D]", "[Order D", "[Order Date]]]"),
            ("MySQL ODBC 8.0", "`Order``D`", "`Order``D", "`Order``Date`"),
            (
                "PostgreSQL Unicode",
                "\"\"注文\"\"\"\"\"\"",
                "\"\"注文\"\"\"\"",
                "\"\"注文\"\"\"\"数\"\"",
            ),
        ] {
            let source = format!(
                "connection = \"Driver={driver};\"\nq = \"SELECT o.{old}, o.sku FROM Orders o\""
            );
            let token_start = source.find(old).unwrap();
            let (range, items) =
                completion_edits(&source, token_start + prefix.len(), &tables).unwrap();
            assert_eq!(&source[range], old);
            assert_eq!(items, [(expected.into(), SuggestionKind::Column)]);
        }

        let incomplete = "q = \"SELECT * FROM Orders o WHERE o.[Order D";
        let (range, items) = completion_edits(incomplete, incomplete.len(), &tables).unwrap();
        assert_eq!(&incomplete[range], "[Order D");
        assert_eq!(items, [("[Order Date]]]".into(), SuggestionKind::Column)]);

        for source in [
            "q = \"SELECT 'o.[Order D FROM Orders o",
            "q = \"SELECT * FROM Orders o /* o.[Order D",
            "connection = \"Driver=PostgreSQL Unicode;\"\nq = \"SELECT * FROM Orders o WHERE o.[Order D",
        ] {
            assert!(
                completion_edits(source, source.len(), &tables)
                    .unwrap()
                    .1
                    .is_empty()
            );
        }
    }

    #[test]
    fn resolves_schema_names_and_cte_columns_with_escaped_delimiters() {
        let tables = TableSchema::from([(
            "order]detail".into(),
            (
                "Order]Detail".into(),
                vec!["Order]Number".into(), "shipped".into()],
            ),
        )]);
        let source = r#"q = "SELECT [raw]]alias].[Order]]N] FROM [Order]]Detail] AS [raw]]alias]""#;
        let cursor = source.find("[Order]]N]").unwrap() + "[Order]]N".len();
        assert_eq!(
            completion_edits(source, cursor, &tables).unwrap().1,
            [("[Order]]Number]".into(), SuggestionKind::Column)]
        );
        let source = r#"q = "WITH [o]]r] AS (SELECT d.* FROM [Order]]Detail] AS d) SELECT c.[Order]]N] FROM [o]]r] c""#;
        let cursor = source.find("[Order]]N]").unwrap() + "[Order]]N".len();
        assert_eq!(
            completion_edits(source, cursor, &tables).unwrap().1,
            [("[Order]]Number]".into(), SuggestionKind::Column)]
        );
        let source = r#"connection = "Driver=PostgreSQL;"
q = "SELECT d.""Col""""A"" FROM ""Sales""""Rows"" d""#;
        let tables = TableSchema::from([(
            "sales\"rows".into(),
            ("Sales\"Rows".into(), vec!["Col\"Amount".into()]),
        )]);
        let cursor = source.find("Col").unwrap() + "Col\"\"\"\"A".len();
        assert_eq!(
            completion_edits(source, cursor, &tables).unwrap().1,
            [("\"\"Col\"\"\"\"Amount\"\"".into(), SuggestionKind::Column)]
        );
    }

    #[test]
    fn expands_known_wildcard_columns_across_ctes_and_derived_tables() {
        let tables = TableSchema::from([
            (
                "orders".into(),
                ("Orders".into(), vec!["Order Date".into(), "sku".into()]),
            ),
            (
                "items".into(),
                ("Items".into(), vec!["Other Key".into(), "unit".into()]),
            ),
        ]);
        let source = "q = \"WITH base AS (SELECT o.* FROM Orders o JOIN Items i ON i.unit=o.sku), chain AS (SELECT * FROM base) SELECT c.Or, d.fi, d.un FROM chain c JOIN (SELECT b.*, i.* FROM chain b JOIN Items i ON b.sku=i.unit) d([first column]) ON c.sku=d.sku\"";
        for (prefix, expected) in [
            ("c.Or", "[Order Date]"),
            ("d.fi", "[first column]"),
            ("d.un", "unit"),
        ] {
            let cursor = source.find(prefix).unwrap() + prefix.len();
            let (_, items) = complete_with_schema(source, cursor, &tables).unwrap();
            assert_eq!(items, [(expected.into(), SuggestionKind::Column)]);
        }
        let source = "q = \"WITH base AS (SELECT o.* FROM Orders o JOIN Items i ON i.unit=o.sku) SELECT b.un FROM base b\"";
        let cursor = source.find("b.un").unwrap() + 4;
        assert!(
            complete_with_schema(source, cursor, &tables)
                .unwrap()
                .1
                .is_empty()
        );
    }

    #[test]
    fn completes_implicit_output_names_from_derived_sql_and_view_definitions() {
        let source = concat!(
            "q = \"WITH totals AS (SELECT SUM(Orders.amount) OVER () subtotal, Orders.price * Orders.quantity gross_total, ",
            "CASE WHEN Orders.quantity>0 THEN 1 ELSE 0 END is_available, ",
            "sales.Orders.order_id, 1.25 margin, Orders.sku [Product Key] FROM sales.Orders) ",
            "SELECT d.sub, d.gr, d.is_a, d.order_, d.mar, d.Pro FROM (SELECT c.* FROM totals c) d\"",
        );
        for (prefix, expected) in [
            ("d.sub", "subtotal"), ("d.gr", "gross_total"), ("d.is_a", "is_available"),
            ("d.order_", "order_id"), ("d.mar", "margin"), ("d.Pro", "[Product Key]"),
        ] {
            let caret = source.find(prefix).unwrap() + prefix.len();
            assert_eq!(complete(source, caret).unwrap().1, [(expected.into(), SuggestionKind::Column)]);
        }

        let source = "q = \"SELECT d. FROM (SELECT a + b, name COLLATE custom_collation, CAST(x AS INT), s.orders.order_id FROM s.orders) d\"";
        let caret = source.find("d.").unwrap() + 2;
        assert_eq!(complete(source, caret).unwrap().1, [("order_id".into(), SuggestionKind::Column)]);

        let views = super::imported_table_schema(
            "CREATE VIEW sales.metrics AS SELECT MAX(price) peak_price, a + b added, name COLLATE custom_collation FROM sales.Orders GROUP BY a, b, name;",
        );
        assert_eq!(views["sales.metrics"].1, ["peak_price", "added"]);
    }

    #[test]
    fn completes_tables_declared_earlier_in_the_same_sql_batch() {
        let candidates = |sql: &str| {
            let source = format!("q = \"{sql}\"");
            let cursor = source.find("x.").unwrap() + 2;
            complete(&source, cursor).unwrap().1
        };
        assert_eq!(
            candidates(
                "CREATE TEMP TABLE scratch (sku INT, [Net Price] DECIMAL(10,2), note TEXT DEFAULT 'a;b', CONSTRAINT u UNIQUE(sku,note)); SELECT x. FROM scratch x"
            ),
            ["[Net Price]", "note", "sku"].map(|name| (name.into(), SuggestionKind::Column)),
        );
        assert!(candidates("SELECT x. FROM scratch x; CREATE TABLE scratch(a INT)").is_empty());
        assert!(candidates("CREATE TABLE scratch(a INT); DROP TABLE IF EXISTS scratch; SELECT x. FROM scratch x").is_empty());
        assert_eq!(
            candidates(
                "CREATE TABLE scratch(a INT); CREATE TABLE IF NOT EXISTS scratch(b INT); SELECT x. FROM scratch x"
            ),
            [("a".into(), SuggestionKind::Column)],
        );
    }

    #[test]
    fn vba_sql_server_table_types_survive_go_without_leaking_variables() {
        use super::{Dialect, TableSchema, batch_table_schema};
        let ddl = "CREATE TYPE dbo.[LineItem] AS TABLE ([Item Code] int, amount decimal(10,2), PRIMARY KEY ([Item Code]));";
        let sql = format!("{ddl} DECLARE @old dbo.LineItem;\nGO\nDECLARE @n int, @items AS [dbo].[LineItem], @copy LineItem;");
        let tables = TableSchema::new();
        let catalog = batch_table_schema(&sql, &tables, Dialect::SqlServer);
        assert_eq!(catalog.len(), 2);
        assert_eq!(catalog["@items"].1, ["Item Code", "amount"]);
        assert_eq!(catalog["@copy"].1, catalog["@items"].1);
        assert!(batch_table_schema(&sql, &tables, Dialect::PostgreSql).is_empty());
        let dropped = format!("{sql}\nGO\nDROP TYPE IF EXISTS dbo.LineItem; DECLARE @missing dbo.LineItem;");
        assert!(batch_table_schema(&dropped, &tables, Dialect::SqlServer).is_empty());
        let source = format!("cn = \"Provider=MSOLEDBSQL;\"\nq = \"{ddl} DECLARE @items dbo.LineItem; SELECT i.amo FROM @items AS i\"");
        let caret = source.find("i.amo").unwrap() + 5;
        assert_eq!(complete(&source, caret).unwrap().1, [("amount".into(), SuggestionKind::Column)]);
    }

    #[test]
    fn embedded_sql_resolves_sql_server_table_variables_within_their_batch() {
        let suggestions = |sql: &str, dialect: super::Dialect| {
            let caret = sql.find('|').unwrap();
            let sql = sql.replace('|', "");
            let (range, candidates) = super::raw_completion_edits(
                &sql, caret, 0..sql.len(), true, dialect, &super::TableSchema::new(),
            ).unwrap();
            (sql[range].to_owned(), candidates)
        };
        let server = super::Dialect::SqlServer;
        let declaration = "DECLARE @n INT = 0, @summary AS TABLE (sku INT, total DECIMAL(12,2), CONSTRAINT ck CHECK (total >= 0));";
        let query = format!("{declaration} SELECT s.| FROM @summary s");
        assert_eq!(suggestions(&query, server).1,
            [("sku".into(), SuggestionKind::Column), ("total".into(), SuggestionKind::Column)]);
        assert!(suggestions(&query, super::Dialect::PostgreSql).1.is_empty());
        let completion = format!("{declaration} DECLARE @scalar AS INT; SELECT * FROM @su|m");
        assert_eq!(suggestions(&completion, server),
            ("@sum".into(), vec![("@summary".into(), SuggestionKind::Query)]));
        let next_batch = format!("{declaration}\nGO 2 -- run the batch twice\nSELECT s.| FROM @summary s");
        assert!(suggestions(&next_batch, server).1.is_empty());
        let temp = "SELECT 1 AS prior INTO #temp\nGO -- local temp table remains in the connection\nSELECT t.| FROM #temp t";
        assert_eq!(suggestions(temp, server).1, [("prior".into(), SuggestionKind::Column)]);
        let quoted = format!("{declaration} SELECT 'GO'; SELECT s.| FROM @summary s");
        assert!(suggestions(&quoted, server).1.iter().any(|(name, _)| name == "sku"));
    }

    #[test]
    fn embedded_sql_synonyms_follow_schema_edits_and_reject_missing_or_cyclic_sources() {
        use super::{Dialect::*, TableSchema, batch_table_schema};
        let base = TableSchema::new();
        let sql = "CREATE SYNONYM current_items FOR dbo.items;
            CREATE TABLE dbo.items (sku INT);
            ALTER TABLE dbo.items ADD quantity INT;";
        let schema = batch_table_schema(sql, &base, SqlServer);
        assert_eq!(schema["current_items"].1, ["sku", "quantity"]);
        assert!(!batch_table_schema(sql, &base, PostgreSql).contains_key("current_items"));
        for extra in ["DROP TABLE dbo.items;", "DROP SYNONYM IF EXISTS current_items;"] {
            assert!(!batch_table_schema(&format!("{sql}{extra}"), &base, SqlServer).contains_key("current_items"));
        }
        let chain = format!("{sql} CREATE SYNONYM lookup FOR current_items;");
        assert!(!batch_table_schema(&chain, &base, SqlServer).contains_key("lookup"));
        assert_eq!(batch_table_schema(&chain, &base, Oracle)["lookup"].1, ["sku", "quantity"]);
        let cycle = format!("{chain} CREATE OR REPLACE SYNONYM current_items FOR lookup;");
        assert!(!batch_table_schema(&cycle, &base, Oracle).contains_key("lookup"));
        let imported = super::imported_table_schema(sql);
        assert_eq!(imported["current_items"].1, ["sku", "quantity"]);
    }

    #[test]
    fn vba_sql_projects_access_and_mysql_select_modifiers_without_losing_source_columns() {
        let columns = |sql: &str, dialect| {
            let caret = sql.find('|').unwrap();
            let sql = sql.replace('|', "");
            let (_, choices) = super::raw_completion_edits(
                &sql, caret, 0..sql.len(), true, dialect, &super::TableSchema::new(),
            ).unwrap();
            choices.into_iter().map(|(name, _)| name).collect::<Vec<_>>()
        };
        let access = "CREATE TABLE origin (sku INT, cost INT); SELECT DISTINCTROW TOP 5 o.sku, o.cost AS amount INTO stage FROM origin o; SELECT x.| FROM stage x";
        assert_eq!(columns(access, super::Dialect::Access), ["amount", "sku"]);
        let mysql = "CREATE TABLE origin (sku INT, cost INT); CREATE TABLE stage AS SELECT DISTINCTROW SQL_SMALL_RESULT o.* FROM origin o; SELECT x.| FROM stage x";
        assert_eq!(columns(mysql, super::Dialect::MySql), ["cost", "sku"]);
        let nested = "WITH c AS (SELECT DISTINCTROW SQL_BIG_RESULT sku FROM origin) SELECT x.| FROM c x";
        assert_eq!(columns(nested, super::Dialect::MySql), ["sku"]);
        let derived = "SELECT x.| FROM (SELECT DISTINCTROW [Invoice ID] FROM invoices) x";
        assert_eq!(columns(derived, super::Dialect::Access), ["[Invoice ID]"]);
        let ordinary = "CREATE TABLE stage AS SELECT DISTINCTROW, cost FROM origin; SELECT x.| FROM stage x";
        assert!(columns(ordinary, super::Dialect::Sqlite).iter().any(|name| name.eq_ignore_ascii_case("distinctrow")));
    }

    #[test]
    fn embedded_sql_tracks_select_into_results_and_sql_server_temporary_names() {
        let candidates = |sql: &str, dialect: super::Dialect| {
            let caret = sql.find('|').unwrap();
            let sql = sql.replace('|', "");
            let (range, choices) = super::raw_completion_edits(
                &sql, caret, 0..sql.len(), true, dialect, &super::TableSchema::new(),
            ).unwrap();
            (sql[range].to_owned(), choices)
        };
        let prefix = "CREATE TABLE origin (sku INT, cost INT); ";
        let server = format!("{prefix}WITH inputs AS (SELECT sku, cost FROM origin) SELECT TOP (10) i.sku, i.cost AS amount INTO #stage FROM inputs i; SELECT x.| FROM #stage x");
        let choices = [("amount".into(), SuggestionKind::Column), ("sku".into(), SuggestionKind::Column)];
        assert_eq!(candidates(&server, super::Dialect::SqlServer).1, choices);
        assert!(candidates(&server, super::Dialect::MySql).1.is_empty());
        let table = "SELECT 1 AS x INTO ##stage; SELECT * FROM ##st|a";
        assert_eq!(candidates(table, super::Dialect::SqlServer),
            ("##sta".into(), vec![("##stage".into(), SuggestionKind::Query)]));
        let postgres = format!("{prefix}SELECT DISTINCT ON (sku) sku, cost AS amount INTO TEMP TABLE stage FROM origin; SELECT x.| FROM stage x");
        assert_eq!(candidates(&postgres, super::Dialect::PostgreSql).1, choices);
        for query in [
            "SELECT x.| FROM #stage x; SELECT 1 AS missing INTO #stage",
            "SELECT 1 AS x INTO #stage; DROP TABLE #stage; SELECT x.| FROM #stage x",
            "SELECT 1 AS x INTO @stage; SELECT x.| FROM stage x",
            "SELECT 1 AS x UNION SELECT 2 AS y INTO stage; SELECT x.| FROM stage x",
        ] {
            assert!(candidates(query, super::Dialect::SqlServer).1.is_empty(), "{query}");
        }
        let collision = "CREATE TABLE stage (existing INT); SELECT 1 AS x INTO stage; SELECT x.| FROM stage x";
        assert_eq!(candidates(collision, super::Dialect::SqlServer).1,
            [("existing".into(), SuggestionKind::Column)]);
    }

    #[test]
    fn vba_sql_like_copies_known_columns_in_dialect_and_statement_order() {
        let columns = |driver: &str, definition: &str| {
            let source = format!("cn = \"Driver={driver};\"\nq = \"CREATE TABLE app.inventory (sku INT, cost DECIMAL(8,2)); CREATE TABLE stage {definition}; ALTER TABLE app.inventory ADD later INT; SELECT x. FROM stage x\"");
            let caret = source.rfind("x.").unwrap() + 2;
            complete(&source, caret).unwrap().1
        };
        let mysql = "MySQL ODBC 8.0";
        let pg = "PostgreSQL Unicode";
        for definition in ["LIKE app.inventory", "(LIKE app.inventory)"] {
            assert_eq!(columns(mysql, definition), ["cost", "sku"].map(|name| (name.into(), SuggestionKind::Column)));
        }
        assert_eq!(columns(pg, "(id int, LIKE app.inventory INCLUDING ALL EXCLUDING INDEXES, tag int)"),
            ["cost", "id", "sku", "tag"].map(|name| (name.into(), SuggestionKind::Column)));
        for (dialect, definition) in [
            ("SQL Server", "(LIKE app.inventory)"), (pg, "LIKE app.inventory"),
            (mysql, "(LIKE app.inventory, id int)"), (pg, "(LIKE unknown, id int)"),
            (pg, "(LIKE app.inventory INCLUDING)"), (pg, "(LIKE app.inventory, sku int)"),
        ] {
            assert!(columns(dialect, definition).is_empty(), "{dialect} {definition}");
        }
    }

    #[test]
    fn embedded_sql_tracks_create_table_as_select_results_in_batch_order() {
        let columns = |sql: &str, driver: &str| {
            let source = format!("cn = \"Driver={driver};\"\nq = \"{sql}\"");
            let caret = source.rfind("x.").unwrap() + 2;
            complete(&source, caret).unwrap().1
        };
        let sql = "CREATE TABLE origin (sku INT, cost INT); CREATE TEMP TABLE stage AS WITH items AS (SELECT sku, cost AS price FROM origin) SELECT items.*, 42 AS tag FROM items; SELECT x. FROM stage x";
        assert_eq!(
            columns(sql, "SQLite3"),
            ["price", "sku", "tag"].map(|name| (name.into(), SuggestionKind::Column))
        );
        assert!(columns(sql, "SQL Server").is_empty());
        assert!(
            columns(
                "CREATE TABLE stage AS SELECT 1 AS total; DROP TABLE stage; SELECT x. FROM stage x",
                "SQLite3"
            )
            .is_empty()
        );
        assert!(
            columns(
                "SELECT x. FROM stage x; CREATE TABLE stage AS SELECT 1 AS total",
                "SQLite3"
            )
            .is_empty()
        );
    }

    #[test]
    fn embedded_sql_follows_view_definition_changes_and_postgresql_schema_moves() {
        let server = "CREATE VIEW dbo.t AS SELECT 1 AS old; ALTER VIEW dbo.t ([New Total]) WITH SCHEMABINDING, VIEW_METADATA AS SELECT 2; SELECT x. FROM dbo.t x";
        let source = format!("cn = \"Driver=SQL Server;\"\nq = \"{server}\"");
        let caret = source.find("x.").unwrap() + 2;
        assert_eq!(complete(&source, caret).unwrap().1,
            [("[New Total]".into(), SuggestionKind::Column)]);
        let sqlite = super::batch_table_schema(server, &super::TableSchema::new(), super::Dialect::Sqlite).into_owned();
        assert_eq!(sqlite["dbo.t"].1, ["old"]);

        let postgres = "CREATE VIEW sales.t WITH (security_barrier = true) AS SELECT 1 AS old; ALTER VIEW sales.t RENAME COLUMN old TO total; ALTER VIEW sales.t SET SCHEMA reports; ALTER VIEW reports.t RENAME TO daily; CREATE OR REPLACE VIEW reports.daily AS SELECT 2 AS invalid;";
        let source = format!("cn = \"Driver=PostgreSQL Unicode;\"\nq = \"{postgres} SELECT x. FROM reports.daily x; ALTER VIEW reports.daily RENAME COLUMN total TO future;\"");
        let caret = source.find("x.").unwrap() + 2;
        assert_eq!(complete(&source, caret).unwrap().1, [("total".into(), SuggestionKind::Column)]);
        let mysql = "CREATE VIEW daily AS SELECT 1 AS old; ALTER VIEW daily AS SELECT 2 AS total;";
        let schema = super::batch_table_schema(mysql, &super::TableSchema::new(), super::Dialect::MySql).into_owned();
        assert_eq!(schema["daily"].1, ["total"]);
    }

    #[test]
    fn embedded_sql_tracks_postgresql_materialized_view_columns() {
        use super::{Dialect, TableSchema, batch_table_schema};
        let initial = "CREATE TABLE sales (sku INT, amount INT);";
        let sql = format!(
            "{initial} CREATE MATERIALIZED VIEW IF NOT EXISTS stage.daily (product) USING heap \
            WITH (fillfactor = 90) TABLESPACE fast AS TABLE sales WITH NO DATA; \
            CREATE MATERIALIZED VIEW stage.daily AS SELECT 1 AS would_overwrite; \
            ALTER MATERIALIZED VIEW stage.daily RENAME COLUMN amount TO total; \
            ALTER MATERIALIZED VIEW stage.daily SET SCHEMA reports;"
        );
        let source = format!("cn = \"Driver=PostgreSQL Unicode;\"\nq = \"{sql} SELECT x. FROM reports.daily x\"");
        let caret = source.find("x.").unwrap() + 2;
        assert_eq!(
            complete(&source, caret).unwrap().1,
            ["product", "total"].map(|name| (name.to_owned(), SuggestionKind::Column)),
        );
        let base = TableSchema::new();
        let sql = format!("{sql} CREATE MATERIALIZED VIEW numbers AS VALUES (1, COALESCE(NULL, 2)) WITH DATA; DROP MATERIALIZED VIEW reports.daily;");
        let schema = batch_table_schema(&sql, &base, Dialect::PostgreSql);
        assert_eq!(schema["numbers"].1, ["column1", "column2"]);
        assert!(!schema.contains_key("reports.daily"));
        let sqlite = batch_table_schema(&sql, &base, Dialect::Sqlite);
        assert_eq!(sqlite.len(), 1);
        assert!(sqlite.contains_key("sales"));
        let invalid = "CREATE TEMP MATERIALIZED VIEW bad AS SELECT 1 AS x; CREATE OR REPLACE MATERIALIZED VIEW bad AS SELECT 1 AS x;";
        assert!(batch_table_schema(invalid, &base, Dialect::PostgreSql).is_empty());
    }

    #[test]
    fn embedded_sql_removes_all_named_drop_targets_in_supported_dialects() {
        use super::{Dialect, TableSchema, batch_table_schema};
        let statements = r#"CREATE VIEW reports.one AS SELECT 1 AS stale; CREATE VIEW reports."two,quoted" AS SELECT 2 AS stale; CREATE VIEW reports.keep AS SELECT 3 AS available;"#;
        let postgres = format!("{statements} DROP VIEW IF EXISTS reports.one, reports.\"two,quoted\" CASCADE;");
        let catalog = TableSchema::new();
        let result = batch_table_schema(&postgres, &catalog, Dialect::PostgreSql);
        assert_eq!(result.keys().cloned().collect::<Vec<_>>(), ["reports.keep"]);
        let sqlite = batch_table_schema(&postgres, &catalog, Dialect::Sqlite);
        assert_eq!(sqlite.len(), 3);

        let sql_server = format!("{statements} DROP VIEW IF EXISTS reports.one, reports.\"two,quoted\";");
        let result = batch_table_schema(&sql_server, &catalog, Dialect::SqlServer);
        assert_eq!(result.keys().cloned().collect::<Vec<_>>(), ["reports.keep"]);
        let incomplete = format!("{statements} DROP VIEW reports.one,;");
        let result = batch_table_schema(&incomplete, &catalog, Dialect::PostgreSql);
        assert!(result.contains_key("reports.one"));
    }

    #[test]
    fn vba_sql_multi_column_changes_are_atomic_and_follow_the_connection_dialect() {
        use super::{Dialect, TableSchema, batch_table_schema};
        let catalog = super::imported_table_schema("CREATE TABLE items (id INT, stale INT);");
        let edits = "ALTER TABLE items ADD [unit price] DECIMAL(12,2), qty INT DEFAULT COALESCE(1,2);";
        let apply = |sql: &str, dialect| -> TableSchema {
            batch_table_schema(sql, &catalog, dialect).into_owned()
        };
        assert_eq!(apply(edits, Dialect::SqlServer)["items"].1, ["id", "stale", "unit price", "qty"]);
        assert_eq!(apply(edits, Dialect::PostgreSql), catalog);
        assert_eq!(apply(edits, Dialect::Sqlite), catalog);
        let mixed = "ALTER TABLE items DROP COLUMN stale, ADD COLUMN amount NUMERIC(10,2);";
        assert_eq!(apply(mixed, Dialect::PostgreSql)["items"].1, ["id", "amount"]);
        assert_eq!(apply(mixed, Dialect::SqlServer), catalog);
        for sql in [
            "ALTER TABLE items ADD price INT, id INT;",
            "ALTER TABLE items DROP COLUMN stale, missing;",
            "ALTER TABLE items ADD price INT, other DECIMAL(8,2;",
            "ALTER TABLE items ADD price INT,;",
        ] {
            assert_eq!(apply(sql, Dialect::SqlServer), catalog);
        }
        let source = format!("cn = \"Provider=MSOLEDBSQL;\"\nq = \"{edits} SELECT i.q FROM items i\"");
        let caret = source.find("i.q ").unwrap() + 3;
        assert_eq!(super::complete_with_schema(&source, caret, &catalog).unwrap().1, [("qty".into(), SuggestionKind::Column)]);
    }

    #[test]
    fn vba_sql_server_transfer_preserves_column_completion_and_rejects_collisions() {
        let tables = super::imported_table_schema(
            "CREATE TABLE raw.orders (id INT, price INT); CREATE TABLE old.orders (code INT);",
        );
        let sql = "ALTER SCHEMA [sales data] TRANSFER OBJECT::raw.orders;";
        let moved = super::batch_table_schema(sql, &tables, super::Dialect::SqlServer);
        assert_eq!(moved["sales data.orders"].1, ["id", "price"]);
        assert!(!moved.contains_key("raw.orders"));
        assert_eq!(super::batch_table_schema(sql, &tables, super::Dialect::Access).as_ref(), &tables);
        for invalid in [
            "ALTER SCHEMA old TRANSFER raw.orders;",
            "ALTER SCHEMA archive TRANSFER TYPE::raw.orders;",
            "ALTER SCHEMA archive TRANSFER raw.orders extra;",
        ] {
            assert_eq!(super::batch_table_schema(invalid, &tables, super::Dialect::SqlServer).as_ref(), &tables);
        }
    }

    #[test]
    fn embedded_sql_table_schema_moves_preserve_columns_and_avoid_collisions() {
        let sql = "CREATE TABLE raw.orders (id INT, price DECIMAL(8, 2)); \
                   CREATE TABLE archive.orders (sku INT); \
                   ALTER TABLE raw.orders SET SCHEMA archive;";
        let tables = super::imported_table_schema(sql);
        assert_eq!(tables["raw.orders"].1, ["id", "price"]);
        assert_eq!(tables["archive.orders"].1, ["sku"]);
        for (dialect, moved) in [
            (super::Dialect::PostgreSql, true),
            (super::Dialect::Generic, true),
            (super::Dialect::SqlServer, false),
            (super::Dialect::Access, false),
        ] {
            let next = super::batch_table_schema("ALTER TABLE raw.orders SET SCHEMA reporting;", &tables, dialect);
            assert_eq!(next.contains_key("raw.orders"), !moved);
            assert_eq!(next.contains_key("reporting.orders"), moved);
            if moved {
                assert_eq!(next["reporting.orders"].1, ["id", "price"]);
            }
            assert_eq!(next["archive.orders"].1, ["sku"]);
        }
    }

    #[test]
    fn vba_mysql_rename_table_validates_the_entire_swap_before_completion() {
        let schema = |moves: &str, dialect| {
            let sql = format!("CREATE TABLE db.a (old_col INT); CREATE TABLE db.b (new_col INT); RENAME TABLE {moves};");
            super::batch_table_schema(&sql, &super::TableSchema::new(), dialect).into_owned()
        };
        let swap = "db.a TO db.tmp, db.b TO db.a, db.tmp TO db.b";
        let updated = schema(swap, super::Dialect::MySql);
        assert_eq!(updated["db.a"].1, ["new_col"]);
        assert_eq!(updated["db.b"].1, ["old_col"]);
        assert!(!updated.contains_key("db.tmp"));
        let initial = schema(swap, super::Dialect::SqlServer);
        assert_eq!(initial["db.a"].1, ["old_col"]);
        for invalid in ["db.a TO db.tmp,", "db.a TO db.tmp, db.b TO db.tmp", "db.a TO db.tmp, db.a TO db.b"] {
            assert_eq!(schema(invalid, super::Dialect::MySql), initial);
        }
        let renamed = schema("db.a TO archive.`Last Year`", super::Dialect::MySql);
        assert_eq!(renamed["archive.last year"].1, ["old_col"]);
    }

    #[test]
    fn embedded_sql_applies_table_alterations_to_the_completion_catalog() {
        let schema = super::imported_table_schema(
            "CREATE TABLE reporting.sales (sku INT, old INT); ALTER TABLE reporting.sales ADD COLUMN price DECIMAL(10, 2); ALTER TABLE reporting.sales RENAME COLUMN sku TO product; ALTER TABLE reporting.sales DROP COLUMN IF EXISTS old; ALTER TABLE reporting.sales RENAME TO current_sales;",
        );
        assert_eq!(schema["reporting.current_sales"].1, ["product", "price"]);
        assert!(!schema.contains_key("reporting.sales"));

        let candidates = |sql: &str, driver: &str| {
            let source = format!("cn = \"Driver={driver};\"\nq = \"{sql}\"");
            let caret = source.find("x. FROM").unwrap() + 2;
            complete(&source, caret).unwrap().1
        };
        let sql = "CREATE TABLE data (a INT); ALTER TABLE data ADD b INT; ALTER TABLE data RENAME COLUMN a TO c; SELECT x. FROM data x; ALTER TABLE data DROP COLUMN b;";
        assert_eq!(candidates(sql, "SQLite3"), ["b", "c"].map(|name| (name.into(), SuggestionKind::Column)));
        assert_eq!(candidates(sql, "SQL Server"), ["a", "b"].map(|name| (name.into(), SuggestionKind::Column)));
        let sql = "CREATE TABLE data (a INT, b INT); ALTER TABLE data ADD CONSTRAINT unique_b UNIQUE (b); ALTER TABLE data RENAME COLUMN a TO b; SELECT x. FROM data x";
        assert_eq!(candidates(sql, "SQLite3"), ["a", "b"].map(|name| (name.into(), SuggestionKind::Column)));
    }

    #[test]
    fn embedded_sql_completes_views_with_projected_and_declared_column_names() {
        let catalog = super::imported_table_schema(
            "CREATE TABLE sales (sku INT, price INT);\nGO\nCREATE VIEW reporting.sales_view AS SELECT sku, price AS amount FROM sales;\nGO\nCREATE VIEW display (product, total) AS SELECT * FROM reporting.sales_view;",
        );
        assert_eq!(catalog["reporting.sales_view"].1, ["sku", "amount"]);
        assert_eq!(catalog["display"].1, ["product", "total"]);
        let q = "cn = \"Provider=MSOLEDBSQL;\"\nq = \"CREATE VIEW headline (quantity) AS SELECT 1; CREATE OR ALTER VIEW headline (gross) AS SELECT 2; SELECT v. FROM headline v\"";
        let cursor = q.find("v. FROM").unwrap() + "v.".len();
        assert_eq!(
            complete(q, cursor).unwrap().1,
            [("gross".into(), SuggestionKind::Column)]
        );
        let q = "q = \"CREATE VIEW headline AS SELECT 1 AS total; DROP VIEW IF EXISTS headline; SELECT v. FROM headline v\"";
        let cursor = q.find("v. FROM").unwrap() + "v.".len();
        assert!(complete(q, cursor).unwrap().1.is_empty());
        let q = "q = \"SELECT v. FROM later v; CREATE VIEW later AS SELECT 1 AS total\"";
        let cursor = q.find("v. FROM").unwrap() + "v.".len();
        assert!(complete(q, cursor).unwrap().1.is_empty());
    }

    #[test]
    fn completes_projected_and_renamed_columns_of_derived_sources() {
        let source = "q = \"SELECT d.pr, v.jo FROM (SELECT SUM(price) AS projected, sku FROM items) d([Price Total]) JOIN (VALUES (1, 2)) AS v(job, rank) ON d.sku = v.job\"";
        let check = |prefix: &str, expected: &str| {
            let cursor = source.find(prefix).unwrap() + prefix.len();
            let (_, items) = complete(source, cursor).unwrap();
            assert_eq!(items, [(expected.into(), SuggestionKind::Column)]);
        };
        check("d.pr", "[Price Total]");
        check("v.jo", "job");

        let source = "q = \"SELECT d.sk, inner_table.sk FROM (SELECT inner_table.sku FROM Orders inner_table) AS d\"";
        let cursor = source.find("d.sk").unwrap() + "d.sk".len();
        assert_eq!(
            complete(source, cursor).unwrap().1,
            [("sku".into(), SuggestionKind::Column)]
        );
        let cursor = source.find("inner_table.sk").unwrap() + "inner_table.sk".len();
        assert!(complete(source, cursor).unwrap().1.is_empty());
    }

    #[test]
    fn completes_the_innermost_sql_query_without_leaking_sibling_sources() {
        let tables = TableSchema::from([
            ("orders".into(), ("Orders".into(), vec!["order_id".into()])),
            ("items".into(), ("Items".into(), vec!["item_id".into()])),
        ]);
        let source = r#"q = "SELECT d.or, (SELECT v.it FROM Items v), (SELECT v.or FROM Orders v) FROM Orders d""#;
        for (prefix, expected) in [
            ("d.or", "order_id"),
            ("v.it", "item_id"),
            ("v.or", "order_id"),
        ] {
            let cursor = source.find(prefix).unwrap() + prefix.len();
            let (_, items) = complete_with_schema(source, cursor, &tables).unwrap();
            assert_eq!(items, [(expected.into(), SuggestionKind::Column)]);
        }
        let source = r#"q = "SELECT (SELECT 1 FROM Orders d), (SELECT d.or FROM Items v)""#;
        let cursor = source.find("d.or").unwrap() + 4;
        assert!(
            complete_with_schema(source, cursor, &tables)
                .unwrap()
                .1
                .is_empty()
        );
    }

    #[test]
    fn completes_explicit_column_aliases_on_portable_table_references() {
        let tables = TableSchema::from([(
            "orders".into(),
            (
                "Orders".into(),
                vec!["order_id".into(), "customer_id".into()],
            ),
        )]);
        for (prefix, expected) in [
            ("o.n", Some("new_id")),
            ("o.c", Some("customer_id")),
            ("o.order", None),
            ("Orders.n", None),
        ] {
            let source = format!(r#"q = "SELECT {prefix} FROM Orders AS o(new_id)""#);
            let cursor = source.find(prefix).unwrap() + prefix.len();
            assert_eq!(
                complete_with_schema(&source, cursor, &tables).unwrap().1,
                expected
                    .into_iter()
                    .map(|name| (name.into(), SuggestionKind::Column))
                    .collect::<Vec<_>>()
            );
        }
    }

    #[test]
    fn qualified_sql_completion_resolves_correlation_and_alias_shadowing() {
        let tables = TableSchema::from([
            ("orders".into(), ("Orders".into(), vec!["order_id".into()])),
            ("items".into(), ("Items".into(), vec!["item_id".into()])),
        ]);
        let check = |query: &str, expected: &[(&str, SuggestionKind)]| {
            let cursor = query.find('|').unwrap();
            let source = query.replace('|', "");
            let (_, items) = complete_with_schema(&source, cursor, &tables).unwrap();
            assert_eq!(
                items
                    .iter()
                    .map(|(name, kind)| (name.as_str(), *kind))
                    .collect::<Vec<_>>(),
                expected,
                "{query}",
            );
        };
        let order_id = [("order_id", SuggestionKind::Column)];
        check(
            r#"q = "SELECT (SELECT d.or| FROM Items v) FROM Orders d""#,
            &order_id,
        );
        check(
            r#"q = "SELECT * FROM Orders d WHERE EXISTS (SELECT 1 WHERE EXISTS (SELECT d.or|))""#,
            &order_id,
        );
        check(
            r#"q = "SELECT * FROM Orders d WHERE EXISTS (SELECT d.or| FROM Items d)""#,
            &[],
        );
        check(
            r#"q = "SELECT * FROM Orders d WHERE EXISTS (SELECT d.or| FROM external_items d)""#,
            &[],
        );
        check(
            r#"q = "SELECT * FROM Orders d JOIN (SELECT d.or|) nested ON 1=1""#,
            &[],
        );
        check(
            r#"q = "SELECT * FROM Orders d, (SELECT d.or|) nested""#,
            &[],
        );
        check(
            r#"q = "SELECT * FROM Orders d CROSS JOIN LATERAL (SELECT d.or|) nested""#,
            &order_id,
        );
        check(
            r#"q = "SELECT * FROM Orders d CROSS APPLY (SELECT d.or|) nested""#,
            &order_id,
        );
        check(
            r#"q = "SELECT * FROM Items i, Orders d, LATERAL (SELECT d.or|) nested""#,
            &order_id,
        );
        check(
            r#"q = "SELECT * FROM Orders d CROSS JOIN LATERAL (SELECT after_table.it|) nested JOIN Items after_table ON 1=1""#,
            &[],
        );
        check(
            r#"q = "WITH c(order_id) AS (SELECT 1) SELECT (SELECT outer_cte.or| FROM Items v) FROM c outer_cte""#,
            &order_id,
        );
    }

    #[test]
    fn nested_sql_queries_see_only_completed_ancestor_ctes_and_their_own_aliases() {
        let source = r#"q = "WITH ready(order_id) AS (SELECT 1), pending AS (SELECT r.or, p.unknown FROM ready r JOIN pending p ON 1=1) " & _
"SELECT (SELECT SUM(1) AS total FROM ready ORDER BY to), t.or FROM ready t""#;
        let check = |prefix: &str| {
            let cursor = source.find(prefix).unwrap() + prefix.len();
            complete(source, cursor).unwrap().1
        };
        assert_eq!(check("r.or"), [("order_id".into(), SuggestionKind::Column)]);
        assert!(check("p.unknown").is_empty());
        assert!(check("ORDER BY to").contains(&("total".into(), SuggestionKind::Column)));
        assert_eq!(check("t.or"), [("order_id".into(), SuggestionKind::Column)]);

        let source = r#"q = "SELECT (SELECT COUNT(v.it) FROM Items v"#;
        let cursor = source.find("v.it").unwrap() + 4;
        let tables =
            TableSchema::from([("items".into(), ("Items".into(), vec!["item_id".into()]))]);
        assert_eq!(
            complete_with_schema(source, cursor, &tables).unwrap().1,
            [("item_id".into(), SuggestionKind::Column)]
        );
    }

    #[test]
    fn completes_qualified_sql_tables_using_the_exposed_alias_only() {
        let tables = TableSchema::from([
            (
                "sales.orders".into(),
                ("sales.Orders".into(), vec!["Order Date".into()]),
            ),
            (
                "orders".into(),
                ("Orders".into(), vec!["Order Number".into()]),
            ),
        ]);
        let source = "q = \"SELECT o.Or, Orders.Or FROM [sales].[Orders] AS o\"";
        let cursor = source.find("o.Or").unwrap() + 4;
        assert_eq!(
            complete_with_schema(source, cursor, &tables).unwrap().1,
            [("[Order Date]".into(), SuggestionKind::Column)]
        );
        let cursor = source.find("Orders.Or").unwrap() + "Orders.Or".len();
        assert!(
            complete_with_schema(source, cursor, &tables)
                .unwrap()
                .1
                .is_empty()
        );
    }

    #[test]
    fn suggests_access_sql_for_ace_jet_and_access_odbc_connections() {
        let complete_query = |connection: &str, sql: &str| {
            let source = format!("c = \"{connection}\"\nq = \"{sql}");
            complete(&source, source.len()).unwrap().1
        };
        for connection in [
            "Provider=Microsoft.ACE.OLEDB.16.0;Data Source=report.xlsx",
            "provider=Microsoft.Jet.OLEDB.4.0",
            "Driver={Microsoft Access Driver (*.mdb, *.accdb)}",
            "Driver={Microsoft Excel Driver (*.xls, *.xlsx, *.xlsm, *.xlsb)}",
        ] {
            assert_eq!(
                complete_query(connection, "PAR"),
                [("PARAMETERS".into(), SuggestionKind::Keyword)]
            );
            assert_eq!(
                complete_query(connection, "TRA"),
                [("TRANSFORM".into(), SuggestionKind::Keyword)]
            );
            assert_eq!(
                complete_query(
                    connection,
                    "TRANSFORM SUM(Amount) SELECT Product FROM Sales PIV"
                ),
                [("PIVOT".into(), SuggestionKind::Keyword)]
            );
            assert_eq!(
                complete_query(connection, "SELECT II"),
                [("IIF".into(), SuggestionKind::Function)]
            );
            assert!(complete_query(connection, "SELECT LIM").is_empty());
            assert!(complete_query(connection, "SELECT CAS").is_empty());
            assert!(complete_query(connection, "SELECT #2026-11-24 NO").is_empty());
            assert_eq!(
                complete_query(connection, "SELECT #2026-11-24#, NO"),
                [
                    ("NOT".into(), SuggestionKind::Keyword),
                    ("NOW".into(), SuggestionKind::Function),
                ]
            );
        }
        assert!(complete_query("Provider=MSOLEDBSQL19", "TRA").is_empty());
        assert!(super::keyword("PARAMETERS"));
        assert!(super::keyword("DISTINCTROW"));
    }

    #[test]
    fn uses_connection_dialects_for_functions_clauses_and_identifier_quoting() {
        let items = |source: &str| complete(source, source.len()).unwrap().1;
        let sql_server = "c = \"Provider=MSOLEDBSQL19;Database=Example\"\nq = \"SELECT LE";
        assert!(items(sql_server).contains(&("LEN".into(), SuggestionKind::Function)));
        assert!(!items(sql_server).contains(&("LENGTH".into(), SuggestionKind::Function)));
        let postgres =
            "c = \"Driver={PostgreSQL Unicode(x64)}\"\nq = \"INSERT INTO items SELECT 1 RET";
        assert_eq!(
            items(postgres),
            [("RETURNING".into(), SuggestionKind::Keyword)]
        );
        let sqlite = "c = \"Driver={SQLite3 ODBC Driver}\"\nq = \"PRA";
        assert_eq!(items(sqlite), [("PRAGMA".into(), SuggestionKind::Keyword)]);
        let mixed =
            "c1 = \"Provider=SQLOLEDB\"\nc2 = \"Driver={PostgreSQL Unicode}\"\nq = \"SELECT LE";
        assert!(!items(mixed).contains(&("LEN".into(), SuggestionKind::Function)));
        assert!(items(mixed).contains(&("LENGTH".into(), SuggestionKind::Function)));

        let tables = TableSchema::from([(
            "orders".into(),
            ("Orders".into(), vec!["ORDER Date".into()]),
        )]);
        for (driver, spelling) in [
            ("PostgreSQL Unicode", r#"""ORDER Date"""#),
            ("MySQL ODBC 9.0 ANSI Driver", "`ORDER Date`"),
        ] {
            let source =
                format!("c = \"Driver={{{driver}}}\"\nq = \"SELECT o.Or FROM Orders AS o\"");
            let offset = source.find("o.Or").unwrap() + 4;
            assert_eq!(
                complete_with_schema(&source, offset, &tables).unwrap().1,
                [(spelling.into(), SuggestionKind::Column)]
            );
        }
    }

    #[test]
    fn oracle_sql_completion_follows_adodb_connection_and_schema() {
        let candidates = |connection, query| {
            let source = format!("cn = \"{connection}\"\nq = \"{query}");
            complete(&source, source.len()).unwrap().1
        };
        for connection in [
            "Provider=OraOLEDB.Oracle;Data Source=Example",
            "Driver={Oracle in OraClient19Home1}",
            "Provider=OraOLEDB.Oracle.1",
            "Provider=MSDAORA.1",
        ] {
            assert!(candidates(connection, "SELECT NV").contains(&("NVL".into(), SuggestionKind::Function)));
            assert!(candidates(connection, "SELECT * FROM Employee CONN").contains(&("CONNECT BY".into(), SuggestionKind::Keyword)));
            assert!(candidates(connection, "SELECT * FROM Employee ORDER SIB").contains(&("SIBLINGS BY".into(), SuggestionKind::Keyword)));
            assert!(!candidates(connection, "SELECT * FROM Employee LIM").iter().any(|(name, _)| name == "LIMIT"));
        }

        let tables = TableSchema::from([(
            "orders".into(),
            ("Orders".into(), vec!["Order Date".into()]),
        )]);
        let source = "cn = \"Provider=OraOLEDB.Oracle\"\nq = \"SELECT o.Or FROM Orders o\"";
        let offset = source.find("o.Or").unwrap() + "o.Or".len();
        assert_eq!(
            complete_with_schema(source, offset, &tables).unwrap().1,
            [(r#"""Order Date"""#.into(), SuggestionKind::Column)],
        );
    }

    #[test]
    fn vba_sql_completion_joins_static_provider_fragments_only() {
        for (connection, sql_server) in [
            (r#""Provi" & "der=SQLOLEDB""#, true),
            ("\"Driver={ODBC Driver 18\" & _\r\n   \" for SQL Server}\"", true),
            (r#""Provider=SQL" + "NCLI11""#, true),
            (r#""Provider=SQL" & version & "NCLI11""#, false),
            (r#""Provi": other = "der=SQLOLEDB""#, false),
            (r#""Description={note;" & "Driver=SQL Server;}""#, false),
        ] {
            let source = format!("c = {connection}\nq = \"SELECT LE");
            let items = complete(&source, source.len()).unwrap().1;
            assert_eq!(items.contains(&("LEN".into(), SuggestionKind::Function)), sql_server, "{connection}");
        }
    }

    #[test]
    fn vba_sql_completion_skips_provider_lookalikes_inside_connection_values() {
        for connection in [
            "ODBC;Driver={SQL Server Native Client 11.0};Description={a}};Driver=SQLite;z}",
            "Description='it''s;Driver=SQLite;x';Provider='SQLNCLI11.1'",
            "Provider=\"\"SQLOLEDB.1\"\";Description=\"\"東京;Driver=SQLite;x\"\"",
            "Provider=SQLNCLI10;Description={unfinished;Driver=SQLite;",
        ] {
            let source = format!("c = \"{connection}\"\nq = \"SELECT LE");
            let items = complete(&source, source.len()).unwrap().1;
            assert!(items.contains(&("LEN".into(), SuggestionKind::Function)), "{connection}");
            assert!(!items.contains(&("LENGTH".into(), SuggestionKind::Function)));
        }
    }

    #[test]
    fn conflicting_providers_in_other_procedures_do_not_hide_local_sql_functions() {
        let source = concat!(
            "Sub Orders()\n c = \"Provider=SQLOLEDB\"\n q = \"SELECT LE\"\nEnd Sub\n",
            "Private Function Stock() As String\n c = \"Driver={PostgreSQL Unicode}\"\n",
            " q = \"SELECT LE\"\nEnd Function\n",
            "Private Property Get Draft() As String\n c = \"Provider=SQLOLEDB\"\n q = \"SELECT LE"
        );
        for ((start, query), sql_server) in
            source.match_indices("SELECT LE").zip([true, false, true])
        {
            let items = complete(source, start + query.len()).unwrap().1;
            assert_eq!(
                items.contains(&("LEN".into(), SuggestionKind::Function)),
                sql_server
            );
            assert_eq!(
                items.contains(&("LENGTH".into(), SuggestionKind::Function)),
                !sql_server
            );
        }
    }

    #[test]
    fn skips_delimited_sql_text_when_finding_keywords() {
        let source = "SELECT [FROM], '' /* WHERE */ FROM t -- JOIN";
        let words: Vec<_> = sql_words(source).map(|(_, word)| word).collect();
        assert_eq!(words, ["SELECT", "FROM", "t"]);
    }
}
