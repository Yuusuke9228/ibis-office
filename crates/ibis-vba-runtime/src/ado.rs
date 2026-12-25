// SPDX-License-Identifier: AGPL-3.0-only
// Additional terms under AGPL-3.0 section 7(b): see NOTICE.

//! Bounded, read-only ADO cursors. No provider code is loaded from a workbook.
use crate::protocol::{CellValJson, WorkbookSnapshot};
use ibis_vba::{HostError, Value};
use std::{io::Read, path::Path, sync::Arc};
use turso_core::{
    Connection, Database, Numeric, OpenFlags, OpenOptions, PlatformIO, SqliteDialect, Value as Sql,
};
type Result<T> = std::result::Result<T, HostError>;
fn failure(_: impl std::fmt::Display) -> HostError {
    HostError::new(3001, "Cannot open database or execute query")
}
fn limit() -> HostError {
    HostError::new(7, "ADO result limit exceeded")
}

pub(crate) enum Source {
    Local(Arc<Connection>),
    #[cfg(any(windows, feature = "odbc"))]
    Odbc(odbc_api::Connection<'static>),
}

// The user supplies the driver and read-only account in the system DSN.
// Never forward driver names, paths, credentials or connection options from VBA.
pub(crate) fn dsn(name: &str) -> Result<Source> {
    let allowed = std::env::var("IBIS_VBA_READONLY_DSNS").unwrap_or_default();
    if name.is_empty()
        || name.len() > 32
        || !name
            .bytes()
            .all(|c| c.is_ascii_alphanumeric() || b"_-".contains(&c))
        || !allowed.split(',').any(|s| s.trim() == name)
    {
        return Err(HostError::new(70, "DSN is not enabled for macro queries"));
    }
    #[cfg(any(windows, feature = "odbc"))]
    {
        let options = odbc_api::ConnectionOptions {
            login_timeout_sec: Some(5),
            ..Default::default()
        };
        let db = odbc_api::environment()
            .map_err(failure)?
            .connect(name, "", "", options)
            .map_err(failure)?;
        Ok(Source::Odbc(db))
    }
    #[cfg(not(any(windows, feature = "odbc")))]
    Err(HostError::new(3706, "This runtime was built without ODBC"))
}

pub(crate) fn connect(path: &Path, host: &ibis_vba_abi::IbisVbaHostVtable) -> Result<Source> {
    let ext = path
        .extension()
        .and_then(|e| e.to_str())
        .unwrap_or_default()
        .to_ascii_lowercase();
    let f = std::fs::File::open(path).map_err(failure)?;
    let meta = f.metadata().map_err(failure)?;
    if !meta.is_file() {
        return Err(failure("file"));
    }
    let dialect = OpenOptions::new(Arc::new(SqliteDialect));
    let conn = match ext.as_str() {
        "db" | "sqlite" | "sqlite3" => {
            let mut magic = [0; 16];
            f.take(16).read_exact(&mut magic).map_err(failure)?;
            if &magic != b"SQLite format 3\0" {
                return Err(failure("signature"));
            }
            let name = crate::sqlite_schema::normalize_turso_path(path).map_err(failure)?;
            let io = Arc::new(PlatformIO::new().map_err(failure)?);
            Database::open(io, &name, dialect.flags(OpenFlags::ReadOnly))
                .map_err(failure)?
                .connect()
                .map_err(failure)?
        }
        "xlsx" => {
            let mut bytes = Vec::new();
            f.take(16 * 1024 * 1024 + 1)
                .read_to_end(&mut bytes)
                .map_err(failure)?;
            if bytes.len() > 16 * 1024 * 1024 {
                return Err(limit());
            }
            let Some((ibis_vba_abi::IBIS_VBA_OK, data)) =
                host.invoke(ibis_vba_abi::HOST_OP_READ_XLSX, &bytes)
            else {
                return Err(failure("xlsx"));
            };
            let book: WorkbookSnapshot = serde_json::from_slice(&data).map_err(failure)?;
            let c = Database::open(Arc::new(turso_core::MemoryIO::new()), ":memory:", dialect)
                .map_err(failure)?
                .connect()
                .map_err(failure)?;
            c.execute("BEGIN").map_err(failure)?;
            for sheet in book.sheets {
                if sheet.cells.is_empty() {
                    continue;
                }
                let width = sheet
                    .cells
                    .iter()
                    .map(|v| v.col as usize + 1)
                    .max()
                    .unwrap_or(0);
                if width > 256 {
                    return Err(limit());
                }
                let table = format!("[{}$]", sheet.name);
                if sheet.name.contains([']', char::from(0)]) {
                    return Err(failure("sheet"));
                }
                let mut headers = (1..=width).map(|i| format!("F{i}")).collect::<Vec<_>>();
                let mut rows = std::collections::BTreeMap::new();
                for cell in sheet.cells {
                    let col = cell.col as usize;
                    if cell.row == 0 {
                        if let CellValJson::Text(h) = cell.value
                            && !h.is_empty()
                        {
                            headers[col] = h
                        }
                        continue;
                    }
                    let row = rows
                        .entry(cell.row)
                        .or_insert_with(|| vec!["NULL".to_string(); width]);
                    row[col] = match cell.value {
                        CellValJson::Number(v) => v.to_string(),
                        CellValJson::Bool(v) => i32::from(v).to_string(),
                        CellValJson::Text(v) => format!("'{}'", v.replace("'", "''")),
                        _ => "NULL".into(),
                    };
                    if rows.len() * width > 65536 {
                        return Err(limit());
                    }
                }
                let names = headers
                    .iter()
                    .map(|h| {
                        format!(
                            "{}{}{}",
                            char::from(34),
                            h.replace(char::from(34), "\"\""),
                            char::from(34)
                        )
                    })
                    .collect::<Vec<_>>()
                    .join(",");
                c.execute(format!("CREATE TABLE {table} ({names})"))
                    .map_err(failure)?;
                for row in rows.values() {
                    c.execute(format!("INSERT INTO {table} VALUES ({})", row.join(",")))
                        .map_err(failure)?;
                }
            }
            c.execute("COMMIT").map_err(failure)?;
            c
        }
        _ => return Err(HostError::new(3706, "Unsupported data provider")),
    };
    conn.set_query_only(true);
    Ok(Source::Local(conn))
}

#[derive(Default)]
pub(crate) struct Cursor {
    pub names: Vec<String>,
    pub rows: Vec<Vec<Value>>,
    pub pos: usize,
    pub owner: Option<usize>,
    pub static_cursor: bool,
}
impl Cursor {
    pub fn query(
        source: &Source,
        sql: &str,
        owner: Option<usize>,
        static_cursor: bool,
    ) -> Result<Self> {
        let sql = sql.trim().strip_suffix(';').unwrap_or(sql.trim());
        let lower = sql.to_ascii_lowercase();
        if sql.len() > 32768
            || lower.split_whitespace().next() != Some("select")
            || sql.contains([';', char::from(0)])
            || lower.contains("--")
            || lower.contains("/*")
            || [
                "load_extension",
                "readfile",
                "writefile",
                "pragma",
                "sqlite_dbpage",
                "attach",
                "zeroblob",
                "randomblob",
                "printf",
                "group_concat",
                "recursive",
            ]
            .iter()
            .any(|s| lower.contains(s))
        {
            return Err(HostError::new(
                70,
                "Only a single read-only SELECT is allowed",
            ));
        }
        let conn = match source {
            Source::Local(c) => c,
            #[cfg(any(windows, feature = "odbc"))]
            Source::Odbc(c) => return Self::odbc(c, sql, owner, static_cursor),
        };
        let mut stmt = conn.prepare(sql).map_err(failure)?;
        stmt.set_query_timeout_override(Some(Some(std::time::Duration::from_secs(5))));
        let count = stmt.num_columns();
        if count == 0 || count > 256 || stmt.parameters_count() != 0 {
            return Err(failure("columns"));
        }
        let names = (0..count)
            .map(|i| stmt.get_column_name(i).to_string())
            .collect();
        let mut rows = Vec::new();
        let mut remaining = 8 * 1024 * 1024usize;
        while let Some(row) = stmt
            .run_one_step_blocking(|| Ok(()), || Ok(()))
            .map_err(failure)?
        {
            if (rows.len() + 1) * count > 65536 {
                return Err(limit());
            }
            let mut cells = Vec::new();
            for v in row.get_values() {
                cells.push(match v {
                    Sql::Null => Value::Null,
                    Sql::Text(s) => {
                        remaining = remaining.checked_sub(s.as_str().len()).ok_or_else(limit)?;
                        Value::Text(s.as_str().to_owned())
                    }
                    Sql::Numeric(Numeric::Integer(n)) => i32::try_from(*n)
                        .map(Value::Long)
                        .unwrap_or(Value::LongLong(*n)),
                    Sql::Numeric(n) => Value::Double(n.to_f64()),
                    Sql::Blob(_) => return Err(HostError::new(13, "Unsupported binary column")),
                });
            }
            rows.push(cells);
        }
        Ok(Self {
            names,
            rows,
            pos: 0,
            owner,
            static_cursor,
        })
    }
}

#[cfg(any(windows, feature = "odbc"))]
impl Cursor {
    fn odbc(
        db: &odbc_api::Connection<'_>,
        sql: &str,
        owner: Option<usize>,
        static_cursor: bool,
    ) -> Result<Self> {
        use odbc_api::{Cursor as _, DataType, ResultSetMetadata};
        // Keep remote queries to projections, filters, grouping and ordinary aggregates.
        if !sql
            .bytes()
            .all(|b| b.is_ascii_alphanumeric() || b" _,.*()=<>".contains(&b))
        {
            return Err(HostError::new(70, "Unsupported remote SQL syntax"));
        }
        let normalized = sql
            .to_ascii_lowercase()
            .replace('(', " ( ")
            .replace(')', " ) ")
            .replace(',', " , ");
        let mut prev = "";
        for token in normalized.split_whitespace() {
            if matches!(
                token,
                "into"
                    | "outfile"
                    | "dumpfile"
                    | "union"
                    | "for"
                    | "lock"
                    | "procedure"
                    | "exec"
                    | "execute"
                    | "set"
                    | "create"
                    | "drop"
                    | "update"
                    | "delete"
                    | "insert"
                    | "alter"
                    | "grant"
                    | "call"
                    | "waitfor"
                    | "shutdown"
            ) || token == "("
                && !matches!(
                    prev,
                    "count" | "min" | "max" | "avg" | "sum" | "in" | "where" | "and" | "or"
                )
            {
                return Err(HostError::new(70, "Unsupported remote SQL expression"));
            }
            prev = token;
        }
        let mut cur = db
            .execute(sql, (), Some(5))
            .map_err(failure)?
            .ok_or_else(|| failure("query"))?;
        let n = cur.num_result_cols().map_err(failure)?;
        if !(1..=256).contains(&n) {
            return Err(limit());
        }
        let mut result = Self {
            owner,
            static_cursor,
            ..Self::default()
        };
        let mut types = Vec::new();
        for i in 1..=n as u16 {
            result.names.push(cur.col_name(i).map_err(failure)?);
            types.push(cur.col_data_type(i).map_err(failure)?);
        }
        let mut buf = Vec::new();
        let mut budget = 4 * 1024 * 1024usize;
        while let Some(mut row) = cur.next_row().map_err(failure)? {
            if (result.rows.len() + 1) * types.len() > 65536 {
                return Err(limit());
            }
            let mut fields = Vec::new();
            for (i, ty) in types.iter().enumerate() {
                buf.clear();
                if !row.get_wide_text(i as u16 + 1, &mut buf).map_err(failure)? {
                    fields.push(Value::Null);
                    continue;
                }
                budget = budget.checked_sub(buf.len()).ok_or_else(limit)?;
                let text = String::from_utf16(&buf).map_err(failure)?;
                fields.push(match ty {
                    DataType::Integer | DataType::SmallInt | DataType::TinyInt => {
                        Value::Long(text.parse().map_err(failure)?)
                    }
                    DataType::BigInt => Value::LongLong(text.parse().map_err(failure)?),
                    DataType::Double
                    | DataType::Numeric { .. }
                    | DataType::Real
                    | DataType::Decimal { .. }
                    | DataType::Float { .. } => Value::Double(text.parse().map_err(failure)?),
                    DataType::Binary { .. }
                    | DataType::Varbinary { .. }
                    | DataType::LongVarbinary { .. } => {
                        return Err(HostError::new(13, "Unsupported binary column"));
                    }
                    _ => Value::Text(text),
                });
            }
            result.rows.push(fields);
        }
        Ok(result)
    }
}
