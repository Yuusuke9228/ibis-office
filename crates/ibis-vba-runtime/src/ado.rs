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

// VBA arrays store each byte in a separate indexed slot. Charge for the
// expanded representation, not only for the provider's packed bytes.
const MAX_BINARY: usize = 65_536;
pub(crate) fn byte_array(bytes: &[u8]) -> Result<Value> {
    if bytes.len() > MAX_BINARY {
        return Err(limit());
    }
    let array = ibis_vba::VbaArray::from_typed_automation_values(
        17,
        vec![(0, bytes.len() as i32 - 1)],
        bytes.iter().copied().map(Value::Byte).collect(),
    )
    .ok_or_else(limit)?;
    Ok(Value::Array(Box::new(array)))
}

#[cfg(any(windows, feature = "odbc", test))]
fn exact_decimal(text: &str) -> Result<Value> {
    let digits = text.strip_prefix(['-', '+']).unwrap_or(text);
    let (whole, fraction) = digits.split_once('.').unwrap_or((digits, ""));
    if whole.is_empty() && fraction.is_empty()
        || !whole
            .bytes()
            .chain(fraction.bytes())
            .all(|c| c.is_ascii_digit())
    {
        return Err(HostError::new(13, "Invalid decimal"));
    }
    let overflow = || HostError::new(6, "Decimal overflow");
    let fraction = fraction.trim_end_matches('0');
    let n = format!("{whole}{fraction}")
        .parse::<i128>()
        .map_err(|_| overflow())?;
    Value::from_decimal_parts(
        if text.starts_with('-') { -n } else { n },
        fraction.len() as u32,
    )
    .ok_or_else(overflow)
}

pub(crate) enum Source {
    Local(Arc<Connection>),
    #[cfg(any(windows, feature = "odbc"))]
    Odbc(odbc_api::Connection<'static>),
}

// The user supplies the driver and read-only account in the system DSN.
// Never forward driver names, paths, credentials or connection options from VBA.
pub(crate) fn dsn(name: &str, writable: bool) -> Result<Source> {
    let allowed = std::env::var("IBIS_VBA_READONLY_DSNS").unwrap_or_default();
    if name.is_empty()
        || name.len() > 32
        || !name
            .bytes()
            .all(|c| c.is_ascii_alphanumeric() || b"_-".contains(&c))
        || (!writable && !allowed.split(',').any(|s| s.trim() == name))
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

#[derive(Clone, Copy, Debug, PartialEq)]
pub(crate) struct FieldInfo {
    pub size: i32,
    pub precision: u8,
    pub scale: u8,
}

impl FieldInfo {
    #[cfg(any(windows, feature = "odbc"))]
    fn from_column(kind: i32, ty: &odbc_api::DataType) -> Self {
        // ADO reports 255 for an inapplicable precision or scale. Column
        // widths for strings are in characters, ActualSize is in bytes.
        let width = ty
            .column_size()
            .and_then(|n| i32::try_from(n.get()).ok())
            .unwrap_or(-1);
        let digits = u8::try_from(ty.decimal_digits()).unwrap_or(255);
        let (size, precision, scale) = match kind {
            16 | 17 => (1, 3, 255),
            2 | 18 => (2, 5, 255),
            3 | 19 => (4, 10, 255),
            20 => (8, 19, 255),
            21 => (8, 20, 255),
            4 => (4, 7, 255),
            5 => (8, 15, 255),
            6 => (8, u8::try_from(width).unwrap_or(255), 255),
            11 => (2, 255, 255),
            72 => (16, 255, 255),
            131 => (19, u8::try_from(width).unwrap_or(255), digits),
            133 | 134 => (6, 255, 255),
            135 => (
                16,
                match digits {
                    0 => 19,
                    1..=9 => 20 + digits,
                    _ => 255,
                },
                digits,
            ),
            _ => (width, 255, 255),
        };
        Self {
            size,
            precision,
            scale,
        }
    }
}

#[derive(Default)]
pub(crate) struct Cursor {
    pub field_types: Vec<i32>,
    pub metadata: Vec<FieldInfo>,
    pub provider_types: Vec<Vec<u8>>,
    pub names: Vec<String>,
    pub rows: Vec<Vec<Value>>,
    pub pos: usize,
    pub owner: Option<usize>,
    pub static_cursor: bool,
    pub next: Option<Box<Cursor>>,
    pub affected: Option<i32>,
}
impl Cursor {
    pub(crate) fn actual_size(&self, col: usize) -> Result<i32> {
        let v = self
            .rows
            .get(self.pos)
            .and_then(|r| r.get(col))
            .ok_or_else(|| HostError::new(3021, "No current record"))?;
        let kind = self
            .field_types
            .get(col)
            .copied()
            .ok_or_else(|| HostError::new(3265, "Unknown field"))?;
        let size = match (kind, v) {
            (_, Value::Null) => 0,
            (128 | 204 | 205, Value::Array(a)) if a.element_type_code() == 17 => {
                let &[(lo, hi)] = a.bounds() else {
                    return Err(failure("Binary field"));
                };
                let n = hi
                    .checked_sub(lo)
                    .and_then(|n| n.checked_add(1))
                    .ok_or_else(limit)?;
                // MSDASQL counts only the XML payload but returns the BOM in Value.
                if kind == 205
                    && n >= 2
                    && self.provider_types.get(col).is_some_and(|ty| ty == b"xml")
                    && a.value_at(&[lo]) == Some(Value::Byte(255))
                    && a.value_at(&[lo + 1]) == Some(Value::Byte(254))
                {
                    n - 2
                } else {
                    n
                }
            }
            (130 | 202 | 203, Value::Text(t)) => {
                i32::try_from(t.encode_utf16().count() * 2).map_err(|_| limit())?
            }
            (129 | 200 | 201, Value::Text(t)) if t.is_ascii() => {
                i32::try_from(t.len()).map_err(|_| limit())?
            }
            (129 | 200 | 201 | 12, _) => -1,
            _ => self.metadata.get(col).map_or(-1, |m| m.size),
        };
        Ok(size)
    }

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
                    Sql::Blob(bytes) => {
                        remaining = remaining
                            .checked_sub(bytes.len().saturating_mul(128))
                            .ok_or_else(limit)?;
                        byte_array(bytes)?
                    }
                });
            }
            rows.push(cells);
        }
        // SQLite has dynamic column affinity. Infer from non-null values,
        // retaining adVariant for heterogeneous or untyped columns.
        let field_types = (0..count)
            .map(|col| {
                let mut kinds = rows.iter().map(|r| &r[col]).filter_map(|v| match v {
                    Value::Null => None,
                    Value::Long(_) => Some(3),
                    Value::LongLong(_) => Some(20),
                    Value::Text(_) => Some(202),
                    Value::Double(_) => Some(5),
                    Value::Array(_) => Some(204),
                    _ => Some(12),
                });
                let first = kinds.next().unwrap_or(12);
                if kinds.all(|k| k == first) { first } else { 12 }
            })
            .collect();
        Ok(Self {
            field_types,
            metadata: Vec::new(),
            provider_types: Vec::new(),
            names,
            rows,
            pos: 0,
            owner,
            static_cursor,
            next: None,
            affected: None,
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
        // Keep remote queries to projections, filters, grouping and ordinary aggregates.
        let mut quoted = false;
        for b in sql.bytes() {
            match b {
                b'[' if !quoted => quoted = true,
                b']' if quoted => quoted = false,
                b'[' | b']' => return Err(HostError::new(70, "Invalid identifier")),
                b'$' if !quoted => return Err(HostError::new(70, "Invalid identifier")),
                _ => {}
            }
        }
        if quoted
            || !sql
                .bytes()
                .all(|b| b.is_ascii_alphanumeric() || b" _,.*()=<>[]$".contains(&b))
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
        Self::fetch_odbc(db, sql, owner, static_cursor, false)?.ok_or_else(|| failure("query"))
    }

    pub(super) fn approved_rows(source: &Source, sql: &str, owner: usize) -> Result<Self> {
        let Source::Odbc(db) = source else {
            return Err(HostError::new(70, "Expected ODBC connection"));
        };
        Self::fetch_odbc(db, sql, Some(owner), false, true)?.ok_or_else(|| failure("query"))
    }

    pub(super) fn execute_native(source: &Source, sql: &str, owner: usize) -> Result<Option<Self>> {
        let Source::Odbc(db) = source else {
            return Err(HostError::new(70, "Expected ODBC connection"));
        };
        if sql.len() > 32768 || sql.trim().is_empty() || sql.contains(char::from(0)) {
            return Err(HostError::new(5, "Invalid native command"));
        }
        Self::fetch_odbc(db, sql, Some(owner), false, true)
    }

    fn fetch_odbc(
        db: &odbc_api::Connection<'_>,
        sql: &str,
        owner: Option<usize>,
        static_cursor: bool,
        multiple: bool,
    ) -> Result<Option<Self>> {
        Self::bound_odbc(db, sql, owner, static_cursor, multiple, ())
    }

    pub(crate) fn bound_odbc(
        db: &odbc_api::Connection<'_>,
        sql: &str,
        owner: Option<usize>,
        static_cursor: bool,
        multiple: bool,
        params: impl odbc_api::ParameterCollectionRef,
    ) -> Result<Option<Self>> {
        use odbc_api::handles::{SqlResult, Statement};
        use odbc_api::{Cursor as _, DataType, ResultSetMetadata};
        let mut stmt = db.preallocate().map_err(failure)?;
        // ACE file drivers reject SQL_ATTR_QUERY_TIMEOUT. Never retry SQL itself.
        match stmt.set_query_timeout_sec(5) {
            Ok(()) => (),
            Err(odbc_api::Error::Diagnostics {
                record,
                function: "SQLSetStmtAttr",
            }) if record.state.as_str() == "HYC00"
                && record.native_error == 106
                && std::env::var("IBIS_VBA_ACE_FILE_DRIVER").as_deref() == Ok("1") => {}
            Err(e) => return Err(failure(e)),
        }
        // Keep the handle even if the first statement produced only a row count.
        let _ = stmt
            .execute(sql, params)
            .map_err(failure)?
            .map(|c| c.into_stmt());
        let mut handle = stmt.into_handle();
        let mut budget = 4 * 1024 * 1024usize;
        let mut cells = 65536usize;
        let mut head: Option<Box<Self>> = None;
        let mut tail = &mut head;
        for step in 0..=64 {
            if step > 0 {
                // SAFETY: synchronous statement, no bound buffers or outstanding
                // cursor references. The previous rowset has been consumed.
                match unsafe { handle.more_results() } {
                    SqlResult::NoData => return Ok(head.map(|item| *item)),
                    SqlResult::Success(()) | SqlResult::SuccessWithInfo(()) => (),
                    _ => return Err(failure("next result")),
                }
            }
            if step == 64 {
                return Err(limit());
            }
            let n = match handle.num_result_cols() {
                SqlResult::Success(n) | SqlResult::SuccessWithInfo(n) => n,
                _ => return Err(failure("column count")),
            };
            if n == 0 {
                if !multiple {
                    return Ok(None);
                }
                let count = match handle.row_count() {
                    SqlResult::Success(n) | SqlResult::SuccessWithInfo(n) => {
                        i32::try_from(n).map_err(|_| limit())?
                    }
                    _ => return Err(failure("affected rows")),
                };
                tail = &mut tail
                    .insert(Box::new(Self {
                        owner,
                        affected: Some(count),
                        ..Self::default()
                    }))
                    .next;
                continue;
            }
            if !(1..=256).contains(&n) {
                return Err(limit());
            }
            // Decimal precision and scale alone cannot distinguish money
            // from decimal(19,4). Read the provider's type name before fetch.
            let provider_types: Vec<_> = (1..=n as u16)
                .map(|column| {
                    let mut buf = [0u8; 128];
                    let mut len = 0i16;
                    // SAFETY: the statement is live and has no active borrow.
                    // SQL_DESC_TYPE_NAME writes at most the supplied byte count.
                    let status = unsafe {
                        odbc_api::sys::SQLColAttribute(
                            handle.as_sys(),
                            column,
                            odbc_api::sys::Desc::TypeName,
                            buf.as_mut_ptr().cast(),
                            buf.len() as i16,
                            &mut len,
                            std::ptr::null_mut(),
                        )
                    };
                    if status == odbc_api::sys::SqlReturn::SUCCESS && (0..128).contains(&len) {
                        buf[..len as usize].make_ascii_lowercase();
                        buf[..len as usize].to_vec()
                    } else {
                        Vec::new()
                    }
                })
                .collect();
            // SQL_DESC_UNSIGNED is a numeric SQLLEN attribute. Read it before
            // handing ownership of the statement to the cursor.
            let unsigned: Vec<_> = (1..=n as u16)
                .map(|column| {
                    let mut flag = 0isize;
                    // SAFETY: the statement is live and the output is one SQLLEN.
                    let status = unsafe {
                        odbc_api::sys::SQLColAttribute(
                            handle.as_sys(),
                            column,
                            odbc_api::sys::Desc::Unsigned,
                            std::ptr::null_mut(),
                            0,
                            std::ptr::null_mut(),
                            &mut flag,
                        )
                    };
                    (status == odbc_api::sys::SqlReturn::SUCCESS).then_some(flag != 0)
                })
                .collect();
            // SAFETY: SQLNumResultCols just confirmed an active rowset.
            let mut cur = unsafe { odbc_api::CursorImpl::new(handle) };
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
            result.field_types = types
                .iter()
                .enumerate()
                .map(|(i, ty)| match ty {
                    DataType::Numeric { .. } | DataType::Decimal { .. }
                        if matches!(provider_types[i].as_slice(), b"money" | b"smallmoney") =>
                    {
                        6
                    }
                    DataType::Other { data_type, .. } if data_type.0 == -11 => 72,
                    DataType::Other { data_type, .. }
                        if matches!(data_type.0, -154 | -155)
                            && matches!(
                                provider_types[i].as_slice(),
                                b"time" | b"datetimeoffset"
                            ) =>
                    {
                        128
                    }
                    DataType::Other { data_type, .. }
                        if data_type.0 == -152 && provider_types[i] == b"xml" =>
                    {
                        205
                    }
                    DataType::Integer if unsigned[i] == Some(true) => 19,
                    DataType::SmallInt if unsigned[i] == Some(true) => 18,
                    DataType::BigInt if unsigned[i] == Some(true) => 21,
                    DataType::TinyInt if unsigned[i] == Some(false) => 16,
                    DataType::Integer => 3,
                    DataType::SmallInt => 2,
                    DataType::TinyInt => 17,
                    DataType::BigInt => 20,
                    DataType::Bit => 11,
                    DataType::Real => 4,
                    DataType::Double | DataType::Float { .. } => 5,
                    DataType::Numeric { .. } | DataType::Decimal { .. } => 131,
                    DataType::Date => 133,
                    DataType::Time { .. } => 134,
                    DataType::Timestamp { .. } => 135,
                    DataType::Binary { .. } => 128,
                    DataType::Varbinary { .. } => 204,
                    DataType::LongVarbinary { .. } => 205,
                    DataType::Char { .. } => 129,
                    DataType::WChar { .. } => 130,
                    DataType::Varchar { .. } => 200,
                    DataType::WVarchar { .. } => 202,
                    DataType::LongVarchar { .. } => 201,
                    DataType::WLongVarchar { .. } => 203,
                    _ => 12,
                })
                .collect();
            result.provider_types = provider_types;
            result.metadata = result
                .field_types
                .iter()
                .zip(&types)
                .map(|(&kind, ty)| FieldInfo::from_column(kind, ty))
                .collect();
            let mut buf = Vec::new();
            let mut binary = Vec::new();
            while let Some(mut row) = cur.next_row().map_err(failure)? {
                cells = cells.checked_sub(types.len()).ok_or_else(limit)?;
                let mut fields = Vec::new();
                for (i, ty) in types.iter().enumerate() {
                    if matches!(result.field_types[i], 128 | 204 | 205) {
                        use odbc_api::{buffers::Indicator, parameter::VarBinarySliceMut};
                        binary.resize(MAX_BINARY, 0u8);
                        let mut data =
                            VarBinarySliceMut::from_buffer(binary.as_mut_slice(), Indicator::Null);
                        row.get_data(i as u16 + 1, &mut data).map_err(failure)?;
                        if !data.is_complete() {
                            return Err(limit());
                        }
                        fields.push(if let Some(bytes) = data.as_slice() {
                            budget = budget
                                .checked_sub(bytes.len().saturating_mul(64))
                                .ok_or_else(limit)?;
                            byte_array(bytes)?
                        } else {
                            Value::Null
                        });
                        continue;
                    }
                    buf.clear();
                    if !row.get_wide_text(i as u16 + 1, &mut buf).map_err(failure)? {
                        fields.push(Value::Null);
                        continue;
                    }
                    budget = budget.checked_sub(buf.len()).ok_or_else(limit)?;
                    let text = String::from_utf16(&buf).map_err(failure)?;
                    fields.push(match ty {
                        _ if matches!(result.field_types[i], 72 | 6 | 16..=19 | 21) => {
                            provider_value(result.field_types[i], &text)?
                        }
                        DataType::Integer => Value::Long(text.parse().map_err(failure)?),
                        DataType::SmallInt | DataType::TinyInt => {
                            Value::Integer(text.parse().map_err(failure)?)
                        }
                        DataType::BigInt => Value::LongLong(text.parse().map_err(failure)?),
                        DataType::Double | DataType::Float { .. } => {
                            Value::Double(text.parse().map_err(failure)?)
                        }
                        DataType::Numeric { .. } | DataType::Decimal { .. } => {
                            exact_decimal(&text)?
                        }
                        DataType::Real => Value::Single(text.parse().map_err(failure)?),
                        DataType::Bit => Value::Boolean(match text.as_str() {
                            "1" | "-1" => true,
                            "0" => false,
                            _ => return Err(failure("Invalid bit")),
                        }),
                        DataType::Timestamp { .. } | DataType::Date => {
                            Value::from_iso_document_date(&text.replacen(' ', "T", 1))
                                .ok_or_else(|| HostError::new(13, "Invalid date"))?
                        }
                        DataType::Time { .. } => {
                            Value::from_iso_document_date(&format!("1899-12-30T{text}"))
                                .ok_or_else(|| HostError::new(13, "Invalid time"))?
                        }
                        _ => Value::Text(text),
                    });
                }
                result.rows.push(fields);
            }
            tail = &mut tail.insert(Box::new(result)).next;
            if !multiple {
                return Ok(head.map(|item| *item));
            }
            handle = cur.into_stmt();
        }
        Err(limit())
    }
}

#[cfg(windows)]
#[test]
#[ignore = "requires a private directory containing the Excel SalesProbe fixtures"]
fn excel_odbc_sales() {
    use odbc_api::{ConnectionOptions, environment};
    let root = std::env::var("IBIS_ODBC_SALES").unwrap();
    assert!(!root.contains([';', '{', '}']));
    let driver = std::env::var("IBIS_ODBC_TEST_DRIVER").unwrap();
    let writable = Path::new(&root).join(format!("rollback-{}.accdb", std::process::id()));
    if driver == "access" {
        let mut original = std::fs::File::open(Path::new(&root).join("sales.accdb")).unwrap();
        let mut copy = std::fs::File::create_new(&writable).unwrap();
        std::io::copy(&mut original, &mut copy).unwrap();
    }
    let (source, table) = match driver.as_str() {
        "excel" => (
            format!(
                r"Driver={{Microsoft Excel Driver (*.xls, *.xlsx, *.xlsm, *.xlsb)}};DBQ={root}\sales252.xlsx;ReadOnly=1;"
            ),
            "[Data$]",
        ),
        "dbase" => (
            format!(
                "Driver={{Microsoft Access dBASE Driver (*.dbf, *.ndx, *.mdx)}};DBQ={root};ReadOnly=1;"
            ),
            "[sales.dbf]",
        ),
        "text" => (
            format!(
                "Driver={{Microsoft Access Text Driver (*.txt, *.csv)}};DBQ={root};ReadOnly=1;"
            ),
            "[sales.csv]",
        ),
        "access" => (
            format!(
                r"Driver={{Microsoft Access Driver (*.mdb, *.accdb)}};DBQ={};ReadOnly=0;",
                writable.display()
            ),
            "Sales",
        ),
        _ => panic!("unknown fixture"),
    };
    let db = environment()
        .unwrap()
        .connect_with_connection_string(&source, ConnectionOptions::default())
        .unwrap();
    let sql = format!("SELECT Team, SUM(Amount) AS Total FROM {table} GROUP BY Team ORDER BY Team");
    let source = Source::Odbc(db);
    if driver == "access" {
        source.transaction("begintrans").unwrap();
        source
            .write("INSERT INTO Sales (Team,Amount) VALUES ('RollbackProbe',42)")
            .unwrap();
        source
            .write("UPDATE Sales SET Amount=17 WHERE Team='RollbackProbe'")
            .unwrap();
        let updated = Cursor::query(
            &source,
            "SELECT Amount FROM Sales WHERE Amount=17",
            None,
            false,
        )
        .unwrap();
        assert_eq!(updated.rows.len(), 1);
        source
            .write("DELETE FROM Sales WHERE Team='RollbackProbe'")
            .unwrap();
        source
            .write("INSERT INTO Sales (Team,Amount) VALUES ('RollbackProbe',42)")
            .unwrap();
        source.transaction("rollbacktrans").unwrap();
    }
    let rs = Cursor::query(&source, &sql, None, false).unwrap();
    assert_eq!(rs.rows.len(), 2);
    for (row, (team, total)) in rs.rows.iter().zip([("North", "16"), ("South", "9")]) {
        assert_eq!(row[0].text(), team);
        assert_eq!(row[1].text(), total);
    }
    drop(source);
    if driver == "access" {
        std::fs::remove_file(writable).unwrap();
    }
}

#[cfg(any(windows, feature = "odbc"))]
pub(super) fn approved_sql(sql: &str, grant: Option<&str>) -> bool {
    // Never normalize, expand variables, concatenate, or accept a prefix.
    !sql.trim().is_empty() && sql.len() <= 32768 && !sql.contains([';', '\0']) && grant == Some(sql)
}

#[cfg(all(test, any(windows, feature = "odbc")))]
#[test]
fn native_sql_requires_exact_operator_grant() {
    let statement = "UPDATE Changes SET Amount=Amount+2 WHERE Id IN (252,253)";
    assert!(approved_sql(statement, Some(statement)));
    assert!(!approved_sql(statement, None));
    assert!(!approved_sql(
        &format!("{statement} OR 1=1"),
        Some(statement)
    ));
    for bad in ["", " ", "DELETE FROM t; DROP TABLE t", "foo\0bar"] {
        assert!(!approved_sql(bad, Some(bad)));
    }
}

/// A write grant belongs to one operator-selected workbook and one DSN.
/// Do not accept an alias for a read-only DSN, or a workbook-selected path.
pub(crate) fn write_grant(config: &crate::protocol::SandboxConfig, name: &str) -> bool {
    if config.read_only
        || !config.allow_external_adodb
        || name.is_empty()
        || std::env::var("IBIS_VBA_WRITE_DSN").as_deref() != Ok(name)
        || std::env::var("IBIS_VBA_READONLY_DSNS")
            .unwrap_or_default()
            .split(',')
            .any(|v| v.trim().eq_ignore_ascii_case(name))
    {
        return false;
    }
    let (Some(configured), Some(actual)) = (
        std::env::var_os("IBIS_VBA_WRITE_BOOK"),
        config.workbook_path.as_deref(),
    ) else {
        return false;
    };
    let path = Path::new(actual);
    path.is_absolute()
        && path.is_file()
        && path == Path::new(&configured)
        && path.canonicalize().is_ok_and(|p| {
            #[cfg(windows)]
            let p = std::path::PathBuf::from(p.to_string_lossy().trim_start_matches(r"\\?\"));
            p == path
        })
}

#[cfg(any(windows, feature = "odbc"))]
impl Source {
    pub fn transaction(&self, action: &str) -> Result<()> {
        let Self::Odbc(c) = self else {
            return Err(HostError::new(70, "Read-only source"));
        };
        match action {
            "begintrans" => c.set_autocommit(false).map_err(failure),
            "committrans" => c.commit().map_err(failure),
            "rollbacktrans" => c.rollback().map_err(failure),
            _ => unreachable!(),
        }
    }

    pub fn write(&self, sql: &str) -> Result<i32> {
        let Self::Odbc(_) = self else {
            return Err(HostError::new(70, "Read-only source"));
        };
        let deny = || HostError::new(70, "Expected a single literal INSERT, UPDATE or DELETE");
        let sql = sql.trim().strip_suffix(';').unwrap_or(sql.trim()).trim();
        if sql.len() > 32768 {
            return Err(limit());
        }
        // Only direct columns and literal values. No expressions, procedures or multiple statements.
        let mut tokens = Vec::new();
        let mut input = sql;
        while !input.is_empty() {
            if tokens.len() > 1024 {
                return Err(limit());
            }
            let end = match input.as_bytes()[0] {
                b'(' | b')' | b',' | b'=' => 1,
                39 => {
                    let i = input[1..].find(char::from(39)).ok_or_else(deny)? + 2;
                    if input[..i]
                        .chars()
                        .any(|c| c.is_control() || c == char::from(92))
                    {
                        return Err(deny());
                    }
                    i
                }
                _ => input
                    .bytes()
                    .take_while(|b| b.is_ascii_alphanumeric() || b"_.-".contains(b))
                    .count(),
            };
            if end == 0 {
                return Err(deny());
            }
            tokens.push(&input[..end]);
            input = input[end..].trim_start();
        }
        let ident = |s: &str| {
            s.as_bytes().first().is_some_and(u8::is_ascii_alphabetic)
                && s.bytes().all(|b| b.is_ascii_alphanumeric() || b == b'_')
        };
        let literal = |s: &str| {
            s.starts_with(char::from(39))
                || s.eq_ignore_ascii_case("null")
                || (s.bytes().all(|c| b"-0123456789.".contains(&c))
                    && s.parse::<f64>().is_ok_and(f64::is_finite))
        };
        let mut t = tokens.into_iter();
        let mut next = || t.next().ok_or_else(deny);
        let op = next()?.to_ascii_lowercase();
        match op.as_str() {
            "insert" => {
                if !next()?.eq_ignore_ascii_case("into") || !ident(next()?) || next()? != "(" {
                    return Err(deny());
                }
                let mut count = 0;
                loop {
                    if !ident(next()?) {
                        return Err(deny());
                    }
                    count += 1;
                    match next()? {
                        ")" => break,
                        "," => (),
                        _ => return Err(deny()),
                    }
                }
                if !next()?.eq_ignore_ascii_case("values") || next()? != "(" {
                    return Err(deny());
                }
                for i in 1..=count {
                    if !literal(next()?) || next()? != if i == count { ")" } else { "," } {
                        return Err(deny());
                    }
                }
            }
            "update" | "delete" => {
                if op == "delete" && !next()?.eq_ignore_ascii_case("from") {
                    return Err(deny());
                }
                if !ident(next()?) {
                    return Err(deny());
                }
                if op == "update"
                    && (!next()?.eq_ignore_ascii_case("set")
                        || !ident(next()?)
                        || next()? != "="
                        || !literal(next()?))
                {
                    return Err(deny());
                }
                if !next()?.eq_ignore_ascii_case("where")
                    || !ident(next()?)
                    || next()? != "="
                    || !literal(next()?)
                {
                    return Err(deny());
                }
            }
            _ => return Err(deny()),
        }
        if t.next().is_some() {
            return Err(deny());
        }
        self.execute_approved(sql)
    }

    // Called only after literal DML validation or an exact operator grant.
    pub(super) fn execute_approved(&self, sql: &str) -> Result<i32> {
        let Self::Odbc(db) = self else {
            return Err(HostError::new(70, "Read-only source"));
        };
        let mut statement = db.preallocate().map_err(failure)?;
        match statement.set_query_timeout_sec(5) {
            Ok(()) => (),
            Err(odbc_api::Error::Diagnostics {
                record,
                function: "SQLSetStmtAttr",
            }) if record.state.as_str() == "HYC00"
                && record.native_error == 106
                && std::env::var("IBIS_VBA_ACE_FILE_DRIVER").as_deref() == Ok("1") => {}
            Err(e) => return Err(failure(e)),
        }
        if statement.execute(sql, ()).map_err(failure)?.is_some() {
            return Err(failure("unexpected rowset"));
        }
        match statement.row_count().map_err(failure)? {
            Some(n) => i32::try_from(n).map_err(|_| limit()),
            None => Ok(-1),
        }
    }
}

#[cfg(windows)]
#[test]
#[ignore = "requires an isolated LocalDB named pipe"]
fn sqlserver_odbc_sales() {
    use odbc_api::{ConnectionOptions, environment};
    let pipe = std::env::var("IBIS_LOCALDB_PIPE").unwrap();
    let key = pipe
        .strip_prefix(r"np:\\.\pipe\LOCALDB#")
        .and_then(|s| s.strip_suffix(r"\tsql\query"))
        .unwrap();
    assert!(!key.is_empty() && key.bytes().all(|b| b.is_ascii_hexdigit()));
    let driver = std::env::var("IBIS_SQLSERVER_DRIVER").unwrap();
    assert!(matches!(
        driver.as_str(),
        "SQL Server" | "ODBC Driver 17 for SQL Server"
    ));
    let source =
        format!("Driver={{{driver}}};Server={pipe};Database=tempdb;Trusted_Connection=Yes;");
    let db = environment()
        .unwrap()
        .connect_with_connection_string(&source, ConnectionOptions::default())
        .unwrap();
    db.set_autocommit(false).unwrap();
    let table = format!("IbisProbe{}", std::process::id());
    db.execute(
        &format!("CREATE TABLE {table} (Team VARCHAR(16), Amount INT)"),
        (),
        Some(5),
    )
    .unwrap();
    let source = Source::Odbc(db);
    let special=Cursor::approved_rows(&source,"SELECT CAST('00112233-4455-6677-8899-aabbccddeeff' AS uniqueidentifier) AS GuidVal,CAST(-123.4567 AS money) AS Cash,CAST('12:34:56.123' AS time(3)) AS ClockVal,CAST('2024-03-01T12:34:56+09:00' AS datetimeoffset(0)) AS Zoned,CAST('<e/>' AS xml) AS Doc,CAST('2024-03-01T12:34:56.125' AS datetime2(3)) AS NewDate",0).unwrap();
    if driver == "SQL Server" {
        assert_eq!(special.rows[0][2].text(), "12:34:56.123");
        assert_eq!(special.rows[0][3].text(), "2024-03-01 12:34:56 +09:00");
        assert_eq!(special.rows[0][4].text(), "<e/>");
        assert_eq!(special.rows[0][5].text(), "2024-03-01 12:34:56.125");
    } else {
        assert_eq!(
            special.rows[0][2],
            byte_array(&[12, 0, 34, 0, 56, 0, 0, 0, 192, 212, 84, 7]).unwrap()
        );
        assert_eq!(
            special.rows[0][3],
            byte_array(&[
                232, 7, 3, 0, 1, 0, 12, 0, 34, 0, 56, 0, 0, 0, 0, 0, 9, 0, 0, 0
            ])
            .unwrap()
        );
        assert_eq!(
            special.rows[0][4],
            byte_array(&[255, 254, 60, 0, 101, 0, 47, 0, 62, 0]).unwrap()
        );
        assert_eq!(special.rows[0][5], Value::Date(45352.52426070602));
    }
    assert_eq!(
        special.rows[0][0].text(),
        "{00112233-4455-6677-8899-AABBCCDDEEFF}"
    );
    assert_eq!(special.rows[0][1], Value::Currency(-1234567));
    assert_eq!(
        special.field_types,
        if driver == "SQL Server" {
            [72, 6, 202, 202, 203, 202]
        } else {
            [72, 6, 128, 128, 205, 135]
        }
    );
    let rs=Cursor::approved_rows(&source,"SELECT CAST(0x007F80FF AS VARBINARY(10)) AS RawData, CAST(NULL AS VARBINARY(10)) AS Absent, CAST(1 AS BIT) AS Flag, CAST(1234.5678 AS DECIMAL(19,4)) AS Price, CAST('20240301 12:00:00' AS DATETIME) AS Stamp, CAST('20240301' AS DATE) AS DayVal, CAST(12 AS SMALLINT) AS SmallVal, CAST(252 AS TINYINT) AS TinyVal, CAST(3.25 AS REAL) AS Rate, CAST(0x AS VARBINARY(10)) AS EmptyData",0).unwrap();
    let legacy = driver == "SQL Server";
    for (i, (size, precision, scale, actual)) in [
        (10, 255, 255, 4),
        (10, 255, 255, 0),
        (2, 255, 255, 2),
        (19, 19, 4, 19),
        (16, 23, 3, 16),
        if legacy {
            (10, 255, 255, 20)
        } else {
            (6, 255, 255, 6)
        },
        (2, 5, 255, 2),
        (1, 3, 255, 1),
        (4, 7, 255, 4),
        (10, 255, 255, 0),
    ]
    .into_iter()
    .enumerate()
    {
        assert_eq!(
            rs.metadata[i],
            FieldInfo {
                size,
                precision,
                scale
            },
            "{}",
            rs.names[i]
        );
        assert_eq!(rs.actual_size(i).unwrap(), actual);
    }
    for (i, (size, actual)) in [
        (16, 16),
        (8, 8),
        (12, if legacy { 24 } else { 12 }),
        (26, if legacy { 52 } else { 20 }),
        (if legacy { 1073741823 } else { -1 }, 8),
        if legacy { (23, 46) } else { (16, 16) },
    ]
    .into_iter()
    .enumerate()
    {
        assert_eq!(special.metadata[i].size, size, "{}", special.names[i]);
        assert_eq!(special.actual_size(i).unwrap(), actual);
    }
    let day = if driver == "SQL Server" {
        Value::Text("2024-03-01".into())
    } else {
        Value::Date(45352.)
    };
    assert_eq!(
        rs.rows[0],
        vec![
            byte_array(&[0, 127, 128, 255]).unwrap(),
            Value::Null,
            Value::Boolean(true),
            Value::from_decimal_parts(12345678, 4).unwrap(),
            Value::Date(45352.5),
            day,
            Value::Integer(12),
            Value::Integer(252),
            Value::Single(3.25),
            byte_array(&[]).unwrap()
        ]
    );
    let day_type = if driver == "SQL Server" { 202 } else { 133 };
    assert_eq!(
        rs.field_types,
        [204, 204, 11, 131, 135, day_type, 2, 17, 4, 204]
    );
    eprintln!("PASS typed data {driver}");

    for (team, value) in [("North", 6), ("South", 9), ("North", 10)] {
        source
            .write(&format!(
                "INSERT INTO {table} (Team,Amount) VALUES ('{team}',{value})"
            ))
            .unwrap();
    }
    let rs = Cursor::query(
        &source,
        &format!("SELECT Team, SUM(Amount) AS Total FROM {table} GROUP BY Team ORDER BY Team"),
        None,
        false,
    )
    .unwrap();
    assert_eq!(rs.rows.len(), 2);
    for (row, (team, total)) in rs.rows.iter().zip([("North", "16"), ("South", "9")]) {
        assert_eq!(row[0].text(), team);
        assert_eq!(row[1].text(), total);
    }
    source
        .execute_approved(&format!(
            "UPDATE {table} SET Amount=Amount+2 WHERE Amount IN (6,10)"
        ))
        .unwrap();
    let sql = format!(
        "WITH sales AS (SELECT Amount FROM {table} WHERE Team='North') SELECT SUM(Amount)*2 FROM sales"
    );
    assert!(Cursor::query(&source, &sql, None, false).is_err());
    let rows = Cursor::approved_rows(&source, &sql, 0).unwrap();
    assert_eq!(rows.rows[0][0].text(), "40");
    let multi = Cursor::execute_native(
        &source,
        "SELECT 40 AS Total; SELECT 32 AS Updated; SELECT 1 AS EmptyResult WHERE 1=0",
        0,
    )
    .unwrap()
    .unwrap();
    assert_eq!(multi.rows[0][0].text(), "40");
    let second = multi.next.unwrap();
    assert_eq!(second.rows[0][0].text(), "32");
    let third = second.next.unwrap();
    assert!(third.rows.is_empty() && third.next.is_none());
    let native = Cursor::execute_native(&source, &sql, 0).unwrap().unwrap();
    assert_eq!(native.rows[0][0].text(), "40");
    let dml = format!("UPDATE {table} SET Amount=Amount-2 WHERE Team='North'");
    let batch = Cursor::execute_native(
        &source,
        &format!("{dml}; SELECT 22 AS V; SELECT 33 AS V"),
        0,
    )
    .unwrap()
    .unwrap();
    assert_eq!(batch.affected, Some(2));
    let first = batch.next.unwrap();
    assert_eq!(first.rows[0][0].text(), "22");
    assert_eq!(first.next.unwrap().rows[0][0].text(), "33");
    let restored = Cursor::execute_native(&source, &sql, 0).unwrap().unwrap();
    assert_eq!(restored.rows[0][0].text(), "32");
    source.transaction("rollbacktrans").unwrap();
}

#[cfg(windows)]
#[test]
#[ignore = "requires a disposable loopback MySQL-compatible database"]
fn mysql_odbc_sales() {
    use odbc_api::{ConnectionOptions, environment};
    let port = std::env::var("IBIS_TEST_PORT")
        .unwrap()
        .parse::<u16>()
        .unwrap();
    assert!(port >= 49152);
    let password = std::env::var("IBIS_TEST_PASSWORD").unwrap();
    assert_eq!(password.len(), 32);
    assert!(password.bytes().all(|b| b.is_ascii_hexdigit()));
    let driver = std::env::var("IBIS_MYSQL_DRIVER").unwrap();
    assert!(matches!(driver.as_str(), "ANSI" | "Unicode"));
    let source = format!(
        "Driver={{MySQL ODBC 8.0 {driver} Driver}};SERVER=127.0.0.1;PORT={port};DATABASE=fixture;UID=probe;PWD={password};"
    );
    let db = environment()
        .unwrap()
        .connect_with_connection_string(&source, ConnectionOptions::default())
        .map_err(failure)
        .unwrap();
    let source = Source::Odbc(db);
    let sql = "SELECT Team, SUM(Amount) AS Total FROM Sales GROUP BY Team ORDER BY Team";
    let rs = Cursor::query(&source, sql, None, false).unwrap();
    assert_eq!(rs.rows.len(), 2);
    for (row, (team, total)) in rs.rows.iter().zip([("North", "16"), ("South", "9")]) {
        assert_eq!(row[0].text(), team);
        assert_eq!(row[1].text(), total);
    }
}

#[test]
fn ado_binary_and_decimal_edges() {
    for data in [&[][..], &[0, 127, 128, 255]] {
        let Value::Array(a) = byte_array(data).unwrap() else {
            panic!()
        };
        assert_eq!(a.bounds(), &[(0, data.len() as i32 - 1)]);
        for (i, byte) in data.iter().enumerate() {
            assert_eq!(a.value_at(&[i as i32]), Some(Value::Byte(*byte)));
        }
    }
    assert!(byte_array(&vec![0; MAX_BINARY + 1]).is_err());
    assert_eq!(
        exact_decimal("-12345678901234567890.123400").unwrap(),
        Value::from_decimal_parts(-123456789012345678901234, 4).unwrap()
    );
    for bad in ["-", "1.2.3", "NaN", "79228162514264337593543950336"] {
        assert!(exact_decimal(bad).is_err());
    }
}

#[test]
fn sqlite_blob_distinguishes_null_empty_and_bytes() {
    let db = Database::open(
        Arc::new(turso_core::MemoryIO::new()),
        ":memory:",
        OpenOptions::new(Arc::new(SqliteDialect)),
    )
    .unwrap();
    let c = db.connect().unwrap();
    c.set_query_only(true);
    let cursor = Cursor::query(
        &Source::Local(c),
        "SELECT X'007F80FF' AS RawData, X'' AS EmptyData, NULL AS Absent",
        None,
        false,
    )
    .unwrap();
    assert_eq!(cursor.field_types, [204, 204, 12]);
    assert_eq!(
        cursor.rows[0],
        [
            byte_array(&[0, 127, 128, 255]).unwrap(),
            byte_array(&[]).unwrap(),
            Value::Null
        ]
    );
}

#[cfg(any(windows, feature = "odbc", test))]
pub(crate) fn provider_value(kind: i32, text: &str) -> Result<Value> {
    Ok(match kind {
        16..=19 | 21 => {
            let overflow = |_| HostError::new(6, "Overflow");
            match kind {
                16 => Value::Integer(i16::from(text.parse::<i8>().map_err(overflow)?)),
                17 => Value::Integer(i16::from(text.parse::<u8>().map_err(overflow)?)),
                18 => Value::Long(i32::from(text.parse::<u16>().map_err(overflow)?)),
                19 => Value::LongLong(i64::from(text.parse::<u32>().map_err(overflow)?)),
                _ => {
                    Value::from_decimal_parts(i128::from(text.parse::<u64>().map_err(overflow)?), 0)
                        .ok_or_else(|| HostError::new(6, "Overflow"))?
                }
            }
        }
        72 => {
            let id = text
                .strip_prefix('{')
                .and_then(|id| id.strip_suffix('}'))
                .unwrap_or(text);
            if id.len() != 36
                || !id.bytes().enumerate().all(|(i, c)| {
                    if matches!(i, 8 | 13 | 18 | 23) {
                        c == b'-'
                    } else {
                        c.is_ascii_hexdigit()
                    }
                })
            {
                return Err(HostError::new(13, "Invalid GUID"));
            }
            Value::Text(format!("{{{}}}", id.to_ascii_uppercase()))
        }
        6 => {
            let normalized = exact_decimal(text)?.text();
            let (whole, frac) = normalized.split_once('.').unwrap_or((&normalized, ""));
            if frac.len() > 4 {
                return Err(HostError::new(6, "Currency overflow"));
            }
            Value::Currency(
                format!("{whole}{frac:0<4}")
                    .parse()
                    .map_err(|_| HostError::new(6, "Currency overflow"))?,
            )
        }

        131 | 14 => exact_decimal(text)?,
        _ => return Err(HostError::new(13, "Invalid provider type")),
    })
}

#[test]
fn provider_scalar_boundaries() {
    assert_eq!(
        provider_value(6, "-922337203685477.5808").unwrap(),
        Value::Currency(i64::MIN)
    );
    assert_eq!(provider_value(6, "-0.0001").unwrap(), Value::Currency(-1));
    for bad in ["922337203685477.5808", "1.00001"] {
        assert_eq!(provider_value(6, bad).unwrap_err().number, 6);
    }
    assert_eq!(
        provider_value(72, "00112233-4455-6677-8899-aabbccddeeff")
            .unwrap()
            .text(),
        "{00112233-4455-6677-8899-AABBCCDDEEFF}"
    );
    assert_eq!(provider_value(72, "not-a-guid").unwrap_err().number, 13);
}

#[test]
fn provider_integer_widths_are_exact_and_checked() {
    for (kind, min, max) in [
        (16, -128i128, 127i128),
        (17, 0, 255),
        (18, 0, 65535),
        (19, 0, 4294967295),
        (21, 0, 18446744073709551615),
    ] {
        for value in [min, max] {
            let text = value.to_string();
            assert_eq!(provider_value(kind, &text).unwrap().text(), text);
        }
        for value in [min - 1, max + 1] {
            assert_eq!(
                provider_value(kind, &value.to_string()).unwrap_err().number,
                6
            );
        }
    }
}

#[cfg(all(test, any(windows, feature = "odbc")))]
#[test]
#[ignore = "requires UNSIGNED252 with the MariaDB Widths fixture"]
fn unsigned_odbc_metadata_and_values() {
    let source = dsn("UNSIGNED252", false).unwrap();
    let rs = Cursor::query(
        &source,
        "SELECT A,B,C,D,E FROM Widths ORDER BY Id",
        None,
        false,
    )
    .unwrap();
    assert_eq!(rs.field_types, [16, 17, 18, 19, 21]);
    assert_eq!(rs.rows.len(), 2);
    assert_eq!(
        rs.rows[0].iter().map(Value::text).collect::<Vec<_>>(),
        ["-128", "255", "65535", "4294967295", "18446744073709551615"]
    );
    assert_eq!(rs.rows[1], vec![Value::Null; 5]);
}

#[test]
fn xml_size_excludes_transport_bom_only_for_provider_xml() {
    let bytes = byte_array(&[255, 254, 65, 0]).unwrap();
    let mut c = Cursor {
        field_types: vec![205, 205, 202],
        provider_types: vec![b"xml".to_vec(), b"image".to_vec(), b"nvarchar".to_vec()],
        rows: vec![
            vec![bytes.clone(), bytes, Value::Text("漢😀".into())],
            vec![Value::Null; 3],
        ],
        ..Default::default()
    };
    assert_eq!(c.actual_size(0).unwrap(), 2);
    assert_eq!(c.actual_size(1).unwrap(), 4);
    assert_eq!(c.actual_size(2).unwrap(), 6);
    c.pos = 1;
    assert_eq!(c.actual_size(0).unwrap(), 0);
    c.pos = 2;
    assert_eq!(c.actual_size(0).unwrap_err().number, 3021);
}
