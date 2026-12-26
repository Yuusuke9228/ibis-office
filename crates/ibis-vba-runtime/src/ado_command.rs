// SPDX-License-Identifier: AGPL-3.0-only
// Additional terms under AGPL-3.0 section 7(b): see NOTICE.

//! Late-bound ADO commands. Procedure calls use positional ODBC markers.
//! Output buffers stay alive until all rowsets have been consumed.
use super::*;
type Result<T> = std::result::Result<T, HostError>;
const CMD: u64 = FIELDS_BASE + (1 << 32);
const PARAMS: u64 = CMD + (1 << 32);
const PARAM: u64 = PARAMS + (1 << 32);
#[derive(Default)]
pub(super) struct Objects {
    commands: Vec<Command>,
    params: Vec<Parameter>,
}
struct Command {
    text: String,
    kind: i32,
    conn: Option<usize>,
    params: Vec<usize>,
}
struct Parameter {
    name: String,
    kind: i32,
    direction: i32,
    size: i32,
    precision: u8,
    scale: u8,
    value: Value,
}
#[cfg(any(windows, feature = "odbc", test))]
impl Parameter {
    fn check_numeric(&self, v: &Value) -> Result<()> {
        if !matches!(self.kind, 14 | 131) || self.precision == 0 {
            return Ok(());
        }
        if self.scale > self.precision {
            return Err(invalid());
        }
        if *v == Value::Null {
            return Ok(());
        }
        let text = v.text();
        let text = text.trim_start_matches(['-', '+']);
        let (digits, fraction) = text.split_once('.').unwrap_or((text, ""));
        if digits.trim_start_matches('0').len() > usize::from(self.precision - self.scale)
            || fraction.trim_end_matches('0').len() > usize::from(self.scale)
        {
            return Err(HostError::new(
                3421,
                "Value exceeds parameter precision or scale",
            ));
        }
        Ok(())
    }
}
fn invalid() -> HostError {
    HostError::new(3001, "Invalid ADO parameter")
}
fn unknown() -> HostError {
    HostError::new(3265, "Unknown parameter")
}
fn obj(base: u64, index: usize) -> Value {
    Value::Object(ObjectHandle(base + index as u64))
}
fn index(h: ObjectHandle, base: u64, len: usize) -> Option<usize> {
    usize::try_from(h.0.checked_sub(base)?)
        .ok()
        .filter(|&i| i < len)
}
impl Objects {
    pub(super) fn kind(&self, h: ObjectHandle) -> Option<&'static str> {
        if index(h, CMD, self.commands.len()).is_some() {
            Some("Command")
        } else if index(h, PARAMS, self.commands.len()).is_some() {
            Some("Parameters")
        } else if index(h, PARAM, self.params.len()).is_some() {
            Some("Parameter")
        } else {
            None
        }
    }
    fn lookup(&self, i: usize, key: &Value) -> Result<usize> {
        let ids = &self.commands[i].params;
        match key {
            Value::Text(s) => ids
                .iter()
                .position(|&n| self.params[n].name.eq_ignore_ascii_case(s)),
            _ => value_i32(key)
                .and_then(|n| usize::try_from(n).ok())
                .filter(|&n| n < ids.len()),
        }
        .ok_or_else(unknown)
    }
}
impl SandboxObjects {
    pub(crate) fn create_command(&mut self) -> Result<Value> {
        let list = &mut self.commands.commands;
        if list.len() >= MAX_OBJECTS {
            return Err(HostError::new(28, "ADO command limit"));
        }
        list.push(Command {
            text: String::new(),
            kind: -1,
            conn: None,
            params: vec![],
        });
        Ok(obj(CMD, list.len() - 1))
    }
    pub(super) fn set_command(&mut self, h: ObjectHandle, name: &str, value: Value) -> Result<()> {
        if let Some(i) = index(h, CMD, self.commands.commands.len()) {
            match name {
                "activeconnection" => {
                    self.commands.commands[i].conn = match value {
                        Value::Object(c) => Some(self.adodb_conn_index(c).ok_or_else(invalid)?),
                        Value::Nothing => None,
                        _ => return Err(invalid()),
                    }
                }
                "commandtext" => self.commands.commands[i].text = value.text(),
                "commandtype" => {
                    self.commands.commands[i].kind = value_i32(&value)
                        .filter(|n| matches!(n, -1 | 1 | 4))
                        .ok_or_else(invalid)?
                }
                _ => return Err(HostError::new(438, "Unknown Command property")),
            }
        } else {
            let i = index(h, PARAM, self.commands.params.len()).ok_or_else(invalid)?;
            let p = &mut self.commands.params[i];
            match name {
                "value" | "" => p.value = value,
                "direction" => {
                    p.direction = value_i32(&value)
                        .filter(|d| (1..=4).contains(d))
                        .ok_or_else(invalid)?
                }
                "name" => p.name = value.text(),
                "type" => p.kind = value_i32(&value).ok_or_else(invalid)?,
                "precision" | "numericscale" => {
                    let v = value_i32(&value)
                        .and_then(|v| u8::try_from(v).ok())
                        .ok_or_else(invalid)?;
                    if name == "precision" {
                        p.precision = v
                    } else {
                        p.scale = v
                    }
                }
                "size" => {
                    p.size = value_i32(&value)
                        .filter(|n| (0..=65535).contains(n))
                        .ok_or_else(invalid)?
                }
                _ => return Err(HostError::new(438, "Unknown Parameter property")),
            }
        }
        Ok(())
    }
    pub(super) fn command_member(
        &mut self,
        config: &SandboxConfig,
        h: ObjectHandle,
        name: &str,
        a: &[Value],
    ) -> Result<Value> {
        let objects = &mut self.commands;
        if let Some(i) = index(h, PARAM, objects.params.len()) {
            let p = &objects.params[i];
            return match name {
                "value" | "" => Ok(p.value.clone()),
                "name" => Ok(Value::Text(p.name.clone())),
                "size" => Ok(Value::Long(p.size)),
                "precision" => Ok(Value::Byte(p.precision)),
                "numericscale" => Ok(Value::Byte(p.scale)),
                "direction" => Ok(Value::Long(p.direction)),
                "type" => Ok(Value::Long(p.kind)),
                _ => Err(HostError::new(438, "Unknown Parameter member")),
            };
        }
        if let Some(i) = index(h, PARAMS, objects.commands.len()) {
            return match (name, a) {
                ("count", []) => Ok(Value::Long(objects.commands[i].params.len() as i32)),
                ("append", [Value::Object(o)]) => {
                    let n = index(*o, PARAM, objects.params.len()).ok_or_else(invalid)?;
                    if objects.commands[i].params.len() >= 256
                        || objects.commands.iter().any(|c| c.params.contains(&n))
                    {
                        return Err(invalid());
                    }
                    objects.commands[i].params.push(n);
                    Ok(Value::Empty)
                }
                ("delete", [key]) => {
                    let pos = objects.lookup(i, key)?;
                    objects.commands[i].params.remove(pos);
                    Ok(Value::Empty)
                }
                ("" | "item", [key]) => Ok(obj(
                    PARAM,
                    objects.commands[i].params[objects.lookup(i, key)?],
                )),
                _ => Err(invalid()),
            };
        }
        let i = index(h, CMD, objects.commands.len()).ok_or_else(invalid)?;
        let cmd = &objects.commands[i];
        match (name, a) {
            ("activeconnection", []) => Ok(cmd
                .conn
                .map(|k| obj(ADODB_CONN_BASE, k))
                .unwrap_or(Value::Nothing)),
            ("commandtext", []) => Ok(Value::Text(cmd.text.clone())),
            ("commandtype", []) => Ok(Value::Long(cmd.kind)),
            ("parameters", []) => Ok(obj(PARAMS, i)),
            ("parameters", [key]) => Ok(obj(PARAM, cmd.params[objects.lookup(i, key)?])),
            ("createparameter", _) if a.len() <= 5 && objects.params.len() < MAX_OBJECTS => {
                let arg = |n: usize| a.get(n).filter(|v| !matches!(v, Value::Missing));
                let num = |n, default| arg(n).map_or(Some(default), value_i32).ok_or_else(invalid);
                let p = Parameter {
                    name: arg(0).map(Value::text).unwrap_or_default(),
                    kind: num(1, 0)?,
                    direction: num(2, 1)?,
                    size: num(3, 0)?,
                    precision: 0,
                    scale: 0,
                    value: arg(4).cloned().unwrap_or(Value::Null),
                };
                if !(1..=4).contains(&p.direction) || !(0..=65535).contains(&p.size) {
                    return Err(invalid());
                }
                objects.params.push(p);
                Ok(obj(PARAM, objects.params.len() - 1))
            }
            ("execute", []) => {
                let owner = cmd
                    .conn
                    .ok_or_else(|| HostError::new(3709, "Expected ActiveConnection"))?;
                let conn = &self.adodb_conns[owner];
                if conn.db.is_none() {
                    return Err(HostError::new(3704, "Connection is closed"));
                }
                #[cfg(any(windows, feature = "odbc"))]
                if conn.transaction {
                    let dsn = conn
                        .connection_string
                        .trim()
                        .trim_end_matches(';')
                        .split_once('=')
                        .filter(|(key, _)| key.trim().eq_ignore_ascii_case("dsn"))
                        .map(|(_, s)| s.trim())
                        .ok_or_else(invalid)?;
                    if std::env::var("IBIS_VBA_NATIVE_SQL_DSN").as_deref() == Ok(dsn)
                        && crate::ado::write_grant(config, dsn)
                    {
                        let rows =
                            bound::run(conn.db.as_ref().unwrap(), cmd, &mut objects.params, owner)?;
                        self.records_affected =
                            rows.as_ref().and_then(|r| r.affected).unwrap_or(-1);
                        if let Some(rows) = rows {
                            let rs = self.create_adodb_recordset()?;
                            *self.adodb_rs.last_mut().unwrap() = Some(rows);
                            return Ok(rs);
                        }
                        return Ok(Value::Nothing);
                    }
                }
                let _ = config;
                Err(HostError::new(
                    70,
                    "Command requires a native SQL grant and transaction",
                ))
            }
            _ => Err(HostError::new(
                438,
                "Unsupported Command member or arguments",
            )),
        }
    }
}

#[cfg(any(windows, feature = "odbc"))]
mod bound {
    use super::*;
    use odbc_api::{
        InOut, Nullable, Out, ParameterTupleElement,
        buffers::Indicator,
        parameter::{VarBinaryBox, VarWCharBox},
    };
    enum Buffer {
        Bit(Nullable<odbc_api::Bit>),
        Date(i32, VarWCharBox),
        Scalar(i32, VarWCharBox),
        Short(Nullable<i16>),
        Single(Nullable<f32>),
        Binary(VarBinaryBox),
        Int(Nullable<i32>),
        Big(Nullable<i64>),
        Float(Nullable<f64>),
        Wide(VarWCharBox),
    }
    struct Params(Vec<(i32, Buffer)>);
    // SAFETY: each binding refers to a distinct element in this fixed Vec.
    // No mutation, reallocation or read until bound_odbc drops its statement.
    unsafe impl odbc_api::ParameterCollection for Params {
        fn parameter_set_size(&self) -> usize {
            1
        }
        unsafe fn bind_parameters_to(
            &mut self,
            stmt: &mut impl odbc_api::handles::Statement,
        ) -> std::result::Result<(), odbc_api::Error> {
            for (i, (direction, buffer)) in self.0.iter_mut().enumerate() {
                let n = (i + 1) as u16;
                macro_rules! bind {
                    ($v:expr) => {{
                        // SAFETY: buffers are exclusively borrowed through the last SQLMoreResults.
                        unsafe {
                            match *direction {
                                1 => (&*$v).bind_to(n, stmt),
                                3 => InOut($v).bind_to(n, stmt),
                                _ => Out($v).bind_to(n, stmt),
                            }
                        }?
                    }};
                }
                match buffer {
                    Buffer::Bit(v) => bind!(v),
                    Buffer::Date(_, v) | Buffer::Scalar(_, v) => bind!(v),
                    Buffer::Short(v) => bind!(v),
                    Buffer::Single(v) => bind!(v),
                    Buffer::Binary(v) => bind!(v),
                    Buffer::Int(v) => bind!(v),
                    Buffer::Big(v) => bind!(v),
                    Buffer::Float(v) => bind!(v),
                    Buffer::Wide(v) => bind!(v),
                }
            }
            Ok(())
        }
    }
    impl Buffer {
        fn new(p: &Parameter) -> Result<Self> {
            let null = matches!(p.direction, 2 | 4) || matches!(p.value, Value::Null);
            let text = if null { String::new() } else { p.value.text() };
            macro_rules! scalar {
                () => {
                    if null {
                        Nullable::null()
                    } else {
                        Nullable::new(text.parse().map_err(|_| invalid())?)
                    }
                };
            }
            Ok(match p.kind {
                11 => Self::Bit(if null {
                    Nullable::null()
                } else {
                    let flag = match &p.value {
                        Value::Boolean(v) => *v,
                        _ if text.eq_ignore_ascii_case("true") => true,
                        _ if text.eq_ignore_ascii_case("false") => false,
                        _ => text.parse::<i64>().map_err(|_| invalid())? != 0,
                    };
                    Nullable::new(odbc_api::Bit::from_bool(flag))
                }),
                6 | 72 | 131 | 14 | 16..=19 | 21 => {
                    // Keep fixed-point values decimal throughout. The driver binds
                    // these as parameters, never as interpolated SQL.
                    let mut data = vec![0u16; 65];
                    let indicator = if null {
                        Indicator::Null
                    } else {
                        let value = crate::ado::provider_value(p.kind, &text)?.text();
                        let raw = value.trim_matches(['{', '}']);
                        if !raw.is_ascii() || raw.len() >= data.len() {
                            return Err(invalid());
                        }
                        for (dst, unit) in data.iter_mut().zip(raw.encode_utf16()) {
                            *dst = unit;
                        }
                        Indicator::Length(raw.len() * 2)
                    };
                    Self::Scalar(
                        p.kind,
                        VarWCharBox::from_buffer(data.into_boxed_slice(), indicator),
                    )
                }
                7 | 133..=135 => {
                    // Legacy SQL Server exposes DATE as text. Bind the calendar
                    // day in ISO order, independent of the VBA display locale.
                    let mut data = vec![0u16; 40];
                    let indicator = if null {
                        Indicator::Null
                    } else {
                        let iso = p.value.to_iso_document_date().ok_or_else(invalid)?;
                        let iso = iso.strip_suffix('Z').ok_or_else(invalid)?;
                        let (day, time) = iso.split_once('T').ok_or_else(invalid)?;
                        let raw = match p.kind {
                            133 => day,
                            134 => time,
                            _ => iso,
                        };
                        if day.len() != 10 || !raw.is_ascii() || raw.len() >= data.len() {
                            return Err(invalid());
                        }
                        for (dst, unit) in data.iter_mut().zip(raw.encode_utf16()) {
                            *dst = unit;
                        }
                        Indicator::Length(raw.len() * 2)
                    };
                    Self::Date(
                        p.kind,
                        VarWCharBox::from_buffer(data.into_boxed_slice(), indicator),
                    )
                }
                2 => Self::Short(scalar!()),
                4 => Self::Single(scalar!()),
                128 | 204 | 205 if (1..=65535).contains(&p.size) => {
                    let mut data = vec![0u8; p.size as usize];
                    let indicator = if null {
                        Indicator::Null
                    } else {
                        let Value::Array(array) = &p.value else {
                            return Err(invalid());
                        };
                        let &[(lo, hi)] = array.bounds() else {
                            return Err(invalid());
                        };
                        let len = i64::from(hi) - i64::from(lo) + 1;
                        if array.element_type_code() != 17
                            || !(0..=i64::from(p.size)).contains(&len)
                        {
                            return Err(invalid());
                        }
                        for (byte, i) in data.iter_mut().zip(lo..=hi) {
                            let Some(Value::Byte(value)) = array.value_at(&[i]) else {
                                return Err(invalid());
                            };
                            *byte = value;
                        }
                        Indicator::Length(len as usize)
                    };
                    Self::Binary(VarBinaryBox::from_buffer(
                        data.into_boxed_slice(),
                        indicator,
                    ))
                }
                3 => Self::Int(scalar!()),
                20 => Self::Big(scalar!()),
                5 => Self::Float(scalar!()),
                129 | 130 | 200..=203 if (1..=65535).contains(&p.size) => {
                    let mut data: Vec<_> = text.encode_utf16().take(p.size as usize + 1).collect();
                    if data.len() > p.size as usize {
                        return Err(invalid());
                    }
                    let indicator = if null {
                        Indicator::Null
                    } else {
                        Indicator::Length(data.len() * 2)
                    };
                    data.resize(p.size as usize + 1, 0);
                    Self::Wide(VarWCharBox::from_buffer(data.into_boxed_slice(), indicator))
                }
                _ => return Err(invalid()),
            })
        }
        fn read(self) -> Result<Value> {
            Ok(match self {
                Self::Bit(x) => x
                    .into_opt()
                    .map(|bit| match bit.0 {
                        0 => Ok(Value::Boolean(false)),
                        1 => Ok(Value::Boolean(true)),
                        _ => Err(invalid()),
                    })
                    .transpose()?,
                Self::Scalar(kind, x) => {
                    if !x.is_complete() {
                        return Err(HostError::new(3421, "Output truncated"));
                    }
                    x.as_slice()
                        .map(|v| {
                            crate::ado::provider_value(
                                kind,
                                &String::from_utf16(v).map_err(|_| invalid())?,
                            )
                        })
                        .transpose()?
                }
                Self::Date(kind, x) => {
                    if !x.is_complete() {
                        return Err(HostError::new(3421, "Output truncated"));
                    }
                    x.as_slice()
                        .map(|units| {
                            let day = String::from_utf16(units).map_err(|_| invalid())?;
                            let iso = match kind {
                                134 => format!("1899-12-30T{day}"),
                                _ => day.replacen(' ', "T", 1),
                            };
                            Value::from_iso_document_date(&iso).ok_or_else(invalid)
                        })
                        .transpose()?
                }
                Self::Short(x) => x.into_opt().map(Value::Integer),
                Self::Single(x) => x.into_opt().map(Value::Single),
                Self::Binary(x) => {
                    if !x.is_complete() {
                        return Err(HostError::new(3421, "Output truncated"));
                    }
                    x.as_slice().map(crate::ado::byte_array).transpose()?
                }
                Self::Int(x) => x.into_opt().map(Value::Long),
                Self::Big(x) => x.into_opt().map(Value::LongLong),
                Self::Float(x) => x.into_opt().map(Value::Double),
                Self::Wide(x) => {
                    if !x.is_complete() {
                        return Err(HostError::new(3421, "Output truncated"));
                    }
                    x.as_slice()
                        .map(String::from_utf16)
                        .transpose()
                        .map_err(|_| invalid())?
                        .map(Value::Text)
                }
            }
            .unwrap_or(Value::Null))
        }
    }
    pub(super) fn run(
        source: &crate::ado::Source,
        cmd: &Command,
        params: &mut [Parameter],
        owner: usize,
    ) -> Result<Option<crate::ado::Cursor>> {
        let crate::ado::Source::Odbc(db) = source else {
            return Err(invalid());
        };
        if cmd.text.is_empty() || cmd.text.len() > 32768 || cmd.text.contains('\0') {
            return Err(invalid());
        }
        let mut bindings = Params(Vec::new());
        let mut ret = false;
        for &id in &cmd.params {
            let p = &params[id];
            if p.direction == 4 {
                if !bindings.0.is_empty() || cmd.kind != 4 || p.kind != 3 {
                    return Err(invalid());
                }
                ret = true;
            }
            if matches!(p.direction, 1 | 3) {
                p.check_numeric(&p.value)?;
            }
            bindings.0.push((p.direction, Buffer::new(p)?));
        }
        let sql = if cmd.kind == 4 {
            if !cmd.text.split('.').all(|s| {
                !s.is_empty()
                    && s.len() <= 128
                    && s.bytes()
                        .all(|c| c.is_ascii_alphanumeric() || matches!(c, b'_' | b'#'))
            }) {
                return Err(invalid());
            }
            let prefix = if ret { "? = " } else { "" };
            let marks = vec!["?"; cmd.params.len() - usize::from(ret)].join(",");
            format!("{{{prefix}CALL {}({marks})}}", cmd.text)
        } else {
            cmd.text.clone()
        };
        let rows =
            crate::ado::Cursor::bound_odbc(db, &sql, Some(owner), false, true, &mut bindings)?;
        let values = cmd
            .params
            .iter()
            .copied()
            .zip(bindings.0)
            .filter(|(_, (d, _))| *d != 1)
            .map(|(id, (_, b))| {
                let value = b.read()?;
                params[id].check_numeric(&value)?;
                Ok((id, value))
            })
            .collect::<Result<Vec<_>>>()?;
        for (id, value) in values {
            params[id].value = value
        }
        Ok(rows)
    }
}

#[cfg(windows)]
#[test]
#[ignore = "requires an isolated SQL Server LocalDB instance"]
fn sqlserver_odbc_sales_output() {
    use odbc_api::{ConnectionOptions, environment};
    let pipe = std::env::var("IBIS_LOCALDB_PIPE").unwrap();
    let driver = std::env::var("IBIS_SQLSERVER_DRIVER").unwrap();
    assert!(matches!(
        driver.as_str(),
        "SQL Server" | "ODBC Driver 17 for SQL Server"
    ));
    let key = pipe
        .strip_prefix(r"np:\\.\pipe\LOCALDB#")
        .and_then(|s| s.strip_suffix(r"\tsql\query"))
        .unwrap();
    assert!(!key.is_empty() && key.bytes().all(|b| b.is_ascii_hexdigit()));
    let conn = environment()
        .unwrap()
        .connect_with_connection_string(
            &format!("Driver={{{driver}}};Server={pipe};Database=tempdb;Trusted_Connection=Yes;"),
            ConnectionOptions::default(),
        )
        .unwrap();
    conn.set_autocommit(false).unwrap();
    conn.execute("CREATE PROCEDURE #IbisOutput @n int, @amount int OUTPUT, @label nvarchar(32) OUTPUT, @raw varbinary(32) OUTPUT, @flag bit OUTPUT, @small smallint OUTPUT, @rate real OUTPUT, @day date OUTPUT, @id uniqueidentifier OUTPUT, @price decimal(19,4) OUTPUT AS BEGIN SET NOCOUNT ON; SELECT @n AS InputValue; SET @amount=@amount+@n; SET @label=N'North'; SET @raw=@raw+0x00FF; SET @flag=1-@flag; SET @small=@small+2; SET @rate=@rate*2; SET @day=DATEADD(day,1,@day); IF @id='00112233-4455-6677-8899-AABBCCDDEEFF' SET @id='11223344-5566-7788-99AA-BBCCDDEEFF00'; SET @price=@price+0.0001; RETURN 17; END",(),Some(5)).unwrap();
    // SQL Server has no unsigned bigint. Use a decimal column with the
    // same range, and require the driver to carry all 20 digits both ways.
    conn.execute(
        "CREATE PROCEDURE #IbisWidths @a smallint OUTPUT, @b tinyint OUTPUT, @c int OUTPUT, @d bigint OUTPUT, @e decimal(20,0) OUTPUT, @f decimal(20,0) OUTPUT AS BEGIN SET NOCOUNT ON; SELECT 1; SET @a=@a-1; SET @b=@b+1; SET @c=@c+1; SET @d=@d+1; SET @e=@e+1; SET @f=NULL; END",
        (), Some(5),
    ).unwrap();
    conn.execute(
        "CREATE PROCEDURE #IbisTimes @a time(3) OUTPUT, @b datetime2(3) OUTPUT, @c nvarchar(30) OUTPUT, @d binary(2) OUTPUT AS BEGIN SET NOCOUNT ON; SELECT 1; SET @a=DATEADD(hour,6,@a); SET @b=DATEADD(day,1,@b); SET @c=@c+N'!'; SET @d=0x00FF; END",
        (), Some(5),
    ).unwrap();
    let source = crate::ado::Source::Odbc(conn);
    let cmd = Command {
        text: "#IbisOutput".into(),
        kind: 4,
        conn: Some(0),
        params: vec![0, 1, 2, 3, 4, 5, 6, 7, 8, 9, 10],
    };
    let mut params = vec![];
    for (direction, kind, value) in [
        (4, 3, Value::Null),
        (1, 3, Value::Long(7)),
        (3, 3, Value::Long(35)),
        (2, 202, Value::Null),
        (3, 204, crate::ado::byte_array(&[0, 128]).unwrap()),
        (3, 11, Value::Boolean(false)),
        (3, 2, Value::Integer(-12)),
        (3, 4, Value::Single(3.25)),
        (3, 133, Value::Date(45351.)),
        (
            3,
            72,
            Value::Text("{00112233-4455-6677-8899-AABBCCDDEEFF}".into()),
        ),
        (3, 131, Value::from_decimal_parts(12345678, 4).unwrap()),
    ] {
        params.push(Parameter {
            name: String::new(),
            kind,
            direction,
            size: 32,
            precision: 19,
            scale: 4,
            value,
        });
    }
    let row = bound::run(&source, &cmd, &mut params, 0).unwrap().unwrap();
    assert_eq!(row.rows[0][0].text(), "7");
    assert_eq!(params[0].value.text(), "17");
    assert_eq!(params[2].value.text(), "42");
    assert_eq!(params[3].value.text(), "North");
    assert_eq!(
        params[4].value,
        crate::ado::byte_array(&[0, 128, 0, 255]).unwrap()
    );
    assert_eq!(params[5].value, Value::Boolean(true));
    assert_eq!(params[6].value, Value::Integer(-10));
    assert_eq!(params[7].value, Value::Single(6.5));
    assert_eq!(params[8].value, Value::Date(45352.));
    assert_eq!(
        params[9].value.text(),
        "{11223344-5566-7788-99AA-BBCCDDEEFF00}"
    );
    assert_eq!(
        params[10].value,
        Value::from_decimal_parts(12345679, 4).unwrap()
    );
    let mut widths: Vec<_> = [
        (16, "-127"),
        (17, "254"),
        (18, "65534"),
        (19, "4294967294"),
        (21, "18446744073709551614"),
        (21, "1"),
    ]
    .into_iter()
    .map(|(kind, v)| Parameter {
        name: String::new(),
        kind,
        direction: 3,
        size: 0,
        precision: 0,
        scale: 0,
        value: crate::ado::provider_value(kind, v).unwrap(),
    })
    .collect();
    let cmd = Command {
        text: "#IbisWidths".into(),
        kind: 4,
        conn: Some(0),
        params: (0..widths.len()).collect(),
    };
    bound::run(&source, &cmd, &mut widths, 0).unwrap();
    for (param, expected) in
        widths
            .iter()
            .zip(["-128", "255", "65535", "4294967295", "18446744073709551615"])
    {
        assert_eq!(param.value.text(), expected);
    }
    assert_eq!(widths[5].value, Value::Null);
    let mut times: Vec<_> = [
        (134, Value::Date(0.5)),
        (135, Value::Date(45351.5)),
        (203, Value::Text("集計".into())),
        (128, crate::ado::byte_array(&[1, 2]).unwrap()),
    ]
    .into_iter()
    .map(|(kind, value)| Parameter {
        name: String::new(),
        kind,
        direction: 3,
        size: if kind == 128 { 2 } else { 30 },
        precision: 0,
        scale: 0,
        value,
    })
    .collect();
    let cmd = Command {
        text: "#IbisTimes".into(),
        kind: 4,
        conn: Some(0),
        params: (0..times.len()).collect(),
    };
    bound::run(&source, &cmd, &mut times, 0).unwrap();
    assert_eq!(times[0].value, Value::Date(0.75));
    assert_eq!(times[1].value, Value::Date(45352.5));
    assert_eq!(times[2].value.text(), "集計!");
    assert_eq!(times[3].value, crate::ado::byte_array(&[0, 255]).unwrap());
    source.transaction("rollbacktrans").unwrap();
}

#[test]
fn numeric_parameter_metadata_and_overflow() {
    let mut objects = SandboxObjects::default();
    let config = SandboxConfig::default();
    let Value::Object(cmd) = objects.create_command().unwrap() else {
        panic!()
    };
    let Value::Object(p) = objects
        .command_member(
            &config,
            cmd,
            "createparameter",
            &[Value::Text("Price".into()), Value::Long(131)],
        )
        .unwrap()
    else {
        panic!()
    };
    for (name, n) in [("precision", 5), ("numericscale", 2)] {
        objects.set_command(p, name, Value::Long(n)).unwrap();
        assert_eq!(
            objects.command_member(&config, p, name, &[]).unwrap(),
            Value::Byte(n as u8)
        );
    }
    assert!(
        objects
            .set_command(p, "precision", Value::Long(256))
            .is_err()
    );
    let param = &objects.commands.params[0];
    param
        .check_numeric(&Value::from_decimal_parts(-99999, 2).unwrap())
        .unwrap();
    for n in [Value::Long(1000), Value::from_decimal_parts(1, 3).unwrap()] {
        assert_eq!(param.check_numeric(&n).unwrap_err().number, 3421);
    }
}
