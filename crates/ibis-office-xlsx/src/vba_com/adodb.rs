// SPDX-License-Identifier: AGPL-3.0-only

use windows::{
    Win32::System::Com::{DISPATCH_FLAGS, DISPATCH_METHOD, DISPATCH_PROPERTYGET},
    core::GUID,
};

#[derive(Clone, Copy, Debug, PartialEq, Eq)]
pub(super) enum Kind {
    Stream,
    Connection,
    Command,
    Recordset,
    Parameter,
    Parameters,
    Field,
    Fields,
    Error,
    Errors,
    Property,
    Properties,
}

pub(super) fn class(prog_id: &str) -> Option<(Kind, GUID)> {
    let class = prog_id.to_ascii_lowercase();
    let name = class.strip_prefix("adodb.")?;
    let name = name
        .strip_suffix(".6.0")
        .or_else(|| name.strip_suffix(".2.8"))
        .unwrap_or(name);
    let (kind, clsid) = match name {
        "stream" => (Kind::Stream, 0x00000566_0000_0010_8000_00aa006d2ea4),
        "connection" => (Kind::Connection, 0x00000514_0000_0010_8000_00aa006d2ea4),
        "command" => (Kind::Command, 0x00000507_0000_0010_8000_00aa006d2ea4),
        "recordset" => (Kind::Recordset, 0x00000535_0000_0010_8000_00aa006d2ea4),
        "parameter" => (Kind::Parameter, 0x0000050b_0000_0010_8000_00aa006d2ea4),
        _ => return None,
    };
    Some((kind, GUID::from_u128(clsid)))
}

impl Kind {
    pub(super) fn name(self) -> &'static str {
        match self {
            Self::Stream => "Stream",
            Self::Connection => "Connection",
            Self::Command => "Command",
            Self::Recordset => "Recordset",
            Self::Parameter => "Parameter",
            Self::Parameters => "Parameters",
            Self::Field => "Field",
            Self::Fields => "Fields",
            Self::Error => "Error",
            Self::Errors => "Errors",
            Self::Property => "Property",
            Self::Properties => "Properties",
        }
    }

    pub(super) fn flags(self, name: &str) -> Option<DISPATCH_FLAGS> {
        let methods = match self {
            Self::Stream => &[
                "open",
                "close",
                "read",
                "readtext",
                "write",
                "writetext",
                "seteos",
                "skipline",
                "flush",
                "cancel",
            ][..],
            Self::Connection => &[
                "open",
                "close",
                "execute",
                "openschema",
                "begintrans",
                "committrans",
                "rollbacktrans",
                "cancel",
            ][..],
            Self::Command => &["execute", "cancel", "createparameter"],
            Self::Recordset => &[
                "open",
                "close",
                "addnew",
                "delete",
                "update",
                "updatebatch",
                "cancelupdate",
                "cancelbatch",
                "cancel",
                "move",
                "movefirst",
                "movelast",
                "movenext",
                "moveprevious",
                "getrows",
                "getstring",
                "find",
                "seek",
                "supports",
                "requery",
                "resync",
                "clone",
                "nextrecordset",
                "comparebookmarks",
                "save",
            ],
            Self::Field => &["appendchunk", "getchunk"],
            Self::Parameter => &["appendchunk"],
            Self::Parameters | Self::Fields => &["append", "delete", "refresh"],
            Self::Errors => &["clear", "refresh"],
            Self::Properties => &["refresh"],
            Self::Error | Self::Property => &[],
        };
        if methods.contains(&name) {
            return Some(DISPATCH_METHOD);
        }
        let properties = match self {
            Self::Stream => &[
                "charset",
                "eos",
                "lineseparator",
                "mode",
                "position",
                "size",
                "state",
                "type",
            ][..],
            Self::Connection => &[
                "attributes",
                "connectionstring",
                "connectiontimeout",
                "commandtimeout",
                "cursorlocation",
                "defaultdatabase",
                "isolationlevel",
                "mode",
                "provider",
                "state",
                "version",
                "errors",
                "properties",
            ][..],
            Self::Command => &[
                "activeconnection",
                "commandtext",
                "commandtimeout",
                "commandtype",
                "name",
                "prepared",
                "state",
                "parameters",
                "properties",
                "dialect",
                "namedparameters",
            ],
            Self::Recordset => &[
                "absolutepage",
                "absoluteposition",
                "activecommand",
                "activeconnection",
                "bof",
                "bookmark",
                "cachesize",
                "cursorlocation",
                "cursortype",
                "editmode",
                "eof",
                "fields",
                "filter",
                "index",
                "locktype",
                "marshaloptions",
                "maxrecords",
                "pagecount",
                "pagesize",
                "properties",
                "recordcount",
                "sort",
                "source",
                "state",
                "status",
                "stayinsync",
            ],
            Self::Parameter => &[
                "attributes",
                "direction",
                "name",
                "numericscale",
                "precision",
                "properties",
                "size",
                "type",
                "value",
            ],
            Self::Field => &[
                "actualsize",
                "attributes",
                "definedsize",
                "name",
                "numericscale",
                "originalvalue",
                "precision",
                "properties",
                "status",
                "type",
                "underlyingvalue",
                "value",
            ],
            Self::Parameters | Self::Fields | Self::Errors | Self::Properties => &["item", "count"],
            Self::Error => &[
                "description",
                "helpcontext",
                "helpfile",
                "nativeerror",
                "number",
                "source",
                "sqlstate",
            ],
            Self::Property => &["attributes", "name", "type", "value"],
        };
        properties.contains(&name).then_some(DISPATCH_PROPERTYGET)
    }

    pub(super) fn writable(self, name: &str) -> bool {
        match self {
            Self::Stream => matches!(
                name,
                "charset" | "lineseparator" | "mode" | "position" | "type"
            ),
            Self::Connection => matches!(
                name,
                "attributes"
                    | "connectionstring"
                    | "connectiontimeout"
                    | "commandtimeout"
                    | "cursorlocation"
                    | "defaultdatabase"
                    | "isolationlevel"
                    | "mode"
                    | "provider"
            ),
            Self::Command => matches!(
                name,
                "activeconnection"
                    | "commandtext"
                    | "commandtimeout"
                    | "commandtype"
                    | "name"
                    | "prepared"
                    | "dialect"
                    | "namedparameters"
            ),
            Self::Recordset => matches!(
                name,
                "absolutepage"
                    | "absoluteposition"
                    | "activeconnection"
                    | "bookmark"
                    | "cachesize"
                    | "cursorlocation"
                    | "cursortype"
                    | "filter"
                    | "index"
                    | "locktype"
                    | "marshaloptions"
                    | "maxrecords"
                    | "pagesize"
                    | "sort"
                    | "source"
                    | "stayinsync"
            ),
            Self::Parameter => matches!(
                name,
                "attributes"
                    | "direction"
                    | "name"
                    | "numericscale"
                    | "precision"
                    | "size"
                    | "type"
                    | "value"
            ),
            Self::Field => matches!(
                name,
                "attributes" | "definedsize" | "numericscale" | "precision" | "type" | "value"
            ),
            Self::Property => matches!(name, "attributes" | "value"),
            _ => false,
        }
    }

    pub(super) fn child(self, member: &str) -> Option<Self> {
        Some(match (self, member) {
            (Self::Connection | Self::Command, "execute")
            | (Self::Connection, "openschema")
            | (Self::Recordset, "clone" | "nextrecordset") => Self::Recordset,
            (Self::Recordset, "activecommand" | "source") => Self::Command,
            (Self::Command | Self::Recordset, "activeconnection") => Self::Connection,
            (Self::Command, "createparameter") => Self::Parameter,
            (Self::Command, "parameters") => Self::Parameters,
            (Self::Recordset, "fields") => Self::Fields,
            (Self::Connection, "errors") => Self::Errors,
            (_, "properties") => Self::Properties,
            (Self::Parameters, "item" | "_newenum") => Self::Parameter,
            (Self::Fields, "item" | "_newenum") => Self::Field,
            (Self::Errors, "item" | "_newenum") => Self::Error,
            (Self::Properties, "item" | "_newenum") => Self::Property,
            _ => return None,
        })
    }
}
