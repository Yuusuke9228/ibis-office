// SPDX-License-Identifier: AGPL-3.0-only

use lsp_types::CompletionItemKind;
use windows::{
    Win32::{
        Foundation::DISP_E_PARAMNOTFOUND,
        System::{
            Com::{
                FUNCDESC, FUNCFLAG_FHIDDEN, FUNCFLAG_FRESTRICTED, IMPLTYPEFLAG_FDEFAULT,
                IMPLTYPEFLAG_FSOURCE, INVOKE_FUNC, INVOKE_PROPERTYGET, INVOKE_PROPERTYPUT,
                INVOKE_PROPERTYPUTREF, ITypeInfo, ITypeLib, SAFEARRAYBOUND, TKIND_ALIAS,
                TKIND_COCLASS, TKIND_DISPATCH, TKIND_ENUM, TKIND_INTERFACE, TYPEDESC, TYPEKIND, VAR_CONST,
                VARFLAG_FHIDDEN, VARFLAG_FREADONLY, VARFLAG_FRESTRICTED,
            },
            Ole::{
                LoadRegTypeLib, PARAMFLAG_FHASDEFAULT, PARAMFLAG_FIN, PARAMFLAG_FOPT,
                PARAMFLAG_FOUT, PARAMFLAG_FRETVAL, PARAMFLAG_FLCID, QueryPathOfRegTypeLib,
            },
            Variant::*,
        },
    },
    core::{BSTR, GUID},
};

use super::{
    BrowserResult, CatalogLibraryId, CatalogMember, CatalogReturn, CatalogType, LibraryId,
};
use crate::vba_com::Apartment;

#[cfg(test)]
fn inspect(library: LibraryId<'_>, type_name: &str) -> Result<String, String> {
    inspect_matching(library, None, type_name, 0)?
        .map(|result| result.message)
        .ok_or_else(|| format!("Type {type_name} was not found in the library"))
}

pub(super) fn inspect_matching(
    library: LibraryId<'_>,
    expected_library_name: Option<&str>,
    type_name: &str,
    priority: usize,
) -> Result<Option<BrowserResult>, String> {
    let _apartment = Apartment::enter().map_err(|error| error.to_string())?;
    let (library, path) = load_library(library)?;
    let id = library_identity(&library)?;
    let documentation_name = |index| library_documentation_name(&library, index);
    let library_name = documentation_name(-1)?;
    if expected_library_name.is_some_and(|expected| !super::reference_names_match(expected, &library_name)) {
        return Ok(None);
    }
    let mut result = format!("{library_name} {}.{}\n{path}", id.major, id.minor);
    let count = unsafe { library.GetTypeInfoCount() };
    if type_name.is_empty() {
        for index in 0..count.min(4096) {
            result.push('\n');
            result.push_str(&documentation_name(index as i32)?);
        }
        if count > 4096 {
            result.push_str("\n…");
        }
    } else {
        for index in 0..count.min(4096) {
            let name = documentation_name(index as i32)?;
            if super::reference_names_match(&name, type_name) {
                let info =
                    unsafe { library.GetTypeInfo(index) }.map_err(|error| error.to_string())?;
                result.push_str(&format!("\n\n{name}\n"));
                let mut members = Vec::new();
                let (description, kind) = inspect_members(&info, 0, &mut members)?;
                result.push_str(&description.join("\n"));
                let root = CatalogType {
                    library: library_name, library_id: id, name, priority,
                    enumeration: kind == TKIND_ENUM,
                    object_type: matches!(kind, TKIND_COCLASS | TKIND_DISPATCH | TKIND_INTERFACE),
                    members,
                };
                let mut indexes = std::collections::BTreeMap::new();
                if root.members.iter().any(|m| m.result.as_ref().is_some_and(|r| r.library_id == id)) {
                    for index in 0..count.min(4096) {
                        indexes.entry(documentation_name(index as i32)?.to_ascii_lowercase()).or_insert(index);
                    }
                }
                let related = super::related_types(&root, |name| {
                    let Some(&index) = indexes.get(&name.to_ascii_lowercase()) else { return Ok(None) };
                    let target = unsafe { library.GetTypeInfo(index) }.map_err(|e| e.to_string())?;
                    let mut members = Vec::new();
                    let (_, kind) = inspect_members(&target, 0, &mut members)?;
                    Ok(matches!(kind, TKIND_COCLASS | TKIND_DISPATCH | TKIND_INTERFACE).then_some(members))
                })?;
                return Ok(Some(BrowserResult { message: result, catalog_type: Some(root), related }));
            }
        }
        if count > 4096 {
            return Err("The type library exceeds the type lookup limit".into());
        }
        return Ok(None);
    }
    Ok(Some(BrowserResult {
        message: result,
        catalog_type: None,
        related: Vec::new(),
    }))
}

/// The implicit host reference is not necessarily installed as a standalone
/// type library. Other COM failures must continue through normal diagnostics.
pub(super) fn unregistered_host(library: &LibraryId<'_>) -> bool {
    let Ok(guid) = GUID::try_from(library.guid.trim_matches(['{', '}'])) else {
        return false;
    };
    // SAFETY: GUID storage stays live for this synchronous registry query.
    unsafe { QueryPathOfRegTypeLib(&guid, library.major, library.minor, library.lcid) }
        .is_err_and(|error| error.code().0 as u32 == 0x8002_801D)
}

pub(super) fn registered_path(library: &LibraryId<'_>) -> Result<(GUID, String), String> {
    let guid =
        GUID::try_from(library.guid.trim_matches(['{', '}'])).map_err(|error| error.to_string())?;
    // Resolve by registered GUID, version, and LCID. Workbook-provided paths
    // are never passed to OLE.
    let path = unsafe { QueryPathOfRegTypeLib(&guid, library.major, library.minor, library.lcid) }
        .map_err(|error| format!("Type library registration: {error}"))?;
    let path = path.to_string();
    let path_bytes = path.as_bytes();
    if !matches!(path_bytes, [drive, b':', b'\\', ..] if drive.is_ascii_alphabetic()) {
        return Err("The registered type library needs a local Windows path".into());
    }

    Ok((guid, path))
}

fn load_library(library: LibraryId<'_>) -> Result<(ITypeLib, String), String> {
    let (guid, path) = registered_path(&library)?;
    // Loading registered type metadata does not instantiate its COM classes.
    let loaded = unsafe { LoadRegTypeLib(&guid, library.major, library.minor, library.lcid) }
        .map_err(|error| format!("Type library load: {error}"))?;
    let actual = library_identity(&loaded)?;
    // LoadRegTypeLib may select a newer minor version within this major.
    if actual.guid != guid.to_u128() || actual.major != library.major || actual.minor < library.minor {
        return Err("The registered type library does not match the requested identity".into());
    }
    Ok((loaded, path))
}

/// Resolve approved classes against this registered library only. No
/// workbook-supplied paths or class names are used for activation.
pub(super) fn approved_classes(
    library: LibraryId<'_>,
    alias: Option<&str>,
) -> Result<Vec<ibis_vba::AutomationClass>, String> {
    let _apartment = Apartment::enter().map_err(|error| error.to_string())?;
    let (loaded, _) = load_library(library)?;
    let qualifier = match alias.filter(|name| !name.is_empty()) {
        Some(name) => name.to_owned(),
        None => library_documentation_name(&loaded, -1)?,
    };
    let mut classes = Vec::new();
    for grant in crate::vba_com::catalog::approved() {
        let Ok(info) = (unsafe { loaded.GetTypeInfoOfGuid(&grant.clsid) }) else { continue };
        let attrs = unsafe { info.GetTypeAttr() }.map_err(|error| error.to_string())?;
        let Some(data) = (unsafe { attrs.as_ref() }) else {
            return Err("OLE returned no class metadata".into());
        };
        let valid = data.typekind == TKIND_COCLASS && data.guid == grant.clsid;
        unsafe { info.ReleaseTypeAttr(attrs) };
        if !valid { continue; }
        let class = type_name(&info, -1)?;
        for name in [format!("{qualifier}.{class}"), class] {
            classes.push(ibis_vba::AutomationClass {
                name,
                program_id: grant.prog_id.to_owned(),
                object_type: grant.name.to_owned(),
            });
        }
    }
    Ok(classes)
}

pub(super) fn registered_name(library: LibraryId<'_>) -> Result<String, String> {
    let _apartment = Apartment::enter().map_err(|error| error.to_string())?;
    let (loaded, _) = load_library(library)?;
    library_documentation_name(&loaded, -1)
}

fn library_documentation_name(library: &ITypeLib, index: i32) -> Result<String, String> {
    let mut name = BSTR::new();
    // OLE writes an owned BSTR into the supplied slot.
    unsafe { library.GetDocumentation(index, Some(&mut name), None, std::ptr::null_mut(), None) }
        .map_err(|error| error.to_string())?;
    Ok(name.to_string())
}

pub(super) fn enum_catalog(
    library: LibraryId<'_>,
    alias: Option<&str>,
    priority: usize,
) -> Result<Vec<CatalogType>, String> {
    use std::collections::BTreeMap;
    use std::sync::Mutex;
    type CacheKey = (String, u16, u16, u32);
    static CACHE: Mutex<BTreeMap<CacheKey, Vec<CatalogType>>> = Mutex::new(BTreeMap::new());
    let key = (
        library.guid.to_ascii_lowercase(),
        library.major,
        library.minor,
        library.lcid,
    );
    let mut cache = CACHE.lock().unwrap_or_else(|error| error.into_inner());
    if !cache.contains_key(&key) {
        let _apartment = Apartment::enter().map_err(|error| error.to_string())?;
        let (registered, _) = load_library(library)?;
        let id = library_identity(&registered)?;
        let library_name = library_documentation_name(&registered, -1)?;
        let mut all = Vec::new();
        for index in 0..unsafe { registered.GetTypeInfoCount() }.min(4096) {
            if !matches!(unsafe { registered.GetTypeInfoType(index) }, Ok(TKIND_ENUM | TKIND_ALIAS)) {
                continue;
            }
            let Ok(name) = library_documentation_name(&registered, index as i32) else {
                continue;
            };
            let Ok(info) = (unsafe { registered.GetTypeInfo(index) }) else {
                continue;
            };
            let mut members = Vec::new();
            if !matches!(inspect_members(&info, 0, &mut members), Ok((_, TKIND_ENUM))) || members.is_empty() {
                continue;
            }
            all.push(CatalogType {
                library: library_name.clone(),
                library_id: id,
                name,
                members,
                priority: 0,
                enumeration: true,
                object_type: false,
            });
        }
        if cache.len() >= 16 {
            cache.clear();
        }
        cache.insert(key.clone(), all);
    }
    Ok(cache[&key]
        .iter()
        .cloned()
        .map(|mut ty| {
            if let Some(alias) = alias.filter(|alias| !alias.is_empty()) {
                ty.library = alias.to_owned();
            }
            ty.priority = priority;
            ty
        })
        .collect())
}

fn library_identity(library: &ITypeLib) -> Result<CatalogLibraryId, String> {
    let attributes = unsafe { library.GetLibAttr() }.map_err(|error| error.to_string())?;
    if attributes.is_null() {
        return Err("OLE returned no type library attributes".into());
    }
    // OLE owns the attributes pointer until ReleaseTLibAttr.
    unsafe {
        let id = CatalogLibraryId {
            guid: (*attributes).guid.to_u128(),
            major: (*attributes).wMajorVerNum,
            minor: (*attributes).wMinorVerNum,
            lcid: (*attributes).lcid,
        };
        library.ReleaseTLibAttr(attributes);
        Ok(id)
    }
}

fn type_name(info: &ITypeInfo, member: i32) -> Result<String, String> {
    let mut name = BSTR::new();
    unsafe { info.GetDocumentation(member, Some(&mut name), None, std::ptr::null_mut(), None) }
        .map_err(|error| error.to_string())?;
    Ok(name.to_string())
}

fn inspect_members(
    info: &ITypeInfo,
    depth: usize,
    members: &mut Vec<CatalogMember>,
) -> Result<(Vec<String>, TYPEKIND), String> {
    if depth >= 8 {
        return Ok((vec!["…".into()], TKIND_ALIAS));
    }
    let attributes = unsafe { info.GetTypeAttr() }.map_err(|error| error.to_string())?;
    if attributes.is_null() {
        return Err("OLE returned no type attributes".into());
    }
    // An alias can refer to another type descriptor owned by the same TYPEATTR.
    let (functions, variables, implemented, kind, alias) = unsafe {
        let attributes_ref = &*attributes;
        let fields = (
            attributes_ref.cFuncs,
            attributes_ref.cVars,
            attributes_ref.cImplTypes,
            attributes_ref.typekind,
            (attributes_ref.typekind == TKIND_ALIAS)
                .then(|| {
                    let descriptor = &attributes_ref.tdescAlias;
                    (describe_type(info, descriptor, 0), referenced_type(info, descriptor))
                }),
        );
        info.ReleaseTypeAttr(attributes);
        fields
    };
    let mut entries = Vec::new();
    if let Some((alias, target)) = alias {
        entries.push(format!("Alias As {alias}"));
        if let Some(target) = target {
            // Retain the declared alias name and library in the catalog, but
            // expose the target's classification for completion and binding.
            let (description, effective_kind) = inspect_members(&target, depth + 1, members)?;
            entries.extend(description);
            return Ok((entries, effective_kind));
        }
    }
    if kind == TKIND_COCLASS {
        let mut default_interface = None;
        for index in 0..u32::from(implemented.min(256)) {
            let flags =
                unsafe { info.GetImplTypeFlags(index) }.map_err(|error| error.to_string())?;
            let handle =
                unsafe { info.GetRefTypeOfImplType(index) }.map_err(|error| error.to_string())?;
            let interface =
                unsafe { info.GetRefTypeInfo(handle) }.map_err(|error| error.to_string())?;
            let name = type_name(&interface, -1)?;
            let source = flags.0 & IMPLTYPEFLAG_FSOURCE.0 != 0;
            let default = flags.0 & IMPLTYPEFLAG_FDEFAULT.0 != 0;
            let role = if source { "Events" } else { "Implements" };
            let modifier = if default { " (default)" } else { "" };
            entries.push(format!("{role} {name}{modifier}"));
            if default && !source && default_interface.is_none() {
                default_interface = Some(interface);
            }
        }
        if implemented > 256 {
            entries.push("…".into());
        }
        if let Some(interface) = default_interface {
            entries.extend(inspect_members(&interface, depth + 1, members)?.0);
        }
    }
    for index in 0..u32::from(functions.min(4096)) {
        let descriptor = unsafe { info.GetFuncDesc(index) }.map_err(|error| error.to_string())?;
        if descriptor.is_null() {
            return Err("OLE returned no function descriptor".into());
        }
        let (memid, kind, declaration, flags, result) = unsafe {
            let function = &*descriptor;
            let values = (
                function.memid,
                function.invkind,
                describe_function(info, function),
                function.wFuncFlags,
                function_result(info, function),
            );
            info.ReleaseFuncDesc(descriptor);
            values
        };
        let accessor = match kind {
            INVOKE_FUNC => "Method",
            INVOKE_PROPERTYGET => "Property Get",
            INVOKE_PROPERTYPUT => "Property Let",
            INVOKE_PROPERTYPUTREF => "Property Set",
            _ => "Member",
        };
        let name = type_name(info, memid)?;
        let declaration = declaration?;
        entries.push(format!("{accessor} {name}{declaration}"));
        if flags.0 & (FUNCFLAG_FHIDDEN.0 | FUNCFLAG_FRESTRICTED.0) == 0 {
            members.push(CatalogMember {
                detail: format!("{accessor} {name}{declaration}"),
                name,
                kind: if kind == INVOKE_FUNC {
                    CompletionItemKind::METHOD
                } else {
                    CompletionItemKind::PROPERTY
                },
                result,
                enum_value: None,
            });
        }
    }
    for index in 0..u32::from(variables.min(4096)) {
        let descriptor = unsafe { info.GetVarDesc(index) }.map_err(|error| error.to_string())?;
        if descriptor.is_null() {
            return Err("OLE returned no variable descriptor".into());
        }
        let (member, prefix, declaration, flags, constant, result, enum_value) = unsafe {
            let variable = &*descriptor;
            let name = variable.memid;
            let value_type = describe_type(info, &variable.elemdescVar.tdesc, 0);
            let (prefix, declaration) = if variable.varkind == VAR_CONST {
                let literal = variable
                    .Anonymous
                    .lpvarValue
                    .as_ref()
                    .and_then(scalar_literal);
                (
                    "Const ",
                    literal.map_or_else(
                        || format!(" As {value_type}"),
                        |literal| format!(" As {value_type} = {literal}"),
                    ),
                )
            } else {
                let prefix = if variable.wVarFlags.0 & VARFLAG_FREADONLY.0 != 0 {
                    "ReadOnly "
                } else {
                    ""
                };
                (prefix, format!(" As {value_type}"))
            };
            let constant = variable.varkind == VAR_CONST;
            let enum_value = if constant && kind == TKIND_ENUM {
                variable.Anonymous.lpvarValue.as_ref().and_then(enum_long)
            } else {
                None
            };
            let result = if constant {
                None
            } else {
                object_result(info, &variable.elemdescVar.tdesc)
            };
            let data = (
                name,
                prefix,
                declaration,
                variable.wVarFlags,
                constant,
                result,
                enum_value,
            );
            info.ReleaseVarDesc(descriptor);
            data
        };
        let name = type_name(info, member)?;
        entries.push(format!("{prefix}{name}{declaration}"));
        if flags.0 & (VARFLAG_FHIDDEN.0 | VARFLAG_FRESTRICTED.0) == 0 {
            members.push(CatalogMember {
                name,
                detail: format!("{prefix}{}", declaration.trim_start()),
                kind: if constant {
                    CompletionItemKind::CONSTANT
                } else {
                    CompletionItemKind::PROPERTY
                },
                result,
                enum_value,
            });
        }
    }
    if functions > 4096 || variables > 4096 {
        entries.push("…".into());
    }
    if implemented > 0 && matches!(kind, TKIND_DISPATCH | TKIND_INTERFACE) {
        let handle = unsafe { info.GetRefTypeOfImplType(0) }
            .map_err(|error| error.to_string())?;
        let base = unsafe { info.GetRefTypeInfo(handle) }.map_err(|error| error.to_string())?;
        let name = type_name(&base, -1)?;
        if !matches!(name.as_str(), "IDispatch" | "IUnknown") {
            let mut inherited = Vec::new();
            let (inherited_entries, _) = inspect_members(&base, depth + 1, &mut inherited)?;
            let declared = members.iter().map(|entry| entry.name.to_lowercase())
                .collect::<std::collections::BTreeSet<_>>();
            members.extend(inherited.into_iter().filter(|entry| {
                !declared.contains(&entry.name.to_lowercase())
            }));
            entries.push(format!("Inherits {name}"));
            let mut known = entries.iter().cloned().collect::<std::collections::BTreeSet<_>>();
            entries.extend(inherited_entries.into_iter().filter(|entry| known.insert(entry.clone())));
        }
    }
    Ok((entries, kind))
}

unsafe fn function_result(info: &ITypeInfo, function: &FUNCDESC) -> Option<CatalogReturn> {
    if !matches!(function.invkind, INVOKE_FUNC | INVOKE_PROPERTYGET) {
        return None;
    }
    let count = usize::try_from(function.cParams).ok()?;
    if count > 128 || (count != 0 && function.lprgelemdescParam.is_null()) {
        return None;
    }
    if count > 0 {
        let parameter = unsafe { &*function.lprgelemdescParam.add(count - 1) };
        let flags = unsafe { parameter.Anonymous.paramdesc.wParamFlags.0 };
        if flags & PARAMFLAG_FRETVAL.0 != 0 {
            if flags & PARAMFLAG_FOUT.0 == 0 || parameter.tdesc.vt != VT_PTR {
                return None;
            }
            return object_result(info, &parameter.tdesc);
        }
    }
    object_result(info, &function.elemdescFunc.tdesc)
}

// Copy the interface while its descriptor is still borrowed. Never retain
// pointers into TYPEATTR, FUNCDESC or VARDESC after releasing the owner.
fn referenced_type(info: &ITypeInfo, mut descriptor: &TYPEDESC) -> Option<ITypeInfo> {
    for _ in 0..8 {
        if descriptor.vt != VT_PTR {
            break;
        }
        descriptor = unsafe { descriptor.Anonymous.lptdesc.as_ref()? };
    }
    if descriptor.vt != VT_USERDEFINED {
        return None;
    }
    unsafe { info.GetRefTypeInfo(descriptor.Anonymous.hreftype) }.ok()
}

fn object_result(info: &ITypeInfo, descriptor: &TYPEDESC) -> Option<CatalogReturn> {
    resolve_object(referenced_type(info, descriptor)?, 0)
}

fn resolve_object(target: ITypeInfo, depth: usize) -> Option<CatalogReturn> {
    if depth >= 8 {
        return None;
    }
    let attributes = unsafe { target.GetTypeAttr() }.ok()?;
    if attributes.is_null() {
        return None;
    }
    let (kind, alias) = unsafe {
        let kind = (*attributes).typekind;
        let alias = (kind == TKIND_ALIAS)
            .then(|| referenced_type(&target, &(*attributes).tdescAlias))
            .flatten();
        target.ReleaseTypeAttr(attributes);
        (kind, alias)
    };
    if kind == TKIND_ALIAS {
        return resolve_object(alias?, depth + 1);
    }
    if !matches!(kind, TKIND_COCLASS | TKIND_DISPATCH | TKIND_INTERFACE) {
        return None;
    }
    let mut library = None;
    let mut index = 0;
    unsafe { target.GetContainingTypeLib(&mut library, &mut index) }.ok()?;
    Some(CatalogReturn {
        library_id: library_identity(&library?).ok()?,
        name: type_name(&target, -1).ok()?,
    })
}

fn scalar_literal(raw: &VARIANT) -> Option<String> {
    // Metadata values are borrowed for the lifetime of their COM descriptor.
    // Never follow BYREF pointers or instantiate object-valued constants.
    unsafe {
        let value = &raw.Anonymous.Anonymous;
        let field = &value.Anonymous;
        Some(match value.vt {
            VT_EMPTY => "Empty".into(),
            VT_NULL => "Null".into(),
            VT_I1 => field.cVal.to_string(),
            VT_UI1 => field.bVal.to_string(),
            VT_I2 => field.iVal.to_string(),
            VT_UI2 => field.uiVal.to_string(),
            VT_I4 | VT_INT => field.lVal.to_string(),
            VT_UI4 | VT_UINT => field.ulVal.to_string(),
            VT_I8 => field.llVal.to_string(),
            VT_UI8 => field.ullVal.to_string(),
            VT_R4 => field.fltVal.to_string(),
            VT_R8 => field.dblVal.to_string(),
            VT_CY => {
                let scaled = field.cyVal.int64;
                let literal = fixed_point(u128::from(scaled.unsigned_abs()), 4, scaled < 0);
                format!("{literal}@")
            }
            VT_DATE if field.date.is_finite() => format!("CDate({})", field.date),
            VT_DECIMAL => {
                // DECIMAL overlays the entire VARIANT, including the VARTYPE.
                let decimal = raw.Anonymous.decVal;
                let flags = decimal.Anonymous1.Anonymous;
                if flags.scale > 28 || !matches!(flags.sign, 0 | 0x80) {
                    return None;
                }
                let magnitude =
                    (u128::from(decimal.Hi32) << 64) | u128::from(decimal.Anonymous2.Lo64);
                fixed_point(magnitude, usize::from(flags.scale), flags.sign == 0x80)
            }
            VT_ERROR if field.scode == DISP_E_PARAMNOTFOUND.0 => "Missing".into(),
            VT_ERROR => format!("Error &H{:08X}", field.scode as u32),
            VT_BOOL if field.boolVal.0 != 0 => "True".into(),
            VT_BOOL => "False".into(),
            VT_BSTR => format!("{:?}", field.bstrVal.to_string()),
            _ => return None,
        })
    }
}

fn fixed_point(magnitude: u128, scale: usize, negative: bool) -> String {
    let sign = if negative { "-" } else { "" };
    if scale == 0 {
        return format!("{sign}{magnitude}");
    }
    let digits = format!("{magnitude:0width$}", width = scale + 1);
    let (whole, fraction) = digits.split_at(digits.len() - scale);
    format!("{sign}{whole}.{fraction}")
}

fn enum_long(raw: &VARIANT) -> Option<i32> {
    // Copy integer VARIANT values. No ByRef, interface or memory-backed
    // payload is needed to represent a VBA enumeration's Long.
    unsafe {
        let value = &raw.Anonymous.Anonymous;
        let field = &value.Anonymous;
        Some(match value.vt {
            VT_I1 => i32::from(field.cVal),
            VT_UI1 => i32::from(field.bVal),
            VT_I2 => i32::from(field.iVal),
            VT_UI2 => i32::from(field.uiVal),
            VT_I4 => field.lVal,
            VT_INT => field.intVal,
            VT_UI4 => i32::try_from(field.ulVal).ok()?,
            VT_UINT => i32::try_from(field.uintVal).ok()?,
            VT_I8 => i32::try_from(field.llVal).ok()?,
            VT_UI8 => i32::try_from(field.ullVal).ok()?,
            _ => return None,
        })
    }
}

unsafe fn describe_function(info: &ITypeInfo, function: &FUNCDESC) -> Result<String, String> {
    let count = usize::try_from(function.cParams).map_err(|_| "Invalid type library arity")?;
    if count > 0 && function.lprgelemdescParam.is_null() {
        return Err("OLE returned no parameter descriptors".into());
    }
    let mut names = vec![BSTR::new(); count.min(128) + 1];
    let mut returned = 0;
    // OLE's GetNames fills owned BSTRs and may omit the last property-set name.
    let named = unsafe { info.GetNames(function.memid, &mut names, &mut returned) }.is_ok();
    // Automation supplies LCID and consumes the final [out, retval].
    // They do not occupy VBA argument slots or the optional suffix.
    // Property setters can have an injected locale before their value.
    // Preserve descriptor indices when GetNames includes hidden parameters.
    let mut indices = Vec::new();
    let mut result_type = None;
    for index in 0..count.min(128) {
        let parameter = unsafe { &*function.lprgelemdescParam.add(index) };
        let flags = unsafe { parameter.Anonymous.paramdesc.wParamFlags.0 };
        if flags & PARAMFLAG_FLCID.0 != 0 {
            continue;
        }
        let retval = PARAMFLAG_FRETVAL.0 | PARAMFLAG_FOUT.0;
        if index + 1 == count && flags & retval == retval && parameter.tdesc.vt == VT_PTR
            && let Some(result) = unsafe { parameter.tdesc.Anonymous.lptdesc.as_ref() }
        {
            result_type = Some(result);
            continue;
        }
        indices.push(index);
    }
    let visible = indices.len() + count.saturating_sub(128);
    let mut parameters = Vec::new();
    for (index, descriptor) in indices.into_iter().enumerate() {
        let parameter = unsafe { &*function.lprgelemdescParam.add(descriptor) };
        let parameter_metadata = unsafe { &parameter.Anonymous.paramdesc };
        let flags = parameter_metadata.wParamFlags.0;
        let mut modifiers = Vec::new();
        if flags & PARAMFLAG_FRETVAL.0 != 0 {
            modifiers.push("Retval");
        } else if flags & (PARAMFLAG_FIN.0 | PARAMFLAG_FOUT.0)
            == (PARAMFLAG_FIN.0 | PARAMFLAG_FOUT.0)
        {
            modifiers.push("In/Out");
        } else if flags & PARAMFLAG_FOUT.0 != 0 {
            modifiers.push("Out");
        }
        let optional = usize::try_from(function.cParamsOpt).unwrap_or_default();
        if function.cParamsOpt == -1 && index + 1 == visible {
            modifiers.push("ParamArray");
        } else if flags & (PARAMFLAG_FOPT.0 | PARAMFLAG_FHASDEFAULT.0) != 0
            || index >= visible.saturating_sub(optional)
        {
            modifiers.push("Optional");
        }
        let position = if returned as usize == count + 1 { descriptor } else { index };
        let name = if named && (position + 1) < returned as usize && !names[position + 1].is_empty() {
            names[position + 1].to_string()
        } else if index + 1 == visible
            && matches!(function.invkind, INVOKE_PROPERTYPUT | INVOKE_PROPERTYPUTREF)
        {
            "Value".into()
        } else {
            format!("arg{}", index + 1)
        };
        let prefix = if modifiers.is_empty() {
            String::new()
        } else {
            format!("{} ", modifiers.join(" "))
        };
        let kind = describe_type(info, &parameter.tdesc, 0);
        let default = if flags & PARAMFLAG_FHASDEFAULT.0 != 0 {
            unsafe { parameter_metadata.pparamdescex.as_ref() }
                .filter(|descriptor| {
                    descriptor.cBytes as usize >= std::mem::size_of_val(*descriptor)
                })
                .and_then(|descriptor| scalar_literal(&descriptor.varDefaultValue))
        } else {
            None
        };
        let default = default.map_or_else(String::new, |value| format!(" = {value}"));
        parameters.push(format!("{prefix}{name} As {kind}{default}"));
    }
    if count > 128 {
        parameters.push("…".into());
    }
    let mut signature = format!("({})", parameters.join(", "));
    let result = result_type.unwrap_or(&function.elemdescFunc.tdesc);
    if result.vt != VT_VOID {
        signature.push_str(" As ");
        signature.push_str(&describe_type(info, result, 0));
    }
    Ok(signature)
}

fn describe_type(info: &ITypeInfo, descriptor: &TYPEDESC, depth: usize) -> String {
    if depth >= 8 {
        return "…".into();
    }
    match descriptor.vt {
        VT_PTR | VT_SAFEARRAY => {
            let target = unsafe { descriptor.Anonymous.lptdesc.as_ref() };
            let target = target.map_or_else(
                || "?".into(),
                |target| describe_type(info, target, depth + 1),
            );
            if descriptor.vt == VT_PTR {
                format!("{target}*")
            } else {
                format!("SAFEARRAY({target})")
            }
        }
        VT_CARRAY => {
            // The caller holds the type-library attribute or member descriptor alive.
            let Some((element, bounds)) = (unsafe { fixed_array_descriptor(descriptor) }) else {
                return "CARRAY(?)".into();
            };
            let element = describe_type(info, element, depth + 1);
            format_fixed_array(&element, bounds)
        }
        VT_USERDEFINED => {
            let mut name = BSTR::new();
            let reference = unsafe { info.GetRefTypeInfo(descriptor.Anonymous.hreftype) };
            if let Ok(reference) = reference
                && unsafe {
                    reference.GetDocumentation(
                        -1,
                        Some(&mut name),
                        None,
                        std::ptr::null_mut(),
                        None,
                    )
                }
                .is_ok()
            {
                name.to_string()
            } else {
                "User-defined".into()
            }
        }
        kind => match kind {
            VT_I1 => "Int8",
            VT_UI1 => "Byte",
            VT_I2 => "Integer",
            VT_UI2 => "UInt16",
            VT_I4 | VT_INT => "Long",
            VT_UI4 | VT_UINT => "UInt32",
            VT_I8 => "LongLong",
            VT_UI8 => "UInt64",
            VT_R4 => "Single",
            VT_R8 => "Double",
            VT_CY => "Currency",
            VT_DATE => "Date",
            VT_DECIMAL => "Decimal",
            VT_BSTR => "String",
            VT_BOOL => "Boolean",
            VT_VARIANT => "Variant",
            VT_DISPATCH => "IDispatch",
            VT_UNKNOWN => "IUnknown",
            VT_ERROR => "Error",
            VT_HRESULT => "HRESULT",
            VT_VOID => "Void",
            _ => return format!("VARTYPE {}", kind.0),
        }
        .into(),
    }
}

// The OLE-owned descriptor and its trailing bounds must remain valid while borrowed.
unsafe fn fixed_array_descriptor(descriptor: &TYPEDESC) -> Option<(&TYPEDESC, &[SAFEARRAYBOUND])> {
    if descriptor.vt != VT_CARRAY {
        return None;
    }
    let raw = unsafe { descriptor.Anonymous.lpadesc };
    if raw.is_null() {
        return None;
    }
    let rank = usize::from(unsafe { (*raw).cDims });
    // The browser only displays arrays within VBA's 60-dimension limit.
    if !(1..=60).contains(&rank) {
        return None;
    }
    // ARRAYDESC declares a one-entry trailing array in the Windows headers.
    // The OLE descriptor actually allocates cDims entries here.
    let first_bound = unsafe { &raw const (*raw).rgbounds }.cast::<SAFEARRAYBOUND>();
    let bounds = unsafe { std::slice::from_raw_parts(first_bound, rank) };
    Some((unsafe { &(*raw).tdescElem }, bounds))
}

fn format_fixed_array(element: &str, bounds: &[SAFEARRAYBOUND]) -> String {
    use std::fmt::Write;

    let mut signature = format!("CARRAY({element}");
    for bound in bounds {
        let lower = i64::from(bound.lLbound);
        let upper = lower + i64::from(bound.cElements) - 1;
        let _ = write!(signature, ", {lower} To {upper}");
    }
    signature.push(')');
    signature
}

#[cfg(test)]
mod tests {
    #[test]
    fn vba_enum_long_accepts_only_representable_wide_integer_constants() {
        use super::{VARIANT, enum_long};
        for value in [i64::MIN, i64::from(i32::MIN) - 1, i64::from(i32::MIN), -1, 0,
            i64::from(i32::MAX), i64::from(i32::MAX) + 1, i64::MAX]
        {
            assert_eq!(enum_long(&VARIANT::from(value)), i32::try_from(value).ok());
        }
        for value in [0u64, i32::MAX as u64, i32::MAX as u64 + 1, u64::MAX] {
            assert_eq!(enum_long(&VARIANT::from(value)), i32::try_from(value).ok());
        }
        assert_eq!(enum_long(&VARIANT::from(1.0f64)), None);
    }

    #[test]
    fn displays_tail_bounds_from_fixed_array_metadata() {
        use super::{fixed_array_descriptor, format_fixed_array};
        use windows::Win32::System::{
            Com::{SAFEARRAYBOUND, TYPEDESC, TYPEDESC_0},
            Ole::ARRAYDESC,
            Variant::{VT_CARRAY, VT_I4},
        };

        #[repr(C)]
        struct Descriptor {
            element: TYPEDESC,
            rank: u16,
            bounds: [SAFEARRAYBOUND; 2],
        }

        use std::mem::offset_of;
        assert_eq!(
            offset_of!(Descriptor, element),
            offset_of!(ARRAYDESC, tdescElem)
        );
        assert_eq!(offset_of!(Descriptor, rank), offset_of!(ARRAYDESC, cDims));
        assert_eq!(
            offset_of!(Descriptor, bounds),
            offset_of!(ARRAYDESC, rgbounds)
        );

        let mut array = Descriptor {
            element: TYPEDESC {
                vt: VT_I4,
                ..Default::default()
            },
            rank: 2,
            bounds: [
                SAFEARRAYBOUND {
                    cElements: 4,
                    lLbound: -2,
                },
                SAFEARRAYBOUND {
                    cElements: u32::MAX,
                    lLbound: i32::MAX,
                },
            ],
        };
        let descriptor = TYPEDESC {
            vt: VT_CARRAY,
            Anonymous: TYPEDESC_0 {
                lpadesc: std::ptr::from_mut(&mut array).cast(),
            },
        };
        let (element, bounds) = unsafe { fixed_array_descriptor(&descriptor) }.unwrap();
        assert_eq!(element.vt, VT_I4);
        assert_eq!(
            format_fixed_array("Long", bounds),
            "CARRAY(Long, -2 To 1, 2147483647 To 6442450941)"
        );

        for rank in [0, 61] {
            array.rank = rank;
            let descriptor = TYPEDESC {
                vt: VT_CARRAY,
                Anonymous: TYPEDESC_0 {
                    lpadesc: std::ptr::from_mut(&mut array).cast(),
                },
            };
            assert!(unsafe { fixed_array_descriptor(&descriptor) }.is_none());
        }
        let missing = TYPEDESC {
            vt: VT_CARRAY,
            Anonymous: TYPEDESC_0 {
                lpadesc: std::ptr::null_mut(),
            },
        };
        assert!(unsafe { fixed_array_descriptor(&missing) }.is_none());
    }

    #[test]
    fn displays_fixed_point_dates_and_error_defaults_from_type_metadata() {
        use super::scalar_literal;
        use windows::Win32::{
            Foundation::{DECIMAL, DECIMAL_0, DECIMAL_1, DISP_E_PARAMNOTFOUND},
            System::{Com::CY, Variant::*},
        };

        let variant = |vt, payload| VARIANT {
            Anonymous: VARIANT_0 {
                Anonymous: std::mem::ManuallyDrop::new(VARIANT_0_0 {
                    vt,
                    Anonymous: payload,
                    ..Default::default()
                }),
            },
        };
        let currency = variant(
            VT_CY,
            VARIANT_0_0_0 {
                cyVal: CY { int64: i64::MIN },
            },
        );
        let date = variant(VT_DATE, VARIANT_0_0_0 { date: -1.25 });
        let missing = variant(
            VT_ERROR,
            VARIANT_0_0_0 {
                scode: DISP_E_PARAMNOTFOUND.0,
            },
        );
        let error = variant(
            VT_ERROR,
            VARIANT_0_0_0 {
                scode: 0x800A_07D7_u32 as i32,
            },
        );
        let decimal = |scale: u16, sign: u16| VARIANT {
            Anonymous: VARIANT_0 {
                decVal: DECIMAL {
                    wReserved: VT_DECIMAL.0,
                    Anonymous1: DECIMAL_0 {
                        signscale: (sign << 8) | scale,
                    },
                    Hi32: 1,
                    Anonymous2: DECIMAL_1 { Lo64: 1 },
                },
            },
        };
        assert_eq!(
            scalar_literal(&currency).as_deref(),
            Some("-922337203685477.5808@")
        );
        assert_eq!(scalar_literal(&date).as_deref(), Some("CDate(-1.25)"));
        assert_eq!(scalar_literal(&missing).as_deref(), Some("Missing"));
        assert_eq!(scalar_literal(&error).as_deref(), Some("Error &H800A07D7"));
        assert_eq!(
            scalar_literal(&decimal(2, 0x80)).as_deref(),
            Some("-184467440737095516.17")
        );
        assert_eq!(scalar_literal(&decimal(29, 0)), None);
        assert_eq!(scalar_literal(&decimal(0, 1)), None);
        assert_eq!(
            scalar_literal(&variant(VT_DATE, VARIANT_0_0_0 { date: f64::NAN })),
            None
        );
        assert_eq!(
            scalar_literal(&variant(
                VARENUM(VT_BYREF.0 | VT_CY.0),
                VARIANT_0_0_0 {
                    pcyVal: std::ptr::null_mut()
                },
            )),
            None
        );
    }

    #[test]
    fn automation_signature_omits_lcid_and_exposes_retval_as_the_return_type() {
        use windows::Win32::System::{
            Com::{ELEMDESC, FUNCDESC, TYPEDESC},
            Ole::{PARAMFLAG_FLCID, PARAMFLAG_FOUT, PARAMFLAG_FRETVAL},
            Variant::{VT_BSTR, VT_HRESULT, VT_I4, VT_PTR},
        };

        let _apartment = super::Apartment::enter().unwrap();
        let (library, _) = super::load_library(super::LibraryId {
            guid: "{420B2830-E718-11CF-893D-00A0C9054228}", major: 1, minor: 0, lcid: 0,
        }).unwrap();
        let info = unsafe { library.GetTypeInfo(0) }.unwrap();
        let mut result = TYPEDESC { vt: VT_BSTR, ..Default::default() };
        let mut args = [ELEMDESC::default(); 3];
        args[0].tdesc.vt = VT_I4;
        args[1].tdesc.vt = VT_I4;
        args[1].Anonymous.paramdesc.wParamFlags = PARAMFLAG_FLCID;
        args[2].tdesc.vt = VT_PTR;
        args[2].tdesc.Anonymous.lptdesc = &mut result;
        args[2].Anonymous.paramdesc.wParamFlags = PARAMFLAG_FOUT | PARAMFLAG_FRETVAL;
        let mut func = FUNCDESC {
            memid: i32::MAX, cParams: 3, cParamsOpt: 1,
            lprgelemdescParam: args.as_mut_ptr(), ..Default::default()
        };
        func.elemdescFunc.tdesc.vt = VT_HRESULT;
        // The synthetic descriptor and its pointees live through the call.
        let text = unsafe { super::describe_function(&info, &func) }.unwrap();
        assert_eq!(text, "(Optional arg1 As Long) As String");

        args[2] = ELEMDESC::default();
        args[2].tdesc.vt = VT_BSTR;
        func.lprgelemdescParam = args.as_mut_ptr();
        func.cParamsOpt = 0;
        func.invkind = super::INVOKE_PROPERTYPUT;
        func.elemdescFunc.tdesc.vt = super::VT_VOID;
        let put = unsafe { super::describe_function(&info, &func) }.unwrap();
        assert_eq!(put, "(arg1 As Long, Value As String)");
        args.swap(0, 1);
        func.lprgelemdescParam = args.as_mut_ptr();
        func.invkind = super::INVOKE_FUNC;
        func.cParamsOpt = 1;
        let method = unsafe { super::describe_function(&info, &func) }.unwrap();
        assert_eq!(method, "(arg1 As Long, Optional arg2 As String)");
    }

    #[test]
    fn reads_an_object_return_from_registered_scripting_metadata() {
        let library = super::LibraryId {
            guid: "{420B2830-E718-11CF-893D-00A0C9054228}",
            major: 1,
            minor: 0,
            lcid: 0,
        };
        let browser = super::inspect_matching(library, None, "FileSystemObject", 0)
            .unwrap()
            .unwrap();
        let result = browser.catalog_type.unwrap();
        let file = result
            .members
            .iter()
            .find(|member| member.name == "GetFile")
            .and_then(|member| member.result.as_ref())
            .expect("GetFile must return a typed File object");
        assert!(browser.related.iter().any(|target| target.name.eq_ignore_ascii_case(&file.name)
            && target.members.iter().any(|member| member.name.eq_ignore_ascii_case("Path"))));
        assert_eq!(file.library_id, result.library_id);
        assert!(matches!(file.name.as_str(), "File" | "IFile"));
    }

    #[test]
    fn includes_members_from_registered_msxml_base_interfaces() {
        let library = super::LibraryId {
            guid: "{F5078F18-C551-11D3-89B9-0000F81FE221}",
            major: 6,
            minor: 0,
            lcid: 0,
        };
        let _apartment = super::Apartment::enter().unwrap();
        let (library, _) = super::load_library(library).unwrap();
        let index = (0..unsafe { library.GetTypeInfoCount() })
            .find(|&index| {
                super::library_documentation_name(&library, index as i32)
                    .is_ok_and(|name| name.eq_ignore_ascii_case("IXMLDOMElement"))
            })
            .expect("IXMLDOMElement");
        let dispatch = unsafe { library.GetTypeInfo(index) }.unwrap();
        let handle = unsafe { dispatch.GetRefTypeOfImplType(u32::MAX) }.unwrap();
        let interface = unsafe { dispatch.GetRefTypeInfo(handle) }.unwrap();
        let mut members = Vec::new();
        let (description, kind) = super::inspect_members(&interface, 0, &mut members).unwrap();
        assert_eq!(kind, super::TKIND_INTERFACE);
        assert_eq!(super::inspect_members(&interface, 8, &mut Vec::new()).unwrap().1, super::TKIND_ALIAS);
        assert!(super::resolve_object(interface.clone(), 8).is_none());
        let resolved = super::resolve_object(interface.clone(), 0).unwrap();
        assert_eq!(resolved.name, super::type_name(&interface, -1).unwrap());
        assert!(description.iter().any(|entry| entry == "Inherits IXMLDOMNode"));
        assert!(members.iter().any(|member| member.name.eq_ignore_ascii_case("getAttribute")));
        assert!(members.iter().any(|member| member.name.eq_ignore_ascii_case("nodeName")));
        assert!(!members.iter().any(|member| member.name.eq_ignore_ascii_case("QueryInterface")));
    }

    #[test]
    fn browses_registered_ole_automation_types() {
        let library = || super::LibraryId {
            guid: "{00020430-0000-0000-C000-000000000046}",
            major: 2,
            minor: 0,
            lcid: 0,
        };
        let types = super::inspect(library(), "").unwrap();
        let alias = super::inspect_matching(library(), None, "OLE_COLOR", 0).unwrap().unwrap();
        let scalar = alias.catalog_type.unwrap();
        assert!(!scalar.enumeration && !scalar.object_type);
        assert!(alias.message.contains("Alias As"));
        assert!(types.lines().count() > 2, "{types}");
    }
    #[test]
    #[ignore = "requires Microsoft Excel's registered type library"]
    fn vba_worksheet_function_result_types_match_installed_excel() {
        let library = super::LibraryId {
            guid: "{00020813-0000-0000-C000-000000000046}",
            major: 1,
            minor: 9,
            lcid: 0,
        };
        let metadata = super::inspect(library, "WorksheetFunction").unwrap();
        let mut matched = 0;
        let mut differences = Vec::new();
        for line in metadata
            .lines()
            .filter_map(|line| line.strip_prefix("Method "))
        {
            let Some((name, signature)) = line.split_once('(') else {
                continue;
            };
            let Some(kind) =
                crate::vba_host::worksheet_function_vartype(&name.to_ascii_lowercase())
            else {
                continue;
            };
            let result = signature.rsplit_once(") As ").unwrap().1;
            let expected = match kind {
                5 => "Double",
                8 => "String",
                11 => "Boolean",
                12 => "Variant",
                _ => panic!("Unexpected declared type {kind} for {name}"),
            };
            if result != expected {
                differences.push(format!("{name}: Excel {result}, host {expected}"));
            }
            matched += 1;
        }
        assert!(differences.is_empty(), "{differences:?}");
        assert!(
            matched >= 75,
            "Only {matched} mapped methods in the installed Excel library"
        );
    }

    #[test]
    fn vba_stdole_loadpicture_signature_matches_host_named_arguments() {
        let library = super::LibraryId {
            guid: "{00020430-0000-0000-C000-000000000046}",
            major: 2,
            minor: 0,
            lcid: 0,
        };
        let details = super::inspect(library, "StdFunctions").unwrap();
        let signature = details
            .lines()
            .find(|line| line.to_ascii_lowercase().contains("loadpicture("))
            .expect(&details);
        for param in crate::vba_host::LOAD_PICTURE_PARAMETERS {
            assert!(
                signature.to_lowercase().contains(&format!("{param} as ")),
                "{signature}"
            );
        }
    }

    #[test]
    fn browses_a_registered_automation_types_members() {
        let library = super::LibraryId {
            guid: "{420B2830-E718-11CF-893D-00A0C9054228}",
            major: 1,
            minor: 0,
            lcid: 0,
        };
        let members = super::inspect(library, "IDictionary").unwrap();
        assert!(members.contains("Property Get Count"), "{members}");
        let add = members
            .lines()
            .find(|line| line.starts_with("Method Add("))
            .unwrap_or_else(|| panic!("{members}"));
        assert!(add.to_ascii_lowercase().contains("key as "), "{add}");
        assert!(add.to_ascii_lowercase().contains("item as "), "{add}");
    }

    #[test]
    fn browses_the_dictionary_coclass_and_scripting_enum_values() {
        let library = || super::LibraryId {
            guid: "{420B2830-E718-11CF-893D-00A0C9054228}",
            major: 1,
            minor: 0,
            lcid: 0,
        };
        let dictionary = super::inspect(library(), "Dictionary").unwrap();
        assert!(
            dictionary.contains("Implements IDictionary (default)"),
            "{dictionary}"
        );
        assert!(dictionary.contains("Property Get Count"), "{dictionary}");
        let comparison = super::inspect(library(), "CompareMethod").unwrap();
        assert!(
            comparison.contains("Const BinaryCompare As Long = 0"),
            "{comparison}"
        );
        assert!(
            comparison.contains("Const TextCompare As Long = 1"),
            "{comparison}"
        );
    }

    #[test]
    fn checks_registered_library_name_for_an_unnamed_reference() {
        let scripting = || super::LibraryId {
            guid: "{420B2830-E718-11CF-893D-00A0C9054228}",
            major: 1,
            minor: 0,
            lcid: 0,
        };
        let registered = super::registered_name(scripting()).unwrap();
        assert_eq!(registered, "Scripting");
        let resolve = |query| super::super::project_browser_query(query, |name| {
            super::super::reference_names_match(name, &registered)
        });
        assert_eq!(resolve("Dictionary.Count").unwrap(), ("Dictionary", Some("Count")));
        assert_eq!(resolve("Scripting.Dictionary").unwrap(), ("Scripting.Dictionary", None));
        assert!(
            super::inspect_matching(scripting(), Some("Foreign"), "CompareMethod", 0)
                .unwrap()
                .is_none()
        );
        let mut comparison =
            super::inspect_matching(scripting(), Some("sCrIPtinG"), "CompareMethod", 2)
                .unwrap()
                .unwrap();
        assert!(
            comparison.message.contains("Const TextCompare As Long = 1"),
            "{}",
            comparison.message,
        );
        comparison.focus_member("TextCompare").unwrap();
        assert!(
            comparison
                .message
                .starts_with("Scripting.CompareMethod.TextCompare\n")
        );
        assert!(comparison.message.contains("As Long = 1"));
        let catalog = comparison.catalog_type.unwrap();
        assert!(catalog.enumeration);
        assert_eq!(
            (
                catalog.library.as_str(),
                catalog.name.as_str(),
                catalog.priority
            ),
            ("Scripting", "CompareMethod", 2)
        );
        assert!(
            catalog
                .members
                .iter()
                .any(|member| member.name == "TextCompare"
                    && member.kind == lsp_types::CompletionItemKind::CONSTANT
                    && member.enum_value == Some(1))
        );
    }
}
