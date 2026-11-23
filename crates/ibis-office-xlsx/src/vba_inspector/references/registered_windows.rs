// SPDX-License-Identifier: AGPL-3.0-only

use windows::{
    Win32::System::{
        Com::{
            INVOKE_FUNC, INVOKE_PROPERTYGET, INVOKE_PROPERTYPUT, INVOKE_PROPERTYPUTREF, ITypeInfo,
        },
        Ole::{LoadRegTypeLib, QueryPathOfRegTypeLib},
    },
    core::{BSTR, GUID},
};

use super::LibraryId;
use crate::vba_com::Apartment;

pub(super) fn inspect(library: LibraryId<'_>, type_name: &str) -> Result<String, String> {
    let guid =
        GUID::try_from(library.guid.trim_matches(['{', '}'])).map_err(|error| error.to_string())?;
    let _apartment = Apartment::enter().map_err(|error| error.to_string())?;
    // Resolve by registered GUID, version, and LCID. Workbook-provided paths
    // are never passed to OLE.
    let path = unsafe { QueryPathOfRegTypeLib(&guid, library.major, library.minor, library.lcid) }
        .map_err(|error| format!("Type library registration: {error}"))?;
    let path = path.to_string();
    let path_bytes = path.as_bytes();
    if !matches!(path_bytes, [drive, b':', b'\\', ..] if drive.is_ascii_alphabetic()) {
        return Err("The registered type library needs a local Windows path".into());
    }

    // Loading registered type metadata does not instantiate its COM classes.
    let library = unsafe { LoadRegTypeLib(&guid, library.major, library.minor, library.lcid) }
        .map_err(|error| format!("Type library load: {error}"))?;
    let attributes = unsafe { library.GetLibAttr() }.map_err(|error| error.to_string())?;
    if attributes.is_null() {
        return Err("OLE returned no type library attributes".into());
    }
    // OLE owns the attributes pointer until ReleaseTLibAttr.
    let (major, minor) = unsafe {
        let version = ((*attributes).wMajorVerNum, (*attributes).wMinorVerNum);
        library.ReleaseTLibAttr(attributes);
        version
    };
    let documentation_name = |index| {
        let mut name = BSTR::new();
        // The library writes a BSTR into the out parameter. BSTR frees it.
        unsafe {
            library.GetDocumentation(index, Some(&mut name), None, std::ptr::null_mut(), None)
        }
        .map_err(|error| error.to_string())?;
        Ok::<_, String>(name.to_string())
    };
    let mut result = format!("{} {major}.{minor}\n{path}", documentation_name(-1)?);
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
        let index = (0..count.min(4096))
            .find(|index| {
                documentation_name(*index as i32)
                    .is_ok_and(|name| name.eq_ignore_ascii_case(type_name))
            })
            .ok_or_else(|| format!("Type {type_name} was not found in the library"))?;
        let info = unsafe { library.GetTypeInfo(index) }.map_err(|error| error.to_string())?;
        result.push_str(&format!("\n\n{}\n", documentation_name(index as i32)?));
        result.push_str(&inspect_members(&info)?.join("\n"));
    }
    Ok(result)
}

fn inspect_members(info: &ITypeInfo) -> Result<Vec<String>, String> {
    let attributes = unsafe { info.GetTypeAttr() }.map_err(|error| error.to_string())?;
    if attributes.is_null() {
        return Err("OLE returned no type attributes".into());
    }
    // COM owns these descriptors. Copy only scalar fields before releasing them.
    let (functions, variables) = unsafe {
        let counts = ((*attributes).cFuncs, (*attributes).cVars);
        info.ReleaseTypeAttr(attributes);
        counts
    };
    let name = |member| {
        let mut name = BSTR::new();
        unsafe { info.GetDocumentation(member, Some(&mut name), None, std::ptr::null_mut(), None) }
            .map_err(|error| error.to_string())?;
        Ok::<_, String>(name.to_string())
    };
    let mut entries = Vec::new();
    for index in 0..u32::from(functions.min(4096)) {
        let descriptor = unsafe { info.GetFuncDesc(index) }.map_err(|error| error.to_string())?;
        if descriptor.is_null() {
            return Err("OLE returned no function descriptor".into());
        }
        let (memid, kind, parameters, optional) = unsafe {
            let raw = &*descriptor;
            let values = (raw.memid, raw.invkind, raw.cParams, raw.cParamsOpt);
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
        let arity = if optional < 0 {
            format!("{parameters} + ParamArray")
        } else if optional == 0 {
            parameters.to_string()
        } else {
            format!("{parameters}, {optional} optional")
        };
        entries.push(format!("{accessor} {} ({arity})", name(memid)?));
    }
    for index in 0..u32::from(variables.min(4096)) {
        let descriptor = unsafe { info.GetVarDesc(index) }.map_err(|error| error.to_string())?;
        if descriptor.is_null() {
            return Err("OLE returned no variable descriptor".into());
        }
        let member = unsafe {
            let memid = (*descriptor).memid;
            info.ReleaseVarDesc(descriptor);
            memid
        };
        entries.push(name(member)?);
    }
    if functions > 4096 || variables > 4096 {
        entries.push("…".into());
    }
    Ok(entries)
}

#[cfg(test)]
mod tests {
    #[test]
    fn browses_registered_ole_automation_types() {
        let library = super::LibraryId {
            guid: "{00020430-0000-0000-C000-000000000046}",
            major: 2,
            minor: 0,
            lcid: 0,
        };
        let types = super::inspect(library, "").unwrap();
        assert!(types.lines().count() > 2, "{types}");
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
        assert!(members.contains("Method Add"), "{members}");
    }
}
