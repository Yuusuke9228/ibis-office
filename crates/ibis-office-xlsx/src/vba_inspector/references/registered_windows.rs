// SPDX-License-Identifier: AGPL-3.0-only

use windows::{
    Win32::{
        Foundation::RPC_E_CHANGED_MODE,
        System::{
            Com::{COINIT_APARTMENTTHREADED, CoInitializeEx, CoUninitialize},
            Ole::{LoadRegTypeLib, QueryPathOfRegTypeLib},
        },
    },
    core::{BSTR, GUID},
};

use super::LibraryId;

struct Apartment(bool);

impl Apartment {
    fn enter() -> windows::core::Result<Self> {
        // Initialize COM for this thread. If the thread already has a different
        // apartment model, use that apartment and leave its count alone.
        let result = unsafe { CoInitializeEx(None, COINIT_APARTMENTTHREADED) };
        if result == RPC_E_CHANGED_MODE {
            Ok(Self(false))
        } else {
            result.ok().map(|()| Self(true))
        }
    }
}

impl Drop for Apartment {
    fn drop(&mut self) {
        if self.0 {
            // Apartment never leaves the synchronous inspection call.
            unsafe { CoUninitialize() };
        }
    }
}

pub(super) fn inspect(library: LibraryId<'_>) -> Result<String, String> {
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
    for index in 0..count.min(4096) {
        result.push('\n');
        result.push_str(&documentation_name(index as i32)?);
    }
    if count > 4096 {
        result.push_str("\n…");
    }
    Ok(result)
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
        let types = super::inspect(library).unwrap();
        assert!(types.lines().count() > 2, "{types}");
    }
}
