// SPDX-License-Identifier: AGPL-3.0-only

//! Host-owned activation and member grants for self-contained Automation classes.
//! Type information supplies signatures. A workbook cannot grant itself members.

use super::*;

#[derive(Debug, Clone, Copy, PartialEq, Eq)]
pub(super) struct Class {
    prog_id: &'static str,
    pub(super) clsid: GUID,
    pub(super) name: &'static str,
    methods: &'static [&'static str],
    properties: &'static [&'static str],
    writable: &'static [&'static str],
    pub(super) enumerable: bool,
    pub(super) managed: bool,
}

const CLASSES: &[Class] = &[
    Class {
        prog_id: "Msxml2.MXNamespaceManager.6.0",
        clsid: GUID::from_u128(0x88d96a11_f192_11d4_a65f_0040963251e5),
        name: "MXNamespaceManager",
        methods: &[
            "reset",
            "pushcontext",
            "popcontext",
            "declareprefix",
            "geturi",
        ],
        properties: &["allowoverride"],
        writable: &["allowoverride"],
        enumerable: false,
        managed: false,
    },
    Class {
        prog_id: "System.Collections.ArrayList",
        clsid: GUID::from_u128(0x6896b49d_7afb_34dc_934e_5add38eeee39),
        name: "ArrayList",
        methods: &[
            "add",
            "clear",
            "contains",
            "indexof",
            "insert",
            "remove",
            "removeat",
            "removerange",
            "reverse",
            "sort",
            "toarray",
            "trimtosize",
        ],
        properties: &[
            "count",
            "item",
            "capacity",
            "isfixedsize",
            "isreadonly",
            "issynchronized",
        ],
        writable: &["item"],
        enumerable: true,
        managed: true,
    },
];

pub(super) fn lookup(name: &str) -> Option<&'static Class> {
    CLASSES
        .iter()
        .find(|class| class.prog_id.eq_ignore_ascii_case(name))
}

impl Class {
    pub(super) fn flags(&self, name: &str) -> Option<DISPATCH_FLAGS> {
        if self.methods.contains(&name) {
            Some(DISPATCH_METHOD)
        } else if self.properties.contains(&name) {
            Some(DISPATCH_PROPERTYGET)
        } else {
            None
        }
    }

    pub(super) fn writable(&self, name: &str) -> bool {
        self.writable.contains(&name)
    }
}

/// Bind managed Automation on demand. Keep the shim loaded for the
/// process lifetime because managed objects can outlive this call.
pub(super) fn prepare_managed_activation() -> windows::core::Result<()> {
    use windows::{
        Win32::System::{
            ClrHosting::{CLSID_CLRMetaHost, ICLRMetaHost, ICLRRuntimeInfo},
            LibraryLoader::{GetProcAddress, LOAD_LIBRARY_SEARCH_SYSTEM32, LoadLibraryExW},
        },
        core::{HRESULT, Interface, s, w},
    };
    type Create =
        unsafe extern "system" fn(*const GUID, *const GUID, *mut *mut std::ffi::c_void) -> HRESULT;
    static SHIM: std::sync::OnceLock<windows::core::Result<Create>> = std::sync::OnceLock::new();
    // Only the operating system's CLR shim is eligible. Unmanaged classes
    // and the editor do not require .NET to be installed.
    let create = SHIM
        .get_or_init(|| unsafe {
            let module = LoadLibraryExW(w!("mscoree.dll"), None, LOAD_LIBRARY_SEARCH_SYSTEM32)?;
            let address = GetProcAddress(module, s!("CLRCreateInstance"))
                .ok_or_else(windows::core::Error::from_thread)?;
            Ok(std::mem::transmute::<
                unsafe extern "system" fn() -> isize,
                Create,
            >(address))
        })
        .clone()?;
    let mut raw = std::ptr::null_mut();
    unsafe {
        create(&CLSID_CLRMetaHost, &ICLRMetaHost::IID, &mut raw).ok()?;
        if raw.is_null() {
            return Err(windows::Win32::Foundation::E_POINTER.into());
        }
        let host = ICLRMetaHost::from_raw(raw);
        if host
            .QueryLegacyV2RuntimeBinding::<ICLRRuntimeInfo>()
            .is_ok()
        {
            return Ok(());
        }
        let runtime: ICLRRuntimeInfo = host.GetRuntime(w!("v4.0.30319"))?;
        runtime.BindAsLegacyV2Runtime()
    }
}

#[cfg(test)]
mod tests {
    use super::*;

    #[test]
    fn vba_external_dispatch_grants_do_not_include_reflection_or_external_loads() {
        assert!(lookup("System.Activator").is_none());
        for class in CLASSES {
            for name in ["gettype", "load", "save", "syncroot", "getenumerator"] {
                assert!(class.flags(name).is_none());
                assert!(!class.writable(name));
            }
            assert!(
                class
                    .writable
                    .iter()
                    .all(|key| class.properties.contains(key))
            );
        }
    }
}
