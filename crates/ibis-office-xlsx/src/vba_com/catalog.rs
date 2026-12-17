// SPDX-License-Identifier: AGPL-3.0-only

//! Host-owned activation and member grants for self-contained Automation classes.
//! Type information supplies signatures. A workbook cannot grant itself members.

use super::*;

#[derive(Debug, Clone, Copy, PartialEq, Eq)]
/// Host policy for an in-process Automation class. Member names must be
/// lowercase. Only grant classes and members safe for approved workbooks.
/// CLSIDs come from host code, never from a workbook reference or document.
pub struct Class {
    pub prog_id: &'static str,
    pub clsid: GUID,
    pub name: &'static str,
    pub methods: &'static [&'static str],
    pub properties: &'static [&'static str],
    pub writable: &'static [&'static str],
    pub enumerable: bool,
    pub managed: bool,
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

static HOST_CLASSES: std::sync::OnceLock<&'static [Class]> = std::sync::OnceLock::new();

/// Install additional grants once at application startup. The default
/// policy does not consult the environment, an XLSM or the working directory.
/// This API is for the trusted embedding host and is not exposed to VBA.
pub fn install(classes: &'static [Class]) -> Result<(), &'static str> {
    for (index, class) in classes.iter().enumerate() {
        if class.prog_id.is_empty()
            || class.name.is_empty()
            || class.clsid == GUID::zeroed()
            || !class
                .prog_id
                .bytes()
                .all(|c| c.is_ascii_alphanumeric() || matches!(c, b'.' | b'_'))
            || class.name.contains('\0')
        {
            return Err("Invalid Automation identity");
        }
        if super::Objects::approved_class(class.prog_id).is_ok()
            || class
                .prog_id
                .eq_ignore_ascii_case("Scripting.FileSystemObject")
            || CLASSES.iter().chain(&classes[..index]).any(|other| {
                other.clsid == class.clsid || other.prog_id.eq_ignore_ascii_case(class.prog_id)
            })
        {
            return Err("Conflicting Automation grant");
        }
        let mut seen = std::collections::HashSet::new();
        for name in class.properties.iter().chain(class.methods) {
            if name.is_empty()
                || name.contains('\0')
                || name.to_ascii_lowercase() != *name
                || !seen.insert(name)
            {
                return Err("Ambiguous Automation member");
            }
        }
        if class
            .writable
            .iter()
            .any(|key| !class.properties.contains(key))
        {
            return Err("Undeclared writable Automation property");
        }
    }
    HOST_CLASSES
        .set(classes)
        .map_err(|_| "Automation grants already installed")
}

pub(crate) fn approved() -> impl Iterator<Item = &'static Class> {
    CLASSES
        .iter()
        .chain(HOST_CLASSES.get().copied().unwrap_or_default())
}

pub(super) fn lookup(name: &str) -> Option<&'static Class> {
    approved().find(|class| class.prog_id.eq_ignore_ascii_case(name))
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
    fn vba_host_can_bind_an_external_class_without_granting_every_member() {
        static WRITER: Class = Class {
            prog_id: "Msxml2.MXXMLWriter.6.0",
            clsid: GUID::from_u128(0x88d96a0f_f192_11d4_a65f_0040963251e5),
            name: "MXXMLWriter",
            methods: &[],
            properties: &["encoding", "indent"],
            writable: &["indent"],
            enumerable: false,
            managed: false,
        };
        static CONFLICT: [Class; 2] = [WRITER, WRITER];
        assert!(install(&CONFLICT).is_err());
        install(std::slice::from_ref(&WRITER)).unwrap();
        assert!(install(&[]).is_err());
        let mut objects = Objects::default();
        let Value::Object(id) = objects.create("msxml2.mxxmlwriter.6.0").unwrap() else {
            panic!()
        };
        objects
            .set_member(id, "indent", &[], &Value::Boolean(true))
            .unwrap();
        assert_eq!(
            objects.member(id, "indent", &[]).unwrap(),
            Some(Value::Boolean(true))
        );
        assert!(objects.member(id, "output", &[]).unwrap().is_none());
        assert!(
            objects
                .set_member(id, "encoding", &[], &Value::Text("UTF-8".into()))
                .is_err()
        );
        assert!(objects.active(WRITER.prog_id).is_err());
    }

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
