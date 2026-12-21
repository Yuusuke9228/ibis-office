// SPDX-License-Identifier: AGPL-3.0-only

//! Windows Automation for host-approved VBA objects.

use std::{borrow::Cow, cell::RefCell, collections::HashMap, mem::ManuallyDrop};

use ibis_vba::{HostError, ObjectHandle, Value, VbaArray, array_indices};
use windows::{
    Win32::{
        Foundation::{
            DECIMAL, DECIMAL_0, DECIMAL_0_0, DECIMAL_1, DISP_E_PARAMNOTFOUND, RPC_E_CHANGED_MODE,
            E_INVALIDARG, SysAllocStringByteLen, SysStringByteLen, VARIANT_BOOL,
        },
        System::{
            Com::{
                CLSCTX_INPROC_SERVER, COINIT_APARTMENTTHREADED, CY, CoCreateInstance,
                CoInitializeEx, CoUninitialize, DISPATCH_FLAGS, DISPATCH_METHOD,
                DISPATCH_PROPERTYGET, DISPATCH_PROPERTYPUT, DISPATCH_PROPERTYPUTREF, DISPPARAMS,
                ELEMDESC, EXCEPINFO, FADF_AUTO, FADF_EMBEDDED, FADF_FIXEDSIZE, FADF_STATIC,
                FUNCDESC, IDispatch, ITypeInfo, INVOKEKIND, SAFEARRAY,
                SAFEARRAYBOUND, IMPLTYPEFLAG_FDEFAULT, IMPLTYPEFLAG_FSOURCE, TKIND_COCLASS, TKIND_ALIAS, TKIND_ENUM, TKIND_DISPATCH, TKIND_INTERFACE, TYPEDESC,
            },
            Ole::{
                DISPID_NEWENUM, DISPID_PROPERTYPUT, GetActiveObject, IEnumVARIANT, PARAMDESCEX,
                PARAMFLAG_FHASDEFAULT, PARAMFLAG_FIN, PARAMFLAG_FLCID,
                PARAMFLAG_FOPT, PARAMFLAG_FOUT, PARAMFLAG_FRETVAL, SafeArrayCreate, SafeArrayCreateVector, SafeArrayGetDim,
                SafeArrayGetElement, SafeArrayGetElemsize, SafeArrayGetLBound, SafeArrayGetUBound,
                SafeArrayGetVartype, SafeArrayPutElement, TYPEFLAG_FDUAL,
            },
            Variant::{
                VARENUM, VARIANT, VARIANT_0, VARIANT_0_0, VARIANT_0_0_0, VT_ARRAY, VT_BOOL,
                VT_BSTR, VT_BYREF, VT_CY, VT_DATE, VT_DECIMAL, VT_DISPATCH, VT_EMPTY, VT_ERROR,
                VT_I1, VT_I2, VT_I4, VT_I8, VT_INT, VT_NULL, VT_PTR, VT_R4, VT_R8, VT_SAFEARRAY,
                VT_UI1, VT_UI2, VT_UI4, VT_UI8, VT_UINT, VT_UNKNOWN, VT_USERDEFINED, VT_VARIANT, VariantCopy,
                VariantCopyInd,
            },
        },
    },
    core::{BSTR, GUID, IUnknown, Interface as _, PCWSTR},
};

const DICTIONARY_CLSID: GUID = GUID::from_u128(0xee09b103_97e0_11cf_978f_00a02463e06f);
const COM_OBJECT_BASE: u64 = 1 << 60;
const MAX_OBJECTS: usize = 256;
const MAX_CACHED_VARIADIC_SIGNATURES: usize = 4096;
const MAX_ARRAY_ELEMENTS: usize = 65_536;
const MAX_ARRAY_DIMENSIONS: usize = 8;
const MAX_ARRAY_DEPTH: usize = 8;
const MAX_ARRAY_TEXT_BYTES: usize = 8 * 1024 * 1024;
mod adodb;
pub(crate) mod catalog;
mod msxml;
fn automation_element_size(kind: VARENUM) -> Option<usize> {
    Some(match kind {
        VT_VARIANT => std::mem::size_of::<VARIANT>(),
        VT_BSTR => std::mem::size_of::<BSTR>(),
        VT_DISPATCH => std::mem::size_of::<IDispatch>(),
        VT_UI1 => 1,
        VT_I2 | VT_BOOL => 2,
        VT_I4 | VT_R4 => 4,
        VT_I8 | VT_R8 | VT_CY | VT_DATE => 8,
        _ => return None,
    })
}

// Automation types without a matching VBA array subtype widen on input.
fn incoming_array_element(kind: VARENUM) -> Option<(usize, VARENUM)> {
    Some(match kind {
        VT_UNKNOWN => (std::mem::size_of::<IUnknown>(), VT_DISPATCH),
        VT_I1 => (1, VT_I2),
        VT_UI2 => (2, VT_I4),
        VT_INT => (4, VT_I4),
        VT_UI4 | VT_UINT => (4, VT_I8),
        VT_UI8 => (8, VT_VARIANT),
        VT_ERROR => (std::mem::size_of::<i32>(), VT_VARIANT),
        VT_DECIMAL => (std::mem::size_of::<DECIMAL>(), VT_VARIANT),
        _ => (automation_element_size(kind)?, kind),
    })
}

fn plain_array_element(kind: VARENUM, features: u16) -> bool {
    const LAYOUT_FLAGS: u16 = FADF_AUTO.0 | FADF_STATIC.0 | FADF_EMBEDDED.0 | FADF_FIXEDSIZE.0;
    features & !LAYOUT_FLAGS == 0
        && matches!(
            kind,
            VT_BOOL | VT_I1 | VT_I2 | VT_I4 | VT_I8 | VT_INT
                | VT_UI1 | VT_UI2 | VT_UI4 | VT_UI8 | VT_UINT
                | VT_R4 | VT_R8 | VT_CY | VT_DATE | VT_DECIMAL | VT_ERROR
        )
}

fn decode_decimal(decimal: DECIMAL) -> Result<Value, HostError> {
    // DECIMAL stores its sign and scale alongside a split 96-bit magnitude.
    let layout = unsafe { decimal.Anonymous1.Anonymous };
    if !matches!(layout.sign, 0 | 0x80) {
        return Err(HostError::new(13, "Invalid COM Decimal sign"));
    }
    let magnitude =
        (i128::from(decimal.Hi32) << 64) | i128::from(unsafe { decimal.Anonymous2.Lo64 });
    let mantissa = if layout.sign == 0 {
        magnitude
    } else {
        -magnitude
    };
    Value::from_decimal_parts(mantissa, u32::from(layout.scale))
        .ok_or_else(|| HostError::new(13, "Invalid COM Decimal scale"))
}

fn bstr_bytes_pointer(string: &BSTR) -> *const u8 {
    // BSTR is transparent over its pointer. Its slice-oriented as_ptr() would
    // substitute an empty slice for a BSTR containing exactly one byte.
    unsafe { std::mem::transmute_copy(string) }
}

fn decode_bstr(string: &BSTR) -> Result<Value, HostError> {
    // The containing VARIANT owns the string throughout the copy.
    let length = unsafe { SysStringByteLen(string) } as usize;
    if length > MAX_ARRAY_TEXT_BYTES {
        return Err(HostError::new(14, "COM string exceeds the execution limit"));
    }
    if length % 2 == 0 {
        Ok(Value::from_utf16(string.to_vec()))
    } else {
        let bytes = unsafe { std::slice::from_raw_parts(bstr_bytes_pointer(string), length) };
        Ok(Value::from_string_bytes(bytes.to_vec()))
    }
}

fn automation_array_length(bounds: &[(i32, i32)]) -> Result<usize, HostError> {
    if !(1..=MAX_ARRAY_DIMENSIONS).contains(&bounds.len()) {
        return Err(HostError::new(13, "Unsupported COM array rank"));
    }
    bounds.iter().try_fold(1, |count: usize, &(lo, hi)| {
        let extent = usize::try_from(i64::from(hi) - i64::from(lo) + 1)
            .map_err(|_| HostError::new(13, "Invalid COM array bounds"))?;
        count
            .checked_mul(extent)
            .filter(|&length| extent <= MAX_ARRAY_ELEMENTS && length <= MAX_ARRAY_ELEMENTS)
            .ok_or_else(|| HostError::new(28, "COM array exceeds the execution limit"))
    })
}

#[derive(Default)]
struct ArrayBudget<'a> {
    objects: Option<&'a Objects>,
    elements: usize,
    text_bytes: usize,
}

impl ArrayBudget<'_> {
    fn enter(&mut self, bounds: &[(i32, i32)], depth: usize) -> Result<usize, HostError> {
        if depth >= MAX_ARRAY_DEPTH {
            return Err(HostError::new(
                28,
                "COM array nesting exceeds the execution limit",
            ));
        }
        let count = automation_array_length(bounds)?;
        self.elements = self.elements.saturating_add(count);
        if self.elements > MAX_ARRAY_ELEMENTS {
            return Err(HostError::new(28, "COM array exceeds the execution limit"));
        }
        Ok(count)
    }

    fn check_element(&mut self, value: &Value) -> Result<(), HostError> {
        let bytes = match value {
            Value::Text(text) => text.len(),
            Value::Utf16(units) => units.len().saturating_mul(2),
            Value::ByteString(bytes) => bytes.len(),
            _ => 0,
        };
        self.text_bytes = self.text_bytes.saturating_add(bytes);
        if self.text_bytes > MAX_ARRAY_TEXT_BYTES {
            return Err(HostError::new(
                14,
                "COM array text exceeds the execution limit",
            ));
        }
        Ok(())
    }
}

const MAX_COLLECTION_ITEMS: usize = 8192;
const MAX_COLLECTION_TEXT_BYTES: usize = 1024 * 1024;

pub(crate) struct Apartment(bool);

impl Apartment {
    pub(crate) fn enter() -> windows::core::Result<Self> {
        // If the thread is already initialized with a different apartment
        // model, use that apartment without owning its initialization count.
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
            // This owner and its COM objects are confined to one thread.
            unsafe { CoUninitialize() };
        }
    }
}

#[derive(Clone, Copy, PartialEq, Eq)]
enum ObjectKind {
    Registered(&'static catalog::Class),
    Dictionary,
    RegExp,
    Matches,
    Match,
    SubMatches,
    Ado(adodb::Kind),
    Xml(msxml::Kind),
}

impl ObjectKind {
    fn name(self) -> &'static str {
        match self {
            Self::Registered(class) => class.name,
            Self::Dictionary => "Dictionary",
            Self::RegExp => "RegExp",
            Self::Matches => "MatchCollection",
            Self::Match => "Match",
            Self::SubMatches => "SubMatches",
            Self::Ado(kind) => kind.name(),
            Self::Xml(kind) => kind.name(),
        }
    }

    fn member_flags(self, member: &str) -> Option<DISPATCH_FLAGS> {
        match (self, member) {
            (Self::Registered(class), _) => class.flags(member),
            (Self::Dictionary, _) => dictionary_member_flags(member),
            (Self::Ado(kind), _) => kind.flags(member),
            (Self::Xml(kind), _) => kind.flags(member),
            (Self::RegExp, "test" | "replace" | "execute") => Some(DISPATCH_METHOD),
            (Self::RegExp, "pattern" | "ignorecase" | "global" | "multiline")
            | (Self::Matches | Self::SubMatches, "count" | "item")
            | (Self::Match, "value" | "firstindex" | "length" | "submatches") => {
                Some(DISPATCH_PROPERTYGET)
            }
            _ => None,
        }
    }

    fn child(self, member: &str) -> Option<Self> {
        match (self, member) {
            (Self::RegExp, "execute") => Some(Self::Matches),
            (Self::Matches, "item" | "_newenum") => Some(Self::Match),
            (Self::Match, "submatches") => Some(Self::SubMatches),
            (Self::Ado(kind), _) => kind.child(member).map(Self::Ado),
            (Self::Xml(kind), _) => kind.child(member).map(Self::Xml),
            _ => None,
        }
    }
}

#[derive(Default)]
pub(crate) struct Objects {
    objects: Vec<(ObjectKind, IDispatch)>,
    private_dictionaries: Vec<ObjectHandle>,
    variadic_signatures: RefCell<HashMap<(ObjectHandle, i32, u16), Option<usize>>>,
    // Drop native objects before uninitializing the apartment.
    apartment: Option<Apartment>,
}

impl Objects {
    fn approved_class(name: &str) -> Result<(ObjectKind, GUID), HostError> {
        if let Some(class) = catalog::lookup(name) {
            Ok((ObjectKind::Registered(class), class.clsid))
        } else if name.eq_ignore_ascii_case("Scripting.Dictionary") {
            Ok((ObjectKind::Dictionary, DICTIONARY_CLSID))
        } else if name.eq_ignore_ascii_case("VBScript.RegExp") || name.eq_ignore_ascii_case("VBScript.RegExp.55") {
            Ok((
                ObjectKind::RegExp,
                GUID::from_u128(0x3f4daca4_160d_11d2_a8e9_00104b365c9f),
            ))
        } else if let Some((kind, clsid)) = adodb::class(name) {
            Ok((ObjectKind::Ado(kind), clsid))
        } else if name.eq_ignore_ascii_case("MSXML2.DOMDocument.6.0") {
            Ok((ObjectKind::Xml(msxml::Kind::Document), msxml::DOCUMENT))
        } else {
            Err(HostError::new(429, "The COM class is unavailable to VBA"))
        }
    }

    fn enter_apartment(&mut self) -> Result<(), HostError> {
        if self.apartment.is_none() {
            self.apartment =
                Some(Apartment::enter().map_err(|e| HostError::new(429, e.to_string()))?);
        }
        Ok(())
    }

    pub(crate) fn create(&mut self, name: &str) -> Result<Value, HostError> {
        let (kind, clsid) = Self::approved_class(name)?;
        if self.objects.len() >= MAX_OBJECTS {
            return Err(HostError::new(28, "VBA COM object limit exceeded"));
        }
        self.enter_apartment()?;
        if matches!(kind, ObjectKind::Registered(class) if class.managed) {
            catalog::prepare_managed_activation().map_err(|error| HostError::new(429, error.to_string()))?;
        }
        // Only these pinned in-process classes can be activated by a workbook.
        let dispatch = unsafe { CoCreateInstance(&clsid, None, CLSCTX_INPROC_SERVER) }
            .map_err(|error| HostError::new(429, error.to_string()))?;
        if kind == ObjectKind::Xml(msxml::Kind::Document) {
            let off = Value::Boolean(false);
            for property in ["async", "resolveexternals", "validateonparse"] {
                invoke_id(&dispatch, resolve_member(&dispatch, property)?, DISPATCH_PROPERTYPUT,
                    std::iter::once(&off), None)?;
            }
            let prohibit_dtd = Value::Text("ProhibitDTD".into());
            let on = Value::Boolean(true);
            invoke_id(&dispatch, resolve_member(&dispatch, "setProperty")?, DISPATCH_METHOD,
                [&on, &prohibit_dtd].into_iter(), None)?;
        }
        let count = self.objects.len();
        let result = self.retain_dispatch(dispatch, kind)?;
        if kind == ObjectKind::Dictionary && self.objects.len() > count
            && let Value::Object(handle) = &result
        {
            self.private_dictionaries.push(*handle);
        }
        Ok(result)
    }

    pub(crate) fn active(&mut self, name: &str) -> Result<Value, HostError> {
        let (kind, clsid) = Self::approved_class(name)?;
        if matches!(kind, ObjectKind::Registered(_)) {
            return Err(HostError::new(429, "A private Automation instance is required"));
        }
        if matches!(kind, ObjectKind::Xml(_)) {
            return Err(HostError::new(429, "The caller must create its own XML parser"));
        }
        self.enter_apartment()?;
        let mut active = None;
        // The apartment is live and the output slot is writable for this call.
        unsafe { GetActiveObject(&clsid, None, &mut active) }
            .map_err(|error| HostError::new(429, error.to_string()))?;
        let dispatch: IDispatch = active.and_then(|object| object.cast().ok())
            .ok_or_else(|| HostError::new(429, "The active COM object has no Automation interface"))?;
        self.retain_active(dispatch, kind)
    }

    fn retain_active(&mut self, dispatch: IDispatch, kind: ObjectKind) -> Result<Value, HostError> {
        let result = self.retain_dispatch(dispatch, kind)?;
        // An existing identity may now be shared through the running object table.
        if let Value::Object(handle) = &result {
            self.private_dictionaries.retain(|owned| owned != handle);
        }
        Ok(result)
    }

    fn get(&self, object: ObjectHandle) -> Option<&IDispatch> {
        let index = usize::try_from(object.0.checked_sub(COM_OBJECT_BASE)?).ok()?;
        self.objects.get(index).map(|(_, dispatch)| dispatch)
    }

    fn kind(&self, object: ObjectHandle) -> Option<ObjectKind> {
        self.objects
            .get(usize::try_from(object.0.checked_sub(COM_OBJECT_BASE)?).ok()?)
            .map(|e| e.0)
    }

    pub(crate) fn type_name(&self, object: ObjectHandle) -> Option<&'static str> {
        self.kind(object).map(ObjectKind::name)
    }

    pub(crate) fn supports_xml_type(&self, object: ObjectHandle, class: &str) -> bool {
        let Some(ObjectKind::Xml(kind)) = self.kind(object) else {
            return false;
        };
        if kind.name().eq_ignore_ascii_case(class)
            || class.eq_ignore_ascii_case("IXMLDOMNode")
                && matches!(kind, msxml::Kind::Document | msxml::Kind::Element | msxml::Kind::Node)
        {
            return true;
        }
        if kind == msxml::Kind::Node && class.get(..7).is_some_and(|prefix| prefix.eq_ignore_ascii_case("IXMLDOM")) {
            return self.get(object).is_some_and(|dispatch| {
                resolve_member(dispatch, "nodeType")
                    .and_then(|member| invoke_id(dispatch, member, DISPATCH_PROPERTYGET, std::iter::empty(), Some(self)))
                    .and_then(|result| result.into_value_with_objects(Some(self)))
                    .is_ok_and(|result| match result {
                        Value::Integer(code) => msxml::node_supports(i32::from(code), class),
                        Value::Long(code) => msxml::node_supports(code, class),
                        _ => false,
                    })
            });
        }
        false
    }

    fn member_flags(&self, object: ObjectHandle, name: &str) -> Option<DISPATCH_FLAGS> {
        self.kind(object)?.member_flags(name)
    }

    fn cached_variadic_prefix(
        &self,
        object: ObjectHandle,
        member: i32,
        flags: DISPATCH_FLAGS,
        inspect: impl FnOnce() -> Result<Option<Option<usize>>, HostError>,
    ) -> Result<Option<usize>, HostError> {
        let key = (object, member, flags.0);
        if let Some(prefix) = self.variadic_signatures.borrow().get(&key).copied() {
            return Ok(prefix);
        }
        // Cache fixed and variadic descriptors. Unavailable metadata can be
        // queried again, and no RefCell borrow is held while calling COM.
        let inspected = inspect()?;
        if let Some(prefix) = inspected {
            let mut signatures = self.variadic_signatures.borrow_mut();
            if signatures.len() < MAX_CACHED_VARIADIC_SIGNATURES {
                signatures.insert(key, prefix);
            }
        }
        Ok(inspected.flatten())
    }

    fn retain_result(&mut self, item: Variant, kind: ObjectKind) -> Result<Value, HostError> {
        // QueryInterface returns an owned reference while the output VARIANT still owns its input.
        let value = unsafe { &item.0.Anonymous.Anonymous };
        let dispatch: IDispatch = unsafe {
            match value.vt {
                VT_DISPATCH => value.Anonymous.pdispVal.as_ref().cloned(),
                VT_UNKNOWN => value.Anonymous.punkVal.as_ref().and_then(|p| p.cast().ok()),
                _ => None,
            }
        }
        .ok_or_else(|| HostError::new(13, "Expected a COM match object"))?;
        self.retain_dispatch(dispatch, kind)
    }

    fn retain_dispatch(&mut self, dispatch: IDispatch, kind: ObjectKind) -> Result<Value, HostError> {
        let identity = dispatch
            .cast::<IUnknown>()
            .map_err(|e| HostError::new(440, e.to_string()))?;
        if let Some(id) = self.known_identity(&identity) {
            return Ok(Value::Object(id));
        }
        if self.objects.len() >= MAX_OBJECTS {
            return Err(HostError::new(28, "VBA COM object limit exceeded"));
        }
        let id = ObjectHandle(COM_OBJECT_BASE + self.objects.len() as u64);
        self.objects.push((kind, dispatch));
        Ok(Value::Object(id))
    }

    fn known_identity(&self, identity: &IUnknown) -> Option<ObjectHandle> {
        self.objects
            .iter()
            .position(|(_, dictionary)| {
                dictionary
                    .cast::<IUnknown>()
                    .is_ok_and(|candidate| candidate.as_raw() == identity.as_raw())
            })
            .map(|index| ObjectHandle(COM_OBJECT_BASE + index as u64))
    }

    pub(crate) fn contains(&self, object: ObjectHandle) -> bool {
        self.get(object).is_some()
    }

    pub(crate) fn accepts_object_assignment(&self, object: ObjectHandle, name: &str) -> bool {
        matches!((self.kind(object), name),
            (Some(ObjectKind::Dictionary), "item")
            | (Some(ObjectKind::Ado(adodb::Kind::Command | adodb::Kind::Recordset)), "activeconnection")
            | (Some(ObjectKind::Ado(adodb::Kind::Recordset)), "source"))
    }

    pub(crate) fn parameter_names(
        &self,
        object: ObjectHandle,
        name: &str,
    ) -> Result<Option<Vec<String>>, HostError> {
        let Some((dispatch, flags)) = self.get(object).zip(self.member_flags(object, name)) else {
            return Ok(None);
        };
        let Ok(info) = (unsafe { dispatch.GetTypeInfo(0, 0) }) else {
            return Ok(None);
        };
        let member = resolve_member(dispatch, name)?;
        // A derived dispinterface can omit inherited names. Read names
        // and HREFTYPEs in the same declaring interface as the FUNCDESC.
        let names_for = |owner: &ITypeInfo| -> Result<Vec<BSTR>, HostError> {
            let mut names = vec![BSTR::new(); 257];
            let mut count = 0;
            if unsafe { owner.GetNames(member, &mut names, &mut count) }.is_err() || count <= 1 {
                return Ok(Vec::new());
            }
            if count as usize > names.len() {
                return Err(HostError::new(440, "Invalid COM parameter metadata"));
            }
            names.truncate(count as usize);
            names.remove(0);
            Ok(names)
        };
        let names = inspect_dispatch_member(&info, member, flags, |owner, function| {
            let mut names = names_for(owner)?;
            if names.is_empty() && owner != &info {
                names = names_for(&info)?;
            }
            if names.is_empty() {
                return Ok(Some(Vec::new()));
            }
            unsafe { visible_parameter_names(Some(owner), function, &names) }.map(Some)
        })?;
        let names = match names {
            Some(names) => names,
            None => names_for(&info)?.iter().map(BSTR::to_string).collect(),
        };
        Ok((!names.is_empty()).then_some(names))
    }

    pub(crate) fn array_reference_parameters(
        &self,
        object: ObjectHandle,
        name: &str,
        count: usize,
    ) -> Result<Vec<(usize, i16)>, HostError> {
        self.writable_parameters(object, name, count)
            .map(|parameters| {
                parameters
                    .into_iter()
                    .filter(|(_, kind, _)| (*kind as u16 & VT_ARRAY.0) != 0)
                    .map(|(index, kind, _)| (index, kind & !(VT_ARRAY.0 as i16)))
                    .collect()
            })
    }

    pub(crate) fn writable_parameters(
        &self,
        object: ObjectHandle,
        name: &str,
        count: usize,
    ) -> Result<Vec<(usize, i16, bool)>, HostError> {
        let Some((dispatch, flags)) = self.get(object).zip(self.member_flags(object, name)) else {
            return Ok(Vec::new());
        };
        let member = resolve_member(dispatch, name)?;
        inspect_object_member(dispatch, member, flags, |owner, function| {
            // The ITypeInfo owns the parameter descriptors until ReleaseFuncDesc.
            unsafe { supplied_writable_parameters(Some(owner), function, count) }
        })
        .map(Option::unwrap_or_default)
    }

    fn validate_call(&self, object: ObjectHandle, name: &str, arguments: &[Value]) -> Result<(), HostError> {
        match self.kind(object) {
            Some(ObjectKind::Xml(kind)) => kind.validate_call(name, arguments),
            // Stream.Open also accepts URLs and external records. Only allow a fresh memory stream.
            Some(ObjectKind::Ado(adodb::Kind::Stream)) if name == "open"
                && arguments.iter().any(|value| !matches!(value, Value::Missing)) =>
            {
                Err(HostError::new(70, "Only in-memory ADO streams are available"))
            }
            _ => Ok(()),
        }
    }

    pub(crate) fn member_with_array_references(
        &mut self,
        object: ObjectHandle,
        name: &str,
        arguments: &[Value],
        references: &[Option<usize>],
        arrays: &[&Value],
    ) -> Result<(Value, Vec<Value>), HostError> {
        let (dispatch, flags) = self
            .get(object)
            .zip(self.member_flags(object, name))
            .ok_or_else(|| HostError::new(438, "COM member is unavailable"))?;
        self.validate_call(object, name, arguments)?;
        let member = resolve_member(dispatch, name)?;
        let (parameters, fixed, defaults) = inspect_object_member(dispatch, member, flags, |owner, function| {
            let parameters = unsafe { supplied_writable_parameters(Some(owner), function, arguments.len()) }?;
            let fixed = unsafe { variadic_prefix(Some(owner), function) }?;
            let defaults = unsafe { optional_defaults(Some(owner), function, arguments) }?.unwrap_or_default();
            Ok(Some((parameters.unwrap_or_default(), fixed, defaults)))
        })?.unwrap_or_default();
        let mut slots = vec![None; arrays.len()];
        for (position, kind, out) in parameters {
            let Some(index) = references.get(position).copied().flatten() else {
                continue;
            };
            let slot = slots
                .get_mut(index)
                .ok_or_else(|| HostError::new(450, "Invalid COM reference"))?;
            match slot {
                Some((old_kind, old_out)) if *old_kind == kind => *old_out &= out,
                Some(_) => return Err(HostError::new(13, "Incompatible aliased COM arguments")),
                None => *slot = Some((kind, out)),
            }
        }
        let slots = slots
            .into_iter()
            .collect::<Option<Vec<_>>>()
            .ok_or_else(|| HostError::new(450, "Missing COM parameter descriptor"))?;
        let (arguments, references) = pack_variadic_references(arguments, references, fixed)?;
        let (value, updates) = dispatch_references(
            dispatch,
            member,
            flags,
            &arguments,
            &references,
            arrays,
            &slots,
            Some(self),
            defaults,
        )?;
        Ok((self.decode_member_result(object, name, value)?, updates))
    }

    pub(crate) fn member(
        &mut self,
        object: ObjectHandle,
        name: &str,
        arguments: &[Value],
    ) -> Result<Option<Value>, HostError> {
        if name == "item" && self.kind(object) == Some(ObjectKind::Ado(adodb::Kind::Recordset)) {
            let Some(Value::Object(fields)) = self.member(object, "fields", &[])? else {
                return Err(HostError::new(91, "Recordset fields are unavailable"));
            };
            return self.member(fields, "item", arguments);
        }
        let Some((dictionary, flags)) = self.get(object).zip(self.member_flags(object, name))
        else {
            return Ok(None);
        };
        self.validate_call(object, name, arguments)?;
        let member = resolve_member(dictionary, name)?;
        let mut defaults = Vec::new();
        let fixed = self.cached_variadic_prefix(object, member, flags, || {
            let metadata = inspect_object_member(dictionary, member, flags, |owner, function| {
                let prefix = unsafe { variadic_prefix(Some(owner), function) }?;
                let defaults = unsafe { optional_defaults(Some(owner), function, arguments) }?;
                Ok(Some((prefix, defaults)))
            })?;
            Ok(match metadata {
                Some((prefix, None)) => Some(prefix),
                Some((_, Some(declared))) => {
                    defaults = declared;
                    None
                }
                None => None,
            })
        })?;
        let arguments = pack_variadic_arguments(arguments, fixed)?;
        let value = invoke_id_with_defaults(
            dictionary, member, flags, arguments.iter().rev(), Some(self), defaults,
        )?;
        self.decode_member_result(object, name, value).map(Some)
    }

    fn decode_member_result(&mut self, object: ObjectHandle, name: &str, value: Variant) -> Result<Value, HostError> {
        let child = self.kind(object).and_then(|kind| kind.child(name));
        if let Some(child) = child {
            // The owned VARIANT keeps the interface pointer live until registration.
            let raw = unsafe { &value.0.Anonymous.Anonymous };
            match raw.vt {
                VT_DISPATCH if unsafe { raw.Anonymous.pdispVal.is_none() } => return Ok(Value::Nothing),
                VT_UNKNOWN if unsafe { raw.Anonymous.punkVal.is_none() } => return Ok(Value::Nothing),
                VT_DISPATCH | VT_UNKNOWN => return self.retain_result(value, child),
                _ => {}
            }
        }
        value.into_value_with_objects(Some(self))
    }

    pub(crate) fn set_member(
        &self,
        object: ObjectHandle,
        name: &str,
        arguments: &[Value],
        value: &Value,
    ) -> Result<(), HostError> {
        let dictionary = self
            .get(object)
            .ok_or_else(|| HostError::new(91, "COM object is unavailable"))?;
        if let Some(ObjectKind::Registered(class)) = self.kind(object) {
            if !class.writable(name) {
                return Err(HostError::new(438, "The COM property cannot be assigned"));
            }
        } else if let Some(ObjectKind::Xml(kind)) = self.kind(object) {
            kind.validate_write(name, value)?;
        } else if !matches!(
            (self.kind(object), name),
            (Some(ObjectKind::Dictionary), "item" | "key" | "comparemode")
                | (
                    Some(ObjectKind::RegExp),
                    "global" | "pattern" | "ignorecase" | "multiline"
                )
        ) && !matches!(self.kind(object), Some(ObjectKind::Ado(kind)) if kind.writable(name)) {
            return Err(HostError::new(438, "The COM property cannot be assigned"));
        }
        invoke_id(
            dictionary,
            resolve_member(dictionary, name)?,
            if self.accepts_object_assignment(object, name) && matches!(value, Value::Object(_) | Value::Nothing) {
                DISPATCH_PROPERTYPUTREF
            } else {
                DISPATCH_PROPERTYPUT
            },
            std::iter::once(value).chain(arguments.iter().rev()),
            Some(self),
        )?;
        Ok(())
    }

    pub(crate) fn collection_items(
        &mut self,
        object: ObjectHandle,
    ) -> Result<Option<Vec<Value>>, HostError> {
        if matches!(self.kind(object), Some(ObjectKind::Registered(class)) if !class.enumerable) {
            return Ok(None);
        }
        let Some(dictionary) = self.get(object) else {
            return Ok(None);
        };
        let result = invoke_id(
            dictionary,
            DISPID_NEWENUM,
            DISPATCH_METHOD | DISPATCH_PROPERTYGET,
            std::iter::empty(),
            Some(self),
        )?;
        let enumeration = result.enumerator()?;
        let mut items = Vec::new();
        let mut text_bytes = 0;
        loop {
            let mut item = Variant(VARIANT::default());
            let mut fetched = 0;
            // COM fills one initialized VARIANT. Its owner clears it on every path.
            unsafe { enumeration.Next(std::slice::from_mut(&mut item.0), &mut fetched) }
                .ok()
                .map_err(|error| HostError::new(440, error.to_string()))?;
            if fetched == 0 {
                return Ok(Some(items));
            }
            if items.len() == MAX_COLLECTION_ITEMS {
                return Err(HostError::new(28, "VBA COM enumeration limit exceeded"));
            }
            let item = self.decode_member_result(object, "_newenum", item)?;
            if let Value::Text(key) = &item {
                text_bytes += key.len();
                if text_bytes > MAX_COLLECTION_TEXT_BYTES {
                    return Err(HostError::new(
                        14,
                        "VBA COM enumeration text limit exceeded",
                    ));
                }
            }
            items.push(item);
        }
    }
}

impl Drop for Objects {
    fn drop(&mut self) {
        // Dictionaries can retain themselves or each other through object-valued items.
        // Only break cycles in private objects. GetObject can return another
        // client's dictionary, which must survive our registry's teardown.
        for &handle in &self.private_dictionaries {
            let Some(dictionary) = self.get(handle) else { continue };
            if let Ok(member) = resolve_member(dictionary, "removeall") {
                let _ = dispatch(dictionary, member, DISPATCH_METHOD, &mut []);
            }
        }
    }
}

fn dictionary_member_flags(name: &str) -> Option<DISPATCH_FLAGS> {
    Some(match name {
        "add" | "exists" | "remove" | "removeall" | "keys" | "items" => DISPATCH_METHOD,
        "item" | "count" | "comparemode" => DISPATCH_PROPERTYGET,
        _ => return None,
    })
}

// HREFTYPE is relative to the declaring interface, which may be a base
// of the reported IDispatch. Only follow value aliases while TYPEATTR is
// borrowed. A user-defined class must not silently become a writable pointer.
fn automation_value_kind(owner: Option<&ITypeInfo>, ty: &TYPEDESC, depth: usize) -> Result<VARENUM, HostError> {
    // Dual interfaces in a vtable signature use a pointer to a named
    // interface. The outer [out] pointer has already been removed.
    if ty.vt == VT_PTR {
        let pointee = unsafe { ty.Anonymous.lptdesc.as_ref() }
            .ok_or_else(|| HostError::new(440, "Missing COM interface descriptor"))?;
        if pointee.vt != VT_USERDEFINED {
            return Err(HostError::new(13, "Expected a named Automation interface"));
        }
        let kind = automation_value_kind(owner, pointee, depth + 1)?;
        return match kind {
            VT_DISPATCH | VT_UNKNOWN => Ok(kind),
            _ => Err(HostError::new(13, "Expected an Automation interface pointer")),
        };
    }
    if !matches!(ty.vt, VT_USERDEFINED | VT_SAFEARRAY) {
        // In a TYPEDESC arrays must carry an element descriptor. Never
        // interpret a synthetic VARIANT flag as a validated array pointer.
        if ty.vt.0 & VT_ARRAY.0 != 0 {
            return Err(HostError::new(13, "Invalid COM array descriptor"));
        }
        return Ok(ty.vt);
    }
    if depth >= 8 {
        return Err(HostError::new(28, "COM type alias nesting limit exceeded"));
    }
    if ty.vt == VT_SAFEARRAY {
        // Resolve while the declaring interface's TYPEATTR still owns
        // tdescAlias. The alias can describe the entire array or its element.
        let element = unsafe { ty.Anonymous.lptdesc.as_ref() }
            .ok_or_else(|| HostError::new(440, "Missing COM array element type"))?;
        let kind = automation_value_kind(owner, element, depth + 1)?;
        incoming_array_element(kind)
            .ok_or_else(|| HostError::new(13, "Unsupported writable COM array element"))?;
        return Ok(VARENUM(VT_ARRAY.0 | kind.0));
    }
    let owner = owner.ok_or_else(|| HostError::new(440, "Missing COM parameter type owner"))?;
    let target = unsafe { owner.GetRefTypeInfo(ty.Anonymous.hreftype) }
        .map_err(|error| HostError::new(440, error.to_string()))?;
    named_automation_kind(&target, depth)
}

// A named coclass in a method signature refers to its default incoming
// interface. Never activate a server while inspecting its type library.
fn named_automation_kind(target: &ITypeInfo, depth: usize) -> Result<VARENUM, HostError> {
    if depth >= 8 {
        return Err(HostError::new(28, "COM type alias nesting limit exceeded"));
    }
    let attributes = unsafe { target.GetTypeAttr() }
        .map_err(|error| HostError::new(440, error.to_string()))?;
    let Some(data) = (unsafe { attributes.as_ref() }) else {
        return Err(HostError::new(440, "Missing COM parameter type attributes"));
    };
    let result = match data.typekind {
        TKIND_ENUM => Ok(VT_I4),
        TKIND_DISPATCH => Ok(VT_DISPATCH),
        TKIND_INTERFACE if data.guid == IDispatch::IID || data.wTypeFlags & TYPEFLAG_FDUAL.0 as u16 != 0 => {
            Ok(VT_DISPATCH)
        }
        TKIND_INTERFACE if data.guid == IUnknown::IID => Ok(VT_UNKNOWN),
        TKIND_ALIAS => automation_value_kind(Some(target), &data.tdescAlias, depth + 1),
        TKIND_COCLASS => default_automation_interface(target, data.cImplTypes, depth + 1),
        _ => Err(HostError::new(13, "Expected a COM value type")),
    };
    unsafe { target.ReleaseTypeAttr(attributes) };
    result
}

fn default_automation_interface(owner: &ITypeInfo, count: u16, depth: usize) -> Result<VARENUM, HostError> {
    if count > 256 {
        return Err(HostError::new(28, "COM interface limit exceeded"));
    }
    let failure = |error: windows::core::Error| HostError::new(440, error.to_string());
    let mut candidate = None;
    for i in 0..u32::from(count) {
        let flags = unsafe { owner.GetImplTypeFlags(i) }.map_err(failure)?;
        if flags.0 & IMPLTYPEFLAG_FSOURCE.0 != 0 || flags.0 & IMPLTYPEFLAG_FDEFAULT.0 == 0 {
            continue;
        }
        if candidate.replace(i).is_some() {
            return Err(HostError::new(440, "Ambiguous default COM interface"));
        }
    }
    let index = candidate.ok_or_else(|| HostError::new(13, "No default Automation interface"))?;
    let reference = unsafe { owner.GetRefTypeOfImplType(index) }.map_err(failure)?;
    let interface = unsafe { owner.GetRefTypeInfo(reference) }.map_err(failure)?;
    match named_automation_kind(&interface, depth)? {
        kind @ (VT_DISPATCH | VT_UNKNOWN) => Ok(kind),
        _ => Err(HostError::new(13, "Invalid default Automation interface")),
    }
}

fn inspect_object_member<T>(
    object: &IDispatch,
    member: i32,
    flags: DISPATCH_FLAGS,
    inspect: impl FnMut(&ITypeInfo, &FUNCDESC) -> Result<Option<T>, HostError>,
) -> Result<Option<T>, HostError> {
    let Ok(info) = (unsafe { object.GetTypeInfo(0, 0) }) else {
        return Ok(None);
    };
    inspect_dispatch_member(&info, member, flags, inspect)
}

fn inspect_dispatch_member<T>(
    info: &ITypeInfo,
    member: i32,
    flags: DISPATCH_FLAGS,
    mut inspect: impl FnMut(&ITypeInfo, &FUNCDESC) -> Result<Option<T>, HostError>,
) -> Result<Option<T>, HostError> {
    let mut info = info.clone();
    for _ in 0..8 {
        let attributes = unsafe { info.GetTypeAttr() }
            .map_err(|error| HostError::new(440, error.to_string()))?;
        let Some(attributes_ref) = (unsafe { attributes.as_ref() }) else {
            return Err(HostError::new(440, "COM returned no type attributes"));
        };
        let (guid, functions, bases, kind, type_flags) = (
            attributes_ref.guid, attributes_ref.cFuncs, attributes_ref.cImplTypes,
            attributes_ref.typekind, attributes_ref.wTypeFlags,
        );
        unsafe { info.ReleaseTypeAttr(attributes) };
        if guid == IUnknown::IID || guid == IDispatch::IID {
            break;
        }

        let (declared_here, result) = inspect_own_dispatch_member(
            &info, functions, member, flags, &mut inspect,
        )?;
        if declared_here {
            return Ok(result);
        }

        let reference_at = |index| unsafe {
            info.GetRefTypeOfImplType(index)
                .and_then(|reference| info.GetRefTypeInfo(reference))
                .ok()
        };
        // A dual dispatch description can point directly to IDispatch.
        // Its vtable counterpart specifies the actual base interface.
        let dual = kind == TKIND_DISPATCH && type_flags & TYPEFLAG_FDUAL.0 as u16 != 0;
        let next = dual.then(|| reference_at(u32::MAX)).flatten().or_else(|| {
            if bases > 0 && matches!(kind, TKIND_DISPATCH | TKIND_INTERFACE) {
                reference_at(0)
            } else {
                None
            }
        });
        let Some(next) = next else { break };
        info = next;
    }
    Ok(None)
}

fn inspect_own_dispatch_member<T>(
    info: &ITypeInfo,
    functions: u16,
    member: i32,
    flags: DISPATCH_FLAGS,
    inspect: &mut impl FnMut(&ITypeInfo, &FUNCDESC) -> Result<Option<T>, HostError>,
) -> Result<(bool, Option<T>), HostError> {
    let mut declared_here = false;
    for index in 0..u32::from(functions.min(4096)) {
        let descriptor = unsafe { info.GetFuncDesc(index) }
            .map_err(|error| HostError::new(440, error.to_string()))?;
        let Some(function) = (unsafe { descriptor.as_ref() }) else {
            return Err(HostError::new(440, "COM returned no function descriptor"));
        };
        let result = if function.memid == member && function.invkind == INVOKEKIND(i32::from(flags.0)) {
            declared_here = true;
            inspect(info, function)
        } else {
            Ok(None)
        };
        unsafe { info.ReleaseFuncDesc(descriptor) };
        if let Some(result) = result? {
            return Ok((true, Some(result)));
        }
    }
    Ok((declared_here, None))
}

/// The caller must keep the complete COM descriptor alive.
unsafe fn parameter_descriptors(function: &FUNCDESC) -> Result<&[ELEMDESC], HostError> {
    let declared = usize::try_from(function.cParams)
        .ok()
        .filter(|&count| count <= 256)
        .ok_or_else(|| HostError::new(440, "Invalid COM parameter count"))?;
    if declared == 0 {
        return Ok(&[]);
    }
    if function.lprgelemdescParam.is_null() {
        return Err(HostError::new(440, "COM returned no parameter descriptors"));
    }
    Ok(unsafe { std::slice::from_raw_parts(function.lprgelemdescParam, declared) })
}

fn is_visible_parameter(parameter: &ELEMDESC) -> bool {
    let flags = unsafe { parameter.Anonymous.paramdesc.wParamFlags.0 };
    flags & (PARAMFLAG_FRETVAL.0 | PARAMFLAG_FLCID.0) == 0
}

struct ArgumentDefault {
    position: usize,
    value: Variant,
    by_ref: Option<VARENUM>,
    decimal: Option<DECIMAL>,
}

/// Copy omitted defaults while their containing ITypeInfo descriptor is alive.
/// An empty returned list still means the signature has declared defaults.
unsafe fn optional_defaults(
    owner: Option<&ITypeInfo>,
    function: &FUNCDESC,
    arguments: &[Value],
) -> Result<Option<Vec<ArgumentDefault>>, HostError> {
    let mut defaults = None;
    let mut text_bytes = 0usize;
    let params = unsafe { parameter_descriptors(function) }?;
    for (position, parameter) in params.iter().filter(|p| is_visible_parameter(p)).enumerate() {
        let data = unsafe { parameter.Anonymous.paramdesc };
        if data.wParamFlags.0 & PARAMFLAG_FHASDEFAULT.0 == 0 {
            continue;
        }
        if function.cParamsOpt == -1 {
            return Err(HostError::new(440, "COM varargs cannot declare defaults"));
        }
        let defaults = defaults.get_or_insert_with(Vec::new);
        if arguments.get(position).is_some_and(|value| *value != Value::Missing) {
            continue;
        }
        let extended = data.pparamdescex;
        let size = unsafe { extended.cast::<u32>().as_ref() };
        if !size.is_some_and(|&size| size as usize >= std::mem::size_of::<PARAMDESCEX>()) {
            return Err(HostError::new(440, "Invalid COM default descriptor"));
        }
        let raw = unsafe { &(*extended).varDefaultValue };
        let payload = unsafe { &raw.Anonymous.Anonymous };
        let kind = payload.vt;
        text_bytes = text_bytes.saturating_add(default_text_size(payload)?);
        if text_bytes > MAX_ARRAY_TEXT_BYTES {
            return Err(HostError::new(14, "COM default strings exceed the execution limit"));
        }
        let pointer_kind = if parameter.tdesc.vt == VT_PTR {
            let pointee = unsafe { parameter.tdesc.Anonymous.lptdesc.as_ref() }
                .ok_or_else(|| HostError::new(440, "Missing COM default reference type"))?;
            automation_value_kind(owner, pointee, 0)?
        } else {
            VT_EMPTY
        };
        let writable = data.wParamFlags.0 & PARAMFLAG_FOUT.0 != 0;
        if writable && pointer_kind == VT_EMPTY {
            return Err(HostError::new(440, "Invalid COM writable default type"));
        }
        if writable && data.wParamFlags.0 & PARAMFLAG_FIN.0 == 0 {
            return Err(HostError::new(440, "COM output-only parameter cannot have an input default"));
        }
        let by_ref = (writable || pointer_kind == VT_VARIANT || is_default_scalar(pointer_kind))
            .then_some(pointer_kind);
        if let Some(expected) = by_ref
            && expected != VT_VARIANT && expected != kind
            && !matches!((expected, kind), (VT_INT, VT_I4) | (VT_I4, VT_INT) | (VT_UINT, VT_UI4) | (VT_UI4, VT_UINT))
        {
            return Err(HostError::new(13, "COM ByRef default type mismatch"));
        }
        let decimal = (by_ref == Some(VT_DECIMAL)).then(|| {
            let mut decimal = unsafe { raw.Anonymous.decVal };
            decimal.wReserved = 0;
            decimal
        });
        let mut value = Variant(VARIANT::default());
        unsafe { VariantCopy(&mut value.0, raw) }
            .map_err(|error| HostError::new(440, error.to_string()))?;
        defaults.push(ArgumentDefault { position, value, by_ref, decimal });
    }
    Ok(defaults)
}

fn is_default_scalar(kind: VARENUM) -> bool {
    matches!(
        kind,
        VT_I1 | VT_UI1 | VT_I2 | VT_UI2 | VT_I4 | VT_UI4 | VT_I8 | VT_UI8 | VT_INT | VT_UINT
            | VT_R4 | VT_R8 | VT_DATE | VT_CY | VT_DECIMAL | VT_BOOL | VT_ERROR | VT_BSTR
    )
}

fn default_text_size(value: &VARIANT_0_0) -> Result<usize, HostError> {
    match value.vt {
        VT_BSTR => Ok(unsafe { SysStringByteLen(&value.Anonymous.bstrVal) } as usize),
        VT_EMPTY | VT_NULL => Ok(0),
        VT_DISPATCH if unsafe { value.Anonymous.pdispVal.is_none() } => Ok(0),
        VT_UNKNOWN if unsafe { value.Anonymous.punkVal.is_none() } => Ok(0),
        kind if is_default_scalar(kind) => Ok(0),
        _ => Err(HostError::new(13, "Unsupported COM default value")),
    }
}

/// The caller must keep the complete COM descriptor alive.
unsafe fn variadic_prefix(owner: Option<&ITypeInfo>, function: &FUNCDESC) -> Result<Option<usize>, HostError> {
    if function.cParamsOpt != -1 {
        return Ok(None);
    }
    let params = unsafe { parameter_descriptors(function) }?;
    let mut visible = params.iter().filter(|parameter| is_visible_parameter(parameter));
    let tail = visible.next_back()
        .ok_or_else(|| HostError::new(440, "COM varargs descriptor has no packing parameter"))?;
    let flags = unsafe { tail.Anonymous.paramdesc.wParamFlags.0 };
    let descriptor = if tail.tdesc.vt == VT_PTR {
        unsafe { tail.tdesc.Anonymous.lptdesc.as_ref() }
    } else {
        Some(&tail.tdesc)
    };
    let packing = descriptor.map(|ty| automation_value_kind(owner, ty, 0)).transpose()?;
    if flags & PARAMFLAG_FOUT.0 != 0 || packing != Some(VARENUM(VT_ARRAY.0 | VT_VARIANT.0)) {
        return Err(HostError::new(440, "Invalid COM varargs packing parameter"));
    }
    Ok(Some(visible.count()))
}

/// GetNames omits hidden parameters on dispinterfaces. Other interfaces can
/// return names in the full descriptor order, including LCID and the result.
unsafe fn visible_parameter_names(
    owner: Option<&ITypeInfo>,
    function: &FUNCDESC,
    names: &[BSTR],
) -> Result<Vec<String>, HostError> {
    let params = unsafe { parameter_descriptors(function) }?;
    let visible = params.iter().filter(|parameter| is_visible_parameter(parameter)).count();
    let mut named: Vec<String> = if names.len() == params.len() {
        names.iter().zip(params)
            .filter(|(_, parameter)| is_visible_parameter(parameter))
            .map(|(name, _)| name.to_string())
            .collect()
    } else if names.len() == visible || (visible == params.len() && names.len() < visible) {
        names.iter().map(BSTR::to_string).collect()
    } else {
        return Err(HostError::new(440, "Invalid COM parameter name metadata"));
    };
    if let Some(fixed) = unsafe { variadic_prefix(owner, function) }? {
        // The final descriptor describes the packing array, not a named VBA argument.
        named.truncate(fixed);
    }
    Ok(named)
}

/// Read writable Automation descriptors for arguments present at the call site.
/// The caller must keep the complete COM descriptor alive for this call.
unsafe fn supplied_writable_parameters(
    owner: Option<&ITypeInfo>,
    function: &FUNCDESC,
    supplied: usize,
) -> Result<Option<Vec<(usize, i16, bool)>>, HostError> {
    let params = unsafe { parameter_descriptors(function) }?;
    let optional = usize::try_from(function.cParamsOpt).unwrap_or_default();
    let visible = params
        .iter()
        .filter(|parameter| is_visible_parameter(parameter))
        .collect::<Vec<_>>();
    let fixed = unsafe { variadic_prefix(owner, function) }?;
    if optional > visible.len() {
        return Err(HostError::new(440, "Invalid COM optional parameter count"));
    }
    // Some dual interfaces mark the optional tail only on the individual
    // descriptors. Never skip a required slot before the last required argument.
    let optional = if optional == 0 && fixed.is_none() {
        visible.iter().rev().take_while(|parameter| {
            let flags = unsafe { parameter.Anonymous.paramdesc.wParamFlags.0 };
            flags & (PARAMFLAG_FOPT.0 | PARAMFLAG_FHASDEFAULT.0) != 0
        }).count()
    } else {
        optional
    };
    let positions = if let Some(fixed) = fixed {
        if supplied < fixed {
            return Ok(None);
        }
        fixed
    } else if (visible.len() - optional..=visible.len()).contains(&supplied) {
        supplied
    } else {
        return Ok(None);
    };
    let mut writable = Vec::new();
    for (index, parameter) in visible.into_iter().take(positions).enumerate() {
        let flags = unsafe { parameter.Anonymous.paramdesc.wParamFlags.0 };
        if flags & PARAMFLAG_FOUT.0 == 0 {
            continue;
        }
        if parameter.tdesc.vt != VT_PTR {
            return Err(HostError::new(13, "Invalid writable COM parameter"));
        }
        let ty = unsafe { parameter.tdesc.Anonymous.lptdesc.as_ref() }
            .ok_or_else(|| HostError::new(440, "Missing COM output type"))?;
        let resolved = automation_value_kind(owner, ty, 0)?;
        let kind = if resolved.0 & VT_ARRAY.0 != 0 || matches!(
            resolved,
            VT_I1
                | VT_I2
                | VT_UI2
                | VT_I4
                | VT_INT
                | VT_UI4
                | VT_UINT
                | VT_I8
                | VT_UI8
                | VT_UI1
                | VT_R4
                | VT_R8
                | VT_DATE
                | VT_CY
                | VT_DECIMAL
                | VT_BOOL
                | VT_BSTR
                | VT_ERROR
                | VT_DISPATCH
                | VT_UNKNOWN
                | VT_VARIANT
        ) {
            resolved.0
        } else {
            return Err(HostError::new(
                13,
                "Unsupported writable COM parameter type",
            ));
        };
        writable.push((index, kind as i16, flags & PARAMFLAG_FIN.0 == 0));
    }
    Ok(Some(writable))
}

pub(crate) fn invoke<'a>(
    object: &IDispatch,
    name: &str,
    flags: DISPATCH_FLAGS,
    arguments: impl Iterator<Item = &'a Value>,
) -> Result<Value, HostError> {
    invoke_id(
        object,
        resolve_member(object, name)?,
        flags,
        arguments,
        None,
    )?
    .into_value()
}

fn resolve_member(object: &IDispatch, name: &str) -> Result<i32, HostError> {
    let member_name: Vec<_> = name.encode_utf16().chain([0]).collect();
    let member_name = PCWSTR(member_name.as_ptr());
    let iid = GUID::zeroed();
    let mut member = 0;
    // The UTF-16 name is terminated and remains alive for the call.
    unsafe { object.GetIDsOfNames(&iid, &member_name, 1, 0, &mut member) }
        .map_err(|error| HostError::new(438, error.to_string()))?;

    Ok(member)
}

fn pack_variadic_arguments(
    arguments: &[Value],
    fixed: Option<usize>,
) -> Result<Cow<'_, [Value]>, HostError> {
    let Some(fixed) = fixed else { return Ok(Cow::Borrowed(arguments)) };
    let Some((prefix, trailing)) = arguments.split_at_checked(fixed) else {
        return Err(HostError::new(449, "Required COM varargs prefix argument missing"));
    };
    if trailing.len() > MAX_ARRAY_ELEMENTS {
        return Err(HostError::new(28, "COM array exceeds the execution limit"));
    }
    let array = VbaArray::from_automation_values(
        vec![(0, trailing.len() as i32 - 1)], trailing.to_vec(),
    ).ok_or_else(|| HostError::new(13, "Invalid COM varargs array"))?;
    let mut packed = prefix.to_vec();
    packed.push(Value::Array(Box::new(array)));
    Ok(Cow::Owned(packed))
}

fn pack_variadic_references<'a>(
    arguments: &'a [Value],
    references: &'a [Option<usize>],
    fixed: Option<usize>,
) -> Result<(Cow<'a, [Value]>, Cow<'a, [Option<usize>]>), HostError> {
    let packed = pack_variadic_arguments(arguments, fixed)?;
    let Some(fixed) = fixed else { return Ok((packed, Cow::Borrowed(references))) };
    if arguments.len() != references.len() || references[fixed..].iter().any(Option::is_some) {
        return Err(HostError::new(450, "Invalid COM varargs reference mapping"));
    }
    let mut packed_references = references[..fixed].to_vec();
    packed_references.push(None);
    Ok((packed, Cow::Owned(packed_references)))
}

fn invoke_id<'a>(
    object: &IDispatch,
    member: i32,
    flags: DISPATCH_FLAGS,
    arguments: impl Iterator<Item = &'a Value>,
    objects: Option<&Objects>,
) -> Result<Variant, HostError> {
    invoke_id_with_defaults(object, member, flags, arguments, objects, Vec::new())
}

fn invoke_id_with_defaults<'a>(
    object: &IDispatch,
    member: i32,
    flags: DISPATCH_FLAGS,
    arguments: impl Iterator<Item = &'a Value>,
    objects: Option<&Objects>,
    defaults: Vec<ArgumentDefault>,
) -> Result<Variant, HostError> {
    let mut arguments = arguments
        .map(|value| Variant::from_value_with_objects(value, objects))
        .collect::<Result<Vec<_>, _>>()?;
    dispatch_with_defaults(object, member, flags, &mut arguments, defaults)
}

fn dispatch_with_defaults(
    object: &IDispatch,
    member: i32,
    flags: DISPATCH_FLAGS,
    arguments: &mut Vec<Variant>,
    mut defaults: Vec<ArgumentDefault>,
) -> Result<Variant, HostError> {
    let required = defaults.last().map_or(0, |entry| entry.position + 1);
    let padding = required.saturating_sub(arguments.len());
    if padding != 0 {
        // The logical trailing arguments precede the supplied arguments on the COM wire.
        arguments.splice(..0, (0..padding).map(|_| {
            Variant::from_parts(VT_ERROR, VARIANT_0_0_0 { scode: DISP_E_PARAMNOTFOUND.0 })
        }));
    }
    for entry in &mut defaults {
        let index = arguments.len() - 1 - entry.position;
        arguments[index] = if let Some(kind) = entry.by_ref {
            // This temporary default is not attached to a VBA variable. Its
            // owner lives until Invoke returns, even if COM changes the value.
            Variant::from_parts(
                VARENUM(kind.0 | VT_BYREF.0),
                VARIANT_0_0_0 {
                    byref: reference_pointer(&mut entry.value, kind, entry.decimal.as_mut()),
                },
            )
        } else {
            std::mem::replace(&mut entry.value, Variant(VARIANT::default()))
        };
    }
    dispatch(object, member, flags, arguments)
}

fn reference_pointer(
    owner: &mut Variant,
    kind: VARENUM,
    decimal: Option<&mut DECIMAL>,
) -> *mut std::ffi::c_void {
    if let Some(decimal) = decimal {
        (decimal as *mut DECIMAL).cast()
    } else if kind == VT_VARIANT {
        (&raw mut owner.0).cast()
    } else {
        unsafe { (&raw mut (*owner.0.Anonymous.Anonymous).Anonymous).cast() }
    }
}

fn dispatch(
    object: &IDispatch,
    member: i32,
    flags: DISPATCH_FLAGS,
    arguments: &mut [Variant],
) -> Result<Variant, HostError> {
    let mut named = DISPID_PROPERTYPUT;
    let mut params = DISPPARAMS {
        rgvarg: if arguments.is_empty() {
            std::ptr::null_mut()
        } else {
            arguments.as_mut_ptr().cast()
        },
        cArgs: arguments.len() as u32,
        ..Default::default()
    };
    if flags == DISPATCH_PROPERTYPUT || flags == DISPATCH_PROPERTYPUTREF {
        params.rgdispidNamedArgs = &mut named;
        params.cNamedArgs = 1;
    }

    let mut result = Variant(VARIANT::default());
    let mut exception = EXCEPINFO::default();
    // Variant owns both the argument array's elements and the result. COM may
    // fill EXCEPINFO with three BSTRs, which are released below regardless of HRESULT.
    let status = unsafe {
        object.Invoke(
            member,
            &GUID::zeroed(),
            0,
            flags,
            &params,
            Some(&mut result.0),
            Some(&mut exception),
            None,
        )
    };
    if status.is_err()
        && let Some(fill) = exception.pfnDeferredFillIn
    {
        let _ = unsafe { fill(&mut exception) };
    }
    let description = exception.bstrDescription.to_string();
    unsafe {
        ManuallyDrop::drop(&mut exception.bstrSource);
        ManuallyDrop::drop(&mut exception.bstrDescription);
        ManuallyDrop::drop(&mut exception.bstrHelpFile);
    }
    status.map_err(|error| {
        let hresult = if exception.scode != 0 {
            exception.scode as u32
        } else {
            error.code().0 as u32
        };
        let number = match hresult {
            0x800A0000..=0x800AFFFF => i32::from(hresult as u16),
            // An exception raised by the server is distinct from a failed
            // IDispatch lookup. Preserve its signed Automation error code.
            _ if exception.scode < 0 => exception.scode,
            0x80020004 => 448, // DISP_E_PARAMNOTFOUND
            0x80020005 => 13,  // DISP_E_TYPEMISMATCH
            0x8002000a => 6,   // DISP_E_OVERFLOW
            0x8002000b => 9,   // DISP_E_BADINDEX
            0x8002000f => 449, // DISP_E_PARAMNOTOPTIONAL
            0x8002000E => 450, // DISP_E_BADPARAMCOUNT
            0x80020003 => 438, // DISP_E_MEMBERNOTFOUND
            _ if exception.wCode != 0 => i32::from(exception.wCode),
            _ => 440,
        };
        HostError::new(
            number,
            if description.is_empty() {
                error.to_string()
            } else {
                description
            },
        )
    })?;
    Ok(result)
}

/// Invoke with positional Automation arguments in VBA order. Each reference
/// position maps to a writable SAFEARRAY. The caller applies the returned
/// values only after the result and every replacement have been decoded.
#[cfg(test)]
fn invoke_with_array_references(
    object: &IDispatch,
    member: i32,
    flags: DISPATCH_FLAGS,
    arguments: &[Value],
    references: &[Option<usize>],
    arrays: &[&Value],
    output_only: &[bool],
) -> Result<(Value, Vec<Value>), HostError> {
    let slots = arrays
        .iter()
        .zip(output_only)
        .map(|(value, &out)| {
            let Value::Array(array) = value else {
                return Err(HostError::new(13, "Expected an array"));
            };
            Ok((VT_ARRAY.0 as i16 | array.element_type_code(), out))
        })
        .collect::<Result<Vec<_>, HostError>>()?;
    invoke_references(
        object, member, flags, arguments, references, arrays, &slots, None,
    )
}

#[allow(clippy::too_many_arguments)]
#[cfg(test)]
fn invoke_references(
    object: &IDispatch,
    member: i32,
    flags: DISPATCH_FLAGS,
    arguments: &[Value],
    references: &[Option<usize>],
    values: &[&Value],
    slots: &[(i16, bool)],
    objects: Option<&Objects>,
) -> Result<(Value, Vec<Value>), HostError> {
    let (value, outputs) = dispatch_references(
        object, member, flags, arguments, references, values, slots, objects, Vec::new(),
    )?;
    Ok((value.into_value_with_objects(objects)?, outputs))
}

#[allow(clippy::too_many_arguments)]
fn dispatch_references(
    object: &IDispatch,
    member: i32,
    flags: DISPATCH_FLAGS,
    arguments: &[Value],
    references: &[Option<usize>],
    values: &[&Value],
    slots: &[(i16, bool)],
    objects: Option<&Objects>,
    defaults: Vec<ArgumentDefault>,
) -> Result<(Variant, Vec<Value>), HostError> {
    if arguments.len() != references.len() || values.len() != slots.len() {
        return Err(HostError::new(450, "Invalid COM argument mapping"));
    }
    let mut decimals = values
        .iter()
        .zip(slots)
        .map(|(value, &(kind, out))| {
            if VARENUM(kind as u16) != VT_DECIMAL {
                return Ok(None);
            }
            if out {
                return Ok(Some(DECIMAL::default()));
            }
            let Value::Decimal(_) = value else {
                return Err(HostError::new(13, "COM ByRef input type mismatch"));
            };
            let variant = Variant::from_value_with_objects(value, objects)?;
            // A standalone DECIMAL reserves this field. VARIANT uses the same
            // bytes for its tag, so clear them before passing a DECIMAL*.
            let mut decimal = unsafe { variant.0.Anonymous.decVal };
            decimal.wReserved = 0;
            Ok(Some(decimal))
        })
        .collect::<Result<Vec<_>, HostError>>()?;
    let mut owners = values
        .iter()
        .zip(slots)
        .map(|(value, &(kind, out))| {
            let kind = VARENUM(kind as u16);
            if kind == VT_DECIMAL || out && kind == VT_VARIANT {
                return Ok(Variant(VARIANT::default()));
            }
            if out {
                return Ok(Variant::from_parts(kind, VARIANT_0_0_0::default()));
            }
            let owner = if kind.0 & VT_ARRAY.0 != 0 {
                let Value::Array(array) = value else {
                    return Err(HostError::new(13, "Expected a COM array"));
                };
                Variant::from_array(
                    array,
                    VARENUM(kind.0 & !VT_ARRAY.0),
                    0,
                    &mut ArrayBudget { objects, ..Default::default() },
                )?
            } else if let Some(native) = native_integer_reference(kind, value)? {
                native
            } else if kind == VT_UNKNOWN {
                let identity = match value {
                    Value::Nothing => None,
                    Value::Object(handle) => Some(
                        objects
                            .and_then(|objects| objects.get(*handle))
                            .ok_or_else(|| HostError::new(13, "Object does not belong to the COM project"))?
                            .cast::<IUnknown>()
                            .map_err(|error| HostError::new(13, error.to_string()))?,
                    ),
                    _ => return Err(HostError::new(13, "COM ByRef input type mismatch")),
                };
                Variant::from_parts(VT_UNKNOWN, VARIANT_0_0_0 {
                    punkVal: ManuallyDrop::new(identity),
                })
            } else {
                Variant::from_value_with_objects(value, objects)?
            };
            if kind != VT_VARIANT && unsafe { owner.0.Anonymous.Anonymous.vt } != kind {
                return Err(HostError::new(13, "COM ByRef input type mismatch"));
            }
            Ok(owner)
        })
        .collect::<Result<Vec<_>, HostError>>()?;
    // All backing values stay at stable addresses until Invoke returns.
    let fields: Vec<_> = owners
        .iter_mut()
        .zip(&mut decimals)
        .zip(slots)
        .map(|((owner, decimal), &(kind, _))| {
            let kind = VARENUM(kind as u16);
            (kind, reference_pointer(owner, kind, decimal.as_mut()))
        })
        .collect();
    let mut encoded = arguments
        .iter()
        .zip(references)
        .rev()
        .map(|(value, reference)| {
            let Some(index) = reference else {
                return Variant::from_value_with_objects(value, objects);
            };
            let &(kind, pointer) = fields
                .get(*index)
                .ok_or_else(|| HostError::new(450, "Invalid COM reference slot"))?;
            Ok(Variant::from_parts(
                VARENUM(kind.0 | VT_BYREF.0),
                VARIANT_0_0_0 { byref: pointer },
            ))
        })
        .collect::<Result<Vec<_>, _>>()?;
    let result = dispatch_with_defaults(object, member, flags, &mut encoded, defaults)?;
    drop(encoded);
    let updates = owners
        .into_iter()
        .zip(decimals)
        .map(|(value, decimal)| {
            if let Some(decimal) = decimal {
                decode_decimal(decimal)
            } else {
                value.into_value_with_objects(objects)
            }
        })
        .collect::<Result<_, _>>()?;
    Ok((result, updates))
}

fn native_integer_reference(kind: VARENUM, value: &Value) -> Result<Option<Variant>, HostError> {
    let overflow = |_| HostError::new(6, "COM ByRef integer overflow");
    let data = match (kind, value) {
        (VT_I1, Value::Integer(value)) => VARIANT_0_0_0 { cVal: i8::try_from(*value).map_err(overflow)? },
        (VT_UI2, Value::Long(value)) => VARIANT_0_0_0 { uiVal: u16::try_from(*value).map_err(overflow)? },
        (VT_INT, Value::Long(value)) => VARIANT_0_0_0 { intVal: *value },
        (VT_UI4, Value::LongLong(value)) => VARIANT_0_0_0 { ulVal: u32::try_from(*value).map_err(overflow)? },
        (VT_UINT, Value::LongLong(value)) => VARIANT_0_0_0 { uintVal: u32::try_from(*value).map_err(overflow)? },
        (VT_UI8, Value::Decimal(value)) => {
            let divisor = 10_i128.pow(value.scale());
            let mantissa = value.mantissa();
            if mantissa % divisor != 0 {
                return Err(HostError::new(13, "COM ByRef integer requires a whole number"));
            }
            VARIANT_0_0_0 { ullVal: u64::try_from(mantissa / divisor).map_err(overflow)? }
        }
        _ => return Ok(None),
    };
    Ok(Some(Variant::from_parts(kind, data)))
}

#[repr(transparent)]
pub(crate) struct Variant(VARIANT);

impl Variant {
    fn enumerator(&self) -> Result<IEnumVARIANT, HostError> {
        // The VARIANT retains ownership of its interface reference. QueryInterface
        // acquires a separate reference for the enumerator.
        let result = unsafe {
            let value = &self.0.Anonymous.Anonymous;
            match value.vt {
                VT_UNKNOWN => value
                    .Anonymous
                    .punkVal
                    .as_ref()
                    .map(|interface| interface.cast()),
                VT_DISPATCH => value
                    .Anonymous
                    .pdispVal
                    .as_ref()
                    .map(|interface| interface.cast()),
                _ => None,
            }
        };
        result
            .ok_or_else(|| HostError::new(438, "COM object did not return an enumerator"))?
            .map_err(|error| HostError::new(438, error.to_string()))
    }

    pub(crate) fn from_value(value: &Value) -> Result<Self, HostError> {
        Self::from_value_with_objects(value, None)
    }

    fn from_value_with_objects(
        value: &Value,
        objects: Option<&Objects>,
    ) -> Result<Self, HostError> {
        Self::encode(
            value,
            0,
            &mut ArrayBudget {
                objects,
                ..Default::default()
            },
        )
    }

    fn encode(value: &Value, depth: usize, budget: &mut ArrayBudget) -> Result<Self, HostError> {
        if let Value::Array(array) = value {
            return Self::from_array(array, VARENUM(array.element_type_code() as u16), depth, budget);
        }
        if let Value::Decimal(decimal) = value {
            let mantissa = decimal.mantissa();
            let magnitude = mantissa.unsigned_abs();
            return Ok(Self(VARIANT {
                Anonymous: VARIANT_0 {
                    decVal: DECIMAL {
                        wReserved: VT_DECIMAL.0,
                        Anonymous1: DECIMAL_0 {
                            Anonymous: DECIMAL_0_0 {
                                scale: decimal.scale() as u8,
                                sign: if mantissa < 0 { 0x80 } else { 0 },
                            },
                        },
                        Hi32: (magnitude >> 64) as u32,
                        Anonymous2: DECIMAL_1 {
                            Lo64: magnitude as u64,
                        },
                    },
                },
            }));
        }
        let (vt, value): (VARENUM, VARIANT_0_0_0) = match value {
            Value::Empty => (VT_EMPTY, VARIANT_0_0_0::default()),
            Value::Null => (VT_NULL, VARIANT_0_0_0::default()),
            Value::Object(handle) => {
                let dispatch = budget
                    .objects
                    .and_then(|objects| objects.get(*handle))
                    .ok_or_else(|| {
                        HostError::new(13, "Object does not belong to the COM project")
                    })?;
                (
                    VT_DISPATCH,
                    VARIANT_0_0_0 {
                        pdispVal: ManuallyDrop::new(Some(dispatch.clone())),
                    },
                )
            }
            Value::Nothing => (
                VT_DISPATCH,
                VARIANT_0_0_0 {
                    pdispVal: ManuallyDrop::new(None),
                },
            ),
            Value::Missing => (
                VT_ERROR,
                VARIANT_0_0_0 {
                    scode: DISP_E_PARAMNOTFOUND.0,
                },
            ),
            Value::Error(number) => (
                VT_ERROR,
                VARIANT_0_0_0 {
                    scode: (0x800a0000 | u32::from(*number)) as i32,
                },
            ),

            Value::Currency(value) => (
                VT_CY,
                VARIANT_0_0_0 {
                    cyVal: CY { int64: *value },
                },
            ),
            Value::Date(value) => (VT_DATE, VARIANT_0_0_0 { date: *value }),
            Value::Byte(value) => (VT_UI1, VARIANT_0_0_0 { bVal: *value }),
            Value::Integer(value) => (VT_I2, VARIANT_0_0_0 { iVal: *value }),
            Value::Long(value) => (VT_I4, VARIANT_0_0_0 { lVal: *value }),
            Value::LongLong(value) => (VT_I8, VARIANT_0_0_0 { llVal: *value }),
            Value::Single(value) => (VT_R4, VARIANT_0_0_0 { fltVal: *value }),
            Value::Double(value) => (VT_R8, VARIANT_0_0_0 { dblVal: *value }),
            Value::Boolean(value) => (
                VT_BOOL,
                VARIANT_0_0_0 {
                    boolVal: VARIANT_BOOL(-i16::from(*value)),
                },
            ),
            Value::Utf16(units) => (
                VT_BSTR,
                VARIANT_0_0_0 {
                    bstrVal: ManuallyDrop::new(BSTR::from_wide(units)),
                },
            ),
            Value::ByteString(bytes) => {
                if bytes.len() > MAX_ARRAY_TEXT_BYTES {
                    return Err(HostError::new(14, "COM string exceeds the execution limit"));
                }
                // The API copies this byte slice into a caller-owned BSTR.
                let string = unsafe { SysAllocStringByteLen(Some(bytes)) };
                if unsafe { SysStringByteLen(&string) } as usize != bytes.len() {
                    return Err(HostError::new(7, "Could not allocate COM string"));
                }
                (
                    VT_BSTR,
                    VARIANT_0_0_0 {
                        bstrVal: ManuallyDrop::new(string),
                    },
                )
            }
            Value::Text(value) => (
                VT_BSTR,
                VARIANT_0_0_0 {
                    bstrVal: ManuallyDrop::new(BSTR::from(value.as_str())),
                },
            ),
            _ => {
                return Err(HostError::new(
                    13,
                    "Unsupported VBA value for COM Automation",
                ));
            }
        };
        Ok(Self::from_parts(vt, value))
    }

    fn from_parts(vt: VARENUM, value: VARIANT_0_0_0) -> Self {
        Self(VARIANT {
            Anonymous: VARIANT_0 {
                Anonymous: ManuallyDrop::new(VARIANT_0_0 {
                    vt,
                    Anonymous: value,
                    ..Default::default()
                }),
            },
        })
    }

    fn from_array(
        array: &VbaArray,
        kind: VARENUM,
        depth: usize,
        budget: &mut ArrayBudget,
    ) -> Result<Self, HostError> {
        // ByRef arrays keep the declared wire width even when VBA stores
        // their elements in a wider type. Check the subtype for empty arrays too.
        let (_, expected) = incoming_array_element(kind)
            .ok_or_else(|| HostError::new(13, "Unsupported COM array element type"))?;
        if array.element_type_code() != expected.0 as i16 {
            return Err(HostError::new(13, "COM array element type mismatch"));
        }
        budget.enter(array.bounds(), depth)?;
        let bounds: Vec<_> = array
            .bounds()
            .iter()
            .map(|&(lo, hi)| SAFEARRAYBOUND {
                cElements: (i64::from(hi) - i64::from(lo) + 1) as u32,
                lLbound: lo,
            })
            .collect();
        // The OLE APIs take logical dimensions. The descriptor's internal
        // bound order is separate from the API indexes.
        let pointer = unsafe {
            if bounds.len() == 1 && bounds[0].cElements == 0 {
                SafeArrayCreateVector(kind, bounds[0].lLbound, 0)
            } else {
                SafeArrayCreate(kind, bounds.len() as u32, bounds.as_ptr())
            }
        };
        if pointer.is_null() {
            return Err(HostError::new(7, "Could not allocate COM array"));
        }
        let result = Self::from_parts(
            VARENUM(VT_ARRAY.0 | kind.0),
            VARIANT_0_0_0 { parray: pointer },
        );
        for indexes in array.indices() {
            let value = array
                .value_at(&indexes)
                .expect("indexes are within the array bounds");
            budget.check_element(&value)?;
            if kind == VT_BSTR && matches!(&value, Value::Text(text) if text.is_empty()) {
                // SafeArrayCreate initializes BSTR elements to the null BSTR.
                continue;
            }
            let value = match native_integer_reference(kind, &value)? {
                Some(native) => native,
                None => Self::encode(&value, depth + 1, budget)?,
            };
            let mut decimal;
            let identity;
            // OLE copies the element from the initialized variant before it is dropped.
            let data = unsafe {
                if kind == VT_VARIANT {
                    (&raw const value.0).cast()
                } else {
                    let payload = &value.0.Anonymous.Anonymous;
                    if kind == VT_UNKNOWN && payload.vt == VT_DISPATCH {
                        let Some(dispatch) = payload.Anonymous.pdispVal.as_ref() else {
                            continue;
                        };
                        identity = dispatch.cast::<IUnknown>()
                            .map_err(|error| HostError::new(13, error.to_string()))?;
                        identity.as_raw().cast_const()
                    } else if payload.vt != kind {
                        return Err(HostError::new(
                            13,
                            "COM array element does not match its type",
                        ));
                    } else if kind == VT_DECIMAL {
                        decimal = value.0.Anonymous.decVal;
                        decimal.wReserved = 0;
                        (&raw const decimal).cast()
                    } else if kind == VT_BSTR {
                        bstr_bytes_pointer(&payload.Anonymous.bstrVal).cast()
                    } else if kind == VT_DISPATCH {
                        // SafeArrayPutElement takes the interface pointer itself and adds a reference.
                        let Some(dispatch) = payload.Anonymous.pdispVal.as_ref() else {
                            // SafeArrayCreate initialized this element to Nothing.
                            continue;
                        };
                        dispatch.as_raw().cast_const()
                    } else {
                        (&raw const payload.Anonymous).cast()
                    }
                }
            };
            unsafe { SafeArrayPutElement(pointer, indexes.as_ptr(), data) }.map_err(|error| {
                HostError::new(13, format!("COM array write at {indexes:?}: {error}"))
            })?;
        }
        Ok(result)
    }

    unsafe fn read_array(
        pointer: *const SAFEARRAY,
        kind: VARENUM,
        depth: usize,
        budget: &mut ArrayBudget,
    ) -> Result<Value, HostError> {
        if pointer.is_null() {
            return Err(HostError::new(13, "COM returned a null array pointer"));
        }
        // The outer VARIANT remains live until all elements have been copied.
        let (rank, element_type, element_size) = unsafe {
            (
                SafeArrayGetDim(pointer),
                SafeArrayGetVartype(pointer),
                SafeArrayGetElemsize(pointer),
            )
        };
        let (expected_size, vba_kind) = incoming_array_element(kind)
            .ok_or_else(|| HostError::new(13, "Unsupported COM array element type"))?;
        let compatible_type = match element_type {
            Ok(actual) if actual != VT_EMPTY => actual == kind,
            Ok(_) => plain_array_element(kind, unsafe { (*pointer).fFeatures.0 }),
            Err(error) => error.code() == E_INVALIDARG
                && plain_array_element(kind, unsafe { (*pointer).fFeatures.0 }),
        };
        if !compatible_type
            || element_size as usize != expected_size
            || !(1..=MAX_ARRAY_DIMENSIONS as u32).contains(&rank)
        {
            return Err(HostError::new(
                13,
                "Unsupported COM array element type or rank",
            ));
        }
        let bounds = (1..=rank)
            .map(|dimension| unsafe {
                Ok((
                    SafeArrayGetLBound(pointer, dimension)?,
                    SafeArrayGetUBound(pointer, dimension)?,
                ))
            })
            .collect::<windows::core::Result<Vec<_>>>()
            .map_err(|error| HostError::new(13, error.to_string()))?;
        let count = budget.enter(&bounds, depth)?;
        if count > 0 && unsafe { (*pointer).pvData.is_null() } {
            return Err(HostError::new(13, "COM returned an array without element storage"));
        }
        let mut values = Vec::with_capacity(count);
        for indexes in array_indices(&bounds) {
            let read_element = |data| {
                unsafe { SafeArrayGetElement(pointer, indexes.as_ptr(), data) }.map_err(|error| {
                    HostError::new(13, format!("COM array read at {indexes:?}: {error}"))
                })
            };
            if kind == VT_DECIMAL {
                // SAFEARRAY returns a plain DECIMAL, whose first word is reserved.
                let mut decimal = DECIMAL::default();
                read_element((&raw mut decimal).cast())?;
                values.push(decode_decimal(decimal)?);
                continue;
            }
            let mut element = if kind == VT_VARIANT {
                Self(VARIANT::default())
            } else {
                Self::from_parts(kind, VARIANT_0_0_0::default())
            };
            // The result owns the copied element. Its discriminant controls VariantClear.
            let data = if kind == VT_VARIANT {
                (&raw mut element.0).cast()
            } else {
                let payload = unsafe { &mut *element.0.Anonymous.Anonymous };
                (&raw mut payload.Anonymous).cast()
            };
            read_element(data)?;
            let value = element.decode(depth + 1, budget)?;
            budget.check_element(&value)?;
            values.push(value);
        }
        let array = VbaArray::from_typed_automation_values(vba_kind.0 as i16, bounds, values)
            .ok_or_else(|| HostError::new(13, "Invalid COM array shape"))?;
        Ok(Value::Array(Box::new(array)))
    }

    pub(crate) fn into_raw(mut self) -> VARIANT {
        std::mem::take(&mut self.0)
    }

    pub(crate) fn into_value(self) -> Result<Value, HostError> {
        self.into_value_with_objects(None)
    }

    fn into_value_with_objects(self, objects: Option<&Objects>) -> Result<Value, HostError> {
        self.decode(
            0,
            &mut ArrayBudget {
                objects,
                ..Default::default()
            },
        )
    }

    fn decode(self, depth: usize, budget: &mut ArrayBudget) -> Result<Value, HostError> {
        // The owned VARIANT keeps its resources alive while borrowed data is copied.
        unsafe { Self::decode_raw(&self.0, depth, budget) }
    }

    unsafe fn decode_raw(
        raw: &VARIANT,
        depth: usize,
        budget: &mut ArrayBudget,
    ) -> Result<Value, HostError> {
        // The discriminant determines which field of the Automation union is valid.
        unsafe {
            let value = &raw.Anonymous.Anonymous;
            Ok(match value.vt {
                VT_EMPTY => Value::Empty,
                VT_NULL => Value::Null,
                VT_DISPATCH => {
                    known_automation_identity(value.Anonymous.pdispVal.as_ref(), budget.objects)?
                }
                VT_UNKNOWN => {
                    known_automation_identity(value.Anonymous.punkVal.as_ref(), budget.objects)?
                }

                kind if kind.0 == VT_BYREF.0 | VT_VARIANT.0 => {
                    if depth >= MAX_ARRAY_DEPTH {
                        return Err(HostError::new(
                            28,
                            "COM Variant reference nesting exceeds the execution limit",
                        ));
                    }
                    let reference = value.Anonymous.pvarVal.as_ref().ok_or_else(|| {
                        HostError::new(13, "COM returned a null Variant reference")
                    })?;
                    return Self::decode_raw(reference, depth + 1, budget);
                }
                VT_ERROR => match value.Anonymous.scode as u32 {
                    code if code == DISP_E_PARAMNOTFOUND.0 as u32 => Value::Missing,
                    code @ (0..=0xffff | 0x800a0000..=0x800affff) => Value::Error(code as u16),
                    _ => return Err(HostError::new(13, "Unsupported COM Automation error value")),
                },

                kind if kind.0 & VT_ARRAY.0 != 0 => {
                    let pointer = if kind.0 & VT_BYREF.0 == 0 {
                        value.Anonymous.parray
                    } else {
                        let reference = value.Anonymous.pparray.as_ref().ok_or_else(|| {
                            HostError::new(13, "COM returned a null array reference")
                        })?;
                        *reference
                    };
                    return Self::read_array(
                        pointer,
                        VARENUM(kind.0 & !(VT_ARRAY.0 | VT_BYREF.0)),
                        depth,
                        budget,
                    );
                }
                kind if kind.0 == VT_BYREF.0 | VT_BSTR.0 => {
                    let string = value.Anonymous.pbstrVal.as_ref().ok_or_else(|| {
                        HostError::new(13, "COM returned a null String reference")
                    })?;
                    decode_bstr(string)?
                }
                kind if kind.0 & VT_BYREF.0 != 0 => {
                    let base = VARENUM(kind.0 & !VT_BYREF.0);
                    if !matches!(
                        base,
                        VT_BOOL
                            | VT_CY
                            | VT_DATE
                            | VT_DECIMAL
                            | VT_ERROR
                            | VT_DISPATCH
                            | VT_UNKNOWN
                            | VT_I1
                            | VT_I2
                            | VT_I4
                            | VT_I8
                            | VT_INT
                            | VT_R4
                            | VT_R8
                            | VT_UI1
                            | VT_UI2
                            | VT_UI4
                            | VT_UI8
                            | VT_UINT
                    ) {
                        return Err(HostError::new(
                            13,
                            "Unsupported COM Automation reference type",
                        ));
                    }
                    if value.Anonymous.byref.is_null() {
                        return Err(HostError::new(13, "COM returned a null scalar reference"));
                    }
                    // Only fixed-size scalars and interface references reach OleAut32
                    // here. Arrays and Variant aliases use the bounded decoders above.
                    let mut scalar = Self(VARIANT::default());
                    VariantCopyInd(&mut scalar.0, raw)
                        .map_err(|error| HostError::new(13, error.to_string()))?;
                    return Self::decode_raw(&scalar.0, depth, budget);
                }
                VT_CY => Value::Currency(value.Anonymous.cyVal.int64),
                VT_DATE => Value::Date(value.Anonymous.date),
                VT_DECIMAL => decode_decimal(raw.Anonymous.decVal)?,
                VT_UI1 => Value::Byte(value.Anonymous.bVal),
                VT_I1 => Value::Integer(i16::from(value.Anonymous.cVal)),
                VT_I2 => Value::Integer(value.Anonymous.iVal),
                VT_UI2 => Value::Long(i32::from(value.Anonymous.uiVal)),
                VT_I4 => Value::Long(value.Anonymous.lVal),
                VT_INT => Value::Long(value.Anonymous.intVal),
                VT_UI4 => Value::LongLong(i64::from(value.Anonymous.ulVal)),
                VT_UINT => Value::LongLong(i64::from(value.Anonymous.uintVal)),
                VT_I8 => Value::LongLong(value.Anonymous.llVal),
                VT_UI8 => Value::from_decimal_parts(i128::from(value.Anonymous.ullVal), 0)
                    .expect("an unsigned 64-bit integer fits in an Automation Decimal"),
                VT_R4 => Value::Single(value.Anonymous.fltVal),
                VT_R8 => Value::Double(value.Anonymous.dblVal),
                VT_BOOL => Value::Boolean(value.Anonymous.boolVal.0 != 0),
                VT_BSTR => decode_bstr(&value.Anonymous.bstrVal)?,
                _ => return Err(HostError::new(13, "Unsupported COM Automation result type")),
            })
        }
    }
}

fn known_automation_identity(
    interface: Option<&impl windows::core::Interface>,
    objects: Option<&Objects>,
) -> Result<Value, HostError> {
    let Some(interface) = interface else {
        return Ok(Value::Nothing);
    };
    let objects = objects
        .ok_or_else(|| HostError::new(13, "COM object values require a workbook project"))?;
    let identity = interface
        .cast::<IUnknown>()
        .map_err(|error| HostError::new(13, error.to_string()))?;
    objects
        .known_identity(&identity)
        .map(Value::Object)
        .ok_or_else(|| HostError::new(13, "Unknown Automation object identity"))
}

#[cfg(test)]
mod tests {
    use super::*;

    use windows::{
        Win32::{
            Foundation::{DISP_E_BADINDEX, DISP_E_TYPEMISMATCH, E_INVALIDARG},
            System::Com::{IDispatch_Impl, ITypeInfo},
        },
        core::implement,
    };

    #[test]
    fn vba_automation_metadata_rejects_unowned_and_recursive_user_types() {
        let mut descriptor = TYPEDESC::default();
        descriptor.vt = VT_UI4;
        assert_eq!(automation_value_kind(None, &descriptor, 0).unwrap(), VT_UI4);
        descriptor.vt = VT_USERDEFINED;
        assert_eq!(automation_value_kind(None, &descriptor, 0).unwrap_err().number, 440);
        assert_eq!(automation_value_kind(None, &descriptor, 8).unwrap_err().number, 28);
    }

    #[test]
    fn vba_automation_array_alias_target_is_resolved_before_releasing_its_owner() {
        use windows::Win32::System::Com::TYPEDESC_0;
        let mut element = TYPEDESC { vt: VT_CY, ..Default::default() };
        let mut array = TYPEDESC {
            vt: VT_SAFEARRAY,
            Anonymous: TYPEDESC_0 { lptdesc: &mut element },
        };
        assert_eq!(automation_value_kind(None, &array, 1).unwrap().0, VT_ARRAY.0 | VT_CY.0);
        let nested = TYPEDESC {
            vt: VT_SAFEARRAY,
            Anonymous: TYPEDESC_0 { lptdesc: &mut array },
        };
        assert_eq!(automation_value_kind(None, &nested, 0).unwrap_err().number, 13);
        let forged = TYPEDESC { vt: VARENUM(VT_ARRAY.0 | VT_CY.0), ..Default::default() };
        assert_eq!(automation_value_kind(None, &forged, 0).unwrap_err().number, 13);
        let empty = TYPEDESC { vt: VT_SAFEARRAY, ..Default::default() };
        assert_eq!(automation_value_kind(None, &empty, 0).unwrap_err().number, 440);
    }

    #[test]
    fn array_parameter_metadata_preserves_out_arguments_with_optional_tail() {
        use windows::Win32::System::{
            Com::{ELEMDESC, ELEMDESC_0, TYPEDESC_0},
            Ole::{PARAMDESC, PARAMFLAG_FOPT},
        };

        let mut integer = TYPEDESC {
            vt: VT_I4,
            ..Default::default()
        };
        let mut array = TYPEDESC {
            vt: VT_SAFEARRAY,
            Anonymous: TYPEDESC_0 {
                lptdesc: &mut integer,
            },
        };
        let mut parameters = [
            ELEMDESC {
                tdesc: TYPEDESC {
                    vt: VT_PTR,
                    Anonymous: TYPEDESC_0 {
                        lptdesc: &mut array,
                    },
                },
                Anonymous: ELEMDESC_0 {
                    paramdesc: PARAMDESC {
                        wParamFlags: PARAMFLAG_FOUT,
                        ..Default::default()
                    },
                },
            },
            ELEMDESC {
                tdesc: TYPEDESC {
                    vt: VT_BOOL,
                    ..Default::default()
                },
                Anonymous: ELEMDESC_0 {
                    paramdesc: PARAMDESC {
                        wParamFlags: PARAMFLAG_FIN | PARAMFLAG_FOPT,
                        ..Default::default()
                    },
                },
            },
        ];
        let mut function = FUNCDESC {
            cParams: 2,
            cParamsOpt: 1,
            lprgelemdescParam: parameters.as_mut_ptr(),
            ..Default::default()
        };
        for count in [1, 2] {
            assert_eq!(
                unsafe { supplied_writable_parameters(None, &function, count) }.unwrap(),
                Some(vec![(0, (VT_ARRAY.0 | VT_I4.0) as i16, true)])
            );
        }
        function.cParamsOpt = 0;
        assert_eq!(
            unsafe { supplied_writable_parameters(None, &function, 1) }.unwrap(),
            Some(vec![(0, (VT_ARRAY.0 | VT_I4.0) as i16, true)])
        );
        assert!(unsafe { supplied_writable_parameters(None, &function, 0) }.unwrap().is_none());
        function.cParamsOpt = 1;
        let mut unsigned = TYPEDESC { vt: VT_UI4, ..Default::default() };
        let mut unsigned_array = TYPEDESC {
            vt: VT_SAFEARRAY, Anonymous: TYPEDESC_0 { lptdesc: &mut unsigned },
        };
        parameters[0].tdesc.Anonymous = TYPEDESC_0 { lptdesc: &mut unsigned_array };
        function.lprgelemdescParam = parameters.as_mut_ptr();
        assert_eq!(
            unsafe { supplied_writable_parameters(None, &function, 1) }.unwrap(),
            Some(vec![(0, (VT_ARRAY.0 | VT_UI4.0) as i16, true)])
        );
        parameters[0].Anonymous = ELEMDESC_0 { paramdesc: PARAMDESC {
            wParamFlags: PARAMFLAG_FIN | PARAMFLAG_FOUT,
            ..Default::default()
        }};
        function.lprgelemdescParam = parameters.as_mut_ptr();
        assert_eq!(
            unsafe { supplied_writable_parameters(None, &function, 1) }.unwrap(),
            Some(vec![(0, (VT_ARRAY.0 | VT_UI4.0) as i16, false)])
        );
        for count in [0, 3] {
            assert_eq!(
                unsafe { supplied_writable_parameters(None, &function, count) }.unwrap(),
                None
            );
        }
        function.lprgelemdescParam = std::ptr::null_mut();
        assert!(unsafe { supplied_writable_parameters(None, &function, 1) }.is_err());
    }

    #[test]
    fn vba_com_metadata_omits_retval_and_lcid_from_the_callers_slots() {
        use windows::Win32::System::{
            Com::{ELEMDESC, ELEMDESC_0, TYPEDESC_0},
            Ole::PARAMDESC,
        };
        let mut scalar = TYPEDESC {
            vt: VT_I4,
            ..Default::default()
        };
        let mut params = [
            PARAMFLAG_FLCID,
            PARAMFLAG_FOUT,
            PARAMFLAG_FIN | PARAMFLAG_FOUT,
            PARAMFLAG_FOUT | PARAMFLAG_FRETVAL,
        ]
        .map(|flags| ELEMDESC {
            tdesc: TYPEDESC {
                vt: VT_PTR,
                Anonymous: TYPEDESC_0 {
                    lptdesc: &mut scalar,
                },
            },
            Anonymous: ELEMDESC_0 {
                paramdesc: PARAMDESC {
                    wParamFlags: flags,
                    ..Default::default()
                },
            },
        });
        let f = FUNCDESC {
            cParams: 4,
            lprgelemdescParam: params.as_mut_ptr(),
            ..Default::default()
        };
        let full_names = ["locale", "output", "inOut", "result"].map(BSTR::from);
        let caller_names = ["output", "inOut"].map(BSTR::from);
        for names in [full_names.as_slice(), caller_names.as_slice()] {
            assert_eq!(
                unsafe { visible_parameter_names(None, &f, names) }.unwrap(),
                ["output", "inOut"]
            );
        }
        assert!(unsafe { visible_parameter_names(None, &f, &full_names[..3]) }.is_err());
        assert_eq!(
            unsafe { supplied_writable_parameters(None, &f, 2) }.unwrap(),
            Some(vec![(0, 3, true), (1, 3, false)])
        );
        assert!(
            unsafe { supplied_writable_parameters(None, &f, 4) }
                .unwrap()
                .is_none()
        );
    }

    #[test]
    fn variadic_descriptors_keep_only_fixed_names_and_writable_slots() {
        use windows::Win32::System::{
            Com::{ELEMDESC_0, TYPEDESC_0},
            Ole::PARAMDESC,
        };

        let mut variant = TYPEDESC { vt: VT_VARIANT, ..Default::default() };
        let mut pack = TYPEDESC {
            vt: VT_SAFEARRAY,
            Anonymous: TYPEDESC_0 { lptdesc: &mut variant },
        };
        let mut long = TYPEDESC { vt: VT_I4, ..Default::default() };
        let descriptor = |tdesc, flags| ELEMDESC {
            tdesc,
            Anonymous: ELEMDESC_0 {
                paramdesc: PARAMDESC { wParamFlags: flags, ..Default::default() },
            },
        };
        let mut parameters = [
            descriptor(TYPEDESC { vt: VT_I4, ..Default::default() }, PARAMFLAG_FIN),
            descriptor(
                TYPEDESC { vt: VT_PTR, Anonymous: TYPEDESC_0 { lptdesc: &mut long } },
                PARAMFLAG_FOUT,
            ),
            descriptor(pack, PARAMFLAG_FIN),
            descriptor(TYPEDESC { vt: VT_I4, ..Default::default() }, PARAMFLAG_FRETVAL),
        ];
        let describe = |parameters: &mut [ELEMDESC]| FUNCDESC {
            cParams: parameters.len() as i16,
            cParamsOpt: -1,
            lprgelemdescParam: parameters.as_mut_ptr(),
            ..Default::default()
        };
        let function = describe(&mut parameters);
        let names = ["id", "out", "packingArray", "returnValue"].map(BSTR::from);
        assert_eq!(unsafe { visible_parameter_names(None, &function, &names) }.unwrap(), ["id", "out"]);
        assert_eq!(unsafe { variadic_prefix(None, &function) }.unwrap(), Some(2));
        assert!(unsafe { supplied_writable_parameters(None, &function, 1) }.unwrap().is_none());
        for count in [2, 3, 6] {
            assert_eq!(
                unsafe { supplied_writable_parameters(None, &function, count) }.unwrap(),
                Some(vec![(1, VT_I4.0 as i16, true)]),
            );
        }
        parameters[2].tdesc = TYPEDESC {
            vt: VT_PTR,
            Anonymous: TYPEDESC_0 { lptdesc: &mut pack },
        };
        assert_eq!(unsafe { variadic_prefix(None, &describe(&mut parameters)) }.unwrap(), Some(2));
        parameters[2].tdesc.vt = VT_USERDEFINED;
        assert_eq!(unsafe { variadic_prefix(None, &describe(&mut parameters)) }.unwrap_err().number, 440);
        parameters[2].tdesc.vt = VARENUM(VT_ARRAY.0 | VT_VARIANT.0);
        assert_eq!(unsafe { variadic_prefix(None, &describe(&mut parameters)) }.unwrap_err().number, 13);
        parameters[2].tdesc.vt = VT_I4;
        assert!(unsafe { variadic_prefix(None, &describe(&mut parameters)) }.is_err());
    }

    fn variadic_fixture_values() -> [Value; 3] {
        [Value::Long(-19), Value::Text("可変".into()), Value::Missing]
    }

    fn inspect_variadic_fixture(
        member: i32,
        params: &DISPPARAMS,
    ) -> windows::core::Result<()> {
        if params.cArgs != 3 || params.cNamedArgs != 0 || params.rgvarg.is_null() {
            return Err(E_INVALIDARG.into());
        }
        let wire = unsafe { std::slice::from_raw_parts(params.rgvarg, 3) };
        let [packed, second, first] = wire else { unreachable!() };
        let count = match member {
            13 => 0,
            14 => 1,
            15 | 16 => 3,
            _ => unreachable!(),
        };
        let stored_array = unsafe { &*packed.Anonymous.Anonymous };
        if stored_array.vt != VARENUM(VT_ARRAY.0 | VT_VARIANT.0) {
            return Err(DISP_E_TYPEMISMATCH.into());
        }
        let decode = |value| unsafe {
            Variant::decode_raw(value, 0, &mut ArrayBudget::default())
        }.map_err(|_| windows::core::Error::from(E_INVALIDARG));
        let Value::Array(array) = decode(packed)? else { return Err(DISP_E_TYPEMISMATCH.into()) };
        if array.bounds() != [(0, count as i32 - 1)] || decode(first)? != Value::Long(31) {
            return Err(E_INVALIDARG.into());
        }
        for (index, expected) in variadic_fixture_values().into_iter().take(count).enumerate() {
            if array.value_at(&[index as i32]) != Some(expected) {
                return Err(E_INVALIDARG.into());
            }
        }
        if member == 16 {
            let second = unsafe { &*second.Anonymous.Anonymous };
            if second.vt != VARENUM(VT_I4.0 | VT_BYREF.0) {
                return Err(DISP_E_TYPEMISMATCH.into());
            }
            let output = unsafe { second.Anonymous.byref.cast::<i32>().as_mut() }
                .ok_or(E_INVALIDARG)?;
            *output = 23;
        } else if decode(second)? != Value::Text("固定".into()) {
            return Err(E_INVALIDARG.into());
        }
        Ok(())
    }

    fn inspect_default_fixture(member: i32, params: &DISPPARAMS) -> windows::core::Result<()> {
        if params.cArgs != 4 || params.cNamedArgs != 0 || params.rgvarg.is_null() {
            return Err(E_INVALIDARG.into());
        }
        let wire = unsafe { std::slice::from_raw_parts(params.rgvarg, 4) };
        let [output, optional, text, fixed] = wire else { unreachable!() };
        let decode = |value| {
            unsafe { Variant::decode_raw(value, 0, &mut ArrayBudget::default()) }
                .map_err(|_| windows::core::Error::from(E_INVALIDARG))
        };
        let (expected_text, expected_optional) = if member == 17 {
            ("既定\0値", Value::Missing)
        } else {
            ("provided", Value::Error(2042))
        };
        if decode(fixed)? != Value::Long(31)
            || decode(text)? != Value::Text(expected_text.into())
            || decode(optional)? != expected_optional
        {
            return Err(E_INVALIDARG.into());
        }
        let output = unsafe { &*output.Anonymous.Anonymous };
        if output.vt != VARENUM(VT_I4.0 | VT_BYREF.0) {
            return Err(DISP_E_TYPEMISMATCH.into());
        }
        let output = unsafe { output.Anonymous.byref.cast::<i32>().as_mut() }.ok_or(E_INVALIDARG)?;
        if *output != 23 {
            return Err(E_INVALIDARG.into());
        }
        *output = 45;
        Ok(())
    }

    #[test]
    fn com_defaults_fill_omissions_and_keep_explicit_errors_and_descriptor_values() {
        use windows::Win32::System::{
            Com::{ELEMDESC_0, TYPEDESC_0},
            Ole::{PARAMDESC, PARAMFLAGS, PARAMFLAG_FOPT},
        };

        let make_default = |value| PARAMDESCEX {
            cBytes: std::mem::size_of::<PARAMDESCEX>() as u32,
            varDefaultValue: Variant::from_value(&value).unwrap().into_raw(),
        };
        let mut text = make_default(Value::Text("既定\0値".into()));
        let mut number = make_default(Value::Long(23));
        let mut long = TYPEDESC { vt: VT_I4, ..Default::default() };
        let element = |tdesc, flags: u16, default| ELEMDESC {
            tdesc,
            Anonymous: ELEMDESC_0 {
                paramdesc: PARAMDESC { pparamdescex: default, wParamFlags: PARAMFLAGS(flags) },
            },
        };
        let ty = |vt| TYPEDESC { vt, ..Default::default() };
        let default_input = PARAMFLAG_FIN.0 | PARAMFLAG_FHASDEFAULT.0 | PARAMFLAG_FOPT.0;
        let mut parameters = [
            element(ty(VT_I4), PARAMFLAG_FIN.0, std::ptr::null_mut()),
            element(ty(VT_BSTR), default_input, &mut text),
            element(ty(VT_VARIANT), PARAMFLAG_FOPT.0, std::ptr::null_mut()),
            element(
                TYPEDESC { vt: VT_PTR, Anonymous: TYPEDESC_0 { lptdesc: &mut long } },
                default_input | PARAMFLAG_FOUT.0,
                &mut number,
            ),
            element(ty(VT_I4), PARAMFLAG_FRETVAL.0, std::ptr::null_mut()),
        ];
        let function = FUNCDESC {
            cParams: parameters.len() as i16,
            cParamsOpt: 3,
            lprgelemdescParam: parameters.as_mut_ptr(),
            ..Default::default()
        };
        let dispatch: IDispatch = ArrayEditor.into();
        let omitted = [Value::Long(31)];
        let defaults = unsafe { optional_defaults(None, &function, &omitted) }.unwrap().unwrap();
        assert_eq!(defaults.iter().map(|entry| entry.position).collect::<Vec<_>>(), [1, 3]);
        invoke_id_with_defaults(&dispatch, 17, DISPATCH_METHOD, omitted.iter().rev(), None, defaults)
            .unwrap();

        let provided = [Value::Long(31), Value::Text("provided".into()), Value::Error(2042)];
        let defaults = unsafe { optional_defaults(None, &function, &provided) }.unwrap().unwrap();
        assert_eq!(defaults.iter().map(|entry| entry.position).collect::<Vec<_>>(), [3]);
        let (_, updated) = dispatch_references(
            &dispatch, 18, DISPATCH_METHOD, &provided, &[None; 3], &[], &[], None, defaults,
        ).unwrap();
        assert!(updated.is_empty());
        let raw = unsafe { &*number.varDefaultValue.Anonymous.Anonymous };
        assert_eq!(unsafe { raw.Anonymous.lVal }, 23);
        let literal = unsafe {
            Variant::decode_raw(&text.varDefaultValue, 0, &mut ArrayBudget::default())
        }.unwrap();
        assert_eq!(literal, Value::Text("既定\0値".into()));
    }

    #[test]
    fn vba_dispatch_distinguishes_server_exceptions_from_lookup_errors() {
        let object: IDispatch = ArrayEditor.into();
        for (member, number) in [
            (19, -2147352573),
            (20, 380),
            (21, 438),
            (22, 457),
        ] {
            let error = dispatch(&object, member, DISPATCH_METHOD, &mut []).err().unwrap();
            assert_eq!(error.number, number, "member {member}");
            if member != 21 {
                assert_eq!(error.message, "Fixture exception");
            }
        }
    }

    #[implement(IDispatch)]
    struct ArrayEditor;

    impl IDispatch_Impl for ArrayEditor_Impl {
        fn GetTypeInfoCount(&self) -> windows::core::Result<u32> {
            Ok(0)
        }

        fn GetTypeInfo(&self, _: u32, _: u32) -> windows::core::Result<ITypeInfo> {
            Err(DISP_E_BADINDEX.into())
        }

        fn GetIDsOfNames(
            &self,
            _: *const GUID,
            _: *const PCWSTR,
            _: u32,
            _: u32,
            _: *mut i32,
        ) -> windows::core::Result<()> {
            Err(E_INVALIDARG.into())
        }

        fn Invoke(
            &self,
            member: i32,
            _: *const GUID,
            _: u32,
            _: DISPATCH_FLAGS,
            parameters: *const DISPPARAMS,
            _: *mut VARIANT,
            exception: *mut EXCEPINFO,
            _: *mut u32,
        ) -> windows::core::Result<()> {
            use windows::Win32::Foundation::{DISP_E_EXCEPTION, DISP_E_MEMBERNOTFOUND};
            if member == 21 {
                return Err(DISP_E_MEMBERNOTFOUND.into());
            }
            if matches!(member, 19 | 20 | 22) {
                let info = unsafe { exception.as_mut() }.ok_or(E_INVALIDARG)?;
                info.bstrDescription = ManuallyDrop::new(BSTR::from("Fixture exception"));
                match member {
                    19 => info.scode = DISP_E_MEMBERNOTFOUND.0,
                    20 => info.scode = 0x800a017cu32 as i32,
                    _ => info.wCode = 457,
                }
                return Err(DISP_E_EXCEPTION.into());
            }
            let parameters = unsafe { parameters.as_ref() }.ok_or(E_INVALIDARG)?;
            if matches!(member, 13..=16) {
                return inspect_variadic_fixture(member, parameters);
            }
            if matches!(member, 17 | 18) {
                return inspect_default_fixture(member, parameters);
            }
            if parameters.cArgs != 2 || parameters.rgvarg.is_null() {
                return Err(E_INVALIDARG.into());
            }
            let arguments = unsafe { std::slice::from_raw_parts(parameters.rgvarg, 2) };
            let first = unsafe { &*arguments[1].Anonymous.Anonymous };
            let second = unsafe { &*arguments[0].Anonymous.Anonymous };
            if member == 12 {
                if second.vt != VT_I4 || unsafe { second.Anonymous.lVal } != 9 {
                    return Err(DISP_E_TYPEMISMATCH.into());
                }
                if first.vt == VT_ERROR && unsafe { first.Anonymous.scode } == DISP_E_PARAMNOTFOUND.0 {
                    return Ok(());
                }
                if first.vt != VARENUM(VT_I4.0 | VT_BYREF.0) {
                    return Err(DISP_E_TYPEMISMATCH.into());
                }
                let output = unsafe { first.Anonymous.byref.cast::<i32>().as_mut() }
                    .ok_or(E_INVALIDARG)?;
                if *output != 0 {
                    return Err(E_INVALIDARG.into());
                }
                *output = 23;
                return Ok(());
            }
            if member == 11 {
                if first.vt != VARENUM(VT_I1.0 | VT_BYREF.0)
                    || second.vt != VARENUM(VT_UI8.0 | VT_BYREF.0)
                {
                    return Err(DISP_E_TYPEMISMATCH.into());
                }
                let narrow = unsafe { first.Anonymous.byref.cast::<i8>().as_mut() }
                    .ok_or(E_INVALIDARG)?;
                let wide = unsafe { second.Anonymous.byref.cast::<u64>().as_mut() }
                    .ok_or(E_INVALIDARG)?;
                if *narrow != i8::MIN || *wide != 0 {
                    return Err(E_INVALIDARG.into());
                }
                *narrow = i8::MAX;
                *wide = u64::MAX;
                return Ok(());
            }
            if member == 10 {
                let tag = VARENUM(VT_INT.0 | VT_BYREF.0);
                if first.vt != tag || second.vt != tag {
                    return Err(DISP_E_TYPEMISMATCH.into());
                }
                let original = unsafe { first.Anonymous.byref.cast::<i32>().as_mut() }
                    .ok_or(E_INVALIDARG)?;
                let output = unsafe { second.Anonymous.byref.cast::<i32>().as_mut() }
                    .ok_or(E_INVALIDARG)?;
                if *original != -7 || *output != 0 {
                    return Err(E_INVALIDARG.into());
                }
                *original = 11;
                *output = i32::MIN;
                return Ok(());
            }
            if matches!(member, 8 | 9) {
                if first.vt != VARENUM(VT_DISPATCH.0 | VT_BYREF.0)
                    || second.vt != VARENUM(VT_UNKNOWN.0 | VT_BYREF.0)
                {
                    return Err(DISP_E_TYPEMISMATCH.into());
                }
                let dispatch = unsafe { first.Anonymous.ppdispVal.as_mut() }.ok_or(E_INVALIDARG)?;
                let unknown = unsafe { second.Anonymous.ppunkVal.as_mut() }.ok_or(E_INVALIDARG)?;
                if member == 8 {
                    if unknown.is_some() {
                        return Err(E_INVALIDARG.into());
                    }
                    *unknown = Some(dispatch.as_ref().ok_or(E_INVALIDARG)?.cast::<IUnknown>()?);
                    *dispatch = None;
                } else {
                    if dispatch.is_some() {
                        return Err(E_INVALIDARG.into());
                    }
                    *dispatch = Some(unknown.as_ref().ok_or(E_INVALIDARG)?.cast::<IDispatch>()?);
                    *unknown = None;
                }
                return Ok(());
            }
            if member == 7 {
                let kind = VARENUM(VT_DECIMAL.0 | VT_BYREF.0);
                if first.vt != kind || second.vt != kind {
                    return Err(DISP_E_TYPEMISMATCH.into());
                }
                let original = unsafe { first.Anonymous.byref.cast::<DECIMAL>().as_mut() }
                    .ok_or(E_INVALIDARG)?;
                let output = unsafe { second.Anonymous.byref.cast::<DECIMAL>().as_mut() }
                    .ok_or(E_INVALIDARG)?;
                if original.wReserved != 0
                    || output.wReserved != 0
                    || unsafe { output.Anonymous2.Lo64 } != 0
                {
                    return Err(E_INVALIDARG.into());
                }
                *output = *original;
                original.Anonymous2.Lo64 = unsafe { original.Anonymous2.Lo64 } + 1;
                return Ok(());
            }
            if member == 5 || member == 6 {
                if first.vt != VARENUM(VT_I4.0 | VT_BYREF.0)
                    || second.vt != VARENUM(VT_VARIANT.0 | VT_BYREF.0)
                {
                    return Err(DISP_E_TYPEMISMATCH.into());
                }
                let long = unsafe { first.Anonymous.plVal.as_mut() }.ok_or(E_INVALIDARG)?;
                let any = unsafe { second.Anonymous.pvarVal.as_mut() }.ok_or(E_INVALIDARG)?;
                if unsafe { any.Anonymous.Anonymous.vt } != VT_EMPTY {
                    return Err(E_INVALIDARG.into());
                }
                *long += 7;
                *any = VARIANT::from(BSTR::from("new value"));
                return if member == 6 {
                    Err(DISP_E_TYPEMISMATCH.into())
                } else {
                    Ok(())
                };
            }
            if first.vt != VARENUM(VT_ARRAY.0 | VT_BYREF.0 | VT_I4.0)
                || second.vt != first.vt
                || unsafe { first.Anonymous.pparray != second.Anonymous.pparray }
            {
                return Err(DISP_E_TYPEMISMATCH.into());
            }
            let field = unsafe { first.Anonymous.pparray.as_mut() }.ok_or(E_INVALIDARG)?;
            if member == 4 {
                if !field.is_null() {
                    return Err(E_INVALIDARG.into());
                }
            } else {
                let updated = 42i32;
                unsafe {
                    SafeArrayPutElement(*field, [-1, 6].as_ptr(), (&raw const updated).cast())?
                };
            }
            if member == 2 {
                return Err(DISP_E_TYPEMISMATCH.into());
            }
            if matches!(member, 3 | 4) {
                let replacement = Variant::from_value(&Value::Array(Box::new(
                    VbaArray::from_typed_automation_values(
                        3,
                        vec![(10, 10)],
                        vec![Value::Long(99)],
                    )
                    .unwrap(),
                )))
                .map_err(|_| E_INVALIDARG)?;
                // The in/out implementation releases the old descriptor before
                // transferring its replacement into the caller's owned field.
                if !field.is_null() {
                    unsafe { windows::Win32::System::Ole::SafeArrayDestroy(*field)? };
                }
                // VARIANT itself has Drop. Transfer the owned SAFEARRAY
                // without running the temporary VARIANT's destructor.
                let raw = ManuallyDrop::new(replacement.into_raw());
                *field = unsafe { raw.Anonymous.Anonymous.Anonymous.parray };
            }
            Ok(())
        }
    }

    #[test]
    fn vba_com_extended_integer_references_preserve_ranges_and_pointer_tags() {
        let max = Value::from_decimal_parts(i128::from(u64::MAX), 0).unwrap();
        for (tag, value) in [
            (VT_I1, Value::Integer(-128)),
            (VT_UI2, Value::Long(65_535)),
            (VT_UI4, Value::LongLong(i64::from(u32::MAX))),
            (VT_UINT, Value::LongLong(i64::from(u32::MAX))),
            (VT_UI8, max.clone()),
        ] {
            let owner = native_integer_reference(tag, &value).unwrap().unwrap();
            assert_eq!(unsafe { owner.0.Anonymous.Anonymous.vt }, tag);
            assert_eq!(owner.into_value().unwrap(), value);
        }
        assert!(matches!(native_integer_reference(VT_I1, &Value::Integer(-129)), Err(error) if error.number == 6));
        assert!(matches!(native_integer_reference(VT_UI4, &Value::LongLong(-1)), Err(error) if error.number == 6));
        let fractional = Value::from_decimal_parts(5, 1).unwrap();
        assert!(matches!(native_integer_reference(VT_UI8, &fractional), Err(error) if error.number == 13));

        let object: IDispatch = ArrayEditor.into();
        let (_, updated) = invoke_references(
            &object,
            11,
            DISPATCH_METHOD,
            &[Value::Empty, Value::Empty],
            &[Some(0), Some(1)],
            &[&Value::Integer(-128), &Value::Empty],
            &[(VT_I1.0 as i16, false), (VT_UI8.0 as i16, true)],
            None,
        )
        .unwrap();
        assert_eq!(updated, [Value::Integer(127), max]);
    }

    #[test]
    fn vba_com_native_int_uses_its_own_tag_and_retains_signed_long_results() {
        let object: IDispatch = ArrayEditor.into();
        let kind = VT_INT.0 as i16;
        let (_, updated) = invoke_references(
            &object,
            10,
            DISPATCH_METHOD,
            &[Value::Empty, Value::Empty],
            &[Some(0), Some(1)],
            &[&Value::Long(-7), &Value::Empty],
            &[(kind, false), (kind, true)],
            None,
        )
        .unwrap();
        assert_eq!(updated, [Value::Long(11), Value::Long(i32::MIN)]);
    }

    #[test]
    fn writes_back_aliased_inout_arrays_after_success_and_handles_replacement() {
        let object: IDispatch = ArrayEditor.into();
        let original = Value::Array(Box::new(
            VbaArray::from_typed_automation_values(
                3,
                vec![(-2, -1), (5, 6)],
                vec![Value::Long(0); 4],
            )
            .unwrap(),
        ));
        let call = |member| {
            invoke_with_array_references(
                &object,
                member,
                DISPATCH_METHOD,
                &[Value::Empty, Value::Empty],
                &[Some(0), Some(0)],
                &[&original],
                &[member == 4],
            )
        };
        let (_, updated) = call(1).unwrap();
        let Value::Array(array) = &updated[0] else {
            panic!()
        };
        assert_eq!(array.value_at(&[-1, 6]).unwrap(), Value::Long(42));
        assert_eq!(call(2).unwrap_err().number, 13);
        let (_, replaced) = call(3).unwrap();
        let Value::Array(array) = &replaced[0] else {
            panic!()
        };
        assert_eq!(array.value_at(&[10]).unwrap(), Value::Long(99));
        let (_, output) = call(4).unwrap();
        let Value::Array(array) = &output[0] else {
            panic!()
        };
        assert_eq!(array.value_at(&[10]).unwrap(), Value::Long(99));
        let Value::Array(array) = &original else {
            panic!()
        };
        assert_eq!(array.value_at(&[-1, 6]).unwrap(), Value::Long(0));
    }

    #[test]
    fn vba_regexp_binding_uses_registered_method_parameter_names() {
        let mut objects = super::Objects::default();
        let Value::Object(root) = objects.create("VBScript.RegExp").unwrap() else {
            panic!("expected RegExp")
        };
        for (member, expected) in [
            ("test", vec!["sourceString"]),
            ("execute", vec!["sourceString"]),
            ("replace", vec!["sourceString", "replaceVar"]),
        ] {
            assert_eq!(
                objects.parameter_names(root, member).unwrap().unwrap(),
                expected
            );
        }
        assert!(objects.create("VBScript.RegExp.Unregistered").is_err());
        assert!(objects.member(root, "add", &[]).unwrap().is_none());
    }

    #[test]
    fn vba_com_resolves_registered_coclass_without_activating_the_server() {
        let _apartment = Apartment::enter().unwrap();
        let scripting = GUID::from_u128(0x420b2830_e718_11cf_893d_00a0c9054228);
        let library = unsafe { windows::Win32::System::Ole::LoadRegTypeLib(&scripting, 1, 0, 0) }.unwrap();
        let class = unsafe { library.GetTypeInfoOfGuid(&DICTIONARY_CLSID) }.unwrap();
        assert_eq!(named_automation_kind(&class, 0).unwrap(), VT_DISPATCH);
        assert!(named_automation_kind(&class, 8).is_err());
        assert!(default_automation_interface(&class, 0, 0).is_err());
        assert!(default_automation_interface(&class, 257, 0).is_err());
    }

    #[test]
    fn vba_com_finds_dispatch_descriptors_in_a_registered_base_interface() {
        let mut objects = Objects::default();
        let Value::Object(document) = objects.create("MSXML2.DOMDocument.6.0").unwrap() else {
            panic!("expected an MSXML document");
        };
        assert_eq!(
            objects.member(document, "loadxml", &[Value::Text("<sample/>".into())]).unwrap(),
            Some(Value::Boolean(true)),
        );
        let Some(Value::Object(element)) = objects.member(document, "documentelement", &[]).unwrap() else {
            panic!("expected the root XML element");
        };
        for (factory, interface) in [
            ("createattribute", "IXMLDOMAttribute"),
            ("createtextnode", "IXMLDOMText"),
            ("createcomment", "IXMLDOMComment"),
            ("createcdatasection", "IXMLDOMCDATASection"),
        ] {
            let Some(Value::Object(node)) = objects.member(document, factory, &[Value::Text("sample".into())]).unwrap()
            else { panic!("missing {factory} result") };
            assert!(objects.supports_xml_type(node, interface));
            assert!(objects.supports_xml_type(node, "IXMLDOMNode"));
            assert!(!objects.supports_xml_type(node, "IXMLDOMElement"));
            assert_eq!(objects.supports_xml_type(node, "IXMLDOMCharacterData"), factory != "createattribute");
        }
        let dispatch = objects.get(element).unwrap();
        let reported = unsafe { dispatch.GetTypeInfo(0, 0) }.unwrap();
        let attributes = unsafe { reported.GetTypeAttr() }.unwrap();
        let kind = unsafe { (*attributes).typekind };
        unsafe { reported.ReleaseTypeAttr(attributes) };
        let interface = if kind == TKIND_DISPATCH {
            let reference = unsafe { reported.GetRefTypeOfImplType(u32::MAX) }.unwrap();
            unsafe { reported.GetRefTypeInfo(reference) }.unwrap()
        } else {
            reported.clone()
        };
        let attributes = unsafe { interface.GetTypeAttr() }.unwrap();
        let functions = unsafe { (*attributes).cFuncs };
        unsafe { interface.ReleaseTypeAttr(attributes) };
        // IXMLDOMElement inherits IXMLDOMNode. Resolve the actual MSXML
        // base interface through its declaring type, including [out] T**.
        {
            use windows::Win32::System::{Com::{ELEMDESC_0, TYPEDESC_0}, Ole::PARAMDESC};
            let href = unsafe { interface.GetRefTypeOfImplType(0) }.unwrap();
            let mut node = TYPEDESC { vt: VT_USERDEFINED, Anonymous: TYPEDESC_0 { hreftype: href } };
            let mut pointer = TYPEDESC { vt: VT_PTR, Anonymous: TYPEDESC_0 { lptdesc: &mut node } };
            let mut output = ELEMDESC {
                tdesc: TYPEDESC { vt: VT_PTR, Anonymous: TYPEDESC_0 { lptdesc: &mut pointer } },
                Anonymous: ELEMDESC_0 { paramdesc: PARAMDESC { wParamFlags: PARAMFLAG_FOUT, ..Default::default() } },
            };
            let function = FUNCDESC { cParams: 1, lprgelemdescParam: &mut output, ..Default::default() };
            assert_eq!(
                unsafe { supplied_writable_parameters(Some(&interface), &function, 1) }.unwrap(),
                Some(vec![(0, VT_DISPATCH.0 as i16, true)]),
            );
            let mut number = TYPEDESC { vt: VT_I4, ..Default::default() };
            let unsupported = TYPEDESC { vt: VT_PTR, Anonymous: TYPEDESC_0 { lptdesc: &mut number } };
            assert!(automation_value_kind(None, &unsupported, 0).is_err());
        }
        let member = resolve_member(dispatch, "nodeName").unwrap();
        let mut inspect = |_: &ITypeInfo, function: &FUNCDESC| Ok(Some(function.invkind));
        assert_eq!(
            inspect_own_dispatch_member(
                &interface, functions, member, DISPATCH_PROPERTYGET, &mut inspect,
            ).unwrap(),
            (false, None),
        );
        for info in [&interface, &reported] {
            assert_eq!(
                inspect_dispatch_member(info, member, DISPATCH_PROPERTYGET, &mut inspect).unwrap(),
                Some(INVOKEKIND(i32::from(DISPATCH_PROPERTYGET.0))),
            );
        }
        assert_eq!(
            objects.member(element, "nodename", &[]).unwrap(),
            Some(Value::Text("sample".into())),
        );
    }

    #[test]
    fn vba_com_dispatch_and_unknown_byref_preserve_workbook_object_identity() {
        struct Probe {
            objects: Objects,
            dispatch: IDispatch,
            original: Value,
        }

        impl ibis_vba::Host for Probe {
            fn global(&mut self, name: &str, _: &[Value]) -> Result<Option<Value>, HostError> {
                Ok(match name {
                    "probe" => Some(Value::Object(ObjectHandle(1))),
                    "original" => Some(self.original.clone()),
                    _ => None,
                })
            }

            fn writable_parameters(
                &self, _: ObjectHandle, name: &str, _: usize,
            ) -> Result<Vec<(usize, i16, bool)>, HostError> {
                let restore = name == "restore";
                Ok(vec![(0, VT_DISPATCH.0 as i16, restore), (1, VT_UNKNOWN.0 as i16, !restore)])
            }

            fn member_with_references(
                &mut self,
                _: ObjectHandle,
                name: &str,
                arguments: &[Value],
                references: &[Option<usize>],
                values: &[&Value],
            ) -> Result<(Value, Vec<Value>), HostError> {
                let restore = name == "restore";
                invoke_references(
                    &self.dispatch, if restore { 9 } else { 8 }, DISPATCH_METHOD,
                    arguments, references, values,
                    &[(VT_DISPATCH.0 as i16, restore), (VT_UNKNOWN.0 as i16, !restore)],
                    Some(&self.objects),
                )
            }
        }

        let mut objects = Objects::default();
        let original = objects.retain_dispatch(ArrayEditor.into(), ObjectKind::RegExp).unwrap();
        let mut probe = Probe { objects, dispatch: ArrayEditor.into(), original };
        let result = ibis_vba::parse_module(r#"
Sub Main()
    Dim before As Object, after As Object
    Set before = Original
    Probe.Exchange before, after
    Debug.Print before Is Nothing, after Is Original
    Probe.Restore before, after
    Debug.Print before Is Original, after Is Nothing
End Sub
"#).unwrap().load().unwrap().invoke_with_host("Main", &[], &mut probe).unwrap();
        assert_eq!(result.immediate_output, ["True\tTrue", "True\tTrue"]);
    }

    #[test]
    fn vba_scalar_inout_and_output_variant_use_owned_dispatch_storage() {
        let dispatch: IDispatch = ArrayEditor.into();
        let values = [&Value::Long(5), &Value::Text("old value".into())];
        for member in [5, 6] {
            let result = invoke_references(
                &dispatch,
                member,
                DISPATCH_METHOD,
                &[Value::Empty, Value::Empty],
                &[Some(0), Some(1)],
                &values,
                &[(VT_I4.0 as i16, false), (VT_VARIANT.0 as i16, true)],
                None,
            );
            if member == 5 {
                assert_eq!(
                    result.unwrap().1,
                    [Value::Long(12), Value::Text("new value".into())]
                );
            } else {
                assert!(result.is_err());
            }
        }
        assert_eq!(*values[0], Value::Long(5));
        assert_eq!(*values[1], Value::Text("old value".into()));
    }

    #[test]
    fn vba_omitted_automation_output_arguments_send_dispparamnotfound() {
        struct Probe(IDispatch);

        impl ibis_vba::Host for Probe {
            fn global(&mut self, name: &str, _: &[Value]) -> Result<Option<Value>, HostError> {
                Ok((name == "probe").then_some(Value::Object(ObjectHandle(1))))
            }

            fn member_parameter_names(
                &self, _: ObjectHandle, _: &str,
            ) -> Result<Option<Vec<String>>, HostError> {
                Ok(Some(vec!["Affected".into(), "Options".into()]))
            }

            fn writable_parameters(
                &self, _: ObjectHandle, _: &str, count: usize,
            ) -> Result<Vec<(usize, i16, bool)>, HostError> {
                assert_eq!(count, 2);
                Ok(vec![(0, VT_I4.0 as i16, true)])
            }

            fn member_with_references(
                &mut self,
                _: ObjectHandle,
                _: &str,
                arguments: &[Value],
                references: &[Option<usize>],
                values: &[&Value],
            ) -> Result<(Value, Vec<Value>), HostError> {
                let output = [(VT_I4.0 as i16, true)];
                invoke_references(
                    &self.0, 12, DISPATCH_METHOD, arguments, references,
                    values, &output[..values.len()], None,
                )
            }
        }

        let module = ibis_vba::parse_module(r#"
Sub Run()
    Dim affected As Long
    Call Probe.OptionalOut(,9&)
    Call Probe.OptionalOut(Options:=9&)
    Call Probe.OptionalOut(Options:=9&, Affected:=affected)
    Debug.Print affected
End Sub
"#).unwrap();
        let result = module.load().unwrap()
            .invoke_with_host("Run", &[], &mut Probe(ArrayEditor.into())).unwrap();
        assert_eq!(result.immediate_output, ["23"]);
    }

    #[test]
    fn dispatch_packs_zero_one_and_multiple_varargs_without_reversing_their_elements() {
        let dispatch: IDispatch = ArrayEditor.into();
        for (member, count) in [(13, 0), (14, 1), (15, 3)] {
            let mut values = vec![Value::Long(31), Value::Text("固定".into())];
            values.extend(variadic_fixture_values().into_iter().take(count));
            let arguments = pack_variadic_arguments(&values, Some(2)).unwrap();
            invoke_id(&dispatch, member, DISPATCH_METHOD, arguments.iter().rev(), None).unwrap();
        }

        let mut values = vec![Value::Long(31), Value::Empty];
        values.extend(variadic_fixture_values());
        let reference_positions = [None, Some(0), None, None, None];
        let (arguments, references) =
            pack_variadic_references(&values, &reference_positions, Some(2)).unwrap();
        let (_, updates) = invoke_references(
            &dispatch, 16, DISPATCH_METHOD, &arguments, &references,
            &[&Value::Empty], &[(VT_I4.0 as i16, true)], None,
        ).unwrap();
        assert_eq!(updates, [Value::Long(23)]);
        assert_eq!(pack_variadic_arguments(&values[..1], Some(2)).unwrap_err().number, 449);
        assert!(pack_variadic_references(&values, &[None, Some(0), Some(0), None, None], Some(2)).is_err());
    }

    #[test]
    fn caches_only_confirmed_variadic_metadata_per_object_and_call_kind() {
        let objects = Objects::default();
        let first = ObjectHandle(COM_OBJECT_BASE);
        let second = ObjectHandle(COM_OBJECT_BASE + 1);
        let method = DISPATCH_METHOD;
        let getter = DISPATCH_PROPERTYGET;
        let member = 3;
        let no_lookup = || -> Result<Option<Option<usize>>, HostError> {
            panic!("expected a cached descriptor")
        };

        assert_eq!(
            objects.cached_variadic_prefix(first, member, method, || Ok(Some(Some(2)))).unwrap(),
            Some(2),
        );
        assert_eq!(
            objects.cached_variadic_prefix(first, member, method, no_lookup).unwrap(),
            Some(2),
        );
        assert_eq!(
            objects.cached_variadic_prefix(second, member, method, || Ok(Some(None))).unwrap(),
            None,
        );
        assert_eq!(
            objects.cached_variadic_prefix(second, member, method, no_lookup).unwrap(),
            None,
        );
        assert_eq!(
            objects.cached_variadic_prefix(first, member, getter, || Ok(None)).unwrap(),
            None,
        );
        assert_eq!(
            objects.cached_variadic_prefix(first, member, getter, || Ok(Some(Some(0)))).unwrap(),
            Some(0),
        );
        assert_eq!(
            Objects::default().cached_variadic_prefix(first, member, method, || Ok(Some(None))).unwrap(),
            None,
        );
    }

    #[test]
    fn variadic_signature_cache_stops_growing_at_its_limit() {
        let objects = Objects::default();
        let object = ObjectHandle(COM_OBJECT_BASE);
        for member in 0..MAX_CACHED_VARIADIC_SIGNATURES as i32 {
            objects.cached_variadic_prefix(object, member, DISPATCH_METHOD, || Ok(Some(None))).unwrap();
        }
        let uncached = MAX_CACHED_VARIADIC_SIGNATURES as i32;
        assert_eq!(
            objects.cached_variadic_prefix(object, uncached, DISPATCH_METHOD, || Ok(Some(Some(1)))).unwrap(),
            Some(1),
        );
        assert_eq!(objects.variadic_signatures.borrow().len(), MAX_CACHED_VARIADIC_SIGNATURES);
        assert_eq!(
            objects.cached_variadic_prefix(object, uncached, DISPATCH_METHOD, || Ok(Some(None))).unwrap(),
            None,
        );
    }

    #[test]
    fn vba_decimal_inout_and_output_keep_all_96_native_bits() {
        let dispatch: IDispatch = ArrayEditor.into();
        let input = Value::from_decimal_parts(-70_000_000_000_000_000_001, 8).unwrap();
        let (_, actual) = invoke_references(
            &dispatch,
            7,
            DISPATCH_METHOD,
            &[Value::Empty, Value::Empty],
            &[Some(0), Some(1)],
            &[&input, &Value::Empty],
            &[(VT_DECIMAL.0 as i16, false), (VT_DECIMAL.0 as i16, true)],
            None,
        )
        .unwrap();
        assert_eq!(
            actual,
            [
                Value::from_decimal_parts(-70_000_000_000_000_000_002, 8).unwrap(),
                input
            ]
        );
    }

    #[test]
    fn runs_vba_scalar_inout_and_output_variant_through_native_dispatch() {
        struct Probe(IDispatch);

        impl ibis_vba::Host for Probe {
            fn global(&mut self, name: &str, _: &[Value]) -> Result<Option<Value>, HostError> {
                Ok((name == "probe").then_some(Value::Object(ObjectHandle(1))))
            }

            fn writable_parameters(
                &self,
                _: ObjectHandle,
                _: &str,
                _: usize,
            ) -> Result<Vec<(usize, i16, bool)>, HostError> {
                Ok(vec![
                    (0, VT_I4.0 as i16, false),
                    (1, VT_VARIANT.0 as i16, true),
                ])
            }

            fn member_with_references(
                &mut self,
                _: ObjectHandle,
                name: &str,
                arguments: &[Value],
                references: &[Option<usize>],
                values: &[&Value],
            ) -> Result<(Value, Vec<Value>), HostError> {
                let id = match name {
                    "update" => 5,
                    "fail" => 6,
                    _ => return Err(HostError::new(438, "Unknown test member")),
                };
                invoke_references(
                    &self.0,
                    id,
                    DISPATCH_METHOD,
                    arguments,
                    references,
                    values,
                    &[(VT_I4.0 as i16, false), (VT_VARIANT.0 as i16, true)],
                    None,
                )
            }
        }

        let execution = ibis_vba::parse_module(
            r#"
Sub Main()
    Dim n As Long, v As Variant
    n = 5
    v = "old value"
    Probe.Update n, v
    Debug.Print n, v
    v = "keep"
    On Error Resume Next
    Probe.Fail n, v
    Debug.Print Err.Number, n, v
End Sub
"#,
        )
        .unwrap()
        .load()
        .unwrap()
        .invoke_with_host("Main", &[], &mut Probe(ArrayEditor.into()))
        .unwrap();
        assert_eq!(
            execution.immediate_output,
            ["12\tnew value", "13\t12\tkeep"]
        );
    }

    #[test]
    fn runs_vba_input_output_arrays_through_native_dispatch() {
        struct Probe(IDispatch);

        impl ibis_vba::Host for Probe {
            fn global(&mut self, name: &str, _: &[Value]) -> Result<Option<Value>, HostError> {
                Ok((name == "probe").then_some(Value::Object(ObjectHandle(1))))
            }

            fn array_reference_parameters(
                &self,
                _: ObjectHandle,
                _: &str,
                _: usize,
            ) -> Result<Vec<(usize, i16)>, HostError> {
                Ok(vec![(0, 3), (1, 3)])
            }

            fn member_with_array_references(
                &mut self,
                _: ObjectHandle,
                name: &str,
                arguments: &[Value],
                references: &[Option<usize>],
                arrays: &[&Value],
            ) -> Result<(Value, Vec<Value>), HostError> {
                let member = match name {
                    "update" => 1,
                    "fail" => 2,
                    "replace" => 3,
                    "output" => 4,
                    _ => return Err(HostError::new(438, "Unknown test member")),
                };
                invoke_with_array_references(
                    &self.0,
                    member,
                    DISPATCH_METHOD,
                    arguments,
                    references,
                    arrays,
                    &vec![member == 4; arrays.len()],
                )
            }
        }

        let result = ibis_vba::parse_module(
            r#"
Sub Main()
    Dim values() As Long
    ReDim values(-2 To -1, 5 To 6)
    Probe.Update values, values
    Debug.Print values(-1, 6)
    values(-1, 6) = 7
    On Error Resume Next
    Probe.Fail values, values
    Debug.Print Err.Number, values(-1, 6)
    Probe.Replace values, values
    Debug.Print LBound(values), values(10)
    Erase values
    Probe.Output values, values
    Debug.Print LBound(values), values(10)
End Sub
"#,
        )
        .unwrap()
        .load()
        .unwrap()
        .invoke_with_host("Main", &[], &mut Probe(ArrayEditor.into()))
        .unwrap();
        assert_eq!(result.immediate_output, ["42", "13\t7", "10\t99", "10\t99"]);
    }

    #[test]
    fn vba_teardown_preserves_borrowed_dictionary_contents_and_shared_aliases() {
        let mut owner = Objects::default();
        let Value::Object(handle) = owner.create("Scripting.Dictionary").unwrap() else { panic!() };
        let key = Value::Text("keep".into());
        owner.member(handle, "add", &[key.clone(), Value::Long(17)]).unwrap();
        let dispatch = owner.get(handle).unwrap().clone();
        {
            let mut borrower = Objects::default();
            borrower.retain_active(dispatch.clone(), ObjectKind::Dictionary).unwrap();
        }
        assert_eq!(owner.member(handle, "item", &[key]).unwrap(), Some(Value::Long(17)));
        assert_eq!(owner.private_dictionaries, [handle]);
        assert_eq!(owner.retain_active(dispatch, ObjectKind::Dictionary).unwrap(), Value::Object(handle));
        assert!(owner.private_dictionaries.is_empty());
    }

    #[test]
    fn creates_and_invokes_the_native_scripting_dictionary() {
        let mut objects = Objects::default();
        let Value::Object(handle) = objects.create("Scripting.Dictionary").unwrap() else {
            panic!()
        };
        let key = Value::Text("数量".into());
        objects
            .member(handle, "add", &[key.clone(), Value::Integer(7)])
            .unwrap();
        assert_eq!(
            objects
                .member(handle, "exists", std::slice::from_ref(&key))
                .unwrap(),
            Some(Value::Boolean(true))
        );
        assert_eq!(
            objects
                .member(handle, "item", std::slice::from_ref(&key))
                .unwrap(),
            Some(Value::Integer(7))
        );
        objects
            .set_member(handle, "item", std::slice::from_ref(&key), &Value::Long(42))
            .unwrap();
        assert_eq!(
            objects
                .member(handle, "item", std::slice::from_ref(&key))
                .unwrap(),
            Some(Value::Long(42))
        );
        assert!(objects.create("Word.Application").is_err());
    }

    #[test]
    fn copies_a_borrowed_automation_array_without_releasing_its_owner() {
        let value = Value::Array(Box::new(
            VbaArray::from_typed_automation_values(
                3,
                vec![(1, 2)],
                vec![Value::Long(41), Value::Long(46)],
            )
            .unwrap(),
        ));
        let owner = Variant::from_value(&value).unwrap();
        let mut address = unsafe { owner.0.Anonymous.Anonymous.Anonymous.parray };
        let reference = Variant::from_parts(
            VARENUM(VT_ARRAY.0 | VT_BYREF.0 | VT_I4.0),
            VARIANT_0_0_0 {
                pparray: &raw mut address,
            },
        );
        assert_eq!(reference.into_value().unwrap(), value);
        assert_eq!(owner.into_value().unwrap(), value);
    }

    #[test]
    fn preserves_cverr_and_omitted_arguments_as_distinct_automation_values() {
        for (value, expected) in [
            (Value::Error(2042), 0x800a07fa),
            (Value::Error(0xffff), 0x800affff),
            (Value::Missing, DISP_E_PARAMNOTFOUND.0 as u32),
        ] {
            let encoded = Variant::from_value(&value).unwrap();
            let payload = unsafe { &*encoded.0.Anonymous.Anonymous };
            assert_eq!(payload.vt, VT_ERROR);
            assert_eq!(unsafe { payload.Anonymous.scode } as u32, expected);
            assert_eq!(encoded.into_value().unwrap(), value);
        }
        let array = Value::Array(Box::new(
            VbaArray::from_automation_values(
                vec![(-3, -1)],
                vec![Value::Empty, Value::Null, Value::Error(2042)],
            )
            .unwrap(),
        ));
        assert_eq!(
            Variant::from_value(&array).unwrap().into_value().unwrap(),
            array
        );
    }

    #[test]
    fn marshals_nested_safearrays_with_one_shared_budget() {
        let inner = Value::Array(Box::new(
            VbaArray::from_typed_automation_values(
                3,
                vec![(-1, 0)],
                vec![Value::Long(7), Value::Long(9)],
            )
            .unwrap(),
        ));
        let medium = Value::Array(Box::new(
            VbaArray::from_automation_values(vec![(2, 3), (5, 5)], vec![inner, Value::Error(2042)])
                .unwrap(),
        ));
        let root = Value::Array(Box::new(
            VbaArray::from_automation_values(vec![(4, 4)], vec![medium]).unwrap(),
        ));
        assert_eq!(
            Variant::from_value(&root).unwrap().into_value().unwrap(),
            root
        );

        let deep = (0..=MAX_ARRAY_DEPTH).fold(Value::Empty, |value, _| {
            Value::Array(Box::new(
                VbaArray::from_automation_values(vec![(0, 0)], vec![value]).unwrap(),
            ))
        });
        assert_eq!(Variant::from_value(&deep).err().unwrap().number, 28);
    }

    #[test]
    fn preserves_unpaired_surrogates_in_bstr_values_and_arrays() {
        let raw = Value::from_utf16(vec![0xd800, 0, 0xdc00]);
        let array =
            VbaArray::from_typed_automation_values(8, vec![(2, 2)], vec![raw.clone()]).unwrap();
        for value in [raw, Value::Array(Box::new(array))] {
            assert_eq!(
                Variant::from_value(&value).unwrap().into_value().unwrap(),
                value
            );
        }
    }

    #[test]
    fn keeps_typed_automation_array_elements_and_bounds() {
        for (element, values) in [
            (3, vec![Value::Long(29), Value::Long(-37)]),
            (
                8,
                vec![Value::Text("日本語".into()), Value::Text(String::new())],
            ),
            (17, vec![Value::Byte(0), Value::Byte(255)]),
        ] {
            let array =
                VbaArray::from_typed_automation_values(element, vec![(4, 5)], values).unwrap();
            let value = Value::Array(Box::new(array));
            let encoded = Variant::from_value(&value).unwrap();
            assert_eq!(encoded.into_value().unwrap(), value);
        }
    }

    #[test]
    fn vba_native_dictionary_item_putref_replaces_and_releases_object_values() {
        let mut objects = Objects::default();
        let Value::Object(parent) = objects.create("Scripting.Dictionary").unwrap() else {
            panic!("expected dictionary");
        };
        let child = objects.create("Scripting.Dictionary").unwrap();
        let key = [Value::Text("record".into())];
        for value in [child, Value::Nothing, Value::Long(37)] {
            objects.set_member(parent, "item", &key, &value).unwrap();
            assert_eq!(objects.member(parent, "item", &key).unwrap(), Some(value));
        }
    }

    #[test]
    fn keeps_dictionary_identity_in_items_and_variant_arrays() {
        let mut objects = Objects::default();
        let Value::Object(parent) = objects.create("Scripting.Dictionary").unwrap() else {
            unreachable!()
        };
        let child = objects.create("SCRIPTING.DICTIONARY").unwrap();
        let direct = Value::Text("direct".into());
        objects
            .member(parent, "add", &[direct.clone(), child.clone()])
            .unwrap();
        assert_eq!(
            objects.member(parent, "item", &[direct]).unwrap(),
            Some(child.clone())
        );
        let nested = Value::Array(Box::new(
            VbaArray::from_automation_values(vec![(-1, 0)], vec![child.clone(), Value::Nothing])
                .unwrap(),
        ));
        let array_key = Value::Text("nested".into());
        objects
            .member(parent, "add", &[array_key.clone(), nested.clone()])
            .unwrap();
        assert_eq!(
            objects.member(parent, "item", &[array_key]).unwrap(),
            Some(nested)
        );
        let Value::Array(items) = objects.member(parent, "items", &[]).unwrap().unwrap() else {
            unreachable!()
        };
        assert_eq!(items.value_at(&[0]), Some(child));
        objects
            .member(
                parent,
                "add",
                &[Value::Text("self".into()), Value::Object(parent)],
            )
            .unwrap();
        assert_eq!(
            objects
                .member(parent, "item", &[Value::Text("self".into())])
                .unwrap(),
            Some(Value::Object(parent))
        );
        assert_eq!(
            objects
                .member(
                    parent,
                    "add",
                    &[
                        Value::Text("foreign".into()),
                        Value::Object(ObjectHandle(1))
                    ]
                )
                .unwrap_err()
                .number,
            13
        );
        let external: IDispatch = ArrayEditor.into();
        let returned = Variant::from_parts(
            VT_DISPATCH,
            VARIANT_0_0_0 {
                pdispVal: ManuallyDrop::new(Some(external)),
            },
        );
        assert_eq!(
            returned
                .into_value_with_objects(Some(&objects))
                .unwrap_err()
                .number,
            13
        );
    }

    #[test]
    fn unknown_interface_arrays_keep_only_registered_project_identities() {
        let mut objects = Objects::default();
        let Value::Object(handle) = objects.create("Scripting.Dictionary").unwrap() else {
            panic!("Expected a Dictionary");
        };
        let unknown = objects.get(handle).unwrap().cast::<IUnknown>().unwrap();
        let make_array = || {
            let bound = SAFEARRAYBOUND {
                cElements: 2,
                lLbound: -1,
            };
            let pointer = unsafe { SafeArrayCreate(VT_UNKNOWN, 1, &bound) };
            assert!(!pointer.is_null());
            let array = Variant::from_parts(
                VARENUM(VT_ARRAY.0 | VT_UNKNOWN.0),
                VARIANT_0_0_0 { parray: pointer },
            );
            unsafe { SafeArrayPutElement(pointer, &-1, unknown.as_raw().cast_const()) }.unwrap();
            array
        };
        let Value::Array(array) = make_array()
            .into_value_with_objects(Some(&objects))
            .unwrap()
        else {
            panic!("Expected an Object array");
        };
        assert_eq!(array.element_type_code(), 9);
        assert_eq!(array.value_at(&[-1]), Some(Value::Object(handle)));
        assert_eq!(array.value_at(&[0]), Some(Value::Nothing));
        let other_project = Objects::default();
        let error = make_array()
            .into_value_with_objects(Some(&other_project))
            .unwrap_err();
        assert_eq!(error.number, 13);
    }

    #[test]
    fn exchanges_multidimensional_variant_arrays_with_native_dictionary() {
        let mut objects = Objects::default();
        let Value::Object(handle) = objects.create("Scripting.Dictionary").unwrap() else {
            panic!("Dictionary did not return an object");
        };
        let bounds = vec![(-2, 0), (5, 6)];
        let contents = vec![
            Value::Text("first".into()),
            Value::Long(42),
            Value::Null,
            Value::Date(45000.5),
            Value::Currency(12345),
            Value::Boolean(true),
        ];
        let array = VbaArray::from_automation_values(bounds, contents).unwrap();
        let value = Value::Array(Box::new(array));
        let key = Value::Text("matrix".into());
        objects
            .member(handle, "add", &[key.clone(), value.clone()])
            .unwrap();
        assert_eq!(objects.member(handle, "item", &[key]).unwrap(), Some(value));
        let Some(Value::Array(keys)) = objects.member(handle, "keys", &[]).unwrap() else {
            panic!("Dictionary.Keys did not return a Variant array");
        };
        assert_eq!(keys.bounds(), &[(0, 0)]);
        assert_eq!(keys.value_at(&[0]), Some(Value::Text("matrix".into())));
    }

    #[test]
    fn marshals_nothing_and_copies_results_through_borrowed_variants() {
        let nothing = Variant::from_value(&Value::Nothing).unwrap();
        assert_eq!(unsafe { nothing.0.Anonymous.Anonymous.vt }, VT_DISPATCH);
        assert_eq!(nothing.into_value().unwrap(), Value::Nothing);
        assert_eq!(
            Variant::from_parts(
                VT_UNKNOWN,
                VARIANT_0_0_0 {
                    punkVal: ManuallyDrop::new(None)
                }
            )
            .into_value()
            .unwrap(),
            Value::Nothing
        );
        let byref = VARENUM(VT_BYREF.0 | VT_VARIANT.0);
        let original = Value::Text("日本語".into());
        let mut source = Variant::from_value(&original).unwrap();
        let mut alias = Variant::from_parts(
            byref,
            VARIANT_0_0_0 {
                pvarVal: &mut source.0,
            },
        );
        let outer = Variant::from_parts(
            byref,
            VARIANT_0_0_0 {
                pvarVal: &mut alias.0,
            },
        );
        assert_eq!(outer.into_value().unwrap(), original);
        assert_eq!(alias.into_value().unwrap(), original);
        assert_eq!(source.into_value().unwrap(), original);

        let invalid = Variant::from_parts(
            byref,
            VARIANT_0_0_0 {
                pvarVal: std::ptr::null_mut(),
            },
        );
        assert_eq!(invalid.into_value().unwrap_err().number, 13);
        let mut cycle = Variant::from_parts(
            byref,
            VARIANT_0_0_0 {
                pvarVal: std::ptr::null_mut(),
            },
        );
        let ptr = &raw mut cycle.0;
        // Keep the self-reference at a fixed stack address during the decode.
        unsafe { (*(*ptr).Anonymous.Anonymous).Anonymous.pvarVal = ptr };
        let result = unsafe { Variant::decode_raw(&cycle.0, 0, &mut ArrayBudget::default()) };
        assert_eq!(result.unwrap_err().number, 28);
    }

    #[test]
    fn copies_borrowed_scalars_without_owning_the_references() {
        let mut number = -42;
        let mut currency = CY { int64: 123_456 };
        let mut date = -1.75;
        let mut string = BSTR::from_wide(&[0x65e5, 0, 0xd800]);
        let expected_text = Value::from_utf16(vec![0x65e5, 0, 0xd800]);
        for (kind, reference, expected) in [
            (
                VT_I4,
                VARIANT_0_0_0 { plVal: &mut number },
                Value::Long(-42),
            ),
            (
                VT_CY,
                VARIANT_0_0_0 {
                    pcyVal: &mut currency,
                },
                Value::Currency(123_456),
            ),
            (
                VT_DATE,
                VARIANT_0_0_0 { pdate: &mut date },
                Value::Date(-1.75),
            ),
            (
                VT_BSTR,
                VARIANT_0_0_0 {
                    pbstrVal: &mut string,
                },
                expected_text,
            ),
        ] {
            let alias = Variant::from_parts(VARENUM(kind.0 | VT_BYREF.0), reference);
            assert_eq!(alias.into_value().unwrap(), expected);
        }
        assert_eq!(&*string, &[0x65e5, 0, 0xd800]);

        for base in [VT_I4, VT_BSTR] {
            let missing = Variant::from_parts(
                VARENUM(base.0 | VT_BYREF.0),
                VARIANT_0_0_0 {
                    byref: std::ptr::null_mut(),
                },
            );
            assert_eq!(missing.into_value().unwrap_err().number, 13);
        }
    }

    #[test]
    fn retains_numeric_subtypes_in_automation_variants() {
        for value in [
            Value::Byte(255),
            Value::Single(3.25),
            Value::LongLong(i64::MAX),
            Value::Currency(-12345),
            Value::Date(45_000.5),
            Value::from_decimal_parts(-79_228_162_514_264_337_593_543_950_335, 7).unwrap(),
        ] {
            let encoded = Variant::from_value(&value).unwrap();
            assert_eq!(encoded.into_value().unwrap(), value);
        }
    }

    #[test]
    fn preserves_odd_byte_bstr_values_and_typed_array_elements() {
        for bytes in [vec![b'A'], vec![b'A', 0, b'C']] {
            let value = Value::from_string_bytes(bytes);
            assert_eq!(
                Variant::from_value(&value).unwrap().into_value().unwrap(),
                value
            );
            let array =
                VbaArray::from_typed_automation_values(8, vec![(-1, -1)], vec![value.clone()])
                    .unwrap();
            let result = Variant::from_value(&Value::Array(Box::new(array)))
                .unwrap()
                .into_value()
                .unwrap();
            let Value::Array(result) = result else {
                panic!("expected an Automation array")
            };
            assert_eq!(result.value_at(&[-1]), Some(value));
        }
    }

    #[test]
    fn widens_additional_automation_integer_types_without_losing_precision() {
        let cases = [
            (VT_I1, VARIANT_0_0_0 { cVal: i8::MIN }, Value::Integer(-128)),
            (
                VT_UI2,
                VARIANT_0_0_0 { uiVal: u16::MAX },
                Value::Long(65_535),
            ),
            (
                VT_INT,
                VARIANT_0_0_0 { intVal: i32::MIN },
                Value::Long(i32::MIN),
            ),
            (
                VT_UI4,
                VARIANT_0_0_0 { ulVal: u32::MAX },
                Value::LongLong(i64::from(u32::MAX)),
            ),
            (
                VT_UINT,
                VARIANT_0_0_0 { uintVal: u32::MAX },
                Value::LongLong(i64::from(u32::MAX)),
            ),
            (
                VT_UI8,
                VARIANT_0_0_0 { ullVal: u64::MAX },
                Value::from_decimal_parts(i128::from(u64::MAX), 0).unwrap(),
            ),
        ];
        for (kind, payload, expected) in cases {
            assert_eq!(
                Variant::from_parts(kind, payload).into_value().unwrap(),
                expected
            );
        }
    }

    #[test]
    fn reads_plain_numeric_array_using_outer_variant_type() {
        use windows::Win32::System::{
            Com::{FADF_BSTR, FADF_HAVEVARTYPE},
            Ole::{SafeArrayAllocData, SafeArrayAllocDescriptor},
        };

        let pointer = unsafe { SafeArrayAllocDescriptor(1) }.unwrap();
        let array = Variant::from_parts(
            VARENUM(VT_ARRAY.0 | VT_I4.0),
            VARIANT_0_0_0 { parray: pointer },
        );
        unsafe {
            (*pointer).cbElements = std::mem::size_of::<i32>() as u32;
            (*pointer).rgsabound[0] = SAFEARRAYBOUND { cElements: 2, lLbound: -2 };
            let mut budget = ArrayBudget::default();
            let error = Variant::read_array(pointer, VT_I4, 0, &mut budget).unwrap_err();
            assert_eq!(error.number, 13);
            SafeArrayAllocData(pointer).unwrap();
            for (index, value) in [(-2, 17_i32), (-1, -42)] {
                SafeArrayPutElement(pointer, &index, (&raw const value).cast()).unwrap();
            }
            let mut budget = ArrayBudget::default();
            let error = Variant::read_array(pointer, VT_R8, 0, &mut budget).unwrap_err();
            assert_eq!(error.number, 13);
        }
        let Value::Array(values) = array.into_value().unwrap() else {
            panic!("expected a typed Automation array");
        };
        assert_eq!(values.bounds(), &[(-2, -1)]);
        assert_eq!(values.element_type_code(), VT_I4.0 as i16);
        assert_eq!(values.value_at(&[-2]), Some(Value::Long(17)));
        assert_eq!(values.value_at(&[-1]), Some(Value::Long(-42)));
        assert!(!plain_array_element(VT_BSTR, 0));
        assert!(!plain_array_element(VT_I4, FADF_BSTR.0));
        assert!(!plain_array_element(VT_I4, FADF_HAVEVARTYPE.0));
    }

    #[test]
    fn rewrites_widened_arrays_at_their_declared_automation_width() {
        for (wire, value) in [
            (VT_I1, Value::Integer(-128)),
            (VT_UI2, Value::Long(65_535)),
            (VT_INT, Value::Long(i32::MIN)),
            (VT_UI4, Value::LongLong(i64::from(u32::MAX))),
            (VT_UINT, Value::LongLong(77)),
            (VT_UI8, Value::from_decimal_parts(i128::from(u64::MAX), 0).unwrap()),
            (VT_DECIMAL, Value::from_decimal_parts(-1234567, 4).unwrap()),
            (VT_ERROR, Value::Error(2042)),
            (VT_UNKNOWN, Value::Nothing),
        ] {
            let (_, subtype) = incoming_array_element(wire).unwrap();
            let array = VbaArray::from_typed_automation_values(
                subtype.0 as i16, vec![(-2, -1), (5, 5)], vec![value.clone(), value],
            ).unwrap();
            let encoded = Variant::from_array(&array, wire, 0, &mut ArrayBudget::default()).unwrap();
            assert_eq!(unsafe { encoded.0.Anonymous.Anonymous.vt }, VARENUM(VT_ARRAY.0 | wire.0));
            assert_eq!(encoded.into_value().unwrap(), Value::Array(Box::new(array)));
        }
        let invalid = VbaArray::from_typed_automation_values(
            VT_I4.0 as i16, vec![(1, 2)], vec![Value::Long(42), Value::Long(-1)],
        ).unwrap();
        for (wire, number) in [(VT_UI2, 6), (VT_UINT, 13)] {
            let result = Variant::from_array(&invalid, wire, 0, &mut ArrayBudget::default());
            assert!(matches!(result, Err(error) if error.number == number));
        }
    }

    #[test]
    fn reads_extended_typed_arrays_with_original_bounds() {
        fn round_trip<T>(kind: VARENUM, item: T) -> VbaArray {
            let bounds = SAFEARRAYBOUND {
                cElements: 1,
                lLbound: -3,
            };
            let pointer = unsafe { SafeArrayCreate(kind, 1, &bounds) };
            assert!(!pointer.is_null());
            let array = Variant::from_parts(
                VARENUM(VT_ARRAY.0 | kind.0),
                VARIANT_0_0_0 { parray: pointer },
            );
            unsafe { SafeArrayPutElement(pointer, &-3, (&raw const item).cast()) }.unwrap();
            let Value::Array(result) = array.into_value().unwrap() else {
                panic!("expected an Automation array");
            };
            assert_eq!(result.bounds(), &[(-3, -3)]);
            *result
        }
        let unsigned = round_trip(VT_UI2, u16::MAX);
        assert_eq!(unsigned.element_type_code(), VT_I4.0 as i16);
        assert_eq!(unsigned.value_at(&[-3]), Some(Value::Long(65_535)));

        let unsigned = round_trip(VT_UI8, u64::MAX);
        assert_eq!(unsigned.element_type_code(), VT_VARIANT.0 as i16);
        assert_eq!(
            unsigned.value_at(&[-3]),
            Value::from_decimal_parts(i128::from(u64::MAX), 0)
        );

        let decimal = DECIMAL {
            Anonymous1: DECIMAL_0 {
                Anonymous: DECIMAL_0_0 {
                    scale: 4,
                    sign: 0x80,
                },
            },
            Anonymous2: DECIMAL_1 {
                Lo64: 9_007_199_254_740_993,
            },
            ..Default::default()
        };
        let decimals = round_trip(VT_DECIMAL, decimal);
        assert_eq!(decimals.element_type_code(), VT_VARIANT.0 as i16);
        assert_eq!(
            decimals.value_at(&[-3]),
            Value::from_decimal_parts(-9_007_199_254_740_993, 4)
        );

        for (scode, expected) in [
            (0x800a_07fa_u32 as i32, Value::Error(2042)),
            (2007, Value::Error(2007)),
            (DISP_E_PARAMNOTFOUND.0, Value::Missing),
        ] {
            let errors = round_trip(VT_ERROR, scode);
            assert_eq!(errors.element_type_code(), VT_VARIANT.0 as i16);
            assert_eq!(errors.value_at(&[-3]), Some(expected));
        }
    }

    #[test]
    fn exchanges_currency_date_and_decimal_with_native_dictionary() {
        let mut objects = Objects::default();
        let Value::Object(handle) = objects.create("Scripting.Dictionary").unwrap() else {
            panic!("Dictionary did not return an object");
        };
        for (key, value) in [
            ("currency", Value::Currency(123_456_789)),
            ("date", Value::Date(42_000.75)),
            (
                "decimal",
                Value::from_decimal_parts(-9_007_199_254_740_993, 4).unwrap(),
            ),
        ] {
            let key = Value::Text(key.into());
            objects
                .member(handle, "add", &[key.clone(), value.clone()])
                .unwrap();
            assert_eq!(objects.member(handle, "item", &[key]).unwrap(), Some(value));
        }
    }

    #[test]
    fn enumerates_native_dictionary_keys() {
        let mut objects = Objects::default();
        let Value::Object(handle) = objects.create("Scripting.Dictionary").unwrap() else {
            panic!("Dictionary did not return an object");
        };
        assert_eq!(objects.collection_items(handle).unwrap(), Some(Vec::new()));
        let keys = [Value::Text("数量".into()), Value::Integer(42)];
        for key in &keys {
            objects
                .member(handle, "add", &[key.clone(), Value::Empty])
                .unwrap();
        }
        assert_eq!(objects.collection_items(handle).unwrap().unwrap(), keys);
    }
}
