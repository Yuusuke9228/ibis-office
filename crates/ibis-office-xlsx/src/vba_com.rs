// SPDX-License-Identifier: AGPL-3.0-only

//! Windows Automation for host-approved VBA objects.

use std::mem::ManuallyDrop;

use ibis_vba::{HostError, ObjectHandle, Value};
use windows::{
    Win32::{
        Foundation::{RPC_E_CHANGED_MODE, VARIANT_BOOL},
        System::{
            Com::{
                CLSCTX_INPROC_SERVER, COINIT_APARTMENTTHREADED, CoCreateInstance, CoInitializeEx,
                CoUninitialize, DISPATCH_FLAGS, DISPATCH_METHOD, DISPATCH_PROPERTYGET,
                DISPATCH_PROPERTYPUT, DISPPARAMS, EXCEPINFO, IDispatch,
            },
            Ole::{DISPID_NEWENUM, DISPID_PROPERTYPUT, IEnumVARIANT},
            Variant::{
                VARENUM, VARIANT, VARIANT_0, VARIANT_0_0, VARIANT_0_0_0, VT_BOOL, VT_BSTR,
                VT_DISPATCH, VT_EMPTY, VT_I2, VT_I4, VT_NULL, VT_R8, VT_UNKNOWN, VariantClear,
            },
        },
    },
    core::{BSTR, GUID, Interface as _, PCWSTR},
};

const DICTIONARY_CLSID: GUID = GUID::from_u128(0xee09b103_97e0_11cf_978f_00a02463e06f);
const COM_OBJECT_BASE: u64 = 1 << 60;
const MAX_OBJECTS: usize = 256;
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

#[derive(Default)]
pub(crate) struct Objects {
    dictionaries: Vec<IDispatch>,
    // Drop native objects before uninitializing the apartment.
    apartment: Option<Apartment>,
}

impl Objects {
    pub(crate) fn create(&mut self, name: &str) -> Result<Value, HostError> {
        if !name.eq_ignore_ascii_case("Scripting.Dictionary") {
            return Err(HostError::new(429, "The COM class is unavailable to VBA"));
        }
        if self.dictionaries.len() >= MAX_OBJECTS {
            return Err(HostError::new(28, "VBA COM object limit exceeded"));
        }
        if self.apartment.is_none() {
            self.apartment =
                Some(Apartment::enter().map_err(|e| HostError::new(429, e.to_string()))?);
        }
        // Use the fixed CLSID for the in-process Dictionary. Workbook input
        // cannot choose a CLSID, ProgID, server, or module path.
        let dispatch = unsafe { CoCreateInstance(&DICTIONARY_CLSID, None, CLSCTX_INPROC_SERVER) }
            .map_err(|error| HostError::new(429, error.to_string()))?;
        let handle = ObjectHandle(COM_OBJECT_BASE + self.dictionaries.len() as u64);
        self.dictionaries.push(dispatch);
        Ok(Value::Object(handle))
    }

    fn get(&self, object: ObjectHandle) -> Option<&IDispatch> {
        let index = usize::try_from(object.0.checked_sub(COM_OBJECT_BASE)?).ok()?;
        self.dictionaries.get(index)
    }

    pub(crate) fn contains(&self, object: ObjectHandle) -> bool {
        self.get(object).is_some()
    }

    pub(crate) fn member(
        &self,
        object: ObjectHandle,
        name: &str,
        arguments: &[Value],
    ) -> Result<Option<Value>, HostError> {
        let Some(dictionary) = self.get(object) else {
            return Ok(None);
        };
        let flags = match name {
            "add" | "exists" | "remove" | "removeall" => DISPATCH_METHOD,
            "item" | "count" | "comparemode" => DISPATCH_PROPERTYGET,
            _ => return Ok(None),
        };
        invoke(dictionary, name, flags, arguments.iter().rev()).map(Some)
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
        if !matches!(name, "item" | "key" | "comparemode") {
            return Err(HostError::new(438, "The COM property cannot be assigned"));
        }
        invoke(
            dictionary,
            name,
            DISPATCH_PROPERTYPUT,
            std::iter::once(value).chain(arguments.iter().rev()),
        )?;
        Ok(())
    }

    pub(crate) fn collection_items(
        &self,
        object: ObjectHandle,
    ) -> Result<Option<Vec<Value>>, HostError> {
        let Some(dictionary) = self.get(object) else {
            return Ok(None);
        };
        let result = invoke_id(
            dictionary,
            DISPID_NEWENUM,
            DISPATCH_METHOD | DISPATCH_PROPERTYGET,
            std::iter::empty(),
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
            let item = item.into_value()?;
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

pub(crate) fn invoke<'a>(
    object: &IDispatch,
    name: &str,
    flags: DISPATCH_FLAGS,
    arguments: impl Iterator<Item = &'a Value>,
) -> Result<Value, HostError> {
    let member_name: Vec<_> = name.encode_utf16().chain([0]).collect();
    let member_name = PCWSTR(member_name.as_ptr());
    let iid = GUID::zeroed();
    let mut member = 0;
    // The UTF-16 name is terminated and remains alive for the call.
    unsafe { object.GetIDsOfNames(&iid, &member_name, 1, 0, &mut member) }
        .map_err(|error| HostError::new(438, error.to_string()))?;

    invoke_id(object, member, flags, arguments)?.into_value()
}

fn invoke_id<'a>(
    object: &IDispatch,
    member: i32,
    flags: DISPATCH_FLAGS,
    arguments: impl Iterator<Item = &'a Value>,
) -> Result<Variant, HostError> {
    let mut arguments = arguments
        .map(Variant::from_value)
        .collect::<Result<Vec<_>, _>>()?;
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
    if flags == DISPATCH_PROPERTYPUT {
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
            0x800A0000..=0x800AFFFF => hresult as u16,
            0x80020005 => 13,  // DISP_E_TYPEMISMATCH
            0x8002000E => 450, // DISP_E_BADPARAMCOUNT
            0x80020003 => 438, // DISP_E_MEMBERNOTFOUND
            _ if exception.wCode != 0 => exception.wCode,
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
        let (vt, value): (VARENUM, VARIANT_0_0_0) = match value {
            Value::Empty => (VT_EMPTY, VARIANT_0_0_0::default()),
            Value::Null => (VT_NULL, VARIANT_0_0_0::default()),
            Value::Integer(value) => (VT_I2, VARIANT_0_0_0 { iVal: *value }),
            Value::Long(value) => (VT_I4, VARIANT_0_0_0 { lVal: *value }),
            Value::Double(value) => (VT_R8, VARIANT_0_0_0 { dblVal: *value }),
            Value::Boolean(value) => (
                VT_BOOL,
                VARIANT_0_0_0 {
                    boolVal: VARIANT_BOOL(-i16::from(*value)),
                },
            ),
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
        Ok(Self(VARIANT {
            Anonymous: VARIANT_0 {
                Anonymous: ManuallyDrop::new(VARIANT_0_0 {
                    vt,
                    Anonymous: value,
                    ..Default::default()
                }),
            },
        }))
    }

    pub(crate) fn into_raw(mut self) -> VARIANT {
        std::mem::take(&mut self.0)
    }

    pub(crate) fn into_value(self) -> Result<Value, HostError> {
        // The discriminant determines which field of the Automation union is valid.
        unsafe {
            let value = &self.0.Anonymous.Anonymous;
            Ok(match value.vt {
                VT_EMPTY => Value::Empty,
                VT_NULL => Value::Null,
                VT_I2 => Value::Integer(value.Anonymous.iVal),
                VT_I4 => Value::Long(value.Anonymous.lVal),
                VT_R8 => Value::Double(value.Anonymous.dblVal),
                VT_BOOL => Value::Boolean(value.Anonymous.boolVal.0 != 0),
                VT_BSTR => Value::Text(value.Anonymous.bstrVal.to_string()),
                _ => return Err(HostError::new(13, "Unsupported COM Automation result type")),
            })
        }
    }
}

impl Drop for Variant {
    fn drop(&mut self) {
        // VariantClear releases the BSTR, interface, or other owned payload.
        let _ = unsafe { VariantClear(&mut self.0) };
    }
}

#[cfg(test)]
mod tests {
    use super::*;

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
