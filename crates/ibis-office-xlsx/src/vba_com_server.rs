// SPDX-License-Identifier: AGPL-3.0-only

//! Opt-in, read-only Automation for a single workbook selected at startup.

use std::{
    ffi::c_void, fs::File, io::Read, os::windows::ffi::OsStrExt, path::Path, time::Duration,
};

use ibis_doc_model::{CellValue, Presentation, sheet_calc::sheet_of_slide};
use ibis_vba::Value;
use windows::{
    Win32::{
        Foundation::{
            CLASS_E_NOAGGREGATION, DISP_E_BADINDEX, DISP_E_BADPARAMCOUNT, DISP_E_MEMBERNOTFOUND,
            DISP_E_NONAMEDARGS, DISP_E_TYPEMISMATCH, DISP_E_UNKNOWNINTERFACE, DISP_E_UNKNOWNNAME,
            E_FAIL, E_POINTER,
        },
        System::{
            Com::{
                CLSCTX_LOCAL_SERVER, CoCreateInstance, CoDisconnectObject, CoRegisterClassObject,
                CoRevokeClassObject, CreateFileMoniker, DISPATCH_FLAGS, DISPATCH_METHOD,
                DISPPARAMS, EXCEPINFO, GetRunningObjectTable, IClassFactory, IClassFactory_Impl,
                IDispatch, IDispatch_Impl, IRunningObjectTable, ITypeInfo, REGCLS_MULTI_SEPARATE,
                ROTFLAGS_REGISTRATIONKEEPSALIVE,
            },
            Ole::{ACTIVEOBJECT_STRONG, GetActiveObject, RegisterActiveObject, RevokeActiveObject},
            Variant::{VARIANT, VT_I2, VT_I4, VT_I8, VT_R4, VT_R8, VT_UI1},
        },
        UI::WindowsAndMessaging::{DispatchMessageW, MSG, PM_REMOVE, PeekMessageW, WM_QUIT},
    },
    core::{BOOL, Error, GUID, IUnknown, Interface, PCWSTR, Ref, implement},
};

use crate::vba_com::{Apartment, Variant, invoke};

const WORKBOOK_CLASS: GUID = GUID::from_u128(0x4c967491_ac81_4d72_a59c_e5b85d9e1319);
const READ_CELL: i32 = 1;
const MAX_FILE_BYTES: u64 = 64 * 1024 * 1024;

#[implement(IClassFactory)]
struct WorkbookFactory(IDispatch);

impl IClassFactory_Impl for WorkbookFactory_Impl {
    fn CreateInstance(
        &self,
        outer: Ref<IUnknown>,
        iid: *const GUID,
        object: *mut *mut c_void,
    ) -> windows::core::Result<()> {
        if object.is_null() {
            return Err(E_POINTER.into());
        }
        // COM expects a null output on failure and a retained interface on success.
        unsafe { object.write(std::ptr::null_mut()) };
        if !outer.is_null() {
            return Err(CLASS_E_NOAGGREGATION.into());
        }
        if iid.is_null() {
            return Err(E_POINTER.into());
        }
        unsafe { self.0.query(iid, object).ok() }
    }

    fn LockServer(&self, _: BOOL) -> windows::core::Result<()> {
        // The publisher owns the lifetime. COM clients cannot stop the server.
        Ok(())
    }
}

struct ClassRegistration(u32);

impl ClassRegistration {
    fn new(object: &IDispatch) -> windows::core::Result<Self> {
        let factory: IClassFactory = WorkbookFactory(object.clone()).into();
        // The running COM class table is scoped to this server's lifetime.
        // No CLSID, ProgID or LocalServer32 registry entry is written.
        unsafe {
            CoRegisterClassObject(
                &WORKBOOK_CLASS,
                &factory,
                CLSCTX_LOCAL_SERVER,
                REGCLS_MULTI_SEPARATE,
            )
            .map(Self)
        }
    }
}

impl Drop for ClassRegistration {
    fn drop(&mut self) {
        unsafe {
            let _ = CoRevokeClassObject(self.0);
        }
    }
}

#[implement(IDispatch)]
struct WorkbookView(Presentation);

impl IDispatch_Impl for WorkbookView_Impl {
    fn GetTypeInfoCount(&self) -> windows::core::Result<u32> {
        Ok(0)
    }

    fn GetTypeInfo(&self, _: u32, _: u32) -> windows::core::Result<ITypeInfo> {
        Err(DISP_E_BADINDEX.into())
    }

    fn GetIDsOfNames(
        &self,
        riid: *const GUID,
        names: *const PCWSTR,
        count: u32,
        _: u32,
        ids: *mut i32,
    ) -> windows::core::Result<()> {
        check_interface(riid)?;
        if count == 0 || names.is_null() || ids.is_null() {
            return Err(E_POINTER.into());
        }
        // Automation owns the input name and output ID arrays for this call.
        for offset in 0..count as usize {
            unsafe { ids.add(offset).write(-1) };
        }
        let name = unsafe { names.read() };
        if name.is_null() || !unsafe { name.to_string()? }.eq_ignore_ascii_case("ReadCell") {
            return Err(DISP_E_UNKNOWNNAME.into());
        }
        unsafe { ids.write(READ_CELL) };
        if count != 1 {
            return Err(DISP_E_UNKNOWNNAME.into());
        }
        Ok(())
    }

    fn Invoke(
        &self,
        member: i32,
        riid: *const GUID,
        _: u32,
        flags: DISPATCH_FLAGS,
        parameters: *const DISPPARAMS,
        result: *mut VARIANT,
        _: *mut EXCEPINFO,
        argument_error: *mut u32,
    ) -> windows::core::Result<()> {
        check_interface(riid)?;
        if member != READ_CELL || flags.0 & DISPATCH_METHOD.0 == 0 {
            return Err(DISP_E_MEMBERNOTFOUND.into());
        }
        let parameters = unsafe { parameters.as_ref() }.ok_or(E_POINTER)?;
        if parameters.cNamedArgs != 0 {
            return Err(DISP_E_NONAMEDARGS.into());
        }
        if parameters.cArgs != 3 {
            return Err(DISP_E_BADPARAMCOUNT.into());
        }
        if parameters.rgvarg.is_null() {
            return Err(E_POINTER.into());
        }
        // IDispatch passes positional arguments in reverse order.
        let arguments = unsafe { std::slice::from_raw_parts(parameters.rgvarg, 3) };
        let index = |position, maximum| {
            let result = one_based_index(&arguments[position], maximum);
            if matches!(&result, Err(error) if error.code() == DISP_E_TYPEMISMATCH)
                && !argument_error.is_null()
            {
                unsafe { argument_error.write(position as u32) };
            }
            result
        };
        let value = self.read_cell(index(2, u32::MAX)?, index(1, 1_048_576)?, index(0, 16_384)?)?;
        if !result.is_null() {
            let value = Variant::from_value(&value).map_err(|e| Error::new(E_FAIL, e.message))?;
            unsafe { result.write(value.into_raw()) };
        }
        Ok(())
    }
}

impl WorkbookView {
    fn read_cell(&self, sheet: u32, row: u32, column: u32) -> windows::core::Result<Value> {
        let sheet = self
            .0
            .slides
            .iter()
            .filter_map(sheet_of_slide)
            .nth(sheet as usize)
            .ok_or(DISP_E_BADINDEX)?;
        Ok(match sheet.cell(row, column).map(|cell| &cell.value) {
            None | Some(CellValue::Empty) => Value::Empty,
            Some(CellValue::Number(number)) => Value::Double(*number),
            Some(CellValue::Text(text)) => Value::Text(text.clone()),
            Some(CellValue::Bool(value)) => Value::Boolean(*value),
            Some(CellValue::Error(error)) => return Err(Error::new(E_FAIL, error.to_string())),
        })
    }
}

fn check_interface(riid: *const GUID) -> windows::core::Result<()> {
    let riid = unsafe { riid.as_ref() }.ok_or(E_POINTER)?;
    if *riid != GUID::zeroed() {
        return Err(DISP_E_UNKNOWNINTERFACE.into());
    }
    Ok(())
}

fn one_based_index(argument: &VARIANT, maximum: u32) -> windows::core::Result<u32> {
    // Check the VARIANT tag before reading a union field. BYREF arguments are rejected.
    let value = unsafe {
        let argument = &argument.Anonymous.Anonymous;
        match argument.vt {
            VT_UI1 => f64::from(argument.Anonymous.bVal),
            VT_I2 => f64::from(argument.Anonymous.iVal),
            VT_I4 => f64::from(argument.Anonymous.lVal),
            VT_I8 => argument.Anonymous.llVal as f64,
            VT_R4 => f64::from(argument.Anonymous.fltVal),
            VT_R8 => argument.Anonymous.dblVal,
            _ => return Err(DISP_E_TYPEMISMATCH.into()),
        }
    };
    if !(1.0..=f64::from(maximum)).contains(&value) || value.fract() != 0.0 {
        return Err(DISP_E_BADINDEX.into());
    }
    Ok(value as u32 - 1)
}

struct Registration {
    cookie: u32,
    object: IDispatch,
    workbook_entry: Option<(IRunningObjectTable, u32)>,
    class: Option<ClassRegistration>,
}

impl Registration {
    fn new(book: Presentation, endpoint: &Path) -> windows::core::Result<Self> {
        let object: IDispatch = WorkbookView(book).into();
        let mut cookie = 0;
        // Keep the ROT entry available between clients. Drop revokes the registration.
        unsafe {
            RegisterActiveObject(&object, &WORKBOOK_CLASS, ACTIVEOBJECT_STRONG, &mut cookie)?
        };
        let mut registration = Self {
            cookie,
            object,
            workbook_entry: None,
            class: None,
        };
        let endpoint: Vec<_> = endpoint.as_os_str().encode_wide().chain([0]).collect();
        // Register a separate endpoint so the ordinary workbook moniker
        // stays available to applications that open the file normally.
        let (table, entry) = unsafe {
            let table = GetRunningObjectTable(0)?;
            let moniker = CreateFileMoniker(PCWSTR(endpoint.as_ptr()))?;
            let entry = table.Register(
                ROTFLAGS_REGISTRATIONKEEPSALIVE,
                &registration.object,
                &moniker,
            )?;
            (table, entry)
        };
        registration.workbook_entry = Some((table, entry));
        registration.class = Some(ClassRegistration::new(&registration.object)?);
        Ok(registration)
    }
}

impl Drop for Registration {
    fn drop(&mut self) {
        drop(self.class.take());
        unsafe {
            if let Some((table, entry)) = &self.workbook_entry {
                let _ = table.Revoke(*entry);
            }
            let _ = RevokeActiveObject(self.cookie, None);
            let _ = CoDisconnectObject(&self.object, None);
        }
    }
}

/// Serve cached workbook values to local Automation clients until Enter or EOF.
/// The source file is opened read-only and no workbook code runs.
pub fn serve(path: &Path) -> Result<(), Box<dyn std::error::Error>> {
    if path
        .extension()
        .is_some_and(|extension| extension.eq_ignore_ascii_case("ibiscom"))
    {
        return Err("The .ibiscom extension is reserved for the Automation endpoint".into());
    }
    let mut data = Vec::new();
    File::open(path)?
        .take(MAX_FILE_BYTES + 1)
        .read_to_end(&mut data)?;
    if data.len() as u64 > MAX_FILE_BYTES {
        return Err("Workbook is larger than the Automation file limit".into());
    }
    let book = ibis_formats::read_xlsx(&data)?;
    if !book
        .slides
        .iter()
        .any(|slide| sheet_of_slide(slide).is_some())
    {
        return Err("The file has no worksheets".into());
    }
    let _apartment = Apartment::enter()?;
    let endpoint = std::path::absolute(path)?.with_extension("ibiscom");
    let _registration = Registration::new(book, &endpoint)?;
    println!("ibisOffice COM ready. Press Enter to stop.");
    println!("Excel VBA endpoint: {}", endpoint.display());
    println!("Local COM class: {{{WORKBOOK_CLASS:?}}}");
    let (stop, stopped) = std::sync::mpsc::channel();
    std::thread::spawn(move || {
        let _ = std::io::stdin().read_line(&mut String::new());
        let _ = stop.send(());
    });
    loop {
        let mut message = MSG::default();
        while unsafe { PeekMessageW(&mut message, None, 0, 0, PM_REMOVE) }.as_bool() {
            if message.message == WM_QUIT {
                return Ok(());
            }
            unsafe { DispatchMessageW(&message) };
        }
        match stopped.recv_timeout(Duration::from_millis(10)) {
            Ok(()) | Err(std::sync::mpsc::RecvTimeoutError::Disconnected) => return Ok(()),
            Err(std::sync::mpsc::RecvTimeoutError::Timeout) => {}
        }
    }
}

/// Invoke ReadCell on the already-running local workbook object.
pub fn read_active_cell(
    sheet: i32,
    row: i32,
    column: i32,
) -> Result<Value, Box<dyn std::error::Error>> {
    let _apartment = Apartment::enter()?;
    let mut active = None;
    unsafe { GetActiveObject(&WORKBOOK_CLASS, None, &mut active)? };
    let object: IDispatch = active.ok_or_else(|| Error::from(E_POINTER))?.cast()?;
    read_cell(&object, sheet, row, column)
}

/// Activate the running workbook by its own CLSID without consulting a ProgID.
pub fn read_created_cell(
    sheet: i32,
    row: i32,
    column: i32,
) -> Result<Value, Box<dyn std::error::Error>> {
    let _apartment = Apartment::enter()?;
    let object: IDispatch =
        unsafe { CoCreateInstance(&WORKBOOK_CLASS, None, CLSCTX_LOCAL_SERVER)? };
    read_cell(&object, sheet, row, column)
}

fn read_cell(
    object: &IDispatch,
    sheet: i32,
    row: i32,
    column: i32,
) -> Result<Value, Box<dyn std::error::Error>> {
    let arguments = [Value::Long(column), Value::Long(row), Value::Long(sheet)];
    invoke(object, "ReadCell", DISPATCH_METHOD, arguments.iter())
        .map_err(|error| error.message.into())
}

#[cfg(test)]
mod tests {
    use super::*;
    use ibis_doc_model::Document;
    use ibis_formats::{Kind, blank};

    #[test]
    fn binds_the_workbook_alias_until_the_server_revokes_it() {
        use windows::Win32::System::Com::CoGetObject;

        let _apartment = Apartment::enter().unwrap();
        let endpoint =
            std::env::temp_dir().join(format!("ibis-test-{}.ibiscom", std::process::id()));
        let display_name: Vec<_> = endpoint.as_os_str().encode_wide().chain([0]).collect();
        let connect =
            || unsafe { CoGetObject::<_, IDispatch>(PCWSTR(display_name.as_ptr()), None) };
        let registration = Registration::new(blank(Kind::Workbook), &endpoint).unwrap();
        assert_eq!(read_created_cell(1, 1, 1).unwrap(), Value::Empty);
        let object = connect().unwrap();
        let indexes = [Value::Integer(1), Value::Integer(1), Value::Integer(1)];
        assert_eq!(
            invoke(&object, "ReadCell", DISPATCH_METHOD, indexes.iter()).unwrap(),
            Value::Empty
        );
        drop(object);
        drop(registration);
        assert!(connect().is_err());
        assert!(read_created_cell(1, 1, 1).is_err());
    }

    #[test]
    fn dispatch_reads_cell_variants_and_rejects_invalid_arguments() {
        let _apartment = Apartment::enter().unwrap();
        let mut book = Document::new(blank(Kind::Workbook));
        let sheet = book.presentation().slides[0].id;
        crate::vba_host::run_workbook_macro(
            &mut book,
            sheet,
            "Sub Main()\nRange(\"A1\").Value2 = 42\nRange(\"B1\").Value2 = \"数量\"\nRange(\"C1\").Value2 = True\nEnd Sub",
            "Main",
            &[],
        )
        .unwrap();
        let object: IDispatch = WorkbookView(book.presentation().clone()).into();
        let read = |sheet, row, col| {
            let arguments = [col, row, sheet];
            invoke(&object, "readcell", DISPATCH_METHOD, arguments.iter())
        };
        let one = Value::Integer(1);
        for (col, expected) in [
            (1, Value::Double(42.0)),
            (2, Value::Text("数量".into())),
            (3, Value::Boolean(true)),
            (4, Value::Empty),
        ] {
            assert_eq!(
                read(one.clone(), one.clone(), Value::Long(col)).unwrap(),
                expected
            );
        }
        assert!(read(Value::Long(2), one.clone(), one.clone()).is_err());
        assert!(read(one.clone(), one.clone(), Value::Double(1.5)).is_err());
        assert_eq!(
            read(one.clone(), Value::Text("1".into()), one)
                .unwrap_err()
                .number,
            13
        );
        assert!(invoke(&object, "WriteCell", DISPATCH_METHOD, std::iter::empty()).is_err());
    }
}
