// SPDX-License-Identifier: AGPL-3.0-only

//! Native VBA declarations for the system queries whose signatures this host knows.

use ibis_vba::{HostError, Value};

#[link(name = "kernel32")]
unsafe extern "system" {
    fn GetLastError() -> u32;
    fn GetTickCount() -> u32;
    fn GetTickCount64() -> u64;
    fn GetCurrentProcessId() -> u32;
    fn GetCurrentThreadId() -> u32;
    fn GetUserDefaultLCID() -> u32;
    fn GetSystemDefaultLCID() -> u32;
    fn QueryPerformanceCounter(value: *mut i64) -> i32;
    fn QueryPerformanceFrequency(value: *mut i64) -> i32;
}

pub(super) fn invoke(
    library: &str,
    entry: &str,
    arguments: &mut [Value],
    by_ref: &[bool],
) -> Result<(Value, i32), HostError> {
    if !library.eq_ignore_ascii_case("kernel32") && !library.eq_ignore_ascii_case("kernel32.dll") {
        return Err(HostError::new(
            48,
            "This native library is not available to the VBA host",
        ));
    }

    let wrong_signature = || HostError::new(49, "Bad DLL calling convention");
    match entry {
        "GetTickCount"
        | "GetTickCount64"
        | "GetCurrentProcessId"
        | "GetCurrentThreadId"
        | "GetUserDefaultLCID"
        | "GetSystemDefaultLCID" => {
            if !arguments.is_empty() || !by_ref.is_empty() {
                return Err(wrong_signature());
            }
            // These entries take no arguments and return an integer directly.
            let value = unsafe {
                match entry {
                    "GetTickCount" => Value::Long(GetTickCount() as i32),
                    "GetTickCount64" => Value::LongLong(GetTickCount64() as i64),
                    "GetCurrentProcessId" => Value::Long(GetCurrentProcessId() as i32),
                    "GetCurrentThreadId" => Value::Long(GetCurrentThreadId() as i32),
                    "GetUserDefaultLCID" => Value::Long(GetUserDefaultLCID() as i32),
                    _ => Value::Long(GetSystemDefaultLCID() as i32),
                }
            };
            // Capture the calling thread's error before returning control to VBA.
            Ok((value, unsafe { GetLastError() } as i32))
        }
        "QueryPerformanceCounter" | "QueryPerformanceFrequency" => {
            let ([storage @ (Value::LongLong(_) | Value::Currency(_))], [true]) =
                (arguments, by_ref)
            else {
                return Err(wrong_signature());
            };
            let mut counter: i64 = 0;
            // The native function writes one LARGE_INTEGER into local storage.
            let success = unsafe {
                if entry == "QueryPerformanceCounter" {
                    QueryPerformanceCounter(&mut counter)
                } else {
                    QueryPerformanceFrequency(&mut counter)
                }
            };
            let error = unsafe { GetLastError() } as i32;
            if success != 0 {
                *storage = if matches!(storage, Value::Currency(_)) {
                    Value::Currency(counter)
                } else {
                    Value::LongLong(counter)
                };
            }
            Ok((Value::Long(success), error))
        }
        _ => Err(HostError::new(
            453,
            "The native library entry point is not available to VBA",
        )),
    }
}
