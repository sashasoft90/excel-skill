//! Minimal late-bound COM/IDispatch automation helpers.
//!
//! This module implements just enough of the classic "IDispatch late binding"
//! pattern (the same mechanism `win32com.client` uses under the hood on the
//! Python side) so the Rust CLI can drive Microsoft Excel directly: create or
//! attach to an `Excel.Application`, read/write properties, and call methods
//! with positional or named arguments.

use std::ptr;
use std::sync::atomic::{AtomicBool, Ordering};
use std::thread;
use std::time::Duration;

use anyhow::{Context, Result, anyhow};
use windows::Win32::Foundation::DISP_E_EXCEPTION;
use windows::Win32::System::Com::{
    CLSCTX_LOCAL_SERVER, CLSIDFromProgID, COINIT_APARTMENTTHREADED, CoCreateInstance,
    CoInitializeEx, CoTaskMemFree, CoUninitialize, CreateBindCtx, DISPATCH_FLAGS, DISPATCH_METHOD,
    DISPATCH_PROPERTYGET, DISPATCH_PROPERTYPUT, DISPPARAMS, EXCEPINFO, GetRunningObjectTable,
    IDispatch, IMoniker,
};
use windows::Win32::System::Variant::VARIANT;
use windows::core::{BSTR, GUID, HSTRING, Interface, PCWSTR};

use crate::busy::{self, ExcelBusy};

/// Well-known DISPID used to mark the value argument of a property-put call.
const DISPID_PROPERTY_PUT: i32 = -3;
const LOCALE_NEUTRAL: u32 = 0;

/// RAII guard around `CoInitializeEx` / `CoUninitialize` for the current thread.
pub struct ComGuard;

impl ComGuard {
    pub fn init() -> Result<Self> {
        unsafe {
            CoInitializeEx(None, COINIT_APARTMENTTHREADED)
                .ok()
                .context("Failed to initialize COM")?;
        }
        Ok(Self)
    }
}

impl Drop for ComGuard {
    fn drop(&mut self) {
        unsafe { CoUninitialize() };
    }
}

/// Makes a call again while Excel is busy; see [`busy`].
fn patiently<T>(
    call: impl FnMut() -> windows::core::Result<T>,
) -> Result<windows::core::Result<T>, ExcelBusy> {
    patiently_by(|error: &windows::core::Error| error.code().0 as u32, call)
}

fn patiently_by<T, E>(
    code: impl Fn(&E) -> u32,
    call: impl FnMut() -> Result<T, E>,
) -> Result<Result<T, E>, ExcelBusy> {
    static HAS_GIVEN_UP: AtomicBool = AtomicBool::new(false);
    let patience = if HAS_GIVEN_UP.load(Ordering::Relaxed) {
        busy::LAST_PATIENCE
    } else {
        busy::PATIENCE
    };

    let mut has_told = false;
    let sleep = |pause: Duration| {
        // The first moments are normal while Excel starts.
        if pause >= Duration::from_secs(1) && !has_told {
            eprintln!(
                "Excel is busy, trying again for up to {} seconds. Close any open dialog in \
                 Excel and finish editing the cell.",
                patience.as_secs()
            );
            has_told = true;
        }
        thread::sleep(pause);
    };
    let outcome = busy::retry(patience, sleep, code, call);
    if outcome.is_err() {
        HAS_GIVEN_UP.store(true, Ordering::Relaxed);
    }
    outcome
}

/// Creates a brand-new out-of-process COM server for `prog_id` (e.g. `Excel.Application`).
pub fn create_instance(prog_id: &str) -> Result<IDispatch> {
    unsafe {
        let clsid = CLSIDFromProgID(&HSTRING::from(prog_id))
            .with_context(|| format!("Unknown ProgID: {prog_id}"))?;
        let dispatch: IDispatch =
            patiently(|| CoCreateInstance(&clsid, None, CLSCTX_LOCAL_SERVER))?
                .with_context(|| format!("Failed to create COM instance for {prog_id}"))?;
        Ok(dispatch)
    }
}

/// Finds an object in the Running Object Table whose display name `accepts` likes.
///
/// Excel registers every open workbook in the ROT under its full path — that is the
/// mechanism behind VBA's `GetObject("C:\...\book.xlsm")`. Enumerating the table is
/// what makes "write into the copy the user already has open" reliable:
/// `GetActiveObject` returns whichever instance registered itself first, so with
/// more than one Excel running — including stray hidden ones left by crashed
/// automation — the workbook is silently missed.
pub fn find_running_object(accepts: impl Fn(&str) -> bool) -> Result<Option<IDispatch>> {
    unsafe {
        let table = GetRunningObjectTable(0).context("Failed to open the Running Object Table")?;
        let bind_context = CreateBindCtx(0).context("Failed to create a COM bind context")?;
        let monikers = table
            .EnumRunning()
            .context("Failed to enumerate the Running Object Table")?;

        loop {
            let mut entry: [Option<IMoniker>; 1] = [None];
            let mut fetched = 0u32;

            // Next reports S_FALSE once the table runs out, so the count decides.
            if monikers.Next(&mut entry, Some(&mut fetched)).is_err() || fetched == 0 {
                return Ok(None);
            }
            let Some(moniker) = entry[0].take() else {
                continue;
            };

            let Ok(display_name) = moniker.GetDisplayName(&bind_context, None) else {
                continue;
            };
            let name = display_name.to_string();
            CoTaskMemFree(Some(display_name.as_ptr() as *const _));

            if name.is_ok_and(|name| accepts(&name))
                && let Ok(object) = table.GetObject(&moniker)
                && let Ok(dispatch) = object.cast::<IDispatch>()
            {
                return Ok(Some(dispatch));
            }
        }
    }
}

fn get_ids(dispatch: &IDispatch, names: &[&str]) -> Result<Vec<i32>> {
    let wide: Vec<HSTRING> = names.iter().map(|name| HSTRING::from(*name)).collect();
    let pointers: Vec<PCWSTR> = wide.iter().map(|value| PCWSTR(value.as_ptr())).collect();
    let mut ids = vec![0i32; names.len()];
    patiently(|| unsafe {
        dispatch.GetIDsOfNames(
            &GUID::zeroed(),
            pointers.as_ptr(),
            pointers.len() as u32,
            LOCALE_NEUTRAL,
            ids.as_mut_ptr(),
        )
    })?
    .with_context(|| format!("Unknown member(s): {}", names.join(", ")))?;
    Ok(ids)
}

fn describe_exception(excep: &EXCEPINFO) -> Option<String> {
    let description = excep.bstrDescription.to_string();
    if description.is_empty() {
        None
    } else {
        Some(description)
    }
}

fn invoke_raw(
    dispatch: &IDispatch,
    dispid_member: i32,
    flags: DISPATCH_FLAGS,
    mut args: Vec<VARIANT>,
    mut named_dispids: Vec<i32>,
) -> Result<VARIANT> {
    // `params` only points at the argument buffers; Invoke takes it as const.
    let params = DISPPARAMS {
        rgvarg: if args.is_empty() {
            ptr::null_mut()
        } else {
            args.as_mut_ptr()
        },
        rgdispidNamedArgs: if named_dispids.is_empty() {
            ptr::null_mut()
        } else {
            named_dispids.as_mut_ptr()
        },
        cArgs: args.len() as u32,
        cNamedArgs: named_dispids.len() as u32,
    };

    // When Excel throws, the code of the reason is inside the exception.
    let code = |(error, excep): &(windows::core::Error, EXCEPINFO)| {
        if error.code() == DISP_E_EXCEPTION {
            excep.scode as u32
        } else {
            error.code().0 as u32
        }
    };
    let outcome = patiently_by(code, || {
        let mut result = VARIANT::default();
        let mut excep = EXCEPINFO::default();
        let mut arg_error = 0u32;
        let outcome = unsafe {
            dispatch.Invoke(
                dispid_member,
                &GUID::zeroed(),
                LOCALE_NEUTRAL,
                flags,
                &params,
                Some(&mut result),
                Some(&mut excep),
                Some(&mut arg_error),
            )
        };
        match outcome {
            Ok(()) => Ok(result),
            Err(error) => Err((error, excep)),
        }
    })?;

    outcome.map_err(|(error, excep)| match describe_exception(&excep) {
        Some(description) => anyhow!("COM call failed: {description}"),
        None => anyhow::Error::new(error).context("COM Invoke failed"),
    })
}

/// Reads a property with no arguments (`object.Name`).
pub fn get_property(dispatch: &IDispatch, name: &str) -> Result<VARIANT> {
    let ids = get_ids(dispatch, &[name])?;
    invoke_raw(
        dispatch,
        ids[0],
        DISPATCH_FLAGS(DISPATCH_METHOD.0 | DISPATCH_PROPERTYGET.0),
        Vec::new(),
        Vec::new(),
    )
}

/// Reads a property that the object may not implement at all, the equivalent of
/// `getattr(obj, name, None)`. Returns `Ok(None)` when the member does not
/// exist; a member that exists but fails to evaluate still returns `Err`.
pub fn get_property_opt(dispatch: &IDispatch, name: &str) -> Result<Option<VARIANT>> {
    let ids = match get_ids(dispatch, &[name]) {
        Ok(ids) => ids,
        // A busy Excel has not said that there is no such member.
        Err(error) if error.is::<ExcelBusy>() => return Err(error),
        Err(_) => return Ok(None),
    };
    invoke_raw(
        dispatch,
        ids[0],
        DISPATCH_FLAGS(DISPATCH_METHOD.0 | DISPATCH_PROPERTYGET.0),
        Vec::new(),
        Vec::new(),
    )
    .map(Some)
}

/// Reads an indexed/default property or method result (`object.Item(i)`).
pub fn call_get(dispatch: &IDispatch, name: &str, args: Vec<VARIANT>) -> Result<VARIANT> {
    let ids = get_ids(dispatch, &[name])?;
    let mut reversed = args;
    reversed.reverse();
    invoke_raw(
        dispatch,
        ids[0],
        DISPATCH_FLAGS(DISPATCH_METHOD.0 | DISPATCH_PROPERTYGET.0),
        reversed,
        Vec::new(),
    )
}

/// Sets a property (`object.Name = value`).
pub fn put_property(dispatch: &IDispatch, name: &str, value: VARIANT) -> Result<()> {
    let ids = get_ids(dispatch, &[name])?;
    invoke_raw(
        dispatch,
        ids[0],
        DISPATCH_PROPERTYPUT,
        vec![value],
        vec![DISPID_PROPERTY_PUT],
    )?;
    Ok(())
}

/// Calls a method with positional arguments in call-site order.
pub fn call_method(dispatch: &IDispatch, name: &str, args: Vec<VARIANT>) -> Result<VARIANT> {
    let ids = get_ids(dispatch, &[name])?;
    let mut reversed = args;
    reversed.reverse();
    invoke_raw(dispatch, ids[0], DISPATCH_METHOD, reversed, Vec::new())
}

/// Calls a method with leading positional arguments and named optional ones
/// (`Workbooks.Open(path, ReadOnly:=True, AddToMru:=False)`).
///
/// Prefer this over [`call_method`] for the Excel object model: methods like
/// `Workbooks.Open` have a dozen optional parameters, so addressing them by name
/// avoids counting placeholders and stays correct if the order changes. Required
/// parameters stay positional — Excel rejects `Filename` passed by name.
///
/// `DISPPARAMS` wants the named argument values first, paired index-wise with
/// `rgdispidNamedArgs`, and the positional ones after them in reverse order.
pub fn call_method_with_args(
    dispatch: &IDispatch,
    name: &str,
    positional: Vec<VARIANT>,
    named: Vec<(&str, VARIANT)>,
) -> Result<VARIANT> {
    let mut members = Vec::with_capacity(named.len() + 1);
    members.push(name);
    members.extend(named.iter().map(|(arg_name, _)| *arg_name));

    let ids = get_ids(dispatch, &members)?;

    let mut values: Vec<VARIANT> = named.into_iter().map(|(_, value)| value).collect();
    values.extend(positional.into_iter().rev());

    invoke_raw(dispatch, ids[0], DISPATCH_METHOD, values, ids[1..].to_vec())
}

pub fn var_str(value: &str) -> VARIANT {
    VARIANT::from(value)
}

pub fn var_i32(value: i32) -> VARIANT {
    VARIANT::from(value)
}

pub fn var_bool(value: bool) -> VARIANT {
    VARIANT::from(value)
}

pub fn var_dispatch(value: IDispatch) -> VARIANT {
    VARIANT::from(value)
}

pub fn to_dispatch(value: &VARIANT) -> Result<IDispatch> {
    IDispatch::try_from(value).context("Expected a COM object result")
}

pub fn to_string(value: &VARIANT) -> Result<String> {
    Ok(BSTR::try_from(value)
        .context("Expected a string result")?
        .to_string())
}

pub fn to_i32(value: &VARIANT) -> Result<i32> {
    i32::try_from(value).context("Expected a numeric result")
}
