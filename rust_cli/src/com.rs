//! Minimal late-bound COM/IDispatch automation helpers.
//!
//! This module implements just enough of the classic "IDispatch late binding"
//! pattern (the same mechanism `win32com.client` uses under the hood on the
//! Python side) so the Rust CLI can drive Microsoft Excel directly: create or
//! attach to an `Excel.Application`, read/write properties, and call methods
//! with positional or named arguments.

use std::ptr;

use anyhow::{Context, Result, bail};
use windows::Win32::Foundation::DISP_E_PARAMNOTFOUND;
use windows::Win32::System::Com::{
    CLSCTX_LOCAL_SERVER, CLSIDFromProgID, CoCreateInstance, CoInitializeEx, CoUninitialize,
    COINIT_APARTMENTTHREADED, DISPATCH_FLAGS, DISPATCH_METHOD, DISPATCH_PROPERTYGET,
    DISPATCH_PROPERTYPUT, DISPPARAMS, EXCEPINFO, IDispatch,
};
use windows::Win32::System::Ole::GetActiveObject;
use windows::Win32::System::Variant::{VARIANT, VARIANT_0, VARIANT_0_0, VARIANT_0_0_0, VT_ERROR};
use windows::core::{BSTR, GUID, HSTRING, Interface, PCWSTR};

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

/// Creates a brand-new out-of-process COM server for `prog_id` (e.g. `Excel.Application`).
pub fn create_instance(prog_id: &str) -> Result<IDispatch> {
    unsafe {
        let clsid = CLSIDFromProgID(&HSTRING::from(prog_id))
            .with_context(|| format!("Unknown ProgID: {prog_id}"))?;
        let dispatch: IDispatch = CoCreateInstance(&clsid, None, CLSCTX_LOCAL_SERVER)
            .with_context(|| format!("Failed to create COM instance for {prog_id}"))?;
        Ok(dispatch)
    }
}

/// Attaches to an already-running instance of `prog_id`, if any (equivalent to
/// `win32com.client.GetActiveObject`).
pub fn get_active_object(prog_id: &str) -> Option<IDispatch> {
    unsafe {
        let clsid = CLSIDFromProgID(&HSTRING::from(prog_id)).ok()?;
        let mut unknown = None;
        GetActiveObject(&clsid, None, &mut unknown).ok()?;
        unknown?.cast::<IDispatch>().ok()
    }
}

fn get_ids(dispatch: &IDispatch, names: &[&str]) -> Result<Vec<i32>> {
    let wide: Vec<HSTRING> = names.iter().map(|name| HSTRING::from(*name)).collect();
    let pointers: Vec<PCWSTR> = wide.iter().map(|value| PCWSTR(value.as_ptr())).collect();
    let mut ids = vec![0i32; names.len()];
    unsafe {
        dispatch
            .GetIDsOfNames(
                &GUID::zeroed(),
                pointers.as_ptr(),
                pointers.len() as u32,
                LOCALE_NEUTRAL,
                ids.as_mut_ptr(),
            )
            .with_context(|| format!("Unknown member(s): {}", names.join(", ")))?;
    }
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
    let mut params = DISPPARAMS {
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

    let mut result = VARIANT::default();
    let mut excep = EXCEPINFO::default();
    let mut arg_error = 0u32;

    let outcome = unsafe {
        dispatch.Invoke(
            dispid_member,
            &GUID::zeroed(),
            LOCALE_NEUTRAL,
            flags,
            &mut params,
            Some(&mut result),
            Some(&mut excep),
            Some(&mut arg_error),
        )
    };

    if let Err(error) = outcome {
        if let Some(description) = describe_exception(&excep) {
            bail!("COM call failed: {description}");
        }
        return Err(error).context("COM Invoke failed");
    }

    Ok(result)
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

pub fn var_missing() -> VARIANT {
    VARIANT {
        Anonymous: VARIANT_0 {
            Anonymous: std::mem::ManuallyDrop::new(VARIANT_0_0 {
                vt: VT_ERROR,
                wReserved1: 0,
                wReserved2: 0,
                wReserved3: 0,
                Anonymous: VARIANT_0_0_0 {
                    scode: DISP_E_PARAMNOTFOUND.0,
                },
            }),
        },
    }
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
