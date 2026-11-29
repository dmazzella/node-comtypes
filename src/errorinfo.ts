import * as ctypes from "node-ctypes";
import { GUID } from "./guid.ts";
import type { COMErrorDetails } from "./errors.ts";
import { IID_ISupportErrorInfo } from "./low-level/iids.ts";
import { combase, oleaut32, takeBSTR } from "./low-level/native.ts";
import { functionCache, PointerArgAt, rawQueryInterface, rawRelease, vtableEntry } from "./low-level/vtable.ts";

const { c_int32, c_uint32, c_void_p } = ctypes;

const RestrictedDetailsAt = functionCache(() => ctypes.WINFUNCTYPE(c_int32, c_void_p, c_void_p, c_void_p, c_void_p, c_void_p));

function readBSTR(errorInfo: bigint, slot: number): string | null {
  const out = new c_void_p();
  if (PointerArgAt(vtableEntry(errorInfo, slot))(errorInfo, ctypes.byref(out)) < 0) return null;
  return takeBSTR(out.value);
}

/**
 * Take the current thread's error object (`GetErrorInfo`), clearing it.
 * Returns `null` when no error object is set.
 */
export function takeErrorInfo(): COMErrorDetails | null {
  const out = new c_void_p();
  if (oleaut32().GetErrorInfo(0, ctypes.byref(out)) !== 0 || !out.value) return null;
  const errorInfo = out.value;
  try {
    const guid = new GUID();
    const hasGuid = PointerArgAt(vtableEntry(errorInfo, 3))(errorInfo, guid._buffer) >= 0;
    const context = new c_uint32();
    const hasContext = PointerArgAt(vtableEntry(errorInfo, 7))(errorInfo, ctypes.byref(context)) >= 0;
    return {
      guid: hasGuid && !guid.isNull() ? guid : null,
      source: readBSTR(errorInfo, 4),
      description: readBSTR(errorInfo, 5),
      helpFile: readBSTR(errorInfo, 6),
      helpContext: hasContext ? context.value : 0,
    };
  } finally {
    rawRelease(errorInfo);
  }
}

/**
 * Take the current thread's `IRestrictedErrorInfo` (`GetRestrictedErrorInfo`),
 * clearing it. When `expectedHresult` is provided, returns `null` if the stored
 * restricted error does not match that HRESULT.
 */
export function takeRestrictedErrorInfo(expectedHresult?: number): COMErrorDetails | null {
  const api = combase();
  if (!api) return null;
  const out = new c_void_p();
  if (api.GetRestrictedErrorInfo(ctypes.byref(out)) !== 0 || !out.value) return null;
  const restricted = out.value;
  try {
    const desc = new c_void_p();
    const err = new c_int32();
    const restrictedDesc = new c_void_p();
    const capabilitySid = new c_void_p();
    const hr = RestrictedDetailsAt(vtableEntry(restricted, 3))(restricted, ctypes.byref(desc), ctypes.byref(err), ctypes.byref(restrictedDesc), ctypes.byref(capabilitySid));
    const descriptionText = hr >= 0 ? takeBSTR(desc.value) : null;
    const restrictedText = hr >= 0 ? takeBSTR(restrictedDesc.value) : null;
    const capabilityText = hr >= 0 ? takeBSTR(capabilitySid.value) : null;
    if (hr < 0) return null;
    if (expectedHresult !== undefined && err.value !== expectedHresult) return null;
    const referenceText = readBSTR(restricted, 4);
    const trimmedRestricted = restrictedText?.trim() || null;
    const trimmedDescription = descriptionText?.trim() || null;
    return {
      guid: null,
      source: null,
      description: trimmedRestricted ?? trimmedDescription,
      helpFile: null,
      helpContext: 0,
      restrictedDescription: trimmedRestricted,
      capabilitySid: capabilityText?.trim() || null,
      reference: referenceText?.trim() || null,
    };
  } catch {
    return null;
  } finally {
    rawRelease(restricted);
  }
}

/**
 * Error details for a failed method of interface `iid` called on `object`:
 * reads `IErrorInfo` when the object declares `ISupportErrorInfo` support for
 * `iid` (as Python ctypes/comtypes do), and falls back to `IRestrictedErrorInfo`
 * (WinRT / modern COM) when `ISupportErrorInfo` is not implemented.
 */
export function errorInfoFor(object: bigint, iid: GUID, hresult?: number): COMErrorDetails | null {
  try {
    const [hr, support] = rawQueryInterface(object, IID_ISupportErrorInfo);
    if (hr >= 0 && support) {
      let supported: boolean;
      try {
        supported = PointerArgAt(vtableEntry(support, 3))(support, iid._buffer) === 0;
      } finally {
        rawRelease(support);
      }
      if (supported) return takeErrorInfo();
    }
    return takeRestrictedErrorInfo(hresult);
  } catch {
    return null;
  }
}
