import * as ctypes from "node-ctypes";
import { COMMETHOD } from "../commethod.ts";
import { checkHRESULT } from "../errors.ts";
import { GUID } from "../guid.ts";
import { COMInterface, HRESULT, STDMETHOD } from "../interface.ts";
import type { InterfaceDef, InterfacePointer } from "../interface.ts";
import { COMPointer, sync } from "../pointer.ts";
import { IUnknown } from "./unknown.ts";

const { c_uint32, c_void_p, POINTER } = ctypes;

/**
 * Marker interface declaring that a COM/WinRT object is agile (callable from
 * any apartment without marshaling).
 */
export const IAgileObject = COMInterface({
  name: "IAgileObject",
  iid: "{94EA2B94-E9CC-49E0-C0FF-EE64CA8F5B90}",
  extends: IUnknown,
  methods: [],
});

/**
 * Weak reference to a COM/WinRT object (`IWeakReference`). Call
 * {@link resolveWeakReference} (or `Resolve`) to obtain a strong pointer while
 * the target is still alive (`null` once its reference count has reached zero).
 */
export const IWeakReference = COMInterface({
  name: "IWeakReference",
  iid: "{00000037-0000-0000-C000-000000000046}",
  extends: IUnknown,
  methods: [STDMETHOD(HRESULT, "Resolve", [POINTER(GUID), POINTER(c_void_p)])],
});

/** Exposes a weak reference to a COM/WinRT object (`IWeakReferenceSource`). */
export const IWeakReferenceSource = COMInterface({
  name: "IWeakReferenceSource",
  iid: "{00000038-0000-0000-C000-000000000046}",
  extends: IUnknown,
  methods: [COMMETHOD([], HRESULT, "GetWeakReference", [["out", "retval"], IWeakReference, "weakReference"])],
});

/** Custom marshaling interface (`IMarshal`), including the Free-Threaded Marshaler. */
export const IMarshal = COMInterface({
  name: "IMarshal",
  iid: "{00000003-0000-0000-C000-000000000046}",
  extends: IUnknown,
  methods: [
    STDMETHOD(HRESULT, "GetUnmarshalClass", [POINTER(GUID), c_void_p, c_uint32, c_void_p, c_uint32, POINTER(GUID)]),
    STDMETHOD(HRESULT, "GetMarshalSizeMax", [POINTER(GUID), c_void_p, c_uint32, c_void_p, c_uint32, POINTER(c_uint32)]),
    STDMETHOD(HRESULT, "MarshalInterface", [c_void_p, POINTER(GUID), c_void_p, c_uint32, c_void_p, c_uint32]),
    STDMETHOD(HRESULT, "UnmarshalInterface", [c_void_p, POINTER(GUID), POINTER(c_void_p)]),
    STDMETHOD(HRESULT, "ReleaseMarshalData", [c_void_p]),
    STDMETHOD(HRESULT, "DisconnectObject", [c_uint32]),
  ],
});

/**
 * Resolve an `IWeakReference` to a strong typed pointer for `iface`, or `null`
 * if the target object has already been released.
 */
export function resolveWeakReference<T extends InterfaceDef<any>>(weak: COMPointer<typeof IWeakReference>, iface: T): InterfacePointer<T> | null {
  const out = new c_void_p();
  checkHRESULT(sync(weak).Resolve(iface.iid._buffer, ctypes.byref(out)), "IWeakReference::Resolve");
  return out.value ? (COMPointer.fromAddress(out.value, iface) as InterfacePointer<T>) : null;
}
