import assert from "node:assert/strict";
import { describe, it } from "node:test";
import * as ctypes from "node-ctypes";

import {
  COINIT_MULTITHREADED,
  COMError,
  COMInterface,
  COMMETHOD,
  COMPointer,
  CoCreateFreeThreadedMarshaler,
  E_INVALIDARG,
  GUID,
  HRESULT,
  IAgileObject,
  IMarshal,
  IRestrictedErrorInfo,
  IUnknown,
  IWeakReference,
  IWeakReferenceSource,
  STDMETHOD,
  apartment,
  getLivePointerCount,
  resolveWeakReference,
  sync,
  takeRestrictedErrorInfo,
} from "@node-ctypes/comtypes";
import { COMObject, WeakReference, getLiveObjectCount } from "@node-ctypes/comtypes/server";

const CLSID_InProcFreeMarshaler = new GUID("{0000033A-0000-0000-C000-000000000046}");

const skip = process.platform !== "win32" && "COM requires Windows";

class D2D1_SIZE_U extends ctypes.Structure {
  static _fields_ = [
    ["width", ctypes.c_uint32],
    ["height", ctypes.c_uint32],
  ] as const;
  declare width: number;
  declare height: number;
}

class D2D1_SIZE_F extends ctypes.Structure {
  static _fields_ = [
    ["width", ctypes.c_float],
    ["height", ctypes.c_float],
  ] as const;
  declare width: number;
  declare height: number;
}

class D2D1_PIXEL_FORMAT extends ctypes.Structure {
  static _fields_ = [
    ["format", ctypes.c_uint32],
    ["alphaMode", ctypes.c_uint32],
  ] as const;
  declare format: number;
  declare alphaMode: number;
}

class D2D1_COLOR_F extends ctypes.Structure {
  static _fields_ = [
    ["r", ctypes.c_float],
    ["g", ctypes.c_float],
    ["b", ctypes.c_float],
    ["a", ctypes.c_float],
  ] as const;
  declare r: number;
  declare g: number;
  declare b: number;
  declare a: number;
}

class D2D1_BITMAP_PROPERTIES extends ctypes.Structure {
  static _fields_ = [
    ["pixelFormat", D2D1_PIXEL_FORMAT],
    ["dpiX", ctypes.c_float],
    ["dpiY", ctypes.c_float],
  ] as const;
  declare pixelFormat: D2D1_PIXEL_FORMAT;
  declare dpiX: number;
  declare dpiY: number;
}

class D2D1_RENDER_TARGET_PROPERTIES extends ctypes.Structure {
  static _fields_ = [
    ["type", ctypes.c_uint32],
    ["pixelFormat", D2D1_PIXEL_FORMAT],
    ["dpiX", ctypes.c_float],
    ["dpiY", ctypes.c_float],
    ["usage", ctypes.c_uint32],
    ["minLevel", ctypes.c_uint32],
  ] as const;
  declare type: number;
  declare pixelFormat: D2D1_PIXEL_FORMAT;
  declare dpiX: number;
  declare dpiY: number;
  declare usage: number;
  declare minLevel: number;
}

class ValueUnion extends ctypes.Union {
  static _fields_ = [
    ["asInt", ctypes.c_int32],
    ["asFloat", ctypes.c_float],
  ] as const;
  declare asInt: number;
  declare asFloat: number;
}

describe("MSVC sret struct-return COM ABI and Union parameters", { skip }, () => {
  it("calls real Direct2D COM virtual methods returning 8-byte and 16-byte structs (sync & async)", async () => {
    using _ = apartment(COINIT_MULTITHREADED);

    // Partial Direct2D interface declarations matching exact vtable slots from d2d1.h
    const ID2D1Resource = COMInterface({
      name: "ID2D1Resource",
      iid: "{2CD90691-12E2-11DC-9FED-001143A055F9}",
      extends: IUnknown,
      methods: [STDMETHOD(null, "GetFactory", [ctypes.POINTER(ctypes.c_void_p)])],
      register: false,
    });
    const ID2D1Image = COMInterface({
      name: "ID2D1Image",
      iid: "{65019F75-8DA2-497C-B32C-DFA34E48EDE6}",
      extends: ID2D1Resource,
      methods: [],
      register: false,
    });
    const ID2D1Bitmap = COMInterface({
      name: "ID2D1Bitmap",
      iid: "{A2296057-EA42-4099-983B-539FB6505426}",
      extends: ID2D1Image,
      methods: [COMMETHOD([], D2D1_SIZE_F, "GetSize"), COMMETHOD([], D2D1_SIZE_U, "GetPixelSize"), STDMETHOD(D2D1_PIXEL_FORMAT, "GetPixelFormat")],
      register: false,
    });
    const ID2D1Brush = COMInterface({
      name: "ID2D1Brush",
      iid: "{2CD906A8-12E2-11DC-9FED-001143A055F9}",
      extends: ID2D1Resource,
      methods: [STDMETHOD(null, "SetOpacity", [ctypes.c_float]), STDMETHOD(null, "SetTransform", [ctypes.c_void_p]), STDMETHOD(ctypes.c_float, "GetOpacity"), STDMETHOD(null, "GetTransform", [ctypes.c_void_p])],
      register: false,
    });
    const ID2D1SolidColorBrush = COMInterface({
      name: "ID2D1SolidColorBrush",
      iid: "{2CD906A9-12E2-11DC-9FED-001143A055F9}",
      extends: ID2D1Brush,
      methods: [STDMETHOD(null, "SetColor", [ctypes.c_void_p]), COMMETHOD([], D2D1_COLOR_F, "GetColor")],
      register: false,
    });

    const d2d1 = new ctypes.WinDLL("d2d1.dll");
    const D2D1CreateFactory = d2d1.func("D2D1CreateFactory", ctypes.c_int32, [ctypes.c_uint32, ctypes.c_void_p, ctypes.c_void_p, ctypes.c_void_p]);
    const IID_ID2D1Factory = new GUID("{06152247-6F50-465A-9245-118BFD3B6007}");
    const facOut = new ctypes.c_void_p();
    assert.equal(D2D1CreateFactory(1, IID_ID2D1Factory._buffer, null, ctypes.byref(facOut)), 0);
    using factory = COMPointer.fromAddress(facOut.value!, IUnknown);

    const facVtbl = ctypes.readValue(factory.address, ctypes.c_void_p) as bigint;
    const CreateDCRenderTarget = ctypes.WINFUNCTYPE(ctypes.c_int32, ctypes.c_void_p, ctypes.c_void_p, ctypes.c_void_p)(ctypes.readValue(facVtbl, ctypes.c_void_p, 16 * ctypes.sizeof(ctypes.c_void_p)) as bigint);
    const props = new D2D1_RENDER_TARGET_PROPERTIES();
    props.pixelFormat.format = 87; // DXGI_FORMAT_B8G8R8A8_UNORM
    props.pixelFormat.alphaMode = 1; // D2D1_ALPHA_MODE_PREMULTIPLIED
    const rtOut = new ctypes.c_void_p();
    assert.equal(CreateDCRenderTarget(factory.address, props._buffer, ctypes.byref(rtOut)), 0);
    using rt = COMPointer.fromAddress(rtOut.value!, IUnknown);
    const rtVtbl = ctypes.readValue(rt.address, ctypes.c_void_p) as bigint;

    const CreateBitmap = ctypes.WINFUNCTYPE(ctypes.c_int32, ctypes.c_void_p, D2D1_SIZE_U, ctypes.c_void_p, ctypes.c_uint32, ctypes.c_void_p, ctypes.c_void_p)(ctypes.readValue(rtVtbl, ctypes.c_void_p, 4 * ctypes.sizeof(ctypes.c_void_p)) as bigint);
    const bmpProps = new D2D1_BITMAP_PROPERTIES();
    bmpProps.pixelFormat.format = 87;
    bmpProps.pixelFormat.alphaMode = 1;
    bmpProps.dpiX = 96;
    bmpProps.dpiY = 96;
    const bmpOut = new ctypes.c_void_p();
    assert.equal(CreateBitmap(rt.address, D2D1_SIZE_U.create({ width: 64, height: 32 }), null, 0, bmpProps._buffer, ctypes.byref(bmpOut)), 0);
    using bitmap = COMPointer.fromAddress(bmpOut.value!, ID2D1Bitmap);

    // Sync sret calls (8-byte structs via COMMETHOD & STDMETHOD)
    const sizeF = sync(bitmap).GetSize();
    assert.equal(sizeF.width, 64);
    assert.equal(sizeF.height, 32);
    const sizeU = sync(bitmap).GetPixelSize();
    assert.equal(sizeU.width, 64);
    assert.equal(sizeU.height, 32);
    const pf = sync(bitmap).GetPixelFormat();
    assert.equal(pf.format, 87);
    assert.equal(pf.alphaMode, 1);

    // Async sret calls (on the MTA COM executor)
    const asyncSizeF = await bitmap.GetSize();
    assert.equal(asyncSizeF.width, 64);
    assert.equal(asyncSizeF.height, 32);
    const asyncPf = await bitmap.GetPixelFormat();
    assert.equal(asyncPf.format, 87);
    assert.equal(asyncPf.alphaMode, 1);

    // 16-byte struct return: ID2D1SolidColorBrush::GetColor()
    const CreateSolidColorBrush = ctypes.WINFUNCTYPE(ctypes.c_int32, ctypes.c_void_p, ctypes.c_void_p, ctypes.c_void_p, ctypes.c_void_p)(ctypes.readValue(rtVtbl, ctypes.c_void_p, 8 * ctypes.sizeof(ctypes.c_void_p)) as bigint);
    const brushOut = new ctypes.c_void_p();
    assert.equal(CreateSolidColorBrush(rt.address, D2D1_COLOR_F.create({ r: 0.25, g: 0.5, b: 0.75, a: 1 })._buffer, null, ctypes.byref(brushOut)), 0);
    using brush = COMPointer.fromAddress(brushOut.value!, ID2D1SolidColorBrush);

    const colorSync = sync(brush).GetColor();
    assert.deepEqual([colorSync.r, colorSync.g, colorSync.b, colorSync.a], [0.25, 0.5, 0.75, 1]);
    const colorAsync = await brush.GetColor();
    assert.deepEqual([colorAsync.r, colorAsync.g, colorAsync.b, colorAsync.a], [0.25, 0.5, 0.75, 1]);
  });

  it("round-trips struct returns and ctypes.Union parameters through JavaScript COMObject servers", async () => {
    using _ = apartment();

    const IGeometry = COMInterface({
      name: "IGeometry",
      iid: "{7E4193B2-A4F1-4D87-9D1C-5568E0000101}",
      extends: IUnknown,
      methods: [
        COMMETHOD([], D2D1_SIZE_F, "Scale", [["in"], ctypes.c_float, "factor"]),
        STDMETHOD(D2D1_COLOR_F, "Palette", [ctypes.c_uint32]),
        COMMETHOD([], ValueUnion, "AsUnion", [["in"], ctypes.c_int32, "bits"]),
        COMMETHOD([], HRESULT, "EchoUnion", [["in"], ValueUnion, "input"], [["out"], ValueUnion, "output"]),
      ],
      register: false,
    });

    class Geometry extends COMObject {
      static _com_interfaces_ = [IGeometry];
      Scale(factor: number) {
        return { width: 10 * factor, height: 20 * factor };
      }
      Palette(index: number) {
        return D2D1_COLOR_F.create({ r: index, g: 0.5, b: 0.25, a: 1 });
      }
      AsUnion(bits: number) {
        const u = new ValueUnion();
        u.asInt = bits;
        return u;
      }
      EchoUnion(input: ValueUnion) {
        const out = new ValueUnion();
        out.asInt = input.asInt ^ 0x1010;
        return out;
      }
    }

    const before = getLiveObjectCount();
    {
      using geom = new Geometry().QueryInterface(IGeometry);
      const scaled = sync(geom).Scale(2.5);
      assert.equal(scaled.width, 25);
      assert.equal(scaled.height, 50);

      const pal = await geom.Palette(3);
      assert.deepEqual([pal.r, pal.g, pal.b, pal.a], [3, 0.5, 0.25, 1]);

      const uRet = sync(geom).AsUnion(0x3f800000); // float 1.0f
      assert.equal(uRet.asFloat, 1.0);

      const uIn = new ValueUnion();
      uIn.asInt = 0x1234;
      const uOut = await geom.EchoUnion(uIn);
      assert.equal(uOut.asInt, 0x1234 ^ 0x1010);
    }
    assert.equal(getLiveObjectCount(), before);
  });
});

describe("IRestrictedErrorInfo integration", { skip }, () => {
  it("takes restricted error details directly and filters mismatched HRESULTs", () => {
    using _ = apartment();
    const combase = new ctypes.WinDLL("combase.dll");
    const RoOriginateErrorW = combase.func("RoOriginateErrorW", ctypes.c_int32, [ctypes.c_int32, ctypes.c_uint32, ctypes.c_wchar_p]);

    const message = "Bitmap pixel format must be Bgra8";
    RoOriginateErrorW(E_INVALIDARG, message.length, message);
    const details = takeRestrictedErrorInfo(E_INVALIDARG);
    assert.ok(details);
    assert.equal(details.restrictedDescription, message);
    assert.equal(details.description, message);
    assert.equal(takeRestrictedErrorInfo(), null, "GetRestrictedErrorInfo clears the thread error slot");

    // Mismatched HRESULT returns null and still clears the stale error object.
    RoOriginateErrorW(E_INVALIDARG, message.length, message);
    assert.equal(takeRestrictedErrorInfo(-2147467259 /* E_FAIL */), null);
    assert.equal(takeRestrictedErrorInfo(), null);
  });

  it("enriches COMError automatically when an object fails with RoOriginateErrorW and has no ISupportErrorInfo", () => {
    using _ = apartment();
    const combase = new ctypes.WinDLL("combase.dll");
    const RoOriginateErrorW = combase.func("RoOriginateErrorW", ctypes.c_int32, [ctypes.c_int32, ctypes.c_uint32, ctypes.c_wchar_p]);

    // Build a minimal raw COM object (IUnknown + Fail) that does NOT implement ISupportErrorInfo.
    const IModern = COMInterface({
      name: "IModern",
      iid: "{7E4193B2-A4F1-4D87-9D1C-5568E0000102}",
      extends: IUnknown,
      methods: [STDMETHOD(HRESULT, "Fail")],
      register: false,
    });
    const qi = ctypes.WINFUNCTYPE(
      ctypes.c_int32,
      ctypes.c_void_p,
      ctypes.c_void_p,
      ctypes.c_void_p,
    )((_self, _riid, out) => {
      if (out) ctypes.writeValue(out, ctypes.c_void_p, 0n);
      return -2147467262; // E_NOINTERFACE (no ISupportErrorInfo)
    });
    const addRef = ctypes.WINFUNCTYPE(ctypes.c_uint32, ctypes.c_void_p)(() => 2);
    const rel = ctypes.WINFUNCTYPE(ctypes.c_uint32, ctypes.c_void_p)(() => 1);
    const fail = ctypes.WINFUNCTYPE(
      ctypes.c_int32,
      ctypes.c_void_p,
    )(() => {
      const msg = "WinRT restricted failure message";
      RoOriginateErrorW(E_INVALIDARG, msg.length, msg);
      return E_INVALIDARG;
    });
    const ptrSize = ctypes.sizeof(ctypes.c_void_p);
    const vtbl = Buffer.alloc(ptrSize * 4);
    [qi, addRef, rel, fail].forEach((cb, i) => ctypes.writeValue(vtbl, ctypes.c_void_p, (cb as unknown as { pointer: bigint }).pointer, i * ptrSize));
    const obj = Buffer.alloc(ptrSize);
    ctypes.writeValue(obj, ctypes.c_void_p, ctypes.addressof(vtbl));

    using modern = COMPointer.fromAddress(ctypes.addressof(obj), IModern);
    assert.throws(
      () => sync(modern).Fail(),
      (error: unknown) => error instanceof COMError && error.hresult === E_INVALIDARG && error.details?.restrictedDescription === "WinRT restricted failure message" && error.message.includes("WinRT restricted failure message"),
    );
    void [qi, addRef, rel, fail, vtbl, obj];
    assert.ok(IRestrictedErrorInfo.iid.equals("{82BA7092-4C88-427D-A7BC-16DD93FEB67E}"));
  });
});

describe("IAgileObject, IWeakReferenceSource, and FreeThreadedMarshaler", { skip }, () => {
  it("resolves IWeakReference while alive and returns null after final release without resurrecting", async () => {
    using _ = apartment();
    const ITarget = COMInterface({
      name: "IWeakTarget",
      iid: "{7E4193B2-A4F1-4D87-9D1C-5568E0000103}",
      extends: IUnknown,
      methods: [COMMETHOD([], HRESULT, "Tag", [["out", "retval"], ctypes.c_int32, "value"])],
      register: false,
    });
    class Target extends COMObject {
      static _com_interfaces_ = [ITarget, IWeakReferenceSource, IAgileObject];
      Tag() {
        return 77;
      }
    }

    const beforeObjects = getLiveObjectCount();
    const beforePtrs = getLivePointerCount();
    {
      const instance = new Target();
      const strong = instance.QueryInterface(ITarget);
      using source = strong.QueryInterface(IWeakReferenceSource);
      using weak = await source.GetWeakReference();
      assert.ok(weak);
      {
        using agile = weak.tryQueryInterface(IAgileObject);
        assert.ok(agile !== null);
      }

      // While alive, resolves to a strong typed pointer.
      using resolved = resolveWeakReference(weak, ITarget);
      assert.ok(resolved);
      assert.equal(await resolved.Tag(), 77);
      assert.equal(resolved.isSameObject(strong), true);

      // Release all strong references to Target.
      resolved.Release();
      source.Release();
      strong.Release();
      assert.equal(instance.refCount, 0);

      // After final release, Resolve succeeds with null and does not resurrect Target.
      const after = resolveWeakReference(weak, ITarget);
      assert.equal(after, null);
      assert.equal(instance.refCount, 0);
      assert.ok(instance.GetWeakReference() instanceof WeakReference);
    }
    assert.equal(getLivePointerCount(), beforePtrs);
    assert.equal(getLiveObjectCount(), beforeObjects);
  });

  it("aggregates the Windows Free-Threaded Marshaler without refcount cycles", () => {
    using _ = apartment();
    class AgileServer extends COMObject {
      static _com_interfaces_ = [IUnknown, IAgileObject];
      static _threading_ = "free" as const;
      constructor() {
        super();
        this.enableFreeThreadedMarshaler();
      }
    }

    const beforeObjects = getLiveObjectCount();
    const beforePtrs = getLivePointerCount();
    {
      const server = new AgileServer();
      using unk = server.QueryInterface(IUnknown);
      assert.equal(server.supportsInterface(IMarshal.iid), true);
      using marshal = unk.QueryInterface(IMarshal);
      const clsid = new GUID();
      const hr = sync(marshal).GetUnmarshalClass(IUnknown.iid._buffer, unk.address, 3 /* MSHCTX_INPROC */, null, 0, clsid._buffer);
      assert.equal(hr, 0);
      assert.equal(clsid.equals(CLSID_InProcFreeMarshaler), true);
      // Releasing marshal drops the outer refcount back to 1 (no FTM cycle).
      marshal.Release();
      assert.equal(server.refCount, 1);
      unk.Release();
      assert.equal(server.refCount, 0);
    }
    // Standalone CoCreateFreeThreadedMarshaler helper also works cleanly.
    {
      using ftm = CoCreateFreeThreadedMarshaler(null);
      using marshal = ftm.QueryInterface(IMarshal);
      assert.ok(marshal.address !== 0n);
    }
    assert.equal(getLivePointerCount(), beforePtrs);
    assert.equal(getLiveObjectCount(), beforeObjects);
    void IWeakReference;
  });

  it("releases advised connection-point sinks when the container reaches final release", async () => {
    using _ = apartment();
    const IEventSink = COMInterface({
      name: "IDisconnectSink",
      iid: "{7E4193B2-A4F1-4D87-9D1C-5568E0000105}",
      extends: IUnknown,
      methods: [COMMETHOD([], HRESULT, "OnPing")],
      register: false,
    });
    const IEventSource = COMInterface({
      name: "IDisconnectSource",
      iid: "{7E4193B2-A4F1-4D87-9D1C-5568E0000106}",
      extends: IUnknown,
      methods: [],
      register: false,
    });
    class Sink extends COMObject {
      static _com_interfaces_ = [IEventSink];
      OnPing() {}
    }
    class Source extends COMObject {
      static _com_interfaces_ = [IEventSource];
      static _outgoing_interfaces_ = [IEventSink];
    }

    const beforeObjects = getLiveObjectCount();
    const sink = new Sink();
    {
      const source = new Source();
      using srcPtr = source.QueryInterface(IEventSource);
      const cp = source.FindConnectionPoint(IEventSink.iid);
      using sinkPtr = sink.QueryInterface(IEventSink);
      cp.Advise(sinkPtr);
      assert.equal(sink.refCount, 2, "caller + connection point hold references");
      sinkPtr.Release();
      assert.equal(sink.refCount, 1, "connection point still holds the sink");
      // Intentionally omit Unadvise; releasing the container must disconnect all sinks.
      srcPtr.Release();
    }
    assert.equal(sink.refCount, 0, "advised sink released on container final release");
    assert.equal(getLiveObjectCount(), beforeObjects);
  });

  it("enriches COMError via IRestrictedErrorInfo on the COM executor thread (real WinRT Uri failure)", async () => {
    using _ = apartment(COINIT_MULTITHREADED);
    const combase = new ctypes.WinDLL("combase.dll");
    const WindowsCreateString = combase.func("WindowsCreateString", ctypes.c_int32, [ctypes.c_wchar_p, ctypes.c_uint32, ctypes.c_void_p]);
    const WindowsDeleteString = combase.func("WindowsDeleteString", ctypes.c_int32, [ctypes.c_void_p]);
    const RoGetActivationFactory = combase.func("RoGetActivationFactory", ctypes.c_int32, [ctypes.c_void_p, ctypes.c_void_p, ctypes.c_void_p]);

    const IInspectable = COMInterface({
      name: "IInspectable",
      iid: "{AF86E2E0-B12D-4C6A-9C5A-D7AA65101E90}",
      extends: IUnknown,
      methods: [
        STDMETHOD(HRESULT, "GetIids", [ctypes.POINTER(ctypes.c_uint32), ctypes.POINTER(ctypes.c_void_p)]),
        STDMETHOD(HRESULT, "GetRuntimeClassName", [ctypes.POINTER(ctypes.c_void_p)]),
        STDMETHOD(HRESULT, "GetTrustLevel", [ctypes.POINTER(ctypes.c_int32)]),
      ],
      register: false,
    });
    const IUriRuntimeClassFactory = COMInterface({
      name: "IUriRuntimeClassFactory",
      iid: "{44A9796F-723E-4FDF-A218-033E75B0C084}",
      extends: IInspectable,
      methods: [STDMETHOD(HRESULT, "CreateUri", [ctypes.c_void_p, ctypes.POINTER(ctypes.c_void_p)])],
      register: false,
    });

    const className = "Windows.Foundation.Uri";
    const hClass = new ctypes.c_void_p();
    assert.equal(WindowsCreateString(className, className.length, ctypes.byref(hClass)), 0);
    const badUri = "not a valid uri";
    const hUri = new ctypes.c_void_p();
    assert.equal(WindowsCreateString(badUri, badUri.length, ctypes.byref(hUri)), 0);
    try {
      const factoryOut = new ctypes.c_void_p();
      assert.equal(RoGetActivationFactory(hClass.value, IUriRuntimeClassFactory.iid._buffer, ctypes.byref(factoryOut)), 0);
      using factory = COMPointer.fromAddress(factoryOut.value!, IUriRuntimeClassFactory);
      const uriOut = new ctypes.c_void_p();
      await assert.rejects(
        factory.CreateUri(hUri.value, ctypes.byref(uriOut)),
        (error: unknown) =>
          error instanceof COMError && error.hresult === E_INVALIDARG && typeof error.details?.restrictedDescription === "string" && error.details.restrictedDescription.length > 0 && error.message.includes(error.details.restrictedDescription),
      );
    } finally {
      WindowsDeleteString(hUri.value);
      WindowsDeleteString(hClass.value);
    }
  });
});
