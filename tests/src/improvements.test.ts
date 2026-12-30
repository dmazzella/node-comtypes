import assert from "node:assert/strict";
import { spawnSync } from "node:child_process";
import { existsSync } from "node:fs";
import { once } from "node:events";
import { describe, it } from "node:test";
import { fileURLToPath } from "node:url";
import { threadId, Worker } from "node:worker_threads";
import * as ctypes from "node-ctypes";

import {
  BSTR,
  COMError,
  COMInterface,
  COMMETHOD,
  COMPointer,
  CoCreateFreeThreadedMarshaler,
  CreateObject,
  DISPMETHOD,
  DISP_E_MEMBERNOTFOUND,
  Dispatch,
  GetEvents,
  GetModule,
  GlobalInterfaceTable,
  GUID,
  HRESULT,
  IDispatch,
  IEnumVARIANT,
  IMarshal,
  IUnknown,
  STDMETHOD,
  VARIANT,
  VT_BOOL,
  VT_BSTR,
  VT_I4,
  VT_RECORD,
  apartment,
  byRef,
  dispid,
  getLivePointerCount,
  marshalInterface,
  named,
  record,
  recordInfo,
  releaseMarshaled,
  safeArray,
  startMessagePump,
  sync,
  systemMessage,
} from "@node-ctypes/comtypes";
import type { ByRef, CoClass, RecordValue } from "@node-ctypes/comtypes";
import { COMObject, DispatchError, VariantEnumerator, getLiveObjectCount } from "@node-ctypes/comtypes/server";
import type { InvokeArguments } from "@node-ctypes/comtypes/server";

const skip = process.platform !== "win32" && "COM requires Windows";
const DRAWING = "C:\\Windows\\Microsoft.NET\\Framework64\\v4.0.30319\\System.Drawing.tlb";
const DISPATCH_METHOD = 1;

/** Doubles (or negates) every ByRef argument; answers only method calls. */
class Doubler extends COMObject {
  static _com_interfaces_ = [IDispatch];
  _invoke_(_dispid: number, flags: number, args: InvokeArguments): unknown {
    if (!(flags & DISPATCH_METHOD)) throw new DispatchError(DISP_E_MEMBERNOTFOUND);
    let count = 0;
    for (const reference of args.references) {
      if (!reference) continue;
      count++;
      const value = reference.value;
      reference.value = typeof value === "string" ? value + value : typeof value === "boolean" ? !value : (value as number) * 2;
    }
    return count;
  }
  Twice() {}
}

describe("ByRef arguments", { skip }, () => {
  it("round-trip through IDispatch::Invoke, as VARIANTs or typed", async () => {
    using _ = apartment();
    using doubler = Dispatch(new Doubler());
    const variant = byRef(21);
    const text = byRef("ab");
    const typedNumber = byRef(5, VT_I4);
    const typedText = byRef("x", VT_BSTR);
    const typedBool = byRef(false, VT_BOOL);
    assert.equal(await doubler.Twice(variant, text, 7, typedNumber, typedText, typedBool), 5);
    assert.deepEqual([variant.value, text.value, typedNumber.value, typedText.value, typedBool.value], [42, "abab", 10, "xx", true]);
    assert.throws(() => byRef(1, VT_I4 | 0x4000), RangeError);
    assert.throws(() => new VARIANT(byRef(1)), TypeError);
  });

  it("let event handlers answer through ByRef parameters", () => {
    using _ = apartment();
    const IEvents = COMInterface({ name: "IClosingEvents", iid: "{C0000000-0000-0000-0000-0000000000E1}", extends: IDispatch, dispMethods: [DISPMETHOD([dispid(1)], null, "BeforeClose", [["in"], VARIANT, "cancel"])] });
    const ISource = COMInterface({ name: "IClosingSource", iid: "{C0000000-0000-0000-0000-0000000000E2}", extends: IDispatch });
    class Window extends COMObject {
      static _com_interfaces_ = [ISource];
      static _outgoing_interfaces_ = [IEvents];
      close(): boolean {
        const cancel = byRef(false);
        this.fireEvent("BeforeClose", cancel);
        return cancel.value;
      }
    }
    const window = new Window();
    assert.equal(window.close(), false);
    using connection = GetEvents(window, { BeforeClose: (cancel: ByRef<boolean>) => (cancel.value = true) });
    assert.equal(window.close(), true);
    void connection;
  });
});

describe("VT_RECORD", { skip: skip || (!existsSync(DRAWING) && "System.Drawing.tlb (.NET Framework 4) is not installed") }, () => {
  it("converts records with IRecordInfo", async () => {
    using _ = apartment();
    const Drawing = await GetModule(DRAWING);
    const point = record(Drawing.Point as object, { x: 3, y: -4 });
    using variant = new VARIANT(point);
    assert.equal(variant.vt, VT_RECORD);
    const value = variant.value as RecordValue;
    assert.deepEqual({ ...value }, { x: 3, y: -4 });
    assert.equal(value[recordInfo].name, "Point");
    assert.ok(value[recordInfo].guid.equals("{CD6CB0A8-D6EF-33E8-888E-FE8C78CA568F}"));
    assert.deepEqual(value[recordInfo].fields, ["x", "y"]);
    using copy = new VARIANT(value);
    assert.deepEqual({ ...(copy.value as object) }, { x: 3, y: -4 }, "values read back are records again");
    const Rectangle = Drawing.Rectangle as new () => { x: number; width: number };
    const rectangle = new Rectangle();
    rectangle.x = 1;
    rectangle.width = 10;
    using fromInstance = new VARIANT(rectangle);
    assert.deepEqual({ ...(fromInstance.value as object) }, { x: 1, y: 0, width: 10, height: 0 });
  });

  it("stores records in SAFEARRAYs and passes them to automation objects", async () => {
    using _ = apartment();
    const Drawing = await GetModule(DRAWING);
    const points = [record(Drawing.Point as object, { x: 1, y: 2 }), record(Drawing.Point as object, { y: 7 })];
    using records = new VARIANT(safeArray(points, { vt: VT_RECORD }));
    assert.equal(records.vt, 0x2000 | VT_RECORD);
    assert.deepEqual(
      (records.value as object[]).map((point) => ({ ...point })),
      [
        { x: 1, y: 2 },
        { x: 0, y: 7 },
      ],
    );
    using variants = new VARIANT(points);
    assert.equal((variants.value as RecordValue[])[1].y, 7);
    using dict = await CreateObject("Scripting.Dictionary");
    await dict.Add("p", points[0]);
    assert.deepEqual({ ...dict.Item("p") }, { x: 1, y: 2 });
    assert.throws(() => record({} as object), TypeError);
  });
});

describe("cross-thread references", { skip }, () => {
  class Calculator extends COMObject {
    static _com_interfaces_ = [IDispatch];
    calls = 0;
    get ThreadId() {
      return threadId;
    }
    Add(a: number, b: number) {
      this.calls++;
      return a + b;
    }
    Echo(value: unknown) {
      return value;
    }
  }
  const fixture = new URL("../fixtures/worker.ts", import.meta.url);

  it("marshals a JavaScript object to STA and MTA worker threads", async () => {
    using _ = apartment();
    using pump = startMessagePump({ interval: 2 });
    const calculator = new Calculator();
    for (const mta of [false, true]) {
      const worker = new Worker(fixture, { workerData: { token: marshalInterface(calculator, IDispatch), mta } });
      const workerId = worker.threadId;
      // Listen for exit before awaiting the message: a worker may exit right after posting.
      const exited = once(worker, "exit");
      const [result] = await once(worker, "message");
      await exited;
      assert.deepEqual(result, { apartment: mta ? "MTA" : "STA", sum: 42, owner: threadId, worker: workerId, echo: ["a", 1] });
    }
    assert.equal(calculator.calls, 2, "calls run on the owning (main) thread");
    assert.equal(calculator.refCount, 0, "the proxies were released");
    void pump;
  });

  it("shares a reference through the Global Interface Table", async () => {
    using _ = apartment();
    using pump = startMessagePump({ interval: 2 });
    const calculator = new Calculator();
    using table = new GlobalInterfaceTable();
    const cookie = table.register(calculator, IDispatch);
    const workers = [0, 1, 2].map(() => new Worker(fixture, { workerData: { cookie } }));
    const exited = Promise.all(workers.map((worker) => once(worker, "exit")));
    const results = await Promise.all(workers.map((worker) => once(worker, "message")));
    await exited;
    assert.deepEqual(
      results.map(([result]) => result.sum),
      [42, 42, 42],
    );
    using local = table.getDispatch(cookie);
    assert.equal(await local.Add(1, 1), 2);
    table.revoke(cookie);
    assert.equal(calculator.calls, 4);
    void pump;
  });

  it("releases unused tokens", () => {
    using _ = apartment();
    const objects = getLiveObjectCount();
    const calculator = new Calculator();
    const token = marshalInterface(calculator, IDispatch);
    assert.equal(calculator.refCount > 0, true);
    releaseMarshaled(token);
    assert.equal(calculator.refCount, 0);
    assert.equal(getLiveObjectCount(), objects);
    assert.throws(() => releaseMarshaled({ kind: "x" } as never), TypeError);
    void getLivePointerCount;
  });
});

describe("Visual Basic error messages", { skip }, () => {
  it("describe FACILITY_CONTROL HRESULTs", async () => {
    using _ = apartment();
    const text = systemMessage(0x800a01c9 | 0);
    // vbscript.dll is a Feature on Demand: the text is localized, or null when it is not installed.
    if (text === null) return;
    assert.ok(text.length > 0);
    const Scripting = await GetModule("scrrun.dll");
    using dict = (await CreateObject(Scripting.Dictionary as CoClass)) as unknown as Disposable & { Add(key: string, value: number): Promise<void> };
    await dict.Add("a", 1);
    await assert.rejects(dict.Add("a", 2), (error: unknown) => error instanceof COMError && error.message.includes(text));
  });
});

describe("Mirror mode & teardown safety", { skip }, () => {
  it("VARIANT.copy(), IDispatch named/put/EXCEPINFO work identically in normal and mirror mode", async () => {
    using _ = apartment();
    using original = new VARIANT("mirror-check");
    using copied = original.copy();
    assert.equal(copied.vt, VT_BSTR);
    assert.equal(copied.value, "mirror-check");

    const INamed = COMInterface({
      name: "INamed",
      iid: "{9F4E9187-73C8-4A56-8F4B-278A5B7B2B11}",
      extends: IDispatch,
      dispMethods: [DISPMETHOD([dispid(1)], VARIANT, "Combine", [["in"], VARIANT, "left"], [["in"], VARIANT, "right"])],
      register: false,
    });
    class Target extends COMObject {
      static _com_interfaces_ = [INamed];
      Label = "initial";
      Combine(left: string, right: string) {
        return `${left}:${right}`;
      }
      Boom() {
        throw new Error("kaboom-excepinfo");
      }
    }
    const target = new Target();
    using dyn = Dispatch(target);
    dyn.Label = "updated";
    assert.equal(dyn.Label, "updated");
    assert.equal(await dyn.Combine(named({ right: "B", left: "A" })), "A:B");
    await assert.rejects(dyn.Boom(), (error: unknown) => error instanceof COMError && error.details?.description === "kaboom-excepinfo");
  });

  it("GetEvents disconnects automatically on apartment teardown if not explicitly disposed", () => {
    const ITeardownEvents = COMInterface({
      name: "ITeardownEvents",
      iid: "{4C844E2D-1F9E-4989-B24B-D9277A8C1E33}",
      extends: IDispatch,
      dispMethods: [DISPMETHOD([dispid(1)], null, "Ping")],
      register: false,
    });
    class Source extends COMObject {
      static _com_interfaces_ = [IDispatch];
      static _outgoing_interfaces_ = [ITeardownEvents];
    }
    const before = getLiveObjectCount();
    let conn: { readonly connected: boolean };
    {
      using _ = apartment();
      const source = new Source();
      // Intentionally omit `using` / `disconnect()` to verify teardown cleanup.
      conn = GetEvents(source, { Ping() {} });
      assert.equal(conn.connected, true);
    }
    assert.equal(conn.connected, false);
    assert.equal(getLiveObjectCount(), before);
  });

  it("COMObject forwards unimplemented methods (including MSVC sret structs) to setAggregateInner", async () => {
    using _ = apartment();
    class Pair extends ctypes.Structure {
      static _fields_ = [
        ["a", ctypes.c_int32],
        ["b", ctypes.c_int32],
      ];
      declare a: number;
      declare b: number;
    }
    const IAggPartial = COMInterface({
      name: "IAggPartial",
      iid: "{7E3C2A10-5B91-4E38-91E4-8B10F5C1D2A3}",
      extends: IUnknown,
      methods: [
        COMMETHOD([], HRESULT, "Overridden", [["in"], ctypes.c_int32, "x"], [["out", "retval"], ctypes.c_int32, "out"]),
        COMMETHOD([], HRESULT, "DelegatedToInner", [["in"], BSTR, "label"], [["out", "retval"], BSTR, "out"]),
        STDMETHOD(Pair, "GetPair", [ctypes.c_int32]),
      ],
      register: false,
    });
    class InnerImpl extends COMObject {
      static _com_interfaces_ = [IAggPartial];
      Overridden(x: number) {
        return x + 1;
      }
      DelegatedToInner(label: string) {
        return `inner:${label}`;
      }
      GetPair(scale: number) {
        const p = new Pair();
        p.a = 3 * scale;
        p.b = 7 * scale;
        return p;
      }
    }
    class OuterPartial extends COMObject {
      static _com_interfaces_ = [IAggPartial];
      Overridden(x: number) {
        return x * 100;
      }
    }
    const inner = new InnerImpl();
    const outer = new OuterPartial();
    using innerUnk = inner.QueryInterface(IUnknown);
    outer.setAggregateInner(innerUnk);

    using ptr = outer.QueryInterface(IAggPartial);
    assert.equal(await ptr.Overridden(5), 500);
    assert.equal(await ptr.DelegatedToInner("ok"), "inner:ok");
    const pair = await ptr.GetPair(4);
    assert.deepEqual([pair.a, pair.b], [12, 28]);
  });

  it("VariantEnumerator.Next validates pCeltFetched and rolls back partial VARIANT allocations on error", () => {
    using _ = apartment();
    class TrackedItem extends COMObject {
      static _com_interfaces_ = [IDispatch];
    }
    const tracked = new TrackedItem();
    const unconvertible = Symbol("bad-variant-item");
    const enumerator = new VariantEnumerator([tracked, "second-bstr", unconvertible]);
    using enumPtr = enumerator.QueryInterface(IEnumVARIANT);

    // celt > 1 with pCeltFetched == NULL must return E_INVALIDARG (0x80070057)
    const rgVar = new (ctypes.array(VARIANT, 3))();
    assert.throws(
      () => sync(enumPtr).Next(2, rgVar, null),
      (err: unknown) => err instanceof COMError && (err.hresult >>> 0) === 0x80070057,
    );

    // Partial failure on 3rd item must release `tracked`'s temporary AddRef, leave position at 0, and write *pCeltFetched = 0
    const fetched = new ctypes.c_uint32(99);
    assert.throws(() => sync(enumPtr).Next(3, rgVar, ctypes.byref(fetched)), COMError);
    assert.equal(fetched.value, 0);
    assert.equal(tracked.refCount, 0, "AddRef from slot 0 must be rolled back via clearVariant when slot 2 fails");

    // Subsequent Next(1, ...) still starts cleanly from index 0
    const singleBuf = new VARIANT();
    assert.equal(sync(enumPtr).Next(1, ctypes.byref(singleBuf), null), 0);
    singleBuf.clear();
    assert.equal(tracked.refCount, 0);
  });

  it("stabilizes outer refCount=0 across supportsInterface and #forwardToInner on true COM aggregates", () => {
    using _ = apartment();
    assert.equal("interface" in COMPointer.prototype, true, "COMPointer.prototype.interface must be a prototype getter");

    class AggOuter extends COMObject {
      static _com_interfaces_ = [IMarshal];
      // Must not confuse `CoCreateFreeThreadedMarshaler(outer)` via duck-typed `"address" in outer`!
      address = "123 Main St";
      finalReleases = 0;
      DisconnectObject(_dwReserved: number) {
        return 0;
      }
      override _final_release_(): void {
        this.finalReleases++;
      }
    }
    const outer = new AggOuter();
    const ftm = CoCreateFreeThreadedMarshaler(outer);
    outer.setAggregateInner(ftm.detach());
    assert.equal(outer.refCount, 0);

    // supportsInterface at refCount=0 must not cycle 0 -> 1 -> 0 into _final_release_()
    assert.equal(outer.supportsInterface(IMarshal.iid), true);
    assert.equal(outer.supportsInterface(IMarshal.iid), true);
    assert.equal(outer.finalReleases, 0);

    // Raw unowned calls (lent at refCount=0) forwarding unimplemented IMarshal methods to aggregated FTM
    const marshalAddr = outer.addressOf(IMarshal);
    const GetUnmarshalClass = ctypes.WINFUNCTYPE(
      ctypes.c_int32,
      ctypes.c_void_p,
      ctypes.c_void_p,
      ctypes.c_void_p,
      ctypes.c_uint32,
      ctypes.c_void_p,
      ctypes.c_uint32,
      ctypes.c_void_p,
    )(ctypes.readValue(ctypes.readValue(marshalAddr, ctypes.c_void_p)!, ctypes.c_void_p, 3 * ctypes.sizeof(ctypes.c_void_p))!);
    const GetMarshalSizeMax = ctypes.WINFUNCTYPE(
      ctypes.c_int32,
      ctypes.c_void_p,
      ctypes.c_void_p,
      ctypes.c_void_p,
      ctypes.c_uint32,
      ctypes.c_void_p,
      ctypes.c_uint32,
      ctypes.c_void_p,
    )(ctypes.readValue(ctypes.readValue(marshalAddr, ctypes.c_void_p)!, ctypes.c_void_p, 4 * ctypes.sizeof(ctypes.c_void_p))!);
    const clsidOut = new GUID();
    const sizeOut = new ctypes.c_uint32(0);
    assert.equal(GetUnmarshalClass(marshalAddr, IUnknown.iid._buffer, outer.addressOf(), 3, null, 0, clsidOut._buffer), 0);
    assert.equal(outer.finalReleases, 0);
    assert.equal(GetMarshalSizeMax(marshalAddr, IUnknown.iid._buffer, outer.addressOf(), 3, null, 0, ctypes.byref(sizeOut)), 0);
    assert.equal(outer.finalReleases, 0);
    assert.ok(sizeOut.value > 0);
    outer.releaseAggregate();
  });

  it("handles POINTER(T) STDMETHOD returns, lossless non-UTF-8 c_char_p forwarding, derived propput inheritance, CJS require, and malformed DISPPARAMS", async () => {
    using _ = apartment();

    // 1. POINTER(T) STDMETHOD return + raw non-UTF-8 ANSI c_char_p forwarding + c_wchar_p return forwarding + COMMETHOD function-pointer decoding
    const IntTransform = ctypes.WINFUNCTYPE(ctypes.c_int32, ctypes.c_int32);
    const IRawPtrMethods = COMInterface({
      name: "IRawPtrMethods",
      iid: "{31A922B1-71F4-482E-A18F-9B63E912C401}",
      extends: IUnknown,
      methods: [
        STDMETHOD(ctypes.POINTER(ctypes.c_int32), "GetIntPtr"),
        STDMETHOD(HRESULT, "SendAnsi", [ctypes.c_char_p]),
        STDMETHOD(ctypes.c_wchar_p, "EchoStaticWide"),
        COMMETHOD([], HRESULT, "ApplyFn", [["in"], IntTransform, "fn"], [["in"], ctypes.c_int32, "x"], [["out", "retval"], ctypes.c_int32, "out"]),
      ],
      register: false,
    });
    const backingInt = new ctypes.c_int32(777);
    const staticWide = ctypes.create_unicode_buffer("StaticWidePtr");
    let receivedRawBytes: number[] = [];
    const RawAnsiCheck = COMInterface({
      name: "IRawPtrMethodsRaw",
      iid: "{31A922B1-71F4-482E-A18F-9B63E912C401}",
      extends: IUnknown,
      methods: [
        STDMETHOD(ctypes.c_void_p, "GetIntPtr"),
        STDMETHOD(HRESULT, "SendAnsi", [ctypes.c_void_p]),
        STDMETHOD(ctypes.c_void_p, "EchoStaticWide"),
        COMMETHOD([], HRESULT, "ApplyFn", [["in"], IntTransform, "fn"], [["in"], ctypes.c_int32, "x"], [["out", "retval"], ctypes.c_int32, "out"]),
      ],
      register: false,
    });
    class InnerRaw extends COMObject {
      static _com_interfaces_ = [RawAnsiCheck];
      GetIntPtr() {
        return ctypes.addressof(backingInt);
      }
      SendAnsi(addr: bigint | null) {
        if (addr) {
          const b = Buffer.alloc(5);
          ctypes.memmove(b, addr, 5);
          receivedRawBytes = [...b];
        }
        return 0;
      }
      EchoStaticWide() {
        return ctypes.addressof(staticWide);
      }
    }
    class OuterRaw extends COMObject {
      static _com_interfaces_ = [IRawPtrMethods];
      GetIntPtr() {
        return ctypes.addressof(backingInt);
      }
      ApplyFn(fn: ((v: number) => number) | null, x: number) {
        return fn ? fn(x) : -1;
      }
    }
    const innerRaw = new InnerRaw();
    const outerRaw = new OuterRaw();
    using innerRawUnk = innerRaw.QueryInterface(IUnknown);
    outerRaw.setAggregateInner(innerRawUnk);
    using rawPtr = outerRaw.QueryInterface(RawAnsiCheck);
    assert.equal(sync(rawPtr).GetIntPtr(), ctypes.addressof(backingInt));
    // Windows-1252 "café\0" (0xe9 is invalid standalone UTF-8) must survive forwarding untouched!
    const cp1252Cafe = Buffer.from([0x63, 0x61, 0x66, 0xe9, 0x00]);
    sync(rawPtr).SendAnsi(cp1252Cafe);
    assert.deepEqual(receivedRawBytes, [0x63, 0x61, 0x66, 0xe9, 0x00]);
    assert.equal(sync(rawPtr).EchoStaticWide(), ctypes.addressof(staticWide));
    const tripleCb = ctypes.callback((v: number) => v * 3, ctypes.c_int32, [ctypes.c_int32], "stdcall");
    assert.equal(sync(rawPtr).ApplyFn(IntTransform(tripleCb.pointer), 14), 42);
    tripleCb.release();

    // 2. Derived interface adding propput to inherited propget keeps runtime getter & setter
    const IBaseProp = COMInterface({
      name: "IBaseProp",
      iid: "{42A922B1-71F4-482E-A18F-9B63E912C402}",
      extends: IUnknown,
      methods: [COMMETHOD(["propget"], HRESULT, "Label", [["out", "retval"], BSTR, "p"])],
      register: false,
    });
    const IDerivedProp = COMInterface({
      name: "IDerivedProp",
      iid: "{42A922B1-71F4-482E-A18F-9B63E912C403}",
      extends: IBaseProp,
      methods: [COMMETHOD(["propput"], HRESULT, "Label", [["in"], BSTR, "v"])],
      register: false,
    });
    class PropObj extends COMObject {
      static _com_interfaces_ = [IDerivedProp];
      Label = "init";
    }
    const propObj = new PropObj();
    using derivedPtr = propObj.QueryInterface(IDerivedProp);
    assert.equal(derivedPtr.Label, "init");
    derivedPtr.Label = "mutated";
    assert.equal(derivedPtr.Label, "mutated");

    // 3. Malformed DISPPARAMS (cNamedArgs > cArgs or cArgs > 0 with NULL rgvarg) and GetIDsOfNames(cNames = 0)
    class DispGuard extends COMObject {
      static _com_interfaces_ = [IDispatch];
      static override onError = () => {
        throw new Error("onError must not fire on malformed DISPPARAMS");
      };
      Ping() {
        return 1;
      }
    }
    const dispGuard = new DispGuard();
    using dispPtr = dispGuard.QueryInterface(IDispatch);
    const outId = new ctypes.c_int32(-99);
    assert.equal(sync(dispPtr).GetIDsOfNames(GUID.from_buffer(Buffer.alloc(16)), null as any, 0, 0, ctypes.byref(outId)), 0);
    // Bad DISPPARAMS: cArgs = 2, rgvarg = NULL
    const badDp = Buffer.alloc(ctypes.sizeof(ctypes.c_void_p) * 2 + 8);
    badDp.writeUInt32LE(2, ctypes.sizeof(ctypes.c_void_p) * 2); // cArgs = 2 while rgvarg = 0
    assert.throws(
      () => sync(dispPtr).Invoke(1, GUID.from_buffer(Buffer.alloc(16)), 0, 1, badDp as any, null, null, null),
      (err: unknown) => err instanceof COMError && (err.hresult >>> 0) === 0x80070057,
    );

    // 4. Node 24+ CommonJS `require("@node-ctypes/comtypes")` & subpath via `"default"` export condition
    const pkgRoot = fileURLToPath(new URL("../..", import.meta.url));
    const cjsRes = spawnSync(
      process.execPath,
      ["-e", `const ct = require("@node-ctypes/comtypes"); const srv = require("@node-ctypes/comtypes/server"); if (ct.version !== "0.4.5" || typeof srv.COMObject !== "function") process.exit(1);`],
      { cwd: pkgRoot, encoding: "utf8" },
    );
    assert.equal(cjsRes.status, 0, cjsRes.stderr);
  });
});
