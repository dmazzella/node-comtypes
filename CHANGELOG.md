# Changelog

All notable changes to `@node-ctypes/comtypes` are documented in this file.

The format is based on [Keep a Changelog](https://keepachangelog.com/en/1.1.0/),
and this project adheres to [Semantic Versioning](https://semver.org/spec/v2.0.0.html).

## [0.4.5] - 2026-12-30

### Fixed

- **Non-blocking libuv IOCP cooperation in `startMessagePump({ mode: "wait" })`**:
  - Replaced the synchronous `MsgWaitForMultipleObjectsEx` `setImmediate` loop in `startMessagePump({ mode: "wait" })` (`src/pump.ts`) with a libuv-cooperative timer + adaptive non-blocking `setImmediate` `PeekMessageW` burst drain. `PostQueuedCompletionStatus` completions on libuv's IOCP (`node-ctypes` `callAsync`, `ThreadSafeFunction` free-threaded COM callbacks, `fs.promises`, `fetch`, and `Worker` messages) now wake immediately (< 0.05 ms instead of stalling for a 15.6 ms Windows timer quantum per operation) while consecutive Win32 / STA COM / UI message bursts continue to drain without timer delay and cleanly honor `ref: false` and re-entrant `stop()`.

## [0.4.4] - 2026-12-26

### Fixed

- **Constrained generic `InterfacePointer<I>` and `SyncPointer<I>` TypeScript inference**:
  - Guarded `any` (`0 extends 1 & T ? Omit<any, keyof COMPointer> : NonNullable<T>`) directly inside the distributive `InterfaceMethods<I>` and `SyncInterfaceMethods<I>` conditional types in `src/interface.ts` instead of introducing an `infer U extends object` constraint in `WithoutPointerMembers<T>`, so constrained generic helpers (`<I extends typeof SomeInterface>(ptr: InterfacePointer<I>)`) preserve all interface methods, properties, asymmetric `get`/`set` variance, and `sync(ptr)` signatures alongside unconstrained `<I extends InterfaceDef<any>>` pointers.

## [0.4.3] - 2026-12-25

### Changed

- Updated `node-ctypes` dependency to `^2.20.0`.

### Fixed

- **Asymmetric `get` / `set` TypeScript property accessors, derived property inheritance & `InterfacePointer<I>` variance preservation**:
  - `generateModule()` (`src/typelib/generate.ts`) now emits distinct `get` and `set` TypeScript accessors whenever a writable COM property's input type (`propput`, `propputref`, `DISPPROPERTY`, or `DISPMETHOD` `propput`/`propputref`) differs from its `propget` output type, emits write-only `set` accessors when no `propget` exists, inherits base `propget`/`propput`/`propputref` specs when a derived interface extends an inherited property, re-emits inherited asymmetric/write-only properties when `Omit<...>` is used for shadowed members, and emits `Uint8Array` instead of Node-global `Buffer` so generated files compile without `@types/node`.
  - `COMInterface` (`src/interface.ts`) now merges inherited `propget`/`propput`/`propputref` descriptors at runtime when a derived interface adds a setter or getter to an inherited property; `COMPointer.prototype.interface` (`src/pointer.ts`) is now a prototype getter; and `MethodsOf`, `SyncMethodsOf`, `PropertiesOf`, `InterfacePointer<I>`, and `SyncPointer<I>` exclude `COMPointer` prototype collisions at definition time (`WithoutPointerMembers<T>`) instead of flattening `get`/`set` variance via `Omit<InterfaceMethods<I>, keyof COMPointer>`.
- **`COMObject` partial-interface forwarding, outer-refcount stabilization & pointer/string callback ABI**:
  - When a `COMObject` attaches an inner object via `setAggregateInner(inner)` and only implements a subset of methods on an interface in `_com_interfaces_`, unimplemented vtable slots (including MSVC `sret` struct returns, raw `c_char_p`/`c_wchar_p` strings, and `POINTER(T)` returns) forward losslessly to `inner` when it supports the declaring interface IID, stabilizing `outer.refCount` around transient inner `QueryInterface`/`Release` probes (`#forwardToInner` and `supportsInterface`) so true COM aggregates at `refCount === 0` never prematurely trigger `_final_release_()`.
  - `vtableFor` now maps `POINTER(T)` and function-pointer `STDMETHOD` return types to `c_void_p` so `COMObject` supports pointer-returning methods natively, and `CoCreateFreeThreadedMarshaler` now accepts a `COMObject` (`{ addressOf(): bigint }`) directly in addition to `COMPointer` and `bigint`.
- **`IDispatch` server `DISPPARAMS` / `GetIDsOfNames` bounds validation & `VariantEnumerator.Next` atomicity**:
  - `dispatchInvoke` and `dispatchGetIDsOfNames` (`src/server/automation.ts`) now validate `cNamedArgs <= cArgs`, non-null `rgvarg` / `rgdispidNamedArgs` pointers, and `cNames === 0` / clamped `rgDispId` writes (`E_INVALIDARG` / `E_POINTER`).
  - `VariantEnumerator.Next` (`IEnumVARIANT::Next`) returns `E_INVALIDARG` when `celt > 1` and `pCeltFetched` is `NULL`, initializes `*pCeltFetched = 0`, and converts batch items before writing `rgVar` so partial conversion errors call `clearVariant` on already-allocated `VARIANT`s without leaking native resources.
- **CLI `--js` temporary `.ts` cleanup, `Disposable` lib & Node 24+ `require(esm)` exports**:
  - `node-comtypes generate ... --js` (`src/cli.ts`) removes the intermediate `.ts` file inside a `finally` block on compile failure and includes `lib.esnext.disposable.d.ts`.
  - Added `"default"` export conditions to `package.json` `"exports"` so `NodeNext` CommonJS output loads cleanly via Node 24+ `require(esm)`.

## [0.4.2] - 2026-12-22

### Changed

- Updated `node-ctypes` dependency to `^2.19.0`.

## [0.4.1] - 2026-12-14

### Changed

- Updated `node-ctypes` dependency to `^2.18.2`.

### Fixed

- Narrowed `copyStruct` cast to `ctypes.StructureClass` to match `ctypes.sizeof` typings in `node-ctypes` 2.18.
- Updated the `active-directory` example to use `Structure.from_buffer` for `node-ctypes` 2.16+ compatibility.

## [0.4.0] - 2026-11-29

### Added

- **MSVC `sret` struct/union return ABI**: COM virtual methods (`STDMETHOD` and `COMMETHOD`) whose `restype` is a `node-ctypes` `Structure` or `Union` automatically pass a hidden return-buffer pointer (`void* (this, void* __sret, ...args)`) — covering 8-byte and larger by-value aggregate returns (e.g. Direct2D `D2D1_SIZE_F` / `D2D1_COLOR_F`, Direct3D descriptors) across synchronous calls, asynchronous executor calls, Electron mirror mode, and JavaScript `COMObject` servers.
- **`IRestrictedErrorInfo` support**:
  - Exported `IRestrictedErrorInfo`, `takeRestrictedErrorInfo(expectedHresult?)`, and `combase()` (from `@node-ctypes/comtypes/low-level`), plus optional `restrictedDescription`, `capabilitySid`, and `reference` fields on `COMErrorDetails`.
  - When a failing COM/WinRT object does not implement `ISupportErrorInfo`, both synchronous `errorInfoFor` and asynchronous COM executor error handling automatically fall back to `IRestrictedErrorInfo` (matching the failed `HRESULT`) to enrich `COMError`.
- **Agile, weak-reference and marshaling primitives**:
  - Exported `IAgileObject`, `IWeakReference`, `IWeakReferenceSource`, `IMarshal`, `resolveWeakReference(weak, iface)`, `CoCreateFreeThreadedMarshaler(outer?)`, and `WeakReference` (from `@node-ctypes/comtypes/server`).
  - `COMObject` provides built-in `GetWeakReference()` (resolving to `null` without resurrection once `refCount === 0`) and `enableFreeThreadedMarshaler()` (aggregating the Windows Free-Threaded Marshaler in a dedicated slot with no reference-count cycle, compatible with `setAggregateInner`).
- **COM aggregation, delegation and low-latency message pump**:
  - Added `COMObject.addressOf()`, `setAggregateInner()`, `delegateInterface()`, `undelegateInterface()`, and `releaseAggregate()`.
  - Added `waitAndPumpMessages()` and `startMessagePump({ mode: "wait" })` using Win32 wait-based wakeups.
- **Documentation**: added modular guides in `guides/`, `examples/README.md`, TypeDoc configuration (`npm run docs`), and GitHub Pages workflow.

### Changed

- Updated `node-ctypes` dependency to `^2.16.0`.
- **Compatibility with `node-ctypes` CPython 3.14 parity**:
  - `new GUID(buffer)` now copies the 16 bytes (matching `node-ctypes` / CPython `Structure(bytes)` semantics); use `GUID.from_buffer(buffer)` for an in-place view. `new VARIANT(buffer)` explicitly returns a `VARIANT.from_buffer(buffer)` view.
  - `COMMETHOD`, `POINTER(T)`, and `COMObject` server marshaling now accept both `ctypes.Structure` and `ctypes.Union` (after `Union` was separated from `Structure` in `node-ctypes`) and work with callable `POINTER(T)` classes.
  - Aligned exported `version` constant in `src/index.ts` with `package.json`.

### Performance

- Optimized hot paths: cached vtable slot bindings per interface/vtable, `COMPointer` fast paths, zero-allocation GUID string formatting (`readGuidString`), and direct fast paths for zero-argument and single-scalar-out `COMMETHOD`s.

### Fixed

- **Executor generation race**: `referenceForExecutor()` and `COMPointer` proxy routing now capture a consistent executor instance and generation, releasing in-flight `IGlobalInterfaceTable` pointers if `finalize()` runs mid-marshal.
- **Bounded native caches**: capped `functionCache` (`4096` entries per prototype) and `vtableMethodCaches` (`1024` vtables per interface) to prevent unbounded growth in long-running processes with dynamic DLLs or transient proxies.
- **Deterministic teardown and cleanup**: cleared cached `typeLibraries` on apartment teardown; disconnected advised `ConnectionPoint` sinks automatically on `ConnectionPoint._final_release_()` and on container final release when no COM client holds the connection point; auto-disconnected `GetEvents` subscriptions on apartment teardown.
- **Electron mirror mode (`NODE_CTYPES_NO_EXTERNAL_BUFFERS=1`)**: hardened `structureBytes`, `VARIANT.copy()`, and `IDispatch` named/put/`EXCEPINFO` buffer synchronization.

## [0.3.1] - 2026-11-22

### Fixed

- Added full support for mirrored buffers (`NODE_CTYPES_NO_EXTERNAL_BUFFERS=1` / Electron) across `VARIANT`, `COMMETHOD`, `IDispatch`, and type library helpers.
- Updated `node-ctypes` dependency to `^2.15.2`.

## [0.3.0] - 2026-11-20

### Changed

- Updated `node-ctypes` dependency and aligned bindings with the latest runtime API.

## [0.2.0] - 2026-11-11

### Added

- Dedicated MTA COM executor (`node-ctypes` `Executor`): interface methods return promises by default so slow COM calls do not block the JavaScript event loop; properties remain synchronous and `sync(pointer)` provides synchronous views.
- Cooperative cancellation via `run()` / `AbortSignal`, `stats()`, and `finalize()`.
- Updated `FLOWS.md` for the asynchronous execution model.

## [0.1.1] - 2026-11-10

### Fixed

- Kept `SAFEARRAY` conversion checks scoped to the Windows test suite and constrained CI to Windows x64 and ARM64.

## [0.1.0] - 2026-11-10

### Added

- Initial release of `@node-ctypes/comtypes`: COM apartments, `GUID`, `HRESULT`, `COMError`, `COMPointer`, `COMInterface` (`STDMETHOD`, `COMMETHOD`, `DISPMETHOD`, `DISPPROPERTY`), OLE Automation (`IDispatch`, `VARIANT`, `SAFEARRAY`, `ByRef`, `VT_RECORD`), type library loading/generation (`GetModule`, `node-comtypes` CLI), `COMObject` servers, connection points/events, cross-thread marshaling (`GlobalInterfaceTable`), and `LocalServer32` registration.
