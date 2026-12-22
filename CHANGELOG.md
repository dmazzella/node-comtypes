# Changelog

All notable changes to `@node-ctypes/comtypes` are documented in this file.

The format is based on [Keep a Changelog](https://keepachangelog.com/en/1.1.0/),
and this project adheres to [Semantic Versioning](https://semver.org/spec/v2.0.0.html).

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
