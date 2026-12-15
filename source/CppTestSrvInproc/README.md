# In-Process COM Test Server

This directory holds a first-party, in-process (DLL) native C++ COM test server used as a test double for the `comtypes` test suite.

It exists for behavior that can only be verified in-process: interfaces declared `[local]` in IDL (such as `IViewObjectEx`), methods taking an HDC, and apartment or lifetime semantics that marshaling would hide. Marshaling verification stays with the out-of-process server in `source/CppTestSrv`. The two servers are deliberately separate and share no code, so each stays minimal for its own purpose.

## Building and registering

Build with the MSVC environment matching the Python architecture that will load the DLL, then register with `regsvr32`:

```bat
nmake /f Makefile
regsvr32 /s cpp_test_srv_inproc.dll
regsvr32 /u /s cpp_test_srv_inproc.dll
```

Registration writes only each coclass's `CLSID` and ProgID keys under `HKEY_CLASSES_ROOT`, with `InprocServer32` pointing at the DLL and `ThreadingModel` set to `Apartment`. Unregistration deletes those keys and is idempotent.

## Policies

- Add a double here only when the behavior cannot be verified out-of-process or in pure Python. Keep each double minimal and focused on one testing objective.
- Prefer standard interfaces, which need no IDL or type library; a coclass is then just a CLSID/ProgID registration. Generate a new, unique GUID for each coclass and never change an existing one.
- Follow COM ownership conventions strictly: every interface pointer handed out carries a reference owned by the caller, and retained pointers are released when overwritten or destroyed.
- Validate arguments and return documented `HRESULT` codes instead of crashing, since a fault in this DLL terminates the test process.
- Python tests must skip cleanly when the DLL is not registered, without hiding assertion failures when it is.
- Keep the Makefile, the `.def` exports, the registration code, and the Python tests synchronized, and verify both x86 and x64 in CI.

## Current doubles

- `Comtypes.InprocPersistTest` (`{D252AAD0-4901-4E30-8D68-4C0B7E77DDD9}`): an `IPersist` whose `GetClassID` returns its own CLSID, used as a smoke test of registration, activation, `QueryInterface` identity, and release against a real external DLL.
- `Comtypes.InprocViewObjectTest` (`{393C890F-00A6-422A-9AC0-356620058FDD}`): a minimal real view object implementing `IViewObject`, `IViewObject2`, and `IViewObjectEx`, declaring a two-entry palette through `GetColorSet` and drawing with exactly those colors in `Draw`.
