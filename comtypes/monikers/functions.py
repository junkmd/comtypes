from ctypes import HRESULT, POINTER, OleDLL, byref
from ctypes.wintypes import DWORD, LPCOLESTR

from comtypes import GUID, IUnknown
from comtypes.monikers.interfaces import IBindCtx, IMoniker, IRunningObjectTable

_ole32 = OleDLL("ole32")

_GetRunningObjectTable = _ole32.GetRunningObjectTable
_GetRunningObjectTable.argtypes = [DWORD, POINTER(POINTER(IRunningObjectTable))]
_GetRunningObjectTable.restype = HRESULT


def GetRunningObjectTable() -> IRunningObjectTable:
    """Returns a pointer to the interface for the local ROT.

    https://learn.microsoft.com/en-us/windows/win32/api/objbase/nf-objbase-getrunningobjecttable
    """
    rot = POINTER(IRunningObjectTable)()
    # The first parameter is reserved and must be 0.
    _GetRunningObjectTable(0, byref(rot))
    return rot  # type: ignore


_CreateBindCtx = _ole32.CreateBindCtx
_CreateBindCtx.argtypes = [DWORD, POINTER(POINTER(IBindCtx))]
_CreateBindCtx.restype = HRESULT


def CreateBindCtx() -> IBindCtx:
    """Returns a pointer to the interface that provides information about a specific
    moniker-binding operation.

    https://learn.microsoft.com/en-us/windows/win32/api/objbase/nf-objbase-createbindctx
    """
    bctx = POINTER(IBindCtx)()
    # The first parameter is reserved and must be 0.
    _CreateBindCtx(0, byref(bctx))
    return bctx  # type: ignore


_CreateAntiMoniker = _ole32.CreateAntiMoniker
_CreateAntiMoniker.argtypes = [POINTER(POINTER(IMoniker))]
_CreateAntiMoniker.restype = HRESULT


def CreateAntiMoniker() -> IMoniker:
    """Creates an anti-moniker.

    https://learn.microsoft.com/en-us/windows/win32/api/objbase/nf-objbase-createantimoniker
    """
    mon = POINTER(IMoniker)()
    _CreateAntiMoniker(byref(mon))
    return mon  # type: ignore


_CreateClassMoniker = _ole32.CreateClassMoniker
_CreateClassMoniker.argtypes = [POINTER(GUID), POINTER(POINTER(IMoniker))]
_CreateClassMoniker.restype = HRESULT


def CreateClassMoniker(rclsid: GUID) -> IMoniker:
    """Creates a class moniker.

    https://learn.microsoft.com/en-us/windows/win32/api/objbase/nf-objbase-createclassmoniker
    """
    mon = POINTER(IMoniker)()
    _CreateClassMoniker(byref(rclsid), byref(mon))
    return mon  # type: ignore


_CreateFileMoniker = _ole32.CreateFileMoniker
_CreateFileMoniker.argtypes = [LPCOLESTR, POINTER(POINTER(IMoniker))]
_CreateFileMoniker.restype = HRESULT


def CreateFileMoniker(lpszPathName: str) -> IMoniker:
    """Creates a file moniker.

    https://learn.microsoft.com/en-us/windows/win32/api/objbase/nf-objbase-createfilemoniker
    """
    mon = POINTER(IMoniker)()
    _CreateFileMoniker(lpszPathName, byref(mon))
    return mon  # type: ignore


_CreateItemMoniker = _ole32.CreateItemMoniker
_CreateItemMoniker.argtypes = [LPCOLESTR, LPCOLESTR, POINTER(POINTER(IMoniker))]
_CreateItemMoniker.restype = HRESULT


def CreateItemMoniker(lpszDelim: str, lpszItem: str) -> IMoniker:
    """Creates an item moniker.

    https://learn.microsoft.com/en-us/windows/win32/api/objbase/nf-objbase-createitemmoniker
    """
    mon = POINTER(IMoniker)()
    _CreateItemMoniker(lpszDelim, lpszItem, byref(mon))
    return mon  # type: ignore


_CreateObjrefMoniker = _ole32.CreateObjrefMoniker
_CreateObjrefMoniker.argtypes = [POINTER(POINTER(IUnknown)), POINTER(POINTER(IMoniker))]
_CreateObjrefMoniker.restype = HRESULT


def CreateObjrefMoniker(punk: IUnknown) -> IMoniker:
    """Creates an OBJREF moniker.

    https://learn.microsoft.com/en-us/windows/win32/api/objbase/nf-objbase-createobjrefmoniker
    """
    mon = POINTER(IMoniker)()
    _CreateObjrefMoniker(byref(punk), byref(mon))
    return mon  # type: ignore


_CreatePointerMoniker = _ole32.CreatePointerMoniker
_CreatePointerMoniker.argtypes = [
    POINTER(POINTER(IUnknown)),
    POINTER(POINTER(IMoniker)),
]
_CreatePointerMoniker.restype = HRESULT


def CreatePointerMoniker(punk: IUnknown) -> IMoniker:
    """Creates a pointer moniker.

    https://learn.microsoft.com/en-us/windows/win32/api/objbase/nf-objbase-createpointermoniker
    """
    mon = POINTER(IMoniker)()
    _CreatePointerMoniker(byref(punk), byref(mon))
    return mon  # type: ignore
