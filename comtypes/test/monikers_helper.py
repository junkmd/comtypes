from ctypes import HRESULT, POINTER, OleDLL, byref, c_wchar_p
from ctypes.wintypes import DWORD

from comtypes import GUID, IUnknown
from comtypes.monikers import IBindCtx, IMoniker, IRunningObjectTable

# https://learn.microsoft.com/en-us/windows/win32/api/objidl/ne-objidl-mksys
MKSYS_NONE = 0
MKSYS_GENERICCOMPOSITE = 1
MKSYS_FILEMONIKER = 2
MKSYS_ANTIMONIKER = 3
MKSYS_ITEMMONIKER = 4
MKSYS_POINTERMONIKER = 5
MKSYS_CLASSMONIKER = 7
MKSYS_OBJREFMONIKER = 8
MKSYS_SESSIONMONIKER = 9
MKSYS_LUAMONIKER = 10

CLSID_CompositeMoniker = GUID("{00000309-0000-0000-c000-000000000046}")
CLSID_FileMoniker = GUID("{00000303-0000-0000-C000-000000000046}")
CLSID_AntiMoniker = GUID("{00000305-0000-0000-c000-000000000046}")
CLSID_ItemMoniker = GUID("{00000304-0000-0000-c000-000000000046}")
CLSID_PointerMoniker = GUID("{00000306-0000-0000-c000-000000000046}")
CLSID_ClassMoniker = GUID("{0000031A-0000-0000-C000-000000000046}")
CLSID_ObjrefMoniker = GUID("{00000327-0000-0000-c000-000000000046}")

ROTFLAGS_ALLOWANYCLIENT = 1
ROTFLAGS_REGISTRATIONKEEPSALIVE = 2

LPOLESTR = LPCOLESTR = c_wchar_p

_ole32 = OleDLL("ole32")

_CreateGenericComposite = _ole32.CreateGenericComposite
_CreateGenericComposite.argtypes = [
    POINTER(IMoniker),  # pmkFirst
    POINTER(IMoniker),  # pmkRest
    POINTER(POINTER(IMoniker)),  # ppmkComposite
]
_CreateGenericComposite.restype = HRESULT


def CreateGenericComposite(pmkFirst: IMoniker, pmkRest: IMoniker) -> IMoniker:
    """Creates a generic composite moniker from two existing monikers.

    https://learn.microsoft.com/en-us/windows/win32/api/objbase/nf-objbase-creategenericcompositemoniker
    """
    mon = POINTER(IMoniker)()
    _CreateGenericComposite(pmkFirst, pmkRest, byref(mon))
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


_CreatePointerMoniker = _ole32.CreatePointerMoniker
_CreatePointerMoniker.argtypes = [POINTER(IUnknown), POINTER(POINTER(IMoniker))]
_CreatePointerMoniker.restype = HRESULT


def CreatePointerMoniker(punk: IUnknown) -> IMoniker:
    """Creates a pointer moniker.

    https://learn.microsoft.com/en-us/windows/win32/api/objbase/nf-objbase-createpointermoniker
    """
    mon = POINTER(IMoniker)()
    _CreatePointerMoniker(punk, byref(mon))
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


_CreateObjrefMoniker = _ole32.CreateObjrefMoniker
_CreateObjrefMoniker.argtypes = [POINTER(IUnknown), POINTER(POINTER(IMoniker))]
_CreateObjrefMoniker.restype = HRESULT


def CreateObjrefMoniker(punk: IUnknown) -> IMoniker:
    """Creates an OBJREF moniker.

    https://learn.microsoft.com/en-us/windows/win32/api/objbase/nf-objbase-createobjrefmoniker
    """
    mon = POINTER(IMoniker)()
    _CreateObjrefMoniker(punk, byref(mon))
    return mon  # type: ignore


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


_MkParseDisplayName = _ole32.MkParseDisplayName
_MkParseDisplayName.argtypes = [
    POINTER(IBindCtx),
    LPCOLESTR,
    POINTER(DWORD),
    POINTER(POINTER(IMoniker)),
]
_MkParseDisplayName.restype = HRESULT


def MkParseDisplayName(pbc: IBindCtx, szUserName: str) -> tuple[int, IMoniker]:
    """Converts a string into a moniker.

    https://learn.microsoft.com/en-us/windows/win32/api/objbase/nf-objbase-mkparsedisplayname
    """
    eaten = DWORD()
    mon = POINTER(IMoniker)()
    _MkParseDisplayName(pbc, szUserName, byref(eaten), byref(mon))
    return eaten.value, mon  # type: ignore


# MKRREDUCE constants for IMoniker.Reduce
MKRREDUCE_ALL = 0
MKRREDUCE_THROUGHUSER = 65536
MKRREDUCE_TOUSER = 131072
MKRREDUCE_ONE = 196608

# Common COM Errors from Moniker/Binding Context operations
MK_E_NOINVERSE = -2147221012  # 0x800401EC
MK_E_NEEDGENERIC = -2147221022  # 0x800401E2
MK_E_SYNTAX = -2147221020  # 0x800401E4
MK_E_CANTOPENFILE = -2147221014  # 0x800401EA
MK_E_UNAVAILABLE = -2147221021  # 0x800401E3

# Common Structured Storage Errors
STG_E_FILENOTFOUND = -2147286785  # 0x80030002
STG_E_ACCESSDENIED = -2147287038  # 0x80030005
STG_E_OLDFORMAT = -2147286795  # 0x8003000E
