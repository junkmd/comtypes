"""Static definitions for OLE embedded objects.

Creation functions (`OleRegEnumVerbs`, `CreateOleAdviseHolder`)
are not part of this module yet: their public signatures are
still to be discussed.
"""

from ctypes import (
    HRESULT,
    POINTER,
    Structure,
    byref,
    c_long,
    c_ulong,
    c_void_p,
    c_wchar_p,
    memmove,
    sizeof,
)
from ctypes.wintypes import BOOL, DWORD, HWND, LONG, MSG, RECT, SIZEL
from typing import TYPE_CHECKING, Optional

from comtypes import COMMETHOD, GUID, IUnknown
from comtypes.dataobject import IAdviseSink, IDataObject, IEnumSTATDATA
from comtypes.malloc import _CoTaskMemFree
from comtypes.monikers import IBindCtx, IMoniker
from comtypes.util import cast_field
from comtypes.viewobject import tagLOGPALETTE

if TYPE_CHECKING:
    from comtypes import hints  # type: ignore

__all__ = [
    "IEnumOLEVERB",
    "IEnumUnknown",
    "IOleAdviseHolder",
    "IOleClientSite",
    "IOleContainer",
    "IOleObject",
    "IParseDisplayName",
    "tagOLEVERB",
]

LPOLESTR = LPCOLESTR = c_wchar_p


class tagOLEVERB(Structure):
    """A verb an object supports.

    https://learn.microsoft.com/en-us/windows/win32/api/oleidl/ns-oleidl-oleverb

    Unlike the generated-module class, where the caller must free
    a returned `lpszVerbName` with `CoTaskMemFree`, values returned
    through this class own a copy of the name and the callee's
    allocation is already freed: do not free `lpszVerbName`.  The
    automatic freeing only runs for out-parameter conversion;
    array elements (`Next` with `celt > 1`) and embedded structure
    fields are outside this contract.  `fuFlags` holds menu-item
    flags (`MF_*`), which are not defined in this module.
    """

    _fields_ = [
        ("lVerb", LONG),
        ("lpszVerbName", LPOLESTR),
        ("fuFlags", DWORD),
        ("grfAttribs", DWORD),
    ]

    def __ctypes_from_outparam__(self) -> "hints.Self":
        # Same copy-and-free as `tagSTATSTG.pwcsName`; clearing
        # both fields first keeps a repeated conversion or a
        # failed assignment from double-freeing or dangling.
        result = type(self)()
        memmove(byref(result), byref(self), sizeof(self))
        value = self.lpszVerbName
        name_ptr = cast_field(self, "lpszVerbName", c_void_p)
        self.lpszVerbName = None
        result.lpszVerbName = None
        try:
            result.lpszVerbName = value
        finally:
            _CoTaskMemFree(name_ptr)
        return result


OLEVERB = tagOLEVERB


class IEnumOLEVERB(IUnknown):
    """Enumerates the verbs available for an object.

    https://learn.microsoft.com/en-us/windows/win32/api/oleidl/nn-oleidl-ienumoleverb

    Iteration and indexing fetch one element at a time
    (`celt == 1`), so each returned value carries the static
    `tagOLEVERB` automatic-freeing contract.  Calling `Next`
    with `celt > 1` is outside that contract.
    """

    _iid_ = GUID("{00000104-0000-0000-C000-000000000046}")
    _idlflags_ = []

    if TYPE_CHECKING:  # commembers

        def Next(self, celt: int) -> tuple[tagOLEVERB, int]: ...
        def Skip(self, celt: int) -> hints.Hresult: ...
        def Reset(self) -> hints.Hresult: ...
        def Clone(self) -> "IEnumOLEVERB": ...

    def __iter__(self) -> "hints.Self":
        return self

    def __next__(self) -> tagOLEVERB:
        item, fetched = self.Next(1)
        if fetched:
            return item
        raise StopIteration

    def __getitem__(self, index: int) -> tagOLEVERB:
        # Like `IEnumVARIANT.__getitem__`, this resets the
        # enumerator first, destroying the current position.
        self.Reset()
        self.Skip(index)
        item, fetched = self.Next(1)
        if fetched:
            return item
        raise IndexError(index)


class IEnumUnknown(IUnknown):
    """Enumerates objects with the `IUnknown` interface.

    https://learn.microsoft.com/en-us/windows/win32/api/objidl/nn-objidl-ienumunknown

    Iteration and indexing fetch one element at a time
    (`celt == 1`); each returned pointer is an owning reference.
    Calling `Next` with `celt > 1` returns only the first
    element through the high-level conversion, so it is outside
    this contract.
    """

    _iid_ = GUID("{00000100-0000-0000-C000-000000000046}")
    _idlflags_ = []

    if TYPE_CHECKING:  # commembers

        def Next(self, celt: int) -> tuple[IUnknown, int]: ...
        def Skip(self, celt: int) -> hints.Hresult: ...
        def Reset(self) -> hints.Hresult: ...
        def Clone(self) -> "IEnumUnknown": ...

    def __iter__(self) -> "hints.Self":
        return self

    def __next__(self) -> IUnknown:
        item, fetched = self.Next(1)
        if fetched:
            return item
        raise StopIteration

    def __getitem__(self, index: int) -> IUnknown:
        self.Reset()
        self.Skip(index)
        item, fetched = self.Next(1)
        if fetched:
            return item
        raise IndexError(index)


# Assigned after the class bodies because `Clone` references the
# enumerator itself.  Method names are the local spellings
# (`Next`, not `RemoteNext`).
IEnumOLEVERB._methods_ = [
    COMMETHOD(
        [],
        HRESULT,
        "Next",
        (["in"], c_ulong, "celt"),
        (["out"], POINTER(tagOLEVERB), "rgelt"),
        (["out"], POINTER(c_ulong), "pceltFetched"),
    ),
    COMMETHOD([], HRESULT, "Skip", (["in"], c_ulong, "celt")),
    COMMETHOD([], HRESULT, "Reset"),
    COMMETHOD(
        [], HRESULT, "Clone", (["out"], POINTER(POINTER(IEnumOLEVERB)), "ppenum")
    ),
]

IEnumUnknown._methods_ = [
    COMMETHOD(
        [],
        HRESULT,
        "Next",
        (["in"], c_ulong, "celt"),
        (["out"], POINTER(POINTER(IUnknown)), "rgelt"),
        (["out"], POINTER(c_ulong), "pceltFetched"),
    ),
    COMMETHOD([], HRESULT, "Skip", (["in"], c_ulong, "celt")),
    COMMETHOD([], HRESULT, "Reset"),
    COMMETHOD(
        [], HRESULT, "Clone", (["out"], POINTER(POINTER(IEnumUnknown)), "ppenum")
    ),
]


class IParseDisplayName(IUnknown):
    """Parses a displayable name string into a moniker.

    https://learn.microsoft.com/en-us/windows/win32/api/oleidl/nn-oleidl-iparsedisplayname
    """

    _iid_ = GUID("{0000011A-0000-0000-C000-000000000046}")
    _idlflags_ = []

    if TYPE_CHECKING:  # commembers

        def ParseDisplayName(
            self, pbc: IBindCtx, pszDisplayName: str
        ) -> tuple[int, IMoniker]: ...

    _methods_ = [
        COMMETHOD(
            [],
            HRESULT,
            "ParseDisplayName",
            (["in"], POINTER(IBindCtx), "pbc"),
            (["in"], LPOLESTR, "pszDisplayName"),
            (["out"], POINTER(c_ulong), "pchEaten"),
            (["out"], POINTER(POINTER(IMoniker)), "ppmkOut"),
        ),
    ]


class IOleContainer(IParseDisplayName):
    """Enumerates objects in a compound document.

    https://learn.microsoft.com/en-us/windows/win32/api/oleidl/nn-oleidl-iolecontainer
    """

    _iid_ = GUID("{0000011B-0000-0000-C000-000000000046}")
    _idlflags_ = []

    if TYPE_CHECKING:  # commembers

        def EnumObjects(self, grfFlags: int) -> IEnumUnknown: ...
        def LockContainer(self, fLock: bool) -> hints.Hresult: ...

    _methods_ = [
        COMMETHOD(
            [],
            HRESULT,
            "EnumObjects",
            (["in"], DWORD, "grfFlags"),
            (["out"], POINTER(POINTER(IEnumUnknown)), "ppenum"),
        ),
        COMMETHOD([], HRESULT, "LockContainer", (["in"], BOOL, "fLock")),
    ]


class IOleClientSite(IUnknown):
    """The embedded object's interface to its display site.

    https://learn.microsoft.com/en-us/windows/win32/api/oleidl/nn-oleidl-ioleclientsite
    """

    _iid_ = GUID("{00000118-0000-0000-C000-000000000046}")
    _idlflags_ = []

    if TYPE_CHECKING:  # commembers

        def SaveObject(self) -> hints.Hresult: ...
        def GetMoniker(self, dwAssign: int, dwWhichMoniker: int) -> IMoniker: ...
        def GetContainer(self) -> IOleContainer: ...
        def ShowObject(self) -> hints.Hresult: ...
        def OnShowWindow(self, fShow: bool) -> hints.Hresult: ...
        def RequestNewObjectLayout(self) -> hints.Hresult: ...

    _methods_ = [
        COMMETHOD([], HRESULT, "SaveObject"),
        COMMETHOD(
            [],
            HRESULT,
            "GetMoniker",
            (["in"], DWORD, "dwAssign"),
            (["in"], DWORD, "dwWhichMoniker"),
            (["out"], POINTER(POINTER(IMoniker)), "ppmk"),
        ),
        COMMETHOD(
            [],
            HRESULT,
            "GetContainer",
            (["out"], POINTER(POINTER(IOleContainer)), "ppContainer"),
        ),
        COMMETHOD([], HRESULT, "ShowObject"),
        COMMETHOD([], HRESULT, "OnShowWindow", (["in"], BOOL, "fShow")),
        COMMETHOD([], HRESULT, "RequestNewObjectLayout"),
    ]


class IOleObject(IUnknown):
    """Basic functionality of an embedded object to its container.

    https://learn.microsoft.com/en-us/windows/win32/api/oleidl/nn-oleidl-ioleobject
    """

    _iid_ = GUID("{00000112-0000-0000-C000-000000000046}")
    _idlflags_ = []

    if TYPE_CHECKING:  # commembers

        def SetClientSite(
            self, pClientSite: Optional[IOleClientSite]
        ) -> hints.Hresult: ...
        def GetClientSite(self) -> IOleClientSite: ...
        def SetHostNames(
            self, szContainerApp: str, szContainerObj: Optional[str]
        ) -> hints.Hresult: ...
        def Close(self, dwSaveOption: int) -> hints.Hresult: ...
        def SetMoniker(
            self, dwWhichMoniker: int, pmk: Optional[IMoniker]
        ) -> hints.Hresult: ...
        def GetMoniker(self, dwAssign: int, dwWhichMoniker: int) -> IMoniker: ...
        def InitFromData(
            self, pDataObject: Optional[IDataObject], fCreation: bool, dwReserved: int
        ) -> hints.Hresult: ...
        def GetClipboardData(self, dwReserved: int) -> IDataObject: ...
        def DoVerb(
            self,
            iVerb: int,
            lpmsg: Optional[MSG],
            pActiveSite: Optional[IOleClientSite],
            lindex: int,
            hwndParent: Optional[int],
            lprcPosRect: Optional[RECT],
        ) -> hints.Hresult: ...
        def EnumVerbs(self) -> IEnumOLEVERB: ...
        def Update(self) -> hints.Hresult: ...
        def IsUpToDate(self) -> hints.Hresult: ...
        def GetUserClassID(self) -> GUID: ...
        def SetExtent(self, dwDrawAspect: int, psizel: SIZEL) -> hints.Hresult: ...
        def GetExtent(self, dwDrawAspect: int) -> SIZEL: ...
        def Advise(self, pAdvSink: IAdviseSink) -> int: ...
        def Unadvise(self, dwConnection: int) -> hints.Hresult: ...
        def EnumAdvise(self) -> IEnumSTATDATA: ...
        def GetMiscStatus(self, dwAspect: int) -> int: ...
        def SetColorScheme(self, pLogpal: tagLOGPALETTE) -> hints.Hresult: ...

    def GetUserType(self, dwFormOfType: int) -> str:
        # The returned string is allocated with `CoTaskMemAlloc`
        # and must be freed by the caller; the generated
        # out-parameter conversion would return the `str` without
        # freeing it.  Same pattern as `IPersistFile.GetCurFile`.
        p = c_wchar_p()
        self.__com_GetUserType(dwFormOfType, byref(p))  # type: ignore[attr-defined]
        try:
            result = p.value
        finally:
            _CoTaskMemFree(p)
        return result  # type: ignore[return-value]

    _methods_ = [
        COMMETHOD(
            [],
            HRESULT,
            "SetClientSite",
            (["in"], POINTER(IOleClientSite), "pClientSite"),
        ),
        COMMETHOD(
            [],
            HRESULT,
            "GetClientSite",
            (["out"], POINTER(POINTER(IOleClientSite)), "ppClientSite"),
        ),
        COMMETHOD(
            [],
            HRESULT,
            "SetHostNames",
            (["in"], LPCOLESTR, "szContainerApp"),
            (["in"], LPCOLESTR, "szContainerObj"),
        ),
        COMMETHOD([], HRESULT, "Close", (["in"], DWORD, "dwSaveOption")),
        COMMETHOD(
            [],
            HRESULT,
            "SetMoniker",
            (["in"], DWORD, "dwWhichMoniker"),
            (["in"], POINTER(IMoniker), "pmk"),
        ),
        COMMETHOD(
            [],
            HRESULT,
            "GetMoniker",
            (["in"], DWORD, "dwAssign"),
            (["in"], DWORD, "dwWhichMoniker"),
            (["out"], POINTER(POINTER(IMoniker)), "ppmk"),
        ),
        COMMETHOD(
            [],
            HRESULT,
            "InitFromData",
            (["in"], POINTER(IDataObject), "pDataObject"),
            (["in"], BOOL, "fCreation"),
            (["in"], DWORD, "dwReserved"),
        ),
        COMMETHOD(
            [],
            HRESULT,
            "GetClipboardData",
            (["in"], DWORD, "dwReserved"),
            (["out"], POINTER(POINTER(IDataObject)), "ppDataObject"),
        ),
        COMMETHOD(
            [],
            HRESULT,
            "DoVerb",
            (["in"], c_long, "iVerb"),
            (["in"], POINTER(MSG), "lpmsg"),
            (["in"], POINTER(IOleClientSite), "pActiveSite"),
            (["in"], c_long, "lindex"),
            (["in"], HWND, "hwndParent"),
            (["in"], POINTER(RECT), "lprcPosRect"),
        ),
        COMMETHOD(
            [],
            HRESULT,
            "EnumVerbs",
            (["out"], POINTER(POINTER(IEnumOLEVERB)), "ppEnumOleVerb"),
        ),
        COMMETHOD([], HRESULT, "Update"),
        COMMETHOD([], HRESULT, "IsUpToDate"),
        COMMETHOD([], HRESULT, "GetUserClassID", (["out"], POINTER(GUID), "pClsid")),
        COMMETHOD(
            [],
            HRESULT,
            "GetUserType",
            (["in"], DWORD, "dwFormOfType"),
            (["out"], POINTER(LPOLESTR), "pszUserType"),
        ),
        COMMETHOD(
            [],
            HRESULT,
            "SetExtent",
            (["in"], DWORD, "dwDrawAspect"),
            (["in"], POINTER(SIZEL), "psizel"),
        ),
        COMMETHOD(
            [],
            HRESULT,
            "GetExtent",
            (["in"], DWORD, "dwDrawAspect"),
            (["out"], POINTER(SIZEL), "psizel"),
        ),
        COMMETHOD(
            [],
            HRESULT,
            "Advise",
            (["in"], POINTER(IAdviseSink), "pAdvSink"),
            (["out"], POINTER(DWORD), "pdwConnection"),
        ),
        COMMETHOD([], HRESULT, "Unadvise", (["in"], DWORD, "dwConnection")),
        COMMETHOD(
            [],
            HRESULT,
            "EnumAdvise",
            (["out"], POINTER(POINTER(IEnumSTATDATA)), "ppenumAdvise"),
        ),
        COMMETHOD(
            [],
            HRESULT,
            "GetMiscStatus",
            (["in"], DWORD, "dwAspect"),
            (["out"], POINTER(DWORD), "pdwStatus"),
        ),
        COMMETHOD(
            [],
            HRESULT,
            "SetColorScheme",
            (["in"], POINTER(tagLOGPALETTE), "pLogpal"),
        ),
    ]


class IOleAdviseHolder(IUnknown):
    """Manages advisory connections in an object server.

    https://learn.microsoft.com/en-us/windows/win32/api/oleidl/nn-oleidl-ioleadviseholder
    """

    _iid_ = GUID("{00000111-0000-0000-C000-000000000046}")
    _idlflags_ = []

    if TYPE_CHECKING:  # commembers

        def Advise(self, pAdvSink: IAdviseSink) -> int: ...
        def Unadvise(self, dwConnection: int) -> hints.Hresult: ...
        def EnumAdvise(self) -> IEnumSTATDATA: ...
        def SendOnRename(self, pmk: IMoniker) -> hints.Hresult: ...
        def SendOnSave(self) -> hints.Hresult: ...
        def SendOnClose(self) -> hints.Hresult: ...

    _methods_ = [
        COMMETHOD(
            [],
            HRESULT,
            "Advise",
            (["in"], POINTER(IAdviseSink), "pAdvSink"),
            (["out"], POINTER(DWORD), "pdwConnection"),
        ),
        COMMETHOD([], HRESULT, "Unadvise", (["in"], DWORD, "dwConnection")),
        COMMETHOD(
            [],
            HRESULT,
            "EnumAdvise",
            (["out"], POINTER(POINTER(IEnumSTATDATA)), "ppenumAdvise"),
        ),
        COMMETHOD([], HRESULT, "SendOnRename", (["in"], POINTER(IMoniker), "pmk")),
        COMMETHOD([], HRESULT, "SendOnSave"),
        COMMETHOD([], HRESULT, "SendOnClose"),
    ]


# https://learn.microsoft.com/en-us/windows/win32/api/oleidl/ne-oleidl-oleclose
OLECLOSE_SAVEIFDIRTY = 0
OLECLOSE_NOSAVE = 1
OLECLOSE_PROMPTSAVE = 2

# https://learn.microsoft.com/en-us/windows/win32/api/oleidl/ne-oleidl-olewhichmk
OLEWHICHMK_CONTAINER = 1
OLEWHICHMK_OBJREL = 2
OLEWHICHMK_OBJFULL = 3

# https://learn.microsoft.com/en-us/windows/win32/api/oleidl/ne-oleidl-olecontf
OLECONTF_EMBEDDINGS = 1
OLECONTF_LINKS = 2
OLECONTF_OTHERS = 4
OLECONTF_ONLYUSER = 8
OLECONTF_ONLYIFRUNNING = 16

# Standard verb IDs; objects may define additional positive IDs.
# https://learn.microsoft.com/en-us/windows/win32/api/oleidl/ne-oleidl-oleiverb
OLEIVERB_PRIMARY = 0
OLEIVERB_SHOW = -1
OLEIVERB_OPEN = -2
OLEIVERB_HIDE = -3
OLEIVERB_UIACTIVATE = -4
OLEIVERB_INPLACEACTIVATE = -5
OLEIVERB_DISCARDUNDOSTATE = -6
OLEIVERB_PROPERTIES = -7

# https://learn.microsoft.com/en-us/windows/win32/api/oleidl/ne-oleidl-olegetmoniker
OLEGETMONIKER_ONLYIFTHERE = 1
OLEGETMONIKER_FORCEASSIGN = 2
OLEGETMONIKER_UNASSIGN = 3
OLEGETMONIKER_TEMPFORUSER = 4

# https://learn.microsoft.com/en-us/windows/win32/api/oleidl/ne-oleidl-userclasstype
USERCLASSTYPE_FULL = 1
USERCLASSTYPE_SHORT = 2
USERCLASSTYPE_APPNAME = 3

# https://learn.microsoft.com/en-us/windows/win32/api/oleidl/ne-oleidl-oleverbattrib
OLEVERBATTRIB_NEVERDIRTIES = 1
OLEVERBATTRIB_ONCONTAINERMENU = 2

# Returned by verb enumeration when the class has no verbs.
OLEOBJ_E_NOVERBS = -2147221120  # 0x80040180


__known_symbols__ = [
    "IEnumOLEVERB",
    "IEnumUnknown",
    "IOleAdviseHolder",
    "IOleClientSite",
    "IOleContainer",
    "IOleObject",
    "IParseDisplayName",
    "OLEVERB",
    "tagOLEVERB",
]
