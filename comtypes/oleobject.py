from ctypes import HRESULT, POINTER, OleDLL, Structure, byref, c_ulong
from ctypes import c_wchar_p as LPCOLESTR
from ctypes import c_wchar_p as LPOLESTR
from ctypes.wintypes import BOOL, DWORD, HWND, LONG, MSG, RECT, SIZEL, ULONG
from typing import TYPE_CHECKING, Literal, Optional
from typing import Union as _UnionT

from comtypes import COMMETHOD, GUID, IUnknown
from comtypes.dataobject import IAdviseSink, IDataObject, IEnumSTATDATA
from comtypes.monikers import IBindCtx, IMoniker
from comtypes.viewobject import tagLOGPALETTE

if TYPE_CHECKING:
    from ctypes import _CArgObject, _Pointer

    from comtypes import hints  # type: ignore # noqa


class tagOLEVERB(Structure):
    # https://learn.microsoft.com/en-us/windows/win32/api/oleidl/ns-oleidl-oleverb
    _fields_ = [
        ("lVerb", LONG),
        ("lpszVerbName", LPOLESTR),
        ("fuFlags", DWORD),
        ("grfAttribs", DWORD),
    ]


class IEnumOLEVERB(IUnknown):
    # https://learn.microsoft.com/en-us/windows/win32/api/oleidl/nn-oleidl-ienumoleverb
    _iid_ = GUID("{00000103-0000-0000-C000-000000000046}")

    def __iter__(self) -> "hints.Self":
        return self

    def __next__(self) -> tagOLEVERB:
        item, fetched = self.Next(1)
        if fetched:
            return item
        raise StopIteration

    def __getitem__(self, index: int) -> tagOLEVERB:
        self.Reset()
        self.Skip(index)
        item, fetched = self.Next(1)
        if fetched:
            return item
        raise IndexError(index)

    if TYPE_CHECKING:  # commembers

        def Next(self, celt: int) -> tuple[tagOLEVERB, int]: ...
        def Skip(self, celt: int) -> hints.Hresult: ...
        def Reset(self) -> hints.Hresult: ...
        def Clone(self) -> "IEnumOLEVERB": ...


IEnumOLEVERB._methods_ = [
    COMMETHOD(
        [],
        HRESULT,
        "Next",
        (["in"], ULONG, "celt"),
        (["out"], POINTER(tagOLEVERB), "rgelt"),
        (["out"], POINTER(ULONG), "pceltFetched"),
    ),
    COMMETHOD([], HRESULT, "Skip", (["in"], ULONG, "celt")),
    COMMETHOD([], HRESULT, "Reset"),
    COMMETHOD(
        [],
        HRESULT,
        "Clone",
        (["out"], POINTER(POINTER(IEnumOLEVERB)), "ppenum"),
    ),
]


class IEnumUnknown(IUnknown):
    # https://learn.microsoft.com/en-us/windows/win32/api/objidl/nn-objidl-ienumunknown
    _iid_ = GUID("{00000100-0000-0000-C000-000000000046}")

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

    if TYPE_CHECKING:  # commembers

        def Next(self, celt: int) -> tuple[IUnknown, int]: ...
        def Skip(self, celt: int) -> hints.Hresult: ...
        def Reset(self) -> hints.Hresult: ...
        def Clone(self) -> "IEnumUnknown": ...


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
        [], HRESULT, "Clone", (["out"], POINTER(POINTER(IEnumUnknown)), "ppEnum")
    ),
]


class IParseDisplayName(IUnknown):
    # https://learn.microsoft.com/en-us/windows/win32/api/oleidl/nn-oleidl-iparsedisplayname
    _iid_ = GUID("{0000011A-0000-0000-C000-000000000046}")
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
            (["out"], POINTER(ULONG), "pchEaten"),
            (["out"], POINTER(POINTER(IMoniker)), "ppmkOut"),
        ),
    ]


class IOleContainer(IParseDisplayName):
    # https://learn.microsoft.com/en-us/windows/win32/api/oleidl/nn-oleidl-iolecontainer
    _iid_ = GUID("{0000011B-0000-0000-C000-000000000046}")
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
        COMMETHOD(
            [],
            HRESULT,
            "LockContainer",
            (["in"], BOOL, "fLock"),
        ),
    ]


class IOleClientSite(IUnknown):
    # https://learn.microsoft.com/en-us/windows/win32/api/oleidl/nn-oleidl-ioleclientsite
    _iid_ = GUID("{00000118-0000-0000-C000-000000000046}")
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
    # https://learn.microsoft.com/en-us/windows/win32/api/oleidl/nn-oleidl-ioleobject
    _iid_ = GUID("{00000112-0000-0000-C000-000000000046}")
    if TYPE_CHECKING:  # commembers

        def SetClientSite(self, pClientSite: IOleClientSite) -> hints.Hresult: ...
        def GetClientSite(self) -> IOleClientSite: ...
        def SetHostNames(
            self, szContainerApp: str, szContainerObj: Optional[str]
        ) -> hints.Hresult: ...
        def Close(self, dwSaveOption: int) -> hints.Hresult: ...
        def SetMoniker(self, dwWhichMoniker: int, pmk: IMoniker) -> hints.Hresult: ...
        def GetMoniker(self, dwAssign: int, dwWhichMoniker: int) -> IMoniker: ...
        def InitFromData(
            self,
            pDataObject: Optional[IDataObject],
            fCreation: bool,
            dwReserved: Literal[0],
        ) -> hints.Hresult: ...
        def GetClipboardData(self, dwReserved: Literal[0]) -> IDataObject: ...
        def DoVerb(
            self,
            iVerb: int,
            lpmsg: _UnionT[None, _CArgObject, _Pointer[MSG]],
            pActiveSite: Optional[IOleClientSite],
            lindex: int,
            hwndParent: Optional[int],
            lprcPosRect: Optional[RECT],
        ) -> hints.Hresult: ...
        def EnumVerbs(self) -> IEnumOLEVERB: ...
        def Update(self) -> hints.Hresult: ...
        def IsUpToDate(self) -> hints.Hresult: ...
        def GetUserClassID(self) -> GUID: ...
        def GetUserType(self, dwFormOfType: int) -> str: ...
        def SetExtent(self, dwDrawAspect: int, psizel: SIZEL) -> hints.Hresult: ...
        def GetExtent(self, dwDrawAspect: int) -> SIZEL: ...
        def Advise(self, pAdvSink: IAdviseSink) -> int: ...
        def Unadvise(self, dwConnection: int) -> hints.Hresult: ...
        def EnumAdvise(self) -> IEnumSTATDATA: ...
        def GetMiscStatus(self, dwAspect: int) -> int: ...
        def SetColorScheme(self, pLogpal: tagLOGPALETTE) -> hints.Hresult: ...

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
            (["in"], LONG, "iVerb"),
            (["in"], POINTER(MSG), "lpmsg"),
            (["in"], POINTER(IOleClientSite), "pActiveSite"),
            (["in"], LONG, "lindex"),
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
    """Interface for the OLE advise holder which manages advisory connections."""

    _iid_ = GUID("{00000110-0000-0000-C000-000000000046}")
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


_ole32 = OleDLL("ole32")

_OleRegEnumVerbs = _ole32.OleRegEnumVerbs
_OleRegEnumVerbs.argtypes = [POINTER(GUID), POINTER(POINTER(IEnumOLEVERB))]
_OleRegEnumVerbs.restype = HRESULT

_CreateOleAdviseHolder = _ole32.CreateOleAdviseHolder
_CreateOleAdviseHolder.argtypes = [POINTER(POINTER(IOleAdviseHolder))]
_CreateOleAdviseHolder.restype = HRESULT


def OleRegEnumVerbs(clsid: GUID) -> IEnumOLEVERB:
    """Supplies an enumeration of the registered verbs for the specified class."""
    # https://learn.microsoft.com/en-us/windows/win32/api/ole2/nf-ole2-oleregenumverbs
    ppv = POINTER(IEnumOLEVERB)()
    _OleRegEnumVerbs(byref(clsid), byref(ppv))
    return ppv  # type: ignore


def CreateOleAdviseHolder() -> IOleAdviseHolder:
    """Creates a standard OLE advise holder object."""
    ppv = POINTER(IOleAdviseHolder)()
    _CreateOleAdviseHolder(byref(ppv))
    return ppv  # type: ignore


OLECLOSE_SAVEIFDIRTY = 0
OLECLOSE_NOSAVE = 1
OLECLOSE_PROMPTSAVE = 2

OLEWHICHMK_CONTAINER = 1
OLEWHICHMK_OBJREL = 2
OLEWHICHMK_OBJFULL = 3

OLECONTF_EMBEDDINGS = 1
OLECONTF_LINKS = 2
OLECONTF_OTHERS = 4
OLECONTF_ONLYUSER = 8
OLECONTF_ONLYIFRUNNING = 16

OLEIVERB_PRIMARY = 0
OLEIVERB_SHOW = -1
OLEIVERB_OPEN = -2
OLEIVERB_HIDE = -3
OLEIVERB_UIACTIVATE = -4
OLEIVERB_INPLACEACTIVATE = -5
OLEIVERB_DISCARDUNDOSTATE = -6
OLEIVERB_PROPERTIES = -7

OLEGETMONIKER_ONLYIFTHERE = 1
OLEGETMONIKER_FORCEASSIGN = 2
OLEGETMONIKER_UNASSIGN = 3
OLEGETMONIKER_TEMPFORUSER = 4

USERCLASSTYPE_FULL = 1
USERCLASSTYPE_SHORT = 2
USERCLASSTYPE_APPNAME = 3

OLEVERBATTRIB_NEVERDIRTIES = 1
OLEVERBATTRIB_ONCONTAINERMENU = 2

MF_STRING = 0x00000000
MF_BITMAP = 0x00000004
MF_OWNERDRAW = 0x00000100
MF_SEPARATOR = 0x00000800
MF_ENABLED = 0x00000000
MF_GRAYED = 0x00000001
MF_DISABLED = 0x00000002
MF_UNCHECKED = 0x00000000
MF_CHECKED = 0x00000008
MF_POPUP = 0x00000010
MF_MENUBARBREAK = 0x00000020
MF_MENUBREAK = 0x00000040

OLEOBJ_E_NOVERBS = -2147221120  # 0x80040180
