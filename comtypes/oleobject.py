from ctypes import HRESULT, POINTER
from ctypes import c_wchar_p as LPCOLESTR
from ctypes import c_wchar_p as LPOLESTR
from ctypes.wintypes import BOOL, DWORD, HWND, LONG, MSG, RECT, SIZEL
from typing import TYPE_CHECKING, Literal, Optional
from typing import Union as _UnionT

from comtypes import COMMETHOD, GUID, IUnknown
from comtypes.dataobject import IAdviseSink, IDataObject, IEnumSTATDATA
from comtypes.monikers import IMoniker
from comtypes.viewobject import tagLOGPALETTE

if TYPE_CHECKING:
    from ctypes import _CArgObject, _Pointer

    from comtypes import hints  # type: ignore


IEnumOLEVERB = IUnknown  # fake the interface
IOleClientSite = IUnknown  # fake the interface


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


OLECLOSE_SAVEIFDIRTY = 0
OLECLOSE_NOSAVE = 1
OLECLOSE_PROMPTSAVE = 2

OLEWHICHMK_CONTAINER = 1
OLEWHICHMK_OBJREL = 2
OLEWHICHMK_OBJFULL = 3
