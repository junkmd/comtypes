from ctypes import HRESULT, POINTER, Structure, Union
from ctypes import c_wchar_p as LPOLESTR
from ctypes.wintypes import (
    BOOL,
    BYTE,
    DWORD,
    HBITMAP,
    HENHMETAFILE,
    HGLOBAL,
    LONG,
    WORD,
)
from ctypes.wintypes import HANDLE as HMETAFILEPICT
from ctypes.wintypes import WORD as CLIPFORMAT
from typing import TYPE_CHECKING

from comtypes import COMMETHOD, GUID, IUnknown
from comtypes.monikers import IMoniker
from comtypes.storage import IStorage
from comtypes.stream import IStream

if TYPE_CHECKING:
    from ctypes import _Pointer

    from comtypes import hints  # type: ignore # noqa


class tagDVTARGETDEVICE(Structure):
    _fields_ = [
        ("tdSize", DWORD),
        ("tdDriverNameOffset", WORD),
        ("tdDeviceNameOffset", WORD),
        ("tdPortNameOffset", WORD),
        ("tdExtDevmodeOffset", WORD),
        ("tdData", POINTER(BYTE)),
    ]


class tagFORMATETC(Structure):
    # https://learn.microsoft.com/en-us/windows/win32/api/objidl/ns-objidl-formatetc
    _fields_ = [
        ("cfFormat", CLIPFORMAT),
        ("ptd", POINTER(tagDVTARGETDEVICE)),
        ("dwAspect", DWORD),
        ("lindex", LONG),
        ("tymed", DWORD),
    ]


class _STGMEDIUM_UNION(Union):
    _fields_ = [
        ("hBitmap", HBITMAP),
        ("hMetaFilePict", HMETAFILEPICT),
        ("hEnhMetaFile", HENHMETAFILE),
        ("hGlobal", HGLOBAL),
        ("lpszFileName", LPOLESTR),
        ("pstm", POINTER(IStream)),
        ("pstg", POINTER(IStorage)),
    ]


class tagSTGMEDIUM(Structure):
    # https://learn.microsoft.com/en-us/windows/win32/api/objidl/ns-objidl-ustgmedium-r1
    _anonymous_ = ["DUMMYUNIONNAME"]
    _fields_ = [
        ("tymed", DWORD),
        ("DUMMYUNIONNAME", _STGMEDIUM_UNION),
        ("pUnkForRelease", POINTER(IUnknown)),
    ]


DVTARGETDEVICE = tagDVTARGETDEVICE


class IAdviseSink(IUnknown):
    # https://learn.microsoft.com/en-us/windows/win32/api/objidl/nn-objidl-iadvisesink
    _iid_ = GUID("{0000010F-0000-0000-C000-000000000046}")
    if TYPE_CHECKING:  # commembers

        def OnDataChange(
            self, pformatetc: _Pointer[tagFORMATETC], pStgmed: _Pointer[tagSTGMEDIUM]
        ) -> hints.Hresult: ...
        def OnViewChange(self, dwAspect: int, lindex: int) -> hints.Hresult: ...
        def OnRename(self, pmk: IUnknown) -> hints.Hresult: ...
        def OnSave(self) -> hints.Hresult: ...
        def OnClose(self) -> hints.Hresult: ...

    _methods_ = [
        COMMETHOD(
            [],
            HRESULT,
            "OnDataChange",
            (["in"], POINTER(tagFORMATETC), "pFormatetc"),
            (["in"], POINTER(tagSTGMEDIUM), "pStgmed"),
        ),
        COMMETHOD(
            [],
            HRESULT,
            "OnViewChange",
            (["in"], DWORD, "dwAspect"),
            (["in"], LONG, "lindex"),
        ),
        COMMETHOD(
            [],
            HRESULT,
            "OnRename",
            (["in"], POINTER(IMoniker), "pmk"),
        ),
        COMMETHOD([], HRESULT, "OnSave"),
        COMMETHOD([], HRESULT, "OnClose"),
    ]


IEnumFORMATETC = IUnknown  # fake the interface
IEnumSTATDATA = IUnknown  # fake the interface


class IDataObject(IUnknown):
    # https://learn.microsoft.com/en-us/windows/win32/api/objidl/nn-objidl-idataobject
    _iid_ = GUID("{0000010E-0000-0000-C000-000000000046}")
    if TYPE_CHECKING:  # commembers

        def GetData(self, pformatetcIn: tagFORMATETC) -> tagSTGMEDIUM: ...
        def GetDataHere(
            self, pformatetc: tagFORMATETC, pRemoteMedium: tagSTGMEDIUM
        ) -> tagSTGMEDIUM: ...
        def QueryGetData(self, pformatetc: hints.Incomplete) -> hints.Hresult: ...
        def GetCanonicalFormatEtc(self, pformatectIn: tagFORMATETC) -> tagFORMATETC: ...
        def SetData(
            self, pformatetc: tagFORMATETC, pmedium: tagSTGMEDIUM, fRelease: bool
        ) -> hints.Hresult: ...
        def EnumFormatEtc(self, dwDirection: int) -> IEnumFORMATETC: ...
        def DAdvise(
            self, pformatetc: tagFORMATETC, advf: int, pAdvSink: IAdviseSink
        ) -> int: ...
        def DUnadvise(self, dwConnection: int) -> hints.Hresult: ...
        def EnumDAdvise(self) -> IEnumSTATDATA: ...

    _methods_ = [
        COMMETHOD(
            [],
            HRESULT,
            "GetData",
            (["in"], POINTER(tagFORMATETC), "pformatetcIn"),
            (["out"], POINTER(tagSTGMEDIUM), "pmedium"),
        ),
        COMMETHOD(
            [],
            HRESULT,
            "GetDataHere",
            (["in"], POINTER(tagFORMATETC), "pformatetc"),
            (["in", "out"], POINTER(tagSTGMEDIUM), "pmedium"),
        ),
        COMMETHOD(
            [], HRESULT, "QueryGetData", (["in"], POINTER(tagFORMATETC), "pformatetc")
        ),
        COMMETHOD(
            [],
            HRESULT,
            "GetCanonicalFormatEtc",
            (["in"], POINTER(tagFORMATETC), "pformatectIn"),
            (["out"], POINTER(tagFORMATETC), "pformatetcOut"),
        ),
        COMMETHOD(
            [],
            HRESULT,
            "SetData",
            (["in"], POINTER(tagFORMATETC), "pformatetc"),
            (["in"], POINTER(tagSTGMEDIUM), "pmedium"),
            (["in"], BOOL, "fRelease"),
        ),
        COMMETHOD(
            [],
            HRESULT,
            "EnumFormatEtc",
            (["in"], DWORD, "dwDirection"),
            (["out"], POINTER(POINTER(IEnumFORMATETC)), "ppenumFormatEtc"),
        ),
        COMMETHOD(
            [],
            HRESULT,
            "DAdvise",
            (["in"], POINTER(tagFORMATETC), "pformatetc"),
            (["in"], DWORD, "advf"),
            (["in"], POINTER(IAdviseSink), "pAdvSink"),
            (["out"], POINTER(DWORD), "pdwConnection"),
        ),
        COMMETHOD([], HRESULT, "DUnadvise", (["in"], DWORD, "dwConnection")),
        COMMETHOD(
            [],
            HRESULT,
            "EnumDAdvise",
            (["out"], POINTER(POINTER(IEnumSTATDATA)), "ppenumAdvise"),
        ),
    ]


ADVF_NODATA = 1
ADVF_PRIMEFIRST = 2
ADVF_ONLYONCE = 4
ADVFCACHE_NOHANDLER = 8
ADVFCACHE_FORCEBUILTIN = 16
ADVFCACHE_ONSAVE = 32
ADVF_DATAONSTOP = 64
