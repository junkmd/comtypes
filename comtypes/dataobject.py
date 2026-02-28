from ctypes import HRESULT, POINTER, OleDLL, Structure, Union, byref
from ctypes import c_wchar_p as LPOLESTR
from ctypes.wintypes import (
    BOOL,
    BYTE,
    DWORD,
    HBITMAP,
    HENHMETAFILE,
    HGLOBAL,
    LONG,
    UINT,
    WORD,
)
from ctypes.wintypes import HANDLE as HMETAFILEPICT
from ctypes.wintypes import WORD as CLIPFORMAT
from typing import TYPE_CHECKING, Literal, Optional, TypeVar
from typing import Union as _UnionT

from comtypes import COMMETHOD, GUID, IUnknown
from comtypes.monikers import IMoniker
from comtypes.shelllink import LPITEMIDLIST as PIDLIST_ABSOLUTE
from comtypes.storage import IStorage
from comtypes.stream import IStream

if TYPE_CHECKING:
    from ctypes import _CArgObject, _Pointer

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


class IEnumFORMATETC(IUnknown):
    # https://learn.microsoft.com/en-us/windows/win32/api/objidl/nn-objidl-ienumformatetc
    _iid_ = GUID("{00000103-0000-0000-C000-000000000046}")

    def __iter__(self) -> "hints.Self":
        return self

    def __next__(self) -> tagFORMATETC:
        item, fetched = self.Next(1)
        if fetched:
            return item
        raise StopIteration

    def __getitem__(self, index: int) -> tagFORMATETC:
        self.Reset()
        self.Skip(index)
        item, fetched = self.Next(1)
        if fetched:
            return item
        raise IndexError(index)

    if TYPE_CHECKING:  # commembers

        def Next(self, celt: int) -> tuple[tagFORMATETC, int]: ...
        def Skip(self, celt: int) -> hints.Hresult: ...
        def Reset(self) -> hints.Hresult: ...
        def Clone(self) -> "IEnumFORMATETC": ...


IEnumFORMATETC._methods_ = [
    COMMETHOD(
        [],
        HRESULT,
        "Next",
        (["in"], DWORD, "celt"),
        (["out"], POINTER(tagFORMATETC), "rgelt"),
        (["out"], POINTER(DWORD), "pceltFetched"),
    ),
    COMMETHOD([], HRESULT, "Skip", (["in"], DWORD, "celt")),
    COMMETHOD([], HRESULT, "Reset"),
    COMMETHOD(
        [],
        HRESULT,
        "Clone",
        (["out"], POINTER(POINTER(IEnumFORMATETC)), "ppenum"),
    ),
]


class tagSTATDATA(Structure):
    # https://learn.microsoft.com/en-us/windows/win32/api/objidl/ns-objidl-statdata
    _fields_ = [
        ("formatetc", tagFORMATETC),
        ("advf", DWORD),
        ("pAdvSink", POINTER(IAdviseSink)),
        ("dwConnection", DWORD),
    ]


class IEnumSTATDATA(IUnknown):
    # https://learn.microsoft.com/en-us/windows/win32/api/objidl/nn-objidl-ienumstatdata
    _iid_ = GUID("{00000105-0000-0000-C000-000000000046}")

    def __iter__(self) -> "hints.Self":
        return self

    def __next__(self) -> tagSTATDATA:
        item, fetched = self.Next(1)
        if fetched:
            return item
        raise StopIteration

    def __getitem__(self, index: int) -> tagSTATDATA:
        self.Reset()
        self.Skip(index)
        item, fetched = self.Next(1)
        if fetched:
            return item
        raise IndexError(index)

    if TYPE_CHECKING:  # commembers

        def Next(self, celt: int) -> tuple[tagSTATDATA, int]: ...
        def Skip(self, celt: int) -> hints.Hresult: ...
        def Reset(self) -> hints.Hresult: ...
        def Clone(self) -> "IEnumSTATDATA": ...


IEnumSTATDATA._methods_ = [
    COMMETHOD(
        [],
        HRESULT,
        "Next",
        (["in"], DWORD, "celt"),
        (["out"], POINTER(tagSTATDATA), "rgelt"),
        (["out"], POINTER(DWORD), "pceltFetched"),
    ),
    COMMETHOD([], HRESULT, "Skip", (["in"], DWORD, "celt")),
    COMMETHOD([], HRESULT, "Reset"),
    COMMETHOD(
        [],
        HRESULT,
        "Clone",
        (["out"], POINTER(POINTER(IEnumSTATDATA)), "ppenum"),
    ),
]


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


class IDataAdviseHolder(IUnknown):
    # https://learn.microsoft.com/en-us/windows/win32/api/objidl/nn-objidl-idataadviseholder
    _iid_ = GUID("{00000110-0000-0000-C000-000000000046}")
    if TYPE_CHECKING:  # commembers

        def Advise(
            self,
            pDataObject: IDataObject,
            pformatetc: tagFORMATETC,
            advf: int,
            pAdvSink: IAdviseSink,
        ) -> int: ...
        def Unadvise(self, dwConnection: int) -> hints.Hresult: ...
        def EnumAdvise(self) -> IEnumSTATDATA: ...
        def SendOnDataChange(
            self, pDataObject: IDataObject, dwReserved: Literal[0], advf: int
        ) -> hints.Hresult: ...

    _methods_ = [
        COMMETHOD(
            [],
            HRESULT,
            "Advise",
            (["in"], POINTER(IDataObject), "pDataObject"),
            (["in"], POINTER(tagFORMATETC), "pFetc"),
            (["in"], DWORD, "advf"),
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
            "SendOnDataChange",
            (["in"], POINTER(IDataObject), "pDataObject"),
            (["in"], DWORD, "dwReserved"),
            (["in"], DWORD, "advf"),
        ),
    ]


_ole32 = OleDLL("ole32")

_OleRegEnumFormatEtc = _ole32.OleRegEnumFormatEtc
_OleRegEnumFormatEtc.argtypes = [POINTER(GUID), DWORD, POINTER(POINTER(IEnumFORMATETC))]
_OleRegEnumFormatEtc.restype = HRESULT

_OleGetClipboard = _ole32.OleGetClipboard
_OleGetClipboard.argtypes = [POINTER(POINTER(IDataObject))]
_OleGetClipboard.restype = HRESULT

_OleSetClipboard = _ole32.OleSetClipboard
_OleSetClipboard.argtypes = [POINTER(IDataObject)]
_OleSetClipboard.restype = HRESULT

_CreateDataCache = _ole32.CreateDataCache
_CreateDataCache.argtypes = [
    POINTER(IUnknown),
    POINTER(GUID),
    POINTER(GUID),
    POINTER(POINTER(IUnknown)),
]
_CreateDataCache.restype = HRESULT

_shell32 = OleDLL("shell32")

_SHCreateDataObject = _shell32.SHCreateDataObject
_SHCreateDataObject.argtypes = [
    PIDLIST_ABSOLUTE,
    UINT,
    POINTER(PIDLIST_ABSOLUTE),
    POINTER(IUnknown),
    POINTER(GUID),
    POINTER(POINTER(IDataObject)),
]
_SHCreateDataObject.restype = HRESULT

if TYPE_CHECKING:

    def ReleaseStgMedium(
        medium: _UnionT["_Pointer[tagSTGMEDIUM]", "_CArgObject"], /
    ): ...
else:
    ReleaseStgMedium = _ole32.ReleaseStgMedium
    ReleaseStgMedium.argtypes = [POINTER(tagSTGMEDIUM)]
    ReleaseStgMedium.restype = None

_CreateDataAdviseHolder = _ole32.CreateDataAdviseHolder
_CreateDataAdviseHolder.argtypes = [POINTER(POINTER(IDataAdviseHolder))]
_CreateDataAdviseHolder.restype = HRESULT


def OleRegEnumFormatEtc(clsid: GUID, dwDirection: int) -> IEnumFORMATETC:
    ppenum = POINTER(IEnumFORMATETC)()
    _OleRegEnumFormatEtc(byref(clsid), dwDirection, byref(ppenum))
    return ppenum  # type: ignore


def OleGetClipboard() -> IDataObject:
    ppdataobj = POINTER(IDataObject)()
    _OleGetClipboard(byref(ppdataobj))
    return ppdataobj  # type: ignore


def OleSetClipboard(dataobj: Optional[IDataObject]) -> "hints.Hresult":
    return _OleSetClipboard(dataobj)


_T_IUnknown = TypeVar("_T_IUnknown", bound=IUnknown)


def CreateDataCache(
    outer: Optional[IUnknown] = None,
    clsid: Optional[GUID] = None,
    interface: type[_T_IUnknown] = IUnknown,
) -> _T_IUnknown:
    ppv = POINTER(interface)()
    iid = interface._iid_
    _CreateDataCache(outer, byref(clsid or GUID()), byref(iid), byref(ppv))
    return ppv  # type: ignore


def SHCreateDataObject(
    parent_folder: Optional[PIDLIST_ABSOLUTE] = None,
    cidl: int = 0,
    apidl: Optional["_Pointer[PIDLIST_ABSOLUTE]"] = None,
    inner: Optional[IDataObject] = None,
    interface: type[_T_IUnknown] = IUnknown,
) -> _T_IUnknown:
    ppv = POINTER(interface)()
    riid = interface._iid_
    _SHCreateDataObject(parent_folder, cidl, apidl, inner, byref(riid), byref(ppv))
    return ppv  # type: ignore


def CreateDataAdviseHolder() -> IDataAdviseHolder:
    ppv = POINTER(IDataAdviseHolder)()
    _CreateDataAdviseHolder(byref(ppv))
    return ppv  # type: ignore


ADVF_NODATA = 1
ADVF_PRIMEFIRST = 2
ADVF_ONLYONCE = 4
ADVFCACHE_NOHANDLER = 8
ADVFCACHE_FORCEBUILTIN = 16
ADVFCACHE_ONSAVE = 32
ADVF_DATAONSTOP = 64

TYMED_NULL = 0
TYMED_HGLOBAL = 1
TYMED_FILE = 2
TYMED_ISTREAM = 4
TYMED_ISTORAGE = 8
TYMED_GDI = 16
TYMED_MFPICT = 32
TYMED_ENHMF = 64

CF_TEXT = 1
CF_BITMAP = 2
CF_METAFILEPICT = 3
CF_SYLK = 4
CF_DIF = 5
CF_TIFF = 6
CF_OEMTEXT = 7
CF_DIB = 8
CF_PALETTE = 9
CF_PENDATA = 10
CF_RIFF = 11
CF_WAVE = 12
CF_UNICODETEXT = 13
CF_ENHMETAFILE = 14
CF_HDROP = 15
CF_LOCALE = 16
CF_DIBV5 = 17
CF_OWNERDISPLAY = 0x0080
CF_DSPTEXT = 0x0081
CF_DSPBITMAP = 0x0082
CF_DSPMETAFILEPICT = 0x0083
CF_DSPENHMETAFILE = 0x008E
CF_PRIVATEFIRST = 0x0200
CF_PRIVATELAST = 0x02FF
CF_GDIOBJFIRST = 0x0300
CF_GDIOBJLAST = 0x03FF

DATADIR_GET = 1
DATADIR_SET = 2
