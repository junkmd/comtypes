"""Static definitions for OLE data transfer.

Creation functions (`OleGetClipboard`, `CreateDataAdviseHolder`
and friends) are not part of this module yet: their public
signatures are still to be discussed.

`comtypes.viewobject` re-exports `IAdviseSink` and
`tagDVTARGETDEVICE` from here, so both modules share one class
each.
"""

from ctypes import (
    HRESULT,
    POINTER,
    Structure,
    Union,
    WinDLL,
    byref,
    c_int,
    c_long,
    c_ubyte,
    c_ulong,
    c_ushort,
    c_void_p,
    c_wchar_p,
    cast,
    memmove,
    sizeof,
)
from ctypes.wintypes import HBITMAP, HENHMETAFILE, HGLOBAL
from typing import TYPE_CHECKING, Optional

from comtypes import COMMETHOD, GUID, IUnknown
from comtypes.malloc import _CoTaskMemFree
from comtypes.monikers import IMoniker
from comtypes.storage import IStorage
from comtypes.stream import IStream
from comtypes.util import byref_at, cast_field

if TYPE_CHECKING:
    from comtypes import hints  # type: ignore

__all__ = [
    "IAdviseSink",
    "IDataAdviseHolder",
    "IDataObject",
    "IEnumFORMATETC",
    "IEnumSTATDATA",
    "tagDVTARGETDEVICE",
    "tagFORMATETC",
    "tagSTATDATA",
    "tagSTGMEDIUM",
]


class tagDVTARGETDEVICE(Structure):
    """Target device information; variable size, see `tdSize`.

    https://learn.microsoft.com/en-us/windows/win32/api/objidl/ns-objidl-dvtargetdevice
    """

    _fields_ = [
        ("tdSize", c_ulong),
        ("tdDriverNameOffset", c_ushort),
        ("tdDeviceNameOffset", c_ushort),
        ("tdPortNameOffset", c_ushort),
        ("tdExtDevmodeOffset", c_ushort),
        ("tdData", c_ubyte * 1),
    ]


DVTARGETDEVICE = tagDVTARGETDEVICE


class tagFORMATETC(Structure):
    """Generalized clipboard format.

    https://learn.microsoft.com/en-us/windows/win32/api/objidl/ns-objidl-formatetc

    Unlike the generated-module class, where the caller must free
    a returned `ptd` with `CoTaskMemFree`, values returned through
    this class own a copy of the `DVTARGETDEVICE` and the callee's
    allocation is already freed: do not free `ptd`.  The automatic
    freeing only runs for out-parameter conversion; array elements
    (`Next` with `celt > 1`) and embedded structure fields are
    outside this contract, except that `tagSTATDATA` conversion
    handles its embedded `formatetc`.
    """

    _fields_ = [
        ("cfFormat", c_ushort),
        ("ptd", POINTER(tagDVTARGETDEVICE)),
        ("dwAspect", c_ulong),
        ("lindex", c_long),
        ("tymed", c_ulong),
    ]

    def __ctypes_from_outparam__(self) -> "hints.Self":
        # Copy every field, then replace the callee's `ptd`
        # allocation with a ctypes-owned copy of `tdSize` bytes
        # and free the original.  Clearing `self.ptd` first keeps
        # a repeated conversion from double-freeing.
        result = type(self)()
        memmove(byref(result), byref(self), sizeof(self))
        ptd_addr = cast_field(self, "ptd", c_void_p)
        self.ptd = None
        result.ptd = None
        if not ptd_addr:
            return result
        td_size = cast(ptd_addr, POINTER(tagDVTARGETDEVICE)).contents.tdSize
        size = td_size or sizeof(tagDVTARGETDEVICE)
        buffer = (c_ubyte * max(size, sizeof(tagDVTARGETDEVICE)))()
        try:
            memmove(buffer, ptd_addr, size)
        finally:
            _CoTaskMemFree(ptd_addr)
        result.ptd = cast(buffer, POINTER(tagDVTARGETDEVICE))
        # Keep the copy alive for as long as `result` lives.
        result._ptd_buffer = buffer  # type: ignore[attr-defined]
        return result


FORMATETC = tagFORMATETC


class _STGMEDIUM_UNION(Union):
    _fields_ = [
        ("hBitmap", HBITMAP),
        ("hMetaFilePict", c_void_p),
        ("hEnhMetaFile", HENHMETAFILE),
        ("hGlobal", HGLOBAL),
        ("lpszFileName", c_wchar_p),
        ("pstm", POINTER(IStream)),
        ("pstg", POINTER(IStorage)),
    ]


_ReleaseStgMedium = None


class tagSTGMEDIUM(Structure):
    """Storage medium for data transfer.

    https://learn.microsoft.com/en-us/windows/win32/api/objidl/ns-objidl-ustgmedium-r1

    No automatic release: a value returned by `IDataObject.GetData`
    (or filled by `GetDataHere` into a caller medium) must be
    released by the caller, like with the generated-module class.
    Call `release()` exactly once; it runs `ReleaseStgMedium`,
    which dispatches on `tymed` and `pUnkForRelease`, and then
    zeroes this structure so a second call is a no-op.  Do not
    read the interface union members (`pstm`, `pstg`) or
    `pUnkForRelease` before `release()`: reading them creates an
    owning pointer wrapper whose collection would release the
    same reference again.
    """

    _anonymous_ = ["DUMMYUNIONNAME"]
    _fields_ = [
        ("tymed", c_ulong),
        ("DUMMYUNIONNAME", _STGMEDIUM_UNION),
        ("pUnkForRelease", POINTER(IUnknown)),
    ]

    def release(self) -> None:
        global _ReleaseStgMedium
        if not self.tymed and not cast_field(self, "hGlobal", c_void_p):
            if not cast_field(self, "pUnkForRelease", c_void_p):
                return
        if _ReleaseStgMedium is None:
            _ReleaseStgMedium = WinDLL("ole32").ReleaseStgMedium
            _ReleaseStgMedium.argtypes = [POINTER(tagSTGMEDIUM)]
            _ReleaseStgMedium.restype = None
        _ReleaseStgMedium(byref(self))
        self.tymed = TYMED_NULL
        self.hGlobal = None
        self.pUnkForRelease = None


STGMEDIUM = tagSTGMEDIUM


class IAdviseSink(IUnknown):
    """Receives data, view and compound-document notifications.

    https://learn.microsoft.com/en-us/windows/win32/api/objidl/nn-objidl-iadvisesink
    """

    _iid_ = GUID("{0000010F-0000-0000-C000-000000000046}")
    _idlflags_ = []

    if TYPE_CHECKING:  # commembers

        def OnDataChange(
            self, pFormatetc: tagFORMATETC, pStgmed: tagSTGMEDIUM
        ) -> hints.Hresult: ...
        def OnViewChange(self, dwAspect: int, lindex: int) -> hints.Hresult: ...
        def OnRename(self, pmk: IMoniker) -> hints.Hresult: ...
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
            (["in"], c_ulong, "dwAspect"),
            (["in"], c_long, "lindex"),
        ),
        COMMETHOD([], HRESULT, "OnRename", (["in"], POINTER(IMoniker), "pmk")),
        COMMETHOD([], HRESULT, "OnSave"),
        COMMETHOD([], HRESULT, "OnClose"),
    ]


class tagSTATDATA(Structure):
    """Advisory connection information.

    https://learn.microsoft.com/en-us/windows/win32/api/objidl/ns-objidl-statdata

    Unlike the generated-module class, where the caller must free
    `formatetc.ptd` with `CoTaskMemFree` and `Release` `pAdvSink`,
    values returned through this class already own both: `ptd` is
    a copy (see `tagFORMATETC`) and `pAdvSink` is an owning
    pointer released when this structure is collected.  Do not
    free or release either manually.  The automatic handling only
    runs for out-parameter conversion; array elements (`Next`
    with `celt > 1`) are outside this contract.
    """

    _fields_ = [
        ("formatetc", tagFORMATETC),
        ("advf", c_ulong),
        ("pAdvSink", POINTER(IAdviseSink)),
        ("dwConnection", c_ulong),
    ]

    def __ctypes_from_outparam__(self) -> "hints.Self":
        result = type(self)()
        memmove(byref(result), byref(self), sizeof(self))
        # Embedded `formatetc` does not go through out-parameter
        # conversion on its own; run it explicitly and keep the
        # `ptd` copy alive on `result`, since assigning the
        # embedded structure copies bytes, not the buffer owner.
        formatetc = self.formatetc.__ctypes_from_outparam__()
        result.formatetc = formatetc
        result._ptd_buffer = getattr(formatetc, "_ptd_buffer", None)
        # Take over the owning `pAdvSink` reference; clearing the
        # raw field in `self` keeps it from being taken twice.
        sink_addr = cast(byref_at(self, _STATDATA_PAVSINK_OFFSET), POINTER(c_void_p))[0]
        memmove(
            byref_at(self, _STATDATA_PAVSINK_OFFSET),
            byref(c_void_p()),
            sizeof(c_void_p),
        )
        if sink_addr:
            result.pAdvSink = cast(sink_addr, POINTER(IAdviseSink))
        else:
            result.pAdvSink = None
        return result


# `pAdvSink` is replaced by a property below: reading a ctypes
# interface-pointer field creates a new owning wrapper every time,
# and each wrapper would `Release` on collection.  The property
# returns one stored owner instead, so repeated access is safe
# and the reference is released exactly once, with the structure.
_STATDATA_PAVSINK_OFFSET = tagSTATDATA.pAdvSink.offset  # type: ignore[attr-defined]


def _statdata_padv_sink_get(self: tagSTATDATA) -> Optional[IAdviseSink]:
    owner = self.__dict__.get("_pAdvSink_owner")
    if owner is not None:
        return owner
    sink_addr = cast(byref_at(self, _STATDATA_PAVSINK_OFFSET), POINTER(c_void_p))[0]
    if not sink_addr:
        return POINTER(IAdviseSink)()  # type: ignore[return-value]
    # A raw-filled structure (not via out-parameter conversion):
    # take ownership of the reference it carries.
    owner = cast(sink_addr, POINTER(IAdviseSink))
    self.__dict__["_pAdvSink_owner"] = owner
    return owner  # type: ignore[return-value]


def _statdata_padv_sink_set(self: tagSTATDATA, value: Optional[IAdviseSink]) -> None:
    self.__dict__["_pAdvSink_owner"] = value
    addr = cast(value, c_void_p).value if value else None
    memmove(
        byref_at(self, _STATDATA_PAVSINK_OFFSET),
        byref(c_void_p(addr)),
        sizeof(c_void_p),
    )


tagSTATDATA.pAdvSink = property(  # type: ignore[assignment]
    _statdata_padv_sink_get, _statdata_padv_sink_set
)

STATDATA = tagSTATDATA


class IEnumFORMATETC(IUnknown):
    """Enumerates `FORMATETC` structures.

    https://learn.microsoft.com/en-us/windows/win32/api/objidl/nn-objidl-ienumformatetc

    Iteration and indexing fetch one element at a time
    (`celt == 1`), so each returned value carries the static
    `tagFORMATETC` automatic-freeing contract.  Calling `Next`
    with `celt > 1` is outside that contract.
    """

    _iid_ = GUID("{00000103-0000-0000-C000-000000000046}")
    _idlflags_ = []

    if TYPE_CHECKING:  # commembers

        def Next(self, celt: int) -> tuple[tagFORMATETC, int]: ...
        def Skip(self, celt: int) -> hints.Hresult: ...
        def Reset(self) -> hints.Hresult: ...
        def Clone(self) -> "IEnumFORMATETC": ...

    def __iter__(self) -> "hints.Self":
        return self

    def __next__(self) -> tagFORMATETC:
        item, fetched = self.Next(1)
        if fetched:
            return item
        raise StopIteration

    def __getitem__(self, index: int) -> tagFORMATETC:
        # Like `IEnumVARIANT.__getitem__`, this resets the
        # enumerator first, destroying the current position.
        self.Reset()
        self.Skip(index)
        item, fetched = self.Next(1)
        if fetched:
            return item
        raise IndexError(index)


class IEnumSTATDATA(IUnknown):
    """Enumerates advisory connection information.

    https://learn.microsoft.com/en-us/windows/win32/api/objidl/nn-objidl-ienumstatdata

    Iteration and indexing fetch one element at a time
    (`celt == 1`), so each returned value carries the static
    `tagSTATDATA` ownership contract.  Calling `Next` with
    `celt > 1` is outside that contract.
    """

    _iid_ = GUID("{00000105-0000-0000-C000-000000000046}")
    _idlflags_ = []

    if TYPE_CHECKING:  # commembers

        def Next(self, celt: int) -> tuple[tagSTATDATA, int]: ...
        def Skip(self, celt: int) -> hints.Hresult: ...
        def Reset(self) -> hints.Hresult: ...
        def Clone(self) -> "IEnumSTATDATA": ...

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


# Assigned after the class bodies because `Clone` references the
# enumerator itself.  Method names are the local spellings
# (`Next`, not `RemoteNext`).
IEnumFORMATETC._methods_ = [
    COMMETHOD(
        [],
        HRESULT,
        "Next",
        (["in"], c_ulong, "celt"),
        (["out"], POINTER(tagFORMATETC), "rgelt"),
        (["out"], POINTER(c_ulong), "pceltFetched"),
    ),
    COMMETHOD([], HRESULT, "Skip", (["in"], c_ulong, "celt")),
    COMMETHOD([], HRESULT, "Reset"),
    COMMETHOD(
        [], HRESULT, "Clone", (["out"], POINTER(POINTER(IEnumFORMATETC)), "ppenum")
    ),
]

IEnumSTATDATA._methods_ = [
    COMMETHOD(
        [],
        HRESULT,
        "Next",
        (["in"], c_ulong, "celt"),
        (["out"], POINTER(tagSTATDATA), "rgelt"),
        (["out"], POINTER(c_ulong), "pceltFetched"),
    ),
    COMMETHOD([], HRESULT, "Skip", (["in"], c_ulong, "celt")),
    COMMETHOD([], HRESULT, "Reset"),
    COMMETHOD(
        [], HRESULT, "Clone", (["out"], POINTER(POINTER(IEnumSTATDATA)), "ppenum")
    ),
]


class IDataObject(IUnknown):
    """Enables data transfer and notification of changes in data.

    https://learn.microsoft.com/en-us/windows/win32/api/objidl/nn-objidl-idataobject

    `GetData` returns a `tagSTGMEDIUM` the caller must release
    with its `release()` method; see that class.
    """

    _iid_ = GUID("{0000010E-0000-0000-C000-000000000046}")
    _idlflags_ = []

    if TYPE_CHECKING:  # commembers

        def GetData(self, pformatetcIn: tagFORMATETC) -> tagSTGMEDIUM: ...
        def GetDataHere(
            self, pformatetc: tagFORMATETC, pmedium: tagSTGMEDIUM
        ) -> tagSTGMEDIUM: ...
        def QueryGetData(self, pformatetc: tagFORMATETC) -> hints.Hresult: ...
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
            (["in"], c_int, "fRelease"),
        ),
        COMMETHOD(
            [],
            HRESULT,
            "EnumFormatEtc",
            (["in"], c_ulong, "dwDirection"),
            (["out"], POINTER(POINTER(IEnumFORMATETC)), "ppenumFormatEtc"),
        ),
        COMMETHOD(
            [],
            HRESULT,
            "DAdvise",
            (["in"], POINTER(tagFORMATETC), "pformatetc"),
            (["in"], c_ulong, "advf"),
            (["in"], POINTER(IAdviseSink), "pAdvSink"),
            (["out"], POINTER(c_ulong), "pdwConnection"),
        ),
        COMMETHOD([], HRESULT, "DUnadvise", (["in"], c_ulong, "dwConnection")),
        COMMETHOD(
            [],
            HRESULT,
            "EnumDAdvise",
            (["out"], POINTER(POINTER(IEnumSTATDATA)), "ppenumAdvise"),
        ),
    ]


class IDataAdviseHolder(IUnknown):
    """Manages advisory connections for a data object.

    https://learn.microsoft.com/en-us/windows/win32/api/objidl/nn-objidl-idataadviseholder
    """

    _iid_ = GUID("{00000110-0000-0000-C000-000000000046}")
    _idlflags_ = []

    if TYPE_CHECKING:  # commembers

        def Advise(
            self,
            pDataObject: IDataObject,
            pFetc: tagFORMATETC,
            advf: int,
            pAdvSink: IAdviseSink,
        ) -> int: ...
        def Unadvise(self, dwConnection: int) -> hints.Hresult: ...
        def EnumAdvise(self) -> IEnumSTATDATA: ...
        def SendOnDataChange(
            self, pDataObject: IDataObject, dwReserved: int, advf: int
        ) -> hints.Hresult: ...

    _methods_ = [
        COMMETHOD(
            [],
            HRESULT,
            "Advise",
            (["in"], POINTER(IDataObject), "pDataObject"),
            (["in"], POINTER(tagFORMATETC), "pFetc"),
            (["in"], c_ulong, "advf"),
            (["in"], POINTER(IAdviseSink), "pAdvSink"),
            (["out"], POINTER(c_ulong), "pdwConnection"),
        ),
        COMMETHOD([], HRESULT, "Unadvise", (["in"], c_ulong, "dwConnection")),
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
            (["in"], c_ulong, "dwReserved"),
            (["in"], c_ulong, "advf"),
        ),
    ]


# https://learn.microsoft.com/en-us/windows/win32/api/objidl/ne-objidl-advf
ADVF_NODATA = 1
ADVF_PRIMEFIRST = 2
ADVF_ONLYONCE = 4
ADVFCACHE_NOHANDLER = 8
ADVFCACHE_FORCEBUILTIN = 16
ADVFCACHE_ONSAVE = 32
ADVF_DATAONSTOP = 64

# https://learn.microsoft.com/en-us/windows/win32/api/objidl/ne-objidl-tymed
TYMED_NULL = 0
TYMED_HGLOBAL = 1
TYMED_FILE = 2
TYMED_ISTREAM = 4
TYMED_ISTORAGE = 8
TYMED_GDI = 16
TYMED_MFPICT = 32
TYMED_ENHMF = 64

# https://learn.microsoft.com/en-us/windows/win32/api/objidl/ne-objidl-datadir
DATADIR_GET = 1
DATADIR_SET = 2

# Predefined clipboard formats: the value domain of
# `tagFORMATETC.cfFormat`, needed to construct a `FORMATETC`
# without a clipboard module.
# https://learn.microsoft.com/en-us/windows/win32/dataxchg/standard-clipboard-formats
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


__known_symbols__ = [
    "DVTARGETDEVICE",
    "FORMATETC",
    "IAdviseSink",
    "IDataAdviseHolder",
    "IDataObject",
    "IEnumFORMATETC",
    "IEnumSTATDATA",
    "STATDATA",
    "STGMEDIUM",
    "tagDVTARGETDEVICE",
    "tagFORMATETC",
    "tagSTATDATA",
    "tagSTGMEDIUM",
]
