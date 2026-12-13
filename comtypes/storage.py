"""Opt-in static definitions for structured storage.

These definitions are not registered as known symbols yet, so
generated modules keep their own classes; import from here
explicitly to use them. `Stat` and enumeration return the static
`comtypes.stream.tagSTATSTG`, whose `pwcsName` is already copied
and freed: do not free it. See that class for the contract.
"""

from ctypes import HRESULT, POINTER, Structure, c_ubyte, c_ulong, c_ushort, c_wchar_p
from ctypes.wintypes import FILETIME
from typing import TYPE_CHECKING, Literal, NoReturn, Optional

from comtypes import COMMETHOD, GUID, IUnknown, instancemethod
from comtypes._memberspec import create_com_method_callers
from comtypes.stream import IStream as _IStream
from comtypes.stream import tagSTATSTG as _tagSTATSTG

if TYPE_CHECKING:
    from ctypes import Array as _CArrayType

    from comtypes import hints  # type: ignore

    _Zero = Literal[0]
    _Null = Literal[None]

__all__ = [
    "IEnumSTATSTG",
    "IStorage",
    "STGMOVE_COPY",
    "STGMOVE_MOVE",
    "STGMOVE_SHALLOWCOPY",
    "tagRemSNB",
]

_WSTRING = c_wchar_p

# `IStorage.MoveElementTo` flags.
# https://learn.microsoft.com/en-us/windows/win32/api/objidl/ne-objidl-stgmove
STGMOVE_MOVE = 0
STGMOVE_COPY = 1
STGMOVE_SHALLOWCOPY = 2


class tagRemSNB(Structure):
    """String name block used to exclude elements from a copy.

    https://learn.microsoft.com/en-us/windows/win32/api/objidl/ns-objidl-rem_snb
    """

    _pack_ = 4
    _fields_ = [
        ("ulCntStr", c_ulong),
        ("ulCntChar", c_ulong),
        ("rgString", POINTER(c_ushort)),
    ]


_wireSNB = POINTER(tagRemSNB)


class IEnumSTATSTG(IUnknown):
    """Enumerates an array of `STATSTG` structures.

    https://learn.microsoft.com/en-us/windows/win32/api/objidl/nn-objidl-ienumstatstg

    Iteration and indexing fetch one element at a time
    (`celt == 1`), so each returned value carries the static
    `tagSTATSTG` automatic-freeing contract. Calling
    `RemoteNext` with `celt > 1` is outside that contract: the
    array elements' `pwcsName` allocations are not freed.
    """

    _iid_ = GUID("{0000000D-0000-0000-C000-000000000046}")
    _idlflags_ = []

    if TYPE_CHECKING:  # commembers

        def RemoteNext(self, celt: int) -> tuple[_tagSTATSTG, int]: ...
        def Skip(self, celt: int) -> hints.Hresult: ...
        def Reset(self) -> hints.Hresult: ...
        def Clone(self) -> "IEnumSTATSTG": ...

    def __iter__(self) -> "hints.Self":
        return self

    def __next__(self) -> _tagSTATSTG:
        item, fetched = self.RemoteNext(1)
        if fetched:
            return item
        raise StopIteration

    def __getitem__(self, index: int) -> _tagSTATSTG:
        # Like `IEnumVARIANT.__getitem__`, this resets the
        # enumerator first, destroying the current position.
        self.Reset()
        self.Skip(index)
        item, fetched = self.RemoteNext(1)
        if fetched:
            return item
        raise IndexError(index)


_IID_IStorage = GUID("{0000000B-0000-0000-C000-000000000046}")

# The generated `RemoteOpenStream`/`RemoteEnumElements` carry the
# remote (MIDL) signature and cannot be called locally (#607).
# These callers use the local signature at the same vtable slots;
# the `Remote*` names stay in `_methods_` for compatibility with
# the generated definition.
_, _OpenStreamCaller = create_com_method_callers(
    4,  # vtable index of `IStorage::OpenStream`
    COMMETHOD(
        [],
        HRESULT,
        "OpenStream",
        (["in"], _WSTRING, "pwcsName"),
        (["in"], POINTER(c_ubyte), "reserved1"),
        (["in"], c_ulong, "grfMode"),
        (["in"], c_ulong, "reserved2"),
        (["out"], POINTER(POINTER(_IStream)), "ppstm"),
    ),
    _IID_IStorage,
)
_, _EnumElementsCaller = create_com_method_callers(
    11,  # vtable index of `IStorage::EnumElements`
    COMMETHOD(
        [],
        HRESULT,
        "EnumElements",
        (["in"], c_ulong, "reserved1"),
        (["in"], POINTER(c_ubyte), "reserved2"),
        (["in"], c_ulong, "reserved3"),
        (["out"], POINTER(POINTER(IEnumSTATSTG)), "ppenum"),
    ),
    _IID_IStorage,
)


class IStorage(IUnknown):
    """Supports the creation and management of structured storage objects.

    https://learn.microsoft.com/en-us/windows/win32/api/objidl/nn-objidl-istorage

    `OpenStream` and `EnumElements` use the local signature and
    can be called in-process; the generated definition only has
    the remote-signature `RemoteOpenStream`/`RemoteEnumElements`,
    which fail locally. Both spellings are present here.
    """

    _iid_ = _IID_IStorage
    _idlflags_ = []

    if TYPE_CHECKING:  # commembers

        def CreateStream(
            self, pwcsName: str, grfMode: int, reserved1: _Zero, reserved2: _Zero
        ) -> _IStream: ...
        def RemoteOpenStream(
            self,
            pwcsName: str,
            cbReserved1: _Zero,
            reserved1: _Null,
            grfMode: int,
            reserved2: int,
        ) -> NoReturn: ...
        def OpenStream(
            self, pwcsName: str, reserved1: _Null, grfMode: int, reserved2: _Zero
        ) -> _IStream: ...
        def CreateStorage(
            self, pwcsName: str, grfMode: int, reserved1: _Zero, reserved2: _Zero
        ) -> "IStorage": ...
        def OpenStorage(
            self,
            pwcsName: str,
            pstgPriority: _Null,
            grfMode: int,
            snbExclude: _Null,
            reserved: _Zero,
        ) -> "IStorage": ...
        def RemoteCopyTo(
            self,
            ciidExclude: int,
            rgiidExclude: Optional[_CArrayType[GUID]],
            snbExclude: Optional[tagRemSNB],
            pstgDest: "IStorage",
        ) -> hints.Hresult: ...
        def MoveElementTo(
            self, pwcsName: str, pstgDest: "IStorage", pwcsNewName: str, grfFlags: int
        ) -> hints.Hresult: ...
        def Commit(self, grfCommitFlags: int) -> hints.Hresult: ...
        def Revert(self) -> hints.Hresult: ...
        def RemoteEnumElements(
            self,
            reserved1: _Zero,
            cbReserved2: _Zero,
            reserved2: _Null,
            reserved3: _Zero,
        ) -> NoReturn: ...
        def EnumElements(
            self, reserved1: _Zero, reserved2: _Null, reserved3: _Zero
        ) -> IEnumSTATSTG: ...
        def DestroyElement(self, pwcsName: str) -> hints.Hresult: ...
        def RenameElement(
            self, pwcsOldName: str, pwcsNewName: str
        ) -> hints.Hresult: ...
        def SetElementTimes(
            self,
            pwcsName: str,
            pctime: Optional[FILETIME],
            patime: Optional[FILETIME],
            pmtime: Optional[FILETIME],
        ) -> hints.Hresult: ...
        def SetClass(self, clsid: GUID) -> hints.Hresult: ...
        def SetStateBits(self, grfStateBits: int, grfMask: int) -> hints.Hresult: ...
        def Stat(self, grfStatFlag: int) -> _tagSTATSTG: ...
    else:
        OpenStream = instancemethod(_OpenStreamCaller, None, None)
        EnumElements = instancemethod(_EnumElementsCaller, None, None)


# Assigned after the class bodies because the methods reference
# `IStorage`/`IEnumSTATSTG` themselves. Names and order match the
# generated definition (15 methods, `Remote*` spellings included).
IEnumSTATSTG._methods_ = [
    COMMETHOD(
        [],
        HRESULT,
        "RemoteNext",
        (["in"], c_ulong, "celt"),
        (["out"], POINTER(_tagSTATSTG), "rgelt"),
        (["out"], POINTER(c_ulong), "pceltFetched"),
    ),
    COMMETHOD([], HRESULT, "Skip", (["in"], c_ulong, "celt")),
    COMMETHOD([], HRESULT, "Reset"),
    COMMETHOD(
        [], HRESULT, "Clone", (["out"], POINTER(POINTER(IEnumSTATSTG)), "ppenum")
    ),
]

IStorage._methods_ = [
    COMMETHOD(
        [],
        HRESULT,
        "CreateStream",
        (["in"], _WSTRING, "pwcsName"),
        (["in"], c_ulong, "grfMode"),
        (["in"], c_ulong, "reserved1"),
        (["in"], c_ulong, "reserved2"),
        (["out"], POINTER(POINTER(_IStream)), "ppstm"),
    ),
    COMMETHOD(
        [],
        HRESULT,
        "RemoteOpenStream",
        (["in"], _WSTRING, "pwcsName"),
        (["in"], c_ulong, "cbReserved1"),
        (["in"], POINTER(c_ubyte), "reserved1"),
        (["in"], c_ulong, "grfMode"),
        (["in"], c_ulong, "reserved2"),
        (["out"], POINTER(POINTER(_IStream)), "ppstm"),
    ),
    COMMETHOD(
        [],
        HRESULT,
        "CreateStorage",
        (["in"], _WSTRING, "pwcsName"),
        (["in"], c_ulong, "grfMode"),
        (["in"], c_ulong, "reserved1"),
        (["in"], c_ulong, "reserved2"),
        (["out"], POINTER(POINTER(IStorage)), "ppstg"),
    ),
    COMMETHOD(
        [],
        HRESULT,
        "OpenStorage",
        (["in"], _WSTRING, "pwcsName"),
        (["in"], POINTER(IStorage), "pstgPriority"),
        (["in"], c_ulong, "grfMode"),
        (["in"], _wireSNB, "snbExclude"),
        (["in"], c_ulong, "reserved"),
        (["out"], POINTER(POINTER(IStorage)), "ppstg"),
    ),
    COMMETHOD(
        [],
        HRESULT,
        "RemoteCopyTo",
        (["in"], c_ulong, "ciidExclude"),
        (["in"], POINTER(GUID), "rgiidExclude"),
        (["in"], _wireSNB, "snbExclude"),
        (["in"], POINTER(IStorage), "pstgDest"),
    ),
    COMMETHOD(
        [],
        HRESULT,
        "MoveElementTo",
        (["in"], _WSTRING, "pwcsName"),
        (["in"], POINTER(IStorage), "pstgDest"),
        (["in"], _WSTRING, "pwcsNewName"),
        (["in"], c_ulong, "grfFlags"),
    ),
    COMMETHOD([], HRESULT, "Commit", (["in"], c_ulong, "grfCommitFlags")),
    COMMETHOD([], HRESULT, "Revert"),
    COMMETHOD(
        [],
        HRESULT,
        "RemoteEnumElements",
        (["in"], c_ulong, "reserved1"),
        (["in"], c_ulong, "cbReserved2"),
        (["in"], POINTER(c_ubyte), "reserved2"),
        (["in"], c_ulong, "reserved3"),
        (["out"], POINTER(POINTER(IEnumSTATSTG)), "ppenum"),
    ),
    COMMETHOD([], HRESULT, "DestroyElement", (["in"], _WSTRING, "pwcsName")),
    COMMETHOD(
        [],
        HRESULT,
        "RenameElement",
        (["in"], _WSTRING, "pwcsOldName"),
        (["in"], _WSTRING, "pwcsNewName"),
    ),
    COMMETHOD(
        [],
        HRESULT,
        "SetElementTimes",
        (["in"], _WSTRING, "pwcsName"),
        (["in"], POINTER(FILETIME), "pctime"),
        (["in"], POINTER(FILETIME), "patime"),
        (["in"], POINTER(FILETIME), "pmtime"),
    ),
    COMMETHOD([], HRESULT, "SetClass", (["in"], POINTER(GUID), "clsid")),
    COMMETHOD(
        [],
        HRESULT,
        "SetStateBits",
        (["in"], c_ulong, "grfStateBits"),
        (["in"], c_ulong, "grfMask"),
    ),
    COMMETHOD(
        [],
        HRESULT,
        "Stat",
        (["out"], POINTER(_tagSTATSTG), "pstatstg"),
        (["in"], c_ulong, "grfStatFlag"),
    ),
]


__known_symbols__ = ["IEnumSTATSTG", "IStorage", "tagRemSNB"]
