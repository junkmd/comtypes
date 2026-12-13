from ctypes import HRESULT, POINTER, Structure, c_ubyte, c_ulong, c_ushort, c_wchar_p
from ctypes.wintypes import FILETIME
from typing import TYPE_CHECKING, Literal, NoReturn, Optional

from comtypes import COMMETHOD, GUID, IUnknown, instancemethod
from comtypes._memberspec import create_com_method_callers
from comtypes.stream import IStream, tagSTATSTG

if TYPE_CHECKING:
    from ctypes import Array as _CArrayType

    from comtypes import hints  # type: ignore

    _Zero = Literal[0]
    _Null = Literal[None]

WSTRING = c_wchar_p

######################################################################


class tagRemSNB(Structure):
    _pack_ = 4
    _fields_ = [
        ("ulCntStr", c_ulong),
        ("ulCntChar", c_ulong),
        ("rgString", POINTER(c_ushort)),
    ]


wireSNB = POINTER(tagRemSNB)


class IEnumSTATSTG(IUnknown):
    """The interface that enumerates an array of STATSTG structures."""

    _iid_ = GUID("{0000000D-0000-0000-C000-000000000046}")
    _idlflags_ = []

    if TYPE_CHECKING:  # commembers

        def RemoteNext(self, celt: int) -> tuple[tagSTATSTG, int]: ...
        def Skip(self, celt: int) -> hints.Hresult: ...
        def Reset(self) -> hints.Hresult: ...
        def Clone(self) -> "IEnumSTATSTG": ...

    def __iter__(self) -> "hints.Self":
        return self

    def __next__(self) -> tagSTATSTG:
        item, fetched = self.RemoteNext(1)
        if fetched:
            return item
        raise StopIteration

    def __getitem__(self, index: int) -> tagSTATSTG:
        self.Reset()
        self.Skip(index)
        item, fetched = self.RemoteNext(1)
        if fetched:
            return item
        raise IndexError(index)


IID_IStorage = GUID("{0000000B-0000-0000-C000-000000000046}")
_, _OpenStreamHighLevelCaller = create_com_method_callers(
    4,  # vtable index
    COMMETHOD(
        [],
        HRESULT,
        "OpenStream",
        (["in"], WSTRING, "pwcsName"),
        (["in"], POINTER(c_ubyte), "reserved1"),
        (["in"], c_ulong, "grfMode"),
        (["in"], c_ulong, "reserved2"),
        (["out"], POINTER(POINTER(IStream)), "ppstm"),
    ),
    IID_IStorage,
)
_, _EnumElementsHighLevelCaller = create_com_method_callers(
    11,  # vtable index
    COMMETHOD(
        [],
        HRESULT,
        "EnumElements",
        (["in"], c_ulong, "reserved1"),
        (["in"], POINTER(c_ubyte), "reserved2"),
        (["in"], c_ulong, "reserved3"),
        (["out"], POINTER(POINTER(IEnumSTATSTG)), "ppenum"),
    ),
    IID_IStorage,
)


class IStorage(IUnknown):
    """The interface that supports the creation and management of structured
    storage objects.
    """

    _iid_ = IID_IStorage
    _idlflags_ = []

    if TYPE_CHECKING:  # commembers

        def CreateStream(
            self, pwcsName: str, grfMode: int, reserved1: _Zero, reserved2: _Zero
        ) -> IStream: ...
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
        ) -> IStream: ...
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
        def Stat(self, grfStatFlag: int) -> tagSTATSTG: ...
    else:
        OpenStream = instancemethod(_OpenStreamHighLevelCaller, None, None)
        EnumElements = instancemethod(_EnumElementsHighLevelCaller, None, None)


IEnumSTATSTG._methods_ = [
    COMMETHOD(
        [],
        HRESULT,
        "RemoteNext",
        (["in"], c_ulong, "celt"),
        (["out"], POINTER(tagSTATSTG), "rgelt"),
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
        (["in"], WSTRING, "pwcsName"),
        (["in"], c_ulong, "grfMode"),
        (["in"], c_ulong, "reserved1"),
        (["in"], c_ulong, "reserved2"),
        (["out"], POINTER(POINTER(IStream)), "ppstm"),
    ),
    COMMETHOD(
        [],
        HRESULT,
        "RemoteOpenStream",
        (["in"], WSTRING, "pwcsName"),
        (["in"], c_ulong, "cbReserved1"),
        (["in"], POINTER(c_ubyte), "reserved1"),
        (["in"], c_ulong, "grfMode"),
        (["in"], c_ulong, "reserved2"),
        (["out"], POINTER(POINTER(IStream)), "ppstm"),
    ),
    COMMETHOD(
        [],
        HRESULT,
        "CreateStorage",
        (["in"], WSTRING, "pwcsName"),
        (["in"], c_ulong, "grfMode"),
        (["in"], c_ulong, "reserved1"),
        (["in"], c_ulong, "reserved2"),
        (["out"], POINTER(POINTER(IStorage)), "ppstg"),
    ),
    COMMETHOD(
        [],
        HRESULT,
        "OpenStorage",
        (["in"], WSTRING, "pwcsName"),
        (["in"], POINTER(IStorage), "pstgPriority"),
        (["in"], c_ulong, "grfMode"),
        (["in"], wireSNB, "snbExclude"),
        (["in"], c_ulong, "reserved"),
        (["out"], POINTER(POINTER(IStorage)), "ppstg"),
    ),
    COMMETHOD(
        [],
        HRESULT,
        "RemoteCopyTo",
        (["in"], c_ulong, "ciidExclude"),
        (["in"], POINTER(GUID), "rgiidExclude"),
        (["in"], wireSNB, "snbExclude"),
        (["in"], POINTER(IStorage), "pstgDest"),
    ),
    COMMETHOD(
        [],
        HRESULT,
        "MoveElementTo",
        (["in"], WSTRING, "pwcsName"),
        (["in"], POINTER(IStorage), "pstgDest"),
        (["in"], WSTRING, "pwcsNewName"),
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
    COMMETHOD([], HRESULT, "DestroyElement", (["in"], WSTRING, "pwcsName")),
    COMMETHOD(
        [],
        HRESULT,
        "RenameElement",
        (["in"], WSTRING, "pwcsOldName"),
        (["in"], WSTRING, "pwcsNewName"),
    ),
    COMMETHOD(
        [],
        HRESULT,
        "SetElementTimes",
        (["in"], WSTRING, "pwcsName"),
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
        (["out"], POINTER(tagSTATSTG), "pstatstg"),
        (["in"], c_ulong, "grfStatFlag"),
    ),
]


# fmt: off
__known_symbols__ = [
    'IEnumSTATSTG', 'IStorage', 'tagRemSNB',
]
# fmt: on
