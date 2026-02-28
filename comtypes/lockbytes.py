from ctypes import HRESULT, POINTER, Array, c_ubyte, c_ulong
from ctypes.wintypes import ULARGE_INTEGER
from typing import TYPE_CHECKING

from comtypes import COMMETHOD, GUID, IUnknown
from comtypes.stream import tagSTATSTG

if TYPE_CHECKING:
    from comtypes import hints  # type: ignore


class ILockBytes(IUnknown):
    _iid_ = GUID("{0000000A-0000-0000-C000-000000000046}")
    _idlflags_ = []

    if TYPE_CHECKING:  # commembers
        # fmt: off
        def RemoteReadAt(self, ulOffset: int, pv: Array[c_ubyte], cb: int) -> int: ...  # noqa
        def RemoteWriteAt(self, ulOffset: int, pv: Array[c_ubyte], cb: int) -> int: ...  # noqa
        def Flush(self) -> hints.Hresult: ...   # noqa
        def SetSize(self, cb: int) -> hints.Hresult: ...   # noqa
        def LockRegion(self, libOffset: int, cb: int, dwLockType: int) -> hints.Hresult: ...   # noqa
        def UnlockRegion(self, libOffset: int, cb: int, dwLockType: int) -> hints.Hresult: ...   # noqa
        def Stat(self, grfStatFlag: int) -> tagSTATSTG: ...   # noqa
        # fmt: on

    _methods_ = [
        COMMETHOD(
            [],
            HRESULT,
            "RemoteReadAt",
            (["in"], ULARGE_INTEGER, "ulOffset"),
            (["in"], POINTER(c_ubyte), "pv"),
            (["in"], c_ulong, "cb"),
            (["out"], POINTER(c_ulong), "pcbRead"),
        ),
        COMMETHOD(
            [],
            HRESULT,
            "RemoteWriteAt",
            (["in"], ULARGE_INTEGER, "ulOffset"),
            (["in"], POINTER(c_ubyte), "pv"),
            (["in"], c_ulong, "cb"),
            (["out"], POINTER(c_ulong), "pcbWritten"),
        ),
        COMMETHOD([], HRESULT, "Flush"),
        COMMETHOD([], HRESULT, "SetSize", (["in"], ULARGE_INTEGER, "cb")),
        COMMETHOD(
            [],
            HRESULT,
            "LockRegion",
            (["in"], ULARGE_INTEGER, "libOffset"),
            (["in"], ULARGE_INTEGER, "cb"),
            (["in"], c_ulong, "dwLockType"),
        ),
        COMMETHOD(
            [],
            HRESULT,
            "UnlockRegion",
            (["in"], ULARGE_INTEGER, "libOffset"),
            (["in"], ULARGE_INTEGER, "cb"),
            (["in"], c_ulong, "dwLockType"),
        ),
        COMMETHOD(
            [],
            HRESULT,
            "Stat",
            (["out"], POINTER(tagSTATSTG), "pstatstg"),
            (["in"], c_ulong, "grfStatFlag"),
        ),
    ]


# STATFLAG
STATFLAG_DEFAULT = 0
STATFLAG_NONAME = 1
STATFLAG_NOOPEN = 2


# fmt: off
__known_symbols__ = [
    'ILockBytes',
]
# fmt: on
