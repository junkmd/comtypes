"""Opt-in static definition for `ILockBytes`.

Not registered as a known symbol yet, so generated modules keep
their own class; import from here explicitly to use it. Creation
functions (`CreateILockBytesOnHGlobal` and friends) are not part
of this module yet: their public signatures are still to be
discussed. `Stat` returns the static `comtypes.stream.tagSTATSTG`,
whose `pwcsName` is already copied and freed: do not free it.
"""

from ctypes import HRESULT, POINTER, c_ubyte, c_ulong
from ctypes.wintypes import ULARGE_INTEGER
from typing import TYPE_CHECKING

from comtypes import COMMETHOD, GUID, IUnknown
from comtypes.stream import STATFLAG_DEFAULT, STATFLAG_NONAME, STATFLAG_NOOPEN
from comtypes.stream import tagSTATSTG as _tagSTATSTG

if TYPE_CHECKING:
    from ctypes import Array as _CArrayType

    from comtypes import hints  # type: ignore

__all__ = [
    "ILockBytes",
    "STATFLAG_DEFAULT",
    "STATFLAG_NONAME",
    "STATFLAG_NOOPEN",
]


class ILockBytes(IUnknown):
    """Reads and writes a byte array backed by physical storage.

    https://learn.microsoft.com/en-us/windows/win32/api/objidl/nn-objidl-ilockbytes

    Method names match the generated definition: the local
    `ReadAt`/`WriteAt` appear as `RemoteReadAt`/`RemoteWriteAt`,
    and `pv` must be a pre-allocated buffer of `cb` bytes.
    """

    _iid_ = GUID("{0000000A-0000-0000-C000-000000000046}")
    _idlflags_ = []

    if TYPE_CHECKING:  # commembers

        def RemoteReadAt(
            self, ulOffset: int, pv: "_CArrayType[c_ubyte]", cb: int
        ) -> int: ...
        def RemoteWriteAt(
            self, ulOffset: int, pv: "_CArrayType[c_ubyte]", cb: int
        ) -> int: ...
        def Flush(self) -> hints.Hresult: ...
        def SetSize(self, cb: int) -> hints.Hresult: ...
        def LockRegion(
            self, libOffset: int, cb: int, dwLockType: int
        ) -> hints.Hresult: ...
        def UnlockRegion(
            self, libOffset: int, cb: int, dwLockType: int
        ) -> hints.Hresult: ...
        def Stat(self, grfStatFlag: int) -> _tagSTATSTG: ...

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
            (["out"], POINTER(_tagSTATSTG), "pstatstg"),
            (["in"], c_ulong, "grfStatFlag"),
        ),
    ]


__known_symbols__ = ["ILockBytes"]
