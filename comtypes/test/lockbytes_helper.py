"""Raw `ILockBytes` creation entry points for tests.

The public creation-function signatures are still to be discussed
with the community, so tests call the raw ole32 entry point here
instead of a `comtypes.lockbytes` wrapper.
"""

from ctypes import HRESULT, POINTER, OleDLL, byref, c_bool, c_void_p

from comtypes.lockbytes import ILockBytes

_ole32 = OleDLL("ole32")

# https://learn.microsoft.com/en-us/windows/win32/api/combaseapi/nf-combaseapi-createilockbytesonhglobal
_CreateILockBytesOnHGlobal = _ole32.CreateILockBytesOnHGlobal
_CreateILockBytesOnHGlobal.argtypes = [
    c_void_p,  # hGlobal; NULL allocates a new one
    c_bool,  # fDeleteOnRelease
    POINTER(POINTER(ILockBytes)),  # pplkbyt
]
_CreateILockBytesOnHGlobal.restype = HRESULT


def CreateILockBytesOnHGlobal() -> ILockBytes:
    """Creates an `ILockBytes` on a new, delete-on-release HGLOBAL."""
    lockbytes = POINTER(ILockBytes)()
    _CreateILockBytesOnHGlobal(None, True, byref(lockbytes))
    return lockbytes  # type: ignore[return-value]
