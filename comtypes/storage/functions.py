from ctypes import HRESULT, POINTER, OleDLL, byref
from ctypes.wintypes import BOOL, DWORD, HGLOBAL, LPCWSTR
from typing import Optional

from comtypes.storage import IStorage
from comtypes.stream import IStream

_ole32 = OleDLL("ole32")

_CreateStreamOnHGlobal = _ole32.CreateStreamOnHGlobal
_CreateStreamOnHGlobal.argtypes = [HGLOBAL, BOOL, POINTER(POINTER(IStream))]
_CreateStreamOnHGlobal.restype = HRESULT

_StgCreateDocfile = _ole32.StgCreateDocfile
_StgCreateDocfile.argtypes = [LPCWSTR, DWORD, DWORD, POINTER(POINTER(IStorage))]
_StgCreateDocfile.restype = HRESULT

_shlwapi = OleDLL("shlwapi")

_SHCreateStreamOnFileEx = _shlwapi.SHCreateStreamOnFileEx
_SHCreateStreamOnFileEx.argtypes = [
    LPCWSTR,  # pszFile
    DWORD,  # grfMode
    DWORD,  # dwAttributes
    BOOL,  # fCreate
    POINTER(IStream),  # pstmTemplate
    POINTER(POINTER(IStream)),  # ppstm
]
_SHCreateStreamOnFileEx.restype = HRESULT


def CreateStreamOnHGlobal(
    hGlobal: Optional[int] = None, fDeleteOnRelease: bool = True
) -> IStream:
    """Creates a stream object that uses an HGLOBAL memory handle to store the stream
    contents.

    https://learn.microsoft.com/en-us/windows/win32/api/combaseapi/nf-combaseapi-createstreamonhglobal
    """
    ppstm = POINTER(IStream)()  # type: ignore
    _CreateStreamOnHGlobal(hGlobal, fDeleteOnRelease, byref(ppstm))
    return ppstm  # type: ignore


def SHCreateStreamOnFileEx(
    pszFile: str,
    grfMode: int,
    dwAttributes: int,
    fCreate: bool,
    pstmTemplate: Optional[IStream] = None,
) -> IStream:
    """Opens or creates a file and retrieves a stream to read or write to that file.

    https://learn.microsoft.com/en-us/windows/win32/api/shlwapi/nf-shlwapi-shcreatestreamonfileex
    """
    ppstm = POINTER(IStream)()  # type: ignore
    _SHCreateStreamOnFileEx(
        pszFile, grfMode, dwAttributes, fCreate, pstmTemplate, byref(ppstm)
    )
    return ppstm  # type: ignore


def StgCreateDocfile(pwcsName: Optional[str], grfMode: int) -> IStorage:
    """Creates a new compound file storage object using the COM-provided compound file
    implementation for the IStorage interface.

    https://learn.microsoft.com/en-us/windows/win32/api/coml2api/nf-coml2api-stgcreatedocfile
    """
    storage = POINTER(IStorage)()  # type: ignore
    # The third parameter is reserved and must be 0.
    _StgCreateDocfile(pwcsName, grfMode, 0, storage)
    return storage  # type: ignore
