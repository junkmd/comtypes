"""Raw ole32 entry points for the dataobject tests.

The public creation-function signatures are still to be discussed,
so the tests call these directly instead of a public wrapper.
"""

from ctypes import HRESULT, POINTER, OleDLL, byref
from ctypes.wintypes import DWORD

from comtypes import GUID
from comtypes.dataobject import IDataAdviseHolder, IEnumFORMATETC

_ole32 = OleDLL("ole32")

_OleRegEnumFormatEtc = _ole32.OleRegEnumFormatEtc
_OleRegEnumFormatEtc.argtypes = [POINTER(GUID), DWORD, POINTER(POINTER(IEnumFORMATETC))]
_OleRegEnumFormatEtc.restype = HRESULT

_CreateDataAdviseHolder = _ole32.CreateDataAdviseHolder
_CreateDataAdviseHolder.argtypes = [POINTER(POINTER(IDataAdviseHolder))]
_CreateDataAdviseHolder.restype = HRESULT


def OleRegEnumFormatEtc(clsid: GUID, dwDirection: int) -> IEnumFORMATETC:
    ppenum = POINTER(IEnumFORMATETC)()
    _OleRegEnumFormatEtc(byref(clsid), dwDirection, byref(ppenum))
    return ppenum  # type: ignore[return-value]


def CreateDataAdviseHolder() -> IDataAdviseHolder:
    ppv = POINTER(IDataAdviseHolder)()
    _CreateDataAdviseHolder(byref(ppv))
    return ppv  # type: ignore[return-value]
