"""Raw ole32 entry points for the oleobject tests.

The public creation-function signatures are still to be discussed,
so the tests call these directly instead of a public wrapper.
"""

from ctypes import HRESULT, POINTER, OleDLL, byref

from comtypes import GUID
from comtypes.oleobject import IEnumOLEVERB, IOleAdviseHolder

_ole32 = OleDLL("ole32")

_OleRegEnumVerbs = _ole32.OleRegEnumVerbs
_OleRegEnumVerbs.argtypes = [POINTER(GUID), POINTER(POINTER(IEnumOLEVERB))]
_OleRegEnumVerbs.restype = HRESULT

_CreateOleAdviseHolder = _ole32.CreateOleAdviseHolder
_CreateOleAdviseHolder.argtypes = [POINTER(POINTER(IOleAdviseHolder))]
_CreateOleAdviseHolder.restype = HRESULT


def OleRegEnumVerbs(clsid: GUID) -> IEnumOLEVERB:
    ppenum = POINTER(IEnumOLEVERB)()
    _OleRegEnumVerbs(byref(clsid), byref(ppenum))
    return ppenum  # type: ignore[return-value]


def CreateOleAdviseHolder() -> IOleAdviseHolder:
    ppv = POINTER(IOleAdviseHolder)()
    _CreateOleAdviseHolder(byref(ppv))
    return ppv  # type: ignore[return-value]
