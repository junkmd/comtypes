from ctypes import POINTER, Structure
from ctypes.wintypes import BYTE, DWORD, WORD


class tagDVTARGETDEVICE(Structure):
    _fields_ = [
        ("tdSize", DWORD),
        ("tdDriverNameOffset", WORD),
        ("tdDeviceNameOffset", WORD),
        ("tdPortNameOffset", WORD),
        ("tdExtDevmodeOffset", WORD),
        ("tdData", POINTER(BYTE)),
    ]


DVTARGETDEVICE = tagDVTARGETDEVICE
