"""Temporary probe: can we drive the IMPLICITAPPOBJ path via monkeypatch?"""

import ctypes
import unittest
from ctypes import byref

from comtypes import GUID, POINTER, typeinfo
from comtypes.typeinfo import LoadTypeLibEx

OUT = []


def log(*a):
    OUT.append(" ".join(str(x) for x in a))


class Probe(unittest.TestCase):
    def test_monkeypatch(self):
        tlib = LoadTypeLibEx("stdole2.tlb")
        tcomp = tlib.GetTypeComp()
        IID_Picture = GUID("{7BF80981-BF32-101A-8BBB-00AA00300CAB}")
        tinfo = tlib.GetTypeInfoOfGuid(IID_Picture)
        vardesc_ptr = tinfo._GetVarDesc(0)
        log("vardesc_ptr:", bool(vardesc_ptr))

        def fake(name, lHashVal, flags, ppTInfo, pDescKind, pBindPtr):
            log("fake called")
            pDescKind._obj.value = typeinfo.DESCKIND_IMPLICITAPPOBJ
            pBindPtr._obj.lpvardesc = vardesc_ptr
            ctypes.memmove(
                ctypes.byref(ppTInfo._obj),
                ctypes.byref(tinfo),
                ctypes.sizeof(tinfo),
            )

        tcomp._ITypeComp__com_Bind = fake
        try:
            tcomp.Bind("Whatever")
        except NotImplementedError:
            log("raised NotImplementedError")
        except Exception as e:  # noqa: BLE001
            log("raised", type(e).__name__, e)

    def test_zzz(self):
        with open("probe_out.txt", "w", encoding="utf-8") as f:
            f.write("\n".join(OUT))


if __name__ == "__main__":
    unittest.main()
