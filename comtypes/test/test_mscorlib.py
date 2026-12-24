import platform
import struct
import sys
import unittest
import winreg

from comtypes import CLSCTX_INPROC_SERVER, GUID, CoCreateInstance
from comtypes.automation import DISPATCH_PROPERTYGET, IDispatch
from comtypes.client import CreateObject

# The COM registration of .NET Framework BCL types such as
# System.Collections.ArrayList points at mscoree.dll with
# `Assembly=mscorlib, Version=2.0.0.0`, so activation needs the CLR v2
# (.NET Framework 3.5) unless the host process opts into legacy
# activation on CLR v4.  On a .NET Framework 4.x-only machine the shim
# fails with CLR_E_SHIM_RUNTIMELOAD instead of REGDB_E_CLASSNOTREG.
CLR_E_SHIM_RUNTIMELOAD = 0x80131700 - 0x100000000
REGDB_E_CLASSNOTREG = 0x80040154 - 0x100000000
KNOWN_ACTIVATION_FAILURES = (CLR_E_SHIM_RUNTIMELOAD, REGDB_E_CLASSNOTREG)

CLSID_ArrayList = GUID("{6896B49D-7AFB-34DC-934E-5ADD38EEEE39}")


def _report_environment() -> None:
    bits = struct.calcsize("P") * 8
    print(
        f"mscorlib probe: python={sys.version.split()[0]} bits={bits} "
        f"platform={platform.platform()}"
    )


def _report_registration(progid: str) -> None:
    try:
        with winreg.OpenKey(winreg.HKEY_CLASSES_ROOT, rf"{progid}\CLSID") as key:
            clsid = winreg.EnumValue(key, 0)[1]
        with winreg.OpenKey(
            winreg.HKEY_CLASSES_ROOT, rf"CLSID\{clsid}\InprocServer32"
        ) as key:
            values = {}
            index = 0
            while True:
                try:
                    name, value, _ = winreg.EnumValue(key, index)
                except OSError:
                    break
                values[name or "(default)"] = value
                index += 1
    except OSError as e:
        print(f"mscorlib probe: {progid} registration unreadable: {e}")
        return
    print(f"mscorlib probe: {progid} CLSID={clsid} InprocServer32={values}")


class Test_MscorlibActivation(unittest.TestCase):
    def test_createobject_collections(self):
        _report_environment()
        cases = [
            ("System.Collections.ArrayList", "Add", ("item",)),
            ("System.Collections.SortedList", "Add", ("key", "value")),
            ("System.Collections.Stack", "Push", ("item",)),
            ("System.Collections.Queue", "Enqueue", ("item",)),
            ("System.Collections.Hashtable", "Add", ("key", "value")),
        ]
        for progid, method, args in cases:
            with self.subTest(progid=progid):
                _report_registration(progid)
                try:
                    obj = CreateObject(progid, interface=IDispatch)
                except OSError as e:
                    print(
                        f"mscorlib probe: CreateObject({progid!r}) failed "
                        f"winerror={e.winerror:#010x} ({e.winerror}) {e}"
                    )
                    self.assertIn(e.winerror, KNOWN_ACTIVATION_FAILURES)
                    continue
                print(f"mscorlib probe: CreateObject({progid!r}) succeeded: {obj!r}")
                # Neither the generated `_ArrayList`-style interfaces nor
                # lazybind expose `Add`/`Push`/... under those names, so
                # report what the type information actually contains and
                # call through IDispatch by name.
                tinfo = obj.GetTypeInfo(0)
                ta = tinfo.GetTypeAttr()
                names = [
                    tinfo.GetNames(tinfo.GetFuncDesc(i).memid)[0]
                    for i in range(ta.cFuncs)
                ]
                print(f"mscorlib probe: {progid} typeinfo funcs={names}")
                (dispid,) = obj.GetIDsOfNames(method)
                obj.Invoke(dispid, *args)
                (count_dispid,) = obj.GetIDsOfNames("Count")
                count = obj.Invoke(count_dispid, _invkind=DISPATCH_PROPERTYGET)
                self.assertEqual(count, 1)

    def test_cocreateinstance_arraylist(self):
        _report_environment()
        _report_registration("System.Collections.ArrayList")
        try:
            punk = CoCreateInstance(
                CLSID_ArrayList,
                interface=IDispatch,
                clsctx=CLSCTX_INPROC_SERVER,
            )
        except OSError as e:
            print(
                "mscorlib probe: CoCreateInstance(CLSID_ArrayList) failed "
                f"winerror={e.winerror:#010x} ({e.winerror}) {e}"
            )
            self.assertIn(e.winerror, KNOWN_ACTIVATION_FAILURES)
            return
        print(f"mscorlib probe: CoCreateInstance(CLSID_ArrayList) succeeded: {punk!r}")
        self.assertIsInstance(punk, IDispatch)
