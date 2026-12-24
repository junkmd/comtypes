import unittest

from comtypes import CLSCTX_INPROC_SERVER, GUID, CoCreateInstance
from comtypes.automation import DISPATCH_PROPERTYGET, IDispatch
from comtypes.client import CreateObject

# The COM registration of .NET Framework BCL types such as
# System.Collections.ArrayList points at mscoree.dll with
# `Assembly=mscorlib, Version=2.0.0.0`, so activation needs the CLR v2
# (.NET Framework 3.5) unless the host process opts into legacy
# activation on CLR v4.  On a .NET Framework 4.x-only machine the shim
# fails with CLR_E_SHIM_RUNTIMELOAD instead of REGDB_E_CLASSNOTREG.
# Skip rather than fail there: the test covers the interaction when
# activation is possible, not the host's .NET Framework installation.
CLR_E_SHIM_RUNTIMELOAD = 0x80131700 - 0x100000000
REGDB_E_CLASSNOTREG = 0x80040154 - 0x100000000
KNOWN_ACTIVATION_FAILURES = (CLR_E_SHIM_RUNTIMELOAD, REGDB_E_CLASSNOTREG)

CLSID_ArrayList = GUID("{6896B49D-7AFB-34DC-934E-5ADD38EEEE39}")


class Test_MscorlibActivation(unittest.TestCase):
    def test_createobject_collections(self):
        cases = [
            ("System.Collections.ArrayList", "Add", ("item",)),
            ("System.Collections.SortedList", "Add", ("key", "value")),
            ("System.Collections.Stack", "Push", ("item",)),
            ("System.Collections.Queue", "Enqueue", ("item",)),
            ("System.Collections.Hashtable", "Add", ("key", "value")),
        ]
        for progid, method, args in cases:
            with self.subTest(progid=progid):
                try:
                    obj = CreateObject(progid, interface=IDispatch)
                except OSError as e:
                    if e.winerror not in KNOWN_ACTIVATION_FAILURES:
                        raise
                    self.skipTest(f"{progid} cannot be activated: {e}")
                # Neither the generated `_ArrayList`-style interfaces nor
                # lazybind expose `Add`/`Push`/... under those names:
                # `GetTypeInfo(0)` returns IDispatch's own type
                # information.  Call through IDispatch by name instead.
                (dispid,) = obj.GetIDsOfNames(method)
                obj.Invoke(dispid, *args)
                (count_dispid,) = obj.GetIDsOfNames("Count")
                count = obj.Invoke(count_dispid, _invkind=DISPATCH_PROPERTYGET)
                self.assertEqual(count, 1)

    def test_cocreateinstance_arraylist(self):
        try:
            punk = CoCreateInstance(
                CLSID_ArrayList,
                interface=IDispatch,
                clsctx=CLSCTX_INPROC_SERVER,
            )
        except OSError as e:
            if e.winerror not in KNOWN_ACTIVATION_FAILURES:
                raise
            self.skipTest(f"ArrayList cannot be activated: {e}")
        self.assertIsInstance(punk, IDispatch)
