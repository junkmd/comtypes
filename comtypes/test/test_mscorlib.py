import unittest

from comtypes import CLSCTX_INPROC_SERVER, GUID, CoCreateInstance
from comtypes.automation import DISPATCH_PROPERTYGET, IDispatch
from comtypes.client import CreateObject, GetModule

# LIBID of the mscorlib type library.
MSCORLIB_LIBID = "{BED7F4EA-1A96-11D2-8F08-00A0C9A6186D}"

try:
    GetModule((MSCORLIB_LIBID,))
    IMPORT_FAILED = False
except (ImportError, OSError):
    # mscorlib type library not registered; tests depending on it will
    # be skipped.
    IMPORT_FAILED = True

CLSID_ArrayList = GUID("{6896B49D-7AFB-34DC-934E-5ADD38EEEE39}")


@unittest.skipIf(
    IMPORT_FAILED, "This depends on the mscorlib type library being registered."
)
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
                obj = CreateObject(progid, interface=IDispatch)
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
        punk = CoCreateInstance(
            CLSID_ArrayList,
            interface=IDispatch,
            clsctx=CLSCTX_INPROC_SERVER,
        )
        self.assertIsInstance(punk, IDispatch)
