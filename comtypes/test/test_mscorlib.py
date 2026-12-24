import unittest

from comtypes import CLSCTX_INPROC_SERVER, GUID, CoCreateInstance
from comtypes.automation import DISPATCH_PROPERTYGET, IDispatch
from comtypes.client import CreateObject

CLSID_ArrayList = GUID("{6896B49D-7AFB-34DC-934E-5ADD38EEEE39}")


def _is_mscorlib_activation_available() -> bool:
    """Return whether mscorlib types can be activated in this process.

    The COM registration of .NET Framework BCL types such as
    System.Collections.ArrayList points at mscoree.dll with
    `Assembly=mscorlib, Version=2.0.0.0`, so activation needs the CLR
    v2 (.NET Framework 3.5) unless the host process opts into legacy
    activation on CLR v4.  On a .NET Framework 4.x-only machine the
    shim fails with CLR_E_SHIM_RUNTIMELOAD.  Probing by activation
    itself is the ground truth; the created object is released before
    returning, so only the boolean survives at module level.
    """
    try:
        obj = CreateObject("System.Collections.ArrayList", interface=IDispatch)
    except OSError:
        return False
    del obj
    return True


MSCORLIB_ACTIVATION_AVAILABLE = _is_mscorlib_activation_available()


@unittest.skipUnless(
    MSCORLIB_ACTIVATION_AVAILABLE,
    "This depends on mscorlib types being activatable "
    "(.NET Framework 3.5 or legacy CLR v2 activation).",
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
