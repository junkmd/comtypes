import unittest

from comtypes import GUID, CoCreateInstance
from comtypes.automation import IDispatch
from comtypes.client import CreateObject, GetModule
from comtypes.client.dynamic import _Dispatch

MSCORLIB_LIBID = "{BED7F4EA-1A96-11D2-8F08-00A0C9A6186D}"

try:
    GetModule((MSCORLIB_LIBID,))
    from comtypes.gen import mscorlib

    IMPORT_FAILED = False
except (ImportError, OSError):
    IMPORT_FAILED = True


CLSID_ArrayList = GUID("{6896B49D-7AFB-34DC-934E-5ADD38EEEE39}")


def _is_mscorlib_activation_available() -> bool:
    # Whether these types can be activated depends on the installed runtimes and
    # on the activation policy of the host process, so just try it.
    try:
        CoCreateInstance(CLSID_ArrayList)
    except OSError:
        return False
    return True


MSCORLIB_ACTIVATION_AVAILABLE = _is_mscorlib_activation_available()


@unittest.skipIf(
    IMPORT_FAILED, "This depends on the mscorlib type library being registered."
)
@unittest.skipUnless(
    MSCORLIB_ACTIVATION_AVAILABLE,
    "This depends on mscorlib types being activatable "
    "(.NET Framework 3.5 or legacy CLR v2 activation).",
)
class Test_ArrayList(unittest.TestCase):
    # The interface has to be specified explicitly to call the methods directly.
    # `GetTypeInfo(0)` on the object returns the type information of `_ArrayList`,
    # which lists only the methods of `IUnknown` and `IDispatch`. `CreateObject`
    # cannot find `Add` or `Count` there, with or without `dynamic=True`.

    def test_createobject_ilist(self):
        # `IList` defines its methods in the type library, so they can be called
        # directly. `Count` belongs to `ICollection`.
        lst = CreateObject("System.Collections.ArrayList", interface=mscorlib.IList)
        col = lst.QueryInterface(mscorlib.ICollection)
        self.assertEqual(col.Count, 0)
        self.assertEqual(lst.Add("foo"), 0)
        self.assertEqual(lst.Add(3), 1)
        self.assertEqual(col.Count, 2)
        self.assertEqual(lst.Item[0], "foo")
        self.assertEqual(lst.Item[1], 3)

    def test_createobject_arraylist(self):
        # `_ArrayList` is the class interface of `ArrayList`. The type library
        # does not describe its members, so the generated interface has none.
        obj = CreateObject(
            "System.Collections.ArrayList", interface=mscorlib._ArrayList
        )
        with self.assertRaises(AttributeError):
            obj.Add
        with self.assertRaises(AttributeError):
            obj.Contains
        # Calling by name through the inherited `IDispatch` works.
        (add_id,) = obj.GetIDsOfNames("Add")
        (contains_id,) = obj.GetIDsOfNames("Contains")
        self.assertEqual(obj.Invoke(add_id, "foo"), 0)
        self.assertTrue(obj.Invoke(contains_id, "foo"))

    def test_dynamic_true_currently_fails(self):
        # CHARACTERIZATION: `dynamic=True` picks lazybind because
        # `GetTypeInfo(0)` succeeds, and the type information lists no
        # members, so attribute access raises `NameError`. After a fix,
        # this should call `Add` and return 0 instead.
        obj = CreateObject("System.Collections.ArrayList", dynamic=True)
        with self.assertRaises(
            NameError,
            msg="CHARACTERIZATION: after the fix, `obj.Add('foo')` should "
            "return 0 instead of raising `NameError`.",
        ):
            obj.Add("foo")

    def test_fully_dynamic_dispatch(self):
        # The fully dynamic wrapper resolves names through
        # `GetIDsOfNames`, so it does not need the type information.
        obj = CreateObject("System.Collections.ArrayList", interface=IDispatch)
        dyn = _Dispatch(obj)
        self.assertEqual(dyn.Add("foo"), 0)
        self.assertEqual(dyn.Add(3), 1)
        self.assertEqual(dyn.Count, 2)
        self.assertTrue(dyn.Contains("foo"))


if __name__ == "__main__":
    unittest.main()
