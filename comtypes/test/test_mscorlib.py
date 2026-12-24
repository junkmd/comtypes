import unittest

from comtypes import CLSCTX_INPROC_SERVER, GUID, CoCreateInstance, IUnknown
from comtypes.automation import IDispatch
from comtypes.client import CreateObject, GetModule

# LIBID of the mscorlib type library.
MSCORLIB_LIBID = "{BED7F4EA-1A96-11D2-8F08-00A0C9A6186D}"

try:
    GetModule((MSCORLIB_LIBID,))
    from comtypes.gen import mscorlib

    IMPORT_FAILED = False
except (ImportError, OSError):
    # mscorlib type library not registered; tests depending on it will
    # be skipped.
    IMPORT_FAILED = True

CLSID_ArrayList = GUID("{6896B49D-7AFB-34DC-934E-5ADD38EEEE39}")


def _is_mscorlib_activation_available() -> bool:
    """Return whether mscorlib types can be activated in this process.

    The COM registration of .NET Framework BCL types such as
    System.Collections.ArrayList points at mscoree.dll with
    `Assembly=mscorlib, Version=2.0.0.0`, so activation needs the CLR
    v2 (.NET Framework 3.5) unless the host process opts into legacy
    activation on CLR v4.  On a .NET Framework 4.x-only machine the
    shim fails with CLR_E_SHIM_RUNTIMELOAD.

    No LBYL check decides this: `GetModule` success only proves the
    type library is registered, the registry `NDP` install flags and
    `ICLRMetaHost::GetRuntime` only prove a runtime is present, and
    neither accounts for the host process's activation policy, under
    which activation can succeed on CLR v4 without CLR v2 installed
    or fail with another runtime already bound as the legacy one.
    So probe EAFP-style by activating; the created object is not
    assigned anywhere and is released immediately, leaving only the
    boolean at module level.
    """
    try:
        # `interface=IUnknown` keeps this to activation alone:
        # omitting it would also run `GetBestInterface`, and
        # `IDispatch` would add a QueryInterface requirement.
        CreateObject("System.Collections.ArrayList", interface=IUnknown)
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
class Test_MscorlibActivation(unittest.TestCase):
    def test_arraylist_class_interface(self):
        # The generated `_ArrayList` class interface can be created,
        # but it exposes neither `Add` nor `Count`.  The same holds
        # for `CreateObject(..., dynamic=True)`: `GetTypeInfo(0)`
        # returns IDispatch's own type information, so lazy binding
        # has nothing to bind to and raises `NameError`.
        obj = CreateObject(
            "System.Collections.ArrayList", interface=mscorlib._ArrayList
        )
        with self.assertRaises(AttributeError):
            obj.Add
        with self.assertRaises(AttributeError):
            obj.Count
        # Calling by name through the inherited IDispatch works.
        # `GetIDsOfNames` with multiple names treats all but the
        # first as parameter names of that member, so each member
        # name is looked up separately.
        (add_id,) = obj.GetIDsOfNames("Add")
        (contains_id,) = obj.GetIDsOfNames("Contains")
        self.assertEqual(obj.Invoke(add_id, "item"), 0)
        self.assertTrue(obj.Invoke(contains_id, "item"))

    def test_arraylist_ilist_and_icollection(self):
        # Explicitly specifying interfaces defined in mscorlib works:
        # `Add` is on `IList`, and `Count` is on `ICollection`.
        obj = CreateObject("System.Collections.ArrayList", interface=mscorlib.IList)
        # `IList.Add` returns the index at which the item was added,
        # not an HRESULT.
        self.assertEqual(obj.Add("item"), 0)
        self.assertEqual(obj.Add("another"), 1)
        collection = obj.QueryInterface(mscorlib.ICollection)
        self.assertEqual(collection.Count, 2)

    def test_cocreateinstance_arraylist(self):
        punk = CoCreateInstance(
            CLSID_ArrayList,
            interface=IDispatch,
            clsctx=CLSCTX_INPROC_SERVER,
        )
        self.assertIsInstance(punk, IDispatch)
