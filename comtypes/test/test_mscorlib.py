import unittest

from comtypes import CLSCTX_INPROC_SERVER, GUID, CoCreateInstance
from comtypes.automation import DISPATCH_PROPERTYGET, IDispatch
from comtypes.client import CreateObject, GetModule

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
        CreateObject("System.Collections.ArrayList", interface=IDispatch)
    except OSError:
        return False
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

    def test_interface_specification_probe(self):
        mod = GetModule(("{BED7F4EA-1A96-11D2-8F08-00A0C9A6186D}",))
        names = [
            n
            for n in dir(mod)
            if "List" in n or "Array" in n or n in ("ICollection", "IEnumerable")
        ]
        print(f"mscorlib probe: generated names={names}")
        for name in names:
            interface = getattr(mod, name)
            try:
                obj = CreateObject("System.Collections.ArrayList", interface=interface)
            except Exception as e:
                print(f"mscorlib probe: interface={name} create failed: {e!r}")
                continue
            print(f"mscorlib probe: interface={name} created: {obj!r}")
            for attr in ("Add", "Count"):
                try:
                    value = getattr(obj, attr)
                except Exception as e:
                    print(f"mscorlib probe: interface={name} {attr} failed: {e!r}")
                else:
                    print(f"mscorlib probe: interface={name} {attr}={value!r}")
                    if attr == "Add":
                        try:
                            result = value("item")
                        except Exception as e:
                            print(
                                f"mscorlib probe: interface={name} "
                                f"Add('item') failed: {e!r}"
                            )
                        else:
                            print(
                                f"mscorlib probe: interface={name} "
                                f"Add('item')={result!r}"
                            )

    def test_cocreateinstance_arraylist(self):
        punk = CoCreateInstance(
            CLSID_ArrayList,
            interface=IDispatch,
            clsctx=CLSCTX_INPROC_SERVER,
        )
        self.assertIsInstance(punk, IDispatch)
