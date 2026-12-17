import ctypes
import unittest as ut
from ctypes import POINTER
from ctypes.wintypes import BOOL, DWORD

import comtypes.client
from comtypes import BSTR, GUID, CoGetClassObject, IUnknown, shelllink
from comtypes._memberspec import PARAMFLAG_FIN, PARAMFLAG_FOUT
from comtypes.server import IClassFactory

CLSID_ShellLink = GUID("{00021401-0000-0000-C000-000000000046}")

REGDB_E_CLASSNOTREG = -2147221164  # 0x80040154
HKCU = 1  # HKEY_CURRENT_USER


class Test_CreateInstance(ut.TestCase):
    def test_returns_specified_interface_type_instance(self):
        class_factory = CoGetClassObject(CLSID_ShellLink)
        self.assertIsInstance(class_factory, IClassFactory)
        shlnk = class_factory.CreateInstance(interface=shelllink.IShellLinkW)
        self.assertIsInstance(shlnk, shelllink.IShellLinkW)
        shlnk.SetDescription("sample")
        self.assertEqual(shlnk.GetDescription(), "sample")

    def test_returns_iunknown_type_instance(self):
        class_factory = CoGetClassObject(CLSID_ShellLink)
        self.assertIsInstance(class_factory, IClassFactory)
        punk = class_factory.CreateInstance()
        self.assertIsInstance(punk, IUnknown)
        self.assertNotIsInstance(punk, shelllink.IShellLinkW)
        shlnk = punk.QueryInterface(shelllink.IShellLinkW)
        shlnk.SetDescription("sample")
        self.assertEqual(shlnk.GetDescription(), "sample")

    def test_returns_lazybind_dynamic_dispatch_if_typeinfo_is_available(self):
        # When `dynamic=True`, objects providing type information will return a
        # `lazybind.Dispatch` instance.
        class_factory = comtypes.client.GetClassObject("Scripting.Dictionary")
        self.assertIsInstance(class_factory, IClassFactory)
        dic = class_factory.CreateInstance(dynamic=True)
        self.assertIsInstance(dic, comtypes.client.lazybind.Dispatch)
        dic.Item["key"] = "value"
        self.assertEqual(dic.Item["key"], "value")

    def test_returns_fully_dynamic_dispatch_if_typeinfo_is_unavailable(self):
        # When `dynamic=True`, objects that do NOT provide type information (or
        # fail to provide it) will return a `dynamic._Dispatch` instance.
        class_factory = comtypes.client.GetClassObject("WindowsInstaller.Installer")
        self.assertIsInstance(class_factory, IClassFactory)
        inst = class_factory.CreateInstance(dynamic=True)
        self.assertIsInstance(inst, comtypes.client.dynamic._Dispatch)
        self.assertTrue(inst.RegistryValue(HKCU, r"Control Panel\Desktop"))

    def test_raises_valueerror_if_takes_dynamic_true_and_interface_explicitly(self):
        class_factory = CoGetClassObject(CLSID_ShellLink)
        self.assertIsInstance(class_factory, IClassFactory)
        with self.assertRaises(ValueError):
            class_factory.CreateInstance(  # type: ignore
                interface=shelllink.IShellLinkW,
                dynamic=True,  # type: ignore
            )

    def test_raises_class_not_reg_error_if_non_existent_clsid(self):
        # calling `CoGetClassObject` with a non-existent CLSID raises an `OSError`.
        with self.assertRaises(OSError) as cm:
            CoGetClassObject(GUID.create_new())
        self.assertEqual(cm.exception.winerror, REGDB_E_CLASSNOTREG)


def _flattened_methods(interface):
    # `_methods_` holds only the slots each class declares itself, so the
    # vtable order is the MRO from the root down. `test_basic.method_count`
    # counts the same way.
    return [
        (method.name, method.restype, method.argtypes, method.paramflags)
        for base in reversed(interface.__mro__)
        for method in base.__dict__.get("_methods_", ())
    ]


def _expected_iclassfactory2_layout(LICINFO):
    # The layout the `IClassFactory2` definition must have once it exists.
    # Inherited slots come from `STDMETHOD` declarations, so their
    # `paramflags` is `None`; the three licensing methods are declared
    # with `COMMETHOD`, pinning the in/out direction of each argument.
    # `bstrKey` is a `BSTR` value, not `POINTER(BSTR)`, and `riid` is
    # `POINTER(GUID)`: REFIID is a pointer at the ABI level.
    return [
        (
            "QueryInterface",
            ctypes.HRESULT,
            (POINTER(GUID), POINTER(ctypes.c_void_p)),
            None,
        ),
        ("AddRef", ctypes.c_ulong, (), None),
        ("Release", ctypes.c_ulong, (), None),
        (
            "CreateInstance",
            ctypes.HRESULT,
            (POINTER(IUnknown), POINTER(GUID), POINTER(ctypes.c_void_p)),
            None,
        ),
        ("LockServer", ctypes.HRESULT, (BOOL,), None),
        (
            "GetLicInfo",
            ctypes.HRESULT,
            (POINTER(LICINFO),),
            ((PARAMFLAG_FOUT, "pLicInfo"),),
        ),
        (
            "RequestLicKey",
            ctypes.HRESULT,
            (DWORD, POINTER(BSTR)),
            ((PARAMFLAG_FIN, "dwReserved"), (PARAMFLAG_FOUT, "pBstrKey")),
        ),
        (
            "CreateInstanceLic",
            ctypes.HRESULT,
            (
                POINTER(IUnknown),
                POINTER(IUnknown),
                POINTER(GUID),
                BSTR,
                POINTER(ctypes.c_void_p),
            ),
            (
                (PARAMFLAG_FIN, "pUnkOuter"),
                (PARAMFLAG_FIN, "pUnkReserved"),
                (PARAMFLAG_FIN, "riid"),
                (PARAMFLAG_FIN, "bstrKey"),
                (PARAMFLAG_FOUT, "ppvObject"),
            ),
        ),
    ]


class Test_IClassFactory2Characterization(ut.TestCase):
    # Characterization for #101: the reporter's hand-written definition
    # omitted `GetLicInfo`/`RequestLicKey`, so the slot meant for
    # `CreateInstanceLic` actually pointed at `GetLicInfo` and calling it
    # with five arguments instead of one overflowed the 32-bit stdcall
    # stack by 16 bytes. comtypes still provides no `IClassFactory2`
    # definition at all, which is what these tests pin. The expected
    # layout above is the specification the definition must meet.

    def test_iclassfactory2_is_not_defined_yet(self):
        with self.assertRaises(
            ImportError,
            msg=(
                "CHARACTERIZATION: `comtypes.server` has no "
                "`IClassFactory2` yet. Once the definition is added this "
                "test is expected to fail; assert the flattened layout "
                "against `_expected_iclassfactory2_layout` instead, "
                "including the `COMMETHOD` paramflags."
            ),
        ):
            from comtypes.server import IClassFactory2  # noqa: F401

    def test_licinfo_is_not_defined_yet(self):
        with self.assertRaises(
            ImportError,
            msg=(
                "CHARACTERIZATION: `comtypes.server` has no `LICINFO` "
                "yet. Once it is added this test is expected to fail; "
                "assert fields `cbLicInfo`/`fRuntimeKeyAvail`/"
                "`fLicVerified` of types `LONG`/`BOOL`/`BOOL` and "
                "`sizeof(LICINFO) == 12` instead."
            ),
        ):
            from comtypes.server import LICINFO  # noqa: F401
