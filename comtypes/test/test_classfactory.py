import ctypes
import unittest as ut
from _ctypes import COMError

import comtypes.client
from comtypes import (
    CLSCTX_LOCAL_SERVER,
    GUID,
    CoGetClassObject,
    IUnknown,
    hresult,
    shelllink,
)
from comtypes.server import LICINFO, IClassFactory, IClassFactory2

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


CLSID_LicensedTest = GUID("{8645D78F-F7BB-47CF-BC39-FEDFF5F059F4}")
CLASS_E_NOTLICENSED = -2147221230  # 0x80040112


class Test_IClassFactory2(ut.TestCase):
    # The licensed component in `source/CppTestSrv` is served
    # out-of-process, so these calls go through the ole32 proxy for
    # `IClassFactory2`. That is the point: #101's hand-written
    # definition omitted `GetLicInfo`/`RequestLicKey`, shifting
    # `CreateInstanceLic` into the `GetLicInfo` slot. Exercising the
    # real vtable and the `LICINFO`/`BSTR` marshaling against a
    # native server pins the definition without asserting its layout.

    def _licensed_factory(self):
        return CoGetClassObject(
            CLSID_LicensedTest,
            clsctx=CLSCTX_LOCAL_SERVER,
            interface=IClassFactory2,
        )

    def test_get_lic_info(self):
        info = self._licensed_factory().GetLicInfo()
        self.assertEqual(info.cbLicInfo, ctypes.sizeof(LICINFO))
        self.assertTrue(info.fRuntimeKeyAvail)
        self.assertTrue(info.fLicVerified)

    def test_request_lic_key(self):
        key = self._licensed_factory().RequestLicKey(0)
        self.assertEqual(key, "comtypes-license-key")

    def test_create_instance_without_key_is_not_licensed(self):
        factory = self._licensed_factory()
        with self.assertRaises(COMError) as cm:
            factory.CreateInstance(interface=IUnknown)
        self.assertEqual(cm.exception.hresult, CLASS_E_NOTLICENSED)

    def test_query_interface_on_unlicensed_factory(self):
        class_factory = CoGetClassObject(CLSID_ShellLink)
        with self.assertRaises(COMError) as cm:
            class_factory.QueryInterface(IClassFactory2)
        self.assertEqual(cm.exception.hresult, hresult.E_NOINTERFACE)


class Test_CreateInstanceLicWrapper(ut.TestCase):
    def test_requested_key_creates_instance(self):
        # The reporter's wrapper in #101 accepted a key and then passed
        # an empty BSTR instead. Round-tripping the requested key
        # through the licensed native factory pins that the wrapper
        # passes the key it was given.
        factory = CoGetClassObject(
            CLSID_LicensedTest,
            clsctx=CLSCTX_LOCAL_SERVER,
            interface=IClassFactory2,
        )
        key = factory.RequestLicKey(0)
        created = factory.CreateInstanceLic(key, interface=IUnknown)
        self.assertIsInstance(created, IUnknown)

    def test_wrong_key_is_not_licensed(self):
        factory = CoGetClassObject(
            CLSID_LicensedTest,
            clsctx=CLSCTX_LOCAL_SERVER,
            interface=IClassFactory2,
        )
        with self.assertRaises(COMError) as cm:
            factory.CreateInstanceLic("wrong-key", interface=IUnknown)
        self.assertEqual(cm.exception.hresult, CLASS_E_NOTLICENSED)
