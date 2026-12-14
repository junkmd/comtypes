import ctypes
import unittest as ut
from _ctypes import COMError
from ctypes import c_void_p

import comtypes.client
from comtypes import (
    CLSCTX_INPROC_SERVER,
    CLSCTX_LOCAL_SERVER,
    GUID,
    CoGetClassObject,
    IPersist,
    IUnknown,
    hresult,
)
from comtypes.server import IClassFactory

# The double lives in the in-process test server
# (source/CppTestSrvInproc); see its README for registration.
CLSID_InprocPersistTest = GUID("{D252AAD0-4901-4E30-8D68-4C0B7E77DDD9}")
PROGID_InprocPersistTest = "Comtypes.InprocPersistTest"
REGDB_E_CLASSNOTREG = -2147221164  # 0x80040154


class Test_InprocServer(ut.TestCase):
    # Smoke test of the whole in-process path against a real
    # external DLL: registration, DllGetClassObject, the class
    # factory, QueryInterface identity, and release.
    def setUp(self):
        try:
            self.persist = comtypes.client.CreateObject(
                PROGID_InprocPersistTest,
                clsctx=CLSCTX_INPROC_SERVER,
                interface=IPersist,
            )
        except OSError as e:
            # Skip only when the coclass is not registered.  Any
            # other failure (for example the registered DLL failing
            # to load) is a real failure, not a missing server.
            if e.winerror != REGDB_E_CLASSNOTREG:
                raise
            self.skipTest("This depends on the in-process COM test server.")

    def test_create_by_progid_and_get_class_id(self):
        self.assertEqual(self.persist.GetClassID(), CLSID_InprocPersistTest)

    def test_create_by_clsid(self):
        persist = comtypes.client.CreateObject(
            CLSID_InprocPersistTest,
            clsctx=CLSCTX_INPROC_SERVER,
            interface=IPersist,
        )
        self.assertEqual(persist.GetClassID(), CLSID_InprocPersistTest)

    def test_create_local_server_fails(self):
        # The coclass is registered only as an in-process server,
        # so local-server activation must not find it.  This pins
        # that the smoke test really goes through the in-process
        # path (InprocServer32 registration and DllGetClassObject)
        # rather than an out-of-process server.
        with self.assertRaises(OSError) as cm:
            comtypes.client.CreateObject(
                CLSID_InprocPersistTest,
                clsctx=CLSCTX_LOCAL_SERVER,
                interface=IPersist,
            )
        self.assertEqual(cm.exception.winerror, REGDB_E_CLASSNOTREG)

    def test_class_factory(self):
        factory = CoGetClassObject(CLSID_InprocPersistTest, clsctx=CLSCTX_INPROC_SERVER)
        self.assertIsInstance(factory, IClassFactory)
        persist = factory.CreateInstance(interface=IPersist)
        self.assertEqual(persist.GetClassID(), CLSID_InprocPersistTest)

    def test_query_interface_identity(self):
        unknown = self.persist.QueryInterface(IUnknown)
        persist = unknown.QueryInterface(IPersist)
        self.assertEqual(
            ctypes.cast(persist.QueryInterface(IUnknown), c_void_p).value,
            ctypes.cast(unknown, c_void_p).value,
        )

    def test_query_interface_unsupported(self):
        with self.assertRaises(COMError) as cm:
            self.persist.QueryInterface(IClassFactory)
        self.assertEqual(cm.exception.hresult, hresult.E_NOINTERFACE)


if __name__ == "__main__":
    ut.main()
