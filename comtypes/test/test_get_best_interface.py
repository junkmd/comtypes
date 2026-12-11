"""Tests for ``GetBestInterface`` typekind handling.

Some servers return the type info of the default interface from
``IProvideClassInfo.GetClassInfo`` instead of the coclass type info (for
example ``Wscript.Shell``, whose ``GetClassInfo`` returns ``IWshShell3``).
Walking the implemented types of such an interface selects its base
interface, and members that only exist on the derived interface silently
disappear.

The C++ test server fixes each server variation in place with a dedicated
coclass, so these tests do not depend on a real server: ``GetClassInfo``
returns the coclass, the derived interface, the dispinterface, or an enum
type info, respectively.
"""

import unittest

from comtypes import CLSCTX_LOCAL_SERVER, typeinfo
from comtypes.client import CreateObject, GetModule, lazybind

ComtypesCppTestSrvLib_GUID = "{07D2AEE5-1DF8-4D2C-953A-554ADFD25F99}"

try:
    GetModule((ComtypesCppTestSrvLib_GUID, 1, 0, 0))
    from comtypes.gen import ComtypesCppTestSrvLib

    IMPORT_FAILED = False
except (ImportError, OSError):
    # Server type library not registered; tests depending on it will be skipped.
    IMPORT_FAILED = True


@unittest.skipIf(IMPORT_FAILED, "This depends on the out of process COM-server.")
class TestGetBestInterfaceTypekind(unittest.TestCase):
    def _class_info_typekind(self, progid):
        # Fix the situation first: the double must really hand back the
        # typekind this test claims to exercise, so that a change in the
        # server or its registration cannot silently change what is
        # being measured.
        obj = CreateObject(
            progid,
            clsctx=CLSCTX_LOCAL_SERVER,
            interface=typeinfo.IProvideClassInfo,
        )
        return obj.GetClassInfo().GetTypeAttr().typekind

    def _create_best(self, progid):
        # No interface=, so CreateObject goes through GetBestInterface.
        return CreateObject(progid, clsctx=CLSCTX_LOCAL_SERVER)

    def test_coclass_typeinfo_selects_default_interface(self):
        progid = "Comtypes.BestInterfaceCoclassTest"
        self.assertEqual(self._class_info_typekind(progid), typeinfo.TKIND_COCLASS)
        obj = self._create_best(progid)
        self.assertIsInstance(obj, ComtypesCppTestSrvLib.IDualBestInterfaceDerived)
        self.assertEqual(obj.BaseValue, 1)
        self.assertEqual(obj.DerivedOnlyValue, 2)

    def test_interface_typeinfo_is_used_as_best_interface(self):
        progid = "Comtypes.BestInterfaceInterfaceTest"
        self.assertEqual(self._class_info_typekind(progid), typeinfo.TKIND_INTERFACE)
        obj = self._create_best(progid)
        # Not the base interface: the derived-only member must be visible.
        self.assertIsInstance(obj, ComtypesCppTestSrvLib.IDualBestInterfaceDerived)
        self.assertEqual(obj.BaseValue, 1)
        self.assertEqual(obj.DerivedOnlyValue, 2)

    def test_dispinterface_typeinfo_is_used_as_best_interface(self):
        progid = "Comtypes.BestInterfaceDispTest"
        self.assertEqual(self._class_info_typekind(progid), typeinfo.TKIND_DISPATCH)
        obj = self._create_best(progid)
        self.assertIsInstance(obj, ComtypesCppTestSrvLib.IDispBestInterfaceDerived)
        self.assertEqual(obj.BaseValue, 1)
        self.assertEqual(obj.DerivedOnlyValue, 2)

    def test_other_typekind_falls_back_to_dynamic_dispatch(self):
        progid = "Comtypes.BestInterfaceEnumTest"
        self.assertEqual(self._class_info_typekind(progid), typeinfo.TKIND_ENUM)
        obj = self._create_best(progid)
        self.assertIsInstance(obj, lazybind.Dispatch)
        self.assertEqual(obj.BaseValue, 1)
        self.assertEqual(obj.DerivedOnlyValue, 2)


if __name__ == "__main__":
    unittest.main()
