"""Two running instances of one coclass, told apart through the ROT.

This is the characterization test for the situation in issue #520:
two instances of the same application (AutoCAD in the report) are
running at once, and the client wants a specific one of them.

The native test double `CoRotRegistrationTest` registers itself the
way a running application instance does: in the Running Object Table
under an item moniker ("!" + Name) and as the active object for its
CLSID.  Registration is done by the server side, not by this test.

What is pinned down here, using the generated `MSVidCtlLib`
interfaces for ROT enumeration:

* `GetActiveObject` is keyed by CLSID only, so it cannot select
  between the two instances; repeated calls return the same one.
* Enumerating the ROT and matching the moniker display name
  retrieves the targeted instance.

After unregistration neither instance is reachable either way, so
no ROT entry is left behind.
"""

import contextlib
import unittest
from _ctypes import COMError
from ctypes import POINTER, byref

from comtypes import CLSCTX_LOCAL_SERVER, GUID
from comtypes.client import CreateObject, GetActiveObject, GetModule
from comtypes.test.monikers_helper import _CreateBindCtx, _GetRunningObjectTable

with contextlib.redirect_stdout(None):  # suppress warnings
    GetModule("msvidctl.dll")
from comtypes.gen.MSVidCtlLib import IBindCtx, IRunningObjectTable

ComtypesCppTestSrvLib_GUID = "{07D2AEE5-1DF8-4D2C-953A-554ADFD25F99}"

try:
    GetModule((ComtypesCppTestSrvLib_GUID, 1, 0, 0))
    import comtypes.gen.ComtypesCppTestSrvLib as ComtypesCppTestSrvLib

    IMPORT_FAILED = False
except (ImportError, OSError):
    # Server type library not registered; tests depending on it will be skipped.
    IMPORT_FAILED = True


def _create_bctx() -> IBindCtx:
    bctx = POINTER(IBindCtx)()
    # The first parameter is reserved and must be 0.
    _CreateBindCtx(0, byref(bctx))
    return bctx  # type: ignore


def _create_rot() -> IRunningObjectTable:
    rot = POINTER(IRunningObjectTable)()
    # The first parameter is reserved and must be 0.
    _GetRunningObjectTable(0, byref(rot))
    return rot  # type: ignore


def _rot_entries_by_display_name() -> dict:
    """Map display name to moniker for every ROT entry that has one."""
    rot = _create_rot()
    bctx = _create_bctx()
    entries = {}
    enum_moniker = rot.EnumRunning()
    while True:
        moniker, fetched = enum_moniker.RemoteNext(1)
        if fetched == 0:
            break
        try:
            display_name = moniker.GetDisplayName(bctx, None)
        except COMError:
            continue
        entries[display_name] = moniker
    return entries


@unittest.skipIf(IMPORT_FAILED, "This depends on the out of process COM-server.")
class Test_TwoInstances(unittest.TestCase):
    def setUp(self):
        # A leftover registration from an earlier run would make the
        # active-object assertions meaningless.
        with self.assertRaises(OSError):
            GetActiveObject(
                ComtypesCppTestSrvLib.CoRotRegistrationTest,
                interface=ComtypesCppTestSrvLib.IRotRegistrationTest,
            )
        suffix = str(GUID.create_new()).strip("{}")
        self.names = [f"comtypes-rot-test-{suffix}-a", f"comtypes-rot-test-{suffix}-b"]
        self.instances = []
        for name in self.names:
            instance = CreateObject(
                "Comtypes.RotRegistrationTest",
                clsctx=CLSCTX_LOCAL_SERVER,
                interface=ComtypesCppTestSrvLib.IRotRegistrationTest,
            )
            instance.Name = name
            self.instances.append(instance)

    def tearDown(self):
        for instance in self.instances:
            instance.UnregisterFromRunningObjectTable()

    def test_active_object_cannot_distinguish_instances(self):
        for instance in self.instances:
            instance.RegisterInRunningObjectTable()
            # Registering again is a no-op.
            instance.RegisterInRunningObjectTable()

        active_names = {
            GetActiveObject(
                ComtypesCppTestSrvLib.CoRotRegistrationTest,
                interface=ComtypesCppTestSrvLib.IRotRegistrationTest,
            ).Name
            for _ in range(3)
        }
        # The active object is one of the two instances, but which
        # one cannot be selected: every call returns the same one.
        self.assertEqual(len(active_names), 1)
        self.assertTrue(active_names.issubset(self.names))

    def test_rot_enumeration_retrieves_targeted_instance(self):
        for instance in self.instances:
            instance.RegisterInRunningObjectTable()

        rot = _create_rot()
        entries = _rot_entries_by_display_name()
        for name in self.names:
            display_name = f"!{name}"
            self.assertIn(display_name, entries)
            retrieved = rot.GetObject(entries[display_name]).QueryInterface(
                ComtypesCppTestSrvLib.IRotRegistrationTest
            )
            self.assertEqual(retrieved.Name, name)

    def test_unregister_removes_both_registrations(self):
        for instance in self.instances:
            instance.RegisterInRunningObjectTable()
        for instance in self.instances:
            instance.UnregisterFromRunningObjectTable()
            # Unregistering again is a no-op.
            instance.UnregisterFromRunningObjectTable()

        with self.assertRaises(OSError):
            GetActiveObject(
                ComtypesCppTestSrvLib.CoRotRegistrationTest,
                interface=ComtypesCppTestSrvLib.IRotRegistrationTest,
            )
        entries = _rot_entries_by_display_name()
        for name in self.names:
            self.assertNotIn(f"!{name}", entries)

    def test_name_cannot_change_while_registered(self):
        instance = self.instances[0]
        instance.RegisterInRunningObjectTable()
        with self.assertRaises(COMError):
            instance.Name = "comtypes-rot-test-renamed"
        self.assertEqual(instance.Name, self.names[0])


if __name__ == "__main__":
    unittest.main()
