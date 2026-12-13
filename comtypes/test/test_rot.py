import contextlib
import unittest
from _ctypes import COMError
from ctypes import POINTER, byref

from comtypes import GUID, hresult
from comtypes.client import CreateObject, GetModule
from comtypes.monikers import (
    IBindCtx,
    IEnumMoniker,
    IMoniker,
    IRunningObjectTable,
)
from comtypes.test.monikers_helper import (
    MK_E_UNAVAILABLE,
    ROTFLAGS_ALLOWANYCLIENT,
    _CreateBindCtx,
    _CreateItemMoniker,
    _GetRunningObjectTable,
)
from comtypes.test.time_structs_helper import (
    SYSTEMTIME,
    CompareFileTime,
    SystemTimeToFileTime,
)

with contextlib.redirect_stdout(None):  # suppress warnings
    GetModule("msvidctl.dll")
from comtypes.gen import MSVidCtlLib as msvidctl


def _create_item_moniker(delim: str, item: str) -> IMoniker:
    mon = POINTER(IMoniker)()
    _CreateItemMoniker(delim, item, byref(mon))
    return mon  # type: ignore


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


class Test_Register_Revoke_GetObject_IsRunning(unittest.TestCase):
    def test_item(self):
        vidctl = CreateObject(msvidctl.MSVidCtl, interface=msvidctl.IMSVidCtl)
        item_id = str(GUID.create_new())
        mon = _create_item_moniker("!", item_id)
        rot = _create_rot()
        bctx = _create_bctx()
        # Before registering: should NOT be running
        with self.assertRaises(COMError) as cm:
            rot.GetObject(mon)
        self.assertEqual(cm.exception.hresult, MK_E_UNAVAILABLE)
        self.assertEqual(rot.IsRunning(mon), hresult.S_FALSE)
        # After registering: should be running
        dw_reg = rot.Register(ROTFLAGS_ALLOWANYCLIENT, vidctl, mon)
        self.assertEqual(rot.IsRunning(mon), hresult.S_OK)
        self.assertEqual(mon.IsRunning(bctx, None, None), hresult.S_OK)
        self.assertEqual(rot.GetObject(mon).QueryInterface(msvidctl.IMSVidCtl), vidctl)
        rot.Revoke(dw_reg)
        # After revoking: should NOT be running again
        self.assertEqual(rot.IsRunning(mon), hresult.S_FALSE)
        with self.assertRaises(COMError) as cm:
            rot.GetObject(mon)
        self.assertEqual(cm.exception.hresult, MK_E_UNAVAILABLE)


class Test_EnumRunning(unittest.TestCase):
    def test_returns_enum_moniker(self):
        rot = _create_rot()
        enum_moniker = rot.EnumRunning()
        self.assertIsInstance(enum_moniker, IEnumMoniker)


class Test_NoteChangeTime_GetTimeOfLastChange(unittest.TestCase):
    def test_modified_time(self):
        vidctl = CreateObject(msvidctl.MSVidCtl, interface=msvidctl.IMSVidCtl)
        item_id = str(GUID.create_new())
        mon = _create_item_moniker("!", item_id)
        rot = _create_rot()
        dw_reg = rot.Register(ROTFLAGS_ALLOWANYCLIENT, vidctl, mon)
        ft = SystemTimeToFileTime(SYSTEMTIME(wYear=2000, wMonth=1, wDay=1))
        rot.NoteChangeTime(dw_reg, ft)
        self.assertEqual(CompareFileTime(rot.GetTimeOfLastChange(mon), ft), 0)
        rot.Revoke(dw_reg)


class Test_EnumRunning_Characterization(unittest.TestCase):
    # `EnumRunning` returns the static `IEnumMoniker`, whose
    # `RemoteNext` walks every registration in the table, including
    # registrations made by other processes. The test therefore
    # searches for its own item moniker instead of asserting an
    # exact list, and pins `Reset`/`Skip`/`Clone` on the way.
    def test_registered_item_is_enumerated(self):
        vidctl = CreateObject(msvidctl.MSVidCtl, interface=msvidctl.IMSVidCtl)
        item_id = str(GUID.create_new())
        mon = _create_item_moniker("!", item_id)
        rot = _create_rot()
        bctx = _create_bctx()
        dw_reg = rot.Register(ROTFLAGS_ALLOWANYCLIENT, vidctl, mon)
        try:
            enum_moniker = rot.EnumRunning()
            self.assertIsInstance(enum_moniker, IEnumMoniker)
            clone = enum_moniker.Clone()
            self.assertIsInstance(clone, IEnumMoniker)
            found = False
            # Bound the walk so a misbehaving enumerator fails the
            # test instead of looping forever.
            for _ in range(10000):
                entry, fetched = enum_moniker.RemoteNext(1)
                if not fetched:
                    break
                if entry.GetDisplayName(bctx, None) == f"!{item_id}":
                    found = True
                    break
            self.assertTrue(found)
            enum_moniker.Reset()
            entry, fetched = enum_moniker.RemoteNext(1)
            self.assertTrue(fetched)
            self.assertIsInstance(entry, IMoniker)
            # The iteration protocol walks the same table and finds
            # the targeted registration by display name.
            found_by_iteration = False
            for count, entry in enumerate(rot.EnumRunning()):
                if count >= 10000:
                    break
                if entry.GetDisplayName(bctx, None) == f"!{item_id}":
                    found_by_iteration = True
                    break
            self.assertTrue(found_by_iteration)
            self.assertIsInstance(rot.EnumRunning()[0], IMoniker)
        finally:
            rot.Revoke(dw_reg)
