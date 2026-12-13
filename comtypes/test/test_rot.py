import contextlib
import unittest
from _ctypes import COMError

from comtypes import GUID, hresult
from comtypes.client import CreateObject, GetModule
from comtypes.monikers import IEnumMoniker, IMoniker
from comtypes.test.monikers_helper import (
    MK_E_UNAVAILABLE,
    ROTFLAGS_ALLOWANYCLIENT,
    CreateBindCtx,
    CreateItemMoniker,
    GetRunningObjectTable,
)
from comtypes.test.time_structs_helper import (
    SYSTEMTIME,
    CompareFileTime,
    SystemTimeToFileTime,
)

with contextlib.redirect_stdout(None):  # suppress warnings
    GetModule("msvidctl.dll")
from comtypes.gen import MSVidCtlLib as msvidctl


class Test_Register_Revoke_GetObject_IsRunning(unittest.TestCase):
    def test_item(self):
        vidctl = CreateObject(msvidctl.MSVidCtl, interface=msvidctl.IMSVidCtl)
        item_id = str(GUID.create_new())
        mon = CreateItemMoniker("!", item_id)
        rot = GetRunningObjectTable()
        bctx = CreateBindCtx()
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
        vidctl = CreateObject(msvidctl.MSVidCtl, interface=msvidctl.IMSVidCtl)
        item_id = str(GUID.create_new())
        mon = CreateItemMoniker("!", item_id)
        rot = GetRunningObjectTable()
        self.assertIsInstance(rot.EnumRunning(), IEnumMoniker)
        dw_reg = rot.Register(ROTFLAGS_ALLOWANYCLIENT, vidctl, mon)
        # Since a moniker was registered in the ROT in the previous step, there
        # is at least one moniker present in the ROT.
        self.assertIsInstance(rot.EnumRunning()[0], IMoniker)
        for m in rot.EnumRunning():
            self.assertIsInstance(m, IMoniker)
        rot.Revoke(dw_reg)


class Test_NoteChangeTime_GetTimeOfLastChange(unittest.TestCase):
    def test_modified_time(self):
        vidctl = CreateObject(msvidctl.MSVidCtl, interface=msvidctl.IMSVidCtl)
        item_id = str(GUID.create_new())
        mon = CreateItemMoniker("!", item_id)
        rot = GetRunningObjectTable()
        dw_reg = rot.Register(ROTFLAGS_ALLOWANYCLIENT, vidctl, mon)
        ft = SystemTimeToFileTime(SYSTEMTIME(wYear=2000, wMonth=1, wDay=1))
        rot.NoteChangeTime(dw_reg, ft)
        self.assertEqual(CompareFileTime(rot.GetTimeOfLastChange(mon), ft), 0)
        rot.Revoke(dw_reg)
