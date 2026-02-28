import unittest
from ctypes import POINTER, OleDLL

import comtypes.client
from comtypes import COMObject, IUnknown, hresult
from comtypes.dataobject import ADVF_PRIMEFIRST, IAdviseSink
from comtypes.viewobject import DVASPECT_CONTENT, IViewObject

comtypes.client.GetModule("inked.dll")
import comtypes.gen.INKEDLib as inkedlib

_ole32 = OleDLL("ole32")
_OleRun = _ole32.OleRun
_OleRun.argtypes = [POINTER(IUnknown)]


class Test_IAdviseSink(unittest.TestCase):
    @classmethod
    def create_sink_and_log(cls) -> tuple[IAdviseSink, list]:
        eventlog = []

        class AdviseSink(COMObject):
            _com_interfaces_ = [IAdviseSink]

            def OnDataChange(self, pFormatetc, pStgmed):
                eventlog.append(("OnDataChange", pFormatetc, pStgmed))
                return hresult.S_OK

            def OnViewChange(self, dwAspect, lindex):
                eventlog.append(("OnViewChange", dwAspect, lindex))
                return hresult.S_OK

            def OnRename(self, pmk):
                eventlog.append(("OnRename", pmk))
                return hresult.S_OK

            def OnSave(self):
                eventlog.append(("OnSave",))
                return hresult.S_OK

            def OnClose(self):
                eventlog.append(("OnClose",))
                return hresult.S_OK

        return AdviseSink().QueryInterface(IAdviseSink), eventlog

    def test_OnViewChange(self):
        ink_edit = comtypes.client.CreateObject(
            inkedlib.InkEdit, interface=inkedlib.IInkEdit
        )
        _OleRun(ink_edit)  # Must be in running state to fire events/updates.
        # Initialize properties.
        ink_edit.Text = ""
        ink_edit.BackColor = 0xFFFFFF
        vo = ink_edit.QueryInterface(IViewObject)
        sink, fired_events = self.create_sink_and_log()
        # Setup Sink
        vo.SetAdvise(DVASPECT_CONTENT, ADVF_PRIMEFIRST, sink)
        # Verify registration
        _, _, reg_sink = vo.GetAdvise()
        self.assertEqual(hash(reg_sink), hash(sink))
        # Trigger a view change by modifying visual property:
        # Changing BackColor also invalidates view.
        ink_edit.BackColor = 0x0000FF
        # Process events loop to catch the notification.
        comtypes.client.PumpEvents(0.05)
        # Cleanup
        vo.SetAdvise(0, 0, None)
        _, _, unreg_sink = vo.GetAdvise()
        # AdviseSink should be NULL after release.
        self.assertFalse(unreg_sink)
        # Verify notification:
        self.assertEqual(fired_events, [("OnViewChange", DVASPECT_CONTENT, -1)])
