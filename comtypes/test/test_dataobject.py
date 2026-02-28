import contextlib
import tempfile
import unittest
from _ctypes import COMError
from ctypes import POINTER, OleDLL
from pathlib import Path

import comtypes.client
from comtypes import GUID, COMObject, IUnknown, hresult
from comtypes.dataobject import (
    ADVF_NODATA,
    ADVF_PRIMEFIRST,
    CF_METAFILEPICT,
    CF_UNICODETEXT,
    DATADIR_GET,
    TYMED_HGLOBAL,
    TYMED_MFPICT,
    CreateDataAdviseHolder,
    IAdviseSink,
    IDataObject,
    OleRegEnumFormatEtc,
    tagFORMATETC,
)
from comtypes.monikers import CreateFileMoniker
from comtypes.oleobject import (
    OLECLOSE_NOSAVE,
    OLECLOSE_SAVEIFDIRTY,
    OLEWHICHMK_OBJFULL,
    IOleObject,
)
from comtypes.viewobject import DVASPECT_CONTENT, IViewObject

comtypes.client.GetModule("inked.dll")
with contextlib.redirect_stdout(None):  # supress warnings
    comtypes.client.GetModule("mshtml.tlb")
import comtypes.gen.INKEDLib as inkedlib
import comtypes.gen.MSHTML as mshtml

_ole32 = OleDLL("ole32")

_OleRun = _ole32.OleRun
_OleRun.argtypes = [POINTER(IUnknown)]


class Test_IEnumFORMATETC(unittest.TestCase):
    def assert_formatetc(self, fmt, cf, advf, index, tymed) -> None:
        self.assertEqual(fmt.cfFormat, cf)
        self.assertEqual(fmt.dwAspect, advf)
        self.assertEqual(fmt.lindex, index)
        self.assertEqual(fmt.tymed, tymed)

    def test_iterator(self):
        clsid = GUID.from_progid("StaticMetafile")
        enum = OleRegEnumFormatEtc(clsid, DATADIR_GET)
        (fmt_iter,) = enum
        self.assert_formatetc(fmt_iter, CF_METAFILEPICT, ADVF_NODATA, -1, TYMED_MFPICT)
        clone = enum.Clone()
        self.assert_formatetc(clone[0], CF_METAFILEPICT, ADVF_NODATA, -1, TYMED_MFPICT)


def create_sink_and_log() -> tuple[IAdviseSink, list]:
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


class Test_IEnumSTATDATA(unittest.TestCase):
    def assert_stat(self, stat, fmt, advf, sink, conn) -> None:
        self.assertEqual(stat.formatetc.cfFormat, fmt.cfFormat)
        self.assertEqual(stat.formatetc.dwAspect, fmt.dwAspect)
        self.assertEqual(stat.formatetc.lindex, fmt.lindex)
        self.assertEqual(stat.formatetc.tymed, fmt.tymed)
        self.assertEqual(stat.advf, advf)
        self.assertEqual(stat.pAdvSink, sink)
        self.assertEqual(stat.dwConnection, conn)

    def test_iterator(self):
        data_obj = comtypes.client.CreateObject(inkedlib.InkEdit, interface=IDataObject)
        sink, _ = create_sink_and_log()
        fmt = tagFORMATETC(
            cfFormat=CF_UNICODETEXT,
            dwAspect=DVASPECT_CONTENT,
            lindex=-1,
            tymed=TYMED_HGLOBAL,
        )
        with self.assertRaises(COMError) as cm:
            data_obj.EnumDAdvise()
        self.assertEqual(cm.exception.hresult, hresult.E_FAIL)
        # Establish a connection to ensure the enumerator is not empty.
        conn = data_obj.DAdvise(fmt, 0, sink)
        enum = data_obj.EnumDAdvise()
        (stat_iter,) = [s for s in enum]
        self.assert_stat(stat_iter, fmt, 0, sink, conn)
        clone = enum.Clone()
        self.assert_stat(clone[0], fmt, 0, sink, conn)
        data_obj.DUnadvise(conn)


class Test_IAdviseSink(unittest.TestCase):
    def test_OnDataChange(self):
        # `InkEdit` is a reliable object for data change notifications.
        ink_edit = comtypes.client.CreateObject(
            inkedlib.InkEdit, interface=inkedlib.IInkEdit
        )
        _OleRun(ink_edit)
        data_obj = ink_edit.QueryInterface(IDataObject)
        sink, fired_events = create_sink_and_log()
        # Define the format for data notifications.
        # `CF_UNICODETEXT` is used as InkEdit handles text data.
        fmt = tagFORMATETC(
            cfFormat=CF_UNICODETEXT,
            dwAspect=DVASPECT_CONTENT,
            lindex=-1,
            tymed=TYMED_HGLOBAL,
        )
        # Establish the advise connection via `IDataObject`.
        conn = data_obj.DAdvise(fmt, ADVF_PRIMEFIRST, sink)
        # Trigger data change by modifying text.
        ink_edit.Text = "Changed"
        # Process the notification.
        comtypes.client.PumpEvents(0.05)
        data_obj.DUnadvise(conn)
        self.assertGreater(len(fired_events), 0)
        self.assertTrue(all(m == "OnDataChange" for (m, _, _) in fired_events))

    def test_OnViewChange(self):
        ink_edit = comtypes.client.CreateObject(
            inkedlib.InkEdit, interface=inkedlib.IInkEdit
        )
        _OleRun(ink_edit)  # Must be in running state to fire events/updates.
        # Initialize properties.
        ink_edit.Text = ""
        ink_edit.BackColor = 0xFFFFFF
        vo = ink_edit.QueryInterface(IViewObject)
        sink, fired_events = create_sink_and_log()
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

    def test_OnRename(self):
        # `MSHTML.HTMLDocument` supports `SetMoniker` and sends `OnRename` to
        # registered sinks.
        ole_obj = comtypes.client.CreateObject(
            mshtml.HTMLDocument, interface=IOleObject
        )
        sink, fired_events = create_sink_and_log()
        conn = ole_obj.Advise(sink)
        with tempfile.TemporaryDirectory() as t:
            tmpdir = Path(t)
            # Create a dummy moniker to represent a new identity for the object.
            mon = CreateFileMoniker(str(tmpdir / "dummy.html"))
            # `SetMoniker` notifies the object of its new moniker.
            # `OLEWHICHMK_OBJFULL` specifies we are providing the full moniker.
            ole_obj.SetMoniker(OLEWHICHMK_OBJFULL, mon)
            # Process the notification.
            comtypes.client.PumpEvents(0.05)
            ole_obj.Unadvise(conn)
        self.assertGreater(len(fired_events), 0)
        self.assertTrue(all(m == "OnRename" for m, _ in fired_events))

    def test_OnSave(self):
        # `InkEdit` fires `OnSave` when `Close` with `OLECLOSE_SAVEIFDIRTY`
        # if its internal dirty flag is set (content has been modified).
        ink_edit = comtypes.client.CreateObject(
            inkedlib.InkEdit, interface=inkedlib.IInkEdit
        )
        ole_obj = ink_edit.QueryInterface(IOleObject)
        sink, fired_events = create_sink_and_log()
        conn = ole_obj.Advise(sink)
        # Modifying properties sets the dirty flag in most OLE objects.
        ink_edit.Text = "Dirty Content"
        # Trigger save notification by closing with the `SAVEIFDIRTY` option.
        ole_obj.Close(OLECLOSE_SAVEIFDIRTY)
        # Catch the notification.
        comtypes.client.PumpEvents(0.05)
        ole_obj.Unadvise(conn)
        self.assertEqual(fired_events, [("OnSave",)])

    def test_OnClose(self):
        # `Paint.Picture` is a standard Windows OLE object that typically
        # fires `OnClose` when transitioned from running to loaded state.
        # OLE notifications are usually managed via `IOleObject`.
        ole_obj = comtypes.client.CreateObject("Paint.Picture", interface=IOleObject)
        sink, fired_events = create_sink_and_log()
        conn = ole_obj.Advise(sink)
        # Calling `Close` triggers the shutdown sequence of the OLE object.
        # `OLECLOSE_NOSAVE` ensures we don't get blocked by UI prompts.
        ole_obj.Close(OLECLOSE_NOSAVE)
        # Process the notification.
        comtypes.client.PumpEvents(0.05)
        # `Close` transitions the OLE object to the loaded state and may shut
        # down the server. This invalidates the advisory connection, so
        # `Unadvise` fails as it is already terminated.
        with self.assertRaises(COMError) as cm:
            ole_obj.Unadvise(conn)
        # Closing an out-of-process server like `Paint` can result in error,
        # depending on whether the interface stub or the RPC channel is cleared
        # first.
        self.assertIn(
            cm.exception.hresult,
            (
                hresult.RPC_S_SERVER_UNAVAILABLE,
                hresult.RPC_S_CALL_FAILED,
                hresult.RPC_S_UNKNOWN_IF,
                hresult.RPC_E_DISCONNECTED,
            ),
        )
        self.assertEqual(fired_events, [("OnClose",)])


class Test_IDataAdviseHolder(unittest.TestCase):
    def test_EnumAdvise(self):
        holder = CreateDataAdviseHolder()
        ink_edit = comtypes.client.CreateObject(inkedlib.InkEdit)
        data_obj = ink_edit.QueryInterface(IDataObject)
        sink, _ = create_sink_and_log()
        fmt = tagFORMATETC(
            cfFormat=CF_UNICODETEXT,
            dwAspect=DVASPECT_CONTENT,
            lindex=-1,
            tymed=TYMED_HGLOBAL,
        )
        # Establish a connection to ensure the enumerator is not empty.
        conn = holder.Advise(data_obj, fmt, 0, sink)
        enum = holder.EnumAdvise()
        stats = list(enum)
        self.assertEqual(len(stats), 1)
        self.assertEqual(stats[0].dwConnection, conn)
        self.assertEqual(stats[0].pAdvSink, sink)
        holder.Unadvise(conn)
