import ctypes
import unittest
from _ctypes import COMError
from ctypes import POINTER, OleDLL, WinDLL, cast, memmove, sizeof
from ctypes.wintypes import BOOL, HGLOBAL, LPVOID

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
    TYMED_NULL,
    IAdviseSink,
    IDataObject,
    tagDVTARGETDEVICE,
    tagFORMATETC,
)
from comtypes.malloc import CoGetMalloc, _CoTaskMemAlloc
from comtypes.test.dataobject_helper import CreateDataAdviseHolder, OleRegEnumFormatEtc
from comtypes.viewobject import DVASPECT_CONTENT, IViewObject

comtypes.client.GetModule("inked.dll")
import comtypes.gen.INKEDLib as inkedlib

# The native test double implements IDataObject; built-in objects
# such as InkEdit return E_NOTIMPL from EnumFormatEtc and
# DV_E_FORMATETC from GetData for CF_UNICODETEXT/TYMED_HGLOBAL.
ComtypesCppTestSrvLib_GUID = "{07D2AEE5-1DF8-4D2C-953A-554ADFD25F99}"
try:
    comtypes.client.GetModule((ComtypesCppTestSrvLib_GUID, 1, 0, 0))
    import comtypes.gen.ComtypesCppTestSrvLib as ComtypesCppTestSrvLib

    IMPORT_FAILED = False
except (ImportError, OSError):
    IMPORT_FAILED = True

_ole32 = OleDLL("ole32")
_OleRun = _ole32.OleRun
_OleRun.argtypes = [POINTER(IUnknown)]

_kernel32 = WinDLL("kernel32")
_GlobalLock = _kernel32.GlobalLock
_GlobalLock.argtypes = (HGLOBAL,)
_GlobalLock.restype = LPVOID
_GlobalUnlock = _kernel32.GlobalUnlock
_GlobalUnlock.argtypes = (HGLOBAL,)
_GlobalUnlock.restype = BOOL


def _unicode_text_formatetc() -> tagFORMATETC:
    return tagFORMATETC(
        cfFormat=CF_UNICODETEXT,
        dwAspect=DVASPECT_CONTENT,
        lindex=-1,
        tymed=TYMED_HGLOBAL,
    )


def _create_sink_and_log() -> tuple[IAdviseSink, list]:
    eventlog: list = []

    class AdviseSink(COMObject):
        _com_interfaces_ = [IAdviseSink]

        def OnDataChange(self, pFormatetc, pStgmed):
            eventlog.append(("OnDataChange",))
            return hresult.S_OK

        def OnViewChange(self, dwAspect, lindex):
            eventlog.append(("OnViewChange", dwAspect, lindex))
            return hresult.S_OK

        def OnRename(self, pmk):
            eventlog.append(("OnRename",))
            return hresult.S_OK

        def OnSave(self):
            eventlog.append(("OnSave",))
            return hresult.S_OK

        def OnClose(self):
            eventlog.append(("OnClose",))
            return hresult.S_OK

    return AdviseSink().QueryInterface(IAdviseSink), eventlog


class Test_tagFORMATETC(unittest.TestCase):
    def test_ptd_copy_and_free(self):
        # A callee-allocated `ptd` is copied and the original freed
        # by out-parameter conversion; the copy stays readable.
        td_size = sizeof(tagDVTARGETDEVICE) + 8
        ptd_addr = _CoTaskMemAlloc(td_size)
        self.assertTrue(ptd_addr)
        ctypes.memset(ptd_addr, 0, td_size)
        ptd = cast(ptd_addr, POINTER(tagDVTARGETDEVICE))
        ptd.contents.tdSize = td_size
        ptd.contents.tdDriverNameOffset = 12
        memmove(ptd_addr + 12, b"driver\0", 7)
        fmt = _unicode_text_formatetc()
        fmt.ptd = ptd
        converted = fmt.__ctypes_from_outparam__()
        malloc = CoGetMalloc()
        self.assertEqual(malloc.DidAlloc(ptd_addr), 0)
        self.assertFalse(fmt.ptd)
        self.assertEqual(converted.ptd.contents.tdSize, td_size)
        self.assertEqual(converted.ptd.contents.tdDriverNameOffset, 12)
        name_addr = cast(converted.ptd, LPVOID).value + 12
        self.assertEqual(ctypes.string_at(name_addr), b"driver")

    def test_ptd_null(self):
        converted = _unicode_text_formatetc().__ctypes_from_outparam__()
        self.assertFalse(converted.ptd)
        self.assertEqual(converted.cfFormat, CF_UNICODETEXT)


class Test_IEnumFORMATETC(unittest.TestCase):
    def test_registered_formats(self):
        clsid = GUID.from_progid("StaticMetafile")
        enum = OleRegEnumFormatEtc(clsid, DATADIR_GET)
        (fmt,) = list(enum)
        self.assertEqual(fmt.cfFormat, CF_METAFILEPICT)
        self.assertEqual(fmt.dwAspect, DVASPECT_CONTENT)
        self.assertEqual(fmt.lindex, -1)
        self.assertEqual(fmt.tymed, TYMED_MFPICT)
        clone = enum.Clone()
        self.assertEqual(clone[0].cfFormat, CF_METAFILEPICT)
        with self.assertRaises(IndexError):
            clone[1]


@unittest.skipIf(IMPORT_FAILED, "ComtypesCppTestSrvLib not registered")
class Test_IDataObject(unittest.TestCase):
    def _create_data_object(self):
        obj = comtypes.client.CreateObject(
            ComtypesCppTestSrvLib.CoDataObjectTest,
            interface=ComtypesCppTestSrvLib.IDataObjectTest,
        )
        return obj, obj.QueryInterface(IDataObject)

    def test_EnumFormatEtc_QueryGetData(self):
        _, data_obj = self._create_data_object()
        formats = list(data_obj.EnumFormatEtc(DATADIR_GET))
        self.assertIn(CF_UNICODETEXT, [fmt.cfFormat for fmt in formats])
        fmt = _unicode_text_formatetc()
        self.assertEqual(data_obj.QueryGetData(fmt), hresult.S_OK)
        canonical = data_obj.GetCanonicalFormatEtc(fmt)
        self.assertEqual(canonical.cfFormat, CF_UNICODETEXT)
        self.assertFalse(canonical.ptd)

    def test_GetData_and_release(self):
        obj, data_obj = self._create_data_object()
        obj.Text = "hello"
        medium = data_obj.GetData(_unicode_text_formatetc())
        self.assertEqual(medium.tymed, TYMED_HGLOBAL)
        locked = _GlobalLock(medium.hGlobal)
        self.assertTrue(locked)
        try:
            text = ctypes.wstring_at(locked)
        finally:
            _GlobalUnlock(medium.hGlobal)
        self.assertEqual(text, "hello")
        # The caller owns the medium and must release it; a second
        # `release()` is a no-op after the structure is zeroed.
        medium.release()
        self.assertEqual(medium.tymed, TYMED_NULL)
        self.assertFalse(medium.hGlobal)
        medium.release()

    def test_DAdvise_EnumDAdvise(self):
        _, data_obj = self._create_data_object()
        sink, _ = _create_sink_and_log()
        fmt = _unicode_text_formatetc()
        with self.assertRaises(COMError) as cm:
            data_obj.EnumDAdvise()
        self.assertEqual(cm.exception.hresult, hresult.E_FAIL)
        conn = data_obj.DAdvise(fmt, 0, sink)
        try:
            (stat,) = list(data_obj.EnumDAdvise())
            self.assertEqual(stat.formatetc.cfFormat, CF_UNICODETEXT)
            self.assertEqual(stat.formatetc.tymed, TYMED_HGLOBAL)
            self.assertEqual(stat.advf, 0)
            self.assertEqual(stat.dwConnection, conn)
            # Repeated access returns the same owning pointer, so
            # the reference is released exactly once.
            self.assertIs(stat.pAdvSink, stat.pAdvSink)
            self.assertEqual(stat.pAdvSink, sink)
            clone = data_obj.EnumDAdvise().Clone()
            self.assertEqual(clone[0].dwConnection, conn)
        finally:
            data_obj.DUnadvise(conn)


class Test_IAdviseSink(unittest.TestCase):
    @unittest.skipIf(IMPORT_FAILED, "ComtypesCppTestSrvLib not registered")
    def test_OnDataChange(self):
        obj = comtypes.client.CreateObject(
            ComtypesCppTestSrvLib.CoDataObjectTest,
            interface=ComtypesCppTestSrvLib.IDataObjectTest,
        )
        data_obj = obj.QueryInterface(IDataObject)
        sink, fired_events = _create_sink_and_log()
        conn = data_obj.DAdvise(_unicode_text_formatetc(), ADVF_PRIMEFIRST, sink)
        try:
            obj.Text = "Changed"
            comtypes.client.PumpEvents(0.05)
        finally:
            data_obj.DUnadvise(conn)
        self.assertGreater(len(fired_events), 0)
        self.assertTrue(all(event == ("OnDataChange",) for event in fired_events))

    def test_OnViewChange(self):
        # `IViewObject.SetAdvise` still takes the `viewobject`
        # module's fake `IAdviseSink` (`IUnknown`); the static sink
        # is accepted through it.
        ink_edit = comtypes.client.CreateObject(
            inkedlib.InkEdit, interface=inkedlib.IInkEdit
        )
        _OleRun(ink_edit)
        ink_edit.Text = ""
        ink_edit.BackColor = 0xFFFFFF
        vo = ink_edit.QueryInterface(IViewObject)
        sink, fired_events = _create_sink_and_log()
        vo.SetAdvise(DVASPECT_CONTENT, ADVF_PRIMEFIRST, sink)
        try:
            ink_edit.BackColor = 0x0000FF
            comtypes.client.PumpEvents(0.05)
        finally:
            vo.SetAdvise(0, 0, None)
        self.assertEqual(fired_events, [("OnViewChange", DVASPECT_CONTENT, -1)])


@unittest.skipIf(IMPORT_FAILED, "ComtypesCppTestSrvLib not registered")
class Test_IDataAdviseHolder(unittest.TestCase):
    def test_Advise_EnumAdvise_SendOnDataChange(self):
        holder = CreateDataAdviseHolder()
        obj = comtypes.client.CreateObject(ComtypesCppTestSrvLib.CoDataObjectTest)
        data_obj = obj.QueryInterface(IDataObject)
        sink, fired_events = _create_sink_and_log()
        fmt = _unicode_text_formatetc()
        conn = holder.Advise(data_obj, fmt, ADVF_NODATA, sink)
        try:
            (stat,) = list(holder.EnumAdvise())
            self.assertEqual(stat.dwConnection, conn)
            self.assertEqual(stat.pAdvSink, sink)
            holder.SendOnDataChange(data_obj, 0, ADVF_NODATA)
            comtypes.client.PumpEvents(0.05)
        finally:
            holder.Unadvise(conn)
        self.assertEqual(fired_events, [("OnDataChange",)])


if __name__ == "__main__":
    unittest.main()
