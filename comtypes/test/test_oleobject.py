import ctypes
import unittest
from _ctypes import COMError
from ctypes import POINTER, OleDLL, byref

import comtypes.client
from comtypes import GUID, COMObject, IUnknown, hresult
from comtypes.dataobject import IAdviseSink
from comtypes.malloc import CoGetMalloc, _CoTaskMemAlloc
from comtypes.monikers import IBindCtx, IMoniker
from comtypes.oleobject import (
    OLECONTF_EMBEDDINGS,
    OLEIVERB_PRIMARY,
    OLEWHICHMK_OBJFULL,
    USERCLASSTYPE_FULL,
    IEnumOLEVERB,
    IEnumUnknown,
    IOleAdviseHolder,
    IOleClientSite,
    IOleContainer,
    IOleObject,
    IParseDisplayName,
    tagOLEVERB,
)
from comtypes.test.monikers_helper import _CreateBindCtx, _CreateItemMoniker
from comtypes.test.oleobject_helper import CreateOleAdviseHolder, OleRegEnumVerbs
from comtypes.viewobject import DVASPECT_CONTENT

comtypes.client.GetModule("inked.dll")
import comtypes.gen.INKEDLib as inkedlib

comtypes.client.GetModule("mshtml.tlb")
import comtypes.gen.MSHTML as mshtml

_OleRun = OleDLL("ole32").OleRun
_OleRun.argtypes = [POINTER(IUnknown)]


def _create_bind_ctx() -> IBindCtx:
    ppv = POINTER(IBindCtx)()
    _CreateBindCtx(0, byref(ppv))  # type: ignore[arg-type]
    return ppv  # type: ignore[return-value]


def _create_item_moniker(delim: str, item: str) -> IMoniker:
    ppv = POINTER(IMoniker)()
    _CreateItemMoniker(delim, item, byref(ppv))  # type: ignore[arg-type]
    return ppv  # type: ignore[return-value]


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


def _create_site() -> IOleClientSite:
    class ClientSite(COMObject):
        _com_interfaces_ = [IOleClientSite]

        def SaveObject(self):
            return hresult.E_NOTIMPL

        def GetMoniker(self, dwAssign, dwWhichMoniker):
            return hresult.E_NOTIMPL

        def GetContainer(self):
            return hresult.E_NOTIMPL

        def ShowObject(self):
            return hresult.S_OK

        def OnShowWindow(self, fShow):
            return hresult.S_OK

        def RequestNewObjectLayout(self):
            return hresult.E_NOTIMPL

    return ClientSite().QueryInterface(IOleClientSite)


class Test_tagOLEVERB(unittest.TestCase):
    def test_name_copy_and_free(self):
        # A callee-allocated `lpszVerbName` is copied and the
        # original freed by out-parameter conversion.
        name = "Edit"
        name_addr = _CoTaskMemAlloc((len(name) + 1) * ctypes.sizeof(ctypes.c_wchar))
        self.assertTrue(name_addr)
        ctypes.memmove(
            name_addr, ctypes.create_unicode_buffer(name), (len(name) + 1) * 2
        )
        verb = tagOLEVERB(lVerb=OLEIVERB_PRIMARY, fuFlags=0, grfAttribs=2)
        verb.lpszVerbName = ctypes.cast(name_addr, ctypes.c_wchar_p)
        converted = verb.__ctypes_from_outparam__()
        self.assertEqual(CoGetMalloc().DidAlloc(name_addr), 0)
        self.assertFalse(verb.lpszVerbName)
        self.assertEqual(converted.lVerb, OLEIVERB_PRIMARY)
        self.assertEqual(converted.lpszVerbName, name)
        self.assertEqual(converted.grfAttribs, 2)

    def test_name_null(self):
        converted = tagOLEVERB(lVerb=-1).__ctypes_from_outparam__()
        self.assertFalse(converted.lpszVerbName)
        self.assertEqual(converted.lVerb, -1)


class Test_IEnumOLEVERB(unittest.TestCase):
    def test_registered_verbs(self):
        # `Package` (Packager) reliably registers verbs; the
        # names are localized, so only IDs and non-emptiness are
        # asserted.  QueryInterface back to IEnumOLEVERB also
        # pins the IID.
        enum = OleRegEnumVerbs(GUID.from_progid("Package"))
        self.assertTrue(enum.QueryInterface(IEnumOLEVERB))
        verbs = list(enum)
        self.assertIn(OLEIVERB_PRIMARY, {v.lVerb for v in verbs})
        self.assertTrue(all(v.lpszVerbName for v in verbs))
        clone = enum.Clone()
        self.assertEqual(clone[0].lVerb, verbs[0].lVerb)
        with self.assertRaises(IndexError):
            clone[len(verbs)]


class Test_IOleAdviseHolder(unittest.TestCase):
    def test_advise_send_unadvise(self):
        holder = CreateOleAdviseHolder()
        # QueryInterface pins the IID (the salvage source had
        # IDataAdviseHolder's IID here).
        self.assertTrue(holder.QueryInterface(IOleAdviseHolder))
        sink, eventlog = _create_sink_and_log()
        conn = holder.Advise(sink)
        try:
            # The OLE-provided holder does not support EnumAdvise.
            with self.assertRaises(COMError) as cm:
                holder.EnumAdvise()
            self.assertEqual(cm.exception.hresult, hresult.E_NOTIMPL)
            holder.SendOnSave()
            holder.SendOnRename(_create_item_moniker("!", "renamed"))
            holder.SendOnClose()
            comtypes.client.PumpEvents(0.05)
        finally:
            holder.Unadvise(conn)
        self.assertEqual(eventlog, [("OnSave",), ("OnRename",), ("OnClose",)])


class Test_IOleObject(unittest.TestCase):
    def test_user_class_id_and_type(self):
        ole_obj = comtypes.client.CreateObject(inkedlib.InkEdit, interface=IOleObject)
        self.assertEqual(ole_obj.GetUserClassID(), inkedlib.InkEdit._reg_clsid_)
        self.assertIn("InkEdit", ole_obj.GetUserType(USERCLASSTYPE_FULL))
        self.assertIsInstance(ole_obj.GetMiscStatus(DVASPECT_CONTENT), int)

    def test_client_site_and_advise(self):
        ole_obj = comtypes.client.CreateObject(inkedlib.InkEdit, interface=IOleObject)
        site = _create_site()
        ole_obj.SetClientSite(site)
        self.assertEqual(ole_obj.GetClientSite(), site)
        ole_obj.SetHostNames("container", None)
        sink, _ = _create_sink_and_log()
        conn = ole_obj.Advise(sink)
        self.assertGreater(conn, 0)
        ole_obj.Unadvise(conn)
        ole_obj.SetClientSite(None)

    def test_enum_verbs(self):
        ole_obj = comtypes.client.CreateObject("htmlfile", interface=IOleObject)
        verbs = list(ole_obj.EnumVerbs())
        self.assertIn(OLEIVERB_PRIMARY, {v.lVerb for v in verbs})

    def test_set_moniker_notifies_on_rename(self):
        # `GetMoniker(OLEGETMONIKER_ONLYIFTHERE)` on htmlfile
        # returns MK_E_UNAVAILABLE even after SetMoniker, so the
        # moniker path is exercised through the OnRename advise
        # notification instead.
        ole_obj = comtypes.client.CreateObject("htmlfile", interface=IOleObject)
        _OleRun(ole_obj)
        sink, eventlog = _create_sink_and_log()
        conn = ole_obj.Advise(sink)
        try:
            ole_obj.SetMoniker(OLEWHICHMK_OBJFULL, _create_item_moniker("!", "renamed"))
            comtypes.client.PumpEvents(0.1)
        finally:
            ole_obj.Unadvise(conn)
        self.assertIn(("OnRename",), eventlog)


class Test_IOleContainer_IEnumUnknown(unittest.TestCase):
    def _create_container(self) -> IOleContainer:
        doc = comtypes.client.CreateObject("htmlfile")
        doc2 = doc.QueryInterface(mshtml.IHTMLDocument2)
        doc2.write("<html><body><iframe src='about:blank'></iframe></body></html>")
        doc2.close()
        return doc.QueryInterface(IOleContainer)

    def test_enum_objects(self):
        container = self._create_container()
        enum = container.EnumObjects(OLECONTF_EMBEDDINGS)
        self.assertTrue(enum.QueryInterface(IEnumUnknown))
        self.assertEqual(
            [i.QueryInterface(mshtml.IHTMLElement).tagName.lower() for i in enum],
            ["iframe"],
        )
        clone = enum.Clone()
        self.assertEqual(
            clone[0].QueryInterface(mshtml.IHTMLElement).tagName.lower(), "iframe"
        )
        with self.assertRaises(IndexError):
            clone[1]

    def test_lock_container(self):
        container = self._create_container()
        container.LockContainer(True)
        try:
            self.assertTrue(container.EnumObjects(OLECONTF_EMBEDDINGS))
        finally:
            container.LockContainer(False)


class Test_IParseDisplayName(unittest.TestCase):
    def test_htmlfile_not_implemented(self):
        pdn = comtypes.client.CreateObject("htmlfile", interface=IParseDisplayName)
        with self.assertRaises(COMError) as cm:
            pdn.ParseDisplayName(_create_bind_ctx(), "name")
        self.assertEqual(cm.exception.hresult, hresult.E_NOTIMPL)


if __name__ == "__main__":
    unittest.main()
