import contextlib
import ctypes
import unittest
from ctypes import POINTER, OleDLL, alignment, sizeof
from ctypes.wintypes import POINT, RECT, SIZEL

import comtypes.client
from comtypes import COMObject, IUnknown, dataobject, hresult, viewobject
from comtypes.test.gdi_helper import _GdiFlush, create_image_rendering_dc
from comtypes.viewobject import (
    DVASPECT_CONTENT,
    IAdviseSink,
    IViewObject,
    IViewObject2,
    IViewObjectEx,
    tagDVTARGETDEVICE,
)

comtypes.client.GetModule("inked.dll")
with contextlib.redirect_stdout(None):  # suppress warnings
    comtypes.client.GetModule("mshtml.tlb")

import comtypes.gen.INKEDLib as inkedlib
import comtypes.gen.MSHTML as mshtml


def create_html_document() -> IUnknown:
    return comtypes.client.CreateObject(mshtml.HTMLDocument)


_ole32 = OleDLL("ole32")
_OleRun = _ole32.OleRun
_OleRun.argtypes = [POINTER(IUnknown)]


class Test_SharedDefinitions(unittest.TestCase):
    def test_reexported_from_dataobject(self):
        # One class each, shared with `dataobject`; the former
        # `IAdviseSink = IUnknown` fake and pointer-typed
        # `tagDVTARGETDEVICE.tdData` are gone.
        self.assertIs(viewobject.IAdviseSink, dataobject.IAdviseSink)
        self.assertIs(viewobject.tagDVTARGETDEVICE, dataobject.tagDVTARGETDEVICE)
        self.assertIs(viewobject.DVTARGETDEVICE, tagDVTARGETDEVICE)
        self.assertEqual(sizeof(tagDVTARGETDEVICE), 16)
        self.assertEqual(alignment(tagDVTARGETDEVICE), 4)


class Test_IViewObject(unittest.TestCase):
    def test_Advise_GetAdvise(self):
        vo = create_html_document().QueryInterface(IViewObject)
        # Test that we can clear any existing advise connection.
        vo.SetAdvise(DVASPECT_CONTENT, 0, None)
        # Verify that no advise connection is present.
        aspect, advf, sink = vo.GetAdvise()
        self.assertIsInstance(aspect, int)
        self.assertIsInstance(advf, int)
        self.assertIsInstance(sink, IAdviseSink)
        self.assertFalse(sink)  # A NULL com pointer evaluates to False.

    def test_SetAdvise_GetAdvise_real_sink(self):
        eventlog = []

        class AdviseSink(COMObject):
            _com_interfaces_ = [IAdviseSink]

            def OnViewChange(self, dwAspect, lindex):
                eventlog.append((dwAspect, lindex))
                return hresult.S_OK

            def OnDataChange(self, pFormatetc, pStgmed):
                return hresult.S_OK

            def OnRename(self, pmk):
                return hresult.S_OK

            def OnSave(self):
                return hresult.S_OK

            def OnClose(self):
                return hresult.S_OK

        # InkEdit accepts `SetAdvise` but its `GetAdvise` returns
        # zeroes, so use the HTML document, which stores the sink.
        vo = create_html_document().QueryInterface(IViewObject)
        sink = AdviseSink().QueryInterface(IAdviseSink)
        vo.SetAdvise(DVASPECT_CONTENT, 0, sink)
        try:
            aspect, advf, got = vo.GetAdvise()
            self.assertEqual(aspect, DVASPECT_CONTENT)
            self.assertIsInstance(got, IAdviseSink)
            self.assertTrue(got)
            # The returned wrapper is the real interface, not
            # `IUnknown`: its methods are callable.
            got.OnViewChange(DVASPECT_CONTENT, -1)
            self.assertEqual(eventlog, [(DVASPECT_CONTENT, -1)])
        finally:
            vo.SetAdvise(0, 0, None)

    def test_Freeze_Unfreeze(self):
        vo = create_html_document().QueryInterface(IViewObject)
        cookie = vo.Freeze(DVASPECT_CONTENT, -1, None)
        self.assertIsInstance(cookie, int)
        vo.Unfreeze(cookie)

    def test_Draw(self):
        # https://learn.microsoft.com/en-us/windows/win32/api/ole/nf-ole-iviewobject-draw
        # It is necessary to use a valid HDC for the `Draw` method.
        ink_edit = comtypes.client.CreateObject(
            inkedlib.InkEdit, interface=inkedlib.IInkEdit
        )
        _OleRun(ink_edit)  # Put InkEdit into running state
        ink_edit.Text = ""
        ink_edit.BackColor = 255 << 16 | 0 << 8 | 0
        vo = ink_edit.QueryInterface(IViewObject)
        width, height = 1, 1
        with create_image_rendering_dc(0, width, height) as (hdc, bits, bmi, _):
            vo.Draw(
                DVASPECT_CONTENT,  # dwDrawAspect
                -1,  # lindex
                None,  # pvAspect
                None,  # ptd
                None,  # hicTargetDev
                hdc,  # hdcDraw
                RECT(left=0, top=0, right=width, bottom=height),  # lprcBounds
                None,  # lprcWBounds
                None,  # pfnContinue
                0,  # dwContinue
            )
            _GdiFlush()  # To ensure all drawing is complete
            # Read the pixel data directly from the bits pointer.
            gdi_data = ctypes.string_at(bits, bmi.bmiHeader.biSizeImage)
        self.assertEqual(gdi_data, b"\xff\x00\x00")


class Test_IViewObject2(unittest.TestCase):
    def test_GetExtent(self):
        vo = create_html_document().QueryInterface(IViewObject2)
        size = vo.GetExtent(DVASPECT_CONTENT, -1, None)
        self.assertTrue(size)
        self.assertIsInstance(size, SIZEL)

    def test_GetExtent_with_ptd(self):
        # A minimal target device (header only, no strings) built
        # with the corrected layout is accepted.
        vo = create_html_document().QueryInterface(IViewObject2)
        ptd = tagDVTARGETDEVICE(tdSize=sizeof(tagDVTARGETDEVICE))
        size = vo.GetExtent(DVASPECT_CONTENT, -1, ptd)
        self.assertTrue(size)
        self.assertIsInstance(size, SIZEL)


class Test_IViewObjectEx(unittest.TestCase):
    def test_GetRect(self):
        vo = create_html_document().QueryInterface(IViewObjectEx)
        rect = vo.GetRect(DVASPECT_CONTENT)
        self.assertTrue(rect)
        self.assertIsInstance(rect, RECT)

    def test_GetViewStatus(self):
        vo = create_html_document().QueryInterface(IViewObjectEx)
        status = vo.GetViewStatus()
        self.assertIsInstance(status, int)

    def test_QueryHitPoint(self):
        vo = create_html_document().QueryInterface(IViewObjectEx)
        # It is assumed that the view is not transparent at the origin.
        bounds = RECT(left=0, top=0, right=100, bottom=100)
        loc = POINT(x=0, y=0)
        hit = vo.QueryHitPoint(DVASPECT_CONTENT, bounds, loc, 0)
        self.assertIsInstance(hit, int)

    def test_QueryHitRect(self):
        vo = create_html_document().QueryInterface(IViewObjectEx)
        # It is assumed that the view is not transparent at the origin.
        bounds = RECT(left=0, top=0, right=100, bottom=100)
        loc = RECT(left=0, top=0, right=1, bottom=1)
        hit = vo.QueryHitRect(DVASPECT_CONTENT, bounds, loc, 0)
        self.assertIsInstance(hit, int)
