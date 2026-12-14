import contextlib
import ctypes
import unittest
from ctypes import POINTER, OleDLL, alignment, byref, c_void_p, sizeof
from ctypes.wintypes import POINT, RECT, SIZEL

import comtypes.client
from comtypes import CLSCTX_LOCAL_SERVER, COMError, IUnknown, hresult
from comtypes.test.gdi_helper import (
    _CreatePalette,
    _DeleteObject,
    _GdiFlush,
    _RealizePalette,
    _SelectPalette,
    _SetPixel,
    create_image_rendering_dc,
    palette_index,
)
from comtypes.viewobject import (
    DVASPECT_CONTENT,
    DVASPECT_THUMBNAIL,
    IAdviseSink,
    IViewObject,
    IViewObject2,
    IViewObjectEx,
    tagLOGPALETTE,
    tagPALETTEENTRY,
)

comtypes.client.GetModule("inked.dll")
# IViewObjectEx is declared [local] in ocidl.idl and has no registered
# proxy/stub, so it cannot be served by the out-of-process test double
# below; its tests still use HTMLDocument until an in-process double
# exists.
with contextlib.redirect_stdout(None):  # suppress warnings
    comtypes.client.GetModule("mshtml.tlb")

import comtypes.gen.INKEDLib as inkedlib
import comtypes.gen.MSHTML as mshtml

ComtypesCppTestSrvLib_GUID = "{07D2AEE5-1DF8-4D2C-953A-554ADFD25F99}"

try:
    comtypes.client.GetModule((ComtypesCppTestSrvLib_GUID, 1, 0, 0))
    import comtypes.gen.ComtypesCppTestSrvLib as ComtypesCppTestSrvLib

    IMPORT_FAILED = False
except (ImportError, OSError):
    # Server type library not registered; tests depending on it will be skipped.
    IMPORT_FAILED = True

# Constants the double's contract uses, not yet defined in comtypes.
ADVF_NODATA = 1
ADVF_PRIMEFIRST = 2
DV_E_LINDEX = -2147221400  # 0x80040068
OLE_E_NOCONNECTION = -2147221500  # 0x80040004

_ole32 = OleDLL("ole32")
_OleRun = _ole32.OleRun
_OleRun.argtypes = [POINTER(IUnknown)]


def create_view_object(interface):
    return comtypes.client.CreateObject(
        "Comtypes.ViewObjectTest",
        clsctx=CLSCTX_LOCAL_SERVER,
        interface=interface,
    )


def create_html_document():
    return comtypes.client.CreateObject(mshtml.HTMLDocument)


@unittest.skipIf(IMPORT_FAILED, "This depends on the out of process COM-server.")
class Test_ViewObjectDouble(unittest.TestCase):
    def test_premise(self):
        # The coclass lists only its trivial default interface; the
        # standard view-object interfaces are answered by QueryInterface.
        obj = create_view_object(ComtypesCppTestSrvLib.IViewObjectTest)
        self.assertEqual(obj.Value, 1234567)
        self.assertTrue(obj.QueryInterface(IViewObject))
        self.assertTrue(obj.QueryInterface(IViewObject2))


@unittest.skipIf(IMPORT_FAILED, "This depends on the out of process COM-server.")
class Test_IViewObject(unittest.TestCase):
    def test_Advise_GetAdvise(self):
        vo = create_view_object(IViewObject)
        aspect, advf, sink = vo.GetAdvise()
        self.assertEqual((aspect, advf), (0, 0))
        self.assertIsInstance(sink, IAdviseSink)
        self.assertFalse(sink)  # A NULL com pointer evaluates to False.
        vo.SetAdvise(DVASPECT_CONTENT, ADVF_PRIMEFIRST, None)
        aspect, advf, sink = vo.GetAdvise()
        self.assertEqual((aspect, advf), (DVASPECT_CONTENT, ADVF_PRIMEFIRST))
        self.assertFalse(sink)
        vo.SetAdvise(DVASPECT_THUMBNAIL, ADVF_NODATA, None)
        aspect, advf, sink = vo.GetAdvise()
        self.assertEqual((aspect, advf), (DVASPECT_THUMBNAIL, ADVF_NODATA))
        self.assertFalse(sink)

    def test_Advise_sink_round_trip(self):
        # A second double stands in for the sink: on this branch
        # IAdviseSink is still a fake IUnknown alias, so what can be
        # pinned is retention and identity, not sink callbacks.  The
        # double AddRefs the sink on SetAdvise and again on
        # GetAdvise; clearing the connection releases its reference.
        vo = create_view_object(IViewObject)
        sink_obj = create_view_object(IUnknown)
        vo.SetAdvise(DVASPECT_CONTENT, ADVF_PRIMEFIRST, sink_obj)
        aspect, advf, sink = vo.GetAdvise()
        self.assertEqual((aspect, advf), (DVASPECT_CONTENT, ADVF_PRIMEFIRST))
        self.assertTrue(sink)
        # Identity is compared through IUnknown: the returned sink
        # pointer is for IAdviseSink, a different interface pointer
        # on the same object.
        self.assertEqual(
            ctypes.cast(sink.QueryInterface(IUnknown), c_void_p).value,
            ctypes.cast(sink_obj, c_void_p).value,
        )
        vo.SetAdvise(DVASPECT_CONTENT, 0, None)
        _, _, sink = vo.GetAdvise()
        self.assertFalse(sink)

    def test_Freeze_Unfreeze(self):
        vo = create_view_object(IViewObject)
        cookie = vo.Freeze(DVASPECT_CONTENT, -1, None)
        self.assertEqual(cookie, 0x564F4652)
        # Freezing again reports VIEW_S_ALREADYFROZEN, a success code, so
        # the observable behaviour is the same cookie coming back.
        self.assertEqual(vo.Freeze(DVASPECT_CONTENT, -1, None), cookie)
        with self.assertRaises(COMError) as cm:
            vo.Unfreeze(cookie + 1)
        self.assertEqual(cm.exception.hresult, OLE_E_NOCONNECTION)
        vo.Unfreeze(cookie)
        with self.assertRaises(COMError) as cm:
            vo.Unfreeze(cookie)
        self.assertEqual(cm.exception.hresult, OLE_E_NOCONNECTION)

    def test_Freeze_invalid_lindex(self):
        vo = create_view_object(IViewObject)
        with self.assertRaises(COMError) as cm:
            vo.Freeze(DVASPECT_CONTENT, 0, None)
        self.assertEqual(cm.exception.hresult, DV_E_LINDEX)

    def test_Draw_not_implemented(self):
        # The double is out-of-process, so a client HDC does not denote a
        # drawing surface there.  Real drawing is covered by the InkEdit
        # test below; this only distinguishes the Draw slot from the
        # neighbouring GetColorSet slot.
        vo = create_view_object(IViewObject)
        with self.assertRaises(COMError) as cm:
            vo.Draw(
                DVASPECT_CONTENT,  # dwDrawAspect
                -1,  # lindex
                None,  # pvAspect
                None,  # ptd
                None,  # hicTargetDev
                None,  # hdcDraw
                RECT(left=0, top=0, right=10, bottom=10),  # lprcBounds
                None,  # lprcWBounds
                None,  # pfnContinue
                0,  # dwContinue
            )
        self.assertEqual(cm.exception.hresult, hresult.E_NOTIMPL)

    @unittest.skipIf(IMPORT_FAILED, "This depends on the out of process COM-server.")
    def test_GetColorSet(self):
        # The double returns a real two-entry palette: palVersion 0x300,
        # palNumEntries 2, entries (10, 20, 30, 0) and (200, 150, 100, 1)
        # stored inline after the header, as in the native LOGPALETTE
        # layout.  The wrapper copies the palette and frees the
        # original, so the result is a plain structure with no
        # freeing obligation.
        vo = create_view_object(IViewObject)
        palette = vo.GetColorSet(DVASPECT_CONTENT, -1, None, None, None)
        self.assertIsInstance(palette, tagLOGPALETTE)
        self.assertEqual(palette.palVersion, 0x300)
        self.assertEqual(palette.palNumEntries, 2)
        # The entries are inline; reading past the first one takes a
        # cast of the field address to a longer array.
        entries = (tagPALETTEENTRY * 2).from_address(
            ctypes.addressof(palette.palPalEntry)
        )
        self.assertEqual(
            [(e.peRed, e.peGreen, e.peBlue, e.peFlags) for e in entries],
            [(10, 20, 30, 0), (200, 150, 100, 1)],
        )

    def test_GetColorSet_palette_draws(self):
        # The returned palette is not just readable bytes: it can be
        # handed to CreatePalette as-is and used to draw.  Draw a
        # 2x2 image with one pixel per palette entry (plus repeats)
        # and read the pixels back.
        vo = create_view_object(IViewObject)
        palette = vo.GetColorSet(DVASPECT_CONTENT, -1, None, None, None)
        hpalette = _CreatePalette(byref(palette))
        self.assertTrue(hpalette)
        try:
            width, height = 2, 2
            with create_image_rendering_dc(0, width, height) as (hdc, bits, bmi, _):
                old_palette = _SelectPalette(hdc, hpalette, False)
                self.assertTrue(old_palette)
                try:
                    _RealizePalette(hdc)
                    _SetPixel(hdc, 0, 0, palette_index(0))
                    _SetPixel(hdc, 1, 0, palette_index(1))
                    _SetPixel(hdc, 0, 1, palette_index(1))
                    _SetPixel(hdc, 1, 1, palette_index(0))
                    _GdiFlush()
                    # 24bpp BGR, rows padded to a multiple of 4 bytes.
                    stride = (width * 3 + 3) & ~3
                    data = ctypes.string_at(bits, stride * height)
                finally:
                    _SelectPalette(hdc, old_palette, False)
        finally:
            _DeleteObject(hpalette)
        # Entry 0 is RGB (10, 20, 30), entry 1 is RGB (200, 150, 100);
        # in the DIB they appear as BGR triples.
        entry0 = bytes([30, 20, 10])
        entry1 = bytes([100, 150, 200])
        self.assertEqual(data[0:3], entry0)
        self.assertEqual(data[3:6], entry1)
        self.assertEqual(data[stride : stride + 3], entry1)
        self.assertEqual(data[stride + 3 : stride + 6], entry0)


class Test_IViewObject_Draw(unittest.TestCase):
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


@unittest.skipIf(IMPORT_FAILED, "This depends on the out of process COM-server.")
class Test_IViewObject2(unittest.TestCase):
    def test_GetExtent(self):
        vo = create_view_object(IViewObject2)
        size = vo.GetExtent(DVASPECT_CONTENT, -1, None)
        self.assertIsInstance(size, SIZEL)
        self.assertEqual((size.cx, size.cy), (1234, 567))


class Test_IViewObjectEx(unittest.TestCase):
    # Still on HTMLDocument: IViewObjectEx cannot be marshaled from
    # the out-of-process double (see the mshtml.tlb import above).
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


class Test_LOGPALETTE(unittest.TestCase):
    # The native layout is `WORD palVersion; WORD palNumEntries;
    # PALETTEENTRY palPalEntry[1];` with the entries inline, so the size is
    # 8 on both bitnesses and `palPalEntry` is a one-element array.
    def test_layout(self):
        self.assertEqual(sizeof(tagLOGPALETTE), 8)
        self.assertEqual(alignment(tagLOGPALETTE), 2)
        self.assertEqual(tagLOGPALETTE.palVersion.offset, 0)
        self.assertEqual(tagLOGPALETTE.palNumEntries.offset, 2)
        self.assertEqual(tagLOGPALETTE.palPalEntry.offset, 4)
        field_type = dict(tagLOGPALETTE._fields_)["palPalEntry"]
        self.assertIs(field_type._type_, tagPALETTEENTRY)
        self.assertEqual(field_type._length_, 1)
