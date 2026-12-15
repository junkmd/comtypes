import ctypes
import unittest
from ctypes import POINTER, OleDLL, alignment, byref, c_void_p, sizeof
from ctypes.wintypes import POINT, RECT, SIZEL

import comtypes.client
from comtypes import CLSCTX_INPROC_SERVER, COMError, IUnknown
from comtypes.test.gdi_helper import (
    _CreatePalette,
    _DeleteObject,
    _GdiFlush,
    _RealizePalette,
    _SelectPalette,
    create_image_rendering_dc,
)
from comtypes.viewobject import (
    DVASPECT_CONTENT,
    DVASPECT_OPAQUE,
    DVASPECT_THUMBNAIL,
    DVASPECT_TRANSPARENT,
    IAdviseSink,
    IViewObject,
    IViewObject2,
    IViewObjectEx,
    tagExtentInfo,
    tagLOGPALETTE,
    tagPALETTEENTRY,
)

comtypes.client.GetModule("inked.dll")

import comtypes.gen.INKEDLib as inkedlib

# Constants the double's contract uses, not yet defined in comtypes.
ADVF_NODATA = 1
ADVF_PRIMEFIRST = 2
DV_E_DVASPECT = -2147221397  # 0x8004006B
DV_E_LINDEX = -2147221400  # 0x80040068
OLE_E_NOCONNECTION = -2147221500  # 0x80040004
VIEWSTATUS_OPAQUE = 1
VIEWSTATUS_SOLIDBKGND = 2
HITRESULT_OUTSIDE = 0
HITRESULT_HIT = 3
DVEXTENT_CONTENT = 0
DVEXTENT_INTEGRAL = 1

_ole32 = OleDLL("ole32")
_OleRun = _ole32.OleRun
_OleRun.argtypes = [POINTER(IUnknown)]


def create_view_object(interface):
    # The double lives in the in-process test server
    # (source/CppTestSrvInproc); see its README for registration.
    return comtypes.client.CreateObject(
        "Comtypes.InprocViewObjectTest",
        clsctx=CLSCTX_INPROC_SERVER,
        interface=interface,
    )


try:
    create_view_object(IViewObject)
    IMPORT_FAILED = False
except OSError:
    # In-process test server not registered; tests depending on it
    # will be skipped.
    IMPORT_FAILED = True


@unittest.skipIf(IMPORT_FAILED, "This depends on the in-process COM test server.")
class Test_ViewObjectDouble(unittest.TestCase):
    def test_premise(self):
        obj = create_view_object(IViewObject)
        self.assertTrue(obj.QueryInterface(IViewObject2))
        self.assertTrue(obj.QueryInterface(IViewObjectEx))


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

    def test_Draw_palette_colors(self):
        # The double draws its left half with palette entry 0 and
        # its right half with entry 1, the colors GetColorSet
        # declares.
        vo = create_view_object(IViewObject)
        width, height = 2, 2
        with create_image_rendering_dc(0, width, height) as (hdc, bits, bmi, _):
            vo.Draw(
                DVASPECT_CONTENT,
                -1,
                None,
                None,
                None,
                hdc,
                RECT(left=0, top=0, right=width, bottom=height),
                None,
                None,
                0,
            )
            _GdiFlush()
            stride = (width * 3 + 3) & ~3
            rows = [
                ctypes.string_at(bits + row * stride, width * 3)
                for row in range(height)
            ]
        # DIB rows are bottom-up and pixels are BGR triples; both
        # rows are the same here.
        for row in rows:
            self.assertEqual(row, bytes([30, 20, 10, 100, 150, 200]))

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

    def test_GetColorSet_palette_is_drawn(self):
        # The container flow GetColorSet exists for: ask the object
        # for its palette, realize it into the device context, then
        # let the object draw.  The pixels must be the declared
        # palette entries.
        vo = create_view_object(IViewObject)
        palette = vo.GetColorSet(DVASPECT_CONTENT, -1, None, None, None)
        hpalette = _CreatePalette(byref(palette))
        self.assertTrue(hpalette)
        try:
            width, height = 2, 2
            with create_image_rendering_dc(0, width, height) as (
                hdc,
                bits,
                bmi,
                _,
            ):
                old_palette = _SelectPalette(hdc, hpalette, False)
                _RealizePalette(hdc)
                vo.Draw(
                    DVASPECT_CONTENT,
                    -1,
                    None,
                    None,
                    None,
                    hdc,
                    RECT(left=0, top=0, right=width, bottom=height),
                    None,
                    None,
                    0,
                )
                _GdiFlush()
                stride = (width * 3 + 3) & ~3
                rows = [
                    ctypes.string_at(bits + row * stride, width * 3)
                    for row in range(height)
                ]
                _SelectPalette(hdc, old_palette, False)
        finally:
            _DeleteObject(hpalette)
        for row in rows:
            self.assertEqual(row, bytes([30, 20, 10, 100, 150, 200]))

    def test_Advise_sink_round_trip(self):
        # A second double stands in for the sink; the client-side
        # IAdviseSink is still a fake IUnknown alias, so retention
        # and identity are what is pinned, not callbacks.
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
        aspect, advf, sink = vo.GetAdvise()
        self.assertFalse(sink)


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


@unittest.skipIf(IMPORT_FAILED, "This depends on the in-process COM test server.")
class Test_IViewObject2(unittest.TestCase):
    def test_GetExtent(self):
        vo = create_view_object(IViewObject2)
        size = vo.GetExtent(DVASPECT_CONTENT, -1, None)
        self.assertIsInstance(size, SIZEL)
        self.assertEqual((size.cx, size.cy), (1234, 567))


@unittest.skipIf(IMPORT_FAILED, "This depends on the in-process COM test server.")
class Test_IViewObjectEx(unittest.TestCase):
    # IViewObjectEx is declared [local] in ocidl.idl and has no
    # registered proxy/stub, so only the in-process double can
    # serve it.
    def test_GetRect(self):
        vo = create_view_object(IViewObjectEx)
        for aspect in (DVASPECT_CONTENT, DVASPECT_OPAQUE):
            with self.subTest(aspect=aspect):
                rect = vo.GetRect(aspect)
                self.assertEqual(
                    (rect.left, rect.top, rect.right, rect.bottom),
                    (10, 20, 310, 220),
                )
        with self.assertRaises(COMError) as cm:
            vo.GetRect(DVASPECT_TRANSPARENT)
        self.assertEqual(cm.exception.hresult, DV_E_DVASPECT)

    def test_GetViewStatus(self):
        vo = create_view_object(IViewObjectEx)
        self.assertEqual(vo.GetViewStatus(), VIEWSTATUS_OPAQUE | VIEWSTATUS_SOLIDBKGND)

    def test_QueryHitPoint(self):
        vo = create_view_object(IViewObjectEx)
        bounds = RECT(left=10, top=20, right=310, bottom=220)
        cases = [
            (POINT(x=10, y=20), HITRESULT_HIT),
            (POINT(x=309, y=219), HITRESULT_HIT),
            (POINT(x=310, y=220), HITRESULT_OUTSIDE),
            (POINT(x=9, y=20), HITRESULT_OUTSIDE),
            (POINT(x=10, y=19), HITRESULT_OUTSIDE),
        ]
        for loc, expected in cases:
            with self.subTest(loc=(loc.x, loc.y)):
                self.assertEqual(
                    vo.QueryHitPoint(DVASPECT_CONTENT, bounds, loc, 0), expected
                )

    def test_QueryHitRect(self):
        vo = create_view_object(IViewObjectEx)
        bounds = RECT(left=10, top=20, right=310, bottom=220)
        cases = [
            (RECT(left=0, top=0, right=11, bottom=21), HITRESULT_HIT),
            (RECT(left=309, top=219, right=400, bottom=300), HITRESULT_HIT),
            (RECT(left=310, top=20, right=400, bottom=220), HITRESULT_OUTSIDE),
            (RECT(left=0, top=0, right=10, bottom=20), HITRESULT_OUTSIDE),
        ]
        for loc, expected in cases:
            with self.subTest(loc=(loc.left, loc.top, loc.right, loc.bottom)):
                self.assertEqual(
                    vo.QueryHitRect(DVASPECT_CONTENT, bounds, loc, 0), expected
                )

    def test_GetNaturalExtent(self):
        vo = create_view_object(IViewObjectEx)
        info = tagExtentInfo(dwExtentMode=DVEXTENT_CONTENT)
        self.assertEqual((info.cb, info.dwExtentMode), (sizeof(info), DVEXTENT_CONTENT))
        size = vo.GetNaturalExtent(DVASPECT_CONTENT, -1, None, None, byref(info))
        self.assertEqual((size.cx, size.cy), (4321, 765))
        info = tagExtentInfo(
            dwExtentMode=DVEXTENT_INTEGRAL, sizelProposed=SIZEL(111, 222)
        )
        size = vo.GetNaturalExtent(DVASPECT_CONTENT, -1, None, None, byref(info))
        self.assertEqual((size.cx, size.cy), (111, 222))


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
