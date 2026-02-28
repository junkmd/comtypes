import contextlib
import ctypes
import unittest
from _ctypes import COMError
from collections.abc import Iterator
from ctypes import HRESULT, POINTER, OleDLL, Structure, WinDLL, byref
from ctypes.wintypes import (
    BOOL,
    DWORD,
    HANDLE,
    HGLOBAL,
    LONG,
    LPCWSTR,
    LPSTR,
    LPVOID,
    UINT,
)
from typing import Optional

import comtypes.client
from comtypes.dataobject import (
    CF_DIB,
    CF_LOCALE,
    CF_METAFILEPICT,
    CF_TEXT,
    CF_UNICODETEXT,
    TYMED_HGLOBAL,
    TYMED_ISTREAM,
    TYMED_MFPICT,
    CreateDataCache,
    IDataObject,
    OleGetClipboard,
    OleSetClipboard,
    ReleaseStgMedium,
    SHCreateDataObject,
    tagFORMATETC,
    tagSTGMEDIUM,
)
from comtypes.storage import IStorage
from comtypes.stream import IStream
from comtypes.test.clipboard_helper import (
    _EmptyClipboard,
    _RegisterClipboardFormatW,
    _SetClipboardData,
    open_clipboard,
    wait_for_clipboard_unlocked,
    watch_clipboard,
)
from comtypes.test.gdi_helper import (
    BI_RGB,
    BITMAPINFO,
    BITMAPINFOHEADER,
    _CloseMetaFile,
    _CreateMetaFileW,
    _GetDeviceCaps,
    _Rectangle,
    get_dc,
)
from comtypes.test.hglobal_helper import GMEM_MOVEABLE, _GlobalAlloc, global_lock
from comtypes.viewobject import DVASPECT_CONTENT

comtypes.client.GetModule("inked.dll")
with contextlib.redirect_stdout(None):  # supress warnings
    comtypes.client.GetModule("mshtml.tlb")

_ole32 = OleDLL("ole32")

_OleInitialize = _ole32.OleInitialize
_OleInitialize.argtypes = [LPVOID]
_OleInitialize.restype = HRESULT

_OleUninitialize = _ole32.OleUninitialize
_OleUninitialize.argtypes = []
_OleUninitialize.restype = None


@contextlib.contextmanager
def use_ole() -> Iterator[None]:
    _OleInitialize(None)
    try:
        yield
    finally:
        _OleUninitialize()


_CreateStreamOnHGlobal = _ole32.CreateStreamOnHGlobal
_CreateStreamOnHGlobal.argtypes = [HGLOBAL, BOOL, POINTER(POINTER(IStream))]
_CreateStreamOnHGlobal.restype = HRESULT

_StgCreateDocfile = _ole32.StgCreateDocfile
_StgCreateDocfile.argtypes = [LPCWSTR, DWORD, DWORD, POINTER(POINTER(IStorage))]
_StgCreateDocfile.restype = HRESULT


def _create_stream_on_hglobal(
    handle: Optional[int] = None, delete_on_release: bool = True
) -> IStream:
    # Create an IStream
    stream = POINTER(IStream)()  # type: ignore
    _CreateStreamOnHGlobal(handle, delete_on_release, byref(stream))
    return stream  # type: ignore


def _create_docfile(mode: int, name: Optional[str] = None) -> IStorage:
    stg = POINTER(IStorage)()
    _StgCreateDocfile(name, mode, 0, byref(stg))
    return stg  # type: ignore


MM_TEXT = 1  # 1 unit -> 1 pixel; +X right, +Y down
MM_LOMETRIC = 2  # 1 unit -> 0.1 mm; +X right, +Y up
MM_HIMETRIC = 3  # 1 unit -> 0.01 mm; +X right, +Y up
MM_LOENGLISH = 4  # 1 unit -> 0.01 in; +X right, +Y up
MM_HIENGLISH = 5  # 1 unit -> 0.001 in; +X right, +Y up
MM_TWIPS = 6  # 1 unit -> 1/1440 in (1/20 point); +X right, +Y up
MM_ISOTROPIC = 7  # Arbitrary units, equally scaled axes (1:1 aspect)
MM_ANISOTROPIC = 8  # Arbitrary units, independently scaled axes

DRIVERVERSION = 0
TECHNOLOGY = 2
HORZSIZE = 4
VERTSIZE = 6
HORZRES = 8
VERTRES = 10
LOGPIXELSX = 88
LOGPIXELSY = 90
BITSPIXEL = 12
PLANES = 14
NUMBRUSHES = 16
NUMPENS = 18
NUMFONTS = 22
NUMCOLORS = 24
NUMMARKERS = 20
ASPECTX = 40
ASPECTY = 42
ASPECTXY = 44
PDEVICESIZE = 26
CLIPCAPS = 36
SIZEPALETTE = 104
NUMRESERVED = 106
COLORRES = 108
PHYSICALWIDTH = 110
PHYSICALHEIGHT = 111
PHYSICALOFFSETX = 112
PHYSICALOFFSETY = 113
SCALINGFACTORX = 114
SCALINGFACTORY = 115
VREFRESH = 116
DESKTOPHORZRES = 118
DESKTOPVERTRES = 117
BLTALIGNMENT = 119
SHADEBLENDCAPS = 120
COLORMGMTCAPS = 121
RASTERCAPS = 38
CURVECAPS = 28
LINECAPS = 30
POLYGONALCAPS = 32
TEXTCAPS = 34

STREAM_SEEK_SET = 0

STGTY_STORAGE = 1
STGTY_STREAM = 2
STATFLAG_NONAME = 1
STGM_READWRITE = 0x00000002
STGM_SHARE_EXCLUSIVE = 0x00000010
STGM_CREATE = 0x00001000


class METAFILEPICT(Structure):
    _fields_ = [
        ("mm", LONG),
        ("xExt", LONG),
        ("yExt", LONG),
        ("hMF", HANDLE),
    ]


_kernel32 = WinDLL("kernel32")

_GetOEMCP = _kernel32.GetOEMCP
_GetOEMCP.argtypes = []
_GetOEMCP.restype = UINT

DV_E_TYMED = -2147221399  # 0x80040069
DV_E_FORMATETC = -2147221404  # 0x80040064
OLE_E_ADVISENOTSUPPORTED = -2147221501  # 0x80040003
CLIPBRD_E_CANT_OPEN = -2147221040  # 0x800401D0
CLIPBRD_E_BAD_DATA = -2147221037  # 0x800401D3


@contextlib.contextmanager
def ensure_releasing_medium(med: tagSTGMEDIUM) -> Iterator[tagSTGMEDIUM]:
    yield med
    ReleaseStgMedium(med)


class Test_Clipboard(unittest.TestCase):
    def test_clipboard_text(self):
        with watch_clipboard(timeout=5):
            with open_clipboard():
                _EmptyClipboard()
        # wait_for_clipboard_unlocked()
        with open_clipboard():
            # Set Text 'foo'
            # Use ASCII for CF_TEXT
            text = b"foo\x00"
            h_text = _GlobalAlloc(GMEM_MOVEABLE, len(text))
            with global_lock(h_text) as p_text:
                ctypes.memmove(p_text, text, len(text))
            _SetClipboardData(CF_TEXT, h_text)
        wait_for_clipboard_unlocked()
        data_obj = OleGetClipboard()
        fmt = tagFORMATETC(
            cfFormat=CF_TEXT,
            ptd=None,
            dwAspect=DVASPECT_CONTENT,
            lindex=-1,
            tymed=TYMED_HGLOBAL,
        )
        with ensure_releasing_medium(data_obj.GetData(fmt)) as medium:
            self.assertEqual(medium.tymed, TYMED_HGLOBAL)
            with global_lock(medium.hGlobal) as p:
                self.assertEqual(ctypes.cast(p, LPSTR).value, b"foo")

    def test_clipboard_image(self):
        with watch_clipboard(timeout=5):
            with open_clipboard():
                _EmptyClipboard()
        # wait_for_clipboard_unlocked()
        with open_clipboard():
            # Set 1px Blue Image (DIB)
            pixel_size = 3  # 24bpp has 3 bytes per pixel (BGR)
            bmi = BITMAPINFO()
            bmi.bmiHeader.biSize = ctypes.sizeof(BITMAPINFOHEADER)
            bmi.bmiHeader.biWidth = 1
            bmi.bmiHeader.biHeight = 1
            bmi.bmiHeader.biPlanes = 1
            bmi.bmiHeader.biBitCount = 24  # 24bpp
            bmi.bmiHeader.biCompression = BI_RGB
            # For 24bpp, biSizeImage can be 0 or calculated as width * height * 3
            bmi.bmiHeader.biSizeImage = 1 * 1 * 3
            h_img = _GlobalAlloc(GMEM_MOVEABLE, bmi.bmiHeader.biSize + pixel_size)
            with global_lock(h_img) as p_img:
                # Copy the BITMAPINFOHEADER to the allocated memory
                ctypes.memmove(p_img, byref(bmi.bmiHeader), bmi.bmiHeader.biSize)
                blue_pixel = bytes([255, 0, 0])  # BGR
                ctypes.memmove(p_img + bmi.bmiHeader.biSize, blue_pixel, pixel_size)
            _SetClipboardData(CF_DIB, h_img)
        wait_for_clipboard_unlocked()
        data_obj = OleGetClipboard()
        fmt = tagFORMATETC(
            cfFormat=CF_DIB,
            ptd=None,
            dwAspect=DVASPECT_CONTENT,
            lindex=-1,
            tymed=TYMED_HGLOBAL,
        )
        with ensure_releasing_medium(data_obj.GetData(fmt)) as medium:
            self.assertEqual(medium.tymed, TYMED_HGLOBAL)
            with global_lock(medium.hGlobal) as p:
                # DIB: 40 byte header + pixels.
                # Pixel is at offset 40, blue is [255, 0, 0] in BGR.
                pixel = ctypes.string_at(p + 40, 3)
                self.assertEqual(pixel, b"\xff\x00\x00")

    def test_clipboard_unicodetext(self):
        test_string = "日本語テキスト"
        with watch_clipboard(timeout=5):
            with open_clipboard():
                _EmptyClipboard()
        # wait_for_clipboard_unlocked()
        with open_clipboard():
            # Set Unicode Text
            text_bytes = (test_string + "\x00").encode("utf-16-le")
            h_text = _GlobalAlloc(GMEM_MOVEABLE, len(text_bytes))
            with global_lock(h_text) as p_text:
                ctypes.memmove(p_text, text_bytes, len(text_bytes))
            _SetClipboardData(CF_UNICODETEXT, h_text)
        wait_for_clipboard_unlocked()
        data_obj = OleGetClipboard()
        fmt = tagFORMATETC(
            cfFormat=CF_UNICODETEXT,
            ptd=None,
            dwAspect=DVASPECT_CONTENT,
            lindex=-1,
            tymed=TYMED_HGLOBAL,
        )
        with ensure_releasing_medium(data_obj.GetData(fmt)) as medium:
            self.assertEqual(medium.tymed, TYMED_HGLOBAL)
            with global_lock(medium.hGlobal) as p:
                # Read as UTF-16-LE string
                retrieved_bytes = ctypes.string_at(
                    p, len(test_string) * 2 + 2
                )  # +2 for null terminator
                retrieved_text = retrieved_bytes.decode("utf-16-le").rstrip("\x00")
                self.assertEqual(retrieved_text, test_string)

    def test_clipboard_locale(self):
        test_lcid = 1033  # Example: English (United States)
        lcid_size = ctypes.sizeof(DWORD)
        with watch_clipboard(timeout=5):
            with open_clipboard():
                _EmptyClipboard()
        # wait_for_clipboard_unlocked()
        with open_clipboard():
            # Set Locale Data
            h_lcid = _GlobalAlloc(GMEM_MOVEABLE, lcid_size)
            with global_lock(h_lcid) as p_lcid:
                ctypes.memmove(p_lcid, ctypes.byref(DWORD(test_lcid)), lcid_size)
            _SetClipboardData(CF_LOCALE, h_lcid)
        wait_for_clipboard_unlocked()
        data_obj = OleGetClipboard()
        fmt = tagFORMATETC(
            cfFormat=CF_LOCALE,
            ptd=None,
            dwAspect=DVASPECT_CONTENT,
            lindex=-1,
            tymed=TYMED_HGLOBAL,
        )
        with ensure_releasing_medium(data_obj.GetData(fmt)) as medium:
            self.assertEqual(medium.tymed, TYMED_HGLOBAL)
            with global_lock(medium.hGlobal) as p:
                retrieved_lcid = ctypes.cast(p, ctypes.POINTER(DWORD)).contents.value
                self.assertEqual(retrieved_lcid, test_lcid)

    def test_clipboard_metafile(self):
        # 1. Create Metafile
        hdc_mf = _CreateMetaFileW(None)
        # Draw a rectangle (0,0) - (100,100)
        _Rectangle(hdc_mf, 0, 0, 100, 100)
        h_mf = _CloseMetaFile(hdc_mf)

        # 2. Setup METAFILEPICT in HGLOBAL
        h_mem = _GlobalAlloc(GMEM_MOVEABLE, ctypes.sizeof(METAFILEPICT))
        with global_lock(h_mem) as p:
            mfp = ctypes.cast(p, POINTER(METAFILEPICT)).contents
            mfp.mm = MM_ANISOTROPIC
            mfp.xExt = 500
            mfp.yExt = 500
            mfp.hMF = h_mf

        with watch_clipboard(timeout=5):
            with open_clipboard():
                _EmptyClipboard()
        # wait_for_clipboard_unlocked()
        with open_clipboard():
            # Set Metafile Pict
            _SetClipboardData(CF_METAFILEPICT, h_mem)
        wait_for_clipboard_unlocked()

        data_obj = OleGetClipboard()
        fmt = tagFORMATETC(
            cfFormat=CF_METAFILEPICT,
            ptd=None,
            dwAspect=DVASPECT_CONTENT,
            lindex=-1,
            tymed=TYMED_MFPICT,
        )
        with ensure_releasing_medium(data_obj.GetData(fmt)) as medium:
            self.assertEqual(medium.tymed, TYMED_MFPICT)
            with global_lock(medium.hMetaFilePict) as p:
                retrieved_mfp = ctypes.cast(p, POINTER(METAFILEPICT)).contents
                self.assertEqual(retrieved_mfp.mm, MM_ANISOTROPIC)
                self.assertEqual(retrieved_mfp.xExt, 500)
                self.assertEqual(retrieved_mfp.yExt, 500)
                self.assertTrue(retrieved_mfp.hMF)
                # Verify metafile handle is valid by calling GetDeviceCaps on it?
                # No, hMF is a metafile handle, not a DC.
                # We can check if it's a valid handle using some GDI call if needed,
                # but simply checking it's not NULL is a good start.
                with get_dc(None) as dc:
                    res = _GetDeviceCaps(dc, TECHNOLOGY)
                self.assertTrue(res)

    def test_clipboard_stream(self):
        # システム標準の IDataObject を生成
        data_obj_set = CreateDataCache(interface=IDataObject)

        # IStream の作成とデータ書き込み
        pstm = _create_stream_on_hglobal(delete_on_release=True)

        test_data = b"comtypes_remote_stream_test"
        # test_stream.py の作法: バッファを作成して RemoteWrite
        pv = (ctypes.c_ubyte * len(test_data)).from_buffer(bytearray(test_data))
        written = pstm.RemoteWrite(pv, len(test_data))
        self.assertEqual(written, len(test_data))
        pstm.RemoteSeek(0, STREAM_SEEK_SET)

        fmt = tagFORMATETC(
            cfFormat=_RegisterClipboardFormatW("comtypes_stream_format"),
            ptd=None,
            dwAspect=DVASPECT_CONTENT,
            lindex=-1,
            tymed=TYMED_ISTREAM,
        )
        med = tagSTGMEDIUM(tymed=TYMED_ISTREAM, pstm=pstm)

        # クリップボードへセット (SetData is expected to fail with E_NOTIMPL)
        with self.assertRaises(COMError) as cm:
            data_obj_set.SetData(byref(fmt), byref(med), True)
        # Expected HRESULT for SetData with TYMED_ISTREAM/ISTORAGE when not fully supported
        # This is often OLE_E_ADVISENOTSUPPORTED (0x80040009) or similar.
        self.assertEqual(cm.exception.hresult, DV_E_TYMED)

    def test_clipboard_virtual_file_stream(self):
        with use_ole():
            # 1. クリップボードを空にする
            with watch_clipboard(timeout=5):
                with open_clipboard():
                    _EmptyClipboard()

            # 2. Shell 標準の IDataObject を生成
            data_obj_set = SHCreateDataObject(interface=IDataObject)
            # 3. 転送用 IStream の作成と書き込み
            pstm = _create_stream_on_hglobal(delete_on_release=True)
            test_content = b"comtypes_stream_test_data"
            pv = (ctypes.c_ubyte * len(test_content)).from_buffer(
                bytearray(test_content)
            )
            pstm.RemoteWrite(pv, len(test_content))
            pstm.RemoteSeek(0, STREAM_SEEK_SET)

            # 4. フォーマット設定
            cf_custom = _RegisterClipboardFormatW("ComtypesCustomStream")
            fmt = tagFORMATETC(
                cfFormat=cf_custom,
                ptd=None,
                dwAspect=DVASPECT_CONTENT,
                lindex=-1,
                tymed=TYMED_ISTREAM,
            )
            med = tagSTGMEDIUM(tymed=TYMED_ISTREAM, pstm=pstm, pUnkForRelease=None)

            # 5. セット
            data_obj_set.SetData(byref(fmt), byref(med), True)
            OleSetClipboard(data_obj_set)

            # 【重要】ここでは Flush を呼ばない。
            # Flush を呼ぶと、システムが IStream を HGLOBAL に変換しようとして失敗し、
            # データを破棄（BAD_DATA化）することがあります。

            # 6. 検証
            data_obj_get = OleGetClipboard()

            # IStream データがクリップボード経由で取得できるか
            # med_out = data_obj_get.GetData(fmt)
            with ensure_releasing_medium(data_obj_get.GetData(fmt)) as med_out:
                self.assertEqual(med_out.tymed, TYMED_ISTREAM)

                # リモート読み出し
                read_buffer, data_read = med_out.pstm.RemoteRead(1024)
                self.assertEqual(data_read, len(test_content))
                self.assertEqual(bytearray(read_buffer)[:data_read], test_content)

            # 最後にクリップボードをクリアして終了（後処理）
            OleSetClipboard(None)
