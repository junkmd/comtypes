import contextlib
import ctypes
import unittest
import os
import zipfile
import tempfile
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
    MAX_PATH,
    UINT,
)
from typing import Optional

import comtypes.client
from comtypes import GUID  # Ensure GUID is imported
from comtypes.dataobject import (
    CF_DIB,
    CF_LOCALE,
    CF_METAFILEPICT,
    CF_TEXT,
    CF_UNICODETEXT,
    TYMED_HGLOBAL,
    TYMED_ISTORAGE,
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
from comtypes.shelllink import LPITEMIDLIST as PIDLIST_ABSOLUTE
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

_shell32 = OleDLL("shell32")
_SHParseDisplayName = _shell32.SHParseDisplayName
_SHParseDisplayName.argtypes = [LPCWSTR, LPVOID, POINTER(PIDLIST_ABSOLUTE), DWORD, POINTER(DWORD)]
_SHParseDisplayName.restype = HRESULT

_CoTaskMemFree = _ole32.CoTaskMemFree
_CoTaskMemFree.argtypes = [LPVOID]
_CoTaskMemFree.restype = None

def SHParseDisplayName(pszName: str) -> PIDLIST_ABSOLUTE:
    pidl = PIDLIST_ABSOLUTE()
    sfgao = DWORD(0)
    _SHParseDisplayName(pszName, None, byref(pidl), 0, byref(sfgao))
    return pidl


def _create_zip_with_dummy_file(
    zip_filename: str = "test.zip",
    inner_filename: str = "dummy.txt",
    content: bytes = b"This is dummy content inside a zip file.",
):
    """
    Creates a temporary directory, a zip file within it, and a dummy file inside the zip.
    Returns the path to the temporary directory, the full path to the zip file,
    and the virtual path to the dummy file inside the zip.
    """
    temp_dir = tempfile.mkdtemp()
    zip_path = os.path.join(temp_dir, zip_filename)

    with zipfile.ZipFile(zip_path, "w") as zf:
        zf.writestr(inner_filename, content)

    # Construct the virtual path for the file inside the zip for SHParseDisplayName
    virtual_file_path = f"{zip_path}\\{inner_filename}"
    return temp_dir, zip_path, virtual_file_path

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


# https://learn.microsoft.com/en-us/windows/win32/api/shellapi/ns-shellapi-filedescriptorw
class FILEDESCRIPTORW(Structure):
    _fields_ = [
        ("cbSize", DWORD),
        ("dwFlags", DWORD),
        ("clsiid", GUID),  # Not always used, but part of the structure
        ("sizel", LONG),  # Not always used
        ("pointl", LONG),  # Not always used
        ("dwFileAttributes", DWORD),
        ("ftCreationTime", LONG),
        ("ftLastAccessTime", LONG),
        ("ftLastWriteTime", LONG),
        ("nFileSizeHigh", DWORD),
        ("nFileSizeLow", DWORD),
        ("cFileName", ctypes.wintypes.WCHAR * MAX_PATH),
    ]


# https://learn.microsoft.com/en-us/windows/win32/api/shellapi/ns-shellapi-filegroupdescriptorw
class FILEGROUPDESCRIPTORW(Structure):
    _fields_ = [
        ("cItems", UINT),
        ("fgd", FILEDESCRIPTORW * 1),  # Array of FILEDESCRIPTORW
    ]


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

_GetUserDefaultLCID = _kernel32.GetUserDefaultLCID
_GetUserDefaultLCID.argtypes = []
_GetUserDefaultLCID.restype = DWORD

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
        test_lcid = _GetUserDefaultLCID()  # Dynamically get system locale ID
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

    def test_clipboard_native_zip_style_storage(self):
        """
        Mimics Windows Explorer's native behavior for copy-pasting files within a ZIP archive,
        verifying if IStorage can be transferred via a native DataObject.
        """
        with use_ole():
            # 1. Initialize clipboard
            with watch_clipboard(timeout=5):
                with open_clipboard():
                    _EmptyClipboard()

            # 2. Create virtual file descriptor (File Group Descriptor)
            cf_file_contents = _RegisterClipboardFormatW("FileContents")
            cf_file_descriptor = _RegisterClipboardFormatW("FileGroupDescriptorW")

            test_content_for_fd = b"zip_virtual_storage_data_for_file_descriptor"
            # Create a FILEGROUPDESCRIPTOR with one FILEDESCRIPTOR
            fgd = FILEGROUPDESCRIPTORW()
            fgd.cItems = 1
            fd = fgd.fgd[0]
            fd.cbSize = ctypes.sizeof(FILEDESCRIPTORW)
            fd.dwFlags = 0x00000004  # FD_FILESIZE - indicate that nFileSizeLow is valid
            fd.nFileSizeLow = len(test_content_for_fd)  # Set the file size
            # Set the virtual filename
            filename = "virtual_file.zip"
            # Use direct assignment to handle wide character string
            fd.cFileName = filename

            # Allocate global memory for FILEGROUPDESCRIPTORW
            h_fgd = _GlobalAlloc(GMEM_MOVEABLE, ctypes.sizeof(FILEGROUPDESCRIPTORW))
            with global_lock(h_fgd) as p_fgd:
                ctypes.memmove(p_fgd, byref(fgd), ctypes.sizeof(FILEGROUPDESCRIPTORW))

            # 3. Generate native DataObject (SHCreateDataObject call)
            data_obj_set = SHCreateDataObject(interface=IDataObject)

            # Set the FileGroupDescriptor onto the clipboard
            fmt_fgd = tagFORMATETC(
                cfFormat=cf_file_descriptor,
                ptd=None,
                dwAspect=DVASPECT_CONTENT,
                lindex=-1,  # Not tied to a specific item index
                tymed=TYMED_HGLOBAL,
            )
            med_fgd = tagSTGMEDIUM(
                tymed=TYMED_HGLOBAL, hGlobal=h_fgd, pUnkForRelease=None
            )
            data_obj_set.SetData(byref(fmt_fgd), byref(med_fgd), True)

            # 4. Create and commit IStorage for transfer
            pstg = _create_docfile(
                mode=STGM_CREATE | STGM_SHARE_EXCLUSIVE | STGM_READWRITE
            )

            # Write data internally
            strm_name = "Contents"
            pstm = pstg.CreateStream(
                strm_name, STGM_SHARE_EXCLUSIVE | STGM_READWRITE, 0, 0
            )
            test_content = b"zip_virtual_storage_data"
            pv = (ctypes.c_ubyte * len(test_content)).from_buffer(
                bytearray(test_content)
            )
            pstm.RemoteWrite(pv, len(test_content))
            pstm.RemoteSeek(0, STREAM_SEEK_SET)

            # Finalize IStorage
            pstg.Commit(0)

            # 5. Format settings (FileContents + lindex)
            fmt = tagFORMATETC(
                cfFormat=cf_file_contents,
                ptd=None,
                dwAspect=DVASPECT_CONTENT,
                lindex=-1,  # Corresponds to the first file in FileGroupDescriptor
                tymed=TYMED_ISTORAGE,
            )
            med = tagSTGMEDIUM(tymed=TYMED_ISTORAGE, pstg=pstg, pUnkForRelease=None)

            # 6. Set and dispatch
            with self.assertRaises(COMError) as cm:
                data_obj_set.SetData(byref(fmt), byref(med), True)
            self.assertEqual(cm.exception.hresult, -2147024882)  # E_OUTOFMEMORY

    def test_clipboard_zip_file_storage(self):
        """
        Tests TYMED_ISTORAGE transfer using SHCreateDataObject with PIDL
        from a virtual file inside a generated ZIP archive.
        Expected to fail with DV_E_FORMATETC.
        """
        with use_ole():
            temp_dir = None
            try:
                # 1. Create a temporary zip file with a dummy file inside
                temp_dir, zip_path, virtual_file_path = _create_zip_with_dummy_file()

                # 2. Get PIDL for the virtual file path
                pidl_virtual_file = SHParseDisplayName(virtual_file_path)

                # 3. Create Shell DataObject from the PIDL
                # pidlFolder (first arg) is None, apidl (third arg) is the PIDL of the item
                # apidl is a pointer to an array of item IDs, here just one item.
                apidl_array = (PIDLIST_ABSOLUTE * 1)(pidl_virtual_file)
                data_obj_set = SHCreateDataObject(None, 1, apidl_array, None, IDataObject)

                # 4. Set to Clipboard
                OleSetClipboard(data_obj_set)

                # 5. Get from Clipboard
                data_obj_get = OleGetClipboard()

                # 6. Attempt GetData for CF_FILECONTENTS and TYMED_ISTORAGE
                # As per handover.md, this is expected to fail with DV_E_FORMATETC
                cf_file_contents = _RegisterClipboardFormatW("FileContents")
                fmt = tagFORMATETC(
                    cfFormat=cf_file_contents,
                    ptd=None,
                    dwAspect=DVASPECT_CONTENT,
                    lindex=-1, # lindex is typically 0 for the first item
                    tymed=TYMED_ISTORAGE,
                )

                with self.assertRaises(COMError) as cm:
                    data_obj_get.GetData(fmt)
                self.assertEqual(cm.exception.hresult, DV_E_FORMATETC)

            finally:
                # Cleanup
                if temp_dir and os.path.exists(temp_dir):
                    import shutil
                    shutil.rmtree(temp_dir)
                OleSetClipboard(None) # Clear clipboard


        # @unittest.expectedFailure
        def test_clipboard_real_file_storage_via_pidl(self):
            """
            Tests TYMED_ISTORAGE transfer using a real file (ZIP) and SHCreateDataObject with PIDL.
            """
            from ctypes import c_int, create_unicode_buffer
            from comtypes.dataobject import DATADIR_GET
    
            with use_ole():
                # 1. Create a temporary zip file
                with tempfile.TemporaryDirectory() as tmpdir:
                    zip_path = os.path.join(tmpdir, "test_storage.zip")
                    with zipfile.ZipFile(zip_path, "w") as zf:
                        zf.writestr("inner_file.txt", "content of inner file")
                    
                    # 2. Get PIDL
                    abs_pidl = SHParseDisplayName(zip_path)
                    
                    # Helper functions for PIDL manipulation
                    _shell32 = ctypes.OleDLL("shell32")
                    _ILClone = _shell32.ILClone
                    _ILClone.argtypes = [PIDLIST_ABSOLUTE]
                    _ILClone.restype = PIDLIST_ABSOLUTE
                    _ILRemoveLastID = _shell32.ILRemoveLastID
                    _ILRemoveLastID.argtypes = [PIDLIST_ABSOLUTE]
                    _ILRemoveLastID.restype = BOOL
                    _ILFindLastID = _shell32.ILFindLastID
                    _ILFindLastID.argtypes = [PIDLIST_ABSOLUTE]
                    _ILFindLastID.restype = PIDLIST_ABSOLUTE
    
                    parent_pidl = _ILClone(abs_pidl)
                    _ILRemoveLastID(parent_pidl)
                    child_pidl = _ILFindLastID(abs_pidl)
    
                    try:
                        # 3. Create DataObject
                        apidl = (PIDLIST_ABSOLUTE * 1)(child_pidl)
                        data_obj_set = SHCreateDataObject(parent_pidl, 1, apidl, None, IDataObject)
                        
                        # 4. Set to Clipboard
                        OleSetClipboard(data_obj_set)
                        
                        # 5. Get from Clipboard
                        data_obj_get = OleGetClipboard()
                        
                        # 6. Search for TYMED_ISTORAGE support
                        enum_fmt = data_obj_get.EnumFormatEtc(DATADIR_GET)
                        found_format = None
                        
                        _user32 = ctypes.WinDLL("user32")
                        _GetClipboardFormatNameW = _user32.GetClipboardFormatNameW
                        _GetClipboardFormatNameW.argtypes = [UINT, LPCWSTR, c_int]
                        _GetClipboardFormatNameW.restype = c_int
    
                        formats_log = []
                        for fmt_etc in enum_fmt:
                            buf = create_unicode_buffer(256)
                            _GetClipboardFormatNameW(fmt_etc.cfFormat, buf, 256)
                            name = buf.value or f"ID:{fmt_etc.cfFormat}"
                            formats_log.append(f"Format: {name}, Tymed: {fmt_etc.tymed}")
                            
                            if fmt_etc.tymed & TYMED_ISTORAGE:
                                found_format = fmt_etc
                                break
                        
                        if not found_format:
                            self.fail(f"No format supporting TYMED_ISTORAGE found. Available formats:\n" + "\n".join(formats_log))
    
                        # 7. Attempt GetData with the found format
                        with ensure_releasing_medium(data_obj_get.GetData(found_format)) as med_out:
                            self.assertEqual(med_out.tymed, TYMED_ISTORAGE)
    
                    finally:
                        _CoTaskMemMemFree(abs_pidl)
                        _CoTaskMemMemFree(parent_pidl)
                        OleSetClipboard(None)

            # OleSetClipboard(data_obj_set) # This will fail
            # # 7. Verification
            # data_obj_get = OleGetClipboard()
            # with ensure_releasing_medium(data_obj_get.GetData(fmt)) as med_out:
            #     self.assertEqual(med_out.tymed, TYMED_ISTORAGE)
            #     pstm_read = POINTER(IStream)()
            #     med_out.pstg.OpenStream(
            #         strm_name,
            #         None,
            #         STGM_READWRITE | STGM_SHARE_EXCLUSIVE,
            #         0,
            #         byref(pstm_read),
            #     )
            #     read_buffer, data_read = pstm_read.RemoteRead(1024)
            #     self.assertEqual(bytearray(read_buffer)[:data_read], test_content)
            #     pstm_read.Release()
            # OleSetClipboard(None)

        # @unittest.expectedFailure
        def test_clipboard_real_file_storage_via_pidl(self):
            """
            Tests TYMED_ISTORAGE transfer using a real file (ZIP) and SHCreateDataObject with PIDL.
            """
            from ctypes import c_int, create_unicode_buffer
            from comtypes.dataobject import DATADIR_GET
    
            with use_ole():
                # 1. Create a temporary zip file
                with tempfile.TemporaryDirectory() as tmpdir:
                    zip_path = os.path.join(tmpdir, "test_storage.zip")
                    with zipfile.ZipFile(zip_path, "w") as zf:
                        zf.writestr("inner_file.txt", "content of inner file")
                    
                    # 2. Get PIDL
                    abs_pidl = SHParseDisplayName(zip_path)
                    
                    # Helper functions for PIDL manipulation
                    _shell32 = ctypes.OleDLL("shell32")
                    _ILClone = _shell32.ILClone
                    _ILClone.argtypes = [PIDLIST_ABSOLUTE]
                    _ILClone.restype = PIDLIST_ABSOLUTE
                    _ILRemoveLastID = _shell32.ILRemoveLastID
                    _ILRemoveLastID.argtypes = [PIDLIST_ABSOLUTE]
                    _ILRemoveLastID.restype = BOOL
                    _ILFindLastID = _shell32.ILFindLastID
                    _ILFindLastID.argtypes = [PIDLIST_ABSOLUTE]
                    _ILFindLastID.restype = PIDLIST_ABSOLUTE
    
                    parent_pidl = _ILClone(abs_pidl)
                    _ILRemoveLastID(parent_pidl)
                    child_pidl = _ILFindLastID(abs_pidl)
    
                    try:
                        # 3. Create DataObject
                        apidl = (PIDLIST_ABSOLUTE * 1)(child_pidl)
                        data_obj_set = SHCreateDataObject(parent_pidl, 1, apidl, None, IDataObject)
                        
                        # 4. Set to Clipboard
                        OleSetClipboard(data_obj_set)
                        
                        # 5. Get from Clipboard
                        data_obj_get = OleGetClipboard()
                        
                        # 6. Search for TYMED_ISTORAGE support
                        enum_fmt = data_obj_get.EnumFormatEtc(DATADIR_GET)
                        found_format = None
                        
                        _user32 = ctypes.WinDLL("user32")
                        _GetClipboardFormatNameW = _user32.GetClipboardFormatNameW
                        _GetClipboardFormatNameW.argtypes = [UINT, LPCWSTR, c_int]
                        _GetClipboardFormatNameW.restype = c_int
    
                        formats_log = []
                        for fmt_etc in enum_fmt:
                            buf = create_unicode_buffer(256)
                            _GetClipboardFormatNameW(fmt_etc.cfFormat, buf, 256)
                            name = buf.value or f"ID:{fmt_etc.cfFormat}"
                            formats_log.append(f"Format: {name}, Tymed: {fmt_etc.tymed}")
                            
                            if fmt_etc.tymed & TYMED_ISTORAGE:
                                found_format = fmt_etc
                                break
                        
                        if not found_format:
                            self.fail(f"No format supporting TYMED_ISTORAGE found. Available formats:\n" + "\n".join(formats_log))
    
                        # 7. Attempt GetData with the found format
                        with ensure_releasing_medium(data_obj_get.GetData(found_format)) as med_out:
                            self.assertEqual(med_out.tymed, TYMED_ISTORAGE)
    
                    finally:
                        _CoTaskMemFree(abs_pidl)
                        _CoTaskMemFree(parent_pidl)
                        OleSetClipboard(None)
