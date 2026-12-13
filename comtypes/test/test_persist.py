import tempfile
import unittest as ut
from _ctypes import COMError
from ctypes import HRESULT, POINTER, OleDLL, byref
from ctypes.wintypes import BOOL, HGLOBAL
from pathlib import Path

from comtypes import GUID, CoCreateInstance, IPersist, hresult, persist, shelllink
from comtypes.automation import VARIANT
from comtypes.stream import IStream
from comtypes.test.find_memleak import find_memleak

CLSID_ShellLink = GUID("{00021401-0000-0000-C000-000000000046}")
STGC_DEFAULT = 0
STREAM_SEEK_SET = 0


_ole32 = OleDLL("ole32")

_CreateStreamOnHGlobal = _ole32.CreateStreamOnHGlobal
_CreateStreamOnHGlobal.argtypes = [HGLOBAL, BOOL, POINTER(POINTER(IStream))]
_CreateStreamOnHGlobal.restype = HRESULT


def _create_stream() -> IStream:
    # Create an IStream
    stream = POINTER(IStream)()  # type: ignore
    _CreateStreamOnHGlobal(None, True, byref(stream))
    return stream  # type: ignore


class Test_IPersist(ut.TestCase):
    def test_GetClassID(self):
        p = CoCreateInstance(CLSID_ShellLink).QueryInterface(IPersist)
        self.assertEqual(p.GetClassID(), CLSID_ShellLink)


class Test_IPersistFile(ut.TestCase):
    def setUp(self):
        td = tempfile.TemporaryDirectory()
        self.addCleanup(td.cleanup)
        self.tmp_dir = Path(td.name)

    def _create_pf(self) -> persist.IPersistFile:
        return CoCreateInstance(CLSID_ShellLink).QueryInterface(persist.IPersistFile)

    def test_load(self):
        pf = self._create_pf()
        tgt_file = (self.tmp_dir / "tgt.txt").resolve()
        tgt_file.touch()
        pf.Load(str(tgt_file), persist.STGM_DIRECT)
        self.assertEqual(pf.GetCurFile(), str(tgt_file))

    def test_get_cur_file_does_not_leak(self):
        tgt_file = (self.tmp_dir / "tgt.txt").resolve()
        tgt_file.touch()

        def get_cur_file():
            pf = self._create_pf()
            pf.Load(str(tgt_file), persist.STGM_DIRECT)
            return pf.GetCurFile()

        self.assertEqual(get_cur_file(), str(tgt_file))
        leaked = find_memleak(get_cur_file, (10, 10), target="mallocspy")
        self.assertFalse(leaked, f"Leaks {leaked} bytes")

    def test_save(self):
        pf = self._create_pf()
        tgt_file = self.tmp_dir / "tgt.txt"
        self.assertFalse(tgt_file.exists())
        pf.Save(str(tgt_file), True)
        self.assertEqual(pf.GetCurFile(), str(tgt_file))
        self.assertTrue(tgt_file.exists())


class Test_DictPropertyBag(ut.TestCase):
    def create_itf_ptr(self) -> persist.IPropertyBag:
        # Create a DictPropertyBag instance with some initial values
        impl = persist.DictPropertyBag(Key1="value1", Key2=123, Key3=True)
        # Get the IPropertyBag interface pointer
        itf = impl.QueryInterface(persist.IPropertyBag)
        return itf

    def test_read_existing_properties(self):
        itf = self.create_itf_ptr()
        self.assertEqual(itf.Read("Key1", VARIANT(), None), "value1")
        self.assertEqual(itf.Read("Key2", VARIANT(), None), 123)
        self.assertEqual(itf.Read("Key3", VARIANT(), None), True)

    def test_write_new_property(self):
        itf = self.create_itf_ptr()
        itf.Write("Key4", "new_value")
        self.assertEqual(itf.Read("Key4", VARIANT(), None), "new_value")

    def test_update_existing_property(self):
        itf = self.create_itf_ptr()
        itf.Write("Key1", "updated_value")
        self.assertEqual(itf.Read("Key1", VARIANT(), None), "updated_value")

    def test_read_non_existent_property(self):
        itf = self.create_itf_ptr()
        with self.assertRaises(COMError) as cm:
            itf.Read("NonExistentProp", VARIANT(), None)
        self.assertEqual(cm.exception.hresult, hresult.E_INVALIDARG)


class Test_IPersistStream(ut.TestCase):
    def test_shelllink(self):
        sl1 = CoCreateInstance(CLSID_ShellLink, interface=shelllink.IShellLinkW)
        mark = "Persistence Test Mark"
        sl1.SetDescription(mark)
        ps1 = sl1.QueryInterface(persist.IPersistStream)
        stm = _create_stream()
        ps1.Save(stm, True)
        del ps1, sl1
        # Load into new ShellLink.
        stm.RemoteSeek(0, STREAM_SEEK_SET)
        sl2 = CoCreateInstance(CLSID_ShellLink, interface=shelllink.IShellLinkW)
        # Verify the initial description.
        self.assertEqual(sl2.GetDescription(), "")
        ps2 = sl2.QueryInterface(persist.IPersistStream)
        ps2.Load(stm)
        # Verify the 'mark' is restored.
        self.assertEqual(sl2.GetDescription(), mark)
