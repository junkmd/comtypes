import unittest
import winreg
from ctypes import HRESULT, POINTER, OleDLL, c_void_p, create_unicode_buffer
from ctypes.wintypes import LPCWSTR as PCWSTR
from ctypes.wintypes import LPWSTR as PWSTR
from ctypes.wintypes import UINT

from comtypes import GUID, hresult
from comtypes.oleobject import (
    MF_ENABLED,
    OLEIVERB_PRIMARY,
    OLEOBJ_E_NOVERBS,
    OLEVERBATTRIB_ONCONTAINERMENU,
    IEnumOLEVERB,
    OleRegEnumVerbs,
)

_shlwapi = OleDLL("shlwapi")

_SHLoadIndirectString = _shlwapi.SHLoadIndirectString
_SHLoadIndirectString.argtypes = [
    PCWSTR,  # pszSource
    PWSTR,  # pszOutBuf
    UINT,  # cchOutBuf
    POINTER(c_void_p),  # ppvReserved
]
_SHLoadIndirectString.restype = HRESULT


def get_localized_verb_name(clsid: GUID, verb_id: int) -> str:
    reg_path = rf"CLSID\{clsid}\Verb\{verb_id}"
    with winreg.OpenKey(winreg.HKEY_CLASSES_ROOT, reg_path) as key:
        source_str, _ = winreg.QueryValueEx(key, "LocalizedString")
    out_buf = create_unicode_buffer(1024)
    _SHLoadIndirectString(source_str, out_buf, len(out_buf), None)
    return out_buf.value


class Test_IEnumOLEVERB(unittest.TestCase):
    def test_iterator(self):
        # `htmlfile` (`MSHTML`) is known to have no verbs in some environments.
        with self.assertRaises(OSError) as cm:
            OleRegEnumVerbs(GUID.from_progid("htmlfile"))
        self.assertEqual(cm.exception.winerror, OLEOBJ_E_NOVERBS)
        # `Paint.Picture` may raises error because modern Windows registry
        # structures for Paint exceed the fixed buffer size used by the older
        # `OleRegEnumVerbs` implementation.
        with self.assertRaises(OSError) as cm:
            OleRegEnumVerbs(GUID.from_progid("Paint.Picture"))
        self.assertEqual(cm.exception.winerror, hresult.E_NOT_SUFFICIENT_BUFFER)
        # `Packager.exe` is a reliable source for a non-empty verb list.
        CLSID_Package = GUID.from_progid("Package")
        enum = OleRegEnumVerbs(CLSID_Package)
        # Verify the iterator protocol by collecting all verbs.
        VERB_RENAME = 1
        expected_primary = (
            OLEIVERB_PRIMARY,
            get_localized_verb_name(CLSID_Package, OLEIVERB_PRIMARY),
            MF_ENABLED,
            OLEVERBATTRIB_ONCONTAINERMENU,
        )
        expected_rename = (
            VERB_RENAME,
            get_localized_verb_name(CLSID_Package, VERB_RENAME),
            MF_ENABLED,
            OLEVERBATTRIB_ONCONTAINERMENU,
        )
        self.assertEqual(
            {(o.lVerb, o.lpszVerbName, o.fuFlags, o.grfAttribs) for o in enum},
            {expected_primary, expected_rename},
        )
        clone = enum.Clone()
        self.assertIsInstance(clone, IEnumOLEVERB)
        self.assertEqual(
            {
                (o.lVerb, o.lpszVerbName, o.fuFlags, o.grfAttribs)
                for o in (clone[0], clone[1])
            },
            {expected_primary, expected_rename},
        )


if __name__ == "__main__":
    unittest.main()
