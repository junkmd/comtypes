import unittest
import winreg
from _ctypes import COMError
from ctypes import HRESULT, POINTER, OleDLL, c_void_p, create_unicode_buffer
from ctypes.wintypes import LPCWSTR as PCWSTR
from ctypes.wintypes import LPWSTR as PWSTR
from ctypes.wintypes import UINT

import comtypes.client
from comtypes import GUID, COMObject, hresult
from comtypes.oleobject import (
    MF_ENABLED,
    OLEIVERB_PRIMARY,
    OLEOBJ_E_NOVERBS,
    OLEVERBATTRIB_ONCONTAINERMENU,
    IEnumOLEVERB,
    IOleClientSite,
    IOleObject,
    OleRegEnumVerbs,
)

comtypes.client.GetModule("inked.dll")
import comtypes.gen.INKEDLib as inkedlib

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


def create_site_and_log() -> tuple[IOleClientSite, list]:
    called_methods = []

    class ClientSite(COMObject):
        _com_interfaces_ = [IOleClientSite]

        def SaveObject(self):
            called_methods.append(("SaveObject",))
            return hresult.E_NOTIMPL

        def GetMoniker(self, dwAssign, dwWhichMoniker):
            called_methods.append(("GetMoniker", dwAssign, dwWhichMoniker))
            return hresult.E_NOTIMPL

        def GetContainer(self):
            called_methods.append(("GetContainer",))
            return hresult.E_NOTIMPL

        def ShowObject(self):
            called_methods.append(("ShowObject",))
            return hresult.E_NOTIMPL

        def OnShowWindow(self, fShow):
            called_methods.append(("OnShowWindow", fShow))
            return hresult.E_NOTIMPL

        def RequestNewObjectLayout(self):
            called_methods.append(("RequestNewObjectLayout",))
            return hresult.E_NOTIMPL

    return ClientSite().QueryInterface(IOleClientSite), called_methods


class Test_OleObject(unittest.TestCase):
    def test_GetClientSite_SetClientSite(self):
        site, _ = create_site_and_log()
        ole_obj = comtypes.client.CreateObject(inkedlib.InkEdit, interface=IOleObject)
        # For an un-embedded object, this typically returns `E_FAIL`.
        with self.assertRaises(COMError) as cm:
            ole_obj.GetClientSite()
        self.assertEqual(cm.exception.hresult, hresult.E_FAIL)
        ole_obj.SetClientSite(site)
        # Verify that `GetClientSite` returns the site we just set.
        self.assertEqual(site, ole_obj.GetClientSite())
        comtypes.client.PumpEvents(0.05)


if __name__ == "__main__":
    unittest.main()
