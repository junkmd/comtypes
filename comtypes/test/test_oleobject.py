import contextlib
import unittest
import winreg
from _ctypes import COMError
from ctypes import HRESULT, POINTER, OleDLL, byref, c_void_p, create_unicode_buffer
from ctypes.wintypes import BOOL, DWORD, LONG, SIZEL, UINT
from ctypes.wintypes import LPCWSTR as PCWSTR
from ctypes.wintypes import LPWSTR as PWSTR
from typing import TYPE_CHECKING, Optional

import comtypes.client
from comtypes import GUID, COMObject, IUnknown, hresult
from comtypes.dataobject import (
    ADVF_PRIMEFIRST,
    CF_UNICODETEXT,
    TYMED_HGLOBAL,
    TYMED_ISTREAM,
    IAdviseSink,
    IDataObject,
    IEnumSTATDATA,
    tagFORMATETC,
    tagSTATDATA,
    tagSTGMEDIUM,
)
from comtypes.monikers import CreateBindCtx, CreateFileMoniker, IMoniker
from comtypes.oleobject import (
    MF_ENABLED,
    OLECLOSE_NOSAVE,
    OLECLOSE_SAVEIFDIRTY,
    OLECONTF_EMBEDDINGS,
    OLEGETMONIKER_FORCEASSIGN,
    OLEGETMONIKER_ONLYIFTHERE,
    OLEIVERB_HIDE,
    OLEIVERB_INPLACEACTIVATE,
    OLEIVERB_PRIMARY,
    OLEIVERB_PROPERTIES,
    OLEIVERB_SHOW,
    OLEIVERB_UIACTIVATE,
    OLEOBJ_E_NOVERBS,
    OLEVERBATTRIB_ONCONTAINERMENU,
    OLEWHICHMK_OBJFULL,
    USERCLASSTYPE_FULL,
    CreateOleAdviseHolder,
    IEnumOLEVERB,
    IEnumUnknown,
    IOleClientSite,
    IOleContainer,
    IOleObject,
    IParseDisplayName,
    OleRegEnumVerbs,
)
from comtypes.shelllink import ITEMIDLIST
from comtypes.viewobject import DVASPECT_CONTENT, tagLOGPALETTE

if TYPE_CHECKING:
    from ctypes import _Pointer

comtypes.client.GetModule("inked.dll")
with contextlib.redirect_stdout(None):  # supress warnings
    comtypes.client.GetModule("mshtml.tlb")
import comtypes.gen.INKEDLib as inkedlib
import comtypes.gen.MSHTML as mshtml

# OLE specific HRESULTs not defined in comtypes.hresult
MK_E_UNAVAILABLE = -2147221021  # Moniker cannot be bound
MK_E_SYNTAX = -2147221020  # Invalid syntax for display name

# Standard OLE parameters and values
LINDEX_IGNORE = -1
# Specific verb IDs for 'Package' and 'MSHTML' objects
OLEIVERB_RENAME = 1  # Custom verb for Packager.exe objects

# Palette constants
PALETTE_VERSION = 0x300  # Required version field for tagLOGPALETTE

# DLL imports for OLE helper functions
_ole32 = OleDLL("ole32")
_OleRun = _ole32.OleRun  # Transitions an OLE object to the running state
_OleRun.argtypes = [POINTER(IUnknown)]

_OleGetClipboard = _ole32.OleGetClipboard
_OleGetClipboard.argtypes = [POINTER(POINTER(IDataObject))]

_ReleaseStgMedium = _ole32.ReleaseStgMedium
_ReleaseStgMedium.argtypes = [POINTER(tagSTGMEDIUM)]


def OleGetClipboard() -> IDataObject:
    """Retrieves the IDataObject from the system clipboard via OleGetClipboard."""
    ppv = POINTER(IDataObject)()
    _OleGetClipboard(byref(ppv))
    return ppv  # type: ignore


PCIDLIST_ABSOLUTE = POINTER(ITEMIDLIST)
PCUITEMID_CHILD_ARRAY = POINTER(POINTER(ITEMIDLIST))

_shell32 = OleDLL("shell32")
_SHCreateDataObject = _shell32.SHCreateDataObject  # Shell-specific data object creation
_SHCreateDataObject.restype = HRESULT
_SHCreateDataObject.argtypes = [
    PCIDLIST_ABSOLUTE,  # pidlFolder
    UINT,  # cidl
    PCUITEMID_CHILD_ARRAY,  # apidl
    POINTER(IDataObject),  # pdtInner (can be NULL)
    POINTER(GUID),  # riid
    POINTER(POINTER(IDataObject)),  # ppv
]


_SHGetDesktopFolder = _shell32.SHGetDesktopFolder
_SHGetDesktopFolder.argtypes = [POINTER(POINTER(IUnknown))]
_SHGetDesktopFolder.restype = HRESULT


def SHGetDesktopFolder() -> IUnknown:
    """Retrieves the IUnknown of the desktop folder for shell-related OLE tests."""
    ppv = POINTER(IUnknown)()
    _SHGetDesktopFolder(byref(ppv))
    return ppv  # type: ignore


def SHCreateDataObject(
    pidlFolder: Optional["_Pointer[ITEMIDLIST]"],
    cidl: int,
    apidl: Optional["_Pointer[_Pointer[ITEMIDLIST]]"],
    pdtInner: Optional["_Pointer[IDataObject]"],
) -> IDataObject:
    """Helper to call SHCreateDataObject and return IDataObject for OLE tests."""
    pdata_obj = POINTER(IDataObject)()
    _SHCreateDataObject(
        pidlFolder,
        UINT(cidl),
        apidl,
        pdtInner,
        byref(IDataObject._iid_),
        byref(pdata_obj),
    )
    return pdata_obj  # type: ignore


_OleIsRunning = _ole32.OleIsRunning
_OleIsRunning.argtypes = [POINTER(IUnknown)]
_OleIsRunning.restype = BOOL

comtypes.client.GetModule("inked.dll")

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


_CoGetTreatAsClass = _ole32.CoGetTreatAsClass
_CoGetTreatAsClass.argtypes = [POINTER(GUID), POINTER(GUID)]


def CoGetTreatAsClass(clsid_old: GUID) -> GUID:
    clsid_new = GUID()
    _CoGetTreatAsClass(byref(clsid_old), byref(clsid_new))
    return clsid_new


class AdviseSink(COMObject):
    """Simple IAdviseSink implementation for verifying advisory callbacks and connection management."""

    _com_interfaces_ = [IAdviseSink]

    def __init__(self):
        super().__init__()
        self.event_names = []

    def OnDataChange(
        self,
        pformatetc: POINTER(tagFORMATETC),
        pstgmed: POINTER(tagSTGMEDIUM),
    ) -> HRESULT:
        self.event_names.append("OnDataChange")
        return hresult.S_OK

    def OnViewChange(self, dwAspect: DWORD, lindex: LONG) -> HRESULT:
        self.event_names.append("OnViewChange")
        return hresult.S_OK

    def OnRename(self, pmk: POINTER(IMoniker)) -> HRESULT:
        self.event_names.append("OnRename")
        return hresult.S_OK

    def OnSave(self) -> HRESULT:
        self.event_names.append("OnSave")
        return hresult.S_OK

    def OnClose(self) -> HRESULT:
        self.event_names.append("OnClose")
        return hresult.S_OK


class MockEnumSTATDATA(COMObject):
    _com_interfaces_ = [IEnumSTATDATA]

    def __init__(self, data, enum_list):
        super().__init__()
        self.data = data
        self.index = 0
        self.enum_list = enum_list

    def IEnumSTATDATA_Next(self, this, celt, rgelt, pceltFetched):
        fetched = 0
        while fetched < celt and self.index < len(self.data):
            item = self.data[self.index]
            rgelt[fetched] = item
            if item.pAdvSink:
                item.pAdvSink.AddRef()
            self.index += 1
            fetched += 1
        if pceltFetched:
            pceltFetched[0] = fetched
        return hresult.S_OK if fetched == celt else hresult.S_FALSE

    def IEnumSTATDATA_Skip(self, this, celt):
        self.index += celt
        if self.index > len(self.data):
            self.index = len(self.data)
            return hresult.S_FALSE
        return hresult.S_OK

    def IEnumSTATDATA_Reset(self, this):
        self.index = 0
        return hresult.S_OK

    def IEnumSTATDATA_Clone(self, this, ppenum):
        clone = MockEnumSTATDATA(self.data, self.enum_list)
        clone.index = self.index
        self.enum_list.append(clone)
        ppenum[0] = clone.QueryInterface(IEnumSTATDATA)
        return hresult.S_OK


class MockOleObject(COMObject):
    _com_interfaces_ = [IOleObject]

    def __init__(self):
        super().__init__()
        self.connections = {}
        self.next_conn = 1
        self._enums = []

    def IOleObject_SetClientSite(self, this, pClientSite):
        return hresult.S_OK

    def IOleObject_GetClientSite(self, this, ppClientSite):
        return hresult.E_NOTIMPL

    def IOleObject_SetHostNames(self, this, szContainerApp, szContainerObj):
        return hresult.S_OK

    def IOleObject_Close(self, this, dwSaveOption):
        return hresult.S_OK

    def IOleObject_SetMoniker(self, this, dwWhichMoniker, pmk):
        return hresult.E_NOTIMPL

    def IOleObject_GetMoniker(self, this, dwAssign, dwWhichMoniker, ppmk):
        return hresult.E_NOTIMPL

    def IOleObject_InitFromData(self, this, pDataObject, fCreation, dwReserved):
        return hresult.E_NOTIMPL

    def IOleObject_GetClipboardData(self, this, dwReserved, ppDataObject):
        return hresult.E_NOTIMPL

    def IOleObject_DoVerb(
        self, this, iVerb, lpmsg, pActiveSite, lindex, hwndParent, lprcPosRect
    ):
        return hresult.S_OK

    def IOleObject_EnumVerbs(self, this, ppEnumOleVerb):
        return hresult.E_NOTIMPL

    def IOleObject_Update(self, this):
        return hresult.S_OK

    def IOleObject_IsUpToDate(self, this):
        return hresult.S_OK

    def IOleObject_GetUserClassID(self, this, pClsid):
        return hresult.E_NOTIMPL

    def IOleObject_GetUserType(self, this, dwFormOfType, pszUserType):
        return hresult.E_NOTIMPL

    def IOleObject_SetExtent(self, this, dwDrawAspect, psizel):
        return hresult.S_OK

    def IOleObject_GetExtent(self, this, dwDrawAspect, psizel):
        return hresult.E_NOTIMPL

    def IOleObject_Advise(self, this, pAdvSink, pdwConnection):
        conn = self.next_conn
        self.next_conn += 1
        # 参照カウントを維持するために QI する
        sink = pAdvSink.QueryInterface(IAdviseSink)
        self.connections[conn] = sink
        pdwConnection[0] = conn
        return hresult.S_OK

    def IOleObject_Unadvise(self, this, dwConnection):
        if dwConnection in self.connections:
            del self.connections[dwConnection]
            return hresult.S_OK
        return hresult.E_INVALIDARG

    def IOleObject_EnumAdvise(self, this, ppenumAdvise):
        if not ppenumAdvise:
            return hresult.E_POINTER
        if not self.connections:
            ppenumAdvise[0] = None
            return hresult.S_OK
        data = []
        for conn, sink in self.connections.items():
            sd = tagSTATDATA(
                formatetc=tagFORMATETC(),
                advf=0,
                pAdvSink=sink,
                dwConnection=conn,
            )
            data.append(sd)
        enum = MockEnumSTATDATA(data, self._enums)
        self._enums.append(enum)
        # QueryInterface は AddRef する。
        # 呼び出し側に所有権を渡すため、Release せずにポインタを渡す。
        ppenumAdvise[0] = enum.QueryInterface(IEnumSTATDATA)
        return hresult.S_OK

    def IOleObject_GetMiscStatus(self, this, dwAspect, pdwStatus):
        return hresult.E_NOTIMPL

    def IOleObject_SetColorScheme(self, this, pLogpal):
        return hresult.S_OK


class Test_IEnumSTATDATA(unittest.TestCase):
    def test_iterator(self):
        # We test IEnumSTATDATA using IDataObject::EnumDAdvise from InkEdit.
        # This provides a real enumerator with at least one connection.
        ole_obj = comtypes.client.CreateObject(inkedlib.InkEdit, interface=IOleObject)
        data_obj = ole_obj.QueryInterface(IDataObject)
        sink = AdviseSink().QueryInterface(IAdviseSink)
        fmt = tagFORMATETC(
            cfFormat=CF_UNICODETEXT,
            dwAspect=DVASPECT_CONTENT,
            lindex=LINDEX_IGNORE,
            tymed=TYMED_HGLOBAL,
        )
        with self.assertRaises(COMError) as cm:
            data_obj.EnumDAdvise()
        self.assertEqual(cm.exception.hresult, hresult.E_FAIL)
        # Establish a connection to ensure the enumerator is not empty.
        conn = data_obj.DAdvise(fmt, 0, sink)
        enum = data_obj.EnumDAdvise()
        (stat,) = [s for s in enum]
        self.assertEqual(stat.formatetc.cfFormat, fmt.cfFormat)
        self.assertEqual(stat.formatetc.dwAspect, fmt.dwAspect)
        self.assertEqual(stat.formatetc.lindex, fmt.lindex)
        self.assertEqual(stat.formatetc.tymed, fmt.tymed)
        self.assertEqual(stat.advf, 0)
        self.assertEqual(stat.pAdvSink, sink)
        self.assertEqual(stat.dwConnection, conn)
        self.assertEqual(enum[0].dwConnection, conn)
        # Verify that the enumerator can be cloned.
        clone = enum.Clone()
        self.assertIsInstance(clone, IEnumSTATDATA)
        data_obj.DUnadvise(conn)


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


class Test_IEnumUnknown(unittest.TestCase):
    def test_iterator_clone(self):
        # IEnumUnknown is tested using IOleContainer::EnumObjects from an HTML document.
        doc = comtypes.client.CreateObject("htmlfile")
        doc2 = doc.QueryInterface(mshtml.IHTMLDocument2)
        doc2.write("<html><body><iframe src='about:blank'></iframe></body></html>")
        doc2.close()
        container = doc.QueryInterface(IOleContainer)
        enum = container.EnumObjects(OLECONTF_EMBEDDINGS)
        self.assertEqual(
            [i.QueryInterface(mshtml.IHTMLElement).tagName.lower() for i in enum],
            ["iframe"],
        )
        clone = enum.Clone()
        self.assertIsInstance(clone, IEnumUnknown)
        self.assertEqual(
            clone[0].QueryInterface(mshtml.IHTMLElement).tagName.lower(), "iframe"
        )


class Test_IParseDisplayName(unittest.TestCase):
    def test_failure(self):
        # Verify ParseDisplayName handling for invalid input.
        pdn = comtypes.client.CreateObject("htmlfile", interface=IParseDisplayName)
        bctx = CreateBindCtx()
        with self.assertRaises(COMError) as cm:
            pdn.ParseDisplayName(bctx, "name")
        self.assertEqual(cm.exception.hresult, hresult.E_NOTIMPL)

    def test_success(self):
        # Paint.Picture provides a success path for ParseDisplayName.
        pdn = comtypes.client.CreateObject("Paint.Picture", interface=IParseDisplayName)
        bctx = CreateBindCtx()
        name = "testing"
        eaten, mon = pdn.ParseDisplayName(bctx, name)
        self.assertEqual(len(name), eaten)
        self.assertEqual(mon.GetDisplayName(bctx, None), rf"\{name}")


class Test_IOleContainer(unittest.TestCase):
    def test_EnumObjects(self):
        # Verify object enumeration within an OLE container.
        content = "<html><body><iframe src='about:blank'></iframe></body></html>"
        doc = comtypes.client.CreateObject("htmlfile")
        doc2 = doc.QueryInterface(mshtml.IHTMLDocument2)
        doc2.write(content)
        doc2.close()
        container = doc.QueryInterface(IOleContainer)
        enum = container.EnumObjects(OLECONTF_EMBEDDINGS)
        self.assertEqual(
            ["iframe"],
            [i.QueryInterface(mshtml.IHTMLElement).tagName.lower() for i in enum],
        )

    def test_LockContainer(self):
        # IOleContainer::LockContainer keeps the container running.
        doc = comtypes.client.CreateObject("htmlfile")
        container = doc.QueryInterface(IOleContainer)
        # S_OK is expected.
        container.LockContainer(True)
        # Verify that it doesn't crash and we can still use it.
        self.assertTrue(container.EnumObjects(OLECONTF_EMBEDDINGS))
        container.LockContainer(False)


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


class Test_IOleObject(unittest.TestCase):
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

    def test_GetUserClassID(self):
        # IOleObject::GetUserClassID retrieves the CLSID of the object.
        # InkEdit is used as it's a standard COM control (inked.dll) with a known CLSID.
        ole_obj = comtypes.client.CreateObject(inkedlib.InkEdit, interface=IOleObject)
        clsid = ole_obj.GetUserClassID()
        # We assert that the returned CLSID matches the registered CLSID of the component.
        self.assertEqual(clsid, inkedlib.InkEdit._reg_clsid_)

    def test_GetUserType(self):
        # IOleObject::GetUserType provides a user-presentable string for the object's type.
        ole_obj = comtypes.client.CreateObject(inkedlib.InkEdit, interface=IOleObject)
        # USERCLASSTYPE_FULL typically returns the name seen in 'Insert Object' dialogs.
        user_type = ole_obj.GetUserType(USERCLASSTYPE_FULL)
        self.assertIn("InkEdit", user_type)

    def test_GetMiscStatus(self):
        # IOleObject::GetMiscStatus retrieves status bits describing the object's capabilities.
        ole_obj = comtypes.client.CreateObject(inkedlib.InkEdit, interface=IOleObject)
        # DVASPECT_CONTENT represents the standard display aspect.
        status = ole_obj.GetMiscStatus(DVASPECT_CONTENT)
        self.assertIsInstance(status, int)

    def test_EnumVerbs(self):
        # IOleObject::EnumVerbs returns an enumerator for supported actions.
        # MSHTML provides a standard set of OLE verbs.
        ole_obj = comtypes.client.CreateObject("htmlfile", interface=IOleObject)
        enum = ole_obj.EnumVerbs()
        supported_verbs = {v.lVerb for v in enum}
        # These are the standard OLE verbs expected for a well-behaved OLE object.
        expected_verbs = {
            OLEIVERB_PRIMARY,
            OLEIVERB_RENAME,
            OLEIVERB_INPLACEACTIVATE,
            OLEIVERB_UIACTIVATE,
            OLEIVERB_HIDE,
            OLEIVERB_SHOW,
            OLEIVERB_PROPERTIES,
        }
        self.assertEqual(supported_verbs, expected_verbs)
        self.assertIn(enum[0].lVerb, expected_verbs)

    def test_DoVerb(self):
        # IOleObject::DoVerb triggers a specific action on the object.
        # We verify it by checking if it can be called successfully with standard verbs.
        ole_obj = comtypes.client.CreateObject(inkedlib.InkEdit, interface=IOleObject)
        # Some verbs might fail if the object is not in a specific state,
        # but OLEIVERB_HIDE is generally safe and returns S_OK.
        ole_obj.DoVerb(OLEIVERB_HIDE, None, None, LINDEX_IGNORE, None, None)

    def test_Advise_Unadvise(self):
        # Verify that htmlfile supports advisory connections and sends OnRename.
        sink_obj = AdviseSink()
        sink = sink_obj.QueryInterface(IAdviseSink)
        ole_obj = comtypes.client.CreateObject("htmlfile", interface=IOleObject)
        _OleRun(ole_obj)
        conn = ole_obj.Advise(sink)
        # Trigger OnRename by setting a moniker.
        mon = CreateFileMoniker("rename_test.html")
        # SetMonikerのテストを兼ねる
        ole_obj.SetMoniker(OLEWHICHMK_OBJFULL, mon)
        comtypes.client.PumpEvents(0.1)
        self.assertIn("OnRename", sink_obj.event_names)
        ole_obj.Unadvise(conn)

    def test_Advise_OnClose_Paint(self):
        # Verify that Paint.Picture sends OnClose when the object is closed.
        sink_obj = AdviseSink()
        sink = sink_obj.QueryInterface(IAdviseSink)
        ole_obj = comtypes.client.CreateObject("Paint.Picture", interface=IOleObject)
        ole_obj.Advise(sink)
        ole_obj.Close(OLECLOSE_NOSAVE)
        comtypes.client.PumpEvents(0.1)
        self.assertIn("OnClose", sink_obj.event_names)

    def test_Advise_Unadvise_InkEdit(self):
        # Verify that InkEdit supports advisory connections and sends OnSave.
        sink_obj = AdviseSink()
        sink = sink_obj.QueryInterface(IAdviseSink)
        ink_edit = comtypes.client.CreateObject(
            inkedlib.InkEdit, interface=inkedlib.IInkEdit
        )
        ole_obj = ink_edit.QueryInterface(IOleObject)
        conn = ole_obj.Advise(sink)
        self.assertGreater(conn, 0)
        # Trigger OnSave by modifying content and closing with SAVEIFDIRTY.
        ink_edit.Text = "Modified Content"
        ole_obj.Close(OLECLOSE_SAVEIFDIRTY)
        comtypes.client.PumpEvents(0.1)
        self.assertIn("OnSave", sink_obj.event_names)

    def test_EnumAdvise_htmlfile(self):
        # Verify enumeration of advisory connections on htmlfile.
        ole_obj = comtypes.client.CreateObject("htmlfile", interface=IOleObject)
        # Success path: MSHTML returns S_OK and NULL when no connections are active.
        enum = ole_obj.EnumAdvise()
        self.assertFalse(enum)

        # MSHTML returns E_NOTIMPL if connections actually exist.
        sink = AdviseSink().QueryInterface(IAdviseSink)
        conn = ole_obj.Advise(sink)
        with self.assertRaises(COMError) as cm:
            ole_obj.EnumAdvise()
        self.assertEqual(cm.exception.hresult, hresult.E_NOTIMPL)
        ole_obj.Unadvise(conn)

    def test_EnumAdvise_Package(self):
        # Package returns E_NOTIMPL for EnumAdvise.
        ole_obj = comtypes.client.CreateObject("Package", interface=IOleObject)
        sink = AdviseSink().QueryInterface(IAdviseSink)
        conn = ole_obj.Advise(sink)
        # Check if Package supports EnumAdvise.
        with self.assertRaises(COMError) as cm:
            ole_obj.EnumAdvise()
        self.assertEqual(cm.exception.hresult, hresult.E_NOTIMPL)
        ole_obj.Unadvise(conn)

    def test_EnumAdvise_paint(self):
        # Verify that Paint.Picture does not support advisory connection enumeration.
        ole_obj = comtypes.client.CreateObject("Paint.Picture", interface=IOleObject)
        sink = AdviseSink().QueryInterface(IAdviseSink)
        conn = ole_obj.Advise(sink)
        # Paint.Picture returns E_NOTIMPL for EnumAdvise even if connections exist.
        with self.assertRaises(COMError) as cm:
            ole_obj.EnumAdvise()
        self.assertEqual(cm.exception.hresult, hresult.E_NOTIMPL)
        ole_obj.Unadvise(conn)

    def test_EnumAdvise_InkEdit(self):
        # InkEdit returns E_FAIL for EnumAdvise.
        ole_obj = comtypes.client.CreateObject(inkedlib.InkEdit, interface=IOleObject)
        with self.assertRaises(COMError) as cm:
            ole_obj.EnumAdvise()
        self.assertEqual(cm.exception.hresult, hresult.E_FAIL)

    def test_EnumAdvise_OleAdviseHolder(self):
        # Standard OLE Advise Holder (IOleAdviseHolder) returns E_NOTIMPL for EnumAdvise.
        # This explains why most objects delegating to it also return E_NOTIMPL.
        holder = CreateOleAdviseHolder()
        sink = AdviseSink().QueryInterface(IAdviseSink)
        conn = holder.Advise(sink)
        with self.assertRaises(COMError) as cm:
            holder.EnumAdvise()
        self.assertEqual(cm.exception.hresult, hresult.E_NOTIMPL)
        holder.Unadvise(conn)

    def test_EnumVerbs_Package(self):
        # Verify that the Package object provides an enumerator for its verbs.
        ole_obj = comtypes.client.CreateObject("Package", interface=IOleObject)
        enum = ole_obj.EnumVerbs()
        self.assertIsInstance(enum, IEnumOLEVERB)
        verbs = list(enum)
        self.assertGreater(len(verbs), 0)
        # The primary verb should be present.
        verb_ids = {v.lVerb for v in verbs}
        self.assertIn(OLEIVERB_PRIMARY, verb_ids)

    def test_GetClipboardData_htmlfile(self):
        # MSHTML typically does not implement GetClipboardData through IOleObject.
        ole_obj = comtypes.client.CreateObject("htmlfile", interface=IOleObject)
        with self.assertRaises(COMError) as cm:
            ole_obj.GetClipboardData(0)
        self.assertEqual(cm.exception.hresult, hresult.E_NOTIMPL)

    def test_GetClipboardData_InkEdit(self):
        # InkEdit also does not implement GetClipboardData.
        ole_obj = comtypes.client.CreateObject(inkedlib.InkEdit, interface=IOleObject)
        with self.assertRaises(COMError) as cm:
            ole_obj.GetClipboardData(0)
        self.assertEqual(cm.exception.hresult, hresult.E_NOTIMPL)

    def test_GetClipboardData_shell(self):
        # Data objects from shell32 do not support the IOleObject interface.
        data_obj_from_shell = SHCreateDataObject(None, 0, None, None)
        with self.assertRaises(COMError) as cm:
            data_obj_from_shell.QueryInterface(IOleObject)
        self.assertEqual(cm.exception.hresult, hresult.E_NOINTERFACE)

    def test_IsUpToDate_Update(self):
        # Verify Update and IsUpToDate logic for multiple OLE objects.
        # htmlfile (MSHTML)
        doc = comtypes.client.CreateObject("htmlfile")
        ole_obj = doc.QueryInterface(IOleObject)
        _OleRun(ole_obj)
        self.assertEqual(ole_obj.IsUpToDate(), hresult.S_OK)
        ole_obj.Update()
        self.assertEqual(ole_obj.IsUpToDate(), hresult.S_OK)

        # Package (Packager.exe)
        # This object might behave differently when modified.
        pkg = comtypes.client.CreateObject("Package", interface=IOleObject)
        _OleRun(pkg)
        # Initially OK.
        self.assertEqual(pkg.IsUpToDate(), hresult.S_OK)
        pkg.Update()
        self.assertEqual(pkg.IsUpToDate(), hresult.S_OK)

        # InkEdit
        ink_edit = comtypes.client.CreateObject(
            inkedlib.InkEdit, interface=inkedlib.IInkEdit
        )
        ole_ink = ink_edit.QueryInterface(IOleObject)
        self.assertEqual(ole_ink.IsUpToDate(), hresult.S_OK)
        ink_edit.Text = "Modified"
        # For an embedded object like InkEdit, IsUpToDate often remains S_OK
        # as it doesn't have an external link to be out-of-sync with.
        self.assertEqual(ole_ink.IsUpToDate(), hresult.S_OK)
        ole_ink.Update()
        self.assertEqual(ole_ink.IsUpToDate(), hresult.S_OK)

    def test_Advise_OnDataChange_InkEdit(self):
        # Verify that InkEdit sends OnDataChange when its content is modified.
        # While IOleObject::Advise handles rename/save/close,
        # IDataObject::DAdvise handles data changes which are also state changes.
        sink_obj = AdviseSink()
        sink = sink_obj.QueryInterface(IAdviseSink)
        ink_edit = comtypes.client.CreateObject(
            inkedlib.InkEdit, interface=inkedlib.IInkEdit
        )
        data_obj = ink_edit.QueryInterface(IDataObject)

        fmt = tagFORMATETC(
            cfFormat=CF_UNICODETEXT,
            dwAspect=DVASPECT_CONTENT,
            lindex=LINDEX_IGNORE,
            tymed=TYMED_HGLOBAL,
        )

        # ADVF_PRIMEFIRST requests an immediate notification with current data.
        conn = data_obj.DAdvise(fmt, ADVF_PRIMEFIRST, sink)
        # Setting Text should trigger OnDataChange.
        ink_edit.Text = "New Data Trigger"
        comtypes.client.PumpEvents(0.2)
        self.assertIn("OnDataChange", sink_obj.event_names)
        data_obj.DUnadvise(conn)

    def test_Close(self):
        # Verify that closing an OLE object works correctly.
        # We don't use the scoped manager here to test the Close method explicitly.
        ink_edit = comtypes.client.CreateObject(
            inkedlib.InkEdit, interface=inkedlib.IInkEdit
        )
        ole_obj = ink_edit.QueryInterface(IOleObject)
        ole_obj.Close(OLECLOSE_NOSAVE)

    def test_SetHostNames(self):
        # SetHostNames provides context to the object for window titles and application names.
        ole_obj = comtypes.client.CreateObject(inkedlib.InkEdit, interface=IOleObject)
        container_app = "MyContainerApp"
        container_obj = "MyContainerObj"
        ole_obj.SetHostNames(container_app, container_obj)
        # While SetHostNames often has no directly queryable side effect via IOleObject,
        # it is expected to succeed and leave the object in a functional state.
        self.assertEqual(ole_obj.GetUserClassID(), inkedlib.InkEdit._reg_clsid_)
        # Test with Package object.
        pkg = comtypes.client.CreateObject("Package", interface=IOleObject)
        container_app = "PackagerContainer"
        container_obj = "PackagerObject"
        self.assertEqual(
            CoGetTreatAsClass(pkg.GetUserClassID()), GUID.from_progid("Package")
        )
        pkg.SetHostNames(container_app, container_obj)
        # Verify that we can still query the CLSID after SetHostNames.
        self.assertEqual(
            CoGetTreatAsClass(pkg.GetUserClassID()), GUID.from_progid("Package")
        )

    def test_SetClientSite(self):
        # IOleObject::SetClientSite allows associating a container site with the object.
        fired_events = []

        class ClientSite(COMObject):
            _com_interfaces_ = [IOleClientSite]

            def SaveObject(self):
                fired_events.append("SaveObject")
                return hresult.S_OK

            def GetMoniker(self, dwAssign, dwWhichMoniker):
                return hresult.E_NOTIMPL

            def GetContainer(self):
                return hresult.E_NOTIMPL

            def ShowObject(self):
                return hresult.S_OK

            def OnShowWindow(self, fShow):
                return hresult.S_OK

            def RequestNewObjectLayout(self):
                return hresult.S_OK

        site = ClientSite().QueryInterface(IOleClientSite)
        ink_edit = comtypes.client.CreateObject(
            inkedlib.InkEdit, interface=inkedlib.IInkEdit
        )
        ole_obj = ink_edit.QueryInterface(IOleObject)
        # For an un-embedded object, this typically returns E_FAIL.
        with self.assertRaises(COMError) as cm:
            ole_obj.GetClientSite()
        self.assertEqual(cm.exception.hresult, hresult.E_FAIL)
        ole_obj.SetClientSite(site)
        # Verify that GetClientSite returns the site we just set.
        self.assertIsInstance(ole_obj.GetClientSite(), IOleClientSite)
        # Trigger SaveObject by modifying content and closing with SAVEIFDIRTY.
        ink_edit.Text = "Modified to trigger SaveObject"
        ole_obj.Close(OLECLOSE_SAVEIFDIRTY)
        comtypes.client.PumpEvents(0.05)
        self.assertEqual(["SaveObject"], fired_events)

    def test_GetMoniker_SetMoniker_htmlfile(self):
        # Test moniker handling for htmlfile.
        doc = comtypes.client.CreateObject("htmlfile")
        _OleRun(doc)  # Ensure it's running
        ole_obj = doc.QueryInterface(IOleObject)
        mk = CreateFileMoniker("test.html")
        ole_obj.SetMoniker(OLEWHICHMK_OBJFULL, mk)
        # Standalone MSHTML typically cannot provide its own full moniker, returning MK_E_UNAVAILABLE.
        with self.assertRaises(COMError) as cm:
            ole_obj.GetMoniker(OLEGETMONIKER_ONLYIFTHERE, OLEWHICHMK_OBJFULL)
        self.assertEqual(cm.exception.hresult, MK_E_UNAVAILABLE)

    def test_GetMoniker_success_htmlfile(self):
        # IOleObject::GetMoniker success path: htmlfile delegates to its client site.
        ole_obj = comtypes.client.CreateObject("htmlfile", interface=IOleObject)

        class MySite(COMObject):
            _com_interfaces_ = [IOleClientSite]

            def GetMoniker(self, dwAssign, dwWhichMoniker):
                return CreateFileMoniker("success.txt")

            def SaveObject(self):
                return hresult.S_OK

            def GetContainer(self):
                return hresult.E_NOTIMPL

            def ShowObject(self):
                return hresult.S_OK

            def OnShowWindow(self, fShow):
                return hresult.S_OK

            def RequestNewObjectLayout(self):
                return hresult.S_OK

        site = MySite().QueryInterface(IOleClientSite)
        ole_obj.SetClientSite(site)
        # GetMoniker should now succeed by calling back to our mock site.
        mon = ole_obj.GetMoniker(OLEGETMONIKER_ONLYIFTHERE, OLEWHICHMK_OBJFULL)
        pbc = CreateBindCtx()
        self.assertIn("success.txt", mon.GetDisplayName(pbc, None))

    def test_GetMoniker_FORCEASSIGN_htmlfile(self):
        # Test forced moniker assignment failure on htmlfile.
        ole_obj = comtypes.client.CreateObject("htmlfile", interface=IOleObject)
        mk = CreateFileMoniker("test.html")
        ole_obj.SetMoniker(OLEWHICHMK_OBJFULL, mk)
        # MSHTML often does not support forcing a moniker assignment.
        with self.assertRaises(COMError) as cm:
            ole_obj.GetMoniker(OLEGETMONIKER_FORCEASSIGN, OLEWHICHMK_OBJFULL)
        self.assertIn(cm.exception.hresult, (MK_E_UNAVAILABLE, hresult.E_NOTIMPL))

    def test_GetMoniker_SetMoniker_InkEdit(self):
        # InkEdit generally does not support monikers as it's typically embedded without external identity.
        ole_obj = comtypes.client.CreateObject(inkedlib.InkEdit, interface=IOleObject)
        mk = CreateFileMoniker("test.txt")
        # SetMoniker is expected to return E_NOTIMPL.
        with self.assertRaises(COMError) as cm:
            ole_obj.SetMoniker(OLEWHICHMK_OBJFULL, mk)
        self.assertEqual(cm.exception.hresult, hresult.E_NOTIMPL)

        # GetMoniker is also expected to return E_NOTIMPL.
        with self.assertRaises(COMError) as cm:
            ole_obj.GetMoniker(OLEGETMONIKER_ONLYIFTHERE, OLEWHICHMK_OBJFULL)
        self.assertEqual(cm.exception.hresult, hresult.E_NOTIMPL)

    def test_InitFromData_htmlfile(self):
        # MSHTML supports initialization from a data object.
        # We demonstrate content transfer by initializing one htmlfile from another.
        src_doc = comtypes.client.CreateObject(
            "htmlfile", interface=mshtml.IHTMLDocument2
        )
        src_doc.write("<html><body>initfromdata_test</body></html>")
        src_doc.close()
        src_data_obj = src_doc.QueryInterface(IDataObject)

        dest_doc = comtypes.client.CreateObject(
            "htmlfile", interface=mshtml.IHTMLDocument2
        )
        dest_ole_obj = dest_doc.QueryInterface(IOleObject)
        dest_data_obj = dest_doc.QueryInterface(IDataObject)

        # Before initialization, the document exists in an uninitialized state.
        # Calling InitFromData transfers the content/state from the source data object.
        dest_ole_obj.InitFromData(src_data_obj, True, 0)

        # Verification of state:
        # 1. Check if the destination data object still supports expected formats.
        # MSHTML usually supports CF_UNICODETEXT via TYMED_ISTREAM.
        fmt = tagFORMATETC(
            cfFormat=CF_UNICODETEXT,
            dwAspect=DVASPECT_CONTENT,
            lindex=LINDEX_IGNORE,
            tymed=TYMED_ISTREAM,
        )
        # S_OK (0) indicates the format is supported.
        self.assertEqual(dest_data_obj.QueryGetData(fmt), hresult.S_OK)

        # 2. Verify we can re-initialize or clear the object by passing None.
        dest_ole_obj.InitFromData(None, True, 0)
        self.assertEqual(dest_data_obj.QueryGetData(fmt), hresult.S_OK)

    def test_InitFromData_InkEdit(self):
        # InkEdit does not support InitFromData.
        data_obj = OleGetClipboard()
        ole_obj = comtypes.client.CreateObject(inkedlib.InkEdit, interface=IOleObject)
        with self.assertRaises(COMError) as cm:
            ole_obj.InitFromData(data_obj, False, 0)
        self.assertEqual(cm.exception.hresult, hresult.E_NOTIMPL)

    def test_SetColorScheme_paint(self):
        # Verify if Paint.Picture supports SetColorScheme.
        ole_obj = comtypes.client.CreateObject("Paint.Picture", interface=IOleObject)
        lp = tagLOGPALETTE(palVersion=PALETTE_VERSION, palNumEntries=0)
        # SetColorScheme is almost universally unimplemented (E_NOTIMPL) in modern
        # OLE components which prefer system colors or theme-based styling.
        with self.assertRaises(COMError) as cm:
            ole_obj.SetColorScheme(lp)
        self.assertEqual(cm.exception.hresult, hresult.E_NOTIMPL)

    def test_SetColorScheme_htmlfile(self):
        # MSHTML typically does not implement color scheme management, returning E_NOTIMPL.
        # This is expected behavior for modern OLE objects that rely on system colors.
        ole_obj = comtypes.client.CreateObject("htmlfile", interface=IOleObject)
        lp = tagLOGPALETTE(palVersion=PALETTE_VERSION, palNumEntries=0)
        with self.assertRaises(COMError) as cm:
            ole_obj.SetColorScheme(lp)
        self.assertEqual(cm.exception.hresult, hresult.E_NOTIMPL)

    def test_SetColorScheme_InkEdit(self):
        # InkEdit returns E_NOTIMPL for color scheme changes.
        ole_obj = comtypes.client.CreateObject(inkedlib.InkEdit, interface=IOleObject)
        lp = tagLOGPALETTE(palVersion=PALETTE_VERSION, palNumEntries=0)
        with self.assertRaises(COMError) as cm:
            ole_obj.SetColorScheme(lp)
        self.assertEqual(cm.exception.hresult, hresult.E_NOTIMPL)

    def test_SetColorScheme_OrgPlus(self):
        # OrgPlusWOPX.4 is a standard component that supports SetColorScheme.
        ole_obj = comtypes.client.CreateObject("OrgPlusWOPX.4", interface=IOleObject)
        lp = tagLOGPALETTE(palVersion=PALETTE_VERSION, palNumEntries=0)
        # S_OK is expected.
        ole_obj.SetColorScheme(lp)

    def test_SetColorScheme_Shell(self):
        # Shell.Explorer is used here to verify a success path for SetColorScheme.
        # It is one of the few standard components that returns S_OK for this method.
        ole_obj = comtypes.client.CreateObject("Shell.Explorer", interface=IOleObject)
        lp = tagLOGPALETTE(palVersion=PALETTE_VERSION, palNumEntries=0)
        ole_obj.SetColorScheme(lp)

    def test_GetExtent_SetExtent(self):
        # Verify extent management (physical size in HIMETRIC units).
        ole_obj = comtypes.client.CreateObject(inkedlib.InkEdit, interface=IOleObject)
        size = ole_obj.GetExtent(DVASPECT_CONTENT)
        SIZE_INCREMENT = 100
        new_size = SIZEL(size.cx + SIZE_INCREMENT, size.cy + SIZE_INCREMENT)
        ole_obj.SetExtent(DVASPECT_CONTENT, new_size)
        updated_size = ole_obj.GetExtent(DVASPECT_CONTENT)
        # Verify that the extent was actually updated.
        self.assertEqual(updated_size.cx, new_size.cx)
        self.assertEqual(updated_size.cy, new_size.cy)

    def test_GetClipboardData(self):
        # Packager objects provide a working success path for GetClipboardData.
        ole_obj = comtypes.client.CreateObject("Package", interface=IOleObject)
        _OleRun(ole_obj)
        data_obj = ole_obj.GetClipboardData(0)
        self.assertIsInstance(data_obj, IDataObject)
        # Verify that the data object has formats available for retrieval.
        # Package object usually supports "Object Descriptor" or similar.
        # We verify it has formats available.
        # Note: We avoid calling GetData on Package as it can trigger access violations
        # depending on the internal state of Packager.exe and the specific format requested.
        DATADIR_GET = 1
        enum = data_obj.EnumFormatEtc(DATADIR_GET)
        formats = [f.cfFormat for f in enum]
        self.assertGreater(len(formats), 0)

    def test_EnumAdvise(self):
        # IOleObject::EnumAdvise の正常系を検証するため、モックオブジェクトを使用する。
        # 標準的な OLE オブジェクトの多くは E_NOTIMPL を返すが、
        # インターフェース定義が正しく機能することを実証する。
        mock_obj = MockOleObject()
        ole_obj = mock_obj.QueryInterface(IOleObject)
        # 接続がない状態では S_OK かつ NULL を返す
        enum = ole_obj.EnumAdvise()
        self.assertFalse(enum)

        # 接続を追加
        sink_obj = AdviseSink()
        sink = sink_obj.QueryInterface(IAdviseSink)
        conn = ole_obj.Advise(sink)
        self.assertGreater(conn, 0)

        # 接続がある状態でエニュメレータを取得
        enum = ole_obj.EnumAdvise()
        self.assertTrue(enum)
        stats = list(enum)
        self.assertEqual(len(stats), 1)
        self.assertEqual(stats[0].dwConnection, conn)
        self.assertEqual(hash(stats[0].pAdvSink), hash(sink))

        # 接続を解除
        ole_obj.Unadvise(conn)
        # 接続がなくなると再度 NULL を返す（モックの実装に準拠）
        enum = ole_obj.EnumAdvise()
        self.assertFalse(enum)


class Test_IOleAdviseHolder(unittest.TestCase):
    def test_SendOn_methods(self):
        # IOleAdviseHolder manages advisory connections and can broadcast notifications.
        holder = CreateOleAdviseHolder()
        sink_obj = AdviseSink()
        sink = sink_obj.QueryInterface(IAdviseSink)
        conn = holder.Advise(sink)
        self.assertGreater(conn, 0)

        # Test SendOnRename
        mk = CreateFileMoniker("test.txt")
        holder.SendOnRename(mk)
        self.assertIn("OnRename", sink_obj.event_names)

        # Test SendOnSave
        holder.SendOnSave()
        self.assertIn("OnSave", sink_obj.event_names)

        # Test SendOnClose
        holder.SendOnClose()
        self.assertIn("OnClose", sink_obj.event_names)
        holder.Unadvise(conn)


if __name__ == "__main__":
    unittest.main()
