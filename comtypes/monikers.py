from ctypes import HRESULT, POINTER, c_int, c_ulong, c_wchar_p
from ctypes.wintypes import FILETIME
from typing import TYPE_CHECKING, NoReturn

from comtypes import COMMETHOD, GUID, IUnknown, tagBIND_OPTS2
from comtypes.persist import IPersistStream

if TYPE_CHECKING:
    from comtypes import hints


WSTRING = c_wchar_p


######################################################################


class IEnumString(IUnknown):
    _case_insensitive_ = True
    _iid_ = GUID("{00000101-0000-0000-C000-000000000046}")
    _idlflags_ = []

    # TODO: implement `__iter__`, `__next__` and `__getitem__`.
    # `IBindCtx::EnumObjectParam` does not return a pointer to this interface
    # when called from the client, so there are no use cases for this interface
    # with monikers.
    # If this interface is used in a different context in the future, it may
    # be considered to move the definition there.

    if TYPE_CHECKING:  # commembers

        def RemoteNext(
            self, celt: hints.Incomplete
        ) -> tuple[hints.Incomplete, hints.Incomplete]: ...
        def Skip(self, celt: hints.Incomplete) -> hints.Hresult: ...
        def Reset(self) -> hints.Hresult: ...
        def Clone(self) -> "IEnumString": ...


class IEnumMoniker(IUnknown):
    _case_insensitive_ = True
    _iid_ = GUID("{00000102-0000-0000-C000-000000000046}")
    _idlflags_ = []

    if TYPE_CHECKING:  # commembers

        def RemoteNext(
            self, celt: hints.Incomplete
        ) -> tuple["IMoniker", hints.Incomplete]: ...
        def Skip(self, celt: hints.Incomplete) -> hints.Hresult: ...
        def Reset(self) -> hints.Hresult: ...
        def Clone(self) -> "IEnumMoniker": ...

    def __iter__(self) -> "hints.Self":
        return self

    def __next__(self) -> "IMoniker":
        item, fetched = self.RemoteNext(1)
        if fetched:
            return item
        raise StopIteration

    def __getitem__(self, index: int) -> "IMoniker":
        self.Reset()
        self.Skip(index)
        item, fetched = self.RemoteNext(1)
        if fetched:
            return item
        raise IndexError(index)


class IRunningObjectTable(IUnknown):
    _case_insensitive_ = True
    _iid_ = GUID("{00000010-0000-0000-C000-000000000046}")
    _idlflags_ = []

    if TYPE_CHECKING:  # commembers

        def Register(
            self,
            grfFlags: hints.Incomplete,
            punkObject: hints.Incomplete,
            pmkObjectName: hints.Incomplete,
        ) -> hints.Incomplete: ...
        def Revoke(self, dwRegister: hints.Incomplete) -> hints.Hresult: ...
        def IsRunning(self, pmkObjectName: hints.Incomplete) -> hints.Hresult: ...
        def GetObject(self, pmkObjectName: hints.Incomplete) -> hints.Incomplete: ...
        def NoteChangeTime(
            self, dwRegister: hints.Incomplete, pfiletime: hints.Incomplete
        ) -> hints.Hresult: ...
        def GetTimeOfLastChange(
            self, pmkObjectName: hints.Incomplete
        ) -> hints.Incomplete: ...
        def EnumRunning(self) -> "IEnumMoniker": ...


class IBindCtx(IUnknown):
    _case_insensitive_ = True
    _iid_ = GUID("{0000000E-0000-0000-C000-000000000046}")
    _idlflags_ = []

    if TYPE_CHECKING:  # commembers

        def RegisterObjectBound(self, punk: hints.Incomplete) -> hints.Hresult: ...
        def RevokeObjectBound(self, punk: hints.Incomplete) -> hints.Hresult: ...
        def ReleaseBoundObjects(self) -> hints.Hresult: ...
        def RemoteSetBindOptions(
            self, pbindopts: hints.Incomplete
        ) -> hints.Hresult: ...
        def RemoteGetBindOptions(
            self, pbindopts: hints.Incomplete
        ) -> hints.Incomplete: ...
        def GetRunningObjectTable(self) -> "IRunningObjectTable": ...
        def RegisterObjectParam(
            self, pszKey: hints.Incomplete, punk: hints.Incomplete
        ) -> hints.Hresult: ...
        def GetObjectParam(self, pszKey: hints.Incomplete) -> hints.Incomplete: ...
        # In type libraries, this method is defined to return a pointer to `IEnumString`.
        # In the system implementation, this method is not implemented. Therefore,
        # calling this method results in a return value of E_NOTIMPL.
        # https://learn.microsoft.com/en-us/windows/win32/api/objidl/nf-objidl-ibindctx-enumobjectparam#notes-to-callers
        def EnumObjectParam(self) -> NoReturn: ...
        def RevokeObjectParam(self, pszKey: hints.Incomplete) -> hints.Hresult: ...


class IMoniker(IPersistStream):
    _case_insensitive_ = True
    _iid_ = GUID("{0000000F-0000-0000-C000-000000000046}")
    _idlflags_ = []

    if TYPE_CHECKING:  # commembers

        def RemoteBindToObject(
            self,
            pbc: hints.Incomplete,
            pmkToLeft: hints.Incomplete,
            riidResult: hints.Incomplete,
        ) -> hints.Incomplete: ...
        def RemoteBindToStorage(
            self,
            pbc: hints.Incomplete,
            pmkToLeft: hints.Incomplete,
            riid: hints.Incomplete,
        ) -> hints.Incomplete: ...
        def Reduce(
            self,
            pbc: hints.Incomplete,
            dwReduceHowFar: hints.Incomplete,
            ppmkToLeft: hints.Incomplete,
        ) -> tuple["IMoniker", "IMoniker"]: ...
        def ComposeWith(
            self, pmkRight: hints.Incomplete, fOnlyIfNotGeneric: hints.Incomplete
        ) -> "IMoniker": ...
        def Enum(self, fForward: hints.Incomplete) -> "IEnumMoniker": ...
        def IsEqual(self, pmkOtherMoniker: hints.Incomplete) -> hints.Hresult:
            """Determines whether this moniker is identical to the specified moniker.

            Returns S_OK to indicate that the two monikers are identical. Otherwise,
            returns S_FALSE.
            """
            ...

        def Hash(self) -> hints.Incomplete: ...
        def IsRunning(
            self,
            pbc: hints.Incomplete,
            pmkToLeft: hints.Incomplete,
            pmkNewlyRunning: hints.Incomplete,
        ) -> hints.Hresult:
            """Determines whether the object identified by this moniker is currently
            loaded and running.

            Returns S_OK to indicate that the moniker is running.
            """
            ...

        def GetTimeOfLastChange(
            self, pbc: hints.Incomplete, pmkToLeft: hints.Incomplete
        ) -> hints.Incomplete: ...
        def Inverse(self) -> "IMoniker": ...
        def CommonPrefixWith(self, pmkOther: hints.Incomplete) -> "IMoniker": ...
        def RelativePathTo(self, pmkOther: hints.Incomplete) -> "IMoniker": ...
        def GetDisplayName(
            self, pbc: hints.Incomplete, pmkToLeft: hints.Incomplete
        ) -> hints.Incomplete: ...
        def ParseDisplayName(
            self,
            pbc: hints.Incomplete,
            pmkToLeft: hints.Incomplete,
            pszDisplayName: hints.Incomplete,
        ) -> tuple[hints.Incomplete, "IMoniker"]: ...
        def IsSystemMoniker(self) -> hints.Incomplete: ...


######################################################################


IEnumString._methods_ = [
    COMMETHOD(
        [],
        HRESULT,
        "RemoteNext",
        (["in"], c_ulong, "celt"),
        (["out"], POINTER(WSTRING), "rgelt"),
        (["out"], POINTER(c_ulong), "pceltFetched"),
    ),
    COMMETHOD([], HRESULT, "Skip", (["in"], c_ulong, "celt")),
    COMMETHOD([], HRESULT, "Reset"),
    COMMETHOD([], HRESULT, "Clone", (["out"], POINTER(POINTER(IEnumString)), "ppenum")),
]

IEnumMoniker._methods_ = [
    COMMETHOD(
        [],
        HRESULT,
        "RemoteNext",
        (["in"], c_ulong, "celt"),
        (["out"], POINTER(POINTER(IMoniker)), "rgelt"),
        (["out"], POINTER(c_ulong), "pceltFetched"),
    ),
    COMMETHOD([], HRESULT, "Skip", (["in"], c_ulong, "celt")),
    COMMETHOD([], HRESULT, "Reset"),
    COMMETHOD(
        [], HRESULT, "Clone", (["out"], POINTER(POINTER(IEnumMoniker)), "ppenum")
    ),
]

IRunningObjectTable._methods_ = [
    COMMETHOD(
        [],
        HRESULT,
        "Register",
        (["in"], c_ulong, "grfFlags"),
        (["in"], POINTER(IUnknown), "punkObject"),
        (["in"], POINTER(IMoniker), "pmkObjectName"),
        (["out"], POINTER(c_ulong), "pdwRegister"),
    ),
    COMMETHOD([], HRESULT, "Revoke", (["in"], c_ulong, "dwRegister")),
    COMMETHOD([], HRESULT, "IsRunning", (["in"], POINTER(IMoniker), "pmkObjectName")),
    COMMETHOD(
        [],
        HRESULT,
        "GetObject",
        (["in"], POINTER(IMoniker), "pmkObjectName"),
        (["out"], POINTER(POINTER(IUnknown)), "ppunkObject"),
    ),
    COMMETHOD(
        [],
        HRESULT,
        "NoteChangeTime",
        (["in"], c_ulong, "dwRegister"),
        (["in"], POINTER(FILETIME), "pfiletime"),
    ),
    COMMETHOD(
        [],
        HRESULT,
        "GetTimeOfLastChange",
        (["in"], POINTER(IMoniker), "pmkObjectName"),
        (["out"], POINTER(FILETIME), "pfiletime"),
    ),
    COMMETHOD(
        [],
        HRESULT,
        "EnumRunning",
        (["out"], POINTER(POINTER(IEnumMoniker)), "ppenumMoniker"),
    ),
]

IBindCtx._methods_ = [
    COMMETHOD([], HRESULT, "RegisterObjectBound", (["in"], POINTER(IUnknown), "punk")),
    COMMETHOD([], HRESULT, "RevokeObjectBound", (["in"], POINTER(IUnknown), "punk")),
    COMMETHOD([], HRESULT, "ReleaseBoundObjects"),
    COMMETHOD(
        [],
        HRESULT,
        "RemoteSetBindOptions",
        (["in"], POINTER(tagBIND_OPTS2), "pbindopts"),
    ),
    COMMETHOD(
        [],
        HRESULT,
        "RemoteGetBindOptions",
        (["in", "out"], POINTER(tagBIND_OPTS2), "pbindopts"),
    ),
    COMMETHOD(
        [],
        HRESULT,
        "GetRunningObjectTable",
        (["out"], POINTER(POINTER(IRunningObjectTable)), "pprot"),
    ),
    COMMETHOD(
        [],
        HRESULT,
        "RegisterObjectParam",
        (["in"], WSTRING, "pszKey"),
        (["in"], POINTER(IUnknown), "punk"),
    ),
    COMMETHOD(
        [],
        HRESULT,
        "GetObjectParam",
        (["in"], WSTRING, "pszKey"),
        (["out"], POINTER(POINTER(IUnknown)), "ppunk"),
    ),
    COMMETHOD(
        [],
        HRESULT,
        "EnumObjectParam",
        (["out"], POINTER(POINTER(IEnumString)), "ppenum"),
    ),
    COMMETHOD([], HRESULT, "RevokeObjectParam", (["in"], WSTRING, "pszKey")),
]

IMoniker._methods_ = [
    COMMETHOD(
        [],
        HRESULT,
        "RemoteBindToObject",
        (["in"], POINTER(IBindCtx), "pbc"),
        (["in"], POINTER(IMoniker), "pmkToLeft"),
        (["in"], POINTER(GUID), "riidResult"),
        (["out"], POINTER(POINTER(IUnknown)), "ppvResult"),
    ),
    COMMETHOD(
        [],
        HRESULT,
        "RemoteBindToStorage",
        (["in"], POINTER(IBindCtx), "pbc"),
        (["in"], POINTER(IMoniker), "pmkToLeft"),
        (["in"], POINTER(GUID), "riid"),
        (["out"], POINTER(POINTER(IUnknown)), "ppvObj"),
    ),
    COMMETHOD(
        [],
        HRESULT,
        "Reduce",
        (["in"], POINTER(IBindCtx), "pbc"),
        (["in"], c_ulong, "dwReduceHowFar"),
        (["in", "out"], POINTER(POINTER(IMoniker)), "ppmkToLeft"),
        (["out"], POINTER(POINTER(IMoniker)), "ppmkReduced"),
    ),
    COMMETHOD(
        [],
        HRESULT,
        "ComposeWith",
        (["in"], POINTER(IMoniker), "pmkRight"),
        (["in"], c_int, "fOnlyIfNotGeneric"),
        (["out"], POINTER(POINTER(IMoniker)), "ppmkComposite"),
    ),
    COMMETHOD(
        [],
        HRESULT,
        "Enum",
        (["in"], c_int, "fForward"),
        (["out"], POINTER(POINTER(IEnumMoniker)), "ppenumMoniker"),
    ),
    COMMETHOD([], HRESULT, "IsEqual", (["in"], POINTER(IMoniker), "pmkOtherMoniker")),
    COMMETHOD([], HRESULT, "Hash", (["out"], POINTER(c_ulong), "pdwHash")),
    COMMETHOD(
        [],
        HRESULT,
        "IsRunning",
        (["in"], POINTER(IBindCtx), "pbc"),
        (["in"], POINTER(IMoniker), "pmkToLeft"),
        (["in"], POINTER(IMoniker), "pmkNewlyRunning"),
    ),
    COMMETHOD(
        [],
        HRESULT,
        "GetTimeOfLastChange",
        (["in"], POINTER(IBindCtx), "pbc"),
        (["in"], POINTER(IMoniker), "pmkToLeft"),
        (["out"], POINTER(FILETIME), "pfiletime"),
    ),
    COMMETHOD([], HRESULT, "Inverse", (["out"], POINTER(POINTER(IMoniker)), "ppmk")),
    COMMETHOD(
        [],
        HRESULT,
        "CommonPrefixWith",
        (["in"], POINTER(IMoniker), "pmkOther"),
        (["out"], POINTER(POINTER(IMoniker)), "ppmkPrefix"),
    ),
    COMMETHOD(
        [],
        HRESULT,
        "RelativePathTo",
        (["in"], POINTER(IMoniker), "pmkOther"),
        (["out"], POINTER(POINTER(IMoniker)), "ppmkRelPath"),
    ),
    COMMETHOD(
        [],
        HRESULT,
        "GetDisplayName",
        (["in"], POINTER(IBindCtx), "pbc"),
        (["in"], POINTER(IMoniker), "pmkToLeft"),
        (["out"], POINTER(WSTRING), "ppszDisplayName"),
    ),
    COMMETHOD(
        [],
        HRESULT,
        "ParseDisplayName",
        (["in"], POINTER(IBindCtx), "pbc"),
        (["in"], POINTER(IMoniker), "pmkToLeft"),
        (["in"], WSTRING, "pszDisplayName"),
        (["out"], POINTER(c_ulong), "pchEaten"),
        (["out"], POINTER(POINTER(IMoniker)), "ppmkOut"),
    ),
    COMMETHOD([], HRESULT, "IsSystemMoniker", (["out"], POINTER(c_ulong), "pdwMksys")),
]


######################################################################


# fmt: off
__known_symbols__ = [
    'IEnumString', 'IEnumMoniker', 'IRunningObjectTable', 'IBindCtx', 'IMoniker',
]
# fmt: on
