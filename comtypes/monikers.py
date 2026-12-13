"""Opt-in static definitions for monikers and the Running Object Table.

These definitions are not registered as known symbols yet, so
generated modules keep their own classes; import from here
explicitly to use them.  Creation functions (`CreateFileMoniker`
and friends) are not part of this module yet: their public
signatures are still to be discussed.

Unlike the generated class, `IMoniker.GetDisplayName` frees the
callee's CoTaskMem allocation before returning the string.
"""

from ctypes import HRESULT, POINTER, byref, c_int, c_ulong, c_wchar_p
from ctypes.wintypes import FILETIME
from typing import TYPE_CHECKING, Optional

from comtypes import COMMETHOD, GUID, IUnknown, tagBIND_OPTS2
from comtypes.malloc import _CoTaskMemFree
from comtypes.persist import IPersistStream

if TYPE_CHECKING:
    from comtypes import hints  # type: ignore

__all__ = [
    "IBindCtx",
    "IEnumMoniker",
    "IEnumString",
    "IMoniker",
    "IRunningObjectTable",
    "MKSYS_ANTIMONIKER",
    "MKSYS_CLASSMONIKER",
    "MKSYS_FILEMONIKER",
    "MKSYS_GENERICCOMPOSITE",
    "MKSYS_ITEMMONIKER",
    "MKSYS_LUAMONIKER",
    "MKSYS_NONE",
    "MKSYS_OBJREFMONIKER",
    "MKSYS_POINTERMONIKER",
    "MKSYS_SESSIONMONIKER",
    "ROTFLAGS_ALLOWANYCLIENT",
    "ROTFLAGS_REGISTRATIONKEEPSALIVE",
]

# `IRunningObjectTable.Register` flags.
# https://learn.microsoft.com/en-us/windows/win32/api/objidl/ne-objidl-rotflags
ROTFLAGS_ALLOWANYCLIENT = 1
ROTFLAGS_REGISTRATIONKEEPSALIVE = 2

# `IMoniker.IsSystemMoniker` results.
# https://learn.microsoft.com/en-us/windows/win32/api/objidl/ne-objidl-mksys
MKSYS_NONE = 0
MKSYS_GENERICCOMPOSITE = 1
MKSYS_FILEMONIKER = 2
MKSYS_ANTIMONIKER = 3
MKSYS_ITEMMONIKER = 4
MKSYS_POINTERMONIKER = 5
MKSYS_CLASSMONIKER = 7
MKSYS_OBJREFMONIKER = 8
MKSYS_SESSIONMONIKER = 9
MKSYS_LUAMONIKER = 10

_WSTRING = c_wchar_p


class IEnumString(IUnknown):
    """Enumerates strings.

    https://learn.microsoft.com/en-us/windows/win32/api/objidl/nn-objidl-ienumstring
    """

    _iid_ = GUID("{00000101-0000-0000-C000-000000000046}")
    _idlflags_ = []

    # No iteration protocol: the only moniker-related producer,
    # `IBindCtx.EnumObjectParam`, is not implemented by the system
    # implementation and returns `E_NOTIMPL`, so there is no use
    # case to iterate over.  `RemoteNext` also hands back an array
    # of CoTaskMem strings the caller must free one by one, which
    # an iteration protocol would have to take over first.

    if TYPE_CHECKING:

        def RemoteNext(self, celt: int) -> tuple[str, int]: ...
        def Skip(self, celt: int) -> hints.Hresult: ...
        def Reset(self) -> hints.Hresult: ...
        def Clone(self) -> "IEnumString": ...


class IEnumMoniker(IUnknown):
    """Enumerates the components of a composite moniker or the ROT.

    https://learn.microsoft.com/en-us/windows/win32/api/objidl/nn-objidl-ienummoniker

    Iteration and indexing fetch one element at a time
    (`celt == 1`).  Calling `RemoteNext` with `celt > 1` returns
    only the first element through the generated out-parameter
    conversion, so it is outside the supported contract.
    """

    _iid_ = GUID("{00000102-0000-0000-C000-000000000046}")
    _idlflags_ = []

    if TYPE_CHECKING:

        def RemoteNext(self, celt: int) -> tuple["IMoniker", int]: ...
        def Skip(self, celt: int) -> hints.Hresult: ...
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
        # Like `IEnumVARIANT.__getitem__`, this resets the
        # enumerator first, destroying the current position.
        self.Reset()
        self.Skip(index)
        item, fetched = self.RemoteNext(1)
        if fetched:
            return item
        raise IndexError(index)


class IRunningObjectTable(IUnknown):
    """Manages access to the Running Object Table (ROT).

    https://learn.microsoft.com/en-us/windows/win32/api/objidl/nn-objidl-irunningobjecttable
    """

    _iid_ = GUID("{00000010-0000-0000-C000-000000000046}")
    _idlflags_ = []

    if TYPE_CHECKING:

        def Register(
            self, grfFlags: int, punkObject: IUnknown, pmkObjectName: "IMoniker"
        ) -> int: ...
        def Revoke(self, dwRegister: int) -> hints.Hresult: ...
        def IsRunning(self, pmkObjectName: "IMoniker") -> hints.Hresult: ...
        def GetObject(self, pmkObjectName: "IMoniker") -> IUnknown: ...
        def NoteChangeTime(
            self, dwRegister: int, pfiletime: FILETIME
        ) -> hints.Hresult: ...
        def GetTimeOfLastChange(self, pmkObjectName: "IMoniker") -> FILETIME: ...
        def EnumRunning(self) -> IEnumMoniker: ...


class IBindCtx(IUnknown):
    """Provides access to a bind context.

    https://learn.microsoft.com/en-us/windows/win32/api/objidl/nn-objidl-ibindctx
    """

    _iid_ = GUID("{0000000E-0000-0000-C000-000000000046}")
    _idlflags_ = []

    if TYPE_CHECKING:

        def RegisterObjectBound(self, punk: IUnknown) -> hints.Hresult: ...
        def RevokeObjectBound(self, punk: IUnknown) -> hints.Hresult: ...
        def ReleaseBoundObjects(self) -> hints.Hresult: ...
        def RemoteSetBindOptions(self, pbindopts: tagBIND_OPTS2) -> hints.Hresult: ...
        def RemoteGetBindOptions(self, pbindopts: tagBIND_OPTS2) -> tagBIND_OPTS2: ...
        def GetRunningObjectTable(self) -> IRunningObjectTable: ...
        def RegisterObjectParam(self, pszKey: str, punk: IUnknown) -> hints.Hresult: ...
        def GetObjectParam(self, pszKey: str) -> IUnknown: ...
        # The system implementation does not implement this method;
        # calling it returns `E_NOTIMPL`.
        # https://learn.microsoft.com/en-us/windows/win32/api/objidl/nf-objidl-ibindctx-enumobjectparam#notes-to-callers
        def EnumObjectParam(self) -> IEnumString: ...
        def RevokeObjectParam(self, pszKey: str) -> hints.Hresult: ...


class IMoniker(IPersistStream):
    """Contains methods that allow you to use a moniker object.

    https://learn.microsoft.com/en-us/windows/win32/api/objidl/nn-objidl-imoniker
    """

    _iid_ = GUID("{0000000F-0000-0000-C000-000000000046}")
    _idlflags_ = []

    def GetDisplayName(
        self, pbc: Optional[IBindCtx], pmkToLeft: Optional["IMoniker"]
    ) -> str:
        # The returned string is allocated with `CoTaskMemAlloc`
        # and must be freed by the caller.  The generated
        # out-parameter conversion would return the `str` without
        # freeing the allocation.
        # https://learn.microsoft.com/en-us/windows/win32/api/objidl/nf-objidl-imoniker-getdisplayname#remarks
        p = c_wchar_p()
        self.__com_GetDisplayName(pbc, pmkToLeft, byref(p))  # type: ignore
        try:
            result = p.value
        finally:
            _CoTaskMemFree(p)
        return result  # type: ignore

    if TYPE_CHECKING:

        def RemoteBindToObject(
            self,
            pbc: Optional[IBindCtx],
            pmkToLeft: Optional["IMoniker"],
            riidResult: GUID,
        ) -> IUnknown: ...
        def RemoteBindToStorage(
            self,
            pbc: Optional[IBindCtx],
            pmkToLeft: Optional["IMoniker"],
            riid: GUID,
        ) -> IUnknown: ...
        def Reduce(
            self,
            pbc: Optional[IBindCtx],
            dwReduceHowFar: int,
            ppmkToLeft: Optional["IMoniker"],
        ) -> tuple["IMoniker", "IMoniker"]: ...
        def ComposeWith(
            self, pmkRight: "IMoniker", fOnlyIfNotGeneric: bool
        ) -> "IMoniker": ...
        def Enum(self, fForward: bool) -> IEnumMoniker: ...
        def IsEqual(self, pmkOtherMoniker: "IMoniker") -> hints.Hresult: ...
        def Hash(self) -> int: ...
        def IsRunning(
            self,
            pbc: Optional[IBindCtx],
            pmkToLeft: Optional["IMoniker"],
            pmkNewlyRunning: Optional["IMoniker"],
        ) -> hints.Hresult: ...
        def GetTimeOfLastChange(
            self, pbc: Optional[IBindCtx], pmkToLeft: Optional["IMoniker"]
        ) -> FILETIME: ...
        def Inverse(self) -> "IMoniker": ...
        def CommonPrefixWith(self, pmkOther: "IMoniker") -> "IMoniker": ...
        def RelativePathTo(self, pmkOther: "IMoniker") -> "IMoniker": ...
        def ParseDisplayName(
            self,
            pbc: Optional[IBindCtx],
            pmkToLeft: Optional["IMoniker"],
            pszDisplayName: str,
        ) -> tuple[int, "IMoniker"]: ...
        def IsSystemMoniker(self) -> int: ...


# The `_methods_` lists are assigned after all classes exist
# because the interfaces reference each other.

IEnumString._methods_ = [
    COMMETHOD(
        [],
        HRESULT,
        "RemoteNext",
        (["in"], c_ulong, "celt"),
        (["out"], POINTER(_WSTRING), "rgelt"),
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
        (["in"], _WSTRING, "pszKey"),
        (["in"], POINTER(IUnknown), "punk"),
    ),
    COMMETHOD(
        [],
        HRESULT,
        "GetObjectParam",
        (["in"], _WSTRING, "pszKey"),
        (["out"], POINTER(POINTER(IUnknown)), "ppunk"),
    ),
    COMMETHOD(
        [],
        HRESULT,
        "EnumObjectParam",
        (["out"], POINTER(POINTER(IEnumString)), "ppenum"),
    ),
    COMMETHOD([], HRESULT, "RevokeObjectParam", (["in"], _WSTRING, "pszKey")),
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
        (["out"], POINTER(_WSTRING), "ppszDisplayName"),
    ),
    COMMETHOD(
        [],
        HRESULT,
        "ParseDisplayName",
        (["in"], POINTER(IBindCtx), "pbc"),
        (["in"], POINTER(IMoniker), "pmkToLeft"),
        (["in"], _WSTRING, "pszDisplayName"),
        (["out"], POINTER(c_ulong), "pchEaten"),
        (["out"], POINTER(POINTER(IMoniker)), "ppmkOut"),
    ),
    COMMETHOD([], HRESULT, "IsSystemMoniker", (["out"], POINTER(c_ulong), "pdwMksys")),
]
