import ctypes
from ctypes import HRESULT, POINTER, Structure, byref
from ctypes.wintypes import BOOL, DWORD, LONG
from typing import TYPE_CHECKING, Any, Literal, TypeVar, overload

import comtypes
import comtypes.client
import comtypes.client.dynamic
from comtypes import BSTR, COMMETHOD, GUID, STDMETHOD, IUnknown
from comtypes import RevokeActiveObject as RevokeActiveObject
from comtypes.automation import IDispatch

if TYPE_CHECKING:
    from ctypes import _Pointer

    from comtypes import hints  # type: ignore


_T_IUnknown = TypeVar("_T_IUnknown", bound=IUnknown)


################################################################
# Interfaces
class IClassFactory(IUnknown):
    _iid_ = GUID("{00000001-0000-0000-C000-000000000046}")
    _methods_ = [
        STDMETHOD(
            HRESULT,
            "CreateInstance",
            [POINTER(IUnknown), POINTER(GUID), POINTER(ctypes.c_void_p)],
        ),
        STDMETHOD(HRESULT, "LockServer", [ctypes.c_int]),
    ]

    @overload
    def CreateInstance(
        self,
        punkouter: "_Pointer[IUnknown] | None" = None,
        interface: type[_T_IUnknown] = IUnknown,
        dynamic: Literal[False] = False,
    ) -> _T_IUnknown: ...
    @overload
    def CreateInstance(
        self,
        punkouter: "_Pointer[IUnknown] | None" = None,
        interface: None = None,
        dynamic: Literal[True] = True,
    ) -> Any: ...
    def CreateInstance(
        self,
        punkouter: "_Pointer[IUnknown] | None" = None,
        interface: type[IUnknown] | None = None,
        dynamic: bool = False,
    ) -> Any:
        if dynamic:
            if interface is not None:
                raise ValueError("interface and dynamic are mutually exclusive")
            itf = IDispatch
        elif interface is None:
            itf = IUnknown
        else:
            itf = interface
        obj = POINTER(itf)()
        self.__com_CreateInstance(punkouter, itf._iid_, byref(obj))  # type: ignore
        if dynamic:
            return comtypes.client.dynamic.Dispatch(obj)
        elif interface is None:
            # An interface was not specified, so return the best.
            return comtypes.client.GetBestInterface(obj)
        # An interface was specified and obj is already that interface.
        return obj

    if TYPE_CHECKING:

        def LockServer(self, fLock: int) -> hints.Hresult: ...


class LICINFO(Structure):
    _fields_ = [
        ("cbLicInfo", LONG),
        ("fRuntimeKeyAvail", BOOL),
        ("fLicVerified", BOOL),
    ]


class IClassFactory2(IClassFactory):
    """The licensing extension of `IClassFactory`.

    Only the three new methods are declared here; the inherited slots
    come from `IClassFactory` and `IUnknown`. Declaring
    `CreateInstanceLic` without `GetLicInfo` and `RequestLicKey`
    before it shifts it into the `GetLicInfo` slot, which is the
    failure reported in #101.
    """

    _iid_ = GUID("{B196B28F-BAB4-101A-B69C-00AA00341D07}")
    _methods_ = [
        COMMETHOD(
            [],
            HRESULT,
            "GetLicInfo",
            (["out"], POINTER(LICINFO), "pLicInfo"),
        ),
        COMMETHOD(
            [],
            HRESULT,
            "RequestLicKey",
            (["in"], DWORD, "dwReserved"),
            (["out"], POINTER(BSTR), "pBstrKey"),
        ),
        COMMETHOD(
            [],
            HRESULT,
            "CreateInstanceLic",
            (["in"], POINTER(IUnknown), "pUnkOuter"),
            (["in"], POINTER(IUnknown), "pUnkReserved"),
            (["in"], POINTER(GUID), "riid"),
            (["in"], BSTR, "bstrKey"),
            (["out"], POINTER(ctypes.c_void_p), "ppvObject"),
        ),
    ]

    if TYPE_CHECKING:

        def GetLicInfo(self) -> LICINFO: ...
        def RequestLicKey(self, dwReserved: int) -> str: ...

    @overload
    def CreateInstanceLic(
        self,
        key: str,
        punkouter: "_Pointer[IUnknown] | None" = None,
        interface: type[_T_IUnknown] = IUnknown,
        dynamic: Literal[False] = False,
    ) -> _T_IUnknown: ...
    @overload
    def CreateInstanceLic(
        self,
        key: str,
        punkouter: "_Pointer[IUnknown] | None" = None,
        interface: None = None,
        dynamic: Literal[True] = True,
    ) -> Any: ...
    def CreateInstanceLic(
        self,
        key: str,
        punkouter: "_Pointer[IUnknown] | None" = None,
        interface: type[IUnknown] | None = None,
        dynamic: bool = False,
    ) -> Any:
        """Create a licensed instance, like `CreateInstance` with a key.

        The reserved argument of the underlying method must be NULL,
        so it is not exposed here, and `key` is passed as the `BSTR`
        value it is declared as.
        """
        if dynamic:
            if interface is not None:
                raise ValueError("interface and dynamic are mutually exclusive")
            itf = IDispatch
        elif interface is None:
            itf = IUnknown
        else:
            itf = interface
        obj = POINTER(itf)()
        self.__com_CreateInstanceLic(  # type: ignore
            punkouter, None, itf._iid_, key, byref(obj)
        )
        if dynamic:
            return comtypes.client.dynamic.Dispatch(obj)
        elif interface is None:
            return comtypes.client.GetBestInterface(obj)
        return obj


# class IExternalConnection(IUnknown):
#     _iid_ = GUID("{00000019-0000-0000-C000-000000000046}")
#     _methods_ = [
#         STDMETHOD(HRESULT, "AddConnection", [c_ulong, c_ulong]),
#         STDMETHOD(HRESULT, "ReleaseConnection", [c_ulong, c_ulong, c_ulong])]


def RegisterActiveObject(comobj: comtypes.COMObject, weak: bool = True) -> int:
    """Registers a pointer as the active object for its class and returns the handle."""
    punk = comobj._com_pointers_[IUnknown._iid_]
    clsid = comobj._reg_clsid_
    flags = comtypes.ACTIVEOBJECT_WEAK if weak else comtypes.ACTIVEOBJECT_STRONG
    return comtypes.RegisterActiveObject(punk, clsid, flags)
