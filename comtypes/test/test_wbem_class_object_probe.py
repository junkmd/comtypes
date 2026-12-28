"""Probe hand-written IWbemClassObject.Next [out, optional] parameters.

IWbemClassObject is not in the WbemScripting type library and the
WbemClient_v1 type library is not registered on Windows, so the
interface is defined by hand from wbemcli.idl. This probe checks
what calling Next with all [out, optional] parameters omitted
returns on current main, where null pointers (and, for VARIANT*,
a pointer to the shared VARIANT.missing) are sent.
"""

import unittest as ut
from ctypes import (
    POINTER,
    WinDLL,
    byref,
    c_long,
    c_ulong,
    c_wchar_p,
    create_string_buffer,
    memmove,
    sizeof,
)

import comtypes.client
from comtypes import COMMETHOD, GUID, HRESULT, IUnknown
from comtypes._safearray import SAFEARRAY
from comtypes.automation import BSTR, VARIANT

WSTRING = c_wchar_p


class IWbemQualifierSet(IUnknown):
    _iid_ = GUID("{DC12A682-737F-11CF-884D-00AA004B2E24}")
    _methods_ = [
        COMMETHOD(
            [],
            HRESULT,
            "Get",
            (["in"], WSTRING, "wszName"),
            (["in"], c_long, "lFlags"),
            (["out"], POINTER(VARIANT), "pVal"),
            (["out"], POINTER(c_long), "plFlavor"),
        ),
        COMMETHOD(
            [],
            HRESULT,
            "Put",
            (["in"], WSTRING, "wszName"),
            (["in"], c_long, "lFlags"),
            (["in"], POINTER(VARIANT), "pVal"),
            (["in"], c_long, "lFlavor"),
        ),
        COMMETHOD([], HRESULT, "Delete", (["in"], WSTRING, "wszName")),
        COMMETHOD(
            [],
            HRESULT,
            "GetNames",
            (["in"], c_long, "lFlags"),
            (["out"], POINTER(POINTER(SAFEARRAY)), "pNames"),
        ),
        COMMETHOD([], HRESULT, "BeginEnumeration", (["in"], c_long, "lFlags")),
        COMMETHOD(
            [],
            HRESULT,
            "Next",
            (["in"], c_long, "lFlags"),
            (["out"], POINTER(BSTR), "pstrName"),
            (["out"], POINTER(VARIANT), "pVal"),
            (["out"], POINTER(c_long), "plFlavor"),
        ),
        COMMETHOD([], HRESULT, "EndEnumeration"),
    ]


class IWbemClassObject(IUnknown):
    _iid_ = GUID("{DC12A681-737F-11CF-884D-00AA004B2E24}")


IWbemClassObject._methods_ = [
    COMMETHOD(
        [],
        HRESULT,
        "GetQualifierSet",
        (["out"], POINTER(POINTER(IWbemQualifierSet)), "ppQualSet"),
    ),
    COMMETHOD(
        [],
        HRESULT,
        "Get",
        (["in"], WSTRING, "wszName"),
        (["in"], c_long, "lFlags"),
        (["out"], POINTER(VARIANT), "pVal"),
        (["out"], POINTER(c_long), "pType"),
        (["out"], POINTER(c_long), "plFlavor"),
    ),
    COMMETHOD(
        [],
        HRESULT,
        "Put",
        (["in"], WSTRING, "wszName"),
        (["in"], c_long, "lFlags"),
        (["in"], POINTER(VARIANT), "pVal"),
        (["in"], c_long, "Type"),
    ),
    COMMETHOD([], HRESULT, "Delete", (["in"], WSTRING, "wszName")),
    COMMETHOD(
        [],
        HRESULT,
        "GetNames",
        (["in"], WSTRING, "wszQualifierName"),
        (["in"], c_long, "lFlags"),
        (["in"], POINTER(VARIANT), "pQualifierVal"),
        (["out"], POINTER(POINTER(SAFEARRAY)), "pNames"),
    ),
    COMMETHOD([], HRESULT, "BeginEnumeration", (["in"], c_long, "lFlags")),
    COMMETHOD(
        [],
        HRESULT,
        "Next",
        (["in"], c_long, "lFlags"),
        (["out", "optional"], POINTER(BSTR), "strName"),
        (["out", "optional"], POINTER(VARIANT), "pVal"),
        (["out", "optional"], POINTER(c_long), "pType"),
        (["out", "optional"], POINTER(c_long), "plFlavor"),
    ),
    COMMETHOD([], HRESULT, "EndEnumeration"),
    COMMETHOD(
        [],
        HRESULT,
        "GetPropertyQualifierSet",
        (["in"], WSTRING, "wszProperty"),
        (["out"], POINTER(POINTER(IWbemQualifierSet)), "ppQualSet"),
    ),
    COMMETHOD(
        [],
        HRESULT,
        "Clone",
        (["out"], POINTER(POINTER(IWbemClassObject)), "ppCopy"),
    ),
    COMMETHOD(
        [],
        HRESULT,
        "GetObjectText",
        (["in"], c_long, "lFlags"),
        (["out"], POINTER(BSTR), "pstrObjectText"),
    ),
    COMMETHOD(
        [],
        HRESULT,
        "SpawnDerivedClass",
        (["in"], c_long, "lFlags"),
        (["out"], POINTER(POINTER(IWbemClassObject)), "ppNewClass"),
    ),
    COMMETHOD(
        [],
        HRESULT,
        "SpawnInstance",
        (["in"], c_long, "lFlags"),
        (["out"], POINTER(POINTER(IWbemClassObject)), "ppNewInstance"),
    ),
    COMMETHOD(
        [],
        HRESULT,
        "CompareTo",
        (["in"], c_long, "lFlags"),
        (["in"], POINTER(IWbemClassObject), "pCompareTo"),
    ),
    COMMETHOD(
        [],
        HRESULT,
        "GetPropertyOrigin",
        (["in"], WSTRING, "wszName"),
        (["out"], POINTER(BSTR), "pstrClassName"),
    ),
    COMMETHOD([], HRESULT, "InheritsFrom", (["in"], WSTRING, "strAncestor")),
    COMMETHOD(
        [],
        HRESULT,
        "GetMethod",
        (["in"], WSTRING, "wszName"),
        (["in"], c_long, "lFlags"),
        (["out"], POINTER(POINTER(IWbemClassObject)), "ppInSignature"),
        (["out"], POINTER(POINTER(IWbemClassObject)), "ppOutSignature"),
    ),
    COMMETHOD(
        [],
        HRESULT,
        "PutMethod",
        (["in"], WSTRING, "wszName"),
        (["in"], c_long, "lFlags"),
        (["in"], POINTER(IWbemClassObject), "pInSignature"),
        (["in"], POINTER(IWbemClassObject), "pOutSignature"),
    ),
    COMMETHOD([], HRESULT, "DeleteMethod", (["in"], WSTRING, "wszName")),
    COMMETHOD([], HRESULT, "BeginMethodEnumeration", (["in"], c_long, "lFlags")),
    COMMETHOD(
        [],
        HRESULT,
        "NextMethod",
        (["in"], c_long, "lFlags"),
        (["out"], POINTER(BSTR), "pstrName"),
        (["out"], POINTER(POINTER(IWbemClassObject)), "ppInSignature"),
        (["out"], POINTER(POINTER(IWbemClassObject)), "ppOutSignature"),
    ),
    COMMETHOD([], HRESULT, "EndMethodEnumeration"),
    COMMETHOD(
        [],
        HRESULT,
        "GetMethodQualifierSet",
        (["in"], WSTRING, "wszMethod"),
        (["out"], POINTER(POINTER(IWbemQualifierSet)), "ppQualSet"),
    ),
    COMMETHOD(
        [],
        HRESULT,
        "GetMethodOrigin",
        (["in"], WSTRING, "wszMethodName"),
        (["out"], POINTER(BSTR), "pstrClassName"),
    ),
]


class IWbemContext(IUnknown):
    _iid_ = GUID("{44ACA674-E8FC-11D0-A07C-00C04FB68820}")


IWbemContext._methods_ = [
    COMMETHOD(
        [], HRESULT, "Clone", (["out"], POINTER(POINTER(IWbemContext)), "ppNewCopy")
    ),
    COMMETHOD(
        [],
        HRESULT,
        "GetNames",
        (["in"], c_long, "lFlags"),
        (["out"], POINTER(POINTER(SAFEARRAY)), "pNames"),
    ),
    COMMETHOD([], HRESULT, "BeginEnumeration", (["in"], c_long, "lFlags")),
    COMMETHOD(
        [],
        HRESULT,
        "Next",
        (["in"], c_long, "lFlags"),
        (["out"], POINTER(BSTR), "pstrName"),
        (["out"], POINTER(VARIANT), "pValue"),
    ),
    COMMETHOD([], HRESULT, "EndEnumeration"),
    COMMETHOD(
        [],
        HRESULT,
        "SetValue",
        (["in"], WSTRING, "wszName"),
        (["in"], c_long, "lFlags"),
        (["in"], POINTER(VARIANT), "pValue"),
    ),
    COMMETHOD(
        [],
        HRESULT,
        "GetValue",
        (["in"], WSTRING, "wszName"),
        (["in"], c_long, "lFlags"),
        (["out"], POINTER(VARIANT), "pValue"),
    ),
    COMMETHOD(
        [],
        HRESULT,
        "DeleteValue",
        (["in"], WSTRING, "wszName"),
        (["in"], c_long, "lFlags"),
    ),
    COMMETHOD([], HRESULT, "DeleteAll"),
]


class IWbemObjectSink(IUnknown):
    _iid_ = GUID("{7C857801-7381-11CF-884D-00AA004B2E24}")
    _methods_ = [
        COMMETHOD(
            [],
            HRESULT,
            "Indicate",
            (["in"], c_long, "lObjectCount"),
            (["in"], POINTER(POINTER(IWbemClassObject)), "apObjArray"),
        ),
        COMMETHOD(
            [],
            HRESULT,
            "SetStatus",
            (["in"], c_long, "lFlags"),
            (["in"], HRESULT, "hResult"),
            (["in"], BSTR, "strParam"),
            (["in"], POINTER(IWbemClassObject), "pObjParam"),
        ),
    ]


class IWbemServices(IUnknown):
    _iid_ = GUID("{9556DC99-828C-11CF-A37E-00AA003240C7}")


class IWbemCallResult(IUnknown):
    _iid_ = GUID("{44ACA675-E8FC-11D0-A07C-00C04FB68820}")
    _methods_ = [
        COMMETHOD(
            [],
            HRESULT,
            "GetResultObject",
            (["in"], c_long, "lTimeout"),
            (["out"], POINTER(POINTER(IWbemClassObject)), "ppResultObject"),
        ),
        COMMETHOD(
            [],
            HRESULT,
            "GetResultString",
            (["in"], c_long, "lTimeout"),
            (["out"], POINTER(BSTR), "pstrResultString"),
        ),
        COMMETHOD(
            [],
            HRESULT,
            "GetResultServices",
            (["in"], c_long, "lTimeout"),
            (["out"], POINTER(POINTER(IWbemServices)), "ppServices"),
        ),
        COMMETHOD(
            [],
            HRESULT,
            "GetCallStatus",
            (["in"], c_long, "lTimeout"),
            (["out"], POINTER(c_long), "plStatus"),
        ),
    ]


class IEnumWbemClassObject(IUnknown):
    _iid_ = GUID("{027947E1-D731-11CE-A357-000000000001}")


IEnumWbemClassObject._methods_ = [
    COMMETHOD([], HRESULT, "Reset"),
    COMMETHOD(
        [],
        HRESULT,
        "Next",
        (["in"], c_long, "lTimeout"),
        (["in"], c_ulong, "uCount"),
        (["out"], POINTER(POINTER(IWbemClassObject)), "apObjects"),
        (["out"], POINTER(c_ulong), "puReturned"),
    ),
    COMMETHOD(
        [],
        HRESULT,
        "NextAsync",
        (["in"], c_ulong, "uCount"),
        (["in"], POINTER(IWbemObjectSink), "pSink"),
    ),
    COMMETHOD(
        [],
        HRESULT,
        "Clone",
        (["out"], POINTER(POINTER(IEnumWbemClassObject)), "ppEnum"),
    ),
    COMMETHOD(
        [],
        HRESULT,
        "Skip",
        (["in"], c_long, "lTimeout"),
        (["in"], c_ulong, "nCount"),
    ),
]


IWbemServices._methods_ = [
    COMMETHOD(
        [],
        HRESULT,
        "OpenNamespace",
        (["in"], BSTR, "strNamespace"),
        (["in"], c_long, "lFlags"),
        (["in"], POINTER(IWbemContext), "pCtx"),
        (["out"], POINTER(POINTER(IWbemServices)), "ppWorkingNamespace"),
        (["out"], POINTER(POINTER(IWbemCallResult)), "ppResult"),
    ),
    COMMETHOD(
        [], HRESULT, "CancelAsyncCall", (["in"], POINTER(IWbemObjectSink), "pSink")
    ),
    COMMETHOD(
        [],
        HRESULT,
        "QueryObjectSink",
        (["in"], c_long, "lFlags"),
        (["out"], POINTER(POINTER(IWbemObjectSink)), "ppResponseHandler"),
    ),
    COMMETHOD(
        [],
        HRESULT,
        "GetObject",
        (["in"], BSTR, "strObjectPath"),
        (["in"], c_long, "lFlags"),
        (["in"], POINTER(IWbemContext), "pCtx"),
        (["out"], POINTER(POINTER(IWbemClassObject)), "ppObject"),
        (["out"], POINTER(POINTER(IWbemCallResult)), "ppCallResult"),
    ),
    COMMETHOD(
        [],
        HRESULT,
        "GetObjectAsync",
        (["in"], BSTR, "strObjectPath"),
        (["in"], c_long, "lFlags"),
        (["in"], POINTER(IWbemContext), "pCtx"),
        (["in"], POINTER(IWbemObjectSink), "pResponseHandler"),
    ),
    COMMETHOD(
        [],
        HRESULT,
        "PutClass",
        (["in"], POINTER(IWbemClassObject), "pObject"),
        (["in"], c_long, "lFlags"),
        (["in"], POINTER(IWbemContext), "pCtx"),
        (["out"], POINTER(POINTER(IWbemCallResult)), "ppCallResult"),
    ),
    COMMETHOD(
        [],
        HRESULT,
        "PutClassAsync",
        (["in"], POINTER(IWbemClassObject), "pObject"),
        (["in"], c_long, "lFlags"),
        (["in"], POINTER(IWbemContext), "pCtx"),
        (["in"], POINTER(IWbemObjectSink), "pResponseHandler"),
    ),
    COMMETHOD(
        [],
        HRESULT,
        "DeleteClass",
        (["in"], BSTR, "strClass"),
        (["in"], c_long, "lFlags"),
        (["in"], POINTER(IWbemContext), "pCtx"),
        (["out"], POINTER(POINTER(IWbemCallResult)), "ppCallResult"),
    ),
    COMMETHOD(
        [],
        HRESULT,
        "DeleteClassAsync",
        (["in"], BSTR, "strClass"),
        (["in"], c_long, "lFlags"),
        (["in"], POINTER(IWbemContext), "pCtx"),
        (["in"], POINTER(IWbemObjectSink), "pResponseHandler"),
    ),
    COMMETHOD(
        [],
        HRESULT,
        "CreateClassEnum",
        (["in"], BSTR, "strSuperclass"),
        (["in"], c_long, "lFlags"),
        (["in"], POINTER(IWbemContext), "pCtx"),
        (["out"], POINTER(POINTER(IEnumWbemClassObject)), "ppEnum"),
    ),
    COMMETHOD(
        [],
        HRESULT,
        "CreateClassEnumAsync",
        (["in"], BSTR, "strSuperclass"),
        (["in"], c_long, "lFlags"),
        (["in"], POINTER(IWbemContext), "pCtx"),
        (["in"], POINTER(IWbemObjectSink), "pResponseHandler"),
    ),
    COMMETHOD(
        [],
        HRESULT,
        "PutInstance",
        (["in"], POINTER(IWbemClassObject), "pInst"),
        (["in"], c_long, "lFlags"),
        (["in"], POINTER(IWbemContext), "pCtx"),
        (["out"], POINTER(POINTER(IWbemCallResult)), "ppCallResult"),
    ),
    COMMETHOD(
        [],
        HRESULT,
        "PutInstanceAsync",
        (["in"], POINTER(IWbemClassObject), "pInst"),
        (["in"], c_long, "lFlags"),
        (["in"], POINTER(IWbemContext), "pCtx"),
        (["in"], POINTER(IWbemObjectSink), "pResponseHandler"),
    ),
    COMMETHOD(
        [],
        HRESULT,
        "DeleteInstance",
        (["in"], BSTR, "strObjectPath"),
        (["in"], c_long, "lFlags"),
        (["in"], POINTER(IWbemContext), "pCtx"),
        (["out"], POINTER(POINTER(IWbemCallResult)), "ppCallResult"),
    ),
    COMMETHOD(
        [],
        HRESULT,
        "DeleteInstanceAsync",
        (["in"], BSTR, "strObjectPath"),
        (["in"], c_long, "lFlags"),
        (["in"], POINTER(IWbemContext), "pCtx"),
        (["in"], POINTER(IWbemObjectSink), "pResponseHandler"),
    ),
    COMMETHOD(
        [],
        HRESULT,
        "CreateInstanceEnum",
        (["in"], BSTR, "strFilter"),
        (["in"], c_long, "lFlags"),
        (["in"], POINTER(IWbemContext), "pCtx"),
        (["out"], POINTER(POINTER(IEnumWbemClassObject)), "ppEnum"),
    ),
    COMMETHOD(
        [],
        HRESULT,
        "CreateInstanceEnumAsync",
        (["in"], BSTR, "strFilter"),
        (["in"], c_long, "lFlags"),
        (["in"], POINTER(IWbemContext), "pCtx"),
        (["in"], POINTER(IWbemObjectSink), "pResponseHandler"),
    ),
    COMMETHOD(
        [],
        HRESULT,
        "ExecQuery",
        (["in"], BSTR, "strQueryLanguage"),
        (["in"], BSTR, "strQuery"),
        (["in"], c_long, "lFlags"),
        (["in"], POINTER(IWbemContext), "pCtx"),
        (["out"], POINTER(POINTER(IEnumWbemClassObject)), "ppEnum"),
    ),
    COMMETHOD(
        [],
        HRESULT,
        "ExecQueryAsync",
        (["in"], BSTR, "strQueryLanguage"),
        (["in"], BSTR, "strQuery"),
        (["in"], c_long, "lFlags"),
        (["in"], POINTER(IWbemContext), "pCtx"),
        (["in"], POINTER(IWbemObjectSink), "pResponseHandler"),
    ),
    COMMETHOD(
        [],
        HRESULT,
        "ExecNotificationQuery",
        (["in"], BSTR, "strQueryLanguage"),
        (["in"], BSTR, "strQuery"),
        (["in"], c_long, "lFlags"),
        (["in"], POINTER(IWbemContext), "pCtx"),
        (["out"], POINTER(POINTER(IEnumWbemClassObject)), "ppEnum"),
    ),
    COMMETHOD(
        [],
        HRESULT,
        "ExecNotificationQueryAsync",
        (["in"], BSTR, "strQueryLanguage"),
        (["in"], BSTR, "strQuery"),
        (["in"], c_long, "lFlags"),
        (["in"], POINTER(IWbemContext), "pCtx"),
        (["in"], POINTER(IWbemObjectSink), "pResponseHandler"),
    ),
    COMMETHOD(
        [],
        HRESULT,
        "ExecMethod",
        (["in"], BSTR, "strObjectPath"),
        (["in"], BSTR, "strMethodName"),
        (["in"], c_long, "lFlags"),
        (["in"], POINTER(IWbemContext), "pCtx"),
        (["in"], POINTER(IWbemClassObject), "pInParams"),
        (["out"], POINTER(POINTER(IWbemClassObject)), "ppOutParams"),
        (["out"], POINTER(POINTER(IWbemCallResult)), "ppCallResult"),
    ),
    COMMETHOD(
        [],
        HRESULT,
        "ExecMethodAsync",
        (["in"], BSTR, "strObjectPath"),
        (["in"], BSTR, "strMethodName"),
        (["in"], c_long, "lFlags"),
        (["in"], POINTER(IWbemContext), "pCtx"),
        (["in"], POINTER(IWbemClassObject), "pInParams"),
        (["in"], POINTER(IWbemObjectSink), "pResponseHandler"),
    ),
]


class IWbemLocator(IUnknown):
    _iid_ = GUID("{DC12A687-737F-11CF-884D-00AA004B2E24}")
    _methods_ = [
        COMMETHOD(
            [],
            HRESULT,
            "ConnectServer",
            (["in"], BSTR, "strNetworkResource"),
            (["in"], BSTR, "strUser"),
            (["in"], BSTR, "strPassword"),
            (["in"], BSTR, "strLocale"),
            (["in"], c_long, "lSecurityFlags"),
            (["in"], BSTR, "strAuthority"),
            (["in"], POINTER(IWbemContext), "pCtx"),
            (["out"], POINTER(POINTER(IWbemServices)), "ppNamespace"),
        ),
    ]


CLSID_WbemLocator = GUID("{4590F811-1D3A-11D0-891F-00AA004B2E24}")


def _set_proxy_blanket(ptr):
    # WMI requires impersonation on outbound proxies; without it
    # CreateInstanceEnum fails with WBEM_E_ACCESS_DENIED.
    ole32 = WinDLL("ole32")
    hr = ole32.CoSetProxyBlanket(
        ptr,
        0xFFFFFFFF,  # RPC_C_AUTHN_DEFAULT
        0,  # RPC_C_AUTHZ_NONE
        None,
        3,  # RPC_C_AUTHN_LEVEL_CALL
        3,  # RPC_C_IMP_LEVEL_IMPERSONATE
        None,
        0,  # EOAC_NONE
    )
    print(f"CoSetProxyBlanket({ptr!r}) hr={hr:#x}")


class Test_IWbemClassObject_Next(ut.TestCase):
    def test_next_with_omitted_optional_out_params(self):
        # Save the shared sentinel bytes so the probe can restore
        # them if the server writes through the VARIANT* default.
        saved = create_string_buffer(sizeof(VARIANT))
        memmove(saved, byref(VARIANT.missing), sizeof(VARIANT))
        self.addCleanup(
            memmove,
            byref(VARIANT.missing),
            saved,
            sizeof(VARIANT),
        )
        print(
            f"missing before: vt={VARIANT.missing.vt} value={VARIANT.missing.value!r}"
        )
        locator = comtypes.client.CreateObject(
            CLSID_WbemLocator, interface=IWbemLocator
        )
        print(f"locator: {locator!r}")
        services = locator.ConnectServer("ROOT\\CIMV2", None, None, None, 0, None, None)
        print(f"services: {services!r}")
        _set_proxy_blanket(services)
        enum = services.CreateInstanceEnum("Win32_LogicalDisk", 0, None)
        print(f"enum: {enum!r}")
        _set_proxy_blanket(enum)
        obj, returned = enum.Next(-1, 1)
        print(f"enum Next returned={returned} obj={obj!r}")
        _set_proxy_blanket(obj)
        obj.BeginEnumeration(0)
        try:
            result = obj.Next(0)
            print(f"Next(0) returned: {result!r}")
            print(f"Next(0) type: {type(result).__name__}")
            if isinstance(result, tuple):
                for i, item in enumerate(result):
                    print(f"  result[{i}]: {item!r} type={type(item).__name__}")
        finally:
            obj.EndEnumeration()
        print(f"missing after: vt={VARIANT.missing.vt} value={VARIANT.missing.value!r}")


if __name__ == "__main__":
    ut.main()
