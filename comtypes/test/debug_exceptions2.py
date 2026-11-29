import unittest
from ctypes import byref, c_long, c_wchar_p
from comtypes import CLSCTX_LOCAL_SERVER
from comtypes.client import CreateObject, GetModule

ComtypesCppTestSrvLib_GUID = '{07D2AEE5-1DF8-4D2C-953A-554ADFD25F99}'
GetModule((ComtypesCppTestSrvLib_GUID, 1, 0, 0))
import comtypes.gen.ComtypesCppTestSrvLib as ComtypesCppTestSrvLib

ifc = CreateObject('Comtypes.InOutArgsTest', clsctx=CLSCTX_LOCAL_SERVER, interface=ComtypesCppTestSrvLib.IDispInOutArgsTest)

# Test OutOnly
try:
    ifc.OutOnly()
except Exception as e:
    print(f'OutOnly: {type(e).__module__}.{type(e).__name__}: {e}')
    print(f'  hresult: {getattr(e, "hresult", "N/A")}')

# Test MixedInOutBstr with plain strings
try:
    a = 'hello'
    c = 'world'
    b = ''
    ifc.MixedInOutBstr(a, byref(b), byref(c))
except Exception as e:
    print(f'MixedInOutBstr (str): {type(e).__module__}.{type(e).__name__}: {e}')
    print(f'  hresult: {getattr(e, "hresult", "N/A")}')

# Test MixedInOutBstr with c_wchar_p
try:
    a = 'hello'
    c = c_wchar_p('world')
    b = c_wchar_p('')
    ifc.MixedInOutBstr(a, byref(b), byref(c))
except Exception as e:
    print(f'MixedInOutBstr (c_wchar_p): {type(e).__module__}.{type(e).__name__}: {e}')
    print(f'  hresult: {getattr(e, "hresult", "N/A")}')