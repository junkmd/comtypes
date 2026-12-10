from comtypes.client import CreateObject
from comtypes import CLSCTX_LOCAL_SERVER

try:
    obj = CreateObject('Comtypes.GenericSafearrayTest', clsctx=CLSCTX_LOCAL_SERVER)
    print('Success:', obj)
except Exception as e:
    print('Error:', e)
    import traceback
    traceback.print_exc()