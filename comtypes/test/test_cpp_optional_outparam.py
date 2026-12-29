"""Probe `[out, optional]` interface pointers from IDL.

The C++ test server declares `QueryItem` with two
`[out, optional, defaultvalue(0)]` interface-pointer parameters, the
shape reported in issue #210. MIDL compiles the declaration with
warnings MIDL2400/MIDL2401, but the type library it produces carries
no default value, so comtypes generates the parameters without the
integer default that ArcObjects' type library has. `_resolve_argspec`
then leaves no default so `ctypes` allocates a slot for each, and
the out-of-process stub accepts the non-null pointers.
"""

import unittest

from comtypes import CLSCTX_LOCAL_SERVER
from comtypes.client import CreateObject, GetModule

try:
    GetModule(("{07D2AEE5-1DF8-4D2C-953A-554ADFD25F99}", 1, 0, 0))
    from comtypes.gen.ComtypesCppTestSrvLib import (
        CoOptionalOutTest,
        IOptionalOutTest,
    )

    IMPORT_SERVER_FAILED = False
except (ImportError, OSError):
    IMPORT_SERVER_FAILED = True


@unittest.skipIf(IMPORT_SERVER_FAILED, "Requires the C++ out-of-process COM server.")
class OptionalOutTest(unittest.TestCase):
    def test_query_item(self):
        server = CreateObject(
            CoOptionalOutTest,
            clsctx=CLSCTX_LOCAL_SERVER,
            interface=IOptionalOutTest,
        )
        result = server.QueryItem(0)
        print(f"QueryItem(0) returned: {result!r}")
        self.assertEqual(len(result), 3)
        for item in result:
            self.assertIsNotNone(item)


if __name__ == "__main__":
    unittest.main()
