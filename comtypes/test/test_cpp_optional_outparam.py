"""Characterize `[out, optional]` interface pointers from IDL.

The C++ test server declares `QueryItem` with two
`[out, optional, defaultvalue(0)]` interface-pointer parameters, the
shape reported in issue #210. MIDL compiles the declaration with
warnings MIDL2400/MIDL2401, but the type library it produces carries
no default value, so comtypes generates the parameters without the
integer default that ArcObjects' type library has. `_resolve_argspec`
then supplies a null pointer for each, and the out-of-process stub
rejects a null reference pointer. This test pins that current failure
form; it is not the desired behavior.
"""

import unittest

from comtypes import CLSCTX_LOCAL_SERVER, COMError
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
        with self.assertRaises(
            COMError,
            msg=(
                "CHARACTERIZATION: the generated parameters have no "
                "integer default, so a null pointer is sent for each "
                "[out, optional] interface pointer and the stub "
                "rejects it. When this is fixed, QueryItem(0) must "
                "instead return three non-None interface pointers, "
                "and this assert is expected to fail."
            ),
        ) as caught:
            server.QueryItem(0)
        self.assertEqual(
            caught.exception.args[0],
            -2147023116,  # RPC_X_NULL_REF_POINTER
            "CHARACTERIZATION: expected 'A null reference pointer was "
            "passed to the stub.'; a different HRESULT means the "
            "failure form changed and the characterization must be "
            "revisited",
        )


if __name__ == "__main__":
    unittest.main()
