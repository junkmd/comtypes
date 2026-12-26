"""[out, optional] interface pointers from the C++ test server.

The IDL declares QueryItem with two `[out, optional, defaultvalue(0)]`
interface-pointer parameters, the shape reported in issue #210. On
`main`, the integer default stays in `paramflags`, so the call fails
with `TypeError` instead of returning the three interface pointers.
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
        print(f"QueryItem methodspec: {IOptionalOutTest._methods_}")
        from pathlib import Path

        from comtypes.gen import ComtypesCppTestSrvLib

        for generated in sorted(
            Path(ComtypesCppTestSrvLib.__file__).parent.glob("*.py")
        ):
            for line in generated.read_text(errors="replace").splitlines():
                if "placedElements" in line or "QueryItem" in line:
                    print(f"{generated.name}: {line.strip()}")
        item, placed, unplaced = server.QueryItem(0)
        print(f"QueryItem returned {item!r}, {placed!r}, {unplaced!r}")
        self.assertIsNotNone(item)
        self.assertIsNotNone(placed)
        self.assertIsNotNone(unplaced)


if __name__ == "__main__":
    unittest.main()
