"""Probe `[out, optional] BSTR*` from the C++ test server IDL."""

import ctypes
import inspect
import unittest
from pathlib import Path

from comtypes import CLSCTX_LOCAL_SERVER
from comtypes.automation import BSTR
from comtypes.client import CreateObject, GetModule

try:
    module = GetModule(("{07D2AEE5-1DF8-4D2C-953A-554ADFD25F99}", 1, 0, 0))
    from comtypes.gen.ComtypesCppTestSrvLib import (
        CoOptionalOutTest,
        IOptionalOutTest,
    )

    IMPORT_SERVER_FAILED = False
except (ImportError, OSError):
    IMPORT_SERVER_FAILED = True


@unittest.skipIf(IMPORT_SERVER_FAILED, "Requires the C++ out-of-process COM server.")
class GetBstrProbe(unittest.TestCase):
    def test_get_bstr(self):
        gen_dir = Path(inspect.getfile(module)).parent
        for path in sorted(gen_dir.glob("*.py")):
            for line in path.read_text(encoding="utf-8", errors="ignore").splitlines():
                if "GetBstr" in line or "'value'" in line and "BSTR" in line:
                    print(f"generated {path.name}: {line.strip()}")
        for method in IOptionalOutTest._methods_:
            if method.name == "GetBstr":
                print(f"GetBstr paramflags: {method.paramflags!r}")
        server = CreateObject(
            CoOptionalOutTest,
            clsctx=CLSCTX_LOCAL_SERVER,
            interface=IOptionalOutTest,
        )
        try:
            result = server.GetBstr()
            print(f"GetBstr() omitted returned: {result!r}")
        except Exception as exc:
            print(f"GetBstr() omitted raised: {type(exc).__name__}: {exc!r}")
        slot = BSTR()
        try:
            result = getattr(server, "_IOptionalOutTest__com_GetBstr")(
                ctypes.byref(slot)
            )
            print(f"GetBstr(byref(slot)) returned: {result!r}; slot={slot.value!r}")
        except Exception as exc:
            print(
                f"GetBstr(byref(slot)) raised: {type(exc).__name__}: {exc!r}; "
                f"slot={slot.value!r}"
            )


if __name__ == "__main__":
    unittest.main()
