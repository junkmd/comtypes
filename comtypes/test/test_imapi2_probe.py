"""Probe the generated form of IMAPI2 [out, optional] parameters.

Prints the generated COMMETHOD lines mentioning ISRC or optional,
and whether the objects are reachable through CreateObject.
"""

import pathlib
import unittest

from comtypes.client import CreateObject, GetModule

IMAPI2_LIBID = "{2735412F-7F64-5B0F-8F00-5D77AFBE261E}"


class TestIMAPI2Probe(unittest.TestCase):
    def test_generated_form(self):
        module = GetModule((IMAPI2_LIBID, 1, 0, 0))
        print(f"IMAPI2 module: {module.__file__}")
        gen_dir = pathlib.Path(module.__file__).parent
        for path in sorted(gen_dir.glob("*.py")):
            for line in path.read_text(errors="replace").splitlines():
                if "ISRC" in line or "'optional'" in line:
                    print(f"{path.name}: {line.strip()}")
        for progid in (
            "IMAPI2.MsftDiscMaster2",
            "IMAPI2.MsftRawCDImageCreator",
        ):
            try:
                obj = CreateObject(progid)
                print(f"CreateObject({progid!r}) -> {obj!r}")
            except Exception as err:  # noqa: BLE001 - probe reporting
                print(f"CreateObject({progid!r}) raised {err!r}")


if __name__ == "__main__":
    unittest.main()
