"""Probe the generated form of IMAPI2 [out, optional] parameters."""

import pathlib
import unittest

from comtypes.client import CreateObject, GetModule

IMAPI2_LIBID = "{2735412F-7F64-5B0F-8F00-5D77AFBE261E}"


class TestIMAPI2Probe(unittest.TestCase):
    def test_generated_form(self):
        module = GetModule((IMAPI2_LIBID, 1, 0, 0))
        print(f"IMAPI2 module: {module.__file__}")
        gen_dir = pathlib.Path(module.__file__).parent
        for path in sorted(gen_dir.glob("_2735412F*.py")):
            lines = path.read_text(errors="replace").splitlines()
            for i, line in enumerate(lines):
                if "ISRC" in line or "'out', 'optional'" in line:
                    for context in lines[max(0, i - 3) : i + 2]:
                        print(f"{path.name}: {context.strip()}")
                    print("---")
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
