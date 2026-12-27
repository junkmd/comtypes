"""Probe `[out, optional] VARIANT*` handling against a real ADO server.

`ADODB.Connection.Execute` has an `[out, optional] VARIANT*`
`RecordsAffected` parameter. On `main`, `_resolve_argspec` gives it a
default pointing at the shared `VARIANT.missing`, so the server writes
the affected-record count into that shared constant. Later calls that
omit an optional `VARIANT` then send the count instead of
`VT_ERROR`/`DISP_E_PARAMNOTFOUND`.

ADO itself ships with Windows. The database provider does not always:
32-bit Python uses `Microsoft.Jet.OLEDB.4.0`, which ships with Windows,
while 64-bit Python needs an ACE provider from Office, the Access
Runtime, or the Access Database Engine redistributable. The probe below
therefore decides availability at module level, and the test skips where
no provider is registered for this bitness.
"""

import re
import shutil
import struct
import tempfile
import unittest
import winreg
from ctypes import byref, memmove, sizeof
from pathlib import Path

from comtypes import hresult
from comtypes.automation import VARIANT, VT_ERROR
from comtypes.client import CreateObject


def _find_provider() -> str | None:
    # The provider must match this process's bitness: Jet ships with
    # Windows but is 32-bit only, and there is no 64-bit Jet. A 64-bit
    # process can only use ACE, which arrives with Office, the Access
    # Runtime, or the Access Database Engine redistributable, so its
    # presence depends on the machine. That is why the candidates
    # differ by bitness instead of naming one provider.
    if struct.calcsize("P") == 4:
        candidates = ("Microsoft.Jet.OLEDB.4.0",)
    else:
        candidates = ("Microsoft.ACE.OLEDB.16.0", "Microsoft.ACE.OLEDB.12.0")
    for name in candidates:
        try:
            winreg.CloseKey(winreg.OpenKey(winreg.HKEY_CLASSES_ROOT, name + r"\CLSID"))
        except OSError:
            # Not registered for this bitness; try the next candidate
            # rather than failing, because absence is an environment
            # difference, not a test failure.
            continue
        return name
    return None


PROVIDER = _find_provider()


def _connection_string(mdb: Path) -> str:
    return f"Provider={PROVIDER};Data Source={mdb}"


def _probe_ado() -> bool:
    """Return whether ADOX can create a database with `PROVIDER`.

    Registry presence alone does not prove the provider loads in this
    process, so the probe creates a temporary database. It does not call
    `Connection.Execute`, so it cannot overwrite `VARIANT.missing`.
    """
    if PROVIDER is None:
        # Expected on 64-bit machines without ACE (including CI): the
        # test skips there instead of failing, and runs where a
        # provider exists.
        print("ADO probe: no Jet/ACE provider registered for this bitness")
        return False
    try:
        with tempfile.TemporaryDirectory() as tmp:
            catalog = CreateObject("ADOX.Catalog")
            connection = catalog.Create(_connection_string(Path(tmp) / "probe.mdb"))
            connection.Close()
    except Exception as err:  # noqa: BLE001 - availability probe
        print(f"ADO probe: provider {PROVIDER} unusable: {err!r}")
        return False
    print(f"ADO probe: using provider {PROVIDER}")
    return True


ADO_AVAILABLE = _probe_ado()


def _restore_missing() -> None:
    # On main, Execute overwrites the shared VARIANT.missing. Restore
    # it around the test so the corruption this probe demonstrates
    # does not leak into other tests in the same process.
    fresh = VARIANT()
    fresh.vt = VT_ERROR
    fresh._.scode = hresult.DISP_E_PARAMNOTFOUND
    memmove(byref(VARIANT.missing), byref(fresh), sizeof(fresh))


def _print_execute_spec() -> None:
    """Print the generated `Execute` spec, as generation evidence."""
    try:
        from comtypes.gen import ADODB

        print(f"ADODB module: {ADODB.__file__}")
        for generated in sorted(Path(ADODB.__file__).parent.glob("*.py")):
            source = generated.read_text(encoding="utf-8", errors="replace")
            if "RecordsAffected" not in source:
                continue
            print(f"RecordsAffected in {generated.name}")
            for match in re.finditer(r"^.*RecordsAffected.*$", source, re.MULTILINE):
                start = max(0, match.start() - 400)
                print(source[start : match.end() + 200])
                print("---")
    except Exception as err:  # noqa: BLE001 - probe output only
        print(f"ADODB generated spec unavailable: {err!r}")


@unittest.skipUnless(ADO_AVAILABLE, "Requires ADO with a Jet/ACE provider.")
class TestConnectionExecute(unittest.TestCase):
    def setUp(self):
        _restore_missing()
        self.addCleanup(_restore_missing)
        self.tmp = Path(tempfile.mkdtemp())
        self.addCleanup(shutil.rmtree, self.tmp, ignore_errors=True)
        connstr = _connection_string(self.tmp / "test.mdb")
        catalog = CreateObject("ADOX.Catalog")
        catalog.Create(connstr).Close()
        self.connection = CreateObject("ADODB.Connection")
        self.addCleanup(self.connection.Close)
        self.connection.Open(connstr)
        _print_execute_spec()

    def test_execute_records_affected(self):
        self.connection.Execute("CREATE TABLE t (id INTEGER)")
        records_affected, _recordset = self.connection.Execute(
            "INSERT INTO t VALUES (1)"
        )
        print(
            f"Execute returned records_affected={records_affected!r} "
            f"({type(records_affected).__name__}); "
            f"VARIANT.missing vt={VARIANT.missing.vt} "
            f"value={VARIANT.missing.value!r}"
        )
        # Open with a source and the connection, omitting the
        # remaining optional VARIANT parameters. If VARIANT.missing
        # was overwritten above, those omissions send the record
        # count instead of the missing marker and ADO rejects them.
        recordset = CreateObject("ADODB.Recordset")
        open_error = None
        try:
            recordset.Open("SELECT id FROM t", self.connection)
            print(f"Recordset.Open() state={recordset.State}")
            recordset.Close()
        except Exception as err:  # noqa: BLE001 - recorded, asserted below
            open_error = err
            print(f"Recordset.Open() raised {err!r}")
        with self.subTest("shared VARIANT.missing is not overwritten"):
            self.assertEqual(VARIANT.missing.vt, VT_ERROR)
            self.assertEqual(VARIANT.missing._.scode, hresult.DISP_E_PARAMNOTFOUND)
        with self.subTest("records affected is returned as a value"):
            self.assertEqual(records_affected, 1)
        with self.subTest("omitted optional VARIANTs still work afterwards"):
            self.assertIsNone(open_error)


if __name__ == "__main__":
    unittest.main()
